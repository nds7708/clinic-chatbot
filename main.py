import base64
import json
import os
import re
from datetime import datetime, timezone, timedelta
from io import BytesIO
from typing import Any, Dict, List, Optional, Tuple

import httpx
from fastapi import BackgroundTasks, FastAPI, Request
from google import genai
from google.genai import types
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from PIL import Image, ImageOps

app = FastAPI(title="클리닉 과제·오답 자동 체크 챗봇 서버")

KST = timezone(timedelta(hours=9))

# 기본값으로 선생님의 실제 시트 및 폴더 ID가 설정되어 있습니다.
SPREADSHEET_ID = os.environ.get(
    "SPREADSHEET_ID", "13qypZizvAczSoc6WTku7SWrnCZrzFodOMOKYy_7JUFA"
)
DRIVE_FOLDER_ID = os.environ.get(
    "DRIVE_FOLDER_ID", "19g8tnVaeA6ZH06ilhap0g8i9Pes9KDlY"
)
DRIVE_UPLOAD_WEBHOOK_URL = os.environ.get("DRIVE_UPLOAD_WEBHOOK_URL", "")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "")
GOOGLE_CREDENTIALS_JSON = os.environ.get("GOOGLE_CREDENTIALS_JSON", "")
GOOGLE_CREDENTIALS_FILE = os.environ.get("GOOGLE_CREDENTIALS_FILE", "service_account.json")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive.file",
]

# 등록 완료된 학생용 버튼 ('학생 등록' 제외)
REGISTERED_QUICK_REPLIES = [
    {"label": "과제 제출", "action": "message", "messageText": "과제 제출"},
    {"label": "오답 제출", "action": "message", "messageText": "오답 제출"},
]

# 미등록 학생용 버튼 ('학생 등록' 포함)
UNREGISTERED_QUICK_REPLIES = [
    {"label": "학생 등록", "action": "message", "messageText": "학생 등록"},
    {"label": "과제 제출", "action": "message", "messageText": "과제 제출"},
    {"label": "오답 제출", "action": "message", "messageText": "오답 제출"},
]


def images_to_pdf_bytes(image_bytes_list: List[Tuple[bytes, str]]) -> bytes:
    """여러 장의 이미지를 방향 보정 후 하나의 PDF 파일(bytes)로 합칩니다."""
    pil_images: List[Image.Image] = []
    for img_bytes, _ in image_bytes_list:
        im = Image.open(BytesIO(img_bytes))
        im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA", "P"):
            bg = Image.new("RGB", im.size, (255, 255, 255))
            if im.mode == "P":
                im = im.convert("RGBA")
            bg.paste(im, mask=im.split()[-1] if "A" in im.mode else None)
            im = bg
        elif im.mode != "RGB":
            im = im.convert("RGB")
        pil_images.append(im)

    pdf_buf = BytesIO()
    first, rest = pil_images[0], pil_images[1:]
    first.save(pdf_buf, format="PDF", resolution=150.0, save_all=True, append_images=rest)
    return pdf_buf.getvalue()


def get_google_services():
    """Google Sheets 및 Drive API 클라이언트를 생성합니다."""
    if GOOGLE_CREDENTIALS_JSON:
        info = json.loads(GOOGLE_CREDENTIALS_JSON)
        creds = service_account.Credentials.from_service_account_info(info, scopes=SCOPES)
    else:
        creds = service_account.Credentials.from_service_account_file(
            GOOGLE_CREDENTIALS_FILE, scopes=SCOPES
        )
    sheets_service = build("sheets", "v4", credentials=creds, cache_discovery=False)
    drive_service = build("drive", "v3", credentials=creds, cache_discovery=False)
    return sheets_service, drive_service


def col_idx_to_letter(idx: int) -> str:
    """0-based 열 인덱스를 엑셀/시트 열 문자(A, B, ..., AA)로 변환합니다."""
    result = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def parse_header_date(text: str, today: datetime) -> Optional[datetime.date]:
    """시트 헤더 날짜(예: '11-28', '12/14', '2026-12-14')를 date 객체로 변환합니다."""
    s = str(text or "").strip()
    if not s:
        return None
    m_full = re.search(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", s)
    if m_full:
        try:
            return datetime(int(m_full.group(1)), int(m_full.group(2)), int(m_full.group(3))).date()
        except ValueError:
            return None
    m_short = re.search(r"(\d{1,2})[-./](\d{1,2})", s)
    if m_short:
        month, day = int(m_short.group(1)), int(m_short.group(2))
        year = today.year
        # 연초(1~2월)에 작년 11~12월 기록을 볼 경우 보정
        if today.month <= 2 and month >= 11:
            year -= 1
        try:
            return datetime(year, month, day).date()
        except ValueError:
            return None
    return None


def kakao_simple_text(text: str, registered: bool = True) -> Dict[str, Any]:
    return {
        "version": "2.0",
        "template": {
            "outputs": [{"simpleText": {"text": text}}],
            "quickReplies": REGISTERED_QUICK_REPLIES if registered else UNREGISTERED_QUICK_REPLIES,
        },
    }


async def send_callback(callback_url: str, text: str, registered: bool = True) -> None:
    """카카오 오픈빌더 callbackUrl로 최종 응답 메시지를 비동기 전송합니다."""
    if not callback_url:
        return
    async with httpx.AsyncClient(timeout=10.0) as client:
        await client.post(callback_url, json=kakao_simple_text(text, registered=registered))


def find_student_in_records(
    rows: List[List[str]], student_name: str, class_name: Optional[str] = None
) -> Optional[Tuple[str, int]]:
    """'반별 학생기록' 탭(위아래 2개 반 배치)에서 학생의 (반 이름, 0-based 행 인덱스)를 찾습니다."""
    current_class = ""
    for r_idx, row in enumerate(rows):
        col_a = row[0].strip() if len(row) > 0 else ""
        col_b = row[1].strip() if len(row) > 1 else ""

        # A열에 '순번'이 아닌 반 이름(예: 홍천2반, SB3반)이 있으면 현재 반 갱신
        if col_a and col_a != "순번" and not col_a.isdigit():
            current_class = col_a
            continue

        if col_b == student_name:
            if not class_name or current_class == class_name:
                return current_class, r_idx
    return None


def get_mapped_student(sheets_service, bot_user_key: str) -> Optional[Tuple[str, str]]:
    """'챗봇_학생매핑' 탭에서 botUserKey에 해당하는 (학생이름, 반)을 조회합니다."""
    res = (
        sheets_service.spreadsheets()
        .values()
        .get(spreadsheetId=SPREADSHEET_ID, range="챗봇_학생매핑!A2:C")
        .execute()
    )
    for row in res.get("values", []):
        if len(row) >= 3 and row[0].strip() == bot_user_key:
            return row[1].strip(), row[2].strip()
    return None


def extract_image_urls(payload: Dict[str, Any]) -> List[str]:
    """카카오 스킬 페이로드(보안전송 플러그인 또는 일반 파라미터)에서 이미지 URL을 추출합니다."""
    urls: List[str] = []
    action = payload.get("action") or {}
    detail_params = action.get("detailParams") or {}

    # 1) 이미지 보안전송 플러그인 (secureimage)
    secure = detail_params.get("secureimage") or {}
    origin = secure.get("origin") or secure.get("value")
    if isinstance(origin, str):
        if origin.startswith("List(") or origin.startswith("["):
            urls.extend(re.findall(r"https?://[^\s,\]\)'\"}>]+", origin))
        elif origin.startswith("http"):
            urls.append(origin)
    elif isinstance(origin, dict) and "secureUrls" in origin:
        raw = str(origin["secureUrls"])
        urls.extend(re.findall(r"https?://[^\s,\]\)'\"}>]+", raw))

    # 2) 기타 파라미터 내 URL 폴백
    if not urls:
        raw_params = json.dumps(action.get("params") or {}, ensure_ascii=False)
        urls.extend(re.findall(r"https?://[^\s,\]\)'\"}>]+", raw_params))

    return list(dict.fromkeys(urls))


def analyze_submission_with_gemini(
    image_bytes_list: List[Tuple[bytes, str]], utterance: str, hint_type: str
) -> Dict[str, str]:
    """Gemini API로 제출 사진과 발화를 분석해 구분(과제/오답)과 메모를 추출합니다."""
    fallback_cat = "오답" if "오답" in (hint_type + utterance) else "과제"
    try:
        client = genai.Client(api_key=GEMINI_API_KEY)
        parts: List[Any] = [
            f"""당신은 수학 클리닉 선생님의 과제·오답 확인 조교입니다.
학생이 보낸 사진과 메시지({utterance})를 보고 아래 JSON 형식으로만 답하세요.
버튼 힌트: {hint_type or '없음'}

규칙:
1. category: 사진 내용과 메시지/힌트를 보고 "과제" 또는 "오답" 중 하나를 선택하세요.
2. status: 풀이나 필기 흔적이 성실히 있으면 "O", 백지이거나 전혀 무관한 사진이면 "X"로 표시하세요.
3. memo: 어떤 단원/문제인지, 특이사항이 있는지 30자 이내 한국어로 요약하세요.

반드시 순수 JSON만 출력:
{{"category": "과제", "status": "O", "memo": "..."}}"""
        ]
        for img_bytes, mime_type in image_bytes_list[:3]:
            parts.append(types.Part.from_bytes(data=img_bytes, mime_type=mime_type))

        response = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=parts,
            config=types.GenerateContentConfig(response_mime_type="application/json"),
        )
        return json.loads(response.text)
    except Exception as ai_err:
        print(f"Gemini analysis warning: {ai_err}")
        return {"category": fallback_cat, "status": "O", "memo": "자동 접수 완료"}


async def process_submission_task(payload: Dict[str, Any], hint_type: str) -> None:
    """5초 콜백 백그라운드 작업: 이미지 저장 → Gemini 분석 → 시트 체크 → 로그 기록 → 콜백 응답"""
    user_req = payload.get("userRequest") or {}
    bot_user_key = (user_req.get("user") or {}).get("id") or ""
    utterance = user_req.get("utterance") or ""
    callback_url = user_req.get("callbackUrl") or ""
    now_kst = datetime.now(KST)

    try:
        sheets_service, drive_service = get_google_services()
        mapped = get_mapped_student(sheets_service, bot_user_key)
        if not mapped:
            await send_callback(
                callback_url,
                "아직 학생 등록이 되어 있지 않아요.\n[학생 등록] 버튼을 눌러 이름과 반을 먼저 등록해 주세요!",
                registered=False,
            )
            return

        student_name, class_name = mapped
        image_urls = extract_image_urls(payload)
        if not image_urls:
            await send_callback(
                callback_url,
                f"{student_name} 학생, 사진이 확인되지 않았습니다. 다시 사진과 함께 제출해 주세요.",
                registered=True,
            )
            return

        # 1) 카카오 이미지 URL(10분 만료) 즉시 다운로드
        image_bytes_list: List[Tuple[bytes, str]] = []
        image_exts: List[str] = []

        async with httpx.AsyncClient(timeout=20.0, follow_redirects=True) as client:
            for url in image_urls:
                resp = await client.get(url)
                resp.raise_for_status()
                mime_type = resp.headers.get("content-type", "image/jpeg").split(";")[0]
                ext = "png" if "png" in mime_type else "jpg"
                image_bytes_list.append((resp.content, mime_type))
                image_exts.append(ext)

        # 2) Gemini API로 사진 판독
        analysis = analyze_submission_with_gemini(image_bytes_list, utterance, hint_type)
        category = analysis.get("category", "과제")
        if hint_type in ("과제", "오답"):
            category = hint_type
        status_mark = "O" if analysis.get("status", "O") == "O" else "X"
        memo = analysis.get("memo", "")

        # 3) '반별 학생기록' 탭에서 해당 반 블록 & 가장 가까운 이전/당일 날짜 열 찾기
        sheet_data = (
            sheets_service.spreadsheets()
            .values()
            .get(spreadsheetId=SPREADSHEET_ID, range="반별 학생기록!A1:AZ100")
            .execute()
            .get("values", [])
        )

        class_header_row_idx = None
        student_row_idx = None
        for r_idx, row in enumerate(sheet_data):
            col_a = row[0].strip() if len(row) > 0 else ""
            col_b = row[1].strip() if len(row) > 1 else ""
            if col_a == class_name:
                class_header_row_idx = r_idx
            elif class_header_row_idx is not None and col_a and col_a != "순번" and not col_a.isdigit():
                # 다른 반 블록이 시작되면 중단
                break
            if class_header_row_idx is not None and col_b == student_name:
                student_row_idx = r_idx
                break

        matched_date_label = ""
        best_date = None
        if class_header_row_idx is not None and student_row_idx is not None:
            date_row = sheet_data[class_header_row_idx]
            best_col = None

            today_date = now_kst.date()

            for c_idx in range(3, len(date_row)):
                cell_val = date_row[c_idx].strip()
                parsed = parse_header_date(cell_val, now_kst)
                if parsed and parsed <= today_date:
                    if best_date is None or parsed >= best_date:
                        best_date = parsed
                        best_col = c_idx
                        matched_date_label = cell_val

            if best_col is not None:
                # 날짜 블록 구조: [점수(best_col), 오답(best_col+1), 과제(best_col+2)]
                target_col_idx = best_col + (1 if category == "오답" else 2)
                target_cell = f"반별 학생기록!{col_idx_to_letter(target_col_idx)}{student_row_idx + 1}"
                sheets_service.spreadsheets().values().update(
                    spreadsheetId=SPREADSHEET_ID,
                    range=target_cell,
                    valueInputOption="USER_ENTERED",
                    body={"values": [[status_mark]]},
                ).execute()

        # 3-1) 여러 장의 사진을 하나의 PDF로 합쳐 Google Drive 업로드 (예: "12월 13일 남동성 학생 오답.pdf")
        target_date = best_date if best_date is not None else now_kst.date()
        date_ko = f"{target_date.month}월 {target_date.day}일"
        filename = f"{date_ko} {student_name} 학생 {category}.pdf"
        pdf_bytes = images_to_pdf_bytes(image_bytes_list)
        drive_links: List[str] = []

        async with httpx.AsyncClient(timeout=30.0, follow_redirects=True) as client:
            saved_url = ""
            if DRIVE_UPLOAD_WEBHOOK_URL:
                try:
                    hook_resp = await client.post(
                        DRIVE_UPLOAD_WEBHOOK_URL,
                        json={
                            "filename": filename,
                            "mimeType": "application/pdf",
                            "base64": base64.b64encode(pdf_bytes).decode("utf-8"),
                        },
                    )
                    hook_data = hook_resp.json()
                    if hook_data.get("ok") and hook_data.get("url"):
                        saved_url = hook_data["url"]
                        drive_links.append(saved_url)
                except Exception as hook_err:
                    print(f"Apps Script upload warning: {hook_err}")

            if not saved_url:
                try:
                    media = MediaIoBaseUpload(BytesIO(pdf_bytes), mimetype="application/pdf", resumable=False)
                    uploaded = (
                        drive_service.files()
                        .create(
                            body={"name": filename, "parents": [DRIVE_FOLDER_ID]},
                            media_body=media,
                            fields="id, webViewLink",
                            supportsAllDrives=True,
                        )
                        .execute()
                    )
                    drive_links.append(uploaded.get("webViewLink", ""))
                except Exception as drive_err:
                    print(f"Drive upload warning: {drive_err}")
                    drive_links.append("드라이브 저장 제한(서비스계정 용량)")

        # 4) '챗봇_제출로그' 탭에 기록 추가
        log_row = [
            now_kst.strftime("%Y-%m-%d %H:%M:%S"),
            student_name,
            class_name,
            category,
            matched_date_label or "미매칭",
            ", ".join(drive_links),
            memo,
        ]
        sheets_service.spreadsheets().values().append(
            spreadsheetId=SPREADSHEET_ID,
            range="챗봇_제출로그!A:G",
            valueInputOption="USER_ENTERED",
            body={"values": [log_row]},
        ).execute()

        await send_callback(
            callback_url,
            f"{student_name} 학생({class_name}), [{category}] 제출이 완료되었습니다! 수고했어요.",
            registered=True,
        )

    except Exception as e:
        print(f"Process submission error: {type(e).__name__}: {e}")
        await send_callback(
            callback_url,
            f"처리 중 오류가 발생했습니다. 선생님께 문의해 주세요. ({type(e).__name__})",
            registered=True,
        )


@app.post("/skill/register")
async def skill_register(request: Request):
    """학생 최초 등록: 이름(또는 이름+반)으로 '반별 학생기록'에서 학생을 찾아 매핑합니다."""
    payload = await request.json()
    user_req = payload.get("userRequest") or {}
    bot_user_key = (user_req.get("user") or {}).get("id") or ""
    action_params = (payload.get("action") or {}).get("params") or {}

    sheets_service, _ = get_google_services()

    # 이미 등록된 학생이면 중복 등록을 막고 '과제 제출', '오답 제출' 버튼만 표시
    existing = get_mapped_student(sheets_service, bot_user_key)
    if existing:
        existing_name, existing_class = existing
        return kakao_simple_text(
            f"이미 {existing_name} 학생({existing_class})으로 등록되어 있습니다!\n아래 [과제 제출] 또는 [오답 제출]을 이용해 주세요.",
            registered=True,
        )

    raw_name = (
        action_params.get("student_name")
        or user_req.get("utterance")
        or ""
    ).strip()
    raw_class = (action_params.get("class_name") or "").strip() or None

    if not raw_name:
        return kakao_simple_text(
            "시트에 등록된 본인 이름(예: 김민서EH)을 정확히 입력해 주세요.",
            registered=False,
        )

    sheet_data = (
        sheets_service.spreadsheets()
        .values()
        .get(spreadsheetId=SPREADSHEET_ID, range="반별 학생기록!A1:B100")
        .execute()
        .get("values", [])
    )

    found = find_student_in_records(sheet_data, raw_name, raw_class)
    if not found:
        return kakao_simple_text(
            f"'{raw_name}' 학생을 명단에서 찾지 못했습니다.\n시트에 적힌 정확한 이름(예: 김민서EH)으로 다시 입력해 주세요.",
            registered=False,
        )

    found_class, _ = found
    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    sheets_service.spreadsheets().values().append(
        spreadsheetId=SPREADSHEET_ID,
        range="챗봇_학생매핑!A:D",
        valueInputOption="USER_ENTERED",
        body={"values": [[bot_user_key, raw_name, found_class, now_str]]},
    ).execute()

    return kakao_simple_text(
        f"{raw_name} 학생({found_class}) 등록이 완료되었습니다!\n이제 [과제 제출] 또는 [오답 제출]을 이용해 사진을 보내주세요.",
        registered=True,
    )


@app.post("/skill/submit")
async def skill_submit(request: Request, background_tasks: BackgroundTasks):
    """과제/오답 사진 제출: 5초 타임아웃 방지를 위해 즉시 useCallback 응답 후 백그라운드 처리합니다."""
    payload = await request.json()
    utterance = (payload.get("userRequest") or {}).get("utterance") or ""
    client_extra = (payload.get("action") or {}).get("clientExtra") or {}
    hint_type = client_extra.get("type") or ""
    if not hint_type:
        if "오답" in utterance:
            hint_type = "오답"
        elif "과제" in utterance or "숙제" in utterance:
            hint_type = "과제"

    background_tasks.add_task(process_submission_task, payload, hint_type)
    return {
        "version": "2.0",
        "useCallback": True,
        "data": {
            "text": "사진을 확인하고 있습니다. 잠시만 기다려 주세요!"
        },
    }


@app.get("/")
async def health_check():
    return {"status": "ok"}
