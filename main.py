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

# 동명이인 버튼을 눌렀을 때 실행되는 카카오 챗봇 '학생 선택' 블록 ID
SELECT_STUDENT_BLOCK_ID = os.environ.get("SELECT_STUDENT_BLOCK_ID", "6b2eb853dcf050c9de9ca70e")
# 두 반에 다니는 학생이 어느 반 제출인지 고를 때 실행되는 '반 선택' 블록 ID
SELECT_CLASS_BLOCK_ID = os.environ.get("SELECT_CLASS_BLOCK_ID", "6b2eb8e5c948d2d13bdaba26")
CLASS_PENDING = "반 선택 대기"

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

# 이름을 묻는 중에 눌린 메뉴 버튼 (이름으로 보지 않고 등록을 멈춥니다)
MENU_WORDS = {"취소", "취소하기", "학생 등록", "과제 제출", "오답 제출"}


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


def normalize_name(name: str) -> str:
    """띄어쓰기와 영문 대소문자 차이를 없앤 이름을 돌려줍니다."""
    return re.sub(r"\s+", "", name or "").upper()


def base_name(name: str) -> str:
    """동명이인 구분용으로 이름 끝에 붙은 영문자를 뺀 이름을 돌려줍니다. (김규리T → 김규리)"""
    normalized = normalize_name(name)
    return re.sub(r"[A-Z]+$", "", normalized) or normalized


def list_students(rows: List[List[str]]) -> List[Dict[str, str]]:
    """'반별 학생기록' 탭(A~C열)에서 학생 목록(name, class_name, school)을 위에서부터 읽습니다."""
    students: List[Dict[str, str]] = []
    current_class = ""
    for row in rows:
        cells = [str(c).strip() for c in row] + ["", "", ""]
        col_a, col_b, col_c = cells[:3]
        if col_a and col_a != "순번" and not col_a.isdigit():
            current_class = col_a
            continue
        if not col_a.isdigit() or not col_b or not current_class:
            continue
        students.append({"name": col_b, "class_name": current_class, "school": col_c})
    return students


def find_candidates(
    students: List[Dict[str, str]], typed_name: str, class_name: Optional[str] = None
) -> List[Dict[str, str]]:
    """입력한 이름에 해당하는 학생을 찾습니다.

    영문자까지 입력하면 그 학생만, 이름만 입력하면 끝 영문자를 뺀 이름이 같은 학생을 모두 찾습니다.
    같은 학생이 여러 반에 있으면(이름·학교가 같으면) 먼저 나오는 반 하나만 남깁니다.
    """
    typed = normalize_name(typed_name)
    if not typed:
        return []
    has_suffix = base_name(typed) != typed
    found: Dict[Tuple[str, str], Dict[str, str]] = {}
    for student in students:
        if class_name and student["class_name"] != class_name:
            continue
        name = student["name"]
        if (normalize_name(name) if has_suffix else base_name(name)) != typed:
            continue
        found.setdefault((normalize_name(name), student["school"]), student)
    return list(found.values())


def kakao_choose_student(typed_name: str, candidates: List[Dict[str, str]]) -> Dict[str, Any]:
    """동명이인일 때 학교·반 버튼으로 본인을 고르게 합니다."""
    labels = [f"{c['school']} {c['class_name']}".strip() for c in candidates]
    replies = []
    for candidate, label in zip(candidates, labels):
        if labels.count(label) > 1:
            label = f"{label} {candidate['name']}"
        if len(label) > 14:  # 카카오 버튼 글자 수 제한
            label = f"{candidate['class_name']} {candidate['name']}"[:14]
        replies.append(
            {
                "label": label,
                "action": "block",
                "blockId": SELECT_STUDENT_BLOCK_ID,
                "messageText": label,
                "extra": {
                    "student_name": candidate["name"],
                    "class_name": candidate["class_name"],
                },
            }
        )
    return {
        "version": "2.0",
        "template": {
            "outputs": [
                {
                    "simpleText": {
                        "text": f"'{typed_name}' 이름이 {len(candidates)}명 있어요.\n아래에서 본인의 학교와 반을 골라 주세요."
                    }
                }
            ],
            "quickReplies": replies[:10],
        },
    }


def classes_of_student(
    students: List[Dict[str, str]], student_name: str, class_name: str
) -> List[str]:
    """등록된 학생이 다니는 반을 모두 찾습니다. 이름과 학교가 모두 같아야 같은 학생으로 봅니다."""
    school = next(
        (s["school"] for s in students if s["name"] == student_name and s["class_name"] == class_name),
        None,
    )
    if school is None:
        return []
    classes = [s["class_name"] for s in students if s["name"] == student_name and s["school"] == school]
    return list(dict.fromkeys(classes))


def has_left_class(students: List[Dict[str, str]], student_name: str, class_name: str) -> bool:
    """등록할 때의 반 명단에 이제 이 학생이 없는지(반 이동·퇴원) 확인합니다.

    명단을 읽지 못해 비어 있으면 등록을 풀지 않습니다.
    """
    return bool(students) and not any(
        s["name"] == student_name and s["class_name"] == class_name for s in students
    )


def is_name_taken(
    mapping_rows: List[List[str]], bot_user_key: str, student_name: str, class_name: str
) -> bool:
    """다른 카카오톡 사용자가 이미 이 학생으로 등록했는지 확인합니다.

    한 사용자에게 줄이 여러 개면 get_mapped_student와 같이 첫 줄만 실제 등록으로 봅니다.
    """
    first_rows: Dict[str, Tuple[str, str]] = {}
    for row in mapping_rows:
        if len(row) >= 3 and row[0].strip():
            first_rows.setdefault(row[0].strip(), (row[1].strip(), row[2].strip()))
    return any(
        key != bot_user_key and mapped == (student_name, class_name)
        for key, mapped in first_rows.items()
    )


def kakao_choose_class(
    student_name: str, category: str, status_mark: str, submitted_at: str, classes: List[str]
) -> Dict[str, Any]:
    """두 반에 다니는 학생에게 어느 반 제출인지 버튼으로 묻습니다."""
    return {
        "version": "2.0",
        "template": {
            "outputs": [
                {
                    "simpleText": {
                        "text": f"{student_name} 학생, 사진을 받았어요.\n어느 반 {category}인지 골라야 제출이 완료돼요!"
                    }
                }
            ],
            "quickReplies": [
                {
                    "label": name[:14],
                    "action": "block",
                    "blockId": SELECT_CLASS_BLOCK_ID,
                    "messageText": name,
                    "extra": {
                        "class_name": name,
                        "category": category,
                        "status": status_mark,
                        "submitted_at": submitted_at,
                    },
                }
                for name in classes[:10]
            ],
        },
    }


def kakao_simple_text(text: str, registered: bool = True) -> Dict[str, Any]:
    return {
        "version": "2.0",
        "template": {
            "outputs": [{"simpleText": {"text": text}}],
            "quickReplies": REGISTERED_QUICK_REPLIES if registered else UNREGISTERED_QUICK_REPLIES,
        },
    }


async def post_callback(callback_url: str, body: Dict[str, Any]) -> None:
    """카카오 오픈빌더 callbackUrl로 최종 응답을 비동기 전송합니다."""
    if not callback_url:
        return
    async with httpx.AsyncClient(timeout=10.0) as client:
        await client.post(callback_url, json=body)


async def send_callback(callback_url: str, text: str, registered: bool = True) -> None:
    """최종 응답 메시지를 글로 보냅니다."""
    await post_callback(callback_url, kakao_simple_text(text, registered=registered))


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


def mark_submission(
    sheets_service,
    sheet_data: List[List[str]],
    class_name: str,
    student_name: str,
    category: str,
    status_mark: str,
    now_kst: datetime,
) -> Tuple[Optional[Any], str]:
    """'반별 학생기록'의 해당 반, 가장 가까운 이전/당일 날짜 칸에 표시하고 (날짜, 날짜 글자)를 돌려줍니다."""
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

    return best_date, matched_date_label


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
        sheet_data = (
            sheets_service.spreadsheets()
            .values()
            .get(spreadsheetId=SPREADSHEET_ID, range="반별 학생기록!A1:AZ100")
            .execute()
            .get("values", [])
        )
        students = list_students(sheet_data)
        if has_left_class(students, student_name, class_name):
            await send_callback(
                callback_url,
                f"{student_name} 학생은 이제 {class_name} 명단에 없어요.\n반이 바뀌었다면 [학생 등록]을 눌러 다시 등록한 뒤 사진을 한 번 더 보내 주세요.",
                registered=False,
            )
            return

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
        classes = classes_of_student(students, student_name, class_name)
        needs_class = len(classes) > 1

        # 두 반에 다니는 학생은 반을 고른 뒤에 표시합니다. (/skill/choose-class)
        best_date, matched_date_label = None, ""
        if not needs_class:
            best_date, matched_date_label = mark_submission(
                sheets_service, sheet_data, class_name, student_name, category, status_mark, now_kst
            )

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
        submitted_at = now_kst.strftime("%Y-%m-%d %H:%M:%S")
        log_row = [
            submitted_at,
            student_name,
            CLASS_PENDING if needs_class else class_name,
            category,
            matched_date_label or ("" if needs_class else "미매칭"),
            ", ".join(drive_links),
            memo,
        ]
        sheets_service.spreadsheets().values().append(
            spreadsheetId=SPREADSHEET_ID,
            range="챗봇_제출로그!A:G",
            valueInputOption="USER_ENTERED",
            body={"values": [log_row]},
        ).execute()

        if needs_class:
            await post_callback(
                callback_url,
                kakao_choose_class(student_name, category, status_mark, submitted_at, classes),
            )
            return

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
    """학생 최초 등록: 이름으로 '반별 학생기록'에서 학생을 찾고, 동명이인이면 본인을 고르게 한 뒤 매핑합니다. 반이 바뀐 학생은 다시 등록할 수 있습니다."""
    payload = await request.json()
    user_req = payload.get("userRequest") or {}
    bot_user_key = (user_req.get("user") or {}).get("id") or ""
    action = payload.get("action") or {}
    action_params = action.get("params") or {}
    # 동명이인 버튼으로 고른 학생 정보
    chosen = action.get("clientExtra") or {}

    sheets_service, _ = get_google_services()

    sheet_data = (
        sheets_service.spreadsheets()
        .values()
        .get(spreadsheetId=SPREADSHEET_ID, range="반별 학생기록!A1:C100")
        .execute()
        .get("values", [])
    )

    students = list_students(sheet_data)

    # 이미 등록된 학생이면 중복 등록을 막고 '과제 제출', '오답 제출' 버튼만 표시
    # 반이 바뀌어 예전 반 명단에 없으면 다시 등록할 수 있습니다.
    existing = get_mapped_student(sheets_service, bot_user_key)
    if existing and not has_left_class(students, *existing):
        existing_name, existing_class = existing
        return kakao_simple_text(
            f"이미 {existing_name} 학생({existing_class})으로 등록되어 있습니다!\n아래 [과제 제출] 또는 [오답 제출]을 이용해 주세요.",
            registered=True,
        )

    raw_name = (
        chosen.get("student_name")
        or action_params.get("student_name")
        or user_req.get("utterance")
        or ""
    ).strip()
    raw_class = (chosen.get("class_name") or action_params.get("class_name") or "").strip() or None

    if not raw_name:
        return kakao_simple_text(
            "본인 이름을 입력해 주세요. (예: 김민서)",
            registered=False,
        )

    if raw_name in MENU_WORDS:
        return kakao_simple_text(
            "학생 등록을 멈췄어요. 원하는 버튼을 다시 눌러 주세요.",
            registered=False,
        )

    if chosen.get("student_name"):
        candidates = [
            s for s in students if s["name"] == raw_name and s["class_name"] == raw_class
        ][:1]
    else:
        candidates = find_candidates(students, raw_name, raw_class)

    if not candidates:
        return kakao_simple_text(
            f"'{raw_name}' 학생을 명단에서 찾지 못했습니다.\n이름을 다시 확인하고 [학생 등록]을 눌러 입력해 주세요.",
            registered=False,
        )
    if len(candidates) > 1:
        return kakao_choose_student(raw_name, candidates)

    # 기록은 학생이 친 이름이 아니라 명단에 있는 이름(예: 김규리T)으로 남깁니다.
    found_name = candidates[0]["name"]
    found_class = candidates[0]["class_name"]

    mapping_rows = (
        sheets_service.spreadsheets()
        .values()
        .get(spreadsheetId=SPREADSHEET_ID, range="챗봇_학생매핑!A2:C")
        .execute()
        .get("values", [])
    )
    if is_name_taken(mapping_rows, bot_user_key, found_name, found_class):
        return kakao_simple_text(
            f"{found_name} 학생({found_class})은 이미 다른 카카오톡으로 등록되어 있어요.\n본인이 맞다면 선생님께 문의해 주세요.",
            registered=False,
        )

    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    mapping_row = [bot_user_key, found_name, found_class, now_str]
    old_idx = next(
        (i for i, row in enumerate(mapping_rows) if row and row[0].strip() == bot_user_key), None
    )
    if old_idx is not None:
        # 다시 등록: 예전 반 등록 줄을 새 반으로 바꿉니다.
        sheets_service.spreadsheets().values().update(
            spreadsheetId=SPREADSHEET_ID,
            range=f"챗봇_학생매핑!A{old_idx + 2}:D{old_idx + 2}",
            valueInputOption="USER_ENTERED",
            body={"values": [mapping_row]},
        ).execute()
    else:
        sheets_service.spreadsheets().values().append(
            spreadsheetId=SPREADSHEET_ID,
            range="챗봇_학생매핑!A:D",
            valueInputOption="USER_ENTERED",
            body={"values": [mapping_row]},
        ).execute()

    return kakao_simple_text(
        f"{found_name} 학생({found_class}) 등록이 완료되었습니다!\n이제 [과제 제출] 또는 [오답 제출]을 이용해 사진을 보내주세요.",
        registered=True,
    )


@app.post("/skill/choose-class")
async def skill_choose_class(request: Request):
    """두 반에 다니는 학생이 고른 반의 칸에 제출을 표시하고 제출 로그의 반을 채웁니다."""
    payload = await request.json()
    bot_user_key = ((payload.get("userRequest") or {}).get("user") or {}).get("id") or ""
    chosen = (payload.get("action") or {}).get("clientExtra") or {}
    class_name = chosen.get("class_name") or ""
    submitted_at = chosen.get("submitted_at") or ""
    category = "오답" if chosen.get("category") == "오답" else "과제"
    status_mark = "X" if chosen.get("status") == "X" else "O"

    sheets_service, _ = get_google_services()
    values = sheets_service.spreadsheets().values()
    mapped = get_mapped_student(sheets_service, bot_user_key)
    if not mapped:
        return kakao_simple_text("아직 학생 등록이 되어 있지 않아요.\n[학생 등록] 버튼을 눌러 주세요!", registered=False)
    student_name, registered_class = mapped

    sheet_data = (
        values.get(spreadsheetId=SPREADSHEET_ID, range="반별 학생기록!A1:AZ100").execute().get("values", [])
    )
    log_rows = values.get(spreadsheetId=SPREADSHEET_ID, range="챗봇_제출로그!A1:G").execute().get("values", [])

    # 시트가 시각을 '4:28:39'처럼 바꿔 적으므로 숫자끼리 비교합니다.
    wanted = [int(n) for n in re.findall(r"\d+", submitted_at)]
    log_idx = next(
        (
            i
            for i in range(len(log_rows) - 1, -1, -1)
            if len(log_rows[i]) >= 4
            and wanted
            and [int(n) for n in re.findall(r"\d+", log_rows[i][0])] == wanted
            and log_rows[i][1].strip() == student_name
        ),
        None,
    )
    if log_idx is None or class_name not in classes_of_student(
        list_students(sheet_data), student_name, registered_class
    ):
        return kakao_simple_text("제출 내용을 찾지 못했어요. 사진을 다시 제출해 주세요.")

    logged_class = log_rows[log_idx][2].strip()
    if logged_class != CLASS_PENDING:
        return kakao_simple_text(
            f"이미 {logged_class}으로 제출했어요.\n반을 잘못 골랐다면 선생님께 알려 주세요."
        )

    submitted_kst = datetime.strptime(submitted_at, "%Y-%m-%d %H:%M:%S").replace(tzinfo=KST)
    _, matched_date_label = mark_submission(
        sheets_service, sheet_data, class_name, student_name, category, status_mark, submitted_kst
    )
    values.update(
        spreadsheetId=SPREADSHEET_ID,
        range=f"챗봇_제출로그!C{log_idx + 1}:E{log_idx + 1}",
        valueInputOption="USER_ENTERED",
        body={"values": [[class_name, category, matched_date_label or "미매칭"]]},
    ).execute()

    return kakao_simple_text(
        f"{student_name} 학생({class_name}), [{category}] 제출이 완료되었습니다! 수고했어요."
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
