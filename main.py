from fastapi import FastAPI, UploadFile, File, HTTPException, Request, Form
from fastapi.responses import HTMLResponse, FileResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from starlette.background import BackgroundTask
from starlette.middleware.sessions import SessionMiddleware

import os
import shutil
import tempfile
from datetime import datetime

from openpyxl import load_workbook
from data import COMPLEXES


# =========================
# 경로
# =========================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

PDF_DIR = os.path.join(BASE_DIR, "pdfs")
GENERATED_DIR = os.path.join(BASE_DIR, "generated")
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")
STATIC_DIR = os.path.join(BASE_DIR, "static")
EXCEL_TEMPLATE = os.path.join(BASE_DIR, "공문양식.xlsx")

os.makedirs(PDF_DIR, exist_ok=True)
os.makedirs(GENERATED_DIR, exist_ok=True)
os.makedirs(TEMPLATES_DIR, exist_ok=True)
os.makedirs(STATIC_DIR, exist_ok=True)


# =========================
# 상수
# =========================
ALLOWED_TYPES = {"수신", "발신", "하자이행증권"}
MAX_UPLOAD_SIZE = 20 * 1024 * 1024  # 20MB

# 세션용 시크릿키
SECRET_KEY = "change-this-to-a-long-random-secret-key-123456"

# 단일 로그인 비밀번호
LOGIN_PASSWORD = "1112"


# =========================
# 앱
# =========================
app = FastAPI()

app.add_middleware(
    SessionMiddleware,
    secret_key=SECRET_KEY,
    session_cookie="as_notice_session",
    max_age=60 * 60 * 8  # 8시간
)

app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")


# =========================
# 공통 유틸
# =========================
def validate_complex_vendor(complex_name: str, vendor_name: str):
    if complex_name not in COMPLEXES:
        raise HTTPException(status_code=400, detail="단지 없음")

    if vendor_name not in COMPLEXES[complex_name]["vendors"]:
        raise HTTPException(status_code=400, detail="업체 없음")


def validate_pdf_type(pdf_type: str):
    if pdf_type not in ALLOWED_TYPES:
        raise HTTPException(status_code=400, detail="잘못된 구분값")


def get_keyword(vendor: str) -> str:
    return vendor.replace("공사", "").strip()


def sanitize_filename(filename: str) -> str:
    if not filename:
        raise HTTPException(status_code=400, detail="파일명 없음")

    safe_name = os.path.basename(filename).strip()

    if not safe_name:
        raise HTTPException(status_code=400, detail="유효하지 않은 파일명")

    return safe_name


def cleanup_tmp(tmp_file: str, tmp_dir: str):
    try:
        if os.path.exists(tmp_file):
            os.remove(tmp_file)
    except Exception as e:
        print(f"[CLEANUP] 파일 삭제 실패: {tmp_file} / {e}")

    try:
        if os.path.exists(tmp_dir):
            os.rmdir(tmp_dir)
    except Exception as e:
        print(f"[CLEANUP] 폴더 삭제 실패: {tmp_dir} / {e}")


def is_logged_in(request: Request) -> bool:
    return bool(request.session.get("logged_in"))


def require_login(request: Request):
    if not is_logged_in(request):
        raise HTTPException(status_code=401, detail="로그인이 필요합니다.")


# =========================
# 루트
# =========================
@app.get("/")
def root(request: Request):
    if is_logged_in(request):
        return RedirectResponse(url="/ui")
    return RedirectResponse(url="/login")


# =========================
# 로그인
# =========================
@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    if is_logged_in(request):
        return RedirectResponse(url="/ui")

    path = os.path.join(TEMPLATES_DIR, "login.html")
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="login.html 없음")

    with open(path, "r", encoding="utf-8") as f:
        html = f.read()

    return HTMLResponse(html)


@app.post("/login")
def login(request: Request, password: str = Form(...)):
    if password != LOGIN_PASSWORD:
        return HTMLResponse("""
        <script>
            alert("비밀번호가 올바르지 않습니다.");
            location.href="/login";
        </script>
        """, status_code=401)

    request.session["logged_in"] = True
    request.session["user_name"] = "사용자"

    print("[LOGIN] success")
    return RedirectResponse(url="/ui", status_code=302)


@app.get("/logout")
def logout(request: Request):
    request.session.clear()
    print("[LOGOUT] success")
    return RedirectResponse(url="/login", status_code=302)


@app.get("/me")
def me(request: Request):
    require_login(request)
    return {
        "logged_in": True,
        "user_name": request.session.get("user_name", "사용자")
    }


# =========================
# UI
# =========================
@app.get("/ui", response_class=HTMLResponse)
def ui(request: Request):
    require_login(request)

    path = os.path.join(TEMPLATES_DIR, "index.html")

    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="index.html 없음")

    with open(path, "r", encoding="utf-8") as f:
        html = f.read()

    user_name = request.session.get("user_name", "")
    html = html.replace("__USER_NAME__", user_name)

    return HTMLResponse(html)


# =========================
# 데이터 API
# =========================
@app.get("/data")
def get_data(request: Request):
    require_login(request)
    return COMPLEXES


# =========================
# PDF 목록
# =========================
@app.get("/list_pdfs")
def list_pdfs(request: Request, complex: str, vendor: str):
    require_login(request)
    validate_complex_vendor(complex, vendor)

    base = os.path.join(PDF_DIR, complex, vendor)

    def get_files(path: str):
        if not os.path.exists(path):
            return []
        return sorted([f for f in os.listdir(path) if f.lower().endswith(".pdf")])

    receive = get_files(os.path.join(base, "수신"))
    send = get_files(os.path.join(base, "발신"))
    warranty = get_files(os.path.join(base, "하자이행증권"))

    keyword = get_keyword(vendor)
    reference = []

    for c_name, c_data in COMPLEXES.items():
        for v_name in c_data["vendors"].keys():
            if c_name == complex and v_name == vendor:
                continue

            if keyword not in v_name:
                continue

            path = os.path.join(PDF_DIR, c_name, v_name, "발신")
            if not os.path.exists(path):
                continue

            files = get_files(path)
            for f in files:
                reference.append({
                    "complex": c_name,
                    "vendor": v_name,
                    "filename": f
                })

    return {
        "receive": receive,
        "send": send,
        "warranty": warranty,
        "reference_send": reference
    }


# =========================
# PDF 보기
# =========================
@app.get("/view_pdf")
def view_pdf(request: Request, complex: str, vendor: str, type: str, filename: str):
    require_login(request)
    validate_complex_vendor(complex, vendor)
    validate_pdf_type(type)

    safe_filename = sanitize_filename(filename)
    path = os.path.join(PDF_DIR, complex, vendor, type, safe_filename)

    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="파일 없음")

    return FileResponse(path, media_type="application/pdf")


# =========================
# 업로드
# =========================
@app.post("/upload_pdf")
async def upload_pdf(request: Request, complex: str, vendor: str, type: str, file: UploadFile = File(...)):
    require_login(request)
    validate_complex_vendor(complex, vendor)
    validate_pdf_type(type)

    if not file.filename:
        raise HTTPException(status_code=400, detail="파일이 선택되지 않았습니다.")

    safe_filename = sanitize_filename(file.filename)

    if not safe_filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="PDF 파일만 업로드 가능합니다.")

    contents = await file.read()

    if len(contents) > MAX_UPLOAD_SIZE:
        raise HTTPException(status_code=400, detail="파일 용량 초과 (최대 20MB)")

    save_dir = os.path.join(PDF_DIR, complex, vendor, type)
    os.makedirs(save_dir, exist_ok=True)

    path = os.path.join(save_dir, safe_filename)

    if os.path.exists(path):
        raise HTTPException(status_code=400, detail="동일한 파일명이 이미 존재합니다.")

    with open(path, "wb") as f:
        f.write(contents)

    print(f"[UPLOAD] user={request.session.get('user_name')} complex={complex}, vendor={vendor}, type={type}, file={safe_filename}")

    return {"status": "ok"}


# =========================
# 삭제
# =========================
@app.delete("/delete_pdf")
def delete_pdf(request: Request, complex: str, vendor: str, type: str, filename: str):
    require_login(request)
    validate_complex_vendor(complex, vendor)
    validate_pdf_type(type)

    safe_filename = sanitize_filename(filename)
    path = os.path.join(PDF_DIR, complex, vendor, type, safe_filename)

    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="삭제할 파일이 없습니다.")

    os.remove(path)

    print(f"[DELETE] user={request.session.get('user_name')} complex={complex}, vendor={vendor}, type={type}, file={safe_filename}")

    return {"status": "deleted"}


# =========================
# 엑셀 다운로드
# =========================
@app.get("/download_excel")
def download_excel(request: Request, complex_name: str, vendor_type: str):
    require_login(request)
    validate_complex_vendor(complex_name, vendor_type)

    if not os.path.exists(EXCEL_TEMPLATE):
        raise HTTPException(status_code=404, detail="양식 없음")

    vendor = COMPLEXES[complex_name]["vendors"][vendor_type]

    tmp_dir = tempfile.mkdtemp(dir=GENERATED_DIR)
    tmp_file = os.path.join(tmp_dir, "공문.xlsx")

    shutil.copy(EXCEL_TEMPLATE, tmp_file)

    wb = load_workbook(tmp_file)
    ws = wb.active

    today = datetime.today().strftime("%Y. %m. %d")
    title = f"[{complex_name}] {vendor_type} 하자보수 요청의 건"

    ws["F8"] = vendor.get("address", "")
    ws["F9"] = f"{vendor.get('company', '')} 대표이사"
    ws["W6"] = today
    ws["F11"] = title

    wb.save(tmp_file)

    print(f"[DOWNLOAD_EXCEL] user={request.session.get('user_name')} complex={complex_name}, vendor={vendor_type}")

    return FileResponse(
        tmp_file,
        filename="공문.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        background=BackgroundTask(cleanup_tmp, tmp_file, tmp_dir)
    )