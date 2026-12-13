import hashlib
import io
import json
import os
import re
import requests
import gdown
import tempfile
import time
import streamlit as st
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import numpy as np
from pypdf import PdfReader, PdfWriter
try:
    import pypdfium2 as pdfium
    HAS_PYPDFIUM2 = True
except ImportError:
    pdfium = None
    HAS_PYPDFIUM2 = False
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from google import genai
from google.genai import types

st.set_page_config(
    page_title="AI Tạo Bài Tập, Xem PDF & Tủ Sách Phân Loại (v10)",
    page_icon="📚",
    layout="wide",
)

# ---------------- KHỞI TẠO SESSION STATE ----------------
if "sources" not in st.session_state:
    st.session_state.sources = []
if "quiz_data" not in st.session_state:
    st.session_state.quiz_data = None
if "user_answers" not in st.session_state:
    st.session_state.user_answers = {}
if "checked_quiz" not in st.session_state:
    st.session_state.checked_quiz = False
if "chat_messages" not in st.session_state:
    st.session_state.chat_messages = []
if "gemini_file_cache" not in st.session_state:
    st.session_state.gemini_file_cache = {}
if "pending_chat_prompt" not in st.session_state:
    st.session_state.pending_chat_prompt = None
if "pending_page_update" not in st.session_state:
    st.session_state.pending_page_update = None


# ---------------- HÀM XỬ LÝ TÀI LIỆU & CẮT TRANG PDF ----------------
def extract_docx_text(file_bytes: bytes) -> str:
    doc = Document(io.BytesIO(file_bytes))
    parts = []
    for p in doc.paragraphs:
        if p.text.strip():
            parts.append(p.text.strip())
    for table in doc.tables:
        for row in table.rows:
            row_text = " | ".join(cell.text.strip() for cell in row.cells)
            if row_text.strip(" |"):
                parts.append(row_text)
    return "\n".join(parts)


def get_pdf_page_count(pdf_bytes: bytes) -> int:
    reader = PdfReader(io.BytesIO(pdf_bytes))
    return len(reader.pages)


def slice_pdf_pages(pdf_bytes: bytes, start_page: int, end_page: int) -> bytes:
    """Cắt PDF từ trang start_page đến end_page (đánh số từ 1, bao gồm cả 2 đầu)."""
    reader = PdfReader(io.BytesIO(pdf_bytes))
    total = len(reader.pages)
    s = max(1, min(start_page, total))
    e = max(s, min(end_page, total))

    writer = PdfWriter()
    for page_idx in range(s - 1, e):
        writer.add_page(reader.pages[page_idx])

    out_buf = io.BytesIO()
    writer.write(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()






# ---------------- HÀM XEM TRƯỚC TRANG PDF, TÌM TỪ KHÓA & MỤC LỤC ----------------
@st.cache_data(ttl=1800, show_spinner=False)
def render_pdf_page_image(pdf_bytes: bytes, page_number: int, scale: float = 1.4) -> bytes:
    """Render 1 trang PDF (đánh số từ 1) thành ảnh JPEG sắc nét, dung lượng nhẹ để lăn chuột cực mượt."""
    if not HAS_PYPDFIUM2:
        raise RuntimeError("Thiếu thư viện pypdfium2. Hãy cập nhật file requirements.txt trên GitHub.")
    pdf = pdfium.PdfDocument(pdf_bytes)
    try:
        total = len(pdf)
        idx = max(0, min(page_number - 1, total - 1))
        page = pdf[idx]
        try:
            bitmap = page.render(scale=scale)
            pil_img = bitmap.to_pil().convert("RGB")
            buf = io.BytesIO()
            pil_img.save(buf, format="JPEG", quality=86, optimize=True)
            return buf.getvalue()
        finally:
            page.close()
    finally:
        pdf.close()


@st.cache_data(ttl=1800, show_spinner=False)
def search_keyword_in_pdf(pdf_bytes: bytes, keyword: str) -> list[int]:
    """Tìm tất cả số trang (bắt đầu từ 1) có chứa từ khóa trong file PDF."""
    kw = (keyword or "").strip().lower()
    if not kw:
        return []
    reader = PdfReader(io.BytesIO(pdf_bytes))
    matched_pages = []
    for i, page in enumerate(reader.pages, start=1):
        try:
            txt = (page.extract_text() or "").lower()
            if kw in txt:
                matched_pages.append(i)
        except Exception:
            continue
    return matched_pages


@st.cache_data(ttl=1800, show_spinner=False)
def extract_pdf_outline(pdf_bytes: bytes) -> list[tuple[str, int]]:
    """Trích xuất mục lục (bookmarks) có sẵn trong file PDF nếu có."""
    reader = PdfReader(io.BytesIO(pdf_bytes))
    results: list[tuple[str, int]] = []

    def walk(items, depth=0):
        for item in items:
            if isinstance(item, list):
                walk(item, depth + 1)
            else:
                try:
                    title = getattr(item, "title", None) or str(item.get("/Title", "")).strip()
                    page_num = reader.get_destination_page_number(item) + 1
                    if title:
                        prefix = "— " * min(depth, 3)
                        results.append((f"{prefix}{title} (trang {page_num})", page_num))
                except Exception:
                    continue

    try:
        if reader.outline:
            walk(reader.outline)
    except Exception:
        return []
    return results


# ---------------- HÀM TỦ SÁCH CỐ ĐỊNH & TẢI TỪ GOOGLE DRIVE ----------------
LIBRARY_CATEGORIES = [
    "Lớp 6",
    "Lớp 7",
    "Lớp 8",
    "Lớp 9",
    "Chuyên 6",
    "Chuyên 7",
    "Chuyên 8",
    "Chuyên 9",
    "Chuyên chung",
    "Sách khác",
]


def load_library_books() -> list[dict]:
    """Đọc danh sách sách giáo khoa cố định từ file books.json (hỗ trợ cả dạng danh sách phẳng có 'category' lẫn dạng dict chia theo danh mục)."""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    books_path = os.path.join(base_dir, "books.json")
    if not os.path.exists(books_path):
        return []
    try:
        with open(books_path, "r", encoding="utf-8") as f:
            data = json.load(f)

        normalized: list[dict] = []
        if isinstance(data, dict):
            for cat_name, items in data.items():
                if isinstance(items, list):
                    for b in items:
                        if isinstance(b, dict) and b.get("name") and b.get("url"):
                            normalized.append({
                                "name": str(b["name"]).strip(),
                                "url": str(b["url"]).strip(),
                                "category": str(b.get("category") or cat_name or "Sách khác").strip(),
                            })
        elif isinstance(data, list):
            for b in data:
                if isinstance(b, dict) and b.get("name") and b.get("url"):
                    cat_val = str(b.get("category") or "Sách khác").strip()
                    if not cat_val:
                        cat_val = "Sách khác"
                    normalized.append({
                        "name": str(b["name"]).strip(),
                        "url": str(b["url"]).strip(),
                        "category": cat_val,
                    })
        return normalized
    except Exception:
        return []


def extract_gdrive_file_id(url: str) -> str | None:
    """Trích xuất File ID từ nhiều dạng link chia sẻ Google Drive."""
    url = (url or "").strip()
    patterns = [
        r"/file/d/([a-zA-Z0-9_-]{15,})",
        r"[?&]id=([a-zA-Z0-9_-]{15,})",
        r"/d/([a-zA-Z0-9_-]{15,})",
    ]
    for pat in patterns:
        m = re.search(pat, url)
        if m:
            return m.group(1)
    return None


@st.cache_data(ttl=3600, show_spinner=False)
def download_source_from_url(url: str) -> tuple[bytes, str]:
    """Tải file PDF/DOCX/TXT từ Google Drive (dùng gdown vượt cảnh báo file lớn) hoặc link trực tiếp."""
    url = (url or "").strip()
    if not url or "THAY_ID_FILE" in url:
        raise ValueError("Đây mới là link mẫu. Hãy mở file books.json trên GitHub để thay bằng link Google Drive thật của bạn.")

    file_id = extract_gdrive_file_id(url)
    raw_bytes = None

    if file_id:
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = os.path.join(tmpdir, "downloaded_file")
            try:
                result_path = gdown.download(id=file_id, output=out_path, quiet=True)
                if result_path and os.path.exists(result_path):
                    with open(result_path, "rb") as f:
                        raw_bytes = f.read()
            except Exception:
                raw_bytes = None

            # Dự phòng tải trực tiếp qua endpoint Google Drive nếu gdown gặp lỗi phiên bản
            if not raw_bytes:
                direct_url = f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t"
                resp = requests.get(direct_url, timeout=60, allow_redirects=True)
                resp.raise_for_status()
                raw_bytes = resp.content

            if not raw_bytes:
                raise RuntimeError(
                    "Không thể tải file từ Google Drive. Hãy kiểm tra quyền chia sẻ đã bật 'Bất kỳ ai có đường liên kết' (Người xem) chưa."
                )
    else:
        resp = requests.get(url, timeout=60, allow_redirects=True)
        resp.raise_for_status()
        raw_bytes = resp.content

    if not raw_bytes or len(raw_bytes) < 20:
        raise RuntimeError("File tải về bị rỗng.")

    # Kiểm tra tránh trường hợp Google Drive trả về trang HTML yêu cầu đăng nhập
    head_sample = raw_bytes[:512].lstrip().lower()
    if head_sample.startswith(b"<!doctype html") or head_sample.startswith(b"<html"):
        raise RuntimeError(
            "Link trả về trang web thay vì file tài liệu. Hãy đảm bảo file Google Drive đang bật chế độ 'Bất kỳ ai có đường liên kết' (Người xem)."
        )

    # Tự nhận diện định dạng từ chữ ký nhị phân
    if raw_bytes.startswith(b"%PDF"):
        ext = ".pdf"
    elif raw_bytes.startswith(b"PK\x03\x04"):
        ext = ".docx"
    else:
        ext = ".txt"

    return raw_bytes, ext


def add_source_to_session(name: str, ext: str, raw_bytes: bytes) -> bool:
    """Thêm một tài liệu vào kho nguồn của phiên hiện tại (tránh trùng tên). Trả về True nếu thêm mới."""
    existing_names = {s["name"] for s in st.session_state.sources}
    if name in existing_names:
        return False

    text_val = None
    total_pages = None
    default_end = None
    if ext == ".docx":
        text_val = extract_docx_text(raw_bytes)
    elif ext == ".txt":
        text_val = raw_bytes.decode("utf-8", errors="ignore")
    elif ext == ".pdf":
        try:
            total_pages = get_pdf_page_count(raw_bytes)
            default_end = min(total_pages, 15)
        except Exception:
            total_pages = 1
            default_end = 1

    st.session_state.sources.append(
        {
            "name": name,
            "ext": ext,
            "bytes": raw_bytes,
            "text": text_val,
            "size_mb": round(len(raw_bytes) / (1024 * 1024), 2),
            "total_pages": total_pages,
            "start_page": 1,
            "end_page": default_end,
            "selected": True,
        }
    )
    return True


# ---------------- HÀM VẼ HÌNH BẰNG PYTHON (MATPLOTLIB) ----------------
def render_figure_from_code(code: str) -> tuple[bytes | None, str]:
    if not code or not code.strip():
        return None, ""
    try:
        plt.close("all")
        with tempfile.NamedTemporaryFile(delete=False, suffix=".png") as tmp:
            out_path = tmp.name
        try:
            exec_globals = {
                "__builtins__": __builtins__,
                "plt": plt,
                "np": np,
                "patches": patches,
                "OUTPUT_PATH": out_path,
            }
            exec(code, exec_globals)
            plt.close("all")
            if os.path.exists(out_path) and os.path.getsize(out_path) > 0:
                with open(out_path, "rb") as f:
                    return f.read(), ""
            return None, "Mã Python chạy xong nhưng chưa lưu ảnh vào biến OUTPUT_PATH."
        finally:
            if os.path.exists(out_path):
                os.remove(out_path)
    except Exception as e:
        plt.close("all")
        return None, f"{type(e).__name__}: {e}"


def render_all_quiz_figures(quiz_data: dict) -> tuple[int, int]:
    ok_count = 0
    err_count = 0
    for section_key in ("mcq", "true_false", "short_answer", "essay"):
        for item in quiz_data.get(section_key, []):
            code = (item.get("figure_code") or "").strip()
            if code:
                png_bytes, err = render_figure_from_code(code)
                item["_figure_png"] = png_bytes
                item["_figure_error"] = err
                if png_bytes:
                    ok_count += 1
                else:
                    err_count += 1
            else:
                item["_figure_png"] = None
                item["_figure_error"] = ""
    return ok_count, err_count


# ---------------- HÀM TẠO PROMPT ----------------
def build_generation_prompt(
    topic_focus: str,
    n_mcq: int,
    n_tf: int,
    n_short: int,
    n_essay: int,
    levels: list[str],
    strict_grounding: bool,
    enable_figures: bool,
    extra_instructions: str,
) -> str:
    grounding_rule = (
        "CHẾ ĐỘ BÁM SÁT NGUỒN (BẮT BUỘC): Chỉ sử dụng kiến thức, định nghĩa, định lý, công thức và ví dụ có trong các tài liệu nguồn được cung cấp. KHÔNG tự ý đưa vào kiến thức ngoài chương trình hoặc ngoài tài liệu."
        if strict_grounding
        else "Sử dụng tài liệu nguồn làm trọng tâm chính, có thể mở rộng thêm bài tập tương tự cùng cấp độ."
    )

    levels_str = ", ".join(levels) if levels else "Nhận biết, Thông hiểu, Vận dụng"
    topic_str = topic_focus.strip() if topic_focus.strip() else "Toàn bộ nội dung trong các trang tài liệu đã chọn"
    extra_str = extra_instructions.strip() if extra_instructions.strip() else "Không có yêu cầu bổ sung."

    if enable_figures:
        figure_rule = """5. TỰ ĐỘNG VẼ HÌNH MINH HỌA BẰNG PYTHON (MATPLOTLIB):
   - Với MỌI câu hỏi có liên quan đến hình học (tam giác, đường tròn, tứ giác, góc, đường cao, hình không gian...), hệ trục tọa độ Oxy, đồ thị hàm số, miền nghiệm bất phương trình, trục số, biểu đồ thống kê: HÃY viết mã Python matplotlib hoàn chỉnh vào trường "figure_code" để vẽ hình minh họa chính xác, sắc nét.
   - Với câu hỏi đại số thuần túy hoặc lý thuyết không cần hình vẽ: để "figure_code": "".
   - Quy tắc bắt buộc cho mã Python trong "figure_code":
     + Các biến đã được nạp sẵn: `plt` (matplotlib.pyplot), `np` (numpy), `patches` (matplotlib.patches), và đường dẫn lưu ảnh `OUTPUT_PATH`.
     + PHẢI kết thúc bằng 2 dòng:
       `plt.savefig(OUTPUT_PATH, dpi=300, bbox_inches='tight', pad_inches=0.12, facecolor='white')`
       `plt.close()`
     + Với hình học phẳng/không gian: luôn dùng `ax.set_aspect('equal')`, tắt khung trục `ax.axis('off')`, nét vẽ màu đen rõ (`color='black', linewidth=1.5`), dùng nét đứt `linestyle='--'` cho đường phụ/cạnh khuất, vẽ ký hiệu góc vuông nếu có vuông góc, đặt tên điểm ($A, B, C, O...$) lệch nhẹ ra ngoài để KHÔNG đè lên cạnh.
     + Với đồ thị hàm số / hệ trục Oxy: vẽ mũi tên hai trục $Ox, Oy$, ghi nhãn $O, x, y$, đánh dấu các tọa độ quan trọng rõ ràng.
     + Đặt "figure_width_inches" khoảng 2.6 đến 3.6 tùy độ rộng hình, và "figure_caption" ngắn gọn (hoặc để trống "")."""
    else:
        figure_rule = """5. HÌNH VẼ MINH HỌA:
   - Hiện đang tắt chế độ tự vẽ hình. Luôn đặt "figure_code": "", "figure_caption": "", "figure_width_inches": 3.0 cho mọi câu hỏi."""

    return f"""Bạn là chuyên gia biên soạn đề thi và giáo viên toán học/khoa học giàu kinh nghiệm.
Hãy đọc kỹ toàn bộ các tài liệu nguồn (sách giáo khoa, chuyên đề, bài giảng) được đính kèm và tạo một bộ bài tập hoàn chỉnh theo đúng yêu cầu sau:

1. PHẠM VI KIẾN THỨC:
   - {topic_str}
   - {grounding_rule}

2. CẤU TRÚC SỐ LƯỢNG CÂU HỎI:
   - Trắc nghiệm 4 lựa chọn (mcq): {n_mcq} câu
   - Trắc nghiệm Đúng/Sai gồm 4 ý a, b, c, d (true_false): {n_tf} câu
   - Trả lời ngắn (short_answer): {n_short} câu
   - Tự luận (essay): {n_essay} câu

3. MỨC ĐỘ NHẬN THỨC PHÂN BỔ:
   - Phân bổ hợp lý theo các mức độ: {levels_str}. Ghi rõ mức độ cho từng câu.

4. YÊU CẦU BỔ SUNG TỪ GIÁO VIÊN:
   - {extra_str}

{figure_rule}

6. QUY ƯỚC CÔNG THỨC TOÁN HỌC (CHUẨN MATHTYPE TOGGLE TEX):
   - Mọi công thức toán học trong dòng đều đặt trong cặp dấu $...$ (ví dụ: Tìm $x$ biết $2x^2 - 5x + 3 = 0$).
   - Công thức độc lập đặt trong cặp dấu $$...$$.
   - Chỉ dùng các lệnh LaTeX chuẩn MathType hỗ trợ tốt: \\dfrac, \\frac, \\sqrt, \\sqrt[n], \\begin{{cases}}...\\end{{cases}}, \\widehat, \\angle, \\overline, \\overrightarrow, \\triangle, \\perp, \\parallel, ^\\circ, \\cdot, \\times, \\le, \\ge, \\ne, \\approx, \\pm, \\Leftrightarrow, \\Rightarrow, \\in, \\notin, \\mathbb{{R}}, \\mathbb{{Z}}, \\mathbb{{N}}.
   - Không viết câu tiếng Việt dài bên trong cặp dấu $...$.
   - Kiểm tra kỹ tính toán để đảm bảo đáp án và hình vẽ khớp nhau 100%.

7. ĐỊNH DẠNG ĐẦU RA (CHỈ TRẢ VỀ JSON HỢP LỆ):
Trả về duy nhất 1 đối tượng JSON theo đúng cấu trúc sau:
{{
  "title": "Tên bộ bài tập phù hợp với nội dung tài liệu",
  "subtitle": "Mô tả ngắn phạm vi kiến thức và đối tượng",
  "mcq": [
    {{
      "level": "Nhận biết | Thông hiểu | Vận dụng | Vận dụng cao",
      "question": "Nội dung câu hỏi...",
      "figure_code": "",
      "figure_caption": "",
      "figure_width_inches": 3.0,
      "options": ["A. ...", "B. ...", "C. ...", "D. ..."],
      "answer": "A",
      "explanation": "Lời giải chi tiết...",
      "source_ref": "Tên tài liệu / mục / trang tham chiếu"
    }}
  ],
  "true_false": [
    {{
      "level": "Thông hiểu | Vận dụng",
      "question": "Đề dẫn câu hỏi...",
      "figure_code": "",
      "figure_caption": "",
      "figure_width_inches": 3.0,
      "statements": [
        {{"label": "a)", "text": "Mệnh đề a...", "is_true": true}},
        {{"label": "b)", "text": "Mệnh đề b...", "is_true": false}},
        {{"label": "c)", "text": "Mệnh đề c...", "is_true": true}},
        {{"label": "d)", "text": "Mệnh đề d...", "is_true": false}}
      ],
      "explanation": "Giải thích chi tiết cho từng ý a, b, c, d...",
      "source_ref": "Tên tài liệu / mục / trang tham chiếu"
    }}
  ],
  "short_answer": [
    {{
      "level": "Thông hiểu | Vận dụng",
      "question": "Nội dung câu hỏi trả lời ngắn...",
      "figure_code": "",
      "figure_caption": "",
      "figure_width_inches": 3.0,
      "answer": "Kết quả ngắn gọn",
      "explanation": "Lời giải chi tiết...",
      "source_ref": "Tên tài liệu / mục / trang tham chiếu"
    }}
  ],
  "essay": [
    {{
      "level": "Vận dụng | Vận dụng cao",
      "question": "Nội dung bài tập tự luận...",
      "figure_code": "",
      "figure_caption": "",
      "figure_width_inches": 3.2,
      "solution": "Hướng dẫn giải chi tiết từng bước...",
      "source_ref": "Tên tài liệu / mục / trang tham chiếu"
    }}
  ]
}}
Nếu một loại câu hỏi có số lượng là 0, hãy trả về mảng rỗng [] cho khóa đó.
"""



@st.cache_data(ttl=600, show_spinner=False)
def fetch_available_gemini_models(api_key: str) -> list[str]:
    """Lấy danh sách các mô hình Gemini đang hoạt động hỗ trợ generateContent từ API Key của người dùng."""
    if not api_key or not api_key.strip():
        return []
    try:
        client = genai.Client(api_key=api_key.strip())
        models = []
        for m in client.models.list():
            name = getattr(m, "name", "") or ""
            if name.startswith("models/"):
                name = name[len("models/"):]
            supported = getattr(m, "supported_actions", None) or getattr(m, "supported_generation_methods", None) or []
            supported_str = " ".join(str(x).lower() for x in supported)
            # Chỉ lấy các mô hình gemini hỗ trợ tạo nội dung văn bản/đa phương thức
            if "gemini" in name.lower() and not any(
                skip in name.lower() for skip in ("embedding", "imagen", "image", "veo", "aqa", "tts", "audio", "robotics", "computer-use", "live")
            ):
                if not supported or "generatecontent" in supported_str:
                    models.append(name)
        # Ưu tiên đưa các bản flash/pro mới nhất lên đầu
        def sort_key(n: str):
            nl = n.lower()
            is_flash = 0 if "flash" in nl else 1
            is_latest = 0 if ("3." in nl or "3-" in nl) else (1 if "2.5" in nl else 2)
            is_exp = 1 if ("exp" in nl or "preview" in nl) else 0
            return (is_latest, is_flash, is_exp, nl)
        return sorted(set(models), key=sort_key)
    except Exception:
        return []


def generate_exercises_from_sources(
    api_key: str,
    model_name: str,
    selected_sources: list[dict],
    prompt: str,
    auto_fallback: bool = True,
    fallback_candidates: list[str] | None = None,
    status_box=None,
) -> tuple[dict, str]:
    """Gửi tài liệu (đã cắt đúng khoảng trang PDF) lên Gemini kèm cơ chế tự thử lại khi gặp lỗi 503/429."""
    client = genai.Client(api_key=api_key)
    contents = []
    uploaded_gemini_files = []

    try:
        for src in selected_sources:
            ext = src["ext"]
            if ext == ".pdf":
                start_p = src.get("start_page", 1)
                end_p = src.get("end_page", src.get("total_pages", 1))
                total_p = src.get("total_pages", 1)

                if status_box:
                    status_box.write(f"✂️ Đang tách trang **{start_p} – {end_p}** (trên tổng {total_p} trang) của `{src['name']}`...")

                trimmed_bytes = slice_pdf_pages(src["bytes"], start_p, end_p)
                trimmed_mb = len(trimmed_bytes) / (1024 * 1024)

                if status_box:
                    status_box.write(f"☁️ Đang gửi phần đã cắt ({trimmed_mb:.2f} MB) lên Gemini...")

                with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
                    tmp.write(trimmed_bytes)
                    tmp_path = tmp.name
                try:
                    gfile = client.files.upload(
                        file=tmp_path,
                        config={"display_name": f"{src['name']} (trang {start_p}-{end_p})"},
                    )
                    uploaded_gemini_files.append(gfile)
                    contents.append(gfile)
                    contents.append(
                        f"(Lưu ý: File PDF ngay phía trên là các trang từ {start_p} đến {end_p} trích từ tài liệu '{src['name']}'.)"
                    )
                finally:
                    if os.path.exists(tmp_path):
                        os.remove(tmp_path)
            else:
                text_content = src.get("text") or ""
                contents.append(f"--- TÀI LIỆU NGUỒN: {src['name']} ---\n{text_content}\n--- HẾT TÀI LIỆU ---")

        contents.append(prompt)

        # Danh sách mô hình thử lần lượt nếu bật tự động chuyển dự phòng
        models_to_try = [model_name]
        if auto_fallback:
            candidates = fallback_candidates or []
            for cand in candidates:
                if cand and cand not in models_to_try:
                    models_to_try.append(cand)
                if len(models_to_try) >= 4:
                    break

        last_error = None
        for m_idx, current_model in enumerate(models_to_try):
            max_retries = 3
            for attempt in range(1, max_retries + 1):
                try:
                    if status_box:
                        status_box.write(f"🤖 Đang biên soạn bài tập với **{current_model}** (lần thử {attempt}/{max_retries})...")
                    response = client.models.generate_content(
                        model=current_model,
                        contents=contents,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            temperature=0.3,
                        ),
                    )
                    return json.loads(response.text), current_model
                except Exception as e:
                    last_error = e
                    err_str = str(e)
                    is_not_found = any(code in err_str for code in ("404", "NOT_FOUND", "no longer available"))
                    if is_not_found:
                        if status_box:
                            status_box.write(f"⚠️ Mô hình `{current_model}` không khả dụng với tài khoản này (404). Chuyển ngay sang mô hình khác...")
                        break
                    is_transient = any(code in err_str for code in ("503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED", "overloaded"))
                    if is_transient and attempt < max_retries:
                        wait_sec = attempt * 4
                        if status_box:
                            status_box.write(f"⏳ Máy chủ `{current_model}` đang bận (lỗi tạm thời). Tự động thử lại sau {wait_sec} giây...")
                        time.sleep(wait_sec)
                    else:
                        break

            if m_idx < len(models_to_try) - 1 and status_box:
                status_box.write(f"🔀 `{current_model}` vẫn đang quá tải. Đang tự động chuyển sang mô hình dự phòng **{models_to_try[m_idx + 1]}**...")

        raise last_error
    finally:
        for gfile in uploaded_gemini_files:
            try:
                client.files.delete(name=gfile.name)
            except Exception:
                pass


# ---------------- HÀM XUẤT FILE WORD (.DOCX) CHUẨN MATHTYPE + CHÈN HÌNH ----------------
def set_table_border_none(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = OxmlElement(f"w:{border_name}")
        border.set(qn("w:val"), "none")
        borders.append(border)
    tblPr.append(borders)


def add_formatted_run(p, text: str, font_size: int = 12, bold: bool = False, italic: bool = False):
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.name = "Times New Roman"
    run.font.size = Pt(font_size)
    return run


def embed_question_figure(doc: Document, item: dict, font_size: int = 12):
    img_bytes = item.get("_figure_png")
    if not img_bytes:
        return
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(3)
    p_img.paragraph_format.space_after = Pt(3)
    try:
        width_in = float(item.get("figure_width_inches") or 3.0)
    except (TypeError, ValueError):
        width_in = 3.0
    width_in = max(1.8, min(5.5, width_in))
    p_img.add_run().add_picture(io.BytesIO(img_bytes), width=Inches(width_in))

    caption = (item.get("figure_caption") or "").strip()
    if caption:
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_after = Pt(4)
        add_formatted_run(p_cap, caption, font_size - 1, italic=True)


def build_quiz_docx(quiz_data: dict, include_solutions: bool = True, font_size: int = 12) -> bytes:
    doc = Document()

    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(font_size)
    style.paragraph_format.line_spacing = 1.15
    style.paragraph_format.space_after = Pt(4)
    rFonts = style.element.rPr.rFonts
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:cs"), "Times New Roman")

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_formatted_run(p_title, quiz_data.get("title", "BÀI TẬP ÔN TẬP").upper(), font_size + 3, bold=True)

    subtitle = quiz_data.get("subtitle", "").strip()
    if subtitle:
        p_sub = doc.add_paragraph()
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_formatted_run(p_sub, subtitle, font_size, italic=True)

    mcq_list = quiz_data.get("mcq", [])
    tf_list = quiz_data.get("true_false", [])
    short_list = quiz_data.get("short_answer", [])
    essay_list = quiz_data.get("essay", [])

    part_num = 1

    if mcq_list:
        p_sec = doc.add_paragraph()
        p_sec.paragraph_format.space_before = Pt(8)
        add_formatted_run(p_sec, f"PHẦN {part_num}. TRẮC NGHIỆM NHIỀU LỰA CHỌN", font_size + 1, bold=True)
        part_num += 1

        for i, item in enumerate(mcq_list, 1):
            p = doc.add_paragraph()
            add_formatted_run(p, f"Câu {i}. ", font_size, bold=True)
            add_formatted_run(p, f"[{item.get('level', '')}] ", font_size, italic=True)
            add_formatted_run(p, item.get("question", ""), font_size)

            embed_question_figure(doc, item, font_size)

            options = item.get("options", [])
            if options:
                max_len = max(len(opt) for opt in options)
                cols = 4 if max_len <= 18 else (2 if max_len <= 45 else 1)
                rows_needed = (len(options) + cols - 1) // cols
                table = doc.add_table(rows=rows_needed, cols=cols)
                set_table_border_none(table)
                for idx, opt in enumerate(options):
                    cell_p = table.cell(idx // cols, idx % cols).paragraphs[0]
                    cell_p.paragraph_format.space_after = Pt(2)
                    add_formatted_run(cell_p, opt, font_size)

    if tf_list:
        p_sec = doc.add_paragraph()
        p_sec.paragraph_format.space_before = Pt(8)
        add_formatted_run(p_sec, f"PHẦN {part_num}. TRẮC NGHIỆM ĐÚNG / SAI", font_size + 1, bold=True)
        part_num += 1

        for i, item in enumerate(tf_list, 1):
            p = doc.add_paragraph()
            add_formatted_run(p, f"Câu {i}. ", font_size, bold=True)
            add_formatted_run(p, f"[{item.get('level', '')}] ", font_size, italic=True)
            add_formatted_run(p, item.get("question", ""), font_size)

            embed_question_figure(doc, item, font_size)

            for st_item in item.get("statements", []):
                p_st = doc.add_paragraph()
                p_st.paragraph_format.left_indent = Cm(0.6)
                p_st.paragraph_format.space_after = Pt(2)
                add_formatted_run(p_st, f"{st_item.get('label', '')} ", font_size, bold=True)
                add_formatted_run(p_st, st_item.get("text", ""), font_size)

    if short_list:
        p_sec = doc.add_paragraph()
        p_sec.paragraph_format.space_before = Pt(8)
        add_formatted_run(p_sec, f"PHẦN {part_num}. TRẢ LỜI NGẮN", font_size + 1, bold=True)
        part_num += 1

        for i, item in enumerate(short_list, 1):
            p = doc.add_paragraph()
            add_formatted_run(p, f"Câu {i}. ", font_size, bold=True)
            add_formatted_run(p, f"[{item.get('level', '')}] ", font_size, italic=True)
            add_formatted_run(p, item.get("question", ""), font_size)

            embed_question_figure(doc, item, font_size)

    if essay_list:
        p_sec = doc.add_paragraph()
        p_sec.paragraph_format.space_before = Pt(8)
        add_formatted_run(p_sec, f"PHẦN {part_num}. TỰ LUẬN", font_size + 1, bold=True)

        for i, item in enumerate(essay_list, 1):
            p = doc.add_paragraph()
            add_formatted_run(p, f"Bài {i}. ", font_size, bold=True)
            add_formatted_run(p, f"[{item.get('level', '')}] ", font_size, italic=True)
            add_formatted_run(p, item.get("question", ""), font_size)

            embed_question_figure(doc, item, font_size)

    if include_solutions:
        doc.add_page_break()
        p_ans_title = doc.add_paragraph()
        p_ans_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_formatted_run(p_ans_title, "ĐÁP ÁN VÀ HƯỚNG DẪN GIẢI CHI TIẾT", font_size + 2, bold=True)

        if mcq_list:
            p_s = doc.add_paragraph()
            p_s.paragraph_format.space_before = Pt(6)
            add_formatted_run(p_s, "I. Trắc nghiệm nhiều lựa chọn", font_size + 1, bold=True)
            for i, item in enumerate(mcq_list, 1):
                p = doc.add_paragraph()
                add_formatted_run(p, f"Câu {i}: Chọn {item.get('answer', '')}. ", font_size, bold=True)
                add_formatted_run(p, item.get("explanation", ""), font_size)
                if item.get("source_ref"):
                    add_formatted_run(p, f" (Nguồn: {item['source_ref']})", font_size - 1, italic=True)

        if tf_list:
            p_s = doc.add_paragraph()
            p_s.paragraph_format.space_before = Pt(6)
            add_formatted_run(p_s, "II. Trắc nghiệm Đúng / Sai", font_size + 1, bold=True)
            for i, item in enumerate(tf_list, 1):
                ans_summary = " | ".join(
                    f"{s.get('label', '')} {'Đúng' if s.get('is_true') else 'Sai'}"
                    for s in item.get("statements", [])
                )
                p = doc.add_paragraph()
                add_formatted_run(p, f"Câu {i}: {ans_summary}. ", font_size, bold=True)
                add_formatted_run(p, item.get("explanation", ""), font_size)
                if item.get("source_ref"):
                    add_formatted_run(p, f" (Nguồn: {item['source_ref']})", font_size - 1, italic=True)

        if short_list:
            p_s = doc.add_paragraph()
            p_s.paragraph_format.space_before = Pt(6)
            add_formatted_run(p_s, "III. Trả lời ngắn", font_size + 1, bold=True)
            for i, item in enumerate(short_list, 1):
                p = doc.add_paragraph()
                add_formatted_run(p, f"Câu {i}: Đáp số: {item.get('answer', '')}. ", font_size, bold=True)
                add_formatted_run(p, item.get("explanation", ""), font_size)
                if item.get("source_ref"):
                    add_formatted_run(p, f" (Nguồn: {item['source_ref']})", font_size - 1, italic=True)

        if essay_list:
            p_s = doc.add_paragraph()
            p_s.paragraph_format.space_before = Pt(6)
            add_formatted_run(p_s, "IV. Tự luận", font_size + 1, bold=True)
            for i, item in enumerate(essay_list, 1):
                p = doc.add_paragraph()
                add_formatted_run(p, f"Bài {i}: ", font_size, bold=True)
                add_formatted_run(p, item.get("solution", ""), font_size)
                if item.get("source_ref"):
                    add_formatted_run(p, f" (Nguồn: {item['source_ref']})", font_size - 1, italic=True)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ---------------- HIỂN THỊ & CHỈNH SỬA HÌNH VẼ TRÊN WEB ----------------
def render_figure_ui_block(item: dict, unique_key: str):
    if item.get("_figure_png"):
        st.image(
            item["_figure_png"],
            caption=item.get("figure_caption") or "Hình minh họa (vẽ tự động bằng Python 300 DPI)",
            width=360,
        )
    elif item.get("_figure_error"):
        st.warning(f"⚠️ Không thể tự vẽ hình cho câu này: {item['_figure_error']}")

    if (item.get("figure_code") or "").strip():
        with st.expander("🎨 Xem / Chỉnh sửa mã Python vẽ hình"):
            edited_code = st.text_area(
                "Mã Python (matplotlib):",
                value=item.get("figure_code", ""),
                height=180,
                key=f"code_{unique_key}",
            )
            if st.button("🔄 Vẽ lại hình này", key=f"rerun_{unique_key}"):
                item["figure_code"] = edited_code
                png_bytes, err = render_figure_from_code(edited_code)
                item["_figure_png"] = png_bytes
                item["_figure_error"] = err
                if png_bytes:
                    st.success("Đã cập nhật hình vẽ mới (file Word tải về cũng tự động cập nhật)!")
                else:
                    st.error(f"Lỗi khi vẽ lại: {err}")
                st.rerun()




# ---------------- HÀM HỎI ĐÁP TÀI LIỆU (CHAT AI GIỐNG NOTEBOOKLM) ----------------
def get_or_upload_cached_pdf(client: genai.Client, api_key: str, src: dict):
    """Cắt đúng khoảng trang PDF và cache file đã upload lên Gemini để các lượt chat sau phản hồi nhanh hơn."""
    start_p = src.get("start_page", 1)
    end_p = src.get("end_page", src.get("total_pages", 1))
    key_hash = hashlib.sha256(api_key.encode("utf-8")).hexdigest()[:12]
    cache_key = (key_hash, src["name"], len(src["bytes"]), start_p, end_p)

    cached = st.session_state.gemini_file_cache.get(cache_key)
    if cached is not None:
        return cached

    trimmed_bytes = slice_pdf_pages(src["bytes"], start_p, end_p)
    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
        tmp.write(trimmed_bytes)
        tmp_path = tmp.name
    try:
        gfile = client.files.upload(
            file=tmp_path,
            config={"display_name": f"{src['name']} (trang {start_p}-{end_p})"},
        )
        st.session_state.gemini_file_cache[cache_key] = gfile
        return gfile
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


def chat_with_sources(
    api_key: str,
    model_name: str,
    selected_sources: list[dict],
    chat_history: list[dict],
    user_question: str,
    strict_grounding: bool = True,
    auto_fallback: bool = True,
    fallback_candidates: list[str] | None = None,
) -> tuple[str, str]:
    """Trả lời câu hỏi người dùng dựa trên các tài liệu nguồn đang chọn và lịch sử hội thoại."""
    client = genai.Client(api_key=api_key)

    def build_contents(force_reupload: bool = False):
        if force_reupload:
            st.session_state.gemini_file_cache = {}
        parts = []
        for src in selected_sources:
            if src["ext"] == ".pdf":
                start_p = src.get("start_page", 1)
                end_p = src.get("end_page", src.get("total_pages", 1))
                gfile = get_or_upload_cached_pdf(client, api_key, src)
                parts.append(gfile)
                parts.append(
                    f"(Tài liệu PDF phía trên là các trang {start_p}–{end_p} trích từ '{src['name']}'.)"
                )
            else:
                text_content = src.get("text") or ""
                parts.append(f"--- TÀI LIỆU NGUỒN: {src['name']} ---\n{text_content}\n--- HẾT TÀI LIỆU ---")

        grounding_text = (
            "CHẾ ĐỘ BÁM SÁT TÀI LIỆU: Chỉ trả lời dựa trên thông tin có trong các tài liệu nguồn ở trên. "
            "Nếu tài liệu không đề cập đến thông tin được hỏi, hãy nói rõ là không thấy trong các trang tài liệu đã chọn. "
            "Luôn trích dẫn tên tài liệu / mục / trang tương ứng nếu thấy rõ."
            if strict_grounding
            else "Lấy tài liệu nguồn làm trọng tâm chính để trả lời, có thể giải thích mở rộng thêm kiến thức liên quan để người học hiểu sâu hơn."
        )

        history_lines = []
        for msg in chat_history[-10:]:
            role_label = "Người dùng" if msg["role"] == "user" else "Trợ lý AI"
            history_lines.append(f"{role_label}: {msg['content']}")
        history_block = "\n".join(history_lines) if history_lines else "(Chưa có lịch sử trước đó)"

        instruction = f"""Bạn là trợ lý học tập và giảng dạy thông minh (phong cách NotebookLM).
{grounding_text}

QUY ƯỚC TRÌNH BÀY:
- Trả lời rõ ràng, có cấu trúc (gạch đầu dòng hoặc các bước) bằng tiếng Việt.
- Mọi công thức toán học trong dòng đặt trong $...$, công thức độc lập đặt trong $$...$$ (chuẩn LaTeX / MathType).

LỊCH SỬ HỘI THOẠI GẦN ĐÂY:
{history_block}

CÂU HỎI MỚI CỦA NGƯỜI DÙNG:
{user_question}
"""
        parts.append(instruction)
        return parts

    models_to_try = [model_name]
    if auto_fallback:
        for cand in (fallback_candidates or []):
            if cand and cand not in models_to_try:
                models_to_try.append(cand)
            if len(models_to_try) >= 4:
                break

    contents = build_contents(force_reupload=False)
    last_error = None
    reuploaded = False

    for current_model in models_to_try:
        for attempt in range(1, 4):
            try:
                response = client.models.generate_content(
                    model=current_model,
                    contents=contents,
                    config=types.GenerateContentConfig(temperature=0.3),
                )
                return response.text, current_model
            except Exception as e:
                last_error = e
                err_str = str(e)
                if (not reuploaded) and any(k in err_str.lower() for k in ("file", "permission", "expired", "403")):
                    reuploaded = True
                    contents = build_contents(force_reupload=True)
                    continue
                if any(code in err_str for code in ("404", "NOT_FOUND", "no longer available")):
                    break
                if any(code in err_str for code in ("503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED", "overloaded")) and attempt < 3:
                    time.sleep(attempt * 3)
                else:
                    break

    raise last_error


def build_chat_docx(chat_messages: list[dict], source_names: list[str], font_size: int = 12) -> bytes:
    """Xuất toàn bộ lịch sử hỏi đáp ra file Word (.docx) chuẩn Times New Roman & MathType LaTeX."""
    doc = Document()
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(font_size)
    style.paragraph_format.line_spacing = 1.15
    style.paragraph_format.space_after = Pt(4)
    rFonts = style.element.rPr.rFonts
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:cs"), "Times New Roman")

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_formatted_run(p_title, "GHI CHÚ HỎI ĐÁP TÀI LIỆU", font_size + 3, bold=True)

    if source_names:
        p_src = doc.add_paragraph()
        p_src.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_formatted_run(p_src, "Tài liệu nguồn: " + ", ".join(source_names), font_size - 1, italic=True)

    for msg in chat_messages:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        if msg["role"] == "user":
            add_formatted_run(p, "Câu hỏi: ", font_size, bold=True)
            add_formatted_run(p, msg["content"], font_size)
        else:
            add_formatted_run(p, "Trả lời: ", font_size, bold=True)
            for line in msg["content"].splitlines():
                if line.strip():
                    p_line = doc.add_paragraph()
                    p_line.paragraph_format.space_after = Pt(2)
                    add_formatted_run(p_line, line, font_size)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()



def get_system_api_key() -> str:
    """Đọc GEMINI_API_KEY an toàn từ Streamlit Secrets hoặc biến môi trường (không báo lỗi khi chạy trên máy cá nhân)."""
    try:
        key = st.secrets.get("GEMINI_API_KEY", "")
        if key and str(key).strip():
            return str(key).strip()
    except Exception:
        pass
    return os.environ.get("GEMINI_API_KEY", "").strip()


# ---------------- GIAO DIỆN CHÍNH ----------------
st.title("📚 AI Tạo Bài Tập, Xem PDF & Tủ Sách (v10)")
st.caption("Tải sách giáo khoa / tài liệu (.pdf, .docx, .txt) → Chọn khoảng trang → Tạo bộ bài tập kèm hình vẽ Python hoặc Hỏi đáp trực tiếp với AI (phong cách NotebookLM).")

with st.sidebar:
    st.header("⚙️ Cấu hình AI")
    system_api_key = get_system_api_key()
    if system_api_key:
        st.success("🔑 Đã kết nối sẵn Gemini API Key của hệ thống.")
        with st.expander("Dùng API Key cá nhân (tùy chọn)"):
            custom_key = st.text_input(
                "Nhập Gemini API Key riêng (nếu muốn)",
                type="password",
                help="Để trống để dùng khóa mặc định của hệ thống.",
            ).strip()
        api_key = custom_key if custom_key else system_api_key
    else:
        api_key = st.text_input(
            "Gemini API Key",
            type="password",
            help="Lấy miễn phí tại aistudio.google.com/apikey",
        ).strip()
    detected_models = fetch_available_gemini_models(api_key) if api_key else []
    default_models = detected_models if detected_models else ["gemini-2.5-flash", "gemini-2.5-flash-lite"]
    if detected_models:
        st.caption(f"✅ Đã tự động phát hiện **{len(detected_models)}** mô hình khả dụng với API Key của bạn.")
    model_options = default_models + ["(Tự nhập tên mô hình khác...)"]
    selected_opt = st.selectbox(
        "Mô hình Gemini ưu tiên",
        model_options,
        index=0,
        help="Tự động cập nhật danh sách mô hình mới nhất mà API Key của bạn được phép dùng.",
    )
    if selected_opt == "(Tự nhập tên mô hình khác...)":
        model_name = st.text_input("Nhập tên mô hình", value="gemini-2.5-flash").strip()
    else:
        model_name = selected_opt
    auto_fallback = st.checkbox(
        "Tự động thử lại & đổi mô hình khi lỗi 503",
        value=True,
        help="Nếu máy chủ bị quá tải tạm thời (503), ứng dụng sẽ tự chờ vài giây rồi thử lại và chuyển sang mô hình dự phòng.",
    )
    font_size = st.selectbox("Cỡ chữ xuất Word", [12, 13, 14], index=0)

    st.markdown("---")
    st.header("📁 Kho Tài Liệu Nguồn")
    src_tab_lib, src_tab_link, src_tab_up = st.tabs(["📚 Tủ sách", "🔗 Link Drive", "📤 Tải file"])

    with src_tab_lib:
        library_books = load_library_books()
        if library_books:
            present_cats = []
            for c in LIBRARY_CATEGORIES:
                if any(b["category"] == c for b in library_books):
                    present_cats.append(c)
            extra_cats = sorted({b["category"] for b in library_books if b["category"] not in LIBRARY_CATEGORIES})
            all_cats = present_cats + extra_cats
            cat_options = ["Tất cả danh mục"] + all_cats

            chosen_cat = st.selectbox(
                "Chọn nhóm / lớp:",
                cat_options,
                key="library_cat_select",
            )

            if chosen_cat == "Tất cả danh mục":
                filtered_books = library_books
            else:
                filtered_books = [b for b in library_books if b["category"] == chosen_cat]

            if filtered_books:
                st.caption(f"Có **{len(filtered_books)}** đầu sách trong *{chosen_cat}*.")
                book_names = [b["name"] for b in filtered_books]
                chosen_book_name = st.selectbox(
                    "Chọn sách giáo khoa có sẵn:",
                    book_names,
                    key=f"library_book_select_{chosen_cat}",
                )
                chosen_book = next(b for b in filtered_books if b["name"] == chosen_book_name)
                if st.button("📥 Mở sách này", use_container_width=True, key="btn_load_lib_book"):
                    with st.spinner(f"Đang tải '{chosen_book_name}' từ Google Drive..."):
                        try:
                            raw_bytes, ext = download_source_from_url(chosen_book["url"])
                            display_name = chosen_book_name if chosen_book_name.lower().endswith(ext) else f"{chosen_book_name}{ext}"
                            added = add_source_to_session(display_name, ext, raw_bytes)
                            if added:
                                st.success(f"Đã mở sách: {chosen_book_name}")
                                st.rerun()
                            else:
                                st.info("Sách này đã có trong danh sách nguồn bên dưới.")
                        except Exception as e:
                            st.error(f"Lỗi khi mở sách: {e}")
            else:
                st.info(f"Chưa có sách nào trong mục **{chosen_cat}**.")
        else:
            st.info("Chưa có file `books.json` hoặc danh sách đang trống. Hãy thêm sách vào file `books.json` trên GitHub.")

    with src_tab_link:
        gdrive_url = st.text_input(
            "Dán link chia sẻ Google Drive (công khai):",
            placeholder="https://drive.google.com/file/d/.../view",
            key="input_gdrive_url",
        )
        custom_doc_name = st.text_input(
            "Đặt tên gợi nhớ (tùy chọn):",
            placeholder="Ví dụ: Chuyên đề Hình học 9",
            key="input_gdrive_name",
        )
        if st.button("📥 Tải từ link", use_container_width=True, key="btn_load_gdrive_link"):
            if not gdrive_url.strip():
                st.warning("Vui lòng dán đường link Google Drive trước.")
            else:
                with st.spinner("Đang tải tài liệu từ link..."):
                    try:
                        raw_bytes, ext = download_source_from_url(gdrive_url.strip())
                        fid = extract_gdrive_file_id(gdrive_url.strip()) or "tai_lieu"
                        base_label = custom_doc_name.strip() if custom_doc_name.strip() else f"GoogleDrive_{fid[:8]}"
                        display_name = base_label if base_label.lower().endswith(ext) else f"{base_label}{ext}"
                        added = add_source_to_session(display_name, ext, raw_bytes)
                        if added:
                            st.success(f"Đã tải xong: {display_name}")
                            st.rerun()
                        else:
                            st.info("Tài liệu này đã có trong danh sách nguồn bên dưới.")
                    except Exception as e:
                        st.error(f"Lỗi tải link: {e}")

    with src_tab_up:
        uploaded_files = st.file_uploader(
            "Tải sách / tài liệu từ máy tính",
            type=["pdf", "docx", "txt"],
            accept_multiple_files=True,
        )
        if uploaded_files:
            for uf in uploaded_files:
                raw_bytes = uf.read()
                ext = os.path.splitext(uf.name)[1].lower()
                add_source_to_session(uf.name, ext, raw_bytes)

    if st.session_state.pending_page_update is not None:
        upd_idx, upd_name, upd_field, upd_val = st.session_state.pending_page_update
        st.session_state.pending_page_update = None
        if 0 <= upd_idx < len(st.session_state.sources):
            target_src = st.session_state.sources[upd_idx]
            if target_src["name"] == upd_name and target_src.get("total_pages"):
                total_p_u = target_src["total_pages"]
                upd_val = max(1, min(int(upd_val), total_p_u))
                s_key = f"start_p_{upd_idx}_{upd_name}"
                e_key = f"end_p_{upd_idx}_{upd_name}"
                cur_s = int(target_src.get("start_page", 1))
                cur_e = int(target_src.get("end_page", total_p_u))
                if upd_field == "start":
                    new_s = upd_val
                    new_e = max(new_s, cur_e)
                else:
                    new_e = upd_val
                    new_s = min(cur_s, new_e)
                target_src["start_page"] = new_s
                target_src["end_page"] = new_e
                st.session_state[s_key] = new_s
                st.session_state[e_key] = new_e

    if st.session_state.sources:
        st.markdown("**Chọn nguồn & khoảng trang PDF:**")
        for idx, src in enumerate(st.session_state.sources):
            label = f"{src['name']} ({src['size_mb']} MB"
            if src["ext"] == ".pdf" and src["total_pages"]:
                label += f" • {src['total_pages']} trang)"
            else:
                label += ")"

            src["selected"] = st.checkbox(
                label,
                value=src["selected"],
                key=f"src_chk_{idx}_{src['name']}",
            )

            # Hiển thị ô chọn khoảng trang ngay dưới mỗi file PDF được chọn
            if src["selected"] and src["ext"] == ".pdf" and src["total_pages"]:
                total_p = src["total_pages"]
                c_p1, c_p2 = st.columns(2)
                with c_p1:
                    s_p = st.number_input(
                        "Từ trang",
                        min_value=1,
                        max_value=total_p,
                        value=min(src.get("start_page", 1), total_p),
                        step=1,
                        key=f"start_p_{idx}_{src['name']}",
                    )
                with c_p2:
                    e_p = st.number_input(
                        "Đến trang",
                        min_value=int(s_p),
                        max_value=total_p,
                        value=max(int(s_p), min(src.get("end_page", total_p), total_p)),
                        step=1,
                        key=f"end_p_{idx}_{src['name']}",
                    )
                src["start_page"] = int(s_p)
                src["end_page"] = int(e_p)
                num_selected = int(e_p) - int(s_p) + 1
                if num_selected > 35:
                    st.warning(f"⚠️ Đang chọn {num_selected} trang. Nên chọn ≤ 30 trang để chạy nhanh và tránh quá tải.")
                else:
                    st.caption(f"✂️ Tự động cắt gửi **{num_selected} trang** (trang {s_p}–{e_p}).")

        if st.button("🗑️ Xóa toàn bộ nguồn", use_container_width=True):
            st.session_state.sources = []
            st.session_state.gemini_file_cache = {}
            st.rerun()
    else:
        st.info("Chưa có tài liệu nào. Hãy tải lên ít nhất 1 file PDF, DOCX hoặc TXT.")

    st.markdown("---")
    st.markdown(
        "**Mẹo MathType trong Word:**\n"
        "Mở file `.docx` → nhấn `Ctrl + A` → nhấn `Alt + \\` (Toggle TeX) để chuyển toàn bộ mã `$ ... $` thành công thức MathType."
    )

main_tab_quiz, main_tab_preview, main_tab_chat = st.tabs([
    "📝 Tạo Bộ Bài Tập & Xuất Word",
    "👁️ Xem trước PDF & Chọn trang",
    "💬 Hỏi Đáp Tài Liệu (Chat AI)",
])

with main_tab_quiz:
    # KHU VỰC THIẾT LẬP BÀI TẬP

    st.subheader("1️⃣ Thiết lập ma trận bài tập")
    col1, col2 = st.columns([2, 1])

    with col1:
        topic_focus = st.text_input(
            "Phạm vi kiến thức / Tên bài cụ thể (để trống nếu lấy toàn bộ các trang đã chọn)",
            placeholder="Ví dụ: Bài 2: Tập hợp số tự nhiên — chỉ tập trung vào phép tính và thứ tự",
        )
        extra_instructions = st.text_area(
            "Yêu cầu bổ sung cho AI (tùy chọn)",
            placeholder="Ví dụ: Tạo thêm 1 bài toán thực tế có hình vẽ minh họa, lời giải trình bày ngắn gọn dễ hiểu cho học sinh lớp 6...",
            height=95,
        )

    with col2:
        levels = st.multiselect(
            "Mức độ nhận thức",
            ["Nhận biết", "Thông hiểu", "Vận dụng", "Vận dụng cao"],
            default=["Nhận biết", "Thông hiểu", "Vận dụng"],
        )
        strict_grounding = st.checkbox(
            "Bám sát 100% tài liệu nguồn (như NotebookLM)",
            value=True,
            help="AI chỉ dùng định nghĩa, công thức, dạng bài có trong các trang bạn chọn.",
        )
        enable_figures = st.checkbox(
            "🎨 Tự vẽ hình minh họa bằng Python (matplotlib)",
            value=True,
            help="AI tự sinh mã Python vẽ hình học, đồ thị hàm số, biểu đồ rồi chèn thẳng vào file Word.",
        )

    c_q1, c_q2, c_q3, c_q4 = st.columns(4)
    with c_q1:
        n_mcq = st.number_input("Trắc nghiệm 4 lựa chọn", min_value=0, max_value=30, value=5, step=1)
    with c_q2:
        n_tf = st.number_input("Trắc nghiệm Đúng/Sai", min_value=0, max_value=10, value=2, step=1)
    with c_q3:
        n_short = st.number_input("Trả lời ngắn", min_value=0, max_value=15, value=2, step=1)
    with c_q4:
        n_essay = st.number_input("Tự luận", min_value=0, max_value=10, value=2, step=1)

    total_q = n_mcq + n_tf + n_short + n_essay

    if st.button("✨ Tạo bộ bài tập ngay", type="primary", use_container_width=True):
        selected_sources = [s for s in st.session_state.sources if s["selected"]]
        if not api_key:
            st.error("Vui lòng nhập **Gemini API Key** ở thanh bên trái.")
        elif not selected_sources:
            st.error("Vui lòng tải lên và tích chọn ít nhất **1 tài liệu nguồn**.")
        elif total_q == 0:
            st.error("Vui lòng chọn số lượng ít nhất **1 câu hỏi**.")
        else:
            prompt = build_generation_prompt(
                topic_focus=topic_focus,
                n_mcq=n_mcq,
                n_tf=n_tf,
                n_short=n_short,
                n_essay=n_essay,
                levels=levels,
                strict_grounding=strict_grounding,
                enable_figures=enable_figures,
                extra_instructions=extra_instructions,
            )
            with st.status(f"Đang xử lý {len(selected_sources)} tài liệu và biên soạn {total_q} câu hỏi...", expanded=True) as status_box:
                try:
                    quiz_data, used_model = generate_exercises_from_sources(
                        api_key=api_key,
                        model_name=model_name,
                        selected_sources=selected_sources,
                        prompt=prompt,
                        auto_fallback=auto_fallback,
                        fallback_candidates=default_models,
                        status_box=status_box,
                    )
                    status_box.write("🎨 Đang chạy Python để vẽ các hình minh họa (nếu có)...")
                    ok_figs, err_figs = render_all_quiz_figures(quiz_data)
                    st.session_state.quiz_data = quiz_data
                    st.session_state.user_answers = {}
                    st.session_state.checked_quiz = False

                    summary_msg = f"Hoàn tất với mô hình **{used_model}**!"
                    if ok_figs > 0:
                        summary_msg += f" Đã vẽ **{ok_figs}** hình minh họa (300 DPI)."
                    if err_figs > 0:
                        summary_msg += f" ({err_figs} hình cần kiểm tra lại mã Python)."
                    status_box.update(label=f"✅ {summary_msg}", state="complete", expanded=False)
                    st.success(f"✅ {summary_msg}")
                except Exception as e:
                    status_box.update(label="❌ Tạo bài tập thất bại", state="error", expanded=True)
                    st.error(f"Đã xảy ra lỗi khi tạo bài tập: {e}")

    # ---------------- HIỂN THỊ KẾT QUẢ & XUẤT FILE ----------------
    if st.session_state.quiz_data:
        qd = st.session_state.quiz_data
        st.markdown("---")
        st.subheader(f"2️⃣ {qd.get('title', 'Bộ bài tập đã tạo')}")
        if qd.get("subtitle"):
            st.caption(qd["subtitle"])

        dcol1, dcol2 = st.columns(2)
        docx_full = build_quiz_docx(qd, include_solutions=True, font_size=font_size)
        docx_exam_only = build_quiz_docx(qd, include_solutions=False, font_size=font_size)

        with dcol1:
            st.download_button(
                "📥 Tải Word (.docx) — Đề bài + Hình vẽ + Lời giải",
                data=docx_full,
                file_name="Bai_tap_kem_hinh_va_loi_giai_MathType.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                use_container_width=True,
            )
        with dcol2:
            st.download_button(
                "📄 Tải Word (.docx) — Chỉ Đề bài + Hình vẽ (để in)",
                data=docx_exam_only,
                file_name="De_bai_tap_kem_hinh_MathType.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )

        tab_view, tab_interactive = st.tabs(["📖 Xem đề, Hình vẽ & Lời giải", "🎯 Làm bài trắc nghiệm trực tuyến"])

        with tab_view:
            if qd.get("mcq"):
                st.markdown("### Phần I. Trắc nghiệm nhiều lựa chọn")
                for i, item in enumerate(qd["mcq"], 1):
                    st.markdown(f"**Câu {i}.** *[{item.get('level', '')}]* {item.get('question', '')}")
                    render_figure_ui_block(item, f"mcq_{i}")
                    for opt in item.get("options", []):
                        st.markdown(f"- {opt}")
                    with st.expander(f"Xem đáp án & lời giải Câu {i}"):
                        st.markdown(f"**Đáp án đúng:** `{item.get('answer', '')}`")
                        st.markdown(item.get("explanation", ""))
                        if item.get("source_ref"):
                            st.caption(f"📌 Nguồn tham chiếu: {item['source_ref']}")

            if qd.get("true_false"):
                st.markdown("### Phần II. Trắc nghiệm Đúng / Sai")
                for i, item in enumerate(qd["true_false"], 1):
                    st.markdown(f"**Câu {i}.** *[{item.get('level', '')}]* {item.get('question', '')}")
                    render_figure_ui_block(item, f"tf_{i}")
                    for s in item.get("statements", []):
                        st.markdown(f"- **{s.get('label', '')}** {s.get('text', '')}")
                    with st.expander(f"Xem đáp án & giải thích Câu {i}"):
                        for s in item.get("statements", []):
                            badge = "✅ Đúng" if s.get("is_true") else "❌ Sai"
                            st.markdown(f"- **{s.get('label', '')}** {badge}")
                        st.markdown(item.get("explanation", ""))
                        if item.get("source_ref"):
                            st.caption(f"📌 Nguồn tham chiếu: {item['source_ref']}")

            if qd.get("short_answer"):
                st.markdown("### Phần III. Trả lời ngắn")
                for i, item in enumerate(qd["short_answer"], 1):
                    st.markdown(f"**Câu {i}.** *[{item.get('level', '')}]* {item.get('question', '')}")
                    render_figure_ui_block(item, f"short_{i}")
                    with st.expander(f"Xem đáp số & lời giải Câu {i}"):
                        st.markdown(f"**Đáp số:** {item.get('answer', '')}")
                        st.markdown(item.get("explanation", ""))
                        if item.get("source_ref"):
                            st.caption(f"📌 Nguồn tham chiếu: {item['source_ref']}")

            if qd.get("essay"):
                st.markdown("### Phần IV. Tự luận")
                for i, item in enumerate(qd["essay"], 1):
                    st.markdown(f"**Bài {i}.** *[{item.get('level', '')}]* {item.get('question', '')}")
                    render_figure_ui_block(item, f"essay_{i}")
                    with st.expander(f"Xem hướng dẫn giải Bài {i}"):
                        st.markdown(item.get("solution", ""))
                        if item.get("source_ref"):
                            st.caption(f"📌 Nguồn tham chiếu: {item['source_ref']}")

        with tab_interactive:
            mcq_items = qd.get("mcq", [])
            if not mcq_items:
                st.info("Bộ bài tập hiện tại không có câu trắc nghiệm 4 lựa chọn để chấm điểm tự động.")
            else:
                for i, item in enumerate(mcq_items, 1):
                    st.markdown(f"**Câu {i}.** {item.get('question', '')}")
                    if item.get("_figure_png"):
                        st.image(item["_figure_png"], width=320)
                    opts = item.get("options", [])
                    choice = st.radio(
                        f"Chọn đáp án Câu {i}:",
                        opts,
                        index=None,
                        key=f"quiz_mcq_{i}",
                        label_visibility="collapsed",
                    )
                    st.session_state.user_answers[i] = choice

                if st.button("✅ Nộp bài & Chấm điểm", type="primary"):
                    st.session_state.checked_quiz = True

                if st.session_state.checked_quiz:
                    correct_count = 0
                    for i, item in enumerate(mcq_items, 1):
                        chosen = st.session_state.user_answers.get(i)
                        ans_letter = str(item.get("answer", "")).strip().upper()[:1]
                        chosen_letter = chosen.strip().upper()[:1] if chosen else ""
                        if chosen_letter == ans_letter and ans_letter != "":
                            correct_count += 1
                            st.success(f"Câu {i}: Chính xác ({ans_letter})")
                        else:
                            st.error(f"Câu {i}: Chưa đúng (Bạn chọn: {chosen_letter or 'Chưa chọn'} | Đáp án đúng: {ans_letter})")
                    st.info(f"🏆 **Kết quả:** Bạn làm đúng **{correct_count}/{len(mcq_items)}** câu trắc nghiệm.")

with main_tab_preview:
    st.subheader("👁️ Xem trước toàn bộ nội dung PDF (Lăn chuột liền mạch)")
    pdf_sources = [
        (idx, s) for idx, s in enumerate(st.session_state.sources)
        if s["ext"] == ".pdf" and s.get("total_pages")
    ]

    if not HAS_PYPDFIUM2:
        st.error("Chưa cài thư viện `pypdfium2`. Hãy cập nhật file `requirements.txt` mới nhất (hoặc chạy `pip install pypdfium2 pillow`).")
    elif not pdf_sources:
        st.info("Chưa có file PDF nào trong Kho Tài Liệu Nguồn. Hãy chọn sách từ **Tủ sách**, dán **Link Drive** hoặc **Tải file** ở thanh bên trái.")
    else:
        pdf_labels = [f"{s['name']} ({s['total_pages']} trang)" for _, s in pdf_sources]
        sel_idx_in_list = st.selectbox(
            "Chọn file PDF muốn xem trước:",
            options=list(range(len(pdf_sources))),
            format_func=lambda i: pdf_labels[i],
            key="preview_pdf_selector",
        )
        src_idx, cur_pdf = pdf_sources[sel_idx_in_list]
        total_pages = cur_pdf["total_pages"]
        page_state_key = f"preview_page_num_{src_idx}_{cur_pdf['name']}"

        if page_state_key not in st.session_state:
            st.session_state[page_state_key] = min(cur_pdf.get("start_page", 1), total_pages)

        # Thanh tìm kiếm từ khóa & nhảy nhanh theo Mục lục
        t_col1, t_col2 = st.columns([3, 2])
        with t_col1:
            search_kw = st.text_input(
                "🔍 Tìm nhanh từ khóa trong sách (ví dụ: Bài 5, phân số, hình bình hành...):",
                placeholder="Nhập tên bài hoặc từ khóa rồi nhấn Enter...",
                key=f"search_kw_{src_idx}",
            )
            if search_kw.strip():
                matched = search_keyword_in_pdf(cur_pdf["bytes"], search_kw.strip())
                if matched:
                    st.caption(f"Tìm thấy ở **{len(matched)}** trang (bấm vào số trang để nhảy tới ngay):")
                    shown_matches = matched[:12]
                    btn_cols = st.columns(min(6, len(shown_matches)))
                    for m_i, p_hit in enumerate(shown_matches):
                        if btn_cols[m_i % len(btn_cols)].button(f"Trang {p_hit}", key=f"jump_hit_{src_idx}_{p_hit}", use_container_width=True):
                            st.session_state[page_state_key] = p_hit
                            st.rerun()
                    if len(matched) > 12:
                        st.caption(f"...và {len(matched) - 12} trang khác: {', '.join(map(str, matched[12:25]))}")
                else:
                    st.caption("Không tìm thấy từ khóa này (lưu ý: PDF dạng ảnh scan không có lớp chữ sẽ không tìm được bằng từ khóa, bạn hãy lăn chuột xem trực tiếp bên dưới).")

        with t_col2:
            outline_items = extract_pdf_outline(cur_pdf["bytes"])
            if outline_items:
                chosen_toc = st.selectbox(
                    "📑 Nhảy nhanh theo Mục lục PDF:",
                    options=["-- Chọn mục lục --"] + [label for label, _ in outline_items],
                    key=f"toc_sel_{src_idx}",
                )
                if chosen_toc != "-- Chọn mục lục --":
                    target_p = next(p for lbl, p in outline_items if lbl == chosen_toc)
                    if st.button(f"➡️ Mở trang {target_p}", key=f"btn_toc_go_{src_idx}", use_container_width=True):
                        st.session_state[page_state_key] = target_p
                        st.rerun()
            else:
                st.caption("📑 File PDF này không có mục lục tự động (bookmarks). Bạn có thể gõ số trang hoặc lăn chuột xem toàn bộ bên dưới.")

        st.markdown("---")

        cur_p = max(1, min(int(st.session_state[page_state_key]), total_pages))
        s_now = cur_pdf.get("start_page", 1)
        e_now = cur_pdf.get("end_page", total_pages)

        c_nav1, c_nav2, c_nav3 = st.columns([2.4, 1.4, 1.6])
        with c_nav1:
            view_mode = st.selectbox(
                "Chế độ xem",
                [
                    "📜 Cuộn 2 trang song song (Toàn bộ sách)",
                    "📜 Cuộn 1 trang (Toàn bộ sách)",
                    "🖼️ Xem từng trang (Nút bấm)",
                ],
                index=0,
                key=f"view_mode_v9_{src_idx}",
            )
        with c_nav2:
            input_p = st.number_input(
                "Nhảy tới trang",
                min_value=1,
                max_value=total_pages,
                value=cur_p,
                step=1,
                key=f"num_p_v9_{src_idx}",
            )
            if int(input_p) != cur_p:
                st.session_state[page_state_key] = int(input_p)
                st.rerun()
        with c_nav3:
            zoom_scale = st.selectbox(
                "Độ nét",
                [("Vừa (cuộn nhanh)", 1.15), ("Cao (rõ chữ nhỏ)", 1.65)],
                format_func=lambda x: x[0],
                key=f"zoom_scale_v9_{src_idx}",
            )[1]

        st.info(
            f"✂️ Khoảng đang chọn cho AI: **Trang {s_now} – {e_now}** ({e_now - s_now + 1} trang). "
            f"Đang nạp **toàn bộ {total_pages} trang** (từ trang {cur_p} đến trang {total_pages}) — lăn chuột thoải mái không bị ngắt quãng mỗi 20 trang."
        )

        # CHẾ ĐỘ CUỘN TOÀN BỘ CÁC TRANG CÒN LẠI (KHÔNG CẮT KHÚC 20 TRANG)
        if "Cuộn" in view_mode:
            all_pages_list = list(range(cur_p, total_pages + 1))

            scroll_box = st.container(height=860, border=True)
            with scroll_box:
                try:
                    if "2 trang" in view_mode:
                        for idx_pair in range(0, len(all_pages_list), 2):
                            p1 = all_pages_list[idx_pair]
                            p2 = all_pages_list[idx_pair + 1] if (idx_pair + 1) < len(all_pages_list) else None
                            col_l, col_r = st.columns(2)

                            with col_l:
                                h1, b1s, b1e = st.columns([1.4, 1.1, 1.1])
                                h1.markdown(f"**Trang {p1}** / {total_pages}")
                                if b1s.button("📍 Từ trang", key=f"v9_s_{src_idx}_{p1}", use_container_width=True):
                                    st.session_state.pending_page_update = (src_idx, cur_pdf["name"], "start", p1)
                                    st.rerun()
                                if b1e.button("🏁 Đến trang", key=f"v9_e_{src_idx}_{p1}", use_container_width=True):
                                    st.session_state.pending_page_update = (src_idx, cur_pdf["name"], "end", p1)
                                    st.rerun()
                                img1 = render_pdf_page_image(cur_pdf["bytes"], p1, scale=zoom_scale)
                                st.image(img1, use_container_width=True)

                            if p2 is not None:
                                with col_r:
                                    h2, b2s, b2e = st.columns([1.4, 1.1, 1.1])
                                    h2.markdown(f"**Trang {p2}** / {total_pages}")
                                    if b2s.button("📍 Từ trang", key=f"v9_s_{src_idx}_{p2}", use_container_width=True):
                                        st.session_state.pending_page_update = (src_idx, cur_pdf["name"], "start", p2)
                                        st.rerun()
                                    if b2e.button("🏁 Đến trang", key=f"v9_e_{src_idx}_{p2}", use_container_width=True):
                                        st.session_state.pending_page_update = (src_idx, cur_pdf["name"], "end", p2)
                                        st.rerun()
                                    img2 = render_pdf_page_image(cur_pdf["bytes"], p2, scale=zoom_scale)
                                    st.image(img2, use_container_width=True)
                            st.markdown("---")
                    else:
                        for p_num in all_pages_list:
                            c_left, c_mid, c_right = st.columns([0.6, 4.8, 0.6])
                            with c_mid:
                                h_p, b_s, b_e = st.columns([1.6, 1.2, 1.2])
                                h_p.markdown(f"#### Trang {p_num} / {total_pages}")
                                if b_s.button(f"📍 Đặt Từ trang {p_num}", key=f"v9_1s_{src_idx}_{p_num}", use_container_width=True):
                                    st.session_state.pending_page_update = (src_idx, cur_pdf["name"], "start", p_num)
                                    st.rerun()
                                if b_e.button(f"🏁 Đặt Đến trang {p_num}", key=f"v9_1e_{src_idx}_{p_num}", use_container_width=True):
                                    st.session_state.pending_page_update = (src_idx, cur_pdf["name"], "end", p_num)
                                    st.rerun()
                                img_p = render_pdf_page_image(cur_pdf["bytes"], p_num, scale=zoom_scale)
                                st.image(img_p, use_container_width=True)
                                st.markdown("---")
                except Exception as e:
                    st.error(f"Không thể hiển thị trang PDF: {e}")

        # CHẾ ĐỘ XEM TỪNG TRANG BẰNG NÚT BẤM
        else:
            b_prev, b_s, b_e, b_next = st.columns([1.2, 1.5, 1.5, 1.2])
            with b_prev:
                if st.button("⬅️ Trang trước", use_container_width=True, disabled=(cur_p <= 1), key=f"prev_p_{src_idx}"):
                    st.session_state[page_state_key] = max(1, cur_p - 1)
                    st.rerun()
            with b_s:
                if st.button(f"📍 Đặt trang {cur_p} làm 'Từ trang'", use_container_width=True, key=f"set_start_{src_idx}"):
                    st.session_state.pending_page_update = (src_idx, cur_pdf["name"], "start", cur_p)
                    st.rerun()
            with b_e:
                if st.button(f"🏁 Đặt trang {cur_p} làm 'Đến trang'", use_container_width=True, key=f"set_end_{src_idx}"):
                    st.session_state.pending_page_update = (src_idx, cur_pdf["name"], "end", cur_p)
                    st.rerun()
            with b_next:
                if st.button("Trang sau ➡️", use_container_width=True, disabled=(cur_p >= total_pages), key=f"next_p_{src_idx}"):
                    st.session_state[page_state_key] = min(total_pages, cur_p + 1)
                    st.rerun()

            try:
                img1 = render_pdf_page_image(cur_pdf["bytes"], cur_p, scale=zoom_scale)
                c_left, c_mid, c_right = st.columns([1, 4, 1])
                with c_mid:
                    st.image(img1, caption=f"Trang PDF {cur_p} / {total_pages}", use_container_width=True)
            except Exception as e:
                st.error(f"Không thể hiển thị trang PDF: {e}")


with main_tab_chat:
    st.subheader("💬 Hỏi đáp trực tiếp với tài liệu đã tải lên")
    active_sources = [s for s in st.session_state.sources if s["selected"]]

    if active_sources:
        badges = []
        for s in active_sources:
            if s["ext"] == ".pdf" and s.get("total_pages"):
                badges.append(f"`{s['name']}` (trang {s['start_page']}–{s['end_page']})")
            else:
                badges.append(f"`{s['name']}`")
        st.caption("📌 Đang hỏi đáp trên các nguồn: " + " • ".join(badges))
    else:
        st.info("Hãy tải lên và tích chọn ít nhất 1 tài liệu ở thanh bên trái để bắt đầu hỏi đáp.")

    c_opt1, c_opt2, c_opt3 = st.columns([2, 1, 1])
    with c_opt1:
        chat_strict = st.checkbox(
            "Chỉ trả lời bám sát tài liệu nguồn (giống NotebookLM)",
            value=True,
            key="chat_strict_grounding",
        )
    with c_opt2:
        if st.session_state.chat_messages:
            chat_docx = build_chat_docx(
                st.session_state.chat_messages,
                [s["name"] for s in active_sources],
                font_size=font_size,
            )
            st.download_button(
                "📥 Xuất hội thoại (.docx)",
                data=chat_docx,
                file_name="Hoi_dap_tai_lieu_MathType.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
    with c_opt3:
        if st.button("🗑️ Xóa lịch sử chat", use_container_width=True, disabled=not st.session_state.chat_messages):
            st.session_state.chat_messages = []
            st.rerun()

    st.markdown("**Gợi ý câu hỏi nhanh:**")
    q_cols = st.columns(4)
    quick_prompts = [
        ("📌 Tóm tắt trọng tâm", "Hãy tóm tắt ngắn gọn, có hệ thống các kiến thức trọng tâm trong các trang tài liệu đã chọn."),
        ("📐 Công thức & Định lý", "Hãy liệt kê đầy đủ các định nghĩa, định lý và công thức quan trọng có trong tài liệu (viết chuẩn LaTeX)."),
        ("💡 Giải thích ví dụ", "Hãy giải thích chi tiết các ví dụ mẫu hoặc dạng bài tập chính trong tài liệu để học sinh dễ hiểu."),
        ("⚠️ Lỗi sai hay gặp", "Dựa trên kiến thức trong tài liệu, hãy chỉ ra những lỗi sai học sinh thường gặp và cách tránh."),
    ]
    for col_btn, (btn_label, btn_prompt) in zip(q_cols, quick_prompts):
        if col_btn.button(btn_label, use_container_width=True):
            st.session_state.pending_chat_prompt = btn_prompt

    st.markdown("---")

    chat_container = st.container()
    with chat_container:
        if not st.session_state.chat_messages:
            st.caption("Nhập câu hỏi của bạn vào khung bên dưới hoặc bấm một nút gợi ý ở trên để AI trả lời dựa trên tài liệu.")
        for msg in st.session_state.chat_messages:
            with st.chat_message(msg["role"]):
                st.markdown(msg["content"])
                if msg.get("model"):
                    st.caption(f"🤖 Trả lời bởi `{msg['model']}`")

    typed_prompt = st.chat_input("Nhập câu hỏi liên quan đến tài liệu bạn đã tải lên...")
    user_q = typed_prompt or st.session_state.pending_chat_prompt
    if st.session_state.pending_chat_prompt:
        st.session_state.pending_chat_prompt = None

    if user_q:
        if not api_key:
            st.error("Vui lòng nhập **Gemini API Key** ở thanh bên trái trước khi hỏi đáp.")
        elif not active_sources:
            st.error("Vui lòng tải lên và tích chọn ít nhất **1 tài liệu nguồn** ở thanh bên trái.")
        else:
            st.session_state.chat_messages.append({"role": "user", "content": user_q})
            with chat_container:
                with st.chat_message("user"):
                    st.markdown(user_q)
                with st.chat_message("assistant"):
                    with st.spinner("AI đang đọc tài liệu và trả lời..."):
                        try:
                            reply_text, used_m = chat_with_sources(
                                api_key=api_key,
                                model_name=model_name,
                                selected_sources=active_sources,
                                chat_history=st.session_state.chat_messages[:-1],
                                user_question=user_q,
                                strict_grounding=chat_strict,
                                auto_fallback=auto_fallback,
                                fallback_candidates=default_models,
                            )
                            st.markdown(reply_text)
                            st.caption(f"🤖 Trả lời bởi `{used_m}`")
                            st.session_state.chat_messages.append(
                                {"role": "assistant", "content": reply_text, "model": used_m}
                            )
                            st.rerun()
                        except Exception as e:
                            st.session_state.chat_messages.pop()
                            st.error(f"Đã xảy ra lỗi khi trả lời: {e}")
