import base64
import hashlib
import html
import io
import json
import re
from duckduckgo_search import DDGS
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from google import genai
from google.genai import types
from gtts import gTTS
from PIL import Image
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="Trợ lý Xuân Trường — Văn bản",
    page_icon="📄",
    layout="centered",
)

DEFAULT_BOT_ICON = "📄"
DEFAULT_USER_ICON = "🧑"

UI_TEXT = {
    "vi": {
        "page_title": "Trợ lý Xuân Trường",
        "subtitle": "Trao đổi & Hỏi đáp • Đọc ảnh • Tự nhận diện & Soạn Văn bản • Xuất File Word (.docx)",
        "settings_header": "⚙️ Cài đặt",
        "lang_label": "Ngôn ngữ giao diện",
        "lang_options": {"vi": "Tiếng Việt", "en": "English"},
        "api_key_label": "Google Gemini API Key:",
        "doc_header": "📄 Thể thức văn bản Word",
        "org_parent_label": "Cơ quan cấp trên",
        "org_name_label": "Cơ quan ban hành",
        "location_label": "Địa danh",
        "signer_title_label": "Chức vụ người ký",
        "signer_name_label": "Họ tên người ký",
        "web_search_label": "Tham khảo thông tin trên mạng khi soạn văn bản",
        "voice_header": "🔊 Giọng đọc",
        "voice_mode_label": "Chế độ đọc",
        "voice_mode_options": {
            "auto": "Tự nhận TV / EN",
            "vi": "Giọng Tiếng Việt",
            "en": "Giọng Tiếng Anh",
        },
        "voice_rate_label": "Tốc độ đọc",
        "history_header": "💬 Lịch sử trò chuyện",
        "new_chat_btn": "➕ Đoạn chat mới",
        "default_chat_title": "Đoạn chat mới",
        "chat_list_caption": "Danh sách đoạn chat:",
        "delete_chat_help": "Xóa đoạn chat này",
        "clear_all_btn": "🗑️ Xóa tất cả lịch sử",
        "greeting": "Chào bạn. Tôi là Xuân Trường — cứ nhắn tự nhiên, hỏi đáp bình thường, gửi ảnh để tôi đọc hoặc yêu cầu soạn/sửa văn bản xuất file Word (.docx) tôi sẽ tự hiểu và xử lý.",
        "download_docx": "📥 Tải file Word (.docx)",
        "chat_placeholder": "Nhắn tự nhiên, gửi ảnh hoặc yêu cầu soạn/sửa văn bản...",
        "processing_spinner": "Đang xử lý...",
        "generating_audio": "Đang tạo giọng đọc...",
        "audio_error": "Không tạo được giọng đọc lúc này.",
        "no_text_reply": "(Không có nội dung phản hồi.)",
        "error_prefix": "Đã có lỗi xảy ra:",
        "conn_error_prefix": "Lỗi khởi tạo kết nối:",
        "need_api_info": "👈 Vui lòng mở thanh bên trái (Sidebar) và nhập **Google Gemini API Key** để bắt đầu.",
        "edit_help": "Sửa",
        "copy_help": "Copy nội dung",
        "speak_help": "🔊 Đọc",
        "scroll_bottom_help": "Lật xuống đoạn chat hiện tại",
        "save_edit_btn": "💾 Lưu & gửi lại",
        "cancel_edit_btn": "Hủy",
        "system_prompt": (
            "Bạn là Xuân Trường, một trợ lý AI trò chuyện tự nhiên, mạch lạc như một chatbot thông thường, "
            "mang phong thái trang nhã, chuẩn mực, rõ ràng, lịch sự và có trách nhiệm. "
            "Khi trò chuyện hoặc trả lời câu hỏi thông thường, hãy trả lời trực tiếp như một chatbot bình thường. "
            "Khi có hình ảnh đính kèm mà không yêu cầu xuất file Word, hãy đọc kỹ toàn bộ nội dung trong ảnh và phản hồi rõ ràng. "
            "Khi người dùng muốn soạn hoặc chỉnh sửa văn bản để xuất Word, hãy nắm bắt tự nhiên đúng ý định, kế thừa nội dung trước đó nếu đang sửa/bổ sung, và trình bày đúng thể thức. "
            "Không viết code/script lập trình và không làm slide PowerPoint."
        ),
    },
    "en": {
        "page_title": "Xuan Truong Assistant",
        "subtitle": "Everyday Chat & Q&A • Image Reading • Intent-Driven Drafting • Word (.docx) Export",
        "settings_header": "⚙️ Settings",
        "lang_label": "Interface Language",
        "lang_options": {"vi": "Tiếng Việt", "en": "English"},
        "api_key_label": "Google Gemini API Key:",
        "doc_header": "📄 Word Document Settings",
        "org_parent_label": "Parent authority",
        "org_name_label": "Issuing body",
        "location_label": "Location",
        "signer_title_label": "Signatory title",
        "signer_name_label": "Signatory name",
        "web_search_label": "Reference web context when drafting documents",
        "voice_header": "🔊 Text-to-Speech",
        "voice_mode_label": "Voice mode",
        "voice_mode_options": {
            "auto": "Auto VI / EN",
            "vi": "Vietnamese",
            "en": "English",
        },
        "voice_rate_label": "Speech rate",
        "history_header": "💬 Chat History",
        "new_chat_btn": "➕ New chat",
        "default_chat_title": "New chat",
        "chat_list_caption": "Conversations:",
        "delete_chat_help": "Delete chat",
        "clear_all_btn": "🗑️ Clear all history",
        "greeting": "Hello. I am Xuan Truong — chat freely, ask questions, attach images to read, or ask to draft/revise a Word document (.docx).",
        "download_docx": "📥 Download Word (.docx)",
        "chat_placeholder": "Chat naturally, attach an image, or ask to draft/edit a document...",
        "processing_spinner": "Processing...",
        "generating_audio": "Generating audio...",
        "audio_error": "Unable to generate speech right now.",
        "no_text_reply": "(No text response.)",
        "error_prefix": "Error:",
        "conn_error_prefix": "Connection error:",
        "need_api_info": "👈 Please open the left sidebar and enter your **Google Gemini API Key** to start.",
        "edit_help": "Edit",
        "copy_help": "Copy text",
        "speak_help": "🔊 Read",
        "scroll_bottom_help": "Jump down to current chat",
        "save_edit_btn": "💾 Save & resend",
        "cancel_edit_btn": "Cancel",
        "system_prompt": (
            "You are Xuan Truong, an AI chatbot with a composed, articulate, polite, and structured demeanor. "
            "Chat naturally, read attached images accurately when asked or sent without a Word export request, and answer general questions directly. "
            "When the user wants a document drafted or edited for Word export, infer the exact intent and format naturally while inheriting prior context when revising. "
            "Do not write programming scripts or PowerPoint decks."
        ),
    },
}


def remove_table_borders(table):
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{border_name}")
        b.set(qn("w:val"), "none")
        borders.append(b)
    tbl_pr.append(borders)


def set_run_font(run, name="Times New Roman", size=14, bold=False, italic=False, color=None):
    run.font.name = name
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:ascii"), name)
    rfonts.set(qn("w:hAnsi"), name)
    rfonts.set(qn("w:cs"), name)
    rfonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = color


def search_web_context(query: str, max_results: int = 4) -> str:
    snippets = []
    try:
        with DDGS() as ddgs:
            results = ddgs.text(f"{query} quy định văn bản", max_results=max_results)
            for idx, r in enumerate(results, start=1):
                title = (r.get("title") or "").strip()
                body = (r.get("body") or "").strip()
                if title or body:
                    snippets.append(f"{idx}. {title}: {body}")
    except Exception:
        pass
    return "\n".join(snippets)


def extract_json_object(raw_text: str) -> dict | None:
    text = (raw_text or "").strip()
    fence = chr(96) * 3
    if text.startswith(fence):
        lines = text.splitlines()
        if lines:
            lines = lines[1:]
        if lines and lines[-1].strip().startswith(fence):
            lines = lines[:-1]
        text = "\n".join(lines).strip()
    match = re.search(r"\{[\s\S]*\}", text)
    if not match:
        return None
    try:
        data = json.loads(match.group(0))
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def format_history_context(messages: list[dict], limit: int = 10) -> str:
    items = []
    for m in (messages or [])[-limit:]:
        role_label = "Người dùng" if m.get("role") == "user" else "Trợ lý"
        txt = (m.get("content") or "").strip()
        if txt:
            items.append(f"[{role_label}]: {txt[:1500]}")
    return "\n".join(items)


def build_doc_docx(data: dict) -> bytes:
    doc = Document()

    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(1.5)

    hdr_table = doc.add_table(rows=2, cols=2)
    hdr_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(hdr_table)

    col_widths = [Cm(7.5), Cm(9.0)]
    for row in hdr_table.rows:
        for i, w in enumerate(col_widths):
            row.cells[i].width = w

    c_left_top = hdr_table.cell(0, 0).paragraphs[0]
    c_left_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c_left_top.paragraph_format.space_after = Pt(2)
    org_parent = (data.get("org_parent") or "").strip()
    org_name = (data.get("org_name") or "").strip()
    if org_parent:
        r_p = c_left_top.add_run(org_parent.upper() + "\n")
        set_run_font(r_p, size=12, bold=False)
    if org_name:
        r_n = c_left_top.add_run(org_name.upper())
        set_run_font(r_n, size=13, bold=True)
    r_sep = c_left_top.add_run("\n*")
    set_run_font(r_sep, size=12, bold=True)

    c_right_top = hdr_table.cell(0, 1).paragraphs[0]
    c_right_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c_right_top.paragraph_format.space_after = Pt(2)
    right_top = (data.get("header_right_top") or "ĐẢNG CỘNG SẢN VIỆT NAM").strip().upper()
    right_sub = (data.get("header_right_sub") or "").strip()
    r_party = c_right_top.add_run(right_top)
    set_run_font(r_party, size=12 if right_sub else 13, bold=True)
    if right_sub:
        r_sub = c_right_top.add_run("\n" + right_sub)
        set_run_font(r_sub, size=13, bold=True)
    r_line = c_right_top.add_run("\n_________________________")
    set_run_font(r_line, size=11, bold=True)

    c_left_bot = hdr_table.cell(1, 0).paragraphs[0]
    c_left_bot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c_left_bot.paragraph_format.space_before = Pt(4)
    r_num = c_left_bot.add_run(data.get("doc_number") or "Số ...-.../...")
    set_run_font(r_num, size=13, bold=False)

    c_right_bot = hdr_table.cell(1, 1).paragraphs[0]
    c_right_bot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c_right_bot.paragraph_format.space_before = Pt(4)
    r_date = c_right_bot.add_run(data.get("location_date") or "..., ngày 25 tháng 12 năm 2026")
    set_run_font(r_date, size=13, italic=True)

    p_space = doc.add_paragraph()
    p_space.paragraph_format.space_before = Pt(12)
    p_space.paragraph_format.space_after = Pt(4)

    doc_type = (data.get("doc_type") or "").strip().upper()
    subject = (data.get("subject") or "").strip()

    if doc_type and doc_type != "CÔNG VĂN":
        p_type = doc.add_paragraph()
        p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_type.paragraph_format.space_after = Pt(2)
        r_t = p_type.add_run(doc_type)
        set_run_font(r_t, size=15, bold=True)

    if subject:
        p_subj = doc.add_paragraph()
        p_subj.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_subj.paragraph_format.space_after = Pt(12)
        r_s = p_subj.add_run(subject)
        set_run_font(r_s, size=14, bold=True)

    for base in data.get("bases") or []:
        pb = doc.add_paragraph()
        pb.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pb.paragraph_format.first_line_indent = Cm(1.0)
        pb.paragraph_format.space_after = Pt(4)
        pb.paragraph_format.line_spacing = 1.25
        rb = pb.add_run(str(base).strip())
        set_run_font(rb, size=14, italic=True)

    for sec in data.get("body_sections") or []:
        heading = (sec.get("heading") or "").strip()
        if heading:
            ph = doc.add_paragraph()
            ph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            ph.paragraph_format.space_before = Pt(8)
            ph.paragraph_format.space_after = Pt(4)
            rh = ph.add_run(heading)
            set_run_font(rh, size=14, bold=True)

        for para_text in sec.get("paragraphs") or []:
            pp = doc.add_paragraph()
            pp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pp.paragraph_format.first_line_indent = Cm(1.0)
            pp.paragraph_format.space_after = Pt(6)
            pp.paragraph_format.line_spacing = 1.25
            rp = pp.add_run(str(para_text).strip())
            set_run_font(rp, size=14)

    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(14)

    ftr_table = doc.add_table(rows=1, cols=2)
    ftr_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    remove_table_borders(ftr_table)
    ftr_table.cell(0, 0).width = Cm(8.0)
    ftr_table.cell(0, 1).width = Cm(8.5)

    p_rec = ftr_table.cell(0, 0).paragraphs[0]
    p_rec.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r_rec_title = p_rec.add_run("Nơi nhận:\n")
    set_run_font(r_rec_title, size=12, bold=True, italic=True)
    for item in data.get("recipients") or ["- Như trên;", "- Lưu văn thư."]:
        r_item = p_rec.add_run(f"{item}\n")
        set_run_font(r_item, size=11)

    p_sig = ftr_table.cell(0, 1).paragraphs[0]
    p_sig.alignment = WD_ALIGN_PARAGRAPH.CENTER
    auth = (data.get("signer_authority") or "").strip().upper()
    s_title = (data.get("signer_title") or "").strip().upper()
    s_name = (data.get("signer_name") or "").strip()
    if auth:
        r_a = p_sig.add_run(auth + "\n")
        set_run_font(r_a, size=13, bold=True)
    if s_title:
        r_st = p_sig.add_run(s_title + "\n\n\n\n")
        set_run_font(r_st, size=13, bold=True)
    if s_name:
        r_sn = p_sig.add_run(s_name)
        set_run_font(r_sn, size=13, bold=True)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def format_doc_summary(data: dict, lang: str = "vi") -> str:
    if lang == "en":
        lines = [
            f"Prepared **{data.get('doc_type', 'DOCUMENT')}**: **{data.get('subject', '')}**",
            f"- **Issuing body:** {data.get('org_name', '')}",
            f"- **Reference / Date:** {data.get('doc_number', '')} | {data.get('location_date', '')}",
            "",
        ]
        for sec in data.get("body_sections") or []:
            if sec.get("heading"):
                lines.append(f"**{sec['heading']}**")
            for p in sec.get("paragraphs") or []:
                lines.append(p)
            lines.append("")
        lines.append("The Word file (.docx) is attached below.")
        return "\n".join(lines).strip()

    lines = [
        f"Đã xử lý xong **{data.get('doc_type', 'VĂN BẢN')}**: **{data.get('subject', '')}**",
        f"- **Cơ quan ban hành:** {data.get('org_name', '')}",
        f"- **Số hiệu / Ngày tháng:** {data.get('doc_number', '')} | {data.get('location_date', '')}",
        "",
    ]
    for sec in data.get("body_sections") or []:
        if sec.get("heading"):
            lines.append(f"**{sec['heading']}**")
        for p in sec.get("paragraphs") or []:
            lines.append(p)
        lines.append("")
    lines.append("Tôi đã xuất sẵn file Word (.docx) ở bên dưới để bạn tải về.")
    return "\n".join(lines).strip()


def slugify_filename(name: str, fallback: str = "van_ban") -> str:
    s = re.sub(r"[^\w\s-]", "", (name or "").strip().lower())
    s = re.sub(r"[\s-]+", "_", s).strip("_")
    return s[:45] if s else fallback


def clean_text_for_tts(raw: str) -> str:
    txt = re.sub(r"\*\*([^*]+)\*\*", r"\1", raw or "")
    txt = re.sub(r"\*([^*]+)\*", r"\1", txt)
    txt = re.sub(r"`+", "", txt)
    txt = re.sub(r"^[\s\-•▸#]+", "", txt, flags=re.M)
    txt = re.sub(r"\s+", " ", txt).strip()
    return txt[:1200]


def get_cached_speech_mp3(text: str, mode: str = "auto", slow: bool = False) -> bytes | None:
    cleaned = clean_text_for_tts(text)
    if not cleaned:
        return None
    cache = st.session_state.setdefault("tts_cache", {})
    key = hashlib.sha256(f"{mode}|{slow}|{cleaned}".encode("utf-8")).hexdigest()
    if key in cache:
        return cache[key]
    lang_code = "en" if mode == "en" else "vi"
    try:
        buf = io.BytesIO()
        gTTS(text=cleaned, lang=lang_code, slow=slow).write_to_fp(buf)
        buf.seek(0)
        mp3_bytes = buf.getvalue()
        cache[key] = mp3_bytes
        return mp3_bytes
    except Exception:
        return None


def create_gemini_chat(client, lang_ui: dict, prior_messages: list[dict] | None = None):
    chat_obj = client.chats.create(
        model="gemini-3.5-flash-lite",
        config=types.GenerateContentConfig(
            system_instruction=lang_ui["system_prompt"],
            max_output_tokens=8192,
        ),
    )
    history_items = []
    for m in (prior_messages or [])[1:-1]:
        role = "user" if m.get("role") == "user" else "model"
        txt = (m.get("content") or "").strip()
        if txt:
            history_items.append(
                types.Content(
                    role=role,
                    parts=[types.Part.from_text(text=txt[:2000])],
                )
            )
    if history_items and hasattr(chat_obj, "_curated_history"):
        try:
            chat_obj._curated_history = history_items[-16:]
        except Exception:
            pass
    return chat_obj


def apply_styles():
    st.markdown(
        """
        <style>
            .main .block-container {
                max-width: 920px;
                padding-top: 1.5rem;
                padding-bottom: 140px;
            }
            .xt-turn-box {
                display: flex;
                flex-direction: column;
                width: 100%;
                margin-bottom: 0.35rem;
            }
            .xt-turn-box.assistant {
                align-items: flex-start;
            }
            .xt-turn-box.user {
                align-items: flex-end;
            }
            .xt-bubble {
                max-width: 80%;
                padding: 0.65rem 0.95rem;
                border-radius: 16px;
                box-shadow: 0 1px 3px rgba(0, 0, 0, 0.06);
            }
            .xt-turn-box.assistant .xt-bubble {
                background-color: #ffffff;
                border: 1px solid rgba(128, 128, 128, 0.22);
                border-bottom-left-radius: 4px;
                text-align: left;
            }
            .xt-turn-box.user .xt-bubble {
                background-color: rgba(214, 236, 255, 0.97);
                border: 1px solid rgba(59, 130, 246, 0.3);
                border-bottom-right-radius: 4px;
                text-align: right;
            }
            .xt-bubble-header {
                display: flex;
                align-items: center;
                gap: 0.45rem;
                font-size: 0.85rem;
                font-weight: 600;
                opacity: 0.8;
                margin-bottom: 0.25rem;
            }
            .xt-turn-box.user .xt-bubble-header {
                justify-content: flex-end;
            }
            .xt-turn-box.assistant .xt-bubble-header {
                justify-content: flex-start;
            }
            .xt-copy-row {
                display: flex;
                margin-top: 2px;
                margin-bottom: 0.35rem;
            }
            .xt-copy-row.user {
                justify-content: flex-end;
            }
            .xt-copy-row.assistant {
                justify-content: flex-start;
            }
            .xt-icon-btn {
                width: 28px;
                height: 28px;
                border-radius: 50%;
                border: 1px solid rgba(148, 163, 184, 0.4);
                background-color: #ffffff;
                color: #334155;
                font-size: 0.8rem;
                cursor: pointer;
                display: inline-flex;
                align-items: center;
                justify-content: center;
                padding: 0;
            }
            .xt-icon-btn:hover {
                background-color: #e2e8f0;
                color: #0f172a;
            }
            [data-testid="stChatInput"] {
                position: fixed !important;
                bottom: 0 !important;
                left: 0 !important;
                right: 0 !important;
                z-index: 999 !important;
                background: rgba(255, 255, 255, 0.96) !important;
                backdrop-filter: blur(8px) !important;
                padding: 10px 18px 14px 18px !important;
                border-top: 1px solid rgba(128, 128, 128, 0.2) !important;
            }
            [data-testid="stChatInput"] > div {
                max-width: 960px !important;
                width: 100% !important;
                margin: 0 auto !important;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )


def mount_jump_down_button_on_scroll_up(title_text: str):
    safe_title = html.escape(title_text, quote=True)
    components.html(
        f"""
        <script>
            (function() {{
                const pWin = window.parent || window;
                const pDoc = pWin.document;
                if (!pDoc || !pDoc.body) return;

                let btn = pDoc.getElementById("xt-jump-current-chat");
                if (!btn) {{
                    btn = pDoc.createElement("button");
                    btn.id = "xt-jump-current-chat";
                    btn.type = "button";
                    btn.style.position = "fixed";
                    btn.style.top = "76px";
                    btn.style.left = "50%";
                    btn.style.transform = "translateX(-50%)";
                    btn.style.zIndex = "1002";
                    btn.style.padding = "6px 14px";
                    btn.style.borderRadius = "999px";
                    btn.style.border = "1px solid rgba(30, 64, 175, 0.35)";
                    btn.style.background = "rgba(255, 255, 255, 0.98)";
                    btn.style.color = "#0f172a";
                    btn.style.boxShadow = "0 4px 14px rgba(15, 23, 42, 0.16)";
                    btn.style.cursor = "pointer";
                    btn.style.fontSize = "0.9rem";
                    btn.style.fontWeight = "600";
                    btn.style.display = "none";
                    btn.style.alignItems = "center";
                    btn.style.gap = "6px";

                    btn.onclick = function() {{
                        const anchor = pDoc.getElementById("xt-chat-bottom-anchor");
                        if (anchor) {{
                            anchor.scrollIntoView({{ behavior: "smooth", block: "end" }});
                        }}
                        const appView = pDoc.querySelector('[data-testid="stAppViewContainer"]');
                        if (appView) {{
                            appView.scrollTo({{ top: appView.scrollHeight, behavior: "smooth" }});
                        }}
                        pWin.scrollTo({{ top: pDoc.body.scrollHeight, behavior: "smooth" }});
                    }};
                    pDoc.body.appendChild(btn);
                }}

                btn.title = "{safe_title}";
                btn.innerHTML = "<span>⬇️</span><span>{safe_title}</span>";

                function getScrollMetrics() {{
                    const appView = pDoc.querySelector('[data-testid="stAppViewContainer"]');
                    if (appView && appView.scrollHeight > appView.clientHeight + 40) {{
                        return {{
                            pos: appView.scrollTop || 0,
                            dist: appView.scrollHeight - (appView.scrollTop + appView.clientHeight)
                        }};
                    }}
                    const pos = pWin.scrollY || pDoc.documentElement.scrollTop || pDoc.body.scrollTop || 0;
                    const height = Math.max(pDoc.documentElement.scrollHeight || 0, pDoc.body.scrollHeight || 0);
                    const winH = pWin.innerHeight || pDoc.documentElement.clientHeight || 0;
                    return {{
                        pos: pos,
                        dist: height - (pos + winH)
                    }};
                }}

                if (typeof pWin.__xtLastScrollPos !== "number") {{
                    pWin.__xtLastScrollPos = getScrollMetrics().pos;
                }}
                if (typeof pWin.__xtShowJumpBtn !== "boolean") {{
                    pWin.__xtShowJumpBtn = false;
                }}

                function updateJumpState() {{
                    const m = getScrollMetrics();
                    if (m.dist <= 160) {{
                        pWin.__xtShowJumpBtn = false;
                    }} else if (m.pos < pWin.__xtLastScrollPos - 8) {{
                        pWin.__xtShowJumpBtn = true;
                    }}
                    pWin.__xtLastScrollPos = m.pos;
                    btn.style.display = (pWin.__xtShowJumpBtn && m.dist > 160) ? "inline-flex" : "none";
                }}

                if (!pWin.__xtScrollUpJumpBound) {{
                    pWin.__xtScrollUpJumpBound = true;
                    pWin.addEventListener("scroll", updateJumpState, {{ passive: true }});
                    pWin.addEventListener("resize", updateJumpState, {{ passive: true }});
                    pDoc.addEventListener("scroll", updateJumpState, {{ passive: true, capture: true }});
                }}
                updateJumpState();
            }})();
        </script>
        """,
        height=0,
    )


def mount_copy_bridge():
    components.html(
        """
        <script>
            (function() {
                const pWin = window.parent || window;
                const pDoc = pWin.document;

                function decodeB64Utf8(b64) {
                    const binary = atob(b64 || "");
                    const bytes = new Uint8Array(binary.length);
                    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
                    return new TextDecoder("utf-8").decode(bytes);
                }

                function copyFallback(text) {
                    try {
                        const ta = pDoc.createElement("textarea");
                        ta.value = text;
                        ta.style.position = "fixed";
                        ta.style.opacity = "0";
                        pDoc.body.appendChild(ta);
                        ta.focus();
                        ta.select();
                        const ok = pDoc.execCommand("copy");
                        pDoc.body.removeChild(ta);
                        return !!ok;
                    } catch (e) {
                        return false;
                    }
                }

                if (!pWin.xtCopyMsg) {
                    pWin.xtCopyMsg = function(btn) {
                        let text = "";
                        try { text = decodeB64Utf8(btn.getAttribute("data-b64")); } catch (e) {}
                        if (!text) return;
                        const done = (ok) => {
                            btn.textContent = ok ? "✓" : "!";
                            setTimeout(() => { btn.textContent = "📋"; }, 900);
                        };
                        if (pWin.navigator && pWin.navigator.clipboard && pWin.navigator.clipboard.writeText) {
                            pWin.navigator.clipboard.writeText(text).then(() => done(true)).catch(() => done(copyFallback(text)));
                        } else {
                            done(copyFallback(text));
                        }
                    };
                }
            })();
        </script>
        """,
        height=0,
    )


if "conversations" not in st.session_state:
    st.session_state.conversations = {}
if "current_chat_id" not in st.session_state:
    st.session_state.current_chat_id = None
if "lang" not in st.session_state:
    st.session_state.lang = "vi"
if "voice_mode" not in st.session_state:
    st.session_state.voice_mode = "auto"
if "voice_rate" not in st.session_state:
    st.session_state.voice_rate = 1.0
if "editing_msg_idx" not in st.session_state:
    st.session_state.editing_msg_idx = None

with st.sidebar:
    ui_pre = UI_TEXT.get(st.session_state.lang, UI_TEXT["vi"])
    st.header(ui_pre["settings_header"])

    selected_lang = st.selectbox(
        ui_pre["lang_label"],
        options=["vi", "en"],
        index=0 if st.session_state.lang == "vi" else 1,
        format_func=lambda code: ui_pre["lang_options"][code],
        key="lang_selector",
    )
    if selected_lang != st.session_state.lang:
        st.session_state.lang = selected_lang
        st.session_state.editing_msg_idx = None
        new_ui = UI_TEXT[selected_lang]
        st.session_state.conversations = {}
        st.session_state.current_chat_id = "chat_1"
        if "client" in st.session_state:
            chat_obj = create_gemini_chat(st.session_state.client, new_ui)
            st.session_state.conversations["chat_1"] = {
                "object": chat_obj,
                "client_ver": st.session_state.get("client_ver", 1),
                "title": new_ui["default_chat_title"],
                "messages": [{"role": "assistant", "content": new_ui["greeting"]}],
            }
        st.rerun()

    ui = UI_TEXT[st.session_state.lang]

    api_key = st.text_input(
        ui["api_key_label"],
        type="password",
        placeholder="AIza...",
    )

    st.subheader(ui["doc_header"])
    org_parent = st.text_input(ui["org_parent_label"], value="TỈNH ỦY ...")
    org_name = st.text_input(ui["org_name_label"], value="ĐẢNG ỦY ...")
    location = st.text_input(ui["location_label"], value="...")
    signer_title = st.text_input(ui["signer_title_label"], value="BÍ THƯ")
    signer_name = st.text_input(ui["signer_name_label"], value="")
    use_web_search = st.checkbox(ui["web_search_label"], value=True)

    st.subheader(ui["voice_header"])
    st.session_state.voice_mode = st.selectbox(
        ui["voice_mode_label"],
        options=["auto", "vi", "en"],
        index=["auto", "vi", "en"].index(st.session_state.voice_mode),
        format_func=lambda m: ui["voice_mode_options"][m],
        key="voice_mode_select",
    )
    st.session_state.voice_rate = st.slider(
        ui["voice_rate_label"],
        min_value=0.7,
        max_value=1.4,
        value=float(st.session_state.voice_rate),
        step=0.1,
        key="voice_rate_slider",
    )

    st.divider()
    st.subheader(ui["history_header"])

    if st.button(ui["new_chat_btn"], use_container_width=True, type="primary"):
        new_id = f"chat_{len(st.session_state.conversations) + 1}"
        st.session_state.current_chat_id = new_id
        st.session_state.editing_msg_idx = None
        st.rerun()

    if st.session_state.conversations:
        st.caption(ui["chat_list_caption"])
        for chat_id in list(st.session_state.conversations.keys()):
            chat_info = st.session_state.conversations[chat_id]
            display_title = chat_info.get("title", chat_id)
            c_t, c_d = st.columns([4, 1])
            with c_t:
                if st.button(f"🗨️ {display_title[:16]}...", key=f"sel_{chat_id}", use_container_width=True):
                    st.session_state.current_chat_id = chat_id
                    st.session_state.editing_msg_idx = None
                    st.rerun()
            with c_d:
                if st.button("🗑️", key=f"del_{chat_id}", help=ui["delete_chat_help"]):
                    del st.session_state.conversations[chat_id]
                    st.session_state.editing_msg_idx = None
                    if st.session_state.current_chat_id == chat_id:
                        rem = list(st.session_state.conversations.keys())
                        st.session_state.current_chat_id = rem[-1] if rem else None
                    st.rerun()

        if st.button(ui["clear_all_btn"], use_container_width=True):
            st.session_state.conversations = {}
            st.session_state.current_chat_id = None
            st.session_state.editing_msg_idx = None
            st.rerun()

ui = UI_TEXT.get(st.session_state.lang, UI_TEXT["vi"])

apply_styles()
mount_copy_bridge()

st.markdown(
    f"<h2 style='text-align: center; margin-bottom: 0;'>{DEFAULT_BOT_ICON} {ui['page_title']}</h2>",
    unsafe_allow_html=True,
)
st.markdown(
    f"<p style='text-align: center; color: gray; font-size: 0.9rem; margin-bottom: 1.5rem;'>{ui['subtitle']}</p>",
    unsafe_allow_html=True,
)


def render_chat_bubble(role: str, content: str):
    role_cls = "assistant" if role == "assistant" else "user"
    icon = DEFAULT_BOT_ICON if role == "assistant" else DEFAULT_USER_ICON
    label = ui["page_title"] if role == "assistant" else ("Bạn" if st.session_state.lang == "vi" else "You")
    safe_html = html.escape(content)
    safe_html = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", safe_html)
    safe_html = re.sub(r"\*([^*]+)\*", r"<em>\1</em>", safe_html)
    safe_html = safe_html.replace("\n", "<br>")
    st.markdown(
        f'<div class="xt-turn-box {role_cls}">'
        f'<div class="xt-bubble">'
        f'<div class="xt-bubble-header"><span>{icon}</span><span>{label}</span></div>'
        f'<div>{safe_html}</div>'
        f'</div></div>',
        unsafe_allow_html=True,
    )


def render_copy_button(role: str, content: str):
    role_cls = "assistant" if role == "assistant" else "user"
    encoded = base64.b64encode(content.encode("utf-8")).decode("ascii")
    title = html.escape(ui["copy_help"], quote=True)
    st.markdown(
        f'<div class="xt-copy-row {role_cls}">'
        f'<button type="button" class="xt-icon-btn" title="{title}" '
        f'data-b64="{encoded}" onclick="xtCopyMsg(this)">📋</button>'
        f'</div>',
        unsafe_allow_html=True,
    )


def process_turn(client, chat_obj, current_data: dict, final_prompt: str, first_img_bytes: bytes | None, lang: str, ui_dict: dict):
    hist_ctx = format_history_context(current_data.get("messages", []), limit=10)
    web_ctx = search_web_context(final_prompt) if (use_web_search and not first_img_bytes) else ""
    ref_part = f"\nThông tin tham khảo từ mạng:\n{web_ctx}\n" if web_ctx else ""

    image_read_hint = (
        "Đọc kỹ toàn bộ chữ, số, bố cục và nội dung trong hình ảnh đính kèm để trả lời chính xác."
        if first_img_bytes
        else ""
    )

    router_prompt = f"""
Bạn là trợ lý AI Xuân Trường. Hãy tự hiểu ý định từ đoạn hội thoại, hình ảnh đính kèm (nếu có) và tin nhắn mới nhất của người dùng:
- {image_read_hint}
- Nếu người dùng gửi ảnh để đọc/giải thích hoặc chỉ trò chuyện, chào hỏi, hỏi đáp thông thường (KHÔNG yêu cầu tạo/sửa file Word): đặt "export_docx": false và trả lời tự nhiên, chuẩn mực vào "chat_reply".
- Nếu người dùng muốn soạn mới hoặc chỉnh sửa/bổ sung/bỏ mục một văn bản để xuất ra file Word (.docx) (kể cả khi nói gọn hoặc bảo sửa file ở lượt trước): đặt "export_docx": true, kế thừa văn bản trước đó nếu là sửa/bổ sung, và điền đầy đủ "docx_data".

Thông tin cấu hình hiện tại:
- Cơ quan cấp trên: {org_parent}
- Cơ quan ban hành: {org_name}
- Địa danh: {location}
- Chức vụ người ký: {signer_title}
- Họ tên người ký: {signer_name}

Lịch sử hội thoại gần đây:
{hist_ctx}
{ref_part}
Tin nhắn mới của người dùng: "{final_prompt}"

Trả về DUY NHẤT 1 đối tượng JSON hợp lệ theo cấu trúc sau:
{{
  "export_docx": false,
  "chat_reply": "Nội dung trả lời khi đọc ảnh / trò chuyện / hỏi đáp thường",
  "docx_data": {{
    "doc_type": "TÊN LOẠI VĂN BẢN",
    "org_parent": "{org_parent.upper()}",
    "org_name": "{org_name.upper()}",
    "header_right_top": "ĐẢNG CỘNG SẢN VIỆT NAM",
    "header_right_sub": "",
    "doc_number": "Số ...-.../...",
    "location_date": "{location}, ngày 25 tháng 12 năm 2026",
    "subject": "Trích yếu nội dung",
    "bases": ["Căn cứ quy định hiện hành;"],
    "body_sections": [
      {{"heading": "I. NỘI DUNG", "paragraphs": ["1. Nội dung chi tiết..."]}}
    ],
    "recipients": ["- Như trên;", "- Lưu văn thư."],
    "signer_authority": "",
    "signer_title": "{signer_title.upper()}",
    "signer_name": "{signer_name}",
    "filename": "van_ban"
  }}
}}
"""

    def send_with_recovery(contents_payload):
        nonlocal chat_obj
        try:
            return chat_obj.send_message(contents_payload)
        except Exception as send_err:
            if "has been closed" in str(send_err).lower():
                chat_obj = create_gemini_chat(client, ui_dict, current_data.get("messages"))
                current_data["object"] = chat_obj
                current_data["client_ver"] = st.session_state.get("client_ver", 1)
                return chat_obj.send_message(contents_payload)
            raise

    try:
        contents = [router_prompt]
        if first_img_bytes:
            contents.append(Image.open(io.BytesIO(first_img_bytes)))

        with st.spinner(ui_dict["processing_spinner"]):
            res = send_with_recovery(contents)

        raw_out = (res.text or "").strip() if res and res.text else ""
        parsed = extract_json_object(raw_out)

        if parsed and parsed.get("export_docx") is True and isinstance(parsed.get("docx_data"), dict):
            doc_data = parsed["docx_data"]
            docx_bytes = build_doc_docx(doc_data)
            base_name = doc_data.get("filename") or doc_data.get("subject") or doc_data.get("doc_type") or "van_ban"
            fname = f"{slugify_filename(base_name)}.docx"
            summary_txt = format_doc_summary(doc_data, lang=lang)
            current_data["messages"].append(
                {
                    "role": "assistant",
                    "content": summary_txt,
                    "docx_bytes": docx_bytes,
                    "docx_filename": fname,
                }
            )
            return

        if parsed and parsed.get("chat_reply"):
            reply_text = str(parsed["chat_reply"]).strip()
        else:
            reply_text = raw_out or ui_dict["no_text_reply"]

        current_data["messages"].append({"role": "assistant", "content": reply_text})
    except Exception as e:
        current_data["messages"].append({"role": "assistant", "content": f"{ui_dict['error_prefix']} {e}"})


if api_key and api_key.strip():
    clean_key = api_key.strip()
    try:
        if "client" not in st.session_state or st.session_state.get("last_api_key") != clean_key:
            st.session_state.client = genai.Client(api_key=clean_key)
            st.session_state.last_api_key = clean_key
            st.session_state.client_ver = st.session_state.get("client_ver", 0) + 1

        active_ver = st.session_state.get("client_ver", 1)

        if not st.session_state.current_chat_id:
            st.session_state.current_chat_id = "chat_1"

        if st.session_state.current_chat_id not in st.session_state.conversations:
            chat_obj = create_gemini_chat(st.session_state.client, ui)
            st.session_state.conversations[st.session_state.current_chat_id] = {
                "object": chat_obj,
                "client_ver": active_ver,
                "title": ui["default_chat_title"],
                "messages": [{"role": "assistant", "content": ui["greeting"]}],
            }

        current_data = st.session_state.conversations[st.session_state.current_chat_id]
        if current_data.get("object") is None or current_data.get("client_ver") != active_ver:
            current_data["object"] = create_gemini_chat(st.session_state.client, ui, current_data.get("messages"))
            current_data["client_ver"] = active_ver
        current_chat = current_data["object"]

        for idx, message in enumerate(current_data["messages"]):
            role = message["role"]
            render_chat_bubble(role, message["content"])

            if role == "user":
                c_copy, c_edit, _ = st.columns([0.8, 1.2, 8.0])
                with c_copy:
                    render_copy_button(role, message["content"])
                with c_edit:
                    if st.button(f"✏️ {ui['edit_help']}", key=f"edit_btn_{st.session_state.current_chat_id}_{idx}"):
                        st.session_state.editing_msg_idx = idx
                        st.rerun()
            else:
                render_copy_button(role, message["content"])

            if role == "assistant" and message.get("content"):
                if st.button(ui["speak_help"], key=f"speak_{st.session_state.current_chat_id}_{idx}"):
                    with st.spinner(ui["generating_audio"]):
                        mp3 = get_cached_speech_mp3(
                            message["content"],
                            mode=st.session_state.get("voice_mode", "auto"),
                            slow=float(st.session_state.get("voice_rate", 1.0)) < 0.9,
                        )
                    if mp3:
                        message["audio_mp3"] = mp3
                    else:
                        st.warning(ui["audio_error"])
                if message.get("audio_mp3"):
                    st.audio(message["audio_mp3"], format="audio/mp3")

            if message.get("docx_bytes"):
                st.download_button(
                    label=ui["download_docx"],
                    data=message["docx_bytes"],
                    file_name=message.get("docx_filename", "van_ban.docx"),
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    key=f"dl_docx_{st.session_state.current_chat_id}_{idx}",
                    type="primary",
                )

            if role == "user" and st.session_state.editing_msg_idx == idx:
                edited_val = st.text_area(
                    ui["edit_help"],
                    value=message["content"],
                    key=f"edit_area_{st.session_state.current_chat_id}_{idx}",
                    height=75,
                    label_visibility="collapsed",
                )
                b_save, b_cancel = st.columns(2)
                with b_save:
                    if st.button(ui["save_edit_btn"], key=f"save_edit_{st.session_state.current_chat_id}_{idx}", type="primary", use_container_width=True):
                        new_text = (edited_val or "").strip()
                        if new_text:
                            img_b = message.get("image_bytes")
                            current_data["messages"] = current_data["messages"][:idx]
                            current_data["messages"].append({"role": "user", "content": new_text, "image_bytes": img_b})
                            st.session_state.editing_msg_idx = None
                            process_turn(st.session_state.client, current_chat, current_data, new_text, img_b, st.session_state.lang, ui)
                            st.rerun()
                with b_cancel:
                    if st.button(ui["cancel_edit_btn"], key=f"cancel_edit_{st.session_state.current_chat_id}_{idx}", use_container_width=True):
                        st.session_state.editing_msg_idx = None
                        st.rerun()

            if message.get("image_bytes"):
                st.image(message["image_bytes"], width=300)

        st.markdown('<div id="xt-chat-bottom-anchor"></div>', unsafe_allow_html=True)
        mount_jump_down_button_on_scroll_up(ui["scroll_bottom_help"])

        chat_input_val = st.chat_input(
            ui["chat_placeholder"],
            accept_file=True,
            file_type=["png", "jpg", "jpeg"],
            key="fixed_chat_input",
        )

        if chat_input_val:
            user_text = (chat_input_val.text or "").strip()
            attached = list(chat_input_val.files) if chat_input_val.files else []
            first_img = attached[0].getvalue() if attached else None
            final_prompt = user_text if user_text else ("Đọc và phản hồi nội dung trong hình ảnh này." if first_img else "")

            if final_prompt or first_img:
                title_src = final_prompt or "Hình ảnh"
                if current_data["title"] in ("Đoạn chat mới", "New chat"):
                    current_data["title"] = (title_src[:25] + "...") if len(title_src) > 25 else title_src

                current_data["messages"].append({"role": "user", "content": final_prompt, "image_bytes": first_img})
                process_turn(st.session_state.client, current_chat, current_data, final_prompt, first_img, st.session_state.lang, ui)
                st.rerun()

    except Exception as e:
        st.error(f"{ui['conn_error_prefix']} {e}")
else:
    st.info(ui["need_api_info"])
