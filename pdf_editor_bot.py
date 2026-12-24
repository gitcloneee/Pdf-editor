import asyncio
import html
import logging
import os
import re
import threading
import time
import uuid
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import fitz  # PyMuPDF
from docx import Document as DocxDocument
from docx.enum.section import WD_ORIENT
from docx.shared import Pt
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from pdf2docx import Converter
from PIL import Image
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, Update
from telegram.constants import ParseMode
from telegram.error import BadRequest, NetworkError, TimedOut
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ConversationHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

# ---------------------------------------------------------------------------
# Configuration & Logging
# ---------------------------------------------------------------------------

BOT_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "YOUR_TELEGRAM_BOT_TOKEN")
HEALTH_PORT = int(os.environ.get("PORT", "8080"))

# Optional: Explicit path to a .ttf/.otf font for non-Latin scripts (e.g., Devanagari).
# If left empty, the bot automatically searches standard OS/Termux font directories.
CUSTOM_FONT_PATH = ""

TEMP_DIR = "temp_pdfs"
os.makedirs(TEMP_DIR, exist_ok=True)

logging.basicConfig(
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger("PDFEditorBot")

# Conversation states
(
    WAITING_FOR_FILE,
    WAITING_FOR_UNLOCK_PASSWORD,
    COLLECTING_IMAGES,
    WAITING_FOR_OCR_LANG,
    DOCUMENT_HUB,
    WAITING_FOR_OLD_WORD,
    WAITING_FOR_SCOPE,
    WAITING_FOR_PAGE_NUMBER,
    WAITING_FOR_NEW_WORD,
    TABLE_SELECT_PAGE,
    TABLE_SELECT_TABLE,
    TABLE_SELECT_CELL,
    TABLE_ENTER_VALUE,
    WAITING_FOR_BULK_EXCEL,
    REDACT_SELECT_MODE,
    REDACT_ENTER_TEXT,
    SIG_UPLOAD_IMAGE,
    SIG_SELECT_PLACEMENT,
    SIG_ENTER_ANCHOR,
    ORGANIZE_MENU,
    ORGANIZE_ROTATE_INPUT,
    ORGANIZE_DELETE_INPUT,
    ORGANIZE_EXTRACT_INPUT,
    ORGANIZE_MERGE_PDF,
    ORGANIZE_MERGE_PASSWORD,
    WAITING_FOR_ENCRYPT_PASSWORD,
    ZIP_SELECT_MODE,
    ZIP_ENTER_OLD_WORD,
    ZIP_ENTER_NEW_WORD,
    ZIP_UPLOAD_BULK_EXCEL,
) = range(30)

OCR_LANGUAGES = {
    "eng": "English",
    "hin": "Hindi",
    "eng+hin": "English + Hindi",
}

BASE14_LABELS = {
    "helv": "Helvetica (Sans-Serif)",
    "hebo": "Helvetica Bold",
    "heit": "Helvetica Italic",
    "hebi": "Helvetica Bold Italic",
    "tiro": "Times Roman (Serif)",
    "tibo": "Times Bold",
    "tiit": "Times Italic",
    "tibi": "Times Bold Italic",
    "cour": "Courier (Monospace)",
    "cobo": "Courier Bold",
    "coit": "Courier Italic",
    "cobi": "Courier Bold Italic",
}

SYSTEM_UNICODE_FONT_CANDIDATES = [
    "/usr/share/fonts/truetype/noto/NotoSansDevanagari-Regular.ttf",
    "/usr/share/fonts/noto/NotoSansDevanagari-Regular.ttf",
    "/data/data/com.termux/files/usr/share/fonts/TTF/NotoSansDevanagari-Regular.ttf",
    "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/System/Library/Fonts/Supplemental/Devanagari Sangam MN.ttc",
    "C:\\Windows\\Fonts\\Nirmala.ttf",
    "C:\\Windows\\Fonts\\mangal.ttf",
]


def find_unicode_font_path() -> str | None:
    if CUSTOM_FONT_PATH and os.path.exists(CUSTOM_FONT_PATH):
        return CUSTOM_FONT_PATH
    for candidate in SYSTEM_UNICODE_FONT_CANDIDATES:
        if os.path.exists(candidate):
            return candidate
    return None


# ---------------------------------------------------------------------------
# 24/7 Keep-Alive HTTP Health Server
# ---------------------------------------------------------------------------


class HealthCheckHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        if self.path in ("/", "/health", "/ping"):
            body = b'{"status":"alive","service":"telegram-pdf-bot"}'
            self.send_response(200)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        else:
            self.send_response(404)
            self.end_headers()

    def log_message(self, format, *args):
        # Suppress routine HTTP ping logs
        return


def start_health_server(port: int) -> None:
    server = ThreadingHTTPServer(("0.0.0.0", port), HealthCheckHandler)
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    logger.info("24/7 Health-check HTTP server listening on 0.0.0.0:%s", port)


# ---------------------------------------------------------------------------
# Inline Keyboards
# ---------------------------------------------------------------------------


def build_image_batch_keyboard(page_count: int) -> InlineKeyboardMarkup:
    label = f"✅ Merge & Continue ({page_count} page{'s' if page_count != 1 else ''})"
    return InlineKeyboardMarkup(
        [
            [InlineKeyboardButton(label, callback_data="images:done")],
            [InlineKeyboardButton("🗑️ Clear & Start Over", callback_data="images:clear")],
        ]
    )


def build_ocr_language_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("English", callback_data="ocr:eng"),
                InlineKeyboardButton("Hindi", callback_data="ocr:hin"),
            ],
            [
                InlineKeyboardButton("English + Hindi", callback_data="ocr:eng+hin"),
            ],
        ]
    )


def build_hub_keyboard(
    modified_pages: list[int] | None = None,
    can_undo: bool = False,
    total_pages: int = 1,
) -> InlineKeyboardMarkup:
    """Unified toolkit shown after file upload/OCR and after every edit step."""
    keyboard = [
        [
            InlineKeyboardButton("✏️ Replace Text", callback_data="hub:edit"),
            InlineKeyboardButton("📊 Edit Table Cell", callback_data="hub:table"),
        ],
        [
            InlineKeyboardButton("📑 Bulk Excel Replace", callback_data="hub:bulk"),
            InlineKeyboardButton("⬛ Permanent Blackout", callback_data="hub:redact"),
        ],
        [
            InlineKeyboardButton("✍️ Add Signature / Stamp", callback_data="hub:sign"),
            InlineKeyboardButton("🗂️ Organize Pages", callback_data="hub:organize"),
        ],
    ]

    # Preview buttons
    preview_targets = sorted(set(modified_pages or []))
    if preview_targets:
        if len(preview_targets) == 1:
            p = preview_targets[0]
            keyboard.append(
                [
                    InlineKeyboardButton(
                        f"👁️ Preview Edited Page (Page {p})",
                        callback_data=f"preview:{p}",
                    )
                ]
            )
        else:
            btns = [
                InlineKeyboardButton(f"👁️ Page {p}", callback_data=f"preview:{p}")
                for p in preview_targets[:6]
            ]
            for i in range(0, len(btns), 3):
                keyboard.append(btns[i : i + 3])
    else:
        keyboard.append(
            [InlineKeyboardButton("👁️ Preview Page 1", callback_data="preview:1")]
        )

    if can_undo:
        keyboard.append(
            [InlineKeyboardButton("↩️ Undo Last Edit", callback_data="undo:last")]
        )

    keyboard.append(
        [
            InlineKeyboardButton("📝 Export Word (.docx)", callback_data="hub:word"),
            InlineKeyboardButton("📊 Export Excel (.xlsx)", callback_data="hub:excel"),
        ]
    )
    keyboard.append(
        [
            InlineKeyboardButton("📥 Download PDF", callback_data="hub:download"),
            InlineKeyboardButton(
                "🔐 Download Encrypted PDF", callback_data="hub:download_enc"
            ),
        ]
    )
    return InlineKeyboardMarkup(keyboard)


def build_scope_keyboard(matching_pages: dict[int, int]) -> InlineKeyboardMarkup:
    total_matches = sum(matching_pages.values())
    keyboard = [
        [
            InlineKeyboardButton(
                f"🌐 All Pages ({total_matches} match{'es' if total_matches != 1 else ''})",
                callback_data="scope:all",
            )
        ]
    ]

    if len(matching_pages) <= 9:
        page_buttons = [
            InlineKeyboardButton(
                f"📄 Page {page_num} ({count})",
                callback_data=f"scope:page:{page_num}",
            )
            for page_num, count in sorted(matching_pages.items())
        ]
        for i in range(0, len(page_buttons), 3):
            keyboard.append(page_buttons[i : i + 3])
    else:
        keyboard.append(
            [
                InlineKeyboardButton(
                    "🔢 Enter Specific Page Number",
                    callback_data="scope:ask_page",
                )
            ]
        )

    return InlineKeyboardMarkup(keyboard)


def build_redact_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    "🔤 Exact Word / Phrase", callback_data="redact_mode:exact"
                )
            ],
            [
                InlineKeyboardButton(
                    "📱 All Phone Numbers", callback_data="redact_mode:phones"
                ),
                InlineKeyboardButton(
                    "📧 All Email Addresses", callback_data="redact_mode:emails"
                ),
            ],
            [InlineKeyboardButton("🔙 Back to Menu", callback_data="redact_mode:back")],
        ]
    )


def build_signature_placement_keyboard(total_pages: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    "↘️ Bottom Right (Last Page)", callback_data="sig_pos:br_last"
                ),
                InlineKeyboardButton(
                    "↙️ Bottom Left (Last Page)", callback_data="sig_pos:bl_last"
                ),
            ],
            [
                InlineKeyboardButton(
                    "↘️ Bottom Right (Page 1)", callback_data="sig_pos:br_p1"
                ),
                InlineKeyboardButton(
                    "📍 Above Anchor Text", callback_data="sig_pos:anchor"
                ),
            ],
            [InlineKeyboardButton("🔙 Back to Menu", callback_data="sig_pos:back")],
        ]
    )


def build_organize_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("🔄 Rotate Page(s)", callback_data="org:rotate"),
                InlineKeyboardButton("🗑️ Delete Page(s)", callback_data="org:delete"),
            ],
            [
                InlineKeyboardButton("✂️ Extract / Keep Page(s)", callback_data="org:extract"),
                InlineKeyboardButton("➕ Merge Another PDF", callback_data="org:merge"),
            ],
            [InlineKeyboardButton("🔙 Back to Menu", callback_data="org:back")],
        ]
    )


def build_zip_mode_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    "✏️ Single Find & Replace Rule", callback_data="zip_mode:single"
                )
            ],
            [
                InlineKeyboardButton(
                    "📑 Upload Bulk Excel (.xlsx)", callback_data="zip_mode:excel"
                )
            ],
            [
                InlineKeyboardButton(
                    "📥 Get Excel Template First", callback_data="zip_mode:template"
                )
            ],
        ]
    )


# ---------------------------------------------------------------------------
# Core PDF Inspection, Encryption & Image Merging
# ---------------------------------------------------------------------------


def inspect_pdf(pdf_path: str) -> tuple[str, str]:
    """
    Returns:
    - ('encrypted', 'Password required')
    - ('native', 'Editable native PDF')
    - ('scanned', 'Scanned/image-only PDF')
    - ('error', '<reason>')
    """
    try:
        doc = fitz.open(pdf_path)
        if doc.is_encrypted:
            doc.close()
            return "encrypted", "Password required"

        if len(doc) == 0:
            doc.close()
            return "error", "This PDF has no pages."

        has_text = any(page.get_text("text").strip() for page in doc)
        doc.close()

        if has_text:
            return "native", "Editable native PDF"
        return "scanned", "Scanned/image-only PDF"
    except Exception as e:
        return "error", f"Could not read the PDF file ({e})."


def unlock_pdf_file(
    encrypted_path: str, unlocked_path: str, password: str
) -> tuple[bool, str]:
    """Attempts to authenticate `encrypted_path` with `password` and writes an unlocked copy."""
    try:
        doc = fitz.open(encrypted_path)
        if not doc.is_encrypted:
            doc.save(unlocked_path)
            doc.close()
            return True, "Unlocked"

        auth_result = doc.authenticate(password)
        if not auth_result:
            doc.close()
            return False, "Incorrect password."

        doc.save(unlocked_path, garbage=4, deflate=True)
        doc.close()
        return True, "Unlocked"
    except Exception as e:
        return False, f"Failed to unlock PDF ({e})."


def encrypt_pdf_file(input_path: str, encrypted_path: str, password: str) -> None:
    """Encrypts `input_path` using AES-256 with `password`."""
    doc = fitz.open(input_path)
    try:
        perms = (
            fitz.PDF_PERM_ACCESSIBILITY
            | fitz.PDF_PERM_PRINT
            | fitz.PDF_PERM_COPY
        )
        doc.save(
            encrypted_path,
            encryption=fitz.PDF_ENCRYPT_AES_256,
            user_pw=password,
            owner_pw=f"{password}_owner",
            permissions=perms,
            garbage=4,
            deflate=True,
        )
    finally:
        doc.close()


def convert_images_to_pdf(image_paths: list[str], pdf_path: str) -> None:
    pdf_doc = fitz.open()
    page_width = 595.0

    try:
        for img_path in image_paths:
            img_doc = fitz.open(img_path)
            img_rect = img_doc[0].rect
            img_doc.close()

            if img_rect.width <= 0 or img_rect.height <= 0:
                continue

            scale = page_width / img_rect.width
            page_height = img_rect.height * scale
            page = pdf_doc.new_page(width=page_width, height=page_height)
            page.insert_image(page.rect, filename=img_path)

        if len(pdf_doc) == 0:
            raise ValueError("No valid image pages could be created.")

        pdf_doc.save(pdf_path, garbage=4, deflate=True)
    finally:
        pdf_doc.close()


def run_ocr_on_pdf(input_path: str, ocr_output_path: str, language: str) -> bool:
    src_doc = fitz.open(input_path)
    ocr_doc = fitz.open()

    try:
        for page in src_doc:
            pix = page.get_pixmap(dpi=300, colorspace=fitz.csRGB, alpha=False)
            ocr_pdf_bytes = pix.pdfocr_tobytes(language=language)
            page_pdf = fitz.open("pdf", ocr_pdf_bytes)
            ocr_doc.insert_pdf(page_pdf)
            page_pdf.close()

        has_detected_text = any(page.get_text("text").strip() for page in ocr_doc)
        if has_detected_text:
            ocr_doc.save(ocr_output_path, garbage=4, deflate=True)
        return has_detected_text
    finally:
        ocr_doc.close()
        src_doc.close()


# ---------------------------------------------------------------------------
# Font & Style Resolution Helpers
# ---------------------------------------------------------------------------


def parse_span_style(span: dict, fallback_rect: fitz.Rect) -> dict:
    size = float(span.get("size") or (fallback_rect.height * 0.8))
    raw_font = span.get("font", "")
    clean_font = raw_font.split("+", 1)[-1] if "+" in raw_font else raw_font
    flags = int(span.get("flags", 0))

    color_int = int(span.get("color", 0))
    r = ((color_int >> 16) & 255) / 255.0
    g = ((color_int >> 8) & 255) / 255.0
    b = (color_int & 255) / 255.0

    origin = span.get("origin")
    baseline_y = (
        float(origin[1])
        if origin and len(origin) >= 2
        else fallback_rect.y1 - (size * 0.18)
    )

    return {
        "raw_font": raw_font,
        "clean_font": clean_font,
        "flags": flags,
        "size": size,
        "color": (r, g, b),
        "baseline_y": baseline_y,
    }


def classify_base14_font(clean_font: str, flags: int) -> str:
    name = clean_font.lower()
    is_italic = bool(flags & 2) or any(
        k in name for k in ("italic", "oblique", "slant", "-it", "_it")
    )
    is_bold = bool(flags & 16) or any(
        k in name for k in ("bold", "black", "heavy", "semibold", "demi", "-bd", "_bd")
    )
    is_mono = bool(flags & 8) or any(
        k in name for k in ("cour", "mono", "consola", "menlo", "typewriter", "code")
    )
    is_serif = bool(flags & 4) or any(
        k in name
        for k in (
            "times",
            "tiro",
            "georgia",
            "garamond",
            "cambria",
            "palatino",
            "book",
            "serif",
            "century",
            "minion",
        )
    )

    if is_mono:
        return (
            "cobi"
            if (is_bold and is_italic)
            else ("cobo" if is_bold else ("coit" if is_italic else "cour"))
        )
    if is_serif:
        return (
            "tibi"
            if (is_bold and is_italic)
            else ("tibo" if is_bold else ("tiit" if is_italic else "tiro"))
        )
    return (
        "hebi"
        if (is_bold and is_italic)
        else ("hebo" if is_bold else ("heit" if is_italic else "helv"))
    )


def resolve_font_for_text(
    doc: fitz.Document,
    page: fitz.Page,
    style: dict,
    text: str,
    embedded_font_cache: dict[str, bytes | None],
) -> dict:
    raw_font = style["raw_font"]
    clean_font = style["clean_font"]
    flags = style["flags"]

    if raw_font and "glyphless" not in raw_font.lower():
        if raw_font not in embedded_font_cache:
            extracted_buf = None
            for font_info in page.get_fonts(full=True):
                xref, _ext, _ftype, basefont, _name, _enc, _ref = font_info
                if basefont == raw_font or basefont.endswith(f"+{clean_font}"):
                    try:
                        _, font_ext, _, buf = doc.extract_font(xref)
                        if buf and font_ext in ("ttf", "otf", "cff", "pfb"):
                            extracted_buf = buf
                            break
                    except Exception:
                        pass
            embedded_font_cache[raw_font] = extracted_buf

        buf = embedded_font_cache.get(raw_font)
        if buf:
            try:
                test_font = fitz.Font(fontbuffer=buf)
                has_all_glyphs = all(
                    test_font.has_glyph(ord(ch)) for ch in text if not ch.isspace()
                )
                if has_all_glyphs:
                    safe_name = f"emb_{abs(hash(raw_font)) % 100000}"
                    return {
                        "fontname": safe_name,
                        "fontbuffer": buf,
                        "fontfile": None,
                        "label": f"{clean_font} (Embedded)",
                    }
            except Exception:
                pass

    if not text.isascii():
        uni_path = find_unicode_font_path()
        if uni_path:
            return {
                "fontname": "custom_uni",
                "fontbuffer": None,
                "fontfile": uni_path,
                "label": os.path.basename(uni_path),
            }

    base14_code = classify_base14_font(clean_font, flags)
    return {
        "fontname": base14_code,
        "fontbuffer": None,
        "fontfile": None,
        "label": BASE14_LABELS.get(base14_code, base14_code),
    }


def measure_text_width(text: str, font_spec: dict, fontsize: float) -> float:
    if not text:
        return 0.0
    try:
        if font_spec["fontbuffer"] is not None:
            font_obj = fitz.Font(fontbuffer=font_spec["fontbuffer"])
        elif font_spec["fontfile"] is not None:
            font_obj = fitz.Font(fontfile=font_spec["fontfile"])
        else:
            font_obj = fitz.Font(font_spec["fontname"])
        return float(font_obj.text_length(text, fontsize=fontsize))
    except Exception:
        return len(text) * fontsize * 0.52


def sample_scanned_colors(
    page: fitz.Page, rect: fitz.Rect
) -> tuple[tuple[float, float, float], tuple[float, float, float]]:
    try:
        clip = fitz.Rect(
            max(0.0, rect.x0 - 3.0),
            max(0.0, rect.y0 - 3.0),
            min(float(page.rect.width), rect.x1 + 3.0),
            min(float(page.rect.height), rect.y1 + 3.0),
        )
        if clip.width < 2 or clip.height < 2:
            return (1.0, 1.0, 1.0), (0.0, 0.0, 0.0)

        pix = page.get_pixmap(clip=clip, dpi=150, colorspace=fitz.csRGB, alpha=False)
        w, h = pix.width, pix.height
        samples = pix.samples

        border_pixels = []
        interior_pixels = []
        for y in range(h):
            for x in range(w):
                idx = (y * w + x) * 3
                rgb = (samples[idx], samples[idx + 1], samples[idx + 2])
                if x <= 1 or x >= w - 2 or y <= 1 or y >= h - 2:
                    border_pixels.append(rgb)
                else:
                    interior_pixels.append(rgb)

        if border_pixels:
            border_pixels.sort(key=lambda c: c[0] + c[1] + c[2])
            mid_bg = border_pixels[len(border_pixels) // 2]
            bg_color = (mid_bg[0] / 255.0, mid_bg[1] / 255.0, mid_bg[2] / 255.0)
        else:
            bg_color = (1.0, 1.0, 1.0)

        fg_color = (0.0, 0.0, 0.0)
        if interior_pixels:
            interior_pixels.sort(key=lambda c: c[0] + c[1] + c[2])
            darkest = interior_pixels[max(0, len(interior_pixels) // 20)]
            if sum(darkest) < 420:
                fg_color = (
                    darkest[0] / 255.0,
                    darkest[1] / 255.0,
                    darkest[2] / 255.0,
                )

        return bg_color, fg_color
    except Exception:
        return (1.0, 1.0, 1.0), (0.0, 0.0, 0.0)


# ---------------------------------------------------------------------------
# Text Search, Reflow & Word-Wrapping Engine
# ---------------------------------------------------------------------------


def find_matches_by_page(pdf_path: str, search_text: str) -> tuple[int, dict[int, int]]:
    doc = fitz.open(pdf_path)
    total_pages = len(doc)
    matching_pages: dict[int, int] = {}

    for page_num, page in enumerate(doc, start=1):
        matches = page.search_for(search_text)
        if matches:
            matching_pages[page_num] = len(matches)

    doc.close()
    return total_pages, matching_pages


def find_containing_line(
    rawdict: dict, match_rect: fitz.Rect
) -> tuple[int, int, dict] | None:
    best_entry = None
    best_area = 0.0

    for b_idx, block in enumerate(rawdict.get("blocks", [])):
        if block.get("type") != 0:
            continue
        for l_idx, line in enumerate(block.get("lines", [])):
            line_rect = fitz.Rect(line["bbox"])
            inter = line_rect & match_rect
            if not inter.is_empty:
                area = inter.get_area()
                if area > best_area:
                    best_area = area
                    best_entry = (b_idx, l_idx, line)

    return best_entry


def compute_line_baseline(line: dict) -> float:
    spans = line.get("spans", [])
    if spans:
        style = parse_span_style(spans[0], fitz.Rect(line["bbox"]))
        return style["baseline_y"]
    bbox = line["bbox"]
    return float(bbox[3]) - (float(bbox[3] - bbox[1]) * 0.18)


def compute_block_line_step(block: dict, fallback_size: float) -> float:
    lines = block.get("lines", [])
    if len(lines) >= 2:
        baselines = [compute_line_baseline(l) for l in lines]
        diffs = [
            baselines[i + 1] - baselines[i]
            for i in range(len(baselines) - 1)
            if baselines[i + 1] > baselines[i] + 2.0
        ]
        if diffs:
            diffs.sort()
            return diffs[len(diffs) // 2]
    return fallback_size * 1.25


def compute_line_wrap_bounds(
    page: fitz.Page, rawdict: dict, block: dict, line: dict
) -> tuple[float, float]:
    lines = block.get("lines", [])
    line_x0 = float(line["bbox"][0])
    line_x1 = float(line["bbox"][2])
    line_y0 = float(line["bbox"][1])
    line_y1 = float(line["bbox"][3])

    if len(lines) >= 2:
        subsequent_x0 = [float(l["bbox"][0]) for l in lines[1:]]
        candidate_left = min(subsequent_x0)
        wrap_left_x = (
            candidate_left if candidate_left <= line_x0 + 36.0 else line_x0
        )
    else:
        wrap_left_x = line_x0
    wrap_left_x = max(14.0, wrap_left_x)

    page_safe_right = page.rect.width - 14.0
    default_margin_right = min(page_safe_right, max(line_x1, page.rect.width - 36.0))

    if len(lines) >= 2:
        block_max_x1 = max(float(l["bbox"][2]) for l in lines)
        if block_max_x1 < page.rect.width * 0.72:
            wrap_right_x = min(page_safe_right, max(line_x1, block_max_x1 + 2.0))
        else:
            wrap_right_x = min(
                page_safe_right, max(line_x1, block_max_x1, default_margin_right)
            )
    else:
        nearest_right_x0 = None
        for other_b in rawdict.get("blocks", []):
            if other_b.get("type") != 0 or other_b is block:
                continue
            ob_x0, ob_y0, _ob_x1, ob_y1 = other_b["bbox"]
            if (
                ob_x0 > line_x1 + 4.0
                and ob_y0 < line_y1 - 2.0
                and ob_y1 > line_y0 + 2.0
            ):
                if nearest_right_x0 is None or ob_x0 < nearest_right_x0:
                    nearest_right_x0 = float(ob_x0)

        if nearest_right_x0 is not None:
            wrap_right_x = max(line_x1, nearest_right_x0 - 8.0)
        else:
            wrap_right_x = default_margin_right

    wrap_right_x = max(wrap_right_x, wrap_left_x + 40.0)
    return wrap_left_x, wrap_right_x


def build_wrapped_draw_ops(
    styled_chars: list[tuple[str, dict, float, tuple]],
    start_x: float,
    start_y: float,
    wrap_left_x: float,
    wrap_right_x: float,
    line_step_y: float,
) -> tuple[list[dict], int]:
    tokens: list[dict] = []
    word_frags: list[list] = []

    def flush_word() -> None:
        nonlocal word_frags
        if not word_frags:
            return
        total_w = sum(
            measure_text_width(frag[0], frag[1], frag[2]) for frag in word_frags
        )
        tokens.append(
            {
                "type": "word",
                "frags": [(f[0], f[1], f[2], f[3]) for f in word_frags],
                "width": total_w,
            }
        )
        word_frags = []

    for ch, f_spec, size, color in styled_chars:
        if ch.isspace():
            flush_word()
            space_w = measure_text_width(ch, f_spec, size)
            tokens.append({"type": "space", "width": space_w})
        else:
            if (
                word_frags
                and word_frags[-1][1]["fontname"] == f_spec["fontname"]
                and word_frags[-1][1]["fontfile"] == f_spec["fontfile"]
                and word_frags[-1][1]["fontbuffer"] == f_spec["fontbuffer"]
                and abs(word_frags[-1][2] - size) < 0.05
                and word_frags[-1][3] == color
            ):
                word_frags[-1][0] += ch
            else:
                word_frags.append([ch, f_spec, size, color])

    flush_word()

    draw_ops: list[dict] = []
    cursor_x = start_x
    cursor_y = start_y
    wrapped_lines = 0
    at_line_start = abs(start_x - wrap_left_x) <= 1.0
    max_line_width = max(wrap_right_x - wrap_left_x, 30.0)

    for tok in tokens:
        if tok["type"] == "space":
            if not at_line_start:
                cursor_x += tok["width"]
            continue

        word_w = tok["width"]
        if not at_line_start and (cursor_x + word_w > wrap_right_x + 0.5):
            wrapped_lines += 1
            cursor_x = wrap_left_x
            cursor_y += line_step_y
            at_line_start = True

        if word_w > max_line_width:
            for text_seg, f_spec, size, color in tok["frags"]:
                for ch in text_seg:
                    ch_w = measure_text_width(ch, f_spec, size)
                    if not at_line_start and (cursor_x + ch_w > wrap_right_x + 0.5):
                        wrapped_lines += 1
                        cursor_x = wrap_left_x
                        cursor_y += line_step_y
                        at_line_start = True
                    draw_ops.append(
                        {
                            "point": fitz.Point(cursor_x, cursor_y),
                            "text": ch,
                            "font_spec": f_spec,
                            "size": size,
                            "color": color,
                        }
                    )
                    cursor_x += ch_w
                    at_line_start = False
        else:
            for text_seg, f_spec, size, color in tok["frags"]:
                draw_ops.append(
                    {
                        "point": fitz.Point(cursor_x, cursor_y),
                        "text": text_seg,
                        "font_spec": f_spec,
                        "size": size,
                        "color": color,
                    }
                )
                cursor_x += measure_text_width(text_seg, f_spec, size)
            at_line_start = False

    return draw_ops, wrapped_lines


def char_overlaps_match(c_x0: float, c_x1: float, m_rect: fitz.Rect) -> bool:
    ov = min(c_x1, float(m_rect.x1)) - max(c_x0, float(m_rect.x0))
    if ov <= 0.0:
        return False
    c_w = max(c_x1 - c_x0, 0.01)
    m_w = max(float(m_rect.width), 0.01)
    return (ov / c_w) >= 0.35 or (ov / m_w) >= 0.50


def build_reflowed_line_operations(
    doc: fitz.Document,
    page: fitz.Page,
    rawdict: dict,
    block: dict,
    line: dict,
    line_matches: list[fitz.Rect],
    new_text: str,
    y_offset: float,
    is_scanned: bool,
    embedded_font_cache: dict[str, bytes | None],
) -> tuple[fitz.Rect, tuple[float, float, float], list[dict], list[str], int, float]:
    line_matches = sorted(line_matches, key=lambda r: r.x0)
    first_match = line_matches[0]
    spans = sorted(line.get("spans", []), key=lambda s: s["bbox"][0])

    affected_spans = [s for s in spans if s["bbox"][2] > first_match.x0 + 0.1]
    if not affected_spans:
        affected_spans = spans

    line_end_x = max(s["bbox"][2] for s in affected_spans)
    redact_y0 = min(s["bbox"][1] for s in affected_spans)
    redact_y1 = max(s["bbox"][3] for s in affected_spans)
    min_size = min(float(s.get("size", 10.0)) for s in affected_spans)
    max_size = max(float(s.get("size", 10.0)) for s in affected_spans)

    redact_rect = fitz.Rect(first_match.x0, redact_y0, line_end_x, redact_y1)
    if redact_rect.height > min_size * 1.15:
        redact_rect.y0 += 0.3
        redact_rect.y1 -= 0.3

    if is_scanned:
        bg_fill, scanned_ink = sample_scanned_colors(page, redact_rect)
    else:
        bg_fill, scanned_ink = (1.0, 1.0, 1.0), None

    styled_chars: list[tuple[str, dict, float, tuple]] = []
    detected_styles: list[str] = []
    emitted_matches = [False] * len(line_matches)
    base_baseline_y = compute_line_baseline(line) + y_offset

    for span in affected_spans:
        style = parse_span_style(span, first_match)
        effective_color = scanned_ink if scanned_ink is not None else style["color"]
        chars = span.get("chars", [])

        if not chars:
            span_text = span.get("text", "")
            span_x0 = float(span["bbox"][0])
            if span_x0 >= first_match.x0 - 0.5 and span_text:
                f_spec = resolve_font_for_text(
                    doc, page, style, span_text, embedded_font_cache
                )
                for ch in span_text:
                    styled_chars.append((ch, f_spec, style["size"], effective_color))
            continue

        for ch_info in chars:
            c_bbox = ch_info["bbox"]
            c_x0, c_x1 = float(c_bbox[0]), float(c_bbox[2])

            matched_idx = None
            for idx, m_rect in enumerate(line_matches):
                if char_overlaps_match(c_x0, c_x1, m_rect):
                    matched_idx = idx
                    break

            if matched_idx is None and c_x1 <= first_match.x0 + 0.35:
                continue

            if matched_idx is not None:
                if not emitted_matches[matched_idx]:
                    emitted_matches[matched_idx] = True
                    f_spec = resolve_font_for_text(
                        doc, page, style, new_text, embedded_font_cache
                    )
                    style_tag = f"{f_spec['label']}, {style['size']:.1f} pt"
                    if style_tag not in detected_styles:
                        detected_styles.append(style_tag)

                    for ch in new_text:
                        styled_chars.append(
                            (ch, f_spec, style["size"], effective_color)
                        )
            else:
                ch_char = ch_info["c"]
                f_spec = resolve_font_for_text(
                    doc, page, style, ch_char, embedded_font_cache
                )
                styled_chars.append((ch_char, f_spec, style["size"], effective_color))

    if not all(emitted_matches):
        fallback_style = parse_span_style(affected_spans[0], first_match)
        effective_color = (
            scanned_ink if scanned_ink is not None else fallback_style["color"]
        )
        f_spec = resolve_font_for_text(
            doc, page, fallback_style, new_text, embedded_font_cache
        )
        for idx, was_emitted in enumerate(emitted_matches):
            if not was_emitted:
                for ch in new_text:
                    styled_chars.insert(
                        0, (ch, f_spec, fallback_style["size"], effective_color)
                    )

    wrap_left_x, wrap_right_x = compute_line_wrap_bounds(page, rawdict, block, line)
    line_step_y = compute_block_line_step(block, max_size)

    draw_ops, wrapped_lines = build_wrapped_draw_ops(
        styled_chars=styled_chars,
        start_x=first_match.x0,
        start_y=base_baseline_y,
        wrap_left_x=wrap_left_x,
        wrap_right_x=wrap_right_x,
        line_step_y=line_step_y,
    )

    return redact_rect, bg_fill, draw_ops, detected_styles, wrapped_lines, line_step_y


def build_shifted_untouched_line_operations(
    doc: fitz.Document,
    page: fitz.Page,
    line: dict,
    y_offset: float,
    embedded_font_cache: dict[str, bytes | None],
) -> tuple[fitz.Rect, list[dict]]:
    line_rect = fitz.Rect(line["bbox"])
    spans = sorted(line.get("spans", []), key=lambda s: s["bbox"][0])
    min_size = min((float(s.get("size", 10.0)) for s in spans), default=10.0)

    if line_rect.height > min_size * 1.15:
        line_rect.y0 += 0.3
        line_rect.y1 -= 0.3

    draw_ops: list[dict] = []
    for span in spans:
        style = parse_span_style(span, line_rect)
        chars = span.get("chars", [])
        if chars:
            span_text = "".join(c["c"] for c in chars)
            start_x = (
                float(chars[0]["origin"][0])
                if chars[0].get("origin")
                else float(span["bbox"][0])
            )
        else:
            span_text = span.get("text", "")
            start_x = float(span["bbox"][0])

        if not span_text:
            continue

        f_spec = resolve_font_for_text(
            doc, page, style, span_text, embedded_font_cache
        )
        draw_ops.append(
            {
                "point": fitz.Point(start_x, style["baseline_y"] + y_offset),
                "text": span_text,
                "font_spec": f_spec,
                "size": style["size"],
                "color": style["color"],
            }
        )

    return line_rect, draw_ops


def replace_text_in_pdf(
    input_path: str,
    output_path: str,
    old_text: str,
    new_text: str,
    is_scanned: bool = False,
    target_page: int | None = None,
) -> tuple[int, list[int], list[str], int, bool]:
    doc = fitz.open(input_path)
    replacements = 0
    modified_pages: list[int] = []
    detected_styles: list[str] = []
    embedded_font_cache: dict[str, bytes | None] = {}
    wrapped_lines_total = 0
    page_bottom_overflow = False

    image_redact_mode = (
        fitz.PDF_REDACT_IMAGE_PIXELS if is_scanned else fitz.PDF_REDACT_IMAGE_NONE
    )

    for page_num, page in enumerate(doc, start=1):
        if target_page is not None and page_num != target_page:
            continue

        matches = page.search_for(old_text)
        if not matches:
            continue

        modified_pages.append(page_num)
        rawdict = page.get_text("rawdict")

        blocks_to_reflow: dict[int, dict[int, list[fitz.Rect]]] = {}
        unmapped_matches: list[fitz.Rect] = []

        for rect in matches:
            found_line = find_containing_line(rawdict, rect)
            if found_line is not None:
                b_idx, l_idx, _line_obj = found_line
                blocks_to_reflow.setdefault(b_idx, {}).setdefault(l_idx, []).append(rect)
            else:
                unmapped_matches.append(rect)

        all_draw_ops: list[dict] = []

        for b_idx, line_map in blocks_to_reflow.items():
            block_obj = rawdict["blocks"][b_idx]
            block_lines = block_obj.get("lines", [])
            first_edited_l_idx = min(line_map.keys())
            cumulative_y_offset = 0.0

            for l_idx in range(first_edited_l_idx, len(block_lines)):
                line_obj = block_lines[l_idx]

                if l_idx in line_map:
                    line_matches = line_map[l_idx]
                    (
                        redact_rect,
                        bg_fill,
                        line_ops,
                        line_styles,
                        wrapped_lines,
                        line_step_y,
                    ) = build_reflowed_line_operations(
                        doc,
                        page,
                        rawdict,
                        block_obj,
                        line_obj,
                        line_matches,
                        new_text,
                        cumulative_y_offset,
                        is_scanned,
                        embedded_font_cache,
                    )
                    page.add_redact_annot(redact_rect, fill=bg_fill)
                    all_draw_ops.extend(line_ops)
                    replacements += len(line_matches)
                    wrapped_lines_total += wrapped_lines
                    cumulative_y_offset += wrapped_lines * line_step_y

                    for s in line_styles:
                        if s not in detected_styles:
                            detected_styles.append(s)

                elif cumulative_y_offset > 0.1 and not is_scanned:
                    redact_rect, shifted_ops = build_shifted_untouched_line_operations(
                        doc, page, line_obj, cumulative_y_offset, embedded_font_cache
                    )
                    page.add_redact_annot(redact_rect, fill=(1, 1, 1))
                    all_draw_ops.extend(shifted_ops)

        for rect in unmapped_matches:
            fallback_style = parse_span_style({}, rect)
            f_spec = resolve_font_for_text(
                doc, page, fallback_style, new_text, embedded_font_cache
            )
            bg_fill = (
                sample_scanned_colors(page, rect)[0] if is_scanned else (1.0, 1.0, 1.0)
            )
            page.add_redact_annot(rect, fill=bg_fill)
            all_draw_ops.append(
                {
                    "point": fitz.Point(rect.x0, fallback_style["baseline_y"]),
                    "text": new_text,
                    "font_spec": f_spec,
                    "size": fallback_style["size"],
                    "color": fallback_style["color"],
                }
            )
            replacements += 1

        if all_draw_ops:
            max_y = max(op["point"].y for op in all_draw_ops)
            if max_y > page.rect.height - 18.0:
                page_bottom_overflow = True

        page.apply_redactions(images=image_redact_mode)

        for op in all_draw_ops:
            f_spec = op["font_spec"]
            insert_kwargs = {
                "fontsize": op["size"],
                "fontname": f_spec["fontname"],
                "color": op["color"],
            }
            if f_spec["fontbuffer"] is not None:
                insert_kwargs["fontbuffer"] = f_spec["fontbuffer"]
            elif f_spec["fontfile"] is not None:
                insert_kwargs["fontfile"] = f_spec["fontfile"]

            page.insert_text(op["point"], op["text"], **insert_kwargs)

    doc.save(output_path, garbage=4, deflate=True)
    doc.close()
    return (
        replacements,
        modified_pages,
        detected_styles,
        wrapped_lines_total,
        page_bottom_overflow,
    )


# ---------------------------------------------------------------------------
# Feature 2: Targeted Table-Cell Editor
# ---------------------------------------------------------------------------


def deduplicate_tables(tables: list) -> list:
    if len(tables) <= 1:
        return tables
    rects = [fitz.Rect(t.bbox) for t in tables]
    kept = []
    for i, t in enumerate(tables):
        r_i = rects[i]
        area_i = max(r_i.get_area(), 1.0)
        is_nested = False
        for j, r_j in enumerate(rects):
            if i == j:
                continue
            if r_j.get_area() > area_i:
                inter = r_i & r_j
                if not inter.is_empty and (inter.get_area() / area_i) > 0.85:
                    is_nested = True
                    break
        if not is_nested:
            kept.append(t)
    return kept


def scan_pdf_tables(pdf_path: str) -> dict[int, list[dict]]:
    """Returns {1_based_page_num: [{'index': 1, 'rows': R, 'cols': C, 'preview': str}, ...]}."""
    doc = fitz.open(pdf_path)
    result: dict[int, list[dict]] = {}
    try:
        for page_num, page in enumerate(doc, start=1):
            tf = page.find_tables()
            tables = deduplicate_tables(tf.tables if tf else [])
            if not tables:
                continue
            page_tables = []
            for idx, tbl in enumerate(tables, start=1):
                extracted = tbl.extract()
                preview_lines = []
                for r_i, row in enumerate(extracted[:5], start=1):
                    clean_cells = [
                        (c or "").replace("\n", " ").strip()[:18] for c in row[:6]
                    ]
                    preview_lines.append(f"Row {r_i}: {' | '.join(clean_cells)}")
                if len(extracted) > 5:
                    preview_lines.append(f"... ({len(extracted)} rows total)")
                page_tables.append(
                    {
                        "index": idx,
                        "rows": tbl.row_count,
                        "cols": tbl.col_count,
                        "preview": "\n".join(preview_lines),
                    }
                )
            result[page_num] = page_tables
    finally:
        doc.close()
    return result


def edit_table_cell_in_pdf(
    input_path: str,
    output_path: str,
    page_num: int,
    table_index: int,
    row_num: int,
    col_num: int,
    new_value: str,
    is_scanned: bool = False,
) -> None:
    """
    Replaces the text inside a single table cell `(row_num, col_num)` (1-based)
    without disturbing surrounding borders or neighboring columns.
    """
    doc = fitz.open(input_path)
    embedded_font_cache: dict[str, bytes | None] = {}
    image_redact_mode = (
        fitz.PDF_REDACT_IMAGE_PIXELS if is_scanned else fitz.PDF_REDACT_IMAGE_NONE
    )

    try:
        page = doc[page_num - 1]
        tf = page.find_tables()
        tables = deduplicate_tables(tf.tables if tf else [])
        if table_index < 1 or table_index > len(tables):
            raise ValueError("Selected table could not be found.")

        tbl = tables[table_index - 1]
        if row_num < 1 or row_num > tbl.row_count or col_num < 1 or col_num > tbl.col_count:
            raise ValueError("Cell coordinates out of range.")

        raw_cell = tbl.rows[row_num - 1].cells[col_num - 1]
        if raw_cell is None:
            raise ValueError("Selected cell is part of a merged region with no independent box.")

        cell_rect = fitz.Rect(raw_cell)
        # Shrink inward slightly so table grid borders are never erased
        inner_rect = fitz.Rect(
            cell_rect.x0 + 1.2,
            cell_rect.y0 + 1.2,
            max(cell_rect.x0 + 4.0, cell_rect.x1 - 1.2),
            max(cell_rect.y0 + 4.0, cell_rect.y1 - 1.2),
        )

        # Inspect existing span inside cell to match font, size, color, and alignment
        best_span = None
        best_area = 0.0
        span_x1_max = None
        text_dict = page.get_text("dict", clip=cell_rect)
        for block in text_dict.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    if not span.get("text", "").strip():
                        continue
                    s_rect = fitz.Rect(span["bbox"])
                    inter = s_rect & cell_rect
                    if not inter.is_empty and inter.get_area() > best_area:
                        best_area = inter.get_area()
                        best_span = span
                    if span_x1_max is None or s_rect.x1 > span_x1_max:
                        span_x1_max = float(s_rect.x1)

        if best_span is not None:
            style = parse_span_style(best_span, inner_rect)
        else:
            style = parse_span_style({}, inner_rect)
            style["size"] = min(10.0, max(7.0, inner_rect.height * 0.55))

        if is_scanned:
            bg_fill, scanned_ink = sample_scanned_colors(page, inner_rect)
            if scanned_ink is not None:
                style["color"] = scanned_ink
        else:
            bg_fill = (1.0, 1.0, 1.0)

        f_spec = resolve_font_for_text(
            doc, page, style, new_value, embedded_font_cache
        )
        new_w = measure_text_width(new_value, f_spec, style["size"])

        # Preserve right-alignment if existing text was flush right
        is_right_aligned = (
            span_x1_max is not None
            and (cell_rect.x1 - span_x1_max) < 10.0
            and (span_x1_max - cell_rect.x0) > cell_rect.width * 0.45
        )
        if is_right_aligned:
            draw_x = max(inner_rect.x0 + 2.0, inner_rect.x1 - 3.0 - new_w)
        else:
            draw_x = inner_rect.x0 + 3.0

        # Center vertically inside the cell
        draw_y = (
            best_span["origin"][1]
            if best_span and best_span.get("origin")
            else (inner_rect.y0 + inner_rect.y1) * 0.5 + (style["size"] * 0.35)
        )

        page.add_redact_annot(inner_rect, fill=bg_fill)
        page.apply_redactions(images=image_redact_mode)

        if new_value:
            insert_kwargs = {
                "fontsize": style["size"],
                "fontname": f_spec["fontname"],
                "color": style["color"],
            }
            if f_spec["fontbuffer"] is not None:
                insert_kwargs["fontbuffer"] = f_spec["fontbuffer"]
            elif f_spec["fontfile"] is not None:
                insert_kwargs["fontfile"] = f_spec["fontfile"]
            page.insert_text(fitz.Point(draw_x, draw_y), new_value, **insert_kwargs)

        doc.save(output_path, garbage=4, deflate=True)
    finally:
        doc.close()


# ---------------------------------------------------------------------------
# Feature 3: Bulk Find & Replace via Excel Template
# ---------------------------------------------------------------------------


def generate_bulk_replace_template(xlsx_path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Replacements"

    headers = ["Find_Text", "Replace_With", "Page_Number (Optional)"]
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=text)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    ws.row_dimensions[1].height = 24
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 24

    for r in range(2, 52):
        for c in range(1, 4):
            ws.cell(row=r, column=c).border = border

    info_ws = wb.create_sheet(title="Instructions")
    info_ws["A1"] = "How to use Bulk Find & Replace:"
    info_ws["A1"].font = Font(name="Calibri", size=12, bold=True)
    info_ws["A3"] = "1. Open the 'Replacements' tab."
    info_ws["A4"] = "2. Enter the exact text to find in Column A (Find_Text)."
    info_ws["A5"] = "3. Enter the new text in Column B (Replace_With). Leave Column B empty to delete the text."
    info_ws["A6"] = "4. Optionally enter a page number (1, 2, 3...) in Column C, or leave blank to replace across all pages."
    info_ws["A7"] = "5. Save this Excel file and upload it back to the Telegram bot."
    info_ws.column_dimensions["A"].width = 85

    wb.save(xlsx_path)


def parse_bulk_replace_excel(xlsx_path: str) -> list[tuple[str, str, int | None]]:
    wb = load_workbook(xlsx_path, data_only=True)
    ws = wb["Replacements"] if "Replacements" in wb.sheetnames else wb.active
    rules: list[tuple[str, str, int | None]] = []

    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        find_val = str(row[0]).strip()
        if not find_val:
            continue
        replace_val = "" if (len(row) < 2 or row[1] is None) else str(row[1])
        target_page = None
        if len(row) >= 3 and row[2] is not None:
            raw_p = str(row[2]).strip()
            if raw_p.isdigit() and int(raw_p) >= 1:
                target_page = int(raw_p)
        rules.append((find_val, replace_val, target_page))

    wb.close()
    return rules


def apply_bulk_rules_to_pdf(
    input_path: str,
    output_path: str,
    rules: list[tuple[str, str, int | None]],
    is_scanned: bool = False,
) -> tuple[int, int, list[int]]:
    """
    Applies a list of `(find_text, replace_with, target_page)` rules sequentially.
    Returns `(rules_matched, total_replacements, sorted_modified_pages)`.
    """
    temp_a = f"{output_path}_b1.pdf"
    temp_b = f"{output_path}_b2.pdf"
    current_in = input_path
    rules_matched = 0
    total_replacements = 0
    all_modified_pages: set[int] = set()

    try:
        for idx, (find_txt, rep_txt, t_page) in enumerate(rules):
            next_out = temp_a if (idx % 2 == 0) else temp_b
            count, mod_pages, _styles, _wrap, _btm = replace_text_in_pdf(
                current_in, next_out, find_txt, rep_txt, is_scanned, t_page
            )
            if count > 0:
                rules_matched += 1
                total_replacements += count
                all_modified_pages.update(mod_pages)
            current_in = next_out

        if current_in != input_path and os.path.exists(current_in):
            os.replace(current_in, output_path)
        else:
            doc = fitz.open(input_path)
            doc.save(output_path)
            doc.close()
    finally:
        for p in (temp_a, temp_b):
            if os.path.exists(p):
                os.remove(p)

    return rules_matched, total_replacements, sorted(all_modified_pages)


# ---------------------------------------------------------------------------
# Feature 4: True Permanent Blackout / Data Sanitization
# ---------------------------------------------------------------------------

PHONE_REGEX = re.compile(
    r"(?:\+?\d{1,3}[-.\s]?)?(?:\(?\d{2,5}\)?[-.\s]?){2,4}\d{2,5}"
)
EMAIL_REGEX = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")


def permanent_redact_in_pdf(
    input_path: str,
    output_path: str,
    mode: str,
    target_text: str = "",
) -> tuple[int, list[int]]:
    """
    Permanently blacks out matching text or regex patterns (`fill=(0,0,0)`) and strips
    both vector text and underlying raster pixels.
    """
    doc = fitz.open(input_path)
    redacted_count = 0
    modified_pages: list[int] = []

    try:
        for page_num, page in enumerate(doc, start=1):
            rects_to_blackout: list[fitz.Rect] = []

            if mode == "exact" and target_text:
                rects_to_blackout.extend(page.search_for(target_text))
            elif mode in ("phones", "emails"):
                pattern = PHONE_REGEX if mode == "phones" else EMAIL_REGEX
                words = page.get_text("words")
                for w in words:
                    w_text = str(w[4])
                    if mode == "phones":
                        digits = re.sub(r"\D", "", w_text)
                        if 8 <= len(digits) <= 15 and pattern.search(w_text):
                            rects_to_blackout.append(fitz.Rect(w[0], w[1], w[2], w[3]))
                    else:
                        if pattern.search(w_text):
                            rects_to_blackout.append(fitz.Rect(w[0], w[1], w[2], w[3]))

            if not rects_to_blackout:
                continue

            modified_pages.append(page_num)
            for rect in rects_to_blackout:
                page.add_redact_annot(rect, fill=(0, 0, 0))
                redacted_count += 1

            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)

        doc.save(output_path, garbage=4, deflate=True)
    finally:
        doc.close()

    return redacted_count, modified_pages


# ---------------------------------------------------------------------------
# Feature 5: Auto-Transparent Signature & Stamp Placer
# ---------------------------------------------------------------------------


def make_transparent_signature_png(raw_image_path: str, out_png_path: str) -> None:
    """
    Converts white/light paper background into a clean transparent alpha channel
    and crops tightly around the ink/stamp strokes.
    """
    img = Image.open(raw_image_path).convert("RGBA")
    pixels = img.getdata()
    new_pixels = []

    for r, g, b, a in pixels:
        if a == 0:
            new_pixels.append((r, g, b, 0))
            continue
        lum = 0.299 * r + 0.587 * g + 0.114 * b
        sat = max(r, g, b) - min(r, g, b)
        if lum > 205 and sat < 35:
            new_pixels.append((r, g, b, 0))
        elif lum > 170 and sat < 35:
            alpha = int(255 * (205 - lum) / 35.0)
            new_pixels.append((r, g, b, max(0, min(255, alpha))))
        else:
            new_pixels.append((r, g, b, 255))

    img.putdata(new_pixels)
    bbox = img.getbbox()
    if bbox:
        img = img.crop(bbox)
    img.save(out_png_path, "PNG")


def place_signature_on_pdf(
    input_path: str,
    output_path: str,
    sig_png_path: str,
    placement_mode: str,
    anchor_text: str = "",
) -> tuple[bool, int, str]:
    """
    Places the transparent signature/stamp PNG onto the PDF.
    Returns `(success, page_num, description)`.
    """
    doc = fitz.open(input_path)
    sig_img = Image.open(sig_png_path)
    aspect = sig_img.height / max(sig_img.width, 1)
    sig_img.close()

    sig_w = 135.0
    sig_h = min(max(sig_w * aspect, 28.0), 95.0)

    try:
        if placement_mode == "anchor":
            for page_num, page in enumerate(doc, start=1):
                matches = page.search_for(anchor_text)
                if matches:
                    anchor_rect = matches[-1]
                    center_x = (anchor_rect.x0 + anchor_rect.x1) * 0.5
                    x0 = max(18.0, min(page.rect.width - sig_w - 18.0, center_x - sig_w * 0.5))
                    y1 = max(sig_h + 12.0, anchor_rect.y0 - 4.0)
                    y0 = y1 - sig_h
                    target_rect = fitz.Rect(x0, y0, x0 + sig_w, y1)
                    page.insert_image(target_rect, filename=sig_png_path, keep_proportion=True)
                    doc.save(output_path, garbage=4, deflate=True)
                    return True, page_num, f"above '{anchor_text}' on Page {page_num}"
            return False, 1, f"Anchor text '{anchor_text}' was not found in the PDF."

        if placement_mode == "br_p1":
            page_num = 1
            page = doc[0]
            target_rect = fitz.Rect(
                page.rect.width - sig_w - 42.0,
                page.rect.height - sig_h - 42.0,
                page.rect.width - 42.0,
                page.rect.height - 42.0,
            )
            desc = "Bottom Right of Page 1"
        elif placement_mode == "bl_last":
            page_num = len(doc)
            page = doc[-1]
            target_rect = fitz.Rect(
                42.0,
                page.rect.height - sig_h - 42.0,
                42.0 + sig_w,
                page.rect.height - 42.0,
            )
            desc = f"Bottom Left of Page {page_num}"
        else:  # br_last
            page_num = len(doc)
            page = doc[-1]
            target_rect = fitz.Rect(
                page.rect.width - sig_w - 42.0,
                page.rect.height - sig_h - 42.0,
                page.rect.width - 42.0,
                page.rect.height - 42.0,
            )
            desc = f"Bottom Right of Page {page_num}"

        page.insert_image(target_rect, filename=sig_png_path, keep_proportion=True)
        doc.save(output_path, garbage=4, deflate=True)
        return True, page_num, desc
    finally:
        doc.close()


# ---------------------------------------------------------------------------
# Feature 6: Page Organizer & Multi-PDF Merger
# ---------------------------------------------------------------------------


def parse_page_spec(spec: str, max_pages: int) -> list[int]:
    """Parses strings like '1', '1, 3, 5', '2-4', or 'all' into sorted 1-based page numbers."""
    cleaned = spec.strip().lower()
    if cleaned == "all":
        return list(range(1, max_pages + 1))

    pages: set[int] = set()
    for part in cleaned.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            bounds = part.split("-", 1)
            if not (bounds[0].strip().isdigit() and bounds[1].strip().isdigit()):
                raise ValueError(f"Invalid range '{part}'.")
            start_p, end_p = int(bounds[0].strip()), int(bounds[1].strip())
            if start_p < 1 or end_p > max_pages or start_p > end_p:
                raise ValueError(f"Page range '{part}' is out of bounds (1-{max_pages}).")
            pages.update(range(start_p, end_p + 1))
        else:
            if not part.isdigit():
                raise ValueError(f"Invalid page number '{part}'.")
            p = int(part)
            if p < 1 or p > max_pages:
                raise ValueError(f"Page {p} is out of bounds (1-{max_pages}).")
            pages.add(p)

    if not pages:
        raise ValueError("No valid page numbers entered.")
    return sorted(pages)


def rotate_pages_in_pdf(
    input_path: str, output_path: str, pages: list[int], angle: int
) -> None:
    doc = fitz.open(input_path)
    try:
        for p in pages:
            page = doc[p - 1]
            page.set_rotation((page.rotation + angle) % 360)
        doc.save(output_path, garbage=4, deflate=True)
    finally:
        doc.close()


def delete_pages_in_pdf(
    input_path: str, output_path: str, pages_to_delete: list[int]
) -> int:
    doc = fitz.open(input_path)
    try:
        if len(pages_to_delete) >= len(doc):
            raise ValueError("Cannot delete all pages from the PDF.")
        zero_based = [p - 1 for p in pages_to_delete]
        doc.delete_pages(zero_based)
        remaining = len(doc)
        doc.save(output_path, garbage=4, deflate=True)
        return remaining
    finally:
        doc.close()


def extract_pages_in_pdf(
    input_path: str, output_path: str, pages_to_keep: list[int]
) -> int:
    doc = fitz.open(input_path)
    try:
        zero_based = [p - 1 for p in pages_to_keep]
        doc.select(zero_based)
        remaining = len(doc)
        doc.save(output_path, garbage=4, deflate=True)
        return remaining
    finally:
        doc.close()


def merge_two_pdfs(first_pdf: str, second_pdf: str, output_path: str) -> int:
    doc1 = fitz.open(first_pdf)
    doc2 = fitz.open(second_pdf)
    try:
        doc1.insert_pdf(doc2)
        total = len(doc1)
        doc1.save(output_path, garbage=4, deflate=True)
        return total
    finally:
        doc2.close()
        doc1.close()


# ---------------------------------------------------------------------------
# Feature 7: Multi-File ZIP Batch Processor
# ---------------------------------------------------------------------------


def extract_pdfs_from_zip(zip_path: str, extract_dir: str) -> list[tuple[str, str]]:
    """Safely extracts all `.pdf` files from `zip_path` returning `[(original_name, disk_path), ...]`."""
    extracted: list[tuple[str, str]] = []
    with zipfile.ZipFile(zip_path, "r") as zf:
        for idx, member in enumerate(zf.infolist()):
            if member.is_dir():
                continue
            fname = os.path.basename(member.filename)
            if not fname or fname.startswith(".") or "__MACOSX" in member.filename:
                continue
            if not fname.lower().endswith(".pdf"):
                continue

            safe_disk_path = os.path.join(extract_dir, f"batch_{idx}_{uuid.uuid4().hex[:6]}.pdf")
            with open(safe_disk_path, "wb") as out_f:
                out_f.write(zf.read(member))
            extracted.append((fname, safe_disk_path))
    return extracted


def process_zip_batch(
    pdf_entries: list[tuple[str, str]],
    rules: list[tuple[str, str, int | None]],
    output_zip_path: str,
) -> tuple[int, int, str]:
    """
    Applies `rules` to every PDF in `pdf_entries` and writes all output PDFs plus
    `batch_report.txt` into `output_zip_path`.
    """
    report_lines = ["Batch PDF Processing Report", "=" * 32, ""]
    processed_count = 0
    total_replacements = 0

    with zipfile.ZipFile(output_zip_path, "w", zipfile.ZIP_DEFLATED) as out_zip:
        for orig_name, in_path in pdf_entries:
            status, msg = inspect_pdf(in_path)
            if status == "encrypted":
                report_lines.append(f"[SKIPPED - ENCRYPTED] {orig_name}")
                continue
            if status == "error":
                report_lines.append(f"[SKIPPED - ERROR] {orig_name}: {msg}")
                continue

            working_in = in_path
            temp_ocr = f"{in_path}_ocr.pdf"
            temp_out = f"{in_path}_edited.pdf"
            is_scanned = False

            try:
                if status == "scanned":
                    ocr_ok = run_ocr_on_pdf(in_path, temp_ocr, "eng")
                    if not ocr_ok:
                        report_lines.append(
                            f"[SKIPPED - NO OCR TEXT] {orig_name}"
                        )
                        continue
                    working_in = temp_ocr
                    is_scanned = True

                _r_matched, file_reps, _mod_pages = apply_bulk_rules_to_pdf(
                    working_in, temp_out, rules, is_scanned
                )
                out_zip.write(temp_out, arcname=f"edited_{orig_name}")
                processed_count += 1
                total_replacements += file_reps
                report_lines.append(
                    f"[OK] {orig_name} -> {file_reps} replacement(s)"
                )
            except Exception as e:
                report_lines.append(f"[FAILED] {orig_name}: {e}")
            finally:
                for p in (temp_ocr, temp_out):
                    if os.path.exists(p):
                        os.remove(p)

        report_lines.extend(
            [
                "",
                f"Total Files Edited: {processed_count} / {len(pdf_entries)}",
                f"Total Replacements Applied: {total_replacements}",
            ]
        )
        out_zip.writestr("batch_report.txt", "\n".join(report_lines))

    return processed_count, total_replacements, "\n".join(report_lines)


# ---------------------------------------------------------------------------
# Word (.docx) & Excel (.xlsx) Export Engines (Exact Page Margins)
# ---------------------------------------------------------------------------


def compute_page_margins_pt(page: fitz.Page) -> tuple[float, float, float, float]:
    page_w = float(page.rect.width)
    page_h = float(page.rect.height)
    blocks = page.get_text("blocks")

    xs0, ys0, xs1, ys1 = [], [], [], []
    for b in blocks:
        bx0, by0, bx1, by1 = float(b[0]), float(b[1]), float(b[2]), float(b[3])
        if b[6] == 0 and str(b[4]).strip():
            xs0.append(bx0)
            ys0.append(by0)
            xs1.append(bx1)
            ys1.append(by1)
        elif b[6] == 1 and (bx1 - bx0) < page_w * 0.92:
            xs0.append(bx0)
            ys0.append(by0)
            xs1.append(bx1)
            ys1.append(by1)

    if not xs0:
        return 36.0, 36.0, 36.0, 36.0

    max_h_margin = page_w * 0.35
    max_v_margin = page_h * 0.35

    left = min(max(14.0, min(xs0)), max_h_margin)
    right = min(max(14.0, page_w - max(xs1)), max_h_margin)
    top = min(max(14.0, min(ys0)), max_v_margin)
    bottom = min(max(14.0, page_h - max(ys1)), max_v_margin)
    return left, right, top, bottom


def build_clean_ocr_text_pdf(scanned_pdf_path: str, clean_pdf_path: str) -> None:
    src_doc = fitz.open(scanned_pdf_path)
    clean_doc = fitz.open()
    unicode_font = find_unicode_font_path()

    try:
        for src_page in src_doc:
            dst_page = clean_doc.new_page(
                width=src_page.rect.width, height=src_page.rect.height
            )
            text_dict = src_page.get_text("dict")
            for block in text_dict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        text = span.get("text", "")
                        if not text.strip():
                            continue
                        bbox = fitz.Rect(span["bbox"])
                        size = max(float(span.get("size") or (bbox.height * 0.8)), 6.0)
                        origin = span.get("origin")
                        pt = (
                            fitz.Point(float(origin[0]), float(origin[1]))
                            if origin and len(origin) >= 2
                            else fitz.Point(bbox.x0, bbox.y1 - size * 0.18)
                        )
                        color_int = int(span.get("color", 0))
                        color = (
                            ((color_int >> 16) & 255) / 255.0,
                            ((color_int >> 8) & 255) / 255.0,
                            (color_int & 255) / 255.0,
                        )
                        if not text.isascii() and unicode_font:
                            dst_page.insert_text(
                                pt,
                                text,
                                fontsize=size,
                                fontname="custom_uni",
                                fontfile=unicode_font,
                                color=color,
                            )
                        else:
                            dst_page.insert_text(
                                pt,
                                text,
                                fontsize=size,
                                fontname="helv",
                                color=color,
                            )

        clean_doc.save(clean_pdf_path, garbage=4, deflate=True)
    finally:
        clean_doc.close()
        src_doc.close()


def convert_pdf_to_word(
    pdf_path: str, docx_path: str, is_scanned: bool = False
) -> None:
    source_for_docx = pdf_path
    temp_vector_pdf = None

    if is_scanned:
        temp_vector_pdf = f"{pdf_path}_ocr_clean.pdf"
        build_clean_ocr_text_pdf(pdf_path, temp_vector_pdf)
        source_for_docx = temp_vector_pdf

    try:
        pdf_doc = fitz.open(source_for_docx)
        page_specs = []
        for page in pdf_doc:
            left, right, top, bottom = compute_page_margins_pt(page)
            page_specs.append(
                {
                    "width": float(page.rect.width),
                    "height": float(page.rect.height),
                    "left": left,
                    "right": right,
                    "top": top,
                    "bottom": bottom,
                }
            )
        pdf_doc.close()

        cv = Converter(source_for_docx)
        try:
            cv.convert(docx_path, start=0, end=None)
        finally:
            cv.close()

        if os.path.exists(docx_path) and page_specs:
            word_doc = DocxDocument(docx_path)
            for idx, section in enumerate(word_doc.sections):
                spec = page_specs[min(idx, len(page_specs) - 1)]
                is_landscape = spec["width"] > spec["height"]
                section.orientation = (
                    WD_ORIENT.LANDSCAPE if is_landscape else WD_ORIENT.PORTRAIT
                )
                section.page_width = Pt(spec["width"])
                section.page_height = Pt(spec["height"])
                section.left_margin = Pt(spec["left"])
                section.right_margin = Pt(spec["right"])
                section.top_margin = Pt(spec["top"])
                section.bottom_margin = Pt(spec["bottom"])
            word_doc.save(docx_path)
    finally:
        if temp_vector_pdf and os.path.exists(temp_vector_pdf):
            os.remove(temp_vector_pdf)


def parse_excel_cell_value(raw_text: str) -> tuple[str | int | float, str | None]:
    text = raw_text.strip()
    if not text:
        return "", None

    pct_match = re.fullmatch(r"([+-]?\d+(?:,\d{3})*(?:\.\d+)?)\s*%", text)
    if pct_match:
        num_str = pct_match.group(1).replace(",", "")
        try:
            val = float(num_str) / 100.0
            decimals = len(num_str.split(".")[1]) if "." in num_str else 0
            fmt = f"0.{'0' * decimals}%" if decimals > 0 else "0%"
            return val, fmt
        except ValueError:
            return text, None

    num_match = re.fullmatch(r"[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?", text)
    if num_match:
        unsigned = text.lstrip("+-")
        if unsigned.startswith("0") and len(unsigned) > 1 and not unsigned.startswith("0."):
            return text, None

        clean_num = text.replace(",", "")
        has_comma = "," in text
        try:
            if "." in clean_num:
                decimals = len(clean_num.split(".")[1])
                fmt = f"{'#,##0' if has_comma else '0'}.{'0' * decimals}"
                return float(clean_num), fmt
            val_int = int(clean_num)
            if len(unsigned.replace(",", "")) >= 10:
                return text, None
            return val_int, ("#,##0" if has_comma else "0")
        except ValueError:
            return text, None

    return text, None


def detect_excel_paper_size(ws, width_pt: float, height_pt: float) -> int:
    short_side = min(width_pt, height_pt)
    long_side = max(width_pt, height_pt)
    if abs(short_side - 612.0) <= 12.0:
        if abs(long_side - 1008.0) <= 15.0:
            return ws.PAPERSIZE_LEGAL
        return ws.PAPERSIZE_LETTER
    if abs(short_side - 842.0) <= 15.0 and abs(long_side - 1191.0) <= 15.0:
        return ws.PAPERSIZE_A3
    return ws.PAPERSIZE_A4


def convert_pdf_to_excel(pdf_path: str, xlsx_path: str) -> None:
    doc = fitz.open(pdf_path)
    wb = Workbook()
    wb.remove(wb.active)

    thin_side = Side(border_style="thin", color="BFBFBF")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_fill = PatternFill(start_color="F2F4F8", end_color="F2F4F8", fill_type="solid")

    try:
        for page_num, page in enumerate(doc, start=1):
            ws = wb.create_sheet(title=f"Page {page_num}")
            ws.views.sheetView[0].showGridLines = True

            left_pt, right_pt, top_pt, bottom_pt = compute_page_margins_pt(page)
            page_w_pt = float(page.rect.width)
            page_h_pt = float(page.rect.height)

            ws.page_setup.orientation = (
                ws.ORIENTATION_LANDSCAPE
                if page_w_pt > page_h_pt
                else ws.ORIENTATION_PORTRAIT
            )
            ws.page_setup.paperSize = detect_excel_paper_size(ws, page_w_pt, page_h_pt)
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0

            ws.page_margins = PageMargins(
                left=round(left_pt / 72.0, 3),
                right=round(right_pt / 72.0, 3),
                top=round(top_pt / 72.0, 3),
                bottom=round(bottom_pt / 72.0, 3),
                header=0.2,
                footer=0.2,
            )

            table_finder = page.find_tables()
            raw_tables = table_finder.tables if table_finder else []
            tables = deduplicate_tables(raw_tables)
            table_rects = [fitz.Rect(t.bbox) for t in tables]

            layout_items: list[dict] = []
            for t in tables:
                t_rect = fitz.Rect(t.bbox)
                layout_items.append(
                    {"type": "table", "y0": t_rect.y0, "table": t, "rect": t_rect}
                )

            text_dict = page.get_text("dict")
            free_lines: list[dict] = []
            for block in text_dict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                for line in block.get("lines", []):
                    l_rect = fitz.Rect(line["bbox"])
                    center = fitz.Point(
                        (l_rect.x0 + l_rect.x1) * 0.5,
                        (l_rect.y0 + l_rect.y1) * 0.5,
                    )
                    if any(tr.contains(center) for tr in table_rects):
                        continue

                    spans_data = []
                    for sp in line.get("spans", []):
                        txt = sp.get("text", "").strip()
                        if not txt:
                            continue
                        style = parse_span_style(sp, l_rect)
                        spans_data.append(
                            {
                                "text": txt,
                                "x0": float(sp["bbox"][0]),
                                "x1": float(sp["bbox"][2]),
                                "style": style,
                            }
                        )
                    if spans_data:
                        free_lines.append(
                            {
                                "y0": l_rect.y0,
                                "y1": l_rect.y1,
                                "spans": sorted(spans_data, key=lambda s: s["x0"]),
                            }
                        )

            free_lines.sort(key=lambda item: item["y0"])
            merged_free_rows: list[dict] = []
            for fl in free_lines:
                if (
                    merged_free_rows
                    and abs(fl["y0"] - merged_free_rows[-1]["y0"]) <= 4.0
                ):
                    merged_free_rows[-1]["spans"].extend(fl["spans"])
                    merged_free_rows[-1]["spans"].sort(key=lambda s: s["x0"])
                    merged_free_rows[-1]["y1"] = max(
                        merged_free_rows[-1]["y1"], fl["y1"]
                    )
                else:
                    merged_free_rows.append(
                        {
                            "type": "line",
                            "y0": fl["y0"],
                            "y1": fl["y1"],
                            "spans": list(fl["spans"]),
                        }
                    )

            layout_items.extend(merged_free_rows)
            layout_items.sort(key=lambda item: item["y0"])

            col_anchors: list[float] = []
            if tables:
                primary_table = max(tables, key=lambda t: t.col_count)
                for c_idx in range(primary_table.col_count):
                    col_x0s = [
                        float(row.cells[c_idx][0])
                        for row in primary_table.rows
                        if c_idx < len(row.cells) and row.cells[c_idx] is not None
                    ]
                    if col_x0s:
                        col_anchors.append(min(col_x0s))
            if not col_anchors:
                all_x0s = sorted(
                    sp["x0"]
                    for row in merged_free_rows
                    for sp in row["spans"]
                )
                for x in all_x0s:
                    if not col_anchors or abs(x - col_anchors[-1]) > 22.0:
                        col_anchors.append(x)
            if not col_anchors:
                col_anchors = [left_pt]

            col_widths_chars: dict[int, float] = {}
            excel_row = 1

            for item in layout_items:
                if item["type"] == "table":
                    tbl = item["table"]
                    extracted_rows = tbl.extract()
                    start_table_row = excel_row

                    for c_idx in range(tbl.col_count):
                        widths_pt = [
                            float(r.cells[c_idx][2] - r.cells[c_idx][0])
                            for r in tbl.rows
                            if c_idx < len(r.cells) and r.cells[c_idx] is not None
                        ]
                        if widths_pt:
                            avg_pt = sum(widths_pt) / len(widths_pt)
                            col_widths_chars[c_idx + 1] = max(
                                col_widths_chars.get(c_idx + 1, 10.0),
                                min(max(avg_pt / 6.0, 10.0), 65.0),
                            )

                    for r_offset, row_vals in enumerate(extracted_rows):
                        is_header = r_offset == 0 and len(extracted_rows) > 1
                        max_lines_in_row = 1
                        for c_idx, val in enumerate(row_vals):
                            raw_str = (val or "").strip()
                            line_breaks = raw_str.count("\n") + 1
                            max_lines_in_row = max(max_lines_in_row, line_breaks)

                            parsed_val, num_fmt = parse_excel_cell_value(raw_str)
                            cell = ws.cell(
                                row=excel_row, column=c_idx + 1, value=parsed_val
                            )
                            if num_fmt:
                                cell.number_format = num_fmt

                            cell.border = cell_border
                            is_num = isinstance(parsed_val, (int, float))
                            cell.alignment = Alignment(
                                wrap_text=True,
                                vertical="center",
                                horizontal="right" if is_num else "left",
                            )
                            cell.font = Font(
                                name="Calibri", size=10, bold=is_header
                            )
                            if is_header:
                                cell.fill = header_fill

                        ws.row_dimensions[excel_row].height = max(
                            20.0, max_lines_in_row * 15.0
                        )
                        excel_row += 1

                    seen_cell_rects: dict[tuple, list[int]] = {}
                    for r_offset, tbl_row in enumerate(tbl.rows):
                        for c_idx, c_rect in enumerate(tbl_row.cells):
                            if c_rect is None:
                                continue
                            rect_key = tuple(round(v, 1) for v in c_rect)
                            cur_r = start_table_row + r_offset
                            cur_c = c_idx + 1
                            if rect_key not in seen_cell_rects:
                                seen_cell_rects[rect_key] = [
                                    cur_r,
                                    cur_c,
                                    cur_r,
                                    cur_c,
                                ]
                            else:
                                bounds = seen_cell_rects[rect_key]
                                bounds[2] = max(bounds[2], cur_r)
                                bounds[3] = max(bounds[3], cur_c)

                    for r1, c1, r2, c2 in seen_cell_rects.values():
                        if r2 > r1 or c2 > c1:
                            try:
                                ws.merge_cells(
                                    start_row=r1,
                                    start_column=c1,
                                    end_row=r2,
                                    end_column=c2,
                                )
                            except Exception:
                                pass

                    excel_row += 1

                else:
                    row_cells: dict[int, list[dict]] = {}
                    for sp in item["spans"]:
                        best_col = 1
                        best_dist = float("inf")
                        for idx, anchor_x in enumerate(col_anchors, start=1):
                            dist = abs(sp["x0"] - anchor_x)
                            if dist < best_dist:
                                best_dist = dist
                                best_col = idx
                        row_cells.setdefault(best_col, []).append(sp)

                    for col_idx, sp_list in row_cells.items():
                        combined_text = " ".join(s["text"] for s in sp_list)
                        parsed_val, num_fmt = parse_excel_cell_value(combined_text)
                        first_style = sp_list[0]["style"]
                        is_bold = bool(first_style["flags"] & 16) or (
                            "bold" in first_style["clean_font"].lower()
                        )
                        r, g, b = first_style["color"]
                        hex_color = (
                            f"{int(r * 255):02X}{int(g * 255):02X}{int(b * 255):02X}"
                        )

                        cell = ws.cell(
                            row=excel_row, column=col_idx, value=parsed_val
                        )
                        if num_fmt:
                            cell.number_format = num_fmt

                        cell.font = Font(
                            name="Calibri",
                            size=max(round(first_style["size"]), 9),
                            bold=is_bold,
                            color=hex_color,
                        )
                        cell.alignment = Alignment(
                            wrap_text=True,
                            vertical="center",
                            horizontal=(
                                "right"
                                if isinstance(parsed_val, (int, float))
                                else "left"
                            ),
                        )
                        col_widths_chars[col_idx] = max(
                            col_widths_chars.get(col_idx, 12.0),
                            min(max(len(combined_text) * 1.15, 12.0), 65.0),
                        )

                    line_h_pt = max(float(item["y1"] - item["y0"]), 14.0)
                    ws.row_dimensions[excel_row].height = max(18.0, line_h_pt * 1.25)
                    excel_row += 1

            for col_idx, width_chars in col_widths_chars.items():
                ws.column_dimensions[get_column_letter(col_idx)].width = width_chars

        wb.save(xlsx_path)
    finally:
        doc.close()


# ---------------------------------------------------------------------------
# PNG Page Preview Renderer
# ---------------------------------------------------------------------------


def render_page_preview_png(
    pdf_path: str, page_num: int, output_png_path: str
) -> None:
    doc = fitz.open(pdf_path)
    try:
        safe_idx = max(0, min(page_num - 1, len(doc) - 1))
        page = doc[safe_idx]
        zoom = 160.0 / 72.0
        max_dim = max(page.rect.width, page.rect.height)
        if max_dim * zoom > 2200.0:
            zoom = 2200.0 / max_dim

        matrix = fitz.Matrix(zoom, zoom)
        pix = page.get_pixmap(matrix=matrix, colorspace=fitz.csRGB, alpha=False)
        pix.save(output_png_path)
    finally:
        doc.close()


# ---------------------------------------------------------------------------
# Temporary File & Revision History Helpers
# ---------------------------------------------------------------------------


def track_temp_file(user_data: dict, path: str) -> None:
    user_data.setdefault("temp_files", set()).add(path)


def remove_temp_file(user_data: dict, path: str) -> None:
    if path and os.path.exists(path):
        os.remove(path)
    user_data.get("temp_files", set()).discard(path)


def cleanup_user_files(user_data: dict) -> None:
    for path in user_data.get("temp_files", set()):
        if path and os.path.exists(path):
            os.remove(path)
    user_data.clear()


def get_pdf_page_count(pdf_path: str) -> int:
    doc = fitz.open(pdf_path)
    count = len(doc)
    doc.close()
    return count


def allocate_next_step_path(user_data: dict) -> str:
    step = user_data.get("edit_step", 0) + 1
    user_data["edit_step"] = step
    file_id = user_data["file_id"]
    next_path = os.path.join(TEMP_DIR, f"{file_id}_step{step}.pdf")
    track_temp_file(user_data, next_path)
    return next_path


def push_revision(
    user_data: dict, next_path: str, summary: str, modified_pages: list[int]
) -> list[dict]:
    history: list[dict] = user_data.setdefault("history", [])
    history.append(
        {
            "path": next_path,
            "summary": summary,
            "modified_pages": modified_pages,
        }
    )
    user_data["working_path"] = next_path
    user_data["modified_pages"] = modified_pages
    user_data["target_page"] = None
    return history


# ---------------------------------------------------------------------------
# Telegram Handlers: Entry, Upload, Password Unlock, Images & ZIP
# ---------------------------------------------------------------------------


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    cleanup_user_files(context.user_data)
    await update.message.reply_text(
        "Welcome! Send any of the following to begin:\n"
        "• A <b>PDF file</b> (regular, scanned, or password-protected)\n"
        "• <b>One or more JPG/PNG photos</b> (auto-merged &amp; OCR'd)\n"
        "• A <b>.ZIP archive</b> of PDFs for bulk batch editing",
        parse_mode=ParseMode.HTML,
    )
    return WAITING_FOR_FILE


async def route_ready_pdf(
    target_msg, context: ContextTypes.DEFAULT_TYPE, pdf_path: str, is_edit: bool = False
) -> int:
    status, message = inspect_pdf(pdf_path)

    if status == "error":
        cleanup_user_files(context.user_data)
        text = f"❌ Cannot process this PDF: {html.escape(message)}\n\nSend another file or type /cancel."
        if is_edit:
            await target_msg.edit_text(text, parse_mode=ParseMode.HTML)
        else:
            await target_msg.reply_text(text, parse_mode=ParseMode.HTML)
        return WAITING_FOR_FILE

    if status == "encrypted":
        text = "🔒 This PDF is password-protected.\n\nPlease enter the <b>password</b> to unlock it:"
        if is_edit:
            await target_msg.edit_text(text, parse_mode=ParseMode.HTML)
        else:
            await target_msg.reply_text(text, parse_mode=ParseMode.HTML)
        return WAITING_FOR_UNLOCK_PASSWORD

    if status == "native":
        total_pages = get_pdf_page_count(pdf_path)
        context.user_data["working_path"] = pdf_path
        context.user_data["is_scanned"] = False
        context.user_data["history"] = [
            {"path": pdf_path, "summary": "Original PDF", "modified_pages": []}
        ]
        text = (
            f"✅ <b>PDF Ready</b> ({total_pages} page{'s' if total_pages != 1 else ''}).\n"
            "Choose an action below:"
        )
        kb = build_hub_keyboard(can_undo=False, total_pages=total_pages)
        if is_edit:
            await target_msg.edit_text(text, reply_markup=kb, parse_mode=ParseMode.HTML)
        else:
            await target_msg.reply_text(text, reply_markup=kb, parse_mode=ParseMode.HTML)
        return DOCUMENT_HUB

    # status == "scanned"
    text = (
        "🔍 This is a scanned/image-based PDF.\n"
        "Select the document language to run Tesseract OCR:"
    )
    kb = build_ocr_language_keyboard()
    if is_edit:
        await target_msg.edit_text(text, reply_markup=kb)
    else:
        await target_msg.reply_text(text, reply_markup=kb)
    return WAITING_FOR_OCR_LANG


async def receive_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    document = update.message.document
    file_id = uuid.uuid4().hex
    raw_path = os.path.join(TEMP_DIR, f"{file_id}_raw.pdf")

    tg_file = await document.get_file()
    await tg_file.download_to_drive(custom_path=raw_path)

    track_temp_file(context.user_data, raw_path)
    context.user_data["file_id"] = file_id
    context.user_data["raw_path"] = raw_path
    context.user_data["original_filename"] = document.file_name or "document.pdf"
    context.user_data["edit_step"] = 0

    return await route_ready_pdf(update.message, context, raw_path, is_edit=False)


async def receive_unlock_password(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    password = update.message.text.strip()
    raw_path = context.user_data["raw_path"]
    file_id = context.user_data["file_id"]
    unlocked_path = os.path.join(TEMP_DIR, f"{file_id}_unlocked.pdf")

    ok, msg = await asyncio.to_thread(
        unlock_pdf_file, raw_path, unlocked_path, password
    )
    if not ok:
        await update.message.reply_text(
            f"❌ {html.escape(msg)}\nPlease try entering the password again, or type /cancel:",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_UNLOCK_PASSWORD

    remove_temp_file(context.user_data, raw_path)
    track_temp_file(context.user_data, unlocked_path)
    context.user_data["raw_path"] = unlocked_path

    await update.message.reply_text("🔓 PDF unlocked successfully!")
    return await route_ready_pdf(update.message, context, unlocked_path, is_edit=False)


async def receive_image(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    if "file_id" not in context.user_data:
        context.user_data["file_id"] = uuid.uuid4().hex
        context.user_data["image_paths"] = []

    file_id = context.user_data["file_id"]
    image_paths: list[str] = context.user_data["image_paths"]
    page_num = len(image_paths) + 1

    if update.message.photo:
        tg_file = await update.message.photo[-1].get_file()
        ext = ".jpg"
    else:
        doc = update.message.document
        tg_file = await doc.get_file()
        ext = os.path.splitext(doc.file_name or "")[1].lower() or ".png"

    img_path = os.path.join(TEMP_DIR, f"{file_id}_img_{page_num}{ext}")
    await tg_file.download_to_drive(custom_path=img_path)
    track_temp_file(context.user_data, img_path)
    image_paths.append(img_path)

    count = len(image_paths)
    prompt_text = (
        f"🖼️ <b>{count} photo{'s' if count != 1 else ''}</b> queued in order.\n\n"
        "Send more photos to add pages, or click <b>Merge &amp; Continue</b> when ready:"
    )
    keyboard = build_image_batch_keyboard(count)

    batch_msg_id = context.user_data.get("batch_msg_id")
    if batch_msg_id:
        try:
            await context.bot.edit_message_text(
                chat_id=update.effective_chat.id,
                message_id=batch_msg_id,
                text=prompt_text,
                reply_markup=keyboard,
                parse_mode=ParseMode.HTML,
            )
            return COLLECTING_IMAGES
        except BadRequest as e:
            if "Message is not modified" in str(e):
                return COLLECTING_IMAGES

    sent_msg = await update.message.reply_text(
        prompt_text,
        reply_markup=keyboard,
        parse_mode=ParseMode.HTML,
    )
    context.user_data["batch_msg_id"] = sent_msg.message_id
    return COLLECTING_IMAGES


async def handle_image_batch_action(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    query = update.callback_query
    await query.answer()

    action = query.data.split(":", 1)[1]

    if action == "clear":
        cleanup_user_files(context.user_data)
        await query.edit_message_text(
            "🗑️ Cleared queued photos. Send a <b>PDF</b>, <b>JPG/PNG photos</b>, or a <b>.ZIP</b> to start again.",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_FILE

    image_paths: list[str] = context.user_data.get("image_paths", [])
    if not image_paths:
        await query.edit_message_text("No photos queued. Send /start to begin.")
        return WAITING_FOR_FILE

    file_id = context.user_data["file_id"]
    raw_path = os.path.join(TEMP_DIR, f"{file_id}_raw.pdf")
    page_count = len(image_paths)

    await query.edit_message_text(
        f"⏳ Merging {page_count} photo{'s' if page_count != 1 else ''} into a PDF..."
    )

    try:
        await asyncio.to_thread(convert_images_to_pdf, image_paths, raw_path)
    except Exception as e:
        cleanup_user_files(context.user_data)
        await query.edit_message_text(
            f"❌ Failed to merge photos ({html.escape(str(e))}). Send /start to try again.",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_FILE
    finally:
        for img_path in image_paths:
            remove_temp_file(context.user_data, img_path)
        context.user_data["image_paths"] = []

    track_temp_file(context.user_data, raw_path)
    context.user_data["raw_path"] = raw_path
    context.user_data["original_filename"] = "merged_photos.pdf"
    context.user_data["edit_step"] = 0

    await query.edit_message_text(
        f"📄 Merged {page_count} page{'s' if page_count != 1 else ''} into a PDF!\n"
        "Select the text language to run Tesseract OCR:",
        reply_markup=build_ocr_language_keyboard(),
    )
    return WAITING_FOR_OCR_LANG


async def warn_collecting_images(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    count = len(context.user_data.get("image_paths", []))
    await update.message.reply_text(
        f"You have {count} photo(s) queued. Send more photos, tap <b>Merge &amp; Continue</b> above, or type /cancel.",
        parse_mode=ParseMode.HTML,
    )
    return COLLECTING_IMAGES


async def receive_ocr_lang(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    query = update.callback_query
    await query.answer()

    lang_code = query.data.split(":", 1)[1]
    lang_label = OCR_LANGUAGES.get(lang_code, lang_code)
    file_id = context.user_data["file_id"]
    raw_path = context.user_data["raw_path"]
    ocr_path = os.path.join(TEMP_DIR, f"{file_id}_ocr.pdf")

    await query.edit_message_text(
        f"⏳ Running Tesseract OCR ({html.escape(lang_label)}) across all pages—please wait...",
        parse_mode=ParseMode.HTML,
    )

    try:
        ocr_success = await asyncio.to_thread(
            run_ocr_on_pdf, raw_path, ocr_path, lang_code
        )
    except Exception as e:
        await query.edit_message_text(
            f"❌ OCR failed for <b>{html.escape(lang_label)}</b> ({html.escape(str(e))}).\n"
            "Ensure that language pack is installed, or pick another language:",
            reply_markup=build_ocr_language_keyboard(),
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_OCR_LANG

    if not ocr_success:
        cleanup_user_files(context.user_data)
        await query.edit_message_text(
            "❌ Tesseract OCR could not detect readable text.\nSend clearer images/PDF or type /start."
        )
        return WAITING_FOR_FILE

    remove_temp_file(context.user_data, raw_path)
    track_temp_file(context.user_data, ocr_path)
    total_pages = get_pdf_page_count(ocr_path)
    context.user_data["working_path"] = ocr_path
    context.user_data["is_scanned"] = True
    context.user_data["history"] = [
        {"path": ocr_path, "summary": "OCR PDF", "modified_pages": []}
    ]

    await query.edit_message_text(
        f"✅ OCR complete ({html.escape(lang_label)})! {total_pages} page(s) ready.\n"
        "Choose an action below:",
        reply_markup=build_hub_keyboard(can_undo=False, total_pages=total_pages),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


# ---------------------------------------------------------------------------
# Feature 7 Handlers: ZIP Batch Processing
# ---------------------------------------------------------------------------


async def receive_zip(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    document = update.message.document
    file_id = uuid.uuid4().hex
    zip_path = os.path.join(TEMP_DIR, f"{file_id}_batch.zip")

    tg_file = await document.get_file()
    await tg_file.download_to_drive(custom_path=zip_path)
    track_temp_file(context.user_data, zip_path)

    try:
        pdf_entries = await asyncio.to_thread(
            extract_pdfs_from_zip, zip_path, TEMP_DIR
        )
    except Exception as e:
        cleanup_user_files(context.user_data)
        await update.message.reply_text(
            f"❌ Could not read ZIP archive ({html.escape(str(e))}). Send another file or /cancel.",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_FILE

    if not pdf_entries:
        cleanup_user_files(context.user_data)
        await update.message.reply_text(
            "❌ No <code>.pdf</code> files were found inside that ZIP archive.",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_FILE

    for _name, p_path in pdf_entries:
        track_temp_file(context.user_data, p_path)

    context.user_data["file_id"] = file_id
    context.user_data["zip_entries"] = pdf_entries
    context.user_data["original_filename"] = document.file_name or "batch.zip"

    await update.message.reply_text(
        f"📦 Found <b>{len(pdf_entries)} PDF file(s)</b> inside the ZIP archive.\n\n"
        "How would you like to batch-edit them?",
        reply_markup=build_zip_mode_keyboard(),
        parse_mode=ParseMode.HTML,
    )
    return ZIP_SELECT_MODE


async def handle_zip_mode(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    query = update.callback_query
    await query.answer()

    mode = query.data.split(":", 1)[1]

    if mode == "template":
        tpl_path = os.path.join(TEMP_DIR, f"Bulk_Replace_Template_{uuid.uuid4().hex[:5]}.xlsx")
        track_temp_file(context.user_data, tpl_path)
        await asyncio.to_thread(generate_bulk_replace_template, tpl_path)
        with open(tpl_path, "rb") as f:
            await query.message.reply_document(
                document=f, filename="Bulk_Replace_Template.xlsx"
            )
        remove_temp_file(context.user_data, tpl_path)
        await query.message.reply_text(
            "Fill in the Excel template and upload it here, or choose an option:",
            reply_markup=build_zip_mode_keyboard(),
        )
        return ZIP_SELECT_MODE

    if mode == "excel":
        await query.edit_message_text(
            "📤 Upload the filled <b>Bulk Replace Excel (.xlsx)</b> file to apply to all PDFs in the ZIP:",
            parse_mode=ParseMode.HTML,
        )
        return ZIP_UPLOAD_BULK_EXCEL

    await query.edit_message_text(
        "Which exact word or phrase do you want to replace across all PDFs in the ZIP?"
    )
    return ZIP_ENTER_OLD_WORD


async def receive_zip_old_word(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    context.user_data["zip_old_word"] = update.message.text
    await update.message.reply_text(
        f"Replacing '<code>{html.escape(update.message.text)}</code>' across all PDFs.\n"
        "What should I replace it with? (Or send /delete to remove it.)",
        parse_mode=ParseMode.HTML,
    )
    return ZIP_ENTER_NEW_WORD


async def execute_zip_batch_and_finish(
    target_msg, context: ContextTypes.DEFAULT_TYPE, rules: list[tuple[str, str, int | None]]
) -> int:
    pdf_entries = context.user_data["zip_entries"]
    orig_zip_name = os.path.splitext(context.user_data["original_filename"])[0]
    out_zip_path = os.path.join(TEMP_DIR, f"edited_{orig_zip_name}_{uuid.uuid4().hex[:6]}.zip")
    track_temp_file(context.user_data, out_zip_path)

    status_msg = await target_msg.reply_text(
        f"⏳ Processing {len(pdf_entries)} PDFs in batch—please wait..."
    )

    try:
        processed_cnt, total_reps, report_text = await asyncio.to_thread(
            process_zip_batch, pdf_entries, rules, out_zip_path
        )
        with open(out_zip_path, "rb") as zf:
            await target_msg.reply_document(
                document=zf,
                filename=f"edited_{orig_zip_name}.zip",
                caption=(
                    f"✅ Batch complete! Edited {processed_cnt}/{len(pdf_entries)} PDF(s) "
                    f"({total_reps} total replacements)."
                ),
            )
        await status_msg.delete()
    finally:
        cleanup_user_files(context.user_data)

    return ConversationHandler.END


async def receive_zip_new_word(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    old_w = context.user_data["zip_old_word"]
    new_w = update.message.text
    return await execute_zip_batch_and_finish(
        update.message, context, [(old_w, new_w, None)]
    )


async def delete_zip_word(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    old_w = context.user_data["zip_old_word"]
    return await execute_zip_batch_and_finish(
        update.message, context, [(old_w, "", None)]
    )


async def receive_zip_bulk_excel(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    doc = update.message.document
    xlsx_path = os.path.join(TEMP_DIR, f"zip_rules_{uuid.uuid4().hex[:6]}.xlsx")
    tg_file = await doc.get_file()
    await tg_file.download_to_drive(custom_path=xlsx_path)
    track_temp_file(context.user_data, xlsx_path)

    try:
        rules = await asyncio.to_thread(parse_bulk_replace_excel, xlsx_path)
    except Exception as e:
        await update.message.reply_text(
            f"❌ Could not read Excel file ({html.escape(str(e))}). Upload a valid .xlsx or type /cancel:",
            parse_mode=ParseMode.HTML,
        )
        return ZIP_UPLOAD_BULK_EXCEL
    finally:
        remove_temp_file(context.user_data, xlsx_path)

    if not rules:
        await update.message.reply_text(
            "⚠️ No replacement rules found in the Excel file. Fill Column A & B and upload again:"
        )
        return ZIP_UPLOAD_BULK_EXCEL

    return await execute_zip_batch_and_finish(update.message, context, rules)


# ---------------------------------------------------------------------------
# Unified Document Hub Router
# ---------------------------------------------------------------------------


async def send_converted_office_file(
    query, context: ContextTypes.DEFAULT_TYPE, target_format: str
) -> None:
    working_path = context.user_data["working_path"]
    original_name = context.user_data["original_filename"]
    base_name = os.path.splitext(original_name)[0]
    is_scanned = context.user_data.get("is_scanned", False)
    uid = uuid.uuid4().hex[:6]

    if target_format == "word":
        out_path = os.path.join(TEMP_DIR, f"{base_name}_{uid}.docx")
        out_filename = f"{base_name}.docx"
        track_temp_file(context.user_data, out_path)
        await asyncio.to_thread(convert_pdf_to_word, working_path, out_path, is_scanned)
    else:
        out_path = os.path.join(TEMP_DIR, f"{base_name}_{uid}.xlsx")
        out_filename = f"{base_name}.xlsx"
        track_temp_file(context.user_data, out_path)
        await asyncio.to_thread(convert_pdf_to_excel, working_path, out_path)

    try:
        with open(out_path, "rb") as doc_file:
            await query.message.reply_document(
                document=doc_file, filename=out_filename
            )
    finally:
        remove_temp_file(context.user_data, out_path)


async def handle_hub_action(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    query = update.callback_query
    await query.answer()

    action = query.data.split(":", 1)[1]
    is_photo_msg = bool(query.message and query.message.photo)
    working_path = context.user_data["working_path"]
    can_undo = len(context.user_data.get("history", [])) > 1
    modified_pages = context.user_data.get("modified_pages", [])

    async def send_or_edit(text: str, reply_markup=None):
        if is_photo_msg:
            try:
                await query.edit_message_reply_markup(reply_markup=None)
            except BadRequest:
                pass
            return await query.message.reply_text(
                text, reply_markup=reply_markup, parse_mode=ParseMode.HTML
            )
        await query.edit_message_text(
            text, reply_markup=reply_markup, parse_mode=ParseMode.HTML
        )
        return query.message

    if action == "edit":
        await send_or_edit("Which exact word, letter, or phrase do you want to replace?")
        return WAITING_FOR_OLD_WORD

    if action == "table":
        tables_by_page = await asyncio.to_thread(scan_pdf_tables, working_path)
        if not tables_by_page:
            await send_or_edit(
                "⚠️ No bordered or structured tables were detected in this PDF.\n"
                "Use <b>Replace Text</b> instead, or choose another action:",
                reply_markup=build_hub_keyboard(modified_pages, can_undo=can_undo),
            )
            return DOCUMENT_HUB

        context.user_data["tables_by_page"] = tables_by_page
        if len(tables_by_page) == 1:
            only_page = next(iter(tables_by_page.keys()))
            context.user_data["table_page"] = only_page
            page_tables = tables_by_page[only_page]
            if len(page_tables) == 1:
                t_info = page_tables[0]
                context.user_data["table_index"] = t_info["index"]
                context.user_data["table_meta"] = t_info
                await send_or_edit(
                    f"📊 <b>Page {only_page} — Table 1</b> ({t_info['rows']} rows × {t_info['cols']} cols)\n"
                    f"<pre>{html.escape(t_info['preview'])}</pre>\n\n"
                    "Enter the <b>Row, Column</b> number to edit (e.g., <code>2, 3</code>):",
                )
                return TABLE_SELECT_CELL

            btns = [
                [
                    InlineKeyboardButton(
                        f"Table {t['index']} ({t['rows']}×{t['cols']})",
                        callback_data=f"tbl_idx:{t['index']}",
                    )
                ]
                for t in page_tables
            ]
            btns.append([InlineKeyboardButton("🔙 Back", callback_data="tbl_idx:back")])
            await send_or_edit(
                f"📊 Found {len(page_tables)} tables on <b>Page {only_page}</b>. Select a table:",
                reply_markup=InlineKeyboardMarkup(btns),
            )
            return TABLE_SELECT_TABLE

        page_btns = [
            InlineKeyboardButton(
                f"Page {p} ({len(t_list)} tbl)", callback_data=f"tbl_page:{p}"
            )
            for p, t_list in sorted(tables_by_page.items())
        ]
        rows = [page_btns[i : i + 3] for i in range(0, len(page_btns), 3)]
        rows.append([InlineKeyboardButton("🔙 Back", callback_data="tbl_page:back")])
        await send_or_edit(
            "📊 Select the page containing the table you want to edit:",
            reply_markup=InlineKeyboardMarkup(rows),
        )
        return TABLE_SELECT_PAGE

    if action == "bulk":
        tpl_path = os.path.join(
            TEMP_DIR, f"Bulk_Replace_Template_{uuid.uuid4().hex[:5]}.xlsx"
        )
        track_temp_file(context.user_data, tpl_path)
        await asyncio.to_thread(generate_bulk_replace_template, tpl_path)
        await send_or_edit(
            "📑 <b>Bulk Find &amp; Replace via Excel</b>\n\n"
            "1. Download the template below.\n"
            "2. Fill in <code>Find_Text</code>, <code>Replace_With</code>, and optional <code>Page_Number</code>.\n"
            "3. Upload the saved <code>.xlsx</code> file back here (or type /cancel to return)."
        )
        with open(tpl_path, "rb") as f:
            await query.message.reply_document(
                document=f, filename="Bulk_Replace_Template.xlsx"
            )
        remove_temp_file(context.user_data, tpl_path)
        return WAITING_FOR_BULK_EXCEL

    if action == "redact":
        await send_or_edit(
            "⬛ <b>Permanent Blackout Redaction</b>\n"
            "Permanently destroys text and underlying image pixels so data cannot be recovered.\n\n"
            "What do you want to black out?",
            reply_markup=build_redact_keyboard(),
        )
        return REDACT_SELECT_MODE

    if action == "sign":
        await send_or_edit(
            "✍️ <b>Add Signature or Stamp</b>\n\n"
            "Send a <b>photo or PNG/JPG</b> of your signature or stamp (white backgrounds are automatically made transparent):"
        )
        return SIG_UPLOAD_IMAGE

    if action == "organize":
        total_pages = get_pdf_page_count(working_path)
        await send_or_edit(
            f"🗂️ <b>Organize Pages</b> (Current document: <b>{total_pages} page(s)</b>)\n\n"
            "Choose an operation:",
            reply_markup=build_organize_keyboard(),
        )
        return ORGANIZE_MENU

    if action in ("word", "excel"):
        label = "Word (.docx)" if action == "word" else "Excel (.xlsx)"
        status_msg = await send_or_edit(
            f"⏳ Converting to <b>{label}</b> with exact page margins—please wait..."
        )
        try:
            await send_converted_office_file(query, context, action)
            await status_msg.edit_text(
                f"✅ Exported as <b>{label}</b>!\n\nChoose your next action:",
                reply_markup=build_hub_keyboard(modified_pages, can_undo=can_undo),
                parse_mode=ParseMode.HTML,
            )
        except Exception as e:
            await status_msg.edit_text(
                f"❌ Export to {label} failed ({html.escape(str(e))}).",
                reply_markup=build_hub_keyboard(modified_pages, can_undo=can_undo),
                parse_mode=ParseMode.HTML,
            )
        return DOCUMENT_HUB

    if action == "download_enc":
        await send_or_edit(
            "🔐 Enter a <b>password</b> to encrypt your final PDF with AES-256:"
        )
        return WAITING_FOR_ENCRYPT_PASSWORD

    # action == "download"
    original_name = context.user_data["original_filename"]
    base_name = os.path.splitext(original_name)[0]
    status_msg = await send_or_edit("📤 Preparing your final PDF...")

    try:
        with open(working_path, "rb") as f:
            await query.message.reply_document(
                document=f, filename=f"edited_{base_name}.pdf"
            )
        if status_msg:
            await status_msg.delete()
    finally:
        cleanup_user_files(context.user_data)

    return ConversationHandler.END


async def receive_encrypt_password(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    password = update.message.text.strip()
    if len(password) < 3:
        await update.message.reply_text(
            "⚠️ Please enter a password with at least 3 characters:"
        )
        return WAITING_FOR_ENCRYPT_PASSWORD

    working_path = context.user_data["working_path"]
    original_name = context.user_data["original_filename"]
    base_name = os.path.splitext(original_name)[0]
    enc_path = os.path.join(TEMP_DIR, f"protected_{base_name}_{uuid.uuid4().hex[:6]}.pdf")
    track_temp_file(context.user_data, enc_path)

    try:
        await asyncio.to_thread(encrypt_pdf_file, working_path, enc_path, password)
        with open(enc_path, "rb") as f:
            await update.message.reply_document(
                document=f,
                filename=f"protected_{base_name}.pdf",
                caption="🔐 Encrypted with AES-256.",
            )
    finally:
        cleanup_user_files(context.user_data)

    return ConversationHandler.END


# ---------------------------------------------------------------------------
# Feature 1/Core Handlers: Line-Reflow Word Replace
# ---------------------------------------------------------------------------


async def receive_old_word(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    old_word = update.message.text
    working_path = context.user_data["working_path"]

    total_pages, matching_pages = await asyncio.to_thread(
        find_matches_by_page, working_path, old_word
    )

    if not matching_pages:
        await update.message.reply_text(
            f"⚠️ Could not find '<code>{html.escape(old_word)}</code>' on any page (check spelling/capitalisation).\n\n"
            "Enter another word to find, or type /cancel.",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_OLD_WORD

    context.user_data["old_word"] = old_word
    context.user_data["total_pages"] = total_pages
    context.user_data["matching_pages"] = matching_pages
    context.user_data["target_page"] = None

    total_matches = sum(matching_pages.values())

    if total_pages == 1:
        await update.message.reply_text(
            f"Found '<code>{html.escape(old_word)}</code>' ({total_matches} occurrence(s)).\n"
            "What should I replace it with? (Or send /delete to remove it.)",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_NEW_WORD

    pages_summary = ", ".join(str(p) for p in sorted(matching_pages.keys()))
    await update.message.reply_text(
        f"🔍 Found <b>'{html.escape(old_word)}'</b> ({total_matches} occurrence(s)) on page(s): <b>{pages_summary}</b>.\n\n"
        "Where should I replace it?",
        reply_markup=build_scope_keyboard(matching_pages),
        parse_mode=ParseMode.HTML,
    )
    return WAITING_FOR_SCOPE


async def receive_scope_choice(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    query = update.callback_query
    await query.answer()

    parts = query.data.split(":")
    choice = parts[1]
    old_word = context.user_data["old_word"]

    if choice == "all":
        context.user_data["target_page"] = None
        await query.edit_message_text(
            f"Replacing <b>'{html.escape(old_word)}'</b> across <b>all matching pages</b>.\n\n"
            "What should I replace it with? (Or send /delete to remove it.)",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_NEW_WORD

    if choice == "page":
        page_num = int(parts[2])
        context.user_data["target_page"] = page_num
        await query.edit_message_text(
            f"Replacing <b>'{html.escape(old_word)}'</b> only on <b>Page {page_num}</b>.\n\n"
            "What should I replace it with? (Or send /delete to remove it.)",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_NEW_WORD

    matching_pages: dict[int, int] = context.user_data["matching_pages"]
    pages_summary = ", ".join(str(p) for p in sorted(matching_pages.keys()))
    await query.edit_message_text(
        f"Enter the <b>page number</b> where you want to replace '{html.escape(old_word)}'\n"
        f"(Available matching pages: {pages_summary}):",
        parse_mode=ParseMode.HTML,
    )
    return WAITING_FOR_PAGE_NUMBER


async def receive_page_number(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    raw_input = update.message.text.strip()
    total_pages: int = context.user_data["total_pages"]
    matching_pages: dict[int, int] = context.user_data["matching_pages"]
    old_word: str = context.user_data["old_word"]

    if not raw_input.isdigit():
        await update.message.reply_text(
            f"⚠️ Enter a valid page number between 1 and {total_pages}, or /cancel."
        )
        return WAITING_FOR_PAGE_NUMBER

    page_num = int(raw_input)
    if page_num < 1 or page_num > total_pages or page_num not in matching_pages:
        pages_summary = ", ".join(str(p) for p in sorted(matching_pages.keys()))
        await update.message.reply_text(
            f"⚠️ '{html.escape(old_word)}' appears on page(s): <b>{pages_summary}</b>.\n"
            "Enter one of those page numbers, or type /cancel:",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_PAGE_NUMBER

    context.user_data["target_page"] = page_num
    await update.message.reply_text(
        f"Replacing <b>'{html.escape(old_word)}'</b> only on <b>Page {page_num}</b>.\n\n"
        "What should I replace it with? (Or send /delete to remove it.)",
        parse_mode=ParseMode.HTML,
    )
    return WAITING_FOR_NEW_WORD


async def apply_replacement_and_respond(
    update: Update, context: ContextTypes.DEFAULT_TYPE, new_word: str
) -> int:
    old_word = context.user_data["old_word"]
    working_path = context.user_data["working_path"]
    is_scanned = context.user_data.get("is_scanned", False)
    target_page: int | None = context.user_data.get("target_page")
    next_path = allocate_next_step_path(context.user_data)

    (
        count,
        modified_pages,
        detected_styles,
        wrapped_lines_total,
        page_bottom_overflow,
    ) = await asyncio.to_thread(
        replace_text_in_pdf,
        working_path,
        next_path,
        old_word,
        new_word,
        is_scanned,
        target_page,
    )

    scope_desc = (
        f"on Page {target_page}"
        if target_page is not None
        else f"across {len(modified_pages)} page(s)"
    )
    styles_summary = (
        html.escape(" | ".join(detected_styles)) if detected_styles else "Auto-matched"
    )
    summary_label = (
        f"Removed '{old_word}' ({scope_desc})"
        if new_word == ""
        else f"'{old_word}' → '{new_word}' ({scope_desc})"
    )

    history = push_revision(context.user_data, next_path, summary_label, modified_pages)

    action_phrase = (
        f"Removed {count} occurrence(s) of '<code>{html.escape(old_word)}</code>' {scope_desc}."
        if new_word == ""
        else f"Replaced {count} occurrence(s) of '<code>{html.escape(old_word)}</code>' with '<code>{html.escape(new_word)}</code>' {scope_desc}."
    )
    wrap_note = (
        f"\n↩️ <b>Auto-wrapped:</b> Overflow text wrapped onto {wrapped_lines_total} new line(s) below."
        if wrapped_lines_total > 0
        else ""
    )
    bottom_note = (
        "\n⚠️ <i>Note: Wrapped text reached near the bottom margin—check the preview.</i>"
        if page_bottom_overflow
        else ""
    )

    await update.message.reply_text(
        f"✅ {action_phrase}\n"
        f"🔤 <b>Auto-matched style:</b> <code>{styles_summary}</code>{wrap_note}{bottom_note}\n\n"
        "Choose your next action:",
        reply_markup=build_hub_keyboard(modified_pages, can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


async def receive_new_word(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    return await apply_replacement_and_respond(update, context, update.message.text)


async def delete_matched_word(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    return await apply_replacement_and_respond(update, context, "")


# ---------------------------------------------------------------------------
# Feature 2 Handlers: Targeted Table-Cell Editor
# ---------------------------------------------------------------------------


async def handle_table_page_select(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    query = update.callback_query
    await query.answer()

    val = query.data.split(":", 1)[1]
    if val == "back":
        can_undo = len(context.user_data.get("history", [])) > 1
        await query.edit_message_text(
            "Choose an action:",
            reply_markup=build_hub_keyboard(
                context.user_data.get("modified_pages", []), can_undo=can_undo
            ),
        )
        return DOCUMENT_HUB

    page_num = int(val)
    context.user_data["table_page"] = page_num
    page_tables = context.user_data["tables_by_page"][page_num]

    if len(page_tables) == 1:
        t_info = page_tables[0]
        context.user_data["table_index"] = t_info["index"]
        context.user_data["table_meta"] = t_info
        await query.edit_message_text(
            f"📊 <b>Page {page_num} — Table 1</b> ({t_info['rows']} rows × {t_info['cols']} cols)\n"
            f"<pre>{html.escape(t_info['preview'])}</pre>\n\n"
            "Enter the <b>Row, Column</b> number to edit (e.g., <code>2, 3</code>):",
            parse_mode=ParseMode.HTML,
        )
        return TABLE_SELECT_CELL

    btns = [
        [
            InlineKeyboardButton(
                f"Table {t['index']} ({t['rows']}×{t['cols']})",
                callback_data=f"tbl_idx:{t['index']}",
            )
        ]
        for t in page_tables
    ]
    btns.append([InlineKeyboardButton("🔙 Back", callback_data="tbl_idx:back")])
    await query.edit_message_text(
        f"📊 Found {len(page_tables)} tables on <b>Page {page_num}</b>. Select one:",
        reply_markup=InlineKeyboardMarkup(btns),
        parse_mode=ParseMode.HTML,
    )
    return TABLE_SELECT_TABLE


async def handle_table_index_select(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    query = update.callback_query
    await query.answer()

    val = query.data.split(":", 1)[1]
    if val == "back":
        can_undo = len(context.user_data.get("history", [])) > 1
        await query.edit_message_text(
            "Choose an action:",
            reply_markup=build_hub_keyboard(
                context.user_data.get("modified_pages", []), can_undo=can_undo
            ),
        )
        return DOCUMENT_HUB

    idx = int(val)
    page_num = context.user_data["table_page"]
    t_info = context.user_data["tables_by_page"][page_num][idx - 1]
    context.user_data["table_index"] = idx
    context.user_data["table_meta"] = t_info

    await query.edit_message_text(
        f"📊 <b>Page {page_num} — Table {idx}</b> ({t_info['rows']} rows × {t_info['cols']} cols)\n"
        f"<pre>{html.escape(t_info['preview'])}</pre>\n\n"
        "Enter the <b>Row, Column</b> number to edit (e.g., <code>2, 3</code>):",
        parse_mode=ParseMode.HTML,
    )
    return TABLE_SELECT_CELL


async def receive_table_cell_coords(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    raw = update.message.text.strip()
    parts = [p.strip() for p in re.split(r"[,xX\s]+", raw) if p.strip()]
    t_meta = context.user_data["table_meta"]

    if len(parts) != 2 or not (parts[0].isdigit() and parts[1].isdigit()):
        await update.message.reply_text(
            "⚠️ Enter two numbers separated by a comma, like <code>2, 3</code> (Row 2, Column 3):",
            parse_mode=ParseMode.HTML,
        )
        return TABLE_SELECT_CELL

    r_num, c_num = int(parts[0]), int(parts[1])
    if r_num < 1 or r_num > t_meta["rows"] or c_num < 1 or c_num > t_meta["cols"]:
        await update.message.reply_text(
            f"⚠️ Out of bounds! This table has <b>{t_meta['rows']} rows</b> and <b>{t_meta['cols']} columns</b>.\n"
            "Enter valid <code>Row, Column</code> coordinates:",
            parse_mode=ParseMode.HTML,
        )
        return TABLE_SELECT_CELL

    context.user_data["table_cell"] = (r_num, c_num)
    await update.message.reply_text(
        f"Editing <b>Row {r_num}, Column {c_num}</b>.\n"
        "Enter the new value for this cell (or send /delete to clear it):",
        parse_mode=ParseMode.HTML,
    )
    return TABLE_ENTER_VALUE


async def apply_table_cell_edit(
    update: Update, context: ContextTypes.DEFAULT_TYPE, new_val: str
) -> int:
    page_num = context.user_data["table_page"]
    t_idx = context.user_data["table_index"]
    r_num, c_num = context.user_data["table_cell"]
    working_path = context.user_data["working_path"]
    is_scanned = context.user_data.get("is_scanned", False)
    next_path = allocate_next_step_path(context.user_data)

    try:
        await asyncio.to_thread(
            edit_table_cell_in_pdf,
            working_path,
            next_path,
            page_num,
            t_idx,
            r_num,
            c_num,
            new_val,
            is_scanned,
        )
    except Exception as e:
        remove_temp_file(context.user_data, next_path)
        context.user_data["edit_step"] -= 1
        can_undo = len(context.user_data.get("history", [])) > 1
        await update.message.reply_text(
            f"❌ Could not update cell ({html.escape(str(e))}).",
            reply_markup=build_hub_keyboard(
                context.user_data.get("modified_pages", []), can_undo=can_undo
            ),
            parse_mode=ParseMode.HTML,
        )
        return DOCUMENT_HUB

    history = push_revision(
        context.user_data,
        next_path,
        f"Table {t_idx} [R{r_num},C{c_num}] → '{new_val}' (Page {page_num})",
        [page_num],
    )
    await update.message.reply_text(
        f"✅ Updated <b>Page {page_num}, Table {t_idx} (Row {r_num}, Col {c_num})</b> to '<code>{html.escape(new_val)}</code>'.",
        reply_markup=build_hub_keyboard([page_num], can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


async def receive_table_cell_value(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    return await apply_table_cell_edit(update, context, update.message.text)


async def clear_table_cell_value(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    return await apply_table_cell_edit(update, context, "")


# ---------------------------------------------------------------------------
# Feature 3 Handlers: Bulk Excel Replacement
# ---------------------------------------------------------------------------


async def receive_bulk_excel(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    doc = update.message.document
    xlsx_path = os.path.join(TEMP_DIR, f"bulk_{uuid.uuid4().hex[:6]}.xlsx")
    tg_file = await doc.get_file()
    await tg_file.download_to_drive(custom_path=xlsx_path)
    track_temp_file(context.user_data, xlsx_path)

    try:
        rules = await asyncio.to_thread(parse_bulk_replace_excel, xlsx_path)
    except Exception as e:
        await update.message.reply_text(
            f"❌ Failed to parse Excel file ({html.escape(str(e))}). Please upload a valid .xlsx or type /cancel:",
            parse_mode=ParseMode.HTML,
        )
        return WAITING_FOR_BULK_EXCEL
    finally:
        remove_temp_file(context.user_data, xlsx_path)

    if not rules:
        await update.message.reply_text(
            "⚠️ No replacement rows were found in the Excel file. Fill Column A & B and upload again:"
        )
        return WAITING_FOR_BULK_EXCEL

    working_path = context.user_data["working_path"]
    is_scanned = context.user_data.get("is_scanned", False)
    next_path = allocate_next_step_path(context.user_data)

    status_msg = await update.message.reply_text(
        f"⏳ Applying {len(rules)} bulk replacement rule(s)..."
    )

    rules_matched, total_reps, mod_pages = await asyncio.to_thread(
        apply_bulk_rules_to_pdf, working_path, next_path, rules, is_scanned
    )

    if total_reps == 0:
        remove_temp_file(context.user_data, next_path)
        context.user_data["edit_step"] -= 1
        can_undo = len(context.user_data.get("history", [])) > 1
        await status_msg.edit_text(
            "⚠️ None of the terms in your Excel sheet matched text in this PDF.",
            reply_markup=build_hub_keyboard(
                context.user_data.get("modified_pages", []), can_undo=can_undo
            ),
        )
        return DOCUMENT_HUB

    history = push_revision(
        context.user_data,
        next_path,
        f"Bulk Excel ({rules_matched} rules, {total_reps} edits)",
        mod_pages,
    )
    await status_msg.edit_text(
        f"✅ <b>Bulk Replace Complete!</b>\n"
        f"• Rules matched: <b>{rules_matched}/{len(rules)}</b>\n"
        f"• Total replacements: <b>{total_reps}</b> across {len(mod_pages)} page(s)",
        reply_markup=build_hub_keyboard(mod_pages, can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


# ---------------------------------------------------------------------------
# Feature 4 Handlers: Permanent Blackout Redaction
# ---------------------------------------------------------------------------


async def handle_redact_mode(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    query = update.callback_query
    await query.answer()

    mode = query.data.split(":", 1)[1]
    if mode == "back":
        can_undo = len(context.user_data.get("history", [])) > 1
        await query.edit_message_text(
            "Choose an action:",
            reply_markup=build_hub_keyboard(
                context.user_data.get("modified_pages", []), can_undo=can_undo
            ),
        )
        return DOCUMENT_HUB

    if mode == "exact":
        await query.edit_message_text(
            "⬛ Enter the exact word, number, or phrase to <b>permanently black out</b>:",
            parse_mode=ParseMode.HTML,
        )
        return REDACT_ENTER_TEXT

    # mode in ("phones", "emails")
    working_path = context.user_data["working_path"]
    next_path = allocate_next_step_path(context.user_data)
    count, mod_pages = await asyncio.to_thread(
        permanent_redact_in_pdf, working_path, next_path, mode
    )

    label = "phone numbers" if mode == "phones" else "email addresses"
    if count == 0:
        remove_temp_file(context.user_data, next_path)
        context.user_data["edit_step"] -= 1
        can_undo = len(context.user_data.get("history", [])) > 1
        await query.edit_message_text(
            f"⚠️ No {label} were detected in this PDF.",
            reply_markup=build_hub_keyboard(
                context.user_data.get("modified_pages", []), can_undo=can_undo
            ),
        )
        return DOCUMENT_HUB

    history = push_revision(
        context.user_data,
        next_path,
        f"Blacked out {count} {label}",
        mod_pages,
    )
    await query.edit_message_text(
        f"⬛ Permanently blacked out <b>{count} {label}</b> across {len(mod_pages)} page(s).",
        reply_markup=build_hub_keyboard(mod_pages, can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


async def receive_redact_exact_text(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    target = update.message.text
    working_path = context.user_data["working_path"]
    next_path = allocate_next_step_path(context.user_data)

    count, mod_pages = await asyncio.to_thread(
        permanent_redact_in_pdf, working_path, next_path, "exact", target
    )

    if count == 0:
        remove_temp_file(context.user_data, next_path)
        context.user_data["edit_step"] -= 1
        await update.message.reply_text(
            f"⚠️ Could not find '<code>{html.escape(target)}</code>' to redact. Enter another term or /cancel:",
            parse_mode=ParseMode.HTML,
        )
        return REDACT_ENTER_TEXT

    history = push_revision(
        context.user_data,
        next_path,
        f"Blacked out '{target}' ({count}×)",
        mod_pages,
    )
    await update.message.reply_text(
        f"⬛ Permanently blacked out <b>{count} occurrence(s)</b> of '<code>{html.escape(target)}</code>'.",
        reply_markup=build_hub_keyboard(mod_pages, can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


# ---------------------------------------------------------------------------
# Feature 5 Handlers: Auto-Transparent Signature & Stamp Placer
# ---------------------------------------------------------------------------


async def receive_signature_image(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    uid = uuid.uuid4().hex[:8]
    if update.message.photo:
        tg_file = await update.message.photo[-1].get_file()
        ext = ".jpg"
    else:
        doc = update.message.document
        tg_file = await doc.get_file()
        ext = os.path.splitext(doc.file_name or "")[1].lower() or ".png"

    raw_sig = os.path.join(TEMP_DIR, f"sig_raw_{uid}{ext}")
    clean_sig = os.path.join(TEMP_DIR, f"sig_clean_{uid}.png")
    await tg_file.download_to_drive(custom_path=raw_sig)
    track_temp_file(context.user_data, raw_sig)
    track_temp_file(context.user_data, clean_sig)

    try:
        await asyncio.to_thread(make_transparent_signature_png, raw_sig, clean_sig)
    except Exception as e:
        await update.message.reply_text(
            f"❌ Could not process signature image ({html.escape(str(e))}). Send another image or /cancel:",
            parse_mode=ParseMode.HTML,
        )
        return SIG_UPLOAD_IMAGE
    finally:
        remove_temp_file(context.user_data, raw_sig)

    context.user_data["sig_png_path"] = clean_sig
    total_pages = get_pdf_page_count(context.user_data["working_path"])

    await update.message.reply_text(
        "✨ Background removed! Where should I place your signature/stamp?",
        reply_markup=build_signature_placement_keyboard(total_pages),
    )
    return SIG_SELECT_PLACEMENT


async def handle_signature_placement(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    query = update.callback_query
    await query.answer()

    mode = query.data.split(":", 1)[1]
    if mode == "back":
        sig_path = context.user_data.pop("sig_png_path", None)
        if sig_path:
            remove_temp_file(context.user_data, sig_path)
        can_undo = len(context.user_data.get("history", [])) > 1
        await query.edit_message_text(
            "Choose an action:",
            reply_markup=build_hub_keyboard(
                context.user_data.get("modified_pages", []), can_undo=can_undo
            ),
        )
        return DOCUMENT_HUB

    if mode == "anchor":
        await query.edit_message_text(
            "📍 Enter the anchor phrase above which the signature should be placed\n"
            "(e.g., <code>Authorized Signatory</code> or <code>Signature</code>):",
            parse_mode=ParseMode.HTML,
        )
        return SIG_ENTER_ANCHOR

    sig_path = context.user_data["sig_png_path"]
    working_path = context.user_data["working_path"]
    next_path = allocate_next_step_path(context.user_data)

    ok, page_num, desc = await asyncio.to_thread(
        place_signature_on_pdf, working_path, next_path, sig_path, mode
    )
    remove_temp_file(context.user_data, sig_path)
    context.user_data.pop("sig_png_path", None)

    history = push_revision(
        context.user_data, next_path, f"Placed signature ({desc})", [page_num]
    )
    await query.edit_message_text(
        f"✍️ Signature placed at <b>{html.escape(desc)}</b>.",
        reply_markup=build_hub_keyboard([page_num], can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


async def receive_signature_anchor(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    anchor = update.message.text.strip()
    sig_path = context.user_data["sig_png_path"]
    working_path = context.user_data["working_path"]
    next_path = allocate_next_step_path(context.user_data)

    ok, page_num, desc = await asyncio.to_thread(
        place_signature_on_pdf, working_path, next_path, sig_path, "anchor", anchor
    )

    if not ok:
        remove_temp_file(context.user_data, next_path)
        context.user_data["edit_step"] -= 1
        await update.message.reply_text(
            f"⚠️ {html.escape(desc)}\nEnter another anchor phrase from the PDF, or type /cancel:",
            parse_mode=ParseMode.HTML,
        )
        return SIG_ENTER_ANCHOR

    remove_temp_file(context.user_data, sig_path)
    context.user_data.pop("sig_png_path", None)

    history = push_revision(
        context.user_data, next_path, f"Placed signature ({desc})", [page_num]
    )
    await update.message.reply_text(
        f"✍️ Signature placed <b>{html.escape(desc)}</b>.",
        reply_markup=build_hub_keyboard([page_num], can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


# ---------------------------------------------------------------------------
# Feature 6 Handlers: Page Organizer & Multi-PDF Merger
# ---------------------------------------------------------------------------


async def handle_organize_menu(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    query = update.callback_query
    await query.answer()

    action = query.data.split(":", 1)[1]
    total_pages = get_pdf_page_count(context.user_data["working_path"])

    if action == "back":
        can_undo = len(context.user_data.get("history", [])) > 1
        await query.edit_message_text(
            "Choose an action:",
            reply_markup=build_hub_keyboard(
                context.user_data.get("modified_pages", []), can_undo=can_undo
            ),
        )
        return DOCUMENT_HUB

    if action == "rotate":
        await query.edit_message_text(
            f"🔄 <b>Rotate Pages</b> (1–{total_pages})\n"
            "Enter <code>page(s):angle</code> (angles: 90, 180, 270).\n"
            "Examples: <code>1:90</code> or <code>2-3:180</code> or <code>all:90</code>",
            parse_mode=ParseMode.HTML,
        )
        return ORGANIZE_ROTATE_INPUT

    if action == "delete":
        await query.edit_message_text(
            f"🗑️ <b>Delete Pages</b> (1–{total_pages})\n"
            "Enter page number(s) to remove (e.g., <code>2</code> or <code>2, 4-5</code>):",
            parse_mode=ParseMode.HTML,
        )
        return ORGANIZE_DELETE_INPUT

    if action == "extract":
        await query.edit_message_text(
            f"✂️ <b>Extract / Keep Pages</b> (1–{total_pages})\n"
            "Enter page number(s) to keep (e.g., <code>1-3, 5</code>):",
            parse_mode=ParseMode.HTML,
        )
        return ORGANIZE_EXTRACT_INPUT

    # action == "merge"
    await query.edit_message_text(
        "➕ Send the second <b>PDF file</b> to append to the end of your current document:"
    )
    return ORGANIZE_MERGE_PDF


async def receive_organize_rotate(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    raw = update.message.text.strip()
    working_path = context.user_data["working_path"]
    total_pages = get_pdf_page_count(working_path)

    if ":" not in raw:
        await update.message.reply_text(
            "⚠️ Use format <code>page(s):angle</code>, e.g. <code>1:90</code> or <code>all:180</code>:",
            parse_mode=ParseMode.HTML,
        )
        return ORGANIZE_ROTATE_INPUT

    page_part, angle_part = raw.split(":", 1)
    if not angle_part.strip().isdigit() or int(angle_part.strip()) not in (90, 180, 270):
        await update.message.reply_text("⚠️ Angle must be 90, 180, or 270:")
        return ORGANIZE_ROTATE_INPUT

    angle = int(angle_part.strip())
    try:
        pages = parse_page_spec(page_part, total_pages)
    except ValueError as e:
        await update.message.reply_text(f"⚠️ {html.escape(str(e))}", parse_mode=ParseMode.HTML)
        return ORGANIZE_ROTATE_INPUT

    next_path = allocate_next_step_path(context.user_data)
    await asyncio.to_thread(rotate_pages_in_pdf, working_path, next_path, pages, angle)
    history = push_revision(
        context.user_data, next_path, f"Rotated page(s) {pages} by {angle}°", pages
    )
    await update.message.reply_text(
        f"🔄 Rotated page(s) <b>{pages}</b> by <b>{angle}°</b>.",
        reply_markup=build_hub_keyboard(pages, can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


async def receive_organize_delete(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    working_path = context.user_data["working_path"]
    total_pages = get_pdf_page_count(working_path)
    try:
        pages = parse_page_spec(update.message.text, total_pages)
        next_path = allocate_next_step_path(context.user_data)
        remaining = await asyncio.to_thread(
            delete_pages_in_pdf, working_path, next_path, pages
        )
    except ValueError as e:
        await update.message.reply_text(f"⚠️ {html.escape(str(e))}", parse_mode=ParseMode.HTML)
        return ORGANIZE_DELETE_INPUT

    history = push_revision(
        context.user_data, next_path, f"Deleted page(s) {pages}", [1]
    )
    await update.message.reply_text(
        f"🗑️ Deleted page(s) <b>{pages}</b>. Document now has <b>{remaining} page(s)</b>.",
        reply_markup=build_hub_keyboard([1], can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


async def receive_organize_extract(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    working_path = context.user_data["working_path"]
    total_pages = get_pdf_page_count(working_path)
    try:
        pages = parse_page_spec(update.message.text, total_pages)
        next_path = allocate_next_step_path(context.user_data)
        remaining = await asyncio.to_thread(
            extract_pages_in_pdf, working_path, next_path, pages
        )
    except ValueError as e:
        await update.message.reply_text(f"⚠️ {html.escape(str(e))}", parse_mode=ParseMode.HTML)
        return ORGANIZE_EXTRACT_INPUT

    history = push_revision(
        context.user_data, next_path, f"Extracted page(s) {pages}", [1]
    )
    await update.message.reply_text(
        f"✂️ Kept page(s) <b>{pages}</b> ({remaining} page(s) total).",
        reply_markup=build_hub_keyboard([1], can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


async def receive_merge_second_pdf(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    doc = update.message.document
    second_raw = os.path.join(TEMP_DIR, f"merge_src_{uuid.uuid4().hex[:6]}.pdf")
    tg_file = await doc.get_file()
    await tg_file.download_to_drive(custom_path=second_raw)
    track_temp_file(context.user_data, second_raw)

    status, msg = inspect_pdf(second_raw)
    if status == "error":
        remove_temp_file(context.user_data, second_raw)
        await update.message.reply_text(
            f"❌ Invalid PDF ({html.escape(msg)}). Send another PDF or /cancel:",
            parse_mode=ParseMode.HTML,
        )
        return ORGANIZE_MERGE_PDF

    if status == "encrypted":
        context.user_data["merge_second_path"] = second_raw
        await update.message.reply_text(
            "🔒 That second PDF is password-protected. Enter its password to unlock and merge:"
        )
        return ORGANIZE_MERGE_PASSWORD

    working_path = context.user_data["working_path"]
    next_path = allocate_next_step_path(context.user_data)
    total_pages = await asyncio.to_thread(
        merge_two_pdfs, working_path, second_raw, next_path
    )
    remove_temp_file(context.user_data, second_raw)

    history = push_revision(
        context.user_data, next_path, f"Merged '{doc.file_name}'", [total_pages]
    )
    await update.message.reply_text(
        f"➕ Merged! Your document now has <b>{total_pages} page(s)</b>.",
        reply_markup=build_hub_keyboard([total_pages], can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


async def receive_merge_second_password(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    pwd = update.message.text.strip()
    enc_second = context.user_data["merge_second_path"]
    dec_second = f"{enc_second}_dec.pdf"
    ok, msg = await asyncio.to_thread(unlock_pdf_file, enc_second, dec_second, pwd)

    if not ok:
        await update.message.reply_text(
            f"❌ {html.escape(msg)} Try again or type /cancel:",
            parse_mode=ParseMode.HTML,
        )
        return ORGANIZE_MERGE_PASSWORD

    remove_temp_file(context.user_data, enc_second)
    track_temp_file(context.user_data, dec_second)

    working_path = context.user_data["working_path"]
    next_path = allocate_next_step_path(context.user_data)
    total_pages = await asyncio.to_thread(
        merge_two_pdfs, working_path, dec_second, next_path
    )
    remove_temp_file(context.user_data, dec_second)
    context.user_data.pop("merge_second_path", None)

    history = push_revision(
        context.user_data, next_path, "Merged unlocked PDF", [total_pages]
    )
    await update.message.reply_text(
        f"➕ Unlocked and merged! Document now has <b>{total_pages} page(s)</b>.",
        reply_markup=build_hub_keyboard([total_pages], can_undo=len(history) > 1),
        parse_mode=ParseMode.HTML,
    )
    return DOCUMENT_HUB


# ---------------------------------------------------------------------------
# Preview & Undo Handlers
# ---------------------------------------------------------------------------


async def preview_edited_page(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> int:
    query = update.callback_query
    await query.answer()

    page_num = int(query.data.split(":", 1)[1])
    working_path = context.user_data["working_path"]
    file_id = context.user_data["file_id"]
    modified_pages: list[int] = context.user_data.get("modified_pages", [page_num])
    can_undo = len(context.user_data.get("history", [])) > 1

    preview_path = os.path.join(
        TEMP_DIR, f"{file_id}_preview_p{page_num}_{uuid.uuid4().hex[:6]}.png"
    )
    track_temp_file(context.user_data, preview_path)

    try:
        await query.edit_message_reply_markup(reply_markup=None)
    except BadRequest:
        pass

    try:
        await asyncio.to_thread(
            render_page_preview_png, working_path, page_num, preview_path
        )
        with open(preview_path, "rb") as img_file:
            await query.message.reply_photo(
                photo=img_file,
                caption=f"👁️ Preview of Page {page_num}",
                reply_markup=build_hub_keyboard(modified_pages, can_undo=can_undo),
            )
    except Exception as e:
        await query.message.reply_text(
            f"⚠️ Could not render preview ({html.escape(str(e))}).",
            reply_markup=build_hub_keyboard(modified_pages, can_undo=can_undo),
            parse_mode=ParseMode.HTML,
        )
    finally:
        remove_temp_file(context.user_data, preview_path)

    return DOCUMENT_HUB


async def undo_last_edit(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    query = update.callback_query
    history: list[dict] = context.user_data.get("history", [])

    if len(history) <= 1:
        await query.answer("Nothing to undo.", show_alert=True)
        return DOCUMENT_HUB

    await query.answer("Reverted last edit")

    undone_revision = history.pop()
    remove_temp_file(context.user_data, undone_revision["path"])

    current_revision = history[-1]
    context.user_data["working_path"] = current_revision["path"]
    context.user_data["modified_pages"] = current_revision.get("modified_pages", [])

    remaining_edits = len(history) - 1
    status_line = (
        f"Active edits remaining: <b>{remaining_edits}</b>."
        if remaining_edits > 0
        else "Document restored to its <b>original state</b>."
    )
    msg_text = (
        f"↩️ Reverted: <code>{html.escape(undone_revision['summary'])}</code>.\n"
        f"{status_line}\n\nChoose your next action:"
    )
    keyboard = build_hub_keyboard(
        context.user_data["modified_pages"], can_undo=remaining_edits > 0
    )

    is_photo_msg = bool(query.message and query.message.photo)
    if is_photo_msg:
        try:
            await query.edit_message_reply_markup(reply_markup=None)
        except BadRequest:
            pass
        await query.message.reply_text(
            msg_text, reply_markup=keyboard, parse_mode=ParseMode.HTML
        )
    else:
        await query.edit_message_text(
            msg_text, reply_markup=keyboard, parse_mode=ParseMode.HTML
        )

    return DOCUMENT_HUB


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    cleanup_user_files(context.user_data)
    await update.message.reply_text("Operation cancelled. Send /start to begin again.")
    return ConversationHandler.END


async def global_error_handler(
    update: object, context: ContextTypes.DEFAULT_TYPE
) -> None:
    logger.exception("Unhandled exception while processing update:", exc_info=context.error)


# ---------------------------------------------------------------------------
# Entrypoint with 24/7 Health Server & Auto-Recovery Loop
# ---------------------------------------------------------------------------


def build_application() -> Application:
    app = Application.builder().token(BOT_TOKEN).build()

    pdf_filter = filters.Document.PDF | filters.Document.FileExtension("pdf")
    zip_filter = filters.Document.MimeType("application/zip") | filters.Document.FileExtension("zip")
    xlsx_filter = (
        filters.Document.MimeType(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        | filters.Document.FileExtension("xlsx")
    )
    image_filter = (
        filters.PHOTO
        | filters.Document.MimeType("image/jpeg")
        | filters.Document.MimeType("image/png")
        | filters.Document.MimeType("image/webp")
        | filters.Document.FileExtension("jpg", "jpeg", "png", "webp")
    )

    conv_handler = ConversationHandler(
        entry_points=[CommandHandler("start", start)],
        states={
            WAITING_FOR_FILE: [
                MessageHandler(pdf_filter, receive_pdf),
                MessageHandler(image_filter, receive_image),
                MessageHandler(zip_filter, receive_zip),
            ],
            WAITING_FOR_UNLOCK_PASSWORD: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_unlock_password),
            ],
            COLLECTING_IMAGES: [
                MessageHandler(image_filter, receive_image),
                CallbackQueryHandler(handle_image_batch_action, pattern=r"^images:"),
                MessageHandler(
                    pdf_filter | zip_filter | (filters.TEXT & ~filters.COMMAND),
                    warn_collecting_images,
                ),
            ],
            WAITING_FOR_OCR_LANG: [
                CallbackQueryHandler(receive_ocr_lang, pattern=r"^ocr:"),
            ],
            DOCUMENT_HUB: [
                CallbackQueryHandler(handle_hub_action, pattern=r"^hub:"),
                CallbackQueryHandler(preview_edited_page, pattern=r"^preview:"),
                CallbackQueryHandler(undo_last_edit, pattern=r"^undo:"),
            ],
            WAITING_FOR_OLD_WORD: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_old_word),
            ],
            WAITING_FOR_SCOPE: [
                CallbackQueryHandler(receive_scope_choice, pattern=r"^scope:"),
            ],
            WAITING_FOR_PAGE_NUMBER: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_page_number),
            ],
            WAITING_FOR_NEW_WORD: [
                CommandHandler("delete", delete_matched_word),
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_new_word),
            ],
            TABLE_SELECT_PAGE: [
                CallbackQueryHandler(handle_table_page_select, pattern=r"^tbl_page:"),
            ],
            TABLE_SELECT_TABLE: [
                CallbackQueryHandler(handle_table_index_select, pattern=r"^tbl_idx:"),
            ],
            TABLE_SELECT_CELL: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_table_cell_coords),
            ],
            TABLE_ENTER_VALUE: [
                CommandHandler("delete", clear_table_cell_value),
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_table_cell_value),
            ],
            WAITING_FOR_BULK_EXCEL: [
                MessageHandler(xlsx_filter, receive_bulk_excel),
            ],
            REDACT_SELECT_MODE: [
                CallbackQueryHandler(handle_redact_mode, pattern=r"^redact_mode:"),
            ],
            REDACT_ENTER_TEXT: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_redact_exact_text),
            ],
            SIG_UPLOAD_IMAGE: [
                MessageHandler(image_filter, receive_signature_image),
            ],
            SIG_SELECT_PLACEMENT: [
                CallbackQueryHandler(handle_signature_placement, pattern=r"^sig_pos:"),
            ],
            SIG_ENTER_ANCHOR: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_signature_anchor),
            ],
            ORGANIZE_MENU: [
                CallbackQueryHandler(handle_organize_menu, pattern=r"^org:"),
            ],
            ORGANIZE_ROTATE_INPUT: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_organize_rotate),
            ],
            ORGANIZE_DELETE_INPUT: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_organize_delete),
            ],
            ORGANIZE_EXTRACT_INPUT: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_organize_extract),
            ],
            ORGANIZE_MERGE_PDF: [
                MessageHandler(pdf_filter, receive_merge_second_pdf),
            ],
            ORGANIZE_MERGE_PASSWORD: [
                MessageHandler(
                    filters.TEXT & ~filters.COMMAND, receive_merge_second_password
                ),
            ],
            WAITING_FOR_ENCRYPT_PASSWORD: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_encrypt_password),
            ],
            ZIP_SELECT_MODE: [
                CallbackQueryHandler(handle_zip_mode, pattern=r"^zip_mode:"),
            ],
            ZIP_ENTER_OLD_WORD: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_zip_old_word),
            ],
            ZIP_ENTER_NEW_WORD: [
                CommandHandler("delete", delete_zip_word),
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_zip_new_word),
            ],
            ZIP_UPLOAD_BULK_EXCEL: [
                MessageHandler(xlsx_filter, receive_zip_bulk_excel),
            ],
        },
        fallbacks=[CommandHandler("start", start), CommandHandler("cancel", cancel)],
        allow_reentry=True,
    )

    app.add_handler(conv_handler)
    app.add_error_handler(global_error_handler)
    return app


def main():
    if not BOT_TOKEN or BOT_TOKEN == "YOUR_TELEGRAM_BOT_TOKEN":
        raise RuntimeError(
            "Set your Telegram Bot Token in BOT_TOKEN or the TELEGRAM_BOT_TOKEN environment variable."
        )

    # Start zero-dependency HTTP server so cloud platforms & UptimeRobot keep the process awake 24/7
    start_health_server(HEALTH_PORT)

    backoff = 3
    while True:
        try:
            logger.info("Starting Telegram PDF Bot polling loop...")
            app = build_application()
            app.run_polling(drop_pending_updates=False)
            break
        except (NetworkError, TimedOut) as net_err:
            logger.warning(
                "Transient Telegram network error (%s). Reconnecting in %ss...",
                net_err,
                backoff,
            )
            time.sleep(backoff)
            backoff = min(backoff * 2, 60)
        except KeyboardInterrupt:
            logger.info("Bot stopped manually.")
            break
        except Exception as exc:
            logger.exception("Unexpected crash (%s). Restarting in %ss...", exc, backoff)
            time.sleep(backoff)
            backoff = min(backoff * 2, 60)


if __name__ == "__main__":
    main()
