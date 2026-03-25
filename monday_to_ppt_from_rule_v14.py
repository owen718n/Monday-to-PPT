import io
import json
import os
import tempfile
import textwrap
from copy import deepcopy
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import requests
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt


API_URL = "https://api.monday.com/v2"
API_VERSION = os.getenv("MONDAY_API_VERSION", "2025-04")
TOKEN = os.getenv("MONDAY_API_TOKEN", "eyJhbGciOiJIUzI1NiJ9.eyJ0aWQiOjUyNTkwODExMiwiYWFpIjoxMSwidWlkIjo2ODEyMTYxMywiaWFkIjoiMjAyNS0wNi0xM1QwNDowMDoxNy4wMDBaIiwicGVyIjoibWU6d3JpdGUiLCJhY3RpZCI6MjYzMTYxNTksInJnbiI6ImFwc2UyIn0.l_VCsvsabCwF1gC55poSRvWJL9edZek6wXtyeg8kMuY").strip()
DEFAULT_TEMPLATE = "ECO_Template Direct.pptx"
DEFAULT_OUTPUT_DIR = str(Path.home() / "Desktop")
LAST_BOARD_FILE = Path.home() / ".monday_ppt_last_board.txt"
# If you want a literal hard-coded board ID, put it here, e.g. "1234567890".
# If left blank, the app will use the last successfully loaded board ID.
FIXED_BOARD_ID = ""
AUTO_LOAD_BOARD_ON_START = True

# These are taken directly from the uploaded Excel rule sheet.
RULE_COLUMN_IDS = {
    "title": "name",
    "small_box_1": "color_mkqpmjeg",
    "change_no": "text",
    "small_box_4": "dropdown_mktd1h3p",
    "change_description": "long_text_mktfza9w",
    "old_picture": "file_mktf6t9c",
    "old_material_text": "text_mm1hb4k8",
    "old_icon_1": "color_mm1hsjg3",
    "old_icon_2": "color_mm1he38y",
    "new_picture": "file_mktffep7",
    "new_material_text": "text_mm1hqg98",
    "change_plan": "long_text_mkq0cd1t",
    "break_point": "date_mm1gk0rw",
}

# PowerPoint shape indexes derived from the supplied template.
SHAPE_MAP = {
    "title": 1,
    "small_box_1": 2,
    "small_box_4": 3,
    "small_box_2_no": 4,
    "desc_box": 5,
    "old_picture_frame": 6,
    "new_picture_frame": 7,
    "date_group": 8,
    "watermark": 9,
    "new_picture_label": 10,
    "old_picture_label": 11,
    "eco_box": 12,
    "plan_break_box": 13,
    "old_picture_image": 23,
    "new_picture_image": 24,
    "old_material_text": 25,
    "old_icon_1": 26,
    "old_icon_2": 27,
    "new_material_text": 28,
}

STATUS_SETS = {
    "inventory_preparation": {"Old Stock": 29, "Old PO": 30, "Standard": 31, "Equipment": 32, "New Stock": 33, "Training": 34, "New PO": 35, "SOP": 36, "Training 2": 37},
    "implement_action": {"Design Implement": 38, "Marketing Implement": 39, "Sales Implement": 40, "Purchasing Implement": 41, "Inventory Implement": 42, "Planning Implement": 43, "Production Implement": 44, "Warranty Implement": 45},
    "marketing_release": {"Super BoM": 46, "Spec": 47, "Support": 48, "Release": 49, "Materials Update": 50, "Notification": 51, "Pending Order": 52, "PO Adjust": 53, "Supplier": 54, "Cost": 55, "Stock Update": 56, "Obsolete Review": 57, "BoM": 58, "Spec 2": 59, "Schedule": 60},
}
# Note: the Excel rule file did not define any Monday mapping for these circles,
# so the program leaves them untouched by default.


def ensure_token() -> str:
    if not TOKEN:
        raise RuntimeError(
            "MONDAY_API_TOKEN environment variable is not set.\n"
            "Windows PowerShell example:\n"
            "$env:MONDAY_API_TOKEN=\"your_token\""
        )
    return TOKEN


class MondayClient:
    def __init__(self, token: str):
        self.session = requests.Session()
        self.session.headers.update(
            {
                "Authorization": token,
                "Content-Type": "application/json",
                "API-Version": API_VERSION,
            }
        )

    def gql(self, query: str, variables: Optional[dict] = None) -> dict:
        resp = self.session.post(API_URL, json={"query": query, "variables": variables or {}}, timeout=60)
        resp.raise_for_status()
        data = resp.json()
        if data.get("errors"):
            msg = "\n".join(err.get("message", str(err)) for err in data["errors"])
            raise RuntimeError(msg)
        return data["data"]

    def get_board_summary(self, board_id: int, limit: int = 200) -> tuple[list[dict], list[dict]]:
        query = f"""
        query($limit:Int!) {{
          boards(ids:[{json.dumps(str(board_id))}]) {{
            id
            name
            columns {{
              id
              title
              type
              settings_str
            }}
            items_page(limit:$limit) {{
              items {{
                id
                name
              }}
            }}
          }}
        }}
        """
        data = self.gql(query, {"limit": limit})
        boards = data.get("boards", [])
        if not boards:
            raise RuntimeError(f"Board {board_id} not found or no permission.")
        board = boards[0]
        return board["columns"], board["items_page"]["items"]

    def get_item_details(self, item_id: int) -> dict:
        # Keep this query schema-safe across Monday API versions.
        # We only request base fields that exist on ColumnValue, then parse JSON in Python.
        query = f"""
        query {{
          items(ids:[{json.dumps(str(item_id))}]) {{
            id
            name
            column_values {{
              id
              type
              text
              value
            }}
          }}
        }}
        """
        data = self.gql(query)
        items = data.get("items", [])
        if not items:
            raise RuntimeError(f"Item {item_id} not found or no permission.")
        return items[0]

    def get_assets_by_ids(self, asset_ids: list[int]) -> list[dict]:
        if not asset_ids:
            return []
        ids_literal = ", ".join(str(int(x)) for x in asset_ids)
        query = f"""
        query {{
          assets(ids:[{ids_literal}]) {{
            id
            name
            public_url
            url
          }}
        }}
        """
        data = self.gql(query)
        return data.get("assets", [])

    def download_file(self, url: str) -> bytes:
        headers = {
            "User-Agent": "Mozilla/5.0",
            "Accept": "*/*",
        }
        # Important:
        # - public_url is a pre-signed S3 URL and must be fetched WITHOUT Monday auth headers
        # - protected_static URL typically returns 401 outside the Monday web session
        resp = requests.get(url, timeout=120, allow_redirects=True, headers=headers)
        resp.raise_for_status()
        return resp.content


def parse_json(value: Optional[str]) -> dict:
    if not value:
        return {}
    try:
        return json.loads(value)
    except Exception:
        return {}


def walk_json(obj):
    if isinstance(obj, dict):
        yield obj
        for v in obj.values():
            yield from walk_json(v)
    elif isinstance(obj, list):
        for item in obj:
            yield from walk_json(item)


def extract_file_refs(value_json: dict, raw_value: str = "", raw_text: str = "") -> tuple[list[int], list[str]]:
    import re

    asset_ids: list[int] = []
    urls: list[str] = []
    seen_ids = set()
    seen_urls = set()

    for node in walk_json(value_json):
        if not isinstance(node, dict):
            continue

        for key in ("assetId", "asset_id", "assetIdValue", "fileId", "file_id", "id"):
            val = node.get(key)
            if val is None:
                continue
            try:
                n = int(str(val))
                if n not in seen_ids:
                    seen_ids.add(n)
                    asset_ids.append(n)
            except Exception:
                pass

        for key in ("public_url", "url", "uploaded_file_url", "file_url"):
            val = node.get(key)
            if isinstance(val, str) and val.strip():
                u = val.strip()
                if u not in seen_urls:
                    seen_urls.add(u)
                    urls.append(u)

    haystack = "\n".join(x for x in [raw_value or "", raw_text or ""] if x)

    # Regex fallback for asset/file ids
    for m in re.finditer(r'(?:"assetId"|"asset_id"|"fileId"|"file_id"|"asset_id")\s*:\s*"?([0-9]{3,})"?', haystack):
        try:
            n = int(m.group(1))
            if n not in seen_ids:
                seen_ids.add(n)
                asset_ids.append(n)
        except Exception:
            pass

    # Regex fallback for URLs
    for m in re.finditer(r'https?://[^\s"\\]+', haystack):
        u = m.group(0).strip()
        if u not in seen_urls:
            seen_urls.add(u)
            urls.append(u)

    return asset_ids, urls


def hex_to_rgb(hex_str: str) -> RGBColor:
    s = (hex_str or "").strip().lstrip("#")
    if len(s) == 3:
        s = "".join(ch * 2 for ch in s)
    if len(s) != 6:
        return RGBColor(0, 0, 0)
    return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def monday_status_style(column_meta: dict, column_value: dict) -> tuple[str, Optional[str]]:
    """Return (label, hex_color)."""
    label = (column_value.get("label") or column_value.get("text") or "").strip()
    value_json = parse_json(column_value.get("value"))

    # First try label_style or style from value JSON.
    for key in ("label_style", "style"):
        style = value_json.get(key)
        if isinstance(style, dict):
            color = style.get("color") or style.get("border") or style.get("var_name")
            if color and color.startswith("#"):
                return label, color

    # Then map index using board column settings.
    settings = parse_json(column_meta.get("settings_str"))
    index = column_value.get("index")
    if index is None:
        value_index = value_json.get("index")
        if value_index is not None:
            index = value_index
    labels_colors = settings.get("labels_colors") or settings.get("labels_colors_v2") or {}
    if index is not None:
        info = labels_colors.get(str(index)) or labels_colors.get(index)
        if isinstance(info, dict):
            color = info.get("color")
            if color and color.startswith("#"):
                return label, color

    # Then try matching by label text.
    for key, info in labels_colors.items() if isinstance(labels_colors, dict) else []:
        if isinstance(info, dict) and info.get("label") == label:
            color = info.get("color")
            if color and color.startswith("#"):
                return label, color

    return label, None


@dataclass
class RenderData:
    title: str = ""
    small_box_1_text: str = ""
    small_box_1_color: Optional[str] = None
    change_no: str = ""
    today_text: str = ""
    small_box_4_text: str = ""
    change_description: str = ""
    old_picture_bytes: Optional[bytes] = None
    old_picture_name: str = ""
    old_material_text: str = ""
    old_icon_1_text: str = ""
    old_icon_1_color: Optional[str] = None
    old_icon_2_text: str = ""
    old_icon_2_color: Optional[str] = None
    new_picture_bytes: Optional[bytes] = None
    new_picture_name: str = ""
    new_material_text: str = ""
    change_plan: str = ""
    break_point_date: str = ""
    old_picture_raw_text: str = ""
    old_picture_raw_value: str = ""
    new_picture_raw_text: str = ""
    new_picture_raw_value: str = ""


class PPTBuilder:
    def __init__(self, template_path: str):
        self.prs = Presentation(template_path)
        self.slide = self.prs.slides[0]

    def shape(self, key: str):
        return self.slide.shapes[SHAPE_MAP[key]]

    def set_text_keep_style(self, shape, text: str, paragraph_index: int = 0, fit: bool = False,
                            align: Optional[int] = None, font_rgb: Optional[RGBColor] = None):
        tf = shape.text_frame
        while len(tf.paragraphs) <= paragraph_index:
            tf.add_paragraph()
        p = tf.paragraphs[paragraph_index]
        old_runs = list(p.runs)
        font_template = old_runs[0].font if old_runs else None
        p.clear()
        run = p.add_run()
        run.text = text
        if font_template is not None:
            if font_template.name:
                run.font.name = font_template.name
            if font_template.size:
                run.font.size = font_template.size
            if font_template.bold is not None:
                run.font.bold = font_template.bold
            if font_template.italic is not None:
                run.font.italic = font_template.italic
            if font_template.color and font_template.color.type is not None:
                try:
                    rgb = font_template.color.rgb
                    if rgb is not None:
                        run.font.color.rgb = rgb
                except Exception:
                    pass
        if font_rgb is not None:
            run.font.color.rgb = font_rgb
        if align is not None:
            p.alignment = align
        if fit:
            self._shrink_font_to_fit(shape)
        return run

    def _all_text_chars(self, shape) -> int:
        if not hasattr(shape, "text_frame"):
            return 0
        return sum(len(p.text or "") for p in shape.text_frame.paragraphs)

    def _shrink_font_to_fit(self, shape, min_pt: int = 8):
        chars = self._all_text_chars(shape)
        if chars == 0:
            return
        width_in = shape.width / 914400
        height_in = shape.height / 914400
        target = 18
        if chars > 22:
            target = 16
        if chars > 35:
            target = 14
        if chars > 50:
            target = 12
        if chars > 80 or width_in < 1.5 or height_in < 0.4:
            target = 10
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                current = r.font.size.pt if r.font.size else target
                r.font.size = Pt(max(min(current, target), min_pt))

    def set_fill(self, shape, hex_color: Optional[str]):
        if not hex_color:
            return
        shape.fill.solid()
        shape.fill.fore_color.rgb = hex_to_rgb(hex_color)

    def _get_shape_color_rgb(self, shape) -> Optional[RGBColor]:
        try:
            if shape.fill.type is not None:
                return shape.fill.fore_color.rgb
        except Exception:
            pass
        try:
            return shape.line.color.rgb
        except Exception:
            pass
        return None

    def _resolve_box_color_rgb(self, shape) -> Optional[RGBColor]:
        rgb = self._get_shape_color_rgb(shape)
        if rgb is not None:
            return rgb
        if hasattr(shape, "shapes"):
            for child in shape.shapes:
                rgb = self._get_shape_color_rgb(child)
                if rgb is not None:
                    return rgb
        return None

    def _force_text_color(self, shape, rgb: RGBColor):
        if not hasattr(shape, "text_frame"):
            return
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                r.font.color.rgb = rgb

    def _resize_box_width_for_single_line(self, shape, text: str, min_padding_emus: int = 200000):
        if not hasattr(shape, "text_frame"):
            return
        tf = shape.text_frame
        tf.word_wrap = False

        if not text:
            return

        font_pt = None
        if tf.paragraphs and tf.paragraphs[0].runs and tf.paragraphs[0].runs[0].font.size:
            font_pt = tf.paragraphs[0].runs[0].font.size.pt
        if font_pt is None:
            font_pt = 14

        # Heuristic width estimation for latin/number-heavy labels.
        # 1 pt ~= 12700 EMU; average glyph width ~= 0.55 * font size.
        est_char_emu = int(font_pt * 12700 * 0.55)
        required_width = max(shape.width, len(text) * est_char_emu + min_padding_emus)
        if required_width <= shape.width:
            return

        old_right = shape.left + shape.width
        shape.width = required_width
        shape.left = old_right - shape.width

    def build(self, data: RenderData, output_path: str):
        # Title
        title_shape = self.shape("title")
        self.set_text_keep_style(title_shape, data.title)
        self._adjust_title_layout()

        # Top small boxes
        sb1 = self.shape("small_box_1")
        self.set_text_keep_style(sb1, data.small_box_1_text, align=PP_ALIGN.CENTER, fit=True)
        self.set_fill(sb1, data.small_box_1_color)
        self._center_text_box(sb1)

        sb2 = self.shape("small_box_2_no")
        sb2_rgb = self._resolve_box_color_rgb(sb2)
        self.set_text_keep_style(sb2, f"NO. {data.change_no}".strip(), align=PP_ALIGN.CENTER, fit=True, font_rgb=sb2_rgb)
        self._center_text_box(sb2)

        group = self.shape("date_group")
        if hasattr(group, "shapes") and len(group.shapes) >= 1:
            group_text_shape = group.shapes[0]
            group_rgb = self._resolve_box_color_rgb(group)
            self.set_text_keep_style(group_text_shape, data.today_text, align=PP_ALIGN.CENTER, fit=True, font_rgb=group_rgb)
            self._center_text_box(group_text_shape)

        sb4 = self.shape("small_box_4")
        sb4_rgb = self._resolve_box_color_rgb(sb4)
        self.set_text_keep_style(sb4, data.small_box_4_text, align=PP_ALIGN.CENTER, fit=True, font_rgb=sb4_rgb)
        self._resize_box_width_for_single_line(sb4, data.small_box_4_text)
        self._center_text_box(sb4)

        # Main description
        desc = self.shape("desc_box")
        tf = desc.text_frame
        if len(tf.paragraphs) < 2:
            tf.add_paragraph()
        self.set_text_keep_style(desc, tf.paragraphs[0].text, paragraph_index=0, font_rgb=RGBColor(0, 0, 0))
        self.set_text_keep_style(desc, data.change_description, paragraph_index=1, font_rgb=RGBColor(0, 0, 0))
        self._force_text_color(desc, RGBColor(0, 0, 0))

        # Pictures and related material text/icons
        old_pic_shape = self.shape("old_picture_image")
        new_pic_shape = self.shape("new_picture_image")
        old_material_shape = self.shape("old_material_text")
        new_material_shape = self.shape("new_material_text")
        old_icon_1_shape = self.shape("old_icon_1")
        old_icon_2_shape = self.shape("old_icon_2")

        self._replace_picture_with_shapes(
            pic_shape=old_pic_shape,
            image_bytes=data.old_picture_bytes,
            material_shape=old_material_shape,
            material_text=data.old_material_text,
            icon1_shape=old_icon_1_shape,
            icon1_text=data.old_icon_1_text,
            icon1_color=data.old_icon_1_color,
            icon2_shape=old_icon_2_shape,
            icon2_text=data.old_icon_2_text,
            icon2_color=data.old_icon_2_color,
        )
        self._replace_picture_with_shapes(
            pic_shape=new_pic_shape,
            image_bytes=data.new_picture_bytes,
            material_shape=new_material_shape,
            material_text=data.new_material_text,
            icon1_shape=None,
            icon1_text="",
            icon1_color=None,
            icon2_shape=None,
            icon2_text="",
            icon2_color=None,
        )

        # Change plan + break point
        plan_box = self.shape("plan_break_box")
        tf = plan_box.text_frame
        while len(tf.paragraphs) < 5:
            tf.add_paragraph()
        self.set_text_keep_style(plan_box, tf.paragraphs[0].text, paragraph_index=0, font_rgb=RGBColor(0, 0, 0))
        self.set_text_keep_style(plan_box, data.change_plan, paragraph_index=1, font_rgb=RGBColor(0, 0, 0))
        self.set_text_keep_style(plan_box, tf.paragraphs[3].text if len(tf.paragraphs) > 3 else "Break Point", paragraph_index=3, font_rgb=RGBColor(0, 0, 0))
        suffix = " (ETA to Regent)" if data.break_point_date else tf.paragraphs[4].text.replace(tf.paragraphs[4].text.split("(")[0], "").strip()
        bp_text = f"{data.break_point_date} (ETA to Regent)" if data.break_point_date else tf.paragraphs[4].text
        self.set_text_keep_style(plan_box, bp_text, paragraph_index=4, font_rgb=RGBColor(0, 0, 0))
        self._force_text_color(plan_box, RGBColor(0, 0, 0))

        self.prs.save(output_path)

    def _adjust_title_layout(self):
        title = self.shape("title")
        eco = self.shape("eco_box")
        watermark = self.shape("watermark")
        gap = 120000
        max_right = min(watermark.left - gap, eco.left - gap)
        title.width = max(title.width, max_right - title.left)
        title.text_frame.word_wrap = True
        title.text_frame.auto_size = None

    def _center_text_box(self, shape):
        shape.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        for p in shape.text_frame.paragraphs:
            if p.alignment is None:
                p.alignment = PP_ALIGN.CENTER

    def _replace_picture_with_shapes(self, pic_shape, image_bytes: Optional[bytes], material_shape, material_text: str,
                                     icon1_shape=None, icon1_text: str = "", icon1_color: Optional[str] = None,
                                     icon2_shape=None, icon2_text: str = "", icon2_color: Optional[str] = None):
        left, top, width, height = pic_shape.left, pic_shape.top, pic_shape.width, pic_shape.height

        # Keep original template positions as fallback.
        material_default_left = material_shape.left
        material_default_top = material_shape.top
        icon1_default_left = icon1_shape.left if icon1_shape is not None else None
        icon1_default_top = icon1_shape.top if icon1_shape is not None else None
        icon2_default_left = icon2_shape.left if icon2_shape is not None else None
        icon2_default_top = icon2_shape.top if icon2_shape is not None else None

        # 1) First update the material textbox and icon text/fill using their own shapes.
        self.set_text_keep_style(material_shape, material_text)
        if icon1_shape is not None and icon1_text:
            self.set_text_keep_style(icon1_shape, icon1_text, align=PP_ALIGN.CENTER, fit=True)
            self.set_fill(icon1_shape, icon1_color)
            self._center_text_box(icon1_shape)
        if icon2_shape is not None and icon2_text:
            self.set_text_keep_style(icon2_shape, icon2_text, align=PP_ALIGN.CENTER, fit=True)
            self.set_fill(icon2_shape, icon2_color)
            self._center_text_box(icon2_shape)

        if not image_bytes:
            return

        # 2) Calculate displayed image size without cropping.
        image_stream = io.BytesIO(image_bytes)
        try:
            with Image.open(image_stream) as im:
                img_w, img_h = im.size
        finally:
            image_stream.seek(0)

        if not img_w or not img_h:
            return

        scale = min(width / img_w, height / img_h)
        disp_w = int(img_w * scale)
        disp_h = int(img_h * scale)
        img_left = left + (width - disp_w) // 2
        img_top = top + (height - disp_h) // 2

        # 3) Add new image first.
        self.slide.shapes.add_picture(image_stream, img_left, img_top, width=disp_w, height=disp_h)

        # 4) Delete the old template picture AFTER the new one is added.
        try:
            sp = pic_shape._element
            sp.getparent().remove(sp)
        except Exception:
            pass

        # 5) Re-layout material/icon based on actual visible image size and remaining room.
        margin = 50000
        gap = 30000

        right_free = (left + width) - (img_left + disp_w)
        needed_for_icons = 0
        if icon1_shape is not None and icon1_text:
            needed_for_icons += icon1_shape.width + gap
        if icon2_shape is not None and icon2_text:
            needed_for_icons += icon2_shape.width + gap
        needed_total = material_shape.width + needed_for_icons + margin

        if right_free >= needed_total and disp_h >= material_shape.height:
            material_shape.left = img_left + disp_w + margin
            material_shape.top = img_top + disp_h // 2 - material_shape.height // 2

            next_left = material_shape.left + material_shape.width + gap
            if icon1_shape is not None and icon1_text:
                icon1_shape.left = next_left
                icon1_shape.top = material_shape.top + material_shape.height // 2 - icon1_shape.height // 2
                next_left = icon1_shape.left + icon1_shape.width + gap
            if icon2_shape is not None and icon2_text:
                icon2_shape.left = next_left
                icon2_shape.top = material_shape.top + material_shape.height // 2 - icon2_shape.height // 2
        else:
            material_shape.left = material_default_left
            material_shape.top = material_default_top
            if icon1_shape is not None and icon1_text:
                icon1_shape.left = icon1_default_left
                icon1_shape.top = icon1_default_top
            if icon2_shape is not None and icon2_text:
                icon2_shape.left = icon2_default_left
                icon2_shape.top = icon2_default_top


def choose_first_file(files: list[dict]) -> Optional[dict]:
    if not files:
        return None
    return files[0]


def normalize_text(text: Optional[str]) -> str:
    return (text or "").replace("\r\n", "\n").replace("\r", "\n").strip()


def simplify_4_plus(text: str) -> str:
    text = normalize_text(text)
    return "4+" if "4+" in text else text


def format_today() -> str:
    return date.today().strftime("%d/%m/%Y")


def format_break_date(col: dict) -> str:
    # Prefer GraphQL date field; fall back to text.
    raw_date = col.get("date")
    if raw_date is None:
        value_json = parse_json(col.get("value"))
        raw_date = value_json.get("date")
    if raw_date:
        try:
            dt = datetime.strptime(raw_date, "%Y-%m-%d")
            return dt.strftime("%d/%m/%Y")
        except Exception:
            pass
    txt = normalize_text(col.get("text"))
    if txt:
        return txt
    value_json = parse_json(col.get("value"))
    raw_date = value_json.get("date")
    if raw_date:
        try:
            dt = datetime.strptime(raw_date, "%Y-%m-%d")
            return dt.strftime("%d/%m/%Y")
        except Exception:
            return raw_date
    return ""


def get_file_info(client: MondayClient, col: dict) -> tuple[Optional[bytes], str]:
    raw_value = col.get("value") or ""
    raw_text = col.get("text") or ""
    value_json = parse_json(raw_value)
    asset_ids, urls = extract_file_refs(value_json, raw_value=raw_value, raw_text=raw_text)

    if asset_ids:
        try:
            assets = client.get_assets_by_ids(asset_ids)
        except Exception:
            assets = []
        for a in assets:
            for url_key in ("public_url", "url"):
                url = a.get(url_key)
                if url:
                    try:
                        return client.download_file(url), a.get("name", "")
                    except Exception:
                        pass

    for url in urls:
        try:
            return client.download_file(url), Path(url.split("?")[0]).name
        except Exception:
            pass

    return None, ""


def build_render_data(client: MondayClient, columns_meta: list[dict], item: dict) -> RenderData:
    meta_by_id = {c["id"]: c for c in columns_meta}
    values_by_id = {c["id"]: c for c in item.get("column_values", [])}

    def col(cid: str) -> dict:
        return values_by_id.get(cid, {})

    title = item.get("name", "") if RULE_COLUMN_IDS["title"] == "name" else normalize_text(col(RULE_COLUMN_IDS["title"]).get("text"))

    sb1_col = col(RULE_COLUMN_IDS["small_box_1"])
    sb1_label, sb1_color = monday_status_style(meta_by_id.get(RULE_COLUMN_IDS["small_box_1"], {}), sb1_col)

    old_icon_1_col = col(RULE_COLUMN_IDS["old_icon_1"])
    old_icon_1_label, old_icon_1_color = monday_status_style(meta_by_id.get(RULE_COLUMN_IDS["old_icon_1"], {}), old_icon_1_col)
    old_icon_1_text = ""
    if old_icon_1_label in {"Interchangeable", "With Condition"}:
        old_icon_1_text = "I"
    elif old_icon_1_label == "Not Interchangeable":
        old_icon_1_text = "N"

    old_icon_2_col = col(RULE_COLUMN_IDS["old_icon_2"])
    old_icon_2_label, old_icon_2_color = monday_status_style(meta_by_id.get(RULE_COLUMN_IDS["old_icon_2"], {}), old_icon_2_col)
    old_icon_2_text = "R" if old_icon_2_label in {"Partial Replace", "Total Replace"} else ""

    old_bytes, old_name = get_file_info(client, col(RULE_COLUMN_IDS["old_picture"]))
    new_bytes, new_name = get_file_info(client, col(RULE_COLUMN_IDS["new_picture"]))

    dropdown_col = col(RULE_COLUMN_IDS["small_box_4"])
    dropdown_text = normalize_text(dropdown_col.get("text"))
    if not dropdown_text:
        value_json = parse_json(dropdown_col.get("value"))
        values = value_json.get("values") or []
        dropdown_text = ", ".join(v.get("label", "") for v in values if isinstance(v, dict) and v.get("label"))

    return RenderData(
        title=title,
        small_box_1_text=simplify_4_plus(sb1_label),
        small_box_1_color=sb1_color,
        change_no=normalize_text(col(RULE_COLUMN_IDS["change_no"]).get("text")),
        today_text=format_today(),
        small_box_4_text=dropdown_text,
        change_description=normalize_text(col(RULE_COLUMN_IDS["change_description"]).get("text")),
        old_picture_bytes=old_bytes,
        old_picture_name=old_name,
        old_material_text=normalize_text(col(RULE_COLUMN_IDS["old_material_text"]).get("text")),
        old_icon_1_text=old_icon_1_text,
        old_icon_1_color=old_icon_1_color,
        old_icon_2_text=old_icon_2_text,
        old_icon_2_color=old_icon_2_color,
        new_picture_bytes=new_bytes,
        new_picture_name=new_name,
        new_material_text=normalize_text(col(RULE_COLUMN_IDS["new_material_text"]).get("text")),
        change_plan=normalize_text(col(RULE_COLUMN_IDS["change_plan"]).get("text")),
        break_point_date=format_break_date(col(RULE_COLUMN_IDS["break_point"])),
        old_picture_raw_text=normalize_text(col(RULE_COLUMN_IDS["old_picture"]).get("text")),
        old_picture_raw_value=(col(RULE_COLUMN_IDS["old_picture"]).get("value") or ""),
        new_picture_raw_text=normalize_text(col(RULE_COLUMN_IDS["new_picture"]).get("text")),
        new_picture_raw_value=(col(RULE_COLUMN_IDS["new_picture"]).get("value") or ""),
    )


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Monday -> PPT Generator")
        self.geometry("980x700")
        self.client: Optional[MondayClient] = None
        self.columns_meta: list[dict] = []
        self.items: list[dict] = []
        self.filtered_items: list[dict] = []
        self.selected_item_id: Optional[int] = None
        self.template_path = tk.StringVar(value=str(Path.cwd() / DEFAULT_TEMPLATE))
        self.output_dir = tk.StringVar(value=DEFAULT_OUTPUT_DIR)
        last_board = LAST_BOARD_FILE.read_text(encoding="utf-8").strip() if LAST_BOARD_FILE.exists() else ""
        default_board = FIXED_BOARD_ID.strip() or os.getenv("MONDAY_BOARD_ID", "").strip() or last_board
        self.board_id = tk.StringVar(value=default_board)
        self.search_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Ready")
        self._build_ui()
        if AUTO_LOAD_BOARD_ON_START and self.board_id.get().strip():
            self.after(200, self.load_items)

    def _build_ui(self):
        top = ttk.Frame(self, padding=12)
        top.pack(fill="x")

        ttk.Label(top, text="Board ID:").grid(row=0, column=0, sticky="w")
        board_state = "readonly" if FIXED_BOARD_ID.strip() else "normal"
        ttk.Entry(top, textvariable=self.board_id, width=18, state=board_state).grid(row=0, column=1, sticky="w", padx=(6, 10))
        ttk.Button(top, text="Load Items", command=self.load_items).grid(row=0, column=2, padx=(0, 12))

        ttk.Label(top, text="Template:").grid(row=1, column=0, sticky="w", pady=(10, 0))
        ttk.Entry(top, textvariable=self.template_path, width=90).grid(row=1, column=1, columnspan=2, sticky="we", padx=(6, 10), pady=(10, 0))
        ttk.Button(top, text="Browse", command=self.choose_template).grid(row=1, column=3, pady=(10, 0))

        ttk.Label(top, text="Output folder:").grid(row=2, column=0, sticky="w", pady=(10, 0))
        ttk.Entry(top, textvariable=self.output_dir, width=90).grid(row=2, column=1, columnspan=2, sticky="we", padx=(6, 10), pady=(10, 0))
        ttk.Button(top, text="Browse", command=self.choose_output_dir).grid(row=2, column=3, pady=(10, 0))

        ttk.Label(top, text="Search item:").grid(row=3, column=0, sticky="w", pady=(14, 0))
        search_entry = ttk.Entry(top, textvariable=self.search_var, width=40)
        search_entry.grid(row=3, column=1, sticky="w", padx=(6, 10), pady=(14, 0))
        search_entry.bind("<KeyRelease>", lambda e: self.filter_items())
        ttk.Button(top, text="Generate PPT", command=self.generate).grid(row=3, column=3, pady=(14, 0))

        main = ttk.PanedWindow(self, orient="horizontal")
        main.pack(fill="both", expand=True, padx=12, pady=12)

        left = ttk.Frame(main)
        right = ttk.Frame(main)
        main.add(left, weight=1)
        main.add(right, weight=1)

        self.item_list = tk.Listbox(left, activestyle="dotbox")
        self.item_list.pack(fill="both", expand=True)
        self.item_list.bind("<<ListboxSelect>>", self.on_select_item)

        self.preview = tk.Text(right, wrap="word")
        self.preview.pack(fill="both", expand=True)

        bottom = ttk.Frame(self, padding=(12, 0, 12, 12))
        bottom.pack(fill="x")
        ttk.Label(bottom, textvariable=self.status_var).pack(anchor="w")

    def choose_template(self):
        path = filedialog.askopenfilename(filetypes=[("PowerPoint", "*.pptx")])
        if path:
            self.template_path.set(path)

    def choose_output_dir(self):
        path = filedialog.askdirectory()
        if path:
            self.output_dir.set(path)

    def set_status(self, text: str):
        self.status_var.set(text)
        self.update_idletasks()

    def load_items(self):
        try:
            ensure_token()
            board_id = int(self.board_id.get().strip())
            self.client = MondayClient(TOKEN)
            self.set_status("Loading board columns and items...")
            self.columns_meta, self.items = self.client.get_board_summary(board_id)
            LAST_BOARD_FILE.write_text(str(board_id), encoding="utf-8")
            self.filter_items()
            self.set_status(f"Loaded {len(self.items)} items from board {board_id}.")
        except Exception as e:
            messagebox.showerror("Load failed", str(e))
            self.set_status("Load failed")

    def filter_items(self):
        keyword = self.search_var.get().strip().lower()
        self.filtered_items = [it for it in self.items if keyword in (f'{it.get("id","")} {it.get("name","")}'.lower())]
        self.item_list.delete(0, tk.END)
        for it in self.filtered_items:
            self.item_list.insert(tk.END, f'{it["id"]} | {it["name"]}')

    def on_select_item(self, event=None):
        sel = self.item_list.curselection()
        if not sel:
            return
        item = self.filtered_items[sel[0]]
        self.selected_item_id = int(item["id"])
        if not self.client:
            return
        try:
            self.set_status(f"Loading item {self.selected_item_id} preview...")
            details = self.client.get_item_details(self.selected_item_id)
            data = build_render_data(self.client, self.columns_meta, details)
            preview = {
                "title": data.title,
                "small_box_1": [data.small_box_1_text, data.small_box_1_color],
                "change_no": data.change_no,
                "today": data.today_text,
                "small_box_4": data.small_box_4_text,
                "change_description": data.change_description,
                "old_material": data.old_material_text,
                "old_icon_1": [data.old_icon_1_text, data.old_icon_1_color],
                "old_icon_2": [data.old_icon_2_text, data.old_icon_2_color],
                "new_material": data.new_material_text,
                "change_plan": data.change_plan,
                "break_point": data.break_point_date,
                "old_picture_loaded": bool(data.old_picture_bytes),
                "new_picture_loaded": bool(data.new_picture_bytes),
                "old_picture_name": data.old_picture_name,
                "new_picture_name": data.new_picture_name,
                "old_picture_raw_text": data.old_picture_raw_text,
                "old_picture_raw_value": data.old_picture_raw_value,
                "new_picture_raw_text": data.new_picture_raw_text,
                "new_picture_raw_value": data.new_picture_raw_value,
            }
            self.preview.delete("1.0", tk.END)
            self.preview.insert("1.0", json.dumps(preview, ensure_ascii=False, indent=2))
            self.set_status(f"Preview ready for item {self.selected_item_id}.")
        except Exception as e:
            messagebox.showerror("Preview failed", str(e))
            self.set_status("Preview failed")

    def generate(self):
        if not self.client:
            messagebox.showwarning("Missing board", "Please load a board first.")
            return
        if not self.selected_item_id:
            raw = simpledialog.askstring("Item ID", "Enter the Monday item ID to generate:")
            if not raw:
                return
            try:
                self.selected_item_id = int(raw)
            except Exception:
                messagebox.showerror("Invalid item ID", "Item ID must be a number.")
                return
        template = self.template_path.get().strip()
        if not template or not Path(template).exists():
            messagebox.showerror("Template missing", "Please choose a valid PPT template.")
            return
        out_dir = Path(self.output_dir.get().strip() or DEFAULT_OUTPUT_DIR)
        out_dir.mkdir(parents=True, exist_ok=True)

        try:
            self.set_status(f"Generating PPT for item {self.selected_item_id}...")
            details = self.client.get_item_details(self.selected_item_id)
            data = build_render_data(self.client, self.columns_meta, details)
            safe_name = "".join(c for c in (data.change_no or data.title or str(self.selected_item_id)) if c not in '\\/:*?\"<>|').strip() or str(self.selected_item_id)
            output_path = out_dir / f"ECO_{safe_name}.pptx"
            builder = PPTBuilder(template)
            builder.build(data, str(output_path))
            self.set_status(f"Done: {output_path}")
            pic_note = ""
            if not data.old_picture_bytes or not data.new_picture_bytes:
                missing = []
                if not data.old_picture_bytes:
                    missing.append("Old Picture")
                if not data.new_picture_bytes:
                    missing.append("New Picture")
                pic_note = "\n\nWarning: image not loaded from Monday for: " + ", ".join(missing)
            messagebox.showinfo("Done", f"New PPT created:\n{output_path}{pic_note}")
        except Exception as e:
            messagebox.showerror("Generate failed", str(e))
            self.set_status("Generate failed")


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
