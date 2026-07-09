"""
tag_extractor.py - PPT 標籤提取與搜尋引擎
=========================================
與 GUI 完全解耦的數據處理層，負責：
  1. 從投影片左上角/標題區提取分類標籤
  2. 將標籤寫入備註欄（不影響視覺排版）
  3. 關鍵字搜尋
  4. 選定頁面拼裝導出
"""

import os
import re
import copy
import logging
from dataclasses import dataclass, field
from typing import List, Tuple, Optional

from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from lxml import etree

logger = logging.getLogger(__name__)

# ──────────────────────────────────────────────
#  資料結構
# ──────────────────────────────────────────────

@dataclass
class SlideInfo:
    """單張投影片的索引資訊"""
    file_path: str
    file_name: str
    slide_index: int          # 0-based
    slide_number: int         # 1-based (顯示用)
    tags: List[str] = field(default_factory=list)
    preview_text: str = ""    # 底部資訊列 + 其他文字摘要


# ──────────────────────────────────────────────
#  1. 標籤提取算法 (auto_tag_slide)
# ──────────────────────────────────────────────

def _get_shape_text(shape) -> str:
    """安全取得 shape 的所有文字（合併段落）"""
    if not shape.has_text_frame:
        return ""
    paragraphs = shape.text_frame.paragraphs
    parts = [p.text.strip() for p in paragraphs if p.text.strip()]
    return " ".join(parts)


def _split_tags(raw_text: str) -> List[str]:
    """
    將原始標籤文字按分隔符拆分為獨立標籤。
    支援的分隔符: / | , ; 、
    """
    parts = re.split(r"[/|,;、]", raw_text)
    tags = []
    for p in parts:
        cleaned = p.strip()
        if cleaned and len(cleaned) >= 2:
            tags.append(cleaned)
    return tags


def _score_tag_candidate(shape, slide_width: int, slide_height: int) -> float:
    """
    對一個 AUTO_SHAPE 進行評分，判斷其是否為「分類標籤」。

    評分維度：
    ┌──────────┬──────────────────────────────────────────┐
    │ 位置     │ 越靠近左上角分數越高                     │
    │ 尺寸     │ 寬 1~4 英寸、高 0.2~1.5 英寸為最佳區間  │
    │ 文字內容 │ 有文字 +30；過長或純數字扣分             │
    │ 字型     │ 字號 ≤ 18pt 加分（標籤通常用小字）       │
    └──────────┴──────────────────────────────────────────┘
    """
    left = shape.left or 0
    top = shape.top or 0
    width = shape.width or 0
    height = shape.height or 0

    left_pct = (left / slide_width) * 100 if slide_width else 50
    top_pct = (top / slide_height) * 100 if slide_height else 50
    width_in = width / 914400
    height_in = height / 914400

    score = 0.0

    # ── 位置評分 (最高 60 分) ──
    # 水平: 0% = 60 分, 每增加 1% 扣 3 分
    if left_pct <= 20:
        score += max(0, 60 - left_pct * 3)
    else:
        score -= (left_pct - 20) * 2  # 超過 20% 扣分

    # 垂直: 0~8% = 40 分, 每增加 1% 扣 4 分
    if top_pct <= 8:
        score += max(0, 40 - top_pct * 2)
    elif top_pct > 80:
        score -= 200  # 排除底部資訊列

    # ── 尺寸評分 (最高 30 分) ──
    if 0.8 <= width_in <= 4.0:
        score += 15
    elif 0.4 <= width_in < 0.8:
        score += 5
    else:
        score -= 10

    if 0.15 <= height_in <= 1.5:
        score += 15
    else:
        score -= 10

    # ── 文字內容評分 (最高 40 分) ──
    text = _get_shape_text(shape)
    if text:
        score += 30
        # 過長的文字（如底部說明列）扣分
        if len(text) > 80:
            score -= 20
        # 純數字或過短扣分
        if re.match(r"^\d+$", text):
            score -= 25
        # 包含分隔符 (/) 表示是複合標籤 → 加分
        if "/" in text or "|" in text:
            score += 10

    # ── 字型評分 (最高 10 分) ──
    if shape.has_text_frame:
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                if run.font.size:
                    pt_size = run.font.size / 12700
                    if pt_size <= 18:
                        score += 10
                    elif pt_size <= 24:
                        score += 5
                    break
            break  # 只看第一個 run

    return score


def extract_tag_from_slide(slide, slide_width: int, slide_height: int) -> Tuple[List[str], str]:
    """
    從單張投影片提取分類標籤。

    掃描策略：
    1. 優先搜尋 AUTO_SHAPE（標籤通常以文字方塊承載）
    2. 對所有候選 shape 評分，取最高分者
    3. 若 AUTO_SHAPE 無結果，回退至表格/群組內的文字

    Returns:
        (tags, raw_tag_text): 拆分後的標籤列表 和 原始文字
    """
    candidates = []

    for shape in slide.shapes:
        # 只考慮有文字框的形狀（排除圖片）
        if not shape.has_text_frame:
            continue

        text = _get_shape_text(shape).strip()
        if not text or len(text) < 2:
            continue

        # 排除明顯不是標籤的形狀（如全頁文字框）
        width_in = (shape.width or 0) / 914400
        if width_in > 6:
            continue

        score = _score_tag_candidate(shape, slide_width, slide_height)
        candidates.append((score, text, shape))

    if not candidates:
        return [], ""

    # 按分數降序排列，取最高分
    candidates.sort(key=lambda x: x[0], reverse=True)
    best_score, best_text, best_shape = candidates[0]

    # 設定門檻值，避免誤識別
    if best_score < 20:
        return [], ""

    tags = _split_tags(best_text)
    return tags, best_text


def _extract_preview_text(slide, slide_width: int, slide_height: int) -> str:
    """
    提取投影片的預覽文字摘要。
    優先取底部資訊列（top > 90%），其次取最長文字。
    """
    bottom_texts = []
    other_texts = []

    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        text = _get_shape_text(shape).strip()
        if not text or len(text) < 3:
            continue

        top_pct = ((shape.top or 0) / slide_height) * 100 if slide_height else 0
        width_in = (shape.width or 0) / 914400

        # 排除小圖示文字和標籤
        if width_in < 0.5:
            continue

        if top_pct > 85:
            bottom_texts.append(text)
        elif top_pct < 15 and width_in < 3:
            # 可能是標籤，跳過
            continue
        else:
            other_texts.append(text)

    # 優先顯示底部資訊列
    if bottom_texts:
        return bottom_texts[0][:120]
    elif other_texts:
        return other_texts[0][:120]
    return "(無文字內容)"


# ──────────────────────────────────────────────
#  2. 批次處理 & 備註欄寫入
# ──────────────────────────────────────────────

# 備註欄中的標籤標記前綴（用於識別工具寫入的內容）
TAG_MARKER = "[PPTTagBot]"


def _build_notes_with_tags(original_notes: str, tags: List[str]) -> str:
    """
    將提取的標籤合併到備註欄。
    若已有 TAG_MARKER 標記，則更新；否則追加。
    """
    tag_line = f"{TAG_MARKER} {'; '.join(tags)}"

    # 先清理原始備註（移除空行和舊標記）
    lines = [
        line.strip()
        for line in original_notes.split("\n")
        if line.strip() and TAG_MARKER not in line
    ]

    if lines:
        return "\n".join(lines) + "\n" + tag_line
    return tag_line


def auto_tag_pptx(pptx_path: str, write_notes: bool = True,
                  save: bool = True) -> List[SlideInfo]:
    """
    處理單個 PPTX 檔：提取所有頁面的標籤。

    Args:
        pptx_path:   PPTX 檔案路徑
        write_notes: 是否將標籤寫入備註欄
        save:        是否儲存檔案（write_notes=True 時生效）

    Returns:
        SlideInfo 列表
    """
    # ── 檔案驗證 ──
    if not os.path.isfile(pptx_path):
        raise FileNotFoundError(f"檔案不存在: {pptx_path}")

    file_size = os.path.getsize(pptx_path)
    if file_size < 100:
        raise ValueError(f"檔案过小或為空（{file_size} bytes），可能不是有效的 PPTX: {os.path.basename(pptx_path)}")

    try:
        prs = Presentation(pptx_path)
    except Exception as e:
        raise ValueError(
            f"無法開啟檔案: {os.path.basename(pptx_path)}\n"
            f"原因: {e}\n"
            f"此檔案可能已損壞或不是有效的 .pptx 格式"
        ) from e
    slide_w = prs.slide_width
    slide_h = prs.slide_height
    file_name = os.path.basename(pptx_path)
    results = []

    for idx, slide in enumerate(prs.slides):
        tags, raw_tag = extract_tag_from_slide(slide, slide_w, slide_h)
        preview = _extract_preview_text(slide, slide_w, slide_h)

        info = SlideInfo(
            file_path=pptx_path,
            file_name=file_name,
            slide_index=idx,
            slide_number=idx + 1,
            tags=tags,
            preview_text=preview,
        )
        results.append(info)

        # 寫入備註欄
        if write_notes and tags:
            if slide.has_notes_slide:
                notes_frame = slide.notes_slide.notes_text_frame
                original = notes_frame.text
            else:
                notes_slide = slide.notes_slide  # auto-creates
                notes_frame = notes_slide.notes_text_frame
                original = ""

            new_notes = _build_notes_with_tags(original, tags)

            # 徹底清除備註欄（移除所有段落 XML 元素後重寫）
            txBody = notes_frame._txBody
            # 移除所有現有 <a:p> 元素
            nsmap = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
            for old_p in txBody.findall("a:p", nsmap):
                txBody.remove(old_p)

            # 重新寫入
            from pptx.oxml.ns import qn as _qn
            for line_text in new_notes.split("\n"):
                new_p = notes_frame.add_paragraph()
                new_p.text = line_text

    if save and write_notes:
        import tempfile
        import shutil
        try:
            prs.save(pptx_path)
            logger.info(f"已儲存標籤至: {pptx_path}")
        except PermissionError:
            # 檔案可能被鎖定，改用暫存檔替換策略
            tmp_dir = os.path.dirname(os.path.abspath(pptx_path))
            tmp_fd, tmp_path = tempfile.mkstemp(suffix=".pptx", dir=tmp_dir)
            os.close(tmp_fd)
            try:
                prs.save(tmp_path)
                shutil.move(tmp_path, pptx_path)
                logger.info(f"已儲存標籤至: {pptx_path} (via temp)")
            except Exception as e2:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
                logger.warning(f"儲存失敗: {e2} — 標籤僅在記憶體中")

    return results


def scan_folder(folder_path: str, write_notes: bool = True) -> List[SlideInfo]:
    """
    掃描資料夾中所有 .pptx 檔案並提取標籤。
    """
    all_slides = []
    if not os.path.isdir(folder_path):
        logger.warning(f"資料夾不存在: {folder_path}")
        return all_slides

    pptx_files = sorted([
        f for f in os.listdir(folder_path)
        if f.lower().endswith(".pptx") and not f.startswith("~$")
    ])

    for fname in pptx_files:
        fpath = os.path.join(folder_path, fname)
        if not os.path.isfile(fpath):
            logger.warning(f"  ⊘ {fname}: 檔案不存在，已跳過")
            continue
        try:
            slides = auto_tag_pptx(fpath, write_notes=write_notes)
            all_slides.extend(slides)
            logger.info(f"  ✓ {fname}: {len(slides)} 頁")
        except Exception as e:
            logger.error(f"  ✗ {fname}: {e}")

    return all_slides


# ──────────────────────────────────────────────
#  3. 搜尋引擎
# ──────────────────────────────────────────────

def search_slides(all_slides: List[SlideInfo], keyword: str) -> List[SlideInfo]:
    """
    在已索引的投影片中搜尋關鍵字。

    搜尋範圍：
    - 標籤 (tags)
    - 預覽文字 (preview_text)
    - 原始標籤文字

    比對方式：不區分大小寫，部分匹配。
    """
    if not keyword.strip():
        return all_slides

    kw = keyword.strip().lower()
    results = []

    for slide in all_slides:
        # 搜尋標籤
        tag_match = any(kw in t.lower() for t in slide.tags)
        # 搜尋預覽文字
        preview_match = kw in slide.preview_text.lower()
        # 搜尋檔名
        name_match = kw in slide.file_name.lower()

        if tag_match or preview_match or name_match:
            results.append(slide)

    return results


# ──────────────────────────────────────────────
#  4. 投影片導出（拼裝生成新 PPTX）
# ──────────────────────────────────────────────

def _copy_slide_parts(src_slide, dst_slide, dst_prs):
    """
    將來源投影片的所有關聯部件（圖片、圖表等）複製到目標投影片，
    並回傳 rId 映射表 {old_rId: new_rId}。
    """
    rId_map = {}
    src_part = src_slide.part

    for rel_key, rel in src_part.rels.items():
        if "image" in rel.reltype:
            # 複製圖片
            try:
                img_blob = rel.target_part.blob
                ct = rel.target_part.content_type
                from pptx.opc.constants import RELATIONSHIP_TYPE as RT
                # 使用底層 API 加入圖片部件
                img_part = rel.target_part
                new_rId = dst_slide.part.relate_to(img_part, rel.reltype)
                rId_map[rel_key] = new_rId
            except Exception as e:
                logger.warning(f"  複製圖片失敗 {rel_key}: {e}")

        elif "chart" in rel.reltype:
            try:
                chart_part = rel.target_part
                new_rId = dst_slide.part.relate_to(chart_part, rel.reltype)
                rId_map[rel_key] = new_rId
            except Exception as e:
                logger.warning(f"  複製圖表失敗 {rel_key}: {e}")

        elif "hyperlink" in rel.reltype:
            try:
                new_rId = dst_slide.part.rels.get_or_add_ext_rel(
                    rel.reltype, rel.target_ref
                )
                # 上述 API 不一定可用，改用底層方式
                from pptx.opc.part import Part
                new_rId = dst_slide.part.relate_to(rel.target_part, rel.reltype)
                rId_map[rel_key] = new_rId
            except Exception:
                try:
                    # 直接加入超連結
                    from pptx.opc.package import OpcPackage
                    new_rId = dst_slide.part.rels._next_rId
                    dst_slide.part.rels.add_relationship(
                        rel.reltype, rel.target_part, new_rId, is_external=True
                    )
                    rId_map[rel_key] = new_rId
                except Exception as e:
                    logger.warning(f"  複製超連結失敗 {rel_key}: {e}")

    return rId_map


def _remap_rids_in_xml(xml_element, rId_map: dict):
    """
    遞迴替換 XML 樹中所有 r:embed / r:link / r:id 屬性值。
    """
    if not rId_map:
        return

    r_embed = qn("r:embed")
    r_link = qn("r:link")
    r_id = qn("r:id")

    for elem in xml_element.iter():
        for attr_name in (r_embed, r_link, r_id):
            old_val = elem.get(attr_name)
            if old_val and old_val in rId_map:
                elem.set(attr_name, rId_map[old_val])


def export_selected_slides(selections: List[SlideInfo], output_path: str) -> str:
    """
    根據使用者勾選的投影片清單，拼裝生成全新的 PPTX 文件。

    Args:
        selections:  SlideInfo 列表（來自搜尋結果的勾選項）
        output_path: 輸出路徑

    Returns:
        生成的檔案路徑

    策略：
    ─────────────────────────────────────────────────
    使用 python-pptx 底層 OPC API，從來源投影片中
    複製所有關聯部件（圖片、圖表等），再複製 XML 元素
    並重新映射關係 ID (rId)。此方法可保留：
      ✓ 群組形狀  ✓ 圖片  ✓ 表格  ✓ 圖表
      ✓ 文字格式  ✓ 動畫（部分）  ✓ 投影片尺寸
    ─────────────────────────────────────────────────
    """
    if not selections:
        raise ValueError("未選擇任何投影片")

    # 按檔案分組，減少重複開啟
    by_file = {}
    for sel in selections:
        by_file.setdefault(sel.file_path, []).append(sel.slide_index)

    # 使用第一個來源檔案的尺寸建立新簡報
    first_path = selections[0].file_path
    src_prs_ref = Presentation(first_path)

    dst_prs = Presentation()
    dst_prs.slide_width = src_prs_ref.slide_width
    dst_prs.slide_height = src_prs_ref.slide_height

    # 刪除預設空白投影片
    while len(dst_prs.slides._sldIdLst) > 0:
        rId = dst_prs.slides._sldIdLst[0].get(qn("r:id"))
        dst_prs.part.drop_rel(rId)
        dst_prs.slides._sldIdLst.remove(dst_prs.slides._sldIdLst[0])

    # 快取已開啟的來源簡報
    prs_cache = {first_path: src_prs_ref}

    for fpath, slide_indices in by_file.items():
        if fpath not in prs_cache:
            prs_cache[fpath] = Presentation(fpath)
        src_prs = prs_cache[fpath]

        for si in sorted(slide_indices):
            src_slide = src_prs.slides[si]
            src_layout = src_slide.slide_layout

            # 在目標簡報中加入對應版式
            try:
                dst_layout = dst_prs.slide_layouts[0]
                for dl in dst_prs.slide_layouts:
                    if dl.name == src_layout.name:
                        dst_layout = dl
                        break
            except Exception:
                dst_layout = dst_prs.slide_layouts[0]

            dst_slide = dst_prs.slides.add_slide(dst_layout)

            # 清空目標投影片的預設佔位符
            sp_tree = dst_slide.shapes._spTree
            to_remove = []
            for child in sp_tree:
                if child.tag.endswith("}sp") or child.tag.endswith("}pic"):
                    to_remove.append(child)
            for child in to_remove:
                sp_tree.remove(child)

            # 1) 複製所有關聯部件並建立 rId 映射
            rId_map = _copy_slide_parts(src_slide, dst_slide, dst_prs)

            # 2) 深拷貝形狀樹 (spTree) 並替換 rId
            src_sp_tree = src_slide.shapes._spTree
            new_elements = []
            for child in src_sp_tree:
                tag = child.tag
                # 跳過 spTree 容器自身的屬性元素 (nvGrpSpPr, grpSpPr)
                if tag.endswith("}nvGrpSpPr") or tag.endswith("}grpSpPr"):
                    continue
                new_elem = copy.deepcopy(child)
                _remap_rids_in_xml(new_elem, rId_map)
                new_elements.append(new_elem)

            dst_sp_tree = dst_slide.shapes._spTree
            for elem in new_elements:
                dst_sp_tree.append(elem)

            # 3) 複製背景 (bg)
            src_bg = src_slide._element.find(qn("p:bg"))
            if src_bg is not None:
                dst_bg = copy.deepcopy(src_bg)
                _remap_rids_in_xml(dst_bg, rId_map)
                # 移除舊的 bg
                old_bg = dst_slide._element.find(qn("p:bg"))
                if old_bg is not None:
                    dst_slide._element.remove(old_bg)
                # 在 cSld 中插入 bg（應為第一個子元素）
                cSld = dst_slide._element.find(qn("p:cSld"))
                if cSld is not None:
                    cSld.insert(0, dst_bg)

            # 4) 複製備註
            try:
                if src_slide.has_notes_slide:
                    src_notes = src_slide.notes_slide.notes_text_frame.text
                    if src_notes.strip():
                        dst_notes_slide = dst_slide.notes_slide
                        dst_nf = dst_notes_slide.notes_text_frame
                        for i, line_text in enumerate(src_notes.split("\n")):
                            if i == 0:
                                dst_nf.paragraphs[0].text = line_text
                            else:
                                p = dst_nf.add_paragraph()
                                p.text = line_text
            except Exception as e:
                logger.warning(f"  複製備註失敗 (slide {si+1}): {e}")

    # 確保輸出目錄存在
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    dst_prs.save(output_path)
    logger.info(f"導出完成: {output_path} ({len(selections)} 頁)")
    return output_path
