"""產出標註版 docx：把有問題的判決字號在原書狀上精細標色 + 行內註解。

核心邏輯：
  1. 遍歷每個 paragraph
  2. 串接所有 runs 成整段純文字，定位每個 target 字號的 char offset
  3. 把命中字號所在 run 切割成 [前] [字號] [後] 三段
  4. 只在中間那段加 highlight
  5. 字號之後插入小紅字註記 run

用法：
    from annotate_docx import annotate
    annotate(input_docx, output_docx, audit_findings)
"""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn
from lxml import etree


HIGHLIGHT_BY_RISK = {
    "high": "red",
    "medium": "yellow",
    "low": "green",
    "unknown": "lightGray",
}

NOTE_BY_RISK = {
    "high": "【audit: 查無此判決】",
    "medium": "【audit: 舊判例】",
    "low": None,
    "unknown": "【audit: 驗證失敗】",
}


def annotate(
    docx_path: str | Path,
    output_path: str | Path,
    findings: list[dict],
    show_low: bool = False,
) -> Path:
    """遍歷段落 → 標註每個命中字號。"""
    docx_path = Path(docx_path).expanduser()
    output_path = Path(output_path).expanduser()
    doc = Document(docx_path)

    # 建 target → risk 對應
    target_map: dict[str, str] = {}
    for f in findings:
        if f["risk"] == "low" and not show_low:
            continue
        for raw in f.get("raw_examples", []):
            target_map[raw] = f["risk"]

    # 長字串優先比對（避免「79 判字 471」被「79 判」誤命中）
    targets_sorted = sorted(target_map.keys(), key=len, reverse=True)

    for para in _all_paragraphs(doc):
        _annotate_all_hits_in_paragraph(para, targets_sorted, target_map)

    doc.save(output_path)
    return output_path


def _all_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p


def _annotate_all_hits_in_paragraph(paragraph, targets_sorted, target_map):
    """在同一段中持續找並標記所有命中字號，直到無新命中。

    每標完一個字號，段落的 runs 結構就變了，必須重抓。
    我們用「已處理的 (target, 文字出現次序)」避免重複標同一處。
    """
    processed = set()  # (target, nth_occurrence)

    while True:
        text = _paragraph_text(paragraph)
        found_hit = False

        for target in targets_sorted:
            # 找這個 target 所有出現位置
            positions = _find_all(text, target)
            if not positions:
                continue

            # 挑第一個還沒處理的出現位置
            for nth, pos in enumerate(positions):
                if (target, nth) in processed:
                    continue
                risk = target_map[target]
                ok = _split_and_annotate(paragraph, pos, pos + len(target), risk)
                if ok:
                    processed.add((target, nth))
                    found_hit = True
                    break
                else:
                    # 失敗（跨 run 過於複雜）→ 跳過這個 occurrence
                    processed.add((target, nth))
            if found_hit:
                break   # 重新掃 text 因為結構變了

        if not found_hit:
            break


def _paragraph_text(paragraph) -> str:
    return "".join(r.text or "" for r in paragraph.runs)


def _find_all(text: str, target: str) -> list[int]:
    positions = []
    start = 0
    while True:
        p = text.find(target, start)
        if p < 0:
            break
        positions.append(p)
        start = p + 1
    return positions


def _split_and_annotate(paragraph, start: int, end: int, risk: str) -> bool:
    """精細切割：把 [start, end) 範圍獨立成一個 run，加 highlight 與註記。

    成功回傳 True。
    """
    runs = paragraph.runs
    # 計算每個 run 的 char range
    cum = 0
    run_ranges = []
    for r in runs:
        length = len(r.text or "")
        run_ranges.append((cum, cum + length, r))
        cum += length

    # 找出涵蓋 [start, end) 的 run 範圍
    start_idx = None
    end_idx = None
    for i, (r_start, r_end, _) in enumerate(run_ranges):
        if r_start <= start < r_end:
            start_idx = i
        if r_start < end <= r_end:
            end_idx = i
    if start_idx is None or end_idx is None:
        return False

    # Case A：target 全落在同一個 run
    if start_idx == end_idx:
        return _annotate_single_run(
            runs[start_idx],
            start - run_ranges[start_idx][0],
            end - run_ranges[start_idx][0],
            risk,
        )

    # Case B：跨多個 run（較少見，但處理）
    # 策略：把第一個 run 切成 [前] [後半段]，最後一個 run 切成 [前半段] [後]
    # 中間的 runs 整個加 highlight，加一個註記 run 在最後
    # 簡化處理：把全部命中段 runs 加 highlight，不精細 split
    highlight = HIGHLIGHT_BY_RISK[risk]
    for i in range(start_idx, end_idx + 1):
        _apply_highlight(runs[i]._r, highlight)
    _insert_note_after(runs[end_idx]._r, NOTE_BY_RISK.get(risk))
    return True


def _annotate_single_run(run, local_start: int, local_end: int, risk: str) -> bool:
    """把 run 切成 [前] [中(target)] [後]，中間加 highlight，後面接註記。"""
    r = run._r
    text = run.text or ""
    prefix = text[:local_start]
    middle = text[local_start:local_end]
    suffix = text[local_end:]

    if not middle:
        return False

    # 先清掉原本的 <w:t>（保留 rPr）
    for t in list(r.findall(qn("w:t"))):
        r.remove(t)

    # 複製原 rPr 備用
    rPr_orig = r.find(qn("w:rPr"))

    # 1) 原 run 變「前」
    if prefix:
        t_prefix = etree.SubElement(r, qn("w:t"))
        t_prefix.text = prefix
        t_prefix.set(qn("xml:space"), "preserve")
    # 若 prefix 空，原 run 留著會是空 run，可以不管（docx 容許）

    # 2) 建「中」run（highlight）
    r_mid = _clone_run_structure(r, text=middle, highlight=HIGHLIGHT_BY_RISK[risk])
    r.addnext(r_mid)

    # 3) 建「後」run（無 highlight）
    if suffix:
        r_suf = _clone_run_structure(r, text=suffix, highlight=None)
        r_mid.addnext(r_suf)
        anchor = r_suf
    else:
        anchor = r_mid

    # 4) 建註記 run（紅色小字）
    note = NOTE_BY_RISK.get(risk)
    if note:
        r_note = _make_note_run(note)
        anchor.addnext(r_note)

    return True


def _clone_run_structure(ref_r, *, text: str, highlight: str | None):
    """複製 ref_r 的結構（含 rPr）+ 替換文字 + 可選加 highlight。"""
    new_r = deepcopy(ref_r)
    # 移除所有 <w:t>
    for t in list(new_r.findall(qn("w:t"))):
        new_r.remove(t)
    # 設定 highlight
    rPr = new_r.find(qn("w:rPr"))
    if rPr is None:
        rPr = etree.SubElement(new_r, qn("w:rPr"))
        new_r.insert(0, rPr)
    # 清舊 highlight
    for h in rPr.findall(qn("w:highlight")):
        rPr.remove(h)
    if highlight:
        h = etree.SubElement(rPr, qn("w:highlight"))
        h.set(qn("w:val"), highlight)
    # 插入文字
    t = etree.SubElement(new_r, qn("w:t"))
    t.text = text
    t.set(qn("xml:space"), "preserve")
    return new_r


def _apply_highlight(r_elem, highlight: str):
    rPr = r_elem.find(qn("w:rPr"))
    if rPr is None:
        rPr = etree.SubElement(r_elem, qn("w:rPr"))
        r_elem.insert(0, rPr)
    for h in rPr.findall(qn("w:highlight")):
        rPr.remove(h)
    h = etree.SubElement(rPr, qn("w:highlight"))
    h.set(qn("w:val"), highlight)


def _insert_note_after(r_elem, note: str | None):
    if not note:
        return
    note_r = _make_note_run(note)
    r_elem.addnext(note_r)


def _make_note_run(note: str):
    """建一個紅色小字、無 highlight 的 run 作為註記。"""
    r = etree.Element(qn("w:r"))
    rPr = etree.SubElement(r, qn("w:rPr"))
    # 紅字
    color = etree.SubElement(rPr, qn("w:color"))
    color.set(qn("w:val"), "C00000")
    # 9pt（half-points = 18）
    sz = etree.SubElement(rPr, qn("w:sz"))
    sz.set(qn("w:val"), "18")
    szCs = etree.SubElement(rPr, qn("w:szCs"))
    szCs.set(qn("w:val"), "18")
    # 文字
    t = etree.SubElement(r, qn("w:t"))
    t.text = f" {note} "
    t.set(qn("xml:space"), "preserve")
    return r


if __name__ == "__main__":
    import argparse
    import json

    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--findings-json", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--show-low", action="store_true")
    args = ap.parse_args()

    data = json.loads(Path(args.findings_json).read_text(encoding="utf-8"))
    findings = data.get("findings", data)
    out = annotate(args.docx, args.output, findings, show_low=args.show_low)
    print(f"✓ 已產出標註版：{out}")
