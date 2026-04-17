"""產出標註版 docx：把有問題的判決字號在原書狀上標色，附註解。

策略：
  - 查無（HIGH）   → 紅色底色
  - 舊判例（MEDIUM）→ 黃色底色
  - 通過（LOW）   → 綠色底色（可選，預設關閉以免畫面太花）
  - 每處字號後插入一個 [AUDIT: 說明] 的行內註解（python-docx 不支援 Word comment API，
    改用插入 highlighted 註腳文字的方式近似）

用法：
    from annotate_docx import annotate
    annotate(input_docx, output_docx, audit_findings)

或在 audit.py 主程式裡加 --annotate <output_docx> 參數。
"""

from __future__ import annotations

from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn
from lxml import etree


# ─── 樣式對照 ─────────────────────────────────────────

HIGHLIGHT_BY_RISK = {
    "high": WD_COLOR_INDEX.RED,
    "medium": WD_COLOR_INDEX.YELLOW,
    "low": None,
    "unknown": WD_COLOR_INDEX.GRAY_25,
}

NOTE_BY_RISK = {
    "high": "【audit: 查無此判決，建議核對】",
    "medium": "【audit: 舊判例，dr-lawbot 未收錄】",
    "low": None,
    "unknown": "【audit: API 驗證失敗，請稍後重試】",
}


def annotate(
    docx_path: str | Path,
    output_path: str | Path,
    findings: list[dict],
    show_low: bool = False,
) -> Path:
    """在 docx 中對每個有問題字號加底色 + 行內註解。

    findings: audit() 回傳的 findings，每筆含 short / risk / raw_examples

    策略：遍歷 paragraphs → 搜尋 finding.raw_examples 中的字串 →
    找到時 split run，中間那段加底色、後面插註記 run。
    """
    docx_path = Path(docx_path).expanduser()
    output_path = Path(output_path).expanduser()
    doc = Document(docx_path)

    # 建一個 raw string → risk 的 map
    target_map = {}  # raw_string -> risk
    for f in findings:
        if f["risk"] == "low" and not show_low:
            continue
        for raw in f.get("raw_examples", []):
            target_map[raw] = f["risk"]
        # 也加短字號（backup，若 raw 沒命中）
        key = f"{f.get('short', '')}"
        if key and key not in target_map:
            target_map[key] = f["risk"]

    targets_sorted = sorted(target_map.keys(), key=len, reverse=True)

    hit_count = 0
    for para in _all_paragraphs(doc):
        for target in targets_sorted:
            if target in para.text:
                risk = target_map[target]
                if _annotate_paragraph(para, target, risk):
                    hit_count += 1
                    break  # 同一 para 只標第一個，避免重複處理

    doc.save(output_path)
    return output_path


def _all_paragraphs(doc):
    """yield 所有段落（含表格內）。"""
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p


def _annotate_paragraph(paragraph, target: str, risk: str) -> bool:
    """在 paragraph 中找 target，split run，加底色與註記。

    回傳 True 表示成功標註。若 target 跨多個 run 無法處理，回傳 False。
    """
    # 先把 runs 文字串接看是否命中
    joined = "".join(r.text for r in paragraph.runs)
    pos = joined.find(target)
    if pos < 0:
        return False
    end = pos + len(target)

    # 找出哪些 run 落在 [pos, end) 範圍
    runs = paragraph.runs
    run_starts = []
    cum = 0
    for r in runs:
        run_starts.append(cum)
        cum += len(r.text)
    run_starts.append(cum)

    # 找 start_run_idx, end_run_idx
    start_run_idx = None
    end_run_idx = None
    for i in range(len(runs)):
        if run_starts[i] <= pos < run_starts[i + 1]:
            start_run_idx = i
        if run_starts[i] < end <= run_starts[i + 1]:
            end_run_idx = i
    if start_run_idx is None or end_run_idx is None:
        return False

    highlight = HIGHLIGHT_BY_RISK.get(risk)

    # 簡化實作：把命中範圍的 runs 全部加底色，不做精細 split
    for i in range(start_run_idx, end_run_idx + 1):
        if highlight:
            runs[i].font.highlight_color = highlight

    # 在命中段後插入註記 run
    note = NOTE_BY_RISK.get(risk)
    if note:
        # 插在 end_run 之後
        from copy import deepcopy
        end_run = runs[end_run_idx]
        new_r = deepcopy(end_run._r)
        # 清掉原文，換成註記
        for t in new_r.findall(qn("w:t")):
            new_r.remove(t)
        t = etree.SubElement(new_r, qn("w:t"))
        t.text = f" {note}"
        t.set(qn("xml:space"), "preserve")

        # 移除原 rPr 中的 highlight 設定，改用紅字
        rPr = new_r.find(qn("w:rPr"))
        if rPr is None:
            rPr = etree.SubElement(new_r, qn("w:rPr"))
            new_r.insert(0, rPr)
        # 清掉原 highlight
        for h in rPr.findall(qn("w:highlight")):
            rPr.remove(h)
        # 加紅字
        for c in rPr.findall(qn("w:color")):
            rPr.remove(c)
        color = etree.SubElement(rPr, qn("w:color"))
        color.set(qn("w:val"), "C00000")
        # 縮小字體
        for sz in rPr.findall(qn("w:sz")):
            rPr.remove(sz)
        sz = etree.SubElement(rPr, qn("w:sz"))
        sz.set(qn("w:val"), "18")  # 9pt (half-points)

        end_run._r.addnext(new_r)

    return True


if __name__ == "__main__":
    import argparse
    import json

    ap = argparse.ArgumentParser()
    ap.add_argument("docx")
    ap.add_argument("--findings-json", required=True,
                    help="audit.py --json 產出的 findings JSON")
    ap.add_argument("--output", required=True)
    ap.add_argument("--show-low", action="store_true",
                    help="連驗證通過的也標綠色（預設不標）")
    args = ap.parse_args()

    data = json.loads(Path(args.findings_json).read_text(encoding="utf-8"))
    findings = data["findings"] if "findings" in data else data
    out = annotate(args.docx, args.output, findings, show_low=args.show_low)
    print(f"✓ 已產出標註版：{out}")
