"""從 docx 書狀中抓出所有判決字號。

回傳結構化清單，每筆含：
  - raw: 原始字串（例：「最高行政法院109年度上字第993號判決」）
  - court: 推斷的法院名稱
  - jyear: 年度（如「109」）
  - jcase: 字別（如「上」「判」「台上」）
  - jno: 號數
  - para_idx: 出現在 docx 第幾個段落
  - context: 前後各 150 字上下文
"""

from __future__ import annotations

import re
import sys
from dataclasses import dataclass, asdict, field
from pathlib import Path
from typing import Optional


@dataclass
class Citation:
    raw: str
    court: Optional[str]
    jyear: str
    jcase: str
    jno: str
    para_idx: int
    start: int        # 在整份 docx 純文字中的 char offset
    end: int
    context: str      # 前後 150 字

    def to_dict(self):
        return asdict(self)

    @property
    def short(self) -> str:
        return f"{self.jyear} {self.jcase} {self.jno}"


# ─── 法院名稱對照 ───────────────────────────────────────

COURT_PATTERNS = [
    ("最高法院", "最高法院"),
    ("最高行政法院", "最高行政法院"),
    ("憲法法庭", "憲法法庭"),
    ("司法院大法官", "司法院大法官"),
    ("臺灣高等法院", "台灣高等法院"),
    ("台灣高等法院", "台灣高等法院"),
    ("臺北高等行政法院", "台北高等行政法院"),
    ("台北高等行政法院", "台北高等行政法院"),
    ("臺中高等行政法院", "台中高等行政法院"),
    ("台中高等行政法院", "台中高等行政法院"),
    ("高雄高等行政法院", "高雄高等行政法院"),
    ("臺中高分院", "台中高分院"),
    ("台中高分院", "台中高分院"),
    ("臺南高分院", "台南高分院"),
    ("台南高分院", "台南高分院"),
    ("高雄高分院", "高雄高分院"),
    ("花蓮高分院", "花蓮高分院"),
    # 地方法院需整段匹配
    (r"臺灣[\u4e00-\u9fff]{1,3}地方法院", "地方法院"),
    (r"台灣[\u4e00-\u9fff]{1,3}地方法院", "地方法院"),
]


# ─── 判決字號 regex ─────────────────────────────────────
# 例：「109年度上字第993號」「108年度台上字第2027號」
# 「79年判字第471號」「104年判字第412號」

CITATION_RE = re.compile(
    r"(?P<jyear>\d{2,3})\s*年度?\s*"
    r"(?P<jcase>[\u4e00-\u9fff]{1,5}?)\s*字?\s*"
    r"第\s*(?P<jno>\d{1,6})\s*號",
)


def _find_court_before(text: str, pos: int, window: int = 15) -> Optional[str]:
    """在 pos 之前 window 個字內找最近的法院名。"""
    start = max(0, pos - window)
    snippet = text[start:pos]
    for pattern, name in COURT_PATTERNS:
        if pattern.startswith(r"臺") or pattern.startswith(r"台"):
            m = re.search(pattern, snippet)
            if m:
                return name
        else:
            if pattern in snippet:
                return name
    return None


def extract_from_text(full_text: str, para_map: list[tuple[int, int]]) -> list[Citation]:
    """從整份純文字 + 段落起始位置表中抓引用。

    para_map: [(para_start_offset, para_idx), ...]，用來反查字號在第幾段
    """
    citations = []
    for m in CITATION_RE.finditer(full_text):
        start, end = m.span()
        jyear = m.group("jyear")
        jcase = m.group("jcase").strip()
        jno = m.group("jno")

        # 濾掉明顯不像判決字號的（法條、條號）
        if jcase in {"條", "項", "款", "目", "點", "頁", "行", "卷", "冊"}:
            continue
        # 年度太小可能是日期（如 113.12.16 被誤抓）→ 實際 CITATION_RE 有 "年度?" 但可能誤中
        # 民國年一般 100~130，超過此範圍可能是誤抓
        try:
            yr = int(jyear)
            if yr < 1 or yr > 140:
                continue
        except ValueError:
            continue

        court = _find_court_before(full_text, start, window=20)

        # 抓 raw：嘗試往前涵蓋法院名稱，往後到「判決」或「號」
        raw_start = start
        if court:
            court_pattern = court if len(court) <= 6 else court[:6]
            idx = full_text.rfind(court_pattern, max(0, start - 25), start)
            if idx >= 0:
                raw_start = idx
        # 往後 3 字看看有沒有「判決」「裁定」「判例」
        look_ahead = full_text[end:end + 3]
        raw_end = end
        for word in ("判決", "裁定", "判例"):
            if look_ahead.startswith(word):
                raw_end = end + 2
                break

        raw = full_text[raw_start:raw_end]

        # para_idx: 反查
        para_idx = 0
        for offset, pidx in para_map:
            if offset <= start:
                para_idx = pidx
            else:
                break

        # context：前後 150 字
        ctx_start = max(0, start - 150)
        ctx_end = min(len(full_text), end + 150)
        context = full_text[ctx_start:ctx_end]

        citations.append(Citation(
            raw=raw,
            court=court,
            jyear=jyear,
            jcase=jcase,
            jno=jno,
            para_idx=para_idx,
            start=start,
            end=end,
            context=context,
        ))

    # 去重（同一處被多重匹配）
    seen = set()
    unique = []
    for c in citations:
        key = (c.start, c.end)
        if key not in seen:
            seen.add(key)
            unique.append(c)

    return unique


def extract_from_docx(docx_path: str | Path) -> tuple[list[Citation], str]:
    """從 docx 檔案抓引用。回傳 (引用列表, 整份純文字)。"""
    from docx import Document

    docx_path = Path(docx_path).expanduser()
    if not docx_path.exists():
        raise FileNotFoundError(docx_path)

    doc = Document(docx_path)

    # 聚合所有段落 + 表格文字
    paragraphs = []
    for p in doc.paragraphs:
        paragraphs.append(p.text)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    paragraphs.append(p.text)

    # 組整份純文字 + 段落起始 offset 表
    full_text = ""
    para_map = []
    for idx, ptext in enumerate(paragraphs):
        para_map.append((len(full_text), idx))
        full_text += ptext + "\n"

    citations = extract_from_text(full_text, para_map)
    return citations, full_text


if __name__ == "__main__":
    import json
    if len(sys.argv) < 2:
        print("用法：python extract_citations.py <docx_path>")
        sys.exit(1)
    cites, _text = extract_from_docx(sys.argv[1])
    print(f"共抓到 {len(cites)} 筆判決引用：\n")
    for c in cites:
        print(f"  [{c.para_idx:3d}] {c.short:20s} 法院：{c.court or '（未標明）'}  raw：{c.raw}")
    print(f"\n--- JSON 格式 ---")
    print(json.dumps([c.to_dict() for c in cites][:3], ensure_ascii=False, indent=2))
