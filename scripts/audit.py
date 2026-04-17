"""citation-audit 主程式。

用法：
    python audit.py <docx_path> [--output report.md]

流程：
  1. 從 docx 抓出所有判決字號（extract_citations）
  2. 去重後逐一呼叫 dr-lawbot API 驗證（verify_citation）
  3. 產 Markdown 報告 + JSON
"""

from __future__ import annotations

import argparse
import json
import sys
from collections import defaultdict
from dataclasses import asdict
from pathlib import Path
from typing import Iterable

import extract_citations as EC
import verify_citation as VC


# ─── 風險等級 ───────────────────────────────────────────

RISK_HIGH = "high"          # 查無此判決
RISK_MEDIUM = "medium"      # 可能舊判例 / 無法驗證
RISK_LOW = "low"            # 驗證通過
RISK_UNKNOWN = "unknown"    # API 失敗


def classify(cite: EC.Citation, verify_result: VC.VerifyResult) -> str:
    if verify_result.verified:
        return RISK_LOW
    # 驗證失敗：分辨 API 錯誤 vs 查無
    msg = verify_result.message or ""
    if "API 呼叫失敗" in msg:
        return RISK_UNKNOWN
    # 查無 — 若為 100 年以下 → 舊判例（medium，因為不是錯字）
    try:
        yr = int(cite.jyear)
        if yr < 100:
            return RISK_MEDIUM
    except ValueError:
        pass
    return RISK_HIGH


def audit(docx_path: str | Path) -> dict:
    """主流程。回傳 report dict。"""
    cites, full_text = EC.extract_from_docx(docx_path)

    # 去重：同一字號只驗一次，保留所有出現位置
    by_key: dict[tuple[str, str, str], list[EC.Citation]] = defaultdict(list)
    for c in cites:
        by_key[(c.jyear, c.jcase, c.jno)].append(c)

    findings = []
    for key, occurrences in by_key.items():
        first = occurrences[0]
        query = f"{first.jyear} {first.jcase} {first.jno}"
        result = VC.verify(query)
        risk = classify(first, result)
        findings.append({
            "key": " ".join(key),
            "short": first.short,
            "court_claimed": first.court,
            "court_verified": VC.court_from_doc_id(result.doc_id or "") if result.verified else None,
            "occurrences": len(occurrences),
            "para_idxs": [c.para_idx for c in occurrences],
            "risk": risk,
            "verify": result.to_dict(),
            "raw_examples": [c.raw for c in occurrences[:3]],
        })

    # 統計
    stats = {
        "total_citations": len(cites),
        "unique_citations": len(by_key),
        "risk_low": sum(1 for f in findings if f["risk"] == RISK_LOW),
        "risk_medium": sum(1 for f in findings if f["risk"] == RISK_MEDIUM),
        "risk_high": sum(1 for f in findings if f["risk"] == RISK_HIGH),
        "risk_unknown": sum(1 for f in findings if f["risk"] == RISK_UNKNOWN),
    }

    return {
        "docx": str(Path(docx_path).resolve()),
        "stats": stats,
        "findings": findings,
    }


# ─── 報告格式化 ──────────────────────────────────────────

RISK_EMOJI = {
    RISK_LOW: "✅",
    RISK_MEDIUM: "⚠️",
    RISK_HIGH: "❌",
    RISK_UNKNOWN: "❓",
}

RISK_LABEL = {
    RISK_LOW: "驗證通過",
    RISK_MEDIUM: "舊判例（100 年以前，無法自動驗證）",
    RISK_HIGH: "查無此判決（高風險）",
    RISK_UNKNOWN: "API 呼叫失敗（建議重試）",
}


def render_markdown(report: dict) -> str:
    stats = report["stats"]
    findings = report["findings"]

    lines = []
    lines.append(f"# 判決引用審核報告\n")
    lines.append(f"**來源檔案**：`{Path(report['docx']).name}`\n")
    lines.append(f"## 摘要\n")
    lines.append(f"- 文件內判決引用總次數：**{stats['total_citations']}** 次")
    lines.append(f"- 唯一判決字號數：**{stats['unique_citations']}** 筆\n")
    lines.append(f"| 風險等級 | 筆數 |")
    lines.append(f"|---|---|")
    lines.append(f"| ✅ 驗證通過 | {stats['risk_low']} |")
    lines.append(f"| ⚠️ 舊判例 / 無法驗證 | {stats['risk_medium']} |")
    lines.append(f"| ❌ 查無（高風險） | {stats['risk_high']} |")
    lines.append(f"| ❓ API 失敗 | {stats['risk_unknown']} |")
    lines.append("")

    if stats["risk_high"] > 0:
        lines.append(f"## ❌ 高風險：查無判決（{stats['risk_high']} 筆）")
        lines.append("**這些字號在 dr-lawbot 資料庫查無結果，可能為字號錯誤、編造、或真的不存在。必須立即核對。**\n")
        for f in findings:
            if f["risk"] == RISK_HIGH:
                _render_finding(lines, f)

    if stats["risk_medium"] > 0:
        lines.append(f"## ⚠️ 中風險：舊判例（{stats['risk_medium']} 筆）")
        lines.append("**dr-lawbot 收錄民國 100 年起判決。以下引用早於此範圍，建議提供原文出處或全國法規資料庫連結。**\n")
        for f in findings:
            if f["risk"] == RISK_MEDIUM:
                _render_finding(lines, f)

    if stats["risk_unknown"] > 0:
        lines.append(f"## ❓ API 驗證失敗（{stats['risk_unknown']} 筆）")
        lines.append("**暫時無法連線驗證，建議稍後重跑或手動至 dr-lawbot.com 搜尋。**\n")
        for f in findings:
            if f["risk"] == RISK_UNKNOWN:
                _render_finding(lines, f)

    lines.append(f"## ✅ 驗證通過（{stats['risk_low']} 筆）")
    for f in findings:
        if f["risk"] == RISK_LOW:
            _render_finding(lines, f, brief=True)

    lines.append("\n---")
    lines.append("*由 [citation-audit](https://github.com/) 產生，驗證資料來源：[dr-lawbot.com](https://dr-lawbot.com)*")

    return "\n".join(lines)


def _render_finding(lines: list[str], f: dict, brief: bool = False):
    emoji = RISK_EMOJI[f["risk"]]
    key = f["short"]
    court = f["court_claimed"] or "（未標明法院）"
    occ = f["occurrences"]
    paras = f["para_idxs"]

    lines.append(f"### {emoji} {court} {key}")
    lines.append(f"- 出現 {occ} 次（段落 {paras}）")
    lines.append(f"- 書狀中範例：`{f['raw_examples'][0]}`")

    verify = f["verify"]
    if f["risk"] == RISK_LOW:
        lines.append(f"- 資料庫標題：**{verify.get('title')}**  ")
        if verify.get("jdate"):
            lines.append(f"- 發文日：{_fmt_date(verify['jdate'])}")
        if f["court_verified"] and f["court_verified"] != court:
            lines.append(f"- ⚠️ 書狀寫「{court}」但實際為「{f['court_verified']}」")
        if verify.get("search_url"):
            lines.append(f"- [查看原文]({verify['search_url']})")
    elif f["risk"] == RISK_MEDIUM:
        lines.append(f"- 狀態：{verify.get('message')}")
        lines.append(f"- **處理建議**：在書狀中加註「判例原文見全國法規資料庫」或調整引用格式")
    elif f["risk"] == RISK_HIGH:
        lines.append(f"- 狀態：❌ {verify.get('message')}")
        lines.append(f"- **處理建議**：**立即核對字號是否正確**，若為 AI 產生之引用，極可能為幻覺")
    elif f["risk"] == RISK_UNKNOWN:
        lines.append(f"- 狀態：{verify.get('message')}")

    lines.append("")


def _fmt_date(ymd: str) -> str:
    if not ymd or len(ymd) < 8:
        return ymd
    return f"{ymd[:4]}-{ymd[4:6]}-{ymd[6:8]}"


# ─── main ───────────────────────────────────────────────

def main():
    ap = argparse.ArgumentParser(description="判決引用 audit")
    ap.add_argument("docx", help="要審核的 docx 檔案路徑")
    ap.add_argument("--output", "-o", default=None,
                    help="Markdown 報告輸出路徑（預設同 docx 目錄）")
    ap.add_argument("--json", default=None, help="JSON 原始結果輸出路徑")
    ap.add_argument("--annotate", default=None,
                    help="輸出標註版 docx 的路徑（有問題字號會加底色 + 行內註記）")
    ap.add_argument("--show-low", action="store_true",
                    help="標註版 docx 中，連驗證通過的也標綠色")
    args = ap.parse_args()

    report = audit(args.docx)

    md = render_markdown(report)
    docx_path = Path(args.docx)
    if args.output:
        md_path = Path(args.output)
    else:
        md_path = docx_path.with_name(f"{docx_path.stem}_audit.md")
    md_path.write_text(md, encoding="utf-8")

    if args.json:
        Path(args.json).write_text(
            json.dumps(report, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    annotated_path = None
    if args.annotate:
        import annotate_docx as AD
        annotated_path = AD.annotate(
            args.docx, args.annotate,
            report["findings"], show_low=args.show_low,
        )

    s = report["stats"]
    print(f"✓ 審核完成")
    print(f"  文件：{docx_path.name}")
    print(f"  共 {s['total_citations']} 次引用 / {s['unique_citations']} 筆唯一字號")
    print(f"  ✅ 通過 {s['risk_low']}  ⚠️ 舊判例 {s['risk_medium']}  "
          f"❌ 查無 {s['risk_high']}  ❓ 失敗 {s['risk_unknown']}")
    print(f"  報告：{md_path}")
    if annotated_path:
        print(f"  標註版 docx：{annotated_path}")


if __name__ == "__main__":
    main()
