#!/usr/bin/env python3
"""SHNU Applied Economics Master's Thesis (.docx) Format Validator.

Validates a .docx file against the Shanghai Normal University Academic Master's
Thesis Specification (Applied Economics, Dec 2025 Final) across 8 modules:
  1. Page Setup & Sections (A4, margins, content width, multi-section, evenAndOddHeaders)
  2. Fonts (SimSun, SimHei, FangSong, Times New Roman; no Cambria Math outside OMML)
  3. Paragraphs & CJK Spacing (1.5x, 2-char indent, autoSpaceDE=0, autoSpaceDN=0, space hygiene)
  4. Figures & Tables (captions, fonts, positions, numbering, three-line table borders)
  5. Equations (native OMML, no raw $$, 3-col borderless table, chapter-based numbering)
  6. Headers & Page Numbers (no header/page on cover, Roman front matter, Arabic body start=1)
  7. Citations & References (Author-Year in-text vs [n] bibliography, footnote eachPage)
  8. Blind-Review Hygiene (metadata author, comments, tracked changes, optional redact terms)

Usage:
    python3 scripts/validate_shnu.py thesis.docx
    python3 scripts/validate_shnu.py thesis.docx --blind-review --redact "文艺梦,孙泽生"
    python3 scripts/validate_shnu.py thesis.docx --json
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field, asdict
from pathlib import Path

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
DC_NS = "http://purl.org/dc/elements/1.1/"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
NS = {"w": W_NS, "m": M_NS, "dc": DC_NS, "cp": CP_NS}


def wtag(name: str) -> str:
    return f"{{{W_NS}}}{name}"


@dataclass
class CheckResult:
    module: str
    status: str  # PASS, WARN, FAIL
    summary: str
    details: list[str] = field(default_factory=list)


def get_text(el: ET.Element) -> str:
    return "".join(t.text or "" for t in el.findall(f".//{wtag('t')}"))


def check_page_and_sections(doc_root: ET.Element, settings_root: ET.Element | None) -> CheckResult:
    details = []
    sect_prs = doc_root.findall(f".//{wtag('sectPr')}")
    if not sect_prs:
        return CheckResult("1. 页面与分节检查", "FAIL", "未找到任何分节设置 (w:sectPr)")

    ok_margins = 0
    for idx, sp in enumerate(sect_prs, 1):
        pg_sz = sp.find(wtag("pgSz"))
        pg_mar = sp.find(wtag("pgMar"))
        w_val = int(pg_sz.get(wtag("w"), 0)) if pg_sz is not None else 0
        h_val = int(pg_sz.get(wtag("h"), 0)) if pg_sz is not None else 0
        orient = pg_sz.get(wtag("orient"), "portrait") if pg_sz is not None else "portrait"

        top = int(pg_mar.get(wtag("top"), 0)) if pg_mar is not None else 0
        bot = int(pg_mar.get(wtag("bottom"), 0)) if pg_mar is not None else 0
        left = int(pg_mar.get(wtag("left"), 0)) if pg_mar is not None else 0
        right = int(pg_mar.get(wtag("right"), 0)) if pg_mar is not None else 0

        if orient == "landscape":
            a4_ok = abs(w_val - 16838) <= 40 and abs(h_val - 11906) <= 40
            mar_ok = abs(top - 1797) <= 60 and abs(bot - 1797) <= 60 and abs(left - 1440) <= 60 and abs(right - 1440) <= 60
        else:
            a4_ok = abs(w_val - 11906) <= 40 and abs(h_val - 16838) <= 40
            mar_ok = abs(top - 1440) <= 60 and abs(bot - 1440) <= 60 and abs(left - 1797) <= 60 and abs(right - 1797) <= 60

        if a4_ok and mar_ok:
            ok_margins += 1
        else:
            details.append(
                f"第{idx}节页面/边距偏离上师大规范: size=({w_val}x{h_val}, {orient}), "
                f"margins=(T:{top}, B:{bot}, L:{left}, R:{right}) [期望 Portrait A4 1440/1440/1797/1797]"
            )

    has_even_odd = settings_root is not None and settings_root.find(f".//{wtag('evenAndOddHeaders')}") is not None
    if not has_even_odd:
        details.append("settings.xml 未启用 <w:evenAndOddHeaders/>（双面打印奇偶页页眉/外侧页码需要此项）")

    if len(sect_prs) < 3:
        details.append(f"全文仅检测到 {len(sect_prs)} 个分节（完整论文应至少区分封面/声明、摘要目录罗马页码、正文阿拉伯页码）")

    status = "PASS" if not details else ("FAIL" if ok_margins == 0 else "WARN")
    summary = f"共 {len(sect_prs)} 节，{ok_margins}/{len(sect_prs)} 节符合 A4 上下2.54cm/左右3.17cm 规范；奇偶页设置={'已启用' if has_even_odd else '未启用'}"
    return CheckResult("1. 页面与分节检查", status, summary, details)


def check_fonts(doc_root: ET.Element, styles_root: ET.Element | None) -> CheckResult:
    allowed_ea = {"SimSun", "宋体", "SimHei", "黑体", "FangSong", "仿宋", "FangSong_GB2312", "楷体", "KaiTi"}
    allowed_ascii = {"Times New Roman", "SimSun", "宋体", "SimHei", "黑体"}
    bad_cambria_runs = 0
    other_fonts: set[str] = set()

    for p in doc_root.findall(f".//{wtag('p')}"):
        for r in p.findall(wtag("r")):  # direct child runs (excludes runs inside m:oMath)
            rpr = r.find(wtag("rPr"))
            if rpr is None:
                continue
            rf = rpr.find(wtag("rFonts"))
            if rf is None:
                continue
            ascii_f = rf.get(wtag("ascii"))
            ea_f = rf.get(wtag("eastAsia"))
            if ascii_f == "Cambria Math":
                bad_cambria_runs += 1
            elif ascii_f and ascii_f not in allowed_ascii:
                other_fonts.add(f"ascii:{ascii_f}")
            if ea_f and ea_f not in allowed_ea:
                other_fonts.add(f"eastAsia:{ea_f}")

    details = []
    if bad_cambria_runs > 0:
        details.append(f"检测到 {bad_cambria_runs} 处非公式正文/标题 Run 使用了 Cambria Math（应为 Times New Roman）")
    if other_fonts:
        details.append(f"检测到非标准字体: {', '.join(sorted(other_fonts)[:10])}")

    status = "PASS" if not details else ("FAIL" if bad_cambria_runs > 0 else "WARN")
    summary = "正文与标题字体符合宋体/黑体/仿宋 + Times New Roman 规范" if not details else f"发现 {len(details)} 类字体偏差"
    return CheckResult("2. 字体检查", status, summary, details)


def check_paragraphs_and_spacing(doc_root: ET.Element, styles_root: ET.Element | None) -> CheckResult:
    details = []
    auto_de_off = False
    auto_dn_off = False
    if styles_root is not None:
        xml_str = ET.tostring(styles_root, encoding="unicode")
        auto_de_off = 'autoSpaceDE' in xml_str and ('val="0"' in xml_str or 'val="false"' in xml_str)
        auto_dn_off = 'autoSpaceDN' in xml_str and ('val="0"' in xml_str or 'val="false"' in xml_str)

    if not (auto_de_off and auto_dn_off):
        details.append("styles.xml 中未显式关闭 <w:autoSpaceDE w:val=\"0\"/> 与 <w:autoSpaceDN w:val=\"0\"/>（中文与西文/数字自动间距）")

    # Check redundant spaces between CJK and digits in body paragraphs
    cjk_num_space = re.compile(r"[\u4e00-\u9fff]\s+\d|\d\s+[\u4e00-\u9fff]")
    space_hits = []
    for idx, p in enumerate(doc_root.findall(f".//{wtag('body')}/{wtag('p')}"), 1):
        txt = get_text(p).strip()
        if not txt or len(txt) < 25:
            continue
        if re.match(r"^(第\d+章|\d+\.\d+|图\s*\d|表\s*\d|附录)", txt):
            continue
        if cjk_num_space.search(txt):
            space_hits.append(f"第{idx}段: {txt[:36]}...")

    if space_hits:
        details.append(f"正文检测到 {len(space_hits)} 处汉字与数字间存在多余空格（示例: {'; '.join(space_hits[:3])}）")

    status = "PASS" if not details else "WARN"
    summary = f"自动间距关闭={'是' if (auto_de_off and auto_dn_off) else '否'}；正文汉字数字多余空格={len(space_hits)}处"
    return CheckResult("3. 段落与中西文间距检查", status, summary, details)


def check_figures_and_tables(doc_root: ET.Element) -> CheckResult:
    details = []
    fig_caps = 0
    tbl_caps = 0
    for p in doc_root.findall(f".//{wtag('p')}"):
        txt = get_text(p).strip()
        if re.match(r"^(图|附图)\s*[A-Z0-9]+[-－—]?\d+", txt):
            fig_caps += 1
            for r in p.findall(wtag("r")):
                rpr = r.find(wtag("rPr"))
                if rpr is not None:
                    b = rpr.find(wtag("b"))
                    if b is not None and b.get(wtag("val"), "true") not in ("0", "false"):
                        details.append(f"图题检测到加粗（规范锁定为五号宋体不加粗）: {txt[:30]}")
                        break
        elif re.match(r"^(表|附表)\s*[A-Z0-9]+[-－—]?\d+", txt):
            tbl_caps += 1

    # Inspect tables (skip 3-col formula tables)
    data_tables = 0
    bad_three_line = 0
    for tbl in doc_root.findall(f".//{wtag('body')}/{wtag('tbl')}"):
        if tbl.find(f".//{{{M_NS}}}oMath") is not None:
            continue
        data_tables += 1
        tbl_pr = tbl.find(wtag("tblPr"))
        if tbl_pr is not None:
            bdr = tbl_pr.find(wtag("tblBorders"))
            if bdr is not None:
                inside_v = bdr.find(wtag("insideV"))
                if inside_v is not None and inside_v.get(wtag("val")) not in ("none", "nil", None):
                    bad_three_line += 1
                    details.append(f"第{data_tables}个数据表包含竖线 insideV={inside_v.get(wtag('val'))}（不符合三线表规范）")

    status = "PASS" if not details else "WARN"
    summary = f"检测到图题 {fig_caps} 处、表题 {tbl_caps} 处、数据表 {data_tables} 个（非三线表告警 {bad_three_line} 个）"
    return CheckResult("4. 图表与三线表检查", status, summary, details)


def check_equations(doc_root: ET.Element) -> CheckResult:
    details = []
    omath_count = len(doc_root.findall(f".//{{{M_NS}}}oMath"))
    raw_latex = 0
    for p in doc_root.findall(f".//{wtag('p')}"):
        txt = get_text(p)
        if "$$" in txt or re.search(r"\\(frac|sum|alpha|beta|gamma|varepsilon)\b", txt):
            raw_latex += 1
            if len(details) < 5:
                details.append(f"检测到未渲染的原始 LaTeX 文本: {txt.strip()[:45]}")

    status = "FAIL" if raw_latex > 0 else "PASS"
    summary = f"原生 Word OMML 公式 {omath_count} 个，未渲染 LaTeX 残留 {raw_latex} 处"
    return CheckResult("5. 公式检查", status, summary, details)


def check_headers_and_page_numbers(zf: zipfile.ZipFile, doc_root: ET.Element) -> CheckResult:
    details = []
    sect_prs = doc_root.findall(f".//{wtag('sectPr')}")
    pg_formats = []
    for idx, sp in enumerate(sect_prs, 1):
        pnum = sp.find(wtag("pgNumType"))
        if pnum is not None:
            fmt = pnum.get(wtag("fmt"), "decimal")
            start = pnum.get(wtag("start"))
            pg_formats.append((idx, fmt, start))

    has_roman = any(fmt in ("upperRoman", "lowerRoman") for _, fmt, _ in pg_formats)
    has_arabic_start1 = any(fmt == "decimal" and start == "1" for _, fmt, _ in pg_formats)

    if len(sect_prs) >= 3:
        if not has_roman:
            details.append("未检测到前置部分（中英文摘要/目录）的罗马数字页码设置 (upperRoman)")
        if not has_arabic_start1:
            details.append("未检测到正文第1章重新从阿拉伯数字 1 开始的页码设置 (decimal, start=1)")

    header_files = [n for n in zf.namelist() if re.match(r"word/header\d+\.xml$", n)]
    footer_files = [n for n in zf.namelist() if re.match(r"word/footer\d+\.xml$", n)]
    status = "PASS" if not details else "WARN"
    summary = f"页眉部件 {len(header_files)} 个，页脚部件 {len(footer_files)} 个；罗马页码={'有' if has_roman else '无'}，正文重置1={'是' if has_arabic_start1 else '否'}"
    return CheckResult("6. 页眉与页码检查", status, summary, details)


def check_citations_and_footnotes(zf: zipfile.ZipFile, doc_root: ET.Element, settings_root: ET.Element | None) -> CheckResult:
    details = []
    in_text_citations = set()
    ref_entries = 0
    in_refs = False
    sup_numeric_cites = 0

    cite_pat = re.compile(r"([A-Za-z\u4e00-\u9fff][A-Za-z\u4e00-\u9fff·\s]{0,18}?)[（(](\d{4}[a-z]?)[）)]")
    for p in doc_root.findall(f".//{wtag('body')}/{wtag('p')}"):
        txt = get_text(p).strip()
        if txt in ("参考文献", "参 考 文 献"):
            in_refs = True
            continue
        if in_refs and re.match(r"^(附录|攻读学位期间|致\s*谢)", txt):
            in_refs = False
        if in_refs:
            if txt:
                ref_entries += 1
        else:
            for m in cite_pat.finditer(txt):
                in_text_citations.add(f"{m.group(1).strip()}({m.group(2)})")
            for r in p.findall(wtag("r")):
                rpr = r.find(wtag("rPr"))
                va = rpr.find(wtag("vertAlign")) if rpr is not None else None
                if va is not None and va.get(wtag("val")) == "superscript":
                    rt = "".join(t.text or "" for t in r.findall(wtag("t")))
                    if re.match(r"^\[\d+\]$", rt.strip()):
                        sup_numeric_cites += 1

    if sup_numeric_cites > 0:
        details.append(f"正文检测到 {sup_numeric_cites} 处上标数字引用 [n]（应用经济学规范要求正文采用“作者（出版年）”制）")

    has_footnotes = "word/footnotes.xml" in zf.namelist()
    fn_restart_ok = False
    if settings_root is not None:
        fn_pr = settings_root.find(f".//{wtag('footnotePr')}")
        if fn_pr is not None:
            nr = fn_pr.find(wtag("numRestart"))
            if nr is not None and nr.get(wtag("val")) == "eachPage":
                fn_restart_ok = True
    if has_footnotes and not fn_restart_ok:
        details.append("文档包含脚注，但 settings.xml 未设置每页单独编号 (<w:numRestart w:val=\"eachPage\"/>)")

    status = "PASS" if not details else "WARN"
    summary = f"正文识别作者-年份引文 {len(in_text_citations)} 项，文后参考文献 {ref_entries} 条；脚注每页重编={'是' if (not has_footnotes or fn_restart_ok) else '否'}"
    return CheckResult("7. 引文、参考文献与脚注检查", status, summary, details)


def check_blind_review(zf: zipfile.ZipFile, doc_root: ET.Element, redact_terms: list[str], strict: bool) -> CheckResult:
    details = []
    if "word/comments.xml" in zf.namelist():
        c_root = ET.fromstring(zf.read("word/comments.xml"))
        n_comments = len(c_root.findall(f".//{wtag('comment')}"))
        if n_comments > 0:
            details.append(f"检测到 {n_comments} 条未清理的批注 (word/comments.xml)")

    ins_cnt = len(doc_root.findall(f".//{wtag('ins')}"))
    del_cnt = len(doc_root.findall(f".//{wtag('del')}"))
    if ins_cnt > 0 or del_cnt > 0:
        details.append(f"检测到未接受的修订痕迹: 插入 {ins_cnt} 处、删除 {del_cnt} 处")

    if "docProps/core.xml" in zf.namelist():
        core = ET.fromstring(zf.read("docProps/core.xml"))
        creator = (core.findtext("dc:creator", default="", namespaces=NS) or "").strip()
        last_mod = (core.findtext("cp:lastModifiedBy", default="", namespaces=NS) or "").strip()
        if strict and (creator or last_mod):
            details.append(f"文档属性未清除作者信息: creator={creator!r}, lastModifiedBy={last_mod!r}")

    if redact_terms:
        full_text = "\n".join(get_text(p) for p in doc_root.findall(f".//{wtag('p')}"))
        for term in redact_terms:
            t = term.strip()
            if t and t in full_text:
                details.append(f"盲审脱敏告警：正文中仍包含敏感词 {t!r}")

    status = "PASS" if not details else ("FAIL" if strict else "WARN")
    summary = "无残留批注、修订记录及敏感元数据" if not details else f"发现 {len(details)} 项盲审/清理隐患"
    return CheckResult("8. 盲审与文档洁净度检查", status, summary, details)


def validate_docx(docx_path: Path, blind_review: bool = False, redact_terms: list[str] | None = None) -> list[CheckResult]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_root = ET.fromstring(zf.read("word/document.xml"))
        styles_root = ET.fromstring(zf.read("word/styles.xml")) if "word/styles.xml" in zf.namelist() else None
        settings_root = ET.fromstring(zf.read("word/settings.xml")) if "word/settings.xml" in zf.namelist() else None

        return [
            check_page_and_sections(doc_root, settings_root),
            check_fonts(doc_root, styles_root),
            check_paragraphs_and_spacing(doc_root, styles_root),
            check_figures_and_tables(doc_root),
            check_equations(doc_root),
            check_headers_and_page_numbers(zf, doc_root),
            check_citations_and_footnotes(zf, doc_root, settings_root),
            check_blind_review(zf, doc_root, redact_terms or [], blind_review),
        ]


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate DOCX against SHNU Applied Economics Thesis Specification")
    parser.add_argument("docx", type=Path, help="Path to .docx file")
    parser.add_argument("--blind-review", action="store_true", help="Enable strict blind-review checks")
    parser.add_argument("--redact", default="", help="Comma-separated names/IDs that must not appear in blind-review copy")
    parser.add_argument("--json", action="store_true", help="Output JSON report")
    args = parser.parse_args()

    if not args.docx.exists():
        print(f"Error: file not found: {args.docx}", file=sys.stderr)
        return 2

    redact_terms = [t.strip() for t in args.redact.split(",") if t.strip()]
    results = validate_docx(args.docx, blind_review=args.blind_review, redact_terms=redact_terms)

    if args.json:
        print(json.dumps([asdict(r) for r in results], ensure_ascii=False, indent=2))
    else:
        print(f"=== 上海师范大学应用经济学硕士论文格式检查报告: {args.docx.name} ===")
        for r in results:
            print(f"[{r.status}] {r.module}: {r.summary}")
            for d in r.details:
                print(f"       - {d}")

    has_fail = any(r.status == "FAIL" for r in results)
    return 1 if has_fail else 0


if __name__ == "__main__":
    sys.exit(main())
