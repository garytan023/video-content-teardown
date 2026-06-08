# -*- coding: utf-8 -*-
"""从已富化的 HTML 报告中提取结构化结论，生成优化版 Excel 拆解表。

用法: python enrich_excel_from_html.py <html报告路径> <输出xlsx路径>
依赖: openpyxl

适用场景：先出 HTML 预览 → 人工在 HTML 中补充/富化结论 → 运行本脚本回填生成优化版 Excel。
提取内容：视频背景/风格、内容公式、镜头序列、创意元素、套路分类等。
"""

import sys
import os
import re
from html.parser import HTMLParser


class VideoCardParser(HTMLParser):
    """Extract structured data from video cards in the HTML report."""

    def __init__(self):
        super().__init__()
        self.videos = []
        self.current = None
        self.in_vcard = False
        self.in_vhead = False
        self.in_feat = False
        self.in_bg = False
        self.in_formula = False
        self.in_shots = False
        self.in_insight = False
        self.in_kv = False
        self.in_creative = False
        self.text_buf = ""
        self.tag_stack = []
        self.skip_tags = {"script", "style", "img", "br", "hr"}

    def handle_starttag(self, tag, attrs):
        attrs_dict = dict(attrs)
        cls = attrs_dict.get("class", "")

        if tag == "div" and "vcard" in cls:
            self.in_vcard = True
            self.current = {"no": 0, "name": "", "feat": "", "bg": "",
                            "formula": [], "shots": [], "insight": "",
                            "creative": {}, "tpl": "", "line": ""}
            # extract video number from id
            vid = attrs_dict.get("id", "")
            m = re.search(r"v(\d+)", vid)
            if m:
                self.current["no"] = int(m.group(1))

        if not self.in_vcard:
            return

        if tag in self.skip_tags:
            return

        self.tag_stack.append(tag)

        if "vhead" in cls:
            self.in_vhead = True
        elif "vfeat" in cls:
            self.in_feat = True
        elif "formula" in cls:
            self.in_formula = True
        elif "shots" in cls and tag == "table":
            self.in_shots = True
        elif "insight" in cls:
            self.in_insight = True
        elif "kv" in cls:
            self.in_kv = True
        elif "creative" in cls:
            self.in_creative = True
        elif "vtitle" in cls:
            self.text_buf = ""

    def handle_endtag(self, tag):
        if tag in self.skip_tags:
            return

        if self.tag_stack and self.tag_stack[-1] == tag:
            self.tag_stack.pop()

        if not self.in_vcard:
            return

        if tag == "div":
            if self.in_vcard and not self.tag_stack:
                # End of vcard
                self.in_vcard = False
                if self.current and self.current.get("no"):
                    self.videos.append(self.current)
                self.current = None
                self.in_feat = False
                self.in_bg = False
                self.in_formula = False
                self.in_insight = False
                self.in_kv = False
                self.in_creative = False
                self.in_vhead = False
            elif self.in_formula:
                self.in_formula = False
            elif self.in_feat:
                self.in_feat = False
            elif self.in_insight:
                self.in_insight = False

        elif tag == "table" and self.in_shots:
            self.in_shots = False

    def handle_data(self, data):
        if not self.in_vcard or not self.current:
            return

        text = data.strip()
        if not text:
            return

        if self.in_vhead:
            # vno → number; vname → name; vtpl → tpl; vline → line
            if self.tag_stack and self.tag_stack[-1] == "span":
                self.current["name"] = (self.current.get("name", "") + " " + text).strip()
            return

        if self.in_feat:
            label = text.replace("视频特点：", "").replace("背景/风格：", "").strip()
            if "视频特点" in self.text_buf:
                self.current["feat"] = label
            elif "背景" in self.text_buf or "风格" in self.text_buf:
                self.current["bg"] = label
            self.text_buf += text
            return

        if self.in_formula:
            if self.current.get("formula_text"):
                self.current["formula_text"] += " + " + text
            else:
                self.current["formula_text"] = text
            return

        if self.in_shots and self.tag_stack and self.tag_stack[-1] == "td":
            if "shots_data" not in self.current:
                self.current["shots_data"] = []
            self.current["shots_data"].append(text)
            return

        if self.in_insight:
            label = text.replace("看点结论：", "").strip()
            self.current["insight"] = label
            return

        if self.in_creative:
            if "creative_text" not in self.current:
                self.current["creative_text"] = []
            self.current["creative_text"].append(text)
            return


def extract_all_text(html_path):
    """Extract clean text from HTML, skipping scripts/styles/base64 blobs."""
    class TextStripper(HTMLParser):
        def __init__(self):
            super().__init__()
            self.text = []
            self.skip = False

        def handle_starttag(self, tag, attrs):
            if tag in ("script", "style", "img"):
                self.skip = True

        def handle_endtag(self, tag):
            if tag in ("script", "style", "img"):
                self.skip = False
            if tag in ("p", "div", "li", "tr", "h1", "h2", "h3", "br"):
                self.text.append("\n")

        def handle_data(self, data):
            if not self.skip:
                t = data.strip()
                if t:
                    self.text.append(t)

    with open(html_path, "r", encoding="utf-8") as f:
        content = f.read()

    # Remove base64 images
    content = re.sub(r'data:image/[^"]+"', "", content)
    # Remove CSS blocks
    content = re.sub(r"<style[^>]*>.*?</style>", "", content, flags=re.DOTALL)

    parser = TextStripper()
    parser.feed(content)
    return " ".join(parser.text)


def build_excel(html_path, output_path):
    """Parse HTML and build optimized Excel."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    FONT = "Arial"
    RED = "C8102E"
    thin = Side(style="thin", color="D0D0D0")
    BD = Border(left=thin, right=thin, top=thin, bottom=thin)
    HF = PatternFill("solid", fgColor=RED)
    HFON = Font(name=FONT, bold=True, color="FFFFFF", size=10)
    WRAP = Alignment(wrap_text=True, vertical="top")
    WC = Alignment(wrap_text=True, vertical="center", horizontal="center")

    def hx(c):
        return c.lstrip("#")

    def unmerge_all(ws):
        for merged in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(merged))

    def sc(ws, r, c, v, font=None, fill=None, align=None, bdr=None):
        cell = ws.cell(row=r, column=c)
        cell.value = v
        if font: cell.font = font
        if fill: cell.fill = fill
        if align: cell.alignment = align
        if bdr: cell.border = bdr
        return cell

    def hd(ws, row, n, fill=None, font=None):
        f = fill or HF
        fn = font or HFON
        for c in range(1, n + 1):
            sc(ws, row, c, None, font=fn, fill=f, align=WC, bdr=BD)

    def set_cols(ws, widths):
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    # Parse HTML
    print(f"Parsing HTML: {html_path}")
    parser = VideoCardParser()
    with open(html_path, "r", encoding="utf-8") as f:
        html = f.read()
    # Strip CSS and base64 to reduce parse noise
    html = re.sub(r"<style[^>]*>.*?</style>", "", html, flags=re.DOTALL)
    html = re.sub(r'data:image/[^"]+"', "", html)
    parser.feed(html)
    videos = parser.videos
    print(f"  Extracted {len(videos)} video cards")

    # Extract overview text
    clean_text = extract_all_text(html_path)
    print(f"  Clean text: {len(clean_text)} chars")

    # Extract commonalities from text
    commonalities = []
    findings_match = re.findall(r"(?:共性规律|关键发现)[：:\s]*(.+?)(?=\n\n|\n[#\d]+|$)", clean_text, re.DOTALL)
    if findings_match:
        for line in findings_match[0].split("\n"):
            line = line.strip()
            if len(line) > 10:
                commonalities.append(re.sub(r"^[\d•\-\.]+\s*", "", line))

    # Detect templates from video tpl tags
    templates = []
    template_videos = {}
    for v in videos:
        tpl = v.get("tpl", "")
        if tpl:
            template_videos.setdefault(tpl, []).append(v["no"])

    TPL_NAMES = {
        "T1": "利益前置·促销导购型",
        "T2": "工艺美学·旗舰种草型",
        "T3": "情感场景·生活共鸣型",
        "T4": "图文海报·极简大促型",
    }
    TPL_STYLE = {
        "T1": {"fill": "FFEBEE", "font": "C62828"},
        "T2": {"fill": "F3E5F5", "font": "6A1B9A"},
        "T3": {"fill": "FCE4EC", "font": "AD1457"},
        "T4": {"fill": "E3F2FD", "font": "1565C0"},
    }

    for tid, vids in template_videos.items():
        templates.append({
            "id": tid,
            "name": TPL_NAMES.get(tid, tid),
            "videos": f"#{'/#'.join(str(x) for x in vids)}",
            "count": f"{len(vids)} 条",
            "color": f"#{TPL_STYLE.get(tid, {}).get('font', '000000')}",
        })

    # Extract running formula from text
    rf_core = ""
    rf_match = re.search(r"通用公式[：:\s]*(.+?)(?:\n|$)", clean_text)
    if rf_match:
        rf_core = rf_match.group(1).strip()

    # Build workbook
    wb = Workbook()

    # =============== Sheet 1: 分析概览 ===============
    ws = wb.active
    ws.title = "分析概览"
    ws.sheet_properties.tabColor = RED
    unmerge_all(ws)
    set_cols(ws, [24, 28, 28, 24, 18, 18, 24])

    # Title
    title = "华为商城 视频内容拆解分析"
    m = re.search(r"<title>(.+?)</title>", html)
    if m:
        title = m.group(1).strip()
    sc(ws, 1, 1, title, Font(name=FONT, bold=True, size=16, color=RED), align=Alignment(vertical="center"))
    ws.merge_cells("A1:G1"); ws.row_dimensions[1].height = 34
    sc(ws, 2, 1, f"从 HTML 报告回填 · 提取 {len(videos)} 条视频结论",
       Font(name=FONT, italic=True, size=9, color="888888"), align=WRAP)
    ws.merge_cells("A2:G2"); ws.row_dimensions[2].height = 28

    # Stat cards
    r = 4
    stats = [("分析视频", len(videos)), ("模版套路", len(templates)), ("产品线", 2), ("共性发现", len(commonalities))]
    for i, (label, val) in enumerate(stats):
        c0 = 1 + i * 2
        c1 = min(c0 + 1, 7)
        sc(ws, r, c0, label, Font(name=FONT, size=9, color="888888"),
           fill=PatternFill("solid", fgColor="F5F5F5"), align=WC, bdr=BD)
        sc(ws, r + 1, c0, val, Font(name=FONT, bold=True, size=24, color=RED), align=WC, bdr=BD)
        if c1 > c0:
            ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
            ws.merge_cells(start_row=r + 1, start_column=c0, end_row=r + 1, end_column=c1)
    ws.row_dimensions[r].height = 22; ws.row_dimensions[r + 1].height = 36

    # Commonalities
    r = 7
    if commonalities:
        sc(ws, r, 1, "共性规律 / 关键发现", Font(name=FONT, bold=True, size=13, color=RED),
           fill=PatternFill("solid", fgColor="FFF5F5"))
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        for c in range(1, 8):
            sc(ws, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF5F5"))
        ws.row_dimensions[r].height = 26; r += 1
        for i, finding in enumerate(commonalities[:15], 1):
            sc(ws, r, 1, f"#{i}", Font(name=FONT, bold=True, size=10, color=RED),
               fill=PatternFill("solid", fgColor="FFF3E0"), align=WC, bdr=BD)
            sc(ws, r, 2, finding, Font(name=FONT, size=10), align=WRAP, bdr=BD)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
            ws.row_dimensions[r].height = max(26, 14 * (len(finding) // 60 + 1)); r += 1
        r += 1

    # Running formula
    if rf_core:
        sc(ws, r, 1, "跑量公式摘要", Font(name=FONT, bold=True, size=13, color=RED),
           fill=PatternFill("solid", fgColor="FFF5F5"))
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        for c in range(1, 8):
            sc(ws, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF5F5"))
        ws.row_dimensions[r].height = 26; r += 1
        sc(ws, r, 1, "通用公式", Font(name=FONT, bold=True, size=10), align=WRAP, bdr=BD)
        sc(ws, r, 2, rf_core, Font(name=FONT, size=10), align=WRAP, bdr=BD)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        ws.row_dimensions[r].height = 32

    # =============== Sheet 2: 逐条拆解 ===============
    ws2 = wb.create_sheet("逐条拆解")
    ws2.sheet_properties.tabColor = RED
    unmerge_all(ws2)
    heads2 = ["序号", "视频/产品", "产品线", "时长", "套路",
              "视频特点", "背景/风格", "内容公式", "镜头序列", "看点结论"]
    w2 = [5, 18, 14, 7, 18, 28, 18, 36, 40, 32]
    set_cols(ws2, w2)
    for i, h in enumerate(heads2, 1):
        sc(ws2, 1, i, h)
    hd(ws2, 1, len(heads2))
    ws2.freeze_panes = "A2"

    r = 2
    for v in videos:
        tid = v.get("tpl", "")
        ts = TPL_STYLE.get(tid, {})
        tpl_fill = PatternFill("solid", fgColor=ts.get("fill", "FFFFFF")) if ts else None
        tpl_display = f"{tid} {TPL_NAMES.get(tid, '')}" if tid else ""

        vals = [
            v.get("no", ""), v.get("name", ""), v.get("line", ""),
            v.get("dur", ""), tpl_display,
            v.get("feat", ""), v.get("bg", ""),
            v.get("formula_text", ""),
            "  |  ".join(v.get("shots_data", [])),
            v.get("insight", ""),
        ]
        for c, val in enumerate(vals, 1):
            cell_font = Font(name=FONT, size=10, bold=(c == 5 and bool(tid)),
                             color=ts.get("font", "000000") if c == 5 and ts else "000000")
            sc(ws2, r, c, val, font=cell_font, align=WRAP, bdr=BD,
               fill=tpl_fill if c == 5 and tpl_fill else None)
        sc(ws2, r, 1, v.get("no", ""), font=Font(name=FONT, size=10), align=WC, bdr=BD)
        ws2.row_dimensions[r].height = 100
        r += 1

    # =============== Sheet 3: 四大模版套路 ===============
    if templates:
        ws3 = wb.create_sheet("四大模版套路")
        ws3.sheet_properties.tabColor = "8E44AD"
        unmerge_all(ws3)
        heads3 = ["套路", "名称", "代表视频", "适用场景", "核心特征", "内容公式", "秒级分镜", "批量替换"]
        w3 = [8, 22, 20, 28, 38, 40, 46, 38]
        set_cols(ws3, w3)
        for i, h in enumerate(heads3, 1):
            sc(ws3, 1, i, h)
        hd(ws3, 1, len(heads3))
        ws3.freeze_panes = "A2"

        r = 2
        for t in templates:
            tid = t["id"]
            ts = TPL_STYLE.get(tid, {})
            row_fill = PatternFill("solid", fgColor=ts.get("fill", "FFFFFF"))
            row_font_color = ts.get("font", "000000")
            row_font = Font(name=FONT, size=10, color=row_font_color)
            row_font_bold = Font(name=FONT, size=10, color=row_font_color, bold=True)

            vals = [tid, t["name"], f'{t.get("count", "")}\n{t.get("videos", "")}',
                    t.get("when", ""), t.get("feature", ""),
                    t.get("formula_text", ""), t.get("sec_text", ""), t.get("swap", "")]
            for c, val in enumerate(vals, 1):
                fn = row_font_bold if c <= 2 else row_font
                sc(ws3, r, c, val or "", font=fn, align=WRAP, bdr=BD, fill=row_fill)
            ws3.row_dimensions[r].height = 140
            r += 1

    # =============== Sheet 4: 可替换要素库 ===============
    # Extract library items from text
    lib_cats = ["钩子/利益话术", "卖点短句", "情绪/slogan", "CTA话术", "镜头库", "背景/情绪库", "音乐节奏"]
    lib_found = {}
    for cat in lib_cats:
        pattern = re.escape(cat) + r"[：:\s]*(.+?)(?=\n\n|\n[A-Z一-鿿]|$)"
        m = re.search(pattern, clean_text, re.DOTALL)
        if m:
            items = re.split(r"[，,、\s]+", m.group(1).strip())
            lib_found[cat] = [it.strip() for it in items if len(it.strip()) > 1]

    if lib_found:
        ws4 = wb.create_sheet("可替换要素库")
        ws4.sheet_properties.tabColor = "2E7D32"
        unmerge_all(ws4)
        ws4.column_dimensions['A'].width = 20
        for col in "BCDEFGHI":
            ws4.column_dimensions[col].width = 24

        r = 1
        for cat, items in lib_found.items():
            sc(ws4, r, 1, cat, font=HFON, fill=HF, align=WC, bdr=BD)
            for j, it in enumerate(items[:16]):
                rr = r + j // 8
                cc = 2 + (j % 8)
                sc(ws4, rr, cc, f"[{it}]", Font(name=FONT, size=10),
                   align=WRAP, bdr=BD, fill=PatternFill("solid", fgColor="FAFAFA"))
            r += max(1, (min(len(items), 16) + 7) // 8)

    # =============== Sheet 5: 跑量公式速查卡 ===============
    if rf_core:
        ws5 = wb.create_sheet("跑量公式速查卡")
        ws5.sheet_properties.tabColor = "E65100"
        unmerge_all(ws5)
        set_cols(ws5, [18, 60, 60, 18])

        sc(ws5, 1, 1, "跑量公式速查卡", Font(name=FONT, bold=True, size=16, color=RED),
           align=Alignment(vertical="center"))
        ws5.merge_cells("A1:D1"); ws5.row_dimensions[1].height = 34

        r = 3
        sc(ws5, r, 1, "通用公式", Font(name=FONT, bold=True, size=12, color=RED),
           fill=PatternFill("solid", fgColor="FFF5F5"), align=WC, bdr=BD)
        sc(ws5, r, 2, rf_core, Font(name=FONT, size=11), align=WRAP, bdr=BD)
        ws5.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        ws5.row_dimensions[r].height = 40; r += 1

        # Extract 15s and 6s frameworks
        sec15_match = re.search(r"15.?s.*?b-?roll.*?框架[：:]*(.+?)(?=6.?s|$)", clean_text, re.DOTALL)
        sec6_match = re.search(r"6.?s.*?海报.*?框架[：:]*(.+?)(?=\n\n|\n[A-Z一-鿿]{2,}|$)", clean_text, re.DOTALL)

        if sec15_match:
            sc(ws5, r, 1, "15s b-roll 秒级框架", Font(name=FONT, bold=True, size=13, color=RED),
               fill=PatternFill("solid", fgColor="FFF5F5"), align=WC)
            ws5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
            for c in range(1, 5):
                sc(ws5, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF5F5"))
            ws5.row_dimensions[r].height = 26; r += 1

            sec15_text = sec15_match.group(1).strip()
            sc(ws5, r, 1, "框架内容", Font(name=FONT, bold=True, size=10), align=WRAP, bdr=BD)
            sc(ws5, r, 2, sec15_text[:500], Font(name=FONT, size=10), align=WRAP, bdr=BD)
            ws5.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
            ws5.row_dimensions[r].height = 60; r += 2

        if sec6_match:
            sc(ws5, r, 1, "6s 图文海报框架", Font(name=FONT, bold=True, size=13, color=RED),
               fill=PatternFill("solid", fgColor="FFF5F5"), align=WC)
            ws5.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
            for c in range(1, 5):
                sc(ws5, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF5F5"))
            ws5.row_dimensions[r].height = 26; r += 1

            sec6_text = sec6_match.group(1).strip()
            sc(ws5, r, 1, "框架内容", Font(name=FONT, bold=True, size=10), align=WRAP, bdr=BD)
            sc(ws5, r, 2, sec6_text[:500], Font(name=FONT, size=10), align=WRAP, bdr=BD)
            ws5.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
            ws5.row_dimensions[r].height = 60

    wb.save(output_path)
    print(f"Excel saved: {output_path}")
    print(f"  Sheets: {wb.sheetnames}")
    print(f"  Videos: {len(videos)}, Templates: {len(templates)}, Commonalities: {len(commonalities)}")


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    html_path = sys.argv[1]
    output_path = sys.argv[2]

    if not os.path.exists(html_path):
        print(f"Error: HTML file not found: {html_path}")
        sys.exit(1)

    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    build_excel(html_path, output_path)


if __name__ == "__main__":
    main()
