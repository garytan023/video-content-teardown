# -*- coding: utf-8 -*-
"""由 spec.py 生成 HTML 报告 + Excel 拆解表 + (有 TEMPLATES 时) 模版手册 docx。
用法: python build_deliverables.py <spec.py路径> <输出目录> [web图目录]
依赖: openpyxl, python-docx (docx 可选)。校验见 output_blueprint.md。
这是"参考实现"——可按本次需求增删区块。"""
import sys, os, base64, html, importlib.util

SPEC_PATH=sys.argv[1]; OUT_DIR=sys.argv[2]; IMG=sys.argv[3] if len(sys.argv)>3 else None
os.makedirs(OUT_DIR, exist_ok=True)
spec=importlib.util.spec_from_file_location("spec", SPEC_PATH); S=importlib.util.module_from_spec(spec); spec.loader.exec_module(S)

def g(name, default): return getattr(S, name, default)
TITLE=g("TITLE","视频内容拆解报告"); SUBTITLE=g("SUBTITLE",""); METHOD=g("METHOD","逐条抽帧→逐帧查看→结构化拆解。")
VIDEOS=g("VIDEOS",[]); COMMON=g("COMMONALITIES",[]); RF=g("RUNNING_FORMULA",None)
TEMPLATES=g("TEMPLATES",[]); PLINES=g("PRODUCT_LINES",[]); LIBS=g("LIBRARIES",{}); CATS=g("CATEGORIES",[])
TPL=g("TPL",{"T1":"利益前置·促销导购型","T2":"工艺美学·旗舰种草型","T3":"情感场景·生活共鸣型","T4":"图文海报·极简大促型"})
TPL_COLOR=g("TPL_COLOR",{"T1":"#e65100","T2":"#6a1b9a","T3":"#ad1457","T4":"#0277bd"})
ELEM=g("ELEMENTS",{"hook":("#BF360C","#FBE9E7","钩子"),"brand":("#1B5E20","#E8F5E9","品牌信息"),
 "feel":("#AD1457","#FCE4EC","使用感受"),"point":("#B71C1C","#FFEBEE","商品卖点"),
 "scene":("#00695C","#E0F2F1","适用场景/版头"),"cta":("#E65100","#FFF3E0","行动号召"),
 "price":("#0D47A1","#E3F2FD","价格/服务优惠"),"emo":("#4A148C","#F3E5F5","情绪/slogan")})

def esc(s): return html.escape(str(s))
def norm_shot(s): return (s[0],"",s[1]) if len(s)==2 else (s[0],s[1],s[2])
def ftext(f): return "  +  ".join(t for _,t in f)
CRE6=["产品功效","适用人群","适用场景","用户痛点","优惠活动","产品卖点"]

# ================= HTML =================
def H_chips(f):
    out=[]
    for t,x in f:
        fc,bg,_=ELEM.get(t,("#333","#eee","")); out.append(f'<span class="chip" style="color:{fc};background:{bg};border-color:{fc}33">{esc(x)}</span>')
    return '<span class="plus">+</span>'.join(out)
def H_legend(): return '<div class="legend">'+"".join(f'<span class="chip" style="color:{v[0]};background:{v[1]};border-color:{v[0]}33">{esc(v[2])}</span>' for v in ELEM.values())+'</div>'
def H_b64(no):
    if not IMG: return None
    for nm in (f"{no:02d}.jpg", f"{no}.jpg"):
        p=os.path.join(IMG,nm)
        if os.path.exists(p):
            with open(p,"rb") as fh: return base64.b64encode(fh.read()).decode()
    return None
def H_table(head,rows,cls="ftab"):
    h="".join(f"<th>{esc(x)}</th>" for x in head)
    body="".join("<tr>"+"".join(f"<td>{esc(c)}</td>" for c in r)+"</tr>" for r in rows)
    return f'<table class="{cls}"><thead><tr>{h}</tr></thead><tbody>{body}</tbody></table>'
def H_video(v):
    no=v["no"]; img=H_b64(no)
    left=f'<div class="vleft"><img src="data:image/jpeg;base64,{img}"/><div class="vcap">{esc(v.get("dur",""))} {esc(v.get("res",""))} {esc(v.get("file",""))}</div></div>' if img else '<div class="vleft nopic">无关键帧图</div>'
    head=[f'<span class="vno">{no:02d}</span><span class="vname">{esc(v.get("name",""))}</span>']
    if v.get("tpl") in TPL: head.append(f'<span class="vtpl" style="background:{TPL_COLOR.get(v["tpl"],"#777")}">{esc(v["tpl"])} {esc(TPL[v["tpl"]])}</span>')
    if v.get("line"): head.append(f'<span class="vline">{esc(v["line"])}</span>')
    if v.get("sibling"): head.append(f'<span class="sib">{esc(v["sibling"])}</span>')
    if v.get("cat"): head.append(f'<span class="vline">{esc(v["cat"])}</span>')
    body=[f'<div class="vhead">{"".join(head)}</div>']
    if v.get("title"): body.append(f'<div class="vtitle">{esc(v["title"])}</div>')
    if v.get("metrics"):
        m=v["metrics"]; badges="".join(f'<span class="mb">{esc(k)} {esc(val)}</span>' for k,val in m.items())
        if v.get("perf"): badges+=f'<span class="mb perf">{esc(v["perf"])}</span>'
        body.append(f'<div class="badges">{badges}</div>')
    if v.get("feat"): body.append(f'<div class="vfeat"><b>视频特点：</b>{esc(v["feat"])}</div>')
    if v.get("bg"): body.append(f'<div class="vfeat"><b>背景/风格：</b>{esc(v["bg"])}</div>')
    if v.get("formula"): body.append('<div class="sec-h">内容公式</div><div class="formula">'+H_chips(v["formula"])+'</div>')
    if v.get("shots"):
        rows="".join(f'<tr><td class="t">{esc(a)}</td><td class="tg">{esc(b)}</td><td>{esc(c)}</td></tr>' for a,b,c in map(norm_shot,v["shots"]))
        body.append('<div class="sec-h">镜头 / 字幕序列</div><table class="shots">'+rows+'</table>')
    if v.get("creative"):
        cr=v["creative"]; top=""
        for k in ("在什么场景拍","用什么形式呈现"):
            if k in cr: top+=f'<div class="crow"><div class="ck">{esc(k)}</div><div class="cv">{esc(cr[k])}</div></div>'
        cells=""
        for k in CRE6:
            if k in cr:
                val=cr[k]; dim="dim" if ("暂未识别" in str(val) or val in ("无","")) else ""
                cells+=f'<div class="cc {dim}"><div class="cck">{esc(k)}</div><div class="ccv">{esc(val)}</div></div>'
        body.append('<div class="sec-h">创意元素拆解</div><div class="creative">'+top+'<div class="cclabel">宣传什么卖点</div><div class="cgrid">'+cells+'</div></div>')
    kv=[]
    for lab,key in (("核心卖点","points"),("价格利益","price"),("CTA","cta")):
        if v.get(key): kv.append(f'<span><b>{lab}：</b>{esc(v[key])}</span>')
    if kv: body.append('<div class="kv">'+"".join(kv)+'</div>')
    if v.get("insight"): body.append(f'<div class="insight"><b>看点结论：</b>{esc(v["insight"])}</div>')
    return f'<div class="vcard" id="v{no}">{left}<div class="vright">{"".join(body)}</div></div>'
def H_tpl(t):
    sec="".join(f'<tr><td class="t">{esc(a)}</td><td>{esc(b)}</td></tr>' for a,b in t["sec"])
    return (f'<div class="tcard" style="border-top:5px solid {t["color"]}"><div class="thead">'
      f'<span class="tid" style="background:{t["color"]}">{esc(t["id"])}</span>'
      f'<span class="tname" style="color:{t["color"]}">{esc(t["name"])}</span>'
      f'<span class="tmeta">{esc(t.get("count",""))} · {esc(t.get("videos",""))}</span></div>'
      f'<div class="trow"><b>适用场景：</b>{esc(t.get("when",""))}</div>'
      f'<div class="trow"><b>核心特征：</b>{esc(t.get("feature",""))}</div>'
      f'<div class="sec-h">内容公式</div><div class="formula">{H_chips(t.get("formula",[]))}</div>'
      f'<div class="sec-h">秒级分镜脚本框架</div><table class="shots tplsec">{sec}</table>'
      f'<div class="swap"><b>批量替换产出：</b>{esc(t.get("swap",""))}</div></div>')
def H_cat(c):
    cr="".join(f'<div class="catrow"><span class="catk">{esc(k)}</span><span class="catv">{esc(val)}</span></div>' for k,val in c.get("creative",{}).items())
    return (f'<div class="catcard" style="border-top:5px solid {c.get("color","#777")}"><div class="cathead">'
      f'<span class="catname" style="color:{c.get("color","#777")}">{esc(c["name"])}</span>'
      f'<span class="catmeta">{esc(c.get("videos",""))} · {esc(c.get("count",""))} · 最佳 {esc(c.get("best",""))}</span></div>'
      f'<div class="sec-h">内容公式</div><div class="formula">{H_chips(c.get("formula_chips",[]))}</div>'
      f'<div class="catstd">{esc(c.get("formula_std",""))}</div>'
      f'<div class="sec-h">创意元素提炼</div><div class="catcrea">{cr}</div>'
      f'<div class="sec-h">数据结论</div><div class="catdata">{esc(c.get("data",""))}</div>'
      f'<div class="catgap"><b>缺口/建议：</b>{esc(c.get("gap",""))}</div></div>')
def build_html(path):
    secs=[]
    secs.append(f'<header><h1>{esc(TITLE)}</h1><div class="sub">{esc(SUBTITLE)}</div><div class="method">{esc(METHOD)}</div></header>')
    stats=[("视频",len(VIDEOS))]
    if TEMPLATES: stats.append(("模版套路",len(TEMPLATES)))
    if PLINES: stats.append(("产品线",len(PLINES)))
    if CATS: stats.append(("类别",len(CATS)))
    secs.append('<div class="wrap">')
    secs.append('<div class="stats">'+"".join(f'<div class="stat"><div class="n">{n}</div><div class="l">{esc(l)}</div></div>' for l,n in stats)+'</div>')
    secs.append('<h2 class="sec">内容公式符号图例</h2>'+H_legend())
    if RF:
        secs.append('<h2 class="sec">跑量内容公式</h2>')
        secs.append(f'<div class="coref"><div class="big">通用公式</div><div class="formula">{H_chips(RF.get("chips",[]))}</div><div style="margin-top:8px;font-size:13.5px;color:#444">{esc(RF.get("core",""))}</div></div>')
        cols=[]
        if RF.get("sec15"): cols.append('<div><div class="sec-h">15秒 b-roll · 秒级框架</div>'+H_table(["时间","环节","画面/字幕","节奏"],RF["sec15"])+'</div>')
        if RF.get("sec6"): cols.append('<div><div class="sec-h">6秒 图文海报 · 框架</div>'+H_table(["位置","环节","内容"],RF["sec6"])+'</div>')
        if cols: secs.append('<div class="twocol">'+"".join(cols)+'</div>')
    if COMMON: secs.append('<h2 class="sec">共性规律 / 关键发现</h2><ul class="findings">'+"".join(f'<li>{esc(x)}</li>' for x in COMMON)+'</ul>')
    if TEMPLATES: secs.append('<h2 class="sec">维度① 模版套路（可复用）</h2>'+"".join(H_tpl(t) for t in TEMPLATES))
    if PLINES: secs.append('<h2 class="sec">维度② 产品线打法</h2>'+H_table(["产品线","包含视频","定位","核心卖点","价格利益","常用模版","打法要点"],[(p.get("line"),p.get("videos"),p.get("model"),p.get("points"),p.get("price"),p.get("tpl"),p.get("note")) for p in PLINES]))
    if LIBS:
        lib="".join(f'<div class="libcat"><div class="libk">{esc(k)}</div><div class="libv">'+"".join(f'<span class="libtag">{esc(it)}</span>' for it in items)+'</div></div>' for k,items in LIBS.items())
        secs.append('<h2 class="sec">可替换要素库</h2><div class="libwrap">'+lib+'</div>')
    if CATS: secs.append('<h2 class="sec">类别总结</h2>'+"".join(H_cat(c) for c in CATS))
    nav="".join(f'<a href="#v{v["no"]}">{v["no"]:02d} {esc(v.get("name",""))}</a>' for v in VIDEOS)
    secs.append('<h2 class="sec">逐条视频拆解</h2><div class="nav">'+nav+'</div>'+"".join(H_video(v) for v in VIDEOS))
    secs.append(f'<footer>{esc(TITLE)} · 真实抽帧版</footer></div>')
    doc=f'''<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"/><meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>{esc(TITLE)}</title><style>{CSS}</style></head><body>{"".join(secs)}</body></html>'''
    open(path,"w",encoding="utf-8").write(doc); return len(doc)

CSS=''':root{--red:#c00000;--ink:#1d1d1f;--mut:#6b6b6f;--line:#e6e6e6;--bg:#f5f6f8}
*{box-sizing:border-box}body{margin:0;font-family:-apple-system,"PingFang SC","Microsoft YaHei",Arial,sans-serif;color:var(--ink);background:var(--bg);line-height:1.6}
.wrap{max-width:1120px;margin:0 auto;padding:0 18px 80px}
header{background:linear-gradient(135deg,#c00000,#7a0000);color:#fff;padding:36px 24px;border-radius:0 0 18px 18px}
header h1{margin:0 0 6px;font-size:24px}header .sub{opacity:.92;font-size:14px}.method{margin-top:12px;font-size:12.5px;background:rgba(255,255,255,.14);padding:10px 14px;border-radius:10px}
h2.sec{font-size:21px;margin:40px 0 10px;padding-left:12px;border-left:5px solid var(--red)}
.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-top:22px}.stat{background:#fff;border:1px solid var(--line);border-radius:12px;padding:14px;text-align:center}.stat .n{font-size:21px;font-weight:800;color:var(--red)}.stat .l{font-size:12px;color:var(--mut)}
.legend{display:flex;flex-wrap:wrap;gap:8px}.chip{display:inline-block;padding:3px 9px;border-radius:13px;font-size:12.5px;font-weight:600;border:1px solid;white-space:nowrap}.plus{color:#aaa;font-weight:700;margin:0 2px}
.formula{display:flex;flex-wrap:wrap;align-items:center;gap:7px;background:#fafbfc;border:1px dashed #d8d8d8;border-radius:10px;padding:11px}
.coref{background:#fff;border:1px solid var(--line);border-radius:12px;padding:16px;margin-bottom:12px}.coref .big{font-size:15px;font-weight:700;margin-bottom:8px}
.ftab{width:100%;border-collapse:collapse;font-size:13px;background:#fff;border-radius:10px;overflow:hidden}.ftab th{background:#c00000;color:#fff;padding:7px 10px;text-align:left;font-size:12.5px}.ftab td{border:1px solid #eee;padding:7px 10px;vertical-align:top}.ftab td:first-child{white-space:nowrap;font-weight:700;color:#c00000;background:#fafafa}
.twocol{display:grid;grid-template-columns:1.4fr 1fr;gap:14px;align-items:start}
.findings{background:#fff;border:1px solid var(--line);border-radius:12px;padding:8px 26px}.findings li{margin:9px 0;font-size:14px}
.tcard{background:#fff;border:1px solid var(--line);border-radius:14px;padding:20px;margin:14px 0}.thead{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:8px}.tid{color:#fff;font-weight:800;border-radius:8px;padding:2px 10px}.tname{font-size:19px;font-weight:800}.tmeta{font-size:12.5px;color:var(--mut)}.trow{font-size:13.5px;margin:5px 0}
.sec-h{font-size:13px;font-weight:800;color:var(--red);margin:13px 0 7px;display:flex;align-items:center;gap:6px}.sec-h:before{content:"";width:6px;height:6px;background:var(--red);border-radius:50%}
table.shots{width:100%;border-collapse:collapse;font-size:13px}table.shots td{border:1px solid #eee;padding:5px 9px;vertical-align:top}table.shots td.t{white-space:nowrap;color:#c00000;font-weight:700;background:#fafafa;width:84px}table.shots td.tg{white-space:nowrap;color:#888;background:#fcfcfc;width:96px}table.tplsec td.t{width:120px}
.swap{margin-top:11px;background:#fff8e1;border-left:4px solid #ffb300;border-radius:8px;padding:10px 13px;font-size:13px}
.nav{display:flex;flex-wrap:wrap;gap:6px;margin:6px 0}.nav a{font-size:12px;color:#444;text-decoration:none;background:#fff;border:1px solid var(--line);padding:4px 9px;border-radius:8px}.nav a:hover{border-color:var(--red);color:var(--red)}
.vcard{display:grid;grid-template-columns:280px 1fr;gap:20px;background:#fff;border:1px solid var(--line);border-radius:14px;padding:18px;margin:16px 0}
.vleft img{width:100%;border-radius:10px;border:1px solid #eee}.vleft.nopic{color:#bbb;font-size:13px;display:flex;align-items:center;justify-content:center;background:#fafafa;border-radius:10px}.vcap{font-size:11px;color:var(--mut);text-align:center;margin-top:6px;word-break:break-all}
.vhead{display:flex;align-items:center;gap:8px;flex-wrap:wrap}.vno{background:var(--red);color:#fff;font-weight:800;border-radius:8px;padding:2px 9px;font-size:15px}.vname{font-size:18px;font-weight:800}.vtpl{color:#fff;font-size:11.5px;padding:2px 9px;border-radius:12px;font-weight:600}.vline{font-size:11.5px;background:#eef;border:1px solid #dde;color:#446;padding:2px 8px;border-radius:10px}.sib{font-size:11px;background:#e8f5e9;color:#1b5e20;border:1px solid #c8e6c9;padding:2px 8px;border-radius:10px}
.vtitle{font-size:13px;color:var(--mut);margin:6px 0}.badges{display:flex;flex-wrap:wrap;gap:7px;margin:4px 0}.mb{font-size:12px;background:#f0f1f4;border-radius:8px;padding:3px 9px;font-weight:600}.mb.perf{background:#fff3e0;color:#e65100}
.vfeat{font-size:13px;margin:5px 0}.kv{display:flex;flex-wrap:wrap;gap:14px;margin-top:10px;font-size:13px;background:#f7f8fa;border-radius:8px;padding:8px 12px}
.creative{border:1px solid #eee;border-radius:10px;overflow:hidden}.crow{display:grid;grid-template-columns:120px 1fr}.crow .ck{background:#f7f7f9;font-weight:700;font-size:12.5px;padding:7px 10px;border-bottom:1px solid #eee}.crow .cv{padding:7px 10px;font-size:13px;border-bottom:1px solid #eee}
.cclabel{background:#c00000;color:#fff;font-weight:700;font-size:12.5px;padding:6px 10px;text-align:center}.cgrid{display:grid;grid-template-columns:repeat(3,1fr)}.cc{border-right:1px solid #eee;border-bottom:1px solid #eee;padding:7px 9px}.cc .cck{font-size:11.5px;color:#999;font-weight:700}.cc .ccv{font-size:12.5px}.cc.dim .ccv{color:#bbb}
.insight{margin-top:12px;background:#fff8e1;border-left:4px solid #ffb300;border-radius:8px;padding:10px 13px;font-size:13px}
.catcard{background:#fff;border:1px solid var(--line);border-radius:14px;padding:20px;margin:14px 0}.cathead{display:flex;align-items:baseline;gap:12px;flex-wrap:wrap}.catname{font-size:20px;font-weight:800}.catmeta{font-size:12.5px;color:var(--mut)}.catstd{font-size:13px;background:#fafbfc;border-radius:8px;padding:9px 12px;margin-top:8px}.catcrea{display:grid;grid-template-columns:1fr 1fr;gap:6px}.catrow{display:flex;gap:8px;font-size:13px;padding:5px 0;border-bottom:1px dashed #eee}.catk{font-weight:700;color:#555;min-width:78px}.catdata{font-size:13.5px;background:#f1f8ff;border-left:4px solid #1565c0;border-radius:8px;padding:10px 13px}.catgap{margin-top:10px;font-size:13px;background:#fdecea;border-left:4px solid #c62828;border-radius:8px;padding:10px 13px}
.libwrap{background:#fff;border:1px solid var(--line);border-radius:12px;padding:6px 20px}.libcat{display:grid;grid-template-columns:160px 1fr;gap:10px;border-bottom:1px solid #eee;padding:9px 0}.libk{font-weight:700;color:#c00000;font-size:13px}.libv{display:flex;flex-wrap:wrap;gap:6px}.libtag{font-size:12.5px;background:#fff;border:1px solid #e0e0e0;border-radius:7px;padding:3px 9px}
footer{text-align:center;color:var(--mut);font-size:12px;margin-top:40px}
@media(max-width:820px){.vcard{grid-template-columns:1fr}.stats{grid-template-columns:repeat(2,1fr)}.twocol,.catcrea{grid-template-columns:1fr}.cgrid{grid-template-columns:repeat(2,1fr)}.libcat{grid-template-columns:1fr}}'''

# ================= Excel (优化版) =================
def build_excel(path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    FONT="Arial"
    thin=Side(style="thin",color="D0D0D0")
    BD=Border(left=thin,right=thin,top=thin,bottom=thin)
    RED="C8102E"; DARK="#1A1A1A"
    HF=PatternFill("solid",fgColor=RED)
    HFON=Font(name=FONT,bold=True,color="FFFFFF",size=10)
    WRAP=Alignment(wrap_text=True,vertical="top")
    WC=Alignment(wrap_text=True,vertical="center",horizontal="center")
    def hx(c): return c.lstrip("#")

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
        f = fill or HF; fn = font or HFON
        for c in range(1, n + 1):
            sc(ws, row, c, None, font=fn, fill=f, align=WC, bdr=BD)

    def set_cols(ws, widths):
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    # Per-template color scheme
    TPL_STYLE = {
        "T1": {"fill": "FFEBEE", "font": "C62828", "name": "利益前置·促销导购型"},
        "T2": {"fill": "F3E5F5", "font": "6A1B9A", "name": "工艺美学·旗舰种草型"},
        "T3": {"fill": "FCE4EC", "font": "AD1457", "name": "情感场景·生活共鸣型"},
        "T4": {"fill": "E3F2FD", "font": "1565C0", "name": "图文海报·极简大促型"},
    }

    wb = Workbook()

    # ==================== Sheet 1: 分析概览 ====================
    ws = wb.active
    ws.title = "分析概览"
    ws.sheet_properties.tabColor = RED
    unmerge_all(ws)
    set_cols(ws, [24, 28, 28, 24, 18, 18, 24])

    # Title block
    sc(ws, 1, 1, TITLE, Font(name=FONT, bold=True, size=16, color=RED), align=Alignment(vertical="center"))
    ws.merge_cells("A1:G1"); ws.row_dimensions[1].height = 34
    sc(ws, 2, 1, SUBTITLE or METHOD, Font(name=FONT, italic=True, size=9, color="888888"), align=WRAP)
    ws.merge_cells("A2:G2"); ws.row_dimensions[2].height = 36

    # Stat cards (row 4-5)
    r = 4
    stats = [("分析视频", len(VIDEOS)), ("模版套路", len(TEMPLATES)), ("产品线", len(PLINES)), ("共性发现", len(COMMON))]
    ncols = 7
    span = ncols // len(stats)  # roughly 1-2 cols per stat
    for i, (label, val) in enumerate(stats):
        c0 = 1 + i * 2
        c1 = min(c0 + 1, ncols)
        fill_label = PatternFill("solid", fgColor="F5F5F5")
        sc(ws, r, c0, label, Font(name=FONT, size=9, color="888888"), fill=fill_label, align=WC, bdr=BD)
        sc(ws, r + 1, c0, val, Font(name=FONT, bold=True, size=24, color=RED), align=WC, bdr=BD)
        if c1 > c0:
            ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
            ws.merge_cells(start_row=r + 1, start_column=c0, end_row=r + 1, end_column=c1)
        sc(ws, r, c1, None, fill=fill_label, bdr=BD)
        sc(ws, r + 1, c1, None, bdr=BD)
    ws.row_dimensions[r].height = 22; ws.row_dimensions[r + 1].height = 36

    r = 7
    # 共性规律
    if COMMON:
        sc(ws, r, 1, "共性规律 / 关键发现", Font(name=FONT, bold=True, size=13, color=RED),
           fill=PatternFill("solid", fgColor="FFF5F5"), align=Alignment(vertical="center"))
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        for c in range(1, ncols + 1):
            sc(ws, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF5F5"))
        ws.row_dimensions[r].height = 26; r += 1
        for i, finding in enumerate(COMMON, 1):
            sc(ws, r, 1, f"#{i}", Font(name=FONT, bold=True, size=10, color=RED),
               fill=PatternFill("solid", fgColor="FFF3E0"), align=WC, bdr=BD)
            sc(ws, r, 2, finding, Font(name=FONT, size=10), align=WRAP, bdr=BD)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=ncols)
            for c in range(1, ncols + 1):
                sc(ws, r, c, None, bdr=BD)
            ws.row_dimensions[r].height = max(28, 14 * (len(finding) // 60 + 1)); r += 1
        r += 1

    # 跑量公式摘要
    if RF:
        sc(ws, r, 1, "跑量内容公式", Font(name=FONT, bold=True, size=13, color=RED),
           fill=PatternFill("solid", fgColor="FFF5F5"), align=Alignment(vertical="center"))
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        for c in range(1, ncols + 1):
            sc(ws, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF5F5"))
        ws.row_dimensions[r].height = 26; r += 1
        sc(ws, r, 1, "通用公式", Font(name=FONT, bold=True, size=10), align=WRAP, bdr=BD)
        sc(ws, r, 2, RF.get("core", ""), Font(name=FONT, size=10), align=WRAP, bdr=BD)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=ncols)
        ws.row_dimensions[r].height = 32; r += 1
        if RF.get("sec15"):
            sc(ws, r, 1, "15s b-roll 框架", Font(name=FONT, bold=True, size=10), align=WRAP, bdr=BD)
            sec15_text = "  →  ".join(f'{a} {b}:{c}' for a, b, c, d in RF["sec15"])
            sc(ws, r, 2, sec15_text, Font(name=FONT, size=10), align=WRAP, bdr=BD)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=ncols)
            ws.row_dimensions[r].height = 32; r += 1
        if RF.get("sec6"):
            sc(ws, r, 1, "6s 海报框架", Font(name=FONT, bold=True, size=10), align=WRAP, bdr=BD)
            sec6_text = "  →  ".join(f'{a}:{c}' for a, b, c in RF["sec6"])
            sc(ws, r, 2, sec6_text, Font(name=FONT, size=10), align=WRAP, bdr=BD)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=ncols)
            ws.row_dimensions[r].height = 32; r += 1
        r += 1

    # 内容公式图例
    sc(ws, r, 1, "内容公式符号图例", Font(name=FONT, bold=True, size=13, color=RED),
       fill=PatternFill("solid", fgColor="FFF5F5"), align=Alignment(vertical="center"))
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
    for c in range(1, ncols + 1):
        sc(ws, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF5F5"))
    ws.row_dimensions[r].height = 26; r += 1
    for k, v in ELEM.items():
        sc(ws, r, 1, v[2], Font(name=FONT, bold=True, color=hx(v[0]), size=10),
           fill=PatternFill("solid", fgColor=hx(v[1])), align=WC, bdr=BD)
        sc(ws, r, 2, k, Font(name=FONT, size=9, color="999999"), align=Alignment(vertical="center"), bdr=BD)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=ncols)
        ws.row_dimensions[r].height = 22; r += 1

    # ==================== Sheet 2: 逐条拆解 ====================
    ws2 = wb.create_sheet("逐条拆解")
    ws2.sheet_properties.tabColor = RED
    unmerge_all(ws2)
    heads2 = ["序号", "视频/产品", "产品线", "时长", "分辨率", "套路",
              "视频特点", "背景/风格", "镜头/字幕序列", "内容公式",
              "核心卖点", "价格利益", "CTA", "变体/备注"]
    w2 = [5, 16, 14, 7, 11, 18, 26, 18, 38, 36, 18, 18, 14, 18]
    set_cols(ws2, w2)
    ncols2 = len(heads2)
    for i, h in enumerate(heads2, 1):
        sc(ws2, 1, i, h.replace("/", "\n"))
    hd(ws2, 1, ncols2)
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(ncols2)}{1}"

    r = 2
    for v in VIDEOS:
        tid = v.get("tpl", "")
        tpl_name = TPL.get(tid, "") if tid else v.get("cat", "")
        tpl_display = f"{tid} {tpl_name}" if tid else tpl_name
        shots = ""
        if v.get("shots"):
            shots = "  |  ".join(
                f'〔{a}{"·" + b if b else ""}〕{c}'
                for a, b, c in map(norm_shot, v["shots"])
            )
        vals = [
            v["no"], v.get("name", ""), v.get("line", ""), v.get("dur", ""),
            v.get("res", ""), tpl_display, v.get("feat", ""), v.get("bg", ""),
            shots, ftext(v.get("formula", [])),
            v.get("points", ""), v.get("price", ""), v.get("cta", ""),
            v.get("sibling", "")
        ]
        ts = TPL_STYLE.get(tid, {})
        tpl_fill = PatternFill("solid", fgColor=ts.get("fill", "FFFFFF")) if ts else None
        for c, val in enumerate(vals, 1):
            cell_font = Font(name=FONT, size=10, bold=(c == 6 and bool(tid)),
                             color=ts.get("font", "000000") if c == 6 and ts else "000000")
            sc(ws2, r, c, val, font=cell_font, align=WRAP, bdr=BD,
               fill=tpl_fill if c == 6 and tpl_fill else None)
        sc(ws2, r, 1, v["no"], font=Font(name=FONT, size=10), align=WC, bdr=BD)
        ws2.row_dimensions[r].height = 100
        r += 1

    # ==================== Sheet 3: 创意元素拆解 ====================
    if any(v.get("creative") for v in VIDEOS):
        ws3 = wb.create_sheet("创意元素拆解")
        ws3.sheet_properties.tabColor = "FF6F00"
        unmerge_all(ws3)
        sc(ws3, 1, 1, "序号"); sc(ws3, 1, 2, "视频")
        sc(ws3, 1, 3, "在什么场景拍"); sc(ws3, 1, 4, "用什么形式呈现")
        sc(ws3, 1, 5, "宣传什么卖点（6维）")
        ws3.merge_cells("E1:J1")
        for i, s in enumerate(CRE6):
            sc(ws3, 2, 5 + i, s)
        for c in (1, 2, 3, 4):
            ws3.merge_cells(start_row=1, start_column=c, end_row=2, end_column=c)
        w3 = [5, 16, 26, 22, 16, 16, 16, 18, 18, 22]
        set_cols(ws3, w3)
        hd(ws3, 1, 10); hd(ws3, 2, 10)
        ws3.freeze_panes = "A3"
        r = 3
        for v in VIDEOS:
            cr = v.get("creative", {})
            vals = [v["no"], v.get("name", ""), cr.get("在什么场景拍", ""),
                    cr.get("用什么形式呈现", "")] + [cr.get(k, "") for k in CRE6]
            for c, val in enumerate(vals, 1):
                is_dim = str(val) in ("暂未识别", "无", "") and c >= 5
                fn = Font(name=FONT, size=9 if is_dim else 10, color="999999" if is_dim else "000000")
                sc(ws3, r, c, val, font=fn, align=WRAP, bdr=BD)
            sc(ws3, r, 1, v["no"], font=Font(name=FONT, size=10), align=WC, bdr=BD)
            ws3.row_dimensions[r].height = 72
            r += 1

    # ==================== Sheet 4: 四大模版套路 (color-coded) ====================
    if TEMPLATES:
        ws4 = wb.create_sheet("四大模版套路")
        ws4.sheet_properties.tabColor = "8E44AD"
        unmerge_all(ws4)
        heads4 = ["套路", "名称", "代表视频", "适用场景", "核心特征",
                  "内容公式", "秒级分镜框架", "批量替换产出"]
        w4 = [8, 22, 20, 28, 38, 40, 46, 38]
        set_cols(ws4, w4)
        ncols4 = len(heads4)
        for i, h in enumerate(heads4, 1):
            sc(ws4, 1, i, h)
        hd(ws4, 1, ncols4)
        ws4.freeze_panes = "A2"

        r = 2
        for t in TEMPLATES:
            tid = t["id"]
            ts = TPL_STYLE.get(tid, {})
            row_fill = PatternFill("solid", fgColor=ts.get("fill", "FFFFFF"))
            row_font_color = ts.get("font", "000000")
            row_font = Font(name=FONT, size=10, color=row_font_color)
            row_font_bold = Font(name=FONT, size=10, color=row_font_color, bold=True)

            sec = "\n".join(f"{a}：{b}" for a, b in t.get("sec", []))
            vals = [
                tid, t["name"],
                f'{t.get("count", "")}\n{t.get("videos", "")}',
                t.get("when", ""), t.get("feature", ""),
                ftext(t.get("formula", [])), sec, t.get("swap", "")
            ]
            for c, val in enumerate(vals, 1):
                fn = row_font_bold if c <= 2 else row_font
                sc(ws4, r, c, val, font=fn, align=WRAP, bdr=BD, fill=row_fill)
            ws4.row_dimensions[r].height = 170
            r += 1

    # ==================== Sheet 5: 双维度-产品线 ====================
    if PLINES:
        ws5 = wb.create_sheet("双维度-产品线")
        ws5.sheet_properties.tabColor = "1565C0"
        unmerge_all(ws5)
        heads5 = ["产品线", "包含视频", "定位", "核心卖点", "价格利益",
                  "常用模版", "打法要点", "数据洞察"]
        w5 = [16, 24, 14, 30, 26, 20, 38, 30]
        set_cols(ws5, w5)
        ncols5 = len(heads5)
        for i, h in enumerate(heads5, 1):
            sc(ws5, 1, i, h)
        hd(ws5, 1, ncols5)
        ws5.freeze_panes = "A2"

        r = 2
        for p in PLINES:
            vals = [
                p.get("line"), p.get("videos"), p.get("model"),
                p.get("points"), p.get("price"), p.get("tpl"),
                p.get("note"), p.get("insight", "")
            ]
            for c, val in enumerate(vals, 1):
                sc(ws5, r, c, val, font=Font(name=FONT, size=10),
                   align=WRAP, bdr=BD)
            ws5.row_dimensions[r].height = 90
            r += 1

    # ==================== Sheet 6: 可替换要素库 ====================
    if LIBS:
        ws6 = wb.create_sheet("可替换要素库")
        ws6.sheet_properties.tabColor = "2E7D32"
        unmerge_all(ws6)
        ws6.column_dimensions['A'].width = 20
        for col in "BCDEFGHI":
            ws6.column_dimensions[col].width = 24

        r = 1
        for cat, items in LIBS.items():
            sc(ws6, r, 1, cat, font=HFON, fill=HF, align=WC, bdr=BD)
            ws6.merge_cells(start_row=r, start_column=1, end_row=r + (len(items) - 1) // 8, end_column=1)
            for j, it in enumerate(items):
                rr = r + j // 8
                cc = 2 + (j % 8)
                sc(ws6, rr, cc, f"[{it}]", Font(name=FONT, size=10),
                   align=WRAP, bdr=BD,
                   fill=PatternFill("solid", fgColor="FAFAFA"))
            r += max(1, (len(items) + 7) // 8)

    # ==================== Sheet 7: 跑量公式速查卡 (NEW) ====================
    if RF:
        ws7 = wb.create_sheet("跑量公式速查卡")
        ws7.sheet_properties.tabColor = "E65100"
        unmerge_all(ws7)
        set_cols(ws7, [18, 50, 50, 18])

        r = 1
        sc(ws7, r, 1, "跑量公式速查卡", Font(name=FONT, bold=True, size=16, color=RED),
           align=Alignment(vertical="center"))
        ws7.merge_cells("A1:D1"); ws7.row_dimensions[1].height = 34

        r = 3
        # Core formula
        sc(ws7, r, 1, "通用公式", Font(name=FONT, bold=True, size=12, color=RED),
           fill=PatternFill("solid", fgColor="FFF5F5"), align=WC, bdr=BD)
        sc(ws7, r, 2, RF.get("core", ""), Font(name=FONT, size=11), align=WRAP, bdr=BD)
        ws7.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        ws7.row_dimensions[r].height = 40; r += 1

        # Formula chips
        sc(ws7, r, 1, "元素拆解", Font(name=FONT, bold=True, size=10, color="666666"),
           fill=PatternFill("solid", fgColor="F5F5F5"), align=WC, bdr=BD)
        chip_text = "  →  ".join(f"[{t}] {x}" for t, x in RF.get("chips", []))
        sc(ws7, r, 2, chip_text, Font(name=FONT, size=10), align=WRAP, bdr=BD)
        ws7.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        ws7.row_dimensions[r].height = 28; r += 2

        # 15s framework
        if RF.get("sec15"):
            sc(ws7, r, 1, "15s b-roll 秒级框架", Font(name=FONT, bold=True, size=13, color=RED),
               fill=PatternFill("solid", fgColor="FFF5F5"), align=Alignment(vertical="center"))
            ws7.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
            for c in range(1, 5):
                sc(ws7, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF5F5"))
            ws7.row_dimensions[r].height = 26; r += 1

            sec15_heads = ["时间", "环节", "画面/字幕", "节奏"]
            for i, h in enumerate(sec15_heads, 1):
                sc(ws7, r, i, h)
            hd(ws7, r, 4, fill=PatternFill("solid", fgColor="E65100"),
               font=Font(name=FONT, bold=True, color="FFFFFF", size=10))
            r += 1
            for row_data in RF["sec15"]:
                for c, val in enumerate(row_data, 1):
                    fn = Font(name=FONT, size=10, bold=(c == 1), color=RED if c == 1 else "000000")
                    fl = PatternFill("solid", fgColor="FFF8E1") if c == 1 else None
                    sc(ws7, r, c, val, font=fn, align=WRAP, bdr=BD, fill=fl)
                ws7.row_dimensions[r].height = 30
                r += 1
            r += 1

        # 6s framework
        if RF.get("sec6"):
            sc(ws7, r, 1, "6s 图文海报框架", Font(name=FONT, bold=True, size=13, color=RED),
               fill=PatternFill("solid", fgColor="FFF5F5"), align=Alignment(vertical="center"))
            ws7.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
            for c in range(1, 5):
                sc(ws7, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF5F5"))
            ws7.row_dimensions[r].height = 26; r += 1

            sec6_heads = ["位置", "环节", "内容", ""]
            for i, h in enumerate(sec6_heads, 1):
                if h:
                    sc(ws7, r, i, h)
            ws7.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
            hd(ws7, r, 3, fill=PatternFill("solid", fgColor="1565C0"),
               font=Font(name=FONT, bold=True, color="FFFFFF", size=10))
            sc(ws7, r, 4, None, bdr=BD, fill=PatternFill("solid", fgColor="1565C0"))
            r += 1
            for row_data in RF["sec6"]:
                for c, val in enumerate(row_data, 1):
                    fn = Font(name=FONT, size=10, bold=(c == 1))
                    fl = PatternFill("solid", fgColor="E3F2FD") if c == 1 else None
                    sc(ws7, r, c, val, font=fn, align=WRAP, bdr=BD, fill=fl)
                if len(row_data) == 3:
                    ws7.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
                    sc(ws7, r, 4, None, bdr=BD)
                ws7.row_dimensions[r].height = 30
                r += 1

    # ==================== Sheet 8: 双产线秒级框架 (NEW) ====================
    if RF and RF.get("sec15"):
        ws8 = wb.create_sheet("双产线秒级框架")
        ws8.sheet_properties.tabColor = "6A1B9A"
        unmerge_all(ws8)
        set_cols(ws8, [12, 14, 38, 38, 16])

        r = 1
        sc(ws8, r, 1, "双产线秒级框架对照", Font(name=FONT, bold=True, size=16, color="6A1B9A"),
           align=Alignment(vertical="center"))
        ws8.merge_cells("A1:E1"); ws8.row_dimensions[1].height = 34
        sc(ws8, 2, 1, "15s b-roll vs 6s 海报 双产线并行框架，适配不同投放场景",
           Font(name=FONT, italic=True, size=9, color="888888"), align=WRAP)
        ws8.merge_cells("A2:E2"); ws8.row_dimensions[2].height = 28

        r = 4
        sc(ws8, r, 1, "15s b-roll 剪辑线", Font(name=FONT, bold=True, size=13, color="E65100"),
           fill=PatternFill("solid", fgColor="FFF3E0"), align=Alignment(vertical="center"))
        ws8.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        for c in range(1, 6):
            sc(ws8, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF3E0"))
        ws8.row_dimensions[r].height = 26; r += 1

        broll_heads = ["时间", "环节", "画面描述", "字幕文案", "节奏/转场"]
        for i, h in enumerate(broll_heads, 1):
            sc(ws8, r, i, h)
        hd(ws8, r, 5, fill=PatternFill("solid", fgColor="E65100"),
           font=Font(name=FONT, bold=True, color="FFFFFF", size=10))
        r += 1
        for row_data in RF["sec15"]:
            for c, val in enumerate(row_data, 1):
                fn = Font(name=FONT, size=10, bold=(c <= 2))
                fl = PatternFill("solid", fgColor="FFF8E1") if c == 1 else (
                    PatternFill("solid", fgColor="FFF3E0") if c == 2 else None)
                sc(ws8, r, c, val, font=fn, align=WRAP, bdr=BD, fill=fl)
            ws8.row_dimensions[r].height = 34
            r += 1
        r += 1

        if RF.get("sec6"):
            sc(ws8, r, 1, "6s 海报图文线", Font(name=FONT, bold=True, size=13, color="1565C0"),
               fill=PatternFill("solid", fgColor="E3F2FD"), align=Alignment(vertical="center"))
            ws8.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
            for c in range(1, 6):
                sc(ws8, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="E3F2FD"))
            ws8.row_dimensions[r].height = 26; r += 1

            poster_heads = ["位置", "环节", "画面描述", "字幕/价格", "节奏"]
            for i, h in enumerate(poster_heads, 1):
                sc(ws8, r, i, h)
            hd(ws8, r, 5, fill=PatternFill("solid", fgColor="1565C0"),
               font=Font(name=FONT, bold=True, color="FFFFFF", size=10))
            r += 1
            for row_data in RF["sec6"]:
                for c, val in enumerate((list(row_data) + ["", ""])[:5], 1):
                    fn = Font(name=FONT, size=10, bold=(c <= 2))
                    fl = PatternFill("solid", fgColor="E3F2FD") if c == 1 else None
                    sc(ws8, r, c, val, font=fn, align=WRAP, bdr=BD, fill=fl)
                ws8.row_dimensions[r].height = 34
                r += 1

        # Production SOP footer
        r += 1
        sc(ws8, r, 1, "批量生产 SOP", Font(name=FONT, bold=True, size=13, color=RED),
           fill=PatternFill("solid", fgColor="FFF5F5"), align=Alignment(vertical="center"))
        ws8.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        for c in range(1, 6):
            sc(ws8, r, c, None, bdr=BD, fill=PatternFill("solid", fgColor="FFF5F5"))
        ws8.row_dimensions[r].height = 26; r += 1

        sop_steps = [
            "1. 定目标×机型 → 锁套路与产品线",
            "2. 定母版脚本（钩子→卖点→价格→CTA）",
            "3. 按镜头库备 b-roll 模块",
            "4. 母版字幕不变，换 b-roll/背景/配色 → 出 N 条变体",
            "5. 海报型仅换图+价格即可全线一批",
            "6. 按「机型-套路-序号」命名归档",
        ]
        for step in sop_steps:
            sc(ws8, r, 1, step, Font(name=FONT, size=10), align=WRAP, bdr=BD)
            ws8.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
            ws8.row_dimensions[r].height = 24
            r += 1

    wb.save(path)

# ================= DOCX (模版手册) =================
def build_docx(path):
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    RED=RGBColor(0xC0,0,0); DARK=RGBColor(0x22,0x22,0x22); GREY=RGBColor(0x66,0x66,0x66); EA="PingFang SC"; LAT="Arial"
    doc=Document(); st=doc.styles["Normal"]; st.font.name=LAT; st.font.size=Pt(10.5); st.element.rPr.rFonts.set(qn('w:eastAsia'),EA)
    def sf(run,size=10.5,bold=False,color=DARK):
        run.font.name=LAT; run.font.size=Pt(size); run.font.bold=bold; run.font.color.rgb=color
        run._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),EA)
    def shade(cell,h):
        tcPr=cell._tc.get_or_add_tcPr(); s=OxmlElement('w:shd'); s.set(qn('w:val'),'clear'); s.set(qn('w:fill'),h); tcPr.append(s)
    def ct(cell,text,size=9.5,bold=False,color=DARK):
        cell.text=""; p=cell.paragraphs[0]; p.paragraph_format.space_after=Pt(1)
        for i,ln in enumerate(str(text).split("\n")):
            if i>0: p=cell.add_paragraph()
            sf(p.add_run(ln),size,bold,color)
    def H1(t):
        p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(14); p.paragraph_format.space_after=Pt(6); sf(p.add_run(t),16,True,RED)
        pPr=p._p.get_or_add_pPr(); pb=OxmlElement('w:pBdr'); bo=OxmlElement('w:bottom')
        bo.set(qn('w:val'),'single'); bo.set(qn('w:sz'),'12'); bo.set(qn('w:space'),'4'); bo.set(qn('w:color'),'C00000'); pb.append(bo)
        ref=pPr.find(qn('w:pStyle'));
        if ref is not None: ref.addnext(pb)
        else: pPr.insert(0,pb)
    def H2(t,color=RED):
        p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(10); p.paragraph_format.space_after=Pt(3); sf(p.add_run(t),13,True,color)
    def para(t,size=10.5,bold=False,color=DARK,after=4):
        p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(after); sf(p.add_run(t),size,bold,color)
    def kv(l,v,size=10):
        p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(2); sf(p.add_run(l),size,True,RGBColor(0x40,0x40,0x40)); sf(p.add_run(v),size,False,DARK)
    def numbered(t):
        p=doc.add_paragraph(style="List Number"); p.paragraph_format.space_after=Pt(2); sf(p.add_run(t),10.5)
    def bullet(t):
        p=doc.add_paragraph(style="List Bullet"); p.paragraph_format.space_after=Pt(2); sf(p.add_run(t),10)
    def table(headers,rows,widths):
        t=doc.add_table(rows=1,cols=len(headers)); t.style="Table Grid"
        for i,h in enumerate(headers): ct(t.rows[0].cells[i],h,9.5,True,RGBColor(0xFF,0xFF,0xFF)); shade(t.rows[0].cells[i],"C00000")
        for row in rows:
            cs=t.add_row().cells
            for i,val in enumerate(row): ct(cs[i],val,9.5)
        for i,wd in enumerate(widths):
            for row in t.rows: row.cells[i].width=Inches(wd)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(36); sf(p.add_run(TITLE),24,True,RED)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; sf(p.add_run("可复用模版手册"),20,True,DARK)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; sf(p.add_run(SUBTITLE),11,False,GREY)
    H1("一、概述与使用方法"); para(METHOD,after=6)
    para("怎么用（4 步批量产出一批）：",bold=True,after=2)
    for s in ["选套路：按投放目标选 1 个套路。","选产品：确认机型卖点/价格/常用模版。","套脚本：复制对应套路的秒级分镜框架。","换要素：从要素库替换字幕/卖点/镜头/背景/音乐，同脚本换 b-roll 出多条变体。"]: numbered(s)
    if RF:
        H1("二、跑量内容公式"); H2("通用公式"); para(RF.get("core",""),bold=True,color=RGBColor(0x80,0,0),after=8)
        if RF.get("sec15"): H2("15 秒 b-roll · 秒级分镜框架"); table(["时间","环节","画面/字幕","节奏"],RF["sec15"],[0.8,1.0,4.6,1.0]); doc.add_paragraph()
        if RF.get("sec6"): H2("6 秒 图文海报 · 框架"); table(["位置","环节","内容"],RF["sec6"],[1.2,1.2,5.0])
    if COMMON:
        H1("三、共性规律");
        for c in COMMON: bullet(c)
    if TEMPLATES:
        H1("四、模版套路（可复用）")
        for t in TEMPLATES:
            H2(f'【{t["id"]}】{t["name"]}',RGBColor(*[int(t["color"][i:i+2],16) for i in (1,3,5)]))
            kv("代表视频： ",f'{t.get("count","")}｜{t.get("videos","")}'); kv("适用场景： ",t.get("when","")); kv("核心特征： ",t.get("feature",""))
            kv("内容公式： ","  +  ".join(x for _,x in t.get("formula",[])))
            para("秒级分镜脚本框架：",bold=True,size=10,after=2); table(["时间/位置","拍什么 + 写什么字幕"],t.get("sec",[]),[1.5,6.0])
            p=doc.add_paragraph(); sf(p.add_run("批量替换产出： "),10,True,RGBColor(0xE6,0x51,0x00)); sf(p.add_run(t.get("swap","")),10); doc.add_paragraph()
    if PLINES:
        H1("五、产品线打法"); table(["产品线","定位","核心卖点","价格利益","常用模版","打法要点"],[(p.get("line"),p.get("model"),p.get("points"),p.get("price"),p.get("tpl"),p.get("note")) for p in PLINES],[1.3,1.0,1.8,1.5,1.0,1.8])
    if LIBS:
        H1("六、可替换要素库")
        for cat,items in LIBS.items():
            p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(2); sf(p.add_run(f"▎{cat}"),11,True,RED)
            p2=doc.add_paragraph(); sf(p2.add_run("　".join(f"［{it}］" for it in items)),10)
    H1("七、批量生产 SOP")
    for s in ["定目标×机型→锁套路与产品线。","定母版脚本(钩子→卖点→价格→CTA)。","按镜头库备该机型 b-roll 模块。","母版字幕不变，换 b-roll/背景/配色出 N 条变体。","按产品线替换到手价/优惠/期数；海报型换图+价格即可全线一批。","统一 CTA 与视觉锤收尾。","按『机型-套路-序号』命名归档，便于复用与多版测试。"]: numbered(s)
    doc.save(path)
    # 修复 python-docx 默认 settings.xml 缺 zoom percent
    import zipfile, shutil, re
    tmp=path+".tmp"
    with zipfile.ZipFile(path,'r') as zi, zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for it in zi.namelist():
            d=zi.read(it)
            if it=="word/settings.xml":
                s=d.decode('utf-8'); s=re.sub(r'<w:zoom(?![^>]*w:percent)([^>]*)/>',r'<w:zoom\1 w:percent="100"/>',s); d=s.encode('utf-8')
            zo.writestr(it,d)
    shutil.move(tmp,path)

# ================= run =================
hp=os.path.join(OUT_DIR,"视频内容拆解_报告.html"); n=build_html(hp); print("HTML:",hp,n//1024,"KB")
xp=os.path.join(OUT_DIR,"视频内容拆解_拆解表.xlsx"); build_excel(xp); print("XLSX:",xp)
if TEMPLATES:
    dp=os.path.join(OUT_DIR,"可复用模版手册.docx"); build_docx(dp); print("DOCX:",dp)
else:
    print("DOCX: 跳过(spec 无 TEMPLATES)")
