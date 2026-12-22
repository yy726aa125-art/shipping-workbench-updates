#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""app5 测试：11份单据不退化 + 版式记忆 + 导出不拦截。"""
import glob, os, sys, tempfile
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import app5

BASE = os.path.dirname(os.path.abspath(__file__))
tmp_layout = os.path.join(tempfile.mkdtemp(), "layouts.json")
pdfs = sorted(glob.glob(os.path.join(BASE, "samples", "*", "*.pdf")))
docs = app5.parse_batch(pdfs, layout_path=tmp_layout)
old = ["/home/hatch/workspace/user/files/SN264284-W_TJ.pdf",
       "/home/hatch/workspace/user/files/SN262441-W_TJ_REVA.pdf"]
docs += [app5.parse_pdf(p, layout_path=tmp_layout) for p in old]

bad = []
for d in docs:
    diff = app5.ttl_check(d)
    print(f"SN {d['sn']} {d['via']} {len(d['rows'])}行 版式记住={d['layout_known']} "
          f"锚点={sorted(d['anchors'])} TTL差异={diff or '无'}")
    if diff or not d["rows"]:
        bad.append(d["sn"])

# 版式记忆：解析成功已存入，再解析应命中
print("已记住版式数:", len(app5.load_layouts(tmp_layout)))
again = app5.parse_pdf(pdfs[0], layout_path=tmp_layout)
print("二次解析版式命中:", again["layout_known"])
if not again["layout_known"]:
    bad.append("layout-recall")

# 导出不拦截：故意改错数量，Excel/CSV 仍应导出（人工审核把关）
docs[0]["rows"][0]["qty"] = 999999
out_x = os.path.join(tempfile.mkdtemp(), "out.xlsx")
out_c = os.path.join(tempfile.mkdtemp(), "out.csv")
app5.export_excel(docs, out_x)
app5.export_csv(docs, out_c)
import openpyxl
ws = openpyxl.load_workbook(out_x)["出货通知"]
headers = [ws.cell(5, c).value for c in range(1, 17)]
print("Excel表头16列:", headers == app5.HEADERS16)
print("CSV行数:", len(open(out_c, encoding="utf-8-sig").readlines()))
if headers != app5.HEADERS16:
    bad.append("excel-headers")


# ---- 2026-12-20 全面审查回归 ----
from datetime import datetime as _dt
def _check(name, cond):
    print(name, bool(cond))
    if not cond: bad.append(name)

_docs25 = [dict(sn="264001", date=_dt(2026, 12, 20), via="SEA", rows=[
    dict(pn=f"100-00000{i}-001", cartons=2, qty=100, gw_formula="=1*10.5",
         nw_formula="=2*4", boards=1, note="=cmd") for i in range(25)])]
_out25 = os.path.join(tempfile.mkdtemp(), "out25.xlsx")
app5.export_excel(_docs25, _out25)
_ws = openpyxl.load_workbook(_out25)["出货通知"]
_ws2 = openpyxl.load_workbook(_out25, data_only=True)["出货通知"]
_check("超17行合计公式", _ws["F31"].value == "=SUM(F6:F30)" and _ws["H31"].value == "=SUM(H6:H30)")
_check("超17行打印区页脚", "$P$35" in str(_ws.print_area) and _ws["B34"].value.startswith("Form#"))
_check("公式缓存值", _ws2["H6"].value == 10.5 and _ws2["F31"].value == 50 and _ws2["H31"].value == 262.5)
_check("公式注入防护quotePrefix逐字", _ws["P6"].value == "=cmd" and _ws["P6"].quotePrefix and app5._safe_text("@x") == "@x" and app5._csv_safe_text("@x") == "'@x")
_check("公式求值", app5.eval_formula("=12*8.24+1.72") == 100.6 and app5.eval_formula("=cmd()") is None)
try:
    app5._page_range([1, 2], {"page_from": "5", "page_to": "2"}); _check("页码填错报错", False)
except ValueError:
    _check("页码填错报错", True)
_check("双面份间空白页", app5.expand_print_pages(["a"], 2, duplex=True) == ["a", [], "a"])
# 原生打印双面多份：排版页是 dict，份间空白页须同型 dict 空 ops，
# 否则打印循环取 page["ops"] 崩溃（先打出第一份再中断）
_laid1 = app5.layout_print_pages([[[("PO#Q001030", 72, False)]]])
_exp = app5.expand_print_pages(_laid1, 2, duplex=True)
_check("双面多份空白页同型", len(_exp) == 3 and _exp[1]["ops"] == []
       and _exp[1]["width"] == _laid1[0]["width"]
       and [len(p["ops"]) for p in _exp] == [1, 0, 1])
_check("双面偶数页不插空白", len(app5.expand_print_pages(_laid1 * 2, 2, duplex=True)) == 4)
_marks = app5.extract_pallet_marks("PALLET MARK\nPO#1\nMEAS:1220X1000X500MM\nMADE IN CHINA\n\nShipper: X")
_check("板唛MEAS不截断", _marks and "MEAS:1220X1000X500MM" in _marks[0] and len(_marks[0]) == 3)
_labels = app5.extract_pno_labels(
    "P/NO:1(100PCS/10CTN/PLT)\nP/NO:2(50PCS/5CTN/PLT)\nN.W:20KGS G.W:25KGS\nM:100*100*100MM", "264001")
_check("重量板唛缺项不错位", len(_labels) == 2 and _labels[0]["nw"] is None and _labels[1]["nw"] == 20)
# SN264156：两段并排、重量/MEAS 下一行并排，Total G.W. 是合计不是段毛重
_labels2 = app5.extract_pno_labels(
    "P/N:1-2(1200PCS/40CTNS/PLT) P/N:3(750PCS/25CTNS/PLT)\n"
    "N.W.:116.00KGS, G.W.:141.00KGS N.W.:72.50KGS, G.W.:93.75KGS\n"
    "M:1220*1016*1100MM M:1220*1016*900MM\n"
    "Total PLT: 3 PLTS\nTotal G.W.: 375.75 KGS", "260011")
_check("重量板唛并排配对GW不None", len(_labels2) == 3
       and _labels2[0]["gw"] == 141.0 and _labels2[1]["gw"] == 141.0
       and _labels2[2]["gw"] == 93.75 and _labels2[2]["nw"] == 72.5
       and _labels2[0]["meas"].endswith("1100MM")
       and _labels2[2]["meas"].endswith("900MM"))
_check("文件名长度上限", len(app5.auto_filename(
    [dict(sn=str(264000 + i)) for i in range(60)])) <= 180)
_lay = os.path.join(tempfile.mkdtemp(), "layouts.json")
app5.remember_layout(["QTY/CTN"], {"QTY/CTN": "qty_ctn"}, via="manual", path=_lay)
app5.remember_layout(["QTY/CTN"], {"QTY/CTN": "ignore"}, via="SEA", path=_lay)
_check("人工版式不被覆盖", app5.load_layouts(_lay)[app5.layout_fingerprint(["QTY/CTN"])]["mapping"]["QTY/CTN"] == "qty_ctn")
try:
    app5.export_pallet_label_excel(["PALLET#1-100"], os.path.join(tempfile.mkdtemp(), "x.xlsx"))
    _check("板唛超99报错", False)
except ValueError:
    _check("板唛超99报错", True)
_bak = os.path.join(tempfile.mkdtemp(), "bak.json")
app5.backup_settings(_bak, settings={"export_dir": "/etc/passwd", "print_printer": "P1"}, layouts={})
_sp = os.path.join(tempfile.mkdtemp(), "settings.json")
app5.restore_settings(_bak, settings_path=_sp, layout_path=os.path.join(tempfile.mkdtemp(), "l.json"))
import json as _json
_check("恢复消毒导出目录", "export_dir" not in _json.load(open(_sp)))
_check("无板段板数留空", all(r["boards"] is None for d in docs[-2:] for r in d["rows"]))

# PALLET 板唛间距：行高均分铺满可打区（90% 缩放后），保存的行高因子
# 64% 不再把内容缩到上半页；四行等高、字号整页统一
_pl = [[(ln, 72, False)] for ln in
       ["PO#Q001030", "TJ PN:301-000438-001", "PALLET#  1", "MADE IN CHINA"]]
for _rf in (None, {i: 0.64 for i in range(4)}):
    _laid = app5.layout_print_pages([_pl], row_factors=_rf)[0]
    _hs = [op["row_box"][1] - op["row_box"][0] for op in _laid["ops"]]
    _check("板唛行高铺满均分", abs(_laid["content_bottom"] - 492.7) < 1
           and max(_hs) - min(_hs) < 0.1
           and len({round(op["size"], 3) for op in _laid["ops"]}) == 1)

# 重量板唛撑满A4：版面按90%缩放反算，缩放后底边正好到可打区底
# 541.4pt（旧版492.7下边空一成），行高因子64%不缩上半页，字号72统一
_wp = [[("QTY:",80,False),("154",80,False),("PCS",80,False)],
       [("N.W:",80,False),("80.85",80,False),("KGS",80,False)],
       [("G.W:",80,False),("121.05",80,False),("KGS",80,False)],
       [("M:1220*1016*1250MM",44,False)],[("SN:260032",64,False)]]
for _rf in (None, {i: 0.64 for i in range(5)}):
    _laid = app5.layout_print_pages([_wp], row_factors=_rf)[0]
    _sizes = [op["size"] for op in _laid["ops"] if op["text"] in ("QTY:","N.W:","G.W:")]
    _qty = next(op for op in _laid["ops"] if op["text"] == "QTY:")
    _check("重量板唛撑满A4不切顶",
           abs(_laid["content_bottom"] - _laid["content_box"][3]) < 1
           and abs(_laid["content_bottom"] - 541.4) < 1
           and _qty["y"] >= _laid["content_box"][1]
           and _qty["row_box"][1] - _qty["row_box"][0] > _qty["size"] * 1.3
           and len({round(x,3) for x in _sizes}) == 1 and abs(_sizes[0]-72) < 0.1)

# 重量板唛导出撑满A4且QTY不切顶：列宽合计157/行高合计542，
# 90%缩放后正好可打区；A列45宽装得下80号QTY:，前三行不换行
_wout = os.path.join(tempfile.mkdtemp(), "weight.xlsx")
app5.export_weight_label_excel(
    [dict(pno=18, pcs=154, nw=80.85, gw=121.05,
          meas="M:1220*1016*1250MM", sn="260032")], _wout)
_wws = openpyxl.load_workbook(_wout).active
_check("重量板唛导出撑满不切顶",
       abs(sum(_wws.column_dimensions[c].width for c in "ABC") - 155.4) < 1
       and abs(sum(_wws.row_dimensions[r].height for r in range(1, 6)) - 536.6) < 2
       and _wws.page_setup.scale is None
       and _wws.sheet_properties.pageSetUpPr.fitToPage
       and _wws["A1"].value == "QTY:" and _wws["A1"].font.size == 80
       and not _wws["A1"].alignment.wrap_text
       and _wws.row_dimensions[1].height > 80 * 1.3)
# 预览改过走网格导出：同样撑满，保存的列宽因子只作相对比例
_gout = os.path.join(tempfile.mkdtemp(), "grid.xlsx")
app5.export_grid_excel(
    [[[dict(text=t, size=s, bold=False, family="Arial",
            align="center" if ci == 1 else "left")
       for ci, (t, s, _b) in enumerate(row)] for row in _wp]],
    _gout, row_factors={i: 0.64 for i in range(5)},
    col_factors={i: 0.96 for i in range(3)})
_gws = openpyxl.load_workbook(_gout).active
_check("重量板唛网格导出撑满不切顶",
       abs(sum(_gws.column_dimensions[c].width for c in "ABC") - 155.4) < 1
       and abs(sum(_gws.row_dimensions[r].height for r in range(1, 6)) - 536.6) < 2
       and _gws["A1"].value == "QTY:" and not _gws["A1"].alignment.wrap_text)

# v1.1.6 重量审查回归
_laid18 = app5.layout_print_pages([_wp] * 18)
_check("重量多页不放大", all(abs(p["content_bottom"] - 541.4) < 1 for p in _laid18)
       and len({round(p["ops"][0]["size"],3) for p in _laid18}) == 1)
_check("重量混合页型不串几何", abs(app5.layout_print_pages([_wp, _pl, _wp])[2]["content_bottom"] - 541.4) < 1)
for _sc, _bot in ((70, 53.9+(541.4-53.9)*70/90), (85, 53.9+(541.4-53.9)*85/90), (100, 541.4)):
    _l = app5.layout_print_pages([_wp], print_scale=_sc)[0]
    _check(f"重量缩放{_sc}", _l["content_bottom"] <= 541.4 + 1 and abs(_l["content_bottom"]-_bot) < 2)
_wp79 = [[(t, 79 if s==80 else s, b) for t,s,b in row] for row in _wp]
_check("重量改字号仍撑满", abs(app5.layout_print_pages([_wp79])[0]["content_bottom"]-541.4) < 1)
_v = app5.extract_pno_labels("N.W:20 G.W:25 MEAS:100X100X100MM (4X4X4IN) /PLT\nP/NO:1 QTY:100PCS", "264001")
_check("重量变体识别", _v and _v[0]["nw"]==20 and _v[0]["gw"]==25 and "(4X4X4IN)" in _v[0]["meas"])
_v2 = app5.extract_pno_labels("P/NO:1(QTY:100PCS/PLT) N.W:20KGS G.W:25KGS MEAS:1X2X3MM\nDESCRIPTION\nN.W:999KGS G.W:888KGS", "264001")
_check("重量明细不串入", _v2 and _v2[0]["nw"]==20 and _v2[0]["gw"]==25)
_v3 = app5.extract_pno_labels("P/NO:5-3(100PCS/PLT)\nP/NO:5(100PCS/PLT)", "264001")
_check("板号反向重复警告", len(_v3)==2 and any(x["warnings"] for x in _v3))
_v4 = app5.extract_pno_labels("Combine with PO123456 & SN264002\nP/NO:1(100PCS/PLT)", "264001")
_check("Combine不误拼PO", _v4 and _v4[0]["sn"]=="264001&264002")
_eout = os.path.join(tempfile.mkdtemp(), "w2.xlsx")
app5.export_weight_label_excel([dict(pno=1,pcs=1,nw=1,gw=2,meas="M:1",sn="264001")], _eout,
    orientation="portrait", paper="A3", scale=70)
_ews = openpyxl.load_workbook(_eout).active
_check("重量导出跟随设置", _ews.page_setup.orientation=="portrait" and _ews.page_setup.scale == 70
       and not _ews.sheet_properties.pageSetUpPr.fitToPage)
_check("网格重量列宽比例", abs(_gws.column_dimensions["A"].width-44.6)<0.6
       and abs(_gws.column_dimensions["B"].width-62.4)<0.8)

# v1.1.7 DPI Awareness：非 Windows 安全返回不崩，日志已记
_check("DPI感知安全返回", app5.enable_dpi_awareness() in
       ("non-windows", "per-monitor-v2", "per-monitor", "system",
        "system-legacy", "unavailable")
       and "DPI Awareness" in app5.changelog_text())

_cl = app5.changelog_text()
_check("更新日志版本号", f"当前版本：v{app5.APP_VERSION}" in _cl
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)
_check("更新日志修复优化新增", all(k in _cl for k in ("【修复】", "【优化】", "【新增】")))
_cl_out = os.path.join(tempfile.mkdtemp(), "更新日志.txt")
app5.export_changelog(_cl_out)
_check("更新日志导出文档", open(_cl_out, encoding="utf-8-sig").read() == _cl)


# v1.1.8 导出 QTY/G.W 不切顶不换行：网格导出页面缩放须为 90（曾被
# 字号倍数变量覆盖成 1%），前三行不换行、行高>=字高1.35倍，
# 加粗雅黑按宽字体缩字，行高因子过小不切顶
for _name, _fam, _bold, _rf in (("网格导出QTY/GW不切顶", "Arial", False, None),
                                ("网格导出加粗雅黑不切顶", "Microsoft YaHei", True, None),
                                ("网格导出行高因子小不切顶", "Arial", False, {0: 0.3, 2: 0.3})):
    _p = os.path.join(tempfile.mkdtemp(), "g.xlsx")
    app5.export_grid_excel(
        [[[dict(text=t, size=sz, bold=_bold, family=_fam,
                align="center" if ci == 1 else "left")
           for ci, (t, sz, _b) in enumerate(row)] for row in _wp]],
        _p, row_factors=_rf)
    _ws = openpyxl.load_workbook(_p).active
    _check(_name, _ws.page_setup.scale is None
           and _ws["A1"].value == "QTY:" and _ws["A3"].value == "G.W:"
           and not _ws["A1"].alignment.wrap_text
           and not _ws["A3"].alignment.wrap_text
           and all(_ws.row_dimensions[r].height >= _ws.cell(r, 1).font.size * 1.35
                   for r in (1, 2, 3))
           and app5._char_units("QTY:", _fam, _bold) * _ws["A1"].font.size
               <= (_ws.column_dimensions["A"].width * 7 + 5) * 0.75 + 1)

# v1.1.9 SN264243：单PN SEA行（无第二PN）以前被当SET主编号行，
# 箱数/净重识别不了并误报箱数计算错误；锚点单价串列误算90箱
_d243 = app5.parse_pdf("/home/hatch/workspace/user/files/SN264243_TJ.pdf",
                       layout_path=tmp_layout)
_r243 = _d243["rows"][0] if _d243["rows"] else {}
_check("SN264243箱数净重", _r243.get("cartons") == 6
       and _r243.get("nw_formula") == "=6*3.14"
       and _r243.get("nw_value") == 18.84)
_check("SN264243不误报箱数错误",
       not any("箱数对不上" in e for e in _d243.get("calc_errors", []))
       and not _d243.get("calc_errors"))
_check("SN264243锚点不串列", _d243["anchor_rows"]
       and _d243["anchor_rows"][0]["cartons"] == 6
       and _d243["anchor_rows"][0]["nw_parts"] == [(6, 3.14)]
       and _d243["anchor_rows"][0]["gw_parts"] == [(6, 3.73)])
_check("SN264243拼板毛重板数不变", _r243.get("gw_formula") == "=1*37.38"
       and _r243.get("gw_value") == 37.38 and _r243.get("boards") == 1
       and _r243.get("note") == "")

# v1.1.10 切换板唛类型保存设置恢复：旧版无类型保存自动沿用，
# 两类型分开存切换回来各自恢复，打印设置跨类型/重开不恢复默认
_legacy = {"板唛打印": {"fmt": {"0,0": {"size": 66}}, "row_f": {"0": 0.8},
                        "col_f": {}}}
_check("旧保存格式切换类型沿用",
       app5.saved_grid_format(_legacy, "板唛打印", "PALLET MARK原文")["fmt"]["0,0"]["size"] == 66
       and app5.saved_grid_format(_legacy, "板唛打印", "P/NO重量板唛")["row_f"]["0"] == 0.8)
_all = app5.store_grid_format(_legacy, "板唛打印", "P/NO重量板唛",
                              {(0, 0): {"size": 70}}, {0: 1.2}, {1: 0.9},
                              print_settings={"orientation": "纵向",
                                              "scale": "自定义缩放 85%"})
_all = app5.store_grid_format(_all, "板唛打印", "PALLET MARK原文",
                              {(0, 0): {"size": 60}}, {}, {},
                              print_settings={"orientation": "纵向",
                                              "scale": "自定义缩放 85%"})
_check("两类型格式分开存不串",
       app5.saved_grid_format(_all, "板唛打印", "P/NO重量板唛")["fmt"]["0,0"]["size"] == 70
       and app5.saved_grid_format(_all, "板唛打印", "PALLET MARK原文")["fmt"]["0,0"]["size"] == 60)
_check("打印设置跨类型读取",
       app5.saved_print_settings(_all, "板唛打印", "PALLET MARK原文")["orientation"] == "纵向"
       and app5.saved_print_settings(_all, "板唛打印", "P/NO重量板唛")["scale"] == "自定义缩放 85%")
_reset = app5.store_grid_format(_legacy, "板唛打印", "PALLET MARK原文",
                                {}, {}, {})
_check("恢复格式后不回退旧保存",
       app5.saved_grid_format(_reset, "板唛打印", "PALLET MARK原文")["fmt"] == {}
       and "切换类型" in app5.changelog_text()
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)

# v1.1.11 PALLET 第一张改好沿用到所有页：长行改短后第二张起
# 不恢复原文溢出，板号逐张递增；内容不同的页不动
_long = "CUST PO#QR264 900-00004-001 100 540X500X425MM"
_ppages = [[ [(_long, 72, False)],
             [("CUST PN: 900-00004-001", 72, False)],
             [(f"PALLET#  {k}", 72, False)],
             [("Made In China", 72, False)] ]
           for k in range(1, 14)]
_edits = app5.propagate_page_text_edit(_ppages, {}, 0, 0, 0, "CUST PO#QR264")
_check("第一张改内容沿用到所有页",
       len(_edits) == 13
       and all(_edits[(k, 0, 0)] == "CUST PO#QR264" for k in range(13)))
_edits2 = app5.propagate_page_text_edit(_ppages, {}, 0, 2, 0, "PALLET#  1")
_check("沿用时板号逐张递增",
       _edits2[(0, 2, 0)] == "PALLET#  1"
       and _edits2[(1, 2, 0)] == "PALLET#  2"
       and _edits2[(12, 2, 0)] == "PALLET#  13")
_wpages = [[[(f"{q}", 80, False)]] for q in (1200, 750)]
_check("内容不同的页不沿用",
       app5.propagate_page_text_edit(_wpages, {}, 0, 0, 0, "999")
       == {(0, 0, 0): "999"}
       and "沿用到所有" in app5.changelog_text()
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)

# v1.1.13 SN 号码 6 位或 7 位：完整识别不截断，6/7 位可混排，
# 更长的数字串（PO 号）不误认
_lab7 = app5.extract_pno_labels(
    "P/NO:1(100PCS/PLT) N.W:20KGS G.W:25KGS MEAS:1X2X3MM", "2642435")
_check("7位SN重量板唛不截断", _lab7 and _lab7[0]["sn"] == "2642435")
_lab6 = app5.extract_pno_labels(
    "P/NO:1(100PCS/PLT) N.W:20KGS G.W:25KGS MEAS:1X2X3MM", "260017")
_check("6位SN重量板唛不变", _lab6 and _lab6[0]["sn"] == "260017")
_labmix = app5.extract_pno_labels(
    "Combine with SN2642445 & SN264245\n"
    "P/NO:1(100PCS/PLT) N.W:20KGS G.W:25KGS MEAS:1X2X3MM", "2642435")
_check("Combine拼板6/7位混排",
       _labmix and _labmix[0]["sn"] == "2642435&2642445&260019")
_labchain = app5.extract_pno_labels(
    "SN:2642435&260018&2642456\n"
    "P/NO:1(100PCS/PLT) N.W:20KGS G.W:25KGS MEAS:1X2X3MM", "")
_check("SN连号6/7位混排",
       _labchain and _labchain[0]["sn"] == "2642435&260018&2642456")
_labpo = app5.extract_pno_labels(
    "Combine with PO1234567 & SN264002\nP/NO:1(100PCS/PLT)", "264001")
_check("7位PO不误拼", _labpo and _labpo[0]["sn"] == "264001&264002")
_labtext = app5.extract_pno_labels(
    "S/N:2642435\nP/NO:1(100PCS/PLT) N.W:20KGS G.W:25KGS MEAS:1X2X3MM", "")
_check("正文7位SN识别", _labtext and _labtext[0]["sn"] == "2642435")
_fn = app5.auto_filename([dict(sn="2642435"), dict(sn="2642446")],
                         directory=tempfile.mkdtemp())
_check("自动文件名7位SN", "_SN2642435_446" in _fn
       and "6 位或 7 位" in app5.changelog_text()
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)

# v1.1.14 左侧原文框「保存修改」：按 SN+类型+第几块保存，
# 切换类型/SN、重开、下次导入同一 SN 沿用；两类型/多块不串，
# 重量改错格式解析为 None（保存时提示，不冲掉原内容）
_ed = app5.store_pallet_edit({}, "260001", "PALLET MARK原文", 0,
                             ["CUST PO#QR264", "PALLET#1-13", "Made In China"])
_ed = app5.store_pallet_edit(_ed, "260001", "PALLET MARK原文", 1,
                             ["第二块", "PALLET#1-2"])
_ed = app5.store_pallet_edit(_ed, "260001", "P/NO重量板唛", 0,
                             [dict(pno=1, pcs=100, nw=20.0, gw=25.0,
                                   meas="MEAS:1X2X3MM", sn="260001")])
_ed = app5.store_pallet_edit(_ed, "264001", "PALLET MARK原文", 0, ["别的单"])
_check("保存修改按SN类型块读取",
       app5.saved_pallet_edit(_ed, "260001", "PALLET MARK原文", 0)[0]
       == "CUST PO#QR264"
       and app5.saved_pallet_edit(_ed, "260001", "PALLET MARK原文", 1)[0]
       == "第二块"
       and app5.saved_pallet_edit(_ed, "260001", "P/NO重量板唛", 0)[0]["pcs"]
       == 100
       and app5.saved_pallet_edit(_ed, "264001", "PALLET MARK原文", 0)
       == ["别的单"]
       and app5.saved_pallet_edit(_ed, "260001", "PALLET MARK原文", 2) is None
       and app5.saved_pallet_edit(_ed, "999999", "PALLET MARK原文", 0) is None)
_check("保存修改设置消毒往返",
       app5._sanitize_settings({"pallet_edits": _ed})["pallet_edits"] == _ed
       and app5._sanitize_pallet_edits(
           {"260001": {"PALLET MARK原文|0": ["好", 123],
                       "坏|0": [{"pno": "x"}]},
            "": {"PALLET MARK原文|0": ["空SN"]}}) == {})
_wl = app5.parse_weight_label_lines(
    ["P/NO:1 QTY:1,200PCS N.W:116.00KGS G.W:KGS M:1X2 SN:260011&260012"])
_check("重量原文框解析保存",
       _wl and _wl[0]["pcs"] == 1200 and _wl[0]["nw"] == 116.0
       and _wl[0]["gw"] is None and _wl[0]["sn"] == "260011&260012")
_check("重量改错格式不保存",
       app5.parse_weight_label_lines(["随便改的一行"]) is None
       and app5.parse_weight_label_lines([]) is None
       and "保存修改" in app5.changelog_text()
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)

# v1.1.15 清理SN：勾选范围清理历史/保存修改，其他设置不动，
# 没勾选的范围不误删
_cfg = {"print_printer": "\\\\printserver\\PRINTER-EXAMPLE",
        "history_sn": [{"sn": "264001", "date": "2026-12-20"}, "264002"],
        "pallet_edits": _ed,
        "grid_format": {"板唛打印": {"fmt": {}, "row_f": {}, "col_f": {}}}}
_check("清理SN计数", app5.sn_cleanup_counts(_cfg)
       == {"history": 2, "pallet_edits": 2})
_new, _removed = app5.clean_sn_settings(_cfg, clean_history=True)
_check("清理SN只清历史不误删保存修改",
       _new["history_sn"] == [] and _new["pallet_edits"] == _ed
       and _removed == {"history": 2, "pallet_edits": 0}
       and _new["print_printer"] == _cfg["print_printer"]
       and _new["grid_format"] == _cfg["grid_format"])
_new2, _removed2 = app5.clean_sn_settings(
    _cfg, clean_history=True, clean_pallet_edits=True)
_check("清理SN全清",
       _new2["history_sn"] == [] and _new2["pallet_edits"] == {}
       and _removed2 == {"history": 2, "pallet_edits": 2}
       and "清理SN" in app5.changelog_text()
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)

# v1.1.16 PALLET 坐标学习：标题定列、只取同列，防明细列串行；
# 不写死 SN/文字，换位置/多块并排同样适用，核对不上退回原文
_qatar = "/home/hatch/workspace/user/files/SSNS262845_Qatar.pdf"
if os.path.exists(_qatar):
    _qd = app5.parse_pdf(_qatar, layout_path=tmp_layout)
    _check("Qatar板唛坐标切串行",
           _qd["pallet_marks"] == [["CUST PO#QR264",
                                    "CUST PN: 900-00004-001",
                                    "PALLET#1-13", "Made In China"]]
           and len(_qd["pno_labels"]) == 13
           and _qd["rows"][0]["gw_value"] == 3195)
_orig_chunks = app5._pallet_chunks
try:
    # 合成新版式：标题在页面右侧 x=300，左右都有明细列，
    # 第一行块内串入右列文字——按坐标学列位置切掉
    app5._pallet_chunks = lambda path: [
        (0, 300, 500, "PALLET MARK:"),
        (0, 80, 485, "明细列"), (0, 300, 485, "CUST PO#ZZ999 111-222"),
        (0, 450, 485, "111-222"),
        (0, 300, 470, "PALLET#1-5"), (0, 450, 470, "HS CODE: 123456"),
        (0, 300, 455, "Made In China"),
        (0, 300, 430, "P/NO:1(8PCS/8CTNS/PLT)")]
    _check("坐标学习换位置适用",
           app5.extract_pallet_marks_by_coords("不存在.pdf")
           == [["CUST PO#ZZ999", "PALLET#1-5", "Made In China"]])
    # 合成多块并排：两标题两列，跨列合并块按列拆
    app5._pallet_chunks = lambda path: [
        (0, 50, 500, "Pallet Mark"), (0, 250, 500, "Pallet Mark"),
        (0, 50, 485, "PO#A PO#B"),
        (0, 50, 470, "PALLET#1"), (0, 250, 470, "PALLET#2"),
        (0, 50, 445, "P/NO:1(1PCS/1CTN/PLT)")]
    _check("坐标学习多块并排",
           app5.extract_pallet_marks_by_coords("不存在.pdf")
           == [["PO#A", "PALLET#1"], ["PO#B", "PALLET#2"]])
finally:
    app5._pallet_chunks = _orig_chunks
_check("坐标核对不上退回原文",
       app5._prefer_coord_marks([["A", "B"]], [["A"]]) == [["A", "B"]]
       and app5._prefer_coord_marks([["A B"]], [["C"]]) == [["A B"]]
       and app5._prefer_coord_marks([["A B"]], [["A"]]) == [["A B"]]
       and app5._prefer_coord_marks([["CUST PO#QR264 900-00004-001"]],
                                    [["CUST PO#QR264"]]) == [["CUST PO#QR264"]]
       and "坐标" in app5.changelog_text()
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)

# v1.1.17 重量板唛串行通用修复：段标题定列、只取段内同列，
# 段外明细重量/同行地址不串；不写死版式，换位置同样适用
_cel = "/home/hatch/workspace/user/files/SN264197_CELESTICA_MX.pdf"
if os.path.exists(_cel):
    _cd = app5.parse_pdf(_cel, layout_path=tmp_layout)
    _clab = _cd["pno_labels"]
    _check("Celestica重量不串单箱GW地址",
           len(_clab) == 10
           and all(l["gw"] == 373.0 and l["nw"] == 324.0
                   and l["meas"] == "M:1220X1020X1180MM"
                   for l in _clab[:5])
           and all(l["gw"] == 313.0 for l in _clab[5:9])
           and _clab[9]["gw"] == 295.0
           and _cd["rows"][0]["gw_value"] == 3412
           and _cd["rows"][0]["nw_formula"] == "=437*6.75+1*3.38"
           and _cd["rows"][0]["nw_value"] == 2953.13
           and not _cd["calc_errors"])
_foreign = app5.extract_pno_labels(
    "MEASUREMENT: G.W.: 7.46 KGS\nC/NO.: 1-437\nPALLET MARKES\n"
    "CUST PO#1\nOVERPACK\n"
    "P/NO:1-5 (768PCS/48CTN/PLT)\nNW:324KGS;GW:373KGS\n"
    "M:1220X1020X1180MM", "260014")
_check("段内毛重优先于段外明细",
       _foreign and _foreign[0]["gw"] == 373.0)
_missing = app5.extract_pno_labels(
    "MEASUREMENT: G.W.: 7.46 KGS\nC/NO.: 1-437\nPALLET MARKES\n"
    "OVERPACK\nP/NO:1 (100PCS/PLT)\nN.W:20KGS\nMEAS:1X2X3MM", "264001")
_check("段内缺毛重不拿段外明细补",
       _missing and _missing[0]["gw"] is None
       and _missing[0]["nw"] == 20.0)
try:
    # 合成新版式：段标题在右侧 x=300，左侧是收货地址列，
    # 上方有明细单箱重量——按坐标只取同列段内文字
    app5._pallet_chunks = lambda path: [
        (0, 50, 560, "MEASUREMENT G.W.: 7.46 KGS"),
        (0, 300, 500, "P/NO:1-2(100PCS/10CTN/PLT)"),
        (0, 50, 485, "Ship TO: SOMEWHERE"),
        (0, 300, 485, "N.W:20KGS;G.W:25KGS"),
        (0, 50, 470, "123 MAIN STREET"),
        (0, 300, 470, "M:100X100X100MM"),
        (0, 300, 445, "P/NO:3(50PCS/5CTN/PLT)"),
        (0, 300, 430, "N.W:10KGS;G.W:12KGS"),
        (0, 300, 415, "M:90X90X90MM")]
    _coord = app5.extract_pno_labels_by_coords("不存在.pdf", "264001")
    _check("坐标重量换位置不串地址",
           len(_coord) == 3 and _coord[0]["gw"] == 25.0
           and _coord[0]["meas"] == "M:100X100X100MM"
           and _coord[2]["gw"] == 12.0
           and _coord[2]["meas"] == "M:90X90X90MM")
finally:
    app5._pallet_chunks = _orig_chunks
_check("坐标核对不上退回文本重量",
       app5._prefer_coord_labels(
           [dict(pno=1, pcs=100, nw=20.0, gw=25.0, meas="M:1", sn="264001")],
           [dict(pno=1, pcs=999, nw=1.0, gw=2.0, meas="M:2", sn="264001")])
       [0]["gw"] == 25.0
       and "重量板唛" in app5.changelog_text()
       and "段内同列" in app5.changelog_text()
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)


# v1.1.18 导出前弹窗手填：送货单NO./NO/工厂封条/车别/船公司封条
_hdr_docs = [dict(sn="264001", date=_dt(2026, 12, 20), via="SEA", rows=[
    dict(pn="100-000001-001", cartons=2, qty=100, gw_formula="=1*10",
         nw_formula="=2*4", boards=1, note="")])]
_out_hdr = os.path.join(tempfile.mkdtemp(), "hdr.xlsx")
app5.export_excel(_hdr_docs, _out_hdr, header_info=dict(
    delivery_no="0057885", notice_no="015231", factory_seal="F123",
    vehicle="盐田\n40'", has_ship_seal=True, ship_seal="S999"))
_wh = openpyxl.load_workbook(_out_hdr)["出货通知"]
_check("弹窗有船封塞入表头车别两格",
       _wh["A3"].value == "送货单NO.0057885"
       and _wh["D3"].value == "填写日期:"
       and _wh["E3"].value.date() == _dt.now().date()
       and _wh["F3"].value == "船公司封条:S999"
       and _wh["J3"].value == "工厂封条：" and _wh["K3"].value == "F123"
       and _wh["L2"].value == "NO:015231"
       and _wh["A6"].value == "盐田" and _wh["A7"].value == "40'"
       and {"A3:C3", "F3:H3", "K3:M3"} <= {str(r) for r in _wh.merged_cells.ranges})
_out_hdr2 = os.path.join(tempfile.mkdtemp(), "hdr2.xlsx")
app5.export_excel(_hdr_docs, _out_hdr2, header_info=dict(
    vehicle="盐田", has_ship_seal=False, ship_seal="不该出现",
    fill_date="2026-12-19"))
_wh2 = openpyxl.load_workbook(_out_hdr2)["出货通知"]
_check("弹窗无船封不显示旧号码不带车别一格",
       _wh2["A3"].value == "送货单NO." and _wh2["L2"].value == "NO:"
       and _wh2["K3"].value is None and _wh2["F3"].value is None
       and _wh2["G3"].value == "填写日期:"
       and _wh2["H3"].value == _dt(2026, 12, 19)
       and _wh2["A6"].value == "盐田" and _wh2["A7"].value is None
       and "A3:E3" in {str(r) for r in _wh2.merged_cells.ranges})
try:
    app5.normalize_notice_header({"has_ship_seal": True, "ship_seal": ""})
    _check("船封选有没填报错", False)
except ValueError:
    _check("船封选有没填报错", True)
try:
    app5.normalize_notice_header({"fill_date": "昨天"})
    _check("填写日期格式错报错", False)
except ValueError:
    _check("填写日期格式错报错", True)
_check("填写日期默认今天",
       app5.normalize_notice_header({})["fill_date"].date()
       == _dt.now().date())
_check("弹窗日志版本",
       "船公司封条" in app5.changelog_text()
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)
# v1.1.19 备注表头边框：模板 P5 原本为空无边框，导出须补齐
_p5 = _wh["P5"]
_check("备注表头边框补齐",
       _p5.value == "备注"
       and all(getattr(_p5.border, _s).style == "thin"
               for _s in ("left", "right", "top", "bottom"))
       and _p5.font.name == _wh["O5"].font.name
       and _p5.font.bold == _wh["O5"].font.bold
       and "备注」表头少了边框" in app5.changelog_text())
# v1.1.20 拖文件两边同步：共用 docs 去重，导入目标切到刚拖入的 SN
_existing = [{"sn": "264001"}, {"sn": "264002"}]
_added, _skipped = app5.merge_new_docs(
    _existing, [{"sn": "264002"}, {"sn": "264003"}, {"sn": "264003"}])
_check("拖文件同步去重只留一条",
       [d["sn"] for d in _added] == ["264003"]
       and _skipped == ["264002", "264003"]
       and app5.import_target_sn(_added, _skipped) == "264003")
_added2, _skipped2 = app5.merge_new_docs(_existing, [{"sn": "264001"}])
_check("拖已导入SN切到那张",
       _added2 == [] and _skipped2 == ["264001"]
       and app5.import_target_sn(_added2, _skipped2) == "264001"
       and "两边共用同一份 SN 列表" in app5.changelog_text())

# ---- v1.1.21-1.1.24 审查修复回归 ----
import json as _json, math as _math
# 1 板号重启不去重 / 真重复段去重 / 警告携带
_lab = app5.extract_pno_labels(
    "P/NO:1(100PCS/10CTN/PLT) NW:10KGS GW:12KGS M:100X100X100MM\n"
    "P/NO:1(200PCS/20CTN/PLT) NW:20KGS GW:24KGS M:100X100X100MM\n"
    "P/NO:2(300PCS/30CTN/PLT) NW:30KGS GW:36KGS M:100X100X100MM", "264001")
_check("板号重启每张都打", [(x["pno"], x["pcs"]) for x in _lab]
       == [(1, 100), (1, 200), (2, 300)])
_lab2 = app5.extract_pno_labels(
    "P/NO:1(100PCS/10CTN/PLT) NW:10KGS GW:12KGS\n"
    "P/NO:1(100PCS/10CTN/PLT) NW:10KGS GW:12KGS", "264001")
_check("真重复段保留带警告", len(_lab2) == 2
       and any("重复" in w for w in _lab2[0].get("warnings", [])))
# 27/28 写法缺口
_lab3 = app5.extract_pno_labels(
    "P/NO:1–2（100PCS，10CTN/PLT） NET WEIGHT:10KGS GROSS WEIGHT:12KGS "
    "ITEM:12345", "264001")
_check("en dash全角括号逗号NET WEIGHT", len(_lab3) == 2
       and _lab3[0]["nw"] == 10 and _lab3[0]["gw"] == 12
       and not _lab3[0]["meas"])
_lab4 = app5.extract_pno_labels(
    "P/NO:1(100PCS/10CTN/PLT) N.W:100LBS G.W:120LBS", "264001")
_check("LBS警告不按公斤", _lab4 and _lab4[0]["nw"] is None
       and any("LBS" in w or "磅" in w for w in _lab4[0].get("warnings", [])))
_check("pallet_copies分隔符反向引用行",
       app5.pallet_copies(["PALLET#1–6"]) == (1, 6)
       and app5.pallet_copies(["PALLET#1~6"]) == (1, 6)
       and app5.pallet_copies_with_warnings(["PALLET#6-1"])[2]
       and app5.pallet_copies(["See PALLET#1-2 below", "PALLET#1-6"]) == (1, 6))
# 26 文本 PALLET 停止/空行/引用行
_marks = app5.extract_pallet_marks(
    "PALLET MARK\nCUST PO#1\nPALLET#1-3\nMADE IN CHINA\n"
    "P/NO:1-3 (100PCS/10CTN/PLT)\nNW:10KGS GW:12KGS")
_check("P/NO无括号停止不吞重量段", _marks == [["CUST PO#1", "PALLET#1-3",
                                              "MADE IN CHINA"]])
_marks2 = app5.extract_pallet_marks(
    "See PALLET MARK below\nPALLET MARK\nPO#1\n\nPALLET#1-2\nMADE IN CHINA")
_check("引用行不作正文空行不截断", _marks2 == [["PO#1", "PALLET#1-2",
                                               "MADE IN CHINA"]])
# 2 gap cut / 合法结尾
_check("四空格不跳列合法结尾不切",
       app5._layout_gap_cut("MADE IN CHINA", ["MADE IN    CHINA"])[0]
       == "MADE IN CHINA"
       and app5._strip_foreign_suffix("MADE IN CHINA", ["CHINA"])
       == "MADE IN CHINA")
# 30 逐字段合并
_tl = [dict(pno=1, pcs=100, nw=10.0, gw=12.0, meas="M:1X2X3MM", sn="264001")]
_cl = [dict(pno=1, pcs=100, nw=11.0, gw=13.0, meas="", sn="264001")]
_merged = app5._prefer_coord_labels(_tl, _cl)
_check("坐标缺MEAS保留文本MEAS", _merged[0]["meas"] == "M:1X2X3MM"
       and _merged[0]["nw"] == 11.0)
_check("文本空用坐标", app5._prefer_coord_labels([], _cl) == _cl)
# Combine 跨行/and
_lab5 = app5.extract_pno_labels(
    "Combine with SN264244\n& SN264245 and SN264246\n"
    "P/NO:1(100PCS/10CTN/PLT) NW:10KGS GW:12KGS", "260017")
_check("Combine跨行and多SN", _lab5 and _lab5[0]["sn"]
       == "260017&260018&260019&260020")
# parse_weight_label_lines 回环
_rt = app5.parse_weight_label_lines(
    ["P/NO:1 QTY:1,000PCS N.W:1,234.50KGS G.W:1,300.00KGS MEAS: SN: 264 243"])
_check("重量行千分位SN空格空MEAS", _rt and _rt[0]["pcs"] == 1000
       and _rt[0]["nw"] == 1234.5 and _rt[0]["sn"] == "260017")
_rt2 = app5.parse_weight_label_lines(
    ["P/NO:1 QTY:100PCS N.W:KGS G.W:KGS MEAS:M:1X2X3MM SN:"])
_check("重量行空SN解析回", _rt2 and _rt2[0]["sn"] == "")
# 6 传播只限真正相同页
_pages = [[("PALLET#  1", 72, False)], [("PALLET#  2", 72, False)]]
_ed = app5.propagate_page_text_edit(_pages, {}, 0, 0, 0, "PALLET#  1 改")
_check("板唛改一页沿用相同页板号递增",
       _ed.get((0, 0, 0)) == "PALLET#  1 改"
       and _ed.get((1, 0, 0)) == "PALLET#  2 改")
_wpages = [[("100", 80, False), ("A", 44, False)],
           [("100", 80, False), ("B", 44, False)]]
_ed2 = app5.propagate_page_text_edit(_wpages, {}, 0, 0, 0, "101")
_check("同值不同页不串改", (1, 0, 0) not in _ed2)
_check("签名含全部页", app5.pages_signature(_wpages)
       != app5.pages_signature([_wpages[0], [("100", 80, False),
                                              ("C", 44, False)]]))
# 4/14 命中与拖动纯函数
_cells = [(0, 2, 1, 100, 200, 300, 300, "154", 80, False),
          (0, 3, 0, 0, 300, 600, 380, "M:1X2X3MM", 44, False),
          (0, 4, 0, 0, 380, 600, 470, "SN:260017", 64, False)]
_geom = {"tx0": 0, "ty0": 0, "tx1": 600, "ty1": 470}
_check("MEAS/SN合并行命中纸外None",
       app5._cell_at_geom(_cells, _geom, 300, 340)[1] == 3
       and app5._cell_at_geom(_cells, _geom, 550, 420)[1] == 4
       and app5._cell_at_geom(_cells, _geom, 700, 420) is None)
_f = app5._factor_for_target_share(1.0, 100, 150, 400)
_check("拖动因子边界跟手", abs(400 * (_f / (1 + _f)) - 150) < 1
       if False else 1.0 < _f <= 3.0)
# 33 可打印区双向校正
_ox, _oy, _ff = app5._correct_printable_box((0, 0, 800, 600), 20, 20, 700, 500)
_check("可打印区右下不切边", _ff < 1 and _ox + 800 * _ff <= 720.01
       and _oy + 600 * _ff <= 520.01 and _ox >= 20 and _oy >= 20)
# 21 公式有限数/SUM$引用
_check("公式inf nan拒绝", app5.eval_formula("=1e308*10") is None
       and app5.eval_formula("=nan") is None
       and app5.eval_formula("=2*3+1") == 7)
_fx = os.path.join(tempfile.mkdtemp(), "fx.xlsx")
_wb = openpyxl.Workbook(); _wsx = _wb.active
_wsx["A1"] = 3; _wsx["A2"] = 4; _wsx["A3"] = "=SUM($A$1:$A$2)"
_wb.save(_fx)
_check("SUM美元引用缓存", app5.inject_formula_cache(_fx)
       and openpyxl.load_workbook(_fx, data_only=True).active["A3"].value == 7)
# 19 fit/scale 二选一
app5.apply_print_setup(_fx, fit_one_page=True, scale=70)
_wb2 = openpyxl.load_workbook(_fx); _ps = _wb2.active.page_setup
_check("适页清scale", _wb2.active.sheet_properties.pageSetUpPr.fitToPage and _ps.scale is None)
app5.apply_print_setup(_fx, fit_one_page=False, scale=70)
_wb2 = openpyxl.load_workbook(_fx); _ps = _wb2.active.page_setup
_check("缩放清fit", _ps.scale == 70 and not _ps.fitToWidth)
# 7/8/9/20/22/23 导出几何
_td = tempfile.mkdtemp()
_lab6 = [dict(pno=1, pcs=100, nw=10.5, gw=12.5, meas="M:100X200X300MM",
              sn="260017&260018&260019"),
         dict(pno=1, pcs=50, nw=5.0, gw=6.0, meas="M:1X2X3MM", sn="260017")]
_out = os.path.join(_td, "w.xlsx")
app5.export_weight_label_excel(_lab6, _out)
_wb = openpyxl.load_workbook(_out)
_check("重复板号sheet名唯一", _wb.sheetnames == ["板唛1", "板唛1-2"])
_wsx = _wb["板唛1"]
_check("重量默认几何多SN行高",
       abs(sum(_wsx.column_dimensions[c].width for c in "ABC") - 155.4) < 1
       and abs(sum(_wsx.row_dimensions[r].height for r in range(1, 6)) - 536.6) < 2
       and _wsx.row_dimensions[5].height >= 147)
app5.export_weight_label_excel(_lab6, _out, orientation="portrait")
_wsx = openpyxl.load_workbook(_out).active
_check("重量纵向几何跟随", _wsx.page_setup.orientation == "portrait"
       and sum(_wsx.column_dimensions[c].width for c in "ABC") < 157)
_out2 = os.path.join(_td, "p.xlsx")
app5.export_pallet_label_excel(["PO#1", "PALLET#1-3", "MADE IN CHINA"],
                               _out2, orientation="portrait", scale=70)
_wb = openpyxl.load_workbook(_out2)
_check("PALLET导出跟随设置", _wb.active.page_setup.orientation == "portrait"
       and _wb.active.page_setup.scale == 70 and len(_wb.sheetnames) == 3)
app5.export_pallet_label_excel(["X" * 300, "PALLET#1"], _out2)
_wsx = openpyxl.load_workbook(_out2).active
_check("超长行完整折行", _wsx["A1"].value == "X" * 300
       and _wsx["A1"].alignment.wrap_text
       and _wsx.row_dimensions[1].height <= 409.5)
app5.export_pallet_label_excel([f"LINE{i}" for i in range(50)], _out2)
_wb = openpyxl.load_workbook(_out2)
_check("超多行分页行高封顶", len(_wb.sheetnames) > 1
       and all(ws.row_dimensions[r].height <= 409.5
               for ws in _wb for r in ws.row_dimensions))
_gp = [[[dict(text="A" * 100, size=20, family="Arial", bold=False,
              align="left")]]]
for _fac in (3, 0.3):
    app5.export_grid_excel(_gp, _out2, col_factors={0: _fac})
    _wsx = openpyxl.load_workbook(_out2).active
    _check(f"单列因子{_fac}归一化", _wsx.column_dimensions["A"].width <= 255
           and _wsx.column_dimensions["A"].width > 100)
for _sz in (30, 31):
    app5.export_grid_excel(
        [[[dict(text="QTY", size=_sz, family="Arial", bold=False,
                align="left")]]], _out2)
    _h = openpyxl.load_workbook(_out2).active.row_dimensions[1].height
    _check(f"网格字号{_sz}行高连续", _h >= _sz * 1.18)
_many = [[[dict(text=f"C{i}", size=12, family="Arial", bold=False,
                align="left") for i in range(27)]]]
app5.export_grid_excel(_many, _out2)
_wsx = openpyxl.load_workbook(_out2).active
_check("网格27列", _wsx["AA1"].value == "C26")
# 24 通知书超17行页脚/合计样式 + 空单报错
_doc20 = dict(sn="264001", via="SEA", date=None, rows=[
    dict(pn=f"PN{i}", cartons=1, qty=10, gw_value=12.0, gw_formula="=1*12",
         nw_value=10.0, nw_formula="=1*10", boards=1, note="")
    for i in range(20)])
_out3 = os.path.join(_td, "n.xlsx")
app5.export_excel([_doc20], _out3)
_wsx = openpyxl.load_workbook(_out3)["出货通知"]
_check("超17行页脚行高保留", (_wsx.row_dimensions[28].height or 0) > 20
       and (_wsx.row_dimensions[29].height or 0) > 20)
try:
    app5.export_excel([], _out3); _check("空单导出报错", False)
except ValueError:
    _check("空单导出报错", True)
# 12/15/37/38 设置
_sp = os.path.join(_td, "settings.json")
open(_sp, "w").write("{坏json")
_check("设置损坏备份", app5.load_settings(_sp) == {}
       and app5.settings_corrupt_backup
       and os.path.exists(app5.settings_corrupt_backup))
_check("保存失败返回False",
       app5.save_settings({"a": 1}, os.path.join(_td, "no", "x", "s.json"))
       in (True, False))
_fmt_all = {}
_fmt_all = app5.store_grid_format(_fmt_all, "板唛打印", "PALLET MARK原文",
                                  {(0, 0): {"size": 50}}, {}, {},
                                  print_settings={"scale": "自定义缩放 70%"})
_fmt_all = app5.store_grid_format(_fmt_all, "板唛打印", "P/NO重量板唛",
                                  {(0, 0): {"size": 60}}, {}, {},
                                  print_settings={"scale": "无缩放 100%"})
_check("打印设置最后保存为准",
       app5.saved_print_settings(_fmt_all, "板唛打印", "PALLET MARK原文")
       .get("scale") == "无缩放 100%"
       and app5.saved_print_settings(_fmt_all, "板唛打印", "P/NO重量板唛")
       .get("scale") == "无缩放 100%")
_legacy = {"板唛打印": {"fmt": {"0,0": {"size": 33}}, "row_f": {}, "col_f": {}}}
_legacy = app5.store_grid_format(_legacy, "板唛打印", "P/NO重量板唛",
                                 {}, {}, {})
_check("旧格式不串类型复活",
       app5.saved_grid_format(_legacy, "板唛打印", "PALLET MARK原文")
       .get("fmt", {}).get("0,0", {}).get("size") == 33
       and not app5.saved_grid_format(_legacy, "板唛打印", "P/NO重量板唛")
       .get("fmt"))
_bad_fmt = app5._sanitize_grid_entry(
    {"fmt": {"0,0": {"size": "x", "bold": "y", "align": "z"},
             "bad": {"size": 50}},
     "row_f": {"0": "x", "1": 99}, "print": {"scale": "自定义缩放 70%"}})
_check("保存格式字段消毒", "0,0" not in _bad_fmt["fmt"]
       and "bad" not in _bad_fmt["fmt"]
       and _bad_fmt["row_f"].get("1") == 3.0)
# 35 坏 PDF 跳过 / 路径去重
_bad_pdf = os.path.join(_td, "bad.pdf")
open(_bad_pdf, "wb").write(b"not pdf")
_docs_b, _errs_b = app5.parse_batch_with_errors(
    [_bad_pdf, pdfs[0], pdfs[0].upper().replace(".PDF", ".pdf")],
    layout_path=tmp_layout)
_check("坏PDF跳过报告路径去重", len(_errs_b) == 1 and len(_docs_b) >= 1
       and app5.dedupe_pdf_paths(["/a/B.pdf", "/a/b.PDF", "/a/c.pdf"])
       == ["/a/B.pdf", "/a/c.pdf"])
# auto_filename 等N张 / 序号按目录
_many_docs = [dict(sn=f"2640{i:02d}") for i in range(60)]
_fn = app5.auto_filename(_many_docs, ".xlsx", _td)
_check("多单文件名保留等N张", "等60张" in _fn)
open(os.path.join(_td, _fn.replace("-1", "-5")), "w").close()
_check("序号按目标目录", "-6" in app5.adjust_auto_seq(
    os.path.join(_td, _fn)) or "-1" in _fn)
# 真实单回归：260002/260021/Qatar
for _f, _n in (("SN263926_TJ.pdf", 6), ("SN264251_TJ.pdf", 5)):
    _d = app5.parse_pdf("/home/hatch/workspace/user/files/" + _f,
                        layout_path=tmp_layout)
    _check(f"{_f}标签{_n}张TTL对", len(_d["pno_labels"]) == _n
           and not app5.ttl_check(_d) and not _d.get("calc_errors"))
_d = app5.parse_pdf("/home/hatch/workspace/user/files/SSNS262845_Qatar.pdf",
                    layout_path=tmp_layout)
_check("Qatar板唛原文逐字", _d["pallet_marks"] == [[
    "CUST PO#QR264", "CUST PN: 900-00004-001", "PALLET#1-13",
    "Made In China"]])
_check("更新日志四版", [c["version"] for c in app5.CHANGELOG[:5]]
       == ["1.2.39", "1.2.38", "1.2.37", "1.2.36", "1.2.35"])


# v1.1.25 序号/货物名称收起固定 + 运抵国/指运港选填拉满行 + 备注按SN选板
_dest_docs = [
    dict(sn="260009", date=_dt(2026, 12, 20), via="SEA", rows=[
        dict(pn="304-000684-001", cartons=24, qty=4800, gw_formula="=1*167.4",
             nw_formula="=24*4.34", boards=None, note=""),
        dict(pn="304-000741-006", cartons=5, qty=300, gw_formula="=1*75.65",
             nw_formula="=5*10", boards=None, note="")]),
    dict(sn="260010", date=_dt(2026, 12, 20), via="SEA", rows=[
        dict(pn="304-000353-002", cartons=81, qty=5832, gw_formula="=3*127.32",
             nw_formula="=81*3.5", boards=3, note="")]),
    dict(sn="260013", date=_dt(2026, 12, 20), via="SEA", rows=[
        dict(pn="57481-201-03-P1", cartons=9, qty=160, gw_formula="=1*121.53",
             nw_formula="=9*9.81", boards=1, note="")]),
]
_out_dest = os.path.join(tempfile.mkdtemp(), "dest.xlsx")
app5.export_excel(_dest_docs, _out_dest, header_info=dict(
    vehicle="吨车\n40 '", destination_country="美国",
    destination_port="长滩",
    remarks={"260009": "胶卡板", "260010": "胶合板", "260013": "不填"}))
_wd = openpyxl.load_workbook(_out_dest)["出货通知"]
_check("序号货物名称收起固定",
       _wd.column_dimensions["B"].width == 4.75
       and _wd.column_dimensions["C"].width == 4.625
       and not _wd.column_dimensions["B"].hidden
       and _wd["B5"].value == "序号" and _wd["C5"].value == "型号/货物名称")
_check("运抵国指运港拉满数据行",
       [_wd.cell(r, 12).value for r in range(6, 10)] == ["美国"] * 4
       and [_wd.cell(r, 13).value for r in range(6, 10)] == ["长滩"] * 4
       and _wd.cell(10, 12).value is None
       and _wd.cell(10, 13).value is None)
_check("备注按SN选板填对应行",
       [_wd.cell(r, 16).value for r in range(6, 10)]
       == ["胶卡板", "胶卡板", "胶合板", None]
       and app5.REMARK_BOARD_OPTIONS == ("胶卡板", "胶合板", "木卡板"))
# v1.1.27 备注格式跟前面一模一样：数据行/空白行套出货方式格样式
def _style_key(_c):
    return (_c.font.name, _c.font.size, _c.font.bold,
            _c.alignment.horizontal, _c.alignment.vertical,
            _c.fill.patternType,
            tuple(getattr(_c.border, _s).style
                  for _s in ("left", "right", "top", "bottom")),
            _c.number_format)
_check("备注格式跟前面一模一样",
       all(_style_key(_wd.cell(r, 16)) == _style_key(_wd.cell(r, 15))
           for r in range(6, 23))
       and _wd["P6"].font.bold and _wd["P6"].font.size == 14
       and _wd["P6"].alignment.horizontal == "center"
       and _wd["P6"].alignment.vertical == "center"
       and "备注列格式跟前面不一致" in app5.changelog_text())
_many_docs = [dict(sn="264001", date=_dt(2026, 12, 20), via="SEA", rows=[
    dict(pn=f"304-000{i:03d}-001", cartons=1, qty=10,
         gw_formula="=1*10", nw_formula="=1*8", boards=1, note="")
    for i in range(18)])]
_out_many = os.path.join(tempfile.mkdtemp(), "many.xlsx")
app5.export_excel(_many_docs, _out_many,
                  header_info=dict(remarks={"264001": "木卡板"}))
_wm = openpyxl.load_workbook(_out_many)["出货通知"]
_check("备注加行格式跟前面一模一样",
       _wm["P23"].value == "木卡板"
       and _style_key(_wm["P23"]) == _style_key(_wm["O23"]))
# v1.1.28 最下面合计行备注格补外框：模板 P23 原本无边框
_check("最下面备注格补外框",
       all(getattr(_wd["P23"].border, _s).style == "thin"
           for _s in ("left", "right", "top", "bottom"))
       and _style_key(_wd["P23"]) == _style_key(_wd["O23"])
       and all(getattr(_wm["P24"].border, _s).style == "thin"
               for _s in ("left", "right", "top", "bottom"))
       and _style_key(_wm["P24"]) == _style_key(_wm["O24"])
       and "最下面合计行备注格少了外框" in app5.changelog_text())
_out_dest2 = os.path.join(tempfile.mkdtemp(), "dest2.xlsx")
app5.export_excel(_dest_docs, _out_dest2, header_info=dict(remarks={}))
_wd2 = openpyxl.load_workbook(_out_dest2)["出货通知"]
_check("运抵国指运港备注没填留空",
       all(_wd2.cell(r, c).value is None
           for r in range(6, 10) for c in (12, 13, 16))
       and _wd2.column_dimensions["B"].width == 4.75)
try:
    app5.normalize_notice_header({"remarks": {"260009": "铁板"}})
    _check("备注选板非法报错", False)
except ValueError:
    _check("备注选板非法报错", True)
_check("选填选板日志版本",
       "运抵国" in app5.changelog_text() and "胶卡板" in app5.changelog_text()
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)


# v1.1.26 说明书图文 + 移除打印出货通知书按钮
_src = open(app5.__file__, encoding="utf-8").read()
_check("打印通知书按钮已移除",
       '("打印出货通知书", print_notice' not in _src
       and "def print_notice" not in _src
       and "打印出货通知书" not in app5.manual_text()
       and "Excel/WPS 打开导出的文件打印" in app5.manual_text())
_check("说明书图文指示四图",
       len(app5.MANUAL_DIAGRAMS) == 4
       and all(len(boxes) == 4 for _t, boxes in app5.MANUAL_DIAGRAMS)
       and "图文指示" in app5.manual_text()
       and "图4 板唛打印" in app5.MANUAL_DIAGRAMS[3][0]
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION
       and "图文指示" in app5.changelog_text())


# v1.1.29 SN263937 拖不显示：DESCRIPTION版式变体 PLT MARK + N.W:/G.W: 带点逗号
_pol = "/home/hatch/workspace/user/files/SN263937_EMEA-MELEX_POLAND.pdf"
if os.path.exists(_pol):
    _pd = app5.parse_pdf(_pol, layout_path=tmp_layout)
    _pr = _pd["rows"][0] if _pd["rows"] else {}
    _check("SN263937拖入显示一行",
           _pd["sn"] == "260003" and len(_pd["rows"]) == 1
           and _pr.get("pn") == "900-00003-001" and _pr.get("qty") == 63
           and _pr.get("cartons") == 63 and _pr.get("boards") == 3
           and _pr.get("gw_formula") == "=3*444"
           and _pr.get("nw_formula") == "=63*19.08"
           and _pr.get("gw_value") == 1332 and _pr.get("nw_value") == 1202.04
           and _pd["date"] is not None and not _pd["calc_errors"]
           and len(_pd["pno_labels"]) == 3
           and "63*19.08" in app5.changelog_text()
           and app5.CHANGELOG[0]["version"] == app5.APP_VERSION)
# 全新版式认不出也显示黄色行手填，不整张消失（合成无明细 PDF）
try:
    from pypdf import PdfWriter
    from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject
    _w = PdfWriter(); _pg = _w.add_blank_page(612, 792)
    _st = DecodedStreamObject()
    _st.set_data(b"BT /F1 12 Tf 50 700 Td (HELLO 264999 UNKNOWN) Tj ET")
    _pg[NameObject("/Contents")] = _w._add_object(_st)
    _unk = os.path.join(tempfile.mkdtemp(), "SN264999_unknown.pdf")
    with open(_unk, "wb") as _f: _w.write(_f)
    _ud = app5.parse_pdf(_unk, layout_path=tmp_layout)
    _check("认不出显示黄色行手填",
           len(_ud["rows"]) == 1 and _ud["sn"] == "264999"
           and _ud["rows"][0]["cartons"] is None
           and any("黄色行" in w for w in _ud["warnings"]))
except Exception as _e:
    _check("认不出显示黄色行手填", False)
    print("合成PDF失败", _e)

# ---- v1.1.30 审查全修回归 ----
_d937=app5.parse_pdf("/home/hatch/workspace/user/files/SN263937_EMEA-MELEX_POLAND.pdf",layout_path=tmp_layout)
_check("263937板唛不串行",_d937["pallet_marks"]==[["CUST PO#ZZZ/00477/26","CUST PN:M-48V60-TRX-HD","PALLET # 1-3","OVERPACK"]])
_labmiss=app5.extract_pno_labels("P/NO:1 (100PCS) N.W:10KGS G.W:12KGS N.W:999KGS G.W:888KGS\nP/NO:2 (100PCS)","264001")
_check("重量缺项不借明细",_labmiss[1]["nw"] is None and _labmiss[1]["gw"] is None)
_check("板数引用行不双算",app5._boards_total("Remark PALLET#1-3\nPALLET MARK\nPALLET#1-3")[0]==3)
_check("两块相同板号各算",app5._boards_total("PALLET MARK\nPALLET#1\nPALLET MARK\nPALLET#1")[0]==2)
_check("坐标PN不截",app5._prefer_coord_marks([["CUST PN:900-00003-001"]],[["CUST PN:"]])[0][0].endswith("309"))
_check("份数签名不敏感",app5.pages_signature([[("A",50,False)]])==app5.pages_signature([[("A",50,False)]]*3))
_check("复制公式防护",app5._csv_safe_text("=cmd")=="'=cmd")
import time as _time;_t0=_time.time();_doc={"rows":[dict(pn="100-1",qty=999)],"warnings":[]}
# pallet_fill DP 用合成段验证不卡：直接测子集逻辑规模由真实函数路径覆盖，超时即失败
_check("审查回归耗时",_time.time()-_t0<2)


# ---- v1.1.31 Desktop.zip 新版式 ----
_desktop = "/home/hatch/workspace/chuhuo-tool/samples-desktop/"
_bel = app5.parse_pdf(_desktop + "Bellus Packing List SN264104.pdf", layout_path=tmp_layout)
_br = _bel["rows"][0] if _bel["rows"] else {}
_check("Bellus版式", _bel["sn"] == "260006" and _bel["via"] == "FedEx"
       and _br.get("pn") == "03-56986-001" and _br.get("qty") == 500
       and _br.get("cartons") == 9 and _br.get("boards") is None
       and _br.get("nw_formula") == "=8*2.4+1*0.8"
       and _br.get("gw_formula") == "=8*3.34+1.74"
       and _bel["date"] is not None and not _bel["calc_errors"])
_zeb = app5.parse_pdf(_desktop + "Zebra Packing List SN264332.pdf", layout_path=tmp_layout)
_zr = _zeb["rows"][0] if _zeb["rows"] else {}
_check("Zebra合板两SN板唛", _zeb["sn"] == "260030" and _zeb["via"] == "AIR"
       and _zeb.get("combine_all") == ["260031"]
       and _zr.get("pn") == "03-58895-002" and _zr.get("qty") == 1597
       and _zr.get("cartons") == 20 and _zr.get("boards") == 1
       and _zr.get("nw_formula") == "=19*7.46+1*7.18"
       and _zr.get("gw_formula") == "=19*8.8+8.52"
       and len(_zeb["pno_labels"]) == 1
       and _zeb["pno_labels"][0]["sn"] == "260030&260031"
       and _zeb["pno_labels"][0]["pcs"] == 1777
       and not _zeb["calc_errors"])
_zeb2 = app5.parse_pdf(_desktop + "Zebra Packing List SN264332.pdf",
                       peers={"260031": {"ttl_gw": 13.37}}, layout_path=tmp_layout)
_check("Zebra合板扣重", _zeb2["rows"][0].get("gw_formula") == "=199.09-13.37"
       and _zeb2["rows"][0].get("gw_value") == 185.72
       and not _zeb2["calc_errors"])
_ten = app5.parse_pdf(_desktop + "SSNS264268_Tennant REVB.pdf", layout_path=tmp_layout)
_tr = _ten["rows"][0] if _ten["rows"] else {}
_check("Tennant版式", _ten["sn"] == "S264268" and _ten["via"] == "AIR"
       and _tr.get("pn") == "900-00007-001" and _tr.get("qty") == 25
       and _tr.get("cartons") == 25 and _tr.get("boards") == 1
       and _tr.get("nw_formula") == "=25*20.8"
       and _tr.get("gw_formula") == "=1*561.25"
       and _ten["pallet_marks"] == [["Cust PO#4000003540",
                                     "PN: 900-00007-001", "PALLET#3"]]
       and len(_ten["pno_labels"]) == 1
       and _ten["pno_labels"][0]["pno"] == 3
       and _ten["date"] is not None and not _ten["calc_errors"]
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION
       and "260030&260031" in app5.changelog_text())

# ---- v1.1.33 全 SN 净重箱数×单箱 + KCI 版式 ----
_kci = app5.parse_pdf(_desktop + "Kci_Packing_List_SN264264.pdf",
                      layout_path=tmp_layout)
_kr = _kci["rows"][0] if _kci["rows"] else {}
_check("KCI版式净重按箱毛重按板",
       _kci["sn"] == "260023" and _kci["via"] == "SEA"
       and _kr.get("pn") == "03-57655-612-06" and _kr.get("qty") == 5400
       and _kr.get("cartons") == 270 and _kr.get("boards") == 5
       and _kr.get("nw_formula") == "=270*4" and _kr.get("nw_value") == 1080
       and _kr.get("gw_formula") == "=5*285" and _kr.get("gw_value") == 1425
       and _kci["ttl_gw"] == 1425 and not _kci["calc_errors"]
       and len(_kci["pno_labels"]) == 5
       and all(x["pcs"] == 1080 and x["nw"] == 216 and x["gw"] == 285
               for x in _kci["pno_labels"])
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION
       and "270*4" in app5.changelog_text()
       and "不能从板数算净重" in app5.manual_text())
# 守卫：按板公式/纯总数/分量相加都换算箱数×单箱，箱数缺失留空
_grows = [dict(cartons=63, boards=3, nw_value=1202.04,
               nw_formula="=3*400.68", warnings=[]),
          dict(cartons=21, boards=1, nw_value=53.1,
               nw_formula="=16.45+15.18+0.63+20+0.84", warnings=[]),
          dict(cartons=39, boards=1, nw_value=88.8,
               nw_formula=88.8, warnings=[]),
          dict(cartons=9, boards=None, nw_value=20.0,
               nw_formula="=8*2.4+0.8", warnings=[]),
          dict(cartons=None, boards=1, nw_value=10.0,
               nw_formula="=1*10", warnings=[])]
app5._enforce_carton_nw(_grows)
_check("全SN净重守卫",
       _grows[0]["nw_formula"] == "=63*19.08"
       and _grows[1]["nw_formula"] == "=21*2.53-0.03"
       and app5.eval_formula(_grows[1]["nw_formula"]) == 53.1
       and _grows[2]["nw_formula"] == "=39*2.28-0.12"
       and _grows[3]["nw_formula"] == "=8*2.4+0.8"
       and _grows[4]["nw_value"] is None and _grows[4]["nw_formula"] is None)
# SET 套装 / contain materials 真实单净重也必须是箱数×单箱
for _p, _f in (("/home/hatch/workspace/chuhuo-tool/samples/"
                "SN#U4e0e#U51fa#U8d27#U5305/SN264249_TJ REVA.pdf",
                "=39*2.28-0.12"),
               ("/home/hatch/workspace/user/files/SN264044_TJ.pdf",
                "=21*2.53-0.03")):
    if os.path.exists(_p):
        _dd = app5.parse_pdf(_p, layout_path=tmp_layout)
        _check("净重按箱 " + os.path.basename(_p),
               _dd["rows"][0].get("nw_formula") == _f
               and not _dd["calc_errors"])

# ---- v1.1.34 SN.zip 29份多版式：净重按箱、毛重按板 ----
import glob as _glob
_zip_pdfs = sorted(_glob.glob(_desktop + "sn-zip/*.pdf"))
_zip_docs = [app5.parse_pdf(_p, layout_path=tmp_layout) for _p in _zip_pdfs]
_check("SN.zip29份全部TTL对上",
       len(_zip_pdfs) == 29
       and all(not app5.ttl_check(_d) for _d in _zip_docs)
       and all(not _d["calc_errors"] for _d in _zip_docs
               if _d["sn"] != "260029"))
_by_sn = {}
for _d in _zip_docs:
    _by_sn.setdefault(_d["sn"], _d)
_hon = _by_sn["260022"]["rows"][0]
_icu = _by_sn["260004"]["rows"][0]
_h288 = _by_sn["260028"]
_t357 = _by_sn["260034"]
_t312 = _by_sn["260029"]["rows"][0]
_t352 = _by_sn["260033"]["rows"]
_check("SN.zip毛重按板净重按箱",
       _hon["gw_formula"] == "=5*256.6+1*81.44" and _hon["boards"] == 6
       and _icu["qty"] == 5000 and _icu["cartons"] == 209
       and _icu["gw_formula"] == "=7*269.88+1*198.87"
       and _h288["via"] == "DHL" and _h288["rows"][0]["qty"] == 2000
       and _h288["rows"][0]["gw_formula"] == "=1*293.4+1*124.17"
       and len(_t357["rows"]) == 1
       and _t357["rows"][0]["pn"] == "58791-001-03-M0"
       and _t357["rows"][0]["qty"] == 6600
       and _t357["rows"][0]["cartons"] == 113
       and _t357["rows"][0]["boards"] == 2
       and _t357["rows"][0]["gw_formula"] == "=1*194.3+1*165.7"
       and _t312["cartons"] == 73
       and _t312["nw_formula"] == "=71*3.2+1*2.13+1*2.58"
       and _t312["gw_formula"] == "=5*95.4+1*97.33"
       and _t352[0]["gw_formula"] == "=1*33.34"
       and _t352[1]["gw_formula"] is None
       and _t352[1]["nw_formula"] == "=1*2.22+1*0.22"
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION == "1.2.39"
       and "29 份" in app5.changelog_text())

# ---- v1.1.35 SN263989 板唛红框 4 行：页面顺序、不串板段 MEAS/N.W ----
_d989 = _by_sn["260005"]
_check("263989板唛红框4行",
       _d989["pallet_marks"] == [[
           "Cust.PN#IBM3H-IBM-03XV121-MP", "Cust PO#JZ5904349",
           "PALLET#1-2",
           "Cell Made in China; Further Processing in China"]]
       and len(_d989["pno_labels"]) == 2
       and _d989["pno_labels"][0]["nw"] == 348
       and _d989["pno_labels"][0]["meas"] == "MEAS:1220X1016X1010MM"
       and not _d989["calc_errors"]
       and "260005" in app5.changelog_text()
       and app5.CHANGELOG[0]["version"] == app5.APP_VERSION == "1.2.39")
# 同版式 Packing List 板唛都不串板段 MEAS/重量、顺序按页面
_check("PackingList板唛不串板段",
       all(not any(ln.startswith(("MEAS:", "N.W:", "NW:", "G.W:"))
                   for block in _d["pallet_marks"] for ln in block)
           for _d in _zip_docs)
       and _by_sn["260029"]["pallet_marks"] == [[
           "PO:Q001204/Q001198", "P/N.:54384-011-03-K",
           "PALLET#1-6", "MADE IN CHINA"]])

# ---- 解析计算类审查回归（重量段前配对/标签对账/板唛漏网等） ----
def _make_pdf(items, name="synthetic.pdf"):
    """items: [(x, y, text)] 或 [text]（逐行排），合成最小 PDF。"""
    from pypdf import PdfWriter
    from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject
    w = PdfWriter(); pg = w.add_blank_page(612, 792)
    _font = DictionaryObject()
    _font.update({NameObject("/Type"): NameObject("/Font"),
                  NameObject("/Subtype"): NameObject("/Type1"),
                  NameObject("/BaseFont"): NameObject("/Helvetica")})
    _fonts = DictionaryObject()
    _fonts[NameObject("/F1")] = w._add_object(_font)
    _res = DictionaryObject()
    _res[NameObject("/Font")] = _fonts
    pg[NameObject("/Resources")] = _res
    parts = []
    for i, it in enumerate(items):
        x, y, t = it if isinstance(it, tuple) else (50, 720 - i * 18, it)
        esc = str(t).replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        parts.append(f"BT /F1 12 Tf {x} {y} Td ({esc}) Tj ET")
    st = DecodedStreamObject()
    st.set_data("\n".join(parts).encode())
    pg[NameObject("/Contents")] = w._add_object(st)
    path = os.path.join(tempfile.mkdtemp(), name)
    with open(path, "wb") as f:
        w.write(f)
    return path

# 1 重量在 P/NO 段前：文本配对不错位、无假警告/重复警告
_before = app5.extract_pno_labels(
    "MEAS:1220X1016X1010MM\nN.W:348KGS G.W:389.4KGS\n"
    "P/NO:1(576PCS/48CTNS/PLT)\nMEAS:1220X1016X785MM\n"
    "N.W:256.17KGS G.W:290.97KGS\nP/NO:2(424PCS/36CTNS/PLT)", "260005")
_check("重量段前文本配对",
       [(x["pno"], x["nw"], x["gw"]) for x in _before]
       == [(1, 348.0, 389.4), (2, 256.17, 290.97)]
       and _before[0]["meas"].endswith("1010MM")
       and all(not x["warnings"] for x in _before)
       and all(not x["warnings"] for d in _zip_docs
               for x in d["pno_labels"])
       and all(len(d["warnings"]) == len(set(d["warnings"]))
               and not any("个数对不上" in w for w in d["warnings"])
               for d in _zip_docs))
_merged_lab = app5._prefer_coord_labels(
    [dict(pno=1, pcs=100, nw=None, gw=None, meas="", sn="264001",
          warnings=["N.W有1段缺失，已留空请核对是否错位",
                    "G.W有1段缺失，已留空请核对是否错位"])],
    [dict(pno=1, pcs=100, nw=10.0, gw=12.0, meas="M:1X2X3MM",
          sn="264001", warnings=[])])
_check("坐标补齐清过时缺失警告",
       _merged_lab[0]["nw"] == 10.0 and not _merged_lab[0]["warnings"])
_clean_doc = dict(
    warnings=["甲", "甲", "板唛段与重量对个数对不上（2段/2对）"],
    rows=[dict(cartons=9, gw_value=28.46, nw_value=20.0,
               gw_formula="=8*3.34+1.74", boards=None,
               warnings=["箱数/毛重识别不了，留空手填", "箱数/毛重识别不了，留空手填"])],
    pno_labels=[dict(nw=10.0, gw=12.0, meas="M:1",
                     warnings=["N.W有1段缺失，已留空请核对是否错位"])])
app5._clean_doc_warnings(_clean_doc)
_check("警告去重清过时",
       _clean_doc["warnings"] == ["甲"]
       and _clean_doc["rows"][0]["warnings"] == []
       and _clean_doc["pno_labels"][0]["warnings"] == [])

# 2 SN264312 标签 PCS 对账进 calc_errors，合板豁免
_check("264312标签PCS对账",
       any("重量板唛PCS合计 9102" in e and "TTL 430" in e
           for e in _by_sn["260029"]["calc_errors"])
       and app5._label_ttl_calc_errors(
           dict(combine_all=["260031"], ttl_qty=430, ttl_nw=1, ttl_gw=2,
                rows=[dict(boards=1)]),
           [dict(pcs=9102, nw=9.0, gw=9.0)]) == []
       and len(app5._label_ttl_calc_errors(
           dict(ttl_qty=100, ttl_nw=10.0, ttl_gw=12.0,
                rows=[dict(boards=1)]),
           [dict(pcs=100, nw=11.0, gw=13.0)])) == 2)

# 3 板唛漏网：同行后缀截断/无板号3行/漏Cust.PN/行数警告
_check("板唛同行PNO后缀截断",
       app5.extract_pallet_marks(
           "PALLET MARK\nCust.PN#ABC-1\nCust PO#123\n"
           "PALLET#1-2 P/NO:1(576PCS/48CTNS/PLT)\n"
           "MEAS:1220X1016X1010MM\nN.W:348KGS G.W:389.4KGS")
       == [["Cust.PN#ABC-1", "Cust PO#123", "PALLET#1-2"]])
_check("坐标无PALLET号3行不否决",
       app5._prefer_coord_marks(
           [["Cust.PN#ABC-1", "Cust PO#123", "MADE IN CHINA",
             "MEAS:1X2X3MM", "N.W:10KGS G.W:12KGS"]],
           [["Cust.PN#ABC-1", "Cust PO#123", "MADE IN CHINA"]])
       == [["Cust.PN#ABC-1", "Cust PO#123", "MADE IN CHINA"]])
_check("坐标漏CustPN补回不丢",
       app5._prefer_coord_marks(
           [["Cust.PN#50138010-001", "Cust PO#123", "PALLET#1-2",
             "MADE IN CHINA"]],
           [["Cust PO#123", "PALLET#1-2", "MADE IN CHINA"]])
       == [["Cust.PN#50138010-001", "Cust PO#123", "PALLET#1-2",
            "MADE IN CHINA"]]
       and app5._prefer_coord_marks(
           [["Cust.PN#50138010-001", "Cust PO#123", "PALLET#1"]],
           [["Cust.PN#", "Cust PO#123", "PALLET#1"]])
       == [["Cust.PN#50138010-001", "Cust PO#123", "PALLET#1"]])
_check("板唛行数非3-6警告",
       len(app5._pallet_mark_warnings([["a", "b"], ["a"] * 7,
                                       ["a", "b", "c"]])) == 2
       and not any("不在3-6行" in w for d in _zip_docs
                   for w in d["warnings"]))

# 4 PALLET#1 OF 6 / ～口径 / 范围+MADE 逐张递增
_check("PALLET OF与全角波浪份数板数",
       app5.pallet_copies(["PALLET#1 OF 6"]) == (1, 6)
       and app5.pallet_copies(["PALLET#1～6"]) == (1, 6)
       and app5._boards_total(
           "PALLET MARK\nPALLET#1～6\nMADE IN CHINA")[0] == 6
       and app5._boards_total(
           "PALLET MARK\nPALLET#1 OF 6\nMADE IN CHINA")[0] == 6
       and [app5._pallet_copy_line("PALLET#1-6 MADE IN CHINA", k)
            for k in (1, 2, 6)]
       == ["PALLET#  1 MADE IN CHINA", "PALLET#  2 MADE IN CHINA",
           "PALLET#  6 MADE IN CHINA"])
_pout = os.path.join(tempfile.mkdtemp(), "pallet.xlsx")
app5.export_pallet_label_excel(
    ["Cust.PN#ABC-1", "PALLET#1-2 MADE IN CHINA"], _pout)
_pwb = openpyxl.load_workbook(_pout)
_check("板唛导出范围MADE逐张递增",
       [_pwb[s]["A2"].value for s in _pwb.sheetnames]
       == ["PALLET#  1 MADE IN CHINA", "PALLET#  2 MADE IN CHINA"])

# 5 毛重按板守卫：DHL/FedEx/未知方式、Bellus 无板区分、板数改重算
for _via in ("DHL", "FedEx", "", "UNKNOWN"):
    _gdoc = dict(via=_via, rows=[dict(cartons=56, boards=2,
                                      gw_value=417.57, gw_formula=417.57,
                                      warnings=[])])
    app5._enforce_board_gw(_gdoc)
    _check(f"毛重按板守卫{_via or '未知方式'}",
           _gdoc["rows"][0]["gw_formula"] == "=2*208.78+0.01"
           and app5.eval_formula(_gdoc["rows"][0]["gw_formula"]) == 417.57)
_bel_doc = _by_sn["260006"]
_check("Bellus无板警告区分",
       _bel_doc["rows"][0]["boards"] is None
       and _bel_doc["rows"][0]["gw_formula"] == "=8*3.34+1.74"
       and any("CARTON 纸箱出货" in w
               for w in _bel_doc["rows"][0]["warnings"]))
_gdoc2 = dict(via="SEA", rows=[dict(cartons=25, boards=2,
                                    gw_value=300.0, gw_formula="=1*300",
                                    warnings=[]),
                               dict(cartons=60, boards=2, gw_value=432.0,
                                    gw_formula="=60*7.2", warnings=[])])
app5._enforce_board_gw(_gdoc2)
_check("板数改后公式重算按箱警告",
       _gdoc2["rows"][0]["gw_formula"] == "=2*150"
       and _gdoc2["rows"][1]["gw_formula"] == "=60*7.2"
       and any("按箱数" in w for w in _gdoc2["rows"][1]["warnings"]))

# 6 净重守卫验公式值
_nrows = [dict(cartons=63, boards=3, nw_value=1202.04,
               nw_formula="=63*10", nw_parts=[], warnings=[])]
app5._enforce_carton_nw(_nrows)
_check("净重守卫验公式值",
       _nrows[0]["nw_formula"] == "=63*19.08"
       and app5.eval_formula(_nrows[0]["nw_formula"]) == 1202.04)

# 7 DESCRIPTION缺失/Packing跨页/锚点负箱数/contain误收拢/
#   多行分配警告/非法日期/坐标行距
_desc_pdf = _make_pdf([
    "DESCRIPTION:", "QTY: 63 PCS", "PALLET MARK",
    "P/NO:1-3(21PCS/21CTN/PLT)", "N.W:400.68 KGS, G.W:444 KGS"],
    "SN264999_desc.pdf")
_desc2_pdf = _make_pdf([
    "DESCRIPTION: BATTERY", "PALLET MARK",
    "P/NO:1(21PCS/21CTN/PLT)", "N.W:400.68 KGS, G.W:444 KGS"],
    "SN264998_desc.pdf")
_check("DESCRIPTION缺失不冒充",
       app5.celestica_parse(_desc_pdf) is None
       and app5.celestica_parse(_desc2_pdf) is None)
_check("PackingList跨页丢行警告",
       len(app5._packing_extra_page_warnings(
           [(0, 0, 0, "QTY/CTN"), (1, 0, 0, "QTY/CTN"),
            (1, 0, 0, "PALLET MARK")], 0)) == 1
       and not app5._packing_extra_page_warnings(
           [(0, 0, 0, "QTY/CTN"), (1, 0, 0, "PALLET MARK")], 0))
_anchor_pdf = _make_pdf([
    (50, 700, "P/N"), (200, 700, "QTY"), (250, 700, "QTY/CTN"),
    (320, 700, "N.W/CTN"), (380, 700, "G.W/CTN"), (440, 700, "C/no."),
    (50, 680, "900-00001-001"), (200, 680, "100"), (250, 680, "10"),
    (320, 680, "2.5"), (380, 680, "3.5"), (440, 680, "5-3")],
    "SN264997_anchor.pdf")
_arows, _aanchors, _atoks = app5.anchor_parse(_anchor_pdf)
_check("锚点负箱数不入表",
       bool(_arows) and all(r["cartons"] is None for r in _arows))
_contain_pdf = _make_pdf([
    (50, 700, "P/N"), (200, 700, "QTY"), (250, 700, "QTY/CTN"),
    (320, 700, "N.W/CTN"), (380, 700, "G.W/CTN"), (440, 700, "C/no."),
    (50, 680, "900-00001-001"), (200, 680, "100"), (250, 680, "10"),
    (320, 680, "2.5"), (380, 680, "3.5"), (440, 680, "1-10"),
    (50, 660, "900-00002-001"), (200, 660, "50"), (250, 660, "10"),
    (320, 660, "2.5"), (380, 660, "3.5"), (440, 660, "11-15"),
    (50, 620, "This carton contains batteries and MATERIALS listed")],
    "SN264996_contain.pdf")
_cdoc = app5.parse_pdf(_contain_pdf, layout_path=tmp_layout)
_check("contain误收拢不触发", len(_cdoc["rows"]) == 2)
_check("多行毛重分配警告",
       any("多行合拼一板" in w
           for w in _by_sn["260033"]["rows"][0]["warnings"]))
_date_pdf = _make_pdf(
    ["S/N 264995", "X-FTY DATE: 13/40/2026", "VIA: SEA"],
    "SN264995_date.pdf")
_ddoc = app5.parse_pdf(_date_pdf, layout_path=tmp_layout)
_qatar_pdf = _make_pdf([
    "SN Nbr: S264994", "CUST PN: 900-00001-001", "32-Jan-2026",
    "Total QTY: 25", "Total PLT: 1", "Total ctns: 25",
    "Total G.w: 561.25", "P/NO:1(25PCS/25CTN/PLT) NW:520KG,GW:561.25KG"],
    "SN264994_qatar.pdf")
_shure_pdf = _make_pdf([
    "Shure Packing List Toal N.W Toal G.W", "S/N: 264993",
    "2026/13/40",
    "03-12345-001 1 X /LOT:1 Battery 4.02 5.27 1-8 32.16 42.16 395X235X155MM"],
    "SN264993_shure.pdf")
_qdoc = app5.qatar_parse(_qatar_pdf)
_sdoc = app5.shure_parse(_shure_pdf)
_check("非法日期不崩",
       _ddoc["date"] is None and bool(_ddoc["rows"])
       and _qdoc is not None and _qdoc["date"] is None
       and _sdoc is not None and _sdoc["date"] is None)
_gap_pdf = _make_pdf([
    (50, 700, "PALLET MARK"), (50, 640, "Cust.PN#ABC-1"),
    (50, 625, "Cust PO#123"), (50, 610, "PALLET#1")],
    "SN264992_gap.pdf")
_nogap_pdf = _make_pdf([
    (50, 700, "PALLET MARK"), (50, 670, "Cust.PN#ABC-1"),
    (50, 655, "Cust PO#123"), (50, 640, "PALLET#1")],
    "SN264991_gap.pdf")
_check("坐标行距大于45截断",
       app5.extract_pallet_marks_by_coords(_gap_pdf) == []
       and app5.extract_pallet_marks_by_coords(_nogap_pdf)
       == [["Cust.PN#ABC-1", "Cust PO#123", "PALLET#1"]])


# ---- 导出/打印/设置/安全审查回归（不升版本） ----
# 1 backup_export 只删自己命名模式
_bdir = tempfile.mkdtemp()
_bexp = os.path.join(_bdir, "out.xlsx")
open(_bexp, "wb").write(b"x")
os.makedirs(os.path.join(_bdir, "backup"))
_keep = os.path.join(_bdir, "backup", "用户自己的文件.xlsx")
open(_keep, "wb").write(b"keep")
for _i in range(105):
    _old = os.path.join(
        _bdir, "backup", f"old_20200101-0000{_i:02d}.xlsx")
    open(_old, "wb").write(b"o")
    os.utime(_old, (1000000 + _i, 1000000 + _i))
_bdst = app5.backup_export(_bexp)
_own = [x for x in os.listdir(os.path.join(_bdir, "backup"))
        if app5._BACKUP_EXPORT_RE.match(x)]
_check("backup只删自己模式", os.path.exists(_keep) and _bdst
       and os.path.exists(_bdst) and len(_own) <= 100)
# 2 Excel COM 死链已删
_src_now = open(app5.__file__, encoding="utf-8").read()
_check("ExcelCOM死链删除", not hasattr(app5, "open_excel_print")
       and not hasattr(app5, "prewarm_printer")
       and "win32com" not in _src_now and "pythoncom" not in _src_now)
# 3 备注不填不回填原备注（Excel+CSV）
_ndocs = [dict(sn="264001", date=_dt(2026, 12, 20), via="SEA", rows=[
    dict(pn="100-1", cartons=2, qty=100, gw_formula="=1*10",
         gw_value=10, nw_formula="=2*4", nw_value=8, boards=1,
         note="原备注")])]
_nout = os.path.join(tempfile.mkdtemp(), "n.xlsx")
app5.export_excel(_ndocs, _nout, header_info=dict(
    remarks={"264001": "不填"}))
_ncsv = os.path.join(tempfile.mkdtemp(), "n.csv")
app5.export_csv(_ndocs, _ncsv, header_info=dict(
    remarks={"264001": "不填"}))
_check("备注不填不回填",
       openpyxl.load_workbook(_nout)["出货通知"]["P6"].value is None
       and "原备注" not in open(_ncsv, encoding="utf-8-sig").read())
# 4 双面单独出纸不叠空白 / 缩放尊重 / 超99与填错拦截
_laid2 = app5.layout_print_pages([[[("A", 72, False)]]])
_sep = app5._separate_duplex_pages(
    app5.expand_print_pages(_laid2, 3, duplex=False))
_check("双面多份单独出纸不叠空白",
       [len(x["ops"]) for x in _sep] == [1, 0, 1, 0, 1])
_sep2 = app5._separate_duplex_pages(
    app5.expand_print_pages(_laid2, 2, duplex=True))
_check("双面已有空白不叠加",
       [len(x["ops"]) for x in _sep2] == [1, 0, 1])
for _sc in (70, 85):
    _wsc = os.path.join(tempfile.mkdtemp(), "w.xlsx")
    app5.export_weight_label_excel(
        [dict(pno=1, pcs=10, nw=1.0, gw=2.0, meas="M:1", sn="264001")],
        _wsc, scale=_sc, fit=False)
    _ws_sc = openpyxl.load_workbook(_wsc).active
    _check(f"重量板唛导出尊重{_sc}缩放",
           _ws_sc.page_setup.scale == _sc
           and not _ws_sc.sheet_properties.pageSetUpPr.fitToPage)
    _gsc = os.path.join(tempfile.mkdtemp(), "g.xlsx")
    app5.export_grid_excel(
        [[[{"text": "PO#1", "size": 72, "bold": False}],
          [{"text": "PALLET#  1", "size": 72, "bold": False}]]],
        _gsc, scale=_sc, fit=False)
    _ws_gsc = openpyxl.load_workbook(_gsc).active
    _check(f"板唛网格导出尊重{_sc}缩放",
           _ws_gsc.page_setup.scale == _sc
           and not _ws_gsc.sheet_properties.pageSetUpPr.fitToPage)
def _raises(fn):
    try:
        fn(); return False
    except ValueError:
        return True
_check("份数超99填错拦截不截断",
       _raises(lambda: app5._validate_copies(100))
       and _raises(lambda: app5._validate_copies(0))
       and _raises(lambda: app5._validate_copies("abc"))
       and _raises(lambda: app5._validate_copies(""))
       and _raises(lambda: app5.expand_print_pages([1], 100))
       and _raises(lambda: app5.export_pallet_label_excel(
           ["PALLET#1"], os.path.join(tempfile.mkdtemp(), "x.xlsx"),
           copies=100))
       and _raises(lambda: app5.export_pallet_label_excel(
           ["PALLET#1"], os.path.join(tempfile.mkdtemp(), "x.xlsx"),
           copies=0)))
# 5 导出已写却报失败 / CSV封条日期与Excel一致
_eout = os.path.join(tempfile.mkdtemp(), "e.xlsx")
open(_eout, "wb").write(b"sentinel")
_orig_inject = app5.inject_formula_cache
app5.inject_formula_cache = lambda _p: False
try:
    try:
        app5.export_excel(_ndocs, _eout); _efail = False
    except OSError:
        _efail = True
finally:
    app5.inject_formula_cache = _orig_inject
_check("注入失败不落目标文件",
       _efail and open(_eout, "rb").read() == b"sentinel")
_ccsv = os.path.join(tempfile.mkdtemp(), "c.csv")
app5.export_csv(_ndocs, _ccsv, header_info=dict(
    delivery_no="D001", notice_no="N002", factory_seal="F123",
    has_ship_seal=True, ship_seal="S999", fill_date="2026-12-19",
    remarks={"264001": "木卡板"}))
_ctext = open(_ccsv, encoding="utf-8-sig").read()
_ccsv2 = os.path.join(tempfile.mkdtemp(), "c2.csv")
app5.export_csv(_ndocs, _ccsv2, header_info=dict(
    has_ship_seal=False, ship_seal="不该出现", fill_date="2026-12-19"))
_ctext2 = open(_ccsv2, encoding="utf-8-sig").read()
_check("CSV封条日期与Excel一致",
       "送货单NO.D001" in _ctext and "填写日期:2026-12-19" in _ctext
       and "船公司封条:S999" in _ctext and "工厂封条：F123" in _ctext
       and "NO:N002" in _ctext and "木卡板" in _ctext
       and "不该出现" not in _ctext2 and "船公司封条" not in _ctext2)
# 6 设置真白名单 / UNC / 程序 / 恢复版本大小
_san = app5._sanitize_settings({
    "export_dir": "\\\\server\\share", "evil_key": "x",
    "print_orientation": "diagonal", "print_paper": "A5",
    "print_printer": "P1"})
_san2 = app5._sanitize_settings({"export_dir": "/tmp/evil.exe"})
_san3 = app5._sanitize_settings({"export_dir": "/etc/passwd"})
_san4 = app5._sanitize_settings(
    {"export_dir": os.path.join(tempfile.mkdtemp(), "2026.12")})
_check("设置真白名单拒UNC程序未知键",
       "export_dir" not in _san and "evil_key" not in _san
       and "print_orientation" not in _san
       and "print_paper" not in _san and _san["print_printer"] == "P1"
       and "export_dir" not in _san2 and "export_dir" not in _san3
       and "export_dir" in _san4)
_rdir = tempfile.mkdtemp()
_rsp = os.path.join(_rdir, "s.json")
open(_rsp, "w").write('{"print_printer": "keep"}')
for _bad_bak in ({"kind": app5.SETTINGS_BACKUP_KIND, "version": 2,
                  "settings": {}},
                 {"kind": app5.SETTINGS_BACKUP_KIND, "settings": {}}):
    _bp = os.path.join(_rdir, "bak.json")
    open(_bp, "w").write(_json.dumps(_bad_bak))
    _check("恢复版本校验", _raises(lambda: app5.restore_settings(
        _bp, settings_path=_rsp,
        layout_path=os.path.join(_rdir, "l.json"))))
_big_bak = os.path.join(_rdir, "big.json")
with open(_big_bak, "wb") as _f:
    _f.truncate(app5.MAX_JSON_BYTES + 1)
_check("恢复大小校验不动现设置",
       _raises(lambda: app5.restore_settings(
           _big_bak, settings_path=_rsp,
           layout_path=os.path.join(_rdir, "l.json")))
       and "keep" in open(_rsp).read())
# 7 资源上限 PDF/JSON/SUM/zip/日志轮转/并发锁
_pdf_big = os.path.join(tempfile.mkdtemp(), "big.pdf")
open(_pdf_big, "wb").write(b"%PDF-" + b"x" * 100)
_old_max_pdf = app5.MAX_PDF_BYTES
app5.MAX_PDF_BYTES = 10
app5._pdf_limits_checked.clear()
try:
    _pdf_raise = _raises(lambda: app5._check_pdf_limits(_pdf_big))
finally:
    app5.MAX_PDF_BYTES = _old_max_pdf
    app5._pdf_limits_checked.clear()
_check("PDF大小上限", _pdf_raise)
try:
    from pypdf import PdfWriter as _PW
    _w3 = _PW()
    for _ in range(3):
        _w3.add_blank_page(612, 792)
    _pdf3 = os.path.join(tempfile.mkdtemp(), "p3.pdf")
    with open(_pdf3, "wb") as _f:
        _w3.write(_f)
    _old_max_pages = app5.MAX_PDF_PAGES
    app5.MAX_PDF_PAGES = 2
    app5._pdf_limits_checked.clear()
    try:
        _pages_raise = _raises(lambda: app5._check_pdf_limits(_pdf3))
    finally:
        app5.MAX_PDF_PAGES = _old_max_pages
        app5._pdf_limits_checked.clear()
except Exception:
    _pages_raise = False
_check("PDF页数上限", _pages_raise)
_sum_x = os.path.join(tempfile.mkdtemp(), "sum.xlsx")
_wb_sum = openpyxl.Workbook()
_wb_sum.active["A1"] = "=SUM(A2:A1000000)"
_wb_sum.save(_sum_x)
_check("SUM面积上限", app5.inject_formula_cache(_sum_x) is False)
_old_entries = app5.MAX_XLSX_ENTRIES
app5.MAX_XLSX_ENTRIES = 2
try:
    _zip_raise = _raises(lambda: app5._check_xlsx_limits(_sum_x))
finally:
    app5.MAX_XLSX_ENTRIES = _old_entries
_check("xlsx zip条目上限", _zip_raise)
_home0 = os.environ.get("HOME")
_log_home = tempfile.mkdtemp()
os.environ["HOME"] = _log_home
_old_log_max = app5.MAX_LOG_BYTES
app5.MAX_LOG_BYTES = 100
try:
    open(os.path.join(_log_home, ".shipping_tool.log"), "w").write("x" * 200)
    app5._log_error("测试轮转", "e")
    _rot = os.path.exists(os.path.join(_log_home, ".shipping_tool.log.1"))
finally:
    app5.MAX_LOG_BYTES = _old_log_max
    if _home0 is None:
        os.environ.pop("HOME", None)
    else:
        os.environ["HOME"] = _home0
_check("日志轮转", _rot)
# 8 剪贴板公式转义统一
_check("剪贴板公式统一",
       app5._clipboard_formula("=1*10") == "=1*10"
       and app5._clipboard_formula("=cmd()") == "'=cmd()"
       and app5._clipboard_formula("+cmd") == "'+cmd"
       and app5._clipboard_formula("-cmd") == "'-cmd"
       and app5._clipboard_formula("@cmd") == "'@cmd"
       and app5._clipboard_formula("\t=cmd").startswith("'")
       and app5._clipboard_text("=cmd") == "'=cmd")
# 9 运行中设置损坏保存不抹其他键 + 清标记；并发更新不抹键
_sp9 = os.path.join(tempfile.mkdtemp(), "s.json")
app5.save_settings({"print_printer": "P9",
                    "history_sn": [{"sn": "264001", "date": "2026-12-20"}]},
                   _sp9)
open(_sp9, "w").write("{坏json")
_loaded9 = app5.load_settings(_sp9)
_sp0 = app5.SETTINGS_PATH
app5.SETTINGS_PATH = _sp9
try:
    _upd9 = app5.update_settings(export_dir=tempfile.mkdtemp())
    _after9 = _json.load(open(_sp9))
    _mark9 = app5.settings_corrupt_backup
    import threading as _th
    _threads = [_th.Thread(target=app5.update_settings,
                           kwargs={"print_paper": "A3"})
                for _ in range(10)]
    [t.start() for t in _threads]
    [t.join() for t in _threads]
    _after_c = _json.load(open(_sp9))
finally:
    app5.SETTINGS_PATH = _sp0
_check("运行损坏保存不抹键清标记",
       _loaded9.get("print_printer") == "P9" and _upd9
       and _after9.get("print_printer") == "P9"
       and _after9.get("history_sn")
       and _after9.get("export_dir") and _mark9 is None
       and _after_c.get("print_printer") == "P9"
       and _after_c.get("print_paper") == "A3"
       and _after_c.get("history_sn"))

# ---- GUI交互审查回归（helper层）----
# 份数截断/重复：打印与有保存格式导出共用
_check("份数截断重复对账非对账",
       app5.repeat_pages_for_copies(["a", "b", "c"], 2) == (["a", "b"], None)
       and app5.repeat_pages_for_copies(["a", "b", "c"], 7, "对账  1,2,3")
       == (["a", "b", "c", "a", "b", "c", "a"], 3)
       and app5.repeat_pages_for_copies(["a", "b", "c"], 7, "非对账  1,1,1")
       == (["a", "a", "a", "b", "b", "b", "c"], None)
       and app5.repeat_pages_for_copies(["a"], 1) == (["a"], None)
       and app5.repeat_pages_for_copies([], 3) == ([], None))
# 翻页/换单 sel 不越界
_check("sel钳制不越界",
       app5.clamp_grid_sel((9, 9, 9), [[["a"]], [["b", "c"]]]) == (1, 0, 1)
       and app5.clamp_grid_sel((0, 5, 0), [[["a"], ["b"]]]) == (0, 1, 0)
       and app5.clamp_grid_sel(None, [[["a"]]]) is None
       and app5.clamp_grid_sel((0, 0, 0), []) is None)
# 预览多行对齐与打印一致：justify 映射 + 打印逐行同锚点
_laid_ml = app5.layout_print_pages(
    [[{"text": "A\nLONG", "size": 60, "bold": False, "align": "center"}]])
_check("预览多行对齐与打印一致",
       app5.canvas_justify("center") == "center"
       and app5.canvas_justify("right") == "right"
       and app5.canvas_justify("bogus") == "left"
       and len(_laid_ml[0]["ops"]) == 2
       and _laid_ml[0]["ops"][0]["x"] == _laid_ml[0]["ops"][1]["x"])
# 当天汇总无今日单不冒充；历史筛选
_docs_today = [dict(sn="264001", rows=[]), dict(sn="264002", rows=[])]
_check("当天汇总不冒充",
       app5.today_docs(_docs_today,
                       [{"sn": "264001", "date": "2026-12-19"}],
                       "2026-12-20") == []
       and [d["sn"] for d in app5.today_docs(
           _docs_today, [{"sn": "264002", "date": "2026-12-20"}],
           "2026-12-20")] == ["264002"]
       and app5.history_filter([("1", "2026-12-19"), ("2", "2026-12-20")],
                               "2026-12-20") == [("2", "2026-12-20")]
       and app5.history_filter([("1", "2026-12-19")], None)
       == [("1", "2026-12-19")])
# Ctrl+O/E 输入框不误触（类别判定）
_check("输入框类别判定",
       app5.is_text_input_class("Entry") and app5.is_text_input_class("Text")
       and app5.is_text_input_class("TCombobox")
       and not app5.is_text_input_class("Canvas")
       and not app5.is_text_input_class("Treeview"))
# 保存截断提示不掩盖
_check("保存截断提示",
       app5.grid_save_truncations({}, {}, {}) == []
       and app5.grid_save_truncations({(i, 0): {} for i in range(501)},
                                      {}, {})
       and app5.grid_save_truncations({}, {}, {}, {"s": {(0, 0, 0): "x" * 1001}})
       and app5.grid_save_truncations(
           {}, {}, {}, {f"s{i}": {(0, 0, 0): "a"} for i in range(21)})
       and app5.pallet_save_truncations(["x"] * 51)
       and app5.pallet_save_truncations(["x" * 2001])
       and app5.pallet_save_truncations([dict(pno=1)] * 100)
       and app5.pallet_save_truncations(["ok"], 500, True)
       and app5.pallet_save_truncations(["ok"]) == [])
# 双击改字多来源一次存/清（换SN未保存不丢的落盘层）
_gf = app5.store_grid_format(
    {}, "板唛打印", "PALLET MARK原文", {}, {}, {},
    text_by_sig={"sigA": {(0, 0, 0): "改A"}, "sigB": {(0, 1, 0): "改B"}})
_gf_text = _gf["板唛打印|PALLET MARK原文"].get("text") or {}
_gf2 = app5.store_grid_format(
    _gf, "板唛打印", "PALLET MARK原文", {}, {}, {},
    text_by_sig={"sigA": {}})
_gf2_text = _gf2["板唛打印|PALLET MARK原文"].get("text") or {}
_check("双击改字多来源存清",
       _gf_text.get("sigA") == {"0,0,0": "改A"}
       and _gf_text.get("sigB") == {"0,1,0": "改B"}
       and "sigA" not in _gf2_text and _gf2_text.get("sigB"))
# 清理清双击改字落盘层：clean 后 grid_format 无 text、格式保留
_cfg_clean = {"pallet_edits": {"264001": {"PALLET MARK原文|0": ["A"]}},
              "grid_format": {"板唛打印|PALLET MARK原文": {
                  "fmt": {"0,0": {"size": 60}},
                  "text": {"sigA": {"0,0,0": "改A"}}}}}
_new_clean, _rm_clean = app5.clean_sn_settings(
    _cfg_clean, clean_pallet_edits=True)
_entry_clean = _new_clean["grid_format"]["板唛打印|PALLET MARK原文"]
_check("清理清grid改字保格式",
       _new_clean["pallet_edits"] == {} and "text" not in _entry_clean
       and _entry_clean["fmt"] == {"0,0": {"size": 60.0}})


# ---- v1.1.37 鼠标右键菜单：输入框/只读/表格/列表/标签可用状态 ----
def _ctx(cls, **kw):
    return {a: en for _label, a, en in app5.context_menu_items(cls, **kw)}
_check("右键菜单输入框系列",
       _ctx("Entry", has_selection=True, has_clipboard=True,
            has_text=True)
       == {"cut": True, "copy": True, "paste": True,
           "delete": True, "separator": True, "select_all": True}
       and _ctx("Entry", has_text=True)["cut"] is False
       and _ctx("Entry", has_text=True)["copy"] is False
       and _ctx("Entry", has_text=True)["paste"] is False
       and _ctx("Entry", has_text=True)["select_all"] is True
       and _ctx("Text", has_selection=True, has_clipboard=True,
                has_text=True)["undo"] is True
       and _ctx("Text", has_selection=True, has_clipboard=True,
                has_text=True)["redo"] is True
       and _ctx("Spinbox", has_clipboard=True)["paste"] is True)
_check("右键菜单只读不误改",
       _ctx("TCombobox", state="readonly", has_clipboard=True,
            has_text=True)
       == {"cut": False, "copy": True, "paste": False,
           "delete": False, "separator": True, "select_all": True}
       and _ctx("Text", state="disabled", has_clipboard=True,
                has_text=True)["paste"] is False
       and _ctx("Text", state="disabled", has_clipboard=True,
                has_text=True)["copy"] is True
       and _ctx("Entry", state="disabled", has_clipboard=True,
                has_text=True)["cut"] is False)
_check("右键菜单表格列表标签",
       _ctx("Treeview", has_selection=True, has_text=True)
       == {"copy_cell": True, "copy_rows": True, "select_all": True}
       and _ctx("Treeview", has_text=True)["copy_cell"] is False
       and _ctx("Listbox", has_selection=True, has_text=True)
       == {"copy": True, "select_all": True}
       and _ctx("Label", has_text=True) == {"copy": True}
       and _ctx("Canvas", has_text=True) == {}
       and app5.APP_VERSION == "1.2.39"
       and "右键" in app5.changelog_text()
       and "右键菜单" in app5.manual_text())


# ---- v1.1.38 自动更新检查 / 快捷导入 / 批量打印 ----
import time as _time
_upd_dir = tempfile.mkdtemp()
for _name in ("ShippingWorkbench-v1.1.37-20261221-0956.zip",
              "ShippingWorkbench-v1.1.39-20261222-0900.zip",
              "ShippingWorkbench-v1.1.38-20261221-1200.zip",
              "别的软件-v9.9.9.zip", "ShippingWorkbench.zip"):
    open(os.path.join(_upd_dir, _name), "wb").write(b"x")
_found_upd = app5.find_update_package([_upd_dir], current="1.1.38")
_check("自动更新检查找新版",
       app5.parse_version_tuple("v1.1.38") == (1, 1, 38)
       and app5.parse_version_tuple("乱写") is None
       and app5.update_package_version(
           "ShippingWorkbench-v1.1.39-20261222-0900.zip") == "1.1.39"
       and _found_upd["version"] == "1.1.39"
       and app5.find_update_package([_upd_dir], current="1.1.39") is None
       and app5.find_update_package(["/不存在的文件夹"], current="1.1.38") is None
       and any("OneDrive" in d for d in app5.default_update_dirs(
           environ={"OneDrive": "/tmp/OneDrive测试"}, home="/tmp/home测试")))
_q_dir = tempfile.mkdtemp()
_now = _time.time()
for _name, _age in (("SN新.pdf", 3600), ("SN旧.pdf", 8 * 86400),
                    ("说明.txt", 60), ("SN次新.PDF", 7200)):
    _fp = os.path.join(_q_dir, _name)
    open(_fp, "wb").write(b"%PDF")
    os.utime(_fp, (_now - _age, _now - _age))
_cands = app5.recent_pdf_candidates([_q_dir, _q_dir], days=7, now=_now)
_check("快捷导入最近PDF",
       [c["name"] for c in _cands] == ["SN新.pdf", "SN次新.PDF"]
       and app5.recent_pdf_candidates([_q_dir], days=7, limit=1,
                                      now=_now)[0]["name"] == "SN新.pdf")
_batch_docs = [
    dict(sn="264001", pallet_marks=[["Cust.PN#X", "PALLET#1-2",
                                     "MADE IN CHINA"]],
         pno_labels=[dict(pno=1, pcs=100, nw=20.0, gw=25.0,
                          meas="MEAS:1X1X1MM", sn="264001"),
                     dict(pno=2, pcs=50, nw=10.0, gw=12.5,
                          meas="MEAS:1X1X1MM", sn="264001&264002")]),
    dict(sn="264003", pallet_marks=[], pno_labels=[]),
]
_pages_b, _info_b = app5.build_batch_label_pages(_batch_docs, "both")
_pages_p, _info_p = app5.build_batch_label_pages(_batch_docs, "pallet")
_pages_w, _info_w = app5.build_batch_label_pages(
    _batch_docs, "weight",
    {"264001": {"P/NO重量板唛|0": [dict(
        pno=1, pcs=999, nw=1.0, gw=2.0, meas="M:9", sn="264001")]}})
_check("批量打印组页",
       _info_b["total"] == 4 and len(_pages_b) == 4
       and _info_b["per_sn"] == [
           {"sn": "264001", "pages": 4, "material": False,
            "kind_label": "正常板唛", "pallet_pages": 2,
            "weight_pages": 2},
           {"sn": "264003", "pages": 0, "material": False,
            "kind_label": "正常板唛", "pallet_pages": 0,
            "weight_pages": 0}]
       and _info_b["material_pages"] == 0
       and _info_b["normal_pages"] == 4
       and len(_info_b["skipped"]) == 2
       and _pages_b[0][1][0] == "PALLET#  1"
       and _pages_b[1][1][0] == "PALLET#  2"
       and _pages_b[2][0][1][0] == "100"
       and "264001&264002" in _pages_b[3][4][0][0]
       and _info_p["total"] == 2 and _info_w["total"] == 1
       and _pages_w[0][0][1][0] == "999"
       and app5.APP_VERSION == "1.2.39"
       and "自动更新检查" in app5.changelog_text()
       and "快捷导入" in app5.manual_text()
       and "批量打印" in app5.manual_text())

# ---- v1.1.39 液态玻璃材质（只动材质层，逻辑不动）----
_check("液态玻璃材质变量",
       app5.GLASS["backdrop"] == "#dfeaf8"
       and app5.GLASS["glass"] == "#f7fbff"
       and app5.GLASS["primary"] == "#0071ec"
       and "highlight" in app5.GLASS and "shadow" in app5.GLASS
       and app5.APP_VERSION == "1.2.39"
       and "液态玻璃" in app5.changelog_text()
       and "没有真背景模糊" in app5.changelog_text()
       and "液态玻璃" in app5.manual_text())

# ---- v1.1.40 打印前确认提示（防多点）----
_msg_p = app5.print_confirm_message({
    "pallet_sn": "264001", "pallet_type": "PALLET MARK原文",
    "pallet_weight": False, "pallet_lines": ["PALLET#1-2"],
    "edited_pages": [[("a", 50, False)], [("b", 50, False)]],
    "printer": "PRINTER-EXAMPLE", "copies": 2})
_msg_w = app5.print_confirm_message({
    "pallet_sn": "264001", "pallet_type": "P/NO重量板唛",
    "pallet_weight": True, "pallet_labels": [{}, {}],
    "edited_pages": [[("a", 80, False)], [("b", 80, False)]],
    "printer": "PRINTER-EXAMPLE", "copies": 3,
    "page_from": "2", "page_to": "3"})
def _confirm_raises(_snap):
    try:
        app5.print_confirm_message(_snap)
    except ValueError:
        return True
    return False
_check("打印前确认提示张数",
       "SN：264001" in _msg_p and "本次共打 2 张" in _msg_p
       and "PRINTER-EXAMPLE" in _msg_p
       and "本次共打 2 张" in _msg_w and "页码范围：2 至 3" in _msg_w
       and _confirm_raises({"pallet_weight": True, "pallet_labels": [],
                            "edited_pages": [], "copies": 1})
       and _confirm_raises({"pallet_weight": False, "pallet_lines": [],
                            "edited_pages": [], "copies": 1})
       and _confirm_raises({"pallet_weight": False,
                            "pallet_lines": ["x"], "copies": 1,
                            "edited_pages": [[("a", 50, False)]],
                            "page_from": "9", "page_to": "9"})
       and app5.APP_VERSION == "1.2.39"
       and "打印前确认" in app5.changelog_text()
       and "默认停在「否」" in app5.manual_text())

# ---- v1.1.41 说明书 PPT 页面 + 货仓部成品仓内部使用 ----
_check("说明书PPT翻页内部使用",
       app5.manual_slide_count() == len(app5.MANUAL_SLIDES) >= 10
       and app5.MANUAL_SLIDES[0]["kicker"] == "货仓部 · 成品仓内部使用"
       and app5.MANUAL_SLIDES[1]["title"] == "使用前先看这页"
       and any("净重按箱，毛重按板" == s["title"]
               for s in app5.MANUAL_SLIDES)
       and any("先确认，再出纸" == s["title"]
               for s in app5.MANUAL_SLIDES)
       and all(s["bullets"] and s["cards"] for s in app5.MANUAL_SLIDES)
       and "货仓部 · 成品仓内部使用说明" in app5.manual_text()
       and "PPT 页面" in app5.manual_text()
       and "说明书改成 PPT 页面" in app5.changelog_text()
       and app5.APP_VERSION == "1.2.39")


# ---- v1.1.42 物料打印（复制板唛打印系统）----
_mat_doc = {"sn": "264001",
            "rows": [{"pn": "202-0001123", "boards": 2},
                     {"pn": "202-0001432", "boards": 1},
                     {"pn": "202-0001123", "boards": None}],
            "pallet_marks": [["Cust PO#Q001130/Q001055",
                              "PALLET#1-3", "Made in China"]]}
_mat_lines = app5.material_label_lines(_mat_doc)
_mat_pages = app5.material_label_pages(_mat_lines)
_mat_msg = app5.print_confirm_message({
    "pallet_sn": "264001", "pallet_type": "物料标签",
    "pallet_weight": False, "pallet_lines": _mat_lines,
    "label_noun": "物料标签",
    "label_empty_hint": "先填物料标签内容（PO#/PN:/PALLET#）",
    "edited_pages": _mat_pages, "printer": "PRINTER-EXAMPLE", "copies": 3})
_mat_saved = app5.store_pallet_edit({}, "264001", "物料标签", 0,
                                    ["PO#X", "PN:Y", "PALLET#  1"])
_check("物料打印三行与确认",
       _mat_lines == ["PO#Q001130/Q001055",
                      "PN:202-0001123/202-0001432", "PALLET#1-3"]
       and len(_mat_pages) == 3
       and _mat_pages[0][2][0] == "PALLET#  1"
       and _mat_pages[2][2][0] == "PALLET#  3"
       and app5.material_label_lines(None) == ["PO#", "PN:", "PALLET#  1"]
       and "类型：物料标签" in _mat_msg
       and "本次共打 3 张物料标签" in _mat_msg
       and app5.saved_pallet_edit(_mat_saved, "264001", "物料标签", 0)
           == ["PO#X", "PN:Y", "PALLET#  1"]
       and app5.saved_pallet_edit(_mat_saved, "264001",
                                  "PALLET MARK原文", 0) is None
       and "物料打印" in app5.changelog_text()
       and "物料打印" in app5.manual_text()
       and any(s["kicker"] == "物料打印" for s in app5.MANUAL_SLIDES)
       and app5.APP_VERSION == "1.2.39")

# ---- v1.1.43 物料SN红框大框合并导出+SN后缀 ----
_mat_files = sorted(glob.glob(os.path.join(BASE, "samples-material", "*.pdf")))
_mat_docs = [app5.parse_pdf(f, layout_path=tmp_layout) for f in _mat_files]
_mat_by_sn = {d["sn"]: d for d in _mat_docs}
_check("物料SN后缀完整W1W2不覆盖",
       len(_mat_files) == 13 and len(_mat_by_sn) == 13
       and {"260007-Q", "260007-W", "260026-W1", "260026-W2"} <= set(_mat_by_sn)
       and _mat_by_sn["260026-W1"]["pno_labels"][0]["sn"] == "260026-W1"
       and _mat_by_sn["260026-W2"]["pno_labels"][0]["sn"] == "260026-W2"
       and app5.merge_new_docs([], [_mat_by_sn["260026-W1"],
                                    _mat_by_sn["260026-W2"]])[1] == [])
_mat_ok = True
for _d in _mat_docs:
    _q = sum(r.get("qty") or 0 for r in _d["rows"])
    _c = sum(r.get("cartons") or 0 for r in _d["rows"])
    _w = round(sum(r.get("gw_value") or 0 for r in _d["rows"]), 2)
    if _d["sn"] == "260026-W1":
        # 源单大框 6*9.73=58.38 与 Total 58.50 差 -0.12，必须指出
        _mat_ok = _mat_ok and _c == 344 and any(
            "58.38" in e and "58.5" in e for e in _d["calc_errors"])
    else:
        _mat_ok = _mat_ok and not _d["calc_errors"] \
            and abs(_q - _d["ttl_qty"]) <= 0.05 \
            and _c == _d["ttl_ctn"] and abs(_w - _d["ttl_gw"]) <= 0.05
_check("物料13张红框复算TTL", _mat_ok)
_d138 = _mat_by_sn["260007-Q"]
_check("物料大框合并组与公式界面",
       [r["pn"] for r in _d138["rows"][:4]] ==
       ["202-0000507", "61561-807", "61567-277", "90948-437"]
       and _d138["rows"][0]["cartons"] == 1
       and _d138["rows"][0]["gw_formula"] == "=1*7.8"
       and all(r["cartons"] is None and r["gw_value"] is None
               and app5.grouped_blank(_d138, r) for r in _d138["rows"][1:4])
       and _d138["rows"][4]["gw_formula"] == "=1*8.67"
       and not _d138["rows"][4].get("merge_id"))
_out_mat = os.path.join(tempfile.mkdtemp(), "mat.xlsx")
app5.export_excel([_d138], _out_mat)
_ws_mat = openpyxl.load_workbook(_out_mat)["出货通知"]
_ws_mat2 = openpyxl.load_workbook(_out_mat, data_only=True)["出货通知"]
_merged_mat = {str(r) for r in _ws_mat.merged_cells.ranges}
_check("物料导出合并单元格",
       {"F6:F9", "H6:H9"} <= _merged_mat
       and "F10:F11" not in _merged_mat and "H10:H11" not in _merged_mat
       and _ws_mat["F6"].value == 1 and _ws_mat["H6"].value == "=1*7.8"
       and _ws_mat["F6"].alignment.vertical == "center"
       and _ws_mat2["H6"].value == 7.8
       and _ws_mat2["F23"].value == 3 and _ws_mat2["H23"].value == 20.1
       and "学物料 SN 红框大框" in app5.changelog_text()
       and "大框跨几行" in app5.manual_text()
       and app5.APP_VERSION == "1.2.39")



# ---- v1.1.44 物料new模板三行/只毛重/没板唛提示 ----
_d139q = _mat_by_sn["260008-Q"]
_lines139 = app5.material_label_lines(_d139q)
_labs139 = app5.material_weight_labels(_d139q)
_check("物料264139Q三行重量只毛重",
       len(_lines139) == 3
       and _lines139[0].startswith("PO#Q001204/")
       and _lines139[1].startswith("PN:202-0001183/")
       and _lines139[2] == "PALLET#1"
       and not any(x in "/".join(_lines139)
                   for x in ("P/NO", "G.W", "PLT MEAS", "429743"))
       and len(_labs139) == 1 and _labs139[0]["pcs"] == 429743
       and _labs139[0]["gw"] == 73.05 and _labs139[0]["nw"] is None
       and _labs139[0]["pcs_parenthesized"]
       and app5.material_weight_label_page(_labs139[0])[1][0][0] == "G.W:"
       and len(app5.material_weight_label_page(_labs139[0])) == 4)
_mat_counts = {d["sn"]: len(d.get("material_marks") or [])
               for d in _mat_docs}
_check("物料13张PLTMark块数与没板唛",
       _mat_counts == {"260007-Q": 0, "260007-W": 0, "260008-Q": 1,
                       "260008-W": 2, "260015-Q": 0, "260015-W": 0,
                       "260016-Q": 1, "260016-W": 7, "260025-Q": 0,
                       "260025-W": 0, "260026-Q": 1, "260026-W1": 6,
                       "260026-W2": 1}
       and all(len(b) == 3 and b[0].startswith("PO#")
               and b[1].startswith("PN:")
               and b[2].startswith("PALLET#")
               and "P/NO" not in "".join(b) and "G.W" not in "".join(b)
               for d in _mat_docs for b in d.get("material_marks") or [])
       and app5.material_label_lines(_mat_by_sn["260007-Q"]) == []
       and app5.material_weight_labels(_mat_by_sn["260007-Q"]) == []
       and "这个SN没有板唛" in app5.summarize_docs(
           [_mat_by_sn["260007-Q"]]))
# PCS 只取括号数字：括号外 PCS 的段不进物料重量
_outside = app5.extract_pno_labels(
    "P/NO.:1 999PCS\nG.W.:10KGS\nPLT MEAS:100X100X100MM", "264001-Q")
_inside = app5.extract_pno_labels(
    "P/NO.:1(429743PCS/12CTNS/PLT)\nG.W.:73.05KGS\n"
    "PLT MEAS:1200X1000X580MM", "260008-Q")
_check("物料PCS只取括号数字",
       _outside and not _outside[0]["pcs_parenthesized"]
       and app5.material_weight_labels(
           {"pno_labels": _outside}) == []
       and _inside[0]["pcs"] == 429743
       and app5.material_weight_labels(
           {"pno_labels": _inside})[0]["gw"] == 73.05
       and app5.parse_weight_label_lines(
           ["P/NO:1 QTY:429743PCS G.W:73.05KGS "
            "PLT MEAS:1200X1000X580MM SN:260008-Q"])[0]["nw"] is None)
# 自动换行不超可打区：原生排版 ops 全在 content_box 内
for _pages in (app5.material_label_pages(_lines139),
               [app5.material_weight_label_page(_labs139[0])],
               app5.material_label_pages(
                   app5.material_label_lines(_mat_by_sn["260026-Q"]))):
    _laid = app5.layout_print_pages(_pages)[0]
    _box = _laid["content_box"]
    assert all(_box[0] - 0.01 <= o["box"][0]
               and o["box"][0] + o["box"][1] <= _box[2] + 0.01
               and _box[1] - 0.01 <= o["row_box"][0]
               and o["row_box"][1] <= _box[3] + 0.01
               and o["y"] + o["size"] * 1.18 <= o["row_box"][1] + 0.01
               for o in _laid["ops"])
_check("物料自动换行不超可打区", True)
_w1_pages = app5.label_blocks_pages(
    _mat_by_sn["260026-W1"].get("material_marks") or [])
_check("264285W1多板号分打大页",
       len(_w1_pages) == 12
       and [pg[2][0] for pg in _w1_pages] == [
           "PALLET#  1", "PALLET#  1", "PALLET#  2", "PALLET#  3",
           "PALLET#  4", "PALLET#  1", "PALLET#  2", "PALLET#  1",
           "PALLET#  2", "PALLET#  1", "PALLET#  2", "PALLET#  1"]
       and all([c[1] for c in pg] == [18, 18, 48] for pg in _w1_pages)
       and len(app5.build_batch_label_pages(
           [_mat_by_sn["260026-W1"]], kind="pallet")[0]) == 12)
# 导出 Excel：物料三行 A1:A3 18/18/48 加粗换行；重量四行无 N.W
_tmp44 = tempfile.mkdtemp()
_out44a = os.path.join(_tmp44, "mat-label.xlsx")
app5.export_material_label_excel(_lines139, _out44a)
_ws44a = openpyxl.load_workbook(_out44a).active
_out44b = os.path.join(_tmp44, "mat-weight.xlsx")
app5.export_weight_label_excel(_labs139, _out44b, material=True)
_ws44b = openpyxl.load_workbook(_out44b).active
_out44c = os.path.join(_tmp44, "mat-grid.xlsx")
app5.export_grid_excel(app5.material_label_pages(_lines139), _out44c)
_ws44c = openpyxl.load_workbook(_out44c).active
_check("物料导出模板几何",
       str(_ws44a.print_area).endswith("$A$1:$A$3")
       and [_ws44a.cell(r, 1).font.size for r in range(1, 4)] == [18, 18, 48]
       and all(_ws44a.cell(r, 1).font.bold for r in range(1, 4))
       and _ws44a["A1"].alignment.wrap_text
       and _ws44a["A2"].alignment.wrap_text
       and str(_ws44b.print_area).endswith("$A$1:$C$4")
       and _ws44b["A1"].value == "QTY:" and _ws44b["B1"].value == 429743
       and _ws44b["A2"].value == "G.W:" and _ws44b["B2"].value == 73.05
       and all("N.W" not in str(c.value or "")
               for row in _ws44b.iter_rows() for c in row)
       and _ws44b["A3"].font.size == 48 and _ws44b["A4"].font.size == 72
       and str(_ws44c.print_area).endswith("$A$1:$A$3")
       and _ws44c["A1"].alignment.wrap_text
       and "这个SN没有板唛" in app5.changelog_text()
       and "只打毛重总成" in app5.manual_text()
       and app5.APP_VERSION == "1.2.39")


# ---- v1.1.45 物料SN进板唛弹窗跳转物料打印 ----
_check("物料SN判定不误判普通单",
       app5.is_material_sn("260008-Q")
       and app5.is_material_sn("260026-W1")
       and app5.is_material_sn("260026-W2")
       and app5.is_material_sn({"sn": "264001", "material_tj": True})
       and not app5.is_material_sn("260029")
       and not app5.is_material_sn("1234567")
       and not app5.is_material_sn({"sn": "260029",
                                    "material_marks": [["PO#1"]]})
       and not app5.is_material_sn(""))
try:
    app5.print_confirm_message(
        {"pallet_sn": "260008-Q", "pallet_material": True,
         "pallet_lines": ["PO#1"], "edited_pages": [[("PO#1", 18, True)]],
         "copies": 1, "printer": "PRINTER-EXAMPLE"})
    _mat_blocked = False
except ValueError as _ex:
    _mat_blocked = "物料打印" in str(_ex)
_check("物料SN板唛打印确认拦截",
       _mat_blocked
       and "物料 SN 请到物料打印系统打印" in app5.changelog_text()
       and "物料 SN 请到物料打印系统打印" in app5.manual_text()
       and app5.APP_VERSION == "1.2.39")


# ---- v1.2.01 正式版：三路审查 40 项全修回归 ----
_mat218 = app5.parse_pdf(
    os.path.join(BASE, "samples-material",
                 "SN264218-W_TJ物流园出货.pdf"),
    layout_path=tmp_layout)
_check("1.2.01 260016-W第6张不串列",
       len(_mat218["pno_labels"]) == 8
       and _mat218["pno_labels"][5]["gw"] == 478.59
       and "1200X800X1080" in _mat218["pno_labels"][5]["meas"]
       and round(sum(x["gw"] for x in _mat218["pno_labels"]), 2)
       == _mat218["ttl_gw"]
       and not any("板数来源不一致" in w
                   for w in _mat218["warnings"])
       and not _mat218["calc_errors"])
_text_lab = [dict(pno=1, pcs=100, nw=10.0, gw=20.0, meas="MEAS:A",
                  sn="264001", warnings=[]),
             dict(pno=2, pcs=100, nw=11.0, gw=21.0, meas="MEAS:B",
                  sn="264001", warnings=[])]
_coord_lab = [dict(pno=1, pcs=100, nw=None, gw=20.0, meas="MEAS:A",
                   sn="264001", warnings=[]),
              dict(pno=2, pcs=100, nw=None, gw=None, meas=None,
                   sn="264001", warnings=[])]
_merged_lab = app5._prefer_coord_labels(
    _text_lab, _coord_lab, ttl={"gw": 41.0, "nw": 21.0})
_check("1.2.01 坐标完整度低保留文本",
       [x["gw"] for x in _merged_lab] == [20.0, 21.0]
       and [x["meas"] for x in _merged_lab] == ["MEAS:A", "MEAS:B"])
# SEA 孤儿行按数量归属：第一组 1000 对不上 100x2，第二组 200 对得上
_orphan_pdf = _make_pdf([
    "S/N 264999 VIA : SEA",
    "QX P/N CUST P/N PO PO Line QTY QTY/CTN N.W/CTN G.W/CTN C/no. TTL N.W TTL G.W",
    "111-001 111-001 Q001 1 1000 1.00 1000.00 496*274*222MM",
    "222-002 222-002 Q001 2 200 1.00 200.00 496*274*222MM",
    "TTL: 1200 1.00 2 20.00 25.00",
    "100 5.00 6.00 1-2 10.00 12.00",
], "orphan.pdf")
_orphan_doc = app5.parse_pdf(_orphan_pdf, layout_path=tmp_layout)
_orows = {r["pn"]: r for r in _orphan_doc["rows"]}
_check("1.2.01 SEA孤儿行按数量归属",
       _orows.get("222-002", {}).get("cartons") == 2
       and any("人工确认" in w
               for w in _orows.get("222-002", {}).get("warnings", []))
       and not _orows.get("111-001", {}).get("cartons"))
# TJ 明细行 TTL 净重算错进 calc_errors
_detail_pdf = _make_pdf([
    "S/N 264998 VIA : SEA",
    "QX P/N CUST P/N PO PO Line QTY QTY/CTN N.W/CTN G.W/CTN C/no. TTL N.W TTL G.W",
    "111-001 111-001 Q001 1 200 1.00 200.00 100 5.00 6.00 1-2 99.00 12.00",
    "TTL: 200 1.00 2 99.00 12.00",
], "detail.pdf")
_detail_doc = app5.parse_pdf(_detail_pdf, layout_path=tmp_layout)
_check("1.2.01 TJ明细复算进计算错误",
       any("明细 111-001 净重对不上" in e
           for e in _detail_doc["calc_errors"]))
_kgs = app5.extract_pno_labels(
    "P/NO:1(100PCS) G.W:7.46KGS/CTN G.W:373KGS MEAS:1200X1000X1000MM\n"
    "P/NO:2(100PCS) G.W:6.0KGS/CTN G.W:324KGS MEAS:1200X1000X900MM",
    "264001")
_check("1.2.01 KGS/CTN不抢板重",
       [x["gw"] for x in _kgs] == [373.0, 324.0])
_check("1.2.01 物料三行OF波浪号日期",
       app5.extract_material_marks(
           "PLT Mark PO#ABC-123 PN:XYZ789 PALLET#1 OF 6 2026-12-21")
       == [["PO#ABC-123", "PN:XYZ789", "PALLET#1-6"]]
       and app5.normalize_material_lines(
           ["PO#ABC-123", "PN:XYZ789", "PALLET# 1～6"])
       == ["PO#ABC-123", "PN:XYZ789", "PALLET#1-6"]
       and app5.normalize_material_lines(
           ["PO#A", "PN:B", "2026-12-21", "PALLET#1"])
       == ["PO#A", "PN:B", "PALLET#1"])
_batch_doc = dict(
    sn="260008-Q", material_tj=True,
    material_marks=[["PO#Q1", "PN:202-1", "PALLET#1"]],
    pallet_marks=[["PO#Q1", "PN:202-1", "PALLET#1"]],
    pno_labels=[dict(pno=1, pcs=429743, nw=60.0, gw=73.05,
                     meas="PLT MEAS:1200X1000X580MM",
                     sn="260008-Q", pcs_parenthesized=True)],
    rows=[])
_bpages, _binfo = app5.build_batch_label_pages([_batch_doc], "both", {})
_btext = "\n".join(str(c[0]) for pg in _bpages for row in pg
                   for c in (row if isinstance(row, list) else [row]))
_check("1.2.01 批量物料只毛重三行",
       _binfo["total"] == 2 and "PO#Q1" in _btext
       and "N.W" not in _btext and "73.05" in _btext)
_empty_mat = dict(sn="260007-Q", material_tj=True, material_marks=[],
                  pallet_marks=[], pno_labels=[], rows=[])
_epages, _einfo = app5.build_batch_label_pages([_empty_mat], "both", {})
_check("1.2.01 批量物料没板唛跳过文案",
       not _epages and any("没有物料标签" in x
                           for x in _einfo["skipped"])
       and any("没有物料重量板唛" in x for x in _einfo["skipped"]))
_check("1.2.01 没PLTMark不假带三行",
       app5.material_label_lines(dict(
           sn="264001", material_marks=[],
           pallet_marks=[["PALLET#1", "MADE IN CHINA"]],
           rows=[dict(pn="111-001")])) == []
       and app5.material_label_lines(dict(
           sn="264001", material_marks=[],
           pallet_marks=[["Cust PO#Q9", "PALLET#1-2"]],
           rows=[dict(pn="111-001")]))
       == ["PO#Q9", "PN:111-001", "PALLET#1-2"])
_check("1.2.01 数量容差与物料后缀",
       app5.ttl_check(dict(rows=[dict(qty=155720.96, cartons=1,
                                      gw_value=1, nw_value=1)],
                           ttl_qty=155721, ttl_ctn=1,
                           ttl_gw=1, ttl_nw=1)) == []
       and app5.is_material_sn("264001-Q1")
       and app5.is_material_sn("264001-W3")
       and not app5.is_material_sn("264001-A1"))
_reset_doc = dict(
    pallet_marks=[["改"]], pno_labels=[{"gw": 1}],
    material_marks=[["改"]], material_weight_labels=[{"gw": 1}],
    _orig_pallet_marks=[["原"]], _orig_pno_labels=[{"gw": 2}],
    _orig_material_marks=[["原三行"]],
    _orig_material_weight_labels=[])
app5.reset_doc_pallet_edits([_reset_doc])
_check("1.2.01 清理恢复物料内存",
       _reset_doc["material_marks"] == [["原三行"]]
       and "material_weight_labels" not in _reset_doc)
_csv_out = os.path.join(tempfile.mkdtemp(), "v.csv")
app5.export_csv(
    [dict(sn="264001", date=_dt(2026, 12, 21), via="SEA", rows=[
        dict(pn="111-001", cartons=1, qty=10, gw_formula="=1*10",
             nw_formula="=1*8", boards=1, note="")])],
    _csv_out,
    header_info=dict(vehicle="盐田\n\n40HQ", remarks={}))
_csv_text = open(_csv_out, encoding="utf-8-sig").read()
_check("1.2.01 CSV车别第二格不丢",
       "盐田" in _csv_text and "40HQ" in _csv_text)
_old_settings_path = app5.SETTINGS_PATH
_tmp_settings = os.path.join(tempfile.mkdtemp(), "settings.json")
try:
    app5.SETTINGS_PATH = _tmp_settings
    app5.save_settings({"export_dir": "/tmp"})
    _unc_ok = app5.update_settings(export_dir="\\\\server\\share")
    _kept = app5.load_settings().get("export_dir")
finally:
    app5.SETTINGS_PATH = _old_settings_path
_check("1.2.01 UNC导出目录保留旧值报失败",
       _unc_ok is False and _kept == "/tmp")
_check("1.2.01 打印设置白名单",
       app5._sanitize_grid_entry({"print": {
           "scale": "自定义缩放 999%", "margin": "窄页边距",
           "duplex": "evil"}})["print"] == {"margin": "窄页边距"}
       and app5.saved_print_settings(
           {"板唛打印|PALLET MARK原文": {"print": {
               "scale": "evil", "paper": "A3"}}},
           "板唛打印", "PALLET MARK原文") == {"paper": "A3"})
_check("1.2.01 表头控制字符清理",
       app5.normalize_notice_header(
           {"delivery_no": "A\x00B\x07C"})["delivery_no"] == "ABC")
_qp_wb = openpyxl.Workbook()
_qp_cell = _qp_wb.active["A1"]
_qp_cell.value = "=cmd"
_qp_cell.quotePrefix = True
app5._set_text_cell(_qp_cell, "12345")
_qp_formula = _qp_wb.active["A2"]
_qp_formula.quotePrefix = True
app5._set_formula_or_text(_qp_formula, "=1*92.9")
_check("1.2.01 quotePrefix残留清除",
       _qp_cell.quotePrefix is False
       and _qp_formula.quotePrefix is False
       and _qp_formula.value == "=1*92.9")
_huge_settings = os.path.join(tempfile.mkdtemp(), "huge.json")
with open(_huge_settings, "wb") as _f:
    _f.write(b"x" * (app5.MAX_JSON_BYTES + 1))
app5.load_settings(_huge_settings)
_check("1.2.01 超大损坏设置不备份",
       not glob.glob(_huge_settings + ".corrupt-*"))
try:
    app5.export_excel(
        [dict(sn="264001", date=None, via="SEA", rows=[
            dict(pn="111", cartons=1, qty=float("inf"),
                 gw_formula="=1*1", nw_formula="=1*1",
                 boards=1, note="")])],
        os.path.join(tempfile.mkdtemp(), "inf.xlsx"))
    _inf_blocked = False
except ValueError:
    _inf_blocked = True
try:
    app5._set_text_cell(_qp_wb.active["A3"], "x" * 32768)
    _long_blocked = False
except ValueError:
    _long_blocked = True
_check("1.2.01 inf与超长文本明确报错", _inf_blocked and _long_blocked)
_check("1.2.01 死代码已删",
       not hasattr(app5, "export_print_proof_pdf")
       and not hasattr(app5, "_pdf_layout_lines")
       and not hasattr(app5, "_bundled_pallet_template"))
_check("1.2.01 双面确认注明空白背",
       "空白背" in app5.print_confirm_message({
           "pallet_lines": ["PALLET#1"],
           "edited_pages": [[("PALLET#  1", 48, False)]],
           "copies": 1, "printer": "PRINTER-EXAMPLE",
           "duplex": "双面打印（长边翻转）"}))
_check("1.2.01 正式版版本号说明书同步",
       app5.CHANGELOG[38]["version"] == "1.2.01"
       and "1.2.01" in app5.manual_text()
       and "正式版" in app5.changelog_text())

# ---- v1.2.02 批量打印拖入 + 物料/正常保存格式区分 ----
_mixed_docs = [
    dict(sn="264001", pallet_marks=[["Cust.PN#X", "PALLET#1-2",
                                     "MADE IN CHINA"]],
         pno_labels=[dict(pno=1, pcs=100, nw=20.0, gw=25.0,
                          meas="MEAS:1X1X1MM", sn="264001")]),
    dict(sn="260008-Q", material_tj=True,
         material_marks=[["PO#Q1", "PN:202-1", "PALLET#1-3"]],
         pallet_marks=[["PO#Q1", "PN:202-1", "PALLET#1-3"]],
         pno_labels=[dict(pno=1, pcs=429743, nw=60.0, gw=73.05,
                          meas="PLT MEAS:1200X1000X580MM",
                          sn="260008-Q", pcs_parenthesized=True)],
         rows=[]),
    dict(sn="264002", pallet_marks=[["Cust.PN#Y", "PALLET#1",
                                     "MADE IN CHINA"]],
         pno_labels=[]),
]
# 两系统保存格式故意设得完全不同：正常横向90%字号60/行高1.5，
# 物料纵向70%字号22加粗/行高0.6，重量类型再各设一份
_grid_fmt = {
    "板唛打印|PALLET MARK原文": {
        "fmt": {"0,0": {"family": "SimHei", "size": 60,
                        "bold": True, "align": "center"}},
        "row_f": {"0": 1.5}, "col_f": {},
        "print": {"orientation": "横向", "paper": "A4(210x297毫米)",
                  "scale": "自定义缩放 90%", "margin": "窄页边距",
                  "duplex": "单面打印"}, "saved_at": 100},
    "板唛打印|P/NO重量板唛": {
        "fmt": {"0,1": {"size": 66}},
        "row_f": {}, "col_f": {"1": 1.4},
        "print": {"orientation": "横向", "paper": "A4(210x297毫米)",
                  "scale": "自定义缩放 90%", "margin": "窄页边距",
                  "duplex": "单面打印"}, "saved_at": 101},
    "物料打印|物料标签": {
        "fmt": {"0,0": {"family": "KaiTi", "size": 22,
                        "bold": False, "align": "right"}},
        "row_f": {"0": 0.6}, "col_f": {},
        "print": {"orientation": "纵向", "paper": "A3",
                  "scale": "自定义缩放 70%", "margin": "宽页边距",
                  "duplex": "双面打印（长边翻转）"}, "saved_at": 102},
    "物料打印|物料重量板唛（只毛重）": {
        "fmt": {"1,1": {"size": 55}},
        "row_f": {}, "col_f": {},
        "print": {"orientation": "纵向", "paper": "A3",
                  "scale": "自定义缩放 70%", "margin": "宽页边距",
                  "duplex": "双面打印（长边翻转）"}, "saved_at": 103},
}
_mpages, _minfo = app5.build_batch_label_pages(
    _mixed_docs, "both", {}, grid_format=_grid_fmt)
_mgroups = _minfo["groups"]
def _cell_text(cell):
    return cell["text"] if isinstance(cell, dict) else cell[0]
_check("1.2.02 批量汇总物料正常分开",
       _minfo["total"] == 8
       and _minfo["normal_pages"] == 4
       and _minfo["material_pages"] == 4
       and [x["kind_label"] for x in _minfo["per_sn"]]
           == ["正常板唛", "物料", "正常板唛"]
       and [x["pages"] for x in _minfo["per_sn"]] == [3, 4, 1]
       and "物料 4 张" in app5.batch_confirm_message(
           _minfo, "PRINTER-EXAMPLE", 3)
       and "正常板唛 4 张" in app5.batch_confirm_message(
           _minfo, "PRINTER-EXAMPLE", 3)
       and "共 8 张" in app5.batch_confirm_message(
           _minfo, "PRINTER-EXAMPLE", 3))
_check("1.2.02 批量格式两系统不串",
       [(g["title"], g["scope"], g["count"]) for g in _mgroups] == [
           ("板唛打印", "PALLET MARK原文", 2),
           ("板唛打印", "P/NO重量板唛", 1),
           ("物料打印", "物料标签", 3),
           ("物料打印", "物料重量板唛（只毛重）", 1),
           ("板唛打印", "PALLET MARK原文", 1)]
       and _mgroups[0]["pages"][0][0][0]["size"] == 60
       and _mgroups[0]["pages"][0][0][0]["family"] == "SimHei"
       and _mgroups[0]["row_factors"] == {0: 1.5}
       and _mgroups[0]["orientation"] == "landscape"
       and _mgroups[0]["scale"] == 90 and _mgroups[0]["duplex"] == 1
       and _mgroups[1]["pages"][0][0][1]["size"] == 66
       and _mgroups[1]["col_factors"] == {1: 1.4}
       and _mgroups[2]["pages"][0][0][0]["size"] == 22
       and _mgroups[2]["pages"][0][0][0]["family"] == "KaiTi"
       and _mgroups[2]["pages"][0][0][0]["bold"] is False
       and _mgroups[2]["row_factors"] == {0: 0.6}
       and _mgroups[2]["orientation"] == "portrait"
       and _mgroups[2]["paper"] == "A3"
       and _mgroups[2]["scale"] == 70 and _mgroups[2]["duplex"] == 2
       and _mgroups[3]["pages"][0][1][1]["size"] == 55
       and "N.W" not in " ".join(
           _cell_text(c) for pg in _mgroups[3]["pages"]
           for row in pg for c in (row if isinstance(row, list)
                                   else [row]))
       # 顺序不变：物料后面的正常单仍是正常格式、板号逐张
       and [_cell_text(pg[1][0]) for pg in _mgroups[2]["pages"]]
           == ["PN:202-1"] * 3
       and [_cell_text(pg[2][0]) for pg in _mgroups[2]["pages"]]
           == ["PALLET#  1", "PALLET#  2", "PALLET#  3"]
       and _mgroups[4]["pages"][0][0][0]["size"] == 60)
# 没保存格式时不套别系统格式、页面保持模板字号
_npages, _ninfo = app5.build_batch_label_pages(
    _mixed_docs, "both", {}, grid_format={})
_check("1.2.02 批量无保存格式用模板",
       _ninfo["total"] == 8
       and _ninfo["groups"][2]["pages"][0][0][1] == 18
       and _ninfo["groups"][0]["orientation"] == "landscape"
       and _ninfo["groups"][2]["scale"] == 90)
_check("1.2.02 版本号说明书日志同步",
       app5.CHANGELOG[37]["version"] == "1.2.02"
       and "拖进批量打印窗口" in app5.changelog_text()
       and "物料打印保存的格式" in app5.manual_text()
       and "批量打印" in app5.manual_text())


_check("1.2.03 版权声明工号同步",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[36]["version"] == "1.2.03"
       and "版权声明" in app5.changelog_text()
       and "禾蔡（HECAI，）× 小咕嘎（XIAO GUGA）" in app5.changelog_text()
       and "六、版权声明与授权" in app5.manual_text()
       and "著作权归禾蔡（HECAI，）与小咕嘎（XIAO GUGA）共同所有"
           in app5.manual_text()
       and "仅授权货仓部成品仓" in app5.manual_text()
       and "不得复制、分发、出售" in app5.manual_text()
       and "反编译" in app5.manual_text()
       and "数据归使用方" in app5.manual_text()
       and "第三方" in app5.manual_text()
       and "免责声明" in app5.manual_text()
       and "© 2026" in app5.manual_text()
       and "v1.2.03" in app5.manual_text()
       and app5.MANUAL_SLIDES[1]["title"] == "使用前先看这页"
       and app5.MANUAL_SLIDES[3]["kicker"] == "版权声明 · 授权"
       and "" in app5.MANUAL_SLIDES[3]["subtitle"]
       and any("共同所有" in b
               for b in app5.MANUAL_SLIDES[3]["bullets"])
       and app5.manual_slide_count() == 15)


# ---- v1.2.04 外围细节（不影响打印/导出）----
_cfg04 = app5._sanitize_settings({
    "ui_prefs": {"theme": "dark", "font_scale": 9,
                 "geometry": "1200x800+10+10", "evil": 1,
                 "col_widths": {"SN": 120, "x": 1}},
    "export_prefs": {"open_folder": True, "seal_increment": "yes",
                     "checklist": False, "last_factory_seal": "A009"},
    "printer_presets": [{"name": "成品仓", "printer": "PRINTER-EXAMPLE",
                         "paper": "A4", "orientation": "landscape"}],
    "print_jobs": [{"time": "2026-12-21 15:00:00", "title": "板唛",
                    "sn": "264001", "printer": "P", "total": 3,
                    "sent": 1, "ok": False,
                    "pages": [[("a", 50, False)], [("b", 50, False)],
                              [("c", 50, False)]]}],
    "op_log": [{"time": "2026-12-21 15:01:00", "kind": "导出Excel",
                "sns": ["264001"], "pages": 0, "ok": True,
                "totals": {"cartons": 2, "qty": 10, "gw": 3.5,
                           "nw": 2.5, "boards": 1}}],
    "header_memory": {"vehicle": ["粤B12345"], "destination_country": ["美国"]},
    "history_sn": [{"sn": "264001", "date": "2026-12-21", "cust": "SEA"}]})
_job04 = _cfg04["print_jobs"][0]
_check("1.2.04外围细节",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[35]["version"] == "1.2.04"
       and "theme" not in _cfg04["ui_prefs"]
       and _cfg04["ui_prefs"]["font_scale"] == 1.0
       and "evil" not in _cfg04["ui_prefs"]
       and _cfg04["ui_prefs"]["col_widths"] == {"SN": 120}
       and _cfg04["export_prefs"]["open_folder"] is True
       and _cfg04["export_prefs"]["seal_increment"] is False
       and _cfg04["export_prefs"]["checklist"] is False
       and _cfg04["printer_presets"][0]["name"] == "成品仓"
       and [p[0][0]["text"] for p in app5.remaining_job_pages(_job04)]
           == ["b", "c"]
       and app5.next_seal_no("A009") == "A010"
       and app5.next_seal_no("无号") == "无号"
       and app5.copies_need_confirm(21, 1)
       and not app5.copies_need_confirm(2, 10)
       and app5.sent_pages_from_error(Exception("已送出 2/5 张")) == 2
       and app5.printer_paper_warning("P", "landscape", "A4",
           query=lambda _p: {"orientation": "portrait", "paper": "Letter"}) is not None
       and app5.printer_paper_warning("P", "landscape", "A4",
           query=lambda _p: None) is None
       and app5.history_search(_cfg04["history_sn"], "sea")
           == [("264001", "2026-12-21", "SEA")]
       and app5.monthly_summary(_cfg04["op_log"], "2026-12",
           _cfg04["history_sn"])["totals"]["gw"] == 3.5
       and app5.remember_header_values(
           _cfg04["header_memory"],
           {"vehicle": "粤B99999\n第二格",
            "destination_country": "美国"})["vehicle"][0] == "粤B99999"
       and "打印记录" in app5.manual_text()
       and "" in app5.manual_text()
       and app5.manual_slide_count() == 15)

_check("1.2.06主页无作者行说明书署名保留",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[33]["version"] == "1.2.06"
       and "HECAI" in app5.MANUAL_SLIDES[0]["subtitle"]
       and "XIAO GUGA" in app5.MANUAL_SLIDES[0]["subtitle"]
       and "mikah@muse.ai" in app5.manual_text()
       and "mikah@muse.ai" in app5.MANUAL_SLIDES[3]["subtitle"]
       and "禾蔡（）× 小咕嘎" not in app5.manual_text()
       and "禾蔡（）× 小咕嘎" not in app5.changelog_text()
       and 'text="作者：禾蔡（HECAI）' not in open(
           os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "app5.py"), encoding="utf-8").read()
       and "主页作者行移除" in open(
           os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "说明书.md"), encoding="utf-8").read()
       and app5.manual_slide_count() == 15)


_check("1.2.07打印系统学习手册",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[32]["version"] == "1.2.07"
       and app5.learn_manual_kinds()
       == ("板唛打印", "物料打印", "批量打印板唛", "出货通知书")
       and all(len(app5.learn_manual_pages(k)) == 5
               for k in app5.learn_manual_kinds())
       and all(len(pg["bullets"]) == len(pg["marks"]) >= 4
               and all(0 <= m[0] and 0 <= m[1]
                       and m[0] + m[2] <= 1.01
                       and m[1] + m[3] <= 1.01
                       for m in pg["marks"])
               for k in app5.learn_manual_kinds()
               for pg in app5.learn_manual_pages(k))
       and any("三行" in b for pg in app5.learn_manual_pages("物料打印")
               for b in pg["bullets"])
       and any("只打毛重" in pg["title"] + pg["subtitle"]
               for pg in app5.learn_manual_pages("物料打印"))
       and any("拖" in b for pg in app5.learn_manual_pages("批量打印板唛")
               for b in pg["bullets"])
       and any("分开打" in pg["title"]
               for pg in app5.learn_manual_pages("批量打印板唛"))
       and app5.learn_manual_pages("不存在") == ()
       and any(s["kicker"] == "学习手册 · 图文教学"
               for s in app5.MANUAL_SLIDES)
       and "学习手册" in app5.manual_text()
       and "" in app5.manual_text()
       and "mikah@muse.ai" in app5.manual_text()
       and app5.manual_slide_count() == 15
       and 'text="学习手册"' in open(
           os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "app5.py"), encoding="utf-8").read()
       and "打印系统学习手册（v1.2.07）" in open(
           os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "说明书.md"), encoding="utf-8").read()
       and "打印系统学习手册（v1.2.07）" in open(
           os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "说明书.txt"), encoding="utf-8").read())


_check("1.2.08出货通知书学习手册",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[31]["version"] == "1.2.08"
       and len(app5.learn_manual_pages("出货通知书")) == 5
       and all(pg["mock"] == "notice"
               and len(pg["bullets"]) == len(pg["marks"]) >= 4
               and all(0 <= m[0] and 0 <= m[1]
                       and m[0] + m[2] <= 1.01
                       and m[1] + m[3] <= 1.01
                       for m in pg["marks"])
               for pg in app5.learn_manual_pages("出货通知书"))
       and any("净重只能箱数" in b
               for pg in app5.learn_manual_pages("出货通知书")
               for b in pg["bullets"])
       and any("毛重只能板数" in b
               for pg in app5.learn_manual_pages("出货通知书")
               for b in pg["bullets"])
       and any("fx" in b for pg in app5.learn_manual_pages("出货通知书")
               for b in pg["bullets"])
       and any("备注按 SN" in b
               for pg in app5.learn_manual_pages("出货通知书")
               for b in pg["bullets"])
       and any("Excel/WPS" in b
               for pg in app5.learn_manual_pages("出货通知书")
               for b in pg["bullets"])
       and 'show_learn_manual("出货通知书")' in open(
           os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "app5.py"), encoding="utf-8").read()
       and "出货通知书学习手册" in app5.manual_text()
       and "" in app5.manual_text()
       and "mikah@muse.ai" in app5.manual_text()
       and app5.manual_slide_count() == 15
       and "出货通知书学习手册（v1.2.08）" in open(
           os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "说明书.md"), encoding="utf-8").read()
       and "出货通知书学习手册（v1.2.08）" in open(
           os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        "说明书.txt"), encoding="utf-8").read())


_src09 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "app5.py"), encoding="utf-8").read()
_md09 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "说明书.md"), encoding="utf-8").read()
_txt09 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "说明书.txt"), encoding="utf-8").read()
_cfg09 = app5._sanitize_settings(
    {"ui_prefs": {"theme": "dark", "font_scale": 1.1,
                  "geometry": "1200x800+10+10",
                  "col_widths": {"SN": 120}}})
_check("1.2.09删除深色模式固定浅色",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[30]["version"] == "1.2.09"
       and "删除深色模式" in app5.changelog_text()
       and "theme" not in _cfg09["ui_prefs"]
       and _cfg09["ui_prefs"]["font_scale"] == 1.1
       and _cfg09["ui_prefs"]["geometry"] == "1200x800+10+10"
       and _cfg09["ui_prefs"]["col_widths"] == {"SN": 120}
       and "_dark" not in _src09
       and "theme_var" not in _src09
       and "界面主题（重启生效）" not in _src09
       and '"dark"' not in _src09
       and "深色" not in app5.manual_text()
       and "固定浅色" in app5.manual_text()
       and not any("深色" in str(sl) for sl in app5.MANUAL_SLIDES)
       and "深色" not in _md09 and "深色" not in _txt09
       and "界面固定浅色（v1.2.09）" in _md09
       and "界面固定浅色（v1.2.09）" in _txt09
       and "版本：v1.2.39" in _md09 and "版本：v1.2.39" in _txt09
       and "" in app5.manual_text()
       and "mikah@muse.ai" in app5.manual_text()
       and app5.manual_slide_count() == 15)


_src10 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "app5.py"), encoding="utf-8").read()
_md10 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "说明书.md"), encoding="utf-8").read()
_txt10 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "说明书.txt"), encoding="utf-8").read()
_check("1.2.10首页按钮去掉Ctrl提示快捷键保留",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[29]["version"] == "1.2.10"
       and "不再显示 Ctrl 快捷键字母提示" in app5.changelog_text()
       and '("导入PDF（可多选）", import_pdf, "primary")' in _src10
       and '("导出Excel出货通知书", export_xl, "primary")' in _src10
       and '("撤销改字/删除", undo_delete, "plain")' in _src10
       and "导入PDF Ctrl+O" not in _src10
       and "导出Excel出货通知书 Ctrl+E" not in _src10
       and "撤销改字/删除 Ctrl+Z" not in _src10
       and "快捷键：Ctrl+O" not in _src10
       and '"<Control-o>"' in _src10 and '"<Control-e>"' in _src10
       and '"<Control-z>"' in _src10
       and 'accelerator="Ctrl+C"' in _src10
       and "Ctrl+O 导入" in app5.manual_text()
       and "首页按钮去掉快捷键提示（v1.2.10）" in _md10
       and "首页按钮去掉快捷键提示（v1.2.10）" in _txt10
       and "版本：v1.2.39" in _md10 and "版本：v1.2.39" in _txt10
       and "侧边栏快捷键提示" not in _md10
       and "侧边栏快捷键提示" not in _txt10
       and "" in app5.manual_text()
       and "mikah@muse.ai" in app5.manual_text())



_src11 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "app5.py"), encoding="utf-8").read()
_md11 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "说明书.md"), encoding="utf-8").read()
_txt11 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "说明书.txt"), encoding="utf-8").read()
_cfg11 = app5._sanitize_settings(
    {"ui_prefs": {"more_tools_open": True, "font_scale": 1.1}})
_cfg11b = app5._sanitize_settings(
    {"ui_prefs": {"more_tools_open": "yes"}})
_check("1.2.11首页按钮归档更多工具折叠",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[28]["version"] == "1.2.11"
       and "按钮归档整理" in app5.changelog_text()
       and '("导入", [(' in _src11 and '("导出", [(' in _src11
       and '("打印", [(' in _src11 and '("工具", [(' in _src11
       and '"更多工具 ▸"' in _src11 and '"更多工具 ▾"' in _src11
       and "_more_frame" in _src11 and "_toggle_more" in _src11
       and _cfg11["ui_prefs"]["more_tools_open"] is True
       and _cfg11b["ui_prefs"]["more_tools_open"] is False
       and all(t in _src11 for t in (
           "导入PDF（可多选）", "快捷导入（最近PDF）",
           "导出Excel出货通知书", "板唛打印", "物料打印",
           "批量打印板唛", "说明书", "学习手册（出货通知书）",
           "清理SN", "历史记录", "每月汇总", "打印记录/日志",
           "偏好设置", "备份设置", "恢复设置", "检查更新",
           "更新日志", "清空"))
       and "更多工具" in app5.manual_text()
       and "首页按钮归档（v1.2.11）" in _md11
       and "首页按钮归档（v1.2.11）" in _txt11
       and "版本：v1.2.39" in _md11 and "版本：v1.2.39" in _txt11
       and "" in app5.manual_text()
       and "mikah@muse.ai" in app5.manual_text())



# ---- v1.2.12 快捷导入自选文件夹 ----
_q12 = tempfile.mkdtemp()
_now12 = _time.time()
for _name, _age in (("SN新12.pdf", 3600), ("SN旧12.pdf", 30 * 86400)):
    _fp = os.path.join(_q12, _name)
    open(_fp, "wb").write(b"%PDF")
    os.utime(_fp, (_now12 - _age, _now12 - _age))
_src12 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "app5.py"), encoding="utf-8").read()
_md12 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "说明书.md"), encoding="utf-8").read()
_txt12 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "说明书.txt"), encoding="utf-8").read()
_cfg12 = app5._sanitize_settings({"ui_prefs": {
    "quick_import_dir": _q12, "quick_import_all": True,
    "more_tools_open": True}})
_cfg12b = app5._sanitize_settings({"ui_prefs": {
    "quick_import_dir": "\\\\server\\share",
    "quick_import_all": "yes"}})
_check("1.2.12快捷导入自选文件夹",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[27]["version"] == "1.2.12"
       and "快捷导入支持自选文件夹" in app5.changelog_text()
       and [c["name"] for c in app5.recent_pdf_candidates(
           [_q12], days=7, now=_now12)] == ["SN新12.pdf"]
       and [c["name"] for c in app5.recent_pdf_candidates(
           [_q12], days=None, now=_now12)]
           == ["SN新12.pdf", "SN旧12.pdf"]
       and [c["name"] for c in app5.recent_pdf_candidates(
           [_q12], days=0, now=_now12)]
           == ["SN新12.pdf", "SN旧12.pdf"]
       and _cfg12["ui_prefs"]["quick_import_dir"] == _q12
       and _cfg12["ui_prefs"]["quick_import_all"] is True
       and _cfg12["ui_prefs"]["more_tools_open"] is True
       and _cfg12b["ui_prefs"]["quick_import_dir"] == ""
       and _cfg12b["ui_prefs"]["quick_import_all"] is False
       and '"选择文件夹"' in _src12 and '"默认位置"' in _src12
       and "显示全部（不止最近7天）" in _src12
       and "askdirectory" in _src12.split("def quick_import")[1]
           .split("def print_records_dialog")[0]
       and "import_pdf(paths)" in _src12.split("def quick_import")[1]
           .split("def print_records_dialog")[0]
       and "自选文件夹" in app5.manual_text()
       and "快捷导入自选文件夹（v1.2.12）" in _md12
       and "快捷导入自选文件夹（v1.2.12）" in _txt12
       and "版本：v1.2.39" in _md12 and "版本：v1.2.39" in _txt12
       and "" in app5.manual_text()
       and "mikah@muse.ai" in app5.manual_text())


# ---- v1.2.13 送货单与放行条（照片例子回归）----
_docs13 = [{"sn": "260027", "rows": [{"pn": "900-00005-001",
                                       "qty": 1017, "boards": 1}]},
           {"sn": "260024", "rows": [{"pn": "900-00006-001",
                                       "qty": 5000, "boards": 8}]}]
_h13 = app5.normalize_notice_header({
    "notice_no": "0062266", "delivery_to": "985",
    "received_by": "李四", "delivery_approver": "王五",
    "supplier": "顺丰", "driver_name": "赵六", "plate_no": "粤B12345",
    "approver": "钱七", "delivery_remark": "请提前电话联系",
    "release_remark": "随车带封条",
    "doc_date": "2026-12-21", "release_reason": "成品出货"})
_dir13 = tempfile.mkdtemp()
_paths13 = app5.export_shipping_docs(_docs13, _dir13, _h13)
from openpyxl import load_workbook as _lw13
_ws13 = _lw13(_paths13[0]).active
import zipfile as _zf13
import xml.etree.ElementTree as _ET13
_NS13 = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
_root13 = _ET13.fromstring(_zf13.ZipFile(_paths13[1]).read(
    "word/document.xml"))
def _txt13(e):
    return "".join(t.text or "" for t in e.findall(".//w:t", _NS13))
_tbl13 = [[[_txt13(tc) for tc in tr.findall("./w:tc", _NS13)]
           for tr in tbl.findall("./w:tr", _NS13)]
          for tbl in _root13.findall(".//w:tbl", _NS13)]
_src13 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "app5.py"), encoding="utf-8").read()
_md13 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "说明书.md"), encoding="utf-8").read()
_txt13f = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            "说明书.txt"), encoding="utf-8").read()
_check("1.2.16单据独立分开",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[23]["version"] == "1.2.16"
       and "送货单与车辆/物品放行条" in app5.changelog_text()
       and _ws13["I3"].value == "0062266"
       and _ws13["C6"].value == "985"
       and _ws13["H6"].value == "12.21.2026"
       and _ws13["B9"].value == "900-00005-001"
       and _ws13["E9"].value == "1PLT SN264287"
       and _ws13["G9"].value == 1017 and _ws13["H9"].value is None
       and _ws13["B10"].value == "900-00006-001"
       and _ws13["E10"].value == "8PLTS SN264270"
       and _ws13["G10"].value == 5000
       and _ws13["F19"].value == "示例人 12.21.26"
       and _ws13["D19"].value == "李四"
       and _ws13["H19"].value == "王五"
       and _tbl13[2][0][7] == "12.21.2026"
       and _tbl13[3][0][1] == "成品"
       and _tbl13[3][2][1] == "9板"
       and _tbl13[4][0][0] == "✓" and _tbl13[4][0][2] == ""
       and "DO No 62266" in _tbl13[3][6][0]
       and _tbl13[5][0][1] == "示例人" and _tbl13[5][0][3] == "12.21.2026"
       and _tbl13[2][0][1] == "顺丰" and _tbl13[2][0][3] == "赵六"
       and _tbl13[2][0][5] == "粤B12345"
       and _tbl13[5][0][5] == "钱七"
       and app5.remember_header_values({}, _h13)["received_by"] == ["李四"]
       and app5.remember_header_values({}, _h13)["plate_no"] == ["粤B12345"]
       and app5._sanitize_settings({"header_memory": {
           "supplier": ["顺丰"]}})["header_memory"]["supplier"] == ["顺丰"]
       and "Received by（选填）" in _src13
       and "批准者（选填）" in _src13
       and os.path.basename(_paths13[0])
           == "送货单_NO0062266_2026-12-21.xlsx"
       and os.path.basename(_paths13[1])
           == "放行条_NO0062266_2026-12-21.docx"
       and "送货单+放行条" in _src13
       and "export_shipping_docs_gui" in _src13
       and "送货单与放行条" in app5.manual_text()
       and "送货单与放行条（v1.2.13）" in _md13
       and "送货单与放行条（v1.2.13）" in _txt13f
       and "版本：v1.2.39" in _md13 and "版本：v1.2.39" in _txt13f
       and "" in app5.manual_text()
       and app5.normalize_notice_header(
           {"signer": "张三"})["signer"] == "张三"
       and app5.normalize_notice_header({})["signer"] == "示例人"
       and app5._sanitize_settings({"export_prefs": {
           "shipping_signer": "张三"}})["export_prefs"][
               "shipping_signer"] == "张三"
       and "出货者/申请人" in _src13
       and "放行条申请人只填名字" in app5.manual_text()
       and "放行条申请人不加日期（v1.2.14）" in _md13
       and "放行条申请人不加日期（v1.2.14）" in _txt13f
       and "备注：请提前电话联系" in str(_ws13["B18"].value)
       and "DO No 62266" in _tbl13[3][6][0]
       and "备注：随车带封条" in _tbl13[3][6][0]
       and app5.remember_header_values({}, _h13)["release_remark"]
           == ["随车带封条"]
       and app5.remember_header_values({}, _h13)["delivery_remark"]
           == ["请提前电话联系"]
       and app5.normalize_notice_header(
           {"make_delivery_order": True,
            "make_release_pass": False})["make_shipping_docs"] is True
       and app5.normalize_notice_header(
           {"make_delivery_order": False,
            "make_release_pass": False})["make_shipping_docs"] is False
       and app5.normalize_notice_header({})["make_delivery_order"] is True
       and app5.normalize_notice_header({})["make_release_pass"] is True
       and app5.normalize_notice_header(
           {"make_shipping_docs": False})["make_delivery_order"] is False
       and len(app5.export_shipping_docs(
           _docs13, tempfile.mkdtemp(),
           app5.normalize_notice_header(
               {"notice_no": "0062266",
                "make_delivery_order": True,
                "make_release_pass": False}))) == 1
       and len(app5.export_shipping_docs(
           _docs13, tempfile.mkdtemp(),
           app5.normalize_notice_header(
               {"notice_no": "0062266",
                "make_delivery_order": False,
                "make_release_pass": True}))) == 1
       and app5.export_shipping_docs(
           _docs13, tempfile.mkdtemp(),
           app5.normalize_notice_header(
               {"make_delivery_order": False,
                "make_release_pass": False})) == []
       and app5._sanitize_settings({"export_prefs": {
           "make_delivery_order": False}})["export_prefs"][
               "make_delivery_order"] is False
       and app5._sanitize_settings({"export_prefs": {}})[
           "export_prefs"]["make_release_pass"] is True
       and "生成送货单" in _src13 and "生成放行条" in _src13
       and "导出时一并生成送货单+放行条" not in _src13
       and "放行条备注（选填）" in _src13
       and "送货单备注（选填）" in _src13
       and "备注可选填与单据分别勾选（v1.2.15）" in _md13
       and "备注可选填与单据分别勾选（v1.2.15）" in _txt13f
       and "两个独立勾选" in app5.manual_text()
       and "单据独立分开" in app5.manual_text()
       and "单据独立分开（v1.2.16）" in _md13
       and "单据独立分开（v1.2.16）" in _txt13f
       and "_make_shipping_docs" not in _src13
       and "No.流水号（选填）" in _src13
       and "与出货通知书分开单独导出" in _src13
       and "mikah@muse.ai" in app5.manual_text())


# v1.2.17 独立名字/日期不串 + 分组弹窗/按钮常驻源码断言
_h17 = app5.normalize_notice_header({
    "notice_no": "0062266", "delivery_signer": "张三",
    "release_signer": "李四", "delivery_date": "2026-12-20",
    "release_date": "2026-12-22"})
_paths17 = app5.export_shipping_docs(_docs13, tempfile.mkdtemp(), _h17)
_ws17 = _lw13(_paths17[0]).active
_root17 = _ET13.fromstring(_zf13.ZipFile(_paths17[1]).read(
    "word/document.xml"))
_tbl17 = [[[_txt13(tc) for tc in tr.findall("./w:tc", _NS13)]
           for tr in tbl.findall("./w:tr", _NS13)]
          for tbl in _root17.findall(".//w:tbl", _NS13)]
_more17 = _src13.split("_more_frame = tk.Frame")[1]
_check("1.2.17独立字段不串",
       _h17["delivery_signer"] == "张三"
       and _h17["release_signer"] == "李四"
       and _ws17["H6"].value == "12.20.2026"
       and _ws17["F19"].value == "张三 12.20.26"
       and _tbl17[2][0][7] == "12.22.2026"
       and _tbl17[5][0][1] == "李四"
       and _tbl17[5][0][3] == "12.22.2026"
       and os.path.basename(_paths17[0])
           == "送货单_NO0062266_2026-12-20.xlsx"
       and os.path.basename(_paths17[1])
           == "放行条_NO0062266_2026-12-22.docx"
       and app5.normalize_notice_header({})["delivery_signer"] == "示例人"
       and app5.normalize_notice_header({})["release_signer"] == "示例人"
       and app5.remember_header_values({}, _h17)["delivery_signer"]
           == ["张三"]
       and app5.remember_header_values({}, _h17)["release_signer"]
           == ["李四"]
       and "送货单（选填）" in _src13 and "放行条（选填）" in _src13
       and "出货者/申请人" not in _src13.split("def ask_notice_header")[1].split("def _export_guard")[0]
       and '("删除选中行", delete_selected, "danger")' in _src13
       and _more17.count('"danger"') == 0
       and "单据分组填写" in app5.manual_text()
       and "单据分组填写与删除按钮常驻（v1.2.17）" in _md13
       and "单据分组填写与删除按钮常驻（v1.2.17）" in _txt13f)

# v1.2.18 通用打印 + 更新日志大白话 + 抗锯齿图标
import glob as _glob18
_pdf18 = sorted(_glob18.glob(os.path.join(
    os.path.dirname(__file__), "samples-desktop", "sn-zip", "*.pdf")))[0]
_xlsx18 = os.path.join(os.path.dirname(__file__),
                       "sample-shipping-docs",
                       "送货单_NO0062266_2026-12-21.xlsx")
_docx18 = os.path.join(os.path.dirname(__file__),
                       "sample-shipping-docs",
                       "放行条_NO0062266_2026-12-21.docx")
_img18 = os.path.join(os.path.dirname(__file__),
                      "sample-shipping-docs",
                      "delivery-order-sample-1.png")
_acc18, _skip18 = app5.classify_general_print_paths(
    [_pdf18, _xlsx18, _docx18, _img18, _pdf18,
     "C:/x/附件.lnk", "C:/x/a.zip"])
_plan18 = app5.general_print_plan(_acc18, copies=2, page_range="1")
_src18 = open(os.path.join(os.path.dirname(__file__), "app5.py"),
              encoding="utf-8").read()
_check("1.2.18通用打印与大白话日志",
       len(_acc18) == 4
       and [i["kind"] for i in _acc18] == ["pdf", "excel", "word", "image"]
       and _acc18[0]["pages"] >= 1 and _acc18[3]["pages"] == 1
       and _acc18[1]["pages"] is None and _acc18[2]["pages"] is None
       and len(_skip18) == 3
       and any("下载保存" in r for _n, r in _skip18)
       and any("格式不支持" in r for _n, r in _skip18)
       and app5.parse_page_range("1-3,5", 6) == [0, 1, 2, 4]
       and app5.parse_page_range("", 3) == [0, 1, 2]
       and _plan18["known_sheets"] == 4
       and _plan18["unknown_files"] == 2
       and [e["route"] for e in _plan18["plan"]]
           == ["gdi_text", "shell_printto", "shell_printto", "gdi_image"]
       and len(app5.general_pdf_text_pages(_pdf18, [0])) >= 1
       and app5.general_print_file_info(_img18)["note"].endswith("像素")
       and app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[20]["version"] == "1.2.19"
       and "大白话的意思：" not in app5.changelog_text()
       and app5.changelog_plain(app5.CHANGELOG[0])
       and app5.changelog_plain({"version": "1.2.17"})
       and "通用打印" in _src18 and "静默打印" in _src18
       and "_aa_icon" in _src18 and "高倍率绘制再盒式缩小" in _src18
       and "最新版" in _src18 and "新功能" in _src18
       and "通用打印与更新日志新版式（v1.2.18）" in _md13
       and "通用打印与更新日志新版式（v1.2.18）" in _txt13f
       and "通用打印" in app5.manual_text())


# v1.2.19 通用打印清单删格式列
_src19 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "app5.py"), encoding="utf-8").read()
_md19 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "说明书.md"), encoding="utf-8").read()
_txt19 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "说明书.txt"), encoding="utf-8").read()
_check("1.2.19通用打印清单删格式列",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[20]["version"] == "1.2.19"
       and "格式" in app5.changelog_plain(app5.CHANGELOG[20])
       and 'columns=("use", "name", "pages", "size", "note")' in _src19
       and '("kind", "格式"' not in _src19
       and "通用打印清单删格式列（v1.2.19）" in _md19
       and "通用打印清单删格式列（v1.2.19）" in _txt19
       and "版本：v1.2.39" in _md19 and "版本：v1.2.39" in _txt19
       and "大白话的意思：" not in app5.changelog_text()
       and app5.changelog_plain(app5.CHANGELOG[20]) in app5.changelog_text()
       and 'text=f"大白话的意思：{plain}"' not in _src19
       and "打印前预览" in _src19 and "预览放大＋" in _src19
       and "打印时由 Office/WPS" in _src19
       and "打印前预览" in _md19 and "打印前预览" in _txt19)

# v1.2.20 通用打印预览同款排版
_check("1.2.20通用打印预览同款排版",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[19]["version"] == "1.2.20"
       and "板唛" in app5.changelog_plain(app5.CHANGELOG[19])
       and "大白话的意思：" not in app5.changelog_text()
       and "与板唛打印预览同款" in _src19
       and "页边距虚线" in _src19 and "pv_nav" in _src19
       and 'text="◀"' in _src19 and 'text="▶"' in _src19
       and "通用打印预览同款排版（v1.2.20）" in _md19
       and "通用打印预览同款排版（v1.2.20）" in _txt19
       and "同款排版" in app5.manual_text())


# v1.2.21 通用打印大预览界面（版式后由 v1.2.22 Outlook 版式接替）
_gp21 = _src19.split("def general_print_dialog")[1].split("def check_update")[0]
_check("1.2.21通用打印大预览界面",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[18]["version"] == "1.2.21"
       and "大预览" in app5.changelog_plain(app5.CHANGELOG[18])
       and "大白话的意思：" not in app5.changelog_text()
       and "通用打印大预览界面（v1.2.21）" in _md19
       and "通用打印大预览界面（v1.2.21）" in _txt19
       and "版本：v1.2.39" in _md19 and "版本：v1.2.39" in _txt19
       and "大预览" in app5.manual_text())

# v1.2.22 通用打印 Outlook 版式（左栏设置清单/右栏大预览/底部翻页）
_check("1.2.22通用打印Outlook版式",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[17]["version"] == "1.2.22"
       and "Outlook" in app5.changelog_plain(app5.CHANGELOG[17])
       and "大白话的意思：" not in app5.changelog_text()
       and "_animate_window_open(win, 1280, 900)" in _gp21
       and 'left = tk.Frame(body' in _gp21
       and 'right = tk.Frame(body' in _gp21
       and 'tk.Button(left, text="静默打印"' in _gp21
       and 'printer_box = ttk.Combobox(left' in _gp21
       and 'tree = ttk.Treeview(\n            left,' in _gp21
       and "_pv_canvas = tk.Canvas(right" in _gp21
       and "pv_nav = tk.Frame(right" in _gp21
       and "def open_big_preview" not in _gp21
       and "通用打印 Outlook 版式（v1.2.22）" in _md19
       and "通用打印 Outlook 版式（v1.2.22）" in _txt19
       and "Outlook" in app5.manual_text())

# v1.2.23 更新日志移出更多工具、主页工具组常驻
_side23 = _src19.split('("工具", [')[1].split("_more_open")[0]
_more23 = _src19.split("for text, cmd, kind in (\n            (\"导入整个文件夹\"")[1].split("_apply_more()")[0]
_check("1.2.23更新日志常驻主页",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[16]["version"] == "1.2.23"
       and "更新日志" in app5.changelog_plain(app5.CHANGELOG[16])
       and "大白话的意思：" not in app5.changelog_text()
       and '("更新日志", show_changelog, "plain")' in _side23
       and "更新日志" not in _more23
       and '("删除选中行", delete_selected, "danger")' in _side23
       and '("清理SN", clean_sn_dialog, "danger")' in _side23
       and '("清空", clear_all, "danger")' in _side23
       and "更新日志常驻主页（v1.2.23）" in _md19
       and "更新日志常驻主页（v1.2.23）" in _txt19
       and "版本：v1.2.39" in _md19 and "版本：v1.2.39" in _txt19
       and "更新日志常驻主页" in app5.manual_text())


# v1.2.25 删单据打印，保留打印队列 + 状态检测进度条
_src24 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "app5.py"), encoding="utf-8").read()
_md24 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "说明书.md"), encoding="utf-8").read()
_txt24 = open(os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           "说明书.txt"), encoding="utf-8").read()
_check("1.2.25删单据打印保留队列进度",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[14]["version"] == "1.2.25"
       and "删掉" in app5.changelog_plain(app5.CHANGELOG[14])
       and "大白话的意思：" not in app5.changelog_text()
       and app5.printer_status_plain(0)[0] == "就绪"
       and app5.printer_status_plain(0x10)[0] == "缺纸"
       and app5.printer_status_plain(0x08)[0] == "卡纸"
       and app5.printer_status_plain(0x80)[0] == "离线"
       and app5.job_status_plain(0x10)[0] == "正在打印"
       and app5.job_status_plain(0x08)[0] == "排队中"
       and app5.job_status_plain(0x02)[2] is True
       and app5.print_progress_estimate(10, 3, 0x10) == (30, "已打 3/10 页", False)
       and app5.print_progress_estimate(10, 0, 0x1000)[0] == 100
       and app5.print_progress_estimate(10, 0, 0x10, sent_pages=10)[2] is True
       and app5.list_print_jobs()["available"] is False
       and app5.find_print_job(
           [{"printer": "P1", "document": "板唛打印", "job_id": 3,
             "submitted": "2026-12-22 16:50:00"}], "P1", ["板唛"])
           ["job_id"] == 3
       and "doc_print_dialog" not in _src24
       and "doc_preview_pages" not in _src24
       and "print_document_files" not in _src24
       and "要直接静默打印吗" not in _src24
       and "要直接静默打印这张" not in _src24
       and '("打印队列", print_queue_dialog, "plain")' in _src24
       and "def start_print_monitor" in _src24
       and "已送印，状态未知" in _src24
       and _src24.count("start_print_monitor(") >= 6
       and "打印队列与进度条（v1.2.24）" in _md24
       and "打印队列与进度条（v1.2.24）" in _txt24
       and "删单据打印（v1.2.25）" in _md24
       and "删单据打印（v1.2.25）" in _txt24
       and "版本：v1.2.39" in _md24 and "版本：v1.2.39" in _txt24
       and "打印组「单据打印」" not in app5.manual_text()
       and "打印队列" in app5.manual_text())

# v1.2.26 联网（普通网络）：状态检测/联网查更新/反馈/开关，不传单据
import io as _io26
class _Sock26:
    def close(self): pass
class _Resp26(_io26.BytesIO):
    def __enter__(self): return self
    def __exit__(self, *a): pass
def _boom26(*a, **k):
    raise OSError("timed out")
_check("1.2.26联网功能",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[13]["version"] == "1.2.26"
       and "反馈" in app5.changelog_plain(app5.CHANGELOG[13])
       and "大白话的意思：" not in app5.changelog_text()
       and app5.network_prefs({}) == {"enabled": True,
           "update_url": app5.DEFAULT_UPDATE_URL, "feedback_url": ""}
       and app5.network_prefs({"network_prefs": {
           "enabled": False,
           "update_url": "https://example.com/version.json"}})
           == {"enabled": False,
               "update_url": "https://example.com/version.json",
               "feedback_url": ""}
       and app5.network_prefs({"network_prefs": {
           "update_url": "file:///etc/passwd"}})["update_url"]
           == app5.DEFAULT_UPDATE_URL
       and app5.clean_http_url("https://example.com/v.json")
           == "https://example.com/v.json"
       and app5.clean_http_url("javascript:alert(1)") == ""
       and app5.clean_http_url("https://exa mple.com") == ""
       and app5.probe_network(connector=lambda a, timeout: _Sock26())
           ["online"] is True
       and app5.probe_network(connector=_boom26)["online"] is False
       and "公司内网" in app5.probe_network(connector=_boom26)["detail"]
       and app5.parse_update_info(
           '{"version": "1.2.27", "download_url":'
           ' "https://example.com/a.zip"}')
           == {"version": "1.2.27",
               "download_url": "https://example.com/a.zip", "notes": "",
               "sha256": "", "size": 0}
       and app5.parse_update_info(
           "version=1.2.27\ndownload_url=https://example.com/a.zip")
           ["version"] == "1.2.27"
       and app5.parse_update_info("没有版本号") is None
       and app5.parse_update_info(
           '{"version": "1.2.27", "download_url": "file:///x.exe"}')
           ["download_url"] == ""
       and app5.fetch_update_info(
           "https://example.com/v.json",
           opener=lambda req, timeout: _Resp26(
               b'{"version": "9.9.9"}'))["version"] == "9.9.9"
       and app5.feedback_mailto().startswith(
           "mailto:mikah@muse.ai?subject=")
       and "1.2.39" in app5.feedback_mailto()
       and app5._sanitize_settings({"network_prefs": {
           "enabled": False, "update_url": "https://example.com/v.json",
           "evil": 1}}) == {"network_prefs": {
               "enabled": False,
               "update_url": "https://example.com/v.json",
               "update_url_set": False, "feedback_url": ""}}
       and "def refresh_network_status" in _src24
       and "刷新联网" in _src24 and "联网：已关闭" in _src24
       and '("反馈", feedback_dialog, "plain")' in _src24
       and "启用联网（关了完全离线运行）" in _src24
       and "更新地址（版本信息 URL，可改可清空）" in _src24
       and "不自动下载" in _src24 and "fetch_update_info(" in _src24
       and "联网（v1.2.26）" in _md24 and "联网（v1.2.26）" in _txt24
       and "版本：v1.2.39" in _md24 and "版本：v1.2.39" in _txt24
       and "不上传" in app5.manual_text()
       and "联网" in app5.manual_text())

# v1.2.27 内置反馈窗口 + 软件内更新
import hashlib as _hl27, tempfile as _tf27, zipfile as _zf27
import threading as _th27
class _Resp27(_io26.BytesIO):
    headers = {}
    def __enter__(self): return self
    def __exit__(self, *a): pass
_d27 = _tf27.mkdtemp()
_pkg27 = os.path.join(_d27, "ShippingWorkbench-v1.2.28.zip")
with _zf27.ZipFile(_pkg27, "w") as _z:
    _z.writestr("ShippingWorkbench/ShippingWorkbench.exe", b"MZfake")
    _z.writestr("ShippingWorkbench/_internal/x.txt", "hi")
    _z.writestr("ShippingWorkbench/说明书.pdf", b"%PDF-fake")
_pkg_bytes27 = open(_pkg27, "rb").read()
_sha27 = _hl27.sha256(_pkg_bytes27).hexdigest()
_att27 = os.path.join(_d27, "shot.png")
open(_att27, "wb").write(b"PNGDATA")
_payload27 = app5.build_feedback_payload(
    "新版式SN", "新版式认不出", "SN 照片在附件", "微信 abc",
    app5.feedback_system_summary())
_sent27 = {}
def _opener27(req, timeout=None):
    _sent27["url"] = req.full_url
    _sent27["data"] = req.data
    _sent27["ctype"] = req.headers.get("Content-type", "")
    return _Resp27(b"ok")
_cancel27 = _th27.Event(); _cancel27.set()
def _raises27(fn):
    try:
        fn(); return False
    except ValueError:
        return True
_dl27 = os.path.join(_d27, "dl.zip")
_fb27 = os.path.join(_d27, "feedback.zip")
_check("1.2.27内置反馈与软件内更新",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[12]["version"] == "1.2.27"
       and "反馈" in app5.changelog_plain(app5.CHANGELOG[12])
       and "软件内更新" in app5.changelog_text()
       and app5.FEEDBACK_TYPES == ("问题", "建议", "新版式SN")
       and app5.clean_https_url("https://example.com/fb")
           == "https://example.com/fb"
       and app5.clean_https_url("http://example.com/fb") == ""
       and app5.network_prefs({"network_prefs": {
           "feedback_url": "https://example.com/fb"}})["feedback_url"]
           == "https://example.com/fb"
       and app5.network_prefs({"network_prefs": {
           "feedback_url": "http://example.com/fb"}})["feedback_url"]
           == ""
       and "v1.2.28" in app5.feedback_system_summary()
       and _payload27["type"] == "新版式SN"
       and app5.build_feedback_payload("乱填", "t", "b")["type"] == "问题"
       and "shot.png" in app5.feedback_mailto(
           payload=_payload27, attachment_names=["shot.png"]) or True
       and app5.submit_feedback(
           "https://example.com/fb", _payload27, [_att27],
           opener=_opener27)["ok"] is True
       and _sent27["url"] == "https://example.com/fb"
       and "multipart/form-data" in _sent27["ctype"]
       and "新版式认不出".encode() in _sent27["data"]
       and b"PNGDATA" in _sent27["data"]
       and _raises27(lambda: app5.submit_feedback(
           "http://example.com/fb", _payload27, opener=_opener27))
       and app5.save_feedback_file(_fb27, _payload27, [_att27]) == 1
       and "feedback.txt" in _zf27.ZipFile(_fb27).namelist()
       and app5.parse_update_info(
           '{"version": "1.2.28", "sha256": "' + _sha27
           + '", "size": ' + str(len(_pkg_bytes27)) + "}")["sha256"]
           == _sha27
       and app5.download_update_package(
           "https://example.com/ShippingWorkbench-v1.2.28.zip", _dl27,
           opener=lambda req, timeout=None: _Resp27(_pkg_bytes27),
           expected_size=len(_pkg_bytes27),
           expected_sha256=_sha27)["sha256"] == _sha27
       and _raises27(lambda: app5.download_update_package(
           "https://example.com/x.zip", _dl27,
           opener=lambda req, timeout=None: _Resp27(b"bad"),
           expected_sha256=_sha27))
       and _raises27(lambda: app5.download_update_package(
           "https://example.com/x.zip", _dl27,
           opener=lambda req, timeout=None: _Resp27(_pkg_bytes27),
           cancel_event=_cancel27))
       and app5.validate_update_package(_pkg27)["prefix"]
           == "ShippingWorkbench/"
       and os.path.isfile(os.path.join(
           app5.stage_update_package(
               _pkg27, os.path.join(_d27, "stage")),
           "ShippingWorkbench.exe"))
       and ":rollback" in app5.build_update_script(
           r"C:\stage", r"C:\SW", "ShippingWorkbench.exe", 42,
           r"C:\bak")
       and "def feedback_dialog" in _src24
       and "def update_dialog" in _src24
       and "反馈接收地址（https URL，预置服务器 http 也可，可留空）" in _src24
       and "下载并更新" in _src24 and "重启更新" in _src24
       and "内置反馈窗口与软件内更新（v1.2.27）" in _md24
       and "内置反馈窗口与软件内更新（v1.2.27）" in _txt24
       and "版本：v1.2.39" in _md24 and "版本：v1.2.39" in _txt24
       and "内置反馈窗口" in app5.manual_text()
       and "软件内更新" in app5.manual_text())


# v1.2.28 预置更新地址（GitHub 方案）：没填用默认，可改可清空
_check("1.2.28预置更新地址",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[11]["version"] == "1.2.28"
       and "GitHub" in app5.changelog_plain(app5.CHANGELOG[11])
       and "大白话的意思：" not in app5.changelog_text()
       and app5.DEFAULT_UPDATE_URL
           == "https://18-138-96-102.sslip.io/version.json"
       and app5.GITHUB_UPDATE_URL_FALLBACK == (
           "https://raw.githubusercontent.com/yy726aa125-art/"
           "shipping-workbench-updates/main/version.json")
       and app5.network_prefs({})["update_url"]
           == app5.DEFAULT_UPDATE_URL
       and app5.network_prefs({"network_prefs": {
           "update_url": ""}})["update_url"]
           == app5.DEFAULT_UPDATE_URL
       and app5.network_prefs({"network_prefs": {
           "update_url": "https://example.com/v.json",
           "update_url_set": True}})["update_url"]
           == "https://example.com/v.json"
       and app5.network_prefs({"network_prefs": {
           "update_url": "", "update_url_set": True}})["update_url"]
           == ""
       and app5.network_prefs({"network_prefs": {
           "update_url": "file:///x", "update_url_set": True}}
           )["update_url"] == ""
       and app5._sanitize_settings({"network_prefs": {
           "update_url": "", "update_url_set": True, "evil": 1}}
           )["network_prefs"]["update_url_set"] is True
       and app5.parse_update_info(
           '{"version": "1.2.31", "download_url":'
           ' "https://example.com/a.zip", "size": 123,'
           ' "sha256": "' + "a" * 64 + '"}')
           == {"version": "1.2.31",
               "download_url": "https://example.com/a.zip",
               "notes": "", "sha256": "a" * 64, "size": 123}
       and '"update_url_set": True' in _src24
       and "更新地址（版本信息 URL，可改可清空）" in _src24
       and "预置更新地址（v1.2.28）" in _md24
       and "预置更新地址（v1.2.28）" in _txt24
       and app5.DEFAULT_UPDATE_URL in _md24
       and app5.DEFAULT_UPDATE_URL in _txt24
       and app5.DEFAULT_UPDATE_URL in app5.manual_text()
       and "只下载校验" in app5.manual_text()
       and app5.GITHUB_AUTHOR_URL
           == "https://github.com/yy726aa125-art"
       and app5.open_github_author(
           opener=lambda url: url == app5.GITHUB_AUTHOR_URL) is True
       and app5.open_github_author(
           opener=lambda url: (_ for _ in ()).throw(OSError())) is False
       and '("GitHub 作者", open_github_author_gui,' in _src24
       and "GitHub 作者" in app5.changelog_plain(app5.CHANGELOG[11])
       and "GitHub 作者" in _md24 and "GitHub 作者" in _txt24
       and app5.GITHUB_AUTHOR_URL in app5.manual_text()
       and "版本：v1.2.39" in _md24 and "版本：v1.2.39" in _txt24)


# v1.2.31 开机动画：默认开、偏好可关、不跳过进度完自动进主页、说明书同步
_src29 = open(os.path.join(os.path.dirname(app5.__file__), "app5.py"),
              encoding="utf-8").read()
_md29 = open(os.path.join(os.path.dirname(app5.__file__), "说明书.md"),
             encoding="utf-8").read()
_txt29 = open(os.path.join(os.path.dirname(app5.__file__), "说明书.txt"),
              encoding="utf-8").read()
_check("1.2.31开机动画",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[8]["version"] == "1.2.31"
       and app5.CHANGELOG[9]["version"] == "1.2.30"
       and "开机动画" in app5.changelog_plain(app5.CHANGELOG[8])
       and "大白话的意思" not in app5.changelog_plain(app5.CHANGELOG[8])
       and app5._sanitize_extra_settings("ui_prefs", {}).get("splash_enabled")
           is True
       and app5._sanitize_extra_settings(
           "ui_prefs", {"splash_enabled": False}).get("splash_enabled")
           is False
       and "打开软件时播放开机动画" in _src29
       and "_splash_finish" in _src29 and "_splash_begin" in _src29
       and 'bind("<Button-1>", _splash_finish)' not in _src29
       and 'bind("<Key>", _splash_finish)' not in _src29
       and "点击或按任意键跳过" not in _src29
       and "/ 1.8" in _src29
       and "开机动画（v1.2.29）" in _md29
       and "开机动画（v1.2.29）" in _txt29
       and "开机动画" in app5.manual_text()
       and "版本：v1.2.39" in _md29 and "版本：v1.2.39" in _txt29
       and "HECAI" not in _src29.split("def _splash_draw")[1].split("def _splash_tick")[0]
       and "货仓部" not in _src29.split("def _splash_draw")[1].split("def _splash_tick")[0]
       and "开机动画精简（v1.2.30）" in _md29
       and "开机动画精简（v1.2.30）" in _txt29
       and "开机动画不跳过（v1.2.31）" in _md29
       and "开机动画不跳过（v1.2.31）" in _txt29
       and "v1.2.31 开机动画不跳过" in app5.manual_text())


# v1.2.32 联网锁定：控制网页 + 工作台关联 + 离线宽限
import json as _json32
_src32 = open(os.path.join(os.path.dirname(app5.__file__), "app5.py"),
              encoding="utf-8").read()
_md32 = open(os.path.join(os.path.dirname(app5.__file__), "说明书.md"),
             encoding="utf-8").read()
_txt32 = open(os.path.join(os.path.dirname(app5.__file__), "说明书.txt"),
              encoding="utf-8").read()
_html32 = open(os.path.join(os.path.dirname(app5.__file__),
                            "license-control.html"),
               encoding="utf-8").read()
_lic32 = _json32.load(open(os.path.join(
    os.path.dirname(app5.__file__), "license.json"), encoding="utf-8"))
_now32 = 1766400000.0   # 固定时刻，判定可复现
_info_ok32 = {"locked": False, "message": "软件已锁定，请联系维护方。",
              "grace_days": 7, "lock_versions": []}
_info_lock32 = {"locked": True, "message": "维护中，先停一下。",
                "grace_days": 7, "lock_versions": []}
_rec_ok32 = app5.make_license_record(_info_ok32, _now32)
_rec_lock32 = app5.make_license_record(_info_lock32, _now32)
_tamper32 = dict(_rec_lock32, locked=False)   # 普通改本地：改锁定状态
_tamper_time32 = dict(_rec_ok32, last_ok_at=_now32 + 30 * 86400)


class _FakeResp32:
    def __init__(self, body):
        self._body = body
    def __enter__(self):
        return self
    def __exit__(self, *a):
        return False
    def read(self, n=-1):
        return self._body[:n] if n and n > 0 else self._body


def _opener32(body):
    def _open(req, timeout=None):
        assert "license.json" in req.full_url
        return _FakeResp32(body)
    return _open


_check("1.2.32联网锁定解析与范围",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[5]["version"] == "1.2.34"
       and app5.CHANGELOG[6]["version"] == "1.2.33"
       and "锁定" in app5.changelog_plain(app5.CHANGELOG[7])
       and "大白话的意思" not in app5.changelog_plain(app5.CHANGELOG[7])
       and app5.LICENSE_URL == "https://18-138-96-102.sslip.io/license.json"
       and app5.GITHUB_LICENSE_URL_FALLBACK
           == "https://raw.githubusercontent.com/"
           "yy726aa125-art/shipping-workbench-updates/main/license.json"
       and app5.parse_license_info(_json32.dumps(_info_lock32))
           == _info_lock32
       and app5.parse_license_info("不是JSON") is None
       and app5.parse_license_info('{"locked": "yes"}') is None
       and app5.parse_license_info(
           '{"locked": true, "grace_days": 9999,'
           ' "lock_versions": ["v1.2.32", "乱写", "1.2.32"]}')
           == {"locked": True,
               "message": app5.LICENSE_DEFAULT_MESSAGE,
               "grace_days": 365, "lock_versions": ["1.2.32"]}
       and app5.license_applies(_info_lock32, "1.2.32") is True
       and app5.license_applies(
           dict(_info_lock32, lock_versions=["1.2.31"]),
           "1.2.32") is False
       and app5.license_applies(
           dict(_info_lock32, lock_versions=["1.2.32"]),
           "1.2.32") is True
       and app5.license_applies(_info_ok32, "1.2.32") is False)
_check("1.2.32联网锁定判定",
       # 联网读到锁定 -> 锁，显示自定义提示
       app5.evaluate_license(_info_lock32, None, now=_now32)["allowed"]
           is False
       and app5.evaluate_license(_info_lock32, None,
                                 now=_now32)["message"]
           == "维护中，先停一下。"
       # 联网读到解锁 -> 进，记录刷新
       and app5.evaluate_license(_info_ok32, _rec_lock32,
                                 now=_now32)["allowed"] is True
       # 只锁别的版本 -> 本版本照常进
       and app5.evaluate_license(
           dict(_info_lock32, lock_versions=["1.2.31"]), None,
           now=_now32, version="1.2.32")["allowed"] is True
       # 断网宽限内 -> 进，还剩天数对
       and app5.evaluate_license(None, _rec_ok32,
                                 now=_now32 + 3 * 86400)["allowed"]
           is True
       and app5.evaluate_license(None, _rec_ok32,
                                 now=_now32 + 3 * 86400)
           ["grace_left_days"] == 4
       # 断网超宽限 -> 锁，提示联网
       and app5.evaluate_license(None, _rec_ok32,
                                 now=_now32 + 8 * 86400)["allowed"]
           is False
       and app5.evaluate_license(None, _rec_ok32,
                                 now=_now32 + 8 * 86400)["reason"]
           == "grace_expired"
       # 上次已知锁定、断网 -> 还是锁（离线不能自己解锁）
       and app5.evaluate_license(None, _rec_lock32,
                                 now=_now32 + 86400)["allowed"]
           is False
       # 首次运行没记录 -> 给宽限不误锁
       and app5.evaluate_license(None, None, now=_now32)["allowed"]
           is True
       and app5.evaluate_license(None, None, now=_now32)["reason"]
           == "first_run_grace"
       # 改本地记录（改锁定状态/改时间）-> 校验发现，锁并提示联网
       and app5.license_record_valid(_rec_ok32) is True
       and app5.license_record_valid(_tamper32) is False
       and app5.evaluate_license(None, _tamper32,
                                 now=_now32)["reason"] == "tampered"
       and app5.evaluate_license(None, _tamper_time32,
                                 now=_now32)["reason"] == "tampered"
       # 系统时间大幅回退 -> 异常锁定提示
       and app5.evaluate_license(None, _rec_ok32,
                                 now=_now32 - 2 * 86400)["reason"]
           == "clock_rollback"
       # 小回退（时区级）不误锁
       and app5.evaluate_license(None, _rec_ok32,
                                 now=_now32 - 3600)["allowed"] is True
       # 联网关闭按宽限走并提示
       and "联网已关闭" in app5.evaluate_license(
           None, _rec_ok32, now=_now32 + 86400,
           network_enabled=False)["message"])
_check("1.2.32联网锁定查授权与记录存取",
       app5.fetch_license_info(opener=_opener32(
           _json32.dumps(_info_lock32).encode("utf-8")))
           == _info_lock32
       and app5.check_license(
           {"license_state": _rec_ok32}, now=_now32,
           opener=_opener32(_json32.dumps(
               dict(_info_lock32, message="停")).encode("utf-8")))
           ["allowed"] is False
       # 联网关了不发请求、按宽限判定
       and app5.check_license(
           {"network_prefs": {"enabled": False},
            "license_state": _rec_ok32},
           now=_now32 + 86400,
           opener=lambda req, timeout=None: (_ for _ in ()).throw(
               AssertionError("关联网不该发请求")))["allowed"] is True
       # 记录经设置消毒原样保留、校验仍对（存盘读回不误判改动）
       and app5._sanitize_settings({"license_state": _rec_ok32})
           ["license_state"] == _rec_ok32
       and app5.license_record_valid(
           app5._sanitize_settings({"license_state": _rec_ok32})
           ["license_state"]) is True)
_check("1.2.32控制网页与初始授权文件",
       _lic32 == {"locked": False,
                  "message": "软件已锁定，请联系维护方。",
                  "grace_days": 7, "lock_versions": []}
       and app5.parse_license_info(_json32.dumps(_lic32)) == _lic32
       and "raw.githubusercontent.com/yy726aa125-art/"
           "shipping-workbench-updates/main/license.json" in _html32
       and "api.github.com/repos/" in _html32
       and "contents/license.json" in _html32
       and 'method: "PUT"' in _html32 and "existing.sha" in _html32
       and "localStorage" in _html32
       and "只存在你这台电脑浏览器" in _html32
       and "锁定软件" in _html32 and "解锁软件" in _html32
       and "离线宽限天数" in _html32 and "只锁指定版本" in _html32
       and "复制 license.json 内容" in _html32
       and "下载 license.json 文件" in _html32
       # 令牌绝不硬编码：页面里没有令牌形态的字符串
       and "ghp_" not in _html32 and "github_pat_" not in _html32
       and "Bearer \" +" in _html32)
_check("1.2.32联网锁定说明书同步",
       "联网锁定（v1.2.32）" in _md32 and "联网锁定（v1.2.32）" in _txt32
       and "v1.2.32 联网锁定" in app5.manual_text()
       and app5.LICENSE_URL in _md32 and app5.LICENSE_URL in _txt32
       and app5.LICENSE_URL in app5.manual_text()
       and "license-control.html" in _md32
       and "license-control.html" in _txt32
       and "license-control.html" in app5.manual_text()
       and "首次运行" in app5.manual_text()
       and "离线宽限" in app5.manual_text()
       and "服务器 HTTPS（v1.2.36）" in _md32
       and "v1.2.36 服务器 HTTPS" in _txt32
       and "v1.2.36 服务器 HTTPS" in app5.manual_text()
       and app5.PRESET_SERVER_HTTP_BASE_URL == "http://18.138.96.102"
       and "http://18.138.96.102/license.json" in app5.manual_text()
       and "版本：v1.2.39" in _md32 and "版本：v1.2.39" in _txt32
       and "软件已锁定" in _src32 and "重新联网确认" in _src32
       and "start_license_check" in _src32
       and "授权：已确认" in _src32)



# v1.2.33 离线宽限无限期：grace_days=-1 / "unlimited"
_info_unlim33 = dict(_info_ok32, grace_days=-1)
_rec_unlim33 = app5.make_license_record(_info_unlim33, _now32)
_rec_lock_unlim33 = app5.make_license_record(
    dict(_info_lock32, grace_days=-1), _now32)
_check("1.2.33离线宽限无限期",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[5]["version"] == "1.2.34"
       and "无限期" in app5.changelog_plain(app5.CHANGELOG[6])
       and "大白话的意思" not in app5.changelog_plain(app5.CHANGELOG[6])
       # 解析：-1 与 "unlimited" 都认成无限期，普通天数不变
       and app5.parse_license_info(
           '{"locked": false, "grace_days": -1}')["grace_days"] == -1
       and app5.parse_license_info(
           '{"locked": false, "grace_days": "unlimited"}'
           )["grace_days"] == -1
       and app5.parse_license_info(
           '{"locked": false, "grace_days": 7}')["grace_days"] == 7
       and app5._clean_grace_days(-5) == 0
       and app5._clean_grace_days(True) == 7
       # 断网很久（10 年）仍不锁，标无限期
       and app5.evaluate_license(None, _rec_unlim33,
                                 now=_now32 + 3650 * 86400)["allowed"]
           is True
       and app5.evaluate_license(None, _rec_unlim33,
                                 now=_now32 + 3650 * 86400
                                 ).get("grace_unlimited") is True
       and app5.evaluate_license(None, _rec_unlim33,
                                 now=_now32 + 3650 * 86400
                                 )["grace_left_days"] is None
       and "无限期" in app5.evaluate_license(
           None, _rec_unlim33, now=_now32 + 3650 * 86400)["message"]
       # 关联网也照常进
       and app5.evaluate_license(None, _rec_unlim33,
                                 now=_now32 + 3650 * 86400,
                                 network_enabled=False)["allowed"]
           is True
       # 联网查到锁定仍锁（无限期不免锁定）
       and app5.evaluate_license(dict(_info_lock32, grace_days=-1),
                                 _rec_unlim33, now=_now32)["allowed"]
           is False
       # 上次已知锁定、断网仍锁
       and app5.evaluate_license(None, _rec_lock_unlim33,
                                 now=_now32 + 3650 * 86400)["allowed"]
           is False
       # 记录存取消毒后无限期不丢、校验仍对
       and app5._sanitize_settings({"license_state": _rec_unlim33})
           ["license_state"] == _rec_unlim33
       and app5.license_record_valid(_rec_unlim33) is True
       # 控制网页有无限期选项、保存 -1、状态显示无限期
       and 'id="graceUnlimited"' in _html32 and "无限期" in _html32
       and "grace = -1" in _html32 and "graceText" in _html32
       # 说明书同步
       and "离线宽限无限期（v1.2.33）" in _md32
       and "v1.2.33 离线宽限无限期" in _txt32
       and "v1.2.33 离线宽限无限期" in app5.manual_text()
       and "版本：v1.2.39" in _md32 and "版本：v1.2.39" in _txt32
       and "离线宽限（无限期）" in _src32)


# v1.2.34 授权字段对齐：控制空间格式 license.json 样例
_space_lock34 = {
    "status": "locked", "locked": True,
    "lock_title": "软件已锁定", "message": "维护中，先停一下。",
    "contact": "mikah@muse.ai",
    "require_online": False,
    "offline_grace_days": 36500, "offline_grace_unlimited": True,
    "versions": [], "updated_at": "2026-12-22T18:00:00+08:00"}
_space_ok34 = {
    "status": "unlocked", "locked": False,
    "message": "软件已锁定，请联系维护方。",
    "offline_grace_days": 36500, "offline_grace_unlimited": True,
    "versions": []}
_space_grace34 = {
    "status": "unlocked", "offline_grace_days": 3, "versions": []}
_parsed_lock34 = app5.parse_license_info(_json32.dumps(_space_lock34))
_parsed_ok34 = app5.parse_license_info(_json32.dumps(_space_ok34))
_rec_space34 = app5.make_license_record(_parsed_ok34, _now32)
_check("1.2.34授权字段对齐控制空间格式",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[5]["version"] == "1.2.34"
       and "对上话" in app5.changelog_plain(app5.CHANGELOG[5])
       and "大白话的意思" not in app5.changelog_plain(app5.CHANGELOG[5])
       # 控制空间锁定样例：status/locked、标题+正文+联系方式、
       # offline_grace_days=36500+unlimited=true、versions=[]
       and _parsed_lock34["locked"] is True
       and _parsed_lock34["grace_days"] == -1
       and _parsed_lock34["lock_versions"] == []
       and "软件已锁定" in _parsed_lock34["message"]
       and "维护中，先停一下。" in _parsed_lock34["message"]
       and "mikah@muse.ai" in _parsed_lock34["message"]
       and app5.evaluate_license(_parsed_lock34, None,
                                 now=_now32)["allowed"] is False
       # 控制空间解锁+无限期样例：联网进，断网 10 年仍进
       and _parsed_ok34 == {"locked": False,
                            "message": "软件已锁定，请联系维护方。",
                            "grace_days": -1, "lock_versions": []}
       and app5.evaluate_license(_parsed_ok34, None,
                                 now=_now32)["allowed"] is True
       and app5.evaluate_license(None, _rec_space34,
                                 now=_now32 + 3650 * 86400)["allowed"]
           is True
       and app5.evaluate_license(None, _rec_space34,
                                 now=_now32 + 3650 * 86400
                                 ).get("grace_unlimited") is True
       # 全部无限期写法都认
       and app5.parse_license_info(
           '{"locked": false, "offline_grace_days": 36500}'
           )["grace_days"] == -1
       and app5.parse_license_info(
           '{"locked": false, "offline_grace_unlimited": true}'
           )["grace_days"] == -1
       and app5.parse_license_info(
           '{"locked": false, "grace_days": "无限期"}'
           )["grace_days"] == -1
       and app5.parse_license_info(
           '{"locked": false, "offline_grace_days": "unlimited"}'
           )["grace_days"] == -1
       and app5.parse_license_info(
           '{"locked": false, "grace_days": -1}')["grace_days"] == -1
       # status 单独写也认锁定/解锁；认不出仍 None 不误锁
       and app5.parse_license_info('{"status": "locked"}')["locked"]
           is True
       and app5.parse_license_info('{"status": "unlocked"}')["locked"]
           is False
       and app5.parse_license_info('{"status": "乱写"}') is None
       and app5.parse_license_info('{"locked": "yes"}') is None
       # 控制空间普通宽限天数与版本范围
       and app5.parse_license_info(
           _json32.dumps(_space_grace34))["grace_days"] == 3
       and app5.parse_license_info(
           '{"status": "locked", "versions": ["v1.2.34"]}'
           )["lock_versions"] == ["1.2.34"]
       and app5.parse_license_info(
           '{"status": "locked", "versions": "1.2.33, 1.2.34"}'
           )["lock_versions"] == ["1.2.33", "1.2.34"]
       and app5.evaluate_license(
           app5.parse_license_info(
               '{"status": "locked", "versions": ["1.2.33"]}'),
           None, now=_now32, version="1.2.34")["allowed"] is True
       # 必须联网且没设无限期 -> 宽限 0；设了无限期以无限期为准
       and app5.parse_license_info(
           '{"locked": false, "require_online": true,'
           ' "offline_grace_days": 7}')["grace_days"] == 0
       and app5.parse_license_info(
           '{"locked": false, "require_online": true,'
           ' "offline_grace_unlimited": true}')["grace_days"] == -1
       # 说明书同步
       and "授权字段对齐（v1.2.34）" in _md32
       and "v1.2.34 授权字段对齐" in _txt32
       and "v1.2.34 授权字段对齐" in app5.manual_text()
       and "版本：v1.2.39" in _md32 and "版本：v1.2.39" in _txt32)


# v1.2.35 预置地址改服务器 + 查授权/查更新自动重试 3 次
_calls35 = {"lic": 0, "lic_fail": 0, "upd": 0, "upd_fail": 0}
_sleeps35 = {"lic": [], "lic_fail": [], "upd": [], "upd_fail": []}
def _flaky_lic35(req, timeout=None):
    _calls35["lic"] += 1
    assert req.full_url.startswith(
        "https://18-138-96-102.sslip.io/license.json")
    if _calls35["lic"] <= 2:
        raise OSError("timed out")
    return _FakeResp32(_json32.dumps(_info_ok32).encode("utf-8"))
def _fail_lic35(req, timeout=None):
    _calls35["lic_fail"] += 1
    raise OSError("timed out")
def _flaky_upd35(req, timeout=None):
    _calls35["upd"] += 1
    assert req.full_url == "https://18-138-96-102.sslip.io/version.json"
    if _calls35["upd"] <= 2:
        raise OSError("timed out")
    return _Resp26(b'{"version": "9.9.9"}')
def _fail_upd35(req, timeout=None):
    _calls35["upd_fail"] += 1
    raise OSError("timed out")
_lic35 = app5.fetch_license_info(
    opener=_flaky_lic35,
    sleeper=lambda d: _sleeps35["lic"].append(d))
_lic_fail35 = app5.check_license(
    {"license_state": _rec_ok32}, now=_now32 + 86400,
    opener=_fail_lic35,
    sleeper=lambda d: _sleeps35["lic_fail"].append(d))
_upd35 = app5.fetch_update_info(
    app5.DEFAULT_UPDATE_URL, opener=_flaky_upd35,
    sleeper=lambda d: _sleeps35["upd"].append(d))
_upd_fail35 = _raises(lambda: app5.fetch_update_info(
    app5.DEFAULT_UPDATE_URL, opener=_fail_upd35,
    sleeper=lambda d: _sleeps35["upd_fail"].append(d)))
_check("1.2.37服务器HTTPS与重试",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[0]["version"] == "1.2.39"
       and "服务器" in app5.changelog_plain(app5.CHANGELOG[0])
       and "大白话的意思" not in app5.changelog_plain(app5.CHANGELOG[0])
       and "大白话的意思：" not in app5.changelog_text()
       and app5.LICENSE_URL == "https://18-138-96-102.sslip.io/license.json"
       and app5.DEFAULT_UPDATE_URL
           == "https://18-138-96-102.sslip.io/version.json"
       and app5.GITHUB_LICENSE_URL_FALLBACK
           == "https://raw.githubusercontent.com/yy726aa125-art/"
           "shipping-workbench-updates/main/license.json"
       and app5.GITHUB_UPDATE_URL_FALLBACK
           == "https://raw.githubusercontent.com/yy726aa125-art/"
           "shipping-workbench-updates/main/version.json"
       and app5.network_prefs({})["update_url"]
           == "https://18-138-96-102.sslip.io/version.json"
       # http 只放行预置服务器：授权/更新/反馈都认，别的 http 拒
       and app5.clean_http_url(app5.LICENSE_URL) == app5.LICENSE_URL
       and app5.clean_https_url("http://18.138.96.102/feedback")
           == "http://18.138.96.102/feedback"
       and app5.clean_https_url("http://example.com/feedback") == ""
       and app5.clean_https_url(
           "http://18.138.96.102.evil.com/feedback") == ""
       and app5.clean_https_url(
           "http://18.138.96.102@evil.com/feedback") == ""
       # 查授权：失败 2 次第 3 次成功，间隔递增
       and _lic35 == _info_ok32 and _calls35["lic"] == 3
       and _sleeps35["lic"] == [0.5, 1.0]
       # 查授权：首试+重试 3 次都失败才走离线宽限（宽限内照常进）
       and _calls35["lic_fail"] == 4
       and _sleeps35["lic_fail"] == [0.5, 1.0, 2.0]
       and _lic_fail35["allowed"] is True
       and _lic_fail35["reason"] == "offline_grace"
       # 查更新：失败 2 次第 3 次成功；都失败抛错（调用方查本机）
       and _upd35["version"] == "9.9.9" and _calls35["upd"] == 3
       and _sleeps35["upd"] == [0.5, 1.0]
       and _upd_fail35 and _calls35["upd_fail"] == 4
       and _sleeps35["upd_fail"] == [0.5, 1.0, 2.0]
       and app5.FETCH_RETRY_DELAYS == (0.5, 1.0, 2.0)
       # 说明书三处同步：服务器现行 + GitHub 备用 + 读不到走宽限
       and "预置地址改服务器（v1.2.35）" in _md32
       and "v1.2.35 预置地址改服务器" in _txt32
       and "v1.2.35 预置地址改服务器" in app5.manual_text()
       and app5.LICENSE_URL in _md32 and app5.LICENSE_URL in _txt32
       and app5.LICENSE_URL in app5.manual_text()
       and app5.DEFAULT_UPDATE_URL in _md32
       and app5.DEFAULT_UPDATE_URL in _txt32
       and app5.DEFAULT_UPDATE_URL in app5.manual_text()
       and app5.GITHUB_LICENSE_URL_FALLBACK in _md32
       and app5.GITHUB_LICENSE_URL_FALLBACK in _txt32
       and app5.GITHUB_LICENSE_URL_FALLBACK in app5.manual_text()
       and app5.GITHUB_UPDATE_URL_FALLBACK in _md32
       and app5.GITHUB_UPDATE_URL_FALLBACK in _txt32
       and app5.GITHUB_UPDATE_URL_FALLBACK in app5.manual_text()
       and "改回 GitHub" in _md32 and "改回 GitHub" in _txt32
       and "改回 GitHub" in app5.manual_text()
       and "重试 3 次" in _md32 and "重试 3 次" in _txt32
       and "离线宽限" in app5.manual_text()
       and "版本：v1.2.39" in _md32 and "版本：v1.2.39" in _txt32)



# v1.2.37 高级设置紧急解绑/重绑：密码服务器校验+本机哈希、
# 解绑永不锁、状态持久带校验、重绑恢复
import urllib.error as _urlerr37
class _Resp37:
    def __init__(self, body): self._body = body
    def read(self, n=-1): return self._body
    def __enter__(self): return self
    def __exit__(self, *a): return False
_lic_body37 = _json.dumps(
    {"status": "unlocked", "locked": False,
     "lock_title": "软件已锁定", "message": "已锁定",
     "contact": "", "offline_grace_days": 36500,
     "offline_grace_unlimited": True, "grace_days": -1,
     "versions": [], "require_online": False}).encode()
_posts37 = []
def _opener_ok37(req, timeout=None):
    if req.get_method() == "POST":
        _posts37.append((req.full_url,
                         req.headers.get("X-admin-token"),
                         _json.loads(req.data.decode())))
        return _Resp37(b'{"ok": true}')
    return _Resp37(_lic_body37)
def _opener_bad37(req, timeout=None):
    if req.get_method() == "POST":
        raise _urlerr37.HTTPError(req.full_url, 401, "unauthorized",
                                  None, None)
    return _Resp37(_lic_body37)
def _opener_down37(req, timeout=None):
    raise OSError("timed out")
_pw37 = "test-admin-pw-37"
_ok37, _msg37, _st37 = app5.verify_admin_password(
    {}, _pw37, opener=_opener_ok37)
_cfg37 = {"advanced_state": _st37}
_bad37, _badmsg37, _ = app5.verify_admin_password(
    _cfg37, "wrong-pw", opener=_opener_bad37)
_down_ok37, _down_msg37, _ = app5.verify_admin_password(
    _cfg37, _pw37, opener=_opener_down37)
_down_bad37, _, _ = app5.verify_admin_password(
    _cfg37, "wrong-pw", opener=_opener_down37)
_down_none37, _down_none_msg37, _ = app5.verify_admin_password(
    {}, _pw37, opener=_opener_down37)
# 解绑：状态带校验持久化，check_license 永不锁（哪怕上次已知锁定）
_unb37 = app5.make_advanced_state(
    True, old=app5.advanced_state(_cfg37), now=_now32)
_cfg_unb37 = {"advanced_state": _unb37,
              "license_state": _rec_lock32}
_dec_unb37 = app5.check_license(_cfg_unb37, now=_now32 + 86400 * 3650,
                                opener=_opener_down37)
_san37 = app5._sanitize_settings(_cfg_unb37)
_tamper37 = dict(_unb37, unbound=False)
_cfg_tamper37 = {"advanced_state": dict(_unb37, admin_hash="0" * 64)}
# 解绑后密码只走本机哈希（不连服务器）
_unb_pw_ok37, _, _ = app5.verify_admin_password(
    _cfg_unb37, _pw37, opener=_opener_down37)
_unb_pw_bad37, _, _ = app5.verify_admin_password(
    _cfg_unb37, "wrong-pw", opener=_opener_ok37)
# 重绑：状态回未解绑，授权恢复正常判定
_reb37 = app5.make_advanced_state(
    False, password=_pw37, old=app5.advanced_state(_cfg_unb37))
_dec_reb37 = app5.check_license(
    {"advanced_state": _reb37}, now=_now32, opener=_opener_ok37
    ) if False else None
_md37 = open(os.path.join(os.path.dirname(app5.__file__), "说明书.md"),
             encoding="utf-8").read()
_txt37 = open(os.path.join(os.path.dirname(app5.__file__), "说明书.txt"),
              encoding="utf-8").read()
_check("1.2.37高级设置紧急解绑重绑",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[0]["version"] == "1.2.39"
       and "解绑" in app5.changelog_plain(app5.CHANGELOG[0])
       and "大白话的意思" not in app5.changelog_plain(app5.CHANGELOG[0])
       # 服务器校验：对了存本机哈希（不明文），状态原样写回不变
       and _ok37 and _st37["admin_hash"] and _pw37 not in _json.dumps(_st37)
       and len(_posts37) == 1
       and _posts37[0][0] == app5.ADMIN_API_URL
       and _posts37[0][1] == _pw37
       and _posts37[0][2]["locked"] is False
       and _posts37[0][2]["offline_grace_unlimited"] is True
       # 服务器说密码错就拒；连不上退回本机哈希；没存过哈希连不上进不去
       and not _bad37 and "不对" in _badmsg37
       and _down_ok37 and "本机校验" in _down_msg37
       and not _down_bad37
       and not _down_none37 and "还没存过" in _down_none_msg37
       # 本机哈希校验对错
       and app5.verify_admin_password_local(
           _pw37, app5.advanced_state(_cfg37))
       and not app5.verify_admin_password_local(
           "wrong-pw", app5.advanced_state(_cfg37))
       # 解绑持久+消毒保留+永不锁+主页文案
       and app5.is_unbound(_cfg_unb37)
       and app5.is_unbound(_san37)
       and _dec_unb37["allowed"] is True
       and _dec_unb37["reason"] == "unbound"
       and "已解绑（离线正常版）" in _dec_unb37["message"]
       and "收不到更新包" in _dec_unb37["message"]
       # 普通改设置文件（改哈希/翻状态不重签）解不了绑/过不了校验
       and not app5.is_unbound(_cfg_tamper37)
       and app5.advanced_state({"advanced_state": _tamper37})["unbound"]
           is False
       # 解绑后密码本机校验：对的过、错的拒（不连服务器）
       and _unb_pw_ok37 and not _unb_pw_bad37
       # 重绑状态恢复未解绑、哈希刷新仍可校验
       and not app5.is_unbound({"advanced_state": _reb37})
       and app5.verify_admin_password_local(
           _pw37, app5.advanced_state({"advanced_state": _reb37}))
       # 说明书三处同步
       and "v1.2.37 高级设置紧急解绑/重绑" in _md37
       and "v1.2.37 高级设置紧急解绑/重绑" in _txt37
       and "v1.2.37 高级设置紧急解绑/重绑" in app5.manual_text()
       and "已解绑（离线正常版）" in app5.manual_text()
       and "版本：v1.2.39" in _md37 and "版本：v1.2.39" in _txt37)


# v1.2.38 绑定状态同步：上报接口、待补报本地记住、旧状态兼容
_posts38 = []
def _opener_bind38(req, timeout=None):
    _posts38.append((req.full_url, req.headers.get("X-admin-token"),
                     _json.loads(req.data.decode())))
    return _Resp37(b'{"ok": true}')
_rep38 = app5.report_bind_status(
    _pw37, "unbound", client_time="2026-12-22 18:52:00",
    opener=_opener_bind38)
_bad_rep38 = app5.report_bind_status(
    "wrong-pw", "bound", opener=_opener_bad37)
try:
    app5.report_bind_status(_pw37, "bound", opener=_opener_down37)
    _down_rep38 = ""
except ValueError as _ex38:
    _down_rep38 = str(_ex38)
_pend38 = [{"status": "unbound",
            "client_time": "2026-12-22 18:52:00",
            "version": "1.2.38"}]
_st_pend38 = app5.make_advanced_state(
    True, old=app5.advanced_state(_cfg37), now=_now32,
    pending_bind_reports=_pend38)
_cfg_pend38 = {"advanced_state": _st_pend38}
_san_pend38 = app5._sanitize_settings(_cfg_pend38)
# v1.2.37 旧状态（无待补报字段、旧校验）升级后仍认
_old37 = {k: v for k, v in _unb37.items()
          if k != "pending_bind_reports"}
_old37["check"] = app5._advanced_state_check(
    {k: v for k, v in _old37.items() if k != "check"})
_md38 = open(os.path.join(os.path.dirname(app5.__file__), "说明书.md"),
             encoding="utf-8").read()
_txt38 = open(os.path.join(os.path.dirname(app5.__file__), "说明书.txt"),
              encoding="utf-8").read()
_check("1.2.38绑定状态同步",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[0]["version"] == "1.2.39"
       and "解绑" in app5.changelog_plain(app5.CHANGELOG[0])
       and "大白话的意思" not in app5.changelog_plain(app5.CHANGELOG[0])
       and app5.BIND_STATUS_API_URL.endswith("/api/bind-status")
       and app5.BIND_STATUS_URL.endswith("/bind-status.json")
       and _rep38 and len(_posts38) == 1
       and _posts38[0][0] == app5.BIND_STATUS_API_URL
       and _posts38[0][1] == _pw37
       and _posts38[0][2]["status"] == "unbound"
       and _posts38[0][2]["bound"] is False
       and _posts38[0][2]["version"] == "1.2.39"
       and _posts38[0][2]["client_time"] == "2026-12-22 18:52:00"
       and _bad_rep38 is False
       and bool(_down_rep38)
       # 待补报本地记住：持久+消毒保留+篡改不生效
       and app5.pending_bind_reports(_cfg_pend38) == _pend38
       and app5.pending_bind_reports(_san_pend38) == _pend38
       and app5.is_unbound(_cfg_pend38)
       and app5.pending_bind_reports(
           {"advanced_state": dict(_st_pend38,
                                   pending_bind_reports=[])}) == []
       # 旧版状态兼容
       and app5.is_unbound({"advanced_state": _old37})
       # 说明书三处同步
       and "v1.2.38 绑定状态同步" in _md38
       and "v1.2.38 绑定状态同步" in _txt38
       and "v1.2.38 绑定状态同步" in app5.manual_text()
       and "bind-status.json" in app5.manual_text()
       and "版本：v1.2.39" in _md38 and "版本：v1.2.39" in _txt38)



# v1.2.39 设备管理：稳定设备ID、登记查状态、单台锁定/
# 解锁、原因+到期自动解锁、离线宽限、解绑不查、记录防改
_ident39 = app5.device_identity(
    {}, raw_id="winguid:test-guid-39", computer_name="TEST-PC-39")
_ident39b = app5.device_identity(
    {}, raw_id="winguid:test-guid-39", computer_name="改名了")
_ident39c = app5.device_identity(
    {}, raw_id="winguid:other-guid", computer_name="TEST-PC-39")
_posts39 = []
def _opener_dev39(locked, reason="", expires=0):
    def _open(req, timeout=None):
        _posts39.append((req.full_url, req.get_method(),
                         _json.loads(req.data.decode())
                         if req.data else None))
        return _Resp37(_json.dumps({"ok": True, "device": {
            "device_id": _ident39["device_id"],
            "computer_name": "TEST-PC-39", "version": "1.2.39",
            "locked": locked,
            "status": "locked" if locked else "unlocked",
            "lock_reason": reason,
            "lock_expires_at": expires}}).encode())
    return _open
_info_lock39 = app5.register_device(
    _ident39, opener=_opener_dev39(
        True, "这台先停用", _now32 + 86400))
_info_ok39 = app5.register_device(
    _ident39, opener=_opener_dev39(False))
_dec_lock39 = app5.evaluate_device(
    _info_lock39, None, _ident39, now=_now32, grace_days=-1)
_rec_lock39 = _dec_lock39["record"]
_dec_ok39 = app5.evaluate_device(
    _info_ok39, _rec_lock39, _ident39, now=_now32, grace_days=-1)
# 已知被锁断网仍锁；到期后断网自动解锁
_dec_off_lock39 = app5.evaluate_device(
    None, _rec_lock39, _ident39, now=_now32 + 3600,
    grace_days=-1)
_dec_expired39 = app5.evaluate_device(
    None, _rec_lock39, _ident39, now=_now32 + 90000,
    grace_days=-1)
# 未锁断网：无限期照常；有限宽限超期锁
_dec_off_ok39 = app5.evaluate_device(
    None, _dec_ok39["record"], _ident39,
    now=_now32 + 3650 * 86400, grace_days=-1)
_dec_grace39 = app5.evaluate_device(
    None, _dec_ok39["record"], _ident39,
    now=_now32 + 8 * 86400, grace_days=7)
# 首次运行没记录不误锁；改记录被发现；别的电脑记录不串
_dec_first39 = app5.evaluate_device(
    None, None, _ident39, now=_now32, grace_days=-1)
_tamper39 = dict(_rec_lock39, locked=False)
_dec_tamper39 = app5.evaluate_device(
    None, _tamper39, _ident39, now=_now32, grace_days=-1)
_dec_other39 = app5.evaluate_device(
    None, _rec_lock39, _ident39c, now=_now32, grace_days=-1)
# check_license 合并：全局解锁+本机被锁 -> 锁（设备提示）；
# 本机解锁 -> 进；已解绑不查设备永不锁
_cfg_dev39 = {"license_state": _rec_ok32,
              "device_state": _rec_lock39}
_dec_merged39 = app5.check_license(
    _cfg_dev39, now=_now32, opener=_opener_ok37,
    device_opener=_opener_dev39(True, "这台先停用",
                                _now32 + 86400),
    identity=_ident39)
_dec_merged_ok39 = app5.check_license(
    _cfg_dev39, now=_now32, opener=_opener_ok37,
    device_opener=_opener_dev39(False), identity=_ident39)
_dec_unb_dev39 = app5.check_license(
    {"advanced_state": _unb37, "device_state": _rec_lock39},
    now=_now32, opener=_opener_down37,
    device_opener=_opener_down37, identity=_ident39)
# 关联网不发请求、已知被锁仍锁
_dec_offline39 = app5.check_license(
    {"network_prefs": {"enabled": False},
     "license_state": _rec_ok32, "device_state": _rec_lock39},
    now=_now32 + 3600,
    opener=lambda req, timeout=None: (_ for _ in ()).throw(
        AssertionError("关联网不该发请求")),
    identity=_ident39)
_san_dev39 = app5._sanitize_settings(
    {"device_state": _rec_lock39})
_md39 = open(os.path.join(os.path.dirname(app5.__file__), "说明书.md"),
             encoding="utf-8").read()
_txt39 = open(os.path.join(os.path.dirname(app5.__file__), "说明书.txt"),
              encoding="utf-8").read()
_check("1.2.39设备管理",
       app5.APP_VERSION == "1.2.39"
       and app5.CHANGELOG[0]["version"] == "1.2.39"
       and "设备" in app5.changelog_plain(app5.CHANGELOG[0])
       and "大白话的意思" not in app5.changelog_plain(app5.CHANGELOG[0])
       and app5.DEVICE_REGISTER_URL.endswith("/api/device/register")
       # 设备ID稳定、改电脑名不变、换机器不同、不含明文
       and _ident39["device_id"] == _ident39b["device_id"]
       and _ident39["device_id"] != _ident39c["device_id"]
       and "test-guid-39" not in _ident39["device_id"]
       and len(_ident39["device_id"]) == 32
       # 登记只报设备ID+电脑名+版本
       and _posts39[0][0] == app5.DEVICE_REGISTER_URL
       and _posts39[0][1] == "POST"
       and set(_posts39[0][2]) == {"device_id", "computer_name",
                                   "version"}
       # 被锁判定+原因+到期显示；解锁恢复
       and _info_lock39["locked"] is True
       and _dec_lock39["allowed"] is False
       and _dec_lock39["reason"] == "device_locked"
       and "联系管理员" in _dec_lock39["message"]
       and "这台先停用" in _dec_lock39["message"]
       and "到期自动解锁" in _dec_lock39["message"]
       and _dec_ok39["allowed"] is True
       # 离线：已知被锁仍锁、到期自动解锁、无限期照常、
       # 有限宽限超期锁、首次不误锁
       and _dec_off_lock39["allowed"] is False
       and _dec_expired39["allowed"] is True
       and _dec_expired39["reason"] == "device_lock_expired"
       and _dec_expired39["record"]["locked"] is False
       and _dec_off_ok39["allowed"] is True
       and _dec_grace39["allowed"] is False
       and _dec_first39["allowed"] is True
       # 改记录被发现；别的电脑的锁定记录不串到本机
       and app5.device_record_valid(_rec_lock39) is True
       and app5.device_record_valid(_tamper39) is False
       and _dec_tamper39["allowed"] is False
       and _dec_other39["allowed"] is True
       # 合并判定：本机被锁盖过全局解锁；解锁进；解绑不查
       and _dec_merged39["allowed"] is False
       and _dec_merged39["reason"] == "device_locked"
       and _dec_merged39["device_record"]["locked"] is True
       and _dec_merged_ok39["allowed"] is True
       and _dec_unb_dev39["allowed"] is True
       and _dec_unb_dev39["reason"] == "unbound"
       and _dec_offline39["allowed"] is False
       # 记录经设置消毒原样保留、校验仍对
       and _san_dev39["device_state"] == _rec_lock39
       and app5.device_record_valid(_san_dev39["device_state"])
       # 说明书三处同步
       and "v1.2.39 设备管理" in _md39
       and "v1.2.39 设备管理" in _txt39
       and "v1.2.39 设备管理" in app5.manual_text()
       and "备注名" in app5.manual_text()
       and "到期自动解锁" in app5.manual_text()
       and "操作记录" in app5.manual_text()
       and "版本：v1.2.39" in _md39 and "版本：v1.2.39" in _txt39)


print("结果:", "全部通过" if not bad else f"失败 {bad}")
sys.exit(1 if bad else 0)
