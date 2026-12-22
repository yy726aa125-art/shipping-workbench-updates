#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""通用装箱单解析器 app4：适配 FedEx / SEA(N.W+G.W+板唛) / 拼板 / SET套装 等版式。

数据严格原则：解析结果与 PDF 的 TTL 汇总逐项核对；对不上、孤儿行归属靠推定、
板数靠推定等情况全部写入 doc["warnings"] / row["warnings"]，绝不静默糊弄。
导出前应检查 check(doc) 非空则禁止导出、人工确认（沿用 app3 的强制核对关卡）。

行结构 row:
  sn, pn, cartons(None=与其它货物拼箱、单据未给箱数), qty,
  gw_parts[(箱数,单箱毛重)], gw_value, gw_formula(数值或"=12*8.24+1.72"式字符串),
  nw_parts[(箱数,单箱净重)], nw_value, nw_formula, boards(None=无板/未定), note, warnings
doc: sn, date, via, rows, ttl_qty/ttl_ctn/ttl_nw/ttl_gw, pallet_*, combine_with, warnings, file
"""
import re, os, sys, glob
from collections import OrderedDict
from datetime import datetime
try:
    from pypdf import PdfReader
except ImportError:
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "libs"))
    from pypdf import PdfReader


def n(s):
    return float(str(s).replace(",", "").replace("$", ""))


def fmt(x):
    """公式里的数字格式与人工填写一致：3.50->3.5，10.00->10，127.32不变。"""
    return f"{x:g}"


def parts_value(parts):
    return round(sum(c * w for c, w in parts), 2)


def carton_nw_formula(cartons, total):
    """净重公式统一箱数×单箱净重（所有 SN 都不能从板数算净重）；
    单箱取两位小数、尾差补上，总净重不变。"""
    if not cartons or total is None:
        return None
    cartons = int(cartons)
    per = round(float(total) / cartons, 2)
    if per <= 0:
        per = round(float(total) / cartons, 4)
    tail = round(float(total) - cartons * per, 4)
    return f"={cartons}*{fmt(per)}" + (f"{tail:+g}" if tail else "")


def parts_formula(parts):
    """[(12,8.24),(1,1.72)] -> '=12*8.24+1.72'；单箱单值 -> 数值本身。"""
    if not parts:
        return None
    terms = [f"{c}*{fmt(w)}" if c > 1 else fmt(w) for c, w in parts]
    if len(terms) == 1 and "*" not in terms[0]:
        return float(terms[0])
    return "=" + "+".join(terms)


MEAS_RE = re.compile(r"^\d+(?:\.\d+)?\s*[*xX]\s*\d")


def _numeric_prefix(rest):
    """取明细行金额之后、尺寸/品名之前的纯数字字段串。"""
    toks = rest.split()
    out = []
    for t in toks:
        if MEAS_RE.match(t) or re.fullmatch(r"[\d,]+(?:\.\d+)?", t) is None and \
                re.fullmatch(r"\d+-\d+", t) is None:
            break
        if MEAS_RE.match(t):
            break
        out.append(t)
    return out


def _ctn_from_cno(cno, qty=None, qty_ctn=None):
    """C/no. '1-24'->24；单个箱号'9'->1箱（尾箱）。"""
    m = re.fullmatch(r"(\d+)-(\d+)", cno)
    if m:
        return int(m.group(2)) - int(m.group(1)) + 1
    return 1


def parse_pdf(path, peers=None):
    """解析一份装箱单。peers: {SN: doc}，拼板单(Combine with SNxxxx)扣减公式需要对方TTL毛重；
    批量解析请用 parse_batch() 自动互联。"""
    text = "\n".join((p.extract_text() or "") for p in PdfReader(path).pages)
    lines = text.splitlines()
    warnings = []
    detail_calc_errors = []

    def _check_detail(pn, qty, qty_ctn, ctn, nw_c=None, gw_c=None,
                      ttl_nw=None, ttl_gw=None, gw_exact=True):
        # TJ 明细算术复算：行 TTL 净/毛重以前被丢弃，单上算错
        # 也看不出来。数量须被 QTY/CTN×箱数覆盖（尾箱可少，
        # 但不能少到整箱）；净重=单箱×箱数（尾箱可轻）；
        # 毛重同理，SEA 行 TTL 毛重可含板重（多出的正差是板重，
        # 如 260033 多 15），少于箱毛重才是算错。
        if qty_ctn and ctn:
            if qty > qty_ctn * ctn + 0.05:
                detail_calc_errors.append(
                    f"明细 {pn} 数量 {qty} 超过 QTY/CTN {qty_ctn}×{ctn}箱"
                    f"={qty_ctn * ctn}，SN 可能算错，请核对")
            elif ctn > 1 and qty <= qty_ctn * (ctn - 1):
                detail_calc_errors.append(
                    f"明细 {pn} 数量 {qty} 只需 {ctn - 1} 箱"
                    f"（QTY/CTN {qty_ctn}），单上写 {ctn} 箱，"
                    "SN 可能算错，请核对")
        if nw_c is not None and ttl_nw is not None and ctn:
            expect = round(nw_c * ctn, 2)
            tail_ok = (qty_ctn and qty < qty_ctn * ctn
                       and nw_c * (ctn - 1) - 0.05 <= ttl_nw <= expect + 0.05)
            if abs(expect - ttl_nw) > 0.05 and not tail_ok:
                detail_calc_errors.append(
                    f"明细 {pn} 净重对不上：{ctn}箱×{fmt(nw_c)}={fmt(expect)}，"
                    f"单上行 TTL 净重 {fmt(ttl_nw)}，"
                    f"差 {fmt(round(expect - ttl_nw, 2))}，SN 可能算错，请核对")
        if gw_c is not None and ttl_gw is not None and ctn:
            expect = round(gw_c * ctn, 2)
            diff = round(expect - ttl_gw, 2)
            if diff > 0.05 or (gw_exact and diff < -0.05):
                detail_calc_errors.append(
                    f"明细 {pn} 毛重对不上：{ctn}箱×{fmt(gw_c)}={fmt(expect)}，"
                    f"单上行 TTL 毛重 {fmt(ttl_gw)}，"
                    f"差 {fmt(diff)}，SN 可能算错，请核对")

    m = re.search(r"S/N\s*:?\s*([0-9]{6,7}(?:-[A-Z]\d?)?)(?![0-9A-Za-z])", text)
    sn = m.group(1) if m else os.path.splitext(os.path.basename(path))[0]
    d = re.search(r"X-FTY DATE\s*:?[^\d]{0,80}?([0-9]{1,2})/([0-9]{1,2})/([0-9]{4})", text, re.S)
    date = datetime(int(d.group(3)), int(d.group(1)), int(d.group(2))) if d else None
    via_m = re.search(r"VIA\s*:\s*([A-Za-z]+)", text)
    via_raw = via_m.group(1).upper() if via_m else ""
    via = {"FEDEX": "FedEx", "SEA": "SEA"}.get(via_raw, via_raw)

    header = next((ln for ln in lines if "QTY/CTN" in ln), "")
    sea_nw = "N.W/CTN" in header          # SEA版式：带单箱净重+板唛
    combine_all=[]
    for _cm in re.finditer(r"Combine(?:d)? with\s+([^\n]+(?:\n\s*[&+][^\n]+)?)",text,re.I|re.S):
        for _n in re.findall(r"S/?N\s*:?\s*([0-9]{6,7}(?:-[A-Z]\d?)?)",_cm.group(1),re.I):
            if _n not in combine_all:combine_all.append(_n)
        if not combine_all:
            for _n in re.findall(r"(?:^|[&+/、,]\s*)([0-9]{6,7}(?:-[A-Z]\d?)?)(?=\s*(?:[&+/、,]|$))",_cm.group(1)):
                if _n not in combine_all:combine_all.append(_n)
    # 中文合板备注（SN264332「与SN264333 合板」）：同样是拼板，
    # 对方 SN 要带进重量板唛，批量导入时也要互联扣重。
    for _n in re.findall(r"(?:与|和)\s*S/?N\s*:?\s*([0-9]{6,7}(?:-[A-Z]\d?)?)\s*(?:合板|拼板|合拼|拼合)", text, re.I):
        if _n != sn and _n not in combine_all:
            combine_all.append(_n)
    combine_with = combine_all[0] if combine_all else None
    is_set = bool(re.search(r"(?i)SET\s+INCLUDE|INCLUDE[^\n]{0,40}\bSET\b|套装",text))

    # ---------- TTL 汇总 ----------
    ttl_qty = ttl_ctn = ttl_nw = ttl_gw = None
    ttl_m = re.search(r"^TTL:\s*([0-9,]+)\s+\$?([0-9,.]+)\s+([0-9]+)\s+([0-9.]+)(?:\s+([0-9.]+))?",
                      text, re.M)
    if ttl_m:
        ttl_qty, ttl_ctn = int(n(ttl_m.group(1))), int(ttl_m.group(3))
        if sea_nw and ttl_m.group(5):            # SEA: qty amount ctn NW GW
            ttl_nw, ttl_gw = n(ttl_m.group(4)), n(ttl_m.group(5))
        elif "Total Pallet" in header and ttl_m.group(5):
            ttl_gw = n(ttl_m.group(5))           # Q版式: qty amount ctn 箱毛重 含板毛重 板数
        else:                                    # FedEx: qty amount ctn GW
            ttl_gw = n(ttl_m.group(4))
    plt_m = re.search(r"(?:TTL PLT|Total PLT|Total Pallet):\s*(?:PLT\s*)?([0-9]+)", text)
    pallet_total = int(plt_m.group(1)) if plt_m else None

    # ---------- 板唛 Pallet Mark ----------
    pallet_pairs = [(n(a), n(b)) for a, b in
                    re.findall(r"N\.?W\.?:?\s*([0-9.]+)\s*KGS?\s*[,;]\s*G\.?W\.?:?\s*([0-9.]+)\s*KGS?", text)]
    # 板唛里每组板数：P/N:1-2(...) P/N:3(...) / P/NO:1(...) 等
    pallet_counts = []
    for a, b in re.findall(r"P/N[O.]?:\s*(\d+)(?:-(\d+))?\s*\(", text):
        pallet_counts.append(int(b) - int(a) + 1 if b else 1)
    pallet_pns = re.findall(r"(?:ICC PN|TJ PN|ICCPN|PN):\s*([0-9A-Za-z\-/]+)", text)

    # ---------- 明细行 ----------
    groups = OrderedDict()

    def grp(pn):
        return groups.setdefault(pn, {
            "sn": sn, "pn": pn, "qty": 0, "cartons": 0, "gw_parts": [], "nw_parts": [],
            "missing_qty": 0, "boards": None, "note": "", "warnings": [],
            "_has_carton_info": False, "_orphan_assigned": False})

    detail_end = next((i for i, ln in enumerate(lines) if ln.startswith("TTL:")), len(lines))
    for ln in lines[:detail_end]:
        if "QTY/CTN" in ln or "P/N" in ln and "QTY" in ln:
            continue
        if sea_nw:
            # PN PN2 PO line qty price amount [qty/ctn nw gw c/no ttlNW ttlGW] meas desc
            mm = re.match(r"^(\S+)\s+(\S+)\s+(Q[0-9]+|[0-9]+)\s+([0-9]+)\s+([0-9,]+)\s+"
                          r"([0-9.]+)\s+([0-9,.]+)\s+(.*)$", ln)
            if mm and not re.fullmatch(r"Q[0-9]+", mm.group(2)):
                g = grp(mm.group(1)); qty = int(n(mm.group(5))); g["qty"] += qty
                nums = _numeric_prefix(mm.group(8))
                if len(nums) >= 6:
                    qty_ctn, nw_c, gw_c = int(n(nums[0])), n(nums[1]), n(nums[2])
                    ctn = _ctn_from_cno(nums[3], qty, qty_ctn)
                    _check_detail(mm.group(1), qty, qty_ctn, ctn, nw_c, gw_c,
                                  n(nums[4]), n(nums[5]), gw_exact=False)
                    g["cartons"] += ctn; g["_has_carton_info"] = True
                    g["nw_parts"].append((ctn, nw_c)); g["gw_parts"].append((ctn, gw_c))
                else:
                    g["missing_qty"] += qty
                continue
            # 单PN行：PN PO line qty price amount [qty/ctn nw gw c/no ttlNW ttlGW] desc
            # （无第二PN，如 SN264243；SET主编号行同形但金额后无数字串。
            # 以前一律当SET主编号行丢掉尾部数字串，箱数/净重识别不了。）
            mm = re.match(r"^(\S+)\s+(Q[0-9]+)\s+([0-9]+)\s+([0-9,]+)\s+"
                          r"([0-9.]+)\s+([0-9,.]+)\s+(.*)$", ln)
            if mm:
                g = grp(mm.group(1)); qty = int(n(mm.group(4))); g["qty"] += qty
                nums = _numeric_prefix(mm.group(7))
                if len(nums) >= 6:
                    qty_ctn, nw_c, gw_c = int(n(nums[0])), n(nums[1]), n(nums[2])
                    ctn = _ctn_from_cno(nums[3], qty, qty_ctn)
                    _check_detail(mm.group(1), qty, qty_ctn, ctn, nw_c, gw_c,
                                  n(nums[4]), n(nums[5]), gw_exact=False)
                    g["cartons"] += ctn; g["_has_carton_info"] = True
                    g["nw_parts"].append((ctn, nw_c)); g["gw_parts"].append((ctn, gw_c))
                else:
                    g["missing_qty"] += qty
                continue
            # SET子件行（92006-007 860 860 ...）不单独成行，数量已含在TTL套数里
            continue
        else:
            # Cust/QX 版式：PN PO PN2 line或PO qty price amount [qty/ctn (gw ctn total)] ...
            mm = re.match(r"^(\S+)\s+(\S+)\s+(\S+)\s+(\S+)\s+([0-9,]+)\s+([0-9.]+)\s+"
                          r"([0-9,.]+)\s+(.*)$", ln)
            if not mm or not re.search(r"[0-9]", mm.group(1)):
                continue
            g = grp(mm.group(1)); qty = int(n(mm.group(5))); g["qty"] += qty
            nums = _numeric_prefix(mm.group(8))
            if len(nums) >= 4:
                qty_ctn, gw_c, ctn = int(n(nums[0])), n(nums[1]), int(nums[2])
                _check_detail(mm.group(1), qty, qty_ctn, ctn,
                              gw_c=gw_c, ttl_gw=n(nums[3]))
                g["cartons"] += ctn; g["_has_carton_info"] = True
                g["gw_parts"].append((ctn, gw_c))
            elif len(nums) == 1:
                # 只有QTY/CTN、无箱数毛重：与其它货物拼箱，出货通知书上箱数/毛重留空
                g["_qty_ctn_only"] = int(n(nums[0]))
                g["missing_qty"] += qty
            else:
                g["missing_qty"] += qty

    # ---------- 页尾孤儿行（被挤出表格的箱数/重量字段） ----------
    tail = lines[detail_end:]
    orphans_sea, orphans_fedex, frag_gw = [], [], []
    for ln in tail:
        s = ln.strip()
        if sea_nw:
            mm = re.fullmatch(r"([0-9,]+)\s+([0-9.]+)\s+([0-9.]+)\s+(\d+-\d+)\s+([0-9.]+)\s+([0-9.]+)", s)
            if mm:
                orphans_sea.append((int(n(mm.group(1))), n(mm.group(2)), n(mm.group(3)),
                                    _ctn_from_cno(mm.group(4)),
                                    n(mm.group(5)), n(mm.group(6))))
                continue
            # 粘连版：TTL毛重与QTY/CTN粘在一起，如 75.6560 10.00 15.13 1-5 50.00
            mm = re.fullmatch(r"([0-9]+\.[0-9]{2})([0-9]+)\s+([0-9.]+)\s+([0-9.]+)\s+(\d+-\d+)\s+([0-9.]+)", s)
            if mm:
                orphans_sea.append((int(mm.group(2)), n(mm.group(3)), n(mm.group(4)),
                                    _ctn_from_cno(mm.group(5)),
                                    n(mm.group(6)), None))
                continue
        else:
            mm = re.fullmatch(r"([0-9,]+)\s+([0-9.]+)\s+([0-9]+)\s+([0-9.]+)(?:\s+\S+)?", s)
            if mm:
                orphans_fedex.append((int(n(mm.group(1))), n(mm.group(2)), int(mm.group(3))))
                continue
            mm = re.fullmatch(r"([0-9,]+)\s+([0-9.]+)\s+([0-9]+)", s)   # 500 3.37 1
            if mm:
                orphans_fedex.append((int(n(mm.group(1))), n(mm.group(2)), int(mm.group(3))))
                continue
            mm = re.fullmatch(r"([0-9.]+)\s+([0-9]+)\s+([0-9.]+)(?:\s+\S+)?", s)  # 12.01 1 12.01 meas
            if mm and n(mm.group(1)) == n(mm.group(3)):
                frag_gw.append(n(mm.group(1)))
                continue
            mm = re.fullmatch(r"([0-9.]+)(?:\s+\S+)?", s)               # 3.37 meas（碎片，已由500行覆盖时忽略）
            if mm and "." in s.split()[0]:
                frag_gw.append(n(mm.group(1)))

    if sea_nw:
        for qty_ctn, nw_c, gw_c, ctn, o_ttl_nw, o_ttl_gw in orphans_sea:
            # 页尾孤儿行按数量归属：QTY/CTN×箱数须覆盖该组缺失
            # 数量、且缺失数量落在尾箱区间（多于少一箱的容量）。
            # 以前按顺序硬归第一组，多组时静默归错行。多组对得上
            # 或都对不上都不自动归，警告人工确认。
            cands = [g for g in groups.values() if g["missing_qty"]
                     and qty_ctn and ctn
                     and qty_ctn * (ctn - 1) < g["missing_qty"] <= qty_ctn * ctn]
            if len(cands) != 1:
                warnings.append(
                    f"孤儿行 {qty_ctn}/{nw_c}/{gw_c}/{ctn}箱 "
                    + ("有多组数量对得上" if cands else "找不到数量对得上的归属行")
                    + "，未自动归属，请人工确认归哪一行")
                continue
            target = cands[0]
            _check_detail(target["pn"], target["missing_qty"], qty_ctn, ctn,
                          nw_c, gw_c, o_ttl_nw, o_ttl_gw, gw_exact=False)
            target["cartons"] += ctn
            target["nw_parts"].insert(0, (ctn, nw_c))
            target["gw_parts"].insert(0, (ctn, gw_c))
            target["_has_carton_info"] = True
            target["_orphan_assigned"] = True
            target["warnings"].append(
                f"页尾孤儿行 {qty_ctn}/{nw_c}/{gw_c}/{ctn}箱 按数量推定"
                "归属本行，需人工确认")
            target["missing_qty"] = 0
    else:
        for qty_ctn, gw_c, ctn in orphans_fedex:
            target = next((g for g in groups.values()
                           if g["missing_qty"] and qty_ctn and
                           abs(g["missing_qty"] / qty_ctn - ctn) < 0.01), None)
            if target is None:   # 500 3.37 1 型：QTY/CTN等于该行总数量
                target = next((g for g in groups.values()
                               if g["missing_qty"] == qty_ctn and ctn == 1), None)
            if target is None:
                warnings.append(f"孤儿行 {qty_ctn}/{gw_c}/{ctn}箱 找不到归属行")
                continue
            target["cartons"] += ctn
            target["gw_parts"].insert(0, (ctn, gw_c))
            target["_has_carton_info"] = True
            target["_orphan_assigned"] = True
            target["missing_qty"] = 0
        # 碎片毛重（如 12.01 1 12.01）：箱数预算内分配给最早的未定行，归属需人工确认
        known_ctn = sum(g["cartons"] for g in groups.values())
        for gw_c in frag_gw:
            if ttl_ctn is not None and known_ctn >= ttl_ctn:
                break
            if ttl_gw is not None and abs(gw_c - ttl_gw) < 0.005:
                continue    # 含板总毛重碎片，不是单行毛重
            if any(abs(parts_value(g["gw_parts"]) - gw_c) < 0.005 and g["_orphan_assigned"]
                   for g in groups.values()):
                continue    # 已被完整孤儿行覆盖的碎片
            target = next((g for g in groups.values() if g["missing_qty"]), None)
            if target is None:
                break
            target["cartons"] += 1
            target["gw_parts"].append((1, gw_c))
            target["_has_carton_info"] = True
            target["_orphan_assigned"] = True
            target["missing_qty"] = 0
            known_ctn += 1
            target["warnings"].append(
                f"页尾碎片毛重 {fmt(gw_c)} 按顺序推定归属本行（1箱），需人工确认")

    rows = list(groups.values())
    # ---------- 毛重/净重公式与板数 ----------
    pallet_gw_parts = []   # [(板数, 一板毛重)]
    if pallet_pairs:
        if len(pallet_pairs) == 1 and pallet_total and pallet_total > 1 and len(rows) == 1 \
                and ttl_gw and abs(pallet_total * pallet_pairs[0][1] - ttl_gw) < 0.01:
            pallet_gw_parts = [(pallet_total, pallet_pairs[0][1])]
        elif len(pallet_counts) == len(pallet_pairs):
            pallet_gw_parts = list(zip(pallet_counts, [gw for _, gw in pallet_pairs]))
        else:
            pallet_gw_parts = [(1, gw) for _, gw in pallet_pairs]

    if is_set and len(rows) == 1:
        # SET套装：主编号数量=套数（TTL数量含子件），箱数/毛重/净重取TTL，板数取板唛
        g = rows[0]
        g["cartons"] = ttl_ctn
        g["_has_carton_info"] = True
        g["missing_qty"] = 0
        g["gw_parts"], g["nw_parts"] = [], []
        g["_gw_plain"], g["_nw_plain"] = ttl_gw, ttl_nw
        g["boards"] = pallet_total
        g["note"] = "木卡板" if via == "SEA" else ""
        if ttl_qty and g["qty"] and ttl_qty % g["qty"] == 0 and ttl_qty != g["qty"]:
            warnings.append(f"SET套装：主编号数量 {g['qty']} 套，TTL数量 {ttl_qty}"
                            f"（含 {ttl_qty // g['qty']} 种/件子件），出货通知书按套数填")
    elif sea_nw and len(rows) == 1 and pallet_gw_parts and not combine_with:
        g = rows[0]
        g["_gw_formula_override"] = parts_formula(pallet_gw_parts)
        g["_gw_value_override"] = parts_value(pallet_gw_parts)
        g["boards"] = pallet_total
        g["note"] = "木卡板"
    elif sea_nw and len(rows) > 1 and pallet_total and pallet_total >= len(rows) \
            and len(pallet_pairs) == len(rows):
        # 每组一板（板唛逐组对应）：毛重取板唛一板毛重，净重按箱算
        for g, (pnw, pgw) in zip(rows, pallet_pairs):
            g["_gw_plain"] = pgw
            g["boards"] = 1
            g["note"] = "木卡板"
    elif sea_nw and len(rows) > 1 and pallet_total == 1:
        # 多组合拼一板：前几组按箱算毛重，最后一组 = TTL毛重 - 其余组（板重摊入最后一组）
        g = rows[-1]
        others = [parts_value(r["gw_parts"]) for r in rows[:-1]]
        if ttl_gw is not None and others:
            g["_gw_formula_override"] = "=" + fmt(ttl_gw) + "".join(
                f"-{fmt(v)}" for v in reversed(others))
            g["_gw_value_override"] = round(ttl_gw - sum(others), 2)
        rows[0]["boards"] = 1
        rows[0]["note"] = "木卡板"
    elif combine_with and pallet_pairs and rows:
        g = rows[0]
        combined_gw = pallet_pairs[0][1] if pallet_pairs else None
        _peer_docs=[(peers or {}).get(x) for x in combine_all]
        if combined_gw and _peer_docs and all(x and x.get("ttl_gw") is not None for x in _peer_docs):
            g["_gw_formula_override"] = "=" + fmt(combined_gw) + "".join(f"-{fmt(x['ttl_gw'])}" for x in _peer_docs)
            g["_gw_value_override"] = round(combined_gw - sum(x["ttl_gw"] for x in _peer_docs), 2)
        elif ttl_gw is not None:
            g["_gw_plain"] = ttl_gw
            warnings.append(f"与 SN{combine_with} 拼板：未提供对方单据，毛重暂填TTL值，"
                            f"扣减公式需批量解析生成")
        if pallet_pairs:      # 本单带板唛=板在本单名下
            g["boards"] = pallet_total or 1
            g["note"] = "木卡板"
        # 无板唛（Carton Marks）= 拼到对方板上，板数/备注留空
    elif sea_nw and len(rows) == 1 and not pallet_pairs:
        pass   # 无板唛单组：毛重/净重都按箱算（公式由 parts 生成）

    if not sea_nw:
        # FedEx/Q版式：TTL毛重与已分配毛重之差为板重，摊入最后一个孤儿行组，板记在该行
        assigned = [g for g in rows if g["_orphan_assigned"]]
        known_gw = round(sum(parts_value(g["gw_parts"]) for g in rows), 2)
        if ttl_gw is not None and assigned and abs(ttl_gw - known_gw) > 0.005:
            diff = round(ttl_gw - known_gw, 2)
            g = assigned[-1]
            g["_gw_formula_override"] = (parts_formula(g["gw_parts"]) if isinstance(
                parts_formula(g["gw_parts"]), str) else f"={fmt(parts_value(g['gw_parts']))}") \
                + f"+{fmt(diff)}"
            if not g["_gw_formula_override"].startswith("="):
                g["_gw_formula_override"] = "=" + g["_gw_formula_override"]
            g["_gw_value_override"] = round(parts_value(g["gw_parts"]) + diff, 2)
            g["boards"] = pallet_total or 1
            g["note"] = "胶卡板" if via == "SEA" else "胶合板"
            g["warnings"].append(f"板重 {fmt(diff)} 摊入本行毛重公式，板数记本行，需人工确认")
        # 板数严格按 PALLET# 有多少填多少，没有不填，不按箱数推定（禾蔡 2026-12-20）

    # ---------- 收尾：公式/数值/留空 ----------
    for g in rows:
        if not g["_has_carton_info"]:
            g["cartons"] = None
            if g["missing_qty"]:
                g["warnings"].append("单据未给箱数/毛重（拼箱），出货通知书留空")
        g["gw_value"] = g.pop("_gw_value_override", None)
        if g["gw_value"] is None:
            g["gw_value"] = g.get("_gw_plain")
        if g["gw_value"] is None and g["gw_parts"]:
            g["gw_value"] = parts_value(g["gw_parts"])
        g["gw_formula"] = g.pop("_gw_formula_override", None)
        if g["gw_formula"] is None:
            g["gw_formula"] = g["_gw_plain"] if "_gw_plain" in g else (
                g["gw_value"] if not g["gw_parts"] else parts_formula(g["gw_parts"]))
        g["nw_value"] = g.get("_nw_plain")
        if g["nw_value"] is None and g["nw_parts"]:
            g["nw_value"] = parts_value(g["nw_parts"])
        # SET 等纯总数净重也写箱数×单箱，不抄总数、不按板算
        g["nw_formula"] = carton_nw_formula(g["cartons"], g["_nw_plain"]) \
            if "_nw_plain" in g else (
                g["nw_value"] if not g["nw_parts"]
                else parts_formula(g["nw_parts"]))
        g.pop("_has_carton_info"); g.pop("_orphan_assigned"); g.pop("_qty_ctn_only", None)
        g.pop("_gw_plain", None); g.pop("_nw_plain", None)

    return {"sn": sn, "date": date, "via": via, "rows": rows, "file": path,
            "ttl_qty": ttl_qty, "ttl_ctn": ttl_ctn, "ttl_nw": ttl_nw, "ttl_gw": ttl_gw,
            "pallet_total": pallet_total, "pallet_pairs": pallet_pairs,
            "combine_with": combine_with, "combine_all": combine_all, "is_set": is_set, "warnings": warnings,
            "detail_calc_errors": detail_calc_errors}


def parse_batch(paths):
    """批量解析并互联拼板单（Combine with SNxxxx 的扣减公式需要对方TTL）。"""
    docs = [parse_pdf(p) for p in paths]
    peers = {d["sn"]: d for d in docs}
    out = []
    for p, d in zip(paths, docs):
        if d["combine_with"] and d["combine_with"] in peers:
            d = parse_pdf(p, peers=peers)
        out.append(d)
    return out


def check(doc):
    """与TTL逐项核对，返回差异列表（空=通过）。SET套装数量、拼箱留空行不算差异但有warnings。"""
    msgs = []
    q = sum(r["qty"] for r in doc["rows"])
    c = sum(r["cartons"] or 0 for r in doc["rows"])
    w = round(sum(r["gw_value"] or 0 for r in doc["rows"]), 2)
    nw = round(sum(r["nw_value"] or 0 for r in doc["rows"]), 2)
    if doc["ttl_qty"] is not None and q != doc["ttl_qty"] and not doc["is_set"]:
        msgs.append(f"数量 {q} ≠ TTL {doc['ttl_qty']}")
    if doc["ttl_ctn"] is not None and c != doc["ttl_ctn"]:
        msgs.append(f"箱数 {c} ≠ TTL {doc['ttl_ctn']}")
    if doc["ttl_gw"] is not None and abs(w - doc["ttl_gw"]) > 0.005:
        msgs.append(f"毛重 {w} ≠ TTL {doc['ttl_gw']}")
    if doc["ttl_nw"] is not None and abs(nw - doc["ttl_nw"]) > 0.005:
        msgs.append(f"净重 {nw} ≠ TTL {doc['ttl_nw']}")
    return msgs


def export_excel(docs, template, out):
    """按出货通知书模板导出（沿用app3，补净重公式/板数/备注）。核对未通过禁止导出。"""
    bad = [d["sn"] for d in docs if check(d)]
    if bad:
        raise ValueError("核对未通过，禁止导出：" + ", ".join(bad))
    import openpyxl
    wb = openpyxl.load_workbook(template)
    ws = wb["出货通知"] if "出货通知" in wb.sheetnames else wb.worksheets[0]
    for r in range(6, 80):
        for c in range(1, 17):
            ws.cell(row=r, column=c).value = None
    row = 6
    for doc in docs:
        for g in doc["rows"]:
            ws.cell(row=row, column=4).value = doc["sn"]
            ws.cell(row=row, column=5).value = g["pn"]
            ws.cell(row=row, column=6).value = g["cartons"]
            ws.cell(row=row, column=7).value = g["qty"]
            ws.cell(row=row, column=8).value = g["gw_formula"]
            ws.cell(row=row, column=9).value = g["nw_formula"]
            ws.cell(row=row, column=10).value = doc["date"]
            ws.cell(row=row, column=14).value = g["boards"]
            ws.cell(row=row, column=15).value = doc["via"]
            ws.cell(row=row, column=16).value = g["note"] or None
            row += 1
    wb.save(out)


if __name__ == "__main__" and len(sys.argv) > 1:
    paths = sys.argv[1:] or sorted(glob.glob(os.path.join(
        os.path.dirname(os.path.abspath(__file__)), "samples", "*", "*.pdf")))
    for doc in parse_batch(paths):
        print(f"SN {doc['sn']} {doc['date']} {doc['via']} TTL qty={doc['ttl_qty']} "
              f"ctn={doc['ttl_ctn']} nw={doc['ttl_nw']} gw={doc['ttl_gw']} check={check(doc)}")
        for r in doc["rows"]:
            print(f"  {r['pn']} 箱={r['cartons']} 量={r['qty']} 毛={r['gw_formula']} "
                  f"净={r['nw_formula']} 板={r['boards']} {r['note']} {r['warnings']}")
        for w_ in doc["warnings"]:
            print(f"  ⚠ {w_}")

def gui_main():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    import csv as _csv
    root = tk.Tk(); root.title("出货助手 Pro"); root.geometry("1120x640"); root.configure(bg="#f4f6fb")
    style = ttk.Style(); style.theme_use("clam")
    style.configure("Treeview", rowheight=28, font=("Microsoft YaHei", 10))
    style.configure("Treeview.Heading", font=("Microsoft YaHei", 10, "bold"), background="#2f54eb", foreground="white")
    tk.Label(root, text="出货助手 Pro", font=("Microsoft YaHei", 20, "bold"), bg="#f4f6fb", fg="#1d39c4").pack(pady=(14, 2))
    tk.Label(root, text="导入装箱单PDF → 自动分组计算核对 → 导出出货通知书（核对不过禁止导出）", font=("Microsoft YaHei", 11), bg="#f4f6fb", fg="#595959").pack()
    cols = ("SN", "成品编号", "箱数", "总数量", "总毛重", "毛重公式", "总净重", "净重公式", "板数", "备注")
    tree = ttk.Treeview(root, columns=cols, show="headings", height=14)
    for c in cols: tree.heading(c, text=c); tree.column(c, width=105, anchor="center")
    tree.pack(fill="both", expand=True, padx=16, pady=12)
    status = tk.Label(root, text="还没导入PDF", bg="#f4f6fb", fg="#595959", font=("Microsoft YaHei", 10), wraplength=1080)
    status.pack()
    docs = []
    def refresh():
        tree.delete(*tree.get_children())
        for doc in docs:
            for g in doc["rows"]:
                tree.insert("", "end", values=(doc["sn"], g["pn"], g["cartons"] if g["cartons"] is not None else "",
                    g["qty"], g.get("gw_value", ""), g.get("gw_formula", ""), g.get("nw_value", ""),
                    g.get("nw_formula", ""), g.get("boards") or "", g.get("note", "")))
        msgs = [f"{d['sn']}: " + "；".join(check(d)) for d in docs if check(d)]
        warns = [f"{d['sn']}: " + "；".join(d.get("warnings", [])) for d in docs if d.get("warnings")]
        if msgs:
            status.config(text="⚠ 核对未通过，禁止导出：" + " | ".join(msgs), fg="#cf1322")
        elif docs:
            t = f"✓ 核对通过：{len(docs)}份单据，数量/箱数/毛重/净重与TTL一致"
            if warns: t += "　待人工确认：" + " | ".join(warns)
            status.config(text=t, fg="#389e0d" if not warns else "#d48806")
    def import_pdf():
        paths = filedialog.askopenfilenames(filetypes=[("PDF", "*.pdf")])
        if not paths: return
        try:
            docs.extend(parse_batch(list(paths)))
        except Exception as ex:
            messagebox.showerror("解析失败", str(ex)); return
        refresh()
    def export_xl():
        if not docs: messagebox.showwarning("先导入PDF", "还没导入"); return
        bad = [d["sn"] for d in docs if check(d)]
        if bad: messagebox.showerror("核对未通过，禁止导出", "以下单据与TTL对不上：\n" + ", ".join(bad)); return
        tpl = filedialog.askopenfilename(title="选出货通知书模板", filetypes=[("Excel", "*.xlsx")])
        if not tpl: return
        out = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if out:
            try: export_excel(docs, tpl, out)
            except Exception as ex: messagebox.showerror("导出失败", str(ex)); return
            messagebox.showinfo("完成", "已导出 " + out)
    def export_csv():
        if not docs: messagebox.showwarning("先导入PDF", "还没导入"); return
        bad = [d["sn"] for d in docs if check(d)]
        if bad: messagebox.showerror("核对未通过，禁止导出", "以下单据与TTL对不上：\n" + ", ".join(bad)); return
        out = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if not out: return
        with open(out, "w", newline="", encoding="utf-8-sig") as f:
            w = _csv.writer(f); w.writerow(cols)
            for d in docs:
                for g in d["rows"]:
                    w.writerow([d["sn"], g["pn"], g["cartons"], g["qty"], g.get("gw_value"), g.get("gw_formula"),
                                g.get("nw_value"), g.get("nw_formula"), g.get("boards"), g.get("note", "")])
        messagebox.showinfo("完成", "已导出 " + out)
    bar = tk.Frame(root, bg="#f4f6fb"); bar.pack(pady=12)
    for text, cmd in [("导入PDF(可多选)", import_pdf), ("导出Excel出货通知书", export_xl),
                      ("导出CSV", export_csv),
                      ("清空", lambda: (docs.clear(), refresh()))]:
        tk.Button(bar, text=text, command=cmd, font=("Microsoft YaHei", 11), bg="#2f54eb", fg="white",
                  relief="flat", padx=14, pady=8).pack(side="left", padx=6)
    root.mainloop()

if __name__ == "__main__" and len(sys.argv) == 1:
    gui_main()
