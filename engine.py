import ast
import base64
import copy
import io
import math
import operator
import os
import re
import shutil
import tempfile
import zipfile
from typing import Any, Dict, List, Optional, Tuple

import jinja2
import openpyxl
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
from lxml import etree

VAR_PATTERN = re.compile(r"\$\{([^}]+)\}")
WT_PATTERN = re.compile(r"<w:t(?:\s+[^>]*)?>([\s\S]*?)</w:t>")
WP_PATTERN = re.compile(r"<w:p(?:\s[^>]*)?>[\s\S]*?</w:p>")

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W_TAG = f"{{{W_NS}}}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _unescape_xml(text: str) -> str:
    return (
        text.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", '"')
        .replace("&apos;", "'")
        .replace("&amp;", "&")
    )


def _xml_part_label(name: str) -> str:
    if re.match(r"^word/header\d*\.xml$", name):
        return "页眉"
    if re.match(r"^word/footer\d*\.xml$", name):
        return "页脚"
    return "正文"


# ===================== 1. 安全公式求值引擎 =====================

def rmb_upper(amount: Any) -> str:
    """将数字金额转换为规范人民币中文大写（如 100000 -> 壹拾万元整）。"""
    try:
        val = round(float(amount), 2)
    except (TypeError, ValueError):
        return ""
    if val < 0:
        return "负" + rmb_upper(-val)
    if val == 0:
        return "零元整"

    digits = "零壹贰叁肆伍陆柒捌玖"
    units = ["", "拾", "佰", "仟"]
    big_units = ["", "万", "亿", "兆"]

    int_part = int(val)
    dec_part = round((val - int_part) * 100)
    jiao = dec_part // 10
    fen = dec_part % 10

    result = ""
    if int_part > 0:
        s = str(int_part)
        groups = []
        while s:
            groups.append(s[-4:])
            s = s[:-4]
        zero_flag = False
        for idx in range(len(groups) - 1, -1, -1):
            g = groups[idx]
            g_val = int(g)
            if g_val == 0:
                if result and not zero_flag:
                    zero_flag = True
                continue
            if zero_flag:
                result += "零"
                zero_flag = False
            g_str = ""
            g_zero = False
            for i, ch in enumerate(g):
                d = int(ch)
                pos = len(g) - 1 - i
                if d == 0:
                    if g_str:
                        g_zero = True
                else:
                    if g_zero:
                        g_str += "零"
                        g_zero = False
                    g_str += digits[d] + units[pos]
            if len(groups) - 1 > idx and int(g[0]) == 0 and result and not result.endswith("零"):
                result += "零"
            result += g_str + big_units[idx]
        result += "元"

    if jiao == 0 and fen == 0:
        result += "整"
    else:
        if jiao > 0:
            result += digits[jiao] + "角"
        elif int_part > 0:
            result += "零"
        if fen > 0:
            result += digits[fen] + "分"
    return result


def _to_number(v: Any) -> float:
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        cleaned = v.replace(",", "").strip()
        if cleaned:
            try:
                return float(cleaned)
            except ValueError:
                return 0.0
    return 0.0


def _format_number(v: Any) -> str:
    if isinstance(v, str):
        return v
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, float):
        if abs(v - round(v)) < 1e-9:
            return str(int(round(v)))
        return f"{v:.2f}".rstrip("0").rstrip(".")
    return str(v)


_BIN_OPS = {
    ast.Add: operator.add,
    ast.Sub: operator.sub,
    ast.Mult: operator.mul,
    ast.Div: lambda a, b: a / b if b != 0 else 0.0,
}

_UNARY_OPS = {
    ast.UAdd: operator.pos,
    ast.USub: operator.neg,
}


def eval_formula(
    expr: str,
    data: Dict[str, Any],
    row_list_name: Optional[str] = None,
    row_obj: Optional[Dict[str, Any]] = None,
) -> str:
    """
    基于 Python AST 的安全公式求值器。
    支持：
    - 行内运算：sales_tasks.q1 + sales_tasks.q2 + sales_tasks.q3 + sales_tasks.q4
    - 聚合函数：SUM(sales_tasks.q1)、AVG(sales_tasks.q1)、COUNT(sales_tasks)
    - 辅助函数：ROUND(x, 2)、RMB_UPPER(SUM(items.amount))
    """
    expr = expr.strip()
    if not expr:
        return ""

    try:
        tree = ast.parse(expr, mode="eval")
    except SyntaxError:
        return ""

    def _extract_column_values(node: ast.AST) -> List[float]:
        # 支持 SUM(sales_tasks.q1)
        if isinstance(node, ast.Attribute) and isinstance(node.value, ast.Name):
            list_name, col = node.value.id, node.attr
            rows = data.get(list_name, [])
            if isinstance(rows, list):
                return [_to_number(r.get(col, 0)) for r in rows if isinstance(r, dict)]
            return []
        # 支持 SUM(sales_tasks.q1 + sales_tasks.q2) 逐行表达式求和
        list_names = set()
        for sub in ast.walk(node):
            if isinstance(sub, ast.Attribute) and isinstance(sub.value, ast.Name):
                list_names.add(sub.value.id)
        if len(list_names) == 1:
            ln = next(iter(list_names))
            rows = data.get(ln, [])
            if isinstance(rows, list):
                vals = []
                for r in rows:
                    if isinstance(r, dict):
                        vals.append(_to_number(_eval_node(node, ln, r)))
                return vals
        val = _eval_node(node, row_list_name, row_obj)
        return [_to_number(val)]

    def _eval_node(node: ast.AST, cur_ln: Optional[str], cur_row: Optional[Dict[str, Any]]) -> Any:
        if isinstance(node, ast.Expression):
            return _eval_node(node.body, cur_ln, cur_row)
        if isinstance(node, ast.Constant):
            return node.value
        if isinstance(node, ast.BinOp) and type(node.op) in _BIN_OPS:
            left = _to_number(_eval_node(node.left, cur_ln, cur_row))
            right = _to_number(_eval_node(node.right, cur_ln, cur_row))
            return _BIN_OPS[type(node.op)](left, right)
        if isinstance(node, ast.UnaryOp) and type(node.op) in _UNARY_OPS:
            return _UNARY_OPS[type(node.op)](_to_number(_eval_node(node.operand, cur_ln, cur_row)))
        if isinstance(node, ast.Attribute) and isinstance(node.value, ast.Name):
            ln, attr = node.value.id, node.attr
            if cur_row is not None and ln == cur_ln:
                return _to_number(cur_row.get(attr, 0))
            val = data.get(ln)
            if isinstance(val, dict):
                return _to_number(val.get(attr, 0))
            return 0.0
        if isinstance(node, ast.Name):
            if cur_row is not None and node.id in cur_row:
                return _to_number(cur_row[node.id])
            return _to_number(data.get(node.id, 0))
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
            fn = node.func.id.upper()
            if fn == "SUM" and len(node.args) == 1:
                return sum(_extract_column_values(node.args[0]))
            if fn == "AVG" and len(node.args) == 1:
                vals = _extract_column_values(node.args[0])
                return sum(vals) / len(vals) if vals else 0.0
            if fn == "COUNT" and len(node.args) == 1:
                arg = node.args[0]
                if isinstance(arg, ast.Name):
                    rows = data.get(arg.id, [])
                    return len(rows) if isinstance(rows, list) else 0
                return len(_extract_column_values(arg))
            if fn == "ROUND" and len(node.args) >= 1:
                v = _to_number(_eval_node(node.args[0], cur_ln, cur_row))
                nd = int(_to_number(_eval_node(node.args[1], cur_ln, cur_row))) if len(node.args) > 1 else 0
                return round(v, nd)
            if fn == "RMB_UPPER" and len(node.args) == 1:
                return rmb_upper(_eval_node(node.args[0], cur_ln, cur_row))
        raise ValueError(f"Unsupported formula expression: {expr}")

    try:
        res = _eval_node(tree, row_list_name, row_obj)
        return _format_number(res)
    except Exception:
        return ""


# ===================== 2. Word 排版校准与浮动表格修复 =====================

def calibrate_docx_grid_spacing(file_path: str) -> Dict[str, Any]:
    """
    1. 校准 Word 中文文档网格(docGrid) + 多倍行距(lineRule="auto")在 ONLYOFFICE 中的行高差异；
    2. 修复误设的“环绕浮动表格”(<w:tblpPr>)，转为标准嵌入式表格，防止与下方文字重叠。
    """
    with zipfile.ZipFile(file_path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            return {"calibrated": False, "reason": "no document.xml"}
        doc_xml = zf.read("word/document.xml").decode("utf-8", errors="ignore")

    grid_matches = re.findall(r'<w:docGrid[^>]*w:linePitch="(\d+)"[^>]*/>', doc_xml)
    line_pitch = int(grid_matches[0]) if grid_matches else 0

    replaced_count = 0
    new_doc_xml = doc_xml

    if line_pitch > 0:
        spacing_re = re.compile(r'<w:spacing([^>]*?)w:line="(\d+)"([^>]*?)w:lineRule="auto"([^>]*?)/>')

        def _replace_spacing(m: re.Match) -> str:
            nonlocal replaced_count
            before, line_str, mid, after = m.group(1), m.group(2), m.group(3), m.group(4)
            line_val = int(line_str)
            if line_val > 240:
                target_twips = round((line_val / 240.0) * line_pitch)
                replaced_count += 1
                return f'<w:spacing{before}w:line="{target_twips}"{mid}w:lineRule="atLeast"{after}/>'
            return m.group(0)

        new_doc_xml = spacing_re.sub(_replace_spacing, new_doc_xml)

    floating_table_count = 0
    tblp_re = re.compile(r'<w:tblpPr([^>]*?)/>')

    def _fix_floating_table(m: re.Match) -> str:
        nonlocal floating_table_count
        floating_table_count += 1
        attrs = m.group(1)
        if 'w:tblpXSpec="center"' in attrs:
            return '<w:jc w:val="center"/>'
        return ""

    new_doc_xml = tblp_re.sub(_fix_floating_table, new_doc_xml)
    new_doc_xml = re.sub(r'<w:tblOverlap[^>]*/>', "", new_doc_xml)

    if replaced_count == 0 and floating_table_count == 0:
        return {"calibrated": False, "linePitch": line_pitch, "replacedCount": 0, "fixedFloatingTables": 0}

    tmp_path = f"{file_path}.calibrated.tmp"
    with zipfile.ZipFile(file_path, "r") as zin, zipfile.ZipFile(
        tmp_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            if item.filename == "word/document.xml":
                zout.writestr(item, new_doc_xml.encode("utf-8"))
            else:
                zout.writestr(item, zin.read(item.filename))
    os.replace(tmp_path, file_path)
    return {
        "calibrated": True,
        "linePitch": line_pitch,
        "replacedCount": replaced_count,
        "fixedFloatingTables": floating_table_count,
    }


# ===================== 3. Word 变量扫描 =====================

def scan_docx_variables(file_path: str) -> Tuple[List[Dict[str, Any]], List[str], Dict[str, List[str]]]:
    """
    扫描 .docx 的页眉、正文、页脚中的全部 ${var} 变量：
    - 区分 text（单值）、image（@签章）、list_item（子表.字段）、formula（=公式）
    - 返回 (variables, list_keys, list_fields_map)
    """
    var_map: Dict[str, Dict[str, Any]] = {}
    list_fields_map: Dict[str, List[str]] = {}

    def _register_list_field(ln: str, field: str) -> None:
        if ln not in list_fields_map:
            list_fields_map[ln] = []
        if field and field not in list_fields_map[ln]:
            list_fields_map[ln].append(field)

    with zipfile.ZipFile(file_path, "r") as zf:
        xml_names = [
            n
            for n in zf.namelist()
            if n == "word/document.xml"
            or re.match(r"^word/(header|footer)\d*\.xml$", n)
        ]
        for name in sorted(xml_names):
            xml = zf.read(name).decode("utf-8", errors="ignore")
            label = _xml_part_label(name)
            for p_match in WP_PATTERN.finditer(xml):
                p_xml = p_match.group(0)
                text = "".join(_unescape_xml(m.group(1)) for m in WT_PATTERN.finditer(p_xml))
                for vm in VAR_PATTERN.finditer(text):
                    raw_key = vm.group(1).strip()
                    if not raw_key:
                        continue
                    if raw_key.startswith("="):
                        vtype = "formula"
                        # 从公式中也提取引用的子表字段，便于右侧表单自动展示对应列
                        for lm in re.finditer(r"\b([a-zA-Z_][a-zA-Z0-9_]*)\.([a-zA-Z_][a-zA-Z0-9_]*)\b", raw_key[1:]):
                            _register_list_field(lm.group(1), lm.group(2))
                    elif raw_key.startswith("@"):
                        vtype = "image"
                    elif "." in raw_key:
                        vtype = "list_item"
                        ln, fld = raw_key.split(".", 1)
                        _register_list_field(ln.strip(), fld.strip())
                    else:
                        vtype = "text"

                    if raw_key not in var_map:
                        var_map[raw_key] = {
                            "key": raw_key,
                            "token": f"${{{raw_key}}}",
                            "type": vtype,
                            "count": 1,
                            "locations": [label],
                        }
                    else:
                        var_map[raw_key]["count"] += 1
                        if label not in var_map[raw_key]["locations"]:
                            var_map[raw_key]["locations"].append(label)

    return list(var_map.values()), sorted(list_fields_map.keys()), list_fields_map


# ===================== 4. Word 表格循环展开 + 公式计算 + docxtpl 渲染 =====================

def _get_p_text(p_elem: etree._Element) -> str:
    return "".join(t.text or "" for t in p_elem.findall(f".//{W_TAG}t"))


def _set_p_text_preserving_style(p_elem: etree._Element, new_text: str) -> None:
    """更新段落文本，保留段落属性 <w:pPr> 与首个文本 run 的样式 <w:rPr>。"""
    first_rpr = None
    runs_to_remove = []
    for child in list(p_elem):
        if child.tag == f"{W_TAG}r":
            if child.find(f".//{W_TAG}drawing") is not None or child.find(f".//{W_TAG}pict") is not None:
                continue
            if first_rpr is None:
                rpr = child.find(f"{W_TAG}rPr")
                if rpr is not None:
                    first_rpr = copy.deepcopy(rpr)
            runs_to_remove.append(child)
        elif child.tag in (f"{W_TAG}hyperlink", f"{W_TAG}sdt"):
            runs_to_remove.append(child)

    for r in runs_to_remove:
        p_elem.remove(r)

    new_r = etree.SubElement(p_elem, f"{W_TAG}r")
    if first_rpr is not None:
        new_r.append(first_rpr)
    new_t = etree.SubElement(new_r, f"{W_TAG}t")
    new_t.set(XML_SPACE, "preserve")
    new_t.text = new_text


def _detect_loop_list_in_row(tr_elem: etree._Element) -> Optional[str]:
    """
    判断表格某一行是否为循环模板行：
    - 只要存在 ${list_name.field} 直接字段引用，即判定为该 list_name 的循环行；
    - 如果只有 ${=SUM(list_name.field)} 等聚合函数，则判定为汇总行，不作为循环行。
    """
    row_text = " ".join(_get_p_text(p) for p in tr_elem.findall(f".//{W_TAG}p"))
    if "${" not in row_text:
        return None
    for vm in VAR_PATTERN.finditer(row_text):
        key = vm.group(1).strip()
        if not key.startswith("=") and not key.startswith("@") and "." in key:
            return key.split(".", 1)[0].strip()
    return None


def _is_empty_table_row(tr_elem: etree._Element) -> bool:
    """判断表格某一行是否为空白占位行（所有单元格均无文本且无图片）。"""
    if tr_elem.find(f".//{W_TAG}drawing") is not None or tr_elem.find(f".//{W_TAG}pict") is not None:
        return False
    text = "".join(t.text or "" for t in tr_elem.findall(f".//{W_TAG}t")).strip()
    return text == ""


def _ensure_tr_pr_flag(tr_elem: etree._Element, flag_name: str) -> None:
    """确保 <w:trPr> 中包含指定标记（如 tblHeader、cantSplit）。"""
    tr_pr = tr_elem.find(f"{W_TAG}trPr")
    if tr_pr is None:
        tr_pr = etree.Element(f"{W_TAG}trPr")
        tr_elem.insert(0, tr_pr)
    if tr_pr.find(f"{W_TAG}{flag_name}") is None:
        etree.SubElement(tr_pr, f"{W_TAG}{flag_name}")


def _ensure_p_pr_flag(p_elem: etree._Element, flag_name: str) -> None:
    """确保 <w:pPr> 中包含指定标记（如 keepNext、keepLines）。"""
    p_pr = p_elem.find(f"{W_TAG}pPr")
    if p_pr is None:
        p_pr = etree.Element(f"{W_TAG}pPr")
        p_elem.insert(0, p_pr)
    if p_pr.find(f"{W_TAG}{flag_name}") is None:
        etree.SubElement(p_pr, f"{W_TAG}{flag_name}")


def _make_table_atomic(tbl_elem: etree._Element, merge_single_col_rows: bool = False) -> None:
    """
    将整个小表格（如落款块或克隆的表头块）锁定为不可跨页切割的原子整体：
    1. 若 merge_single_col_rows=True 且所有行均为单列无内边框行（如落款表），直接合并为单行 <w:tr> + <w:cantSplit/>，
       从物理结构上 100% 杜绝任何排版引擎将其拆到两页；
    2. 对所有行的所有段落补齐 <w:cantSplit/> + <w:keepLines/>，且除最后一行外全部加上 <w:keepNext/> 跨行锁定。
    """
    trs = tbl_elem.findall(f"{W_TAG}tr")
    if not trs:
        return

    if merge_single_col_rows and len(trs) > 1 and all(len(r.findall(f"{W_TAG}tc")) == 1 for r in trs):
        first_tr = trs[0]
        first_tc = first_tr.find(f"{W_TAG}tc")
        if first_tc is not None:
            # 移除首行固定高度限制，让合并后的单行自然包裹全部落款段落
            first_tr_pr = first_tr.find(f"{W_TAG}trPr")
            if first_tr_pr is not None:
                tr_h = first_tr_pr.find(f"{W_TAG}trHeight")
                if tr_h is not None:
                    first_tr_pr.remove(tr_h)
            for extra_tr in trs[1:]:
                extra_tc = extra_tr.find(f"{W_TAG}tc")
                if extra_tc is not None:
                    for child in list(extra_tc):
                        if child.tag != f"{W_TAG}tcPr":
                            extra_tc.remove(child)
                            first_tc.append(child)
                tbl_elem.remove(extra_tr)
            # 去掉末尾多余的全角空格空段，避免撑高底部留白
            all_ps = first_tc.findall(f"{W_TAG}p")
            while len(all_ps) > 1 and not _get_p_text(all_ps[-1]).strip():
                first_tc.remove(all_ps[-1])
                all_ps.pop()
            trs = [first_tr]

    for r_idx, tr in enumerate(trs):
        _ensure_tr_pr_flag(tr, "cantSplit")
        ps = tr.findall(f".//{W_TAG}p")
        for p_idx, p in enumerate(ps):
            _ensure_p_pr_flag(p, "keepLines")
            # 除整张表的最后一个段落外，全部加 keepNext 锁成一个整体
            if r_idx < len(trs) - 1 or p_idx < len(ps) - 1:
                _ensure_p_pr_flag(p, "keepNext")


def _pin_table_to_page_bottom(tbl_elem: etree._Element) -> None:
    """将落款表格锁定为不可切割的原子整体，并通过 OOXML tblpPr 锚定到末页最底部。"""
    _make_table_atomic(tbl_elem, merge_single_col_rows=True)

    tbl_pr = tbl_elem.find(f"{W_TAG}tblPr")
    if tbl_pr is None:
        tbl_pr = etree.Element(f"{W_TAG}tblPr")
        tbl_elem.insert(0, tbl_pr)

    # 移除已有 tblpPr / tblOverlap / 表格级外边框（防止合并行后出现多余外框线）
    for tag in ("tblpPr", "tblOverlap"):
        old = tbl_pr.find(f"{W_TAG}{tag}")
        if old is not None:
            tbl_pr.remove(old)

    tblp = etree.Element(f"{W_TAG}tblpPr")
    tblp.set(f"{W_TAG}horzAnchor", "margin")
    tblp.set(f"{W_TAG}tblpXSpec", "center")
    tblp.set(f"{W_TAG}vertAnchor", "margin")
    tblp.set(f"{W_TAG}tblpYSpec", "bottom")
    tblp.set(f"{W_TAG}topFromText", "180")
    tblp.set(f"{W_TAG}bottomFromText", "0")
    tbl_pr.insert(0, tblp)

    overlap = etree.Element(f"{W_TAG}tblOverlap")
    overlap.set(f"{W_TAG}val", "never")
    tbl_pr.append(overlap)


def _wrap_paragraphs_into_bottom_table(parent: etree._Element, paragraphs: List[etree._Element]) -> None:
    """将循环表格下方的普通落款段落包进一个无边框吸底表格，固定到末页最下方。"""
    if not paragraphs:
        return
    insert_pos = list(parent).index(paragraphs[0])
    new_tbl = etree.Element(f"{W_TAG}tbl")
    tbl_pr = etree.SubElement(new_tbl, f"{W_TAG}tblPr")
    tbl_w = etree.SubElement(tbl_pr, f"{W_TAG}tblW")
    tbl_w.set(f"{W_TAG}w", "5000")
    tbl_w.set(f"{W_TAG}type", "pct")
    borders = etree.SubElement(tbl_pr, f"{W_TAG}tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = etree.SubElement(borders, f"{W_TAG}{side}")
        b.set(f"{W_TAG}val", "none")

    tr = etree.SubElement(new_tbl, f"{W_TAG}tr")
    tc = etree.SubElement(tr, f"{W_TAG}tc")
    for p in paragraphs:
        parent.remove(p)
        tc.append(p)

    _pin_table_to_page_bottom(new_tbl)
    parent.insert(insert_pos, new_tbl)


def _expand_word_tables_and_formulas(
    xml_bytes: bytes,
    data: Dict[str, Any],
    keep_unmatched: bool = False,
    absorb_empty_rows: bool = True,
    repeat_table_header: bool = True,
    keep_footer_together: bool = True,
) -> bytes:
    """阶段一：展开 Word 表格循环行 + 可配置空行吸收/跨页重复表头/落款防切割 + 公式计算。"""
    root = etree.fromstring(xml_bytes)

    # 1. 遍历所有表格，自动展开包含 ${list_name.xxx} 的模板行
    for tbl in root.findall(f".//{W_TAG}tbl"):
        trs = list(tbl.findall(f"{W_TAG}tr"))
        for tr in trs:
            if tr.getparent() is not tbl:
                continue
            list_name = _detect_loop_list_in_row(tr)
            if not list_name:
                continue
            rows_data = data.get(list_name)
            if not isinstance(rows_data, list) or len(rows_data) == 0:
                continue

            all_trs_before = list(tbl.findall(f"{W_TAG}tr"))
            tr_row_idx = all_trs_before.index(tr)

            # 同时把主表的表头区域也加 keepNext 锁为整体，防止主表自身在表头中间断页
            if repeat_table_header and tr_row_idx > 0:
                for h_tr in all_trs_before[:tr_row_idx]:
                    _ensure_tr_pr_flag(h_tr, "tblHeader")
                    _ensure_tr_pr_flag(h_tr, "cantSplit")
                    for hp in h_tr.findall(f".//{W_TAG}p"):
                        _ensure_p_pr_flag(hp, "keepLines")
                        _ensure_p_pr_flag(hp, "keepNext")

            insert_idx = list(tbl).index(tr)
            new_trs = []
            for item_obj in rows_data:
                if not isinstance(item_obj, dict):
                    continue
                tr_copy = copy.deepcopy(tr)
                if repeat_table_header:
                    _ensure_tr_pr_flag(tr_copy, "cantSplit")
                for p in tr_copy.findall(f".//{W_TAG}p"):
                    orig = _get_p_text(p)
                    if "${" not in orig:
                        continue

                    def _replace_row_token(m: re.Match) -> str:
                        key = m.group(1).strip()
                        if key.startswith("="):
                            return eval_formula(key[1:], data, list_name, item_obj)
                        if key.startswith(f"{list_name}."):
                            field = key.split(".", 1)[1].strip()
                            if field in item_obj and item_obj[field] is not None:
                                return str(item_obj[field])
                            return m.group(0) if keep_unmatched else ""
                        return m.group(0)

                    updated = VAR_PATTERN.sub(_replace_row_token, orig)
                    if updated != orig:
                        _set_p_text_preserving_style(p, updated)
                new_trs.append(tr_copy)

            # 选项 B：自动吸收下方多余空白占位行，数据未填满时不挤压下方内容
            extra_rows = max(0, len(new_trs) - 1)
            if absorb_empty_rows and extra_rows > 0:
                following_trs = list(tbl.findall(f"{W_TAG}tr"))
                cur_tr_pos = following_trs.index(tr)
                to_remove = []
                for cand in following_trs[cur_tr_pos + 1 :]:
                    if len(to_remove) >= extra_rows:
                        break
                    if _is_empty_table_row(cand):
                        to_remove.append(cand)
                for empty_tr in to_remove:
                    tbl.remove(empty_tr)

            tbl.remove(tr)
            for offset, ntr in enumerate(new_trs):
                tbl.insert(insert_idx + offset, ntr)

            # 选项 C：下方落款/说明整体防切割，并始终吸底到最后一页最下方
            if keep_footer_together:
                all_trs_after = list(tbl.findall(f"{W_TAG}tr"))
                last_data_pos = all_trs_after.index(new_trs[-1])
                tail_trs = [r for r in all_trs_after[last_data_pos + 1 :] if not _is_empty_table_row(r)]
                for idx_t, t_tr in enumerate(tail_trs):
                    _ensure_tr_pr_flag(t_tr, "cantSplit")
                    for p in t_tr.findall(f".//{W_TAG}p"):
                        _ensure_p_pr_flag(p, "keepLines")
                        if idx_t < len(tail_trs) - 1:
                            _ensure_p_pr_flag(p, "keepNext")

                # 处理循环表格外部紧跟的落款区块（独立落款表格 或 落款段落），统一吸底到末页最下方
                parent = tbl.getparent()
                if parent is not None:
                    siblings = list(parent)
                    tbl_idx = siblings.index(tbl)
                    tail_siblings = [s for s in siblings[tbl_idx + 1 :] if s.tag != f"{W_TAG}sectPr"]
                    non_empty_tbls = [
                        s for s in tail_siblings
                        if s.tag == f"{W_TAG}tbl" and "".join(t.text or "" for t in s.findall(f".//{W_TAG}t")).strip()
                    ]
                    non_empty_ps = [
                        s for s in tail_siblings
                        if s.tag == f"{W_TAG}p" and _get_p_text(s).strip()
                    ]
                    if non_empty_tbls:
                        # 像《附件三》那样下方本身就是一个落款表格：直接将该落款表格锚定到末页最底部
                        _pin_table_to_page_bottom(non_empty_tbls[-1])
                    elif non_empty_ps:
                        # 下方是普通落款段落：自动包进无边框吸底表格锚定到末页最底部
                        _wrap_paragraphs_into_bottom_table(parent, non_empty_ps)

    # 2. 计算所有剩余的全局公式 ${=SUM(...)} / ${=RMB_UPPER(...)}
    for p in root.findall(f".//{W_TAG}p"):
        orig = _get_p_text(p)
        if "${=" not in orig:
            continue

        def _replace_global_formula(m: re.Match) -> str:
            key = m.group(1).strip()
            if key.startswith("="):
                return eval_formula(key[1:], data)
            return m.group(0)

        updated = VAR_PATTERN.sub(_replace_global_formula, orig)
        if updated != orig:
            _set_p_text_preserving_style(p, updated)

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


class KeepUnmatchedUndefined(jinja2.Undefined):
    """当未提供变量值时，保留原始 ${var} 占位符以便核对。"""

    def __str__(self) -> str:
        name = self._undefined_name or ""
        if name.startswith("__AT__"):
            name = "@" + name[6:]
        return f"${{{name}}}"


def _prepare_docx_for_jinja(
    src_path: str,
    dst_path: str,
    data: Dict[str, Any],
    keep_unmatched: bool = False,
    absorb_empty_rows: bool = True,
    repeat_table_header: bool = True,
    keep_footer_together: bool = True,
) -> None:
    """先展开表格循环与公式，再将 ${@sign} 规范化为 ${__AT__sign} 交给 docxtpl。"""
    at_pattern = re.compile(r"(\$\{(?:<[^>]+>)*)@")
    with zipfile.ZipFile(src_path, "r") as zin, zipfile.ZipFile(
        dst_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "word/document.xml" or re.match(
                r"^word/(header|footer)\d*\.xml$", item.filename
            ):
                raw = _expand_word_tables_and_formulas(
                    raw,
                    data,
                    keep_unmatched=keep_unmatched,
                    absorb_empty_rows=absorb_empty_rows,
                    repeat_table_header=repeat_table_header,
                    keep_footer_together=keep_footer_together,
                )
                text = raw.decode("utf-8", errors="ignore")
                text = at_pattern.sub(r"\1__AT__", text)
                raw = text.encode("utf-8")
            zout.writestr(item, raw)


def _decode_data_url_image(data_url: str) -> Optional[bytes]:
    m = re.match(r"^data:image/(?:png|jpeg|jpg|webp);base64,(.+)$", data_url)
    if not m:
        return None
    return base64.b64decode(m.group(1))


def render_docx_template(
    tpl_path: str,
    out_path: str,
    data: Dict[str, Any],
    keep_unmatched: bool = False,
    absorb_empty_rows: bool = True,
    repeat_table_header: bool = True,
    keep_footer_together: bool = True,
) -> None:
    """两阶段渲染 .docx：表格循环 + 安全公式 + docxtpl 单值与签章图片。"""
    with tempfile.TemporaryDirectory() as tmpdir:
        norm_tpl = os.path.join(tmpdir, "normalized.docx")
        _prepare_docx_for_jinja(
            tpl_path,
            norm_tpl,
            data,
            keep_unmatched=keep_unmatched,
            absorb_empty_rows=absorb_empty_rows,
            repeat_table_header=repeat_table_header,
            keep_footer_together=keep_footer_together,
        )

        doc = DocxTemplate(norm_tpl)
        context: Dict[str, Any] = {}

        for k, v in data.items():
            if isinstance(v, list):
                continue
            safe_key = f"__AT__{k[1:]}" if k.startswith("@") else k
            if k.startswith("@") and isinstance(v, str) and v.startswith("data:image/"):
                img_bytes = _decode_data_url_image(v)
                if img_bytes:
                    context[safe_key] = InlineImage(doc, io.BytesIO(img_bytes), width=Mm(32))
                else:
                    context[safe_key] = ""
            elif v is not None and v != "":
                context[safe_key] = v
            elif not keep_unmatched:
                context[safe_key] = ""

        jinja_env = jinja2.Environment(
            variable_start_string="${",
            variable_end_string="}",
            undefined=KeepUnmatchedUndefined if keep_unmatched else jinja2.Undefined,
        )
        doc.render(context, jinja_env=jinja_env)
        doc.save(out_path)


def inspect_docx_layout_markers(docx_path: str) -> Dict[str, Any]:
    """提取主循环表的表头特征文本、尾部空行数、以及吸底落款特征文本，供分页校验使用。"""
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))

    body = root.find(f"{W_TAG}body")
    if body is None:
        return {}

    main_tbl = None
    footer_tbl = None
    for tbl in body.findall(f"{W_TAG}tbl"):
        tblp = tbl.find(f"{W_TAG}tblPr/{W_TAG}tblpPr")
        if tblp is not None and tblp.get(f"{W_TAG}tblpYSpec") == "bottom":
            footer_tbl = tbl
        elif main_tbl is None and tbl.find(f".//{W_TAG}tblHeader") is not None:
            main_tbl = tbl

    if main_tbl is None:
        tbls = [t for t in body.findall(f"{W_TAG}tbl") if t is not footer_tbl]
        if tbls:
            main_tbl = tbls[0]

    header_texts: List[str] = []
    trailing_empty = 0
    if main_tbl is not None:
        trs = main_tbl.findall(f"{W_TAG}tr")
        for tr in trs:
            if tr.find(f"{W_TAG}trPr/{W_TAG}tblHeader") is not None:
                txt = "".join(t.text or "" for t in tr.findall(f".//{W_TAG}t")).strip()
                if txt:
                    header_texts.append(txt)
        for tr in reversed(trs):
            if tr.find(f"{W_TAG}trPr/{W_TAG}tblHeader") is not None:
                break
            if _is_empty_table_row(tr):
                trailing_empty += 1
            else:
                break

    footer_texts: List[str] = []
    if footer_tbl is not None:
        for p in footer_tbl.findall(f".//{W_TAG}p"):
            txt = _get_p_text(p).strip()
            if txt:
                footer_texts.append(txt)

    return {
        "hasMainTable": main_tbl is not None,
        "hasBottomFooter": footer_tbl is not None,
        "headerMarker": header_texts[1] if len(header_texts) > 1 else (header_texts[0] if header_texts else ""),
        "footerMarker": footer_texts[1][:10] if len(footer_texts) > 1 else (footer_texts[0][:10] if footer_texts else ""),
        "trailingEmptyRows": trailing_empty,
    }


def trim_docx_trailing_empty_rows(docx_path: str) -> int:
    """移除主表格末尾多余的空白占位行，确保数据未满时整张表与落款保持在 1 页内。"""
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))

    body = root.find(f"{W_TAG}body")
    removed = 0
    if body is not None:
        for tbl in body.findall(f"{W_TAG}tbl"):
            tblp = tbl.find(f"{W_TAG}tblPr/{W_TAG}tblpPr")
            if tblp is not None and tblp.get(f"{W_TAG}tblpYSpec") == "bottom":
                continue
            trs = tbl.findall(f"{W_TAG}tr")
            for tr in reversed(trs):
                if tr.find(f"{W_TAG}trPr/{W_TAG}tblHeader") is not None:
                    break
                if _is_empty_table_row(tr):
                    tbl.remove(tr)
                    removed += 1
                else:
                    break
            if removed > 0:
                break

    if removed > 0:
        new_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        tmp_path = f"{docx_path}.trim.tmp"
        with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for it in zin.infolist():
                zout.writestr(it.filename, new_xml if it.filename == "word/document.xml" else zin.read(it.filename))
        os.replace(tmp_path, docx_path)
    return removed


def inject_orphan_footer_page_header(docx_path: str) -> bool:
    """
    当主表格数据恰好在第 N-1 页排完，导致吸底落款单独掉到第 N 页（无任何数据行）时，
    在第 N 页顶部自动补齐主表的标题表头块（如“附件三 / 销售任务表 / 经销商 / 授权产品”），
    实现“落款单独一页且无其他数据时，顶部依然保留表头”。
    """
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))

    body = root.find(f"{W_TAG}body")
    if body is None:
        return False

    main_tbl = None
    footer_tbl = None
    for tbl in body.findall(f"{W_TAG}tbl"):
        tblp = tbl.find(f"{W_TAG}tblPr/{W_TAG}tblpPr")
        if tblp is not None and tblp.get(f"{W_TAG}tblpYSpec") == "bottom":
            footer_tbl = tbl
        elif main_tbl is None and tbl.find(f".//{W_TAG}tblHeader") is not None:
            main_tbl = tbl

    if main_tbl is None or footer_tbl is None:
        return False

    header_trs = [
        tr for tr in main_tbl.findall(f"{W_TAG}tr")
        if tr.find(f"{W_TAG}trPr/{W_TAG}tblHeader") is not None
    ]
    if not header_trs:
        return False

    # 优先提取顶部全宽合并的标题表头行（如“附件三 / 销售任务表 / 经销商名称 / 授权产品”），
    # 避免在没有数据行的落款页上出现空荡荡的 6 列字段名；若无合并标题行则取全部表头行
    title_trs = []
    for tr in header_trs:
        if len(tr.findall(f"{W_TAG}tc")) == 1:
            title_trs.append(tr)
        else:
            break
    selected_trs = title_trs if title_trs else header_trs

    clone_tbl = etree.Element(f"{W_TAG}tbl")
    tbl_pr = main_tbl.find(f"{W_TAG}tblPr")
    if tbl_pr is not None:
        clone_tbl.append(copy.deepcopy(tbl_pr))
    tbl_grid = main_tbl.find(f"{W_TAG}tblGrid")
    if tbl_grid is not None:
        clone_tbl.append(copy.deepcopy(tbl_grid))

    for idx, tr in enumerate(selected_trs):
        tr_copy = copy.deepcopy(tr)
        tr_pr = tr_copy.find(f"{W_TAG}trPr")
        if tr_pr is not None:
            th = tr_pr.find(f"{W_TAG}tblHeader")
            if th is not None:
                tr_pr.remove(th)
        # 确保最后一行底部闭合单线边框美观
        if idx == len(selected_trs) - 1:
            for tc in tr_copy.findall(f"{W_TAG}tc"):
                tc_pr = tc.find(f"{W_TAG}tcPr")
                if tc_pr is None:
                    tc_pr = etree.SubElement(tc, f"{W_TAG}tcPr")
                tc_bdr = tc_pr.find(f"{W_TAG}tcBorders")
                if tc_bdr is None:
                    tc_bdr = etree.SubElement(tc_pr, f"{W_TAG}tcBorders")
                bot = tc_bdr.find(f"{W_TAG}bottom")
                if bot is None:
                    bot = etree.SubElement(tc_bdr, f"{W_TAG}bottom")
                bot.set(f"{W_TAG}val", "single")
                bot.set(f"{W_TAG}sz", "4")
                bot.set(f"{W_TAG}space", "0")
                bot.set(f"{W_TAG}color", "auto")
        clone_tbl.append(tr_copy)

    # 将克隆出来的表头块锁定为不可跨页切割的原子整体（行间全部 keepNext + cantSplit）
    _make_table_atomic(clone_tbl, merge_single_col_rows=False)

    # 在 main_tbl 与 clone_tbl 之间插入一个极细的硬分页段落 <w:br w:type="page"/>，
    # 确保 clone_tbl 100% 完整落在新页最顶部，绝不会有一半卡在上一页末尾！
    br_p = etree.Element(f"{W_TAG}p")
    br_ppr = etree.SubElement(br_p, f"{W_TAG}pPr")
    br_sp = etree.SubElement(br_ppr, f"{W_TAG}spacing")
    br_sp.set(f"{W_TAG}before", "0")
    br_sp.set(f"{W_TAG}after", "0")
    br_sp.set(f"{W_TAG}line", "20")
    br_sp.set(f"{W_TAG}lineRule", "exact")
    br_r = etree.SubElement(br_p, f"{W_TAG}r")
    br_el = etree.SubElement(br_r, f"{W_TAG}br")
    br_el.set(f"{W_TAG}type", "page")

    footer_pos = list(body).index(footer_tbl)
    body.insert(footer_pos, br_p)
    body.insert(footer_pos + 1, clone_tbl)

    new_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    tmp_path = f"{docx_path}.orphan_hdr.tmp"
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            zout.writestr(it.filename, new_xml if it.filename == "word/document.xml" else zin.read(it.filename))
    os.replace(tmp_path, docx_path)
    return True


# ===================== 5. Excel 变量扫描与渲染 =====================

def scan_xlsx_variables(file_path: str) -> Tuple[List[Dict[str, Any]], List[str], Dict[str, List[str]]]:
    """扫描 .xlsx 全部工作表中的 ${var}、${items.xxx} 与 ${=公式} 变量。"""
    wb = openpyxl.load_workbook(file_path, data_only=False)
    var_map: Dict[str, Dict[str, Any]] = {}
    list_fields_map: Dict[str, List[str]] = {}

    def _reg_lf(ln: str, fld: str) -> None:
        list_fields_map.setdefault(ln, [])
        if fld and fld not in list_fields_map[ln]:
            list_fields_map[ln].append(fld)

    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if not isinstance(val, str) or "${" not in val:
                    continue
                for vm in VAR_PATTERN.finditer(val):
                    raw_key = vm.group(1).strip()
                    if raw_key.startswith("="):
                        vtype = "formula"
                        for lm in re.finditer(r"\b([a-zA-Z_][a-zA-Z0-9_]*)\.([a-zA-Z_][a-zA-Z0-9_]*)\b", raw_key[1:]):
                            _reg_lf(lm.group(1), lm.group(2))
                    elif "." in raw_key:
                        vtype = "list_item"
                        ln, fld = raw_key.split(".", 1)
                        _reg_lf(ln.strip(), fld.strip())
                    else:
                        vtype = "text"

                    if raw_key not in var_map:
                        var_map[raw_key] = {
                            "key": raw_key,
                            "token": f"${{{raw_key}}}",
                            "type": vtype,
                            "count": 1,
                            "locations": [ws.title],
                        }
                    else:
                        var_map[raw_key]["count"] += 1
                        if ws.title not in var_map[raw_key]["locations"]:
                            var_map[raw_key]["locations"].append(ws.title)
    wb.close()
    return list(var_map.values()), sorted(list_fields_map.keys()), list_fields_map


def _copy_cell_style(src_cell, dst_cell) -> None:
    if src_cell.has_style:
        dst_cell.font = copy.copy(src_cell.font)
        dst_cell.fill = copy.copy(src_cell.fill)
        dst_cell.border = copy.copy(src_cell.border)
        dst_cell.alignment = copy.copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def _coerce_value(text: str) -> Any:
    if text != "" and "${" not in text:
        try:
            num = float(text)
            return int(num) if num.is_integer() else num
        except ValueError:
            pass
    return text


def render_xlsx_template(
    tpl_path: str, out_path: str, data: Dict[str, Any], keep_unmatched: bool = False
) -> None:
    """使用 openpyxl 渲染 .xlsx：支持单值变量、明细行循环展开与公式求值。"""
    shutil.copyfile(tpl_path, out_path)
    wb = openpyxl.load_workbook(out_path)

    for ws in wb.worksheets:
        for r in range(ws.max_row, 0, -1):
            list_name = None
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if isinstance(val, str):
                    m = re.search(r"\$\{([a-zA-Z0-9_]+)\.([a-zA-Z0-9_]+)\}", val)
                    if m:
                        list_name = m.group(1)
                        break

            if list_name and isinstance(data.get(list_name), list) and len(data[list_name]) > 0:
                items = data[list_name]
                tpl_cells = [(c, ws.cell(r, c).value, ws.cell(r, c)) for c in range(1, ws.max_column + 1)]
                row_height = ws.row_dimensions[r].height

                if len(items) > 1:
                    ws.insert_rows(r + 1, amount=len(items) - 1)

                for idx, item_obj in enumerate(items):
                    target_r = r + idx
                    if row_height:
                        ws.row_dimensions[target_r].height = row_height
                    for c, tpl_val, src_cell in tpl_cells:
                        dst_cell = ws.cell(target_r, c)
                        if idx > 0:
                            _copy_cell_style(src_cell, dst_cell)
                        if isinstance(tpl_val, str):
                            def _rep_row(m: re.Match) -> str:
                                key = m.group(1).strip()
                                if key.startswith("="):
                                    return eval_formula(key[1:], data, list_name, item_obj)
                                if key.startswith(f"{list_name}."):
                                    fld = key.split(".", 1)[1].strip()
                                    if fld in item_obj and item_obj[fld] is not None:
                                        return str(item_obj[fld])
                                    return m.group(0) if keep_unmatched else ""
                                return m.group(0)

                            replaced = VAR_PATTERN.sub(_rep_row, tpl_val)
                            dst_cell.value = _coerce_value(replaced)
                        else:
                            dst_cell.value = tpl_val

        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str) or "${" not in cell.value:
                    continue

                def _rep_global(m: re.Match) -> str:
                    key = m.group(1).strip()
                    if key.startswith("="):
                        return eval_formula(key[1:], data)
                    if key in data and data[key] not in (None, ""):
                        return str(data[key])
                    return m.group(0) if keep_unmatched else ""

                replaced = VAR_PATTERN.sub(_rep_global, cell.value)
                cell.value = _coerce_value(replaced)

    wb.save(out_path)
    wb.close()
