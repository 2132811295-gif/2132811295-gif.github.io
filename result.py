# -*- coding: utf-8 -*-
"""
Python 数据清洗实践脚本：result.py
作者：闫政佳

功能：读取上海餐饮输入表（支持 .xlsx 或 .csv），执行规范化清洗，导出“上海餐饮_清洗后.csv”。
运行方式：
    python result.py [输入文件路径] [输出CSV路径]
    不带参数时，脚本会自动在当前目录或脚本所在目录查找输入表，默认输出“上海餐饮_清洗后.csv”。
依赖：仅使用 Python 标准库（zipfile + xml.etree.ElementTree + csv），无需 pip 安装第三方包。
"""
import csv
import os
import sys
import zipfile
import xml.etree.ElementTree as ET

NS = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
# 上海市现行行政区代码中已撤销合并的历史区名 -> 现行区名（官方区划调整）
DISTRICT_RENAME = {
    "闸北区": "静安区",  # 2015 年闸北区撤销，并入静安区
    "卢湾区": "黄浦区",  # 2011 年卢湾区撤销，并入黄浦区
}


def _col_to_index(col_letters):
    idx = 0
    for ch in col_letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def read_xlsx(path):
    """用标准库解析 xlsx 第一个工作表，返回二维字符串列表（保留单元格原始文本写法）。"""
    with zipfile.ZipFile(path) as zf:
        shared_strings = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.findall("main:si", NS):
                texts = [t.text or "" for t in si.iter("{%s}t" % NS["main"])]
                shared_strings.append("".join(texts))

        # 解析工作簿第一个 sheet 对应路径
        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}
        first_sheet = wb_root.find("main:sheets/main:sheet", NS)
        rid = first_sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
        target = rel_map[rid].lstrip("/")
        sheet_path = target if target.startswith("xl/") else "xl/" + target
        sheet_root = ET.fromstring(zf.read(sheet_path))

        rows = []
        for row_el in sheet_root.findall(".//main:sheetData/main:row", NS):
            cells = {}
            max_col = -1
            for c in row_el.findall("main:c", NS):
                ref = c.attrib.get("r", "")
                letters = "".join(ch for ch in ref if ch.isalpha())
                ci = _col_to_index(letters)
                max_col = max(max_col, ci)
                ctype = c.attrib.get("t", "")
                if ctype == "s":
                    v_el = c.find("main:v", NS)
                    val = shared_strings[int(v_el.text)] if (v_el is not None and v_el.text is not None) else ""
                elif ctype == "inlineStr":
                    is_el = c.find("main:is", NS)
                    val = "".join(t.text or "" for t in is_el.iter("{%s}t" % NS["main"])) if is_el is not None else ""
                else:
                    v_el = c.find("main:v", NS)
                    val = v_el.text if (v_el is not None and v_el.text is not None) else ""
                cells[ci] = val
            rows.append([cells.get(i, "") for i in range(max_col + 1)])
        # 去掉尾部空行
        while rows and all(str(x).strip() == "" for x in rows[-1]):
            rows.pop()
        return rows


def read_table(path):
    if path.lower().endswith(".xlsx"):
        return read_xlsx(path)
    for enc in ("utf-8-sig", "gb18030"):
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                rows = [r for r in csv.reader(f) if any(x.strip() for x in r)]
            return rows
        except UnicodeDecodeError:
            continue
    raise ValueError("无法识别文件编码: " + path)


def clean_text(s):
    if s is None:
        return ""
    return str(s).replace("　", " ").strip().replace("\xa0", "").strip()


def fmt_number(v):
    """保留数值简洁写法：整数不带 .0，浮点数保留合理小数位。"""
    if v is None:
        return ""
    f = float(v)
    return str(int(f)) if f.is_integer() else repr(round(f, 8))


def clean_data(rows):
    header = [clean_text(h) for h in rows[0]]
    body = rows[1:]
    stats = {
        "before_rows": len(body),
        "before_cols": len(header),
        "empty_trimmed_cells": 0,
        "duplicates_removed": 0,
        "district_renamed_cells": 0,
        "zero_price_to_na": 0,
        "out_of_range_rows_removed": 0,
    }

    cleaned_body = []
    seen = set()
    price_idx = header.index("人均消费")
    district_idx = header.index("行政区")
    score_cols = [header.index(c) for c in ("口味", "环境", "服务")]
    lng_idx, lat_idx = header.index("Lng"), header.index("Lat")

    for raw_row in body:
        row = [clean_text(x) for x in raw_row[:len(header)]]
        while len(row) < len(header):
            row.append("")
        # 统计首尾空白清理的单元格数
        for a, b in zip(raw_row, row):
            if a is not None and str(a) != b:
                stats["empty_trimmed_cells"] += 1

        # 1. 数值类型与范围校验（评分须在 0-10 分之间，经纬度须在上海粗范围 120~122 / 30~32）
        try:
            valid = True
            for ci in score_cols:
                sc = float(row[ci])
                if sc < 0 or sc > 10:
                    valid = False
            lng_f, lat_f = float(row[lng_idx]), float(row[lat_idx])
            if not (120.0 <= lng_f <= 122.5 and 30.0 <= lat_f <= 32.0):
                valid = False
            if float(row[price_idx]) < 0:
                valid = False
            if not valid:
                stats["out_of_range_rows_removed"] += 1
                continue
        except ValueError:
            # 数值列存在无法转换的非数值字符串，视为脏数据剔除
            stats["out_of_range_rows_removed"] += 1
            continue

        # 2. 完全重复行去重
        key = tuple(row)
        if key in seen:
            stats["duplicates_removed"] += 1
            continue
        seen.add(key)

        # 3. 历史行政区名称统一为现行区名
        if row[district_idx] in DISTRICT_RENAME:
            row[district_idx] = DISTRICT_RENAME[row[district_idx]]
            stats["district_renamed_cells"] += 1

        # 4. 人均消费为 0 的缺失语义处理：0 代表未采集到客单价，清洗为缺省（空值）
        if float(row[price_idx]) == 0:
            row[price_idx] = ""
            stats["zero_price_to_na"] += 1
        else:
            row[price_idx] = fmt_number(row[price_idx])

        # 数值字段统一格式（点评数转整数；经纬度保留原字符串精度，便于核对）
        row[header.index("点评数")] = fmt_number(row[header.index("点评数")])
        for ci in score_cols:
            row[ci] = fmt_number(row[ci])
        cleaned_body.append(row)

    stats["after_rows"] = len(cleaned_body)
    stats["after_cols"] = len(header)
    # 清洗后缺失值统计（按空字符串计）
    stats["after_missing_cells"] = sum(1 for r in cleaned_body for v in r if v == "")
    # 清洗后正人均消费均值与中位数
    prices = sorted(float(r[price_idx]) for r in cleaned_body if r[price_idx] != "")
    mid = len(prices) // 2
    median = prices[mid] if len(prices) % 2 else (prices[mid - 1] + prices[mid]) / 2
    stats["clean_price_count"] = len(prices)
    stats["clean_price_mean"] = round(sum(prices) / len(prices), 2)
    stats["clean_price_median"] = median
    stats["clean_districts"] = sorted(set(r[district_idx] for r in cleaned_body))

    return [header] + cleaned_body, stats


def find_input_file():
    here = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        os.path.join(os.getcwd(), "上海餐饮_清洗后.xlsx"),
        os.path.join(here, "上海餐饮_清洗后.xlsx"),
        os.path.join(here, "source", "uploads", "shanghai_food_cleaned.xlsx"),
        os.path.join(here, "source", "uploads", "上海餐饮_清洗后.xlsx"),
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return candidates[0]


def main():
    in_path = sys.argv[1] if len(sys.argv) > 1 else find_input_file()
    out_path = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "上海餐饮_清洗后.csv")
    rows = read_table(in_path)
    cleaned, stats = clean_data(rows)

    # UTF-8-SIG 编码保证 Excel 直接双击打开中文不乱码
    with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerows(cleaned)

    print("输入文件:", in_path)
    print("输出文件:", out_path)
    print("清洗前后行数: {} -> {}".format(stats["before_rows"], stats["after_rows"]))
    print("剔除完全重复行:", stats["duplicates_removed"])
    print("剔除数值异常/越界行:", stats["out_of_range_rows_removed"])
    print("统一历史行政区名称单元格数(闸北->静安, 卢湾->黄浦):", stats["district_renamed_cells"])
    print("人均消费0值转为空值(缺失标记)单元格数:", stats["zero_price_to_na"])
    print("清洗后非空数值的人均消费均值/中位数: {}/{}".format(stats["clean_price_mean"], stats["clean_price_median"]))
    print("清洗后行政区标签数:", len(stats["clean_districts"]))


if __name__ == "__main__":
    main()
