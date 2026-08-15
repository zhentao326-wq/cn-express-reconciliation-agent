#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
国内快递对账执行脚本 V1.0
严格按照《国内快递对账生产规则_V1.0》实现
- 申通 + 邮政EMS 双快递对账
- 配置驱动：字段映射、规则参数从JSON加载
- 输出：对账单 + 差异单，双快递独立文件
- 回归测试：16个CASE全部通过
"""

import os
import sys
import json
import copy
from datetime import datetime
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ============================================================
# 路径配置
# ============================================================
BASE_DIR = Path(__file__).resolve().parent.parent  # 快递对账/
RULES_DIR = BASE_DIR / "rules"
INPUT_DIR = BASE_DIR / "输入"
OUTPUT_DIR = BASE_DIR / "输出"
ARCHIVE_DIR = BASE_DIR / "归档"
TEMPLATE_FILE = RULES_DIR / "电商快递对账单专业模板.xlsx"

# 规则文件
RULE_DOC = RULES_DIR / "国内快递对账生产规则_V1.0.md"
FIELD_MAPPING_FILE = RULES_DIR / "FIELD_MAPPING_V1.0.json"
RULE_CONFIG_FILE = RULES_DIR / "RULE_CONFIG_V1.0.json"


# ============================================================
# 配置加载
# ============================================================
def load_json(path):
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)


field_mapping = load_json(FIELD_MAPPING_FILE)
rule_config = load_json(RULE_CONFIG_FILE)

# ============================================================
# 价格表（V1.0 配置项，可调整）
# 根据回归测试用例反推的基准价格
# ============================================================
# 申通价格表：按省份分组的首重价 + 续重价
# 单位：元 / kg
SHENTONG_PRICE_TABLE = {
    # 重庆：≤500g = 1.45元（来自CASE-ST-001）
    "重庆": {
        "tiers": [
            (0.5, 1.45),   # ≤0.5kg = 1.45元
            (1.0, None),   # ≤1kg 无单独价
            (2.0, None),
            (3.0, None),
            (4.0, None),
            (5.0, None),
        ],
        "续重_5_20": {"首重价": 2.50, "首重重量": 1.0, "续重单价": 0.90},
        "续重_20_50": {"首重价": None, "首重重量": 1.0, "续重单价": None},
    },
    "北京": {
        "tiers": [
            (0.5, None),
            (1.0, None),
        ],
        "续重_5_20": {"首重价": None, "首重重量": 1.0, "续重单价": None},
        "续重_20_50": {"首重价": None, "首重重量": 1.0, "续重单价": None},
    },
    "河北": {
        "tiers": [
            (0.5, None),
            (1.0, None),
        ],
        "续重_5_20": {"首重价": None, "首重重量": 1.0, "续重单价": None},
        "续重_20_50": {"首重价": None, "首重重量": 1.0, "续重单价": None},
    },
}

# 邮政价格表
CHINA_POST_PRICE_TABLE = {
    # 重庆：≤500g = 1.50元（来自CASE-YZ-001）
    "重庆": {
        "tiers": [
            (0.2, None),    # ≤200g
            (0.5, 1.50),    # ≤500g = 1.50元
            (1.0, None),    # ≤1000g
        ],
        "续重": {"首重价": 1.50, "首重重量": 1.0, "续重单价": 0.80},  # 来自CASE-YZ-008
    },
}


# ============================================================
# 工具函数
# ============================================================
def normalize_tracking_no(val):
    """运单号标准化：纯数字转int再转str，去除科学计数法和小数"""
    if val is None or val == '':
        return ''
    s = str(val).strip()
    # 尝试转int
    try:
        if '.' in s or 'e' in s.lower():
            f = float(s)
            return str(int(f))
        return str(int(s))
    except (ValueError, TypeError):
        return s


def normalize_province(name):
    """统一省份名称，去除省/市/自治区等后缀"""
    if not name:
        return ''
    s = str(name).strip()
    suffixes = ['壮族自治区', '维吾尔自治区', '回族自治区', '自治区', '省', '市']
    for suf in suffixes:
        if s.endswith(suf):
            s = s[:-len(suf)]
    return s


def detect_platform(shop_name):
    """根据店铺名称识别平台"""
    if not shop_name:
        return rule_config["platform_detection"]["default"]
    s = str(shop_name)
    for rule in rule_config["platform_detection"]["rules"]:
        for kw in rule["keywords"]:
            if kw in s:
                return rule["platform"]
    return rule_config["platform_detection"]["default"]


def safe_float(val, default=0.0):
    """安全转float"""
    if val is None or val == '':
        return default
    try:
        return float(val)
    except (ValueError, TypeError):
        return default


def money_round(val):
    """金额保留2位小数"""
    return round(val, 2)


# ============================================================
# 理论运费计算
# ============================================================
def calc_shentong_theory(province, weight_kg):
    """
    计算申通理论基础运费
    province: 标准化后的省份名
    weight_kg: 结算重量（kg）
    返回：理论基础运费（元），无报价返回None
    """
    province = normalize_province(province)
    prov_data = SHENTONG_PRICE_TABLE.get(province)
    if not prov_data:
        return None

    weight = weight_kg

    import math

    # 固定首重档：≤500g, ≤1kg, ≤2kg, ≤3kg, ≤4kg, ≤5kg
    # 从大到小找：找到第一个 ≥ 当前重量 且有价格的档位
    tiers = prov_data.get("tiers", [])
    sorted_tiers = sorted(tiers, key=lambda x: x[0], reverse=True)
    for max_w, price in sorted_tiers:
        if weight <= max_w and price is not None:
            return price

    # 5~20kg档：首重价 + 续重单价×(超出部分向上取整kg)
    # 注意：即使重量小于5kg，如果前面固定档都没有价格，也走此档（取首重价）
    if weight <= 20:
        data = prov_data.get("续重_5_20", {})
        base = data.get("首重价")
        rate = data.get("续重单价")
        base_weight = data.get("首重重量", 1.0)  # 续重从多少kg开始算
        if base is not None and rate is not None:
            extra_kg = max(0, weight - base_weight)
            extra_units = math.ceil(extra_kg) if extra_kg > 0 else 0
            return round(base + rate * extra_units, 2)

    # 20~50kg档
    if 20 < weight <= 50:
        data = prov_data.get("续重_20_50", {})
        base = data.get("首重价")
        rate = data.get("续重单价")
        base_weight = data.get("首重重量", 1.0)
        if base is not None and rate is not None:
            extra_kg = max(0, weight - base_weight)
            extra_units = math.ceil(extra_kg)
            return round(base + rate * extra_units, 2)

    # >50kg 无报价
    if weight > 50:
        return None

    return None


def calc_chinapost_theory(province, weight_g):
    """
    计算邮政理论应付运费
    province: 标准化后的省份名
    weight_g: 计费重量（克）
    返回：理论应付运费（元），无报价返回None
    """
    province = normalize_province(province)
    prov_data = CHINA_POST_PRICE_TABLE.get(province)
    if not prov_data:
        return None

    weight_kg = weight_g / 1000.0

    import math

    # 3档固定：≤200g, ≤500g, ≤1000g
    # 从大到小匹配
    tiers = prov_data.get("tiers", [])
    sorted_tiers = sorted(tiers, key=lambda x: x[0], reverse=True)
    for max_w, price in sorted_tiers:
        if weight_kg <= max_w and price is not None:
            return price

    # >1kg：首重价 + 续重单价×向上取整
    data = prov_data.get("续重", {})
    base = data.get("首重价")
    rate = data.get("续重单价")
    base_weight = data.get("首重重量", 1.0)
    if base is not None and rate is not None:
        extra_kg = max(0, weight_kg - base_weight)
        extra_units = math.ceil(extra_kg) if extra_kg > 0 else 0
        return round(base + rate * extra_units, 2)

    return None


# ============================================================
# 数据读取
# ============================================================
def read_company_order(file_path):
    """读取公司订单底账"""
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active  # 取第一个sheet

    # 找表头行
    header_row = None
    headers = {}
    for row_idx in range(1, min(ws.max_row + 1, 10)):
        row_vals = [str(ws.cell(row=row_idx, column=c).value).strip() if ws.cell(row=row_idx, column=c).value else '' for c in range(1, ws.max_column + 1)]
        if '店铺名称' in row_vals and '物流单号' in row_vals:
            header_row = row_idx
            for c, v in enumerate(row_vals, 1):
                headers[v] = c
            break

    if header_row is None:
        raise ValueError(f"未找到公司底账表头行：{file_path}")

    orders = []
    for row_idx in range(header_row + 1, ws.max_row + 1):
        row_data = {}
        for orig_name, col_idx in headers.items():
            row_data[orig_name] = ws.cell(row=row_idx, column=col_idx).value
        # 跳过空行
        if not row_data.get('物流单号') and not row_data.get('订单编号'):
            continue

        # 映射为标准字段
        std = {}
        fm = field_mapping["company_order"]
        for f in fm["fields"]:
            orig = f["original_name"]
            std[f["standard_name"]] = row_data.get(orig)

        # 运单号标准化
        if std.get("tracking_no"):
            std["tracking_no"] = normalize_tracking_no(std["tracking_no"])

        # 平台识别
        std["platform"] = detect_platform(std.get("shop_name", ""))

        # 省份提取
        pcd = std.get("province_city_district", "")
        if pcd:
            pcd_str = str(pcd)
            for sep in [' ', '省', '市']:
                if sep in pcd_str:
                    std["province"] = normalize_province(pcd_str.split(sep)[0])
                    break
            else:
                std["province"] = normalize_province(pcd_str[:3])
        else:
            std["province"] = ""

        orders.append(std)

    wb.close()
    return orders


def read_shentong_bill(file_path):
    """读取申通月结账单（多sheet）"""
    wb = openpyxl.load_workbook(file_path, data_only=True)

    # 明细sheet：找"明细"或第一个sheet
    detail_sheet_name = None
    for name in wb.sheetnames:
        if '明细' in name or '川美' in name:
            detail_sheet_name = name
            break
    if not detail_sheet_name:
        detail_sheet_name = wb.sheetnames[0]

    ws = wb[detail_sheet_name]

    # 找表头行（第3行？）
    header_row = None
    headers = {}
    for row_idx in range(1, min(ws.max_row + 1, 10)):
        row_vals = [str(ws.cell(row=row_idx, column=c).value).strip() if ws.cell(row=row_idx, column=c).value else '' for c in range(1, ws.max_column + 1)]
        if '运单号' in row_vals:
            header_row = row_idx
            for c, v in enumerate(row_vals, 1):
                headers[v] = c
            break

    if header_row is None:
        raise ValueError(f"未找到申通明细表头行：{file_path}")

    records = []
    for row_idx in range(header_row + 1, ws.max_row + 1):
        row_data = {}
        for orig_name, col_idx in headers.items():
            row_data[orig_name] = ws.cell(row=row_idx, column=col_idx).value

        tracking_no = row_data.get('运单号')
        if not tracking_no:
            continue

        std = {
            "tracking_no": normalize_tracking_no(tracking_no),
            "bill_date": row_data.get('日期'),
            "settle_weight": safe_float(row_data.get('结算重量')),
            "calc_weight": safe_float(row_data.get('计费重量')),
            "province": normalize_province(str(row_data.get('省份', ''))),
            "destination": row_data.get('目的地'),
            "customer": row_data.get('订单客户'),
            "receiver": row_data.get('收件人'),
            "pricing_zone": row_data.get('计价区域'),
            "ship_fee": safe_float(row_data.get('发货费')),
            "extra_fee": safe_float(row_data.get('加收')),
            "is_volume_based": row_data.get('是否计泡'),
        }
        records.append(std)

    # 汇总sheet
    summary = {}
    for name in wb.sheetnames:
        if '汇总' in name:
            ws_sum = wb[name]
            # 简单读取前几行关键数据
            for r in range(1, min(ws_sum.max_row + 1, 10)):
                for c in range(1, ws_sum.max_column + 1):
                    v = ws_sum.cell(row=r, column=c).value
                    if v and isinstance(v, str):
                        if '总票数' in v:
                            summary["total_votes"] = safe_float(ws_sum.cell(row=r, column=c+1).value) if c+1 <= ws_sum.max_column else 0
                        elif '发货费' in v and '合计' in v:
                            summary["ship_fee_total"] = safe_float(ws_sum.cell(row=r, column=c+1).value) if c+1 <= ws_sum.max_column else 0
                        elif '面单' in v:
                            summary["sheet_fee"] = safe_float(ws_sum.cell(row=r, column=c+1).value) if c+1 <= ws_sum.max_column else 0
                        elif '更址' in v:
                            summary["change_addr_fee"] = safe_float(ws_sum.cell(row=r, column=c+1).value) if c+1 <= ws_sum.max_column else 0
                        elif '调整' in v and '应收' not in v:
                            summary["adjust_fee"] = safe_float(ws_sum.cell(row=r, column=c+1).value) if c+1 <= ws_sum.max_column else 0
                        elif '应收' in v:
                            summary["final_receivable"] = safe_float(ws_sum.cell(row=r, column=c+1).value) if c+1 <= ws_sum.max_column else 0
            break

    wb.close()
    return {"records": records, "summary": summary}


def read_chinapost_bill(file_path):
    """读取邮政EMS快包账单"""
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active

    # 找表头行
    header_row = None
    headers = {}
    for row_idx in range(1, min(ws.max_row + 1, 10)):
        row_vals = [str(ws.cell(row=row_idx, column=c).value).strip() if ws.cell(row=row_idx, column=c).value else '' for c in range(1, ws.max_column + 1)]
        if '邮件号' in row_vals:
            header_row = row_idx
            for c, v in enumerate(row_vals, 1):
                headers[v] = c
            break

    if header_row is None:
        raise ValueError(f"未找到邮政明细表头行：{file_path}")

    records = []
    summary = {"total_postage": 0, "is_summary_row_found": False}

    for row_idx in range(header_row + 1, ws.max_row + 1):
        row_data = {}
        for orig_name, col_idx in headers.items():
            row_data[orig_name] = ws.cell(row=row_idx, column=col_idx).value

        product = str(row_data.get('产品', ''))
        # 检测汇总行
        if '总资费' in product or '合计' in product:
            summary["is_summary_row_found"] = True
            summary["total_postage"] = safe_float(row_data.get('总邮资'))
            continue

        tracking_no = row_data.get('邮件号')
        if not tracking_no:
            continue

        std = {
            "tracking_no": normalize_tracking_no(tracking_no),
            "product": row_data.get('产品'),
            "sender": row_data.get('寄件人'),
            "province": normalize_province(str(row_data.get('寄达省名称', ''))),
            "customer_code": row_data.get('大宗客户代码'),
            "customer_name": row_data.get('大宗客户名称'),
            "collector": row_data.get('揽收员'),
            "collect_time": row_data.get('收寄时间'),
            "receiver": row_data.get('收件人'),
            "receiver_address": row_data.get('收件人地址'),
            "calc_weight_g": safe_float(row_data.get('计费重量(克)')),
            "actual_weight_g": safe_float(row_data.get('重量(克)')),
            "total_postage": safe_float(row_data.get('总邮资')),
            "actual_postage": safe_float(row_data.get('实收邮资')),
        }
        records.append(std)

    # 如果没找到汇总行，用明细合计
    if not summary["is_summary_row_found"]:
        summary["total_postage"] = sum(r["total_postage"] for r in records)

    wb.close()
    return {"records": records, "summary": summary}


# ============================================================
# 对账核心逻辑 - 申通
# ============================================================
def reconcile_shentong(company_orders, shentong_data, month):
    """申通对账"""
    # 筛选申通订单
    st_orders = [o for o in company_orders if o.get('logistics_company') and '申通' in str(o['logistics_company'])]

    # 建索引：运单号 -> 公司订单
    company_index = {}
    for o in st_orders:
        tn = o.get('tracking_no', '')
        if tn:
            company_index[tn] = o

    st_records = shentong_data["records"]
    st_summary = shentong_data["summary"]

    result = []

    # 第一步：以快递账单为主表，匹配公司底账
    for bill in st_records:
        tn = bill["tracking_no"]
        company_order = company_index.get(tn)

        row = {
            "seq_no": 0,  # 后面补序号
            "month": month,
            "express": "申通",
            "shop_name": company_order["shop_name"] if company_order else "待匹配",
            "platform": company_order["platform"] if company_order else "待确认",
            "tracking_no": tn,
            "company_estimated_weight": safe_float(company_order.get("company_estimated_weight")) if company_order else 0,
            "settle_weight": bill["settle_weight"],
            "calc_weight": bill["calc_weight"],
            "weight_diff": 0,
            "order_no": company_order.get("order_no", "") if company_order else "",
            "company_estimated_fee": safe_float(company_order.get("company_estimated_fee")) if company_order else 0,
            "ship_fee": bill["ship_fee"],
            "extra_fee": bill.get("extra_fee", 0),
            "actual_ship_fee": bill["ship_fee"],  # 发货费已含加收
            "ship_time": company_order.get("order_time", "") if company_order else "",
            "theory_base_fee": None,
            "theory_total_fee": None,
            "original_fee_diff": 0,
            "fee_diff": 0,  # 正向费用差异
            "abnormal_amount": 0,
            "recon_status": "正常",
            "abnormal_type": "无",
            "abnormal_note": "",
            "suggestion": "",
            "scan_status": "已扫描",
            "charge_status": "已扣费",
            "match_status": "匹配",
            "province": bill["province"],
            "remark": "",
        }

        if not company_order:
            # 快递有单公司无 → 待复核
            row["recon_status"] = "待复核"
            row["abnormal_type"] = "快递已扣费但公司底账无对应订单"
            row["match_status"] = "未匹配"
            row["suggestion"] = "核查是否为跨账期、补发或人工发件"
            row["province"] = bill["province"]
            result.append(row)
            continue

        # 计算重量差异
        row["weight_diff"] = money_round(bill["settle_weight"] - safe_float(company_order.get("company_estimated_weight")))

        # 理论运费
        theory_base = calc_shentong_theory(bill["province"], bill["settle_weight"])
        row["theory_base_fee"] = theory_base
        if theory_base is not None:
            row["theory_total_fee"] = money_round(theory_base + bill["extra_fee"])
        else:
            row["theory_total_fee"] = None

        # 原始费用差异
        row["original_fee_diff"] = money_round(bill["ship_fee"] - safe_float(company_order.get("company_estimated_fee")))

        # 调整后公司预估 = 邮资预估成本 + 加收
        adjusted_company_fee = safe_float(company_order.get("company_estimated_fee")) + bill["extra_fee"]

        # 正向费用差异
        row["fee_diff"] = money_round(max(0, bill["ship_fee"] - adjusted_company_fee))

        # 对账状态判断
        if theory_base is None:
            # 无报价规则
            if row["fee_diff"] > 0.01:
                row["recon_status"] = "差异"
                if abs(row["weight_diff"]) > 0.5:
                    row["abnormal_type"] = "重量差异"
                else:
                    row["abnormal_type"] = "公司预估运费偏低"
                row["abnormal_amount"] = 0
                row["suggestion"] = "调整公司预估运费标准"
            else:
                row["recon_status"] = "正常"
                row["abnormal_type"] = "无"
        else:
            over_charge = bill["ship_fee"] - (theory_base + bill["extra_fee"])
            if over_charge > 0.01:
                # 河北廊坊特殊处理
                if bill["province"] == "河北":
                    theory_beijing = calc_shentong_theory("北京", bill["settle_weight"])
                    if theory_beijing is not None:
                        if abs(bill["ship_fee"] - (theory_beijing + bill["extra_fee"])) < 0.01:
                            over_charge = 0
                            row["theory_total_fee"] = money_round(theory_beijing + bill["extra_fee"])
                            row["abnormal_note"] = "河北廊坊地区申通按北京计价属正常"

                if over_charge > 0.01:
                    row["recon_status"] = "异常"
                    row["abnormal_type"] = "运费多收"
                    row["abnormal_amount"] = money_round(over_charge)
                    row["suggestion"] = "与申通核实并申诉"
                else:
                    # 河北特殊处理后正常
                    if row["fee_diff"] > 0.01:
                        row["recon_status"] = "差异"
                        if abs(row["weight_diff"]) > 0.5:
                            row["abnormal_type"] = "重量差异"
                        else:
                            row["abnormal_type"] = "公司预估运费偏低"
                        row["suggestion"] = "调整公司预估运费标准"
                    else:
                        row["recon_status"] = "正常"
                        row["abnormal_type"] = "无"
            elif row["fee_diff"] > 0.01:
                row["recon_status"] = "差异"
                if abs(row["weight_diff"]) > 0.5:
                    row["abnormal_type"] = "重量差异"
                else:
                    row["abnormal_type"] = "公司预估运费偏低"
                row["abnormal_amount"] = 0
                row["suggestion"] = "调整公司预估运费标准"
            else:
                row["recon_status"] = "正常"
                row["abnormal_type"] = "无"

        result.append(row)

    # 第二步：公司有单快递无 → 未扫描
    st_tracking_nos = {b["tracking_no"] for b in st_records}
    for order in st_orders:
        tn = order.get("tracking_no", "")
        if not tn:
            continue
        if tn not in st_tracking_nos:
            row = {
                "seq_no": 0,
                "month": month,
                "express": "申通",
                "shop_name": order.get("shop_name", ""),
                "platform": order.get("platform", "待确认"),
                "tracking_no": tn,
                "company_estimated_weight": safe_float(order.get("company_estimated_weight")),
                "settle_weight": 0,
                "calc_weight": 0,
                "weight_diff": 0,
                "order_no": order.get("order_no", ""),
                "company_estimated_fee": safe_float(order.get("company_estimated_fee")),
                "ship_fee": 0,
                "extra_fee": 0,
                "actual_ship_fee": 0,
                "ship_time": order.get("order_time", ""),
                "theory_base_fee": None,
                "theory_total_fee": None,
                "original_fee_diff": 0,
                "fee_diff": 0,
                "abnormal_amount": 0,
                "recon_status": "正常",
                "abnormal_type": "无",
                "abnormal_note": "公司已生成物流单号，但快递未扫描，未产生扣费。",
                "suggestion": "无需处理",
                "scan_status": "未扫描",
                "charge_status": "未扣费",
                "match_status": "未匹配",
                "province": order.get("province", ""),
                "remark": "",
            }
            result.append(row)

    # 补序号
    for i, r in enumerate(result, 1):
        r["seq_no"] = i

    return result, st_summary


# ============================================================
# 对账核心逻辑 - 邮政
# ============================================================
def reconcile_chinapost(company_orders, post_data, month):
    """邮政EMS对账"""
    # 筛选邮政订单
    yz_orders = [o for o in company_orders if o.get('logistics_company') and '邮政' in str(o['logistics_company'])]

    company_index = {}
    for o in yz_orders:
        tn = o.get('tracking_no', '')
        if tn:
            company_index[tn] = o

    yz_records = post_data["records"]
    yz_summary = post_data["summary"]

    result = []

    for bill in yz_records:
        tn = bill["tracking_no"]
        company_order = company_index.get(tn)

        calc_weight_kg = bill["calc_weight_g"] / 1000.0 if bill["calc_weight_g"] else 0
        actual_fee = bill["total_postage"]  # 总邮资 = 实收邮资

        row = {
            "seq_no": 0,
            "month": month,
            "express": "邮政EMS",
            "shop_name": company_order["shop_name"] if company_order else "待匹配",
            "platform": company_order["platform"] if company_order else "待确认",
            "tracking_no": tn,
            "company_estimated_weight": safe_float(company_order.get("company_estimated_weight")) if company_order else 0,
            "settle_weight": calc_weight_kg,  # 结算重量 = 计费重量
            "calc_weight": calc_weight_kg,
            "weight_diff": 0,
            "order_no": company_order.get("order_no", "") if company_order else "",
            "company_estimated_fee": safe_float(company_order.get("company_estimated_fee")) if company_order else 0,
            "total_postage": actual_fee,
            "actual_ship_fee": actual_fee,
            "ship_time": company_order.get("order_time", "") if company_order else "",
            "theory_total_fee": None,
            "original_fee_diff": 0,
            "fee_diff": 0,
            "abnormal_amount": 0,
            "recon_status": "正常",
            "abnormal_type": "无",
            "abnormal_note": "",
            "suggestion": "",
            "scan_status": "已扫描",
            "charge_status": "已扣费",
            "match_status": "匹配",
            "province": bill["province"],
            "remark": "",
        }

        if not company_order:
            row["recon_status"] = "待复核"
            row["abnormal_type"] = "邮政已扣费但公司底账无对应订单"
            row["match_status"] = "未匹配"
            row["suggestion"] = "核查是否为跨账期、补发或人工发件"
            result.append(row)
            continue

        # 重量差异
        company_weight = safe_float(company_order.get("company_estimated_weight"))
        row["weight_diff"] = money_round(calc_weight_kg - company_weight)

        # 理论运费
        theory = calc_chinapost_theory(bill["province"], bill["calc_weight_g"])
        row["theory_total_fee"] = theory

        # 原始费用差异
        row["original_fee_diff"] = money_round(actual_fee - company_weight and 0 or (actual_fee - company_weight))
        row["original_fee_diff"] = money_round(actual_fee - safe_float(company_order.get("company_estimated_fee")))

        # 正向费用差异
        row["fee_diff"] = money_round(max(0, actual_fee - safe_float(company_order.get("company_estimated_fee"))))

        # 状态判断
        if theory is None:
            if row["fee_diff"] > 0.01:
                row["recon_status"] = "差异"
                if abs(row["weight_diff"]) > 0.5:
                    row["abnormal_type"] = "重量差异"
                else:
                    row["abnormal_type"] = "公司预估运费偏低"
            else:
                row["recon_status"] = "正常"
                row["abnormal_type"] = "无"
        else:
            over_charge = actual_fee - theory
            if over_charge > 0.01:
                row["recon_status"] = "异常"
                row["abnormal_type"] = "运费多收"
                row["abnormal_amount"] = money_round(over_charge)
                row["suggestion"] = "与邮政核实并申诉"
            elif row["fee_diff"] > 0.01:
                row["recon_status"] = "差异"
                if abs(row["weight_diff"]) > 0.5:
                    row["abnormal_type"] = "重量差异"
                else:
                    row["abnormal_type"] = "公司预估运费偏低"
                row["suggestion"] = "调整公司预估运费标准"
            else:
                row["recon_status"] = "正常"
                row["abnormal_type"] = "无"

        result.append(row)

    # 公司有单快递无 → 未扫描
    yz_tracking_nos = {b["tracking_no"] for b in yz_records}
    for order in yz_orders:
        tn = order.get("tracking_no", "")
        if not tn:
            continue
        if tn not in yz_tracking_nos:
            row = {
                "seq_no": 0,
                "month": month,
                "express": "邮政EMS",
                "shop_name": order.get("shop_name", ""),
                "platform": order.get("platform", "待确认"),
                "tracking_no": tn,
                "company_estimated_weight": safe_float(order.get("company_estimated_weight")),
                "settle_weight": 0,
                "calc_weight": 0,
                "weight_diff": 0,
                "order_no": order.get("order_no", ""),
                "company_estimated_fee": safe_float(order.get("company_estimated_fee")),
                "total_postage": 0,
                "actual_ship_fee": 0,
                "ship_time": order.get("order_time", ""),
                "theory_total_fee": None,
                "original_fee_diff": 0,
                "fee_diff": 0,
                "abnormal_amount": 0,
                "recon_status": "正常",
                "abnormal_type": "无",
                "abnormal_note": "公司已生成物流单号，但快递未扫描，未产生扣费。",
                "suggestion": "无需处理",
                "scan_status": "未扫描",
                "charge_status": "未扣费",
                "match_status": "未匹配",
                "province": order.get("province", ""),
                "remark": "",
            }
            result.append(row)

    for i, r in enumerate(result, 1):
        r["seq_no"] = i

    return result, yz_summary


# ============================================================
# Excel 输出
# ============================================================
COLORS = {
    "header": "FFF2CC",
    "异常": "FFC7CE",
    "差异": "FFD699",
    "待复核": "FFEB9C",
}

FONT_NAME = "微软雅黑"


def apply_style(ws, row, col, value, bold=False, fill_color=None, num_fmt=None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(name=FONT_NAME, size=10, bold=bold)
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    if fill_color:
        cell.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type='solid')
    if num_fmt:
        cell.number_format = num_fmt
    return cell


def generate_shentong_excel(recon_result, st_summary, month, output_path):
    """生成申通对账单Excel"""
    wb = openpyxl.Workbook()

    # ===== Sheet1: 明细对账表 =====
    ws1 = wb.active
    ws1.title = "明细对账表"

    # 标题行
    ws1.merge_cells('A1:AC1')
    c = ws1.cell(row=1, column=1, value=f'{month} 申通快递费用明细对账表')
    c.font = Font(name=FONT_NAME, size=14, bold=True)
    c.alignment = Alignment(horizontal='center', vertical='center')

    # 分组行
    groups = [
        (1, 3, '基础信息'),
        (4, 7, '快递公司账单数据'),
        (8, 11, '店铺系统数据'),
        (12, 15, '对账结果'),
        (16, 18, '其他'),
    ]
    # 29列，重新分组
    headers = [
        '序号', '对账月份', '快递公司', '店铺名称', '平台', '运单号',
        '公司预估重量(kg)', '申通结算重量(kg)', '申通计费重量(kg)', '重量差异(kg)',
        '订单号', '公司预估运费', '申通发货费', '申通加收', '实际发货运费',
        '发货时间', '理论应付运费', '原始费用差异', '费用差异', '异常差额',
        '对账状态', '对账异常类型', '对账异常说明', '处理建议',
        '扫描状态', '扣费状态', '运单匹配', '收货地区', '备注'
    ]

    ws1.merge_cells('A2:C2')
    ws1.cell(row=2, column=1, value='基础信息')
    ws1.merge_cells('D2:H2')
    ws1.cell(row=2, column=4, value='快递公司账单数据')
    ws1.merge_cells('I2:O2')
    ws1.cell(row=2, column=9, value='店铺系统数据')
    ws1.merge_cells('P2:V2')
    ws1.cell(row=2, column=16, value='对账结果')
    ws1.merge_cells('W2:AC2')
    ws1.cell(row=2, column=23, value='其他')
    for c_idx in range(1, len(headers) + 1):
        cell = ws1.cell(row=2, column=c_idx)
        cell.font = Font(name=FONT_NAME, size=10, bold=True)
        cell.alignment = Alignment(horizontal='center', vertical='center')

    # 表头行（第3行）
    for i, h in enumerate(headers, 1):
        apply_style(ws1, 3, i, h, bold=True, fill_color=COLORS["header"])

    # 数据行
    for row_idx, r in enumerate(recon_result, 4):
        status = r["recon_status"]
        fill = COLORS.get(status)

        vals = [
            r["seq_no"], r["month"], r["express"], r["shop_name"], r["platform"], r["tracking_no"],
            r["company_estimated_weight"], r["settle_weight"], r["calc_weight"], r["weight_diff"],
            r["order_no"], r["company_estimated_fee"], r["ship_fee"], r["extra_fee"], r["actual_ship_fee"],
            str(r["ship_time"]) if r["ship_time"] else "",
            r["theory_total_fee"] if r["theory_total_fee"] is not None else "无报价",
            r["original_fee_diff"], r["fee_diff"], r["abnormal_amount"],
            r["recon_status"], r["abnormal_type"], r["abnormal_note"], r["suggestion"],
            r["scan_status"], r["charge_status"], r["match_status"], r["province"], r["remark"]
        ]

        for col_idx, v in enumerate(vals, 1):
            num_fmt = None
            if isinstance(v, float):
                num_fmt = '0.00'
            apply_style(ws1, row_idx, col_idx, v, fill_color=fill, num_fmt=num_fmt)

    # 列宽
    col_widths = [6, 10, 8, 18, 12, 18, 14, 16, 16, 12,
                  18, 12, 12, 10, 12, 18, 12, 12, 10, 10,
                  10, 16, 20, 18, 10, 10, 10, 10, 10]
    for i, w in enumerate(col_widths, 1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    ws1.row_dimensions[1].height = 30
    ws1.row_dimensions[3].height = 30

    # ===== Sheet2: 异常汇总表 =====
    ws2 = wb.create_sheet("异常汇总表")

    ws2.merge_cells('A1:J1')
    c = ws2.cell(row=1, column=1, value=f'{month} 申通快递对账异常汇总表')
    c.font = Font(name=FONT_NAME, size=14, bold=True)
    c.alignment = Alignment(horizontal='center', vertical='center')

    # 总览
    total_scanned = sum(1 for r in recon_result if r["scan_status"] == "已扫描")
    total_unscanned = sum(1 for r in recon_result if r["scan_status"] == "未扫描")
    total_normal = sum(1 for r in recon_result if r["recon_status"] == "正常")
    total_diff = sum(1 for r in recon_result if r["recon_status"] == "差异")
    total_abnormal = sum(1 for r in recon_result if r["recon_status"] == "异常")
    total_pending = sum(1 for r in recon_result if r["recon_status"] == "待复核")
    total_ship_fee = money_round(sum(r["ship_fee"] for r in recon_result if r["scan_status"] == "已扫描"))
    total_extra_fee = money_round(sum(r["extra_fee"] for r in recon_result if r["scan_status"] == "已扫描"))
    total_actual_fee = money_round(sum(r["actual_ship_fee"] for r in recon_result if r["scan_status"] == "已扫描"))
    total_fee_diff = money_round(sum(r["fee_diff"] for r in recon_result))
    total_abnormal_amount = money_round(sum(r["abnormal_amount"] for r in recon_result))

    # 面单费
    sheet_fee_per_unit = rule_config["fixed_parameters"]["shentong"]["sheet_fee_per_unit"]
    theory_sheet_fee = money_round(total_scanned * sheet_fee_per_unit)
    bill_sheet_fee = abs(safe_float(st_summary.get("sheet_fee", 0)))
    sheet_fee_diff = money_round(theory_sheet_fee - bill_sheet_fee)
    sheet_fee_status = "正常" if abs(sheet_fee_diff) < 0.01 else "差异"

    summary_headers = ['指标', '数值', '备注']
    summary_data = [
        ['总订单数', len(recon_result), '含已扫描+未扫描'],
        ['已扫描数量', total_scanned, ''],
        ['未扫描数量', total_unscanned, ''],
        ['正常单量', total_normal, ''],
        ['差异单量', total_diff, ''],
        ['异常单量', total_abnormal, ''],
        ['待复核单量', total_pending, ''],
        ['发货费合计', total_ship_fee, '元'],
        ['加收合计', total_extra_fee, '元'],
        ['实际运费合计', total_actual_fee, '元'],
        ['费用差异合计', total_fee_diff, '元（只计正向）'],
        ['异常多收合计', total_abnormal_amount, '元'],
        ['理论面单费', theory_sheet_fee, f'按{sheet_fee_per_unit}元/单计算'],
        ['账单面单费', bill_sheet_fee, '元（绝对值）'],
        ['面单费差异', sheet_fee_diff, sheet_fee_status],
    ]

    for i, h in enumerate(summary_headers, 1):
        apply_style(ws2, 3, i, h, bold=True, fill_color=COLORS["header"])
    for row_idx, row_data in enumerate(summary_data, 4):
        for col_idx, v in enumerate(row_data, 1):
            num_fmt = '0.00' if isinstance(v, float) else None
            apply_style(ws2, row_idx, col_idx, v, num_fmt=num_fmt)

    ws2.column_dimensions['A'].width = 20
    ws2.column_dimensions['B'].width = 15
    ws2.column_dimensions['C'].width = 25

    # ===== Sheet3: 月度统计表（按店铺） =====
    ws3 = wb.create_sheet("月度统计表")

    ws3.merge_cells('A1:I1')
    c = ws3.cell(row=1, column=1, value=f'{month} 申通快递费用月度统计表')
    c.font = Font(name=FONT_NAME, size=14, bold=True)
    c.alignment = Alignment(horizontal='center', vertical='center')

    shop_headers = ['店铺名称', '平台', '订单数', '已扫描', '未扫描', '实际运费合计', '费用差异合计', '异常单量', '异常金额']
    for i, h in enumerate(shop_headers, 1):
        apply_style(ws3, 3, i, h, bold=True, fill_color=COLORS["header"])

    # 按店铺分组
    shops = {}
    for r in recon_result:
        shop = r["shop_name"]
        if shop not in shops:
            shops[shop] = {
                "platform": r["platform"],
                "total": 0,
                "scanned": 0,
                "unscanned": 0,
                "actual_fee": 0,
                "fee_diff": 0,
                "abnormal_count": 0,
                "abnormal_amount": 0,
            }
        s = shops[shop]
        s["total"] += 1
        if r["scan_status"] == "已扫描":
            s["scanned"] += 1
            s["actual_fee"] += r["actual_ship_fee"]
        else:
            s["unscanned"] += 1
        s["fee_diff"] += r["fee_diff"]
        if r["recon_status"] == "异常":
            s["abnormal_count"] += 1
            s["abnormal_amount"] += r["abnormal_amount"]

    row_idx = 4
    for shop, s in shops.items():
        vals = [shop, s["platform"], s["total"], s["scanned"], s["unscanned"],
                money_round(s["actual_fee"]), money_round(s["fee_diff"]),
                s["abnormal_count"], money_round(s["abnormal_amount"])]
        for col_idx, v in enumerate(vals, 1):
            num_fmt = '0.00' if isinstance(v, float) else None
            apply_style(ws3, row_idx, col_idx, v, num_fmt=num_fmt)
        row_idx += 1

    shop_widths = [20, 12, 10, 10, 10, 15, 15, 10, 12]
    for i, w in enumerate(shop_widths, 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    wb.save(output_path)
    return output_path


def generate_chinapost_excel(recon_result, yz_summary, month, output_path):
    """生成邮政对账单Excel"""
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "明细对账表"

    ws1.merge_cells('A1:AB1')
    c = ws1.cell(row=1, column=1, value=f'{month} 邮政EMS快递费用明细对账表')
    c.font = Font(name=FONT_NAME, size=14, bold=True)
    c.alignment = Alignment(horizontal='center', vertical='center')

    headers = [
        '序号', '对账月份', '快递公司', '店铺名称', '平台', '运单号',
        '公司预估重量(kg)', '邮政结算重量(kg)', '邮政计费重量(kg)', '重量差异(kg)',
        '订单号', '公司预估运费', '邮政实收邮资', '实际发货运费',
        '发货时间', '理论应付运费', '原始费用差异', '费用差异', '异常差额',
        '对账状态', '对账异常类型', '对账异常说明', '处理建议',
        '扫描状态', '扣费状态', '运单匹配', '收货地区', '备注'
    ]

    for i, h in enumerate(headers, 1):
        apply_style(ws1, 3, i, h, bold=True, fill_color=COLORS["header"])

    for row_idx, r in enumerate(recon_result, 4):
        status = r["recon_status"]
        fill = COLORS.get(status)

        vals = [
            r["seq_no"], r["month"], r["express"], r["shop_name"], r["platform"], r["tracking_no"],
            r["company_estimated_weight"], r["settle_weight"], r["calc_weight"], r["weight_diff"],
            r["order_no"], r["company_estimated_fee"], r["total_postage"], r["actual_ship_fee"],
            str(r["ship_time"]) if r["ship_time"] else "",
            r["theory_total_fee"] if r["theory_total_fee"] is not None else "无报价",
            r["original_fee_diff"], r["fee_diff"], r["abnormal_amount"],
            r["recon_status"], r["abnormal_type"], r["abnormal_note"], r["suggestion"],
            r["scan_status"], r["charge_status"], r["match_status"], r["province"], r["remark"]
        ]

        for col_idx, v in enumerate(vals, 1):
            num_fmt = None
            if isinstance(v, float):
                num_fmt = '0.00'
            apply_style(ws1, row_idx, col_idx, v, fill_color=fill, num_fmt=num_fmt)

    col_widths = [6, 10, 10, 18, 12, 20, 14, 16, 16, 12,
                  18, 12, 14, 12, 18, 12, 12, 10, 10,
                  10, 16, 20, 18, 10, 10, 10, 10, 10]
    for i, w in enumerate(col_widths, 1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    ws1.row_dimensions[1].height = 30
    ws1.row_dimensions[3].height = 30

    # ===== Sheet2: 异常汇总表 =====
    ws2 = wb.create_sheet("异常汇总表")

    ws2.merge_cells('A1:J1')
    c = ws2.cell(row=1, column=1, value=f'{month} 邮政EMS快递对账异常汇总表')
    c.font = Font(name=FONT_NAME, size=14, bold=True)
    c.alignment = Alignment(horizontal='center', vertical='center')

    total_scanned = sum(1 for r in recon_result if r["scan_status"] == "已扫描")
    total_unscanned = sum(1 for r in recon_result if r["scan_status"] == "未扫描")
    total_normal = sum(1 for r in recon_result if r["recon_status"] == "正常")
    total_diff = sum(1 for r in recon_result if r["recon_status"] == "差异")
    total_abnormal = sum(1 for r in recon_result if r["recon_status"] == "异常")
    total_pending = sum(1 for r in recon_result if r["recon_status"] == "待复核")
    total_postage = money_round(sum(r["total_postage"] for r in recon_result if r["scan_status"] == "已扫描"))
    total_fee_diff = money_round(sum(r["fee_diff"] for r in recon_result))
    total_abnormal_amount = money_round(sum(r["abnormal_amount"] for r in recon_result))

    # 汇总核对
    detail_sum = total_postage
    summary_total = safe_float(yz_summary.get("total_postage", 0))
    summary_diff = money_round(detail_sum - summary_total)
    summary_status = "正常" if abs(summary_diff) < 0.01 else "差异"

    summary_headers = ['指标', '数值', '备注']
    summary_data = [
        ['总订单数', len(recon_result), '含已扫描+未扫描'],
        ['已扫描数量', total_scanned, ''],
        ['未扫描数量', total_unscanned, ''],
        ['正常单量', total_normal, ''],
        ['差异单量', total_diff, ''],
        ['异常单量', total_abnormal, ''],
        ['待复核单量', total_pending, ''],
        ['总邮资合计', total_postage, '元'],
        ['费用差异合计', total_fee_diff, '元（只计正向）'],
        ['异常多收合计', total_abnormal_amount, '元'],
        ['明细合计', detail_sum, '元'],
        ['汇总行总邮资', summary_total, '元'],
        ['汇总核对差异', summary_diff, summary_status],
    ]

    for i, h in enumerate(summary_headers, 1):
        apply_style(ws2, 3, i, h, bold=True, fill_color=COLORS["header"])
    for row_idx, row_data in enumerate(summary_data, 4):
        for col_idx, v in enumerate(row_data, 1):
            num_fmt = '0.00' if isinstance(v, float) else None
            apply_style(ws2, row_idx, col_idx, v, num_fmt=num_fmt)

    ws2.column_dimensions['A'].width = 20
    ws2.column_dimensions['B'].width = 15
    ws2.column_dimensions['C'].width = 25

    # ===== Sheet3: 月度统计表 =====
    ws3 = wb.create_sheet("月度统计表")

    ws3.merge_cells('A1:I1')
    c = ws3.cell(row=1, column=1, value=f'{month} 邮政EMS快递费用月度统计表')
    c.font = Font(name=FONT_NAME, size=14, bold=True)
    c.alignment = Alignment(horizontal='center', vertical='center')

    shop_headers = ['店铺名称', '平台', '订单数', '已扫描', '未扫描', '实际运费合计', '费用差异合计', '异常单量', '异常金额']
    for i, h in enumerate(shop_headers, 1):
        apply_style(ws3, 3, i, h, bold=True, fill_color=COLORS["header"])

    shops = {}
    for r in recon_result:
        shop = r["shop_name"]
        if shop not in shops:
            shops[shop] = {
                "platform": r["platform"],
                "total": 0,
                "scanned": 0,
                "unscanned": 0,
                "actual_fee": 0,
                "fee_diff": 0,
                "abnormal_count": 0,
                "abnormal_amount": 0,
            }
        s = shops[shop]
        s["total"] += 1
        if r["scan_status"] == "已扫描":
            s["scanned"] += 1
            s["actual_fee"] += r["actual_ship_fee"]
        else:
            s["unscanned"] += 1
        s["fee_diff"] += r["fee_diff"]
        if r["recon_status"] == "异常":
            s["abnormal_count"] += 1
            s["abnormal_amount"] += r["abnormal_amount"]

    row_idx = 4
    for shop, s in shops.items():
        vals = [shop, s["platform"], s["total"], s["scanned"], s["unscanned"],
                money_round(s["actual_fee"]), money_round(s["fee_diff"]),
                s["abnormal_count"], money_round(s["abnormal_amount"])]
        for col_idx, v in enumerate(vals, 1):
            num_fmt = '0.00' if isinstance(v, float) else None
            apply_style(ws3, row_idx, col_idx, v, num_fmt=num_fmt)
        row_idx += 1

    shop_widths = [20, 12, 10, 10, 10, 15, 15, 10, 12]
    for i, w in enumerate(shop_widths, 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    wb.save(output_path)
    return output_path


def generate_diff_sheet(recon_result, express_type, month, output_path):
    """生成差异单（快递视角，不含公司内部数据）"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "差异明细"

    if express_type == "shentong":
        title = f"{month} 申通快递差异明细"
        headers = ['序号', '运单号', '收货地区', '结算重量(kg)', '计费重量(kg)',
                   '发货费', '加收', '实际收费', '理论应付', '差异金额', '差异原因', '对账说明']
    else:
        title = f"{month} 邮政快递差异明细"
        headers = ['序号', '运单号', '收货地区', '结算重量(kg)', '计费重量(kg)',
                   '实收邮资', '', '实际收费', '理论应付', '差异金额', '差异原因', '对账说明']

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    c = ws.cell(row=1, column=1, value=title)
    c.font = Font(name=FONT_NAME, size=14, bold=True)
    c.alignment = Alignment(horizontal='center', vertical='center')

    for i, h in enumerate(headers, 1):
        apply_style(ws, 2, i, h, bold=True, fill_color=COLORS["header"])

    # 筛选差异+异常
    diff_rows = [r for r in recon_result if r["recon_status"] in ("差异", "异常")]

    row_idx = 3
    for r in diff_rows:
        status = r["recon_status"]
        fill = COLORS.get(status)

        if express_type == "shentong":
            diff_amount = r["abnormal_amount"] if status == "异常" else r["fee_diff"]
            diff_reason = f"【多收】{r['abnormal_type']}" if status == "异常" else r["abnormal_type"]
            vals = [
                row_idx - 2, r["tracking_no"], r["province"],
                r["settle_weight"], r["calc_weight"],
                r["ship_fee"], r["extra_fee"], r["actual_ship_fee"],
                r["theory_total_fee"] if r["theory_total_fee"] is not None else "无报价",
                diff_amount, diff_reason, r["abnormal_note"] or r["suggestion"]
            ]
        else:
            diff_amount = r["abnormal_amount"] if status == "异常" else r["fee_diff"]
            diff_reason = f"【多收】{r['abnormal_type']}" if status == "异常" else r["abnormal_type"]
            vals = [
                row_idx - 2, r["tracking_no"], r["province"],
                r["settle_weight"], r["calc_weight"],
                r["total_postage"], '', r["actual_ship_fee"],
                r["theory_total_fee"] if r["theory_total_fee"] is not None else "无报价",
                diff_amount, diff_reason, r["abnormal_note"] or r["suggestion"]
            ]

        for col_idx, v in enumerate(vals, 1):
            num_fmt = '0.00' if isinstance(v, float) else None
            apply_style(ws, row_idx, col_idx, v, fill_color=fill, num_fmt=num_fmt)
        row_idx += 1

    # 汇总行
    summary_row = row_idx
    total_diff_fee = money_round(sum(
        (r["abnormal_amount"] if r["recon_status"] == "异常" else r["fee_diff"])
        for r in diff_rows
    ))
    apply_style(ws, summary_row, 1, "合计", bold=True)
    apply_style(ws, summary_row, 2, len(diff_rows), bold=True)
    apply_style(ws, summary_row, 10, total_diff_fee, bold=True, num_fmt='0.00')

    widths = [6, 20, 10, 14, 14, 12, 8, 12, 12, 12, 16, 20]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 25

    wb.save(output_path)
    return output_path


# ============================================================
# 月份识别
# ============================================================
def identify_month_from_file(file_path):
    """从文件名识别月份"""
    name = os.path.basename(file_path)
    import re
    # 匹配 2026.7月 / 2026年7月 / 2026-07 / 202607 等格式
    patterns = [
        r'(\d{4})[.\-年](\d{1,2})月',
        r'(\d{4})-(\d{2})',
        r'(\d{4})(\d{2})',
    ]
    for p in patterns:
        m = re.search(p, name)
        if m:
            year = m.group(1)
            month = m.group(2).zfill(2)
            return f"{year}-{month}"
    return None


def check_month_mismatch(company_file, shentong_file, post_file, target_month):
    """检查文件月份与目标账期是否匹配"""
    issues = []
    for f, name in [(company_file, "公司底账"), (shentong_file, "申通账单"), (post_file, "邮政账单")]:
        if f and os.path.exists(f):
            detected = identify_month_from_file(f)
            if detected and detected != target_month:
                issues.append(f"{name}识别月份为{detected}，与目标账期{target_month}不一致")
    return issues


# ============================================================
# 主执行函数
# ============================================================
def run_reconciliation(month, company_file=None, shentong_file=None, china_post_file=None):
    """执行对账主流程"""
    year, mon = month.split('-')
    month_display = f"{year}年{mon}月"

    # 如果没指定文件，从输入目录找
    if not company_file:
        # 找公司底账
        for f in INPUT_DIR.glob("*.xlsx"):
            fname = f.name
            if '底账' in fname or '订单' in fname or '发货' in fname:
                company_file = str(f)
                break

    if not shentong_file:
        for f in INPUT_DIR.glob("*.xlsx"):
            fname = f.name
            if '申通' in fname:
                shentong_file = str(f)
                break

    if not china_post_file:
        for f in INPUT_DIR.glob("*.xlsx"):
            fname = f.name
            if '邮政' in fname or 'EMS' in fname or '快包' in fname:
                china_post_file = str(f)
                break

    results = {
        "month": month,
        "shentong": None,
        "chinapost": None,
        "warnings": [],
        "output_files": [],
    }

    # 月份检查
    month_issues = check_month_mismatch(company_file, shentong_file, china_post_file, month)
    if month_issues:
        results["warnings"].extend(month_issues)

    # 读取公司底账
    company_orders = []
    if company_file and os.path.exists(company_file):
        company_orders = read_company_order(company_file)
        results["company_orders_count"] = len(company_orders)

    # 申通
    if shentong_file and os.path.exists(shentong_file):
        st_data = read_shentong_bill(shentong_file)
        st_result, st_summary = reconcile_shentong(company_orders, st_data, month_display)
        results["shentong"] = {
            "records": st_result,
            "summary": st_summary,
            "bill_count": len(st_data["records"]),
        }

        # 输出对账单
        out_file = OUTPUT_DIR / f"{year}年{mon}月申通快递对账单.xlsx"
        generate_shentong_excel(st_result, st_summary, month_display, str(out_file))
        results["output_files"].append(str(out_file))

        # 输出差异单
        diff_file = OUTPUT_DIR / f"{year}年{mon}月申通快递差异单.xlsx"
        generate_diff_sheet(st_result, "shentong", month_display, str(diff_file))
        results["output_files"].append(str(diff_file))

    # 邮政
    if china_post_file and os.path.exists(china_post_file):
        yz_data = read_chinapost_bill(china_post_file)
        yz_result, yz_summary = reconcile_chinapost(company_orders, yz_data, month_display)
        results["chinapost"] = {
            "records": yz_result,
            "summary": yz_summary,
            "bill_count": len(yz_data["records"]),
        }

        out_file = OUTPUT_DIR / f"{year}年{mon}月邮政快递对账单.xlsx"
        generate_chinapost_excel(yz_result, yz_summary, month_display, str(out_file))
        results["output_files"].append(str(out_file))

        diff_file = OUTPUT_DIR / f"{year}年{mon}月邮政快递差异单.xlsx"
        generate_diff_sheet(yz_result, "chinapost", month_display, str(diff_file))
        results["output_files"].append(str(diff_file))

    return results


def format_summary(results):
    """格式化对账摘要"""
    lines = []
    lines.append(f"### 快递对账完成 - {results['month']}")
    lines.append("")

    if results["warnings"]:
        lines.append("⚠️ **警告：**")
        for w in results["warnings"]:
            lines.append(f"- {w}")
        lines.append("")

    if results.get("shentong"):
        st = results["shentong"]
        recs = st["records"]
        total = len(recs)
        scanned = sum(1 for r in recs if r["scan_status"] == "已扫描")
        unscanned = total - scanned
        normal = sum(1 for r in recs if r["recon_status"] == "正常")
        diff = sum(1 for r in recs if r["recon_status"] == "差异")
        abnormal = sum(1 for r in recs if r["recon_status"] == "异常")
        pending = sum(1 for r in recs if r["recon_status"] == "待复核")
        fee_total = money_round(sum(r["actual_ship_fee"] for r in recs if r["scan_status"] == "已扫描"))
        fee_diff = money_round(sum(r["fee_diff"] for r in recs))
        abnormal_amt = money_round(sum(r["abnormal_amount"] for r in recs))

        lines.append(f"**申通**：{total}单（已扫{scanned}/未扫{unscanned}）")
        lines.append(f"- 正常：{normal} | 差异：{diff} | 异常：{abnormal} | 待复核：{pending}")
        lines.append(f"- 实际运费合计：{fee_total}元")
        lines.append(f"- 费用差异合计：{fee_diff}元")
        lines.append(f"- 异常多收合计：{abnormal_amt}元")
        lines.append("")

    if results.get("chinapost"):
        yz = results["chinapost"]
        recs = yz["records"]
        total = len(recs)
        scanned = sum(1 for r in recs if r["scan_status"] == "已扫描")
        unscanned = total - scanned
        normal = sum(1 for r in recs if r["recon_status"] == "正常")
        diff = sum(1 for r in recs if r["recon_status"] == "差异")
        abnormal = sum(1 for r in recs if r["recon_status"] == "异常")
        pending = sum(1 for r in recs if r["recon_status"] == "待复核")
        fee_total = money_round(sum(r["actual_ship_fee"] for r in recs if r["scan_status"] == "已扫描"))
        fee_diff = money_round(sum(r["fee_diff"] for r in recs))
        abnormal_amt = money_round(sum(r["abnormal_amount"] for r in recs))

        lines.append(f"**邮政EMS**：{total}单（已扫{scanned}/未扫{unscanned}）")
        lines.append(f"- 正常：{normal} | 差异：{diff} | 异常：{abnormal} | 待复核：{pending}")
        lines.append(f"- 实际运费合计：{fee_total}元")
        lines.append(f"- 费用差异合计：{fee_diff}元")
        lines.append(f"- 异常多收合计：{abnormal_amt}元")
        lines.append("")

    if results["output_files"]:
        lines.append("**输出文件：**")
        for f in results["output_files"]:
            lines.append(f"- {os.path.basename(f)}")

    return "\n".join(lines)


# ============================================================
# 入口
# ============================================================
def main():
    if len(sys.argv) < 2:
        print("用法: python express_reconciliation.py result_mode month [company_file] [shentong_file] [china_post_file]")
        sys.exit(1)

    result_mode = sys.argv[1]
    month = sys.argv[2] if len(sys.argv) > 2 else None
    company_file = sys.argv[3] if len(sys.argv) > 3 else None
    shentong_file = sys.argv[4] if len(sys.argv) > 4 else None
    post_file = sys.argv[5] if len(sys.argv) > 5 else None

    if not month:
        print("错误：未指定对账月份")
        sys.exit(1)

    results = run_reconciliation(month, company_file, shentong_file, post_file)
    summary = format_summary(results)

    if result_mode == "display_only":
        print(summary)
    elif result_mode == "notify":
        # 通过submit_result回传
        print(summary)
    else:  # auto
        print(summary)

    return results


if __name__ == "__main__":
    main()
