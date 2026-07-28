import argparse
import calendar
import html
import json
import sqlite3
from datetime import datetime
from pathlib import Path

import pandas as pd

from charts_harness import render_chart, render_table
from prompt_templates import CHART_GENERATION_PROMPT, INSIGHT_ANALYSIS_PROMPT, METRIC_CARD_PROMPT, REPORT_SECTION_PROMPT, REVIEW_PROMPT, SYSTEM_PROMPT
from schemas import Annotation, Approval, CapabilityAudit, ChartsOutput, ChartSpec, Conclusion, Diagnosis, MetricCard, ReportSection, ReviewPackage


TABLE_ALIASES = {
    "ad_performance": {"ad_performance", "ads", "广告表现", "广告数据", "投放数据"},
    "orders": {"orders", "order", "订单", "订单数据"},
    "users": {"users", "user", "用户", "用户数据"},
    "products": {"products", "product", "商品", "产品"},
    "expenses": {"expenses", "expense", "费用", "部门费用"},
    "budgets": {"budgets", "budget", "预算", "部门预算"},
}

COLUMN_ALIASES = {
    "date": {"date", "日期", "投放日期"}, "order_date": {"order_date", "订单日期", "下单日期"},
    "register_date": {"register_date", "注册日期"}, "platform": {"platform", "平台"},
    "channel": {"channel", "广告渠道", "渠道"}, "campaign_id": {"campaign_id", "广告系列id", "广告系列编号"},
    "campaign_name": {"campaign_name", "广告系列", "广告系列名称"}, "ad_group_id": {"ad_group_id", "广告组id"},
    "ad_group_name": {"ad_group_name", "广告组", "广告组名称"}, "creative_id": {"creative_id", "素材id"},
    "creative_name": {"creative_name", "素材", "素材名称"}, "impressions": {"impressions", "曝光", "曝光量"},
    "clicks": {"clicks", "点击", "点击量"}, "spend": {"spend", "消耗", "广告消耗"},
    "conversions": {"conversions", "转化", "转化量"}, "attributed_revenue": {"attributed_revenue", "归因收入", "广告归因收入"},
    "sessions": {"sessions", "会话", "访问次数"}, "conversion_id": {"conversion_id", "转化id"},
    "touchpoint_time": {"touchpoint_time", "触点时间"}, "attribution_model": {"attribution_model", "归因模型"},
    "user_id": {"user_id", "用户id"}, "register_channel": {"register_channel", "注册渠道"},
    "acquisition_source_definition": {"acquisition_source_definition", "获客来源定义"}, "new_customer": {"new_customer", "新客"},
    "order_id": {"order_id", "订单id", "订单编号"}, "product_id": {"product_id", "商品id", "产品id"},
    "quantity": {"quantity", "数量", "件数"}, "amount": {"amount", "金额", "成交额"},
    "order_status": {"order_status", "订单状态"}, "attributed_channel": {"attributed_channel", "订单归因渠道"},
    "product_name": {"product_name", "商品名称"}, "category": {"category", "品类"},
    "price": {"price", "售价"}, "cost": {"cost", "成本"}, "department": {"department", "部门"},
    "project": {"project", "项目"}, "cost_category": {"cost_category", "费用类型"},
    "is_approved": {"is_approved", "是否批准"}, "year": {"year", "年"}, "month": {"month", "月"},
    "budget_amount": {"budget_amount", "预算金额"},
}


def key(value):
    return str(value).strip().lower().replace(" ", "_").replace("-", "_")


COLUMN_LOOKUP = {key(alias): canonical for canonical, aliases in COLUMN_ALIASES.items() for alias in aliases}


def logical_table(sheet_name):
    normalized = key(sheet_name)
    for canonical, aliases in TABLE_ALIASES.items():
        if normalized in {key(x) for x in aliases}:
            return canonical
    return None


def normalize_frame(frame):
    renamed = {column: COLUMN_LOOKUP.get(key(column), key(column)) for column in frame.columns}
    return frame.rename(columns=renamed).dropna(how="all")


def load_input(input_path):
    source = Path(input_path)
    files = sorted(source.glob("*.xlsx")) if source.is_dir() else [source]
    files = [file for file in files if not file.name.startswith("~$")]
    if not files:
        raise ValueError("输入路径中没有可读取的 Excel 文件。")
    collected = {}
    sources = []
    for file in files:
        for sheet_name, frame in pd.read_excel(file, sheet_name=None).items():
            table = logical_table(sheet_name)
            if not table:
                continue
            normalized = normalize_frame(frame)
            normalized["_source_file"] = file.name
            normalized["_source_sheet"] = str(sheet_name)
            collected.setdefault(table, []).append(normalized)
            sources.append({"file": file.name, "sheet": str(sheet_name), "table": table, "rows": len(normalized)})
    tables = {name: pd.concat(frames, ignore_index=True) for name, frames in collected.items()}
    if "ad_performance" not in tables:
        raise ValueError("未识别到广告表现表；支持工作表名：ad_performance、广告表现、广告数据、投放数据。")
    return tables, sources


def require_columns(frame, required, label):
    missing = required - set(frame.columns)
    if missing:
        raise ValueError(f"{label}缺少字段：{', '.join(sorted(missing))}")


def to_numeric(frame, columns):
    for column in columns & set(frame.columns):
        frame[column] = pd.to_numeric(frame[column], errors="coerce").fillna(0)


def prepare_tables(tables):
    ad = tables["ad_performance"]
    require_columns(ad, {"date", "spend", "impressions", "clicks", "conversions", "attributed_revenue"}, "广告表现表")
    ad["date"] = pd.to_datetime(ad["date"], errors="coerce")
    ad.dropna(subset=["date"], inplace=True)
    to_numeric(ad, {"spend", "impressions", "clicks", "conversions", "attributed_revenue", "sessions"})
    if "campaign_name" not in ad.columns:
        ad["campaign_name"] = ad["campaign_id"].astype(str) if "campaign_id" in ad.columns else "未命名广告系列"
    for name, date_column in {"orders": "order_date", "users": "register_date", "expenses": "date"}.items():
        if name in tables and date_column in tables[name].columns:
            tables[name][date_column] = pd.to_datetime(tables[name][date_column], errors="coerce")
    if "orders" in tables:
        to_numeric(tables["orders"], {"quantity", "amount"})
    if "products" in tables:
        to_numeric(tables["products"], {"price"})
        if "cost" in tables["products"].columns:
            tables["products"]["cost"] = pd.to_numeric(tables["products"]["cost"], errors="coerce")
    if "expenses" in tables:
        to_numeric(tables["expenses"], {"amount", "is_approved"})
    if "budgets" in tables:
        to_numeric(tables["budgets"], {"year", "month", "budget_amount"})
    return tables


def split_period(ad):
    first = ad["date"].min().normalize()
    last = ad["date"].max().normalize()
    half_days = ((last - first).days + 1) // 2
    if half_days < 1:
        raise ValueError("至少需要两个有效日期以生成可比周期。")
    current_end = last
    current_start = current_end - pd.Timedelta(days=half_days - 1)
    prior_end = current_start - pd.Timedelta(days=1)
    prior_start = prior_end - pd.Timedelta(days=half_days - 1)
    prior = date_slice(ad, "date", prior_start, prior_end)
    current = date_slice(ad, "date", current_start, current_end)
    return prior, current, prior_start, prior_end, current_start, current_end


def safe_div(numerator, denominator):
    return float(numerator / denominator) if denominator else 0.0


def period_metrics(frame):
    spend = float(frame["spend"].sum()); impressions = float(frame["impressions"].sum())
    clicks = float(frame["clicks"].sum()); conversions = float(frame["conversions"].sum())
    revenue = float(frame["attributed_revenue"].sum())
    return {"spend": spend, "impressions": impressions, "clicks": clicks, "conversions": conversions, "attributed_revenue": revenue,
            "ctr": safe_div(clicks, impressions), "cpc": safe_div(spend, clicks), "cpm": safe_div(spend * 1000, impressions),
            "cvr": safe_div(conversions, clicks), "cpa": safe_div(spend, conversions), "roas": safe_div(revenue, spend)}


def pct_change(current, previous):
    return None if previous in (None, 0) else (current - previous) / previous


def display_pct_change(current, previous):
    change = pct_change(current, previous)
    return "缺少可比基准" if change is None else f"{change:+.1%}"


def direction(change):
    if change is None: return "无可比基准"
    if abs(change) < 1e-12: return "持平"
    return "上升" if change > 0 else "下降"


def metric_card(metric_id, name, current, previous, formatter, meaning, attribution="仅关联", point_change=False):
    change = None if previous is None else current - previous
    rate = pct_change(current, previous)
    display_change = "缺少可比基准" if previous is None else (f"{change * 100:+.2f} 个百分点" if point_change else (f"{change:+,.2f}｜{rate:+.1%}" if rate is not None else f"{change:+,.2f}"))
    return MetricCard(id=metric_id, name=name, value=float(current), display_value=formatter(current), benchmark_label="上一等长周期",
                      benchmark_value=None if previous is None else float(previous), display_benchmark="无" if previous is None else formatter(previous),
                      change_value=None if change is None else float(change), change_rate=None if rate is None else float(rate),
                      display_change=display_change, direction=direction(change), business_meaning=meaning, attribution=attribution)


def date_slice(frame, column, start, end):
    if frame is None or column not in frame.columns:
        return pd.DataFrame()
    return frame[(frame[column] >= start) & (frame[column] < end + pd.Timedelta(days=1))].copy()


def completed_and_cancelled(orders):
    if "order_status" not in orders.columns:
        return orders.copy(), orders.iloc[0:0].copy()
    status = orders["order_status"].astype(str).str.strip().str.lower()
    completed = orders[status.isin({"已完成", "完成", "completed", "paid"})]
    cancelled = orders[status.isin({"已取消", "取消", "cancelled", "canceled"})]
    return completed, cancelled


def approved_expenses(tables, start, end):
    expenses = date_slice(tables.get("expenses"), "date", start, end)
    if not expenses.empty and "is_approved" in expenses.columns:
        expenses = expenses[pd.to_numeric(expenses["is_approved"], errors="coerce").fillna(0) == 1]
    return expenses


def prorated_budget(budgets, start, end):
    columns = ["department", "budget"]
    if budgets is None or not {"year", "month", "department", "budget_amount"} <= set(budgets.columns):
        return pd.DataFrame(columns=columns)
    rows = []
    for row in budgets.itertuples():
        year, month = int(row.year), int(row.month)
        month_start = pd.Timestamp(year=year, month=month, day=1)
        month_end = pd.Timestamp(year=year, month=month, day=calendar.monthrange(year, month)[1])
        overlap_start, overlap_end = max(start, month_start), min(end, month_end)
        if overlap_start > overlap_end:
            continue
        overlap_days = (overlap_end - overlap_start).days + 1
        allocated = float(row.budget_amount) * overlap_days / month_end.day
        rows.append({"department": str(row.department), "budget": allocated})
    if not rows:
        return pd.DataFrame(columns=columns)
    return pd.DataFrame(rows).groupby("department", as_index=False)["budget"].sum()


def downstream_metrics(tables, start, end):
    orders = date_slice(tables.get("orders"), "order_date", start, end)
    result = {"orders": 0, "order_revenue": 0, "aov": 0, "unit_price": 0, "completion_rate": 0, "cancel_rate": 0,
              "users": 0, "new_users": 0, "repeat_rate": 0, "customer_value": 0, "theoretical_margin": 0, "margin_cost_coverage": 0,
              "expense": 0, "budget": 0, "budget_utilization": 0, "over_budget": 0}
    if not orders.empty and {"order_id", "amount", "quantity"} <= set(orders.columns):
        completed, cancelled = completed_and_cancelled(orders)
        result.update(orders=float(orders["order_id"].nunique()), order_revenue=float(completed["amount"].sum()),
                      aov=safe_div(completed["amount"].sum(), completed["order_id"].nunique()), unit_price=safe_div(completed["amount"].sum(), completed["quantity"].sum()),
                      completion_rate=safe_div(completed["order_id"].nunique(), orders["order_id"].nunique()), cancel_rate=safe_div(cancelled["order_id"].nunique(), orders["order_id"].nunique()))
        if "user_id" in completed.columns:
            counts = completed.groupby("user_id")["order_id"].nunique()
            result["users"] = float(counts.size); result["repeat_rate"] = safe_div((counts >= 2).sum(), counts.size)
            result["customer_value"] = safe_div(completed["amount"].sum(), counts.size)
            users = tables.get("users")
            if users is not None and {"user_id", "new_customer"} <= set(users.columns):
                result["new_users"] = float(users[users["user_id"].isin(counts.index) & (pd.to_numeric(users["new_customer"], errors="coerce") == 1)]["user_id"].nunique())
        products = tables.get("products")
        if products is not None and {"product_id", "cost"} <= set(products.columns) and "product_id" in completed.columns:
            joined = completed.merge(products[["product_id", "cost"]], on="product_id", how="left")
            known = joined["cost"].notna()
            result["theoretical_margin"] = float((joined.loc[known, "amount"] - joined.loc[known, "quantity"] * joined.loc[known, "cost"]).sum())
            result["margin_cost_coverage"] = safe_div(joined.loc[known, "amount"].sum(), joined["amount"].sum())
    expenses = approved_expenses(tables, start, end)
    if not expenses.empty and "amount" in expenses.columns:
        result["expense"] = float(expenses["amount"].sum())
    budget = prorated_budget(tables.get("budgets"), start, end)
    if not budget.empty:
        result["budget"] = float(budget["budget"].sum())
        result["budget_utilization"] = safe_div(result["expense"], result["budget"])
        result["over_budget"] = max(result["expense"] - result["budget"], 0)
    return result, orders


def build_subsets(tables, prior, current, starts):
    prior_start, prior_end, current_start, current_end = starts
    p_ad, c_ad = period_metrics(prior), period_metrics(current)
    p_down, _ = downstream_metrics(tables, prior_start, prior_end)
    c_down, current_orders = downstream_metrics(tables, current_start, current_end)
    weekly = current.assign(week=current["date"].dt.to_period("W").apply(lambda x: x.start_time.strftime("%m-%d"))).groupby("week", as_index=False).agg(spend=("spend", "sum"), revenue=("attributed_revenue", "sum"), conversions=("conversions", "sum"))
    weekly["roas"] = weekly.apply(lambda row: safe_div(row["revenue"], row["spend"]), axis=1)
    campaign = current.groupby("campaign_name", as_index=False).agg(spend=("spend", "sum"), revenue=("attributed_revenue", "sum"), conversions=("conversions", "sum"), impressions=("impressions", "sum"), clicks=("clicks", "sum"))
    campaign["roas"] = campaign.apply(lambda row: safe_div(row["revenue"], row["spend"]), axis=1)
    campaign["ctr"] = campaign.apply(lambda row: safe_div(row["clicks"], row["impressions"]), axis=1)
    campaign["cpa"] = campaign.apply(lambda row: safe_div(row["spend"], row["conversions"]), axis=1)
    funnel = pd.DataFrame({"stage": ["曝光", "点击", "归因转化"], "value": [c_ad["impressions"], c_ad["clicks"], c_ad["conversions"]]})
    category = pd.DataFrame()
    if not current_orders.empty and "products" in tables and {"product_id", "category", "cost"} <= set(tables["products"].columns):
        completed, _ = completed_and_cancelled(current_orders)
        joined = completed.merge(tables["products"][["product_id", "category", "cost"]], on="product_id", how="left")
        joined["theoretical_margin"] = (joined["amount"] - joined["quantity"] * joined["cost"]).where(joined["cost"].notna())
        joined["cost_covered_revenue"] = joined["amount"].where(joined["cost"].notna(), 0)
        category = joined.groupby("category", as_index=False).agg(revenue=("amount", "sum"), quantity=("quantity", "sum"), theoretical_margin=("theoretical_margin", "sum"), cost_covered_revenue=("cost_covered_revenue", "sum")).sort_values("revenue", ascending=False)
        category["cost_coverage"] = category.apply(lambda row: safe_div(row["cost_covered_revenue"], row["revenue"]), axis=1)
        category.drop(columns="cost_covered_revenue", inplace=True)
    budget = pd.DataFrame()
    expenses = approved_expenses(tables, current_start, current_end)
    if "budgets" in tables:
        b = prorated_budget(tables["budgets"], current_start, current_end)
        if not b.empty:
            used = expenses.groupby("department", as_index=False)["amount"].sum().rename(columns={"amount": "used"}) if not expenses.empty and {"department", "amount"} <= set(expenses.columns) else pd.DataFrame(columns=["department", "used"])
            budget = b.merge(used, on="department", how="left").fillna({"used": 0})
            budget["remaining"] = (budget["budget"] - budget["used"]).clip(lower=0)
            budget["over_budget"] = (budget["used"] - budget["budget"]).clip(lower=0)
    registration = pd.DataFrame()
    users = tables.get("users")
    if users is not None and not current_orders.empty and {"user_id", "register_channel"} <= set(users.columns) and {"user_id", "attributed_channel"} <= set(current_orders.columns):
        order_columns = ["user_id", "attributed_channel"] + (["order_id"] if "order_id" in current_orders.columns else [])
        joined = current_orders[order_columns].merge(users[["user_id", "register_channel"]], on="user_id", how="inner")
        joined = joined.dropna(subset=["register_channel", "attributed_channel"])
        joined["is_same_channel"] = joined["register_channel"].astype(str).str.strip() == joined["attributed_channel"].astype(str).str.strip()
        registration = joined.groupby(["register_channel", "attributed_channel"], as_index=False).agg(records=("is_same_channel", "size"), matched_records=("is_same_channel", "sum"))
    order_status = pd.DataFrame()
    if not current_orders.empty and "order_id" in current_orders.columns:
        if "order_status" in current_orders.columns:
            order_status = current_orders.assign(order_status=current_orders["order_status"].fillna("未标记").astype(str)).groupby("order_status", as_index=False)["order_id"].nunique().rename(columns={"order_id": "orders"}).sort_values("orders", ascending=False)
        else:
            order_status = pd.DataFrame({"order_status": ["全部订单"], "orders": [current_orders["order_id"].nunique()]})
    return p_ad, c_ad, p_down, c_down, {"weekly": weekly, "campaign": campaign, "funnel": funnel, "category": category, "budget": budget, "registration_channel": registration, "order_status": order_status}


def write_database(path, tables, sources, p_ad, c_ad, p_down, c_down, subsets):
    with sqlite3.connect(path) as connection:
        for name, frame in tables.items():
            stored = frame.copy()
            for column in stored.select_dtypes(include=["datetime64[ns]"]).columns:
                stored[column] = stored[column].dt.strftime("%Y-%m-%d %H:%M:%S")
            stored.to_sql(f"raw_{name}", connection, if_exists="replace", index=False)
        pd.DataFrame(sources).to_sql("source_registry", connection, if_exists="replace", index=False)
        rows = []
        for period, ad_metrics, downstream in [("prior", p_ad, p_down), ("current", c_ad, c_down)]:
            rows.extend({"period": period, "metric": metric, "value": value} for metric, value in {**ad_metrics, **downstream}.items())
        pd.DataFrame(rows).to_sql("derived_period_metrics", connection, if_exists="replace", index=False)
        for name, frame in subsets.items():
            if len(frame.columns):
                frame.to_sql(f"derived_{name}", connection, if_exists="replace", index=False)


def audit_capabilities(tables):
    ad = set(tables["ad_performance"].columns); users = set(tables.get("users", pd.DataFrame()).columns); orders = set(tables.get("orders", pd.DataFrame()).columns)
    checks = [
        ("广告曝光、点击率、CPC、CPM", {"impressions", "clicks", "spend"}, ad, "无法完整判断广告触达和点击成本效率。"),
        ("广告消耗与ROAS", {"spend", "attributed_revenue"}, ad, "无法建立广告投入与归因收入的回报关系。"),
        ("广告系列、广告组和素材表现", {"campaign_id", "ad_group_id", "creative_id", "spend"}, ad, "无法定位表现差异来自哪个投放层级。"),
        ("广告触达后的转化漏斗", {"impressions", "clicks", "sessions", "conversions"}, ad, "缺失阶段会限制对落地页和站内承接的判断。"),
        ("多渠道归因", {"channel", "touchpoint_time", "conversion_id", "user_id", "attribution_model"}, ad, "无法重建触点顺序或复核多渠道归因模型。"),
        ("注册渠道是否等同于广告获客渠道", {"user_id", "register_channel"}, users, "注册渠道只能与订单归因渠道对照，不能未经定义直接视为广告获客渠道。"),
    ]
    results = []
    for capability, required, available, impact in checks:
        present = required & available
        status = "可分析" if required <= available else ("部分可分析" if present else "不可分析")
        missing = sorted(required - available)
        if capability.startswith("注册渠道") and not {"user_id", "attributed_channel"} <= orders:
            status = "部分可分析" if present else "不可分析"; missing += sorted({"orders.user_id", "orders.attributed_channel"} - {f"orders.{x}" for x in orders})
        results.append(CapabilityAudit(capability=capability, status=status, missing_fields=sorted(set(missing)), impact=impact))
    return results


def build_cards(p_ad, c_ad, p_down, c_down):
    cards = [
        metric_card("spend", "广告消耗", c_ad["spend"], p_ad["spend"], lambda x: f"¥{x:,.0f}", "衡量投放规模；需与ROAS和CPA共同判断扩量质量。"),
        metric_card("roas", "广告支出回报 ROAS", c_ad["roas"], p_ad["roas"], lambda x: f"{x:.2f}x", "衡量每一元广告消耗带来的归因收入。", "已归因"),
        metric_card("ctr", "点击率 CTR", c_ad["ctr"], p_ad["ctr"], lambda x: f"{x:.2%}", "衡量素材与受众产生点击的效率；不代表成交质量。", point_change=True),
        metric_card("cpa", "单次转化成本 CPA", c_ad["cpa"], p_ad["cpa"], lambda x: f"¥{x:,.2f}", "衡量获得一次广告归因转化的成本。", "已归因"),
    ]
    if c_down["orders"]:
        cards.append(metric_card("order_revenue", "完成订单成交额", c_down["order_revenue"], p_down["order_revenue"], lambda x: f"¥{x:,.0f}", "连接广告归因收入与实际完成订单规模，用于发现口径差异。", "仅关联"))
        cards.append(metric_card("completion_rate", "订单完成率", c_down["completion_rate"], p_down["completion_rate"], lambda x: f"{x:.1%}", "反映下单后的履约质量；完成率下降会削弱广告带来的实际价值。", "仅关联", True))
    else:
        cards += [metric_card("cpc", "单次点击成本 CPC", c_ad["cpc"], p_ad["cpc"], lambda x: f"¥{x:,.2f}", "衡量获取一次点击机会的成本。"), metric_card("cpm", "千次曝光成本 CPM", c_ad["cpm"], p_ad["cpm"], lambda x: f"¥{x:,.2f}", "衡量媒体触达成本。")]
    return cards[:6]


def build_conclusions(p_ad, c_ad, p_down, c_down, subsets, cards):
    available_ids = {card.id for card in cards}
    present_ids = lambda *ids: [metric_id for metric_id in ids if metric_id in available_ids]
    conclusions = [Conclusion(id="C01", subtitle="投放规模与回报效率必须联合判断",
        finding=f"本期广告消耗 ¥{c_ad['spend']:,.0f}，较上一等长周期 {display_pct_change(c_ad['spend'], p_ad['spend'])}；ROAS 为 {c_ad['roas']:.2f}x，变化 {display_pct_change(c_ad['roas'], p_ad['roas'])}，CPA 为 ¥{c_ad['cpa']:,.2f}。",
        importance="规模增长只有在回报和获客成本可接受时才构成有效扩量。", metric_ids=present_ids("spend", "roas", "cpa"), confidence="高",
        diagnoses=[Diagnosis(direction="预算结构变化", explanation="消耗可能向不同回报水平的广告系列迁移。", support="数据支持", validation_need="复核系列消耗增量、ROAS和CPA。"), Diagnosis(direction="点击后承接变化", explanation="转化率变化可能放大或抵消点击成本变化。", support="部分支持", validation_need="补齐会话、加购、结账等连续漏斗事件。")], limitations=["归因收入受源数据中的归因模型与窗口约束。"]),
        Conclusion(id="C02", subtitle="点击效率不能替代对转化质量的判断",
        finding=f"本期CTR为 {c_ad['ctr']:.2%}、CPC为 ¥{c_ad['cpc']:.2f}、点击转化率为 {c_ad['cvr']:.2%}；从曝光到归因转化的总体转化率为 {safe_div(c_ad['conversions'], c_ad['impressions']):.3%}。",
        importance="点击端改善若没有传导到转化端，可能只是获得了更多低意向流量。", metric_ids=present_ids("ctr", "cpa"), confidence="高",
        diagnoses=[Diagnosis(direction="素材与受众匹配", explanation="CTR和CPC变化可能来自素材吸引力或竞价环境。", support="数据支持", validation_need="下钻素材、广告组的曝光、点击与成本。"), Diagnosis(direction="站内转化承接", explanation="点击后的流量质量或页面承接可能改变最终转化。", support="部分支持", validation_need="补充会话、跳出、加购与结账数据。")], limitations=["缺少连续站内事件时，不能把转化变化直接归因于落地页。"])]
    if not subsets["campaign"].empty:
        top = subsets["campaign"].sort_values("roas", ascending=False).iloc[0]; bottom = subsets["campaign"].sort_values("roas").iloc[0]
        conclusions.append(Conclusion(id="C03", subtitle="广告系列之间的规模与效率分化需要优先复核",
            finding=f"本期最高ROAS系列为“{top['campaign_name']}”({top['roas']:.2f}x，消耗 ¥{top['spend']:,.0f})；最低为“{bottom['campaign_name']}”({bottom['roas']:.2f}x，消耗 ¥{bottom['spend']:,.0f})。",
            importance="系列均值会掩盖预算集中方向，复核应同时看消耗规模、回报和转化量。", metric_ids=present_ids("spend", "roas"), confidence="高",
            diagnoses=[Diagnosis(direction="预算分配", explanation="预算集中度可能推动整体ROAS变化。", support="数据支持", validation_need="比较系列在前后周期的消耗贡献变化。"), Diagnosis(direction="受众或素材差异", explanation="系列表现差异可能来自其下广告组与素材组合。", support="部分支持", validation_need="继续下钻广告组和素材表现。")], limitations=["系列表现是归因结果，不自动证明调整预算会产生同等边际回报。"]))
    if c_down["orders"]:
        conclusions.append(Conclusion(id="C04", subtitle="广告归因结果需要与实际订单价值交叉核对",
            finding=f"本期完成订单成交额为 ¥{c_down['order_revenue']:,.0f}，订单完成率 {c_down['completion_rate']:.1%}、取消率 {c_down['cancel_rate']:.1%}、客单价 ¥{c_down['aov']:,.0f}；在商品成本覆盖 {c_down['margin_cost_coverage']:.1%} 的成交额范围内，理论毛利为 ¥{c_down['theoretical_margin']:,.0f}。",
            importance="广告ROAS只描述归因收入，履约、客单价和毛利决定业务最终承接价值。", metric_ids=present_ids("order_revenue", "completion_rate", "roas"), confidence="中",
            diagnoses=[Diagnosis(direction="订单履约", explanation="取消或未完成订单会使广告归因收入高于可实现成交价值。", support="数据支持", validation_need="核对广告转化与订单状态的一一对应关系。"), Diagnosis(direction="商品结构", explanation="不同品类的客单价和理论毛利结构可能造成收入与利润方向不一致。", support="部分支持", validation_need="比较品类收入、销量、成本覆盖率和理论毛利贡献。")], limitations=["理论毛利只计算已匹配商品成本的完成订单，不含履约、退款、税费和广告费用。"]))
    registration = subsets["registration_channel"]
    if not registration.empty:
        total = float(registration["records"].sum())
        matched = float(registration["matched_records"].sum())
        match_rate = safe_div(matched, total)
        conclusions.append(Conclusion(id="C05", subtitle="注册渠道不能直接替代广告获客渠道",
            finding=f"本期有 {total:,.0f} 条订单记录可同时核对注册渠道与订单归因渠道，其中名称一致 {matched:,.0f} 条，占 {match_rate:.1%}；其余 {total - matched:,.0f} 条存在跨渠道或口径差异。",
            importance="注册渠道描述用户注册来源，订单归因渠道描述本次成交归属；即使名称一致也不能证明两种获客口径等同。", metric_ids=present_ids("order_revenue", "roas"), confidence="高",
            diagnoses=[Diagnosis(direction="跨渠道转化", explanation="用户可能通过一个渠道注册，在后续由另一个广告渠道促成订单。", support="数据支持" if match_rate < 1 else "部分支持", validation_need="按用户和时间顺序核对注册、广告触点与成交。"), Diagnosis(direction="字段定义差异", explanation="两个渠道字段可能采用不同归类规则或归因窗口。", support="部分支持", validation_need="确认注册来源定义、订单归因模型和窗口。")], limitations=["当前只比较渠道名称和用户关联结果，未重建完整多触点路径。"]))
    return conclusions


def build_charts(c_ad, subsets, current_start, current_end):
    weekly = subsets["weekly"].reset_index(drop=True); campaign = subsets["campaign"].sort_values("spend", ascending=False).head(8).reset_index(drop=True)
    top_spend = int(weekly["spend"].idxmax())
    charts = [ChartSpec(id="CH01", chart_type="dual_axis", title="周度消耗与ROAS的同步关系", subtitle="判断扩量是否同步保持回报效率", unit="左轴：人民币元；右轴：倍", labels=weekly["week"].tolist(),
        series={"广告消耗": weekly["spend"].round(2).tolist(), "ROAS": weekly["roas"].round(2).tolist()}, annotations=[Annotation(index=top_spend, label="消耗峰值")],
        takeaway="消耗峰值是否伴随ROAS稳定或改善，是判断扩量质量的第一层信号。", source_note=f"{current_start:%Y-%m-%d} 至 {current_end:%Y-%m-%d}；来源：derived_weekly",
        table_columns=["周", "消耗", "归因收入", "ROAS"], table_rows=[[r.week, round(r.spend, 2), round(r.revenue, 2), round(r.roas, 2)] for r in weekly.itertuples()]),
        ChartSpec(id="CH02", chart_type="scatter", title="广告系列规模—效率矩阵", subtitle="横轴消耗、纵轴ROAS，识别高规模低回报对象", unit="消耗：人民币元；ROAS：倍", labels=campaign["campaign_name"].astype(str).tolist(),
        series={"广告消耗": campaign["spend"].round(2).tolist(), "ROAS": campaign["roas"].round(2).tolist()}, annotations=[], takeaway="右下区域的高消耗低ROAS系列应优先进入人工复核，而不是直接暂停。", source_note=f"{current_start:%Y-%m-%d} 至 {current_end:%Y-%m-%d}；来源：derived_campaign",
        table_columns=["广告系列", "消耗", "转化", "ROAS", "CPA"], table_rows=[[r.campaign_name, round(r.spend, 2), round(r.conversions, 0), round(r.roas, 2), round(r.cpa, 2)] for r in campaign.itertuples()]),
        ChartSpec(id="CH03", chart_type="funnel", title="广告触达至归因转化漏斗", subtitle="只展示源数据具备的连续阶段，缺失站内事件不补造", unit="次数", labels=subsets["funnel"]["stage"].tolist(), series={"阶段量": subsets["funnel"]["value"].round(0).tolist()}, annotations=[Annotation(index=1, label=f"CTR {c_ad['ctr']:.2%}")],
        takeaway=f"曝光至点击转化率为 {c_ad['ctr']:.2%}，点击至归因转化率为 {c_ad['cvr']:.2%}；两段需要分别诊断。", source_note=f"{current_start:%Y-%m-%d} 至 {current_end:%Y-%m-%d}；来源：derived_funnel",
        table_columns=["阶段", "数量", "阶段说明"], table_rows=[["曝光", c_ad["impressions"], "广告触达"], ["点击", c_ad["clicks"], f"CTR {c_ad['ctr']:.2%}"], ["归因转化", c_ad["conversions"], f"点击转化率 {c_ad['cvr']:.2%}"]]),
        ChartSpec(id="CH04", chart_type="bar", title="广告系列ROAS排名", subtitle="排名仅用于确定复核顺序，需结合消耗与转化规模", unit="倍", labels=campaign.sort_values("roas", ascending=False)["campaign_name"].astype(str).tolist(),
        series={"ROAS": campaign.sort_values("roas", ascending=False)["roas"].round(2).tolist()}, annotations=[Annotation(index=0, label="最高回报")], takeaway="高ROAS但规模很小的系列不应被直接解释为可无条件扩量。", source_note=f"{current_start:%Y-%m-%d} 至 {current_end:%Y-%m-%d}；来源：derived_campaign",
        table_columns=["广告系列", "ROAS", "消耗"], table_rows=[[r.campaign_name, round(r.roas, 2), round(r.spend, 2)] for r in campaign.sort_values("roas", ascending=False).itertuples()])]
    if not subsets["category"].empty and len(charts) < 6:
        category = subsets["category"].head(8).reset_index(drop=True)
        charts.append(ChartSpec(id="CH05", chart_type="bar", title="品类成交额与理论毛利贡献", subtitle="用成交额排序，并在右侧表格核对销量、成本覆盖与理论毛利", unit="人民币元", labels=category["category"].astype(str).tolist(), series={"成交额": category["revenue"].round(2).tolist()}, annotations=[Annotation(index=0, label="成交额贡献最高")], takeaway="成交额领先不代表毛利贡献同样领先；成本覆盖不足时不应外推完整毛利。", source_note="来源：orders × products；理论毛利仅计算已匹配成本的订单，未扣除履约、税费和广告费用", table_columns=["品类", "成交额", "销量", "成本覆盖", "理论毛利"], table_rows=[[r.category, round(r.revenue, 2), round(r.quantity, 0), f"{r.cost_coverage:.1%}", round(r.theoretical_margin, 2)] for r in category.itertuples()]))
    elif not subsets["order_status"].empty and len(charts) < 6:
        status = subsets["order_status"].reset_index(drop=True)
        charts.append(ChartSpec(id="CH05", chart_type="bar", title="订单状态分布揭示广告转化后的履约质量", subtitle="完成、取消与其他状态需要与广告归因转化分开核对", unit="订单数", labels=status["order_status"].astype(str).tolist(), series={"订单数": status["orders"].round(0).tolist()}, annotations=[Annotation(index=0, label="订单量最高状态")], takeaway="广告平台转化并不等同于最终完成订单，状态结构决定可实现业务价值。", source_note="来源：orders；订单状态定义以源数据为准", table_columns=["订单状态", "订单数"], table_rows=[[r.order_status, round(r.orders, 0)] for r in status.itertuples()]))
    if not subsets["registration_channel"].empty and len(charts) < 6:
        registration = subsets["registration_channel"]
        matrix = registration.pivot_table(index="register_channel", columns="attributed_channel", values="records", aggfunc="sum", fill_value=0).sort_index()
        labels = matrix.index.astype(str).tolist()
        summary_rows = []
        for register_channel, group in registration.groupby("register_channel"):
            leading = group.sort_values("records", ascending=False).iloc[0]
            total = float(group["records"].sum()); matched = float(group["matched_records"].sum())
            summary_rows.append([str(register_channel), str(leading["attributed_channel"]), round(total, 0), f"{safe_div(matched, total):.1%}"])
        summary_rows.sort(key=lambda row: labels.index(row[0]))
        charts.append(ChartSpec(id="CH06", chart_type="heatmap", title="注册渠道与订单归因渠道并非同一口径", subtitle="交叉矩阵用于识别跨渠道成交和字段定义差异", unit="可核对订单记录", labels=labels, series={str(column): matrix[column].astype(float).tolist() for column in matrix.columns}, annotations=[], takeaway=f"可核对记录中仅 {safe_div(registration['matched_records'].sum(), registration['records'].sum()):.1%} 的注册渠道与订单归因渠道名称一致，不能直接互相替代。", source_note="来源：users × orders；仅比较渠道名称，未重建完整多触点路径", table_columns=["注册渠道", "主要订单归因渠道", "可核对记录", "同名占比"], table_rows=summary_rows))
    elif not subsets["budget"].empty and len(charts) < 6:
        budget = subsets["budget"].reset_index(drop=True)
        charts.append(ChartSpec(id="CH06", chart_type="stacked_bar", title="部门预算使用与剩余额度", subtitle="按报告实际覆盖天数折算月度预算，再核对已批准费用", unit="人民币元", labels=budget["department"].astype(str).tolist(), series={"已使用": budget["used"].round(2).tolist(), "剩余额度": budget["remaining"].round(2).tolist()}, annotations=[], takeaway="跨月报告使用按日折算预算，避免用部分期间费用直接比较整月预算。", source_note="来源：已批准 expenses × budgets；月度预算按报告覆盖日历天数折算，未提供预算的部门不纳入", table_columns=["部门", "折算预算", "已批准费用", "剩余", "超预算"], table_rows=[[r.department, round(r.budget, 2), round(r.used, 2), round(r.remaining, 2), round(r.over_budget, 2)] for r in budget.itertuples()]))
    return ChartsOutput(charts=charts).charts


def build_sections(p_ad, c_ad, p_down, c_down, subsets, conclusions, charts):
    conclusion_ids = {conclusion.id for conclusion in conclusions}
    chart_ids = {chart.id for chart in charts}
    sections = []

    def add(section_id, sequence, theme, business_question, conclusion_id, key_data, requested_charts, chart_explanation, layers_or_cases, boundaries):
        if conclusion_id not in conclusion_ids:
            return
        available_charts = [chart_id for chart_id in requested_charts if chart_id in chart_ids]
        if not available_charts:
            raise ValueError(f"结论 {conclusion_id} 缺少可用于详细分析的图表。")
        sections.append(ReportSection(id=section_id, sequence=sequence, theme=theme, business_question=business_question,
            conclusion_id=conclusion_id, key_data=key_data, chart_ids=available_charts, chart_explanation=chart_explanation,
            layers_or_cases=layers_or_cases, boundaries=boundaries))

    add("S01", 1, "投放规模与回报", "本期扩量是否带来了相匹配的广告回报？", "C01",
        [f"广告消耗 ¥{c_ad['spend']:,.0f}，较上一周期 {display_pct_change(c_ad['spend'], p_ad['spend'])}", f"ROAS {c_ad['roas']:.2f}x，较上一周期 {display_pct_change(c_ad['roas'], p_ad['roas'])}", f"CPA ¥{c_ad['cpa']:,.2f}"],
        ["CH01"], "比较周度消耗与ROAS是否同步变化，并定位扩量后回报效率出现分化的时间段。",
        ["按广告系列复核消耗增量与ROAS变化", "区分预算增长与转化效率变化对整体结果的贡献"],
        ["归因收入受归因模型和窗口约束", "趋势同步只能说明关联，不证明预算变化直接导致收入变化"])

    add("S02", 2, "点击与转化效率", "当前效率问题主要发生在广告点击前，还是点击后的转化环节？", "C02",
        [f"CTR {c_ad['ctr']:.2%}", f"CPC ¥{c_ad['cpc']:,.2f}", f"点击转化率 {c_ad['cvr']:.2%}"],
        ["CH03"], "将曝光到点击、点击到归因转化拆开观察，避免使用单一CTR或CPC评价广告质量。",
        ["素材与受众匹配影响CTR和CPC", "流量意图与落地页承接影响点击后的CVR"],
        ["缺少会话、加购、结账等事件时，站内漏斗只能部分解释", "不能将转化下降直接归因于落地页"])

    campaign = subsets["campaign"]
    if not campaign.empty:
        top = campaign.sort_values("roas", ascending=False).iloc[0]
        bottom = campaign.sort_values("roas", ascending=True).iloc[0]
        add("S03", 3, "投放层级表现", "哪些广告系列正在拉动或拖累整体投放结果？", "C03",
            [f"最高ROAS：{top['campaign_name']} {top['roas']:.2f}x", f"最低ROAS：{bottom['campaign_name']} {bottom['roas']:.2f}x", f"最高消耗系列占本期消耗 {safe_div(campaign['spend'].max(), campaign['spend'].sum()):.1%}"],
            ["CH02", "CH04"], "先用规模—效率矩阵识别高消耗低回报对象，再用ROAS排名确定人工复核顺序。",
            [f"高回报案例：{top['campaign_name']}，消耗 ¥{top['spend']:,.0f}", f"低回报案例：{bottom['campaign_name']}，消耗 ¥{bottom['spend']:,.0f}", "继续下钻广告组、素材、受众和版位"],
            ["历史ROAS不代表未来边际ROAS", "不得仅凭排名直接增加预算或暂停系列"])

    if c_down["orders"]:
        add("S04", 4, "订单与商品价值", "广告归因转化是否形成了可实现的订单和商品价值？", "C04",
            [f"完成订单成交额 ¥{c_down['order_revenue']:,.0f}", f"订单完成率 {c_down['completion_rate']:.1%}，取消率 {c_down['cancel_rate']:.1%}", f"客单价 ¥{c_down['aov']:,.0f}，理论毛利 ¥{c_down['theoretical_margin']:,.0f}"],
            ["CH05"], "通过订单状态或品类结构核对广告平台归因转化与实际完成订单之间的差异。",
            ["比较不同品类的成交额、销量、成本覆盖和理论毛利", "核对取消及未完成订单对广告收入质量的影响"],
            [f"理论毛利成本覆盖率为 {c_down['margin_cost_coverage']:.1%}", "理论毛利未扣除履约、退款、税费和广告费用"])

    registration = subsets["registration_channel"]
    if not registration.empty:
        total = float(registration["records"].sum()); matched = float(registration["matched_records"].sum())
        add("S05", 5, "归因与渠道口径", "注册渠道能否直接作为广告获客渠道使用？", "C05",
            [f"可核对订单记录 {total:,.0f} 条", f"渠道名称一致 {matched:,.0f} 条", f"注册与订单归因渠道同名率 {safe_div(matched, total):.1%}"],
            ["CH06"], "使用注册渠道×订单归因渠道交叉矩阵识别跨渠道成交和字段定义差异。",
            ["用户可能在一个渠道注册、由另一个广告渠道促成订单", "注册来源定义与订单归因模型可能采用不同窗口"],
            ["名称一致不代表获客口径等同", "当前未重建完整广告触点时间序列"])
    return sections


def write_prompt_bundle(path, period, p_ad, c_ad, p_down, c_down, tables):
    summary = json.dumps({"period": period, "previous": {**p_ad, **p_down}, "current": {**c_ad, **c_down}, "tables": {k: list(v.columns) for k, v in tables.items()}}, ensure_ascii=False, indent=2, default=str)
    insight = INSIGHT_ANALYSIS_PROMPT.format(data_summary=summary, total_spend=f"{c_ad['spend']:,.2f}", total_conversions=f"{c_ad['conversions']:,.0f}", avg_roas=f"{c_ad['roas']:.2f}", avg_cpa=f"{c_ad['cpa']:,.2f}")
    chart = CHART_GENERATION_PROMPT.format(channels="、".join(sorted(tables["ad_performance"].get("channel", pd.Series(dtype=str)).dropna().astype(str).unique())), date_range=period, metrics="、".join(sorted({*p_ad, *p_down})))
    content = "\n\n---\n\n".join(["# 系统提示词\n\n" + SYSTEM_PROMPT, "# 洞察分析任务\n\n" + insight, "# 指标卡任务\n\n" + METRIC_CARD_PROMPT, "# 图表任务\n\n" + chart, "# 报告章节任务\n\n" + REPORT_SECTION_PROMPT, "# 人工审核任务\n\n" + REVIEW_PROMPT])
    path.write_text(content, encoding="utf-8")


def dump_model(model, path):
    Path(path).write_text(model.model_dump_json(indent=2), encoding="utf-8")


def analyze(input_path, output_dir):
    output = Path(output_dir); output.mkdir(parents=True, exist_ok=True)
    tables, sources = load_input(input_path); tables = prepare_tables(tables)
    prior, current, prior_start, prior_end, current_start, current_end = split_period(tables["ad_performance"])
    period_days = (current_end - current_start).days + 1
    period = f"{current_start:%Y-%m-%d} 至 {current_end:%Y-%m-%d}，对比 {prior_start:%Y-%m-%d} 至 {prior_end:%Y-%m-%d}（各 {period_days} 个日历日）"
    p_ad, c_ad, p_down, c_down, subsets = build_subsets(tables, prior, current, (prior_start, prior_end, current_start, current_end))
    write_database(output / "analysis.db", tables, sources, p_ad, c_ad, p_down, c_down, subsets)
    cards = build_cards(p_ad, c_ad, p_down, c_down)
    conclusions = build_conclusions(p_ad, c_ad, p_down, c_down, subsets, cards)
    charts = build_charts(c_ad, subsets, current_start, current_end)
    sections = build_sections(p_ad, c_ad, p_down, c_down, subsets, conclusions, charts)
    capabilities = audit_capabilities(tables)
    questions = [{"id": f"Q{i + 1:02d}", "question": f"{item.capability}当前为{item.status}，是否接受该分析边界并继续？", "reason": item.impact, "missing_fields": item.missing_fields} for i, item in enumerate(capabilities) if item.status != "可分析"]
    prior_coverage = prior["date"].dt.normalize().nunique() / period_days
    current_coverage = current["date"].dt.normalize().nunique() / period_days
    notes = ["指标与子数据集均由代码计算，候选结论引用 analysis.db。", f"前后周期各覆盖 {period_days} 个日历日；广告数据日期覆盖率分别为 {prior_coverage:.1%} 和 {current_coverage:.1%}。", "预算按报告覆盖日历天数折算；费用表存在审批字段时仅统计已批准费用。", "注册渠道与广告获客渠道是两个口径；仅在用户键和渠道定义可核对时做关联分析。"]
    if c_down["margin_cost_coverage"] < 1 and c_down["order_revenue"]:
        notes.append(f"本期商品成本覆盖 {c_down['margin_cost_coverage']:.1%} 的完成订单成交额；理论毛利不得外推到未覆盖部分。")
    if "orders" in tables and "order_status" not in tables["orders"].columns:
        notes.append("订单表缺少状态字段，订单成交额按全部订单计算，完成率和取消率不可解释。")
    review = ReviewPackage(period=period, capabilities=capabilities, metric_cards=cards, conclusions=conclusions, charts=charts, sections=sections, open_questions=questions, notes=notes)
    dump_model(review, output / "review.json")
    (output / "review.md").write_text(review_markdown(review), encoding="utf-8")
    (output / "approval.example.json").write_text(json.dumps({"status": "approved", "approved_conclusion_ids": [c.id for c in conclusions], "resolved_questions": {q["id"]: "接受该分析边界" for q in questions}, "edits": {}}, ensure_ascii=False, indent=2), encoding="utf-8")
    write_prompt_bundle(output / "prompt_bundle.md", period, p_ad, c_ad, p_down, c_down, tables)
    print(output / "review.md")


def review_markdown(review):
    lines = ["# 广告数据分析人工审核包", "", f"分析周期：{review.period}", "", "正式HTML尚未生成。", "", "## 广告数据可分析性审查", ""]
    for item in review.capabilities:
        lines.append(f"- {item.capability}：{item.status}；缺失字段：{'、'.join(item.missing_fields) or '无'}；影响：{item.impact}")
    lines += ["", "## 候选结论", ""]
    for conclusion in review.conclusions:
        lines += [f"### {conclusion.id} · {conclusion.subtitle}", "", conclusion.finding, "", f"业务意义：{conclusion.importance}", "", "可能性诊断："]
        lines += [f"- [{d.support}] {d.direction}：{d.explanation} 验证需要：{d.validation_need}" for d in conclusion.diagnoses]
        lines.append("")
    lines += ["## 详细报告叙事顺序", ""]
    for section in review.sections:
        lines += [f"### {section.sequence:02d} · {section.theme}", "", f"业务问题：{section.business_question}", f"结论引用：{section.conclusion_id}", "关键数据："]
        lines += [f"- {item}" for item in section.key_data]
        lines += ["", f"图表解释：{section.chart_explanation}", "分层或案例："] + [f"- {item}" for item in section.layers_or_cases]
        lines += ["边界说明："] + [f"- {item}" for item in section.boundaries] + [""]
    lines += ["## 指标卡预览", ""] + [f"- {m.name}：{m.display_value}；对比 {m.display_benchmark}；变化 {m.display_change}；{m.business_meaning}；归因边界：{m.attribution}" for m in review.metric_cards]
    if review.open_questions:
        lines += ["", "## 必须确认的问题", ""] + [f"- {q['id']}：{q['question']} 原因：{q['reason']}" for q in review.open_questions]
    lines += ["", "请对每条结论选择：批准、修改、删除、补充分析或降级为注释。"]
    return "\n".join(lines)


def render_story_section(section, conclusion, edit, chart_map):
    title = edit.get("subtitle", conclusion.subtitle)
    finding = edit.get("finding", conclusion.finding)
    key_data = "".join(f'<li>{html.escape(item)}</li>' for item in section.key_data)
    figures = "".join(f'<div class="analysis-row">{render_chart(chart_map[chart_id])}{render_table(chart_map[chart_id])}</div>' for chart_id in section.chart_ids)
    cases = "".join(f'<li>{html.escape(item)}</li>' for item in section.layers_or_cases)
    boundaries = "".join(f'<li>{html.escape(item)}</li>' for item in dict.fromkeys(section.boundaries + conclusion.limitations))
    return f'''<section class="story-section">
    <div class="story-index">{section.sequence:02d} / {html.escape(section.theme)}</div>
    <div class="business-question"><span>业务问题</span><p>{html.escape(section.business_question)}</p></div>
    <h2>{html.escape(title)}</h2>
    <div class="conclusion-callout"><strong>结论</strong><p>{html.escape(finding)}</p></div>
    <div class="key-data"><h3>关键数据</h3><ul>{key_data}</ul></div>
    <div class="story-figures">{figures}</div>
    <div class="story-explanation"><h3>图表解释</h3><p>{html.escape(section.chart_explanation)}</p></div>
    <div class="story-layers"><h3>分层或案例</h3><ul>{cases}</ul></div>
    <div class="story-boundaries"><h3>边界说明</h3><ul>{boundaries}</ul></div>
    </section>'''


def render(workdir, approval_path):
    workdir = Path(workdir)
    review = ReviewPackage.model_validate_json((workdir / "review.json").read_text(encoding="utf-8"))
    approval = Approval.model_validate_json(Path(approval_path).read_text(encoding="utf-8"))
    unresolved = [q["id"] for q in review.open_questions if q["id"] not in approval.resolved_questions]
    if unresolved: raise ValueError(f"仍有未解决问题：{', '.join(unresolved)}")
    candidates = {c.id: c for c in review.conclusions}
    if not approval.approved_conclusion_ids or any(x not in candidates for x in approval.approved_conclusion_ids): raise ValueError("批准结论为空或包含未知标识。")
    conclusions = []; diagnoses = []; notes = list(review.notes); approved_metrics = set(); edits = {}
    for conclusion_id in approval.approved_conclusion_ids:
        conclusion = candidates[conclusion_id]; edit = approval.edits.get(conclusion_id, {})
        edits[conclusion_id] = edit
        conclusions.append(f'<article class="finding"><h3>{html.escape(edit.get("subtitle", conclusion.subtitle))}</h3><p>{html.escape(edit.get("finding", conclusion.finding))}</p></article>')
        approved_metrics.update(conclusion.metric_ids); notes.extend(conclusion.limitations)
        diagnoses.extend(f'<article class="diagnosis"><span>{html.escape(d.support)}</span><h3>{html.escape(d.direction)}</h3><p>{html.escape(d.explanation)}</p></article>' for d in conclusion.diagnoses)
    cards = [f'<article class="kpi"><div class="kpi-top"><span>{html.escape(m.name)}</span><b class="{m.direction}">{html.escape(m.direction)}</b></div><strong>{html.escape(m.display_value)}</strong><div class="compare">对比 {html.escape(m.display_benchmark)}｜{html.escape(m.display_change)}</div><p>{html.escape(m.business_meaning)}</p><small>归因边界：{html.escape(m.attribution)}</small></article>' for m in review.metric_cards if m.id in approved_metrics]
    chart_map = {chart.id: chart for chart in review.charts}
    approved_set = set(approval.approved_conclusion_ids)
    sections = "".join(render_story_section(section, candidates[section.conclusion_id], edits.get(section.conclusion_id, {}), chart_map) for section in review.sections if section.conclusion_id in approved_set)
    lead_title = edits.get(approval.approved_conclusion_ids[0], {}).get("subtitle", candidates[approval.approved_conclusion_ids[0]].subtitle)
    template = (Path(__file__).parent / "report_template.html").read_text(encoding="utf-8")
    values = {"TITLE": f"广告投放分析：{lead_title}", "META": f"{review.period}｜生成时间 {datetime.now().astimezone():%Y-%m-%d %H:%M}", "CONCLUSIONS": "".join(conclusions), "DIAGNOSES": "".join(diagnoses), "KPIS": "".join(cards), "SECTIONS": sections, "NOTES": "".join(f"<li>{html.escape(x)}</li>" for x in dict.fromkeys(notes))}
    for name, value in values.items(): template = template.replace("{{" + name + "}}", value)
    validate_html(template); (workdir / "report.html").write_text(template, encoding="utf-8"); print(workdir / "report.html")


def validate_html(content):
    for required in ["核心结论", "可能性诊断", "主要指标", "业务问题", "关键数据", "图表解释", "分层或案例", "边界说明", "口径与注释"]:
        if required not in content: raise ValueError(f"报告缺少章节：{required}")
    for prohibited in ["执行摘要", "证据图", "仍需回答的问题"]:
        if prohibited in content: raise ValueError(f"报告包含禁止表述：{prohibited}")
    if "{{" in content: raise ValueError("报告包含未替换模板字段。")


def main():
    parser = argparse.ArgumentParser(description="广告数据分析与人工审批报告生成")
    sub = parser.add_subparsers(dest="command", required=True)
    analyze_parser = sub.add_parser("analyze"); analyze_parser.add_argument("--input", required=True); analyze_parser.add_argument("--output", required=True)
    render_parser = sub.add_parser("render"); render_parser.add_argument("--workdir", required=True); render_parser.add_argument("--approval", required=True)
    args = parser.parse_args(); analyze(args.input, args.output) if args.command == "analyze" else render(args.workdir, args.approval)


if __name__ == "__main__":
    main()
