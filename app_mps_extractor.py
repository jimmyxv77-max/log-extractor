# -*- coding: utf-8 -*-
"""
机台执行任务看板与工步追溯系统 (Machine Run Task Board & Step Traceability)
启动方式: python -m streamlit run app_mps_extractor.py
"""

import io
import json
import os
import re
from datetime import date, datetime

import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="机台执行任务看板与工步追溯 / Machine Task & Step Traceability",
    page_icon="🏭",
    layout="wide",
    initial_sidebar_state="expanded",
)

TRACE_STORE_FILE = "step_traceability_records.json"
MASTER_TASKS_FILE = "mps_master_tasks.json"

LANG = {
    "ZH": {
        "title": "机台执行任务看板与工步追溯",
        "subtitle": "机台任务排程 · 工步起止时间采集 · Run 1~4 配方映射",
        "sidebar_header": "数据源与参数",
        "source_mode": "数据源",
        "mode_upload": "上传 Excel 文件 (.xlsx / .xlsm)",
        "mode_local": "本地默认文件 (Passdown 2027.xlsx)",
        "upload_label": "上传 MPS 文件（支持多选）",
        "local_found": "本地文件：",
        "local_missing": "未找到 Passdown 2027.xlsx，请上传文件。",
        "fallback_sku": "机台未精确匹配时按 SKU 兜底配方",
        "ref_date_label": "排产基准日期",
        "urgent_days_label": "临近预警提前天数",
        "prio_filter": "优先级",
        "prio_all": "全部优先级",
        "prio_urgent_only": "紧急任务 (P1 + P2 + P3)",
        "prio_overdue": "P1 超期",
        "prio_due": "P2 今日/进行中",
        "prio_soon": "P3 临近计划",
        "prio_normal": "P4 正常排期",
        "metric_urgent": "紧急任务",
        "btn_run": "合并主库并刷新看板",
        "warn_no_file": "请上传 Excel 文件或提供本地 Passdown 2027.xlsx。",
        "err_missing_sheet": "缺少工作表：",
        "info_prompt": "请在左侧选择数据源并点击「合并主库并刷新看板」。",
        "filter_header": "任务筛选",
        "mc_multiselect": "机台",
        "mc_placeholder": "全部机台",
        "op_filter": "工序类型",
        "op_all": "全部类型",
        "op_normal": "常规清洗 (4 步)",
        "op_reclean": "返工清洗 (2 步)",
        "status_filter": "配方状态",
        "status_all": "全部状态",
        "status_matched": "已匹配配方",
        "status_nomatch": "无配方",
        "search_kw": "检索 Order / SKU / WC",
        "metric_machines": "机台数",
        "metric_tasks": "任务数",
        "metric_normal": "常规 (4步)",
        "metric_reclean": "返工 (2步)",
        "metric_norecipe": "缺配方",
        "btn_download_xlsx": "导出任务与追溯表 (.xlsx)",
        "btn_download_csv": "导出追溯明细 (.csv)",
        "trace_header": "工步时间填报",
        "quick_mc_label": "机台快捷切换",
        "trace_mc_select": "操作机台",
        "trace_task_select": "待填报任务",
        "operator_label": "操作员",
        "step_start_label": "开始时间",
        "step_end_label": "结束时间",
        "note_label": "备注",
        "btn_now_start": "当前开始",
        "btn_now_end": "当前结束",
        "btn_save_trace": "保存追溯记录",
        "btn_clear_task": "清空本单记录",
        "saved_msg": "已保存工步追溯记录。",
        "cleared_msg": "已清空本单追溯记录。",
        "trace_table_title": "已记录工步追溯明细",
        "no_trace_msg": "暂无已保存的工步追溯记录。",
        "no_task_filter_msg": "当前筛选条件下无匹配任务。",
        "section_board": "机台任务清单",
        "board_mc_filter": "机台筛选",
        "master_pool_stat": "主任务库：{n} 条",
        "trace_pool_stat": "追溯记录：{n} 单",
        "reset_expander": "重置本地缓存",
        "btn_reset_all": "清空主库与追溯缓存",
        "sync_banner": "已同步 {files} 个文件（{ts}）：解析 {parsed} 条 → 新增 {added} 条，更新 {updated} 条（已去重），主库共 {total} 条。",
        "prio_legend_prefix": "优先级规则",
        "p1_desc": "P1 超期：基准日 > 计划结束",
        "p2_desc": "P2 今日/进行：处于计划起止内",
        "p3_desc": "P3 临近：距计划开始 ≤ {d} 天",
        "p4_desc": "P4 正常：距计划开始 > {d} 天",
        "task_info_fmt": "优先级：**{prio}** ｜ 机台：**{mc}** ｜ 订单：**{order}** ｜ SKU：**{sku}** ｜ 数量：**{qty}** ｜ 工序：**{op}** ({ttype}) ｜ 计划：**{pstart} ~ {pend}**",
        "mc_summary_fmt": "**{cnt} 单** ｜ 紧急: **{urg}** ｜ 总数量: **{qty}** ｜ 常规(4步): **{cln}** ｜ 返工(2步): **{rcln}** ｜ 缺配方: **{nor}**",
        "mc_empty_msg": "当前无任务。",
        "dur_fmt": "耗时：{dur} 分钟",
        "badge_done": "已填",
        "badge_todo": "未填",
        "step_unit": "步",
        "p1_lbl": "P1 超期",
        "p2_lbl": "P2 今日/进行",
        "p3_lbl": "P3 临近",
        "p4_lbl": "P4 正常",
        "p5_lbl": "P5 无日期",
        "p_short_lbl": "无日",
        "delta_overdue": "超期 {d} 天",
        "delta_today": "今日截止",
        "delta_rem": "剩 {d} 天截止",
        "delta_later": "{d} 天后开始",
    },
    "EN": {
        "title": "Machine Task Board & Step Traceability",
        "subtitle": "Machine Task Schedule · Step Start/End Logging · Run 1~4 Recipe Mapping",
        "sidebar_header": "Data Source & Parameters",
        "source_mode": "Data Source",
        "mode_upload": "Upload Excel Files (.xlsx / .xlsm)",
        "mode_local": "Local File (Passdown 2027.xlsx)",
        "upload_label": "Upload MPS Files (Multiple Allowed)",
        "local_found": "Local file: ",
        "local_missing": "Passdown 2027.xlsx not found. Please upload a file.",
        "fallback_sku": "Fallback to SKU recipe if machine differs",
        "ref_date_label": "Reference Date",
        "urgent_days_label": "Upcoming Alert Lead (Days)",
        "prio_filter": "Priority",
        "prio_all": "All Priorities",
        "prio_urgent_only": "Urgent (P1 + P2 + P3)",
        "prio_overdue": "P1 Overdue",
        "prio_due": "P2 Due / Active",
        "prio_soon": "P3 Upcoming",
        "prio_normal": "P4 Scheduled",
        "metric_urgent": "Urgent",
        "btn_run": "Merge & Refresh Board",
        "warn_no_file": "Please upload Excel file(s) or provide Passdown 2027.xlsx locally.",
        "err_missing_sheet": "Missing sheet: ",
        "info_prompt": "Select a data source in the sidebar and click 'Merge & Refresh Board'.",
        "filter_header": "Task Filters",
        "mc_multiselect": "Machines",
        "mc_placeholder": "All Machines",
        "op_filter": "Operation Type",
        "op_all": "All Types",
        "op_normal": "Cleaning (4 Steps)",
        "op_reclean": "Reclean (2 Steps)",
        "status_filter": "Recipe Status",
        "status_all": "All Statuses",
        "status_matched": "Matched",
        "status_nomatch": "No Recipe",
        "search_kw": "Search Order / SKU / WC",
        "metric_machines": "Machines",
        "metric_tasks": "Tasks",
        "metric_normal": "Clean (4-Step)",
        "metric_reclean": "Reclean (2-Step)",
        "metric_norecipe": "No Recipe",
        "btn_download_xlsx": "Export Tasks & Trace (.xlsx)",
        "btn_download_csv": "Export Trace Log (.csv)",
        "trace_header": "Step Time Entry",
        "quick_mc_label": "Quick Machine Select",
        "trace_mc_select": "Machine",
        "trace_task_select": "Task / Order",
        "operator_label": "Operator",
        "step_start_label": "Start Time",
        "step_end_label": "End Time",
        "note_label": "Remarks",
        "btn_now_start": "Now Start",
        "btn_now_end": "Now End",
        "btn_save_trace": "Save Trace",
        "btn_clear_task": "Clear Task",
        "saved_msg": "Step traceability saved.",
        "cleared_msg": "Task trace cleared.",
        "trace_table_title": "Recorded Step Traceability Log",
        "no_trace_msg": "No step traceability records saved yet.",
        "no_task_filter_msg": "No tasks match the current filters.",
        "section_board": "Machine Task Board",
        "board_mc_filter": "Board Machines",
        "master_pool_stat": "Master Pool: {n}",
        "trace_pool_stat": "Traced Orders: {n}",
        "reset_expander": "Reset Local Cache",
        "btn_reset_all": "Clear Master Pool & Trace Cache",
        "sync_banner": "Synced {files} file(s) ({ts}): parsed {parsed} → added {added}, updated {updated} (deduplicated), master pool {total}.",
        "prio_legend_prefix": "Priority Rules",
        "p1_desc": "P1 Overdue: Ref > Plan End",
        "p2_desc": "P2 Due/Active: Within Plan Window",
        "p3_desc": "P3 Upcoming: ≤ {d}d to Plan Start",
        "p4_desc": "P4 Scheduled: > {d}d to Plan Start",
        "task_info_fmt": "Priority: **{prio}** ｜ Machine: **{mc}** ｜ Order: **{order}** ｜ SKU: **{sku}** ｜ Qty: **{qty}** ｜ Op: **{op}** ({ttype}) ｜ Plan: **{pstart} ~ {pend}**",
        "mc_summary_fmt": "**{cnt} Orders** ｜ Urgent: **{urg}** ｜ Total Qty: **{qty}** ｜ Clean(4): **{cln}** ｜ Reclean(2): **{rcln}** ｜ No Recipe: **{nor}**",
        "mc_empty_msg": "No tasks.",
        "dur_fmt": "Duration: {dur} min",
        "badge_done": "Done",
        "badge_todo": "Open",
        "step_unit": "Steps",
        "p1_lbl": "P1 Overdue",
        "p2_lbl": "P2 Due/Active",
        "p3_lbl": "P3 Upcoming",
        "p4_lbl": "P4 Scheduled",
        "p5_lbl": "P5 No Date",
        "p_short_lbl": "NoDate",
        "delta_overdue": "Overdue {d}d",
        "delta_today": "Due Today",
        "delta_rem": "{d}d Left",
        "delta_later": "In {d}d",
    },
}

def norm_mc(val) -> str:
    if val is None:
        return ""
    return re.sub(r"[^A-Z0-9*]", "", str(val).strip().upper())


def norm_sku(val) -> str:
    if val is None:
        return ""
    return str(val).strip().upper()


def is_op_ending_zero(val) -> bool:
    if val is None or isinstance(val, bool):
        return False
    try:
        num = float(str(val).strip())
    except ValueError:
        return False
    return abs((num / 10.0) - round(num / 10.0)) < 1e-9


def match_target_machine(mc_norm: str, target_patterns: list[str]) -> bool:
    if not mc_norm:
        return False
    for pat in target_patterns:
        if "*" in pat:
            regex = "^" + re.escape(pat).replace(r"\*", ".*") + "$"
            if re.match(regex, mc_norm):
                return True
        else:
            if mc_norm == pat:
                return True
    return False


def load_wc_target_machines(ws_wc) -> list[str]:
    targets = []
    seen = set()
    for r_idx in range(2, 10):
        for c_idx in range(2, 5):
            cell = ws_wc.cell(r_idx, c_idx).value
            if cell is None:
                continue
            for part in str(cell).split("+"):
                n = norm_mc(part)
                if n and n not in seen:
                    seen.add(n)
                    targets.append(n)
    return targets


def load_data_sheet(ws_data, start_row: int = 12) -> dict[tuple[str, str], list[dict]]:
    lookup: dict[tuple[str, str], list[dict]] = {}
    for r_idx, row in enumerate(ws_data.iter_rows(values_only=True), start=1):
        if r_idx < start_row or not row:
            continue
        a_val = row[0] if len(row) > 0 else None
        d_val = row[3] if len(row) > 3 else None
        if a_val is None and d_val is None:
            continue
        sku_key = norm_sku(a_val)
        mc_key = norm_mc(d_val)
        entry = {
            "data_row": r_idx,
            "A": a_val,
            "D": d_val,
            "G": row[6] if len(row) > 6 else None,
            "J": row[9] if len(row) > 9 else None,
            "M": row[12] if len(row) > 12 else None,
            "P": row[15] if len(row) > 15 else None,
            "V": row[21] if len(row) > 21 else None,
            "Y": row[24] if len(row) > 24 else None,
        }
        lookup.setdefault((sku_key, mc_key), []).append(entry)
    return lookup


def parse_plan_date(val) -> date | None:
    if val is None:
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "nat"):
        return None
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y", "%Y-%m-%d %H:%M:%S", "%d/%m/%Y %H:%M:%S"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def fmt_date(val) -> str:
    d = parse_plan_date(val)
    if d is not None:
        return d.strftime("%Y-%m-%d")
    if val is None:
        return ""
    return str(val).strip()


def calc_schedule_priority(plan_start_val, plan_end_val, ref_day: date, warn_days: int = 2, lang: str = "ZH") -> tuple[int, str, str, str]:
    L = LANG.get(lang, LANG["ZH"])
    d_start = parse_plan_date(plan_start_val)
    d_end = parse_plan_date(plan_end_val)
    if d_start is None and d_end is None:
        return 5, f"⚪ {L['p_short_lbl']}", f"⚪ {L['p5_lbl']}", "-"

    target_end = d_end if d_end is not None else d_start
    target_start = d_start if d_start is not None else d_end

    if ref_day > target_end:
        overdue_d = (ref_day - target_end).days
        return 1, "🔴 P1", f"🔴 {L['p1_lbl']}", L["delta_overdue"].format(d=overdue_d)

    if target_start <= ref_day <= target_end:
        rem_d = (target_end - ref_day).days
        if rem_d == 0:
            return 2, "🟠 P2", f"🟠 {L['p2_lbl']}", L["delta_today"]
        return 2, "🟠 P2", f"🟠 {L['p2_lbl']}", L["delta_rem"].format(d=rem_d)

    days_to_start = (target_start - ref_day).days
    if days_to_start <= warn_days:
        return 3, "🟡 P3", f"🟡 {L['p3_lbl']}", L["delta_later"].format(d=days_to_start)

    return 4, "🟢 P4", f"🟢 {L['p4_lbl']}", L["delta_later"].format(d=days_to_start)


def clean_step_name(val, step_no: int) -> str:
    if val is None:
        return f"Step {step_no} (No Recipe)"
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "nat"):
        return f"Step {step_no} (No Recipe)"
    return s


def norm_key_part(val) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip().upper()


def make_task_uid(mc: str, order: object, sku: object, op: object, occ_idx: int = 1) -> str:
    base = f"{norm_mc(mc)}|{norm_key_part(order)}|{norm_sku(sku)}|{norm_key_part(op)}"
    return base if occ_idx <= 1 else f"{base}#{occ_idx}"


def load_saved_traces() -> dict:
    if os.path.exists(TRACE_STORE_FILE):
        try:
            with open(TRACE_STORE_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass
    return {}


def save_traces_to_disk(traces: dict) -> None:
    with open(TRACE_STORE_FILE, "w", encoding="utf-8") as f:
        json.dump(traces, f, ensure_ascii=False, indent=2)


def load_master_tasks() -> dict[str, dict]:
    """加载持久化存储的 MPS 去重主任务库 {Task_UID: task_record_dict}"""
    if os.path.exists(MASTER_TASKS_FILE):
        try:
            with open(MASTER_TASKS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass
    return {}


def save_master_tasks(master_map: dict[str, dict]) -> None:
    with open(MASTER_TASKS_FILE, "w", encoding="utf-8") as f:
        json.dump(master_map, f, ensure_ascii=False, indent=2)


def calc_duration_minutes(start_str: str, end_str: str) -> str:
    s = (start_str or "").strip()
    e = (end_str or "").strip()
    if not s or not e:
        return ""
    fmts = ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M", "%H:%M:%S", "%H:%M"]
    dt_s = dt_e = None
    for fmt in fmts:
        try:
            dt_s = datetime.strptime(s, fmt)
            break
        except ValueError:
            continue
    for fmt in fmts:
        try:
            dt_e = datetime.strptime(e, fmt)
            break
        except ValueError:
            continue
    if dt_s is None or dt_e is None:
        return ""
    diff_mins = (dt_e - dt_s).total_seconds() / 60.0
    if diff_mins < 0:
        diff_mins += 24 * 60
    return f"{diff_mins:.1f}"


TASK_COLS = [
    "Task_UID",
    "Priority Rank",
    "Priority Short",
    "Priority",
    "Schedule Delta",
    "Machine",
    "Work Center",
    "Order",
    "SKU",
    "Qty",
    "Op",
    "Task Type",
    "Step Count",
    "Plan Start",
    "Plan End",
    "Run 1",
    "Run 2",
    "Run 3",
    "Run 4",
    "Recipe Status",
    "Source M/C",
    "Last Sync File",
]

TRACE_FORM_COLS = [
    "Priority",
    "Machine",
    "Work Center",
    "Order",
    "SKU",
    "Qty",
    "Op",
    "Task Type",
    "Plan Start",
    "Plan End",
    "Step No",
    "Step Name (Recipe)",
    "Operator",
    "Actual Start",
    "Actual End",
    "Duration (Min)",
    "Step Status",
    "Remark",
    "Updated At",
]


def extract_file_tasks(file_bytes: bytes, source_name: str = "", allow_sku_fallback: bool = True) -> dict[str, dict]:
    """
    从单个 Excel 文件提取目标机台任务，并按业务主键 (Machine, Order, SKU, Op) 在文件内去重，
    返回 {Task_UID: task_record_dict}。
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    try:
        for req in ("MPS pulled data", "WC VS MC", "Data"):
            if req not in wb.sheetnames:
                raise ValueError(f"[{source_name}] {req} (Available: {', '.join(wb.sheetnames)})")

        target_patterns = load_wc_target_machines(wb["WC VS MC"])
        data_lookup = load_data_sheet(wb["Data"], start_row=12)
        ws_mps = wb["MPS pulled data"]

        extracted_map: dict[str, dict] = {}
        seen_mps_rows: set[tuple] = set()
        key_occ_counter: dict[tuple[str, str, str, str], int] = {}

        for r_idx, row in enumerate(ws_mps.iter_rows(values_only=True), start=2):
            if not row:
                continue
            wc_val = row[1] if len(row) > 1 else None
            order_val = row[5] if len(row) > 5 else None
            sku_val = row[6] if len(row) > 6 else None
            qty_val = row[7] if len(row) > 7 else None
            op_val = row[8] if len(row) > 8 else None
            plan_start = row[10] if len(row) > 10 else None
            plan_end = row[11] if len(row) > 11 else None
            t_val = row[19] if len(row) > 19 else None

            if sku_val is None and t_val is None:
                continue

            # 文件内部 MPS 行级完全重复过滤（防止同一 Excel 里粘贴了重复行）
            row_sig = (
                norm_key_part(wc_val),
                norm_key_part(order_val),
                norm_sku(sku_val),
                norm_key_part(qty_val),
                norm_key_part(op_val),
                fmt_date(plan_start),
                fmt_date(plan_end),
                norm_mc(t_val),
            )
            if row_sig in seen_mps_rows:
                continue
            seen_mps_rows.add(row_sig)

            raw_mcs = [p.strip() for p in str(t_val or "").split("+") if p.strip()]
            op_zero = is_op_ending_zero(op_val)
            task_type = "Cleaning (4 Steps)" if op_zero else "Reclean (2 Steps)"
            step_cnt = 4 if op_zero else 2

            for mc_raw in raw_mcs:
                mc_norm = norm_mc(mc_raw)
                if not match_target_machine(mc_norm, target_patterns):
                    continue

                sku_norm = norm_sku(sku_val)
                matches = data_lookup.get((sku_norm, mc_norm), [])

                fallback_matches = []
                if not matches and allow_sku_fallback:
                    for (k_sku, _), entries in data_lookup.items():
                        if k_sku == sku_norm:
                            fallback_matches.extend(entries)

                use_entries = matches if matches else fallback_matches
                if matches:
                    recipe_status = "Ready (Exact)"
                elif fallback_matches:
                    recipe_status = f"Fallback ({fallback_matches[0].get('D')})"
                else:
                    recipe_status = "No recipe"

                # 若 Data 表同一 (SKU, M/C) 有多条完全相同的配方行，去重保留第一条，避免笛卡尔膨胀
                d_entry = use_entries[0] if use_entries else {}
                if op_zero:
                    r1, r2, r3, r4 = d_entry.get("G"), d_entry.get("J"), d_entry.get("M"), d_entry.get("P")
                else:
                    r1, r2, r3, r4 = d_entry.get("V"), d_entry.get("Y"), None, None

                base_tuple = (mc_norm, norm_key_part(order_val), sku_norm, norm_key_part(op_val))
                occ = key_occ_counter.get(base_tuple, 0) + 1
                key_occ_counter[base_tuple] = occ

                uid = make_task_uid(mc_norm, order_val, sku_val, op_val, occ_idx=occ)
                rec = {
                    "Task_UID": uid,
                    "Machine": mc_norm,
                    "Work Center": wc_val,
                    "Order": order_val,
                    "SKU": sku_val,
                    "Qty": qty_val,
                    "Op": op_val,
                    "Task Type": task_type,
                    "Step Count": step_cnt,
                    "Plan Start": fmt_date(plan_start),
                    "Plan End": fmt_date(plan_end),
                    "Run 1": r1,
                    "Run 2": r2,
                    "Run 3": r3,
                    "Run 4": r4,
                    "Recipe Status": recipe_status,
                    "Source M/C": str(t_val) if len(raw_mcs) > 1 else "",
                    "Last Sync File": source_name,
                }
                extracted_map[uid] = rec

        return extracted_map
    finally:
        wb.close()


def merge_files_into_master(
    files_payload: list[tuple[str, bytes]],
    master_map: dict[str, dict],
    allow_sku_fallback: bool = True,
) -> tuple[dict[str, dict], dict]:
    """
    将多个 Excel 文件增量合并到持久化主任务库：
    - 已存在的 Task_UID（同机台+同Order+同SKU+同Op）不会重复累计，而是原地更新排期/Qty/配方字段；
    - 新增的 Task_UID 追加进主库；
    - 返回 (更新后的 master_map, 合并统计摘要 stats)。
    """
    total_parsed = 0
    added_cnt = 0
    updated_cnt = 0

    for fname, fbytes in files_payload:
        file_tasks = extract_file_tasks(fbytes, source_name=fname, allow_sku_fallback=allow_sku_fallback)
        total_parsed += len(file_tasks)
        for uid, rec in file_tasks.items():
            if uid in master_map:
                # 已存在项目：保留原有记录标识，不重复累计，仅刷新排期/数量/配方与最新来源文件
                existing = master_map[uid]
                existing.update(rec)
                updated_cnt += 1
            else:
                master_map[uid] = rec
                added_cnt += 1

    save_master_tasks(master_map)
    stats = {
        "files_count": len(files_payload),
        "parsed_count": total_parsed,
        "added_count": added_cnt,
        "updated_count": updated_cnt,
        "master_total": len(master_map),
        "synced_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    return master_map, stats


def build_board_views(master_map: dict[str, dict], ref_day: date, warn_days: int = 2, lang: str = "ZH") -> tuple[pd.DataFrame, dict[str, list[dict]]]:
    all_tasks = []
    machine_tasks: dict[str, list[dict]] = {}

    for uid, raw_rec in master_map.items():
        rec = dict(raw_rec)
        prio_rank, prio_short, prio_label, sched_delta = calc_schedule_priority(
            rec.get("Plan Start"), rec.get("Plan End"), ref_day=ref_day, warn_days=warn_days, lang=lang
        )
        rec["Priority Rank"] = prio_rank
        rec["Priority Short"] = prio_short
        rec["Priority"] = prio_label
        rec["Schedule Delta"] = sched_delta
        all_tasks.append(rec)
        mc_norm = rec.get("Machine", "")
        if mc_norm:
            machine_tasks.setdefault(mc_norm, []).append(rec)

    def _sort_key(item: dict):
        return (
            item.get("Priority Rank", 9),
            item.get("Plan Start") or "9999-12-31",
            item.get("Plan End") or "9999-12-31",
            str(item.get("Order") or ""),
        )

    all_tasks.sort(key=_sort_key)
    for mc_k in machine_tasks:
        machine_tasks[mc_k].sort(key=_sort_key)

    return pd.DataFrame(all_tasks, columns=TASK_COLS), machine_tasks


def build_trace_form_df(df_tasks: pd.DataFrame, traces: dict) -> pd.DataFrame:
    rows = []
    if df_tasks is None or df_tasks.empty:
        return pd.DataFrame(columns=TRACE_FORM_COLS)

    task_map = {r["Task_UID"]: r for r in df_tasks.to_dict(orient="records")}
    for uid, payload in traces.items():
        t_info = task_map.get(uid)
        if not t_info:
            continue
        op_label = payload.get("operator", "")
        steps_list = payload.get("steps", [])
        for st_item in steps_list:
            act_s = st_item.get("actual_start", "")
            act_e = st_item.get("actual_end", "")
            dur = calc_duration_minutes(act_s, act_e)
            if act_s and act_e:
                st_status = "Completed"
            elif act_s:
                st_status = "In Progress"
            else:
                st_status = "Pending"
            rows.append({
                "Priority": t_info.get("Priority"),
                "Machine": t_info.get("Machine"),
                "Work Center": t_info.get("Work Center"),
                "Order": t_info.get("Order"),
                "SKU": t_info.get("SKU"),
                "Qty": t_info.get("Qty"),
                "Op": t_info.get("Op"),
                "Task Type": t_info.get("Task Type"),
                "Plan Start": t_info.get("Plan Start"),
                "Plan End": t_info.get("Plan End"),
                "Step No": st_item.get("step_no"),
                "Step Name (Recipe)": st_item.get("step_name"),
                "Operator": op_label,
                "Actual Start": act_s,
                "Actual End": act_e,
                "Duration (Min)": dur,
                "Step Status": st_status,
                "Remark": st_item.get("remark", ""),
                "Updated At": payload.get("updated_at", ""),
            })
    return pd.DataFrame(rows, columns=TRACE_FORM_COLS)


def build_excel_bytes(df_all: pd.DataFrame, machine_tasks: dict[str, list[dict]], df_trace_form: pd.DataFrame) -> bytes:
    out_wb = openpyxl.Workbook()
    ws_all = out_wb.active
    ws_all.title = "All_Machines"
    export_task_cols = [c for c in TASK_COLS if c not in ("Task_UID", "Priority Rank", "Priority Short")]
    ws_all.append(export_task_cols)
    for row in df_all[export_task_cols].itertuples(index=False, name=None):
        ws_all.append(list(row))

    ws_trace = out_wb.create_sheet(title="Step_Traceability_Form")
    ws_trace.append(TRACE_FORM_COLS)
    if not df_trace_form.empty:
        for row in df_trace_form.itertuples(index=False, name=None):
            ws_trace.append(list(row))

    for mc_name in sorted(machine_tasks.keys()):
        ws_mc = out_wb.create_sheet(title=mc_name[:31])
        ws_mc.append(export_task_cols)
        for rec in machine_tasks[mc_name]:
            ws_mc.append([rec.get(c) for c in export_task_cols])

    buf = io.BytesIO()
    out_wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


if "traces" not in st.session_state:
    st.session_state["traces"] = load_saved_traces()
if "master_tasks" not in st.session_state:
    st.session_state["master_tasks"] = load_master_tasks()
if "ingested_file_sigs" not in st.session_state:
    st.session_state["ingested_file_sigs"] = set()

with st.sidebar:
    lang = st.radio("Language / 界面语言", ["ZH", "EN"], horizontal=True)
    T = LANG[lang]
    st.header(T["sidebar_header"])

    local_exists = os.path.exists("Passdown 2027.xlsx")
    mode = st.radio(
        T["source_mode"],
        [T["mode_upload"], T["mode_local"]],
        index=0 if st.session_state["master_tasks"] else (1 if local_exists else 0),
    )

    files_to_ingest: list[tuple[str, bytes]] = []
    if mode == T["mode_upload"]:
        ups = st.file_uploader(T["upload_label"], type=["xlsx", "xlsm"], accept_multiple_files=True)
        if ups:
            for u_file in ups:
                files_to_ingest.append((u_file.name, u_file.getvalue()))
    else:
        if local_exists:
            st.success(f"{T['local_found']} `Passdown 2027.xlsx`")
            with open("Passdown 2027.xlsx", "rb") as f:
                files_to_ingest.append(("Passdown 2027.xlsx", f.read()))
        else:
            st.warning(T["local_missing"])

    allow_fallback = st.checkbox(T["fallback_sku"], value=True)
    ref_date_input = st.date_input(T["ref_date_label"], value=datetime.now().date())
    warn_days_input = st.number_input(T["urgent_days_label"], min_value=0, max_value=14, value=2, step=1)
    run_btn = st.button(T["btn_run"], type="primary", use_container_width=True)

    st.divider()
    sc_l, sc_r = st.columns(2)
    sc_l.caption(T["master_pool_stat"].format(n=len(st.session_state["master_tasks"])))
    sc_r.caption(T["trace_pool_stat"].format(n=len(st.session_state["traces"])))
    with st.expander(T["reset_expander"]):
        if st.button(T["btn_reset_all"], use_container_width=True):
            st.session_state["master_tasks"] = {}
            st.session_state["traces"] = {}
            st.session_state["ingested_file_sigs"] = set()
            if os.path.exists(MASTER_TASKS_FILE):
                os.remove(MASTER_TASKS_FILE)
            if os.path.exists(TRACE_STORE_FILE):
                os.remove(TRACE_STORE_FILE)
            st.rerun()


st.markdown(
    """
    <style>
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    div[data-testid="stButton"] button {
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
        font-size: 0.85rem;
    }
    .prio-strip {
        display: flex;
        flex-wrap: wrap;
        gap: 14px;
        align-items: center;
        font-size: 0.82rem;
        color: #cbd5e1;
        padding: 6px 10px;
        margin-top: 6px;
        border-radius: 6px;
        background: rgba(148, 163, 184, 0.08);
        border: 1px solid rgba(148, 163, 184, 0.16);
    }
    .prio-item { display: inline-flex; align-items: center; gap: 5px; }
    .dot { width: 8px; height: 8px; border-radius: 50%; display: inline-block; }
    .dl-align-fix { padding-top: 18px; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title(T["title"])
st.caption(T["subtitle"])

# 检测是否有新上传的文件需要增量去重合并（避免每次点击报工按钮都重复解析整个 Excel）
new_files_batch: list[tuple[str, bytes]] = []
for fn, fb in files_to_ingest:
    f_sig = (fn, len(fb), hash(fb))
    if run_btn or f_sig not in st.session_state["ingested_file_sigs"]:
        new_files_batch.append((fn, fb))

if run_btn and not files_to_ingest and not st.session_state["master_tasks"]:
    st.warning(T["warn_no_file"])
elif new_files_batch:
    try:
        updated_master, merge_stats = merge_files_into_master(
            new_files_batch,
            st.session_state["master_tasks"],
            allow_sku_fallback=allow_fallback,
        )
        st.session_state["master_tasks"] = updated_master
        st.session_state["last_merge_stats"] = merge_stats
        for fn, fb in new_files_batch:
            st.session_state["ingested_file_sigs"].add((fn, len(fb), hash(fb)))
    except ValueError as ve:
        st.error(f"{T['err_missing_sheet']} {ve}")
    except Exception as e:
        st.exception(e)

if not st.session_state["master_tasks"]:
    st.info(T["info_prompt"])
else:
    if "last_merge_stats" in st.session_state:
        ms = st.session_state["last_merge_stats"]
        st.success(
            T["sync_banner"].format(
                files=ms["files_count"],
                ts=ms["synced_at"],
                parsed=ms["parsed_count"],
                added=ms["added_count"],
                updated=ms["updated_count"],
                total=ms["master_total"],
            )
        )

    df_all, machine_tasks_map = build_board_views(
        st.session_state["master_tasks"],
        ref_day=ref_date_input,
        warn_days=int(warn_days_input),
        lang=lang,
    )
    data = {
        "df_all": df_all,
        "machine_tasks": machine_tasks_map,
        "ts": datetime.now().strftime("%Y%m%d_%H%M%S"),
    }
    all_mc_names = sorted(machine_tasks_map.keys())

    with st.container(border=True):
        st.subheader(T["filter_header"])
        fc1, fc2, fc3, fc4, fc5 = st.columns([2.2, 2.1, 2.0, 1.8, 2.1])
        with fc1:
            selected_mcs = st.multiselect(
                T["mc_multiselect"],
                options=all_mc_names,
                default=[],
                placeholder=T["mc_placeholder"],
            )
        with fc2:
            prio_opt = st.selectbox(
                T["prio_filter"],
                [T["prio_all"], T["prio_urgent_only"], T["prio_overdue"], T["prio_due"], T["prio_soon"], T["prio_normal"]],
            )
        with fc3:
            op_opt = st.selectbox(T["op_filter"], [T["op_all"], T["op_normal"], T["op_reclean"]])
        with fc4:
            st_opt = st.selectbox(T["status_filter"], [T["status_all"], T["status_matched"], T["status_nomatch"]])
        with fc5:
            kw = st.text_input(T["search_kw"], "").strip().upper()

        wd_val = int(warn_days_input)
        st.markdown(
            f"""
            <div class="prio-strip">
                <span style="font-weight:600;color:#f8fafc;">{T["prio_legend_prefix"]}</span>
                <span class="prio-item"><span class="dot" style="background:#ef4444;"></span>{T["p1_desc"]}</span>
                <span class="prio-item"><span class="dot" style="background:#f97316;"></span>{T["p2_desc"]}</span>
                <span class="prio-item"><span class="dot" style="background:#eab308;"></span>{T["p3_desc"].format(d=wd_val)}</span>
                <span class="prio-item"><span class="dot" style="background:#22c55e;"></span>{T["p4_desc"].format(d=wd_val)}</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

    filtered_df = df_all.copy()
    target_show_mcs = selected_mcs if selected_mcs else all_mc_names
    if not filtered_df.empty:
        filtered_df = filtered_df[filtered_df["Machine"].isin(target_show_mcs)]
        if prio_opt == T["prio_urgent_only"]:
            filtered_df = filtered_df[filtered_df["Priority Rank"].isin([1, 2, 3])]
        elif prio_opt == T["prio_overdue"]:
            filtered_df = filtered_df[filtered_df["Priority Rank"] == 1]
        elif prio_opt == T["prio_due"]:
            filtered_df = filtered_df[filtered_df["Priority Rank"] == 2]
        elif prio_opt == T["prio_soon"]:
            filtered_df = filtered_df[filtered_df["Priority Rank"] == 3]
        elif prio_opt == T["prio_normal"]:
            filtered_df = filtered_df[filtered_df["Priority Rank"] == 4]

        if op_opt == T["op_normal"]:
            filtered_df = filtered_df[filtered_df["Step Count"] == 4]
        elif op_opt == T["op_reclean"]:
            filtered_df = filtered_df[filtered_df["Step Count"] == 2]

        if st_opt == T["status_matched"]:
            filtered_df = filtered_df[filtered_df["Recipe Status"] != "No recipe"]
        elif st_opt == T["status_nomatch"]:
            filtered_df = filtered_df[filtered_df["Recipe Status"] == "No recipe"]

        if kw:
            mask = (
                filtered_df["SKU"].astype(str).str.upper().str.contains(kw, na=False)
                | filtered_df["Order"].astype(str).str.upper().str.contains(kw, na=False)
                | filtered_df["Work Center"].astype(str).str.upper().str.contains(kw, na=False)
            )
            filtered_df = filtered_df[mask]

    df_trace_form = build_trace_form_df(df_all, st.session_state["traces"])
    excel_bytes = build_excel_bytes(df_all, data["machine_tasks"], df_trace_form)

    m1, m2, m3, m4, m5, m6, m7 = st.columns([1.0, 1.0, 1.1, 1.1, 1.1, 1.0, 2.5])
    m1.metric(T["metric_machines"], len(target_show_mcs))
    m2.metric(T["metric_tasks"], len(filtered_df))
    urgent_cnt = int(filtered_df["Priority Rank"].isin([1, 2, 3]).sum()) if not filtered_df.empty else 0
    m3.metric(T["metric_urgent"], urgent_cnt)
    m4.metric(T["metric_normal"], int((filtered_df["Step Count"] == 4).sum()) if not filtered_df.empty else 0)
    m5.metric(T["metric_reclean"], int((filtered_df["Step Count"] == 2).sum()) if not filtered_df.empty else 0)
    m6.metric(T["metric_norecipe"], int((filtered_df["Recipe Status"] == "No recipe").sum()) if not filtered_df.empty else 0)
    with m7:
        st.markdown('<div class="dl-align-fix"></div>', unsafe_allow_html=True)
        st.download_button(
            label=T["btn_download_xlsx"],
            data=excel_bytes,
            file_name=f"Machine_Tasks_Traceability_{data['ts']}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    # ==================== 分步联动填报区：先选机台，再选该机台任务 ====================
    with st.container(border=True):
        st.subheader(T["trace_header"])
        if filtered_df.empty:
            st.caption(T["no_task_filter_msg"])
        else:
            avail_mcs = sorted(filtered_df["Machine"].unique().tolist())
            st.caption(T["quick_mc_label"])
            if "active_trace_mc" not in st.session_state or st.session_state["active_trace_mc"] not in avail_mcs:
                st.session_state["active_trace_mc"] = avail_mcs[0]

            per_row = 8
            for row_start in range(0, len(avail_mcs), per_row):
                chunk = avail_mcs[row_start : row_start + per_row]
                btn_cols = st.columns(per_row)
                for idx_m, mc_code in enumerate(chunk):
                    cnt_m = int((filtered_df["Machine"] == mc_code).sum())
                    done_m = sum(
                        1
                        for u in filtered_df[filtered_df["Machine"] == mc_code]["Task_UID"]
                        if u in st.session_state["traces"]
                    )
                    is_cur = (st.session_state["active_trace_mc"] == mc_code)
                    if btn_cols[idx_m].button(
                        f"{mc_code} ({done_m}/{cnt_m})",
                        key=f"quick_mc_{mc_code}",
                        type="primary" if is_cur else "secondary",
                        use_container_width=True,
                    ):
                        st.session_state["active_trace_mc"] = mc_code
                        st.rerun()

            sel_mc_col, sel_task_col = st.columns([1.2, 3.8])
            with sel_mc_col:
                chosen_mc = st.selectbox(
                    T["trace_mc_select"],
                    options=avail_mcs,
                    index=avail_mcs.index(st.session_state["active_trace_mc"]),
                )
                if chosen_mc != st.session_state["active_trace_mc"]:
                    st.session_state["active_trace_mc"] = chosen_mc
                    st.rerun()

            mc_task_records = filtered_df[filtered_df["Machine"] == chosen_mc].to_dict(orient="records")
            uid_to_rec = {r["Task_UID"]: r for r in mc_task_records}
            option_uids = [r["Task_UID"] for r in mc_task_records]

            def format_mc_task_label(u: str) -> str:
                r = uid_to_rec[u]
                tr_badge = T["badge_done"] if u in st.session_state["traces"] else T["badge_todo"]
                qty_disp = r["Qty"] if pd.notna(r["Qty"]) else "-"
                step_tag = f"{r['Step Count']}{T['step_unit']}"
                return (
                    f"[{tr_badge}] {r['Priority Short']} | {r['Order']} | {r['SKU']} | "
                    f"Qty:{qty_disp} | Op:{r['Op']}({step_tag}) | {r['Plan Start']}~{r['Plan End']}"
                )

            with sel_task_col:
                sel_uid = st.selectbox(
                    T["trace_task_select"],
                    options=option_uids,
                    format_func=format_mc_task_label,
                )

            cur_task = uid_to_rec[sel_uid]
            saved_payload = st.session_state["traces"].get(sel_uid, {})
            saved_steps_map = {item.get("step_no"): item for item in saved_payload.get("steps", [])}

            qty_cur_disp = cur_task["Qty"] if pd.notna(cur_task["Qty"]) else "-"
            st.info(
                T["task_info_fmt"].format(
                    prio=cur_task["Priority"],
                    mc=cur_task["Machine"],
                    order=cur_task["Order"],
                    sku=cur_task["SKU"],
                    qty=qty_cur_disp,
                    op=cur_task["Op"],
                    ttype=cur_task["Task Type"],
                    pstart=cur_task["Plan Start"] or "-",
                    pend=cur_task["Plan End"] or "-",
                )
            )

            step_count = int(cur_task["Step Count"])
            step_names = [clean_step_name(cur_task.get(f"Run {i}"), i) for i in range(1, step_count + 1)]

            def _persist_current_task_trace(uid_target=sel_uid, op_k=f"op_input_{sel_uid}", n_steps=step_count, s_names=step_names):
                op_txt = st.session_state.get(op_k, "")
                steps_out = []
                any_filled = bool((op_txt or "").strip())
                for idx_s in range(1, n_steps + 1):
                    st_k = f"s_start_{uid_target}_step{idx_s}"
                    en_k = f"s_end_{uid_target}_step{idx_s}"
                    rm_k = f"rem_{uid_target}_step{idx_s}"
                    a_s = st.session_state.get(st_k, "")
                    a_e = st.session_state.get(en_k, "")
                    r_m = st.session_state.get(rm_k, "")
                    if (a_s or "").strip() or (a_e or "").strip() or (r_m or "").strip():
                        any_filled = True
                    steps_out.append({
                        "step_no": idx_s,
                        "step_name": s_names[idx_s - 1],
                        "actual_start": a_s,
                        "actual_end": a_e,
                        "remark": r_m,
                    })
                if any_filled or uid_target in st.session_state["traces"]:
                    st.session_state["traces"][uid_target] = {
                        "operator": op_txt,
                        "steps": steps_out,
                        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    }
                    save_traces_to_disk(st.session_state["traces"])

            op_state_key = f"op_input_{sel_uid}"
            if op_state_key not in st.session_state:
                st.session_state[op_state_key] = saved_payload.get("operator", "")

            op_col, _ = st.columns([2, 4])
            with op_col:
                operator_val = st.text_input(
                    T["operator_label"],
                    key=op_state_key,
                    on_change=_persist_current_task_trace,
                )

            collected_steps = []
            for s_idx in range(1, step_count + 1):
                st_name = step_names[s_idx - 1]
                prev_st = saved_steps_map.get(s_idx, {})
                s_key_prefix = f"{sel_uid}_step{s_idx}"
                start_state_key = f"s_start_{s_key_prefix}"
                end_state_key = f"s_end_{s_key_prefix}"
                rem_state_key = f"rem_{s_key_prefix}"

                if start_state_key not in st.session_state:
                    st.session_state[start_state_key] = prev_st.get("actual_start", "")
                if end_state_key not in st.session_state:
                    st.session_state[end_state_key] = prev_st.get("actual_end", "")
                if rem_state_key not in st.session_state:
                    st.session_state[rem_state_key] = prev_st.get("remark", "")

                def _set_now_start(k=start_state_key):
                    st.session_state[k] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    _persist_current_task_trace()

                def _set_now_end(k=end_state_key):
                    st.session_state[k] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    _persist_current_task_trace()

                sc1, sc2, sc3, sc4, sc5, sc6 = st.columns([2.0, 2.0, 1.1, 2.0, 1.1, 1.8])
                with sc1:
                    st.markdown(f"**Step {s_idx}** · {st_name}")
                with sc2:
                    st.text_input(
                        T["step_start_label"],
                        key=start_state_key,
                        placeholder="YYYY-MM-DD HH:MM:SS",
                        on_change=_persist_current_task_trace,
                    )
                with sc3:
                    st.markdown('<div class="dl-align-fix"></div>', unsafe_allow_html=True)
                    st.button(
                        T["btn_now_start"],
                        key=f"btn_s_{s_key_prefix}",
                        use_container_width=True,
                        on_click=_set_now_start,
                    )
                with sc4:
                    st.text_input(
                        T["step_end_label"],
                        key=end_state_key,
                        placeholder="YYYY-MM-DD HH:MM:SS",
                        on_change=_persist_current_task_trace,
                    )
                with sc5:
                    st.markdown('<div class="dl-align-fix"></div>', unsafe_allow_html=True)
                    st.button(
                        T["btn_now_end"],
                        key=f"btn_e_{s_key_prefix}",
                        use_container_width=True,
                        on_click=_set_now_end,
                    )
                with sc6:
                    rem_val = st.text_input(
                        T["note_label"],
                        key=rem_state_key,
                        on_change=_persist_current_task_trace,
                    )

                dur_min = calc_duration_minutes(st.session_state[start_state_key], st.session_state[end_state_key])
                if dur_min:
                    st.caption(T["dur_fmt"].format(dur=dur_min))

                collected_steps.append({
                    "step_no": s_idx,
                    "step_name": st_name,
                    "actual_start": st.session_state[start_state_key],
                    "actual_end": st.session_state[end_state_key],
                    "remark": rem_val,
                })

            b1, b2, _ = st.columns([2, 1.5, 4])
            with b1:
                if st.button(T["btn_save_trace"], type="primary", use_container_width=True):
                    _persist_current_task_trace()
                    st.success(T["saved_msg"])
                    st.rerun()
            with b2:
                if st.button(T["btn_clear_task"], use_container_width=True):
                    if sel_uid in st.session_state["traces"]:
                        del st.session_state["traces"][sel_uid]
                        save_traces_to_disk(st.session_state["traces"])
                    st.session_state.pop(f"op_input_{sel_uid}", None)
                    for s_idx in range(1, 5):
                        st.session_state.pop(f"s_start_{sel_uid}_step{s_idx}", None)
                        st.session_state.pop(f"s_end_{sel_uid}_step{s_idx}", None)
                        st.session_state.pop(f"rem_{sel_uid}_step{s_idx}", None)
                    st.info(T["cleared_msg"])
                    st.rerun()

        st.divider()
        st.markdown(f"#### {T['trace_table_title']}")
        df_trace_now = build_trace_form_df(df_all, st.session_state["traces"])
        if df_trace_now.empty:
            st.caption(T["no_trace_msg"])
        else:
            st.dataframe(df_trace_now, use_container_width=True, hide_index=True)
            st.download_button(
                label=T["btn_download_csv"],
                data=df_trace_now.to_csv(index=False).encode("utf-8-sig"),
                file_name=f"Step_Traceability_Form_{data['ts']}.csv",
                mime="text/csv",
            )

    st.divider()
    b_head_l, b_head_r = st.columns([2.2, 2.8])
    with b_head_l:
        st.subheader(T["section_board"])
    with b_head_r:
        board_mc_filter = st.multiselect(
            T["board_mc_filter"],
            options=target_show_mcs,
            default=[],
            key="board_section_mc_filter",
            placeholder=T["mc_placeholder"],
        )

    board_mcs = board_mc_filter if board_mc_filter else target_show_mcs

    # 参照机台页页眉列序：Work Center, Order, SKU, Qty, Op, Plan Start, Plan End, Run 1~4 + 状态/来源机台
    display_cols = [
        "Priority", "Work Center", "Order", "SKU", "Qty", "Op",
        "Plan Start", "Plan End", "Schedule Delta",
        "Run 1", "Run 2", "Run 3", "Run 4",
        "Recipe Status", "Source M/C", "Last Sync File",
    ]

    for mc in board_mcs:
        mc_df = filtered_df[filtered_df["Machine"] == mc]
        if mc_df.empty and (op_opt != T["op_all"] or st_opt != T["status_all"] or prio_opt != T["prio_all"] or kw):
            continue

        total_cnt = len(mc_df)
        urgent_mc_cnt = int(mc_df["Priority Rank"].isin([1, 2, 3]).sum()) if total_cnt else 0
        qty_series = pd.to_numeric(mc_df["Qty"], errors="coerce") if total_cnt else pd.Series(dtype=float)
        total_qty = qty_series.sum() if total_cnt else 0
        total_qty_str = f"{int(total_qty)}" if float(total_qty).is_integer() else f"{total_qty:.1f}"
        clean_cnt = int((mc_df["Step Count"] == 4).sum()) if total_cnt else 0
        reclean_cnt = int((mc_df["Step Count"] == 2).sum()) if total_cnt else 0
        norecipe_cnt = int((mc_df["Recipe Status"] == "No recipe").sum()) if total_cnt else 0

        with st.container(border=True):
            h_left, h_right = st.columns([1.6, 5.6])
            with h_left:
                st.markdown(f"### {mc}")
            with h_right:
                st.markdown('<div class="dl-align-fix"></div>', unsafe_allow_html=True)
                st.markdown(
                    T["mc_summary_fmt"].format(
                        cnt=total_cnt,
                        urg=urgent_mc_cnt,
                        qty=total_qty_str,
                        cln=clean_cnt,
                        rcln=reclean_cnt,
                        nor=norecipe_cnt,
                    )
                )

            if total_cnt == 0:
                st.caption(T["mc_empty_msg"])
            else:
                tbl_height = min(460, max(120, 38 + total_cnt * 35))
                st.dataframe(
                    mc_df[display_cols],
                    use_container_width=True,
                    hide_index=True,
                    height=tbl_height,
                )
