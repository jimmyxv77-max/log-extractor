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

LANG = {
    "ZH": {
        "title": "🏭 机台执行任务看板与工步追溯",
        "subtitle": "按机台平铺展示待执行任务 · 现场先选机台再选工单填报工步起止时间 · 自动映射 Run 1~4",
        "sidebar_header": "⚙️ 数据源与设置",
        "source_mode": "数据来源",
        "mode_upload": "上传 Excel 文件 (.xlsx / .xlsm)",
        "mode_local": "读取同目录默认文件 (Passdown 2027.xlsx)",
        "upload_label": "选择或拖拽 MPS Excel 文件",
        "local_found": "已检测到本地文件：",
        "local_missing": "当前目录未找到 Passdown 2027.xlsx，请切换为上传模式。",
        "fallback_sku": "机台未精确命中时允许按 SKU 兜底查找配方",
        "ref_date_label": "排产基准日期（默认今天，用于判断临近/超期）",
        "urgent_days_label": "临近预警提前天数",
        "prio_filter": "生产优先级筛选",
        "prio_all": "全部优先级",
        "prio_urgent_only": "🔥 仅看紧急（已超期 + 今日到期 + 临近）",
        "prio_overdue": "🔴 已超期 (Overdue)",
        "prio_due": "🟠 今日到期 / 进行中",
        "prio_soon": "🟡 临近计划预警",
        "prio_normal": "🟢 正常排期",
        "metric_urgent": "紧急优先(超期/临近)",
        "btn_run": "🚀 生成机台任务看板",
        "warn_no_file": "请先在左侧上传 Excel 文件，或确保本地存在 Passdown 2027.xlsx。",
        "err_missing_sheet": "缺少必要工作表：",
        "info_prompt": "👈 请在左侧确认数据源后，点击 **「🚀 生成机台任务看板」** 查看各机台待执行任务。",
        "filter_header": "🔍 机台与任务筛选（默认全部机台平铺展示）",
        "mc_multiselect": "筛选看板展示机台（留空 = 平铺全部目标机台）",
        "op_filter": "执行类型筛选",
        "op_all": "全部任务",
        "op_normal": "常规清洗 (Op 尾数为 0 → 4 步)",
        "op_reclean": "返工清洗 (Op 尾数非 0 → 2 步)",
        "status_filter": "配方匹配状态",
        "status_all": "全部状态",
        "status_matched": "已匹配到执行配方",
        "status_nomatch": "未找到配方 (No recipe)",
        "search_kw": "搜索 SKU / Order / Work Center",
        "metric_machines": "展示机台数",
        "metric_tasks": "待执行任务数",
        "metric_normal": "常规清洗 (4步)",
        "metric_reclean": "返工清洗 (2步)",
        "metric_norecipe": "缺配方",
        "btn_download_xlsx": "📥 导出分机台任务与工步追溯表 (.xlsx)",
        "trace_header": "⏱️ 现场工步时间填报区（先选机台 → 再选订单）",
        "trace_mc_select": "1. 选择操作机台",
        "trace_task_select": "2. 选择该机台待填报订单/工步任务",
        "operator_label": "执行人员 / 操作员",
        "note_label": "工步备注 / 异常说明",
        "btn_now_start": "▶ 设当前时间为开始",
        "btn_now_end": "⏹ 设当前时间为结束",
        "btn_save_trace": "💾 保存本单工步追溯记录",
        "btn_clear_task": "🗑️ 清空本单追溯记录",
        "saved_msg": "已保存工步追溯记录并同步至本地。",
        "cleared_msg": "已清空当前任务追溯记录。",
        "trace_table_title": "📑 已记录的工步追溯过程表单",
        "section_board": "📋 各机台待执行任务清单（平铺视图）",
    },
    "EN": {
        "title": "🏭 Machine Run Task Board & Step Traceability",
        "subtitle": "Flat machine task board · Select Machine first then Order for step start/end time · Map Run 1~4 by Op ending",
        "sidebar_header": "⚙️ Data Source & Settings",
        "source_mode": "Data Source",
        "mode_upload": "Upload Excel File (.xlsx / .xlsm)",
        "mode_local": "Use Local File (Passdown 2027.xlsx)",
        "upload_label": "Select or drag & drop MPS Excel file",
        "local_found": "Local file detected: ",
        "local_missing": "Passdown 2027.xlsx not found in current folder. Please upload a file.",
        "fallback_sku": "Fallback to SKU-only recipe lookup if M/C differs",
        "ref_date_label": "Reference Date (Default Today for Urgency)",
        "urgent_days_label": "Upcoming Alert Window (Days)",
        "prio_filter": "Schedule Priority",
        "prio_all": "All Priorities",
        "prio_urgent_only": "🔥 Urgent Only (Overdue + Due + Upcoming)",
        "prio_overdue": "🔴 Overdue",
        "prio_due": "🟠 Due Today / Active",
        "prio_soon": "🟡 Upcoming Alert",
        "prio_normal": "🟢 Scheduled",
        "metric_urgent": "Urgent Tasks",
        "btn_run": "🚀 Generate Task Board",
        "warn_no_file": "Please upload an Excel file in the sidebar or place Passdown 2027.xlsx locally.",
        "err_missing_sheet": "Missing required worksheet: ",
        "info_prompt": "👈 Confirm data source in the sidebar and click **'🚀 Generate Task Board'**.",
        "filter_header": "🔍 Filter Machines & Tasks (All machines flat by default)",
        "mc_multiselect": "Filter Machines on Board (Empty = Show All Target Machines)",
        "op_filter": "Execution Type",
        "op_all": "All Tasks",
        "op_normal": "Cleaning (Op ends in 0 → 4 steps)",
        "op_reclean": "Reclean (Op non-0 ending → 2 steps)",
        "status_filter": "Recipe Match Status",
        "status_all": "All",
        "status_matched": "Recipe Found",
        "status_nomatch": "No Recipe",
        "search_kw": "Search SKU / Order / Work Center",
        "metric_machines": "Machines Shown",
        "metric_tasks": "Total Tasks",
        "metric_normal": "Cleaning (4 Steps)",
        "metric_reclean": "Reclean (2 Steps)",
        "metric_norecipe": "No Recipe",
        "btn_download_xlsx": "📥 Export Tasks & Step Traceability (.xlsx)",
        "trace_header": "⏱️ Shop-Floor Step Time Entry (Select Machine → Select Order)",
        "trace_mc_select": "1. Select Machine",
        "trace_task_select": "2. Select Task / Order for This Machine",
        "operator_label": "Operator / PIC",
        "note_label": "Step Remarks / Notes",
        "btn_now_start": "▶ Now as Start",
        "btn_now_end": "⏹ Now as End",
        "btn_save_trace": "💾 Save Step Traceability",
        "btn_clear_task": "🗑️ Clear Task Trace",
        "saved_msg": "Step traceability saved locally.",
        "cleared_msg": "Task trace cleared.",
        "trace_table_title": "📑 Recorded Step Traceability Form",
        "section_board": "📋 Executable Tasks by Machine (Flat View)",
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


def calc_schedule_priority(plan_start_val, plan_end_val, ref_day: date, warn_days: int = 2) -> tuple[int, str, str, str]:
    """
    返回 (排序权重 rank, 简短标签 short_label, 优先级标签 label, 交期倒计时说明 delta_text)
    rank: 1=已超期, 2=今日到期/进行中, 3=临近计划(<=warn_days天), 4=正常排期, 5=无计划日期
    """
    d_start = parse_plan_date(plan_start_val)
    d_end = parse_plan_date(plan_end_val)
    if d_start is None and d_end is None:
        return 5, "⚪ 无日期", "⚪ P5-无日期", "-"

    target_end = d_end if d_end is not None else d_start
    target_start = d_start if d_start is not None else d_end

    if ref_day > target_end:
        overdue_d = (ref_day - target_end).days
        return 1, "🔴 P1", "🔴 P1-超期", f"超期 {overdue_d} 天"

    if target_start <= ref_day <= target_end:
        rem_d = (target_end - ref_day).days
        if rem_d == 0:
            return 2, "🟠 P2", "🟠 P2-今日/进行", "今日截止"
        return 2, "🟠 P2", "🟠 P2-今日/进行", f"剩 {rem_d} 天截止"

    days_to_start = (target_start - ref_day).days
    if days_to_start <= warn_days:
        return 3, "🟡 P3", "🟡 P3-临近", f"{days_to_start} 天后开始"

    return 4, "🟢 P4", "🟢 P4-正常", f"{days_to_start} 天后开始"


def clean_step_name(val, step_no: int) -> str:
    if val is None:
        return f"Step {step_no} (No Recipe)"
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "nat"):
        return f"Step {step_no} (No Recipe)"
    return s


def make_task_uid(mc: str, order: object, sku: object, op: object, d_row: object, idx: int) -> str:
    return f"{mc}|{order}|{sku}|{op}|{d_row}|{idx}"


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


def process_tasks(file_bytes: bytes, allow_sku_fallback: bool = True, ref_day: date | None = None, warn_days: int = 2):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    try:
        for req in ("MPS pulled data", "WC VS MC", "Data"):
            if req not in wb.sheetnames:
                raise ValueError(f"{req} (Available: {', '.join(wb.sheetnames)})")

        target_patterns = load_wc_target_machines(wb["WC VS MC"])
        data_lookup = load_data_sheet(wb["Data"], start_row=12)
        ws_mps = wb["MPS pulled data"]

        if ref_day is None:
            ref_day = datetime.now().date()
        all_tasks = []
        machine_tasks: dict[str, list[dict]] = {}
        seq_counter = 0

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

                if not use_entries:
                    use_entries = [{}]

                for d_entry in use_entries:
                    seq_counter += 1
                    if op_zero:
                        r1, r2, r3, r4 = d_entry.get("G"), d_entry.get("J"), d_entry.get("M"), d_entry.get("P")
                    else:
                        r1, r2, r3, r4 = d_entry.get("V"), d_entry.get("Y"), None, None

                    prio_rank, prio_short, prio_label, sched_delta = calc_schedule_priority(
                        plan_start, plan_end, ref_day=ref_day, warn_days=warn_days
                    )
                    uid = make_task_uid(mc_norm, order_val, sku_val, op_val, d_entry.get("data_row"), seq_counter)
                    rec = {
                        "Task_UID": uid,
                        "Priority Rank": prio_rank,
                        "Priority Short": prio_short,
                        "Priority": prio_label,
                        "Schedule Delta": sched_delta,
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
                    }
                    all_tasks.append(rec)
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
    finally:
        wb.close()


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

with st.sidebar:
    lang = st.radio("Language / 界面语言", ["ZH", "EN"], horizontal=True)
    T = LANG[lang]
    st.header(T["sidebar_header"])

    local_exists = os.path.exists("Passdown 2027.xlsx")
    mode = st.radio(
        T["source_mode"],
        [T["mode_upload"], T["mode_local"]],
        index=1 if local_exists else 0,
    )

    file_bytes = None
    if mode == T["mode_upload"]:
        up = st.file_uploader(T["upload_label"], type=["xlsx", "xlsm"])
        if up is not None:
            file_bytes = up.getvalue()
    else:
        if local_exists:
            st.success(f"{T['local_found']} `Passdown 2027.xlsx`")
            with open("Passdown 2027.xlsx", "rb") as f:
                file_bytes = f.read()
        else:
            st.warning(T["local_missing"])

    allow_fallback = st.checkbox(T["fallback_sku"], value=True)
    ref_date_input = st.date_input(T["ref_date_label"], value=datetime.now().date())
    warn_days_input = st.number_input(T["urgent_days_label"], min_value=0, max_value=14, value=2, step=1)
    run_btn = st.button(T["btn_run"], type="primary", use_container_width=True)

st.title(T["title"])
st.caption(T["subtitle"])

cur_param_sig = (ref_date_input.isoformat(), int(warn_days_input), bool(allow_fallback))
need_refresh = (
    run_btn
    or ("board_data" not in st.session_state and file_bytes is not None)
    or ("board_data" in st.session_state and file_bytes is not None and st.session_state["board_data"].get("param_sig") != cur_param_sig)
)

if need_refresh:
    if file_bytes is None:
        st.warning(T["warn_no_file"])
    else:
        try:
            df_all, machine_tasks = process_tasks(
                file_bytes,
                allow_sku_fallback=allow_fallback,
                ref_day=ref_date_input,
                warn_days=int(warn_days_input),
            )
            st.session_state["board_data"] = {
                "df_all": df_all,
                "machine_tasks": machine_tasks,
                "ts": datetime.now().strftime("%Y%m%d_%H%M%S"),
                "param_sig": cur_param_sig,
            }
        except ValueError as ve:
            st.error(f"{T['err_missing_sheet']} {ve}")
        except Exception as e:
            st.exception(e)

if "board_data" not in st.session_state:
    st.info(T["info_prompt"])
else:
    data = st.session_state["board_data"]
    df_all: pd.DataFrame = data["df_all"]
    all_mc_names = sorted(data["machine_tasks"].keys())

    with st.container(border=True):
        st.subheader(T["filter_header"])
        fc1, fc2, fc3, fc4, fc5 = st.columns([2.4, 2.2, 2.0, 1.8, 2.0])
        with fc1:
            selected_mcs = st.multiselect(
                T["mc_multiselect"],
                options=all_mc_names,
                default=[],
                placeholder="All Machines (显示全部机台)",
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
        st.caption(
            f"📌 **优先级说明（已按优先级自动置顶排序）**："
            f"`🔴 P1-超期`（已过 Plan End） ｜ "
            f"`🟠 P2-今日/进行`（当前处于计划起止窗口内） ｜ "
            f"`🟡 P3-临近`（距 Plan Start ≤ {int(warn_days_input)} 天） ｜ "
            f"`🟢 P4-正常`（距 Plan Start > {int(warn_days_input)} 天）"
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

    m1, m2, m3, m4, m5, m6, m7 = st.columns([1.0, 1.0, 1.3, 1.1, 1.1, 1.0, 2.3])
    m1.metric(T["metric_machines"], len(target_show_mcs))
    m2.metric(T["metric_tasks"], len(filtered_df))
    urgent_cnt = int(filtered_df["Priority Rank"].isin([1, 2, 3]).sum()) if not filtered_df.empty else 0
    m3.metric(T["metric_urgent"], urgent_cnt)
    m4.metric(T["metric_normal"], int((filtered_df["Step Count"] == 4).sum()) if not filtered_df.empty else 0)
    m5.metric(T["metric_reclean"], int((filtered_df["Step Count"] == 2).sum()) if not filtered_df.empty else 0)
    m6.metric(T["metric_norecipe"], int((filtered_df["Recipe Status"] == "No recipe").sum()) if not filtered_df.empty else 0)
    with m7:
        st.write("")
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
            st.caption("当前筛选条件下没有可选任务。")
        else:
            avail_mcs = sorted(filtered_df["Machine"].unique().tolist())
            # 机台快捷按钮条 + 下拉框，现场人员一眼点选自己的机台
            st.caption("快捷切换机台：")
            btn_cols = st.columns(min(len(avail_mcs), 9))
            if "active_trace_mc" not in st.session_state or st.session_state["active_trace_mc"] not in avail_mcs:
                st.session_state["active_trace_mc"] = avail_mcs[0]

            for idx_m, mc_code in enumerate(avail_mcs):
                col_target = btn_cols[idx_m % len(btn_cols)]
                cnt_m = int((filtered_df["Machine"] == mc_code).sum())
                done_m = sum(
                    1
                    for u in filtered_df[filtered_df["Machine"] == mc_code]["Task_UID"]
                    if u in st.session_state["traces"]
                )
                is_cur = (st.session_state["active_trace_mc"] == mc_code)
                if col_target.button(
                    f"{'✅ ' if is_cur else ''}{mc_code} ({done_m}/{cnt_m})",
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
                tr_badge = "✅已填" if u in st.session_state["traces"] else "⏳未填"
                qty_disp = r['Qty'] if pd.notna(r['Qty']) else '-'
                step_tag = f"{r['Step Count']}步"
                return (
                    f"[{tr_badge}] {r['Priority Short']} | Order:{r['Order']} | SKU:{r['SKU']} | "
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

            qty_cur_disp = cur_task['Qty'] if pd.notna(cur_task['Qty']) else '-'
            st.info(
                f"优先级：**{cur_task['Priority']}** ｜ 机台：**{cur_task['Machine']}** ｜ 订单：**{cur_task['Order']}** ｜ "
                f"SKU：**{cur_task['SKU']}** ｜ Qty：**{qty_cur_disp}** ｜ Op：**{cur_task['Op']}**（{cur_task['Task Type']}）｜ "
                f"计划时间：**{cur_task['Plan Start'] or '-'} ~ {cur_task['Plan End'] or '-'}**"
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

                sc1, sc2, sc3, sc4, sc5, sc6 = st.columns([1.8, 2.1, 1.1, 2.1, 1.1, 1.8])
                with sc1:
                    st.markdown(f"**Step {s_idx}**\n`{st_name}`")
                with sc2:
                    st.text_input(
                        "真实开始",
                        key=start_state_key,
                        placeholder="YYYY-MM-DD HH:MM:SS",
                        on_change=_persist_current_task_trace,
                    )
                with sc3:
                    st.write("")
                    st.button(
                        T["btn_now_start"],
                        key=f"btn_s_{s_key_prefix}",
                        use_container_width=True,
                        on_click=_set_now_start,
                    )
                with sc4:
                    st.text_input(
                        "真实结束",
                        key=end_state_key,
                        placeholder="YYYY-MM-DD HH:MM:SS",
                        on_change=_persist_current_task_trace,
                    )
                with sc5:
                    st.write("")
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
                    st.caption(f"↳ Step {s_idx} 耗时: **{dur_min} 分钟**")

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
            st.caption("暂无已保存的工步追溯记录。")
        else:
            st.dataframe(df_trace_now, use_container_width=True, hide_index=True)
            st.download_button(
                label="📄 导出工步追溯过程表单 (.csv)",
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
            "清单区机台筛选（默认全部机台平铺）",
            options=target_show_mcs,
            default=[],
            key="board_section_mc_filter",
            placeholder="全部机台 (All)",
        )

    board_mcs = board_mc_filter if board_mc_filter else target_show_mcs

    # 参照机台页页眉列序：Work Center, Order, SKU, Qty, Op, Plan Start, Plan End, Run 1~4 + 状态/来源机台
    display_cols = [
        "Priority", "Work Center", "Order", "SKU", "Qty", "Op",
        "Plan Start", "Plan End", "Schedule Delta",
        "Run 1", "Run 2", "Run 3", "Run 4",
        "Recipe Status", "Source M/C",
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
            h_left, h_right = st.columns([2.0, 5.2])
            with h_left:
                st.markdown(f"### 🖥️ `{mc}`")
            with h_right:
                st.markdown(
                    f"**共 {total_cnt} 单** ｜ "
                    f"🔥 紧急/临近: **`{urgent_mc_cnt}`** ｜ "
                    f"**总 Qty: `{total_qty_str}`** ｜ "
                    f"常规(4步): `{clean_cnt}` ｜ "
                    f"返工(2步): `{reclean_cnt}` ｜ "
                    f"缺配方: `{norecipe_cnt}`"
                )

            if total_cnt == 0:
                st.caption("当前无任务。")
            else:
                tbl_height = min(460, max(120, 38 + total_cnt * 35))
                st.dataframe(
                    mc_df[display_cols],
                    use_container_width=True,
                    hide_index=True,
                    height=tbl_height,
                )