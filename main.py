import io
import os
import re
import time
import random
import pandas as pd
import requests
import urllib3
import streamlit as st

# 关闭 SSL 证书验证警告
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ==================== 全局常量配置 ====================
TARGET_URL = "https://pay.exam.org.cn/api/c/list"
HEADERS = {
    "Host": "pay.exam.org.cn",
    "Content-Type": "application/json",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/132.0.0.0 Safari/537.36 MicroMessenger/7.0.20.1781(0x6700143B) NetType/WIFI MiniProgramEnv/Windows WindowsWechat/WMPF WindowsWechat(0x63090a13) UnifiedPCWindowsWechat(0xf254193e) XWEB/19841",
    "Accept": "*/*",
    "Referer": "https://servicewechat.com/wxba8ebb0f6f10d40b/3/page-frame.html",
    "Accept-Encoding": "gzip, br",
    "Accept-Language": "zh-CN,zh;q=0.9"
}


# ==================== 核心业务函数（缴费查询） ====================
def run_jw_process(uploaded_file, log_area):
    log_area.info("正在解析上传的 Excel 文件...")
    try:
        df_raw = pd.read_excel(uploaded_file, header=None, dtype=str)
        id_pattern = re.compile(r'^\d{17}[\dX]$', re.IGNORECASE)

        if not df_raw.empty and len(df_raw.columns) > 0:
            raw_names = df_raw[0].dropna().map(str).str.strip().tolist()
            input_names = [n for n in raw_names if not re.search(r'姓名|name|名字|序号', n, re.IGNORECASE)]
        else:
            log_area.error("错误：上传的表格为空。")
            return None

        query_ids = []
        for col in df_raw.columns:
            for val in df_raw[col].dropna():
                clean_val = str(val).strip()
                if id_pattern.match(clean_val) and clean_val not in query_ids:
                    query_ids.append(clean_val)

        if not query_ids:
            log_area.error("错误：未扫描到任何符合 18 位身份证格式的数据。")
            return None

    except Exception as e:
        log_area.error(f"读取 Excel 失败: {e}")
        return None

    paid_report_rows = []
    unpaid_report_rows = []
    processed_names = set()

    progress_bar = st.progress(0)
    total_ids = len(query_ids)

    for index, clean_id in enumerate(query_ids, start=1):
        log_area.text(f"[{index}/{total_ids}] 正在请求接口校验身份证: {clean_id}")
        progress_bar.progress(index / total_ids)

        password_derived = clean_id[-6:]
        payload = {"account": clean_id, "password": password_derived}

        try:
            response = requests.post(TARGET_URL, headers=HEADERS, json=payload, timeout=5, verify=False)
            if response.status_code == 200:
                response_json = response.json()
                data_list = response_json.get("data", [])

                if data_list and isinstance(data_list, list):
                    for record in data_list:
                        student_name = str(record.get("cname", "未知")).strip()
                        exam_subject = record.get("goods", "未知")
                        raw_amount = record.get("amount", 0)
                        batch_name = record.get("batchName", "未知")
                        actual_price = raw_amount / 100 if raw_amount > 0 else 0
                        pay_state = record.get("payState")

                        report_row = {
                            "查询账号/凭证": clean_id,
                            "学生姓名": student_name,
                            "报考科目": exam_subject,
                            "应缴金额(元)": actual_price,
                            "考试批次": batch_name,
                            "数据核对时间": time.strftime("%Y-%m-%d %H:%M:%S")
                        }

                        if pay_state == "ALREADY":
                            report_row["缴费状态"] = "🟢 已缴费"
                            paid_report_rows.append(report_row)
                            processed_names.add(student_name)
                        else:
                            report_row["缴费状态"] = "🔴 未缴费"
                            unpaid_report_rows.append(report_row)
                            processed_names.add(student_name)
        except Exception as e:
            st.warning(f"身份证 {clean_id} 请求异常: {e}")

        time.sleep(random.uniform(1.5, 3.0))

    missing_names = [name for name in input_names if name not in processed_names]
    missing_names = list(dict.fromkeys(missing_names))

    df_paid = pd.DataFrame(paid_report_rows)
    df_unpaid = pd.DataFrame(unpaid_report_rows)
    df_missing = pd.DataFrame({"未成功学生姓名": missing_names})

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_paid.to_excel(writer, sheet_name="已缴费", index=False)
        df_unpaid.to_excel(writer, sheet_name="未缴费", index=False)
        df_missing.to_excel(writer, sheet_name="未成功账号统计", index=False)

    log_area.success(
        f"处理完成！原表姓名数: {len(input_names)} | 已缴: {len(df_paid)} | 未缴: {len(df_unpaid)} | 缺失: {len(df_missing)}")
    return output.getvalue()


# ==================== 核心业务函数（照片核验） ====================
def run_photo_process(uploaded_excel, uploaded_photos, log_area):
    if not uploaded_photos:
        log_area.error("错误：未上传任何照片文件。")
        return None

    photo_files = [f.name for f in uploaded_photos]
    log_area.info(f"成功载入上传的照片 {len(photo_files)} 张。开始解析 Excel...")

    try:
        df_raw = pd.read_excel(uploaded_excel, header=None, dtype=str)
        if df_raw.empty:
            log_area.error("错误：上传的 Excel 为空。")
            return None
    except Exception as e:
        log_area.error(f"读取 Excel 失败: {e}")
        return None

    header_idx = 0
    for idx, row in df_raw.head(5).iterrows():
        row_str_list = row.dropna().astype(str).tolist()
        if any(re.search(r'姓名|名字|身份证|号码|序号', item) for item in row_str_list):
            header_idx = idx
            break

    header_row = df_raw.iloc[header_idx].astype(str).str.strip().tolist()
    df_data = df_raw.iloc[header_idx + 1:].copy()
    df_data.columns = header_row

    name_col = None
    for col in df_data.columns:
        if re.search(r'姓名|名字|name|学员|人员', str(col), re.IGNORECASE):
            name_col = col
            break
    if name_col is None:
        name_col = df_data.columns[0]

    log_area.text(f"自动锁定姓名列 -> [{name_col}]，开始进行双要素交集比对...")
    id_pattern = re.compile(r'^\d{17}[\dX]$', re.IGNORECASE)

    has_photo_list, no_photo_list, anomaly_list = [], [], []

    for _, row in df_data.iterrows():
        raw_name = str(row[name_col]).strip() if pd.notna(row[name_col]) else ""
        row_id = ""
        for val in row.dropna():
            val_clean = str(val).strip()
            if id_pattern.match(val_clean):
                row_id = val_clean.upper()
                break

        if (raw_name == "" or re.match(r'^\d+$', raw_name)) and row_id == "":
            continue

        name_matched_set = set()
        id_matched_set = set()

        for photo in photo_files:
            photo_name_pure = os.path.splitext(photo)[0].strip()
            if len(raw_name) > 1 and raw_name in photo_name_pure:
                name_matched_set.add(photo)
            if row_id != "" and row_id in photo_name_pure:
                id_matched_set.add(photo)

        both_matched_intersection = name_matched_set & id_matched_set
        row_dict = row.to_dict()

        if both_matched_intersection:
            row_dict["照片核验状态"] = list(both_matched_intersection)[0]
            has_photo_list.append(row_dict)
        elif not name_matched_set and not id_matched_set:
            row_dict["照片核验状态"] = "完全缺失"
            no_photo_list.append(row_dict)
        else:
            diag_msgs = []
            if name_matched_set:
                diag_msgs.append(f"姓名仅匹配到:{','.join(name_matched_set)}")
            if id_matched_set:
                diag_msgs.append(f"身份证仅匹配到:{','.join(id_matched_set)}")
            row_dict["照片核验状态"] = " | ".join(diag_msgs) if diag_msgs else "信息单项不匹配"
            anomaly_list.append(row_dict)

    out_columns = list(df_data.columns) + ["照片核验状态"]
    df_has = pd.DataFrame(has_photo_list, columns=out_columns)
    df_no = pd.DataFrame(no_photo_list, columns=out_columns)
    df_anomaly = pd.DataFrame(anomaly_list, columns=out_columns)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_has.to_excel(writer, sheet_name="有照片", index=False)
        df_no.to_excel(writer, sheet_name="无照片", index=False)
        df_anomaly.to_excel(writer, sheet_name="异常需要检查", index=False)

    log_area.success(f"核验完成！有照片: {len(df_has)} | 无照片: {len(df_no)} | 异常: {len(df_anomaly)}")
    return output.getvalue()


# ==================== Streamlit UI 界面展现 ====================
st.set_page_config(page_title="自动化数据处理工具箱", layout="centered")
st.title("🛠自动化数据处理工具箱")
st.caption("基于本地底层代码封装，支持动态上传与一键分析导出")

tab1, tab2 = st.tabs(["CEAC 缴费状态查询", "报名照片流转核验"])

with tab1:
    st.header("CEAC 缴费状态查询")
    st.markdown("上传包含学生身份证的原始 Excel 名单，系统将自动发起批量对账。")
    jw_file = st.file_uploader("请上传输入的 Excel 文件", type=["xlsx", "xls"], key="jw_upload")

    jw_log = st.empty()
    if jw_file is not None:
        if st.button("开始批量对账查询", key="btn_jw"):
            result_bytes = run_jw_process(jw_file, jw_log)
            if result_bytes:
                st.download_button(
                    label="下载对账分类报表 (output.xlsx)",
                    data=result_bytes,
                    file_name="output_缴费查询结果.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

with tab2:
    st.header("报名照片核验与三分流")
    st.markdown("上传报名表 Excel 以及照片文件夹内的所有照片，系统将自动审计匹配完整度。")
    photo_excel = st.file_uploader("请上传输入的名单 Excel 文件", type=["xlsx", "xls"], key="photo_ex_upload")
    photo_images = st.file_uploader("请选择并上传照片文件（支持多选/批量拖入）", type=["jpg", "jpeg", "png", "bmp"],
                                    accept_multiple_files=True, key="photo_img_upload")

    photo_log = st.empty()
    if photo_excel is not None and photo_images:
        if st.button("开始照片严格审计", key="btn_photo"):
            result_bytes = run_photo_process(photo_excel, photo_images, photo_log)
            if result_bytes:
                st.download_button(
                    label="下载照片核验名册 (照片.xlsx)",
                    data=result_bytes,
                    file_name="照片核验分流结果.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )