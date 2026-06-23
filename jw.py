import re
import time
import pandas as pd
import requests
import urllib3
import random

# 关闭由于跳过 SSL 证书验证而引发的警告提示
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ==================== 业务配置区域 ====================
INPUT_EXCEL = "input.xlsx"  # 输入的 Excel 文件名
OUTPUT_EXCEL = "output.xlsx"  # 导出的分类数据报表文件名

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


# ============================================================


def batch_data_processing():
    print("自动化数据解析与分类报表生成任务开始...")

    input_names = []  # 原表第一列的姓名全集
    query_ids = []  # 待查身份证队列

    try:
        df_raw = pd.read_excel(INPUT_EXCEL, header=None, dtype=str)
        id_pattern = re.compile(r'^\d{17}[\dX]$', re.IGNORECASE)

        # 1. 固定抓取原表第一列（索引 0）的所有原始名字
        if not df_raw.empty and len(df_raw.columns) > 0:
            raw_names = df_raw[0].dropna().map(str).str.strip().tolist()
            # 仅过滤表头字样，保留所有原始姓名文本
            input_names = [n for n in raw_names if not re.search(r'姓名|name|名字|序号', n, re.IGNORECASE)]
        else:
            print("错误：input.xlsx 为空表格。")
            return

        # 2. 全局扫描提取身份证号用于接口爬取
        for col in df_raw.columns:
            for val in df_raw[col].dropna():
                clean_val = str(val).strip()
                if id_pattern.match(clean_val) and clean_val not in query_ids:
                    query_ids.append(clean_val)

        if not query_ids:
            print("错误：在 input.xlsx 中未扫描到任何符合 18 位身份证格式的数据。")
            return

    except Exception as e:
        print(f"读取输入 Excel 失败: {e}")
        return

    paid_report_rows = []  # 已缴费数据明细
    unpaid_report_rows = []  # 未缴费数据明细
    processed_names = set()  # 核心对账集合：记录成功归入前两张表（已缴费和未缴费）的学生姓名

    # 3. 网络请求与数据分类
    for index, clean_id in enumerate(query_ids, start=1):
        print(f"[{index}/{len(query_ids)}] 正在处理编号: {clean_id}...")
        password_derived = clean_id[-6:]
        payload = {
            "account": clean_id,
            "password": password_derived
        }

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

                        # 无论已缴费还是未缴费，只要接口成功返回了人名，就记录到已处理姓名集合中
                        if pay_state == "ALREADY":
                            report_row["缴费状态"] = "🟢 已缴费"
                            paid_report_rows.append(report_row)
                            processed_names.add(student_name)
                        else:
                            report_row["缴费状态"] = "🔴 未缴费"
                            unpaid_report_rows.append(report_row)
                            processed_names.add(student_name)
                else:
                    print(f"   提示: 编号 {clean_id} 接口返回 data 为空")
            else:
                print(f"   错误: 编号 {clean_id} 请求失败，状态码: {response.status_code}")

        except requests.exceptions.RequestException as e:
            print(f"   异常: 编号 {clean_id} 通信异常: {e}")

        time.sleep(random.uniform(1.5, 3.0))

    # ==================== 纯名字集合比对逻辑 ====================
    # 直接用原表第一列的总名册，剔除掉已经成功生成数据（存在于已缴费和未缴费工作表）的人名
    missing_names = [name for name in input_names if name not in processed_names]
    # 去除因原表重名或多次填写产生的重复记录，保持纯净名单
    missing_names = list(dict.fromkeys(missing_names))
    # ============================================================

    # 4. 构建 DataFrame 并写入具有 3 个工作表的 Excel
    df_paid = pd.DataFrame(paid_report_rows)
    df_unpaid = pd.DataFrame(unpaid_report_rows)
    df_missing = pd.DataFrame({"未成功学生姓名": missing_names})

    try:
        with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
            df_paid.to_excel(writer, sheet_name="已缴费", index=False)
            df_unpaid.to_excel(writer, sheet_name="未缴费", index=False)
            df_missing.to_excel(writer, sheet_name="未成功账号统计", index=False)

        print(f"\n================ 名字比对对账报告 ================")
        print(f"原表姓名列总人数: {len(input_names)} 人")
        print(f"已缴费工作表记录: {len(df_paid)} 条")
        print(f"未缴费工作表记录: {len(df_unpaid)} 条")
        print(f"未成功（在前两张表中缺失）人数: {len(df_missing)} 人")
        print(f"==================================================")

        if missing_names:
            print("缺失人员名单：")
            for name in missing_names:
                print(f"  - {name}")
        else:
            print("没有少人，第三张表已留空。")

    except Exception as e:
        print(f"导出 Excel 失败: {e}")


if __name__ == "__main__":
    batch_data_processing()