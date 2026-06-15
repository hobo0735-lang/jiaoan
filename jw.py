import re
import time
import pandas as pd
import requests
import urllib3
import random

# 关闭由于跳过 SSL 证书验证而引发的警告提示
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ==================== 真实业务配置区域 ====================
INPUT_EXCEL = "input.xlsx"  # 输入的 Excel 文件名
OUTPUT_EXCEL = "output.xlsx"  # 导出的分类数据报表文件名

# 1. 替换为真实考务收费系统接口地址
TARGET_URL = "https://pay.exam.org.cn/api/c/list"

# 2. 还原真实的微信小程序通信请求头
HEADERS = {
    "Host": "pay.exam.org.cn",
    "Content-Type": "application/json",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/132.0.0.0 Safari/537.36 MicroMessenger/7.0.20.1781(0x6700143B) NetType/WIFI MiniProgramEnv/Windows WindowsWechat/WMPF WindowsWechat(0x63090a13) UnifiedPCWindowsWechat(0xf254193e) XWEB/19841",
    "xweb_xhr": "1",
    "Accept": "*/*",
    "Referer": "https://servicewechat.com/wxba8ebb0f6f10d40b/3/page-frame.html",
    "Accept-Encoding": "gzip, br",
    "Accept-Language": "zh-CN,zh;q=0.9"
}


# ============================================================


def batch_data_processing():
    print("自动化数据解析与分类报表生成任务开始...")

    try:
        # 读取整个 Excel，不设表头，将所有内容当作文本读取
        df_raw = pd.read_excel(INPUT_EXCEL, header=None, dtype=str)

        # 使用正则表达式匹配 18 位身份证号（兼容纯数字或带X的）
        id_pattern = re.compile(r'^\d{17}[\dX]$', re.IGNORECASE)

        query_ids = []
        # 全局扫描整个 Excel 的所有单元格
        for col in df_raw.columns:
            for val in df_raw[col].dropna():
                clean_val = str(val).strip()
                # 如果长得像身份证号，就加入待查询队列
                if id_pattern.match(clean_val) and clean_val not in query_ids:
                    query_ids.append(clean_val)

        if not query_ids:
            print("错误：在 input.xlsx 中未扫描到任何符合 18 位身份证格式的数据，请检查文件！")
            return

        print(f"智能扫描完毕！共提取到 {len(query_ids)} 个有效账号准备发起查询。")

    except Exception as e:
        print(f"读取或扫描输入 Excel 失败: {e}")
        return

    # 用于存放所有清洗解析后的结果记录
    final_report_rows = []

    # 2. 遍历执行网络请求与 JSON 结构化解析
    for index, clean_id in enumerate(query_ids, start=1):
        print(f"[{index}/{len(query_ids)}] 正在处理编号: {clean_id}...")

        # 动态截取后 6 位作为对应的密码参数
        password_derived = clean_id[-6:]

        # 构造 POST 请求体
        payload = {
            "account": clean_id,
            "password": password_derived
        }

        try:
            # 发起真实的 POST 网络请求
            response = requests.post(TARGET_URL, headers=HEADERS, json=payload, timeout=5, verify=False)

            if response.status_code == 200:
                response_json = response.json()
                print(f"   DEBUG 原始返回内容 -> {response_json}")

                data_list = response_json.get("data", [])

                if data_list and isinstance(data_list, list):
                    for record in data_list:
                        student_name = record.get("cname", "未知")
                        exam_subject = record.get("goods", "未知")
                        raw_amount = record.get("amount", 0)
                        batch_name = record.get("batchName", "未知")

                        actual_price = raw_amount / 100 if raw_amount > 0 else 0

                        # 核心修正 2：将对齐状态从 "YES" 改为系统真实返回的 "ALREADY"
                        status_text = "🟢 已缴费" if record.get("payState") == "ALREADY" else "🔴 未缴费"

                        report_row = {
                            "查询账号/凭证": clean_id,
                            "学生姓名": student_name,
                            "报考科目": exam_subject,
                            "应缴金额(元)": actual_price,
                            "缴费状态": status_text,
                            "考试批次": batch_name,
                            "数据核对时间": time.strftime("%Y-%m-%d %H:%M:%S")
                        }
                        final_report_rows.append(report_row)
                else:
                    final_report_rows.append({
                        "查询账号/凭证": clean_id,
                        "学生姓名": "无数据",
                        "报考科目": "无",
                        "应缴金额(元)": 0,
                        "缴费状态": "🔴 未缴费",
                        "考试批次": "无",
                        "数据核对时间": time.strftime("%Y-%m-%d %H:%M:%S")
                    })

            else:
                print(f"编号 {clean_id} 请求失败，状态码: {response.status_code}")
                final_report_rows.append({
                    "查询账号/凭证": clean_id,
                    "缴费状态": f"接口请求错误({response.status_code})"
                })

        except requests.exceptions.RequestException as e:
            print(f"编号 {clean_id} 通信异常: {e}")
            final_report_rows.append({
                "查询账号/凭证": clean_id,
                "缴费状态": "网络异常"
            })

        # ⏱每次循环强制休眠 1.5-3 秒
        time.sleep(random.uniform(1.5, 3.0))

    # 3. 将解析后的标准列表分类筛选，并写入具有多工作表的 Excel 中
    if final_report_rows:
        df_output = pd.DataFrame(final_report_rows)

        # 根据“缴费状态”拆分数据流
        df_paid = df_output[df_output["缴费状态"] == "🟢 已缴费"]
        df_unpaid = df_output[df_output["缴费状态"] != "🟢 已缴费"]

        try:
            with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
                df_paid.to_excel(writer, sheet_name="已缴费", index=False)
                df_unpaid.to_excel(writer, sheet_name="未缴费", index=False)

            print(f"\n 分类报表导出成功！")
            print(f"导出文件: {OUTPUT_EXCEL}")
            print(f"[已缴费] 工作表包含: {len(df_paid)} 条记录")
            print(f"[未缴费] 工作表包含: {len(df_unpaid)} 条记录")

        except Exception as e:
            print(f"导出分表 Excel 失败: {e}")
    else:
        print("未生成任何有效数据，放弃导出。")


if __name__ == "__main__":
    batch_data_processing()