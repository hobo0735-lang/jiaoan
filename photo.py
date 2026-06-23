import os
import re
import pandas as pd

# ==================== 业务配置区域 ====================
INPUT_EXCEL = "input2.xlsx"  # 输入的报名表文件名
OUTPUT_EXCEL = "照片.xlsx"  # 导出的名册分类文件名
FOLDER_PATH = "./照片文件夹"  # 存放照片的文件夹路径


# ============================================================

def batch_photo_matching():
    print("开始执行照片核验与三分流任务（含异常精细审计）...")

    if not os.path.exists(INPUT_EXCEL):
        print(f"错误：未找到输入文件 {INPUT_EXCEL}")
        return
    if not os.path.exists(FOLDER_PATH):
        print(f"错误：未找到照片文件夹 {FOLDER_PATH}")
        return

    # 1. 扫描照片文件夹
    valid_extensions = ('.jpg', '.jpeg', '.png', '.bmp', '.JPG', '.JPEG', '.PNG')
    try:
        photo_files = [f for f in os.listdir(FOLDER_PATH) if f.endswith(valid_extensions)]
        print(f" ➔ 成功扫描照片文件夹，读取到有效图片 {len(photo_files)} 张。")
    except Exception as e:
        print(f"读取照片文件夹失败: {e}")
        return

    # 2. 读取原始 Excel 并动态定位表头行
    try:
        df_raw = pd.read_excel(INPUT_EXCEL, header=None, dtype=str)
        if df_raw.empty:
            print("错误：input2.xlsx 为空表格。")
            return
    except Exception as e:
        print(f"读取输入 Excel 失败: {e}")
        return

    # 动态寻找包含核心特征关键词的行作为基准表头
    header_idx = 0
    for idx, row in df_raw.head(5).iterrows():
        row_str_list = row.dropna().astype(str).tolist()
        if any(re.search(r'姓名|名字|身份证|号码|序号', item) for item in row_str_list):
            header_idx = idx
            break

    # 提取表头并切分数据体
    header_row = df_raw.iloc[header_idx].astype(str).str.strip().tolist()
    df_data = df_raw.iloc[header_idx + 1:].copy()
    df_data.columns = header_row

    # 自动定位姓名列
    name_col = None
    for col in df_data.columns:
        if re.search(r'姓名|名字|name|学员|人员', str(col), re.IGNORECASE):
            name_col = col
            break

    if name_col is None:
        for col in df_data.columns:
            sample_vals = df_data[col].dropna().head(3).astype(str).tolist()
            if any(re.match(r'^[\u4e00-\u9fa5]{2,4}$', val) for val in sample_vals):
                name_col = col
                break
        if name_col is None:
            name_col = df_data.columns[0]

    print(f" ➔ 自动识别：表头位于第 {header_idx + 1} 行，姓名列锁定为 -> [{name_col}]")

    id_pattern = re.compile(r'^\d{17}[\dX]$', re.IGNORECASE)

    # 初始化三个分流容器
    has_photo_list = []
    no_photo_list = []
    anomaly_list = []

    # 3. 行向级双要素交集比对
    for _, row in df_data.iterrows():
        raw_name = str(row[name_col]).strip() if pd.notna(row[name_col]) else ""

        # 全表行向扫描提取当前行的身份证号
        row_id = ""
        for val in row.dropna():
            val_clean = str(val).strip()
            if id_pattern.match(val_clean):
                row_id = val_clean.upper()
                break

        # 严格过滤空行与表头冗余行
        if (raw_name == "" or re.match(r'^\d+$', raw_name)) and row_id == "":
            continue
        if raw_name in [str(name_col), "姓名", "名字", "name"] and row_id == "":
            continue

        # 分别检索满足姓名或身份证的独立照片集合
        name_matched_set = set()
        id_matched_set = set()

        for photo in photo_files:
            photo_name_pure = os.path.splitext(photo)[0].strip()

            # 姓名命中判定（限制长度大于1避免单字误触）
            if len(raw_name) > 1 and raw_name in photo_name_pure:
                name_matched_set.add(photo)

            # 身份证命中判定
            if row_id != "" and row_id in photo_name_pure:
                id_matched_set.add(photo)

        # 求双要素交集（即同时包含正确姓名和正确身份证的照片）
        both_matched_intersection = name_matched_set & id_matched_set

        row_dict = row.to_dict()

        # 核心三分流判定拓扑
        if both_matched_intersection:
            # 状态 1：存在照片同时满足姓名与身份证（归入 有照片）
            row_dict["照片核验状态"] = list(both_matched_intersection)[0]
            has_photo_list.append(row_dict)

        elif not name_matched_set and not id_matched_set:
            # 状态 2：两个要素在照片库里均无任何匹配（归入 无照片）
            row_dict["照片核验状态"] = "完全缺失"
            no_photo_list.append(row_dict)

        else:
            # 状态 3：属于剩下的单项匹配或冲突情况（归入 异常需要检查）
            diag_msgs = []
            if name_matched_set:
                diag_msgs.append(f"姓名仅匹配到:{','.join(name_matched_set)}")
            if id_matched_set:
                diag_msgs.append(f"身份证仅匹配到:{','.join(id_matched_set)}")

            row_dict["照片核验状态"] = " | ".join(diag_msgs) if diag_msgs else "信息单项不匹配"
            anomaly_list.append(row_dict)

    # 4. 封装 DataFrame 并保持输出列序一致
    out_columns = list(df_data.columns) + ["照片核验状态"]
    df_has = pd.DataFrame(has_photo_list, columns=out_columns)
    df_no = pd.DataFrame(no_photo_list, columns=out_columns)
    df_anomaly = pd.DataFrame(anomaly_list, columns=out_columns)

    # 5. 数据多工作表导出
    try:
        with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
            df_has.to_excel(writer, sheet_name="有照片", index=False)
            df_no.to_excel(writer, sheet_name="无照片", index=False)
            df_anomaly.to_excel(writer, sheet_name="异常需要检查", index=False)

        print(f"\n================ 严格三分流核验报告 ================")
        print(f" ➔ 成功分流导出至文件: {OUTPUT_EXCEL}")
        print(f" ➔ [有照片] 工作表记录: {len(df_has)} 条（双要素完全核验成功）")
        print(f" ➔ [无照片] 工作表记录: {len(df_no)} 条（两项特征皆无任何照片）")
        print(f" ➔ [异常需要检查] 工作表记录: {len(df_anomaly)} 条（单项错字或信息挂钩异常）")
        print(f"=====================================================")
    except Exception as e:
        print(f"导出 Excel 失败: {e}")


if __name__ == "__main__":
    batch_photo_matching()