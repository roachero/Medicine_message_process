import re
import pandas as pd
from pathlib import Path
import xlwings as xw

# ================== 配置区 ==================
OUTPUT_FILE = r"E:\标本\pdac.xlsx"          # 主表路径
BASE_INPUT_DIR = r"E:\标本\pdac"           # 患者文件夹父目录
SHEET_INDEX = 0                            # 读取第几个工作表（0 = 第一个）

# 忽略的项目
IGNORE_ITEMS = {"备注", "单位", "参考范围", "检测时间", "样本类型", ""}

# ================== 项目名称映射字典 ==================
ALIAS_MAP = {
    # 肿瘤标志物
    "甲胎蛋白": "甲胎蛋白",
    "癌胚抗原": "癌胚抗原",
    "糖类抗原CA19-9": "糖类抗原19-9",
    "糖类抗原CA125": "糖类抗原CA125",
    "糖类抗原CA72-4": "糖类抗原72-4",
    "糖类抗原CA15-3": "糖类抗原15-3",
    "糖类抗原CA50": "糖类抗原50",
    "糖类抗原CA242": "糖类抗原242",
    "CYFRA21-1": "CYFRA21-1",
    # 肝功能
    "总胆红素(干片法)": "总胆红素",
    "直接胆红素(干片法)": "直接胆红素",
    "总胆红素": "总胆红素",
    "直接胆红素": "直接胆红素",
    "碱性磷酸酶(干片法)": "碱性磷酸酶",
    "谷丙转氨酶(干片法)": "谷丙转氨酶",
    "谷草转氨酶(干片法)": "谷草转氨酶",
    "碱性磷酸酶": "碱性磷酸酶",
    "谷丙转氨酶": "谷丙转氨酶",
    "谷草转氨酶": "谷草转氨酶",
    "乳酸脱氢酶": "乳酸脱氢酶",
    "GGT（干片法）": "谷氨酰转肽酶",
    "GGT": "谷氨酰转肽酶",
    "r-谷氨酰转肽酶": "谷氨酰转肽酶",
    "总蛋白（干片法）": "总蛋白",
    "白蛋白(干片法)": "白蛋白",
    "球蛋白(干片法)": "球蛋白",
    "白球比例": "白球比例",
    "前白蛋白": "前白蛋白",
    # 肾功能 & 代谢
    "尿素氮": "尿素",
    "尿素氮(干片法)": "尿素",
    "肌酐": "肌酐",
    "肌酐(干片法)": "肌酐",
    "尿酸": "尿酸",
    "尿酸(干片法)": "尿酸",
    "葡萄糖(干片法)": "葡萄糖",
    "葡萄糖": "葡萄糖",
    "总胆固醇": "总胆固醇",
    "甘油三脂": "甘油三酯",
    "高密度脂蛋白": "高密度脂蛋白",
    "低密度脂蛋白": "低密度脂蛋白",
    # 电解质
    "钠(干片法)": "钠",
    "钾(干片法)": "钾",
    "氯(干片法)": "氯",
    "镁(干片法)": "镁",
    "钙(干片法)": "钙",
    "磷(干片法)": "磷",
    "钠": "钠",
    "钾": "钾",
    "氯": "氯",
    "镁": "镁",
    "磷": "磷",
    # 炎症
    "CRP": "C反应蛋白",
    # 血常规 - %
    "中性粒细胞%": "中性粒细胞%",
    "淋巴细胞%": "淋巴细胞%",
    "单核细胞%": "单核细胞%",
    "嗜酸粒细胞%": "嗜酸性细胞%",
    "嗜碱粒细胞%": "嗜碱性细胞%",
    # 血常规 - 绝对值
    "中性粒细胞绝对值": "中性粒细胞数",
    "淋巴细胞绝对值": "淋巴细胞数",
    "单核细胞绝对值": "单核细胞数",
    "嗜酸粒细胞绝对值": "嗜酸性细胞数",
    "嗜碱粒细胞绝对值": "嗜碱性细胞数",
    # 红细胞 & 血小板参数
    "平均红细胞体积": "平均RBC体积",
    "平均血红蛋白量": "RBC平均HGB",
    "平均血红蛋白浓度": "平均HGB浓度",
    "红细胞分布宽度(CV)": "RBC分布宽度-CV",
    "红细胞分布宽度(SD)": "RBC分布宽度-SD",
    "血小板压积": "血小板压积",
    "平均血小板体积": "平均PLT容积",
    "血小板分布宽度": "PLT分布宽度",
    "白细胞计数": "白细胞计数",
    "红细胞计数": "红细胞计数",
    "血红蛋白": "血红蛋白",
    "红细胞压积": "红细胞压积",
    "血小板计数": "血小板计数",
    # 凝血
    "凝血酶原时间": "凝血酶原时间",
    "纤维蛋白原": "纤维蛋白原",
    "部分凝血活酶时间": "部分凝血活酶时间",
    "凝血酶时间": "凝血酶时间",
    "INR": "PT-INR",
    "凝血酶原时间INR": "PT-INR",
    "D-D二聚体": "D二聚体",
    "纤维蛋白(原)降解产物": "FDP",
    #其他
    "皮质醇":"皮质醇(nmol/L)",
}

# ================== 使用 xlwings 读取 Excel ==================
def read_excel_with_xlwings(filepath, sheet_index=0, project_col=2, result_col=3):
    """
    使用本地 Excel 应用读取 .xlsx 文件（兼容 WPS/损坏文件）
    :param filepath: 文件路径
    :param sheet_index: 工作表索引（0 起始）
    :param project_col: 项目名称列索引（0 起始，2 = 第3列）
    :param result_col: 结果列索引（3 = 第4列）
    """
    app = None
    try:
        # 启动 Excel 后台进程（不可见）
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False

        wb = app.books.open(filepath)
        ws = wb.sheets[sheet_index]

        # 读取整个使用区域
        used_range = ws.used_range
        if used_range is None:
            raise ValueError("工作表为空")

        data = used_range.options(ndim=2).value  # 返回二维列表
        wb.close()

        if not data or len(data) == 0:
            raise ValueError("无有效数据")

        # 转为 DataFrame
        df_raw = pd.DataFrame(data)

        # 检查列索引
        if project_col >= df_raw.shape[1] or result_col >= df_raw.shape[1]:
            raise ValueError(f"列索引超出范围（总列数: {df_raw.shape[1]}）")

        df_clean = pd.DataFrame({
            '项目名称': df_raw.iloc[:, project_col],
            '结果': df_raw.iloc[:, result_col]
        })
        df_clean.dropna(subset=['项目名称'], inplace=True)
        return df_clean

    except Exception as e:
        raise e
    finally:
        if app:
            try:
                app.quit()
            except:
                pass  # 忽略退出错误

# ================== 主处理函数 ==================
def fill_pdac_with_xlwings():
    base_path = Path(BASE_INPUT_DIR)
    output_path = Path(OUTPUT_FILE)

    # 检查主表
    if not output_path.exists():
        print(f"❌ 主表不存在: {OUTPUT_FILE}")
        return

    # 检查数据目录
    if not base_path.exists() or not base_path.is_dir():
        print(f"❌ 数据目录不存在: {BASE_INPUT_DIR}")
        return

    # 读取主表
    df_main = pd.read_excel(OUTPUT_FILE)
    if '编号' not in df_main.columns:
        print("❌ 主表缺少 '编号' 列！")
        return

    df_main['编号'] = pd.to_numeric(df_main['编号'], errors='coerce')
    existing_columns = set(df_main.columns)
    updated_patients = 0

    print(f"📁 扫描患者文件夹（位于: {base_path}）...")

    for folder in base_path.iterdir():
        if not folder.is_dir() or not re.fullmatch(r"\d+", folder.name):
            continue

        n = int(folder.name)
        target_rows = df_main[df_main['编号'] == n]
        if target_rows.empty:
            print(f"  ⚠️ 主表中无编号 {n}，跳过文件夹 {folder.name}")
            continue

        all_results = {}
        for excel_file in folder.glob("*.xlsx"):
            try:
                print(f"  📄 正在读取: {excel_file.name}")
                df_sub = read_excel_with_xlwings(
                    excel_file,
                    sheet_index=SHEET_INDEX,
                    project_col=2,   # 第3列：项目名称
                    result_col=3     # 第4列：结果
                )
                print(f"    成功读取 {len(df_sub)} 行数据")

                for _, row in df_sub.iterrows():
                    raw_name = str(row['项目名称']).strip()
                    if raw_name in IGNORE_ITEMS:
                        continue

                    # 确定目标列
                    target_col = None
                    if raw_name in existing_columns:
                        target_col = raw_name
                    elif raw_name in ALIAS_MAP:
                        mapped = ALIAS_MAP[raw_name]
                        if mapped in existing_columns:
                            target_col = mapped
                        else:
                            print(f"    🔍 映射 '{raw_name}' → '{mapped}'，但主表无此列")
                    else:
                        print(f"    ❓ 无法匹配项目: '{raw_name}'")

                    if target_col:
                        all_results[target_col] = row['结果']

            except Exception as e:
                print(f"    ❌ 读取失败: {e}")

        if all_results:
            row_idx = target_rows.index[0]
            filled = 0
            for col, val in all_results.items():
                df_main.at[row_idx, col] = val
                filled += 1
            updated_patients += 1
            print(f"✅ 患者 {n}：填充 {filled} 项")

    # 保存结果
    print(f"\n💾 正在保存主表到: {OUTPUT_FILE}")
    df_main.to_excel(OUTPUT_FILE, index=False)
    print(f"\n🎉 完成！共更新 {updated_patients} 个患者。")

# ================== 运行入口 ==================
if __name__ == "__main__":
    fill_pdac_with_xlwings()