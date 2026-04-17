import streamlit as st
import pandas as pd
import numpy as np

st.set_page_config(page_title="产品销售统计表（金重区间匹配）", layout="wide")
st.title("📦 产品销售统计表（支持金重区间匹配）")
st.markdown("""
上传两个 Excel 文件：
1. **销售明细表**：必须包含以下列：
   - `饰品分类`（培育类 / K金类 / 钻饰类）
   - `货号`（唯一标识）
   - `设计款号`、`款号`（两个款号字段）
   - `主成色`
   - `主石重`（培育类、钻饰类使用）
   - `金重`（数值，K金类使用）
   - **`销售类型`**：值为“销售”或“销退”，用于计算净销售数量（销售+1，销退-1），并分别统计正向和逆向数量。
   - **`发货时间`**：日期时间格式，用于计算销售月数（统计该组销售记录所跨越的不同自然月数量，例如1月、2月、3月计为3个月）。

2. **查询任务表**：指定要查询的条件，包含列：
   - `设计款号`（必填，即使某些模式不使用）
   - `款名`（产品名称，必填）
   - `款号`（若使用款号模式则必填，在“设计款号+主成色+金重范围”模式下也必填）
   - `模式`：可选 `仅设计款号`、`仅款号`、`设计款号+主成色`、`设计款号+主成色+金重范围`
   - `主成色`（当模式需要时必填）
   - `金重`（当模式为 `设计款号+主成色+金重范围` 时必填，数值，目标金重）
   - `金重范围`（当模式为 `设计款号+主成色+金重范围` 时必填，数值，允许误差）

注意：
- `仅设计款号`和`仅款号`模式统计该款号下的净销售数量、正向销售数量、逆向销售数量，不再区分主成色和规格。
- `设计款号+主成色`模式会分别统计培育类、钻饰类（按主石重分组）和K金类（不分组），每类输出净数量、正向数量、逆向数量，并计算该类别的销售月数（不同自然月数量）。
- `设计款号+主成色+金重范围`模式只统计K金类，并根据提供的`金重`和`金重范围`，筛选金重在 `[金重 - 范围, 金重 + 范围]` 内的产品，规格显示为“金重±范围”。**在此模式下，输出结果的“款号”列将直接使用任务表中的“款号”字段值。**

**输出说明**：每个任务至少输出一行，无销售时相关数量显示为0，销售月数显示为0。输出字段顺序为：款号、款名、设计款号、主成色、规格、净销售、发货数量、退货数量、销售月数、任务序号。
""")

# 文件上传区域
col1, col2 = st.columns(2)
with col1:
    sales_file = st.file_uploader("上传销售明细表", type=["xlsx", "xls"], key="sales")
with col2:
    task_file = st.file_uploader("上传查询任务表", type=["xlsx", "xls"], key="task")

if sales_file is not None and task_file is not None:
    # 读取销售数据
    df_sales = pd.read_excel(sales_file, sheet_name=0, dtype=str)
    st.subheader("销售明细预览")
    st.dataframe(df_sales.head(10))

    # 检查销售表必要列
    required_sales_cols = ["饰品分类", "货号", "设计款号", "款号", "主成色", "主石重", "金重", "销售类型", "发货时间"]
    missing_sales = [col for col in required_sales_cols if col not in df_sales.columns]
    if missing_sales:
        st.error(f"销售明细表缺少必要列：{missing_sales}")
        st.stop()

    # 清洗销售数据
    df_sales = df_sales.dropna(subset=["货号", "设计款号", "款号"], how="all").copy()
    df_sales = df_sales.where(pd.notnull(df_sales), None)

    # 将金重转换为数值
    df_sales["金重"] = pd.to_numeric(df_sales["金重"], errors="coerce")

    # 处理销售类型
    df_sales["销售类型"] = df_sales["销售类型"].astype(str).str.strip().str.lower()
    
    def map_sales_type(val):
        if val == "销售":
            return 1
        elif val == "销退":
            return -1
        else:
            return 0
    df_sales["净数量"] = df_sales["销售类型"].apply(map_sales_type)
    
    df_sales["正向标记"] = (df_sales["销售类型"] == "销售").astype(int)
    df_sales["逆向标记"] = (df_sales["销售类型"] == "销退").astype(int)
    
    unknown_types = df_sales[~df_sales["销售类型"].isin(["销售", "销退"])]["销售类型"].unique()
    if len(unknown_types) > 0:
        st.warning(f"销售类型列中存在无法识别的值：{unknown_types}，这些记录将计为0（不影响净数量、正向/逆向数量）。")

    # 处理发货时间
    df_sales["发货时间"] = pd.to_datetime(df_sales["发货时间"], errors="coerce")
    if df_sales["发货时间"].isna().all():
        st.warning("所有发货时间均无法解析，销售月数将全部显示为0。")
    elif df_sales["发货时间"].isna().any():
        st.warning("部分发货时间无法解析，这些记录的销售月数不计入统计（不影响净数量）。")

    # 读取任务表
    df_task = pd.read_excel(task_file, sheet_name=0, dtype=str)
    st.subheader("查询任务预览")
    st.dataframe(df_task.head(10))

    required_task_cols = ["设计款号", "款名", "模式"]
    missing_task = [col for col in required_task_cols if col not in df_task.columns]
    if missing_task:
        st.error(f"查询任务表缺少必要列：{missing_task}")
        st.stop()

    valid_modes = ["仅设计款号", "仅款号", "设计款号+主成色", "设计款号+主成色+金重范围"]
    invalid_modes = df_task[~df_task["模式"].isin(valid_modes)]
    if not invalid_modes.empty:
        st.error(f"任务表中存在非法模式值：{invalid_modes['模式'].unique().tolist()}")
        st.stop()

    # 辅助函数：计算销售月数（不同自然月数量），可处理 Series 或列表
    def calc_sales_months(dates):
        # 统一转换为列表
        if isinstance(dates, pd.Series):
            dates = dates.tolist()
        # 过滤掉 NaT
        valid = [d for d in dates if pd.notna(d)]
        if not valid:
            return 0
        # 提取每个日期的年月字符串（格式：YYYY-MM）
        months = {d.strftime("%Y-%m") for d in valid}
        return len(months)

    results = []

    for idx, row in df_task.iterrows():
        task_no = idx + 1
        mode = row["模式"].strip()
        design_no = str(row["设计款号"]).strip() if pd.notna(row.get("设计款号")) else ""
        product_name = str(row["款名"]).strip()

        # 根据模式确定参数
        if mode == "仅设计款号":
            if "设计款号" not in df_task.columns or pd.isna(row.get("设计款号")):
                st.warning(f"任务{task_no} 模式为「仅设计款号」但缺少设计款号，跳过")
                continue
            style_field = "设计款号"
            style_value = str(row["设计款号"]).strip()
            main_color = None
            target_weight = None
            tolerance = None
            output_style_no = style_value
        elif mode == "仅款号":
            if "款号" not in df_task.columns or pd.isna(row.get("款号")):
                st.warning(f"任务{task_no} 模式为「仅款号」但缺少款号，跳过")
                continue
            style_field = "款号"
            style_value = str(row["款号"]).strip()
            main_color = None
            target_weight = None
            tolerance = None
            output_style_no = style_value
        elif mode == "设计款号+主成色":
            if "设计款号" not in df_task.columns or pd.isna(row.get("设计款号")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色」但缺少设计款号，跳过")
                continue
            if "主成色" not in df_task.columns or pd.isna(row.get("主成色")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色」但缺少主成色，跳过")
                continue
            style_field = "设计款号"
            style_value = str(row["设计款号"]).strip()
            main_color = str(row["主成色"]).strip()
            target_weight = None
            tolerance = None
            output_style_no = style_value
        elif mode == "设计款号+主成色+金重范围":
            if "设计款号" not in df_task.columns or pd.isna(row.get("设计款号")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色+金重范围」但缺少设计款号，跳过")
                continue
            if "主成色" not in df_task.columns or pd.isna(row.get("主成色")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色+金重范围」但缺少主成色，跳过")
                continue
            if "金重" not in df_task.columns or pd.isna(row.get("金重")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色+金重范围」但缺少金重列，跳过")
                continue
            if "金重范围" not in df_task.columns or pd.isna(row.get("金重范围")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色+金重范围」但缺少金重范围列，跳过")
                continue
            if "款号" not in df_task.columns or pd.isna(row.get("款号")):
                st.warning(f"任务{task_no} 模式为「设计款号+主成色+金重范围」但缺少款号列，跳过")
                continue
            try:
                target_weight = float(row["金重"])
                tolerance = float(row["金重范围"])
            except ValueError:
                st.warning(f"任务{task_no} 金重或金重范围无法转换为数值，跳过")
                continue
            style_field = "设计款号"
            style_value = str(row["设计款号"]).strip()
            main_color = str(row["主成色"]).strip()
            output_style_no = str(row["款号"]).strip()
        else:
            continue

        # 初始过滤
        filtered = df_sales[df_sales[style_field] == style_value].copy()
        if main_color:
            filtered = filtered[filtered["主成色"] == main_color]

        if mode in ["仅设计款号", "仅款号"]:
            if filtered.empty:
                grouped = pd.DataFrame()
            else:
                # 分组统计，将发货时间收集为列表
                grouped = filtered.groupby(["饰品分类"]).agg(
                    销售数量=("净数量", "sum"),
                    销售数量_正向=("正向标记", "sum"),
                    销售数量_逆向=("逆向标记", "sum"),
                    发货时间_list=("发货时间", list)
                ).reset_index()
                grouped["销售月数"] = grouped["发货时间_list"].apply(calc_sales_months)
                grouped.drop(columns=["发货时间_list"], inplace=True)
                grouped["设计款号"] = design_no
                grouped["款号"] = output_style_no
                grouped["款名"] = product_name
                grouped["主成色"] = None
                grouped["规格"] = None

        elif mode == "设计款号+主成色":
            if filtered.empty:
                grouped = pd.DataFrame()
            else:
                grouped_parts = []
                non_kgold = ["培育类", "钻饰类"]
                for cat in non_kgold:
                    subset = filtered[filtered["饰品分类"] == cat]
                    if not subset.empty:
                        g = subset.groupby(["主成色", "主石重"], as_index=False).agg(
                            销售数量=("净数量", "sum"),
                            销售数量_正向=("正向标记", "sum"),
                            销售数量_逆向=("逆向标记", "sum"),
                            发货时间_list=("发货时间", list)
                        )
                        g["销售月数"] = g["发货时间_list"].apply(calc_sales_months)
                        g.drop(columns=["发货时间_list"], inplace=True)
                        g["饰品分类"] = cat
                        g["设计款号"] = design_no
                        g["款号"] = output_style_no
                        g["款名"] = product_name
                        g.rename(columns={"主石重": "规格"}, inplace=True)
                        grouped_parts.append(g)

                kgold = filtered[filtered["饰品分类"] == "K金类"]
                if not kgold.empty:
                    kgold_months = calc_sales_months(kgold["发货时间"])
                    kgold_group = pd.DataFrame({
                        "饰品分类": ["K金类"],
                        "设计款号": [design_no],
                        "款号": [output_style_no],
                        "款名": [product_name],
                        "主成色": [main_color],
                        "规格": [None],
                        "销售数量": [kgold["净数量"].sum()],
                        "销售数量_正向": [kgold["正向标记"].sum()],
                        "销售数量_逆向": [kgold["逆向标记"].sum()],
                        "销售月数": [kgold_months]
                    })
                    grouped_parts.append(kgold_group)

                if grouped_parts:
                    grouped = pd.concat(grouped_parts, ignore_index=True)
                    grouped = grouped[["饰品分类", "设计款号", "款号", "款名", "主成色", "规格", 
                                        "销售数量", "销售数量_正向", "销售数量_逆向", "销售月数"]]
                else:
                    grouped = pd.DataFrame()

        elif mode == "设计款号+主成色+金重范围":
            if filtered.empty:
                grouped = pd.DataFrame()
            else:
                filtered = filtered[filtered["饰品分类"] == "K金类"]
                if filtered.empty:
                    grouped = pd.DataFrame()
                else:
                    lower = target_weight - tolerance
                    upper = target_weight + tolerance
                    mask = (filtered["金重"] >= lower) & (filtered["金重"] <= upper)
                    matched = filtered[mask].copy()
                    if matched.empty:
                        grouped = pd.DataFrame()
                    else:
                        months = calc_sales_months(matched["发货时间"])
                        grouped = pd.DataFrame({
                            "饰品分类": ["K金类"],
                            "设计款号": [design_no],
                            "款号": [output_style_no],
                            "款名": [product_name],
                            "主成色": [main_color],
                            "规格": [f"{target_weight}±{tolerance}"],
                            "销售数量": [matched["净数量"].sum()],
                            "销售数量_正向": [matched["正向标记"].sum()],
                            "销售数量_逆向": [matched["逆向标记"].sum()],
                            "销售月数": [months]
                        })

        # 空行构造
        if grouped.empty:
            empty_row = {
                "饰品分类": None,
                "设计款号": design_no,
                "款号": output_style_no,
                "款名": product_name,
                "主成色": main_color if main_color is not None else None,
                "规格": (f"{target_weight}±{tolerance}" if target_weight is not None and tolerance is not None else None),
                "销售数量": 0,
                "销售数量_正向": 0,
                "销售数量_逆向": 0,
                "销售月数": 0
            }
            grouped = pd.DataFrame([empty_row])

        grouped.insert(0, "任务序号", task_no)
        results.append(grouped)

    # 合并结果
    if results:
        final_df = pd.concat(results, ignore_index=True)
        # 调整列顺序：款号、款名、设计款号、主成色、规格、销售数量、销售数量_正向、销售数量_逆向、销售月数、任务序号
        final_df = final_df[["款号", "款名", "设计款号", "主成色", "规格", 
                             "销售数量", "销售数量_正向", "销售数量_逆向", "销售月数", "任务序号"]]

        # 重命名列
        final_df.rename(columns={
            "销售数量": "净销售",
            "销售数量_正向": "发货数量",
            "销售数量_逆向": "退货数量"
        }, inplace=True)

        st.subheader("📋 销售统计表")
        st.dataframe(final_df, use_container_width=True)

        csv = final_df.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="下载结果 (CSV)",
            data=csv,
            file_name="销售统计表.csv",
            mime="text/csv"
        )
    else:
        st.info("所有任务均未匹配到任何销售记录。")

elif sales_file is None:
    st.info("请先上传销售明细表。")
else:
    st.info("请上传查询任务表。")