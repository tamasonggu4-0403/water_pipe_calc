# -*- coding: utf-8 -*-
import io
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="給水口径算定ツール（表2-2準拠）",
    page_icon="🚰",
    layout="wide",
    initial_sidebar_state="expanded",
)

# 配布用：Streamlit右上のDeployボタンや余計なメニューを隠すスタイル設定
st.markdown(
    """
    <style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    .stDeployButton {display: none;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("🚰 給水口径算定ツール（表2-2 各種衛生器具・水栓の特長 準拠）")
st.markdown("建築設備設計基準「表2-2 各種衛生器具・水栓の特長」の器具給水負荷単位に基づき、同時使用流量と推奨給水管径を算定します。")

FIXTURE_DATA = [
    {"器具": "大便器", "水栓": "洗浄弁（Ⅰ形 8.5L以下）", "公衆用": 8.0, "私室用": 6.0, "接続管径": 25, "必要最小圧力": "70 kPa"},
    {"器具": "大便器", "水栓": "洗浄弁（Ⅱ形 6.5L以下）", "公衆用": 6.0, "私室用": 0.0, "接続管径": 25, "必要最小圧力": "70 kPa"},
    {"器具": "大便器", "水栓": "洗浄タンク（Ⅰ形 8.5L以下）", "公衆用": 4.0, "私室用": 3.0, "接続管径": 13, "必要最小圧力": "50 kPa"},
    {"器具": "大便器", "水栓": "洗浄タンク（Ⅱ形 6.5L以下）", "公衆用": 3.0, "私室用": 0.0, "接続管径": 13, "必要最小圧力": "50 kPa"},
    {"器具": "大便器", "水栓": "節水形洗浄弁（5.5L超 6.5L以下）", "公衆用": 4.0, "私室用": 4.0, "接続管径": 13, "必要最小圧力": "50〜70 kPa"},
    {"器具": "大便器", "水栓": "節水形洗浄弁（5.5L以下）", "公衆用": 3.0, "私室用": 3.0, "接続管径": 13, "必要最小圧力": "50〜70 kPa"},
    {"器具": "温水洗浄便座", "水栓": "―", "公衆用": 0.0, "私室用": 0.0, "接続管径": 0, "必要最小圧力": "60 kPa"},
    {"器具": "小便器", "水栓": "洗浄弁（Ⅰ形 4.0L以下）", "公衆用": 3.0, "私室用": 0.0, "接続管径": 13, "必要最小圧力": "70 kPa"},
    {"器具": "小便器", "水栓": "節水形洗浄弁（Ⅱ形 2.0L以下）", "公衆用": 3.0, "私室用": 0.0, "接続管径": 13, "必要最小圧力": "70 kPa"},
    {"器具": "手洗器", "水栓": "一般／自動水栓", "公衆用": 1.0, "私室用": 0.5, "接続管径": 13, "必要最小圧力": "―"},
    {"器具": "洗面器", "水栓": "一般／自動水栓", "公衆用": 2.0, "私室用": 1.0, "接続管径": 13, "必要最小圧力": "―"},
    {"器具": "医師用洗面器", "水栓": "―", "公衆用": 3.0, "私室用": 0.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "事務室用流し", "水栓": "―", "公衆用": 3.0, "私室用": 0.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "台所流し", "水栓": "―", "公衆用": 0.0, "私室用": 3.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "料理用流し", "水栓": "給水栓", "公衆用": 4.0, "私室用": 2.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "料理用流し", "水栓": "湯水混合栓", "公衆用": 3.0, "私室用": 0.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "食器洗い流し", "水栓": "―", "公衆用": 5.0, "私室用": 0.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "連合流し", "水栓": "―", "公衆用": 0.0, "私室用": 3.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "洗面流し", "水栓": "水栓一個につき", "公衆用": 2.0, "私室用": 0.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "掃除流し", "水栓": "―", "公衆用": 4.0, "私室用": 3.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "流し類", "水栓": "13mm水栓", "公衆用": 0.0, "私室用": 0.0, "接続管径": 13, "必要最小圧力": "30 kPa"},
    {"器具": "流し類", "水栓": "20mm水栓", "公衆用": 0.0, "私室用": 0.0, "接続管径": 20, "必要最小圧力": "30 kPa"},
    {"器具": "吹上げ水飲み器", "水栓": "―", "公衆用": 0.0, "私室用": 0.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "水飲み器", "水栓": "水飲み水栓", "公衆用": 2.0, "私室用": 1.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "散水栓", "水栓": "―", "公衆用": 0.0, "私室用": 0.0, "接続管径": 13, "必要最小圧力": "―"},
    {"器具": "散水・車庫", "水栓": "給水栓", "公衆用": 5.0, "私室用": 0.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "和風浴槽", "水栓": "―", "公衆用": 0.0, "私室用": 0.0, "接続管径": 20, "必要最小圧力": "―"},
    {"器具": "洋風浴槽", "水栓": "―", "公衆用": 4.0, "私室用": 2.0, "接続管径": 20, "必要最小圧力": "―"},
    {"器具": "シャワー", "水栓": "―", "公衆用": 4.0, "私室用": 2.0, "接続管径": 13, "必要最小圧力": "70 kPa"},
    {"器具": "浴室一式（そろい）", "水栓": "大便器が洗浄弁の場合", "公衆用": 0.0, "私室用": 8.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "浴室一式（そろい）", "水栓": "大便器が洗浄タンクの場合", "公衆用": 0.0, "私室用": 6.0, "接続管径": 0, "必要最小圧力": "―"},
    {"器具": "湯沸器", "水栓": "―", "公衆用": 2.0, "私室用": 0.0, "接続管径": 0, "必要最小圧力": "―"},
]

def calc_simultaneous_flow(total_units, is_fv_dominant):
    if total_units <= 0:
        return 0.0
    if is_fv_dominant:
        if total_units <= 10:
            return total_units * 12.0
        elif total_units <= 50:
            return 100.0 + (total_units - 10) * 2.5
        elif total_units <= 200:
            return 200.0 + (total_units - 50) * 1.4
        else:
            return 410.0 + (total_units - 200) * 1.0
    else:
        if total_units <= 10:
            return total_units * 4.5
        elif total_units <= 50:
            return 45.0 + (total_units - 10) * 2.0
        elif total_units <= 200:
            return 125.0 + (total_units - 50) * 1.2
        else:
            return 305.0 + (total_units - 200) * 0.9

PIPE_SPECS = {
    "VLP（水道用硬質塩化ビニルライニング鋼管）": {
        15: 16.1, 20: 21.6, 25: 27.6, 32: 35.7, 40: 41.6, 50: 52.9, 65: 67.9, 80: 80.7, 100: 105.3,
    },
    "HIVP（耐衝撃性硬質ポリ塩化ビニル管）": {
        13: 13.0, 16: 16.0, 20: 20.0, 25: 25.0, 30: 31.0, 40: 40.0, 50: 51.0, 65: 67.0, 75: 77.0, 100: 100.0,
    },
    "SUS（一般配管用ステンレス鋼鋼管）": {
        13: 13.88, 20: 20.22, 25: 26.58, 32: 32.04, 40: 40.7, 50: 52.5, 60: 60.5, 75: 72.1, 100: 102.3,
    },
}

st.sidebar.header("⚙️ 設計条件の設定")
project_name = st.sidebar.text_input("案件名・系統名（任意）", value="1階 衛生器具系統")
usage_type = st.sidebar.radio("建物用途区分（負荷単位の選択）", ["公衆用", "私室用"])
pipe_material = st.sidebar.selectbox("配管材料（管種）", list(PIPE_SPECS.keys()))
max_velocity = st.sidebar.slider(
    "許容最大流速 (m/s)",
    min_value=0.8,
    max_value=2.0,
    value=1.5,
    step=0.1,
    help="一般的な給水管の推奨流速は 1.0〜1.5 m/s です。",
)

st.sidebar.markdown("---")
st.sidebar.info(
    "【操作手順】\n"
    "1. 案件名・系統名を入力（Excelのファイル名・表題に反映されます）\n"
    "2. 「公衆用/私室用」「管種」「許容流速」を選択\n"
    "3. 各器具の「数量」を入力すると下部に算定結果とExcel出力ボタンが表示されます"
)

st.subheader(f"1. 器具数量の入力（現在のモード：{usage_type} ※対象項目のみ表示）")

df_base = pd.DataFrame(FIXTURE_DATA)
df_filtered = df_base[df_base[usage_type] > 0].copy().reset_index(drop=True)
df_filtered["適用負荷単位"] = df_filtered[usage_type]
df_filtered["数量"] = 0

edited_df = st.data_editor(
    df_filtered[["器具", "水栓", "適用負荷単位", "数量", "接続管径", "必要最小圧力"]],
    column_config={
        "器具": st.column_config.TextColumn("器具名", disabled=True),
        "水栓": st.column_config.TextColumn("水栓・仕様", disabled=True),
        "適用負荷単位": st.column_config.NumberColumn(f"給水負荷単位 ({usage_type})", disabled=True, format="%.1f"),
        "数量": st.column_config.NumberColumn("数量（個）", min_value=0, max_value=999, step=1),
        "接続管径": st.column_config.NumberColumn("最小接続径 (mm)", disabled=True),
        "必要最小圧力": st.column_config.TextColumn("必要最小圧力", disabled=True),
    },
    hide_index=True,
    use_container_width=True,
    height=450,
    key=f"editor_{usage_type}",
)

edited_df["小計負荷単位"] = edited_df["適用負荷単位"] * edited_df["数量"]
active_fixtures = edited_df[edited_df["数量"] > 0].copy()

total_units = active_fixtures["小計負荷単位"].sum()

fv_count = active_fixtures[
    (active_fixtures["器具"] == "大便器") & (active_fixtures["水栓"].str.contains("洗浄弁"))
]["数量"].sum()

tank_count = active_fixtures[
    (active_fixtures["器具"] == "大便器") & (active_fixtures["水栓"].str.contains("洗浄タンク"))
]["数量"].sum()

is_fv_dominant = fv_count > tank_count

flow_l_min = calc_simultaneous_flow(total_units, is_fv_dominant)
flow_m3_s = (flow_l_min / 1000.0) / 60.0

selected_dia = None
selected_inner_d = 0.0
selected_vel = 0.0
pipe_table = PIPE_SPECS[pipe_material]

min_req_dia = active_fixtures["接続管径"].max() if not active_fixtures.empty else 0

for dia, inner_d_mm in sorted(pipe_table.items()):
    if dia < min_req_dia:
        continue
    area_m2 = 3.14159265 * ((inner_d_mm / 1000.0) / 2.0) ** 2
    vel = flow_m3_s / area_m2 if area_m2 > 0 else 0
    if vel <= max_velocity:
        selected_dia = dia
        selected_inner_d = inner_d_mm
        selected_vel = vel
        break

st.markdown("---")
st.subheader("2. 給水口径 算定結果")

col1, col2, col3, col4 = st.columns(4)
col1.metric("合計 給水負荷単位", f"{total_units:.1f}")
col2.metric("同時使用流量 (Q)", f"{flow_l_min:.1f} L/min")
if selected_dia:
    col3.metric("推奨 給水呼び径", f"{selected_dia} A (mm)")
    col4.metric("管内流速 (v)", f"{selected_vel:.2f} m/s")
else:
    col3.metric("推奨 給水呼び径", "選定範囲外（100A超）")
    col4.metric("管内流速 (v)", "-")

system_note = ""
if total_units > 0:
    if is_fv_dominant:
        system_note = f"洗浄弁系統（曲線1）：大便器 洗浄弁（{int(fv_count)}個） ＞ 洗浄タンク（{int(tank_count)}個）"
        st.warning(f"📌 **{system_note}** のため、洗浄弁主体の同時使用流量を適用しています。")
    else:
        system_note = f"洗浄タンク系統（曲線2）：大便器 洗浄弁（{int(fv_count)}個） ≦ 洗浄タンク（{int(tank_count)}個）"
        st.info(f"📌 **{system_note}** のため、洗浄タンク主体の同時使用流量を適用しています。")

def build_excel_with_formulas(active_df, project_name, usage_type, pipe_material, max_velocity, is_fv_dominant, selected_dia, selected_inner_d):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "給水口径算定書"

    title_font = Font(name="Meiryo UI", size=14, bold=True)
    header_font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
    base_font = Font(name="Meiryo UI", size=10)
    bold_font = Font(name="Meiryo UI", size=10, bold=True)
    header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    sub_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin = Side(style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = f"給水口径算定書（{project_name}）" if project_name else "給水口径算定書（建築設備設計基準 表2-2準拠）"
    ws["A1"].font = title_font

    detail_header_row = 15
    headers = ["器具名", "水栓・仕様", f"給水負荷単位({usage_type})", "数量", "小計負荷単位", "最小接続径(mm)", "必要最小圧力"]
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=detail_header_row, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    start_data_row = detail_header_row + 1
    for i, (_, row_data) in enumerate(active_df.iterrows()):
        r = start_data_row + i
        ws.cell(row=r, column=1, value=row_data["器具"]).font = base_font
        ws.cell(row=r, column=2, value=row_data["水栓"]).font = base_font

        c_unit = ws.cell(row=r, column=3, value=float(row_data["適用負荷単位"]))
        c_unit.font = base_font
        c_unit.number_format = "0.0"

        c_qty = ws.cell(row=r, column=4, value=int(row_data["数量"]))
        c_qty.font = base_font
        c_qty.number_format = "#,##0"

        c_sub = ws.cell(row=r, column=5, value=f"=C{r}*D{r}")
        c_sub.font = base_font
        c_sub.number_format = "0.0"

        c_dia = ws.cell(row=r, column=6, value=int(row_data["接続管径"]))
        c_dia.font = base_font

        c_press = ws.cell(row=r, column=7, value=row_data["必要最小圧力"])
        c_press.font = base_font

        for c in range(1, 8):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            if c in (3, 4, 5, 6):
                cell.alignment = Alignment(horizontal="right")
            elif c == 7:
                cell.alignment = Alignment(horizontal="center")

    end_data_row = start_data_row + len(active_df) - 1
    total_row = end_data_row + 1

    ws.cell(row=total_row, column=1, value="合計").font = bold_font
    ws.cell(row=total_row, column=4, value=f"=SUM(D{start_data_row}:D{end_data_row})").font = bold_font
    ws.cell(row=total_row, column=4).number_format = "#,##0"
    ws.cell(row=total_row, column=5, value=f"=SUM(E{start_data_row}:E{end_data_row})").font = bold_font
    ws.cell(row=total_row, column=5).number_format = "0.0"
    ws.cell(row=total_row, column=6, value=f"=MAX(F{start_data_row}:F{end_data_row})").font = bold_font

    for c in range(1, 8):
        cell = ws.cell(row=total_row, column=c)
        cell.fill = sub_fill
        cell.border = border

    flow_formula = (
        '=IF(B7="洗浄弁系統",'
        'IF(B8<=0,0,IF(B8<=10,B8*12,IF(B8<=50,100+(B8-10)*2.5,IF(B8<=200,200+(B8-50)*1.4,410+(B8-200)*1)))),'
        'IF(B8<=0,0,IF(B8<=10,B8*4.5,IF(B8<=50,45+(B8-10)*2,IF(B8<=200,125+(B8-50)*1.2,305+(B8-200)*0.9)))))'
    )
    vel_formula = '=IF(B11>0,(B9/1000/60)/(PI()*((B11/1000)/2)^2),0)'

    summary_rows = [
        ("案件名・系統名", project_name if project_name else "未設定", None),
        ("建物用途区分", usage_type, None),
        ("配管材料（管種）", pipe_material, None),
        ("許容最大流速 (m/s)", max_velocity, "0.0"),
        ("適用系統区分", "洗浄弁系統" if is_fv_dominant else "洗浄タンク系統", None),
        ("合計 給水負荷単位", f"=E{total_row}", "0.0"),
        ("同時使用流量 Q (L/min)", flow_formula, "0.0"),
        ("選定 給水呼び径 (A)", selected_dia if selected_dia else "範囲外", "0"),
        ("選定管 計算内径 (mm)", selected_inner_d if selected_dia else 0.0, "0.00"),
        ("管内流速 v (m/s)", vel_formula, "0.00"),
    ]

    for idx, (label, val, num_fmt) in enumerate(summary_rows, start=3):
        c_lbl = ws.cell(row=idx, column=1, value=label)
        c_lbl.font = bold_font
        c_lbl.fill = sub_fill
        c_lbl.border = border

        c_val = ws.cell(row=idx, column=2, value=val)
        c_val.font = bold_font if idx in (8, 9, 10, 12) else base_font
        c_val.border = border
        if num_fmt:
            c_val.number_format = num_fmt

    col_widths = {1: 26, 2: 34, 3: 18, 4: 12, 5: 16, 6: 18, 7: 16}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

if not active_fixtures.empty:
    st.subheader("3. 算定内訳書")
    detail_df = active_fixtures[["器具", "水栓", "適用負荷単位", "数量", "小計負荷単位", "接続管径", "必要最小圧力"]].copy()
    st.dataframe(detail_df, hide_index=True, use_container_width=True)

    excel_bytes = build_excel_with_formulas(
        detail_df,
        project_name,
        usage_type,
        pipe_material,
        max_velocity,
        is_fv_dominant,
        selected_dia,
        selected_inner_d,
    )

    safe_proj = project_name.replace(" ", "_").replace("/", "_") if project_name else usage_type
    st.download_button(
        label="📥 数式入り給水口径算定書をExcel（.xlsx）でダウンロード",
        data=excel_bytes,
        file_name=f"給水口径算定書_{safe_proj}_{usage_type}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
