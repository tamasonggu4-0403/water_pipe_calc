# -*- coding: utf-8 -*-
import io
import re
import zipfile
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

# 状態管理の初期化
if "reset_count" not in st.session_state:
    st.session_state.reset_count = 0
if "systems_list" not in st.session_state:
    st.session_state.systems_list = []
if "editing_index" not in st.session_state:
    st.session_state.editing_index = None
if "prefill_quantities" not in st.session_state:
    st.session_state.prefill_quantities = {}

# ウィジェット用のセッションキー初期化
if "input_project_name" not in st.session_state:
    st.session_state.input_project_name = "1階 衛生器具系統"
if "input_usage_type" not in st.session_state:
    st.session_state.input_usage_type = "公衆用"
if "input_pipe_material" not in st.session_state:
    st.session_state.input_pipe_material = "VLP（水道用硬質塩化ビニルライニング鋼管）"
if "input_max_velocity" not in st.session_state:
    st.session_state.input_max_velocity = 1.5

# コールバック関数
def reset_quantities_callback():
    st.session_state.prefill_quantities = {}
    st.session_state.reset_count += 1

def load_system_for_edit_callback(idx):
    target = st.session_state.systems_list[idx]
    st.session_state.editing_index = idx
    st.session_state.input_project_name = target["project_name"]
    st.session_state.input_usage_type = target["usage_type"]
    st.session_state.input_pipe_material = target["pipe_material"]
    st.session_state.input_max_velocity = target["max_velocity"]
    st.session_state.prefill_quantities = {
        (row["器具"], row["水栓"]): int(row["数量"])
        for _, row in target["detail_df"].iterrows()
    }
    st.session_state.reset_count += 1

def delete_system_callback(idx):
    st.session_state.systems_list.pop(idx)
    if st.session_state.editing_index == idx:
        st.session_state.editing_index = None
        st.session_state.prefill_quantities = {}
        st.session_state.reset_count += 1
    elif st.session_state.editing_index is not None and st.session_state.editing_index > idx:
        st.session_state.editing_index -= 1

def clear_all_systems_callback():
    st.session_state.systems_list = []
    st.session_state.editing_index = None
    st.session_state.prefill_quantities = {}
    st.session_state.reset_count += 1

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
project_name = st.sidebar.text_input("案件名・系統名（任意）", key="input_project_name")
usage_type = st.sidebar.radio("建物用途区分（負荷単位の選択）", ["公衆用", "私室用"], key="input_usage_type")
pipe_material = st.sidebar.selectbox("配管材料（管種）", list(PIPE_SPECS.keys()), key="input_pipe_material")
max_velocity = st.sidebar.slider(
    "許容最大流速 (m/s)",
    min_value=0.8,
    max_value=2.0,
    step=0.1,
    key="input_max_velocity",
    help="一般的な給水管の推奨流速は 1.0〜1.5 m/s です。",
)

st.sidebar.markdown("---")
st.sidebar.button(
    "🔄 数量リセット",
    on_click=reset_quantities_callback,
    use_container_width=True,
    help="入力中の器具数量をすべて0に戻します",
)

st.sidebar.markdown("---")
st.sidebar.info(
    "【操作手順】\n"
    "1. 案件名・系統名を入力\n"
    "2. 「公衆用/私室用」「管種」「許容流速」を選択\n"
    "3. 各器具の「数量」を入力して算定結果を確認\n"
    "4. 「系統リストに追加」で連続登録し、登録後も下部からいつでも呼び出して再編集できます"
)

if st.session_state.editing_index is not None:
    edit_no = st.session_state.editing_index + 1
    edit_name = st.session_state.systems_list[st.session_state.editing_index]["project_name"]
    st.warning(f"✏️ **編集モード：No.{edit_no}「{edit_name}」を編集中です。** 数量や条件を変更後、下の「上書き更新」ボタンを押すとリストに反映されます。")

st.subheader(f"1. 器具数量の入力（現在のモード：{usage_type} ※対象項目のみ表示）")

df_base = pd.DataFrame(FIXTURE_DATA)
df_filtered = df_base[df_base[usage_type] > 0].copy().reset_index(drop=True)
df_filtered["適用負荷単位"] = df_filtered[usage_type]

prefill = st.session_state.prefill_quantities
df_filtered["数量"] = [
    int(prefill.get((row["器具"], row["水栓"]), 0))
    for _, row in df_filtered.iterrows()
]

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
    key=f"editor_{usage_type}_{st.session_state.reset_count}",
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

def sanitize_sheet_name(name, existing_names):
    clean = re.sub(r'[\\/*?:\[\]]', '_', str(name)).strip()
    if not clean:
        clean = "系統"
    clean = clean[:28]
    candidate = clean
    counter = 2
    while candidate in existing_names:
        candidate = f"{clean}_{counter}"
        counter += 1
    return candidate

# スタイルオブジェクトをブック全体で1回だけ生成（XML肥大化・重複スタイル防止による軽量化）
def create_excel_styles():
    thin = Side(style="thin", color="808080")
    return {
        "title_font": Font(name="Meiryo UI", size=14, bold=True),
        "header_font": Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF"),
        "base_font": Font(name="Meiryo UI", size=10),
        "bold_font": Font(name="Meiryo UI", size=10, bold=True),
        "header_fill": PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid"),
        "sub_fill": PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"),
        "border": Border(left=thin, right=thin, top=thin, bottom=thin),
        "align_center": Alignment(horizontal="center", vertical="center"),
        "align_right": Alignment(horizontal="right", vertical="center"),
        "align_left": Alignment(horizontal="left", vertical="center"),
    }

# Excel起動時の全再計算ラグを軽減し、ZIP圧縮率を高めて超軽量化する保存関数
def save_optimized_xlsx(wb):
    # 開いた瞬間の全セル強制再計算によるフリーズ・遅延を防止
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = False

    raw_buf = io.BytesIO()
    wb.save(raw_buf)
    raw_buf.seek(0)

    # ZIP最高圧縮（COMPRESS_DEFLATED, compresslevel=9）で再パックしファイルサイズを最小化
    opt_buf = io.BytesIO()
    with zipfile.ZipFile(raw_buf, "r") as zin, zipfile.ZipFile(
        opt_buf, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=9
    ) as zout:
        for item in zin.infolist():
            zout.writestr(item.filename, zin.read(item.filename))
    return opt_buf.getvalue()

def write_system_sheet(ws, sys_data, styles):
    active_df = sys_data["detail_df"]
    project_name = sys_data["project_name"]
    usage_type = sys_data["usage_type"]
    pipe_material = sys_data["pipe_material"]
    max_velocity = sys_data["max_velocity"]
    is_fv_dominant = sys_data["is_fv_dominant"]
    selected_dia = sys_data["selected_dia"]
    selected_inner_d = sys_data["selected_inner_d"]

    # 画面表示の軽量化（目盛り線オフ・ズーム100%固定）
    ws.views.sheetView[0].showGridLines = True
    ws.views.sheetView[0].zoomScale = 100

    ws["A1"] = f"給水口径算定書（{project_name}）" if project_name else "給水口径算定書（建築設備設計基準 表2-2準拠）"
    ws["A1"].font = styles["title_font"]

    detail_header_row = 15
    headers = ["器具名", "水栓・仕様", f"給水負荷単位({usage_type})", "数量", "小計負荷単位", "最小接続径(mm)", "必要最小圧力"]
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=detail_header_row, column=col_idx, value=h)
        cell.font = styles["header_font"]
        cell.fill = styles["header_fill"]
        cell.alignment = styles["align_center"]
        cell.border = styles["border"]

    start_data_row = detail_header_row + 1
    for i, (_, row_data) in enumerate(active_df.iterrows()):
        r = start_data_row + i
        c1 = ws.cell(row=r, column=1, value=row_data["器具"])
        c1.font = styles["base_font"]
        c1.alignment = styles["align_left"]

        c2 = ws.cell(row=r, column=2, value=row_data["水栓"])
        c2.font = styles["base_font"]
        c2.alignment = styles["align_left"]

        c_unit = ws.cell(row=r, column=3, value=float(row_data["適用負荷単位"]))
        c_unit.font = styles["base_font"]
        c_unit.number_format = "0.0"
        c_unit.alignment = styles["align_right"]

        c_qty = ws.cell(row=r, column=4, value=int(row_data["数量"]))
        c_qty.font = styles["base_font"]
        c_qty.number_format = "#,##0"
        c_qty.alignment = styles["align_right"]

        c_sub = ws.cell(row=r, column=5, value=f"=C{r}*D{r}")
        c_sub.font = styles["base_font"]
        c_sub.number_format = "0.0"
        c_sub.alignment = styles["align_right"]

        c_dia = ws.cell(row=r, column=6, value=int(row_data["接続管径"]))
        c_dia.font = styles["base_font"]
        c_dia.alignment = styles["align_right"]

        c_press = ws.cell(row=r, column=7, value=row_data["必要最小圧力"])
        c_press.font = styles["base_font"]
        c_press.alignment = styles["align_center"]

        for c in range(1, 8):
            ws.cell(row=r, column=c).border = styles["border"]

    end_data_row = start_data_row + len(active_df) - 1
    total_row = end_data_row + 1
    ws.cell(row=total_row, column=1, value="合計").font = styles["bold_font"]
    ws.cell(row=total_row, column=4, value=f"=SUM(D{start_data_row}:D{end_data_row})").font = styles["bold_font"]
    ws.cell(row=total_row, column=4).number_format = "#,##0"
    ws.cell(row=total_row, column=5, value=f"=SUM(E{start_data_row}:E{end_data_row})").font = styles["bold_font"]
    ws.cell(row=total_row, column=5).number_format = "0.0"
    ws.cell(row=total_row, column=6, value=f"=MAX(F{start_data_row}:F{end_data_row})").font = styles["bold_font"]

    for c in range(1, 8):
        cell = ws.cell(row=total_row, column=c)
        cell.fill = styles["sub_fill"]
        cell.border = styles["border"]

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
        c_lbl.font = styles["bold_font"]
        c_lbl.fill = styles["sub_fill"]
        c_lbl.border = styles["border"]

        c_val = ws.cell(row=idx, column=2, value=val)
        c_val.font = styles["bold_font"] if idx in (8, 9, 10, 12) else styles["base_font"]
        c_val.border = styles["border"]
        if num_fmt:
            c_val.number_format = num_fmt

    col_widths = {1: 26, 2: 34, 3: 18, 4: 12, 5: 16, 6: 18, 7: 16}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

def build_single_excel(sys_data):
    wb = openpyxl.Workbook()
    styles = create_excel_styles()
    ws = wb.active
    ws.title = "給水口径算定書"
    write_system_sheet(ws, sys_data, styles)
    return save_optimized_xlsx(wb)

def build_multi_excel(systems_list):
    wb = openpyxl.Workbook()
    styles = create_excel_styles()
    ws_summary = wb.active
    ws_summary.title = "総括表"
    ws_summary.views.sheetView[0].zoomScale = 100

    ws_summary["A1"] = "給水口径算定 総括表（複数系統まとめ）"
    ws_summary["A1"].font = styles["title_font"]

    sum_headers = [
        "No.", "案件名・系統名", "建物用途", "配管材料", "適用系統",
        "合計負荷単位", "同時使用流量 (L/min)", "推奨呼び径 (A)", "管内流速 (m/s)"
    ]
    for col_idx, h in enumerate(sum_headers, start=1):
        cell = ws_summary.cell(row=3, column=col_idx, value=h)
        cell.font = styles["header_font"]
        cell.fill = styles["header_fill"]
        cell.alignment = styles["align_center"]
        cell.border = styles["border"]

    existing_names = {"総括表"}
    start_row = 4
    for idx, sys_data in enumerate(systems_list, start=1):
        sheet_name = sanitize_sheet_name(sys_data["project_name"], existing_names)
        existing_names.add(sheet_name)

        ws_sys = wb.create_sheet(title=sheet_name)
        write_system_sheet(ws_sys, sys_data, styles)

        r = start_row + idx - 1
        c1 = ws_summary.cell(row=r, column=1, value=idx)
        c1.font = styles["base_font"]
        c1.alignment = styles["align_center"]

        ws_summary.cell(row=r, column=2, value=sys_data["project_name"]).font = styles["bold_font"]
        c3 = ws_summary.cell(row=r, column=3, value=sys_data["usage_type"])
        c3.font = styles["base_font"]
        c3.alignment = styles["align_center"]

        ws_summary.cell(row=r, column=4, value=sys_data["pipe_material"]).font = styles["base_font"]
        c5 = ws_summary.cell(row=r, column=5, value="洗浄弁系統" if sys_data["is_fv_dominant"] else "洗浄タンク系統")
        c5.font = styles["base_font"]
        c5.alignment = styles["align_center"]

        c_unit = ws_summary.cell(row=r, column=6, value=f"='{sheet_name}'!B8")
        c_unit.font = styles["base_font"]
        c_unit.number_format = "0.0"

        c_flow = ws_summary.cell(row=r, column=7, value=f"='{sheet_name}'!B9")
        c_flow.font = styles["base_font"]
        c_flow.number_format = "0.0"

        c_dia = ws_summary.cell(row=r, column=8, value=f"='{sheet_name}'!B10")
        c_dia.font = styles["bold_font"]
        c_dia.number_format = "0"

        c_vel = ws_summary.cell(row=r, column=9, value=f"='{sheet_name}'!B12")
        c_vel.font = styles["base_font"]
        c_vel.number_format = "0.00"

        for c in range(1, 10):
            ws_summary.cell(row=r, column=c).border = styles["border"]

    end_row = start_row + len(systems_list) - 1
    total_row = end_row + 1
    c_tot_lbl = ws_summary.cell(row=total_row, column=1, value="合計")
    c_tot_lbl.font = styles["bold_font"]
    c_tot_lbl.alignment = styles["align_center"]
    ws_summary.cell(row=total_row, column=2, value=f"全 {len(systems_list)} 系統").font = styles["bold_font"]

    c_tot_unit = ws_summary.cell(row=total_row, column=6, value=f"=SUM(F{start_row}:F{end_row})")
    c_tot_unit.font = styles["bold_font"]
    c_tot_unit.number_format = "0.0"

    c_tot_flow = ws_summary.cell(row=total_row, column=7, value=f"=SUM(G{start_row}:G{end_row})")
    c_tot_flow.font = styles["bold_font"]
    c_tot_flow.number_format = "0.0"

    c_max_dia = ws_summary.cell(row=total_row, column=8, value=f"=MAX(H{start_row}:H{end_row})")
    c_max_dia.font = styles["bold_font"]
    c_max_dia.number_format = "0"

    c_max_vel = ws_summary.cell(row=total_row, column=9, value=f"=MAX(I{start_row}:I{end_row})")
    c_max_vel.font = styles["bold_font"]
    c_max_vel.number_format = "0.00"

    for c in range(1, 10):
        cell = ws_summary.cell(row=total_row, column=c)
        cell.fill = styles["sub_fill"]
        cell.border = styles["border"]

    sum_widths = {1: 8, 2: 28, 3: 12, 4: 34, 5: 16, 6: 15, 7: 20, 8: 15, 9: 16}
    for col_idx, width in sum_widths.items():
        ws_summary.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = width

    return save_optimized_xlsx(wb)

if not active_fixtures.empty:
    st.subheader("3. 算定内訳書（現在の系統）")
    detail_df = active_fixtures[["器具", "水栓", "適用負荷単位", "数量", "小計負荷単位", "接続管径", "必要最小圧力"]].copy()
    st.dataframe(detail_df, hide_index=True, use_container_width=True)

    default_name = (
        st.session_state.systems_list[st.session_state.editing_index]["project_name"]
        if st.session_state.editing_index is not None
        else f"系統_{len(st.session_state.systems_list) + 1}"
    )

    current_sys_data = {
        "project_name": project_name if project_name else default_name,
        "usage_type": usage_type,
        "pipe_material": pipe_material,
        "max_velocity": max_velocity,
        "is_fv_dominant": is_fv_dominant,
        "total_units": total_units,
        "flow_l_min": flow_l_min,
        "selected_dia": selected_dia,
        "selected_inner_d": selected_inner_d,
        "selected_vel": selected_vel,
        "detail_df": detail_df,
    }

    if st.session_state.editing_index is not None:
        edit_col1, edit_col2, edit_col3 = st.columns([2, 1, 1])
        with edit_col1:
            if st.button("💾 変更内容を上書き更新してリストに反映", type="primary", use_container_width=True):
                st.session_state.systems_list[st.session_state.editing_index] = current_sys_data
                st.session_state.editing_index = None
                st.session_state.prefill_quantities = {}
                st.session_state.reset_count += 1
                st.rerun()
        with edit_col2:
            if st.button("❌ 編集をキャンセル", use_container_width=True):
                st.session_state.editing_index = None
                st.session_state.prefill_quantities = {}
                st.session_state.reset_count += 1
                st.rerun()
        with edit_col3:
            excel_bytes = build_single_excel(current_sys_data)
            safe_proj = current_sys_data["project_name"].replace(" ", "_").replace("/", "_")
            st.download_button(
                label="📥 単体Excel出力",
                data=excel_bytes,
                file_name=f"給水口径算定書_{safe_proj}_{usage_type}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
    else:
        action_col1, action_col2 = st.columns(2)
        with action_col1:
            if st.button("➕ この系統をリストに追加（続けて次の系統を入力）", type="primary", use_container_width=True):
                st.session_state.systems_list.append(current_sys_data)
                st.session_state.prefill_quantities = {}
                st.session_state.reset_count += 1
                st.rerun()

        with action_col2:
            excel_bytes = build_single_excel(current_sys_data)
            safe_proj = current_sys_data["project_name"].replace(" ", "_").replace("/", "_")
            st.download_button(
                label="📥 現在の系統のみExcel（.xlsx）でダウンロード",
                data=excel_bytes,
                file_name=f"給水口径算定書_{safe_proj}_{usage_type}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

# 登録済み複数系統の一覧と再編集・一括ダウンロードセクション
if st.session_state.systems_list:
    st.markdown("---")
    st.subheader(f"4. 登録済みの系統リスト（全 {len(st.session_state.systems_list)} 系統）")

    summary_records = []
    for idx, s in enumerate(st.session_state.systems_list, start=1):
        summary_records.append({
            "No.": idx,
            "案件名・系統名": s["project_name"],
            "用途": s["usage_type"],
            "管種": s["pipe_material"].split("（")[0],
            "系統区分": "洗浄弁" if s["is_fv_dominant"] else "洗浄タンク",
            "合計負荷単位": round(s["total_units"], 1),
            "同時使用流量 (L/min)": round(s["flow_l_min"], 1),
            "推奨呼び径": f"{s['selected_dia']} A" if s["selected_dia"] else "範囲外",
            "管内流速 (m/s)": round(s["selected_vel"], 2) if s["selected_dia"] else "-",
        })

    tot_units_all = sum(s["total_units"] for s in st.session_state.systems_list)
    tot_flow_all = sum(s["flow_l_min"] for s in st.session_state.systems_list)
    valid_dias = [s["selected_dia"] for s in st.session_state.systems_list if s["selected_dia"] is not None]
    valid_vels = [s["selected_vel"] for s in st.session_state.systems_list if s["selected_dia"] is not None]

    summary_records.append({
        "No.": "合計",
        "案件名・系統名": f"全 {len(st.session_state.systems_list)} 系統",
        "用途": "-",
        "管種": "-",
        "系統区分": "-",
        "合計負荷単位": round(tot_units_all, 1),
        "同時使用流量 (L/min)": round(tot_flow_all, 1),
        "推奨呼び径": f"最大 {max(valid_dias)} A" if valid_dias else "-",
        "管内流速 (m/s)": f"最大 {max(valid_vels):.2f}" if valid_vels else "-",
    })

    st.dataframe(pd.DataFrame(summary_records), hide_index=True, use_container_width=True)

    st.markdown("##### 🔧 登録済み系統の編集・個別削除")
    edit_sel_col1, edit_sel_col2, edit_sel_col3 = st.columns([2, 1, 1])
    system_options = [
        f"No.{i+1}：{s['project_name']}（{s['usage_type']} / {s['selected_dia']}A）"
        if s["selected_dia"]
        else f"No.{i+1}：{s['project_name']}（{s['usage_type']} / 範囲外）"
        for i, s in enumerate(st.session_state.systems_list)
    ]

    with edit_sel_col1:
        selected_idx = st.selectbox(
            "対象の系統を選択",
            range(len(st.session_state.systems_list)),
            format_func=lambda i: system_options[i],
            label_visibility="collapsed",
        )
    with edit_sel_col2:
        st.button(
            "✏️ 選択した系統を編集",
            on_click=load_system_for_edit_callback,
            args=(selected_idx,),
            use_container_width=True,
        )
    with edit_sel_col3:
        st.button(
            "🗑️ 選択した系統を削除",
            on_click=delete_system_callback,
            args=(selected_idx,),
            use_container_width=True,
        )

    st.markdown("---")
    multi_col1, multi_col2 = st.columns([3, 1])
    with multi_col1:
        multi_excel_bytes = build_multi_excel(st.session_state.systems_list)
        st.download_button(
            label=f"📚 全 {len(st.session_state.systems_list)} 系統を1つのExcelブックにまとめてダウンロード（総括表＋各系統シート）",
            data=multi_excel_bytes,
            file_name="給水口径算定書_複数系統まとめ.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    with multi_col2:
        st.button(
            "🧹 リストを全消去",
            on_click=clear_all_systems_callback,
            use_container_width=True,
        )
