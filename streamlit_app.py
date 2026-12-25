import streamlit as st
import pandas as pd
import io
import calendar
from ortools.sat.python import cp_model

st.set_page_config(page_title="看護師勤務表 自動作成アプリ", layout="wide")

st.title("🏥 看護師勤務表 自動作成アプリ (OR-Tools最適化)")
st.markdown("""
指定された勤務条件・希望・禁則ペアを守りながら、チームバランスと夜勤・休日数を最適化した勤務表を自動生成します。
まずはサイドバーから**テンプレートExcelをダウンロード**し、入力してアップロードしてください。
""")

# シフト記号の定義
SHIFTS = ["日", "長", "入", "明", "△", "〇", "早", "遅", "時", "休", "N"]
WORK_SHIFTS = ["日", "長", "入", "明", "△", "〇", "早", "遅", "時"]
NIGHT_SHIFTS = ["入", "明", "△", "〇"]

# ---------------------------------------------------------
# 1. テンプレートExcel生成関数
# ---------------------------------------------------------
def create_template_excel(year, month):
    num_days = calendar.monthrange(year, month)[1]
    days = [f"{d}日" for d in range(1, num_days + 1)]
    
    # ① スタッフ設定シート
    staff_data = {
        "名前": [f"看護師{i:02d}" for i in range(1, 22)],
        "チーム": ["A", "B", "C"] * 7,
        "役割": ["リーダー", "一般", "新人", "一般", "一般", "一般", "時短"] * 3,
        "前月末_2日前": ["休"] * 21,
        "前月末_1日前": ["休"] * 21,
        "夜勤可否": ["可" if i % 7 != 6 else "不可" for i in range(21)],
    }
    df_staff = pd.DataFrame(staff_data)
    
    # ② 希望入力シート（空欄は希望なし、希望があればシフト記号を入力）
    req_data = {"名前": df_staff["名前"]}
    for d in days:
        req_data[d] = [""] * 21
    req_data["1日"][0] = "休"
    req_data["5日"][1] = "N"
    df_req = pd.DataFrame(req_data)
    
    # ③ 禁則ペアシート
    ng_data = {
        "スタッフ1": ["看護師01"],
        "スタッフ2": ["看護師02"],
        "対象シフト": ["夜勤のみ"], # "全シフト" または "夜勤のみ"
        "理由": ["相性NG（サンプル）"]
    }
    df_ng = pd.DataFrame(ng_data)
    
    # ④ 日別必要人数シート（純粋な「日」と夜勤などの枠）
    req_num_data = {
        "項目": ["日勤(純粋な日)", "夜勤(入/△)", "長日勤", "早出", "遅出④"]
    }
    for d in range(1, num_days + 1):
        weekday = calendar.weekday(year, month, d)
        is_weekend = weekday >= 5
        req_num_data[f"{d}日"] = [
            5 if is_weekend else 7,  # 純粋な日勤
            3,                       # 夜勤(入・△の合計など)
            1 if not is_weekend else 0,
            1,
            1
        ]
    df_req_num = pd.DataFrame(req_num_data)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_staff.to_excel(writer, sheet_name="スタッフ", index=False)
        df_req.to_excel(writer, sheet_name="希望", index=False)
        df_ng.to_excel(writer, sheet_name="禁則ペア", index=False)
        df_req_num.to_excel(writer, sheet_name="必要人数", index=False)
    return output.getvalue()

# ---------------------------------------------------------
# 2. サイドバー：基本設定・テンプレート・アップロード
# ---------------------------------------------------------
with st.sidebar:
    st.header("1. 作成対象年月")
    year = st.number_input("年", min_value=2024, max_value=2035, value=2026)
    month = st.number_input("月", min_value=1, max_value=12, value=12)
    
    st.header("2. テンプレート")
    template_bytes = create_template_excel(year, month)
    st.download_button(
        label="📥 入力用Excelテンプレートを取得",
        data=template_bytes,
        file_name=f"勤務表入力_{year}_{month:02d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    
    st.header("3. データアップロード")
    uploaded_file = st.file_uploader("入力済みExcelファイルをアップロード", type=["xlsx"])
    
    st.header("4. 勤務ルール設定")
    max_consec = st.slider("最大連続勤務日数", 3, 7, 5)
    target_holidays = st.slider("月の公休日数（「休」の数）", 7, 12, 9)
    max_solve_time = st.slider("最適化の最大計算時間(秒)", 10, 120, 30)

# ---------------------------------------------------------
# 3. 最適化ソルバー（OR-Tools CP-SAT）
# ---------------------------------------------------------
def solve_schedule(df_staff, df_req, df_ng, df_req_num, year, month, max_consec, target_holidays, time_limit):
    num_days = calendar.monthrange(year, month)[1]
    days = list(range(num_days))
    nurses = df_staff["名前"].tolist()
    num_nurses = len(nurses)
    
    model = cp_model.CpModel()
    
    # 変数: x[n, d, s] = 看護師n が d日目 にシフト s に入るなら 1
    x = {}
    for n in range(num_nurses):
        for d in days:
            for s in SHIFTS:
                x[n, d, s] = model.NewBoolVar(f"x_{n}_{d}_{s}")

    # 【ハード制約1】1日につき必ず1つのシフトを割り当てる
    for n in range(num_nurses):
        for d in days:
            model.Add(sum(x[n, d, s] for s in SHIFTS) == 1)

    # 【ハード制約2】希望入力の維持（100%通す）
    for n, name in enumerate(nurses):
        row = df_req[df_req["名前"] == name]
        if not row.empty:
            for d in days:
                col_name = f"{d+1}日"
                if col_name in row.columns:
                    val = str(row.iloc[0][col_name]).strip()
                    if val in SHIFTS:
                        model.Add(x[n, d, val] == 1)

    # 【ハード制約3】時短スタッフ・夜勤不可の制限
    for n in range(num_nurses):
        role = str(df_staff.iloc[n]["役割"]).strip()
        can_night = str(df_staff.iloc[n]["夜勤可否"]).strip()
        if can_night == "不可":
            for d in days:
                for s in ["長", "入", "明", "△", "〇"]:
                    model.Add(x[n, d, s] == 0)
        if role != "時短":
            for d in days:
                model.Add(x[n, d, "時"] == 0)

    # 【ハード制約4】前月末からの引き継ぎ（1日目の制約）
    for n in range(num_nurses):
        prev_1 = str(df_staff.iloc[n]["前月末_1日前"]).strip()
        if prev_1 == "入":
            model.Add(x[n, 0, "明"] == 1)
        elif prev_1 == "明":
            model.Add(x[n, 0, "休"] == 1)
        elif prev_1 == "△":
            model.Add(x[n, 0, "〇"] == 1)
        elif prev_1 == "〇":
            model.Add(x[n, 0, "休"] == 1)

    # 【ハード制約5】夜勤の連続パターン（入→明→休、△→〇→休）
    for n in range(num_nurses):
        for d in range(num_days - 1):
            # 「入」の翌日は必ず「明」
            model.Add(x[n, d, "入"] == x[n, d+1, "明"])
            # 「△」の翌日は必ず「〇」
            model.Add(x[n, d, "△"] == x[n, d+1, "〇"])
        for d in range(num_days - 2):
            # 「明」「〇」の翌日は必ず「休」
            model.Add(x[n, d, "明"] <= x[n, d+1, "休"])
            model.Add(x[n, d, "〇"] <= x[n, d+1, "休"])

    # 【ハード制約6】「長」と「入明」の回数を同じにする（セット管理）
    for n in range(num_nurses):
        count_long = sum(x[n, d, "長"] for d in days)
        count_iri = sum(x[n, d, "入"] for d in days)
        model.Add(count_long == count_iri)

    # 【ハード制約7】月の公休日数（「休」の数）
    for n in range(num_nurses):
        model.Add(sum(x[n, d, "休"] for d in days) == target_holidays)

    # 【ハード制約8】連続勤務の上限（例：5連勤まで）
    for n in range(num_nurses):
        for d in range(num_days - max_consec):
            # (max_consec + 1) 日間のうちに必ず1日以上は「休」または「N」があること
            model.Add(sum(x[n, d + k, "休"] + x[n, d + k, "N"] for k in range(max_consec + 1)) >= 1)

    # 【ハード制約9】日別の必要人数（純粋な「日」・夜勤・長日勤など）
    req_map = {str(row["項目"]).strip(): row for _, row in df_req_num.iterrows()}
    for d in days:
        col_name = f"{d+1}日"
        if "日勤(純粋な日)" in req_map:
            need = int(req_map["日勤(純粋な日)"][col_name])
            model.Add(sum(x[n, d, "日"] for n in range(num_nurses)) == need)
        if "夜勤(入/△)" in req_map:
            need = int(req_map["夜勤(入/△)"][col_name])
            model.Add(sum(x[n, d, "入"] + x[n, d, "△"] for n in range(num_nurses)) == need)
        if "長日勤" in req_map:
            need = int(req_map["長日勤"][col_name])
            model.Add(sum(x[n, d, "長"] for n in range(num_nurses)) == need)
        if "早出" in req_map:
            need = int(req_map["早出"][col_name])
            model.Add(sum(x[n, d, "早"] for n in range(num_nurses)) == need)
        if "遅出④" in req_map:
            need = int(req_map["遅出④"][col_name])
            model.Add(sum(x[n, d, "遅"] for n in range(num_nurses)) == need)

    # 【ハード制約10】禁則ペア（指定ペア + 新人同士の夜勤禁止）
    name_to_idx = {name: i for i, name in enumerate(nurses)}
    for _, row in df_ng.iterrows():
        n1_name = str(row["スタッフ1"]).strip()
        n2_name = str(row["スタッフ2"]).strip()
        scope = str(row["対象シフト"]).strip()
        if n1_name in name_to_idx and n2_name in name_to_idx:
            i, j = name_to_idx[n1_name], name_to_idx[n2_name]
            for d in days:
                if scope == "夜勤のみ":
                    model.Add(sum(x[i, d, s] for s in NIGHT_SHIFTS) + sum(x[j, d, s] for s in NIGHT_SHIFTS) <= 1)
                else:
                    # 同じ日に両方出勤するのを禁止
                    model.Add(sum(x[i, d, s] for s in WORK_SHIFTS) + sum(x[j, d, s] for s in WORK_SHIFTS) <= 1)

    # 新人同士の夜勤禁止（自動）
    newbies = [n for n in range(num_nurses) if str(df_staff.iloc[n]["役割"]).strip() == "新人"]
    for d in days:
        model.Add(sum(x[n, d, "入"] + x[n, d, "△"] for n in newbies) <= 1)

    # ---------------------------------------------------------
    # 【ソフト制約（努力目標）】目的関数で最大化・バランス調整
    # ---------------------------------------------------------
    penalties = []
    teams = sorted(df_staff["チーム"].astype(str).unique().tolist())

    # ① 夜勤時のチームバランス（各チームから可能な限り1名ずつ）
    for d in days:
        for t in teams:
            team_members = [n for n in range(num_nurses) if str(df_staff.iloc[n]["チーム"]) == t]
            if team_members:
                t_night = model.NewIntVar(0, len(team_members), f"tn_{d}_{t}")
                model.Add(t_night == sum(x[n, d, "入"] + x[n, d, "△"] for n in team_members))
                # 各チーム1名から外れるとペナルティ
                diff = model.NewIntVar(0, len(team_members), f"diff_n_{d}_{t}")
                model.AddAbsEquality(diff, t_night - 1)
                penalties.append(diff * 50)

    # ② 日勤時のチームバランス（各チームの偏りを減らす）
    for d in days:
        for t in teams:
            team_members = [n for n in range(num_nurses) if str(df_staff.iloc[n]["チーム"]) == t]
            if team_members:
                t_day = model.NewIntVar(0, len(team_members), f"td_{d}_{t}")
                model.Add(t_day == sum(x[n, d, "日"] for n in team_members))
                # 1日2名前後を基準に偏りにペナルティ
                diff_d = model.NewIntVar(0, len(team_members), f"diff_d_{d}_{t}")
                model.AddAbsEquality(diff_d, t_day - 2)
                penalties.append(diff_d * 10)

    # ③ 夜勤回数の均等化（夜勤可能な人の中で最大と最小の差を小さくする）
    night_ok = [n for n in range(num_nurses) if str(df_staff.iloc[n]["夜勤可否"]).strip() != "不可"]
    if night_ok:
        max_n = model.NewIntVar(0, num_days, "max_night")
        min_n = model.NewIntVar(0, num_days, "min_night")
        for n in night_ok:
            n_cnt = sum(x[n, d, "入"] + x[n, d, "△"] for d in days)
            model.Add(n_cnt <= max_n)
            model.Add(n_cnt >= min_n)
        penalties.append((max_n - min_n) * 40)

    # ④ 土日休みの均等化
    weekends = [d for d in days if calendar.weekday(year, month, d + 1) >= 5]
    if weekends:
        max_w = model.NewIntVar(0, len(weekends), "max_wknd")
        min_w = model.NewIntVar(0, len(weekends), "min_wknd")
        for n in range(num_nurses):
            w_cnt = sum(x[n, d, "休"] + x[n, d, "N"] for d in weekends)
            model.Add(w_cnt <= max_w)
            model.Add(w_cnt >= min_w)
        penalties.append((max_w - min_w) * 30)

    model.Minimize(sum(penalties))

    # 計算実行
    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = time_limit
    status = solver.Solve(model)

    if status in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        result_rows = []
        for n, name in enumerate(nurses):
            row = {
                "名前": name,
                "チーム": df_staff.iloc[n]["チーム"],
                "役割": df_staff.iloc[n]["役割"],
            }
            counts = {s: 0 for s in SHIFTS}
            for d in days:
                assigned = ""
                for s in SHIFTS:
                    if solver.Value(x[n, d, s]) == 1:
                        assigned = s
                        counts[s] += 1
                        break
                row[f"{d+1}日"] = assigned
            row["公休計"] = counts["休"]
            row["有休計"] = counts["N"]
            row["長"] = counts["長"]
            row["入明組"] = counts["入"]
            row["△〇組"] = counts["△"]
            result_rows.append(row)
        return pd.DataFrame(result_rows), solver.StatusName(status)
    else:
        return None, solver.StatusName(status)

# ---------------------------------------------------------
# 4. メイン画面表示・実行
# ---------------------------------------------------------
if uploaded_file is not None:
    try:
        df_staff = pd.read_excel(uploaded_file, sheet_name="スタッフ")
        df_req = pd.read_excel(uploaded_file, sheet_name="希望")
        df_ng = pd.read_excel(uploaded_file, sheet_name="禁則ペア")
        df_req_num = pd.read_excel(uploaded_file, sheet_name="必要人数")
        
        tabs = st.tabs(["スタッフ設定", "希望入力", "禁則ペア", "日別必要人数"])
        with tabs[0]: st.dataframe(df_staff, use_container_width=True)
        with tabs[1]: st.dataframe(df_req, use_container_width=True)
        with tabs[2]: st.dataframe(df_ng, use_container_width=True)
        with tabs[3]: st.dataframe(df_req_num, use_container_width=True)
        
        if st.button("🚀 勤務表を自動作成する", type="primary"):
            with st.spinner("最適化計算中... 条件が複雑な場合は数十秒かかります。"):
                df_result, status_name = solve_schedule(
                    df_staff, df_req, df_ng, df_req_num,
                    year, month, max_consec, target_holidays, max_solve_time
                )
            
            if df_result is not None:
                st.success(f"作成完了！（ステータス: {status_name}）")
                st.dataframe(df_result, use_container_width=True)
                
                # Excelダウンロード
                out_excel = io.BytesIO()
                with pd.ExcelWriter(out_excel, engine="openpyxl") as writer:
                    df_result.to_excel(writer, sheet_name="作成結果", index=False)
                st.download_button(
                    label="📥 完成した勤務表(Excel)をダウンロード",
                    data=out_excel.getvalue(),
                    file_name=f"看護師勤務表_{year}_{month:02d}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                
                # CSVダウンロード
                csv_data = df_result.to_csv(index=False).encode("utf-8-sig")
                st.download_button(
                    label="📥 完成した勤務表(CSV)をダウンロード",
                    data=csv_data,
                    file_name=f"看護師勤務表_{year}_{month:02d}.csv",
                    mime="text/csv"
                )
            else:
                st.error(f"条件を満たす勤務表が見つかりませんでした（ステータス: {status_name}）。必要人数や希望・禁則条件が厳しすぎる可能性があります。")
    except Exception as e:
        st.error(f"Excelファイルの読み込みエラー: {e}")
else:
    st.info("👈 まずは左のサイドバーから「入力用Excelテンプレート」をダウンロードし、データを入力してからアップロードしてください。")
