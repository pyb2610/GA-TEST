"""GA 지사분석: 1그룹 성과지표 점수화 + 군집분석 + 전처리 리포트를 엑셀로 생성."""
import os
import warnings

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from sklearn.cluster import KMeans
from sklearn.metrics import silhouette_score
from sklearn.preprocessing import StandardScaler

warnings.filterwarnings("ignore")
plt.rcParams["font.family"] = "NanumGothic"
plt.rcParams["axes.unicode_minus"] = False

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_PATH = os.path.join(BASE_DIR, "data", "branch_data.csv")
CHART_DIR = os.path.join(BASE_DIR, "output", "_charts")
OUTPUT_PATH = os.path.join(BASE_DIR, "output", "GA_지사분석_보고서.xlsx")

os.makedirs(CHART_DIR, exist_ok=True)

INDICATORS = {
    "보장성NCEV_가상": {"max": 20, "higher_better": True},
    "가동5만_가상": {"max": 5, "higher_better": True},
    "가동20만_가상": {"max": 5, "higher_better": True},
    "실수금률_가상": {"max": 5, "higher_better": True},
    "장기위험손해율_가상": {"max": 10, "higher_better": False},
    "장기1차년도손해율_가상": {"max": 10, "higher_better": False},
    "장기2차년도손해율_가상": {"max": 10, "higher_better": False},
    "유지율_4_가상": {"max": 10, "higher_better": True},
    "유지율_7_가상": {"max": 9, "higher_better": True},
    "유지율_13_가상": {"max": 8, "higher_better": True},
    "유지율_25_37_가상": {"max": 8, "higher_better": True},
}
SCORE_COLS = [f"{c}_점수" for c in INDICATORS]

CATEGORY_MAP = {
    "보장성NCEV_가상": "수익성",
    "가동5만_가상": "활동성",
    "가동20만_가상": "활동성",
    "실수금률_가상": "활동성",
    "장기위험손해율_가상": "손해율관리",
    "장기1차년도손해율_가상": "손해율관리",
    "장기2차년도손해율_가상": "손해율관리",
    "유지율_4_가상": "유지율",
    "유지율_7_가상": "유지율",
    "유지율_13_가상": "유지율",
    "유지율_25_37_가상": "유지율",
}


def score_indicator(series, max_score, higher_better):
    rank = series.rank(method="first", ascending=higher_better)
    scores = pd.qcut(rank, q=max_score, labels=list(range(1, max_score + 1)))
    return scores.astype(int)


def build_scores(df):
    out = df.copy()
    for col, spec in INDICATORS.items():
        out[f"{col}_점수"] = score_indicator(out[col], spec["max"], spec["higher_better"])
    out["총점"] = out[SCORE_COLS].sum(axis=1)
    return out


def cluster_main(df):
    X = StandardScaler().fit_transform(df[SCORE_COLS])
    km = KMeans(n_clusters=3, random_state=42, n_init=10)
    labels = km.fit_predict(X)
    df = df.copy()
    df["_cluster_raw"] = labels
    order = df.groupby("_cluster_raw")["총점"].mean().sort_values(ascending=False)
    name_map = {order.index[0]: "우수형", order.index[1]: "중간형", order.index[2]: "부진형"}
    df["성과군집"] = df["_cluster_raw"].map(name_map)
    df = df.drop(columns="_cluster_raw")
    return df


RESIDUAL_THRESHOLD = 0.15


def name_subtype(row_mean, overall_mean, overall_std):
    z = (row_mean - overall_mean) / overall_std.replace(0, 1)
    level = z.mean()
    residual = z - level  # 클러스터의 전반적 수준을 제외한, 지표별 상대적 강약 프로필
    cat_residual = residual.rename(index=lambda c: CATEGORY_MAP[c.replace("_점수", "")]).groupby(level=0).mean()
    top_cat = cat_residual.abs().sort_values(ascending=False).index[0]
    if abs(cat_residual[top_cat]) > RESIDUAL_THRESHOLD:
        direction = "강세" if cat_residual[top_cat] > 0 else "약세"
        return f"{top_cat} {direction}형"
    return "중간-상위형" if level > 0 else "중간-하위형"


def subdivide_middle(df):
    mid = df[df["성과군집"] == "중간형"].copy()
    X = StandardScaler().fit_transform(mid[SCORE_COLS])

    best_k, best_score, best_labels = None, -1, None
    sil_log = []
    for k in range(2, 6):
        km = KMeans(n_clusters=k, random_state=42, n_init=10)
        labels = km.fit_predict(X)
        score = silhouette_score(X, labels)
        sil_log.append((k, score))
        if score > best_score:
            best_k, best_score, best_labels = k, score, labels

    mid["_sub_raw"] = best_labels
    overall_mean = mid[SCORE_COLS].mean()
    overall_std = mid[SCORE_COLS].std()
    sub_names = {}
    for raw_id, grp in mid.groupby("_sub_raw"):
        sub_names[raw_id] = name_subtype(grp[SCORE_COLS].mean(), overall_mean, overall_std)
    # disambiguate duplicate names
    seen = {}
    for raw_id in list(sub_names):
        name = sub_names[raw_id]
        seen[name] = seen.get(name, 0) + 1
        if seen[name] > 1:
            sub_names[raw_id] = f"{name}({seen[name]})"

    mid["중간형_세부유형"] = mid["_sub_raw"].map(sub_names)
    mid = mid.drop(columns="_sub_raw")
    return mid, best_k, sil_log


# ---------- styling helpers ----------
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TITLE_FONT = Font(size=16, bold=True, color="1F4E78")
SUBTITLE_FONT = Font(size=11, italic=True, color="595959")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header_row(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER


def write_df(ws, df, start_row, start_col=1, header=True, autofit=True, number_format=None):
    r = start_row
    if header:
        for j, col in enumerate(df.columns):
            ws.cell(row=r, column=start_col + j, value=str(col))
        style_header_row(ws, r, start_col + len(df.columns) - 1)
        r += 1
    for _, row in df.iterrows():
        for j, val in enumerate(row):
            cell = ws.cell(row=r, column=start_col + j, value=(val.item() if hasattr(val, "item") else val))
            cell.border = BORDER
            if number_format and df.columns[j] in number_format:
                cell.number_format = number_format[df.columns[j]]
        r += 1
    if autofit:
        for j, col in enumerate(df.columns):
            width = max(10, min(28, int(df[col].astype(str).str.len().max() if len(df) else 10), len(str(col)) + 4))
            width = max(width, len(str(col)) + 2)
            ws.column_dimensions[get_column_letter(start_col + j)].width = width
    return r  # next free row


def add_title(ws, text, row=1, col=1, span=6, subtitle=None):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = TITLE_FONT
    if subtitle:
        ws.cell(row=row + 1, column=col, value=subtitle).font = SUBTITLE_FONT
    return row + (3 if subtitle else 2)


def insert_image(ws, path, anchor_cell):
    img = XLImage(path)
    ws.add_image(img, anchor_cell)


def savefig(fig, name):
    path = os.path.join(CHART_DIR, name)
    fig.savefig(path, dpi=140, bbox_inches="tight")
    plt.close(fig)
    return path


PALETTE = ["#1F4E78", "#2E86AB", "#F2A65A", "#E15759", "#59A14F", "#B07AA1"]


# ================= main =================
def main():
    raw = pd.read_csv(DATA_PATH, encoding="utf-8-sig")
    g1 = raw[raw["그룹분류"] == "1그룹"].reset_index(drop=True)

    scored = build_scores(g1)
    clustered = cluster_main(scored)
    mid_sub, best_k, sil_log = subdivide_middle(clustered)
    clustered = clustered.merge(
        mid_sub[["상호명_가상", "중간형_세부유형"]], on="상호명_가상", how="left"
    )
    print("점수 분포 균등성 체크 (표준편차가 작을수록 균등):")
    for col in SCORE_COLS:
        vc = clustered[col].value_counts().sort_index()
        print(f"  {col}: {vc.to_dict()}  std={vc.std():.2f}")
    print("성과군집 평균 총점:")
    print(clustered.groupby("성과군집")["총점"].mean().sort_values(ascending=False))
    print(f"중간형 최적 서브군집 수: {best_k}, silhouette log={sil_log}")

    wb = Workbook()
    wb.remove(wb.active)

    # ---------------- 시트 1: 요약 ----------------
    ws = wb.create_sheet("요약")
    r = add_title(ws, "GA 지사분석 보고서 — 1그룹 성과 군집분석", subtitle="성과지표 기반 상대점수화 및 K-means 군집분석 결과")
    ws.cell(row=r, column=1, value="분석 대상").font = Font(bold=True)
    ws.cell(row=r, column=2, value=f"1그룹 지사(상호명_가상) {len(clustered)}개, 사업단_가상 {clustered['사업단_가상'].nunique()}개, 조직명_가상 {clustered['조직명_가상'].nunique()}개")
    r += 1
    ws.cell(row=r, column=1, value="점수 산정 방식").font = Font(bold=True)
    ws.cell(row=r, column=2, value="지표별 순위를 배점 구간 수만큼 균등분할(qcut)한 상대(백분위) 점수, 총점 100점")
    r += 1
    ws.cell(row=r, column=1, value="군집 방식").font = Font(bold=True)
    ws.cell(row=r, column=2, value="11개 지표 점수 표준화 후 K-means(k=3) → 우수형/중간형/부진형, 중간형은 실루엣 스코어 기반 재군집")
    r += 2

    summary_tbl = clustered["성과군집"].value_counts().reindex(["우수형", "중간형", "부진형"]).rename_axis("성과군집").reset_index(name="지사수")
    summary_tbl["비중(%)"] = (summary_tbl["지사수"] / summary_tbl["지사수"].sum() * 100).round(1)
    r = write_df(ws, summary_tbl, r) + 1

    fig, ax = plt.subplots(figsize=(5, 3.2))
    colors = [PALETTE[0], PALETTE[2], PALETTE[3]]
    ax.bar(summary_tbl["성과군집"], summary_tbl["지사수"], color=colors)
    ax.set_title("1그룹 성과군집별 지사 수")
    ax.set_ylabel("지사 수")
    for i, v in enumerate(summary_tbl["지사수"]):
        ax.text(i, v + 3, str(v), ha="center")
    path = savefig(fig, "summary_cluster_count.png")
    insert_image(ws, path, f"A{r}")

    # ---------------- 시트 2: 점수산정기준 ----------------
    ws = wb.create_sheet("점수산정기준")
    r = add_title(ws, "지표별 점수 산정 기준", subtitle="순위를 배점 구간 수로 균등분할하는 상대(백분위) 방식 — 점수대별 지사 수가 고르게 분포")
    crit = pd.DataFrame(
        [
            {"지표": k, "방향": ("높을수록 좋음" if v["higher_better"] else "낮을수록 좋음"), "배점(만점)": v["max"], "산정방식": "qcut(순위, 배점구간) — 구간별 지사수 균등"}
            for k, v in INDICATORS.items()
        ]
    )
    total_row = pd.DataFrame([{"지표": "합계", "방향": "-", "배점(만점)": crit["배점(만점)"].sum(), "산정방식": "-"}])
    crit = pd.concat([crit, total_row], ignore_index=True)
    write_df(ws, crit, r)

    # ---------------- 시트 3: 1그룹 점수/군집 원본 ----------------
    ws = wb.create_sheet("1그룹_점수_군집")
    r = add_title(ws, "1그룹 지사별 지표·점수·군집 결과")
    display_cols = ["상호명_가상", "사업단_가상", "조직명_가상"] + list(INDICATORS.keys()) + SCORE_COLS + ["총점", "성과군집", "중간형_세부유형"]
    tbl = clustered[display_cols].sort_values("총점", ascending=False).reset_index(drop=True)
    numfmt = {c: "0.00" for c in INDICATORS} | {c: "0" for c in SCORE_COLS} | {"총점": "0"}
    header_row = r
    end_row = write_df(ws, tbl, r, number_format=numfmt) - 1
    ws.freeze_panes = ws.cell(row=header_row + 1, column=4)
    total_col_idx = display_cols.index("총점") + 1
    col_letter = get_column_letter(total_col_idx)
    rule = ColorScaleRule(
        start_type="min", start_color="F8696B",
        mid_type="percentile", mid_value=50, mid_color="FFEB84",
        end_type="max", end_color="63BE7B",
    )
    ws.conditional_formatting.add(f"{col_letter}{header_row+1}:{col_letter}{end_row}", rule)

    # ---------------- 시트 4: 그룹특징 비교 ----------------
    ws = wb.create_sheet("그룹특징_비교")
    r = add_title(ws, "성과군집별(우수형/중간형/부진형) 특징 비교")
    profile = clustered.groupby("성과군집")[SCORE_COLS + ["총점"]].mean().reindex(["우수형", "중간형", "부진형"]).round(1)
    profile_disp = profile.reset_index()
    profile_disp.columns = ["성과군집"] + [c.replace("_점수", "") for c in SCORE_COLS] + ["총점"]
    r = write_df(ws, profile_disp, r) + 1

    labels = [c.replace("_점수", "") for c in SCORE_COLS]
    angles = np.linspace(0, 2 * np.pi, len(labels), endpoint=False).tolist()
    angles += angles[:1]
    fig = plt.figure(figsize=(6.5, 6.5))
    ax = fig.add_subplot(111, polar=True)
    for i, grp in enumerate(["우수형", "중간형", "부진형"]):
        norm_vals = (profile.loc[grp, SCORE_COLS] / [INDICATORS[c.replace("_점수", "")]["max"] for c in SCORE_COLS]).tolist()
        norm_vals += norm_vals[:1]
        ax.plot(angles, norm_vals, label=grp, color=colors[i])
        ax.fill(angles, norm_vals, alpha=0.08, color=colors[i])
    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(labels, fontsize=8)
    ax.set_yticklabels([])
    ax.set_title("군집별 지표 점수 프로필(배점 대비 비율)", pad=20)
    ax.legend(loc="upper right", bbox_to_anchor=(1.3, 1.1))
    path = savefig(fig, "cluster_radar.png")
    insert_image(ws, path, f"A{r}")

    # ---------------- 시트 5: 중간형 세부유형 ----------------
    ws = wb.create_sheet("중간형_세부유형")
    r = add_title(ws, "중간형 세부 유형 분석", subtitle=f"실루엣 스코어 기준 최적 서브군집 수 = {best_k}")
    sil_df = pd.DataFrame(sil_log, columns=["k(군집수)", "실루엣스코어"]).round(4)
    r = write_df(ws, sil_df, r) + 1

    sub_profile = mid_sub.groupby("중간형_세부유형")[SCORE_COLS + ["총점"]].mean().round(1)
    sub_count = mid_sub["중간형_세부유형"].value_counts()
    sub_disp = sub_profile.reset_index()
    sub_disp.insert(1, "지사수", sub_disp["중간형_세부유형"].map(sub_count).values)
    sub_disp.columns = ["세부유형", "지사수"] + [c.replace("_점수", "") for c in SCORE_COLS] + ["총점"]
    r = write_df(ws, sub_disp, r) + 1

    fig, ax = plt.subplots(figsize=(7, 4))
    x = np.arange(len(sub_profile.index))
    width = 0.9 / len(SCORE_COLS)
    for i, col in enumerate(SCORE_COLS):
        vals = sub_profile[col] / INDICATORS[col.replace("_점수", "")]["max"]
        ax.bar(x + i * width, vals, width=width, label=col.replace("_점수", ""))
    ax.set_xticks(x + width * len(SCORE_COLS) / 2)
    ax.set_xticklabels(sub_profile.index, rotation=15)
    ax.set_ylabel("배점 대비 비율")
    ax.set_title("중간형 세부유형별 지표 프로필")
    ax.legend(fontsize=6, ncol=3, loc="upper center", bbox_to_anchor=(0.5, -0.25))
    path = savefig(fig, "middle_subtype_bar.png")
    insert_image(ws, path, f"A{r}")

    detail_r = r + 25
    ws.cell(row=detail_r, column=1, value="세부유형별 지사 목록(상위 총점순)").font = Font(bold=True)
    detail_tbl = mid_sub[["상호명_가상", "사업단_가상", "조직명_가상", "중간형_세부유형", "총점"]].sort_values(
        ["중간형_세부유형", "총점"], ascending=[True, False]
    ).reset_index(drop=True)
    write_df(ws, detail_tbl, detail_r + 1)

    # ---------------- 전처리 (전체 데이터 1/2/3그룹) ----------------
    build_preprocessing_sheets(wb, raw)

    wb.save(OUTPUT_PATH)
    print(f"저장 완료: {OUTPUT_PATH}")


def build_preprocessing_sheets(wb, raw):
    # Q1
    ws = wb.create_sheet("전처리_Q1")
    r = add_title(ws, "Q1. 사업단별·조직별 상호명 개수", subtitle="groupby(['사업단_가상','조직명_가상']).size()")
    q1 = raw.groupby(["사업단_가상", "조직명_가상"]).size().reset_index(name="상호명_개수")
    write_df(ws, q1, r)

    # Q2
    ws = wb.create_sheet("전처리_Q2")
    r = add_title(ws, "Q2. 사업단별 주요 지표 평균", subtitle="groupby('사업단_가상')[지표].mean()")
    q2_cols = ["보장성NCEV_가상", "가동5만_가상", "가동20만_가상", "실수금률_가상", "장기위험손해율_가상", "장기1차년도손해율_가상", "장기2차년도손해율_가상"]
    q2 = raw.groupby("사업단_가상")[q2_cols].mean().round(2).reset_index()
    write_df(ws, q2, r)

    # Q3
    ws = wb.create_sheet("전처리_Q3")
    r = add_title(ws, "Q3. 사업단별 평균 보장성NCEV 비교")
    ncev_by_dept = raw.groupby("사업단_가상")["보장성NCEV_가상"].mean().sort_values(ascending=False)
    top_dept, bottom_dept = ncev_by_dept.index[0], ncev_by_dept.index[-1]
    diff = ncev_by_dept.iloc[0] - ncev_by_dept.iloc[-1]
    ws.cell(row=r, column=1, value=f"평균 NCEV 최고 사업단: {top_dept} ({ncev_by_dept.iloc[0]:.1f})").font = Font(bold=True)
    r += 1
    ws.cell(row=r, column=1, value=f"평균 NCEV 최저 사업단: {bottom_dept} ({ncev_by_dept.iloc[-1]:.1f})").font = Font(bold=True)
    r += 1
    ws.cell(row=r, column=1, value=f"최고-최저 차이: {diff:.1f}").font = Font(bold=True)
    r += 2
    q3_tbl = ncev_by_dept.round(2).reset_index()
    q3_tbl.columns = ["사업단_가상", "평균보장성NCEV"]
    r = write_df(ws, q3_tbl, r) + 1

    top_df = raw[raw["사업단_가상"] == top_dept]
    ws.cell(row=r, column=1, value=f"3-1. {top_dept} 소속 조직 수: {top_df['조직명_가상'].nunique()}개 / 상호명 수: {top_df['상호명_가상'].nunique()}개").font = Font(bold=True)
    r += 2
    ws.cell(row=r, column=1, value=f"3-2. {top_dept} 내 보장성NCEV Top10 상호명").font = Font(bold=True)
    r += 1
    top10 = top_df.nlargest(10, "보장성NCEV_가상")[["상호명_가상", "조직명_가상", "보장성NCEV_가상"]].reset_index(drop=True)
    write_df(ws, top10, r)

    # Q4 - hist
    ws = wb.create_sheet("전처리_Q4")
    r = add_title(ws, "Q4. 그룹별 사업단 평균 보장성NCEV 분포", subtitle="히스토그램(hist plot)")
    dept_group_ncev = raw.groupby(["그룹분류", "사업단_가상"])["보장성NCEV_가상"].mean().reset_index()
    r = write_df(ws, dept_group_ncev.round(2), r) + 1
    fig, axes = plt.subplots(1, 3, figsize=(12, 3.8), sharey=True)
    for ax, grp in zip(axes, ["1그룹", "2그룹", "3그룹"]):
        vals = dept_group_ncev[dept_group_ncev["그룹분류"] == grp]["보장성NCEV_가상"]
        ax.hist(vals, bins=8, color=PALETTE[1], edgecolor="white")
        ax.set_title(grp)
        ax.set_xlabel("사업단 평균 보장성NCEV")
    axes[0].set_ylabel("사업단 수")
    fig.suptitle("그룹별 사업단 평균 보장성NCEV 히스토그램", y=1.05)
    fig.tight_layout()
    path = savefig(fig, "q4_hist.png")
    insert_image(ws, path, f"A{r}")

    # Q5 - box
    ws = wb.create_sheet("전처리_Q5")
    r = add_title(ws, "Q5. 그룹별 사업단 평균 가동5만/가동20만 분포", subtitle="박스플롯(box plot)")
    dept_group_act = raw.groupby(["그룹분류", "사업단_가상"])[["가동5만_가상", "가동20만_가상"]].mean().reset_index()
    r = write_df(ws, dept_group_act.round(2), r) + 1
    box_colors = [PALETTE[0], PALETTE[2], PALETTE[3]]
    fig, axes = plt.subplots(1, 2, figsize=(9, 4))
    for ax, col in zip(axes, ["가동5만_가상", "가동20만_가상"]):
        data = [dept_group_act[dept_group_act["그룹분류"] == g][col].dropna() for g in ["1그룹", "2그룹", "3그룹"]]
        bp = ax.boxplot(data, tick_labels=["1그룹", "2그룹", "3그룹"], patch_artist=True)
        for patch, c in zip(bp["boxes"], box_colors):
            patch.set_facecolor(c)
            patch.set_alpha(0.6)
        ax.set_title(col)
    fig.suptitle("그룹별 사업단 평균 가동률 박스플롯", y=1.05)
    fig.tight_layout()
    path = savefig(fig, "q5_box.png")
    insert_image(ws, path, f"A{r}")

    # Q6
    ws = wb.create_sheet("전처리_Q6")
    r = add_title(ws, "Q6. 사업단별 장기1차→2차년도손해율 증가폭")
    dept_loss = raw.groupby("사업단_가상")[["장기1차년도손해율_가상", "장기2차년도손해율_가상"]].mean()
    dept_loss["증가폭"] = dept_loss["장기2차년도손해율_가상"] - dept_loss["장기1차년도손해율_가상"]
    dept_loss = dept_loss.sort_values("증가폭").round(2).reset_index()
    min_dept = dept_loss.iloc[0]["사업단_가상"]
    ws.cell(row=r, column=1, value=f"증가폭이 가장 적은 사업단: {min_dept} (증가폭 {dept_loss.iloc[0]['증가폭']:.2f})").font = Font(bold=True)
    r += 2
    r = write_df(ws, dept_loss, r) + 1

    branch = raw[raw["사업단_가상"] == min_dept].copy()
    branch["증가폭"] = branch["장기2차년도손해율_가상"] - branch["장기1차년도손해율_가상"]
    ws.cell(row=r, column=1, value=f"6-1. {min_dept} 내 증가폭 최소 상호명 Top10").font = Font(bold=True)
    r += 1
    small10 = branch.nsmallest(10, "증가폭")[["상호명_가상", "조직명_가상", "장기1차년도손해율_가상", "장기2차년도손해율_가상", "증가폭"]].reset_index(drop=True)
    r = write_df(ws, small10.round(2), r) + 1

    ws.cell(row=r, column=1, value=f"6-2. {min_dept} 내 증가폭 최대 상호명 Top10").font = Font(bold=True)
    r += 1
    large10 = branch.nlargest(10, "증가폭")[["상호명_가상", "조직명_가상", "장기1차년도손해율_가상", "장기2차년도손해율_가상", "증가폭"]].reset_index(drop=True)
    write_df(ws, large10.round(2), r)


if __name__ == "__main__":
    main()
