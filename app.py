import re
from io import BytesIO

import pandas as pd
import streamlit as st

st.set_page_config(page_title="ME Code Cost Management", page_icon="📊", layout="wide")

st.title("📊 ME Code Cost Management")
st.caption("브랜드별 요약 · ME코드별 상세 · 월별 비용 비교")

# -------------------------------------------------------------------
# 공통 함수
# -------------------------------------------------------------------
def clean_text(value):
    if pd.isna(value):
        return ""
    return str(value).replace("\xa0", " ").strip()


def norm_code(value):
    return clean_text(value).upper().replace(" ", "")


def is_me_code(value):
    return bool(re.fullmatch(r"K?ME[A-Z0-9]+", norm_code(value)))


def canonical_brand(value):
    """관리 파일의 브랜드 표기를 Inventory/비용 파일 표기와 통일."""
    text = clean_text(value)
    key = re.sub(r"\s+", " ", text).upper()
    aliases = {
        "LIPCARE": "LIP",
        "LIP": "LIP",
        "LOTION": "LOTION",
        "ACNES": "ACNES",
        "HADALABO": "HADALABO",
        "ROLL ON LOTION": "ROLLON",
        "ROLLON": "ROLLON",
        "MELANO CC": "MELANO CC",
        "HAND": "HAND",
    }
    return aliases.get(key, text)


def to_number(value):
    if pd.isna(value) or clean_text(value) == "":
        return 0.0
    if isinstance(value, str):
        value = value.replace(",", "").replace("₩", "").strip()
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def normalize_month(value):
    text = clean_text(value)
    if not text:
        return ""
    try:
        return str(int(float(text))).zfill(4)
    except ValueError:
        digits = re.sub(r"\D", "", text)
        return digits[-4:] if len(digits) >= 4 else digits


def money_format(df, columns):
    result = df.copy()
    for col in columns:
        if col in result.columns:
            result[col] = result[col].round(0)
    return result


# -------------------------------------------------------------------
# 1) ME코드-브랜드 관리 파일
# 실제 파일: Sheet1, 2행 헤더 / ME CODE, BRAND 컬럼
# -------------------------------------------------------------------
def load_brand_mapping(uploaded_file):
    raw = pd.read_excel(uploaded_file, sheet_name=0, header=1, dtype=object)
    raw.columns = [clean_text(c).upper() for c in raw.columns]

    code_col = next((c for c in raw.columns if c.replace(" ", "") == "MECODE"), None)
    brand_col = next((c for c in raw.columns if c == "BRAND"), None)
    if not code_col or not brand_col:
        raise ValueError("ME코드 관리 파일에서 'ME CODE'와 'BRAND' 컬럼을 찾지 못했습니다.")

    raw["ME CODE"] = raw[code_col].map(norm_code)
    raw["MAPPING BRAND"] = raw[brand_col].map(clean_text)
    raw = raw[raw["ME CODE"].map(is_me_code)]
    raw = raw[raw["MAPPING BRAND"] != ""]
    raw = raw[["ME CODE", "MAPPING BRAND"]].drop_duplicates()

    # 같은 ME코드에 여러 브랜드가 연결된 경우도 보존
    mapping = raw.groupby("ME CODE")["MAPPING BRAND"].apply(lambda x: list(dict.fromkeys(x))).to_dict()
    return mapping, raw


# -------------------------------------------------------------------
# 2) Inventory 파일
# 실제 월별 시트 구조:
# B=입고 구분, C=입고일, D=입고번호, E=브랜드, F=ME코드,
# G=수량, I=원화 매입금액, K=TAX & LOCAL EXP
# -------------------------------------------------------------------
def load_inventory(uploaded_file):
    excel = pd.ExcelFile(uploaded_file)
    records = []

    for sheet in excel.sheet_names:
        month = normalize_month(sheet)
        if not re.fullmatch(r"26\d{2}", month):
            continue

        raw = pd.read_excel(excel, sheet_name=sheet, header=None, dtype=object)
        current_type = ""
        last_date = ""
        last_invoice = ""

        for _, row in raw.iterrows():
            # B열: 수입입고 / 국내입고 / QC 등
            type_value = clean_text(row.iloc[1]) if len(row) > 1 else ""
            if type_value in ["수입입고", "국내입고", "QC"]:
                current_type = type_value

            # C, D열의 날짜와 입고번호는 같은 입고 건의 ME코드 행에 이어서 적용
            date_value = row.iloc[2] if len(row) > 2 else None
            invoice_value = row.iloc[3] if len(row) > 3 else None
            if not pd.isna(date_value) and clean_text(date_value):
                try:
                    last_date = pd.to_datetime(date_value).strftime("%Y-%m-%d")
                except Exception:
                    last_date = clean_text(date_value)
            if not pd.isna(invoice_value) and clean_text(invoice_value):
                last_invoice = clean_text(invoice_value)

            brand = clean_text(row.iloc[4]) if len(row) > 4 else ""
            code = norm_code(row.iloc[5]) if len(row) > 5 else ""

            if current_type not in ["수입입고", "국내입고"] or not is_me_code(code):
                continue

            records.append({
                "월": month,
                "입고구분": current_type,
                "입고일": last_date,
                "입고번호": last_invoice,
                "Inventory 브랜드": brand,
                "ME CODE": code,
                "입고수량": to_number(row.iloc[6]) if len(row) > 6 else 0,
                "매입금액(KRW)": to_number(row.iloc[8]) if len(row) > 8 else 0,
                # TAX & LOCAL EXP는 부대비용 파일의 LANDED COST와 중복될 수 있어
                # 참고용으로만 보관하고 총 부대비용에 다시 더하지 않음.
                "Inventory TAX & LOCAL EXP(KRW)": to_number(row.iloc[10]) if len(row) > 10 else 0,
            })

    return pd.DataFrame(records)


# -------------------------------------------------------------------
# 3) 부대비용 파일
# FY2627 시트: 일반 LANDED COST와 KPTA/OATC QC 행이 함께 있음.
# 일반 비용은 ME코드별로 기재된 배분 완료 금액으로 사용.
# QC 종류는 마지막 열(Unnamed: 11)에 기재되어 있음.
# -------------------------------------------------------------------
def load_costs(uploaded_file):
    raw = pd.read_excel(uploaded_file, sheet_name="FY2627", header=0, dtype=object)
    raw.columns = [clean_text(c) for c in raw.columns]

    required = ["OV DATE", "BRAND", "MECODE", "LANDED COST (관세, 통관비, 포워딩비)"]
    missing = [c for c in required if c not in raw.columns]
    if missing:
        raise ValueError(f"부대비용 파일에 필요한 컬럼이 없습니다: {', '.join(missing)}")

    qc_col = raw.columns[-1]  # 현재 파일의 Unnamed: 11 (KPTA/OATC)
    data = pd.DataFrame({
        "월": raw["OV DATE"].map(normalize_month),
        "원본 브랜드": raw["BRAND"].map(clean_text),
        "ME CODE": raw["MECODE"].map(norm_code),
        "비용금액": raw["LANDED COST (관세, 통관비, 포워딩비)"].map(to_number),
        "QC 구분": raw[qc_col].map(lambda x: clean_text(x).upper()),
    })
    data = data[(data["월"] != "") & data["ME CODE"].map(is_me_code)]

    def classify(value):
        value = clean_text(value).upper()
        if value == "KPTA":
            return "KPTA"
        if value == "OATC":
            return "OATC"
        if value == "":
            return "일반 부대비용"
        return "기타 QC/비용"

    data["비용종류"] = data["QC 구분"].map(classify)

    # 동일 행이 여러 번 있어도 임의 삭제하지 않고 원본 금액을 모두 합산.
    # 실제 중복 청구인지 여부는 원본 청구서/증빙으로 확인해야 함.
    duplicate_mask = data.duplicated(
        subset=["월", "ME CODE", "비용금액", "비용종류", "원본 브랜드"], keep=False
    )
    duplicate_rows = data[duplicate_mask & data["비용종류"].isin(["KPTA", "OATC"])].copy()

    pivot = data.pivot_table(
        index=["월", "ME CODE"],
        columns="비용종류",
        values="비용금액",
        aggfunc="sum",
        fill_value=0,
    ).reset_index()
    pivot.columns.name = None

    for col in ["일반 부대비용", "KPTA", "OATC", "기타 QC/비용"]:
        if col not in pivot.columns:
            pivot[col] = 0.0

    # 브랜드는 같은 월/ME코드에 기록된 첫 번째 비어 있지 않은 값 사용
    cost_brand = (
        data[data["원본 브랜드"] != ""]
        .groupby(["월", "ME CODE"])["원본 브랜드"]
        .first()
        .reset_index()
        .rename(columns={"원본 브랜드": "비용파일 브랜드"})
    )
    pivot = pivot.merge(cost_brand, on=["월", "ME CODE"], how="left")
    return pivot, data, duplicate_rows


# -------------------------------------------------------------------
# 4) 데이터 결합 및 계산
# - 일반 부대비용: 부대비용 파일의 ME코드별 LANDED COST를 사용
# - QC 비용: 해당 ME코드에 직접 귀속
# - Inventory TAX & LOCAL EXP는 LANDED COST와 중복 가능성이 있어 합산하지 않음
# -------------------------------------------------------------------
def build_detail(inventory, costs, mapping):
    if inventory.empty and costs.empty:
        return pd.DataFrame()

    if inventory.empty:
        inv = pd.DataFrame(columns=["월", "입고구분", "입고일", "입고번호", "Inventory 브랜드", "ME CODE", "입고수량", "매입금액(KRW)", "Inventory TAX & LOCAL EXP(KRW)"])
    else:
        inv = inventory.copy()

    # 월+ME코드+입고구분 단위로 집계 (동일 월 다건 입고 합산)
    if not inv.empty:
        inv_agg = inv.groupby(["월", "ME CODE", "입고구분"], as_index=False).agg({
            "입고일": "first",
            "입고번호": lambda x: ", ".join(dict.fromkeys([v for v in x if v])),
            "Inventory 브랜드": lambda x: next((v for v in x if v), ""),
            "입고수량": "sum",
            "매입금액(KRW)": "sum",
            "Inventory TAX & LOCAL EXP(KRW)": "sum",
        })
    else:
        inv_agg = inv

    # 비용은 수입입고 행에만 연결. 국내입고는 비용을 임의로 붙이지 않음.
    imports = inv_agg[inv_agg["입고구분"] == "수입입고"].copy() if not inv_agg.empty else inv_agg.copy()
    domestic = inv_agg[inv_agg["입고구분"] == "국내입고"].copy() if not inv_agg.empty else inv_agg.copy()

    if not imports.empty:
        detail_import = imports.merge(costs, on=["월", "ME CODE"], how="outer")
    else:
        detail_import = costs.copy()
        for col in ["입고구분", "입고일", "입고번호", "Inventory 브랜드", "입고수량", "매입금액(KRW)", "Inventory TAX & LOCAL EXP(KRW)"]:
            detail_import[col] = None

    # 수입입고에 해당하는 Inventory가 없는 비용은 별도 미매칭 표시
    detail_import["입고구분"] = detail_import["입고구분"].fillna("비용만 존재(입고 미매칭)")
    detail_import["입고수량"] = pd.to_numeric(detail_import["입고수량"], errors="coerce").fillna(0)
    detail_import["매입금액(KRW)"] = pd.to_numeric(detail_import["매입금액(KRW)"], errors="coerce").fillna(0)
    detail_import["Inventory TAX & LOCAL EXP(KRW)"] = pd.to_numeric(detail_import["Inventory TAX & LOCAL EXP(KRW)"], errors="coerce").fillna(0)

    # 국내입고는 비용을 0으로 둠
    if not domestic.empty:
        for col in ["일반 부대비용", "KPTA", "OATC", "기타 QC/비용", "비용파일 브랜드"]:
            domestic[col] = 0 if col != "비용파일 브랜드" else ""
        detail = pd.concat([detail_import, domestic], ignore_index=True, sort=False)
    else:
        detail = detail_import.copy()

    for col in ["일반 부대비용", "KPTA", "OATC", "기타 QC/비용"]:
        if col not in detail.columns:
            detail[col] = 0.0
        detail[col] = pd.to_numeric(detail[col], errors="coerce").fillna(0)

    # 브랜드 우선순위: Inventory > 부대비용 파일 > ME코드 관리 파일
    def resolve_brand(row):
        candidates = mapping.get(norm_code(row.get("ME CODE", "")), [])
        observed = [row.get("Inventory 브랜드", ""), row.get("비용파일 브랜드", "")]
        observed = [canonical_brand(x) for x in observed if clean_text(x)]

        if len(candidates) == 1:
            # ME코드 관리 파일을 우선 기준으로 사용
            return canonical_brand(candidates[0])
        if len(candidates) > 1:
            canonical_candidates = [canonical_brand(x) for x in candidates]
            matches = [x for x in canonical_candidates if x in observed]
            return matches[0] if len(set(matches)) == 1 else "브랜드 확인 필요"
        if observed:
            return observed[0]
        return "미등록"

    detail["브랜드"] = detail.apply(resolve_brand, axis=1)
    def brand_check(row):
        expected = row["브랜드"]
        if expected in ["미등록", "브랜드 확인 필요"]:
            return "확인 필요"
        source_brands = [row.get("Inventory 브랜드", ""), row.get("비용파일 브랜드", "")]
        source_brands = [canonical_brand(x) for x in source_brands if clean_text(x)]
        return "불일치 확인" if any(x != expected for x in source_brands) else "정상"
    detail["브랜드 확인"] = detail.apply(brand_check, axis=1)
    detail["총 부대비용(KRW)"] = detail[["일반 부대비용", "KPTA", "OATC", "기타 QC/비용"]].sum(axis=1)
    detail["개당 부대비용(KRW)"] = detail.apply(
        lambda r: r["총 부대비용(KRW)"] / r["입고수량"] if r["입고수량"] > 0 else None,
        axis=1,
    )
    detail["총 원가 참고액(KRW)"] = detail["매입금액(KRW)"] + detail["총 부대비용(KRW)"]

    columns = [
        "월", "입고구분", "입고일", "입고번호", "브랜드", "ME CODE", "입고수량",
        "매입금액(KRW)", "일반 부대비용", "KPTA", "OATC", "기타 QC/비용",
        "총 부대비용(KRW)", "개당 부대비용(KRW)", "총 원가 참고액(KRW)",
        "브랜드 확인", "Inventory TAX & LOCAL EXP(KRW)",
    ]
    for col in columns:
        if col not in detail.columns:
            detail[col] = None
    detail = detail[columns].copy()
    detail = detail.rename(columns={
        "일반 부대비용": "관세·통관비·포워딩비(배분완료)",
        "KPTA": "KPTA QC",
        "OATC": "OATC QC",
    })
    return detail.sort_values(["월", "브랜드", "ME CODE"], na_position="last")


def make_excel(detail, brand_summary, monthly_summary):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        detail.to_excel(writer, index=False, sheet_name="ME코드별 상세")
        brand_summary.to_excel(writer, index=False, sheet_name="브랜드별 요약")
        monthly_summary.to_excel(writer, index=False, sheet_name="월별 비교")
    output.seek(0)
    return output


# -------------------------------------------------------------------
# 화면: 파일 업로드
# -------------------------------------------------------------------
st.subheader("1. 원본 파일 업로드")
col1, col2, col3 = st.columns(3)
with col1:
    inventory_file = st.file_uploader("Inventory 파일 (.xls / .xlsx)", type=["xls", "xlsx"])
with col2:
    cost_file = st.file_uploader("부대비용 파일 (.xlsx)", type=["xlsx"])
with col3:
    mapping_file = st.file_uploader("ME코드-브랜드 관리 파일 (.xlsx)", type=["xlsx"])

st.info(
    "일반 부대비용은 FY2627 파일의 ME코드별 LANDED COST 금액을 이미 배분된 값으로 사용합니다. "
    "Inventory의 TAX & LOCAL EXP는 같은 비용일 수 있어 총 부대비용에 중복 합산하지 않습니다."
)

if not (inventory_file and cost_file and mapping_file):
    st.warning("세 파일을 모두 업로드하면 분석 결과가 표시됩니다.")
    st.stop()

try:
    mapping, mapping_table = load_brand_mapping(mapping_file)
    inventory_df = load_inventory(inventory_file)
    cost_pivot, cost_raw, duplicate_qc = load_costs(cost_file)
    detail_df = build_detail(inventory_df, cost_pivot, mapping)
except Exception as exc:
    st.error(f"파일을 읽거나 계산하는 중 오류가 발생했습니다: {exc}")
    st.stop()

if detail_df.empty:
    st.warning("분석할 데이터가 없습니다. 월별 시트와 ME코드 컬럼을 확인해 주세요.")
    st.stop()

# -------------------------------------------------------------------
# 데이터 품질 알림
# -------------------------------------------------------------------
st.subheader("2. 데이터 확인")
q1, q2, q3, q4 = st.columns(4)
q1.metric("Inventory ME코드 행", f"{len(inventory_df):,}")
q2.metric("부대비용 ME코드 행", f"{len(cost_raw):,}")
q3.metric("브랜드 매핑 ME코드", f"{len(mapping):,}")
q4.metric("동일 QC 행 후보", f"{len(duplicate_qc):,}")

if len(duplicate_qc) > 0:
    with st.expander("중복 가능성이 있는 QC 원본 행 확인"):
        st.warning(
            "동일 월·ME코드·금액·QC구분·브랜드가 반복된 행입니다. 코드에서는 임의 삭제하지 않고 모두 합산했습니다. "
            "실제 별도 청구인지 중복 입력인지는 청구서로 확인해 주세요."
        )
        st.dataframe(duplicate_qc, use_container_width=True, hide_index=True)

# 브랜드 매핑 누락 점검
mapping_missing = detail_df[detail_df["브랜드"].isin(["미등록", "브랜드 확인 필요"])][["ME CODE", "브랜드"]].drop_duplicates()
if not mapping_missing.empty:
    with st.expander("브랜드 확인이 필요한 ME코드"):
        st.dataframe(mapping_missing, use_container_width=True, hide_index=True)

brand_conflicts = detail_df[detail_df["브랜드 확인"] == "불일치 확인"]
if not brand_conflicts.empty:
    with st.expander("관리 파일과 원본 파일의 브랜드 표기가 다른 내역"):
        st.warning("브랜드명은 ME코드 관리 파일을 우선 적용했습니다. 아래 행은 원본 Inventory/부대비용 파일의 표기와 달라 확인이 필요합니다.")
        st.dataframe(brand_conflicts[["월", "ME CODE", "브랜드", "브랜드 확인"]].drop_duplicates(), use_container_width=True, hide_index=True)

# -------------------------------------------------------------------
# 공통 필터
# -------------------------------------------------------------------
st.sidebar.header("조회 조건")
all_months = sorted(detail_df["월"].dropna().astype(str).unique().tolist())
selected_months = st.sidebar.multiselect("조회 월", all_months, default=all_months)
all_brands = sorted(detail_df["브랜드"].dropna().astype(str).unique().tolist())
selected_brands = st.sidebar.multiselect("브랜드", all_brands, default=all_brands)
transaction_options = sorted(detail_df["입고구분"].dropna().astype(str).unique().tolist())
selected_transactions = st.sidebar.multiselect("입고 구분", transaction_options, default=transaction_options)

filtered = detail_df[
    detail_df["월"].astype(str).isin(selected_months)
    & detail_df["브랜드"].astype(str).isin(selected_brands)
    & detail_df["입고구분"].astype(str).isin(selected_transactions)
].copy()

cost_cols = ["관세·통관비·포워딩비(배분완료)", "KPTA QC", "OATC QC", "기타 QC/비용", "총 부대비용(KRW)", "총 원가 참고액(KRW)"]

# -------------------------------------------------------------------
# 탭 1: 브랜드별 요약
# -------------------------------------------------------------------
tab1, tab2, tab3 = st.tabs(["① 브랜드별 요약", "② ME코드별 상세", "③ 월별 비교"])

with tab1:
    st.subheader("브랜드별 부대비용 요약")
    if filtered.empty:
        st.info("선택한 조건에 해당하는 데이터가 없습니다.")
    else:
        brand_summary = filtered.groupby("브랜드", as_index=False).agg({
            "입고수량": "sum",
            "매입금액(KRW)": "sum",
            "관세·통관비·포워딩비(배분완료)": "sum",
            "KPTA QC": "sum",
            "OATC QC": "sum",
            "기타 QC/비용": "sum",
            "총 부대비용(KRW)": "sum",
            "총 원가 참고액(KRW)": "sum",
        })
        brand_summary["개당 부대비용(KRW)"] = brand_summary.apply(
            lambda r: r["총 부대비용(KRW)"] / r["입고수량"] if r["입고수량"] > 0 else None,
            axis=1,
        )
        brand_summary = brand_summary.sort_values("총 부대비용(KRW)", ascending=False)

        total_cost = filtered["총 부대비용(KRW)"].sum()
        total_qty = filtered["입고수량"].sum()
        m1, m2, m3 = st.columns(3)
        m1.metric("총 입고 수량", f"{total_qty:,.0f}")
        m2.metric("총 부대비용", f"₩{total_cost:,.0f}")
        m3.metric("가중평균 개당 부대비용", f"₩{(total_cost / total_qty if total_qty else 0):,.2f}")

        st.dataframe(money_format(brand_summary, display_money_cols), use_container_width=True, hide_index=True)
        st.bar_chart(brand_summary.set_index("브랜드")["총 부대비용(KRW)"])

with tab2:
    st.subheader("ME코드별 상세 비용")
    if filtered.empty:
        st.info("선택한 조건에 해당하는 데이터가 없습니다.")
    else:
        detail_view = filtered.copy()
        code_search = st.text_input("ME코드 검색", placeholder="예: ME90421003")
        if code_search.strip():
            detail_view = detail_view[detail_view["ME CODE"].str.contains(code_search.strip().upper(), na=False)]
        st.dataframe(
            money_format(detail_view, display_money_cols),
            use_container_width=True,
            hide_index=True,
        )

        code_summary = detail_view.groupby(["브랜드", "ME CODE"], as_index=False).agg({
            "입고수량": "sum",
            "매입금액(KRW)": "sum",
            "관세·통관비·포워딩비(배분완료)": "sum",
            "KPTA QC": "sum",
            "OATC QC": "sum",
            "기타 QC/비용": "sum",
            "총 부대비용(KRW)": "sum",
        })
        code_summary["개당 부대비용(KRW)"] = code_summary.apply(
            lambda r: r["총 부대비용(KRW)"] / r["입고수량"] if r["입고수량"] > 0 else None,
            axis=1,
        )
        with st.expander("ME코드별 기간 합계 보기"):
            st.dataframe(money_format(code_summary, display_money_cols), use_container_width=True, hide_index=True)

with tab3:
    st.subheader("월별 부대비용 비교")
    if filtered.empty:
        st.info("선택한 조건에 해당하는 데이터가 없습니다.")
    else:
        monthly_summary = filtered.groupby(["월", "브랜드"], as_index=False).agg({
            "입고수량": "sum",
            "관세·통관비·포워딩비(배분완료)": "sum",
            "KPTA QC": "sum",
            "OATC QC": "sum",
            "기타 QC/비용": "sum",
            "총 부대비용(KRW)": "sum",
        })
        monthly_pivot = monthly_summary.pivot_table(
            index="월", columns="브랜드", values="총 부대비용(KRW)", aggfunc="sum", fill_value=0
        ).sort_index()
        st.line_chart(monthly_pivot)
        st.dataframe(money_format(monthly_summary, cost_cols), use_container_width=True, hide_index=True)

# -------------------------------------------------------------------
# 다운로드: 현재 필터 조건에 따른 결과 엑셀
# -------------------------------------------------------------------
st.divider()
st.subheader("3. 결과 다운로드")
if not filtered.empty:
    export_detail = filtered.copy()
    export_brand = export_detail.groupby("브랜드", as_index=False).agg({
        "입고수량": "sum",
        "매입금액(KRW)": "sum",
        "관세·통관비·포워딩비(배분완료)": "sum",
        "KPTA QC": "sum",
        "OATC QC": "sum",
        "기타 QC/비용": "sum",
        "총 부대비용(KRW)": "sum",
    })
    export_month = export_detail.groupby(["월", "브랜드"], as_index=False).agg({
        "입고수량": "sum",
        "총 부대비용(KRW)": "sum",
    })
    excel_file = make_excel(export_detail, export_brand, export_month)
    st.download_button(
        "📥 계산 결과 엑셀 다운로드",
        data=excel_file,
        file_name="ME_Code_Cost_Analysis.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

st.caption(
    "주의: 이 프로그램은 부대비용 파일에 ME코드별로 기재된 LANDED COST를 배분 완료 금액으로 사용합니다. "
    "원본 통관/운송 청구서의 총액을 회사 배분 공식으로 새로 나누는 기능은 아직 포함하지 않았습니다. "
    "또한 Inventory의 TAX & LOCAL EXP는 중복 합산하지 않고 참고용으로만 표시합니다."
)
