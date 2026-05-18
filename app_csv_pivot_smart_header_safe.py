# app.py
import os
import time
import tempfile
from io import BytesIO
from difflib import get_close_matches

import streamlit as st
import pandas as pd

import pythoncom
import win32com.client as win32


# =========================
# Excel constants
# =========================
xlDatabase = 1
xlRowField = 1
xlSum = -4157
xlOutlineRow = 2
xlAtTop = 1


st.set_page_config(page_title="Pivot 생성기", layout="wide")


# =========================
# 기본 필드
# =========================
DEFAULT_ROW_FIELDS = [
    "날짜",
    "캠페인명",
    "광고집행 상품명",
    "광고집행 옵션ID",
    "광고 노출 지면",
    "키워드",
]

DEFAULT_VALUE_FIELDS = [
    "노출수",
    "클릭수",
    "광고비",
    "총 주문수(1일)",
    "총 전환매출액(1일)",
]

DEFAULT_CALC_FIELDS = {
    "CPC": "=IF('클릭수'=0,0,'광고비'/'클릭수')",
    "CTR": "=IF('노출수'=0,0,'클릭수'/'노출수')",
    "CVR": "=IF('클릭수'=0,0,'총 주문수(1일)'/'클릭수')",
    "ROAS": "=IF('광고비'=0,0,'총 전환매출액(1일)'/'광고비')",
}


def build_dynamic_calc_formulas(mapping):
    """
    업로드된 실제 컬럼명으로 계산식 생성
    """
    imp = mapping.get("노출수") or "노출수"
    clk = mapping.get("클릭수") or "클릭수"
    cost = mapping.get("광고비") or "광고비"
    conv = mapping.get("총 주문수(1일)") or "총 주문수(1일)"
    sales = mapping.get("총 전환매출액(1일)") or "총 전환매출액(1일)"

    return {
        "CPC": f"=IF('{clk}'=0,0,'{cost}'/'{clk}')",
        "CTR": f"=IF('{imp}'=0,0,'{clk}'/'{imp}')",
        "CVR": f"=IF('{clk}'=0,0,'{conv}'/'{clk}')",
        "ROAS": f"=IF('{cost}'=0,0,'{sales}'/'{cost}')",
    }


COLUMN_ALIASES = {
    "날짜": ["날짜", "일자", "Date", "date", "기준일","일별"],
    "캠페인명": ["캠페인명", "캠페인 이름", "Campaign Name","캠페인"],
    "광고집행 상품명": ["광고집행 상품명", "광고 집행상품명", "상품명"],
    "광고집행 옵션ID": ["광고집행 옵션ID", "광고 집행 옵션ID", "옵션ID"],
    "광고 노출 지면": ["광고 노출 지면", "광고 노출지면", "노출 지면", "지면"],
    "키워드": ["키워드", "Keyword", "검색어"],

    "노출수": ["노출수", "Impressions"],
    "클릭수": ["클릭수", "Clicks"],
    "광고비": ["광고비", "집행 광고비", "총비용", "비용", "Cost", "Spend"],
    "총 주문수(1일)": ["총 주문수(1일)", "주문수", "전환수", "구매수","신규 구매 고객 수","구매완료 전환수"],
    "총 전환매출액(1일)": ["총 전환매출액(1일)", "전환매출액", "매출액", "Sales","첫구매를 통한 광고 전환 매출","구매완료 전환매출액"],
}


def normalize_col(col):
    return str(col).strip().replace(" ", "").replace("_", "").lower()


def find_best_column(target, columns):
    aliases = COLUMN_ALIASES.get(target, [target])
    normalized_map = {normalize_col(c): c for c in columns}

    for alias in aliases:
        key = normalize_col(alias)
        if key in normalized_map:
            return normalized_map[key]

    for alias in aliases:
        match = get_close_matches(alias, columns, n=1, cutoff=0.55)
        if match:
            return match[0]

    return None


def auto_map_columns(columns):
    targets = DEFAULT_ROW_FIELDS + DEFAULT_VALUE_FIELDS
    return {target: find_best_column(target, columns) for target in targets}


def get_last_used_row_col(ws):
    last_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    last_col = ws.Cells(1, ws.Columns.Count).End(-4159).Column
    return last_row, last_col


def delete_sheet_if_exists(wb, sheet_name):
    for ws in wb.Worksheets:
        if ws.Name == sheet_name:
            ws.Delete()
            break


def set_number_format_safe(data_field, fmt):
    try:
        data_field.NumberFormat = fmt
    except Exception:
        pass


def calc_field_exists(pt, field_name):
    try:
        for i in range(1, pt.CalculatedFields().Count + 1):
            if pt.CalculatedFields().Item(i).Name == field_name:
                return True
    except Exception:
        pass
    return False


def add_calculated_field_safe(pt, field_name, formula):
    if not calc_field_exists(pt, field_name):
        pt.CalculatedFields().Add(field_name, formula)


def build_pivot_table(
    file_path,
    source_sheet,
    pivot_sheet,
    row_fields,
    value_fields,
    calc_fields,
    visible_excel=True,
    top_subtotal=True,
    compact_same_col=True,
):
    pythoncom.CoInitialize()

    excel = None
    wb = None

    try:
        excel = win32.DispatchEx("Excel.Application")
        excel.Visible = visible_excel
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False

        wb = excel.Workbooks.Open(file_path)

        ws_src = wb.Worksheets(source_sheet)

        delete_sheet_if_exists(wb, pivot_sheet)

        ws_pivot = wb.Worksheets.Add()
        ws_pivot.Name = pivot_sheet

        last_row, last_col = get_last_used_row_col(ws_src)
        source_range = ws_src.Range(
            ws_src.Cells(1, 1),
            ws_src.Cells(last_row, last_col)
        )

        pivot_cache = wb.PivotCaches().Create(
            SourceType=xlDatabase,
            SourceData=source_range
        )

        pt = pivot_cache.CreatePivotTable(
            TableDestination=ws_pivot.Range("A3"),
            TableName="PivotTable1"
        )

        pt.ManualUpdate = True
        pt.RowAxisLayout(xlOutlineRow)
        pt.DisplayFieldCaptions = True
        pt.InGridDropZones = False
        pt.NullString = ""

        # 행 필드
        for pos, field_name in enumerate(row_fields, start=1):
            pf = pt.PivotFields(field_name)
            pf.Orientation = xlRowField
            pf.Position = pos

            if compact_same_col:
                try:
                    pf.LayoutCompactRow = True
                except Exception:
                    pass

            if top_subtotal:
                try:
                    pf.LayoutSubtotalLocation = xlAtTop
                except Exception:
                    pass

                try:
                    pf.Subtotals = (
                        True, False, False, False, False, False,
                        False, False, False, False, False, False
                    )
                except Exception:
                    pass
            else:
                try:
                    pf.Subtotals = (
                        False, False, False, False, False, False,
                        False, False, False, False, False, False
                    )
                except Exception:
                    pass

        # 값 필드
        data_fields = {}

        for field_name in value_fields:
            df = pt.AddDataField(
                pt.PivotFields(field_name),
                f"합계 : {field_name}",
                xlSum
            )
            data_fields[field_name] = df

        # 계산 필드
        for calc_name, formula in calc_fields.items():
            add_calculated_field_safe(pt, calc_name, formula)

            df = pt.AddDataField(
                pt.PivotFields(calc_name),
                f"합계 : {calc_name}",
                xlSum
            )

            data_fields[calc_name] = df

        # 포맷
        for field_name, df in data_fields.items():
            if field_name in ["CTR", "CVR", "ROAS"]:
                set_number_format_safe(df, "0.00%")
            elif field_name == "CPC":
                set_number_format_safe(df, "#,##0.00")
            else:
                set_number_format_safe(df, "#,##0")

        try:
            pt.TableStyle2 = "PivotStyleMedium9"
        except Exception:
            pass

        pt.ManualUpdate = False
        pt.RefreshTable()

        ws_pivot.Columns.AutoFit()

        wb.Save()

    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=True)
            except Exception:
                pass

        if excel is not None:
            try:
                excel.DisplayAlerts = True
                excel.ScreenUpdating = True
                excel.Quit()
            except Exception:
                pass

        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass



def detect_csv_encoding(raw_bytes):
    for enc in ["utf-8-sig", "cp949", "euc-kr", "utf-8"]:
        try:
            raw_bytes.decode(enc)
            return enc
        except UnicodeDecodeError:
            continue
    return "cp949"


def detect_csv_header_and_sep(raw_bytes):
    """
    쿠팡 CSV처럼 상단에 '계정 보고서...' 제목 줄이 있는 파일 대응.
    실제 컬럼명이 있는 행을 자동 탐색하고 구분자도 자동 탐색.
    """
    encoding = detect_csv_encoding(raw_bytes)
    text = raw_bytes.decode(encoding, errors="replace")
    lines = text.splitlines()

    sep_candidates = [",", "\t", ";", "|"]
    keyword_candidates = [
        "날짜",
        "캠페인",
        "노출",
        "클릭",
        "광고비",
        "주문",
        "매출",
        "키워드",
        "옵션",
        "상품",
        "지면",
    ]

    best_score = -1
    best_header_idx = 0
    best_sep = ","

    for idx, line in enumerate(lines[:80]):
        if not line.strip():
            continue

        for sep in sep_candidates:
            parts = [p.strip().strip('"') for p in line.split(sep)]
            col_count = len(parts)
            keyword_score = sum(
                1 for p in parts for kw in keyword_candidates if kw in p
            )

            # 컬럼 개수와 광고 리포트 키워드가 많은 행을 헤더로 판단
            score = col_count * 2 + keyword_score * 10

            if col_count >= 3 and score > best_score:
                best_score = score
                best_header_idx = idx
                best_sep = sep

    return encoding, best_sep, best_header_idx


def read_csv_smart(uploaded_file):
    raw_bytes = uploaded_file.getvalue()
    encoding, sep, header_idx = detect_csv_header_and_sep(raw_bytes)

    df = pd.read_csv(
        BytesIO(raw_bytes),
        encoding=encoding,
        sep=sep,
        engine="python",
        skiprows=header_idx,
    )

    # 완전히 빈 컬럼 제거
    df = df.dropna(axis=1, how="all")

    # Unnamed 컬럼 정리
    df = df.loc[:, ~df.columns.astype(str).str.contains("^Unnamed", regex=True)]

    df.columns = [str(c).strip() for c in df.columns]

    return df, encoding, sep, header_idx


# =========================
# Streamlit UI
# =========================
st.title("Excel 피벗 생성기")
st.caption("기본값: 같은 열에 필드 표시 ON / 부분합 상단 표시 ON / 계산 필드 OFF / Excel 화면 보이기 ON")

uploaded_file = st.file_uploader(
    "엑셀 또는 CSV 파일 업로드",
    type=["xlsx", "xlsm", "xls", "csv"]
)

if uploaded_file:
    uploaded_name = uploaded_file.name
    uploaded_ext = os.path.splitext(uploaded_name)[1].lower()

    if uploaded_ext == ".csv":
        try:
            # CSV 상단 제목 줄 / 인코딩 / 구분자 자동 감지
            df_csv, detected_encoding, detected_sep, detected_header_idx = read_csv_smart(uploaded_file)

            sep_name = {
                ",": "쉼표(,)",
                "\t": "탭",
                ";": "세미콜론(;)",
                "|": "파이프(|)",
            }.get(detected_sep, detected_sep)

            st.success(
                f"CSV 인식 완료: 인코딩={detected_encoding}, 구분자={sep_name}, "
                f"헤더 행={detected_header_idx + 1}번째 줄"
            )

            # Excel COM 피벗 생성을 위해 CSV를 임시 xlsx로 변환
            with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
                temp_path = tmp.name

            with pd.ExcelWriter(temp_path, engine="openpyxl") as writer:
                df_csv.to_excel(writer, index=False, sheet_name="Sheet1")

            xls = pd.ExcelFile(temp_path)
            source_sheet = "Sheet1"
            st.info("CSV 파일을 엑셀 형식으로 변환한 뒤 피벗을 생성합니다.")

            df_preview = pd.read_excel(temp_path, sheet_name=source_sheet, nrows=20)
            df_preview.columns = [str(c).strip() for c in df_preview.columns]

        except Exception as e:
            st.error(f"CSV 파일을 읽거나 엑셀로 변환하지 못했습니다: {e}")
            st.stop()

    else:
        with tempfile.NamedTemporaryFile(delete=False, suffix=uploaded_ext) as tmp:
            tmp.write(uploaded_file.getvalue())
            temp_path = tmp.name

        xls = pd.ExcelFile(temp_path)
        source_sheet = st.selectbox("원본 시트 선택", xls.sheet_names)

        df_preview = pd.read_excel(temp_path, sheet_name=source_sheet, nrows=20)
        df_preview.columns = [str(c).strip() for c in df_preview.columns]

    all_columns = list(df_preview.columns)
    mapping = auto_map_columns(all_columns)

    st.subheader("자동 컬럼 매칭 결과")
    st.dataframe(
        pd.DataFrame({
            "기준 필드": list(mapping.keys()),
            "실제 업로드 컬럼": list(mapping.values())
        }),
        width="stretch"
    )

    dynamic_calc_fields = build_dynamic_calc_formulas(mapping)

    st.subheader("피벗 필드 설정")

    default_row_mapped = [
        mapping[f]
        for f in DEFAULT_ROW_FIELDS
        if mapping.get(f) in all_columns
    ]

    default_value_mapped = [
        mapping[f]
        for f in DEFAULT_VALUE_FIELDS
        if mapping.get(f) in all_columns
    ]

    col1, col2 = st.columns(2)

    with col1:
        row_fields = st.multiselect(
            "행 필드",
            options=all_columns,
            default=default_row_mapped
        )

    with col2:
        value_fields = st.multiselect(
            "값 필드",
            options=all_columns,
            default=default_value_mapped
        )

    st.subheader("옵션 설정")

    opt_col1, opt_col2, opt_col3, opt_col4 = st.columns(4)

    with opt_col1:
        compact_same_col = st.checkbox("같은 열에 필드 표시", value=True)

    with opt_col2:
        top_subtotal = st.checkbox("부분합 상단 표시", value=True)

    with opt_col3:
        add_calc_fields = st.checkbox("계산 필드 추가", value=False)

    with opt_col4:
        visible_excel = st.checkbox("Excel 화면 보이기", value=True)

    calc_fields = {}

    if add_calc_fields:
        st.subheader("계산 필드")

        use_cpc = st.checkbox("CPC 추가", value=True)
        use_ctr = st.checkbox("CTR 추가", value=True)
        use_cvr = st.checkbox("CVR 추가", value=True)
        use_roas = st.checkbox("ROAS 추가", value=True)

        formula_inputs = {}

        if use_cpc:
            formula_inputs["CPC"] = st.text_input(
                "CPC 수식",
                value=dynamic_calc_fields["CPC"]
            )

        if use_ctr:
            formula_inputs["CTR"] = st.text_input(
                "CTR 수식",
                value=dynamic_calc_fields["CTR"]
            )

        if use_cvr:
            formula_inputs["CVR"] = st.text_input(
                "CVR 수식",
                value=dynamic_calc_fields["CVR"]
            )

        if use_roas:
            formula_inputs["ROAS"] = st.text_input(
                "ROAS 수식",
                value=dynamic_calc_fields["ROAS"]
            )

        calc_fields.update(formula_inputs)

    st.subheader("데이터 미리보기")
    st.dataframe(df_preview, width="stretch")

    if st.button("실제 Excel 피벗 생성", type="primary"):
        try:
            if not row_fields:
                st.error("행 필드를 1개 이상 선택해주세요.")
                st.stop()

            if not value_fields:
                st.error("값 필드를 1개 이상 선택해주세요.")
                st.stop()

            pivot_error = None

            try:
                build_pivot_table(
                    file_path=temp_path,
                    source_sheet=source_sheet,
                    pivot_sheet="피벗",
                    row_fields=row_fields,
                    value_fields=value_fields,
                    calc_fields=calc_fields,
                    visible_excel=visible_excel,
                    top_subtotal=top_subtotal,
                    compact_same_col=compact_same_col,
                )
            except Exception as e:
                pivot_error = e

            # Excel 후처리 단계에서 오류가 나도 파일이 정상 생성되어 있으면 다운로드 제공
            if os.path.exists(temp_path) and os.path.getsize(temp_path) > 0:
                with open(temp_path, "rb") as f:
                    result_file = f.read()

                if pivot_error is None:
                    st.success("실제 Excel 피벗 생성 완료")
                else:
                    st.warning(
                        "피벗은 생성되었지만 Excel 종료/후처리 단계에서 경고가 발생했습니다. "
                        "아래 파일을 열어 피벗 시트를 확인해주세요."
                    )
                    st.caption(f"후처리 경고: {pivot_error}")

                st.download_button(
                    label="피벗 엑셀 다운로드",
                    data=result_file,
                    file_name=f"{os.path.splitext(uploaded_file.name)[0]}_pivot_result.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:
                raise RuntimeError("피벗 파일이 생성되지 않았습니다.")

        except Exception as e:
            st.error(f"피벗 생성 실패: {e}")

else:
    st.info("엑셀 또는 CSV 파일을 업로드해주세요.")