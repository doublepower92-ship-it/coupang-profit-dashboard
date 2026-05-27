import streamlit as st
import pandas as pd
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.styles import Font, Border, Side, PatternFill, Alignment

st.title("쿠팡 순이익 자동 계산 프로그램")

a_file = st.file_uploader("1. A 광고비 Raw Data 업로드", type=["xlsx"])
s_file = st.file_uploader("2. S 판매수량 Raw Data 업로드", type=["xlsx"])
product_file = st.file_uploader("3. 제품정보 파일 업로드", type=["xlsx"])


def clean_option_id(value):
    if pd.isna(value):
        return ""
    return str(value).replace(".0", "").strip()


if a_file and s_file and product_file:
    # A파일: 옵션ID별 광고비 합산
    a_df = pd.read_excel(a_file)
    a_df["광고집행 옵션ID"] = a_df["광고집행 옵션ID"].apply(clean_option_id)
    a_df["광고비"] = pd.to_numeric(a_df["광고비"], errors="coerce").fillna(0)

    a_result = (
        a_df.groupby("광고집행 옵션ID")["광고비"]
        .sum()
        .reset_index()
    )

    ad_dict = dict(zip(a_result["광고집행 옵션ID"], a_result["광고비"]))

    # S파일: 옵션ID별 판매수량 합산
    s_df = pd.read_excel(s_file)
    s_df["옵션 ID"] = s_df["옵션 ID"].apply(clean_option_id)

    s_df["판매량"] = pd.to_numeric(s_df["판매량"], errors="coerce").fillna(0)
    s_df["총 판매수"] = pd.to_numeric(s_df["총 판매수"], errors="coerce").fillna(0)
    s_df["총 취소된 상품수"] = pd.to_numeric(s_df["총 취소된 상품수"], errors="coerce").fillna(0)

    s_result = (
        s_df.groupby(["옵션 ID", "옵션명"], dropna=False)[
            ["판매량", "총 판매수", "총 취소된 상품수"]
        ]
        .sum()
        .reset_index()
    )

    sales_dict = s_result.set_index("옵션 ID").to_dict("index")

    st.subheader("A파일 - 옵션ID별 광고비")
    st.dataframe(a_result)

    st.subheader("S파일 - 옵션ID별 판매수량")
    st.dataframe(s_result)

    # 제품정보 파일 열기
    wb = load_workbook(product_file)
    ws = wb["제품별 순이익"]

    product_option_ids = set()

    for row in range(3, ws.max_row + 1):
        option_id = clean_option_id(ws[f"C{row}"].value)
        if option_id:
            product_option_ids.add(option_id)

    black_side = Side(style="thin", color="000000")
    black_border = Border(
        left=black_side,
        right=black_side,
        top=black_side,
        bottom=black_side
    )

    currency_format = '₩#,##0;[Red]-₩#,##0'

    updated_count = 0

    for row in range(3, ws.max_row + 1):
        option_id = clean_option_id(ws[f"C{row}"].value)

        if not option_id:
            continue

        sales_data = sales_dict.get(option_id, {})
        ad_cost = ad_dict.get(option_id, 0)

        margin = ws[f"F{row}"].value
        try:
            margin = float(margin)
        except:
            margin = 0

        # J열 = S파일 I열 판매량
        j_sales_qty = sales_data.get("판매량", 0)
        ws[f"J{row}"] = j_sales_qty

        # K열 = S파일 P열 총 판매수
        k_total_sales = sales_data.get("총 판매수", 0)
        ws[f"K{row}"] = k_total_sales

        # L열 = S파일 R열 총 취소된 상품수
        l_cancel_qty = sales_data.get("총 취소된 상품수", 0)
        ws[f"L{row}"] = l_cancel_qty

        # M열 = A파일 옵션ID별 광고비
        ws[f"M{row}"] = ad_cost

        # I열 = J열 판매량 x F열 판매마진
        i_total_margin = j_sales_qty * margin
        ws[f"I{row}"] = i_total_margin

        # H열 = I열 - M열 광고비
        h_profit = i_total_margin - ad_cost
        ws[f"H{row}"] = h_profit

        updated_count += 1

    # H2셀 = H열 전체 합계
    h_total = 0
    for row in range(3, ws.max_row + 1):
        value = ws[f"H{row}"].value
        if isinstance(value, (int, float)):
            h_total += value

    ws["H2"] = h_total

    # H~M열 서식 정리
    for row in range(2, ws.max_row + 1):
        for col in ["H", "I", "J", "K", "L", "M"]:
            cell = ws[f"{col}{row}"]
            cell.font = Font(
                name=cell.font.name,
                size=9,
                bold=cell.font.bold,
                italic=cell.font.italic,
                underline=cell.font.underline,
                color=cell.font.color
            )
            cell.border = black_border

            if col in ["H", "I", "M"]:
                cell.number_format = currency_format

    # N시트 생성: S파일에는 있지만 제품정보에는 없는 옵션ID
    if "N" in wb.sheetnames:
        del wb["N"]

    n_ws = wb.create_sheet("N")

    headers = ["옵션ID", "옵션명", "판매량", "총 판매수", "총 취소된 상품수"]

    for col_num, header in enumerate(headers, start=1):
        cell = n_ws.cell(row=1, column=col_num, value=header)
        cell.font = Font(bold=True, size=9)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
        cell.alignment = Alignment(horizontal="center")
        cell.border = black_border

    missing_rows = s_result[
        (~s_result["옵션 ID"].isin(product_option_ids)) &
        (s_result["총 판매수"] != 0)
    ]

    for row_num, (_, row_data) in enumerate(missing_rows.iterrows(), start=2):
        values = [
            row_data["옵션 ID"],
            row_data["옵션명"],
            row_data["판매량"],
            row_data["총 판매수"],
            row_data["총 취소된 상품수"]
        ]

        for col_num, value in enumerate(values, start=1):
            cell = n_ws.cell(row=row_num, column=col_num, value=value)
            cell.font = Font(size=9)
            cell.border = black_border

    n_ws.column_dimensions["A"].width = 18
    n_ws.column_dimensions["B"].width = 40
    n_ws.column_dimensions["C"].width = 14
    n_ws.column_dimensions["D"].width = 14
    n_ws.column_dimensions["E"].width = 18

    st.success(f"제품별 순이익 시트 업데이트 완료: {updated_count}개 행 처리")
    st.info(f"제품정보에 없는 옵션ID 중 총 판매수가 0이 아닌 항목 {len(missing_rows)}개를 N시트에 정리했습니다.")
    st.metric("H열 전체 순이익 합계", f"{h_total:,.0f}원")

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    st.download_button(
        label="최종 순이익 계산 파일 다운로드",
        data=output,
        file_name="제품정보_순이익계산완료.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

else:
    st.info("A파일, S파일, 제품정보 파일 3개를 모두 업로드해주세요.")