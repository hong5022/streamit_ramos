import base64
import io
import os
import smtplib
from email.message import EmailMessage
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


st.set_page_config(page_title="화장품 영업 데이터 분석", layout="wide")


REQUIRED_COLUMNS = ["날짜", "제품명", "매출액(만원)", "영업이익률(%)"]


def find_column(df: pd.DataFrame, candidates: list[str]) -> str | None:
    for c in candidates:
        if c in df.columns:
            return c
    return None


def build_workbook(uploaded_file) -> bytes:
    input_bytes = uploaded_file.getvalue()
    source = pd.ExcelFile(io.BytesIO(input_bytes))
    df = source.parse(source.sheet_names[0])

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"필수 열이 없습니다: {', '.join(missing)}")

    df = df.copy()
    df["날짜"] = pd.to_datetime(df["날짜"]).dt.date
    df["매출액(만원)"] = pd.to_numeric(df["매출액(만원)"], errors="coerce").fillna(0)
    df["영업이익률(%)"] = pd.to_numeric(df["영업이익률(%)"], errors="coerce").fillna(0)

    date_sales = (
        df.groupby("날짜", as_index=False)["매출액(만원)"]
        .sum()
        .sort_values("날짜")
    )
    date_avg_sales = (
        df.groupby("날짜", as_index=False)["매출액(만원)"]
        .mean()
        .sort_values("날짜")
    )
    product_sales = (
        df.groupby("제품명", as_index=False)["매출액(만원)"]
        .sum()
        .sort_values("매출액(만원)", ascending=False)
    )
    product_margin = (
        df.groupby("제품명", as_index=False)["영업이익률(%)"]
        .mean()
        .sort_values("영업이익률(%)", ascending=False)
    )

    wb = load_workbook(io.BytesIO(input_bytes))

    for name in ["날짜별_매출액", "제품별_매출액"]:
        if name in wb.sheetnames:
            del wb[name]

    ws_date = wb.create_sheet("날짜별_매출액")
    ws_product = wb.create_sheet("제품별_매출액")

    def style_header(ws, row: int):
        for cell in ws[row]:
            if cell.value is not None:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1F4E78")

    def write_table(ws, start_row: int, start_col: int, table_df: pd.DataFrame, title: str):
        ws.cell(start_row, start_col, title)
        ws.cell(start_row, start_col).font = Font(bold=True, size=13)
        headers = list(table_df.columns)
        for j, h in enumerate(headers, start_col):
            ws.cell(start_row + 1, j, h)
        for i, (_, row) in enumerate(table_df.iterrows(), start_row + 2):
            for j, val in enumerate(row.tolist(), start_col):
                ws.cell(i, j, val)
        style_header(ws, start_row + 1)

    write_table(ws_date, 1, 1, date_sales, "날짜별 매출액")
    write_table(ws_date, 1, 5, date_avg_sales, "날짜별 평균 매출액")
    write_table(ws_product, 1, 1, product_sales, "제품명별 매출액")
    write_table(ws_product, 1, 5, product_margin, "제품명별 평균 영업이익률")

    # Chart 1: product average operating profit margin at G5
    chart1 = BarChart()
    chart1.type = "bar"
    chart1.style = 10
    chart1.title = "제품명 별 평균 영업이익률"
    chart1.y_axis.title = "제품명"
    chart1.x_axis.title = "영업이익률(%)"
    chart1.height = 8
    chart1.width = 15
    data1 = Reference(ws_product, min_col=6, min_row=2, max_row=1 + len(product_margin) + 1)
    cats1 = Reference(ws_product, min_col=5, min_row=3, max_row=1 + len(product_margin) + 1)
    chart1.add_data(data1, titles_from_data=True)
    chart1.set_categories(cats1)
    chart1.legend = None
    ws_product.add_chart(chart1, "G5")

    # Chart 2: date average sales line at G10
    chart2 = LineChart()
    chart2.style = 12
    chart2.title = "날짜 별 평균 매출액"
    chart2.y_axis.title = "평균 매출액(만원)"
    chart2.x_axis.title = "날짜"
    chart2.height = 8
    chart2.width = 15
    data2 = Reference(ws_date, min_col=6, min_row=2, max_row=1 + len(date_avg_sales) + 1)
    cats2 = Reference(ws_date, min_col=5, min_row=3, max_row=1 + len(date_avg_sales) + 1)
    chart2.add_data(data2, titles_from_data=True)
    chart2.set_categories(cats2)
    ws_date.add_chart(chart2, "G10")

    # Format columns
    for ws in [ws_date, ws_product]:
        widths = {}
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                widths[cell.column] = max(widths.get(cell.column, 0), len(str(cell.value)))
        for col_idx, width in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width + 2, 12), 24)

    # Date formats / number formats
    for cell in ws_date["E"]:
        if cell.row >= 3:
            cell.number_format = "yyyy-mm-dd"
    for cell in ws_date["F"][2:]:
        cell.number_format = '#,##0.00'
    for cell in ws_product["F"][2:]:
        cell.number_format = '0.00%'
    for cell in ws_product["E"][2:]:
        pass

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def simple_chat(df: pd.DataFrame, question: str) -> str:
    q = question.strip()
    if not q:
        return "질문을 입력해 주세요."

    date_col = find_column(df, ["날짜"])
    product_col = find_column(df, ["제품명"])
    sales_col = find_column(df, ["매출액(만원)", "매출액"])
    margin_col = find_column(df, ["영업이익률(%)", "영업이익률"])

    if "최고" in q and product_col and sales_col:
        g = df.groupby(product_col)[sales_col].sum().sort_values(ascending=False)
        top = g.head(1)
        return f"매출액이 가장 높은 제품은 {top.index[0]}이며, 합계는 {top.iloc[0]:,.0f}만원입니다."
    if "평균" in q and margin_col and product_col and "제품" in q:
        g = df.groupby(product_col)[margin_col].mean().sort_values(ascending=False)
        top = g.head(1)
        return f"평균 영업이익률이 가장 높은 제품은 {top.index[0]}이며, 평균은 {top.iloc[0]:.2f}%입니다."
    if "날짜" in q and "매출" in q and date_col and sales_col:
        g = df.groupby(date_col)[sales_col].sum().sort_values(ascending=False)
        top = g.head(1)
        return f"매출액이 가장 높은 날짜는 {top.index[0]}이며, 합계는 {top.iloc[0]:,.0f}만원입니다."

    if os.getenv("OPENAI_API_KEY"):
        try:
            from openai import OpenAI

            client = OpenAI()
            context = df.head(30).to_csv(index=False)
            resp = client.chat.completions.create(
                model=os.getenv("OPENAI_MODEL", "gpt-4o-mini"),
                messages=[
                    {"role": "system", "content": "You answer questions about the uploaded cosmetics sales spreadsheet using only the provided context. If the answer is not in context, say you cannot determine it."},
                    {"role": "user", "content": f"Context:\n{context}\n\nQuestion: {q}"},
                ],
            )
            return resp.choices[0].message.content
        except Exception as e:
            return f"AI 응답 생성에 실패했습니다: {e}"

    return "간단 분석 규칙으로는 이 질문에 바로 답하기 어렵습니다. 매출, 날짜, 제품명, 평균 영업이익률 관련 질문을 해 보세요. OpenAI API 키가 있으면 더 자연스럽게 답할 수 있습니다."


st.title("화장품 영업 데이터 자동 정리")
st.write("엑셀 파일을 업로드하면 요약 시트, 차트, 다운로드, 메일 발송, 데이터 챗봇을 사용할 수 있습니다.")

uploaded = st.file_uploader("화장품_영업_데이터.xlsx 업로드", type=["xlsx"])

if uploaded:
    try:
        source_df = pd.ExcelFile(io.BytesIO(uploaded.getvalue())).parse(0)
        st.subheader("원본 데이터 미리보기")
        st.dataframe(source_df.head(10), use_container_width=True)

        processed_bytes = build_workbook(uploaded)

        tab1, tab2, tab3 = st.tabs(["요약/다운로드", "메일 발송", "챗봇"])

        with tab1:
            st.success("가공된 엑셀 파일을 생성했습니다.")
            st.download_button(
                "가공된 엑셀 파일 다운로드",
                data=processed_bytes,
                file_name="화장품_영업_데이터_가공본.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            st.info("결과 시트에는 날짜별/제품별 매출액과 차트가 포함됩니다.")

        with tab2:
            st.markdown("### 엑셀 파일 메일 발송")
            st.caption("SMTP 서버 정보와 수신자 주소를 입력하면 가공된 파일을 첨부하여 보냅니다.")
            with st.form("mail_form"):
                smtp_host = st.text_input("SMTP 서버", value="smtp.gmail.com")
                smtp_port = st.number_input("SMTP 포트", value=587, step=1)
                sender = st.text_input("발신자 이메일")
                password = st.text_input("발신자 비밀번호 / 앱 비밀번호", type="password")
                recipients = st.text_input("수신자 이메일(쉼표로 구분)")
                subject = st.text_input("메일 제목", value="화장품 영업 데이터 가공본")
                body = st.text_area("메일 본문", value="첨부된 가공 엑셀 파일을 확인해 주세요.")
                send_btn = st.form_submit_button("메일 발송")

            if send_btn:
                try:
                    msg = EmailMessage()
                    msg["Subject"] = subject
                    msg["From"] = sender
                    msg["To"] = ", ".join([r.strip() for r in recipients.split(",") if r.strip()])
                    msg.set_content(body)
                    msg.add_attachment(
                        processed_bytes,
                        maintype="application",
                        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        filename="화장품_영업_데이터_가공본.xlsx",
                    )
                    with smtplib.SMTP(smtp_host, int(smtp_port)) as server:
                        server.starttls()
                        server.login(sender, password)
                        server.send_message(msg)
                    st.success("메일을 발송했습니다.")
                except Exception as e:
                    st.error(f"메일 발송 실패: {e}")

        with tab3:
            st.markdown("### 엑셀 내용 기반 챗봇")
            if "chat_history" not in st.session_state:
                st.session_state.chat_history = []
            question = st.text_input("질문을 입력하세요", placeholder="예: 매출액이 가장 높은 제품은?")
            if st.button("질문하기"):
                answer = simple_chat(source_df, question)
                st.session_state.chat_history.append((question, answer))
            for q, a in reversed(st.session_state.chat_history):
                st.chat_message("user").write(q)
                st.chat_message("assistant").write(a)

    except Exception as e:
        st.error(f"처리 중 오류가 발생했습니다: {e}")
else:
    st.info("엑셀 파일을 업로드하면 자동으로 가공됩니다.")
