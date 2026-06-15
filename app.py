from __future__ import annotations

import hashlib
import io
import os
import re
import smtplib
import ssl
from dataclasses import dataclass
from email.message import EmailMessage
from typing import Any

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


APP_TITLE = "화장품 영업 데이터 자동화"
DATE_SHEET = "날짜별 매출액"
PRODUCT_SHEET = "제품명별 매출액"

REQUIRED_COLUMNS = {
    "date": ["날짜", "일자", "date", "salesdate", "판매일자"],
    "product": ["제품명", "상품명", "제품", "상품", "품목", "product", "item"],
    "sales": ["매출액(만원)", "매출액", "매출", "판매금액", "sales", "revenue"],
    "margin": ["영업이익률(%)", "영업이익률", "이익률", "마진율", "operatingmargin", "margin"],
}


@dataclass
class ProcessedWorkbook:
    output_bytes: bytes
    source_df: pd.DataFrame
    clean_df: pd.DataFrame
    date_summary: pd.DataFrame
    product_summary: pd.DataFrame
    column_map: dict[str, str]


def _normalize_label(value: Any) -> str:
    return re.sub(r"[\s_()\[\]{}%/-]+", "", str(value).strip().lower())


def find_required_columns(df: pd.DataFrame) -> dict[str, str]:
    normalized = {_normalize_label(col): col for col in df.columns}
    column_map: dict[str, str] = {}

    for key, candidates in REQUIRED_COLUMNS.items():
        match = None
        normalized_candidates = [_normalize_label(candidate) for candidate in candidates]

        for candidate in normalized_candidates:
            if candidate in normalized:
                match = normalized[candidate]
                break

        if match is None:
            for norm_col, original_col in normalized.items():
                if any(candidate and candidate in norm_col for candidate in normalized_candidates):
                    match = original_col
                    break

        if match is None:
            detected = ", ".join(map(str, df.columns))
            required = ", ".join(candidates[:3])
            raise ValueError(f"필수 컬럼을 찾지 못했습니다: {required}. 감지된 컬럼: {detected}")

        column_map[key] = match

    return column_map


def prepare_data(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, dict[str, str]]:
    column_map = find_required_columns(df)

    clean = df[
        [
            column_map["date"],
            column_map["product"],
            column_map["sales"],
            column_map["margin"],
        ]
    ].copy()
    clean.columns = ["날짜", "제품명", "매출액(만원)", "영업이익률(%)"]

    clean["날짜"] = pd.to_datetime(clean["날짜"], errors="coerce")
    clean["제품명"] = clean["제품명"].astype(str).str.strip()
    clean["매출액(만원)"] = pd.to_numeric(clean["매출액(만원)"], errors="coerce")
    clean["영업이익률(%)"] = pd.to_numeric(clean["영업이익률(%)"], errors="coerce")
    clean = clean.dropna(subset=["날짜", "제품명", "매출액(만원)", "영업이익률(%)"])

    if clean.empty:
        raise ValueError("유효한 날짜, 제품명, 매출액, 영업이익률 데이터가 없습니다.")

    date_summary = (
        clean.groupby("날짜", as_index=False)
        .agg(
            **{
                "총 매출액(만원)": ("매출액(만원)", "sum"),
                "평균 매출액(만원)": ("매출액(만원)", "mean"),
                "거래 건수": ("매출액(만원)", "size"),
            }
        )
        .sort_values("날짜")
    )

    product_summary = (
        clean.groupby("제품명", as_index=False)
        .agg(
            **{
                "총 매출액(만원)": ("매출액(만원)", "sum"),
                "평균 영업이익률(%)": ("영업이익률(%)", "mean"),
                "거래 건수": ("매출액(만원)", "size"),
            }
        )
        .sort_values("총 매출액(만원)", ascending=False)
    )

    return clean, date_summary, product_summary, column_map


def style_summary_sheet(ws) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="center")

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for idx, column_cells in enumerate(ws.columns, start=1):
        values = [str(cell.value) if cell.value is not None else "" for cell in column_cells]
        max_len = min(max((len(value) for value in values), default=10), 28)
        ws.column_dimensions[get_column_letter(idx)].width = max(12, max_len + 3)

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00" if isinstance(cell.value, float) else "#,##0"


def write_dataframe(ws, df: pd.DataFrame, table_name: str) -> None:
    ws.append(list(df.columns))

    for row in df.itertuples(index=False):
        values = []
        for value in row:
            if isinstance(value, pd.Timestamp):
                values.append(value.to_pydatetime())
            elif pd.isna(value):
                values.append(None)
            else:
                values.append(value)
        ws.append(values)

    for cell in ws["A"][1:]:
        if ws.title == DATE_SHEET:
            cell.number_format = "yyyy-mm-dd"

    style_summary_sheet(ws)

    if ws.max_row > 1 and ws.max_column > 1:
        ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        table = Table(displayName=table_name, ref=ref)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(table)


def add_product_margin_chart(ws) -> None:
    if ws.max_row < 2:
        return

    chart = BarChart()
    chart.title = "제품명 별 평균 영업이익률"
    chart.y_axis.title = "영업이익률(%)"
    chart.x_axis.title = "제품명"
    chart.height = 8
    chart.width = 14
    chart.style = 10

    data = Reference(ws, min_col=3, min_row=1, max_row=ws.max_row)
    categories = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    chart.legend = None
    ws.add_chart(chart, "G5")


def add_date_avg_sales_chart(ws) -> None:
    if ws.max_row < 2:
        return

    chart = LineChart()
    chart.title = "날짜 별 평균 매출액"
    chart.y_axis.title = "평균 매출액(만원)"
    chart.x_axis.title = "날짜"
    chart.height = 8
    chart.width = 14
    chart.style = 13

    data = Reference(ws, min_col=3, min_row=1, max_row=ws.max_row)
    categories = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    chart.y_axis.numFmt = "#,##0"
    chart.x_axis.numFmt = "yyyy-mm-dd"
    chart.legend = None
    ws.add_chart(chart, "G10")


def build_processed_workbook(file_bytes: bytes) -> ProcessedWorkbook:
    source_df = pd.read_excel(io.BytesIO(file_bytes))
    clean_df, date_summary, product_summary, column_map = prepare_data(source_df)

    workbook = load_workbook(io.BytesIO(file_bytes))
    for sheet_name in [DATE_SHEET, PRODUCT_SHEET]:
        if sheet_name in workbook.sheetnames:
            del workbook[sheet_name]

    date_ws = workbook.create_sheet(DATE_SHEET)
    product_ws = workbook.create_sheet(PRODUCT_SHEET)

    write_dataframe(date_ws, date_summary, "DateRevenueTable")
    write_dataframe(product_ws, product_summary, "ProductRevenueTable")
    add_product_margin_chart(product_ws)
    add_date_avg_sales_chart(date_ws)

    output = io.BytesIO()
    workbook.save(output)

    return ProcessedWorkbook(
        output_bytes=output.getvalue(),
        source_df=source_df,
        clean_df=clean_df,
        date_summary=date_summary,
        product_summary=product_summary,
        column_map=column_map,
    )


@st.cache_data(show_spinner=False)
def cached_build_processed_workbook(file_bytes: bytes, file_hash: str) -> ProcessedWorkbook:
    del file_hash
    return build_processed_workbook(file_bytes)


def build_download_name(upload_name: str) -> str:
    stem = os.path.splitext(upload_name)[0] or "화장품_영업_데이터"
    return f"{stem}_가공.xlsx"


def send_email_with_attachment(
    *,
    smtp_host: str,
    smtp_port: int,
    encryption: str,
    username: str,
    password: str,
    sender: str,
    recipient: str,
    subject: str,
    body: str,
    attachment_name: str,
    attachment_bytes: bytes,
) -> None:
    message = EmailMessage()
    message["From"] = sender
    message["To"] = recipient
    message["Subject"] = subject
    message.set_content(body or "가공된 엑셀 파일을 첨부합니다.")
    message.add_attachment(
        attachment_bytes,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=attachment_name,
    )

    context = ssl.create_default_context()
    if encryption == "SSL/TLS":
        server = smtplib.SMTP_SSL(smtp_host, smtp_port, context=context, timeout=30)
    else:
        server = smtplib.SMTP(smtp_host, smtp_port, timeout=30)

    with server:
        if encryption == "STARTTLS":
            server.starttls(context=context)
        if username:
            server.login(username, password)
        server.send_message(message)


def money(value: float) -> str:
    return f"{value:,.0f}만원"


def percent(value: float) -> str:
    return f"{value:,.2f}%"


def build_dataset_context(result: ProcessedWorkbook) -> str:
    clean = result.clean_df
    date_summary = result.date_summary
    product_summary = result.product_summary

    overview = {
        "rows": int(len(clean)),
        "date_min": clean["날짜"].min().strftime("%Y-%m-%d"),
        "date_max": clean["날짜"].max().strftime("%Y-%m-%d"),
        "products": sorted(clean["제품명"].unique().tolist()),
        "total_sales_manwon": float(clean["매출액(만원)"].sum()),
        "avg_sales_manwon": float(clean["매출액(만원)"].mean()),
        "avg_margin_percent": float(clean["영업이익률(%)"].mean()),
    }

    return "\n\n".join(
        [
            f"데이터 개요: {overview}",
            "날짜별 요약:\n" + date_summary.to_csv(index=False),
            "제품별 요약:\n" + product_summary.to_csv(index=False),
            "원본 샘플:\n" + clean.head(80).to_csv(index=False),
        ]
    )


def answer_with_rules(question: str, result: ProcessedWorkbook) -> str:
    q = question.strip().lower()
    clean = result.clean_df
    date_summary = result.date_summary
    product_summary = result.product_summary

    product_hits = [product for product in clean["제품명"].unique() if str(product).lower() in q]
    if product_hits:
        product = product_hits[0]
        subset = clean[clean["제품명"] == product]
        best_day = subset.groupby("날짜")["매출액(만원)"].sum().idxmax()
        return (
            f"{product} 기준으로 총 매출액은 {money(subset['매출액(만원)'].sum())}, "
            f"평균 매출액은 {money(subset['매출액(만원)'].mean())}, "
            f"평균 영업이익률은 {percent(subset['영업이익률(%)'].mean())}입니다. "
            f"매출이 가장 높았던 날짜는 {best_day.strftime('%Y-%m-%d')}입니다."
        )

    date_match = re.search(r"(20\d{2})[-./년\s]*(\d{1,2})[-./월\s]*(\d{1,2})", q)
    if date_match:
        year, month, day = map(int, date_match.groups())
        target = pd.Timestamp(year=year, month=month, day=day)
        subset = clean[clean["날짜"] == target]
        if subset.empty:
            return f"{target.strftime('%Y-%m-%d')}에 해당하는 데이터가 없습니다."
        top_product = subset.groupby("제품명")["매출액(만원)"].sum().idxmax()
        return (
            f"{target.strftime('%Y-%m-%d')} 총 매출액은 {money(subset['매출액(만원)'].sum())}, "
            f"평균 매출액은 {money(subset['매출액(만원)'].mean())}, "
            f"가장 매출이 높은 제품은 {top_product}입니다."
        )

    if any(word in q for word in ["요약", "현황", "전체", "summary"]):
        return (
            f"전체 {len(clean):,}건, 제품 {clean['제품명'].nunique():,}종, "
            f"기간 {clean['날짜'].min().strftime('%Y-%m-%d')}~{clean['날짜'].max().strftime('%Y-%m-%d')}입니다. "
            f"총 매출액은 {money(clean['매출액(만원)'].sum())}, "
            f"평균 영업이익률은 {percent(clean['영업이익률(%)'].mean())}입니다."
        )

    if "영업이익률" in q or "이익률" in q or "마진" in q:
        top = product_summary.sort_values("평균 영업이익률(%)", ascending=False).iloc[0]
        lines = [
            f"평균 영업이익률이 가장 높은 제품은 {top['제품명']}({percent(top['평균 영업이익률(%)'])})입니다.",
            "제품별 평균 영업이익률:",
        ]
        lines.extend(
            f"- {row['제품명']}: {percent(row['평균 영업이익률(%)'])}"
            for _, row in product_summary.sort_values("평균 영업이익률(%)", ascending=False).iterrows()
        )
        return "\n".join(lines)

    if "날짜" in q or "일자" in q or "추이" in q:
        top = date_summary.sort_values("총 매출액(만원)", ascending=False).iloc[0]
        return (
            f"총 매출액이 가장 높은 날짜는 {top['날짜'].strftime('%Y-%m-%d')} "
            f"({money(top['총 매출액(만원)'])})입니다. "
            f"날짜별 평균 매출액은 가공 엑셀의 `{DATE_SHEET}` 시트 G10 위치 선 그래프에서도 확인할 수 있습니다."
        )

    if "매출" in q or "sales" in q:
        top = product_summary.iloc[0]
        return (
            f"전체 총 매출액은 {money(clean['매출액(만원)'].sum())}입니다. "
            f"제품별 총 매출액 1위는 {top['제품명']}({money(top['총 매출액(만원)'])})입니다."
        )

    return (
        "현재 로컬 규칙 기반 답변으로 처리 중입니다. 예를 들어 `제품별 매출 알려줘`, "
        "`2025-10-01 매출은?`, `영업이익률이 가장 높은 제품은?`처럼 질문할 수 있습니다. "
        "OpenAI API 키와 모델명을 입력하면 더 자유로운 자연어 답변도 사용할 수 있습니다."
    )


def answer_with_openai(question: str, result: ProcessedWorkbook, api_key: str, model: str) -> str:
    try:
        from openai import OpenAI
    except ImportError as exc:
        raise RuntimeError("openai 패키지가 설치되어 있지 않습니다. `pip install openai` 후 다시 실행해주세요.") from exc

    client = OpenAI(api_key=api_key)
    context = build_dataset_context(result)
    response = client.chat.completions.create(
        model=model,
        messages=[
            {
                "role": "system",
                "content": (
                    "너는 업로드된 화장품 영업 엑셀 데이터를 분석해 한국어로 답변하는 데이터 분석 챗봇이다. "
                    "제공된 데이터 밖의 내용은 추측하지 말고, 금액 단위가 만원임을 명확히 표시한다."
                ),
            },
            {"role": "user", "content": f"엑셀 데이터:\n{context}\n\n질문: {question}"},
        ],
        temperature=0.2,
    )
    return response.choices[0].message.content or "답변을 생성하지 못했습니다."


def render_summary_tab(result: ProcessedWorkbook) -> None:
    clean = result.clean_df
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("데이터 건수", f"{len(clean):,}건")
    col2.metric("제품 수", f"{clean['제품명'].nunique():,}개")
    col3.metric("총 매출액", money(clean["매출액(만원)"].sum()))
    col4.metric("평균 영업이익률", percent(clean["영업이익률(%)"].mean()))

    st.subheader("날짜별 매출액")
    st.dataframe(result.date_summary, use_container_width=True, hide_index=True)
    st.line_chart(result.date_summary.set_index("날짜")["평균 매출액(만원)"])

    st.subheader("제품명별 매출액")
    st.dataframe(result.product_summary, use_container_width=True, hide_index=True)
    st.bar_chart(result.product_summary.set_index("제품명")["평균 영업이익률(%)"])


def render_download_tab(result: ProcessedWorkbook, download_name: str) -> None:
    st.download_button(
        "가공된 엑셀 파일 다운로드",
        data=result.output_bytes,
        file_name=download_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    st.info(
        f"`{DATE_SHEET}` 시트에는 날짜별 총/평균 매출액과 G10 위치 선 그래프가, "
        f"`{PRODUCT_SHEET}` 시트에는 제품별 총 매출액/평균 영업이익률과 G5 위치 막대 그래프가 생성됩니다."
    )


def render_email_tab(result: ProcessedWorkbook, download_name: str) -> None:
    with st.form("email_form"):
        col1, col2 = st.columns(2)
        with col1:
            smtp_host = st.text_input("SMTP 서버", value=os.getenv("SMTP_HOST", "smtp.gmail.com"))
            smtp_port = st.number_input("SMTP 포트", min_value=1, max_value=65535, value=int(os.getenv("SMTP_PORT", "587")))
            encryption = st.selectbox("암호화", ["STARTTLS", "SSL/TLS", "사용 안 함"])
        with col2:
            sender = st.text_input("보내는 사람", value=os.getenv("SMTP_SENDER", ""))
            username = st.text_input("SMTP 계정", value=os.getenv("SMTP_USERNAME", ""))
            password = st.text_input("SMTP 비밀번호 또는 앱 비밀번호", type="password", value=os.getenv("SMTP_PASSWORD", ""))

        recipient = st.text_input("받는 사람 이메일")
        subject = st.text_input("메일 제목", value=f"{APP_TITLE} - 가공된 엑셀 파일")
        body = st.text_area("메일 내용", value="가공된 엑셀 파일을 첨부합니다.", height=120)
        submitted = st.form_submit_button("메일 발송", use_container_width=True)

    if submitted:
        if not smtp_host or not sender or not recipient:
            st.error("SMTP 서버, 보내는 사람, 받는 사람 이메일을 입력해주세요.")
            return
        try:
            send_email_with_attachment(
                smtp_host=smtp_host,
                smtp_port=int(smtp_port),
                encryption=encryption,
                username=username,
                password=password,
                sender=sender,
                recipient=recipient,
                subject=subject,
                body=body,
                attachment_name=download_name,
                attachment_bytes=result.output_bytes,
            )
            st.success("메일을 발송했습니다.")
        except Exception as exc:
            st.error(f"메일 발송에 실패했습니다: {exc}")


def render_chat_tab(result: ProcessedWorkbook, file_hash: str) -> None:
    st.caption("업로드한 엑셀 데이터와 생성된 요약표를 기반으로 답변합니다.")

    with st.expander("선택: OpenAI API로 자유 질문 답변 사용"):
        api_key = st.text_input("OpenAI API 키", type="password", value=os.getenv("OPENAI_API_KEY", ""))
        model = st.text_input("모델명", value=os.getenv("OPENAI_MODEL", ""), placeholder="예: 사용 중인 계정의 채팅 모델명")
        st.caption("API 키 또는 모델명을 비워두면 로컬 규칙 기반 답변을 사용합니다.")

    if st.session_state.get("active_file_hash") != file_hash:
        st.session_state.active_file_hash = file_hash
        st.session_state.chat_messages = [
            {
                "role": "assistant",
                "content": "엑셀 데이터를 읽었습니다. 제품별 매출, 날짜별 추이, 영업이익률에 대해 질문해보세요.",
            }
        ]

    for message in st.session_state.chat_messages:
        with st.chat_message(message["role"]):
            st.markdown(message["content"])

    question = st.chat_input("엑셀 데이터에 대해 질문하세요")
    if question:
        st.session_state.chat_messages.append({"role": "user", "content": question})
        with st.chat_message("user"):
            st.markdown(question)

        with st.chat_message("assistant"):
            with st.spinner("답변 생성 중..."):
                try:
                    if api_key and model:
                        answer = answer_with_openai(question, result, api_key, model)
                    else:
                        answer = answer_with_rules(question, result)
                except Exception as exc:
                    answer = f"답변 생성 중 오류가 발생했습니다: {exc}"
                st.markdown(answer)

        st.session_state.chat_messages.append({"role": "assistant", "content": answer})


def main() -> None:
    st.set_page_config(page_title=APP_TITLE, page_icon="📊", layout="wide")
    st.title(APP_TITLE)
    st.caption("엑셀 업로드 후 요약 시트와 차트를 만들고, 다운로드/메일 발송/데이터 챗봇까지 한 번에 처리합니다.")

    uploaded_file = st.file_uploader("화장품_영업_데이터 엑셀 파일 업로드", type=["xlsx"])

    if uploaded_file is None:
        st.info("`날짜`, `제품명`, `매출액(만원)`, `영업이익률(%)` 컬럼이 포함된 xlsx 파일을 업로드해주세요.")
        return

    file_bytes = uploaded_file.getvalue()
    file_hash = hashlib.sha256(file_bytes).hexdigest()

    try:
        with st.spinner("엑셀 파일을 가공하는 중..."):
            result = cached_build_processed_workbook(file_bytes, file_hash)
    except Exception as exc:
        st.error(f"파일 처리에 실패했습니다: {exc}")
        return

    download_name = build_download_name(uploaded_file.name)
    st.success("가공이 완료되었습니다.")

    tab_summary, tab_download, tab_email, tab_chat = st.tabs(["미리보기", "다운로드", "메일 발송", "챗봇"])

    with tab_summary:
        render_summary_tab(result)
    with tab_download:
        render_download_tab(result, download_name)
    with tab_email:
        render_email_tab(result, download_name)
    with tab_chat:
        render_chat_tab(result, file_hash)


if __name__ == "__main__":
    main()
