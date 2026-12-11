import html
from pathlib import Path
from tempfile import NamedTemporaryFile

import openpyxl
import pandas as pd
import streamlit as st


MANAGER_EMAIL = "mitsuhiro.matsuo@clarivate.com"
COMPLETED_STATUS = "完了済み"
TARGET_COLUMNS = [
    "13.PO Number",
    "14.PO Date",
    "15.Invoice Date",
    "16.Invoiced Amount",
]


def text(value):
    if value is None:
        return ""
    return str(value).strip()


def find_header(ws, candidates):
    for col in range(1, ws.max_column + 1):
        header = text(ws.cell(1, col).value)
        for candidate in candidates:
            if candidate in header:
                return col
    raise ValueError("Required header not found: " + " / ".join(candidates))


def split_assignees(value):
    cleaned = text(value).replace(";", ",")
    return [item.strip() for item in cleaned.split(",") if item.strip()]


def analyze_workbook(uploaded_file):
    suffix = Path(uploaded_file.name).suffix.lower()
    if suffix != ".xlsx":
        raise ValueError("Please upload an .xlsx file.")

    with NamedTemporaryFile(suffix=".xlsx", delete=False) as temp:
        temp.write(uploaded_file.getbuffer())
        temp_path = temp.name

    try:
        wb = openpyxl.load_workbook(temp_path, data_only=True)
        if "Cost_Coupa" not in wb.sheetnames:
            raise ValueError("Cost_Coupa sheet was not found.")

        ws = wb["Cost_Coupa"]
        task_col = find_header(ws, ["タスク名"])
        assignee_col = find_header(ws, ["担当者:", "担当者"])
        status_col = find_header(ws, ["進行状況"])
        po_col = find_header(ws, ["13.PO Number"])
        po_date_col = find_header(ws, ["14.PO Date"])
        invoice_date_col = find_header(ws, ["15.Invoice Date"])
        invoiced_col = find_header(ws, ["16.Invoiced Amount"])

        rows = []
        for row in range(2, ws.max_row + 1):
            if text(ws.cell(row, status_col).value) != COMPLETED_STATUS:
                continue

            po = text(ws.cell(row, po_col).value)
            po_date = text(ws.cell(row, po_date_col).value)
            invoice_date = text(ws.cell(row, invoice_date_col).value)
            invoiced = text(ws.cell(row, invoiced_col).value)

            if not (po and po_date and invoice_date and invoiced):
                missing = [
                    label
                    for label, value in zip(
                        TARGET_COLUMNS,
                        [po, po_date, invoice_date, invoiced],
                    )
                    if not value
                ]
                rows.append(
                    {
                        "タスク名": text(ws.cell(row, task_col).value),
                        "担当者": text(ws.cell(row, assignee_col).value),
                        "13.PO Number": po,
                        "14.PO Date": po_date,
                        "15.Invoice Date": invoice_date,
                        "16.Invoiced Amount": invoiced,
                        "未入力項目": ", ".join(missing),
                    }
                )
    finally:
        Path(temp_path).unlink(missing_ok=True)

    return pd.DataFrame(rows)


def csv_bytes(df):
    return df.to_csv(index=False).encode("utf-8-sig")


def html_report(df):
    headers = "".join(
        f"<th>{html.escape(str(column))}</th>" for column in df.columns
    )
    rows = "".join(
        "<tr>"
        + "".join(f"<td>{html.escape(text(value))}</td>" for value in row)
        + "</tr>"
        for row in df.itertuples(index=False, name=None)
    )
    return (
        '<html><body style="font-family:\'Meiryo UI\',sans-serif;font-size:11pt">'
        "<p>購買＆立替のPlanner入力に未入力の項目があります。<br>"
        "Plannerに入力をお願いいたします。</p>"
        "<p>Cost_Coupaシートで担当者に指定された未入力項目を抽出しました。</p>"
        f"<p>該当件数: {len(df)}件</p>"
        '<table style="border-collapse:collapse;font-family:\'Meiryo UI\',sans-serif;'
        'font-size:11pt" border="1" cellpadding="6">'
        f"<thead><tr>{headers}</tr></thead><tbody>{rows}</tbody></table>"
        "</body></html>"
    )


def resolve_outlook_address(outlook, name_or_email):
    value = text(name_or_email)
    if not value:
        return None
    if "@" in value:
        return value

    recipient = outlook.Session.CreateRecipient(value)
    recipient.Resolve()
    if recipient.Resolved:
        return recipient.Address
    return None


def send_report(df):
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return (
            False,
            "pywin32が見つかりません。"
            " `py -m pip install -r requirements.txt`を実行し、"
            "アプリを再起動してください。",
        )

    pythoncom.CoInitialize()
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        manager_address = resolve_outlook_address(outlook, MANAGER_EMAIL)
        if not manager_address:
            return False, "管理者のメールアドレスを解決できません。"

        assignees = sorted(
            {
                assignee
                for value in df["担当者"]
                for assignee in split_assignees(value)
            }
        )

        sent = []
        unresolved = []

        for assignee in assignees:
            address = resolve_outlook_address(outlook, assignee)
            if not address:
                unresolved.append(assignee)
                continue

            personal = df[
                df["担当者"].apply(
                    lambda value: assignee in split_assignees(value)
                )
            ]
            mail = outlook.CreateItem(0)
            mail.To = address
            mail.CC = manager_address
            mail.Subject = (
                f"【Cost_Coupa確認】未入力項目一覧（{len(personal)}件）"
            )
            mail.HTMLBody = html_report(personal)
            mail.Send()
            sent.append(address)

        if sent:
            return True, f"{len(sent)}名の担当者へ送信しました。" + (
                " 解決できない担当者: " + ", ".join(unresolved)
                if unresolved
                else ""
            )
        return False, "担当者のメールアドレスを解決できませんでした。"
    finally:
        pythoncom.CoUninitialize()


st.set_page_config(page_title="Cost_Coupa未入力チェック", layout="wide")
st.title("Cost_Coupa 未入力項目チェック")
st.caption(
    "進行状況が「完了済み」で、対象項目に空欄がある行を抽出します。"
    "メールは送信ボタンを押した場合のみ送信されます。"
)

uploaded_file = st.file_uploader("Summary.xlsxをアップロード", type=["xlsx"])

if uploaded_file:
    try:
        df = analyze_workbook(uploaded_file)
    except Exception as exc:
        st.error(str(exc))
        st.stop()

    if df.empty:
        st.success(
            "進行状況が「完了済み」の対象に未入力項目はありません。"
            "13.PO Number、14.PO Date、15.Invoice Date、"
            "16.Invoiced Amountを確認しました。"
        )
    else:
        st.warning(f"未入力項目があるレコード: {len(df)}件")

        st.download_button(
            "一覧CSVをダウンロード",
            data=csv_bytes(df),
            file_name="Cost_Coupa_missing_fields.csv",
            mime="text/csv",
        )

        st.markdown("### 空欄と担当者の一覧")
        st.dataframe(df, use_container_width=True, hide_index=True)

        if st.button("メールを送信", type="primary", use_container_width=True):
            success, message = send_report(df)
            if success:
                st.success(message)
            else:
                st.error(message)

        assignees = sorted(
            {
                assignee
                for value in df["担当者"]
                for assignee in split_assignees(value)
            }
        )

        tab_names = ["全件"] + assignees
        tabs = st.tabs(tab_names)
        for tab, name in zip(tabs, tab_names):
            with tab:
                if name == "全件":
                    shown = df
                else:
                    shown = df[
                        df["担当者"].apply(
                            lambda value: name in split_assignees(value)
                        )
                    ]
                st.dataframe(shown, use_container_width=True, hide_index=True)

st.sidebar.header("送信設定")
st.sidebar.write("管理者宛先")
st.sidebar.code(MANAGER_EMAIL)
st.sidebar.info(
    "メール送信ボタンを押した場合のみ送信します。"
    "管理者はCCです。"
)
