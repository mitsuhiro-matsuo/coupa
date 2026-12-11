import csv
import os
import time
from pathlib import Path

import openpyxl


WATCH_FOLDER = Path(
    r"c:\Users\U0144471\Clarivate Analytics\IP Services Japan all - ドキュメント"
    r"\31_Perfomanc Index\2026_KPIKGI_Update"
)
MANAGER_EMAIL = "mitsuhiro.matsuo@clarivate.com"
POLL_SECONDS = 5


def normalize(value):
    if value is None:
        return ""
    return str(value).strip()


def find_header(ws, candidates):
    for cell in ws[1]:
        text = normalize(cell.value)
        for candidate in candidates:
            if candidate in text:
                return cell.column
    raise RuntimeError("Required header not found: " + " / ".join(candidates))


def split_assignees(value):
    return [item.strip() for item in str(value).replace(";", ",").split(",") if item.strip()]


def find_missing_rows(file_path):
    wb = openpyxl.load_workbook(file_path, data_only=True)
    if "Cost_Coupa" not in wb.sheetnames:
        raise RuntimeError("Sheet not found: Cost_Coupa")

    ws = wb["Cost_Coupa"]
    task_col = find_header(ws, ["タスク名"])
    assignee_col = find_header(ws, ["担当者:"])
    creator_col = find_header(ws, ["作成者:"])
    po_col = find_header(ws, ["13.PO Number", "13.PO Number (Coupa処理後)"])
    po_date_col = find_header(ws, ["14.PO Date", "14.PO Date (Coupa処理後)"])
    invoice_date_col = find_header(ws, ["15.Invoice Date", "15.Invoice Date (Coupa処理後)"])
    invoiced_col = find_header(ws, ["16.Invoiced Amount", "16.Invoiced Amount (Coupa処理後)"])

    missing = []
    for row in range(2, ws.max_row + 1):
        po = normalize(ws.cell(row, po_col).value)
        po_date = normalize(ws.cell(row, po_date_col).value)
        invoice_date = normalize(ws.cell(row, invoice_date_col).value)
        invoiced = normalize(ws.cell(row, invoiced_col).value)
        if not (po and po_date and invoice_date and invoiced):
            missing.append(
                {
                    "task": normalize(ws.cell(row, task_col).value),
                    "assignee": normalize(ws.cell(row, assignee_col).value),
                    "creator": normalize(ws.cell(row, creator_col).value),
                    "PO Number": po,
                    "PO Date": po_date,
                    "Invoice Date": invoice_date,
                    "Invoiced Amount": invoiced,
                }
            )
    return missing


def write_csv_report(rows, file_path):
    fields = ["task", "assignee", "creator", "PO Number", "PO Date", "Invoice Date", "Invoiced Amount"]
    with open(file_path, "w", encoding="utf-8-sig", newline="") as output:
        writer = csv.DictWriter(output, fieldnames=fields)
        writer.writeheader()
        for row in rows:
            writer.writerow(row)


def resolve_recipient(outlook, name_or_email):
    recipient = outlook.Session.CreateRecipient(name_or_email)
    recipient.Resolve()
    if recipient.Resolved:
        return recipient.Address
    if "@" in name_or_email:
        return name_or_email
    return ""


def send_mail(subject, body, attachment, recipients):
    try:
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("pywin32 is required to send Outlook mail") from exc

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    resolved = []
    for recipient in recipients:
        address = resolve_recipient(outlook, recipient)
        if address:
            resolved.append(address)
    if not resolved:
        raise RuntimeError("No valid mail recipients")

    for address in sorted(set(resolved)):
        mail.To = "; ".join(sorted(set(resolved)))
    mail.Subject = subject
    mail.Body = body
    mail.Attachments.Add(str(attachment))
    mail.Send()


def process_file(file_path):
    rows = find_missing_rows(file_path)
    report = file_path.with_name(file_path.stem + "_missing_fields.csv")
    write_csv_report(rows, report)

    if rows:
        body = (
            "Cost_Coupaシートで、13.PO Number、14.PO Date、15.Invoice Date、"
            "16.Invoiced Amountのいずれかが空欄の一覧です。\n\n"
        )
        body += f"該当件数: {len(rows)}件\n添付CSVをご確認ください。\n"
    else:
        body = (
            "Cost_Coupaシートを確認しました。\n"
            "13.PO Number、14.PO Date、15.Invoice Date、"
            "16.Invoiced Amountのいずれかが空欄のレコードは0件でした。\n"
        )

    assignees = []
    for row in rows:
        assignees.extend(split_assignees(row["assignee"]))

    subject = f"【Cost_Coupa確認】未入力項目一覧（{len(rows)}件）"
    send_mail(subject, body, report, [MANAGER_EMAIL])

    for assignee in sorted(set(assignees)):
        personal_rows = [row for row in rows if assignee in split_assignees(row["assignee"])]
        personal_report = file_path.with_name(
            file_path.stem + "_missing_" + assignee.replace(" ", "_") + ".csv"
        )
        write_csv_report(personal_rows, personal_report)
        personal_body = (
            "Cost_Coupaシートで担当者に指定された未入力項目を抽出しました。\n\n"
            f"該当件数: {len(personal_rows)}件\n添付CSVをご確認ください。\n"
        )
        send_mail(
            f"【Cost_Coupa確認】担当分 未入力項目一覧（{len(personal_rows)}件）",
            personal_body,
            personal_report,
            [assignee, MANAGER_EMAIL],
        )


def main():
    WATCH_FOLDER.mkdir(parents=True, exist_ok=True)
    last_seen = {}
    print(f"Watching: {WATCH_FOLDER}")
    while True:
        for file_path in WATCH_FOLDER.glob("Summary.xlsx"):
            signature = (file_path.stat().st_mtime_ns, file_path.stat().st_size)
            if last_seen.get(file_path) == signature:
                continue

            try:
                time.sleep(1)
                process_file(file_path)
                last_seen[file_path] = signature
                print(f"Processed: {file_path}")
            except Exception as exc:
                print(f"Error processing {file_path}: {exc}")
        time.sleep(POLL_SECONDS)


if __name__ == "__main__":
    main()
