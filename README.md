# Cost_Coupa missing-field checker

Install the dependencies with `py -m pip install -r requirements.txt`, then
run the Streamlit app with `run_streamlit.bat` and upload `Summary.xlsx`.
Restart the app after installing dependencies. Email sending uses pywin32 to
connect to the Outlook desktop application.

The app checks the `Cost_Coupa` sheet for missing values in:

- 13.PO Number
- 14.PO Date
- 15.Invoice Date
- 16.Invoiced Amount

Only rows whose `進行状況` is `完了済み` are included.

Matching rows are shown in the app and can be downloaded as a CSV. When you
select **メールを送信**, each assignee receives an email containing their
matching rows as an HTML table in the message body. The manager
(`mitsuhiro.matsuo@clarivate.com`) is copied on each email. No report file is
attached.
