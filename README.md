# AMSStreamlitFilter

AMSStreamlitFilter turns a manually uploaded AMS Excel export into a workbook for White Warehouse. It creates one Checklist sheet per document number and an `AllNow` sheet that combines the filtered rows. The accessory Master (ส่วนควบ) supplies accessory details and, when available, checklist images.

## Run locally

From `D:\Code\AMSStreamlitFilter`, install the dependencies and start Streamlit.

```powershell
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

Open the local URL printed by Streamlit. In **📄 Filter AMS**, upload an AMS `.xls` or `.xlsx` export, click **สร้าง Checklist และ AllNow**, then click **ดาวน์โหลดไฟล์ Excel**.

With no GitHub settings, filtering reads `masters/accessory_master.xlsx` from this checkout. With GitHub configured, each generation reads the Master from the configured repository and branch.

## Configure GitHub Master updates

For the local app, put these values in `.streamlit/secrets.toml` and restart Streamlit. For a deployed Streamlit Community Cloud app, enter the same TOML under **Manage app → Settings → Secrets**.

```toml
GITHUB_OWNER = "Arthit1"
GITHUB_REPO = "WWHFilter"
GITHUB_BRANCH = "main"
GITHUB_TOKEN = "replace-with-your-token"
MASTER_ADMIN_PASSWORD = "replace-with-your-admin-password"
```

Give the GitHub token **Contents → Read and write** access to the configured repository. The app commits directly to the configured branch, which must permit that account to update it. Keep `secrets.toml` out of Git. [Streamlit secrets setup](https://docs.streamlit.io/develop/concepts/connections/secrets-management) · [GitHub branch update permissions](https://docs.github.com/en/rest/git/refs?apiVersion=2022-11-28#update-a-reference)

## Replace or restore the Master

1. Open **⚙️ Master Management**, enter the **Admin Password**, and click **เข้าสู่ระบบ Admin**.
2. Choose the replacement `.xlsx` workbook, check **ยืนยันว่าใช้ไฟล์นี้แทน Master ปัจจุบัน**, and click **ยืนยัน Update Master**.
3. Confirm the success message and check the repository history for a commit containing both `masters/accessory_master.xlsx` and `masters/master_info.json`. Generate a fresh workbook to verify the result.

The replacement must be at most 10 MB and include `รายการทรัพย์สิน` plus either `อุปกรณ์ส่วนควบ` or `จำนวนอุปกรณ์ส่วนควบ`. The app supports both the older `Sheet1` layout and the `Lookup` layout. Keep referenced checklist images under `masters/assets/`.

To restore a previous Master, download the workbook from the desired GitHub commit and upload it through the same admin form. Record the app version or source commit and the Master commit separately in each UAT run. The Master metadata records the updater as `Admin`, so keep the tester or approver name in the UAT record.

See the [changelog](CHANGELOG.md) and [one-page UAT checklist](UAT_CHECKLIST.md).
