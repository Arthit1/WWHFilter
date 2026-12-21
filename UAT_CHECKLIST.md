# AMSStreamlitFilter UAT checklist

**Live test date** · 2026-12-18  
**App version** · Unreleased local build  
**Environment** · Local Streamlit with live GitHub repository `Arthit1/WWHFilter`, branch `main`  
**Master** · `masters/accessory_master.xlsx` at [commit `7fcfe8c4509a`](https://github.com/Arthit1/WWHFilter/commit/7fcfe8c4509a204fec7597ddeb063adfc5efe7e9)  
**AMS input** · `testfile/2026-10-20_งานรอดำเนินการ_20261020_150030.xls`  
**Output checked** · `AMS_Checklist_AllNow_LiveTest_7fcfe8c4509a.xlsx`

| Check | Expected | Recorded result |
| --- | --- | --- |
| Admin sign-in | Master update controls appear after a valid sign-in. | Pass |
| Master replacement | Upload the local Master and confirm the update. The GitHub commit contains the exact workbook and its metadata. | Pass |
| AMS filtering | Read 481 input rows and retain 38 White Warehouse rows. | Pass |
| Checklist sheets | Create two sheets with 37 and 1 data rows. | Pass |
| AllNow sheet | Include all 38 filtered rows. | Pass |
| Accessories and images | Match 30 rows to the Master and embed four checklist images. | Pass |

The first live upload was rejected because the local and GitHub workbooks used different supported layouts. After the validator was corrected, the retry passed. A separate validation check confirmed that a workbook missing the accessory column is rejected.

**Client sign-off** · Pending  
Reviewer ____________________ Date ______________ Decision ______________  
Notes _________________________________________________________________
