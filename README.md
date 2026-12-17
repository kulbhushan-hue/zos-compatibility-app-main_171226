# z/OS Product Compatibility Dashboard

Streamlit app that shows, for z/OS 3.2, 3.1 or 2.5, which vendor products (IBM, Broadcom, BMC, Rocket, Precisely, ASG) are compatible, whether PTFs are required, EOS date and latest version. Results are colour-highlighted and can be downloaded as Excel with clickable links.

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```
Deploy on Streamlit Community Cloud with **Main file path** `app.py`. Keep the CSVs in the `data/` folder.

## Data
`data/*_compat.csv` hold the matrix. Broadcom rows come from Broadcom's public z/OS compatibility grid (re-read 2026-10-22). PTF numbers come mainly from Broadcom's Fix Category Solutions List (ftpdocs.broadcom.com/.../COMPAT/search_fixcat.HTML, category CA.TargetSystem-RequiredService.z/OS.V3R2), plus the grid notes and the grid notes and Broadcom KB/community articles (SYSVIEW, Endevor, Disk, CA 11, Roscoe, NetMaster 12.2, PDSMAN, Dispatch and others). Where the grid shows a PTF link whose numbers could not be retrieved, the PTF column says so and gives the SMP/E FIXCAT `CA.TargetSystem-RequiredService.z/OS.V3R2` to list them. IBM, Rocket and ASG rows are Unverified until a vendor statement is added; BMC AMI rows rest on a portfolio-level statement. Always confirm on the live vendor page before production changes.

Optional: a local Ollama server (Granite or Llama) powers the "Ask" tab's written answers.
