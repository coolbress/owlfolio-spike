# owlfolio spike (throwaway)

A disposable test page for [coolbress/owlfolio#4](https://github.com/coolbress/owlfolio/issues/4). It is deleted once the findings are recorded there. Not product code; all spreadsheet values are invented.

- `index.html`, `app.js`: sign in with `drive.file`, create a sheet from `spike.xlsx`, read named ranges including GOOGLEFINANCE values, write a row, time 2,000-row sheets.
- `make_spike_xlsx.py`: builds the three xlsx files (`uv run --with openpyxl python make_spike_xlsx.py .`).
- `make_contract_xlsx.py`: builds `contract.xlsx` and `contract-expected.json` for test 10, trade IDs and moving values between files (`uv run --with openpyxl python make_contract_xlsx.py .`).
- The OAuth client ID is typed into the page and kept in the browser; it is not in this repository.
