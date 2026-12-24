# Hourly Cash Contribution | 真实每小时现金贡献

An original Chinese-language spreadsheet for recording cash actually received, associated costs, and total time invested. It separates fictional cash records and quote estimates. CNY only; the estimate is a pre-tax cash contribution per hour, not accounting profit, wages, tax calculations, or financial advice.

**Quick start:** Download [hourly-cash-contribution.xlsx](./hourly-cash-contribution.xlsx) with GitHub's **Download raw file** button. Open in a spreadsheet application that recalculates formulas (the raw file does not store calculated caches; GitHub preview may show blank values). The workbook includes eight synthetic cash records and six synthetic quote cases. Yellow cells are inputs; green cells calculate results. Review the fictional examples, then make a local copy and clear demo values before entering your own information. Quote estimates are not received cash. Include unpaid administrative and sales time; avoid double counting costs.

**中文：** 此表只计算人民币税前现金贡献和实际投入时间，不是税务、会计或工资工具。示例全部虚构；填写真实资料时只在本地保存，不要上传个人或客户数据。不要把不可信内容粘贴成公式。若出现异常或缺失，检查输入，不要将空白结果当成零。

**Evidence:** Independent actual LibreOffice formula recalculation, 656/656 checks passed on the exact original workbook. Synthetic aggregate: 590 CNY / 18 h ≈ 32.78 CNY/h. Windows Excel/WPS compatibility, actual user adoption and income are not verified. Results are not earnings promises.

**Optional rebuild:** The included original `build.py` uses Python and openpyxl 3.1.5 to generate the fictional example workbook in its own folder. It is not needed to use the spreadsheet.
