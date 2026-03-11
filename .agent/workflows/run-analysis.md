---
description: Run end-to-end Social Media Metrics Analysis for MHL100
---

// turbo-all

1. Use the browser to scrape latest metrics from YouTube, Facebook, and Instagram.
2. Filter for high-value B2B comments (Buying Intent, Regional Demand, KOL Interest) and exclude non-target data (Chinese comments, Feature Requests, Jokes).
3. Update the `customer_voices` and `dashboard_data` in `generate_xlsx.py`.
4. Run the generation script:
   ```powershell
   python generate_xlsx.py
   ```
5. Report the final results and provide the link to the XLSX file.
