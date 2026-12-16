# XHS Export Lens

小红书导出表复盘。读取本地 CSV、TSV、TXT 或 XLSX，汇总曝光、阅读和互动分布。原始标题、账号和单行内容留在本地。用合成样例即可试跑。

A standalone version of our creator analytics workflow. It works on a file you supply and makes no network requests. Python 3.10 or later. Only Excel input needs the optional openpyxl package.

```sh
python -B scripts/analyze-xhs-account-export.py examples/sample.csv --pretty
python -B -m unittest discover -s tests -v
```

For Excel support, run `python -m pip install openpyxl` in your environment. Select the worksheet before saving. The program reads the active sheet and cached values.

## Read the result

The six invented posts in the sample have a median of 135 reads. Five rows have positive impressions, so five contribute to the read-per-impression distribution. The program computes ratios per row before summarizing. A zero denominator contributes no ratio.

- Put headers in the first row. Use distinct column names. Chinese and English aliases, UTF-8, GB18030, 千, 万 and percent signs are supported.
- Check `status`, the mapped fields and each metric's sample count first. A parsed file can have `insufficient_fields`. Input errors exit with status 2.
- Fewer than five rows trigger a small-sample warning. From five to fourteen rows the report suggests exploring hypotheses only. The thresholds are editorial heuristics. They do not establish causality or statistical significance.
- The JSON includes a file digest, date range and aggregates. These may identify small datasets. Inspect reports before sharing. Error output can contain local paths.

Independent tool. No platform affiliation, scraper, credentials or account data included.
