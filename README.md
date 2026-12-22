# Portfolio: QA, data and small websites

Four practice projects, made with the help of AI tools. They are not client work.

| Project | Start here | What it shows |
|---|---|---|
| QA test pack | [qa/qa-sample-pack.xlsx](qa/qa-sample-pack.xlsx) | Test plan, 24 test cases, 5 bug reports with screenshots, retest results |
| Data cleaning | [data/data-cleaning-sample.xlsx](data/data-cleaning-sample.xlsx) | 3,000 survey rows before and after, change log, summary with charts |
| One-page website | [web/index.html](web/index.html) | A phone-friendly page with a checked booking form |
| App design | [design](design) | Three screens for swapping work shifts |

![Survey rows before and after cleaning](data/preview.png)

## Run the checks

The QA checks need Node.js and Playwright.

```
npm install playwright
npx playwright install chromium
cd qa
node run-tests.js tested-version/index.html results-before.json
node run-tests.js ../web/index.html results-after.json
```

The first command finds the five bugs. The second passes all 24 checks.

## Data source

First 3,000 rows of the 2021 Ask a Manager salary survey, [shared by TidyTuesday](https://github.com/rfordatascience/tidytuesday/tree/master/data/2021/2021-05-18). Personal comments are removed. To rebuild the workbook, install pandas, openpyxl and matplotlib, then run `python -I data/clean.py`.
