# Upwork portfolio entry

## Title

Python REST API to Excel Reporting Automation

## Role

Python Developer

## Description

I built this self-directed portfolio demonstration for teams that pull reports from APIs and finish them by hand in Excel. The Python CLI fetches paginated product data, handles rate limits and timeouts, and maps nested JSON to configurable columns. It generates an Excel workbook with stock totals by category and a filterable detail sheet. The project includes a live public API demo, fictional offline data, and automated tests.

## Business problem and skills

Manually exporting a product catalog takes several steps and creates room for missed pages or inconsistent columns. A saved configuration makes the extract repeatable, and one workbook gives operations staff both category totals and the source rows they can filter to investigate them.

The project demonstrates REST API integration, offset pagination, retry and error handling, nested JSON transformation, typed Excel output, and automated testing. Suggested Upwork tags, where available, are Python, RESTful API, API Integration, Microsoft Excel, and Automation.

## Publishing to GitHub

1. Open a terminal in the project folder and check that the tests pass.
2. Create an empty repository called `api-to-excel-automation` on GitHub. Choose the visibility you want and leave the remote repository empty when creating it.
3. Run the commands below. Replace `YOUR-USERNAME` and review the staged file list before committing. Keep the sample workbook, JSON inputs, and preview images in the repository.

```powershell
git init -b main
git add .
git status --short
git commit -m "Add Python API-to-Excel portfolio demo"
git remote add origin https://github.com/YOUR-USERNAME/api-to-excel-automation.git
git push -u origin main
```

See [GitHub's guide to adding locally hosted code](https://docs.github.com/en/migrations/importing-source-code/using-the-command-line-to-import-source-code/adding-locally-hosted-code-to-github).

## Publishing to Upwork

1. On your freelancer profile, open **Portfolio** and select **+**.
2. Paste the title, role, and description from this file and select up to five relevant skill tags. Leave **Related Upwork jobs** blank because this is a self-directed demonstration.
3. Upload [the Summary preview](previews/summary.png) first for the thumbnail and [the Details preview](previews/details.png) second. If you include a public GitHub link, check the public repository and its linked content for contact details before adding it.
4. Preview the item, then publish it when you are ready.

See [Upwork's portfolio instructions](https://support.upwork.com/hc/en-us/articles/360016144974-How-to-enhance-your-freelancer-profile).
