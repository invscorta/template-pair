# Template Pair

**Did the blank copy keep its formulas?** This small browser script compares two Excel files with the same layout. Use it when you ship a sample workbook alongside a blank template. It separates cleared values from missing formulas so you can inspect a short list of addresses.

In one published pair, 13,141 populated cells were cleared and every one of the 11,531 formula addresses remained. In another, four formula addresses were empty in the blank copy. An intentional change can look exactly like an error. Check the original design before making a correction.

## Try a two-minute check in Excel

1. Open the two **qa** workbooks linked below in a safe read-only viewer you trust. Keep external links and active content disabled.
2. On the third worksheet of each file, use the Name Box to jump to **K7**, **K8**, **P7** and **P8**. Check the formula bar in each copy.
3. All four cells have formulas in the example and are empty in the corresponding template. Decide for yourself whether that matches the intended use. The two versions also have a different number of tabs.

For your own template, pick a calculated cell next to a row of demo data you cleared. Repeat the check at the same address in the release copy. When you need every address, use the script below.

## Check your own pair locally

Download the ZIP for this branch using **Code → Download ZIP** and extract it. The standalone script is [public/check.js](public/check.js). You can use it for free to check your own workbooks, including templates you sell. No account, paid service or server is needed to run it. Only use trusted files. Read the script before using it.

**Open `public/example.html` in the extracted folder** in a current desktop Edge or Chrome. Choose the filled example first and the blank template second. Click **Compare** and look below the button for the result. Reload to clear the selections. The complete example is reproduced here for inspection.

```html
<!doctype html>
<meta charset="utf-8">
<title>Template Pair example</title>
<p><label>Filled example <input type="file" accept=".xlsx"></label></p>
<p><label>Blank template <input type="file" accept=".xlsx"></label></p>
<button>Compare</button>
<pre aria-live="polite"></pre>
<script src="check.js"></script>
<script>
document.querySelector('button').onclick = async function () {
  const [a, b] = Array.from(document.querySelectorAll('input'), el => el.files[0]);
  const result = document.querySelector('pre');
  this.disabled = true;
  try {
    const {stats, rows} = Pair.check(await Pair.read(a), await Pair.read(b));
    result.textContent = JSON.stringify(stats, null, 2) + '\n' +
      rows.map(row => [row.name, row.where, row.kind].join(' | ')).join('\n');
  } catch (error) { result.textContent = error.message; }
  finally { this.disabled = false; }
};
</script>
```

Files are processed in the tab. There are no remote scripts, uploads or analytics. Results include worksheet names, so keep reports private. The script reads XML and never runs Excel formulas.

## Read the result

- **tabs** counts worksheet names shared by both files. Added and missing tabs are listed separately. Matching uses exact names and cell addresses. Moving rows or renaming tabs can create many differences.
- **formulas** counts formula cells in matched example sheets. Review missing, added, edited and overwritten formulas. Standard formulas are compared as text, so a change can be cosmetic.
- **cleared** counts populated non-formula cells that became empty. These cells do not generate individual flags. A count of zero does not establish that sample data is gone.
- **skipped** counts matched formula positions where text was not compared, including array and shared formulas. Presence is still checked.
- **unsupported** counts unhandled validation entries on matched sheets across both files. For standard ranges the script checks type, operator, expressions, blank handling, dropdown and error-message switches.

No flags is not a sign-off. Check calculated totals, formatting, remaining sensitive information, named ranges, external links and other features separately. The script does not check these. Use ordinary unencrypted UTF-8 XML .xlsx files with worksheet tabs only. Limits per file include 8 MiB compressed, 32 MiB expanded, 8 MiB per XML part, 1,200 archive entries, 40 tabs and 100,000 cells per tab.

## Results on four public pairs

| Pair | Matched tabs | Cleared | Example formulas | Missing | Other flags | Text skipped | Unsupported validations |
|---|---:|---:|---:|---:|---|---:|---:|
| bakery | 8 | 2,501 | 354 | 0 | 4 validation changes | 91 | 0 |
| field | 6 | 1,913 | 0 | 0 | None | 0 | 0 |
| qa | 5 | 300 | 351 | 4 | 8 edits, 1 new range, 1 new tab | 309 | 0 |
| score | 12 | 13,141 | 11,531 | 0 | None | 1 | 8 |

These are our own tests. The authors did not commission the comparisons or endorse this project. The pairs may differ in version or scope. The workbooks stay in their respective projects.

| Pair | Project at tested revision | Example | Template |
|---|---|---|---|
| field | [chavobutassi/field-ops-readiness-template](https://github.com/chavobutassi/field-ops-readiness-template/tree/d80de8e4b043b9dd0aa4a54fa5f8bc5532048870) | [Filled](https://github.com/chavobutassi/field-ops-readiness-template/blob/d80de8e4b043b9dd0aa4a54fa5f8bc5532048870/sample_data/field_ops_sample_data.xlsx) | [Blank](https://github.com/chavobutassi/field-ops-readiness-template/blob/d80de8e4b043b9dd0aa4a54fa5f8bc5532048870/templates/field_ops_blank_template.xlsx) |
| bakery | [ELIASTAFADZWAMUDZUDZDU/Premium-bakery-bookkeeping](https://github.com/ELIASTAFADZWAMUDZUDZDU/Premium-bakery-bookkeeping/tree/8424806c625e5a3200f0ac51066973cf235d1d6b) | [Filled](https://github.com/ELIASTAFADZWAMUDZUDZDU/Premium-bakery-bookkeeping/blob/8424806c625e5a3200f0ac51066973cf235d1d6b/demo/Premium_Bakery_DEMO.xlsx) | [Blank](https://github.com/ELIASTAFADZWAMUDZUDZDU/Premium-bakery-bookkeeping/blob/8424806c625e5a3200f0ac51066973cf235d1d6b/templates/Premium_Bakery_Bookkeeping_TEMPLATE.xlsx) |
| qa | [DataResearchLabs/my_test_case_manager](https://github.com/DataResearchLabs/my_test_case_manager/tree/d920972dfff6a10370addaaaa39d7fd5190397ab) | [Filled](https://github.com/DataResearchLabs/my_test_case_manager/blob/d920972dfff6a10370addaaaa39d7fd5190397ab/samples/mtcm_sample_1.xlsx) | [Blank](https://github.com/DataResearchLabs/my_test_case_manager/blob/d920972dfff6a10370addaaaa39d7fd5190397ab/download/my_test_case_manager.xlsx) |
| score | [deniz-atabey/Multi-Location-KPI-Scorecard](https://github.com/deniz-atabey/Multi-Location-KPI-Scorecard/tree/74501fabed5fd06368b4c59c5e5641d9013d9fff) | [Filled](https://github.com/deniz-atabey/Multi-Location-KPI-Scorecard/blob/74501fabed5fd06368b4c59c5e5641d9013d9fff/output/maplewick_pantry_scorecard.xlsx) | [Blank](https://github.com/deniz-atabey/Multi-Location-KPI-Scorecard/blob/74501fabed5fd06368b4c59c5e5641d9013d9fff/output/blank_scorecard_template.xlsx) |

## Reproduce the checks

Use Node.js 24 and a local test environment with Playwright and JSZip. We tested with Playwright 1.62.1, JSZip 3.10.1 and Microsoft Edge. These dependencies are only for tests. The default browser for tests is Playwright Chromium. Set the environment variable `PAIR_BROWSER` to `msedge` to use an installed Edge.

Run `node test.cjs` for synthetic cases. For the optional real-world comparison, save the original workbooks locally as the pair name followed by `3.xlsx` for the example and `4.xlsx` for the template, such as `qa3.xlsx` and `qa4.xlsx`. Run `node test.cjs /path/to/that/folder`. The tests make no requests for those files. No third-party workbook is bundled here.

## Did this help with a template you publish?

[Share a result in Issues](https://github.com/invscorta/template-pair/issues/new) if you tried the script on your own pair. Issues are public. Please leave out all files, screenshots, names, cell contents and private details.

- Did you run the script on a pair you distribute? How many tabs matched?
- Did a flag help you fix something or rule out a concern? A short description is enough.
- Would you pay **€19 once** to check multiple pairs and remember intentional exceptions? Yes, no and unsure are all useful answers.

This is a research question. No paid version or order is available.
