# Excel answers, by hand

Desktop Excel is the reference. A person does the Excel work. No script starts or controls Excel.

**Not yet tried in Excel.** The files are made and read by code that has only been tested without Excel. Do `fix-E1` first and run its check. If a step does not behave as written, stop and report it.

Time: not measured. There are 12 files, and the steps are the same in each.

## 1. Prepare the files

In the project folder:

```
npm run excel -- pack
```

This creates 12 files in `out/excel/`. Git ignores them. For each file it prints the range to select:

| Files | Cases | Range to select on `Run` |
|---|---|---|
| `kept.xlsx`, `recommended.xlsx` | 1,000 | `A3:AF1003` |
| `fix-E1.xlsx` to `fix-E10.xlsx` | 100 | `A3:AF103` |

If the printed range differs from this table, use the printed one. Running `pack` again never overwrites a file that exists.

## 2. For each file

1. Open it in desktop Excel. If Excel offers to repair it, stop and report that.
2. On the `Run` sheet, change `A1` to `2` and look at the `Quote` sheet: the inputs should change. Set `A1` back to `1`.
3. On `Run`, click the Name Box (left of the formula bar), type the range from the table and press Enter.
4. Ribbon: **Data > What-If Analysis > Data Table**.
5. Leave **Row input cell** empty. In **Column input cell** type `$A$1`. Click OK.
6. Press **F9** and wait until the status bar stops showing "Calculating".
7. Spot check: the values in row 4 (case 1) should equal row 3.
8. In the Name Box, type the range again but start at `A4` (`A4:AF1003` or `A4:AF103`). Press **Ctrl+C**.
9. Go to the `Results` sheet, click `A2`, then **Home > Paste > Paste Values** (or Ctrl+Alt+V, Values, OK).
10. Go back to `Run`. In the Name Box, type the same range but start at `B4` (`B4:AF1003` or `B4:AF103`). Press **Delete**. This removes the data table.
11. Press **Ctrl+S**. Keep the same name and the `.xlsx` format. Close the file.

Change nothing else. Do not type or correct any value. If a cell shows an error such as `#N/A`, leave it: it is part of the answer.

## 3. Check one file

```
npm run excel -- check fix-E1
```

It confirms the workbook and cases are unchanged and every answer is present. It writes nothing.

## 4. Import all 12

Find the version in Excel under **File > Account > About Excel**, then:

```
npm run excel -- import "Microsoft 365 version and build here"
npm run score
```

The import checks every file before writing anything. It writes `data/dev/expected/answers.json`, `answers-fixed.json`, `single-fixes.json` and `data/dev/manifest.json`.

Only these values are copied. The Excel files stay in `out/excel/`, which is never committed, because Excel stores your account name inside files it saves.

## What the checks cannot prove

The import cannot tell who calculated a value. It relies on step 9 using values copied from Excel's own data table.
