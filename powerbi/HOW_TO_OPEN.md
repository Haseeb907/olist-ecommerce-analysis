# Open the Power BI dashboard

## Easiest way: one file

1. Double-click `Olist_Dashboard.pbit`. The data is already inside, so it needs no folder path, CSV files or preview setting.
2. Wait while the data loads. If a yellow bar appears, click **Apply changes** or **Refresh now**.
3. Use **File > Save as** and save it as `Olist_Dashboard.pbix`. Use that file from then on.

`Olist_Dashboard.pbit` is not stored in Git, because it contains row-level data. Rebuild it with `python/06_build_single_file.py`.

To stop charts from moving while you edit, turn on **View > Lock objects**. People who view the published report cannot move anything.

In Power BI Desktop, hold **Ctrl** while you click a menu button. After publishing, a normal click works.

## Other way: the project files (PBIP)

Use this to see the report as text files in Git. It needs the preview feature described below.

You need Windows and the latest free Power BI Desktop (from the Microsoft Store).

1. Extract the ZIP so that the project is at `C:\olist-ecommerce-analysis\`. Keep the path short. When you open that folder you should see `data` and `powerbi` straight away, not a second `olist-ecommerce-analysis` folder.
2. Check that `C:\olist-ecommerce-analysis\data\processed\` contains 6 CSV files.
3. Double-click `C:\olist-ecommerce-analysis\powerbi\Olist.pbip`.
4. The charts are empty at first. Click **Home > Refresh**.
5. If Power BI asks about access to the files, choose your Windows account. If it asks about privacy levels, choose **Organizational**.
6. To get one single file, use **File > Save as** and choose **.pbix**.

**Project in another folder?** Go to **Home > Transform data > Edit parameters**, change `ProjectFolder` (it must end with `\`), then apply and refresh.

**Power BI says it cannot open the project?** Update Power BI Desktop. In older versions, open **File > Options and settings > Options > Preview features**, turn on the options for Power BI Project (.pbip) and the enhanced report format (PBIR), and restart.

## Check these numbers after loading (no slicers selected)

| Page | Card | Expected |
|---|---|---|
| Sales | Revenue | R$ 13.22M |
| Sales | Delivered orders | 96,478 |
| Sales | Average order value | R$ 137.04 |
| Sales | Text under Revenue | +141% vs Jan-Aug 2017 |
| Delivery | Late deliveries | 6.8% |
| Delivery | Average review score | 4.16 |
| Delivery | Bad reviews | 12.8% |
| Delivery | Late share of bad reviews | 32.5% |
| Customers | Customers | 93,358 |
| Customers | Repeat customer rate | 3.0% |

## What was checked without Power BI Desktop

- The data model loads in Microsoft's Tabular Object Model library without errors.
- All report files match Microsoft's published JSON schemas.
- Every field used by a measure or chart exists, and no visuals overlap.
- The files Power BI loads give the same totals as SQL, Python and Excel.

- The single file was unpacked and its data gives the same totals too.

**Not checked:** running the DAX measures and drawing the visuals. That needs Power BI Desktop.
