# Open the Power BI dashboard

You need Windows and the latest free Power BI Desktop (from the Microsoft Store).

1. Extract the ZIP so that the project is at `C:\olist-ecommerce-analysis\`. Keep the path short. When you open that folder you should see `data` and `powerbi` straight away, not a second `olist-ecommerce-analysis` folder.
2. Check that `C:\olist-ecommerce-analysis\data\processed\` contains 6 CSV files.
3. Double-click `C:\olist-ecommerce-analysis\powerbi\Olist.pbip`.
4. The charts are empty at first. Click **Home > Refresh**.
5. If Power BI asks about access to the files, choose your Windows account. If it asks about privacy levels, choose **Organizational**.
6. To get one single file, use **File > Save as** and choose **.pbix**.

**Project in another folder?** Go to **Home > Transform data > Edit parameters**, change `ProjectFolder` (it must end with `\`), then apply and refresh.

**Power BI says it cannot open the project?** Update Power BI Desktop. In older versions, open **File > Options and settings > Options > Preview features**, turn on the options for Power BI Project (.pbip) and the enhanced report format (PBIR), and restart.

## Check these numbers after the refresh (no slicers selected)

| Page | Card | Expected |
|---|---|---|
| Sales | Revenue | R$ 13.22M |
| Sales | Delivered orders | 96,478 |
| Sales | Average order value | R$ 137.04 |
| Sales | Growth, Jan-Aug 2018 vs 2017 | 141.1% |
| Delivery | Late deliveries | 6.8% |
| Delivery | Average review score | 4.16 |
| Delivery | Bad reviews | 12.8% |
| Delivery | Bad reviews from late orders | 32.5% |
| Customers | Customers | 93,358 |
| Customers | Repeat customer rate | 3.0% |

## What was checked without Power BI Desktop

- The data model loads in Microsoft's Tabular Object Model library without errors.
- All report files match Microsoft's published JSON schemas.
- Every field used by a measure or chart exists, and no visuals overlap.
- The files Power BI loads give the same totals as SQL, Python and Excel.

**Not checked:** running the DAX measures and drawing the visuals. That needs Power BI Desktop.
