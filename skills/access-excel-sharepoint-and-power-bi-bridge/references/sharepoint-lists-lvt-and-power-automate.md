# SharePoint Lists 5,000 LVT, Indexing, OData & Power Automate

## SharePoint Lists Scale Limits (Verified Official Specs)
| Limit | Value | Architectural Rule |
| :--- | :--- | :--- |
| Max list storage | **`30,000,000` items** | Storage limit ≠ query limit! |
| **List View Threshold (LVT)** | **`5,000` items** | **Index** every filtered/sorted column (`<= 20` indexes/list) |
| Power Automate `Get items` default | **`100` rows** | Enable **Pagination** (`Threshold <= 5,000–100,000`) + `Filter Query`! |
| Access linked SharePoint list | Slow past `5K` | Sync summary views only; move heavy SQL to **Azure SQL / Dataverse** |

## Top Verified Video References
- [Microsoft SharePoint Tutorial for Beginners (Step-by-Step Guide)](https://www.youtube.com/watch?v=Ue5jIxtuJNg) — *Kevin Stratvert* (`1,038,038` views, `EN`, `19` ch)
- [Microsoft Power Automate - Add data to Excel, get data from Excel, C](https://www.youtube.com/watch?v=kbYGFIo0WGc) — *Anders Jensen* (`679,353` views, `EN`, `10` ch)
- [Microsoft Entra ID Beginner's Tutorial (Azure Active Directory)](https://www.youtube.com/watch?v=0qZzcK1mHwA) — *Microsoft Mechanics* (`508,342` views, `EN`, `10` ch)
- [Connect Power BI to SharePoint List, SharePoint Folder, SharePoint E](https://www.youtube.com/watch?v=XuLnSYjmsJo) — *Avi Singh - PowerBIPro* (`444,568` views, `EN`, `4` ch)
