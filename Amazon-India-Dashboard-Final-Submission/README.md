# Amazon India Management Dashboard (Sapphire IQ) — MS Excel Project

An executive, non-technical management dashboard built in **Microsoft Excel** for **Manoj** to present to his manager, **Ravi**, analyzing **10,000 Amazon India orders** from **January 1, 2024 to August 30, 2026**.

---

## Repository Contents

```text
amazon-india-dashboard/
├── Amazon_India_Management_Dashboard.xlsx   # Complete MS Excel workbook (KPIs, dynamic formulas & 7 charts)
├── README.md                                # Executive summary, tables, insights & Excel formula guide
├── index.html                               # Standalone web dashboard preview (GitHub Pages ready)
├── assets/
│   ├── excel_dashboard_visual_preview.png   # High-resolution visual preview of the Excel Dashboard
│   └── excel_formula_blueprint_guide.png    # Step-by-step MS Excel formula & build blueprint
└── data/
    └── Amazon Sales Data India.xlsx         # Original source dataset (10,000 orders)
```

---

## MS Excel Dashboard Visual Preview

![MS Excel Dashboard Visual Preview](assets/excel_dashboard_visual_preview.png)

---

## MS Excel Formula & Build Blueprint (No Code Required)

![MS Excel Formula Blueprint](assets/excel_formula_blueprint_guide.png)

### Workbook Tabs Included in `Amazon_India_Management_Dashboard.xlsx`
1. **`Dashboard`**: Executive overview featuring 8 formula-driven KPI cards, management takeaways for Ravi, and 7 embedded Excel charts.
2. **`1_Sales_Trends`**: 32-month sales, profit, order volume, units sold, and profit margin % table (`Jan 2024 – Aug 2026`) with conditional formatting.
3. **`2_Category_Products`**: Category-wise revenue, profit, share %, and margin % summary alongside the Top 10 Products ranked by total sales.
4. **`3_Order_Status_Loss`**: Overall order status breakdown (`Delivered`, `Shipped`, `Cancelled`, `Returned`) plus category-wise return/cancellation rates and gross sales impact.
5. **`4_Payment_Fulfill_State`**: Revenue, profit, share %, and margin % tables across all 5 payment methods, 3 fulfillment channels, and 10 Indian states.
6. **`Formula_Guide`**: Complete documentation of every Excel formula and cell range used in the workbook.
7. **`Raw_Data`**: All 10,000 source order records formatted with filters, frozen headers, and a `Year_Month` helper column (`=TEXT(B2, "yyyy-mm")`).

---

## 1) Overall Sales & Profit Performance

| KPI Metric | Value | Excel Formula Used |
| :--- | ---: | :--- |
| **Total Sales (INR)** | ₹15,57,89,893.89 (~₹15.58 Cr) | `=SUM(Raw_Data!H2:H10001)` |
| **Total Profit (INR)** | ₹3,31,67,008.49 (~₹3.32 Cr) | `=SUM(Raw_Data!I2:I10001)` |
| **Total Orders** | 10,000 | `=COUNTA(Raw_Data!A2:A10001)` |
| **Total Units Sold** | 24,926 | `=SUM(Raw_Data!E2:E10001)` |
| **Average Order Value (AOV)** | ₹15,578.99 | `=Total_Sales / Total_Orders` |
| **Overall Profit Margin %** | 21.29% | `=Total_Profit / Total_Sales` |

* **Key Takeaway:** Monthly sales reached an all-time peak in **July 2026** (`₹64.44 Lakh` across `374` orders), while profit margins held steady between **19.11% and 23.43%** across all 32 months.

---

## 2) Category & Product Performance

### Category-wise Performance
| Category | Orders | Units Sold | Total Sales (₹) | Sales Share % | Total Profit (₹) | Profit Margin % |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| **Electronics & Mobiles** | 3,045 | 7,579 | 12,35,69,473.17 | 79.32% | 2,63,10,257.24 | 21.29% |
| **Home & Kitchen** | 1,888 | 4,684 | 1,79,73,218.93 | 11.54% | 38,37,268.36 | 21.35% |
| **Apparel & Fashion** | 2,580 | 6,452 | 98,31,024.75 | 6.31% | 20,85,354.00 | 21.21% |
| **Beauty & Personal Care** | 1,499 | 3,734 | 28,89,178.41 | 1.85% | 6,04,390.41 | 20.92% |
| **Pantry & Groceries** | 988 | 2,477 | 15,26,964.43 | 0.98% | 3,29,738.48 | 21.59% |

### Top 10 Products by Sales
| Rank | Product | Category | Orders | Units Sold | Total Sales (₹) | Total Profit (₹) |
| :---: | :--- | :--- | ---: | ---: | ---: | ---: |
| 1 | **Laptop Backpack** | Electronics & Mobiles | 652 | 1,641 | 2,65,29,187.41 | 56,28,644.03 |
| 2 | **Power Bank 20000mAh** | Electronics & Mobiles | 634 | 1,573 | 2,55,48,449.07 | 54,96,680.51 |
| 3 | **5G Smartphone** | Electronics & Mobiles | 596 | 1,478 | 2,43,30,766.23 | 51,09,132.92 |
| 4 | **Wireless Earbuds** | Electronics & Mobiles | 603 | 1,475 | 2,38,48,640.89 | 52,04,191.90 |
| 5 | **Smartwatch** | Electronics & Mobiles | 560 | 1,412 | 2,33,12,463.47 | 48,71,607.88 |
| 6 | **Stainless Steel Dinner Set** | Home & Kitchen | 390 | 953 | 38,65,114.25 | 8,19,333.80 |
| 7 | **Cotton Bedsheet Double** | Home & Kitchen | 401 | 998 | 37,89,133.82 | 8,43,105.06 |
| 8 | **Water Purifier** | Home & Kitchen | 400 | 992 | 37,85,924.80 | 7,94,225.82 |
| 9 | **Induction Cooktop** | Home & Kitchen | 361 | 907 | 35,10,999.56 | 7,61,204.61 |
| 10 | **Mixer Grinder 750W** | Home & Kitchen | 336 | 834 | 30,22,046.50 | 6,19,399.07 |

---

## 3) Order Status & Revenue Loss

* **Delivered Orders:** 8,147 (**81.47%** | ₹12,58,94,209.10)
* **Shipped Orders:** 868 (**8.68%** | ₹1,42,46,942.85)
* **Returned Orders:** 485 (**Return Rate: 4.85%** | ₹79,60,582.75 gross order value)
* **Cancelled Orders:** 500 (**Cancellation Rate: 5.00%** | ₹76,88,159.19 gross order value)

| Category | Total Orders | Delivered | Shipped | Returned | Return Rate % | Cancelled | Cancel Rate % | Returned Sales (₹) | Cancelled Sales (₹) |
| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| **Electronics & Mobiles** | 3,045 | 2,465 | 280 | 164 | 5.39% | 136 | 4.47% | 64,35,800.41 | 59,88,042.39 |
| **Apparel & Fashion** | 2,580 | 2,101 | 221 | 110 | 4.26% | 148 | 5.74% | 4,24,497.05 | 5,93,079.47 |
| **Home & Kitchen** | 1,888 | 1,554 | 153 | 90 | 4.77% | 91 | 4.82% | 8,82,559.25 | 8,92,207.01 |
| **Beauty & Personal Care** | 1,499 | 1,214 | 126 | 75 | 5.00% | 84 | 5.60% | 1,45,172.48 | 1,52,645.93 |
| **Pantry & Groceries** | 988 | 813 | 88 | 46 | 4.66% | 41 | 4.15% | 72,554.26 | 62,184.39 |

---

## 4) Payment, Fulfillment & Geographic Performance

### Payment & Fulfillment Channels
| Channel / Method | Orders | Total Sales (₹) | Sales Share % | Total Profit (₹) | Profit Margin % |
| :--- | ---: | ---: | ---: | ---: | ---: |
| **Payment: UPI** | 4,972 | 7,85,15,436.26 | 50.40% | 1,66,53,494.14 | 21.21% |
| **Payment: Credit/Debit Card** | 2,074 | 3,10,69,230.90 | 19.94% | 65,25,646.17 | 21.00% |
| **Payment: Cash on Delivery (COD)** | 1,458 | 2,31,01,583.64 | 14.83% | 50,08,107.37 | 21.68% |
| **Payment: Net Banking** | 1,024 | 1,54,19,486.46 | 9.90% | 32,92,296.82 | 21.35% |
| **Payment: Amazon Pay Later** | 472 | 76,84,156.63 | 4.93% | 16,87,463.99 | 21.96% |
| **Fulfillment: Amazon (FBA)** | 7,054 | 10,75,28,296.76 | 69.02% | 2,28,82,414.52 | 21.28% |
| **Fulfillment: Seller Flex** | 1,966 | 3,11,98,392.46 | 20.03% | 68,15,054.52 | 21.84% |
| **Fulfillment: Merchant (FBM)** | 980 | 1,70,63,210.47 | 10.95% | 34,69,539.45 | 20.33% |

### State-wise Performance (All 10 States)
| State | Orders | Total Sales (₹) | Sales Share % | Total Profit (₹) | Profit Margin % |
| :--- | ---: | ---: | ---: | ---: | ---: |
| **Maharashtra** | 1,840 | 2,95,54,237.21 | 18.97% | 63,01,731.56 | 21.32% |
| **Karnataka** | 1,515 | 2,44,15,704.16 | 15.67% | 52,73,235.35 | 21.60% |
| **Delhi** | 1,444 | 2,23,61,687.04 | 14.35% | 46,99,095.38 | 21.01% |
| **Tamil Nadu** | 1,109 | 1,78,89,855.25 | 11.48% | 38,56,864.11 | 21.56% |
| **Uttar Pradesh** | 991 | 1,41,40,675.36 | 9.08% | 29,78,266.81 | 21.06% |
| **Telangana** | 906 | 1,39,61,458.53 | 8.96% | 29,44,127.16 | 21.09% |
| **West Bengal** | 665 | 1,08,64,550.51 | 6.97% | 23,44,788.08 | 21.58% |
| **Gujarat** | 591 | 93,69,304.18 | 6.01% | 20,08,021.80 | 21.43% |
| **Rajasthan** | 456 | 66,20,697.25 | 4.25% | 13,83,028.68 | 20.89% |
| **Kerala** | 483 | 66,11,724.40 | 4.24% | 13,77,849.56 | 20.84% |
