# TTP Sales Analytics
### *Evaluating Outlet Sales, Product Mix, Transaction Patterns, Payment Collection, Discounts, and Refunds with Microsoft Excel*

![Domain](https://img.shields.io/badge/Domain-Food%20%26%20Beverage-blue?style=for-the-badge)
![Tools](https://img.shields.io/badge/Stack-Excel%20%7C%20Power%20Query%20%7C%20Power%20Pivot-success?style=for-the-badge&logo=microsoft-excel)
![Dataset](https://img.shields.io/badge/Data-940%20POS%20Events-orange?style=for-the-badge)
![Report Period](https://img.shields.io/badge/Report%20Period-01--26%20Nov%202026-informational?style=for-the-badge)

---

## Executive Summary

This **README.md** presents the analytical outcomes and end-to-end documentation for the **TTP Sales Analytics** project. The project evaluates **940 POS event records** from the `TTP52 - Fresh Market Green Lake City` outlet for the reporting period **1–26 November 2026**. It examines executive sales performance, product mix by net quantity, time and transaction patterns, payment-method contribution, discount utilization, refund activity, and the data-quality conditions that affect the reliability of business decisions.

The source contains **933 Payment events** and **7 Refund events**, representing **933 distinct receipts**. Across Payment events, gross sales total **Rp18,322,000**, discounts total **Rp341,000**, and net sales before refunds amount to **Rp17,981,000**. After accounting for **Rp318,000** in refunds, net sales and net collections amount to **Rp17,663,000**. The average payment value is **Rp19,272.24** across 933 payment transactions.

Product analysis is conducted at the item-detail grain rather than the receipt grain. The POS `Items` field is split into **1,237 item segments** and mapped against a master catalogue containing **50 SKUs across 8 categories**. The baseline contains **1,585 mapped gross units** and **1 unknown unit**. After excluding **36 units** associated with seven fully refunded receipts from net quantity (while retaining the item-detail records), mapped net quantity is **1,549 units**, across **33 active mapped SKUs**. The **Teh** category contributes the largest mapped net quantity, with **959 units (61.91%)**.

The project follows an **Excel-only end-to-end** approach for this stage: source preservation, Excel Tables, Power Query ingestion and transformation, data-quality profiling, transaction and item-detail cleaning, a two-fact Star Schema, Excel Data Model / Power Pivot, DAX measures, five PivotTable analysis domains, an interactive Excel dashboard, and evidence-based business insights. SQL and Power BI are not part of this Excel deliverable; Power BI may be used as a subsequent reporting layer.

The analysis explicitly respects the limits of the available evidence. The transaction export does not contain actual selling prices by item or item-level discount allocation, so the project does not claim actual revenue or profitability by SKU. It also contains no cost of goods sold, and customer, customer-phone, and served-by fields are blank. In addition, **462 date cells are stored as Excel date/serial values whose displayed pattern requires confirmation with the POS source**. The tutorial provides a transparent, parameter-controlled correction assumption to align the values with the named reporting period, but date-based conclusions remain provisional until the source is verified.

```
          940 POS Events  |  933 Payment Events  |  7 Refund Events
          933 Distinct Receipts  |  50 Master SKUs  |  8 Product Categories

          Gross Sales: Rp18,322,000
          Net Sales After Refunds: Rp17,663,000
          Mapped Net Product Quantity: 1,549 Units
          Report Period: 1–26 November 2026
```

---

## Business Problems & Evidence

This project is designed to address five business questions: How did the outlet perform financially during the reporting period? Which products and categories contributed the highest unit volume? When did payment activity peak? Which payment methods represented the largest transaction and collection shares? And how material were discounts and refunds in the recorded sales activity?

| Priority | Business Problem | Key Evidence & Data Point | Business Impact / Analytical Implication |
| :---: | :--- | :--- | :--- |
| **P1** | **Executive Sales Performance & Net Collection** | • **933 Payment transactions** generated **Rp18,322,000** in gross sales.<br>• Discounts totalled **Rp341,000**, leaving **Rp17,981,000** in net sales before refunds.<br>• **Rp318,000** in refunds resulted in **Rp17,663,000** in net sales after refunds and net collections. | **HIGH** — Establishes the outlet's recorded sales and collection baseline. Net sales after refunds should be reconciled with POS and payment-provider settlement data before being treated as final cash received. |
| **P2** | **Product Mix & Menu Performance** | • **1,549 mapped net units** were sold after full-refund adjustments.<br>• Teh contributed **959 units (61.91%)**, followed by Kopi at **400 units (25.82%)**.<br>• `TEH-002` was the top SKU with **220 net units**. | **HIGH** — Indicates that tea-based products dominate the mapped unit mix in this snapshot. Inventory, preparation, and menu-placement decisions should be reviewed alongside a longer reporting period and stock data. Product revenue and margin cannot be inferred from catalogue prices. |
| **P3** | **Time & Transaction Activity** | • The busiest observed hour was **08:00–08:59**, with **151 Payment transactions**.<br>• 09:00 and 12:00 each recorded **135 Payment transactions**.<br>• Recorded transaction times ranged approximately from **06:37:17 to 19:39:32**. | **MEDIUM-HIGH** — The hourly distribution can inform preparation and staffing reviews. Daily and weekday comparisons require the date-serial assumption to be confirmed; the current sample also covers only one outlet and 26 reporting days. |
| **P4** | **Payment Method & Collection Mix** | • OVO accounted for **634 of 933 Payment transactions (67.95%)** and **Rp12,826,000** in Payment net sales (approximately **71.33%**).<br>• Cash recorded **272 transactions** and **Rp3,744,000**.<br>• The remaining methods were GrabFood, GoFood, GoPay, and LinkAja. | **HIGH** — OVO is the dominant payment method in the recorded outlet snapshot. Settlement reconciliation, fees, and payout timing require provider-level statements; POS payment values alone do not establish net settlement after fees. |
| **P5** | **Discount Utilization & Refund Activity** | • **34 Payment receipts** included discounts, totalling **Rp341,000** or **1.86%** of gross sales.<br>• **7 Refund events** totalled **Rp318,000**, equivalent to **1.74%** of gross sales.<br>• Refund reasons were 5 `Cancelled Order`, 1 `Wrong Input`, and 1 `Accidental Charge`. | **MEDIUM-HIGH** — Refund reasons provide an initial operational review queue, but the case count is small and does not establish root causes. Promotion codes, discount purpose, and operational notes would be needed for deeper campaign and process analysis. |

---

## Dataset & Grain Architecture

- **Transaction Source:** `Report Transaction - 01-11-2026 - 26-11-2026 - TTP GLC.xlsx`, worksheet `Report Transaction - 01-11-2026`.
- **Transaction Rows:** 940 POS events across 21 business columns, from `Outlet` through `Reason of Refund`.
- **Product Master Source:** `Price List.xlsx`, worksheet `Master Price List`.
- **Product Master Records:** 50 unique SKUs across 8 product categories and 12 business columns. The business headers are on row 2; the SKU records occupy rows 3–52.
- **Report Outlet:** `TTP52 - Fresh Market Green Lake City` (one outlet in the supplied sample).
- **Report Period:** 1–26 November 2026, as stated in the transaction export filename.
- **Transaction Events:** 933 Payment events and 7 Refund events.
- **Distinct Receipts:** 933. Seven receipt numbers appear in both a Payment event and a Refund event; these are related events, not exact duplicate records.
- **Product Detail:** 1,237 parsed item segments from Payment rows, with gross quantity of 1,586 units.
- **Product Mapping:** 37 POS descriptors are mapped through the alias table; one descriptor, `Kopi-O (Opening)`, remains assigned to `SKU-UNKNOWN` pending confirmation.
- **Date Parsing:** 478 date values are stored as text and 462 as Excel date/serial values. The proposed correction is based on a pattern in the supplied export and must be confirmed against POS records before official date-based reporting.

### Dataset Grain

The project deliberately uses **two fact tables with different grains**. They must not be merged into one flat analytical table or related directly to each other.

1. **`FACT_TRANSAKSI`: one row = one POS event identified by `ID_Event`.** The 940 records include 933 Payment events and 7 Refund events. `No_Receipt` is not unique at this grain because a receipt may have a separate Payment and Refund event.
2. **`FACT_PENJUALAN_ITEM`: one row = one parsed item segment identified by `ID_Detail_Item`.** The 1,237 rows are created by splitting the `Items` field from Payment events. Quantity suffixes such as `x N` are parsed into `Qty_Bruto`. Item rows associated with a full-refund receipt are retained, but their `Qty_Net` is set to zero.

This distinction prevents transaction-level monetary values from being repeated across multiple item rows. Financial measures are calculated from `FACT_TRANSAKSI`; product-mix measures are calculated from `FACT_PENJUALAN_ITEM`.

### Important Source Interpretation

- `Event Type` identifies a financial event: `Payment` or `Refund`. Refund rows must remain in the transaction fact.
- `Receipt Number` is a receipt identifier, not a unique event key. Seven receipts appear twice because they have a payment event and a refund event.
- `Net Sales` and `Total Collected` are positive for Payment and negative for Refund in the supplied extract. `Total Amount` matches `Total Collected` in this snapshot; these fields must not be added together as separate revenue components.
- `Gross Sales`, `Discounts`, and `Refunds` are evaluated under their appropriate event filters. `Net Sales After Refund` is Payment net sales less the positive refund value.
- `Penerimaan Bersih` is calculated as the sum of `Total_Diterima` across all events because refund events already carry negative values. Refunds must not be deducted a second time.
- The price list is a **catalogue reference**, not evidence of the realized selling price of each item on each receipt. It must not be used to fabricate actual SKU revenue or profit.
- The current export contains one outlet and one cashier label. It does not support meaningful outlet or cashier comparisons.
- The source does not provide customer records, a reliable customer identifier, item-level transaction prices, item-level discount allocation, or cost of goods sold.
- The date correction is an explicit business assumption, not a verified POS fact. Preserve `Tanggal_Raw`, retain a correction flag, and confirm the pattern before publishing date-based results.

### Transaction Column Dictionary

| Source Column | Working Field (Indonesian) | Business Meaning | Analytical Usage |
| :--- | :--- | :--- | :--- |
| `Outlet` | `Nama_Outlet` | Outlet associated with the POS event. | Outlet context; only one outlet is present in the supplied sample. |
| `Date` | `Tanggal_Raw` | Original transaction date as exported. | Preserve before parsing or applying a correction rule. |
| `Time` | `Waktu_Raw` | Original transaction time; stored as an Excel time fraction in the source. | Safe parsing and hourly analysis. |
| `Gross Sales` | `Penjualan_Bruto` | Gross sales amount on Payment events. | Gross sales KPI; aggregate Payment events only. |
| `Discounts` | `Diskon` | Discount value recorded on Payment events. | Discount amount, discounted receipts, and discount rate. |
| `Refunds` | `Refund` | Refund amount recorded on Refund events. | Refund value; aggregate Refund events only. |
| `Net Sales` | `Penjualan_Bersih` | Net event value; Refund events are negative. | Payment net sales and transaction-level reconciliation. |
| `Gratuity` | `Tip` | Gratuity amount. | Quality check; all values are zero in this extract. |
| `Tax` | `Pajak` | Tax amount. | Quality check; all values are zero in this extract. |
| `Total Collected` | `Total_Diterima` | Event collection amount, including negative Refund events. | Net collection across all events. |
| `Total Amount` | `Total_Transaksi` | Total event amount; matches `Total Collected` in this snapshot. | Reconciliation only; do not add to `Total_Diterima`. |
| `Other Note (Optional)` | `Catatan` | Optional operational note. | Retained for source traceability; blank in all 940 events. |
| `Receipt Number` | `No_Receipt` | POS receipt identifier. | Distinct Payment receipt count; repeats across Payment and Refund events. |
| `Collected By` | `Kasir` | Cashier label recorded by the POS. | Descriptive audit field; only one value is present. |
| `Served By` | `Pelayan` | Staff member who served the order. | Not analyzable in this extract; blank in all 940 events. |
| `Customer` | `Pelanggan` | Customer label or name. | Not suitable for customer analysis; blank in all 940 events. |
| `Customer Phone` | `No_Telepon` | Customer phone number. | Blank in this extract; treat as personal data if populated in future exports. |
| `Items` | `Daftar_Item` | Comma-separated item descriptors, sometimes with quantity suffixes. | Split into item-detail rows and map descriptors to SKU. |
| `Payment Method` | `Metode_Pembayaran` | POS payment-method label. | Normalize to six payment categories and compare transaction/payment values. |
| `Event Type` | `Tipe_Event` | POS financial event type: Payment or Refund. | Controls financial aggregation and refund handling. |
| `Reason of Refund` | `Alasan_Refund` | Reason recorded for refund events. | Refund-reason breakdown; non-refund rows are assigned `Tidak Berlaku`. |

### Derived Analytical Fields

| Derived Field | Definition | Usage |
| :--- | :--- | :--- |
| `ID_Event` | Index from 1 for each source event row. | Unique technical event key; not a receipt number. |
| `Tipe_Event_Clean` | Standardized event labels: `Pembayaran` or `Refund`. | Event filtering in measures and PivotTables. |
| `Metode_Pembayaran_Clean` | Standardized labels: `Tunai`, `OVO`, `GoPay`, `GrabFood`, `GoFood`, and `LinkAja`. | Payment-method dimension. |
| `Alasan_Refund_Clean` | Standardized refund reasons; non-refund events mapped to `Tidak Berlaku`. | Refund-reason dimension. |
| `Tanggal_Parsed_Raw` | Parsed interpretation of the original date value before the proposed correction. | Audit and review of mixed-type source dates. |
| `Tanggal_Transaksi` | Final typed date, subject to the controlled serial-date correction parameter. | Date dimension and time-based reporting. |
| `Flag_Tanggal_Dikoreksi` | 1 when the configured serial-date correction rule is applied. | Makes the date assumption visible and auditable. |
| `Waktu_Transaksi` | Time value safely parsed from time, number, or text. | Hour extraction and time-of-day analysis. |
| `Jam_Key` | `Time.Hour([Waktu_Transaksi])`, from 0 to 23. | Relationship to `DIM_JAM`. |
| `Kelompok_Waktu` | Pagi, Siang, Sore, or Malam according to the project rule. | Time-of-day comparison. |
| `Selisih_Rekonsiliasi` | `Penjualan_Bersih - (Penjualan_Bruto - Diskon - Refund)`. | Event-level financial reconciliation. |
| `Flag_Rekonsiliasi` | 0 when the reconciliation difference is zero; otherwise 1. | Financial data-quality control. |
| `ID_Detail_Item` | Unique technical index for each parsed item segment. | Item-detail grain identifier. |
| `Qty_Bruto` | Parsed quantity suffix; defaults to 1 when no quantity suffix exists. | Gross item quantity before full-refund adjustment. |
| `Item_Descriptor` | Normalized item text after removing POS code and quantity suffix. | Alias lookup to the product master. |
| `SKU_ID_FINAL` | Matched SKU ID or `SKU-UNKNOWN` when no alias exists. | Product dimension key and mapping control. |
| `Flag_Refund_Penuh` | 1 when the item receipt is present in the full-refund receipt lookup. | Identifies item quantities associated with refunded receipts. |
| `Qty_Net` | 0 for item segments on fully refunded receipts; otherwise `Qty_Bruto`. | Net product-unit analysis. |

---

## Data Quality Assessment & Treatment

Data-quality assessment is performed before cleaning. The objective is to document the issues present in the supplied POS export, define explicit treatment rules, and preserve enough raw information to audit each transformation. The project does not remove records merely because receipt numbers repeat or optional fields are blank.

| Data Quality Finding | Observed Result | Treatment / Business Rule |
| :--- | :---: | :--- |
| Transaction records | 940 rows; 21 columns | Retain all event rows throughout RAW, STAGING, CLEAN, and `FACT_TRANSAKSI`. |
| Event distribution | 933 Payment; 7 Refund | Keep both event types; filter by event only inside the relevant measure. |
| Receipt identifiers | 933 distinct receipts; 7 receipts appear twice | Treat repeated receipts as linked Payment / Refund events, not duplicate rows. |
| Exact full-row duplicates | 0 groups | No exact duplicate group based on all 21 source columns. |
| Date representation | 478 text values; 462 Excel date/serial values | Preserve `Tanggal_Raw`, create a parsed field and a correction flag; verify the proposed correction with the POS system. |
| Date pattern | The 462 serial/date-typed values display as the 11th day across different months in 2026 | The tutorial proposes mapping the month component to the day in November, within the original 940-event baseline only. This is an assumption pending POS confirmation. |
| Time representation | 940 numeric time fractions | Convert safely to `Time`; derive `Jam_Key` using `Time.Hour`. |
| Optional / customer / staff fields | `Other Note`, `Served By`, `Customer`, and `Customer Phone` are blank in all 940 events | Document as unavailable; do not create customer-retention or staff-performance claims. |
| Outlet / cashier coverage | One outlet value and one cashier label | No meaningful outlet or cashier comparison can be performed. |
| Payment methods | 6 categories across Payment events | Normalize spelling/casing to the six controlled labels. |
| Refund reasons | 5 Cancelled Order; 1 Wrong Input; 1 Accidental Charge | Standardize labels and report counts; treat the small sample as an initial review signal. |
| Financial reconciliation | 0 reconciliation flags across 940 events | Confirm `Net Sales = Gross Sales - Discounts - Refunds` for each source event under the source's sign convention. |
| Tax / gratuity | Rp0 across all events | Record as observed values; do not infer that all outlet transactions are universally tax- or tip-free. |
| Product catalogue | 50 unique SKUs; 8 categories | Use `SKU ID` as the product master key. |
| Item detail | 1,237 segments; 1,586 gross units | Split item strings and parse `x N` quantity suffixes. |
| Product alias coverage | 37 normalized descriptors mapped; 1 descriptor unmapped | Map to the catalogue through `tblAliasItem`; retain `Kopi-O (Opening)` as `SKU-UNKNOWN` pending review. |
| Full refunds | 7 refund receipts; 36 item units removed | Set `Qty_Net = 0` for item segments belonging to fully refunded receipts. |
| Product quantity after mapping | 1,585 mapped gross units; 1,549 mapped net units; 1 unknown gross unit | Keep unknown quantity visible and separate from mapped product categories. |

### PII, Commercial Data & Privacy Handling

The supplied transaction extract has blank `Customer` and `Customer Phone` fields, but future POS exports may populate them. Treat customer names, phone numbers, and any other identifiable customer information as personal data. Do not publish raw transaction files, customer-level fields, or commercially sensitive price-list files in a public repository without explicit authorization. The analytical model should contain only fields required for the stated business questions.

---

## End-to-End Excel Analytics Workflow

All ingestion, transformation, modeling, measures, PivotTable analysis, and dashboard reporting in this stage are performed using **Microsoft Excel for Windows, Power Query, and the Excel Data Model / Power Pivot**. SQL is not used in this implementation, and Power BI is reserved as a possible subsequent reporting layer.

```mermaid
flowchart LR
    A[POS Transaction Export] --> B[RAW_Transaksi]
    C[Master Price List] --> D[RAW_Daftar_Harga]
    B --> E[STG_Transaksi]
    E --> F[STG_Detail_Item]
    D --> G[LKP_Alias_Item]
    F --> G
    E --> H[LKP_Receipt_Refund]
    G --> I[CLEAN_Detail_Item]
    H --> I
    E --> J[CLEAN_Transaksi]
    I --> K[FACT_PENJUALAN_ITEM]
    J --> L[FACT_TRANSAKSI]
    K --> M[Excel Data Model / Power Pivot]
    L --> M
    M --> N[DAX Measures]
    N --> O[Five PivotTable Domains]
    O --> P[Interactive Excel Dashboard]
    P --> Q[Business Insights & Next Analysis]
```

### 1. Source Preservation & RAW Layer

- Transaction source: `Report Transaction - 01-11-2026 - 26-11-2026 - TTP GLC.xlsx`, worksheet `Report Transaction - 01-11-2026`.
- Product master: `Price List.xlsx`, worksheet `Master Price List`. The business header starts on row 2; row 1 is a document title.
- Convert the transaction range to an Excel Table named `tblRawTransaction` and the product master range to `tblMasterPriceList`.
- Store the two source files in a stable project folder. Do not perform manual cleaning in either source file.
- Import the two Excel Tables through **Data → Get Data → From File → From Excel Workbook**.
- Maintain `RAW_Transaksi` and `RAW_Daftar_Harga` as minimally transformed audit views. RAW is not the direct source for PivotTables.

### 2. Power Query STAGING & Data Quality Engineering

- Create `STG_Transaksi` as a Reference of `RAW_Transaksi` and retain all 940 event rows.
- Rename source fields to the Indonesian working schema, without changing their business meaning.
- Add `ID_Event`; normalize event type, payment method, and refund reason.
- Safely parse date values and preserve the original raw field. Apply the configured serial-date correction only after the POS source confirms the pattern.
- Safely parse numeric Excel time fractions and derive `Jam_Key` and `Kelompok_Waktu`.
- Reconcile financial values at event level and create `Flag_Rekonsiliasi`.
- Create `STG_Detail_Item` from Payment events, split the comma-separated `Items` field into item segments, and parse quantity suffixes.
- Normalize item descriptors and map them to the 50-SKU catalogue through `LKP_Alias_Item`.
- Create `LKP_Receipt_Refund` to identify receipts with a full Refund event, then derive `Flag_Refund_Penuh` and `Qty_Net`.
- Use Reference queries for downstream layers so transformation lineage remains traceable.

#### Key Power Query M Logic

**A. Event and payment-method normalization**

```powerquery
Tipe_Event_Clean =
    if Text.Upper(Text.Trim(Text.From([Tipe_Event]))) = "PAYMENT" then "Pembayaran"
    else if Text.Upper(Text.Trim(Text.From([Tipe_Event]))) = "REFUND" then "Refund"
    else "Tidak Dikenal"

Metode_Pembayaran_Clean =
    let x = Text.Upper(Text.Trim(Text.From([Metode_Pembayaran])))
    in if x = "CASH" then "Tunai"
       else if x = "OVO" then "OVO"
       else if x = "GOPAY" then "GoPay"
       else if x = "GRABFOOD" then "GrabFood"
       else if x = "GOFOOD" then "GoFood"
       else if x = "LINKAJA" then "LinkAja"
       else Text.Proper(Text.Lower(x))
```

**B. Safe date parsing and controlled serial-date correction**

```powerquery
Tanggal_Parsed_Raw =
let
    v = [Tanggal_Raw],
    parsed =
        if Value.Is(v, type datetime) or Value.Is(v, type date) then Date.From(v)
        else if Value.Is(v, type number) then
            Date.AddDays(#date(1899, 12, 30), Number.RoundDown(Number.From(v)))
        else
            try Date.FromText(Text.Trim(Text.From(v)),
                [Format="dd-MM-yyyy", Culture="id-ID"]) otherwise null
in
    parsed

Tanggal_Transaksi =
let
    v = [Tanggal_Raw],
    d = [Tanggal_Parsed_Raw],
    isSerial = Value.Is(v, type number)
        or Value.Is(v, type date)
        or Value.Is(v, type datetime),
    applyFix = pApplySerialDateCorrection and isSerial and d <> null
        and [ID_Event] <= pCorrectionMaxEventID
        and Date.Year(d) = pReportYear and Date.Day(d) = 11
in
    if applyFix then #date(pReportYear, pReportMonth, Date.Month(d)) else d
```

The correction maps the month component of the observed serial pattern to a day in November 2026. It is enabled only when the business owner has confirmed the POS export behavior. `pCorrectionMaxEventID` limits the baseline rule to the original 940 events; new reporting periods must be profiled and validated rather than inheriting this assumption automatically.

**C. Safe time parsing and hour key**

```powerquery
Waktu_Transaksi =
let v = [Waktu_Raw]
in if v = null then null
   else if Value.Is(v, type time) then v
   else if Value.Is(v, type number) then Time.From(v)
   else try Time.FromText(Text.Trim(Text.From(v)), [Culture="id-ID"]) otherwise null

Jam_Key =
    if [Waktu_Transaksi] = null then null else Time.Hour([Waktu_Transaksi])
```

**D. Event-level financial reconciliation**

```powerquery
Selisih_Rekonsiliasi =
    [Penjualan_Bersih] - ([Penjualan_Bruto] - [Diskon] - [Refund])

Flag_Rekonsiliasi =
    if [Selisih_Rekonsiliasi] = 0 then 0 else 1
```

**E. Item quantity and descriptor normalization**

```powerquery
Qty_Bruto =
let
    raw = Text.Trim([Item_Raw]),
    parts = Text.Split(raw, " x "),
    lastPart = List.Last(parts),
    qty = try Int64.From(Number.FromText(lastPart, "en-US")) otherwise null
in
    if qty = null then 1 else qty

Item_Descriptor =
let
    raw = Text.Trim([Item_Raw]),
    parts = Text.Split(raw, " x "),
    qty = try Int64.From(Number.FromText(List.Last(parts), "en-US")) otherwise null,
    withoutQty = if qty = null then raw else Text.Combine(List.RemoveLastN(parts, 1), " x "),
    withoutCode = if Text.Contains(withoutQty, " - ")
        then Text.AfterDelimiter(withoutQty, " - ") else withoutQty,
    words = List.Select(Text.Split(Text.Trim(withoutCode), " "), each _ <> ""),
    normalized = Text.Combine(words, " ")
in
    normalized

SKU_ID_FINAL =
    if [SKU_ID] = null then "SKU-UNKNOWN" else [SKU_ID]
```

**F. Full-refund quantity treatment**

```powerquery
LKP_Receipt_Refund =
let
    Source = STG_Transaksi,
    RefundOnly = Table.SelectRows(Source, each [Tipe_Event_Clean] = "Refund"),
    KeepReceipt = Table.SelectColumns(RefundOnly, {"No_Receipt"}),
    UniqueReceipt = Table.Distinct(KeepReceipt)
in
    UniqueReceipt

Flag_Refund_Penuh =
    if Table.RowCount([LKP_Receipt_Refund]) > 0 then 1 else 0

Qty_Net =
    if [Flag_Refund_Penuh] = 1 then 0 else [Qty_Bruto]
```

### 3. CLEAN / Working Data

`CLEAN_Transaksi` and `CLEAN_Detail_Item` are created as References of their respective staging queries. `CLEAN_Transaksi` preserves the 940-event grain with validated numeric, date, time, and category fields. `CLEAN_Detail_Item` contains the 1,237 item segments, their parsed quantities, normalized descriptors, SKU mapping, and full-refund adjustments. All source events remain available for financial reconciliation; unresolved product descriptors remain visible under `SKU-UNKNOWN` rather than being forced into an unrelated SKU.

### 4. Excel Star Schema & Data Model

The analytical model contains **two fact tables and seven dimensions**. Four shared dimensions filter both fact tables; product, event, and refund-reason dimensions filter only the fact table to which they belong.

```mermaid
erDiagram
    DIM_TANGGAL ||--o{ FACT_TRANSAKSI : Date_Key
    DIM_TANGGAL ||--o{ FACT_PENJUALAN_ITEM : Date_Key
    DIM_JAM ||--o{ FACT_TRANSAKSI : Jam_Key
    DIM_JAM ||--o{ FACT_PENJUALAN_ITEM : Jam_Key
    DIM_OUTLET ||--o{ FACT_TRANSAKSI : Nama_Outlet
    DIM_OUTLET ||--o{ FACT_PENJUALAN_ITEM : Nama_Outlet
    DIM_PEMBAYARAN ||--o{ FACT_TRANSAKSI : Metode_Pembayaran
    DIM_PEMBAYARAN ||--o{ FACT_PENJUALAN_ITEM : Metode_Pembayaran
    DIM_PRODUK ||--o{ FACT_PENJUALAN_ITEM : SKU_ID
    DIM_EVENT ||--o{ FACT_TRANSAKSI : Tipe_Event
    DIM_ALASAN_REFUND ||--o{ FACT_TRANSAKSI : Alasan_Refund

    FACT_TRANSAKSI {
        int ID_Event PK
        text No_Receipt
        int Date_Key
        int Jam_Key
        text Nama_Outlet
        text Metode_Pembayaran
        text Tipe_Event
        text Alasan_Refund
        decimal Penjualan_Bruto
        decimal Diskon
        decimal Refund
        decimal Penjualan_Bersih
        decimal Total_Diterima
        int Flag_Rekonsiliasi
    }

    FACT_PENJUALAN_ITEM {
        int ID_Detail_Item PK
        text No_Receipt
        int Date_Key
        int Jam_Key
        text Nama_Outlet
        text Metode_Pembayaran
        text SKU_ID
        int Qty_Bruto
        int Flag_Refund_Penuh
        int Qty_Net
    }

    DIM_TANGGAL {
        int Date_Key PK
        date Tanggal
        int Tahun
        int Bulan_No
        text Nama_Bulan
        text Nama_Hari
        text Akhir_Pekan
    }

    DIM_JAM {
        int Jam_Key PK
        text Jam_Label
        text Kelompok_Waktu
    }

    DIM_OUTLET {
        text Nama_Outlet PK
    }

    DIM_PRODUK {
        text SKU_ID PK
        text Kategori
        text Nama_Menu
        text Varian_Ukuran
        text Status_Pemetaan
    }

    DIM_PEMBAYARAN {
        int Payment_Key PK
        text Metode_Pembayaran
    }

    DIM_EVENT {
        text Tipe_Event PK
    }

    DIM_ALASAN_REFUND {
        text Alasan_Refund PK
    }
```

| Model Table | Grain / Purpose | Expected Rows |
| :--- | :--- | ---: |
| `FACT_TRANSAKSI` | One record per POS event, including Payment and Refund | 940 |
| `FACT_PENJUALAN_ITEM` | One record per parsed item segment with gross and net quantity | 1,237 |
| `DIM_TANGGAL` | Continuous calendar from the minimum to maximum validated transaction date | 26 on the baseline, subject to date verification |
| `DIM_JAM` | Hour dimension from 0 to 23 | 24 |
| `DIM_OUTLET` | Unique outlet names | 1 |
| `DIM_PRODUK` | 50 master SKUs plus one `SKU-UNKNOWN` record | 51 |
| `DIM_PEMBAYARAN` | Unique normalized payment methods | 6 |
| `DIM_EVENT` | Payment and Refund event categories | 2 |
| `DIM_ALASAN_REFUND` | Three refund reasons plus `Tidak Berlaku` | 4 |

**Relationships:** Eleven one-to-many relationships run from the dimension side (1) to the appropriate fact table side (*):

1. `DIM_TANGGAL[Date_Key]` → `FACT_TRANSAKSI[Date_Key]`
2. `DIM_TANGGAL[Date_Key]` → `FACT_PENJUALAN_ITEM[Date_Key]`
3. `DIM_JAM[Jam_Key]` → `FACT_TRANSAKSI[Jam_Key]`
4. `DIM_JAM[Jam_Key]` → `FACT_PENJUALAN_ITEM[Jam_Key]`
5. `DIM_OUTLET[Nama_Outlet]` → `FACT_TRANSAKSI[Nama_Outlet]`
6. `DIM_OUTLET[Nama_Outlet]` → `FACT_PENJUALAN_ITEM[Nama_Outlet]`
7. `DIM_PEMBAYARAN[Metode_Pembayaran]` → `FACT_TRANSAKSI[Metode_Pembayaran]`
8. `DIM_PEMBAYARAN[Metode_Pembayaran]` → `FACT_PENJUALAN_ITEM[Metode_Pembayaran]`
9. `DIM_PRODUK[SKU_ID]` → `FACT_PENJUALAN_ITEM[SKU_ID]`
10. `DIM_EVENT[Tipe_Event]` → `FACT_TRANSAKSI[Tipe_Event]`
11. `DIM_ALASAN_REFUND[Alasan_Refund]` → `FACT_TRANSAKSI[Alasan_Refund]`

There is **no direct relationship between `FACT_TRANSAKSI` and `FACT_PENJUALAN_ITEM`**. Product-category filters apply only to product visuals based on `FACT_PENJUALAN_ITEM`; they must not be presented as filters for monetary KPIs because the source does not allocate transaction value to individual items.

### 5. Excel Data Model, DAX & PivotTable Analysis

- Load both fact tables and all seven dimensions into the Excel Data Model / Power Pivot.
- Build named DAX measures for transaction count, gross sales, discount, refunds, net sales, net collection, average payment value, discount/refund rates, and mapped product quantities.
- Build five Data Model-based PivotTable domains: executive, product, time, payment, and discount/refund.
- Use conformed dimensions for shared filtering, and restrict product-category slicers to product PivotTables only.
- Reconcile DAX measures and PivotTable results to the baseline before building the dashboard.

### 6. Dashboard & Business Insight

- Present six KPI cards: gross sales, total discount, total refund, net sales after refund, payment transactions, and average payment value.
- Present five main visuals: daily net-sales trend, Top 10 products by net quantity, transactions by hour, payment-method mix, and refund reasons.
- Add date, time-group, and payment-method filters to compatible PivotTables. Product-category filters should control product visuals only.
- Structure `04_INSIGHT` using **Finding → Evidence → Business Meaning → Recommended Next Analysis**.
- Make the date-correction assumption and product-revenue limitation visible to dashboard users.

---

## DAX Measures & KPI Definitions

All KPIs are calculated using named measures in Excel Power Pivot. Measures follow the filter context of the Data Model; baseline figures below apply when all slicers and filters have been cleared. Monetary figures are presented in Indonesian Rupiah (IDR).

### Core DAX Measures

```dax
-- 1. Payment transaction and sales measures
Jumlah Transaksi Pembayaran :=
    CALCULATE(
        DISTINCTCOUNT(FACT_TRANSAKSI[No_Receipt]),
        DIM_EVENT[Tipe_Event] = "Pembayaran"
    )

Penjualan Bruto :=
    CALCULATE(
        SUM(FACT_TRANSAKSI[Penjualan_Bruto]),
        DIM_EVENT[Tipe_Event] = "Pembayaran"
    )

Total Diskon :=
    CALCULATE(
        SUM(FACT_TRANSAKSI[Diskon]),
        DIM_EVENT[Tipe_Event] = "Pembayaran"
    )

Jumlah Transaksi Diskon :=
    CALCULATE(
        DISTINCTCOUNT(FACT_TRANSAKSI[No_Receipt]),
        FACT_TRANSAKSI[Diskon] > 0,
        DIM_EVENT[Tipe_Event] = "Pembayaran"
    )

Total Refund :=
    CALCULATE(
        SUM(FACT_TRANSAKSI[Refund]),
        DIM_EVENT[Tipe_Event] = "Refund"
    )

Jumlah Refund :=
    CALCULATE(
        COUNTROWS(FACT_TRANSAKSI),
        DIM_EVENT[Tipe_Event] = "Refund"
    )

Penjualan Bersih dari Pembayaran :=
    CALCULATE(
        SUM(FACT_TRANSAKSI[Penjualan_Bersih]),
        DIM_EVENT[Tipe_Event] = "Pembayaran"
    )

Penjualan Bersih Setelah Refund :=
    [Penjualan Bersih dari Pembayaran] - [Total Refund]

-- 2. Collection and rate measures
Penerimaan Pembayaran :=
    CALCULATE(
        SUM(FACT_TRANSAKSI[Total_Diterima]),
        DIM_EVENT[Tipe_Event] = "Pembayaran"
    )

Penerimaan Bersih :=
    SUM(FACT_TRANSAKSI[Total_Diterima])

Rata-rata Nilai Pembayaran :=
    DIVIDE(
        [Penjualan Bersih dari Pembayaran],
        [Jumlah Transaksi Pembayaran]
    )

Tingkat Diskon :=
    DIVIDE([Total Diskon], [Penjualan Bruto])

Tingkat Refund Nilai :=
    DIVIDE([Total Refund], [Penjualan Bruto])

Tingkat Refund Transaksi :=
    DIVIDE([Jumlah Refund], [Jumlah Transaksi Pembayaran])

-- 3. Product quantity measures
Unit Terjual Bruto Terpetakan :=
    CALCULATE(
        SUM(FACT_PENJUALAN_ITEM[Qty_Bruto]),
        DIM_PRODUK[Status_Pemetaan] = "Terpetakan"
    )

Unit Terjual Bersih Terpetakan :=
    CALCULATE(
        SUM(FACT_PENJUALAN_ITEM[Qty_Net]),
        DIM_PRODUK[Status_Pemetaan] = "Terpetakan"
    )

Unit Belum Terpetakan :=
    CALCULATE(
        SUM(FACT_PENJUALAN_ITEM[Qty_Bruto]),
        DIM_PRODUK[Status_Pemetaan] = "Perlu Pemetaan"
    )

SKU Aktif Terpetakan :=
    CALCULATE(
        DISTINCTCOUNT(FACT_PENJUALAN_ITEM[SKU_ID]),
        DIM_PRODUK[Status_Pemetaan] = "Terpetakan",
        FACT_PENJUALAN_ITEM[Qty_Net] > 0
    )
```

### KPI Definition & Interpretation

| KPI | Definition | Interpretation Guardrail |
| :--- | :--- | :--- |
| Payment Transactions | Distinct `No_Receipt` for Payment events | Counts receipts, not all POS event rows. |
| Gross Sales | Sum of `Penjualan_Bruto` for Payment events | Does not include Refund events. |
| Total Discount | Sum of `Diskon` for Payment events | Receipt-level discount; not allocated to individual SKUs. |
| Net Sales from Payment | Sum of `Penjualan_Bersih` for Payment events | Net before refund events. |
| Net Sales After Refund | Payment net sales less positive refund value | Refund is deducted once. |
| Net Collection | Sum of `Total_Diterima` across Payment and Refund events | Refund events are already negative; do not deduct refund again. |
| Average Payment Value | Net sales from Payment / Payment transactions | Average net payment value, not average gross basket value. |
| Discount Rate | Total Discount / Gross Sales | Describes the recorded discount share; campaign uplift cannot be inferred. |
| Refund Value Rate | Total Refund / Gross Sales | Value ratio for this snapshot; does not identify refund causality. |
| Refund Transaction Rate | Refund events / Payment transactions | Event-based ratio; one Refund event is not equivalent to a unique customer. |
| Net Mapped Product Units | Sum of `Qty_Net` for mapped SKUs | Product mix by quantity, not realized product revenue. |
| Active Mapped SKUs | Distinct mapped SKUs with positive net quantity | Active within this reporting snapshot only. |

### DAX Baseline Validation

| Measure | Expected Result |
| :--- | ---: |
| Payment Transactions | 933 |
| Gross Sales | Rp18,322,000 |
| Total Discount | Rp341,000 |
| Discounted Payment Transactions | 34 |
| Total Refund | Rp318,000 |
| Refund Events | 7 |
| Net Sales from Payment | Rp17,981,000 |
| Net Sales After Refund | Rp17,663,000 |
| Net Collection | Rp17,663,000 |
| Average Payment Value | Rp19,272.24 |
| Discount Rate | 1.86% |
| Refund Value Rate | 1.74% |
| Refund Transaction Rate | 0.75% |
| Mapped Gross Product Units | 1,585 |
| Mapped Net Product Units | 1,549 |
| Unmapped Product Units | 1 |
| Active Mapped SKUs | 33 |

> **Financial calculation control:** `Penerimaan Bersih = SUM(FACT_TRANSAKSI[Total_Diterima])` across all events. Since refund event amounts are already negative, subtracting `Total Refund` from that measure would deduct the same refund twice.

---

## PivotTable Analysis & Dashboard Architecture

### PivotTable Layer

| Worksheet | Analysis Purpose | Primary Metrics / Fields |
| :--- | :--- | :--- |
| `PVT_EKSEKUTIF` | Executive sales and collection baseline | Gross Sales, Discount, Refund, Net Sales After Refund, Payment Transactions, Average Payment Value, daily net-sales trend. |
| `PVT_PRODUK` | Product and category performance | Net quantity by category, menu, variant, Top 10 SKUs, mapped vs. unmapped quantity. |
| `PVT_WAKTU` | Time and transaction patterns | Payment transactions by hour, date trend, and time-of-day group. |
| `PVT_PEMBAYARAN` | Payment-method and collection mix | Payment transactions, Payment net sales, collection by normalized method, contribution share. |
| `PVT_DISKON_REFUND` | Discount and refund monitoring | Discount amount, discounted receipts, discount rate, refund count, refund value, refund reason. |

### Excel Dashboard - One Page

The dashboard is designed as a single executive page for stakeholders and portfolio reviewers. It prioritizes financial outcomes, transaction volume, product mix, hourly activity, payment mix, and refund signals, while keeping the PivotTables on separate backend worksheets.

**KPI Cards (6):**

1. Gross Sales — **Rp18,322,000**
2. Total Discount — **Rp341,000**
3. Total Refund — **Rp318,000**
4. Net Sales After Refund — **Rp17,663,000**
5. Payment Transactions — **933**
6. Average Payment Value — **Rp19,272.24**

**Main Visuals (5):**

1. **Daily Net Sales Trend** — daily net sales after refunds across the validated date range. This visual is conditional on POS confirmation of the date-serial correction.
2. **Top 10 Products by Net Units** — item ranking using `Qty_Net`, not catalogue price multiplied by quantity.
3. **Payment Transactions by Hour** — hourly payment volume, with 08:00–08:59 as the observed peak hour.
4. **Payment Method Mix** — Payment transaction count and/or Payment net sales by method.
5. **Refund Reasons** — refund event counts by standardized reason.

**Interactive Filters:**

- Date / Timeline filter, subject to date validation.
- Time-of-day group filter (`Pagi`, `Siang`, `Sore`, `Malam`).
- Payment-method filter.
- Product-category filter for product visuals only.

Slicers are connected through **Report Connections** only to compatible PivotTables. A product-category slicer must not filter the transaction-level monetary KPIs because the model contains no SKU-level transaction-value allocation. An Outlet slicer is unnecessary for the current sample because only one outlet is present.

---

## Segment Performance & Operational Baseline

The following tables represent the baseline when all filters and slicers have been cleared. Values are descriptive measures from the supplied reporting snapshot. Date-based results must be treated as provisional until the date-serial pattern has been confirmed against the original POS records.

### Executive Sales Performance

| Metric | Baseline | Interpretation |
| :--- | ---: | :--- |
| Payment Transactions | 933 | Distinct receipts with a Payment event. |
| Gross Sales | Rp18,322,000 | Gross value of Payment events. |
| Total Discount | Rp341,000 | Discount value recorded on Payment events. |
| Net Sales from Payment | Rp17,981,000 | Payment net sales before Refund events. |
| Total Refund | Rp318,000 | Refund value recorded on seven Refund events. |
| Net Sales After Refund | Rp17,663,000 | Payment net sales less refund value. |
| Net Collection | Rp17,663,000 | Sum of `Total_Diterima` across all events. |
| Average Payment Value | Rp19,272.24 | Payment net sales divided by 933 Payment transactions. |

### Product Category Performance

| Category | Net Units | Share of Mapped Net Units |
| :--- | ---: | ---: |
| Teh | 959 | 61.91% |
| Kopi | 400 | 25.82% |
| Milo | 126 | 8.13% |
| Toast | 45 | 2.90% |
| Jahe | 19 | 1.23% |
| **TOTAL MAPPED** | **1,549** | **100.00%** |

One additional unit remains unmapped and is retained under `SKU-UNKNOWN`; it is not included in the category totals above.

### Top SKU Performance by Net Units

| SKU ID | Product / Variant | Net Units |
| :--- | :--- | ---: |
| `TEH-002` | Teh Tarik Peranakan Jumbo | 220 |
| `TEH-001` | Teh Tarik Peranakan Regular | 212 |
| `TEH-005` | Teh Tarik Peranakan Premium Jumbo | 203 |
| `TEH-004` | Teh Tarik Peranakan Premium Regular | 128 |
| `KOP-001` | Kopi Tarik Peranakan Regular | 95 |

This is a unit-volume ranking. It is not a revenue or profitability ranking.

### Time & Transaction Analysis

| Time Metric | Baseline | Interpretation |
| :--- | ---: | :--- |
| Peak Hour | 08:00–08:59 | Highest observed Payment volume. |
| Transactions at Peak Hour | 151 | Payment events counted by receipt. |
| 09:00–09:59 | 135 | Tied with 12:00–12:59 for the second-highest hourly count. |
| 12:00–12:59 | 135 | Tied with 09:00–09:59. |
| Recorded Time Range | 06:37:17–19:39:32 | Time parsing baseline from the supplied export. |

Hourly analysis does not depend on the proposed date correction. Daily trend, weekday/weekend, and date-based comparisons do depend on validated `Tanggal_Transaksi` values.

### Payment Method Performance

| Payment Method | Transactions | Net Sales from Payment | Transaction Share (Approx.) |
| :--- | ---: | ---: | ---: |
| OVO | 634 | Rp12,826,000 | 67.95% |
| Tunai | 272 | Rp3,744,000 | 29.15% |
| GrabFood | 22 | Rp1,296,000 | 2.36% |
| GoFood | 3 | Rp56,000 | 0.32% |
| GoPay | 1 | Rp46,000 | 0.11% |
| LinkAja | 1 | Rp13,000 | 0.11% |
| **TOTAL** | **933** | **Rp17,981,000** | **100.00%** |

Percentages are rounded; the underlying transaction counts sum to 933. Payment-method sales values are before deducting the separate Refund events.

### Discount & Refund Analysis

| Metric | Baseline | Definition |
| :--- | ---: | :--- |
| Discounted Payment Receipts | 34 | Distinct Payment receipts with a discount greater than zero. |
| Total Discount | Rp341,000 | Sum of discount values on Payment events. |
| Discount Rate | 1.86% | Total Discount / Gross Sales. |
| Refund Events | 7 | Count of POS Refund event rows. |
| Total Refund | Rp318,000 | Sum of refund value on Refund events. |
| Refund Value Rate | 1.74% | Total Refund / Gross Sales. |
| Refund Transaction Rate | 0.75% | Refund events / Payment transactions. |
| Units Removed by Full Refund | 36 | Gross units on seven receipts flagged as fully refunded. |

**Refund Reason Distribution**

| Refund Reason | Events |
| :--- | ---: |
| Pesanan Dibatalkan (`Cancelled Order`) | 5 |
| Salah Input (`Wrong Input`) | 1 |
| Pembebanan Tidak Sengaja (`Accidental Charge`) | 1 |
| **TOTAL** | **7** |

The reason distribution is useful for initial review, but seven events are insufficient to establish stable trends or root causes.

---

## Key Findings & Insights (What / Why / So What)

### 1. Net Sales After Refunds Total Rp17.663 Million

- **What happened:** Payment net sales total Rp17,981,000 and Refund events total Rp318,000, producing net sales after refunds of **Rp17,663,000**.
- **Why it matters:** The net figure reflects the recorded payment value after refund activity, rather than the gross sales amount alone.
- **So what:** Reconcile the POS total against bank and e-wallet settlement statements, including provider fees, settlement timing, and any adjustments not represented in the export.

### 2. OVO Is the Dominant Payment Method

- **What happened:** OVO accounts for **634 of 933 Payment transactions (67.95%)** and **Rp12,826,000** in Payment net sales, approximately **71.33%** of Payment net sales.
- **Why it matters:** OVO represents the largest recorded share of payment activity for this outlet and reporting period.
- **So what:** Reconcile OVO settlements and fees with provider statements. The export shows payment-method association; it does not establish why customers selected OVO.

### 3. Tea Products Lead the Mapped Unit Mix

- **What happened:** Teh contributes **959 of 1,549 mapped net units (61.91%)**, followed by Kopi with 400 units (25.82%).
- **Why it matters:** Tea-based products represent the majority of the mapped product volume in this snapshot.
- **So what:** Review ingredient availability, preparation capacity, and product placement. Compare with additional months and stock records before making sustained purchasing or assortment decisions.

### 4. Teh Tarik Peranakan Jumbo Is the Top Mapped SKU

- **What happened:** `TEH-002` records **220 net units**, followed by `TEH-001` with 212 and `TEH-005` with 203.
- **Why it matters:** The three highest-volume mapped SKUs are tea-based products in the supplied period.
- **So what:** Review stock availability and menu placement for these SKUs, then test whether the ranking persists across a longer time horizon. Do not infer product margin from unit count or catalogue price.

### 5. 08:00–08:59 Is the Observed Peak Payment Hour

- **What happened:** The 08:00–08:59 interval records **151 Payment transactions**. The 09:00 and 12:00 hours each record 135 transactions.
- **Why it matters:** The early morning interval has the highest observed POS payment volume in this single-outlet sample.
- **So what:** Review preparation schedules and staffing coverage during the morning peak. Add service-duration and staffing-roster data before concluding that additional labour is required.

### 6. Discounts Are Recorded on a Minority of Payment Receipts

- **What happened:** **34 of 933 Payment receipts** contain a discount. The total discount is **Rp341,000**, equivalent to **1.86%** of gross sales.
- **Why it matters:** Discount usage is measurable, but the source does not explain the campaign, promotion code, eligibility, or objective behind each discount.
- **So what:** Add standardized promotion identifiers and campaign metadata. Evaluate campaign uplift only when a suitable baseline or comparison group is available.

### 7. Refunds Are Concentrated in Cancelled Orders

- **What happened:** Five of the seven Refund events are labelled `Cancelled Order`; the total refund value is **Rp318,000**.
- **Why it matters:** Cancelled orders are the most frequently recorded reason in this small group of refund events.
- **So what:** Review the corresponding POS receipts and operational notes, then standardize cancellation reasons. The current data does not explain the underlying cause of each cancellation.

### 8. One POS Product Descriptor Is Not Yet Mapped to the Catalogue

- **What happened:** `Kopi-O (Opening)` occurs once with one unit and has no confirmed SKU match in the supplied 50-SKU price list.
- **Why it matters:** POS naming conventions and the master catalogue are not fully aligned.
- **So what:** Confirm the descriptor with the menu owner. Add a mapping only after validation; retain `SKU-UNKNOWN` until the correct SKU or business treatment is approved.

### 9. Date-Based Reporting Requires Source Validation

- **What happened:** 462 date values are stored as Excel date/serial values whose interpreted dates fall on the 11th day across different months, while 478 text dates fall within 13–26 November 2026.
- **Why it matters:** The export's mixed date representation can distort daily, weekday, and date-trend analysis if interpreted literally.
- **So what:** Compare the affected source rows with the original POS records or a trusted export. Only enable the November date-correction parameter after confirmation; document the validation and retain the raw date field.

---

## Actionable Strategic Recommendations

The recommendations below are **recommended next analyses and operational investigations**. They do not claim that root causes have already been established by the supplied transaction export.

| Recommendation Area | Strategic Action | Target Metric / Data Needed | Priority |
| :--- | :--- | :--- | :---: |
| **Net Collection Reconciliation** | Reconcile POS net collections with bank, e-wallet, and marketplace settlement statements. | Compare Rp17,663,000 net POS collection with settlement amounts, provider fees, payout timing, and adjustments. | **HIGH** |
| **Morning Operations Review** | Review preparation and staffing coverage during the 08:00–10:00 window. | Validate the 151 payments at 08:00–08:59 and compare against service duration, staffing roster, queue, and stockout data. | **HIGH** |
| **Core Product Availability** | Monitor availability of high-volume tea and coffee SKUs. | Track `TEH-002` (220 net units), `TEH-001` (212), `TEH-005` (203), and category unit mix across additional periods. | **MEDIUM-HIGH** |
| **Product Master Governance** | Confirm the `Kopi-O (Opening)` descriptor and maintain POS-to-SKU aliases. | Resolve the one unmapped unit; maintain an approved alias list and mapping-change log. | **MEDIUM** |
| **Discount Governance** | Standardize discount reasons, campaign codes, eligibility, and approval rules. | Review the 34 discounted receipts and Rp341,000 recorded discount; add campaign metadata and a comparison baseline. | **MEDIUM-HIGH** |
| **Refund Process Review** | Sample the seven refund events and validate the reason labels against source receipts. | Review five Cancelled Order cases, one Wrong Input case, and one Accidental Charge case; add operational notes and timestamps. | **MEDIUM-HIGH** |
| **POS Date Data Quality** | Validate the 462 serial/date-typed values before using daily or weekday trends for decisions. | Obtain an authoritative POS export or confirm the source's date serialization behavior; preserve raw dates and correction flags. | **HIGH** |
| **Product Profitability Enablement** | Obtain actual line-level selling prices, item-level discount allocation, and COGS. | Add realized line value, discount allocation, taxes/fees where applicable, and product cost to enable SKU revenue and margin analysis. | **HIGH** |
| **Customer / Staff Analytics Enablement** | Improve optional field capture only where operationally justified and privacy-compliant. | Customer key, consent / privacy controls, served-by identifier, staff roster, and service timestamps. | **MEDIUM** |

---

## Analytical Limitations & Governance

| Limitation | What It Means | What This Project Does / Does Not Claim |
| :--- | :--- | :--- |
| **Single Outlet** | The supplied export covers only `TTP52 - Fresh Market Green Lake City`. | Analyzes one outlet; does not rank or compare multiple outlets. |
| **Limited Reporting Window** | The source covers 1–26 November 2026. | Describes the observed period; does not claim seasonality or a sustained annual trend. |
| **Mixed Date Representation** | 462 values require a controlled interpretation and POS confirmation. | Preserves raw dates and correction flags; date-based findings remain provisional until verified. |
| **No Item-Level Realized Price** | The POS export does not provide actual selling price per SKU and receipt. | Product performance is reported by quantity; does not calculate actual product revenue from catalogue prices. |
| **No Item-Level Discount Allocation** | Discounts are recorded at the transaction level. | Does not allocate receipt discounts across SKUs or derive precise net SKU sales value. |
| **No COGS** | Product cost is unavailable. | Does not calculate gross profit, contribution margin, or product profitability. |
| **Customer Fields Blank** | Customer and customer-phone fields are empty in the supplied events. | Does not calculate customer retention, repeat purchase, customer lifetime value, or customer segments. |
| **Served By Blank / One Cashier Label** | Staff-level service information is unavailable or non-variable. | Does not assess staff productivity or service performance. |
| **One Outlet / One Cashier** | There is no meaningful variation across outlets or cashier labels. | Does not present outlet or cashier ranking. |
| **Tax and Gratuity Are Zero** | All supplied Tax and Gratuity values are zero. | Reports the observed values only; does not infer a general tax or tipping policy. |
| **Small Refund Sample** | There are seven refund events. | Reports observed reason counts; does not infer stable refund drivers or causality. |
| **No Campaign Metadata** | Discount and promotion purpose are not captured. | Reports discount amount and frequency; does not claim campaign effectiveness or incremental sales uplift. |
| **No Provider Settlement Data** | POS payment values may differ from provider payouts due to fees, timing, or adjustments. | Reports POS collection values; does not claim bank-reconciled cash settlement. |
| **Unmapped Product Descriptor** | One descriptor has no confirmed master SKU. | Retains it under `SKU-UNKNOWN`; does not force-map it to a similar product. |

---

## Workbook & Repository Structure

### Final Excel Workbook Architecture

The analytics workbook specified in the tutorial is `TTP_Sales_Analytics.xlsx` and contains **26 worksheets**. The worksheet order is designed to help reviewers access the project guide, data-quality scorecard, dashboard, and insights first, while the raw, staging, dimension, and fact layers remain available for technical review.

| No. | Worksheet | Purpose |
| ---: | :--- | :--- |
| 1 | `00_PANDUAN` | Project overview, source, grain, business questions, KPI definitions, and limitations. |
| 2 | `01_PENGATURAN` | Reporting year/month, start/end dates, and serial-date correction parameter. |
| 3 | `02_KUALITAS_DATA` | Data-quality scorecard, correction flags, financial reconciliation, and validation controls. |
| 4 | `03_DASHBOARD` | One-page interactive executive sales dashboard. |
| 5 | `04_INSIGHT` | Findings, evidence, business meaning, and recommended next analyses. |
| 6 | `PVT_EKSEKUTIF` | Executive sales KPIs and daily net-sales trend. |
| 7 | `PVT_PRODUK` | Product/category quantity analysis and Top 10 SKU ranking. |
| 8 | `PVT_WAKTU` | Payment transactions by hour, date, and time-of-day group. |
| 9 | `PVT_PEMBAYARAN` | Payment-method volume, value, and contribution. |
| 10 | `PVT_DISKON_REFUND` | Discount usage, refund value, and refund-reason analysis. |
| 11 | `RAW_TRANSAKSI` | Raw transaction source import for traceability. |
| 12 | `RAW_DAFTAR_HARGA` | Raw product catalogue import for traceability. |
| 13 | `STG_TRANSAKSI` | Standardized transaction events, dates, time, payment, and event flags. |
| 14 | `STG_DETAIL_ITEM` | Item segments split from Payment records, with parsed quantity and descriptors. |
| 15 | `LKP_ALIAS_ITEM` | POS item-descriptor to master SKU mapping table. |
| 16 | `CLEAN_TRANSAKSI` | Typed and validated transaction-event dataset. |
| 17 | `CLEAN_DETAIL_ITEM` | Clean item-detail dataset with SKU mapping and refund quantity adjustment. |
| 18 | `DIM_TANGGAL` | Continuous calendar dimension. |
| 19 | `DIM_JAM` | Hour and time-of-day dimension. |
| 20 | `DIM_OUTLET` | Outlet lookup dimension. |
| 21 | `DIM_PRODUK` | SKU, category, menu, variant, catalogue attributes, and mapping status. |
| 22 | `DIM_PEMBAYARAN` | Normalized payment-method dimension. |
| 23 | `DIM_EVENT` | Payment / Refund event dimension. |
| 24 | `DIM_ALASAN_REFUND` | Refund reason dimension, including `Tidak Berlaku`. |
| 25 | `FACT_TRANSAKSI` | POS event fact containing transaction-level financial values. |
| 26 | `FACT_PENJUALAN_ITEM` | Item-detail fact containing SKU-level gross and net quantity. |

### Suggested Repository Structure

```text
ttp-sales-analytics/
│
├── README.md
│
├── docs/
│   └── TTP_Sales_Analytics_Tutorial.pdf
│
├── data/
│   ├── raw/
│   │   ├── Price List.xlsx                         # Restricted source / catalogue data
│   │   └── Report Transaction - 01-11-2026 -
│   │       26-11-2026 - TTP GLC.xlsx              # Restricted POS export
│   │
│   └── processed/
│       └── README.md                              # Optional data dictionary / export notes
│
├── workbook/
│   └── TTP_Sales_Analytics.xlsx                   # Main Excel analytics workbook
│
├── screenshots/
│   └── dashboard-preview.png                      # Optional sanitized dashboard image
│
└── .gitignore                                     # Exclude private data and temporary files
```

> **Data protection note:** The structure above documents the local project layout. Do not commit raw POS transactions or the franchise price list to a public repository unless you have explicit authorization. Keep restricted source files local or in an appropriately permissioned private location. A public portfolio should contain only sanitized screenshots, documentation, and approved non-sensitive outputs.

---

## How to Replicate This Project

### Step 1: Source Data Setup

1. Place `Report Transaction - 01-11-2026 - 26-11-2026 - TTP GLC.xlsx` and `Price List.xlsx` in a stable project folder.
2. Confirm that the transaction worksheet is `Report Transaction - 01-11-2026` and contains 21 headers in row 1, with 940 event rows below.
3. Confirm that the product master worksheet is `Master Price List`, with business headers in row 2 and 50 SKU records in rows 3–52.
4. Review the mixed `Date` representation and confirm the proposed serial-date correction with the original POS records before relying on date-based trends.
5. Do not edit or clean the source files directly; perform transformations in Power Query.

### Step 2: Create the Analytics Workbook

1. Open Microsoft Excel for Windows and create a new Blank Workbook.
2. Save it as `TTP_Sales_Analytics.xlsx` in the project folder.
3. Create and arrange the 26 worksheets according to the **Final Excel Workbook Architecture** table.
4. Populate `00_PANDUAN` with the source definitions, reporting period, two fact-table grains, business questions, KPI definitions, and analytical limitations.
5. Populate `01_PENGATURAN` with reporting year `2026`, reporting month `11`, start date `01/11/2026`, end date `26/11/2026`, and the serial-date correction switch. Enable the correction only after POS confirmation.

### Step 3: Prepare Source Excel Tables

1. In the transaction workbook, select the full transaction range `A1:U941` and press **Ctrl+T**.
2. Confirm **My table has headers** and name the table `tblRawTransaction`.
3. In `Price List.xlsx`, select `A2:L52` on `Master Price List`, press **Ctrl+T**, and name the table `tblMasterPriceList`.
4. Save both source workbooks. When appending future transactions, add rows inside `tblRawTransaction`, not outside its table range.

### Step 4: Import RAW with Power Query

1. In `TTP_Sales_Analytics.xlsx`, select **Data → Get Data → From File → From Excel Workbook**.
2. Import the transaction workbook and select `tblRawTransaction` in the Navigator.
3. Choose **Transform Data**, then rename the query `RAW_Transaksi`.
4. Repeat for the price list, selecting `tblMasterPriceList` and renaming the query `RAW_Daftar_Harga`.
5. Remove uncontrolled automatic type-conversion steps if they alter mixed date or time fields before profiling.
6. Load the two raw audit views to `RAW_TRANSAKSI` and `RAW_DAFTAR_HARGA`; do not build PivotTables directly from RAW.

### Step 5: Profile and Build STAGING

1. Enable **Column Quality**, **Column Distribution**, and **Column Profile** in Power Query.
2. Change the profiling scope to **Entire Data Set**, not only the Top 1,000 Rows.
3. Create `STG_Transaksi` as a Reference of `RAW_Transaksi`; retain Payment and Refund events.
4. Rename the transaction columns to the Indonesian working schema and add `ID_Event` from an index starting at 1.
5. Normalize event type, payment method, and refund reason.
6. Parse dates and times safely. Preserve `Tanggal_Raw`, retain `Flag_Tanggal_Dikoreksi`, and enable the serial-date correction only after validation.
7. Create `Selisih_Rekonsiliasi` and `Flag_Rekonsiliasi`; the baseline expects zero reconciliation errors.
8. Create `STG_Detail_Item` as a Reference, filter to Payment events, split the `Items` descriptors by comma, and parse quantity suffixes.
9. Populate `LKP_ALIAS_ITEM` with the 37 approved aliases from Appendix C of the tutorial. Retain `Kopi-O (Opening)` under `SKU-UNKNOWN` until confirmed.
10. Create `LKP_Receipt_Refund` from Refund receipts and derive `Flag_Refund_Penuh` and `Qty_Net` for item detail.

### Step 6: Build CLEAN, FACT & DIMENSIONS

1. Create `CLEAN_Transaksi` as a Reference of `STG_Transaksi` and retain all 940 event rows.
2. Create `CLEAN_Detail_Item` as a Reference of `STG_Detail_Item` and retain all 1,237 parsed item segments.
3. Build the seven dimensions: `DIM_TANGGAL`, `DIM_JAM`, `DIM_OUTLET`, `DIM_PRODUK`, `DIM_PEMBAYARAN`, `DIM_EVENT`, and `DIM_ALASAN_REFUND`.
4. Include the 50 master SKUs plus one `SKU-UNKNOWN` record in `DIM_PRODUK`.
5. Build `FACT_TRANSAKSI` at one row per `ID_Event` and `FACT_PENJUALAN_ITEM` at one row per `ID_Detail_Item`.
6. Keep transaction-level monetary values in `FACT_TRANSAKSI` and item-level quantities in `FACT_PENJUALAN_ITEM`; do not duplicate monetary values across item rows.
7. Load both facts and all seven dimensions into the Excel Data Model.

### Step 7: Create Relationships & DAX Measures

1. Open **Power Pivot → Manage → Diagram View**.
2. Create the 11 one-to-many relationships specified in the **Excel Star Schema & Data Model** section.
3. Ensure that dimension-side keys are unique and data types match across each relationship.
4. Do not create a direct relationship between `FACT_TRANSAKSI` and `FACT_PENJUALAN_ITEM`.
5. Create the named DAX measures in the **DAX Measures & KPI Definitions** section.
6. Reconcile financial and product-quantity measures against the baseline before creating visuals.

### Step 8: Build PivotTables & Interactive Dashboard

1. Create five PivotTable worksheets: `PVT_EKSEKUTIF`, `PVT_PRODUK`, `PVT_WAKTU`, `PVT_PEMBAYARAN`, and `PVT_DISKON_REFUND`.
2. Create PivotTables using **This Workbook's Data Model**.
3. Build executive KPIs and daily net-sales trend, Top 10 products by net units, hourly payment activity, payment-method mix, and refund-reason visuals.
4. Add date, time-group, and payment-method slicers to compatible PivotTables.
5. Add a product-category slicer only to product visuals. Do not connect it to transaction-level monetary KPI PivotTables.
6. Create the one-page `03_DASHBOARD` and the narrative `04_INSIGHT` using evidence from the PivotTables.
7. Display the date-correction assumption and product-revenue limitation on the dashboard or its notes.

### Step 9: Refresh, Reconcile & Finalize

1. Append new transaction rows inside `tblRawTransaction` and save the source workbook.
2. Open `TTP_Sales_Analytics.xlsx` and run **Data → Refresh All**.
3. Check **Queries & Connections** to ensure that no query has failed.
4. Reconcile row counts across RAW, STAGING, CLEAN, and both fact tables.
5. Compare DAX measures, PivotTables, and the Dashboard against the baseline when working with the original snapshot.
6. Revalidate any newly added date-serial pattern; do not automatically extend the November-specific correction to future periods.
7. Clear all slicers and Pivot filters before saving the baseline workbook.
8. Review and update the written `04_INSIGHT` narrative manually; Refresh All updates data and visuals, not the analyst's interpretation.

---

## Final Validation & Portfolio Checklist

| Validation Checkpoint | Expected Result |
| :--- | ---: |
| Source transaction records / columns | 940 / 21 |
| RAW / STAGING / CLEAN transaction rows | 940 each |
| `FACT_TRANSAKSI` rows | 940 |
| Payment / Refund events | 933 / 7 |
| Distinct receipts | 933 |
| Exact full-row duplicate groups | 0 |
| Date representations | 478 text / 462 Excel date-serial values |
| Validated date range after confirmed correction | 01–26 November 2026; 26 distinct dates |
| Time parsing range | 06:37:17–19:39:32 |
| Master price-list records / categories | 50 / 8 |
| Parsed item-detail rows | 1,237 |
| Gross product units | 1,586 |
| Mapped gross / unknown gross units | 1,585 / 1 |
| `CLEAN_DETAIL_ITEM` / `FACT_PENJUALAN_ITEM` rows | 1,237 / 1,237 |
| Fully refunded receipts / units removed | 7 / 36 |
| Mapped net units / active mapped SKUs | 1,549 / 33 |
| Gross Sales | Rp18,322,000 |
| Total Discount / Discount Rate | Rp341,000 / 1.86% |
| Total Refund / Refund Value Rate | Rp318,000 / 1.74% |
| Net Sales from Payment | Rp17,981,000 |
| Net Sales After Refund / Net Collection | Rp17,663,000 |
| Payment Transactions / Average Payment Value | 933 / Rp19,272.24 |
| Discounted Payment Receipts / Refund Events | 34 / 7 |
| OVO transactions / Payment net sales | 634 / Rp12,826,000 |
| Peak hour | 08:00–08:59; 151 Payment transactions |
| Serial-date correction flags / reconciliation errors | 462 / 0, subject to date-rule validation |
| Dashboard baseline | Six KPI cards match the cleared-filter PivotTable values |

### Final Delivery Requirements

- [ ] Original transaction and price-list sources are preserved and have not been manually cleaned.
- [ ] Source tables are named `tblRawTransaction` and `tblMasterPriceList`.
- [ ] All 26 worksheets exist and follow the documented order.
- [ ] RAW queries contain the expected source records and columns without undocumented business cleaning.
- [ ] Profiling was performed across the entire dataset.
- [ ] The raw date field is preserved and the serial-date correction is explicitly documented and POS-verified before official date reporting.
- [ ] Payment and Refund events remain in `FACT_TRANSAKSI`.
- [ ] `FACT_TRANSAKSI` has one row per `ID_Event`; `FACT_PENJUALAN_ITEM` has one row per `ID_Detail_Item`.
- [ ] All 1,237 item segments are retained; the 37 approved aliases and `SKU-UNKNOWN` are present.
- [ ] Full-refund handling removes 36 units from the seven refunded receipts without deleting event records.
- [ ] Both fact tables are separate and have no direct relationship.
- [ ] All seven dimensions have unique keys and all 11 relationships are one-to-many.
- [ ] DAX measures match the baseline and do not double-count Refund amounts.
- [ ] Product Performance is presented by mapped net quantity, not fabricated SKU revenue or profit.
- [ ] Product-category slicers affect product visuals only.
- [ ] Dashboard cards are linked to Pivot output and do not contain manually hardcoded KPI values.
- [ ] Dashboard limitation notes explain date validation, unavailable COGS, and missing item-level realized prices.
- [ ] No customer personal data or unauthorized commercial source data is committed to a public repository.
- [ ] All slicers and filters are cleared before the baseline workbook is saved.
- [ ] Refresh All completes without Power Query errors after a controlled source append test.
- [ ] Written insights are reviewed and updated after each material data refresh.

---

## Author & Contact

**F&B Sales Analytics Portfolio Project**

- **Project Type:** TTP Sales Analytics
- **Business Domain:** Food & Beverage / Quick-Service Retail
- **Outlet:** TTP52 - Fresh Market Green Lake City
- **Role Focus:** Sales Performance Analysis, Product Mix Analysis, Transaction Analytics, Payment Collection, Discount & Refund Monitoring, and Data Quality.
- **Tools Used:** Microsoft Excel, Power Query, Excel Data Model, Power Pivot, DAX, PivotTable, PivotChart, and Markdown.
- **Source Workbooks:** `Report Transaction - 01-11-2026 - 26-11-2026 - TTP GLC.xlsx` and `Price List.xlsx` (restricted source files).
- **Analytics Workbook:** `TTP_Sales_Analytics.xlsx`.
- **Report Period:** 1–26 November 2026.
- **LinkedIn:** [Add your LinkedIn URL]
- **GitHub:** [Add your GitHub profile URL]

---

> *This project was developed as an evidence-based F&B sales analytics portfolio project. Its objective is not merely to produce a dashboard, but to establish a traceable analytical workflow from POS source data to business insight: source preservation → Power Query ingestion and transformation → data-quality controls → transaction and item-detail fact tables → Star Schema → Excel Data Model / DAX → PivotTable analysis → interactive dashboard → recommended business investigation. Every KPI, interpretation, and recommendation is bounded by the quality, grain, and scope of the available evidence.*
