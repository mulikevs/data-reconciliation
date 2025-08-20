# Data Reconciliation Automation (XYZ Bank)

A lightweight Node.js solution that reconciles transactions between two systems using a common **transactionId** and compares their **status** values.  
The script outputs a timestamped Excel report with a **Summary** and **Details** sheet.

---

## ✅ Prerequisites

- Node.js v14 or higher
- Installed dependencies (`csv-parse`, `xlsx`)

---

## 📦 Installation

```bash
npm install
```

---

## ▶️ Usage

Make sure the following files exist in the project directory:

| Filename      | Description |
|---------------|-------------|
| System1.xlsx  | Excel file with a sheet named `BankingTransactions` |
| System2.csv   | CSV containing `transactionId` and `status` columns |

Run the script using:

```bash
node index.js
```

The script will produce a file named:

```
ReconciliationReport_<timestamp>.xlsx
```

---

## 📊 Output Details

### Summary Sheet
Contains high-level reconciliation metrics:

- Total rows per system
- Unique / duplicate transactionIds
- Matched transactionIds
- Only in System1 / Only in System2
- Matched – Same Status
- Matched – Different Status
- Status distribution per system (e.g., SUCCESS, FAILED)
- Duplicate transactionId list for both systems

### Details Sheet

| Column               | Description |
|-----------------------|-------------|
| transactionId         | Identifier used for reconciliation |
| System1 Status        | Status value from System1 |
| System2 Status        | Status value from System2 |
| Reconciliation Status | Matched – Same Status / Matched – Different Status / Only in System1 / Only in System2 |
| Duplicate in System1  | Yes / No |
| Duplicate in System2  | Yes / No |

---

## 💡 Example

```bash
node index.js
```

Output file:  
`ReconciliationReport_20250815_102030.xlsx`

📄 Sheet: `Summary`  
📄 Sheet: `Details`
