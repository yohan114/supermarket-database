# SuperMart – Inventory Management System (MIS Assignment)

A complete **Management Information System (MIS)** prototype for a supermarket, built
in **VB.NET (Windows Forms)** on top of a **Microsoft Access** database.
Prepared for the **HNDM 2nd Year – Management Information System (MIS) Group Assignment**.

The chosen organisation is **SuperMart**, a medium-sized neighbourhood supermarket that
currently keeps its stock records by hand. This project replaces those manual records
with a single, reliable computer system.

---

## What's in this repository

| Folder / file | Contents |
|---------------|----------|
| `SupermarketDB.accdb` | The ready-to-use Microsoft Access database (6 related tables + sample data). |
| `SupermarketIMS/` | The Visual Studio VB.NET project (open `SupermarketIMS.sln`). |
| `database/` | `schema.sql` (readable DDL) and `BuildDB.java` (how the `.accdb` was generated). |
| `docs/SuperMart_MIS_Report.docx` | The full written assignment report. |
| `docs/SuperMart_Presentation.pptx` | The presentation slides (for the 15-minute demo). |
| `docs/diagrams/` | ER diagram, Use-Case diagram and System Flowchart (PNG + SVG). |
| `SupermarketIMS_Access.zip` | A zipped copy of the VB.NET project for easy download. |

---

## Main features

- **Login** with user roles – **Admin / Manager** (full access) and **Cashier / Staff** (sales + search)
- **Record Sale (POS)** – build a cart, complete the sale, and stock is reduced automatically
- **Search products** by name, category, supplier or barcode
- **Manage products** (add / update / delete) with category & supplier drop-downs
- **Manage categories** and **suppliers**
- **Low-Stock report** – lists every item at or below its re-order level
- **Sales report** – takings and best-selling products for any date range

---

## The database

`SupermarketDB.accdb` – a **normalised (3NF)** Access database with six related tables:

```
Users · Categories · Suppliers · Products · Sales · SaleItems
```

Five one-to-many relationships enforce referential integrity:

```
Categories 1─∞ Products      Suppliers 1─∞ Products
Users      1─∞ Sales         Sales     1─∞ SaleItems      Products 1─∞ SaleItems
```

See `database/schema.sql` and `docs/diagrams/er-diagram.png` for the full design.

---

## How to run

1. Open **`SupermarketIMS/SupermarketIMS.sln`** in Visual Studio 2019 / 2022.
2. Press **F5**.
3. Log in with a demo account:

   | Username | Password | Role |
   |----------|----------|------|
   | `admin` | `admin123` | Admin |
   | `manager` | `manager123` | Admin |
   | `staff` | `staff123` | Cashier |
   | `cashier` | `cashier123` | Cashier |

> Requires Microsoft Access **or** the free *Microsoft Access Database Engine 2016
> Redistributable* (provides the `Microsoft.ACE.OLEDB.12.0` driver). The database file
> is copied next to the program automatically, and the app can also re-create it on
> first run if it is missing.

---

## How this maps to the marking scheme

| Assignment area | Where to find it |
|-----------------|------------------|
| Organisation analysis | Report §1–2 |
| MIS concepts | Report §3 |
| System design (flowchart, use case, ER) | Report §5 + `docs/diagrams/` |
| Database design | Report §6 + `database/schema.sql` + `SupermarketDB.accdb` |
| VB.NET prototype | `SupermarketIMS/` |
| Presentation | `docs/SuperMart_Presentation.pptx` |
