# Database – SupermarketDB.accdb

This folder documents how the Microsoft Access database used by the SuperMart IMS
was designed and built.

## Files

| File | What it is |
|------|------------|
| `schema.sql` | A readable Access/JET DDL script that documents every table and relationship. This is the same schema the VB.NET app creates on first run. |
| `BuildDB.java` | The program that generated the shipped `SupermarketDB.accdb`, including all tables, relationships and sample data. |

## The schema at a glance

Six related tables:

- **Users** – login accounts and roles (Admin / Cashier)
- **Categories** – product categories
- **Suppliers** – product suppliers
- **Products** – stock items (linked to a category and a supplier)
- **Sales** – a sale header (who sold, when, total)
- **SaleItems** – the individual product lines of each sale

Five one-to-many relationships (all with referential integrity):

```
Categories 1─∞ Products      (Products.CategoryID  → Categories.CategoryID)
Suppliers  1─∞ Products      (Products.SupplierID  → Suppliers.SupplierID)
Users      1─∞ Sales         (Sales.UserID         → Users.UserID)
Sales      1─∞ SaleItems     (SaleItems.SaleID     → Sales.SaleID, cascade delete)
Products   1─∞ SaleItems     (SaleItems.ProductID  → Products.ProductID)
```

## Two ways the database is created

1. **Automatically by the application.** When the VB.NET program runs for the first
   time and no `SupermarketDB.accdb` is found, `modDB.EnsureDatabase()` creates the
   file, all six tables, the relationships and a starter set of sample data. Nothing
   extra needs to be installed beyond the Access database engine.

2. **The shipped file.** A ready-made `SupermarketDB.accdb` is included so the tables
   and sample data are present immediately (useful for opening in Microsoft Access
   during the presentation). It was generated with `BuildDB.java` using the open-source
   **Jackcess** library, which can create real `.accdb` files without Microsoft Access:

   ```bash
   # dependencies (from Maven Central):
   #   jackcess 4.0.7, commons-lang3, commons-logging
   javac -cp "jackcess.jar:commons-lang3.jar:commons-logging.jar" BuildDB.java
   java  -cp "jackcess.jar:commons-lang3.jar:commons-logging.jar:." BuildDB SupermarketDB.accdb
   ```

You do **not** need to run this to use the project — it is included only to show how
the database file was produced.
