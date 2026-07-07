===========================================================
 SuperMart - Inventory Management System (VB.NET + MS Access)
 HNDM 2nd Year - MIS Group Assignment
===========================================================

WHAT THIS IS
------------
A Windows Forms inventory / point-of-sale system for a supermarket,
connected to a REAL Microsoft Access database (SupermarketDB.accdb).

It demonstrates the main MIS functions:
  - Login with user roles (Admin / Cashier)
  - Record Sale (POS): build a cart, complete the sale, stock is
    reduced automatically
  - Search products (by name / category / supplier / barcode)
  - Manage Products (Add / Update / Delete) with category and
    supplier drop-down lists
  - Manage Categories and Suppliers
  - Low-Stock report (which items to re-order)
  - Sales report (takings and best-selling products by date range)


WHAT YOU NEED
-------------
1. Visual Studio 2019 or 2022 (free Community edition) with the
   ".NET desktop development" workload.
2. Microsoft Access installed  OR  the free "Microsoft Access
   Database Engine 2016 Redistributable" (search that name on
   Microsoft's website and install it). This provides the database
   driver the program uses (Microsoft.ACE.OLEDB.12.0).


HOW TO RUN
----------
1. Double-click  SupermarketIMS.sln  to open the project.
2. Press  F5.
3. Log in with one of the demo accounts below.

DEMO LOGIN ACCOUNTS
-------------------
   admin    / admin123     (Admin  - full access)
   manager  / manager123   (Admin  - full access)
   staff    / staff123     (Cashier - sales & search)
   cashier  / cashier123   (Cashier - sales & search)

The ready-made Access database (SupermarketDB.accdb) is included in
the project and is copied next to the program when you build, so all
the tables and sample data are there from the start. (If the file is
ever missing, the program re-creates it automatically on the next run.)


THE DATABASE (6 related tables)
-------------------------------
   Users        - login accounts + roles
   Categories   - product categories
   Suppliers    - product suppliers
   Products      - stock items (linked to a category and a supplier)
   Sales        - sale header (cashier, date, total)
   SaleItems    - the product lines of each sale

   Relationships (one-to-many, referential integrity):
     Categories 1--* Products
     Suppliers  1--* Products
     Users      1--* Sales
     Sales      1--* SaleItems
     Products   1--* SaleItems

You can open SupermarketDB.accdb in Microsoft Access to SHOW the
tables and relationships during the presentation (good for the
database-design marks).


FILES (what each one does)
--------------------------
   modDB.vb          - DB connection; creates the database + tables +
                       relationships + sample data on first run; holds
                       all the SQL (login, CRUD, sales, reports).
   frmLogin.vb       - login screen (checks the Users table + role).
   frmMain.vb        - role-based main menu.
   frmProducts.vb    - add / update / delete products (with combos).
   frmSearch.vb      - search products.
   frmSales.vb       - point-of-sale: record a sale, reduce stock.
   frmReports.vb     - low-stock report.
   frmSalesReport.vb - sales report for a date range.
   frmCategories.vb  - manage categories.
   frmSuppliers.vb   - manage suppliers.


IF YOU SEE AN ERROR
-------------------
"Provider 'Microsoft.ACE.OLEDB.12.0' is not registered"
   -> Install the free Access Database Engine 2016 Redistributable.
   -> Or match the bitness: Build menu > Configuration Manager >
      Platform. Try x86 (32-bit); if that fails try x64. Match
      whatever your Microsoft Office is.


IF THE SOLUTION WILL NOT OPEN
-----------------------------
Create the project manually:
1. Visual Studio > Create a new project >
   "Windows Forms App (.NET Framework)" > Visual Basic > name it
   SupermarketIMS.
2. Delete the default Form1.
3. Add the ten .vb files above (Add > Existing Item).
4. Add SupermarketDB.accdb (Add > Existing Item) and set its
   "Copy to Output Directory" = "Copy if newer".
5. Project > Properties > Application:
      - Startup object = "modDB"
      - untick "Enable application framework"
   Project > Properties > Compile: set "Option Strict" = Off.
6. Press F5.
