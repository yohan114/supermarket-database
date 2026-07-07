-- =====================================================================
--  SuperMart Inventory Management System
--  Microsoft Access (JET / ACE) DDL reference script
--
--  This script documents the structure of SupermarketDB.accdb.
--  The application (modDB.vb -> EnsureDatabase) creates exactly this
--  schema automatically on first run, and the shipped .accdb already
--  contains it together with sample data.  This file is provided as a
--  readable reference for the report and for anyone who wants to
--  re-create the tables by hand in Access.
-- =====================================================================

-- ---------- Users ----------
CREATE TABLE Users (
    UserID       AUTOINCREMENT PRIMARY KEY,
    Username     TEXT(50),
    [Password]   TEXT(50),
    FullName     TEXT(80),
    Role         TEXT(20)          -- 'Admin' or 'Cashier'
);

-- ---------- Categories ----------
CREATE TABLE Categories (
    CategoryID    AUTOINCREMENT PRIMARY KEY,
    CategoryName  TEXT(50),
    [Description] TEXT(150)
);

-- ---------- Suppliers ----------
CREATE TABLE Suppliers (
    SupplierID    AUTOINCREMENT PRIMARY KEY,
    SupplierName  TEXT(80),
    ContactPerson TEXT(60),
    Phone         TEXT(20),
    Email         TEXT(80),
    [Address]     TEXT(150)
);

-- ---------- Products ----------
CREATE TABLE Products (
    ProductID     AUTOINCREMENT PRIMARY KEY,
    ProductName   TEXT(100),
    CategoryID    LONG,
    SupplierID    LONG,
    UnitPrice     DOUBLE,
    Quantity      LONG,
    ReorderLevel  LONG,
    Barcode       TEXT(30)
);

-- ---------- Sales (transaction header) ----------
CREATE TABLE Sales (
    SaleID        AUTOINCREMENT PRIMARY KEY,
    SaleDate      DATETIME,
    UserID        LONG,
    TotalAmount   DOUBLE
);

-- ---------- SaleItems (transaction lines) ----------
CREATE TABLE SaleItems (
    SaleItemID    AUTOINCREMENT PRIMARY KEY,
    SaleID        LONG,
    ProductID     LONG,
    Quantity      LONG,
    UnitPrice     DOUBLE,
    LineTotal     DOUBLE
);

-- =====================================================================
--  RELATIONSHIPS (one-to-many, with referential integrity)
-- =====================================================================
ALTER TABLE Products  ADD CONSTRAINT fk_Products_CategoryID
    FOREIGN KEY (CategoryID) REFERENCES Categories (CategoryID);

ALTER TABLE Products  ADD CONSTRAINT fk_Products_SupplierID
    FOREIGN KEY (SupplierID) REFERENCES Suppliers (SupplierID);

ALTER TABLE Sales     ADD CONSTRAINT fk_Sales_UserID
    FOREIGN KEY (UserID) REFERENCES Users (UserID);

ALTER TABLE SaleItems ADD CONSTRAINT fk_SaleItems_SaleID
    FOREIGN KEY (SaleID) REFERENCES Sales (SaleID);

ALTER TABLE SaleItems ADD CONSTRAINT fk_SaleItems_ProductID
    FOREIGN KEY (ProductID) REFERENCES Products (ProductID);
