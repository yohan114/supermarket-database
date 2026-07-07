import com.healthmarketscience.jackcess.*;
import java.io.File;
import java.util.Calendar;
import java.util.Date;

/**
 * Builds SupermarketDB.accdb - a normalized MS Access database for the
 * SuperMart Inventory Management System (HNDM MIS Group Assignment).
 *
 * Tables:  Users, Categories, Suppliers, Products, Sales, SaleItems
 * Relationships (one-to-many, referential integrity):
 *   Categories 1--* Products      (Products.CategoryID -> Categories.CategoryID)
 *   Suppliers  1--* Products      (Products.SupplierID -> Suppliers.SupplierID)
 *   Users      1--* Sales         (Sales.UserID        -> Users.UserID)
 *   Sales      1--* SaleItems     (SaleItems.SaleID    -> Sales.SaleID, cascade delete)
 *   Products   1--* SaleItems     (SaleItems.ProductID -> Products.ProductID)
 */
public class BuildDB {

    static long autoId(Object[] row) {
        // first column is the autonumber PK
        return ((Number) row[0]).longValue();
    }

    static Date date(int y, int m, int d, int hh, int mm) {
        Calendar c = Calendar.getInstance();
        c.clear();
        c.set(y, m - 1, d, hh, mm, 0);
        return c.getTime();
    }

    public static void main(String[] args) throws Exception {
        String outPath = args.length > 0 ? args[0] : "SupermarketDB.accdb";
        File f = new File(outPath);
        if (f.exists()) f.delete();

        Database db = DatabaseBuilder.create(Database.FileFormat.V2016, f);

        // ---------------------------------------------------------------
        //  TABLES
        // ---------------------------------------------------------------
        Table users = new TableBuilder("Users")
            .addColumn(new ColumnBuilder("UserID", DataType.LONG).setAutoNumber(true))
            .addColumn(new ColumnBuilder("Username", DataType.TEXT))
            .addColumn(new ColumnBuilder("Password", DataType.TEXT))
            .addColumn(new ColumnBuilder("FullName", DataType.TEXT))
            .addColumn(new ColumnBuilder("Role", DataType.TEXT))
            .setPrimaryKey("UserID")
            .toTable(db);

        Table categories = new TableBuilder("Categories")
            .addColumn(new ColumnBuilder("CategoryID", DataType.LONG).setAutoNumber(true))
            .addColumn(new ColumnBuilder("CategoryName", DataType.TEXT))
            .addColumn(new ColumnBuilder("Description", DataType.TEXT))
            .setPrimaryKey("CategoryID")
            .toTable(db);

        Table suppliers = new TableBuilder("Suppliers")
            .addColumn(new ColumnBuilder("SupplierID", DataType.LONG).setAutoNumber(true))
            .addColumn(new ColumnBuilder("SupplierName", DataType.TEXT))
            .addColumn(new ColumnBuilder("ContactPerson", DataType.TEXT))
            .addColumn(new ColumnBuilder("Phone", DataType.TEXT))
            .addColumn(new ColumnBuilder("Email", DataType.TEXT))
            .addColumn(new ColumnBuilder("Address", DataType.TEXT))
            .setPrimaryKey("SupplierID")
            .toTable(db);

        Table products = new TableBuilder("Products")
            .addColumn(new ColumnBuilder("ProductID", DataType.LONG).setAutoNumber(true))
            .addColumn(new ColumnBuilder("ProductName", DataType.TEXT))
            .addColumn(new ColumnBuilder("CategoryID", DataType.LONG))
            .addColumn(new ColumnBuilder("SupplierID", DataType.LONG))
            .addColumn(new ColumnBuilder("UnitPrice", DataType.DOUBLE))
            .addColumn(new ColumnBuilder("Quantity", DataType.LONG))
            .addColumn(new ColumnBuilder("ReorderLevel", DataType.LONG))
            .addColumn(new ColumnBuilder("Barcode", DataType.TEXT))
            .setPrimaryKey("ProductID")
            .toTable(db);

        Table sales = new TableBuilder("Sales")
            .addColumn(new ColumnBuilder("SaleID", DataType.LONG).setAutoNumber(true))
            .addColumn(new ColumnBuilder("SaleDate", DataType.SHORT_DATE_TIME))
            .addColumn(new ColumnBuilder("UserID", DataType.LONG))
            .addColumn(new ColumnBuilder("TotalAmount", DataType.DOUBLE))
            .setPrimaryKey("SaleID")
            .toTable(db);

        Table saleItems = new TableBuilder("SaleItems")
            .addColumn(new ColumnBuilder("SaleItemID", DataType.LONG).setAutoNumber(true))
            .addColumn(new ColumnBuilder("SaleID", DataType.LONG))
            .addColumn(new ColumnBuilder("ProductID", DataType.LONG))
            .addColumn(new ColumnBuilder("Quantity", DataType.LONG))
            .addColumn(new ColumnBuilder("UnitPrice", DataType.DOUBLE))
            .addColumn(new ColumnBuilder("LineTotal", DataType.DOUBLE))
            .setPrimaryKey("SaleItemID")
            .toTable(db);

        // ---------------------------------------------------------------
        //  USERS
        // ---------------------------------------------------------------
        long uAdmin   = autoId(users.addRow(Column.AUTO_NUMBER, "admin",   "admin123",   "System Administrator", "Admin"));
        long uManager = autoId(users.addRow(Column.AUTO_NUMBER, "manager", "manager123", "Kamal Fernando",       "Admin"));
        long uStaff   = autoId(users.addRow(Column.AUTO_NUMBER, "staff",   "staff123",   "Nimal Perera",         "Cashier"));
        long uCashier = autoId(users.addRow(Column.AUTO_NUMBER, "cashier", "cashier123", "Sithara Jayasuriya",   "Cashier"));

        // ---------------------------------------------------------------
        //  CATEGORIES
        // ---------------------------------------------------------------
        long cGrocery  = autoId(categories.addRow(Column.AUTO_NUMBER, "Grocery",        "Rice, sugar, flour, oil and dry goods"));
        long cDairy    = autoId(categories.addRow(Column.AUTO_NUMBER, "Dairy",          "Milk, cheese, butter and yoghurt"));
        long cMeat     = autoId(categories.addRow(Column.AUTO_NUMBER, "Meat & Fish",    "Fresh chicken, meat and seafood"));
        long cPersonal = autoId(categories.addRow(Column.AUTO_NUMBER, "Personal Care",  "Toiletries and health items"));
        long cHouse    = autoId(categories.addRow(Column.AUTO_NUMBER, "Household",      "Cleaning and home products"));
        long cSnacks   = autoId(categories.addRow(Column.AUTO_NUMBER, "Snacks",         "Biscuits, chips and confectionery"));
        long cBev      = autoId(categories.addRow(Column.AUTO_NUMBER, "Beverages",      "Soft drinks, juice, tea and coffee"));
        long cBakery   = autoId(categories.addRow(Column.AUTO_NUMBER, "Bakery",         "Bread and bakery products"));

        // ---------------------------------------------------------------
        //  SUPPLIERS
        // ---------------------------------------------------------------
        long sAraliya = autoId(suppliers.addRow(Column.AUTO_NUMBER, "Araliya Foods (Pvt) Ltd", "Ruwan Silva",   "011-2345678", "sales@araliya.lk",  "No 45, Colombo 10"));
        long sHighland= autoId(suppliers.addRow(Column.AUTO_NUMBER, "Highland Dairy",          "Ishara Gunawardena","011-2987654","orders@highland.lk","Digana, Kandy"));
        long sLanka   = autoId(suppliers.addRow(Column.AUTO_NUMBER, "Lanka Sugar Company",     "Pradeep Kumara","037-2222333", "info@lankasugar.lk","Pelwatte, Buttala"));
        long sFortune = autoId(suppliers.addRow(Column.AUTO_NUMBER, "Fortune Oils",            "Nadeesha Peiris","011-2456789", "supply@fortune.lk", "Ekala, Ja-Ela"));
        long sCrysbro = autoId(suppliers.addRow(Column.AUTO_NUMBER, "Crysbro Farms",           "Sanjaya Bandara","011-4567890", "sales@crysbro.lk",  "Nittambuwa"));
        long sUnilever= autoId(suppliers.addRow(Column.AUTO_NUMBER, "Unilever Lanka",          "Dilani Fonseka","011-2300400", "trade@unilever.lk", "Grandpass, Colombo 14"));
        long sMaliban = autoId(suppliers.addRow(Column.AUTO_NUMBER, "Maliban Biscuits",        "Chathura Mendis","011-2911911", "orders@maliban.lk", "Ratmalana"));
        long sElephant= autoId(suppliers.addRow(Column.AUTO_NUMBER, "Elephant House (CCS)",    "Tharindu Alwis","011-2691234", "trade@elephant.lk", "Slave Island, Colombo 2"));

        // ---------------------------------------------------------------
        //  PRODUCTS  (some deliberately at/below reorder level)
        // ---------------------------------------------------------------
        long pRice   = autoId(products.addRow(Column.AUTO_NUMBER, "Basmati Rice 5kg",   cGrocery,  sAraliya,  2450.0, 40, 10, "4791234500011"));
        long pMilk   = autoId(products.addRow(Column.AUTO_NUMBER, "Fresh Milk 1L",      cDairy,    sHighland,  320.0,  8, 15, "4791234500028"));
        long pSugar  = autoId(products.addRow(Column.AUTO_NUMBER, "White Sugar 1kg",    cGrocery,  sLanka,     240.0, 25, 10, "4791234500035"));
        long pOil    = autoId(products.addRow(Column.AUTO_NUMBER, "Sunflower Oil 1L",   cGrocery,  sFortune,   890.0,  5, 12, "4791234500042"));
        long pChick  = autoId(products.addRow(Column.AUTO_NUMBER, "Chicken 1kg",        cMeat,     sCrysbro,  1150.0, 20,  8, "4791234500059"));
        long pPaste  = autoId(products.addRow(Column.AUTO_NUMBER, "Toothpaste 120g",    cPersonal, sUnilever,  380.0,  3, 10, "4791234500066"));
        long pDish   = autoId(products.addRow(Column.AUTO_NUMBER, "Dish Wash 500ml",    cHouse,    sUnilever,  410.0, 30, 10, "4791234500073"));
        long pBisc   = autoId(products.addRow(Column.AUTO_NUMBER, "Biscuits Pack 200g", cSnacks,   sMaliban,   150.0,  6, 20, "4791234500080"));
        long pButter = autoId(products.addRow(Column.AUTO_NUMBER, "Butter 200g",        cDairy,    sHighland,  520.0, 18, 10, "4791234500097"));
        long pCola   = autoId(products.addRow(Column.AUTO_NUMBER, "Cola 1.5L",          cBev,      sElephant,  350.0, 48, 24, "4791234500103"));
        long pSoap   = autoId(products.addRow(Column.AUTO_NUMBER, "Bath Soap 100g",     cPersonal, sUnilever,  130.0,  9, 15, "4791234500110"));
        long pBread  = autoId(products.addRow(Column.AUTO_NUMBER, "Sandwich Bread",     cBakery,   sAraliya,   160.0, 12, 20, "4791234500127"));
        long pFlour  = autoId(products.addRow(Column.AUTO_NUMBER, "Wheat Flour 1kg",    cGrocery,  sAraliya,   275.0, 35, 15, "4791234500134"));
        long pTea    = autoId(products.addRow(Column.AUTO_NUMBER, "Ceylon Tea 400g",    cBev,      sElephant,  680.0,  7, 12, "4791234500141"));
        long pFish   = autoId(products.addRow(Column.AUTO_NUMBER, "Frozen Fish 1kg",    cMeat,     sCrysbro,  1350.0, 14,  8, "4791234500158"));
        long pChips   = autoId(products.addRow(Column.AUTO_NUMBER, "Potato Chips 100g", cSnacks,   sMaliban,   220.0, 26, 15, "4791234500165"));
        long pYoghurt = autoId(products.addRow(Column.AUTO_NUMBER, "Yoghurt 4-pack",    cDairy,    sHighland,  260.0,  4, 12, "4791234500172"));
        long pShampoo = autoId(products.addRow(Column.AUTO_NUMBER, "Shampoo 180ml",     cPersonal, sUnilever,  590.0, 16, 10, "4791234500189"));

        // ---------------------------------------------------------------
        //  RELATIONSHIPS (referential integrity)
        // ---------------------------------------------------------------
        new RelationshipBuilder(categories, products)
            .addColumns("CategoryID", "CategoryID").setReferentialIntegrity().toRelationship(db);
        new RelationshipBuilder(suppliers, products)
            .addColumns("SupplierID", "SupplierID").setReferentialIntegrity().toRelationship(db);
        new RelationshipBuilder(users, sales)
            .addColumns("UserID", "UserID").setReferentialIntegrity().toRelationship(db);
        new RelationshipBuilder(sales, saleItems)
            .addColumns("SaleID", "SaleID").setReferentialIntegrity().setCascadeDeletes().toRelationship(db);
        new RelationshipBuilder(products, saleItems)
            .addColumns("ProductID", "ProductID").setReferentialIntegrity().toRelationship(db);

        // ---------------------------------------------------------------
        //  SAMPLE SALES (so the Sales report has data)
        // ---------------------------------------------------------------
        recordSale(sales, saleItems, uStaff,   date(2026, 7, 1, 9, 15),
            new long[]{pRice, pMilk, pBisc}, new int[]{2, 3, 4}, new double[]{2450, 320, 150});
        recordSale(sales, saleItems, uCashier, date(2026, 7, 1, 14, 40),
            new long[]{pChick, pOil}, new int[]{1, 2}, new double[]{1150, 890});
        recordSale(sales, saleItems, uStaff,   date(2026, 7, 2, 10, 5),
            new long[]{pCola, pChips, pShampoo}, new int[]{6, 3, 1}, new double[]{350, 220, 590});
        recordSale(sales, saleItems, uCashier, date(2026, 7, 3, 17, 22),
            new long[]{pSugar, pFlour, pButter}, new int[]{2, 1, 2}, new double[]{240, 275, 520});
        recordSale(sales, saleItems, uStaff,   date(2026, 7, 4, 11, 50),
            new long[]{pTea, pBread, pMilk}, new int[]{1, 2, 2}, new double[]{680, 160, 320});
        recordSale(sales, saleItems, uCashier, date(2026, 7, 5, 16, 10),
            new long[]{pFish, pRice}, new int[]{1, 1}, new double[]{1350, 2450});

        db.close();
        System.out.println("Built " + outPath + " successfully.");
    }

    static void recordSale(Table sales, Table saleItems, long userId, Date when,
                           long[] productIds, int[] qtys, double[] prices) throws Exception {
        double total = 0;
        for (int i = 0; i < productIds.length; i++) total += qtys[i] * prices[i];
        long saleId = autoId(sales.addRow(Column.AUTO_NUMBER, when, userId, total));
        for (int i = 0; i < productIds.length; i++) {
            double line = qtys[i] * prices[i];
            saleItems.addRow(Column.AUTO_NUMBER, saleId, productIds[i], qtys[i], prices[i], line);
        }
    }
}
