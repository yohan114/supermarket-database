Option Strict Off

Imports System
Imports System.Data
Imports System.Data.OleDb
Imports System.IO
Imports System.Windows.Forms

' =============================================================
'  modDB
'  Central data-access module for the SuperMart Inventory
'  Management System.  It handles:
'    - the connection string to the Microsoft Access database
'    - creating the database + tables + relationships + sample
'      data automatically on the very first run
'    - every SQL query the forms need (login, product CRUD,
'      category / supplier CRUD, search, sales and reports)
'
'  Database file: SupermarketDB.accdb (sits beside the program).
'  Tables: Users, Categories, Suppliers, Products, Sales, SaleItems
' =============================================================
Module modDB

    ' ---- database location + connection string ----
    Public ReadOnly DbPath As String =
        Path.Combine(Application.StartupPath, "SupermarketDB.accdb")

    Public ReadOnly ConnStr As String =
        "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & DbPath & ";"

    ' ---- details of the user who is currently logged in ----
    Public CurrentUserId As Integer = 0
    Public CurrentUserName As String = ""
    Public CurrentFullName As String = ""
    Public CurrentRole As String = ""

    Public Function IsAdmin() As Boolean
        Return String.Equals(CurrentRole, "Admin", StringComparison.OrdinalIgnoreCase)
    End Function

    ' =========================================================
    '  Program entry point
    ' =========================================================
    <STAThread()>
    Public Sub Main()
        Try
            EnsureDatabase()
        Catch ex As Exception
            MessageBox.Show(
                "Could not open or create the database." & vbCrLf & vbCrLf &
                ex.Message & vbCrLf & vbCrLf &
                "Please make sure Microsoft Access (or the free 'Access Database Engine 2016') is installed.",
                "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End Try

        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)
        Application.Run(New frmLogin())
    End Sub

    ' =========================================================
    '  First-run setup: create the file, the tables, the
    '  relationships and a starter set of sample data.
    ' =========================================================
    Public Sub EnsureDatabase()

        ' 1) Create the .accdb file itself if it is not there yet.
        If Not File.Exists(DbPath) Then
            Try
                Dim cat As Object = CreateObject("ADOX.Catalog")
                cat.Create(ConnStr)
                cat = Nothing
            Catch
                Throw New Exception(
                    "The database file was not found and could not be created automatically." & vbCrLf &
                    "Please open Microsoft Access, create a blank database named 'SupermarketDB.accdb'," & vbCrLf &
                    "and save it in this folder:" & vbCrLf & DbPath)
            End Try
        End If

        Using cn As New OleDbConnection(ConnStr)
            cn.Open()

            ' 2) Create the tables if they do not exist.
            If Not TableExists(cn, "Users") Then
                RunSQL(cn, "CREATE TABLE Users (" &
                           "UserID AUTOINCREMENT PRIMARY KEY, " &
                           "Username TEXT(50), [Password] TEXT(50), " &
                           "FullName TEXT(80), Role TEXT(20))")
                RunSQL(cn, "INSERT INTO Users (Username, [Password], FullName, Role) VALUES ('admin', 'admin123', 'System Administrator', 'Admin')")
                RunSQL(cn, "INSERT INTO Users (Username, [Password], FullName, Role) VALUES ('manager', 'manager123', 'Kamal Fernando', 'Admin')")
                RunSQL(cn, "INSERT INTO Users (Username, [Password], FullName, Role) VALUES ('staff', 'staff123', 'Nimal Perera', 'Cashier')")
                RunSQL(cn, "INSERT INTO Users (Username, [Password], FullName, Role) VALUES ('cashier', 'cashier123', 'Sithara Jayasuriya', 'Cashier')")
            End If

            If Not TableExists(cn, "Categories") Then
                RunSQL(cn, "CREATE TABLE Categories (" &
                           "CategoryID AUTOINCREMENT PRIMARY KEY, " &
                           "CategoryName TEXT(50), [Description] TEXT(150))")
                InsertCategory(cn, "Grocery", "Rice, sugar, flour, oil and dry goods")
                InsertCategory(cn, "Dairy", "Milk, cheese, butter and yoghurt")
                InsertCategory(cn, "Meat & Fish", "Fresh chicken, meat and seafood")
                InsertCategory(cn, "Personal Care", "Toiletries and health items")
                InsertCategory(cn, "Household", "Cleaning and home products")
                InsertCategory(cn, "Snacks", "Biscuits, chips and confectionery")
                InsertCategory(cn, "Beverages", "Soft drinks, juice, tea and coffee")
                InsertCategory(cn, "Bakery", "Bread and bakery products")
            End If

            If Not TableExists(cn, "Suppliers") Then
                RunSQL(cn, "CREATE TABLE Suppliers (" &
                           "SupplierID AUTOINCREMENT PRIMARY KEY, " &
                           "SupplierName TEXT(80), ContactPerson TEXT(60), " &
                           "Phone TEXT(20), Email TEXT(80), [Address] TEXT(150))")
                InsertSupplier(cn, "Araliya Foods (Pvt) Ltd", "Ruwan Silva", "011-2345678", "sales@araliya.lk", "No 45, Colombo 10")
                InsertSupplier(cn, "Highland Dairy", "Ishara Gunawardena", "011-2987654", "orders@highland.lk", "Digana, Kandy")
                InsertSupplier(cn, "Lanka Sugar Company", "Pradeep Kumara", "037-2222333", "info@lankasugar.lk", "Pelwatte, Buttala")
                InsertSupplier(cn, "Fortune Oils", "Nadeesha Peiris", "011-2456789", "supply@fortune.lk", "Ekala, Ja-Ela")
                InsertSupplier(cn, "Crysbro Farms", "Sanjaya Bandara", "011-4567890", "sales@crysbro.lk", "Nittambuwa")
                InsertSupplier(cn, "Unilever Lanka", "Dilani Fonseka", "011-2300400", "trade@unilever.lk", "Grandpass, Colombo 14")
                InsertSupplier(cn, "Maliban Biscuits", "Chathura Mendis", "011-2911911", "orders@maliban.lk", "Ratmalana")
                InsertSupplier(cn, "Elephant House (CCS)", "Tharindu Alwis", "011-2691234", "trade@elephant.lk", "Slave Island, Colombo 2")
            End If

            If Not TableExists(cn, "Products") Then
                RunSQL(cn, "CREATE TABLE Products (" &
                           "ProductID AUTOINCREMENT PRIMARY KEY, " &
                           "ProductName TEXT(100), CategoryID LONG, SupplierID LONG, " &
                           "UnitPrice DOUBLE, Quantity LONG, ReorderLevel LONG, Barcode TEXT(30))")

                ' A few items are placed below their reorder level on
                ' purpose, so the Low-Stock report has data to show.
                InsertProduct(cn, "Basmati Rice 5kg", "Grocery", "Araliya Foods (Pvt) Ltd", 2450, 40, 10, "4791234500011")
                InsertProduct(cn, "Fresh Milk 1L", "Dairy", "Highland Dairy", 320, 8, 15, "4791234500028")
                InsertProduct(cn, "White Sugar 1kg", "Grocery", "Lanka Sugar Company", 240, 25, 10, "4791234500035")
                InsertProduct(cn, "Sunflower Oil 1L", "Grocery", "Fortune Oils", 890, 5, 12, "4791234500042")
                InsertProduct(cn, "Chicken 1kg", "Meat & Fish", "Crysbro Farms", 1150, 20, 8, "4791234500059")
                InsertProduct(cn, "Toothpaste 120g", "Personal Care", "Unilever Lanka", 380, 3, 10, "4791234500066")
                InsertProduct(cn, "Dish Wash 500ml", "Household", "Unilever Lanka", 410, 30, 10, "4791234500073")
                InsertProduct(cn, "Biscuits Pack 200g", "Snacks", "Maliban Biscuits", 150, 6, 20, "4791234500080")
                InsertProduct(cn, "Butter 200g", "Dairy", "Highland Dairy", 520, 18, 10, "4791234500097")
                InsertProduct(cn, "Cola 1.5L", "Beverages", "Elephant House (CCS)", 350, 48, 24, "4791234500103")
                InsertProduct(cn, "Bath Soap 100g", "Personal Care", "Unilever Lanka", 130, 9, 15, "4791234500110")
                InsertProduct(cn, "Sandwich Bread", "Bakery", "Araliya Foods (Pvt) Ltd", 160, 12, 20, "4791234500127")
                InsertProduct(cn, "Wheat Flour 1kg", "Grocery", "Araliya Foods (Pvt) Ltd", 275, 35, 15, "4791234500134")
                InsertProduct(cn, "Ceylon Tea 400g", "Beverages", "Elephant House (CCS)", 680, 7, 12, "4791234500141")
                InsertProduct(cn, "Frozen Fish 1kg", "Meat & Fish", "Crysbro Farms", 1350, 14, 8, "4791234500158")
                InsertProduct(cn, "Potato Chips 100g", "Snacks", "Maliban Biscuits", 220, 26, 15, "4791234500165")
                InsertProduct(cn, "Yoghurt 4-pack", "Dairy", "Highland Dairy", 260, 4, 12, "4791234500172")
                InsertProduct(cn, "Shampoo 180ml", "Personal Care", "Unilever Lanka", 590, 16, 10, "4791234500189")
            End If

            If Not TableExists(cn, "Sales") Then
                RunSQL(cn, "CREATE TABLE Sales (" &
                           "SaleID AUTOINCREMENT PRIMARY KEY, " &
                           "SaleDate DATETIME, UserID LONG, TotalAmount DOUBLE)")
            End If

            If Not TableExists(cn, "SaleItems") Then
                RunSQL(cn, "CREATE TABLE SaleItems (" &
                           "SaleItemID AUTOINCREMENT PRIMARY KEY, " &
                           "SaleID LONG, ProductID LONG, Quantity LONG, " &
                           "UnitPrice DOUBLE, LineTotal DOUBLE)")
            End If

            ' 3) Create the relationships (foreign keys). Wrapped in
            '    try/catch because they only need to be added once and
            '    a re-run would otherwise raise "already exists".
            AddRelationship(cn, "Products", "CategoryID", "Categories", "CategoryID")
            AddRelationship(cn, "Products", "SupplierID", "Suppliers", "SupplierID")
            AddRelationship(cn, "Sales", "UserID", "Users", "UserID")
            AddRelationship(cn, "SaleItems", "SaleID", "Sales", "SaleID")
            AddRelationship(cn, "SaleItems", "ProductID", "Products", "ProductID")
        End Using
    End Sub

    ' =========================================================
    '  Small internal helpers used only by EnsureDatabase
    ' =========================================================
    Private Function TableExists(cn As OleDbConnection, tableName As String) As Boolean
        Dim schema As DataTable = cn.GetOleDbSchemaTable(
            OleDbSchemaGuid.Tables, New Object() {Nothing, Nothing, tableName, "TABLE"})
        Return (schema IsNot Nothing) AndAlso (schema.Rows.Count > 0)
    End Function

    Private Sub RunSQL(cn As OleDbConnection, sql As String)
        Using cmd As New OleDbCommand(sql, cn)
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    ' Adds a foreign-key relationship if it is not already present.
    Private Sub AddRelationship(cn As OleDbConnection, childTable As String, childCol As String,
                                parentTable As String, parentCol As String)
        Try
            RunSQL(cn, "ALTER TABLE [" & childTable & "] ADD CONSTRAINT " &
                       "fk_" & childTable & "_" & childCol &
                       " FOREIGN KEY ([" & childCol & "]) REFERENCES [" & parentTable & "] ([" & parentCol & "])")
        Catch
            ' Relationship already exists - ignore.
        End Try
    End Sub

    Private Sub InsertCategory(cn As OleDbConnection, name As String, desc As String)
        Using cmd As New OleDbCommand("INSERT INTO Categories (CategoryName, [Description]) VALUES (?, ?)", cn)
            cmd.Parameters.AddWithValue("?", name)
            cmd.Parameters.AddWithValue("?", desc)
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Private Sub InsertSupplier(cn As OleDbConnection, name As String, contact As String,
                               phone As String, email As String, addr As String)
        Using cmd As New OleDbCommand(
            "INSERT INTO Suppliers (SupplierName, ContactPerson, Phone, Email, [Address]) VALUES (?, ?, ?, ?, ?)", cn)
            cmd.Parameters.AddWithValue("?", name)
            cmd.Parameters.AddWithValue("?", contact)
            cmd.Parameters.AddWithValue("?", phone)
            cmd.Parameters.AddWithValue("?", email)
            cmd.Parameters.AddWithValue("?", addr)
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    ' Looks up an ID by name (used to link products to their
    ' category / supplier while loading the sample data).
    Private Function LookupId(cn As OleDbConnection, table As String, idCol As String,
                              nameCol As String, nameVal As String) As Integer
        Using cmd As New OleDbCommand("SELECT " & idCol & " FROM " & table & " WHERE " & nameCol & " = ?", cn)
            cmd.Parameters.AddWithValue("?", nameVal)
            Dim o As Object = cmd.ExecuteScalar()
            If o Is Nothing OrElse o Is DBNull.Value Then Return 0
            Return Convert.ToInt32(o)
        End Using
    End Function

    Private Sub InsertProduct(cn As OleDbConnection, name As String, categoryName As String,
                              supplierName As String, price As Double, qty As Integer,
                              reorder As Integer, barcode As String)
        Dim catId As Integer = LookupId(cn, "Categories", "CategoryID", "CategoryName", categoryName)
        Dim supId As Integer = LookupId(cn, "Suppliers", "SupplierID", "SupplierName", supplierName)
        Using cmd As New OleDbCommand(
            "INSERT INTO Products (ProductName, CategoryID, SupplierID, UnitPrice, Quantity, ReorderLevel, Barcode) " &
            "VALUES (?, ?, ?, ?, ?, ?, ?)", cn)
            cmd.Parameters.AddWithValue("?", name)
            cmd.Parameters.AddWithValue("?", catId)
            cmd.Parameters.AddWithValue("?", supId)
            cmd.Parameters.AddWithValue("?", price)
            cmd.Parameters.AddWithValue("?", qty)
            cmd.Parameters.AddWithValue("?", reorder)
            cmd.Parameters.AddWithValue("?", barcode)
            cmd.ExecuteNonQuery()
        End Using
    End Sub

    ' =========================================================
    '  LOGIN
    ' =========================================================
    Public Function Login(username As String, password As String) As Boolean
        Using cn As New OleDbConnection(ConnStr)
            Using cmd As New OleDbCommand(
                "SELECT UserID, Username, FullName, Role FROM Users WHERE Username = ? AND [Password] = ?", cn)
                cmd.Parameters.AddWithValue("?", username)
                cmd.Parameters.AddWithValue("?", password)
                cn.Open()
                Using r As OleDbDataReader = cmd.ExecuteReader()
                    If r.Read() Then
                        CurrentUserId = Convert.ToInt32(r("UserID"))
                        CurrentUserName = r("Username").ToString()
                        CurrentFullName = r("FullName").ToString()
                        CurrentRole = r("Role").ToString()
                        Return True
                    End If
                End Using
            End Using
        End Using
        Return False
    End Function

    ' =========================================================
    '  PRODUCTS
    ' =========================================================

    ' Products joined with their category + supplier names (for grids).
    ' CategoryID / SupplierID are included (hidden in the grid) so the
    ' management screen can pre-select the right combo-box entries.
    Public Function GetProducts() As DataTable
        Return Query(
            "SELECT p.ProductID, p.ProductName, p.CategoryID, c.CategoryName, " &
            "p.SupplierID, s.SupplierName, p.UnitPrice, p.Quantity, p.ReorderLevel, p.Barcode " &
            "FROM (Products p LEFT JOIN Categories c ON p.CategoryID = c.CategoryID) " &
            "LEFT JOIN Suppliers s ON p.SupplierID = s.SupplierID " &
            "ORDER BY p.ProductID")
    End Function

    Public Function SearchProducts(keyword As String) As DataTable
        Dim dt As New DataTable()
        Using cn As New OleDbConnection(ConnStr)
            Using cmd As New OleDbCommand(
                "SELECT p.ProductID, p.ProductName, c.CategoryName, s.SupplierName, " &
                "p.UnitPrice, p.Quantity, p.ReorderLevel, p.Barcode " &
                "FROM (Products p LEFT JOIN Categories c ON p.CategoryID = c.CategoryID) " &
                "LEFT JOIN Suppliers s ON p.SupplierID = s.SupplierID " &
                "WHERE p.ProductName LIKE ? OR c.CategoryName LIKE ? OR s.SupplierName LIKE ? OR p.Barcode LIKE ? " &
                "ORDER BY p.ProductName", cn)
                Dim pattern As String = "%" & keyword & "%"
                cmd.Parameters.AddWithValue("?", pattern)
                cmd.Parameters.AddWithValue("?", pattern)
                cmd.Parameters.AddWithValue("?", pattern)
                cmd.Parameters.AddWithValue("?", pattern)
                cn.Open()
                Using da As New OleDbDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        Return dt
    End Function

    Public Function GetLowStock() As DataTable
        Return Query(
            "SELECT p.ProductID, p.ProductName, c.CategoryName, s.SupplierName, " &
            "p.UnitPrice, p.Quantity, p.ReorderLevel " &
            "FROM (Products p LEFT JOIN Categories c ON p.CategoryID = c.CategoryID) " &
            "LEFT JOIN Suppliers s ON p.SupplierID = s.SupplierID " &
            "WHERE p.Quantity <= p.ReorderLevel ORDER BY p.Quantity ASC")
    End Function

    Public Sub AddProduct(name As String, categoryId As Integer, supplierId As Integer,
                          price As Double, qty As Integer, reorder As Integer, barcode As String)
        Using cn As New OleDbConnection(ConnStr)
            Using cmd As New OleDbCommand(
                "INSERT INTO Products (ProductName, CategoryID, SupplierID, UnitPrice, Quantity, ReorderLevel, Barcode) " &
                "VALUES (?, ?, ?, ?, ?, ?, ?)", cn)
                cmd.Parameters.AddWithValue("?", name)
                cmd.Parameters.AddWithValue("?", categoryId)
                cmd.Parameters.AddWithValue("?", supplierId)
                cmd.Parameters.AddWithValue("?", price)
                cmd.Parameters.AddWithValue("?", qty)
                cmd.Parameters.AddWithValue("?", reorder)
                cmd.Parameters.AddWithValue("?", barcode)
                cn.Open()
                cmd.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    Public Sub UpdateProduct(id As Integer, name As String, categoryId As Integer, supplierId As Integer,
                             price As Double, qty As Integer, reorder As Integer, barcode As String)
        Using cn As New OleDbConnection(ConnStr)
            Using cmd As New OleDbCommand(
                "UPDATE Products SET ProductName = ?, CategoryID = ?, SupplierID = ?, " &
                "UnitPrice = ?, Quantity = ?, ReorderLevel = ?, Barcode = ? WHERE ProductID = ?", cn)
                cmd.Parameters.AddWithValue("?", name)
                cmd.Parameters.AddWithValue("?", categoryId)
                cmd.Parameters.AddWithValue("?", supplierId)
                cmd.Parameters.AddWithValue("?", price)
                cmd.Parameters.AddWithValue("?", qty)
                cmd.Parameters.AddWithValue("?", reorder)
                cmd.Parameters.AddWithValue("?", barcode)
                cmd.Parameters.AddWithValue("?", id)
                cn.Open()
                cmd.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    Public Sub DeleteProduct(id As Integer)
        Using cn As New OleDbConnection(ConnStr)
            Using cmd As New OleDbCommand("DELETE FROM Products WHERE ProductID = ?", cn)
                cmd.Parameters.AddWithValue("?", id)
                cn.Open()
                cmd.ExecuteNonQuery()
            End Using
        End Using
    End Sub

    ' =========================================================
    '  CATEGORIES
    ' =========================================================
    Public Function GetCategories() As DataTable
        Return Query("SELECT CategoryID, CategoryName, [Description] FROM Categories ORDER BY CategoryName")
    End Function

    Public Sub AddCategory(name As String, description As String)
        ExecNonQuery("INSERT INTO Categories (CategoryName, [Description]) VALUES (?, ?)",
                     New Object() {name, description})
    End Sub

    Public Sub UpdateCategory(id As Integer, name As String, description As String)
        ExecNonQuery("UPDATE Categories SET CategoryName = ?, [Description] = ? WHERE CategoryID = ?",
                     New Object() {name, description, id})
    End Sub

    Public Sub DeleteCategory(id As Integer)
        ExecNonQuery("DELETE FROM Categories WHERE CategoryID = ?", New Object() {id})
    End Sub

    ' =========================================================
    '  SUPPLIERS
    ' =========================================================
    Public Function GetSuppliers() As DataTable
        Return Query("SELECT SupplierID, SupplierName, ContactPerson, Phone, Email, [Address] " &
                     "FROM Suppliers ORDER BY SupplierName")
    End Function

    Public Sub AddSupplier(name As String, contact As String, phone As String, email As String, addr As String)
        ExecNonQuery("INSERT INTO Suppliers (SupplierName, ContactPerson, Phone, Email, [Address]) VALUES (?, ?, ?, ?, ?)",
                     New Object() {name, contact, phone, email, addr})
    End Sub

    Public Sub UpdateSupplier(id As Integer, name As String, contact As String, phone As String, email As String, addr As String)
        ExecNonQuery("UPDATE Suppliers SET SupplierName = ?, ContactPerson = ?, Phone = ?, Email = ?, [Address] = ? WHERE SupplierID = ?",
                     New Object() {name, contact, phone, email, addr, id})
    End Sub

    Public Sub DeleteSupplier(id As Integer)
        ExecNonQuery("DELETE FROM Suppliers WHERE SupplierID = ?", New Object() {id})
    End Sub

    ' =========================================================
    '  SALES  (records a sale + its lines and reduces the stock)
    ' =========================================================
    ' cart: a DataTable with columns ProductID, ProductName, Quantity, UnitPrice, LineTotal
    Public Function RecordSale(userId As Integer, cart As DataTable) As Integer
        Dim newSaleId As Integer = 0
        Using cn As New OleDbConnection(ConnStr)
            cn.Open()
            Dim tx As OleDbTransaction = cn.BeginTransaction()
            Try
                ' total
                Dim total As Double = 0
                For Each row As DataRow In cart.Rows
                    total += Convert.ToDouble(row("LineTotal"))
                Next

                ' 1) header row in Sales
                Using cmd As New OleDbCommand(
                    "INSERT INTO Sales (SaleDate, UserID, TotalAmount) VALUES (?, ?, ?)", cn, tx)
                    cmd.Parameters.AddWithValue("?", DateTime.Now)
                    cmd.Parameters.AddWithValue("?", userId)
                    cmd.Parameters.AddWithValue("?", total)
                    cmd.ExecuteNonQuery()
                End Using

                ' 2) read back the new SaleID
                Using idCmd As New OleDbCommand("SELECT @@IDENTITY", cn, tx)
                    newSaleId = Convert.ToInt32(idCmd.ExecuteScalar())
                End Using

                ' 3) one row in SaleItems per cart line + reduce stock
                For Each row As DataRow In cart.Rows
                    Dim pid As Integer = Convert.ToInt32(row("ProductID"))
                    Dim qty As Integer = Convert.ToInt32(row("Quantity"))
                    Dim price As Double = Convert.ToDouble(row("UnitPrice"))
                    Dim line As Double = Convert.ToDouble(row("LineTotal"))

                    Using cmd As New OleDbCommand(
                        "INSERT INTO SaleItems (SaleID, ProductID, Quantity, UnitPrice, LineTotal) VALUES (?, ?, ?, ?, ?)", cn, tx)
                        cmd.Parameters.AddWithValue("?", newSaleId)
                        cmd.Parameters.AddWithValue("?", pid)
                        cmd.Parameters.AddWithValue("?", qty)
                        cmd.Parameters.AddWithValue("?", price)
                        cmd.Parameters.AddWithValue("?", line)
                        cmd.ExecuteNonQuery()
                    End Using

                    Using cmd As New OleDbCommand(
                        "UPDATE Products SET Quantity = Quantity - ? WHERE ProductID = ?", cn, tx)
                        cmd.Parameters.AddWithValue("?", qty)
                        cmd.Parameters.AddWithValue("?", pid)
                        cmd.ExecuteNonQuery()
                    End Using
                Next

                tx.Commit()
            Catch ex As Exception
                tx.Rollback()
                Throw
            End Try
        End Using
        Return newSaleId
    End Function

    ' Sales header list for a date range (joined with the cashier's name).
    Public Function GetSalesSummary(fromDate As DateTime, toDate As DateTime) As DataTable
        Dim dt As New DataTable()
        Using cn As New OleDbConnection(ConnStr)
            Using cmd As New OleDbCommand(
                "SELECT s.SaleID, s.SaleDate, u.FullName, s.TotalAmount " &
                "FROM Sales s INNER JOIN Users u ON s.UserID = u.UserID " &
                "WHERE s.SaleDate >= ? AND s.SaleDate < ? " &
                "ORDER BY s.SaleDate", cn)
                cmd.Parameters.AddWithValue("?", fromDate)
                cmd.Parameters.AddWithValue("?", toDate)
                cn.Open()
                Using da As New OleDbDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        Return dt
    End Function

    ' Product-wise sales totals for a date range (decision support).
    Public Function GetProductSales(fromDate As DateTime, toDate As DateTime) As DataTable
        Dim dt As New DataTable()
        Using cn As New OleDbConnection(ConnStr)
            Using cmd As New OleDbCommand(
                "SELECT p.ProductName, SUM(si.Quantity) AS QtySold, SUM(si.LineTotal) AS Revenue " &
                "FROM (SaleItems si INNER JOIN Products p ON si.ProductID = p.ProductID) " &
                "INNER JOIN Sales s ON si.SaleID = s.SaleID " &
                "WHERE s.SaleDate >= ? AND s.SaleDate < ? " &
                "GROUP BY p.ProductName ORDER BY SUM(si.LineTotal) DESC", cn)
                cmd.Parameters.AddWithValue("?", fromDate)
                cmd.Parameters.AddWithValue("?", toDate)
                cn.Open()
                Using da As New OleDbDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        Return dt
    End Function

    ' =========================================================
    '  Generic helpers
    ' =========================================================

    ' Run a SELECT and return the results as a DataTable.
    Private Function Query(sql As String) As DataTable
        Dim dt As New DataTable()
        Using cn As New OleDbConnection(ConnStr)
            Using da As New OleDbDataAdapter(sql, cn)
                da.Fill(dt)
            End Using
        End Using
        Return dt
    End Function

    ' Run an INSERT / UPDATE / DELETE with positional parameters.
    Private Sub ExecNonQuery(sql As String, params As Object())
        Using cn As New OleDbConnection(ConnStr)
            Using cmd As New OleDbCommand(sql, cn)
                For Each p As Object In params
                    cmd.Parameters.AddWithValue("?", p)
                Next
                cn.Open()
                cmd.ExecuteNonQuery()
            End Using
        End Using
    End Sub

End Module
