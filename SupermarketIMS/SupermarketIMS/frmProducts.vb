Imports System
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

' =============================================================
'  frmProducts - Add / Update / Delete products.
'  Category and Supplier are chosen from drop-down lists that
'  are filled from the Categories and Suppliers tables, which
'  demonstrates the one-to-many relationships in the database.
' =============================================================
Public Class frmProducts
    Inherits Form

    Private dgv As DataGridView
    Private txtName, txtPrice, txtQty, txtReorder, txtBarcode As TextBox
    Private cboCategory, cboSupplier As ComboBox
    Private btnAdd, btnUpdate, btnDelete, btnClear As Button
    Private selectedId As Integer = -1

    Public Sub New()
        BuildUI()
        LoadCombos()
        LoadGrid()
    End Sub

    Private Sub BuildUI()
        Me.Text = "Manage Products"
        Me.Size = New Size(900, 600)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.BackColor = Color.White

        Dim header As New Label() With {
            .Text = "Product Management", .Dock = DockStyle.Top, .Height = 45,
            .Font = New Font("Segoe UI", 12, FontStyle.Bold), .ForeColor = Color.White,
            .BackColor = Color.FromArgb(0, 90, 158), .TextAlign = ContentAlignment.MiddleCenter}
        Me.Controls.Add(header)

        AddLabel("Product Name:", 30, 70)
        txtName = AddTextBox(150, 67, 280)
        AddLabel("Category:", 30, 110)
        cboCategory = AddCombo(150, 107, 280)
        AddLabel("Supplier:", 30, 150)
        cboSupplier = AddCombo(150, 147, 280)
        AddLabel("Barcode:", 30, 190)
        txtBarcode = AddTextBox(150, 187, 280)

        AddLabel("Unit Price (LKR):", 470, 70)
        txtPrice = AddTextBox(600, 67, 250)
        AddLabel("Quantity:", 470, 110)
        txtQty = AddTextBox(600, 107, 250)
        AddLabel("Reorder Level:", 470, 150)
        txtReorder = AddTextBox(600, 147, 250)

        btnAdd = AddButton("Add", 150, 235, Color.FromArgb(46, 139, 87))
        btnUpdate = AddButton("Update", 270, 235, Color.FromArgb(0, 120, 215))
        btnDelete = AddButton("Delete", 390, 235, Color.FromArgb(200, 70, 70))
        btnClear = AddButton("Clear", 510, 235, Color.Gray)

        AddHandler btnAdd.Click, AddressOf btnAdd_Click
        AddHandler btnUpdate.Click, AddressOf btnUpdate_Click
        AddHandler btnDelete.Click, AddressOf btnDelete_Click
        AddHandler btnClear.Click, Sub() ClearInputs()

        dgv = New DataGridView() With {
            .Location = New Point(30, 290), .Size = New Size(820, 265),
            .ReadOnly = True, .AllowUserToAddRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            .MultiSelect = False, .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .BackgroundColor = Color.White, .BorderStyle = BorderStyle.FixedSingle}
        AddHandler dgv.CellClick, AddressOf dgv_CellClick
        Me.Controls.Add(dgv)
    End Sub

    ' ---- small UI helpers ----
    Private Sub AddLabel(text As String, x As Integer, y As Integer)
        Me.Controls.Add(New Label() With {.Text = text, .Location = New Point(x, y + 3), .AutoSize = True})
    End Sub
    Private Function AddTextBox(x As Integer, y As Integer, w As Integer) As TextBox
        Dim t As New TextBox() With {.Location = New Point(x, y), .Size = New Size(w, 25)}
        Me.Controls.Add(t)
        Return t
    End Function
    Private Function AddCombo(x As Integer, y As Integer, w As Integer) As ComboBox
        Dim c As New ComboBox() With {.Location = New Point(x, y), .Size = New Size(w, 25),
            .DropDownStyle = ComboBoxStyle.DropDownList}
        Me.Controls.Add(c)
        Return c
    End Function
    Private Function AddButton(text As String, x As Integer, y As Integer, c As Color) As Button
        Dim b As New Button() With {.Text = text, .Location = New Point(x, y), .Size = New Size(100, 35),
            .FlatStyle = FlatStyle.Flat, .BackColor = c, .ForeColor = Color.White}
        Me.Controls.Add(b)
        Return b
    End Function

    ' ---- fill the category / supplier drop-downs ----
    Private Sub LoadCombos()
        Try
            cboCategory.DataSource = modDB.GetCategories()
            cboCategory.DisplayMember = "CategoryName"
            cboCategory.ValueMember = "CategoryID"
            cboCategory.SelectedIndex = -1

            cboSupplier.DataSource = modDB.GetSuppliers()
            cboSupplier.DisplayMember = "SupplierName"
            cboSupplier.ValueMember = "SupplierID"
            cboSupplier.SelectedIndex = -1
        Catch ex As Exception
            MessageBox.Show("Could not load categories / suppliers: " & ex.Message)
        End Try
    End Sub

    ' ---- load / refresh the grid from the database ----
    Private Sub LoadGrid()
        Try
            dgv.DataSource = modDB.GetProducts()
            If dgv.Columns.Contains("ProductID") Then dgv.Columns("ProductID").HeaderText = "ID"
            If dgv.Columns.Contains("CategoryID") Then dgv.Columns("CategoryID").Visible = False
            If dgv.Columns.Contains("SupplierID") Then dgv.Columns("SupplierID").Visible = False
            If dgv.Columns.Contains("CategoryName") Then dgv.Columns("CategoryName").HeaderText = "Category"
            If dgv.Columns.Contains("SupplierName") Then dgv.Columns("SupplierName").HeaderText = "Supplier"
            If dgv.Columns.Contains("UnitPrice") Then dgv.Columns("UnitPrice").DefaultCellStyle.Format = "N2"
        Catch ex As Exception
            MessageBox.Show("Could not load products: " & ex.Message)
        End Try
    End Sub

    Private Sub dgv_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 Then Return
        Dim row As DataRow = CType(dgv.Rows(e.RowIndex).DataBoundItem, DataRowView).Row
        selectedId = CInt(row("ProductID"))
        txtName.Text = row("ProductName").ToString()
        txtBarcode.Text = row("Barcode").ToString()
        txtPrice.Text = row("UnitPrice").ToString()
        txtQty.Text = row("Quantity").ToString()
        txtReorder.Text = row("ReorderLevel").ToString()
        If Not IsDBNull(row("CategoryID")) Then cboCategory.SelectedValue = CInt(row("CategoryID"))
        If Not IsDBNull(row("SupplierID")) Then cboSupplier.SelectedValue = CInt(row("SupplierID"))
    End Sub

    Private Function ValidateInput(ByRef price As Double, ByRef qty As Integer,
                                   ByRef reorder As Integer, ByRef catId As Integer, ByRef supId As Integer) As Boolean
        If txtName.Text.Trim() = "" Then
            MessageBox.Show("Please enter a product name.") : Return False
        End If
        If cboCategory.SelectedValue Is Nothing Then
            MessageBox.Show("Please choose a category.") : Return False
        End If
        If cboSupplier.SelectedValue Is Nothing Then
            MessageBox.Show("Please choose a supplier.") : Return False
        End If
        If Not Double.TryParse(txtPrice.Text.Trim(), price) OrElse price < 0 Then
            MessageBox.Show("Unit price must be a valid number.") : Return False
        End If
        If Not Integer.TryParse(txtQty.Text.Trim(), qty) OrElse qty < 0 Then
            MessageBox.Show("Quantity must be a whole number.") : Return False
        End If
        If Not Integer.TryParse(txtReorder.Text.Trim(), reorder) OrElse reorder < 0 Then
            MessageBox.Show("Reorder level must be a whole number.") : Return False
        End If
        catId = CInt(cboCategory.SelectedValue)
        supId = CInt(cboSupplier.SelectedValue)
        Return True
    End Function

    Private Sub btnAdd_Click(sender As Object, e As EventArgs)
        Dim price As Double, qty As Integer, reorder As Integer, catId As Integer, supId As Integer
        If Not ValidateInput(price, qty, reorder, catId, supId) Then Return
        Try
            modDB.AddProduct(txtName.Text.Trim(), catId, supId, price, qty, reorder, txtBarcode.Text.Trim())
            MessageBox.Show("Product added successfully.")
            LoadGrid()
            ClearInputs()
        Catch ex As Exception
            MessageBox.Show("Could not add product: " & ex.Message)
        End Try
    End Sub

    Private Sub btnUpdate_Click(sender As Object, e As EventArgs)
        If selectedId < 0 Then
            MessageBox.Show("Please select a product from the list first.") : Return
        End If
        Dim price As Double, qty As Integer, reorder As Integer, catId As Integer, supId As Integer
        If Not ValidateInput(price, qty, reorder, catId, supId) Then Return
        Try
            modDB.UpdateProduct(selectedId, txtName.Text.Trim(), catId, supId, price, qty, reorder, txtBarcode.Text.Trim())
            MessageBox.Show("Product updated successfully.")
            LoadGrid()
            ClearInputs()
        Catch ex As Exception
            MessageBox.Show("Could not update product: " & ex.Message)
        End Try
    End Sub

    Private Sub btnDelete_Click(sender As Object, e As EventArgs)
        If selectedId < 0 Then
            MessageBox.Show("Please select a product from the list first.") : Return
        End If
        If MessageBox.Show("Delete this product?", "Confirm",
                           MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            Try
                modDB.DeleteProduct(selectedId)
                LoadGrid()
                ClearInputs()
            Catch ex As Exception
                MessageBox.Show("Could not delete product: " & ex.Message)
            End Try
        End If
    End Sub

    Private Sub ClearInputs()
        selectedId = -1
        txtName.Clear() : txtBarcode.Clear()
        txtPrice.Clear() : txtQty.Clear() : txtReorder.Clear()
        cboCategory.SelectedIndex = -1
        cboSupplier.SelectedIndex = -1
        txtName.Focus()
    End Sub

End Class
