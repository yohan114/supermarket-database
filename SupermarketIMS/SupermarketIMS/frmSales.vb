Imports System
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

' =============================================================
'  frmSales - a simple point-of-sale screen.
'  The cashier builds a "cart" of products, then completes the
'  sale.  Completing the sale writes one row to Sales and one
'  row per line to SaleItems, and reduces the product stock.
' =============================================================
Public Class frmSales
    Inherits Form

    Private cboProduct As ComboBox
    Private txtQty As TextBox
    Private lblStock As Label
    Private btnAdd, btnRemove, btnComplete, btnClear As Button
    Private dgv As DataGridView
    Private lblTotal As Label
    Private cart As DataTable

    Public Sub New()
        BuildUI()
        BuildCart()
        LoadProducts()
    End Sub

    Private Sub BuildUI()
        Me.Text = "Record Sale (POS)"
        Me.Size = New Size(760, 560)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.BackColor = Color.White

        Dim header As New Label() With {
            .Text = "Record Sale", .Dock = DockStyle.Top, .Height = 45,
            .Font = New Font("Segoe UI", 12, FontStyle.Bold), .ForeColor = Color.White,
            .BackColor = Color.FromArgb(46, 139, 87), .TextAlign = ContentAlignment.MiddleCenter}
        Me.Controls.Add(header)

        Me.Controls.Add(New Label() With {.Text = "Product:", .Location = New Point(30, 68), .AutoSize = True})
        cboProduct = New ComboBox() With {.Location = New Point(100, 65), .Size = New Size(300, 25),
            .DropDownStyle = ComboBoxStyle.DropDownList}
        AddHandler cboProduct.SelectedIndexChanged, AddressOf ShowStock
        Me.Controls.Add(cboProduct)

        Me.Controls.Add(New Label() With {.Text = "Qty:", .Location = New Point(415, 68), .AutoSize = True})
        txtQty = New TextBox() With {.Location = New Point(455, 65), .Size = New Size(60, 25), .Text = "1"}
        Me.Controls.Add(txtQty)

        btnAdd = New Button() With {.Text = "Add to Cart", .Location = New Point(530, 63), .Size = New Size(110, 30),
            .FlatStyle = FlatStyle.Flat, .BackColor = Color.FromArgb(0, 120, 215), .ForeColor = Color.White}
        AddHandler btnAdd.Click, AddressOf btnAdd_Click
        Me.Controls.Add(btnAdd)

        lblStock = New Label() With {.Location = New Point(100, 95), .AutoSize = True,
            .Font = New Font("Segoe UI", 9, FontStyle.Italic), .ForeColor = Color.Gray}
        Me.Controls.Add(lblStock)

        dgv = New DataGridView() With {
            .Location = New Point(30, 125), .Size = New Size(695, 300),
            .ReadOnly = True, .AllowUserToAddRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect, .MultiSelect = False,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .BackgroundColor = Color.White, .BorderStyle = BorderStyle.FixedSingle}
        Me.Controls.Add(dgv)

        lblTotal = New Label() With {.Text = "Total:  LKR 0.00", .Location = New Point(30, 435), .AutoSize = True,
            .Font = New Font("Segoe UI", 13, FontStyle.Bold), .ForeColor = Color.FromArgb(0, 90, 158)}
        Me.Controls.Add(lblTotal)

        btnRemove = New Button() With {.Text = "Remove Line", .Location = New Point(360, 470), .Size = New Size(110, 35),
            .FlatStyle = FlatStyle.Flat}
        btnClear = New Button() With {.Text = "Clear Cart", .Location = New Point(480, 470), .Size = New Size(110, 35),
            .FlatStyle = FlatStyle.Flat, .BackColor = Color.Gray, .ForeColor = Color.White}
        btnComplete = New Button() With {.Text = "Complete Sale", .Location = New Point(600, 470), .Size = New Size(125, 35),
            .FlatStyle = FlatStyle.Flat, .BackColor = Color.FromArgb(46, 139, 87), .ForeColor = Color.White}
        AddHandler btnRemove.Click, AddressOf btnRemove_Click
        AddHandler btnClear.Click, Sub() ClearCart()
        AddHandler btnComplete.Click, AddressOf btnComplete_Click
        Me.Controls.AddRange(New Control() {btnRemove, btnClear, btnComplete})
    End Sub

    Private Sub BuildCart()
        cart = New DataTable()
        cart.Columns.Add("ProductID", GetType(Integer))
        cart.Columns.Add("ProductName", GetType(String))
        cart.Columns.Add("Quantity", GetType(Integer))
        cart.Columns.Add("UnitPrice", GetType(Double))
        cart.Columns.Add("LineTotal", GetType(Double))
        dgv.DataSource = cart
        If dgv.Columns.Contains("ProductID") Then dgv.Columns("ProductID").Visible = False
        If dgv.Columns.Contains("ProductName") Then dgv.Columns("ProductName").HeaderText = "Product"
        If dgv.Columns.Contains("UnitPrice") Then dgv.Columns("UnitPrice").DefaultCellStyle.Format = "N2"
        If dgv.Columns.Contains("LineTotal") Then dgv.Columns("LineTotal").DefaultCellStyle.Format = "N2"
    End Sub

    Private Sub LoadProducts()
        Try
            cboProduct.DataSource = modDB.GetProducts()
            cboProduct.DisplayMember = "ProductName"
            cboProduct.ValueMember = "ProductID"
            cboProduct.SelectedIndex = -1
            lblStock.Text = ""
        Catch ex As Exception
            MessageBox.Show("Could not load products: " & ex.Message)
        End Try
    End Sub

    Private Sub ShowStock(sender As Object, e As EventArgs)
        Dim drv As DataRowView = TryCast(cboProduct.SelectedItem, DataRowView)
        If drv Is Nothing Then lblStock.Text = "" : Return
        lblStock.Text = "In stock: " & drv("Quantity").ToString() &
                        "   |   Price: LKR " & Convert.ToDouble(drv("UnitPrice")).ToString("N2")
    End Sub

    Private Function QtyAlreadyInCart(productId As Integer) As Integer
        Dim total As Integer = 0
        For Each row As DataRow In cart.Rows
            If Convert.ToInt32(row("ProductID")) = productId Then total += Convert.ToInt32(row("Quantity"))
        Next
        Return total
    End Function

    Private Sub btnAdd_Click(sender As Object, e As EventArgs)
        Dim drv As DataRowView = TryCast(cboProduct.SelectedItem, DataRowView)
        If drv Is Nothing Then
            MessageBox.Show("Please choose a product.") : Return
        End If
        Dim qty As Integer
        If Not Integer.TryParse(txtQty.Text.Trim(), qty) OrElse qty <= 0 Then
            MessageBox.Show("Quantity must be a whole number greater than zero.") : Return
        End If

        Dim pid As Integer = Convert.ToInt32(drv("ProductID"))
        Dim stock As Integer = Convert.ToInt32(drv("Quantity"))
        Dim price As Double = Convert.ToDouble(drv("UnitPrice"))

        If QtyAlreadyInCart(pid) + qty > stock Then
            MessageBox.Show("Not enough stock. Available: " & stock &
                            ", already in cart: " & QtyAlreadyInCart(pid) & ".") : Return
        End If

        ' If the product is already in the cart, just add to that line.
        For Each row As DataRow In cart.Rows
            If Convert.ToInt32(row("ProductID")) = pid Then
                Dim newQty As Integer = Convert.ToInt32(row("Quantity")) + qty
                row("Quantity") = newQty
                row("LineTotal") = newQty * price
                RefreshTotal()
                Return
            End If
        Next

        cart.Rows.Add(pid, drv("ProductName").ToString(), qty, price, qty * price)
        RefreshTotal()
    End Sub

    Private Sub btnRemove_Click(sender As Object, e As EventArgs)
        If dgv.CurrentRow Is Nothing Then Return
        Dim drv As DataRowView = TryCast(dgv.CurrentRow.DataBoundItem, DataRowView)
        If drv IsNot Nothing Then
            cart.Rows.Remove(drv.Row)   ' physically remove the line
            RefreshTotal()
        End If
    End Sub

    Private Sub ClearCart()
        cart.Rows.Clear()
        RefreshTotal()
    End Sub

    Private Function CartTotal() As Double
        Dim total As Double = 0
        For Each row As DataRow In cart.Rows
            If row.RowState <> DataRowState.Deleted Then total += Convert.ToDouble(row("LineTotal"))
        Next
        Return total
    End Function

    Private Sub RefreshTotal()
        lblTotal.Text = "Total:  LKR " & CartTotal().ToString("N2")
    End Sub

    Private Sub btnComplete_Click(sender As Object, e As EventArgs)
        If cart.Rows.Count = 0 Then
            MessageBox.Show("The cart is empty.") : Return
        End If
        Try
            Dim saleId As Integer = modDB.RecordSale(modDB.CurrentUserId, cart)
            MessageBox.Show("Sale #" & saleId & " completed." & vbCrLf &
                            "Total: LKR " & CartTotal().ToString("N2"),
                            "Sale Complete", MessageBoxButtons.OK, MessageBoxIcon.Information)
            ClearCart()
            LoadProducts()
        Catch ex As Exception
            MessageBox.Show("Could not complete the sale: " & ex.Message)
        End Try
    End Sub

End Class
