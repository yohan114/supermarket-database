Imports System
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

' =============================================================
'  frmSalesReport - sales analysis for a chosen date range.
'  Shows (1) the list of sales with the cashier and total, and
'  (2) product-wise quantity sold and revenue.  Managers use
'  this to see best-selling items and daily takings.
' =============================================================
Public Class frmSalesReport
    Inherits Form

    Private dtpFrom, dtpTo As DateTimePicker
    Private btnRun As Button
    Private dgvSales, dgvProducts As DataGridView
    Private lblTotal As Label

    Public Sub New()
        BuildUI()
        RunReport()
    End Sub

    Private Sub BuildUI()
        Me.Text = "Sales Report"
        Me.Size = New Size(820, 620)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.BackColor = Color.White

        Dim header As New Label() With {
            .Text = "Sales Report", .Dock = DockStyle.Top, .Height = 45,
            .Font = New Font("Segoe UI", 12, FontStyle.Bold), .ForeColor = Color.White,
            .BackColor = Color.FromArgb(0, 90, 158), .TextAlign = ContentAlignment.MiddleCenter}
        Me.Controls.Add(header)

        Me.Controls.Add(New Label() With {.Text = "From:", .Location = New Point(30, 68), .AutoSize = True})
        dtpFrom = New DateTimePicker() With {.Location = New Point(75, 65), .Size = New Size(140, 25),
            .Format = DateTimePickerFormat.Short, .Value = New DateTime(2026, 7, 1)}
        Me.Controls.Add(dtpFrom)

        Me.Controls.Add(New Label() With {.Text = "To:", .Location = New Point(230, 68), .AutoSize = True})
        dtpTo = New DateTimePicker() With {.Location = New Point(260, 65), .Size = New Size(140, 25),
            .Format = DateTimePickerFormat.Short, .Value = New DateTime(2026, 12, 31)}
        Me.Controls.Add(dtpTo)

        btnRun = New Button() With {.Text = "Run Report", .Location = New Point(420, 63), .Size = New Size(110, 30),
            .FlatStyle = FlatStyle.Flat, .BackColor = Color.FromArgb(0, 120, 215), .ForeColor = Color.White}
        AddHandler btnRun.Click, Sub() RunReport()
        Me.Controls.Add(btnRun)

        Me.Controls.Add(New Label() With {.Text = "Sales", .Location = New Point(30, 100), .AutoSize = True,
            .Font = New Font("Segoe UI", 10, FontStyle.Bold)})
        dgvSales = MakeGrid(New Point(30, 125), New Size(755, 200))
        Me.Controls.Add(dgvSales)

        lblTotal = New Label() With {.Location = New Point(30, 332), .AutoSize = True,
            .Font = New Font("Segoe UI", 11, FontStyle.Bold), .ForeColor = Color.FromArgb(0, 90, 158)}
        Me.Controls.Add(lblTotal)

        Me.Controls.Add(New Label() With {.Text = "Product-wise Sales (best sellers first)",
            .Location = New Point(30, 365), .AutoSize = True, .Font = New Font("Segoe UI", 10, FontStyle.Bold)})
        dgvProducts = MakeGrid(New Point(30, 390), New Size(755, 190))
        Me.Controls.Add(dgvProducts)
    End Sub

    Private Function MakeGrid(loc As Point, sz As Size) As DataGridView
        Return New DataGridView() With {
            .Location = loc, .Size = sz,
            .ReadOnly = True, .AllowUserToAddRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .BackgroundColor = Color.White, .BorderStyle = BorderStyle.FixedSingle}
    End Function

    Private Sub RunReport()
        Try
            Dim fromDate As DateTime = dtpFrom.Value.Date
            Dim toDate As DateTime = dtpTo.Value.Date.AddDays(1)  ' include the whole "to" day

            Dim sales As DataTable = modDB.GetSalesSummary(fromDate, toDate)
            dgvSales.DataSource = sales
            If dgvSales.Columns.Contains("SaleID") Then dgvSales.Columns("SaleID").HeaderText = "Sale #"
            If dgvSales.Columns.Contains("SaleDate") Then dgvSales.Columns("SaleDate").HeaderText = "Date/Time"
            If dgvSales.Columns.Contains("FullName") Then dgvSales.Columns("FullName").HeaderText = "Cashier"
            If dgvSales.Columns.Contains("TotalAmount") Then
                dgvSales.Columns("TotalAmount").HeaderText = "Total (LKR)"
                dgvSales.Columns("TotalAmount").DefaultCellStyle.Format = "N2"
            End If

            Dim grand As Double = 0
            For Each row As DataRow In sales.Rows
                grand += Convert.ToDouble(row("TotalAmount"))
            Next
            lblTotal.Text = sales.Rows.Count & " sale(s)   |   Total takings: LKR " & grand.ToString("N2")

            Dim prod As DataTable = modDB.GetProductSales(fromDate, toDate)
            dgvProducts.DataSource = prod
            If dgvProducts.Columns.Contains("ProductName") Then dgvProducts.Columns("ProductName").HeaderText = "Product"
            If dgvProducts.Columns.Contains("QtySold") Then dgvProducts.Columns("QtySold").HeaderText = "Qty Sold"
            If dgvProducts.Columns.Contains("Revenue") Then
                dgvProducts.Columns("Revenue").HeaderText = "Revenue (LKR)"
                dgvProducts.Columns("Revenue").DefaultCellStyle.Format = "N2"
            End If
        Catch ex As Exception
            MessageBox.Show("Could not run the sales report: " & ex.Message)
        End Try
    End Sub

End Class
