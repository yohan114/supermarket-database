Imports System
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

' =============================================================
'  frmSearch - searches the Products table by name, category,
'  supplier or barcode.
' =============================================================
Public Class frmSearch
    Inherits Form

    Private txtSearch As TextBox
    Private btnSearch As Button
    Private btnShowAll As Button
    Private dgv As DataGridView
    Private lblCount As Label

    Public Sub New()
        BuildUI()
        DoSearch("")
    End Sub

    Private Sub BuildUI()
        Me.Text = "Search Products"
        Me.Size = New Size(780, 500)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.BackColor = Color.White

        Dim header As New Label() With {
            .Text = "Search Products", .Dock = DockStyle.Top, .Height = 45,
            .Font = New Font("Segoe UI", 12, FontStyle.Bold), .ForeColor = Color.White,
            .BackColor = Color.FromArgb(0, 90, 158), .TextAlign = ContentAlignment.MiddleCenter}
        Me.Controls.Add(header)

        Me.Controls.Add(New Label() With {.Text = "Keyword:", .Location = New Point(30, 70), .AutoSize = True})
        txtSearch = New TextBox() With {.Location = New Point(110, 67), .Size = New Size(320, 25)}
        Me.Controls.Add(txtSearch)

        btnSearch = New Button() With {.Text = "Search", .Location = New Point(445, 65), .Size = New Size(100, 30),
            .FlatStyle = FlatStyle.Flat, .BackColor = Color.FromArgb(0, 120, 215), .ForeColor = Color.White}
        btnShowAll = New Button() With {.Text = "Show All", .Location = New Point(555, 65), .Size = New Size(100, 30),
            .FlatStyle = FlatStyle.Flat}
        Me.Controls.Add(btnSearch)
        Me.Controls.Add(btnShowAll)

        AddHandler btnSearch.Click, Sub() DoSearch(txtSearch.Text.Trim())
        AddHandler btnShowAll.Click, Sub()
                                         txtSearch.Clear()
                                         DoSearch("")
                                     End Sub
        Me.AcceptButton = btnSearch

        dgv = New DataGridView() With {
            .Location = New Point(30, 115), .Size = New Size(715, 305),
            .ReadOnly = True, .AllowUserToAddRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .BackgroundColor = Color.White, .BorderStyle = BorderStyle.FixedSingle}
        Me.Controls.Add(dgv)

        lblCount = New Label() With {.Location = New Point(30, 430), .AutoSize = True,
            .Font = New Font("Segoe UI", 9, FontStyle.Italic)}
        Me.Controls.Add(lblCount)
    End Sub

    Private Sub DoSearch(term As String)
        Try
            dgv.DataSource = modDB.SearchProducts(term)
            If dgv.Columns.Contains("ProductID") Then dgv.Columns("ProductID").HeaderText = "ID"
            If dgv.Columns.Contains("CategoryName") Then dgv.Columns("CategoryName").HeaderText = "Category"
            If dgv.Columns.Contains("SupplierName") Then dgv.Columns("SupplierName").HeaderText = "Supplier"
            If dgv.Columns.Contains("UnitPrice") Then dgv.Columns("UnitPrice").DefaultCellStyle.Format = "N2"
            lblCount.Text = dgv.Rows.Count & " product(s) found."
        Catch ex As Exception
            MessageBox.Show("Search failed: " & ex.Message)
        End Try
    End Sub

End Class
