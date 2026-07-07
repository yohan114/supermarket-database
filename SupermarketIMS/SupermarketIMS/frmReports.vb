Imports System
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

' =============================================================
'  frmReports - Low-Stock report.
'  Lists every product whose Quantity is at or below its
'  ReorderLevel - i.e. the items the manager must re-order.
'  This is the "decision support" part of the MIS.
' =============================================================
Public Class frmReports
    Inherits Form

    Private dgv As DataGridView
    Private lblSummary As Label
    Private btnRefresh As Button

    Public Sub New()
        BuildUI()
        LoadReport()
    End Sub

    Private Sub BuildUI()
        Me.Text = "Low-Stock Report"
        Me.Size = New Size(780, 500)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.BackColor = Color.White

        Dim header As New Label() With {
            .Text = "Low-Stock Report (Items to Re-order)", .Dock = DockStyle.Top, .Height = 45,
            .Font = New Font("Segoe UI", 12, FontStyle.Bold), .ForeColor = Color.White,
            .BackColor = Color.FromArgb(0, 90, 158), .TextAlign = ContentAlignment.MiddleCenter}
        Me.Controls.Add(header)

        lblSummary = New Label() With {.Location = New Point(30, 65), .AutoSize = True,
            .Font = New Font("Segoe UI", 10, FontStyle.Bold), .ForeColor = Color.FromArgb(200, 70, 70)}
        Me.Controls.Add(lblSummary)

        btnRefresh = New Button() With {.Text = "Refresh", .Location = New Point(645, 60), .Size = New Size(100, 30),
            .FlatStyle = FlatStyle.Flat, .BackColor = Color.FromArgb(0, 120, 215), .ForeColor = Color.White}
        AddHandler btnRefresh.Click, Sub() LoadReport()
        Me.Controls.Add(btnRefresh)

        dgv = New DataGridView() With {
            .Location = New Point(30, 100), .Size = New Size(715, 340),
            .ReadOnly = True, .AllowUserToAddRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .BackgroundColor = Color.White, .BorderStyle = BorderStyle.FixedSingle}
        Me.Controls.Add(dgv)
    End Sub

    Private Sub LoadReport()
        Try
            dgv.DataSource = modDB.GetLowStock()
            If dgv.Columns.Contains("ProductID") Then dgv.Columns("ProductID").HeaderText = "ID"
            If dgv.Columns.Contains("CategoryName") Then dgv.Columns("CategoryName").HeaderText = "Category"
            If dgv.Columns.Contains("SupplierName") Then dgv.Columns("SupplierName").HeaderText = "Supplier"
            If dgv.Columns.Contains("UnitPrice") Then dgv.Columns("UnitPrice").DefaultCellStyle.Format = "N2"
            lblSummary.Text = dgv.Rows.Count & " item(s) are at or below the reorder level."
        Catch ex As Exception
            MessageBox.Show("Could not load report: " & ex.Message)
        End Try
    End Sub

End Class
