Imports System
Imports System.Drawing
Imports System.Windows.Forms

' =============================================================
'  frmMain - the main menu.
'  Cashiers see day-to-day options (sales, search).
'  Admins additionally see product / category / supplier
'  management and the reports.
' =============================================================
Public Class frmMain
    Inherits Form

    Private lblHeader As Label
    Private lblWelcome As Label
    Private pnl As FlowLayoutPanel

    Public Sub New()
        BuildUI()
    End Sub

    Private Sub BuildUI()
        Me.Text = "SuperMart IMS - Main Menu"
        Me.Size = New Size(560, 560)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.BackColor = Color.White

        lblHeader = New Label() With {
            .Text = "SuperMart  -  Inventory Management System",
            .Dock = DockStyle.Top, .Height = 55,
            .Font = New Font("Segoe UI", 13, FontStyle.Bold),
            .ForeColor = Color.White, .BackColor = Color.FromArgb(0, 90, 158),
            .TextAlign = ContentAlignment.MiddleCenter}
        Me.Controls.Add(lblHeader)

        lblWelcome = New Label() With {
            .Text = "Welcome, " & modDB.CurrentFullName & "   (" & modDB.CurrentRole & ")",
            .Location = New Point(30, 70), .AutoSize = True,
            .Font = New Font("Segoe UI", 10, FontStyle.Bold)}
        Me.Controls.Add(lblWelcome)

        pnl = New FlowLayoutPanel() With {
            .Location = New Point(30, 105), .Size = New Size(495, 405),
            .FlowDirection = FlowDirection.TopDown, .WrapContents = False}
        Me.Controls.Add(pnl)

        ' Available to everyone
        AddMenuButton("Record Sale (POS)", Color.FromArgb(46, 139, 87), Sub() OpenDialog(New frmSales()))
        AddMenuButton("Search Products", Color.FromArgb(0, 120, 215), Sub() OpenDialog(New frmSearch()))

        ' Admin / manager only
        If modDB.IsAdmin() Then
            AddMenuButton("Manage Products (Add / Update / Delete)", Color.FromArgb(0, 120, 215), Sub() OpenDialog(New frmProducts()))
            AddMenuButton("Manage Categories", Color.FromArgb(0, 120, 215), Sub() OpenDialog(New frmCategories()))
            AddMenuButton("Manage Suppliers", Color.FromArgb(0, 120, 215), Sub() OpenDialog(New frmSuppliers()))
            AddMenuButton("Low-Stock Report", Color.FromArgb(0, 120, 215), Sub() OpenDialog(New frmReports()))
            AddMenuButton("Sales Report", Color.FromArgb(0, 120, 215), Sub() OpenDialog(New frmSalesReport()))
        End If

        AddMenuButton("Logout / Exit", Color.FromArgb(200, 70, 70), Sub() Me.Close())
    End Sub

    Private Sub AddMenuButton(caption As String, colour As Color, action As Action)
        Dim b As New Button() With {
            .Text = caption, .Size = New Size(470, 45),
            .Font = New Font("Segoe UI", 10), .FlatStyle = FlatStyle.Flat,
            .BackColor = colour, .ForeColor = Color.White,
            .TextAlign = ContentAlignment.MiddleLeft, .Margin = New Padding(0, 0, 0, 8)}
        AddHandler b.Click, Sub(s, e) action()
        pnl.Controls.Add(b)
    End Sub

    Private Sub OpenDialog(f As Form)
        Using f
            f.ShowDialog(Me)
        End Using
    End Sub

End Class
