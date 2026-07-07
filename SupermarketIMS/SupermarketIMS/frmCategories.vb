Imports System
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

' =============================================================
'  frmCategories - Add / Update / Delete product categories.
'  (The Categories table is the "one" side of the
'   Categories 1--* Products relationship.)
' =============================================================
Public Class frmCategories
    Inherits Form

    Private dgv As DataGridView
    Private txtName, txtDesc As TextBox
    Private btnAdd, btnUpdate, btnDelete, btnClear As Button
    Private selectedId As Integer = -1

    Public Sub New()
        BuildUI()
        LoadGrid()
    End Sub

    Private Sub BuildUI()
        Me.Text = "Manage Categories"
        Me.Size = New Size(700, 500)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.BackColor = Color.White

        Dim header As New Label() With {
            .Text = "Category Management", .Dock = DockStyle.Top, .Height = 45,
            .Font = New Font("Segoe UI", 12, FontStyle.Bold), .ForeColor = Color.White,
            .BackColor = Color.FromArgb(0, 90, 158), .TextAlign = ContentAlignment.MiddleCenter}
        Me.Controls.Add(header)

        Me.Controls.Add(New Label() With {.Text = "Category Name:", .Location = New Point(30, 70), .AutoSize = True})
        txtName = New TextBox() With {.Location = New Point(150, 67), .Size = New Size(230, 25)}
        Me.Controls.Add(txtName)

        Me.Controls.Add(New Label() With {.Text = "Description:", .Location = New Point(30, 110), .AutoSize = True})
        txtDesc = New TextBox() With {.Location = New Point(150, 107), .Size = New Size(500, 25)}
        Me.Controls.Add(txtDesc)

        btnAdd = MakeButton("Add", 150, 150, Color.FromArgb(46, 139, 87))
        btnUpdate = MakeButton("Update", 270, 150, Color.FromArgb(0, 120, 215))
        btnDelete = MakeButton("Delete", 390, 150, Color.FromArgb(200, 70, 70))
        btnClear = MakeButton("Clear", 510, 150, Color.Gray)
        AddHandler btnAdd.Click, AddressOf btnAdd_Click
        AddHandler btnUpdate.Click, AddressOf btnUpdate_Click
        AddHandler btnDelete.Click, AddressOf btnDelete_Click
        AddHandler btnClear.Click, Sub() ClearInputs()

        dgv = New DataGridView() With {
            .Location = New Point(30, 205), .Size = New Size(620, 240),
            .ReadOnly = True, .AllowUserToAddRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect, .MultiSelect = False,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .BackgroundColor = Color.White, .BorderStyle = BorderStyle.FixedSingle}
        AddHandler dgv.CellClick, AddressOf dgv_CellClick
        Me.Controls.Add(dgv)
    End Sub

    Private Function MakeButton(text As String, x As Integer, y As Integer, c As Color) As Button
        Dim b As New Button() With {.Text = text, .Location = New Point(x, y), .Size = New Size(100, 35),
            .FlatStyle = FlatStyle.Flat, .BackColor = c, .ForeColor = Color.White}
        Me.Controls.Add(b)
        Return b
    End Function

    Private Sub LoadGrid()
        Try
            dgv.DataSource = modDB.GetCategories()
            If dgv.Columns.Contains("CategoryID") Then dgv.Columns("CategoryID").HeaderText = "ID"
            If dgv.Columns.Contains("CategoryName") Then dgv.Columns("CategoryName").HeaderText = "Category"
        Catch ex As Exception
            MessageBox.Show("Could not load categories: " & ex.Message)
        End Try
    End Sub

    Private Sub dgv_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 Then Return
        Dim row As DataRow = CType(dgv.Rows(e.RowIndex).DataBoundItem, DataRowView).Row
        selectedId = CInt(row("CategoryID"))
        txtName.Text = row("CategoryName").ToString()
        txtDesc.Text = row("Description").ToString()
    End Sub

    Private Sub btnAdd_Click(sender As Object, e As EventArgs)
        If txtName.Text.Trim() = "" Then MessageBox.Show("Please enter a category name.") : Return
        Try
            modDB.AddCategory(txtName.Text.Trim(), txtDesc.Text.Trim())
            LoadGrid() : ClearInputs()
        Catch ex As Exception
            MessageBox.Show("Could not add category: " & ex.Message)
        End Try
    End Sub

    Private Sub btnUpdate_Click(sender As Object, e As EventArgs)
        If selectedId < 0 Then MessageBox.Show("Please select a category first.") : Return
        If txtName.Text.Trim() = "" Then MessageBox.Show("Please enter a category name.") : Return
        Try
            modDB.UpdateCategory(selectedId, txtName.Text.Trim(), txtDesc.Text.Trim())
            LoadGrid() : ClearInputs()
        Catch ex As Exception
            MessageBox.Show("Could not update category: " & ex.Message)
        End Try
    End Sub

    Private Sub btnDelete_Click(sender As Object, e As EventArgs)
        If selectedId < 0 Then MessageBox.Show("Please select a category first.") : Return
        If MessageBox.Show("Delete this category?", "Confirm",
                           MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            Try
                modDB.DeleteCategory(selectedId)
                LoadGrid() : ClearInputs()
            Catch ex As Exception
                MessageBox.Show("Could not delete category. It may still be used by some products." & vbCrLf & ex.Message)
            End Try
        End If
    End Sub

    Private Sub ClearInputs()
        selectedId = -1
        txtName.Clear() : txtDesc.Clear() : txtName.Focus()
    End Sub

End Class
