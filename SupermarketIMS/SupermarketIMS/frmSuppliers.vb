Imports System
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

' =============================================================
'  frmSuppliers - Add / Update / Delete suppliers.
'  (The Suppliers table is the "one" side of the
'   Suppliers 1--* Products relationship.)
' =============================================================
Public Class frmSuppliers
    Inherits Form

    Private dgv As DataGridView
    Private txtName, txtContact, txtPhone, txtEmail, txtAddress As TextBox
    Private btnAdd, btnUpdate, btnDelete, btnClear As Button
    Private selectedId As Integer = -1

    Public Sub New()
        BuildUI()
        LoadGrid()
    End Sub

    Private Sub BuildUI()
        Me.Text = "Manage Suppliers"
        Me.Size = New Size(820, 560)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.BackColor = Color.White

        Dim header As New Label() With {
            .Text = "Supplier Management", .Dock = DockStyle.Top, .Height = 45,
            .Font = New Font("Segoe UI", 12, FontStyle.Bold), .ForeColor = Color.White,
            .BackColor = Color.FromArgb(0, 90, 158), .TextAlign = ContentAlignment.MiddleCenter}
        Me.Controls.Add(header)

        AddLabel("Supplier Name:", 30, 70)
        txtName = AddTextBox(150, 67, 250)
        AddLabel("Contact Person:", 30, 110)
        txtContact = AddTextBox(150, 107, 250)
        AddLabel("Phone:", 30, 150)
        txtPhone = AddTextBox(150, 147, 250)

        AddLabel("Email:", 430, 70)
        txtEmail = AddTextBox(540, 67, 250)
        AddLabel("Address:", 430, 110)
        txtAddress = AddTextBox(540, 107, 250)

        btnAdd = MakeButton("Add", 150, 190, Color.FromArgb(46, 139, 87))
        btnUpdate = MakeButton("Update", 270, 190, Color.FromArgb(0, 120, 215))
        btnDelete = MakeButton("Delete", 390, 190, Color.FromArgb(200, 70, 70))
        btnClear = MakeButton("Clear", 510, 190, Color.Gray)
        AddHandler btnAdd.Click, AddressOf btnAdd_Click
        AddHandler btnUpdate.Click, AddressOf btnUpdate_Click
        AddHandler btnDelete.Click, AddressOf btnDelete_Click
        AddHandler btnClear.Click, Sub() ClearInputs()

        dgv = New DataGridView() With {
            .Location = New Point(30, 245), .Size = New Size(755, 265),
            .ReadOnly = True, .AllowUserToAddRows = False,
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect, .MultiSelect = False,
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            .BackgroundColor = Color.White, .BorderStyle = BorderStyle.FixedSingle}
        AddHandler dgv.CellClick, AddressOf dgv_CellClick
        Me.Controls.Add(dgv)
    End Sub

    Private Sub AddLabel(text As String, x As Integer, y As Integer)
        Me.Controls.Add(New Label() With {.Text = text, .Location = New Point(x, y + 3), .AutoSize = True})
    End Sub
    Private Function AddTextBox(x As Integer, y As Integer, w As Integer) As TextBox
        Dim t As New TextBox() With {.Location = New Point(x, y), .Size = New Size(w, 25)}
        Me.Controls.Add(t)
        Return t
    End Function
    Private Function MakeButton(text As String, x As Integer, y As Integer, c As Color) As Button
        Dim b As New Button() With {.Text = text, .Location = New Point(x, y), .Size = New Size(100, 35),
            .FlatStyle = FlatStyle.Flat, .BackColor = c, .ForeColor = Color.White}
        Me.Controls.Add(b)
        Return b
    End Function

    Private Sub LoadGrid()
        Try
            dgv.DataSource = modDB.GetSuppliers()
            If dgv.Columns.Contains("SupplierID") Then dgv.Columns("SupplierID").HeaderText = "ID"
            If dgv.Columns.Contains("SupplierName") Then dgv.Columns("SupplierName").HeaderText = "Supplier"
            If dgv.Columns.Contains("ContactPerson") Then dgv.Columns("ContactPerson").HeaderText = "Contact"
        Catch ex As Exception
            MessageBox.Show("Could not load suppliers: " & ex.Message)
        End Try
    End Sub

    Private Sub dgv_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        If e.RowIndex < 0 Then Return
        Dim row As DataRow = CType(dgv.Rows(e.RowIndex).DataBoundItem, DataRowView).Row
        selectedId = CInt(row("SupplierID"))
        txtName.Text = row("SupplierName").ToString()
        txtContact.Text = row("ContactPerson").ToString()
        txtPhone.Text = row("Phone").ToString()
        txtEmail.Text = row("Email").ToString()
        txtAddress.Text = row("Address").ToString()
    End Sub

    Private Sub btnAdd_Click(sender As Object, e As EventArgs)
        If txtName.Text.Trim() = "" Then MessageBox.Show("Please enter a supplier name.") : Return
        Try
            modDB.AddSupplier(txtName.Text.Trim(), txtContact.Text.Trim(), txtPhone.Text.Trim(),
                              txtEmail.Text.Trim(), txtAddress.Text.Trim())
            LoadGrid() : ClearInputs()
        Catch ex As Exception
            MessageBox.Show("Could not add supplier: " & ex.Message)
        End Try
    End Sub

    Private Sub btnUpdate_Click(sender As Object, e As EventArgs)
        If selectedId < 0 Then MessageBox.Show("Please select a supplier first.") : Return
        If txtName.Text.Trim() = "" Then MessageBox.Show("Please enter a supplier name.") : Return
        Try
            modDB.UpdateSupplier(selectedId, txtName.Text.Trim(), txtContact.Text.Trim(), txtPhone.Text.Trim(),
                                 txtEmail.Text.Trim(), txtAddress.Text.Trim())
            LoadGrid() : ClearInputs()
        Catch ex As Exception
            MessageBox.Show("Could not update supplier: " & ex.Message)
        End Try
    End Sub

    Private Sub btnDelete_Click(sender As Object, e As EventArgs)
        If selectedId < 0 Then MessageBox.Show("Please select a supplier first.") : Return
        If MessageBox.Show("Delete this supplier?", "Confirm",
                           MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            Try
                modDB.DeleteSupplier(selectedId)
                LoadGrid() : ClearInputs()
            Catch ex As Exception
                MessageBox.Show("Could not delete supplier. It may still be used by some products." & vbCrLf & ex.Message)
            End Try
        End If
    End Sub

    Private Sub ClearInputs()
        selectedId = -1
        txtName.Clear() : txtContact.Clear() : txtPhone.Clear() : txtEmail.Clear() : txtAddress.Clear()
        txtName.Focus()
    End Sub

End Class
