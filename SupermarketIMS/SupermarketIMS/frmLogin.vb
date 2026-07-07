Imports System
Imports System.Drawing
Imports System.Windows.Forms

' =============================================================
'  frmLogin - checks the username / password against the Users
'  table.  On success it stores the logged-in user's details in
'  modDB and opens the main menu.
'  Demo accounts:  admin / admin123   (Admin)
'                  staff / staff123   (Cashier)
' =============================================================
Public Class frmLogin
    Inherits Form

    Private lblTitle As Label
    Private lblSub As Label
    Private lblUser As Label
    Private lblPass As Label
    Private txtUser As TextBox
    Private txtPass As TextBox
    Private btnLogin As Button
    Private btnExit As Button

    Public Sub New()
        BuildUI()
    End Sub

    Private Sub BuildUI()
        Me.Text = "SuperMart IMS - Login"
        Me.Size = New Size(430, 320)
        Me.StartPosition = FormStartPosition.CenterScreen
        Me.FormBorderStyle = FormBorderStyle.FixedSingle
        Me.MaximizeBox = False
        Me.BackColor = Color.White

        lblTitle = New Label() With {
            .Text = "SuperMart", .Font = New Font("Segoe UI", 20, FontStyle.Bold),
            .ForeColor = Color.FromArgb(0, 90, 158), .AutoSize = False,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Location = New Point(20, 20), .Size = New Size(380, 40)}

        lblSub = New Label() With {
            .Text = "Inventory Management System", .Font = New Font("Segoe UI", 10),
            .ForeColor = Color.Gray, .AutoSize = False,
            .TextAlign = ContentAlignment.MiddleCenter,
            .Location = New Point(20, 58), .Size = New Size(380, 22)}

        lblUser = New Label() With {.Text = "Username:", .Location = New Point(55, 110), .AutoSize = True}
        lblPass = New Label() With {.Text = "Password:", .Location = New Point(55, 150), .AutoSize = True}

        txtUser = New TextBox() With {.Location = New Point(155, 107), .Size = New Size(210, 25)}
        txtPass = New TextBox() With {.Location = New Point(155, 147), .Size = New Size(210, 25), .UseSystemPasswordChar = True}

        btnLogin = New Button() With {
            .Text = "Login", .Location = New Point(155, 200), .Size = New Size(100, 38),
            .BackColor = Color.FromArgb(0, 120, 215), .ForeColor = Color.White, .FlatStyle = FlatStyle.Flat}
        btnExit = New Button() With {
            .Text = "Exit", .Location = New Point(265, 200), .Size = New Size(100, 38), .FlatStyle = FlatStyle.Flat}

        AddHandler btnLogin.Click, AddressOf btnLogin_Click
        AddHandler btnExit.Click, Sub() Application.Exit()
        Me.AcceptButton = btnLogin

        Me.Controls.AddRange(New Control() {lblTitle, lblSub, lblUser, lblPass, txtUser, txtPass, btnLogin, btnExit})
    End Sub

    Private Sub btnLogin_Click(sender As Object, e As EventArgs)
        Try
            If modDB.Login(txtUser.Text.Trim(), txtPass.Text.Trim()) Then
                Me.Hide()
                Using m As New frmMain()
                    m.ShowDialog()
                End Using
                Application.Exit()
            Else
                MessageBox.Show("Invalid username or password." & vbCrLf &
                                "Try:  admin / admin123", "Login Failed",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning)
                txtPass.Clear()
                txtUser.Focus()
            End If
        Catch ex As Exception
            MessageBox.Show("Database error: " & ex.Message, "Error",
                            MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

End Class
