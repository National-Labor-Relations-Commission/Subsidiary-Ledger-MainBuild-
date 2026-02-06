Imports System.Drawing.Drawing2D
Imports System.Reflection
Imports System.Security.Cryptography
Imports System.Text
Imports System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel
Imports MySql.Data.MySqlClient
Public Class Login
    Private ms_connection2 As String

    Private Sub Login_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Dim ms_server = My.Settings.Server
        Dim ms_database = My.Settings.Database
        Dim ms_username = My.Settings.Username
        Dim ms_password = My.Settings.Password

        ms_connection2 = "Data Source='" & ms_server & "';Initial Catalog='" & ms_database & "';User ID=" & ms_username & ";Password=" & ms_password & ";Convert Zero Datetime=True;default command timeout=6000"

        ' Restore the saved state of the checkbox
        cbRemember.Checked = My.Settings.RememberLogin

        If My.Settings.RememberLogin Then
            tbUsername.Text = My.Settings.LastUsername
            cbRemember.Checked = True
            tbPassword.Focus()
        Else
            cbRemember.Checked = False
            tbUsername.Clear()
        End If
    End Sub

    Private Function func_Encrypt(ByVal lcp_s_password As String) As String
        lcp_s_password = lcp_s_password.Trim()
        Dim result As New System.Text.StringBuilder(lcp_s_password.Length)
        For i As Integer = 1 To lcp_s_password.Length
            result.Append(ChrW(255 - (AscW(lcp_s_password.Chars(i - 1)) + i)))
        Next
        Return result.ToString()
    End Function

    Private Sub btnLogin_Click(sender As Object, e As EventArgs) Handles btnLogin.Click
        Dim u As String = tbUsername.Text.Trim()
        Dim p As String = tbPassword.Text  ' func_Encrypt trims internally

        If u = "" OrElse p = "" Then
            MessageBox.Show("Please enter both username and password.", "Missing info",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            tbUsername.Focus()
            Exit Sub
        End If

        Dim enc As String = func_Encrypt(p)

        Const sql As String =
"SELECT *
   FROM main_nlrc_db.M_UserAccounts
  WHERE UAUsername = @u
    AND UAPassword = @ep
    AND UAModule IN ('SLS','SLV','SLE');"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@u", MySqlDbType.VarChar, 100).Value = u
                cmd.Parameters.Add("@ep", MySqlDbType.VarChar).Value = enc

                conn.Open()
                Using r = cmd.ExecuteReader()
                    If r.Read() Then
                        ' ---- Save to session ----
                        AppSession.Username = Convert.ToString(r("UAUsername"))
                        AppSession.Pointer = Convert.ToInt32(r("Pointer"))
                        AppSession.UAModule = Convert.ToString(r("UAModule"))

                        ' ---- Remember-me: persist checkbox state + last username ----
                        If cbRemember.Checked Then
                            My.Settings.RememberLogin = True
                            My.Settings.LastUsername = u
                        Else
                            My.Settings.RememberLogin = False
                            My.Settings.LastUsername = String.Empty
                        End If
                        My.Settings.Save()

                        MessageBox.Show("Login successful.", "Success",
                                    MessageBoxButtons.OK, MessageBoxIcon.Information)

                        ' ---- Proceed to Home ----
                        Dim frm As New Home()
                        frm.Show()
                        Me.Hide()
                    Else
                        MessageBox.Show("Invalid credentials or unauthorized module.", "Access denied",
                                    MessageBoxButtons.OK, MessageBoxIcon.Error)
                        tbPassword.Clear()
                        tbPassword.Focus()
                    End If
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub ShowDenied()
        MessageBox.Show("Invalid credentials or unauthorized module.", "Access denied",
                    MessageBoxButtons.OK, MessageBoxIcon.Error)
        tbPassword.Clear()
        tbPassword.Focus()
    End Sub


    Private Sub tbPassword_KeyDown(sender As Object, e As KeyEventArgs) Handles tbPassword.KeyDown
        If e.KeyCode = Keys.Enter Then
            btnLogin.PerformClick()
            e.SuppressKeyPress = True
        End If
    End Sub

    Private Sub cbRemember_CheckedChanged(sender As Object, e As EventArgs) Handles cbRemember.CheckedChanged
        My.Settings.RememberLogin = cbRemember.Checked
        ' If they turned it on and a username is present, persist it right away
        If cbRemember.Checked AndAlso tbUsername.TextLength > 0 Then
            My.Settings.LastUsername = tbUsername.Text.Trim()
            tbPassword.Focus()
        End If
        My.Settings.Save()
    End Sub

    Private Sub Login_FormClosing(sender As Object, e As FormClosingEventArgs) Handles Me.FormClosing
        If e.CloseReason = CloseReason.UserClosing Then
            Application.Exit()
        End If
    End Sub
End Class