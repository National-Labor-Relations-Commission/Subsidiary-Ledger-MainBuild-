Imports System.Data
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Reflection
Imports System.Security.Cryptography
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel
Imports MySql.Data.MySqlClient

Public Class Login

    Private ms_connection2 As String = ""

    Private CurrentDbServerName As String = ""
    Private CurrentDbServerIsAlternate As Boolean = False
    Private IsInitializingDbConnection As Boolean = False
    Private IsLoginProcessing As Boolean = False
    Private LastConnectionError As String = ""

    Private Const DB_MAX_ATTEMPTS As Integer = 3
    Private Const DB_DELAY_MS As Integer = 250
    Private Const DB_CONNECTION_TIMEOUT_SECONDS As UInteger = 3
    Private Const DB_COMMAND_TIMEOUT_SECONDS As Integer = 30

    Private ReadOnly DbConnectionLock As New SemaphoreSlim(1, 1)

    Private Sub UpdateServerStatusLabel(ByVal isConnected As Boolean)
        Try
            If lblServerStatus Is Nothing Then Exit Sub

            If lblServerStatus.InvokeRequired Then
                lblServerStatus.BeginInvoke(
                    New Action(Of Boolean)(AddressOf UpdateServerStatusLabel),
                    isConnected
                )
                Exit Sub
            End If

            If isConnected Then
                lblServerStatus.Text = "Connected"
                lblServerStatus.ForeColor = Color.Green
            Else
                lblServerStatus.Text = "Not Connected"
                lblServerStatus.ForeColor = Color.Red
            End If

            lblServerStatus.Refresh()

        Catch
            'Do not interrupt login if label update fails.
        End Try
    End Sub

    Private Sub UpdateServerStatusConnecting()
        Try
            If lblServerStatus Is Nothing Then Exit Sub

            If lblServerStatus.InvokeRequired Then
                lblServerStatus.BeginInvoke(New Action(AddressOf UpdateServerStatusConnecting))
                Exit Sub
            End If

            lblServerStatus.Text = "Connecting..."
            lblServerStatus.ForeColor = Color.DarkOrange
            lblServerStatus.Refresh()

        Catch
            'Do not interrupt login if label update fails.
        End Try
    End Sub

    Private Function GetServerFromConnectionString(ByVal connStr As String) As String
        Try
            If String.IsNullOrWhiteSpace(connStr) Then Return ""

            Dim csb As New MySqlConnectionStringBuilder(connStr)
            Return If(csb.Server, "").Trim()

        Catch
            Return ""
        End Try
    End Function

    Private Function GetSettingText(ByVal settingName As String) As String
        Try
            If String.IsNullOrWhiteSpace(settingName) Then Return ""

            Dim obj As Object = My.Settings.Item(settingName)

            If obj Is Nothing Then Return ""

            Return obj.ToString().Trim()

        Catch
            Return ""
        End Try
    End Function

    Private Function GetSettingTextAny(ParamArray settingNames() As String) As String
        Try
            If settingNames Is Nothing Then Return ""

            For Each settingName As String In settingNames
                Dim value As String = GetSettingText(settingName)

                If Not String.IsNullOrWhiteSpace(value) Then
                    Return value.Trim()
                End If
            Next

            Return ""

        Catch
            Return ""
        End Try
    End Function

    Private Sub SaveActiveDatabaseSession()
        Try
            If String.IsNullOrWhiteSpace(CurrentDbServerName) Then
                CurrentDbServerName = GetServerFromConnectionString(ms_connection2)
            End If

            AppSession.ActiveDbConnectionString = If(ms_connection2, "")
            AppSession.ActiveDbServerName = If(CurrentDbServerName, "")
            AppSession.ActiveDbServerIsAlternate = CurrentDbServerIsAlternate

        Catch
        End Try
    End Sub

    Private Sub ClearActiveDatabaseSession(Optional ByVal clearLastError As Boolean = True)
        Try
            ms_connection2 = ""
            CurrentDbServerName = ""
            CurrentDbServerIsAlternate = False

            If clearLastError Then
                LastConnectionError = ""
            End If

            AppSession.ActiveDbConnectionString = ""
            AppSession.ActiveDbServerName = ""
            AppSession.ActiveDbServerIsAlternate = False

            UpdateServerStatusLabel(False)

        Catch
        End Try
    End Sub

    Private Async Sub Login_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Try
            IsInitializingDbConnection = True

            If btnLogin IsNot Nothing Then
                btnLogin.Enabled = False
            End If

            UpdateServerStatusConnecting()

            cbRemember.Checked = My.Settings.RememberLogin

            If My.Settings.RememberLogin Then
                tbUsername.Text = My.Settings.LastUsername
                cbRemember.Checked = True
                tbPassword.Focus()
            Else
                cbRemember.Checked = False
                tbUsername.Clear()
                tbUsername.Focus()
            End If

            Await ConfigureDatabaseConnectionAsync()

            If Not String.IsNullOrWhiteSpace(ms_connection2) Then
                UpdateServerStatusLabel(True)
                SaveActiveDatabaseSession()
            Else
                UpdateServerStatusLabel(False)
            End If

        Catch ex As Exception
            LastConnectionError = CleanErrorMessage(ex.Message)
            ClearActiveDatabaseSession(False)

        Finally
            IsInitializingDbConnection = False

            If btnLogin IsNot Nothing Then
                btnLogin.Enabled = True
            End If
        End Try
    End Sub

    Private Function ConfigureDatabaseConnectionAsync() As Task
        Try
            Dim serverName As String = If(My.Settings.Server, "").Trim()
            Dim serverTest As String = GetSettingTextAny("Server_Test", "Server_test")

            Dim alternateServerName As String = If(My.Settings.Alternate_Server, "").Trim()
            Dim alternateServerTest As String = GetSettingTextAny("Alternate_Server_Test", "Alternate_Server_test")

            Dim databaseName As String = If(My.Settings.Database, "").Trim()
            Dim username As String = If(My.Settings.Username, "").Trim()
            Dim password As String = If(My.Settings.Password, "")

            ms_connection2 = ""
            CurrentDbServerName = ""
            CurrentDbServerIsAlternate = False
            LastConnectionError = ""

            '=========================================================
            ' INSTANT CONNECTION STRING SELECTION
            ' Order:
            ' 1. My.Settings.Server
            ' 2. My.Settings.Server_Test
            ' 3. My.Settings.Alternate_Server
            ' 4. My.Settings.Alternate_Server_Test
            '
            ' NOTE:
            ' This does not open/test the server yet.
            ' It only prepares the connection string instantly.
            '=========================================================

            If String.IsNullOrWhiteSpace(serverName) Then
                serverName = serverTest
            End If

            If String.IsNullOrWhiteSpace(serverName) Then
                serverName = alternateServerName
                CurrentDbServerIsAlternate = True
            End If

            If String.IsNullOrWhiteSpace(serverName) Then
                serverName = alternateServerTest
                CurrentDbServerIsAlternate = True
            End If

            If String.IsNullOrWhiteSpace(serverName) Then
                LastConnectionError = "Database server setting is empty."
                UpdateServerStatusLabel(False)
                Return Task.FromResult(0)
            End If

            If String.IsNullOrWhiteSpace(databaseName) Then
                LastConnectionError = "Database setting is empty."
                UpdateServerStatusLabel(False)
                Return Task.FromResult(0)
            End If

            If String.IsNullOrWhiteSpace(username) Then
                LastConnectionError = "Database username setting is empty."
                UpdateServerStatusLabel(False)
                Return Task.FromResult(0)
            End If

            ms_connection2 = BuildMySqlConnectionString(
                serverName,
                databaseName,
                username,
                password
            )

            CurrentDbServerName = serverName

            SaveActiveDatabaseSession()
            UpdateServerStatusLabel(True)

            Return Task.FromResult(0)

        Catch ex As Exception
            LastConnectionError = CleanErrorMessage(ex.Message)
            ClearActiveDatabaseSession(False)
            Return Task.FromResult(0)
        End Try
    End Function

    Private Function ConfigureAlternateDatabaseConnectionOnlyAsync() As Task
        Try
            Dim alternateServerName As String = If(My.Settings.Alternate_Server, "").Trim()
            Dim alternateServerTest As String = GetSettingTextAny("Alternate_Server_Test", "Alternate_Server_test")

            Dim databaseName As String = If(My.Settings.Database, "").Trim()
            Dim username As String = If(My.Settings.Username, "").Trim()
            Dim password As String = If(My.Settings.Password, "")

            ms_connection2 = ""
            CurrentDbServerName = ""
            CurrentDbServerIsAlternate = False
            LastConnectionError = ""

            If String.IsNullOrWhiteSpace(alternateServerName) Then
                alternateServerName = alternateServerTest
            End If

            If String.IsNullOrWhiteSpace(alternateServerName) Then
                LastConnectionError = "Alternate database server setting is empty."
                UpdateServerStatusLabel(False)
                Return Task.FromResult(0)
            End If

            If String.IsNullOrWhiteSpace(databaseName) Then
                LastConnectionError = "Database setting is empty."
                UpdateServerStatusLabel(False)
                Return Task.FromResult(0)
            End If

            If String.IsNullOrWhiteSpace(username) Then
                LastConnectionError = "Database username setting is empty."
                UpdateServerStatusLabel(False)
                Return Task.FromResult(0)
            End If

            ms_connection2 = BuildMySqlConnectionString(
                alternateServerName,
                databaseName,
                username,
                password
            )

            CurrentDbServerName = alternateServerName
            CurrentDbServerIsAlternate = True

            SaveActiveDatabaseSession()
            UpdateServerStatusLabel(True)

            Return Task.FromResult(0)

        Catch ex As Exception
            LastConnectionError = CleanErrorMessage(ex.Message)
            ClearActiveDatabaseSession(False)
            Return Task.FromResult(0)
        End Try
    End Function

    Private Function EnsureDatabaseConnectionAsync() As Task(Of Boolean)
        Try
            If Not String.IsNullOrWhiteSpace(ms_connection2) Then
                UpdateServerStatusLabel(True)
                SaveActiveDatabaseSession()
                Return Task.FromResult(True)
            End If

            ConfigureDatabaseConnectionAsync()

            If Not String.IsNullOrWhiteSpace(ms_connection2) Then
                UpdateServerStatusLabel(True)
                SaveActiveDatabaseSession()
                Return Task.FromResult(True)
            End If

            UpdateServerStatusLabel(False)
            Return Task.FromResult(False)

        Catch ex As Exception
            LastConnectionError = CleanErrorMessage(ex.Message)
            ClearActiveDatabaseSession(False)
            Return Task.FromResult(False)
        End Try
    End Function

    Private Function BuildMySqlConnectionString(ByVal serverName As String,
                                                ByVal databaseName As String,
                                                ByVal username As String,
                                                ByVal password As String) As String

        If String.IsNullOrWhiteSpace(serverName) Then
            Throw New Exception("Database server is empty.")
        End If

        If String.IsNullOrWhiteSpace(databaseName) Then
            Throw New Exception("Database setting is empty.")
        End If

        If String.IsNullOrWhiteSpace(username) Then
            Throw New Exception("Database username setting is empty.")
        End If

        Dim csb As New MySqlConnectionStringBuilder()

        csb.Server = serverName.Trim()
        csb.Database = databaseName.Trim()
        csb.UserID = username.Trim()
        csb.Password = If(password, "")
        csb.ConvertZeroDateTime = True
        csb.DefaultCommandTimeout = DB_COMMAND_TIMEOUT_SECONDS
        csb.ConnectionTimeout = DB_CONNECTION_TIMEOUT_SECONDS
        csb.CharacterSet = "latin1"

        Return csb.ConnectionString
    End Function

    Private Function CleanErrorMessage(ByVal rawMessage As String) As String
        Try
            Dim msg As String = If(rawMessage, "").Trim()

            If String.IsNullOrWhiteSpace(msg) Then
                Return "Connection failed."
            End If

            msg = Regex.Replace(msg, "\b\d{1,3}(\.\d{1,3}){3}\b", "[server]")

            Dim hideValues As New List(Of String) From {
                If(My.Settings.Server, ""),
                If(My.Settings.Alternate_Server, ""),
                GetSettingTextAny("Server_Test", "Server_test"),
                GetSettingTextAny("Alternate_Server_Test", "Alternate_Server_test")
            }

            For Each value As String In hideValues
                If Not String.IsNullOrWhiteSpace(value) Then
                    msg = msg.Replace(value, "[server]")
                End If
            Next

            Return msg

        Catch
            Return "Connection failed."
        End Try
    End Function

    Private Function func_Encrypt(ByVal lcp_s_password As String) As String
        If lcp_s_password Is Nothing Then Return ""

        lcp_s_password = lcp_s_password.Trim()

        Dim result As New System.Text.StringBuilder()

        For i As Integer = 0 To lcp_s_password.Length - 1
            Dim code As Integer = AscW(lcp_s_password(i))
            Dim encryptedCode As Integer = 255 - (code + (i + 1))

            If encryptedCode < 0 Then encryptedCode = 0
            If encryptedCode > 255 Then encryptedCode = 255

            result.Append(Chr(encryptedCode))
        Next

        Return result.ToString()
    End Function

    Private Async Sub btnLogin_Click(sender As Object, e As EventArgs) Handles btnLogin.Click
        If IsLoginProcessing Then
            MessageBox.Show(
                "Login is already processing.",
                "Login",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            )
            Exit Sub
        End If

        If tbUsername Is Nothing OrElse tbPassword Is Nothing Then
            MessageBox.Show(
                "Username or password control is not available.",
                "Validation",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            )
            Exit Sub
        End If

        Dim u As String = If(tbUsername.Text, "").Trim()
        Dim p As String = If(tbPassword.Text, "")

        If String.IsNullOrWhiteSpace(u) Then
            MessageBox.Show(
                "Please enter your username.",
                "Missing Username",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            )

            tbUsername.Focus()
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(p) Then
            MessageBox.Show(
                "Please enter your password.",
                "Missing Password",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            )

            tbPassword.Focus()
            Exit Sub
        End If

        Dim enc As String = ""

        Try
            enc = func_Encrypt(p)
        Catch ex As Exception
            MessageBox.Show(
                "Unable to process password: " & ex.Message,
                "Password Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            )
            Exit Sub
        End Try

        If String.IsNullOrWhiteSpace(enc) Then
            MessageBox.Show(
                "Password encryption failed.",
                "Validation",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            )

            tbPassword.Clear()
            tbPassword.Focus()
            Exit Sub
        End If

        Try
            IsLoginProcessing = True

            If btnLogin IsNot Nothing Then
                btnLogin.Enabled = False
            End If

            Dim connectionOk As Boolean = Await EnsureDatabaseConnectionAsync()

            If Not connectionOk Then
                UpdateServerStatusLabel(False)

                MessageBox.Show(
                    "Unable to prepare the database connection." &
                    Environment.NewLine &
                    "Last error: " & CleanErrorMessage(LastConnectionError),
                    "Database Connection",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                )

                Exit Sub
            End If

            UpdateServerStatusLabel(True)
            SaveActiveDatabaseSession()

            Dim loginOk As Boolean =
                Await ExecuteWithServerFallbackAsync(
                    Function()
                        Return ValidateLoginCredentials(u, enc)
                    End Function
                )

            If Not loginOk Then
                Exit Sub
            End If

            MessageBox.Show(
                "Login successful.",
                "Success",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            )

            SaveActiveDatabaseSession()

            Dim frm As New Homev2()
            frm.Show()
            Me.Hide()

        Catch ex As MySqlException
            UpdateServerStatusLabel(False)

            MessageBox.Show(
                "Database error: " & CleanErrorMessage(ex.Message),
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            )

        Catch ex As Exception
            UpdateServerStatusLabel(False)

            MessageBox.Show(
                "Error: " & CleanErrorMessage(ex.Message),
                "Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            )

        Finally
            IsLoginProcessing = False

            If btnLogin IsNot Nothing Then
                btnLogin.Enabled = True
            End If
        End Try
    End Sub

    Private Async Function ExecuteWithServerFallbackAsync(ByVal loginAction As Func(Of Boolean)) As Task(Of Boolean)
        Dim shouldTryAlternate As Boolean = False
        Dim firstErrorMessage As String = ""

        Try
            Return loginAction.Invoke()

        Catch ex As MySqlException
            firstErrorMessage = CleanErrorMessage(ex.Message)
            LastConnectionError = firstErrorMessage
            UpdateServerStatusLabel(False)

            If Not CurrentDbServerIsAlternate Then
                shouldTryAlternate = True
            Else
                Throw
            End If

        Catch ex As Exception
            firstErrorMessage = CleanErrorMessage(ex.Message)
            LastConnectionError = firstErrorMessage
            UpdateServerStatusLabel(False)

            If Not CurrentDbServerIsAlternate Then
                shouldTryAlternate = True
            Else
                Throw
            End If
        End Try

        If shouldTryAlternate Then
            Await ConfigureAlternateDatabaseConnectionOnlyAsync()

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                LastConnectionError = firstErrorMessage
                UpdateServerStatusLabel(False)
                Return False
            End If

            Try
                UpdateServerStatusLabel(True)
                SaveActiveDatabaseSession()

                Return loginAction.Invoke()

            Catch ex As MySqlException
                LastConnectionError = CleanErrorMessage(ex.Message)
                UpdateServerStatusLabel(False)
                Throw

            Catch ex As Exception
                LastConnectionError = CleanErrorMessage(ex.Message)
                UpdateServerStatusLabel(False)
                Throw
            End Try
        End If

        Return False
    End Function

    Private Function ValidateLoginCredentials(ByVal u As String, ByVal enc As String) As Boolean
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            UpdateServerStatusLabel(False)
            Throw New Exception("Connection string is not set.")
        End If

        If String.IsNullOrWhiteSpace(u) Then
            MessageBox.Show(
                "Please enter your username.",
                "Missing Username",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            )

            tbUsername.Focus()
            Return False
        End If

        If String.IsNullOrWhiteSpace(enc) Then
            MessageBox.Show(
                "Password encryption failed.",
                "Validation",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning
            )

            tbPassword.Clear()
            tbPassword.Focus()
            Return False
        End If

        Const sql As String =
            "SELECT " &
            "    ua.pointer, " &
            "    ua.UAUsername, " &
            "    ua.UAPassword, " &
            "    CASE " &
            "        WHEN TRIM(IFNULL(ua.UAModule,'')) IN ('SLS','SLE','SLV') THEN TRIM(ua.UAModule) " &
            "        ELSE ( " &
            "            SELECT mu.module " &
            "            FROM main_nlrc_db.m_module_users mu " &
            "            WHERE mu.user_id = ua.pointer " &
            "              AND mu.module IN ('SLS','SLE','SLV') " &
            "            ORDER BY FIELD(mu.module, 'SLS','SLE','SLV') " &
            "            LIMIT 1 " &
            "        ) " &
            "    END AS EffectiveModule " &
            "FROM main_nlrc_db.M_UserAccounts ua " &
            "WHERE ua.UAUsername = @username " &
            "  AND ua.UAActive = 1 " &
            "  AND ( " &
            "        TRIM(IFNULL(ua.UAModule,'')) IN ('SLS','SLE','SLV') " &
            "        OR EXISTS ( " &
            "            SELECT 1 " &
            "            FROM main_nlrc_db.m_module_users mu " &
            "            WHERE mu.user_id = ua.pointer " &
            "              AND mu.module IN ('SLS','SLE','SLV') " &
            "        ) " &
            "      ) " &
            "LIMIT 1;"

        Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

            cmd.CommandTimeout = DB_COMMAND_TIMEOUT_SECONDS
            cmd.Parameters.Add("@username", MySqlDbType.VarChar, 100).Value = u

            conn.Open()
            UpdateServerStatusLabel(True)

            Using r As MySqlDataReader = cmd.ExecuteReader()
                If Not r.Read() Then
                    ShowDenied()
                    Return False
                End If

                Dim dbPass As String = Convert.ToString(r("UAPassword"))

                If String.IsNullOrWhiteSpace(dbPass) Then
                    MessageBox.Show(
                        "Password record is invalid.",
                        "Access denied",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    )

                    tbPassword.Clear()
                    tbPassword.Focus()
                    Return False
                End If

                If enc <> dbPass Then
                    MessageBox.Show(
                        "Password incorrect.",
                        "Access denied",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    )

                    tbPassword.Clear()
                    tbPassword.Focus()
                    Return False
                End If

                If IsDBNull(r("pointer")) Then
                    MessageBox.Show(
                        "User pointer is missing.",
                        "Access denied",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    )

                    tbPassword.Clear()
                    tbPassword.Focus()
                    Return False
                End If

                AppSession.Username = Convert.ToString(r("UAUsername")).Trim()
                AppSession.Pointer = Convert.ToInt32(r("pointer"))
                AppSession.UAModule = Convert.ToString(r("EffectiveModule")).Trim()

                If String.IsNullOrWhiteSpace(AppSession.UAModule) Then
                    MessageBox.Show(
                        "User module could not be resolved.",
                        "Access denied",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    )

                    tbPassword.Clear()
                    tbPassword.Focus()
                    Return False
                End If

                My.Settings.SavedUserPointer = AppSession.Pointer
                My.Settings.SavedUsername = AppSession.Username

                If cbRemember.Checked Then
                    My.Settings.RememberLogin = True
                    My.Settings.LastUsername = u
                Else
                    My.Settings.RememberLogin = False
                    My.Settings.LastUsername = String.Empty
                End If

                My.Settings.Save()
            End Using
        End Using

        SaveActiveDatabaseSession()
        UpdateServerStatusLabel(True)

        Return True
    End Function

    Private Sub ShowDenied()
        MessageBox.Show(
            "Invalid credentials or unauthorized module.",
            "Access denied",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error
        )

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