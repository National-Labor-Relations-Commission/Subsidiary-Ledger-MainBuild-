Imports System.Data
Imports System.Data.OleDb
Imports System.Drawing.Printing
Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Text.RegularExpressions
Imports ClosedXML.Excel
Imports MySql.Data.MySqlClient

Public Class Homev2

    Private Sub SetAutoComputeToolTip(ctrl As Control)
        'VALIDATION
        If ctrl Is Nothing Then Exit Sub
        If ToolTipAutoCompute Is Nothing Then Exit Sub

        ToolTipAutoCompute.SetToolTip(ctrl, "Automatic Computation for Execution Fee and Deposit Fee")
    End Sub

    Private Sub SetOrderReleaseToolTip(ctrl As Control)
        If ctrl Is Nothing Then Exit Sub
        If ToolTipOrderRelease Is Nothing Then Exit Sub

        ToolTipOrderRelease.SetToolTip(ctrl, "Based on Order of Release for Execution Fee and Deposit Fee")
    End Sub


    Private _dtDisbParties As DataTable = Nothing
    Private _selectedDisbPartyIds As New HashSet(Of Integer)()
    Private _selectedDisbPartyTexts As New List(Of String)()
    Private _isBindingDisbParty As Boolean = False
    Private Const SUMMARY_ID As Integer = 0
    Private _lastSelectedOPORReceiptId As Integer = 0

    Private ms_connection2 As String = ""
    Private CurrentServerInUse As String = ""
    Private CurrentServerIsAlternate As Boolean = False

    Private Const PRIMARY_SERVER_MAX_ATTEMPTS As Integer = 3
    Private Const ALTERNATE_SERVER_MAX_ATTEMPTS As Integer = 3
    Private Const CONNECTION_RETRY_DELAY_MS As Integer = 50
    Private Const CONNECTION_TIMEOUT_SECONDS As UInteger = 5

    Private Function IsProductionEnvironment() As Boolean
        Try
            Dim env As String = If(My.Settings.Environment, "").Trim()

            Return String.Equals(env, "Production", StringComparison.OrdinalIgnoreCase) OrElse
               String.Equals(env, "PROD", StringComparison.OrdinalIgnoreCase)

        Catch
            Return True
        End Try
    End Function

    Private Sub GetHomeDatabaseSettings(ByRef primaryServer As String,
                                    ByRef alternateServer As String,
                                    ByRef databaseName As String,
                                    ByRef username As String,
                                    ByRef password As String)

        Dim isProd As Boolean = IsProductionEnvironment()

        If isProd Then
            primaryServer = If(My.Settings.Server, "").Trim()
            alternateServer = If(My.Settings.Alternate_Server, "").Trim()
            databaseName = If(My.Settings.Database, "").Trim()
            username = If(My.Settings.Username, "").Trim()
            password = If(My.Settings.Password, "")
        Else
            primaryServer = If(My.Settings.Server_test, "").Trim()
            alternateServer = If(My.Settings.Alternate_Server_Test, "").Trim()
            databaseName = If(My.Settings.Database_test, "").Trim()
            username = If(My.Settings.Username_test, "").Trim()
            password = If(My.Settings.Password_test, "")
        End If

    End Sub

    Private Function BuildHomeConnectionString(serverName As String,
                                           databaseName As String,
                                           username As String,
                                           password As String) As String

        serverName = If(serverName, "").Trim()
        databaseName = If(databaseName, "").Trim()
        username = If(username, "").Trim()
        password = If(password, "")

        If serverName = "" Then Throw New Exception("Database server is empty.")
        If databaseName = "" Then Throw New Exception("Database name is empty.")
        If username = "" Then Throw New Exception("Database username is empty.")

        Dim csb As New MySqlConnectionStringBuilder()

        csb.Server = serverName
        csb.Database = databaseName
        csb.UserID = username
        csb.Password = password
        csb.CharacterSet = "latin1"
        csb.ConvertZeroDateTime = True
        csb.ConnectionTimeout = CONNECTION_TIMEOUT_SECONDS

        Return csb.ConnectionString
    End Function

    Private Function CanOpenHomeConnection(connStr As String, ByRef err As String) As Boolean
        err = ""

        If String.IsNullOrWhiteSpace(connStr) Then
            err = "Connection string is empty."
            Return False
        End If

        Try
            Using conn As New MySqlConnection(connStr)
                conn.Open()

                Using cmd As New MySqlCommand("SELECT 1;", conn)
                    cmd.ExecuteScalar()
                End Using
            End Using

            Return True

        Catch ex As Exception
            err = ex.Message
            Return False
        End Try
    End Function

    Private Function TryUseFallbackConnectionFromSettings() As Boolean
        Try
            '=========================================================
            ' Homev2 should normally NOT use this.
            ' Login.vb should pass AppSession.ActiveDbConnectionString.
            '=========================================================
            If Not String.IsNullOrWhiteSpace(AppSession.ActiveDbConnectionString) Then
                Return TryUseConnectionFromLogin()
            End If

            MessageBox.Show(
            "No active database session was received from Login.vb." &
            Environment.NewLine &
            "Please login again.",
            "Connection Error",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error
        )

            ms_connection2 = ""
            CurrentServerInUse = ""
            CurrentServerIsAlternate = False

            Return False

        Catch ex As Exception
            MessageBox.Show(
            "Homev2 session error: " & ex.Message,
            "Connection Error",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error
        )

            ms_connection2 = ""
            CurrentServerInUse = ""
            CurrentServerIsAlternate = False

            Return False
        End Try
    End Function

    Public Sub Homev2_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Try
            '=========================================================
            ' RESTORE USER POINTER IF NEEDED
            '=========================================================
            If AppSession.Pointer <= 0 Then
                Try
                    Dim savedPtr As Integer = My.Settings.SavedUserPointer
                    If savedPtr > 0 Then AppSession.Pointer = savedPtr
                Catch
                End Try
            End If

            '=========================================================
            ' USE LOGIN.VB CONNECTION STRING ONLY
            ' Do NOT reconnect/check server here.
            ' Login.vb is the source of truth.
            '=========================================================
            If Not TryUseConnectionFromLogin() Then
                MessageBox.Show(
                "Homev2 did not receive the active database connection from Login.vb." &
                Environment.NewLine &
                "Please login again.",
                "Connection Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            )
                Me.Close()
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show(
                "Connection string is not set.",
                "Connection Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            )
                Me.Close()
                Exit Sub
            End If

            SaveActiveConnectionToSession()

            '=========================================================
            ' NORMAL HOMEV2 INITIAL LOAD
            ' NOTE: These functions will still open DB connections
            ' because they need to load actual data.
            '=========================================================
            LoadDgvRecords(dgvRecords, 1)
            LoadTransactionTypes()
            UpdateCollectionTotal()
            WireNumericCommaFormatting()

            If cmbAddCollectionCurrency1 IsNot Nothing AndAlso cmbAddCollectionCurrency1.Items.Count > 0 Then
                cmbAddCollectionCurrency1.SelectedIndex = 0
            End If

            SetAutoComputeToolTip(Label38)
            SetOrderReleaseToolTip(Label42)

        Catch ex As Exception
            MessageBox.Show(
            "Homev2 load error: " & ex.Message,
            "Connection Error",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error
        )
        End Try
    End Sub

    Private Sub btnRecordsDownloadExcelFormat_Click(sender As Object, e As EventArgs) Handles btnRecordsDownloadExcelFormat.Click
        'VALIDATION
        If btnRecordsDownloadExcelFormat Is Nothing Then Exit Sub

        Dim oldEnabled As Boolean = btnRecordsDownloadExcelFormat.Enabled

        Try
            btnRecordsDownloadExcelFormat.Enabled = False

            Using sfd As New SaveFileDialog()
                sfd.Title = "Download Excel Import Format"
                sfd.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
                sfd.FileName = "FOR_IMPORT_COLLECTION.xlsx"
                sfd.DefaultExt = "xlsx"
                sfd.AddExtension = True
                sfd.OverwritePrompt = True

                If sfd.ShowDialog(Me) <> DialogResult.OK Then Exit Sub

                If String.IsNullOrWhiteSpace(sfd.FileName) Then
                    MessageBox.Show("Invalid save location.", "Validation",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Exit Sub
                End If

                Dim excelBytes As Byte() = GetImportCollectionExcelTemplateBytes()

                If excelBytes Is Nothing OrElse excelBytes.Length = 0 Then
                    MessageBox.Show(
                    "Excel format file was not found." & Environment.NewLine & Environment.NewLine &
                    "Expected one of these:" & Environment.NewLine &
                    "1. Project Properties > Resources > Files" & Environment.NewLine &
                    "2. Resources\FOR_IMPORT_COLLECTION.xlsx copied to output folder" & Environment.NewLine & Environment.NewLine &
                    "Please rebuild the project after adding the file.",
                    "Template Missing",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                )
                    Exit Sub
                End If

                File.WriteAllBytes(sfd.FileName, excelBytes)

                MessageBox.Show(
                "Excel import format downloaded successfully." & Environment.NewLine & Environment.NewLine &
                sfd.FileName,
                "Download Complete",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information
            )
            End Using

        Catch ex As UnauthorizedAccessException
            MessageBox.Show(
            "Unable to save the Excel format to the selected location." & Environment.NewLine &
            "Please choose another folder such as Documents or Desktop." & Environment.NewLine & Environment.NewLine &
            ex.Message,
            "Permission Error",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error
        )

        Catch ex As IOException
            MessageBox.Show(
            "Unable to save the Excel format." & Environment.NewLine &
            "Please make sure the destination file is not open in Excel." & Environment.NewLine & Environment.NewLine &
            ex.Message,
            "File Error",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error
        )

        Catch ex As Exception
            MessageBox.Show(
            "Download error: " & ex.Message,
            "Download Error",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error
        )

        Finally
            btnRecordsDownloadExcelFormat.Enabled = oldEnabled
        End Try
    End Sub

    Private Function GetImportCollectionExcelTemplateBytes() As Byte()
        Try
            '=========================================================
            ' OPTION 1:
            ' File added through Project Properties > Resources > Files
            ' Resource names usually do NOT include .xlsx extension.
            '=========================================================
            Dim possibleResourceNames As String() = {
            "FOR_IMPORT_COLLECTION",
            "FOR_IMPORT_COLLECTION_xlsx",
            "FOR_IMPORT_COLLECTION.xlsx"
        }

            For Each resName As String In possibleResourceNames
                Dim obj As Object = Nothing

                Try
                    obj = My.Resources.ResourceManager.GetObject(resName)
                Catch
                    obj = Nothing
                End Try

                If obj Is Nothing Then Continue For

                If TypeOf obj Is Byte() Then
                    Return DirectCast(obj, Byte())
                End If

                If TypeOf obj Is UnmanagedMemoryStream Then
                    Using ms As New MemoryStream()
                        DirectCast(obj, UnmanagedMemoryStream).CopyTo(ms)
                        Return ms.ToArray()
                    End Using
                End If
            Next

            '=========================================================
            ' OPTION 2:
            ' File exists in project Resources folder and is copied
            ' to output directory.
            '=========================================================
            Dim possibleFilePaths As String() = {
            Path.Combine(Application.StartupPath, "Resources", "FOR_IMPORT_COLLECTION.xlsx"),
            Path.Combine(Application.StartupPath, "FOR_IMPORT_COLLECTION.xlsx"),
            Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Resources", "FOR_IMPORT_COLLECTION.xlsx"),
            Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "FOR_IMPORT_COLLECTION.xlsx")
        }

            For Each filePath As String In possibleFilePaths
                If File.Exists(filePath) Then
                    Return File.ReadAllBytes(filePath)
                End If
            Next

        Catch
        End Try

        Return Nothing
    End Function

    Private Async Sub btnRecordsImportCollection_Click(sender As Object, e As EventArgs) Handles btnRecordsImportCollection.Click
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim createdByPointer As Integer = GetCreatedByPointerFromSession()
        If createdByPointer <= 0 Then
            MessageBox.Show("Invalid logged-in user pointer. Please login again.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Using ofd As New OpenFileDialog()
            ofd.Title = "Import Collection from Excel"
            ofd.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
            ofd.Multiselect = False

            If ofd.ShowDialog(Me) <> DialogResult.OK Then Exit Sub

            Dim confirm = MessageBox.Show(
            "Import collection records from this Excel file?" & Environment.NewLine &
            Path.GetFileName(ofd.FileName) & Environment.NewLine & Environment.NewLine &
            "Note: If the Excel file is open, please save it first. The importer will read the last saved version.",
            "Confirm Import",
            MessageBoxButtons.YesNo,
            MessageBoxIcon.Question
        )

            If confirm <> DialogResult.Yes Then Exit Sub

            Dim oldEnabled As Boolean = btnRecordsImportCollection.Enabled
            Dim progressDlg As ImportProgressDialog = Nothing

            Try
                btnRecordsImportCollection.Enabled = False

                progressDlg = New ImportProgressDialog()
                progressDlg.Show(Me)
                progressDlg.UpdateProgress(0, "Preparing import...")

                Dim connStr As String = ms_connection2
                Dim excelPath As String = ofd.FileName

                Dim progress As New Progress(Of ImportProgressInfo)(
                Sub(info As ImportProgressInfo)
                    If progressDlg IsNot Nothing AndAlso Not progressDlg.IsDisposed Then
                        progressDlg.UpdateProgress(info.Percent, info.StatusText)
                    End If
                End Sub
            )

                Dim result As CollectionImportResult = Await Task.Run(
                Function()
                    Return RunCollectionImportWork(connStr, excelPath, createdByPointer, progress)
                End Function
            )

                If progressDlg IsNot Nothing AndAlso Not progressDlg.IsDisposed Then
                    progressDlg.UpdateProgress(100, "Finishing import...")
                    progressDlg.Close()
                    progressDlg.Dispose()
                    progressDlg = Nothing
                End If

                If result.NoRowsAvailable Then
                    MessageBox.Show(
                    "No rows available to import." & Environment.NewLine & Environment.NewLine &
                    "Please make sure your Excel file has data rows below the header row.",
                    "No Rows Available",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                )
                    Exit Sub
                End If

                LoadDgvRecords(dgvRecords, 1)

                MessageBox.Show(result.ToMessage(), "Import Result", MessageBoxButtons.OK, MessageBoxIcon.Information)

            Catch ex As Exception
                If progressDlg IsNot Nothing AndAlso Not progressDlg.IsDisposed Then
                    progressDlg.Close()
                    progressDlg.Dispose()
                    progressDlg = Nothing
                End If

                MessageBox.Show("Import error: " & ex.Message, "Import Error", MessageBoxButtons.OK, MessageBoxIcon.Error)

            Finally
                btnRecordsImportCollection.Enabled = oldEnabled
            End Try
        End Using
    End Sub

    Private Class ImportProgressInfo
        Public Property Percent As Integer
        Public Property StatusText As String
    End Class

    Private Class CollectionImportResult
        Public Property NoRowsAvailable As Boolean = False
        Public Property ImportedReceiptRows As Integer = 0
        Public Property ImportedCollectionRows As Integer = 0
        Public Property CreatedRecords As Integer = 0
        Public Property Skipped As Integer = 0
        Public Property Failed As Integer = 0
        Public Property Messages As New List(Of String)()

        Public Function ToMessage() As String
            If NoRowsAvailable Then
                Return "No rows available to import." & Environment.NewLine & Environment.NewLine &
                   "Please make sure your Excel file has data rows below the header row."
            End If

            Dim resultMsg As String =
            "Import finished." & Environment.NewLine & Environment.NewLine &
            "Imported receipt rows: " & ImportedReceiptRows.ToString() & Environment.NewLine &
            "Imported collection rows: " & ImportedCollectionRows.ToString() & Environment.NewLine &
            "Created SL records: " & CreatedRecords.ToString() & Environment.NewLine &
            "Skipped rows: " & Skipped.ToString() & Environment.NewLine &
            "Failed rows: " & Failed.ToString()

            If Messages IsNot Nothing AndAlso Messages.Count > 0 Then
                Dim showCount As Integer = Math.Min(Messages.Count, 20)

                resultMsg &= Environment.NewLine & Environment.NewLine &
                         "Details:" & Environment.NewLine &
                         String.Join(Environment.NewLine, Messages.GetRange(0, showCount).ToArray())

                If Messages.Count > 20 Then
                    resultMsg &= Environment.NewLine & "...and " & (Messages.Count - 20).ToString() & " more."
                End If
            End If

            Return resultMsg
        End Function
    End Class

    Private Class ImportProgressDialog
        Inherits Form

        Private ReadOnly lblStatus As New Label()
        Private ReadOnly lblPercent As New Label()
        Private ReadOnly pbImport As New ProgressBar()

        Public Sub New()
            Me.Text = "Importing Collection"
            Me.Width = 430
            Me.Height = 150
            Me.StartPosition = FormStartPosition.CenterParent
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.ControlBox = False
            Me.ShowInTaskbar = False

            lblStatus.Left = 20
            lblStatus.Top = 20
            lblStatus.Width = 370
            lblStatus.Height = 25
            lblStatus.Text = "Preparing import..."

            pbImport.Left = 20
            pbImport.Top = 55
            pbImport.Width = 370
            pbImport.Height = 25
            pbImport.Minimum = 0
            pbImport.Maximum = 100
            pbImport.Value = 0
            pbImport.Style = ProgressBarStyle.Continuous

            lblPercent.Left = 20
            lblPercent.Top = 85
            lblPercent.Width = 370
            lblPercent.Height = 20
            lblPercent.TextAlign = ContentAlignment.MiddleCenter
            lblPercent.Text = "0%"

            Me.Controls.Add(lblStatus)
            Me.Controls.Add(pbImport)
            Me.Controls.Add(lblPercent)
        End Sub

        Public Sub UpdateProgress(percent As Integer, statusText As String)
            If Me.InvokeRequired Then
                Me.BeginInvoke(New MethodInvoker(Sub()
                                                     UpdateProgress(percent, statusText)
                                                 End Sub))
                Exit Sub
            End If

            If percent < 0 Then percent = 0
            If percent > 100 Then percent = 100

            pbImport.Value = percent
            lblPercent.Text = percent.ToString() & "%"
            lblStatus.Text = If(statusText, "").Trim()

            lblStatus.Refresh()
            lblPercent.Refresh()
            pbImport.Refresh()
        End Sub
    End Class

    Private Function RunCollectionImportWork(
    connStr As String,
    excelPath As String,
    createdByPointer As Integer,
    progress As IProgress(Of ImportProgressInfo)
) As CollectionImportResult

        Dim result As New CollectionImportResult()

        'VALIDATION
        If String.IsNullOrWhiteSpace(connStr) Then Throw New Exception("Connection string is not set.")
        If String.IsNullOrWhiteSpace(excelPath) Then Throw New Exception("Excel file path is missing.")
        If Not File.Exists(excelPath) Then Throw New Exception("Excel file not found.")
        If createdByPointer <= 0 Then Throw New Exception("Invalid logged-in user pointer.")

        If progress IsNot Nothing Then
            progress.Report(New ImportProgressInfo With {.Percent = 1, .StatusText = "Reading Excel file..."})
        End If

        Dim dtExcel As DataTable = ReadFirstExcelSheetToDataTable(excelPath)

        '=========================================================
        ' NO ROWS AVAILABLE PROMPT FIX
        ' Do not throw. Return clean result.
        '=========================================================
        If dtExcel Is Nothing OrElse dtExcel.Rows.Count = 0 Then
            result.NoRowsAvailable = True
            result.Messages.Add("No rows available to import. Please add data rows below the Excel header row.")

            If progress IsNot Nothing Then
                progress.Report(New ImportProgressInfo With {
                .Percent = 100,
                .StatusText = "No rows available."
            })
            End If

            Return result
        End If

        Dim missing As String = ValidateCollectionImportColumns(dtExcel)
        If missing <> "" Then
            Throw New Exception(missing)
        End If

        Dim amountColumnMap As Dictionary(Of String, Integer) = GetImportTransactionAmountColumns()
        Dim totalRows As Integer = dtExcel.Rows.Count

        Using conn As New MySqlConnection(connStr)
            conn.Open()

            For rowIndex As Integer = 0 To totalRows - 1
                Dim row As DataRow = dtExcel.Rows(rowIndex)
                Dim excelRowNo As Integer = rowIndex + 2

                Dim percent As Integer = 5 + CInt(Math.Floor(((rowIndex + 1) / CDbl(totalRows)) * 90.0R))
                If percent > 95 Then percent = 95

                If progress IsNot Nothing Then
                    progress.Report(New ImportProgressInfo With {
                    .Percent = percent,
                    .StatusText = "Importing row " & (rowIndex + 1).ToString() & " of " & totalRows.ToString() & "..."
                })
                End If

                Dim docketNumber As String = GetImportColumnText(row,
                "Docket Number",
                "Docket No",
                "Docket",
                "Case No",
                "Case Number",
                "Docket Number *Please Add RAB Code",
                "Docket Number Please Add RAB Code"
            ).Trim()

                Dim opNo As String = GetImportColumnText(row,
                "OP No",
                "OP Number",
                "OP",
                "Reference No",
                "Reference Number",
                "Receipt No"
            ).Trim()

                Dim dateObj As Object = GetImportColumnObject(row,
                "Date",
                "Transaction Date",
                "Receipt Date",
                "OP Date",
                "Date (DD/MM/YYYY) OR (YYYY-MM-DD)",
                "Date DD/MM/YYYY OR YYYY-MM-DD"
            )

                Dim dateTextForBlankCheck As String = ""
                If dateObj IsNot Nothing AndAlso dateObj IsNot DBNull.Value Then
                    dateTextForBlankCheck = dateObj.ToString().Trim()
                End If

                Dim collectionRows As New List(Of Tuple(Of Integer, Decimal))()
                Dim amountHasError As Boolean = False

                For Each kvp As KeyValuePair(Of String, Integer) In amountColumnMap
                    Dim amountText As String = GetImportColumnText(row, kvp.Key).Trim()

                    If amountText = "" Then Continue For

                    Dim amountValue As Decimal = 0D
                    If Not TryParseImportDecimal(amountText, amountValue) Then
                        result.Failed += 1
                        result.Messages.Add($"Row {excelRowNo}: Invalid amount under {kvp.Key}.")
                        amountHasError = True
                        Exit For
                    End If

                    If amountValue > 0D Then
                        collectionRows.Add(Tuple.Create(kvp.Value, amountValue))
                    End If
                Next

                If amountHasError Then Continue For

                If docketNumber = "" AndAlso opNo = "" AndAlso dateTextForBlankCheck = "" AndAlso collectionRows.Count = 0 Then
                    result.Skipped += 1
                    Continue For
                End If

                If collectionRows.Count = 0 Then
                    result.Failed += 1
                    result.Messages.Add($"Row {excelRowNo}: No valid collection amount found.")
                    Continue For
                End If

                If docketNumber = "" Then
                    result.Failed += 1
                    result.Messages.Add($"Row {excelRowNo}: Missing Docket Number.")
                    Continue For
                End If

                If opNo = "" Then
                    result.Failed += 1
                    result.Messages.Add($"Row {excelRowNo}: Missing OP No.")
                    Continue For
                End If

                Dim transactionDate As DateTime
                If Not TryParseImportDate(dateObj, transactionDate) Then
                    result.Failed += 1
                    result.Messages.Add($"Row {excelRowNo}: Invalid Date.")
                    Continue For
                End If

                Using tx As MySqlTransaction = conn.BeginTransaction()
                    Try
                        Dim slRecordsPointer As Integer = GetSlRecordPointerByDocket(conn, tx, docketNumber)

                        If slRecordsPointer <= 0 Then
                            Dim caseId As Integer = 0
                            Dim docketId As Integer = 0

                            If Not GetCaseInfoForImport(conn, tx, docketNumber, caseId, docketId) Then
                                tx.Rollback()
                                result.Failed += 1
                                result.Messages.Add($"Row {excelRowNo}: Docket number not found in ects.cases.")
                                Continue For
                            End If

                            slRecordsPointer = InsertSlRecordForImport(conn, tx, docketNumber, caseId, docketId, createdByPointer)

                            If slRecordsPointer <= 0 Then
                                tx.Rollback()
                                result.Failed += 1
                                result.Messages.Add($"Row {excelRowNo}: Failed to create SL record.")
                                Continue For
                            End If

                            result.CreatedRecords += 1
                        End If

                        If ReceiptAlreadyExistsForImport(conn, tx, slRecordsPointer, opNo) Then
                            tx.Rollback()
                            result.Skipped += 1
                            result.Messages.Add($"Row {excelRowNo}: Skipped duplicate OP No. {opNo}.")
                            Continue For
                        End If

                        Dim payor As String = GetPayorForImport(conn, tx, docketNumber)
                        If String.IsNullOrWhiteSpace(payor) Then payor = docketNumber

                        Dim receiptPointer As Integer = InsertReceiptForImport(
                        conn,
                        tx,
                        slRecordsPointer,
                        payor,
                        "Official Receipt",
                        opNo,
                        transactionDate,
                        createdByPointer
                    )

                        If receiptPointer <= 0 Then
                            tx.Rollback()
                            result.Failed += 1
                            result.Messages.Add($"Row {excelRowNo}: Failed to insert receipt.")
                            Continue For
                        End If

                        Dim insertedCollectionCount As Integer = 0

                        For Each item As Tuple(Of Integer, Decimal) In collectionRows
                            Dim txnPointer As Integer = item.Item1
                            Dim amount As Decimal = item.Item2

                            If InsertCollectionForImport(
                            conn,
                            tx,
                            txnPointer,
                            receiptPointer,
                            slRecordsPointer,
                            amount,
                            createdByPointer
                        ) Then
                                insertedCollectionCount += 1
                            End If
                        Next

                        If insertedCollectionCount <> collectionRows.Count Then
                            tx.Rollback()
                            result.Failed += 1
                            result.Messages.Add($"Row {excelRowNo}: Failed to insert all collection rows.")
                            Continue For
                        End If

                        tx.Commit()

                        result.ImportedReceiptRows += 1
                        result.ImportedCollectionRows += insertedCollectionCount

                    Catch ex As Exception
                        Try : tx.Rollback() : Catch : End Try

                        result.Failed += 1
                        result.Messages.Add($"Row {excelRowNo}: {ex.Message}")
                    End Try
                End Using
            Next
        End Using

        If progress IsNot Nothing Then
            progress.Report(New ImportProgressInfo With {.Percent = 100, .StatusText = "Import complete."})
        End If

        Return result
    End Function

    Private Function ValidateCollectionImportColumns(dt As DataTable) As String
        'VALIDATION
        If dt Is Nothing Then Return "Excel data is missing."

        Dim missing As New List(Of String)()

        If Not HasImportColumn(dt,
        "DATE",
        "DATE (DD/MM/YYYY) OR (YYYY-MM-DD)",
        "DATE DD/MM/YYYY OR YYYY-MM-DD"
    ) Then
            missing.Add("DATE")
        End If

        If Not HasImportColumn(dt,
        "DOCKET NUMBER",
        "DOCKET NUMBER *PLEASE ADD RAB CODE",
        "DOCKET NUMBER PLEASE ADD RAB CODE",
        "DOCKET NO",
        "DOCKET"
    ) Then
            missing.Add("DOCKET NUMBER")
        End If

        If Not HasImportColumn(dt, "OP NO", "OP NUMBER", "OP") Then
            missing.Add("OP NO")
        End If

        Dim hasAmountColumn As Boolean = False
        Dim map As Dictionary(Of String, Integer) = GetImportTransactionAmountColumns()

        For Each kvp As KeyValuePair(Of String, Integer) In map
            If HasImportColumn(dt, kvp.Key) Then
                hasAmountColumn = True
                Exit For
            End If
        Next

        If Not hasAmountColumn Then
            missing.Add("At least one amount column: AWARD, INJUNCTION EXPENSE FUND, APPEAL FEE, DEPOSIT FEE, EXECUTION FEE, etc.")
        End If

        If missing.Count = 0 Then Return ""

        Return "Please add/fix these Excel column headers:" & Environment.NewLine &
           String.Join(Environment.NewLine, missing.ToArray())
    End Function

    Private Function ReadFirstExcelSheetToDataTable(filePath As String) As DataTable
        'VALIDATION
        If String.IsNullOrWhiteSpace(filePath) Then
            Throw New Exception("Missing Excel file path.")
        End If

        If Not File.Exists(filePath) Then
            Throw New Exception("Excel file not found.")
        End If

        Dim ext As String = Path.GetExtension(filePath).ToLowerInvariant()
        If ext <> ".xlsx" Then
            Throw New Exception("ClosedXML supports .xlsx files only. Please save the Excel file as .xlsx.")
        End If

        Dim tempFile As String = ""

        Try
            tempFile = CreateReadableTempExcelCopy(filePath)

            Dim dt As New DataTable()

            Using wb As New XLWorkbook(tempFile)
                Dim ws As IXLWorksheet = Nothing

                For Each sheet As IXLWorksheet In wb.Worksheets
                    If sheet.Visibility = XLWorksheetVisibility.Visible Then
                        ws = sheet
                        Exit For
                    End If
                Next

                If ws Is Nothing Then
                    Throw New Exception("No visible worksheet found in Excel file.")
                End If

                Dim usedRange As IXLRange = ws.RangeUsed()

                If usedRange Is Nothing Then
                    Return dt
                End If

                Dim firstRow As Integer = usedRange.RangeAddress.FirstAddress.RowNumber
                Dim lastRow As Integer = usedRange.RangeAddress.LastAddress.RowNumber
                Dim firstCol As Integer = usedRange.RangeAddress.FirstAddress.ColumnNumber
                Dim lastCol As Integer = usedRange.RangeAddress.LastAddress.ColumnNumber

                '=========================================================
                ' READ HEADER ROW
                '=========================================================
                For col As Integer = firstCol To lastCol
                    Dim headerText As String = GetClosedXmlCellText(ws.Cell(firstRow, col))

                    If String.IsNullOrWhiteSpace(headerText) Then
                        headerText = "Column" & (col - firstCol + 1).ToString()
                    End If

                    headerText = MakeUniqueDataColumnName(dt, headerText)
                    dt.Columns.Add(headerText, GetType(String))
                Next

                '=========================================================
                ' NO DATA ROWS BELOW HEADER
                ' Return empty DataTable with headers instead of crashing.
                '=========================================================
                If lastRow <= firstRow Then
                    Return dt
                End If

                '=========================================================
                ' READ DATA ROWS
                '=========================================================
                For rowNo As Integer = firstRow + 1 To lastRow
                    Dim dr As DataRow = dt.NewRow()
                    Dim hasValue As Boolean = False
                    Dim dtColIndex As Integer = 0

                    For col As Integer = firstCol To lastCol
                        Dim cellText As String = GetClosedXmlCellText(ws.Cell(rowNo, col))

                        If cellText <> "" Then
                            hasValue = True
                            dr(dtColIndex) = cellText
                        Else
                            dr(dtColIndex) = DBNull.Value
                        End If

                        dtColIndex += 1
                    Next

                    If hasValue Then
                        dt.Rows.Add(dr)
                    End If
                Next
            End Using

            Return dt

        Finally
            If Not String.IsNullOrWhiteSpace(tempFile) Then
                Try
                    If File.Exists(tempFile) Then File.Delete(tempFile)
                Catch
                End Try
            End If
        End Try
    End Function

    Private Function CreateReadableTempExcelCopy(sourcePath As String) As String
        'VALIDATION
        If String.IsNullOrWhiteSpace(sourcePath) Then Throw New Exception("Missing source Excel path.")
        If Not File.Exists(sourcePath) Then Throw New Exception("Source Excel file not found.")

        Dim tempFolder As String = Path.Combine(Path.GetTempPath(), "SLCollectionImport")
        Directory.CreateDirectory(tempFolder)

        Dim tempPath As String = Path.Combine(
        tempFolder,
        Guid.NewGuid().ToString("N") & Path.GetExtension(sourcePath)
    )

        Using sourceStream As New FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite Or FileShare.Delete)
            Using tempStream As New FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)
                sourceStream.CopyTo(tempStream)
            End Using
        End Using

        Return tempPath
    End Function

    Private Function GetClosedXmlCellText(cell As IXLCell) As String
        If cell Is Nothing Then Return ""

        Try
            Return cell.GetFormattedString().Trim()
        Catch
            Try
                Return cell.GetString().Trim()
            Catch
                Return ""
            End Try
        End Try
    End Function

    Private Function MakeUniqueDataColumnName(dt As DataTable, baseName As String) As String
        'VALIDATION
        If dt Is Nothing Then Return baseName

        baseName = If(baseName, "").Trim()
        If baseName = "" Then baseName = "Column"

        Dim finalName As String = baseName
        Dim counter As Integer = 1

        While dt.Columns.Contains(finalName)
            counter += 1
            finalName = baseName & "_" & counter.ToString()
        End While

        Return finalName
    End Function

    Private Function HasImportColumn(dt As DataTable, ParamArray possibleNames() As String) As Boolean
        If dt Is Nothing OrElse possibleNames Is Nothing Then Return False

        For Each col As DataColumn In dt.Columns
            Dim normalizedCol As String = NormalizeImportColumnName(col.ColumnName)

            For Each name As String In possibleNames
                If normalizedCol = NormalizeImportColumnName(name) Then Return True
            Next
        Next

        Return False
    End Function

    Private Function GetImportColumnObject(row As DataRow, ParamArray possibleNames() As String) As Object
        If row Is Nothing OrElse row.Table Is Nothing OrElse possibleNames Is Nothing Then Return Nothing

        For Each col As DataColumn In row.Table.Columns
            Dim normalizedCol As String = NormalizeImportColumnName(col.ColumnName)

            For Each name As String In possibleNames
                If normalizedCol = NormalizeImportColumnName(name) Then
                    Return row(col)
                End If
            Next
        Next

        Return Nothing
    End Function

    Private Function GetImportTransactionAmountColumns() As Dictionary(Of String, Integer)
        Dim map As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)

        '8 - MONETARY JUDGMENT AWARD
        map.Add("AWARD", 8)
        map.Add("MONETARY JUDGMENT AWARD", 8)

        '14 - INJUNCTION EXPENSE FUND
        map.Add("INJUNCTION EXPENSE FUND", 14)
        map.Add("INJUCTION EXPENSE FUND", 14) 'typo-safe

        '15 - EXTRAORDINARY REMEDY BOND
        map.Add("EXTRAORDINARY REMEDY BOND", 15)

        '2 - APPEAL FEE
        map.Add("APPEAL FEE", 2)

        '3 - LEGAL AND RESEARCH FEE
        map.Add("LEGAL AND RESEARCH FEE", 3)

        '13 - DEPOSIT FEE
        map.Add("DEPOSIT FEE", 13)

        '1 - EXECUTION FEE
        map.Add("EXECUTION FEE", 1)

        Return map
    End Function

    Private Function GetImportColumnText(row As DataRow, ParamArray possibleNames() As String) As String
        Dim obj As Object = GetImportColumnObject(row, possibleNames)

        If obj Is Nothing OrElse obj Is DBNull.Value Then Return ""

        Return obj.ToString().Trim()
    End Function

    Private Function NormalizeImportColumnName(value As String) As String
        If value Is Nothing Then Return ""

        Dim s As String = value.Trim().ToUpperInvariant()

        s = s.Replace(vbCr, "")
        s = s.Replace(vbLf, "")
        s = s.Replace(" ", "")
        s = s.Replace("_", "")
        s = s.Replace("-", "")
        s = s.Replace(".", "")
        s = s.Replace("#", "")
        s = s.Replace("*", "")
        s = s.Replace("(", "")
        s = s.Replace(")", "")
        s = s.Replace("/", "")
        s = s.Replace("\", "")
        s = s.Replace(":", "")
        s = s.Replace(";", "")
        s = s.Replace(",", "")

        Return s
    End Function

    Private Function TryParseImportDecimal(text As String, ByRef amount As Decimal) As Boolean
        amount = 0D

        'VALIDATION
        If String.IsNullOrWhiteSpace(text) Then Return False

        Dim s As String = text.Trim()

        'Clean common amount formats
        s = s.Replace("₱", "")
        s = s.Replace(",", "")
        s = s.Replace(" ", "")

        'Remove PHP regardless of casing, compatible with .NET Framework
        s = s.Replace("PHP", "")
        s = s.Replace("php", "")
        s = s.Replace("Php", "")
        s = s.Replace("PhP", "")

        s = s.Trim()

        If s = "" Then Return False

        'Handle accounting format like (1,000.00) as negative
        Dim isNegative As Boolean = False
        If s.StartsWith("(") AndAlso s.EndsWith(")") Then
            isNegative = True
            s = s.Substring(1, s.Length - 2).Trim()
        End If

        Dim parsedAmount As Decimal = 0D

        If Decimal.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, parsedAmount) OrElse
       Decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, parsedAmount) Then

            If isNegative Then parsedAmount *= -1D

            amount = parsedAmount
            Return True
        End If

        Return False
    End Function

    Private Function TryParseImportDate(value As Object, ByRef transactionDate As DateTime) As Boolean
        transactionDate = Date.MinValue

        If value Is Nothing OrElse value Is DBNull.Value Then Return False

        If TypeOf value Is DateTime Then
            transactionDate = DirectCast(value, DateTime).Date
            Return transactionDate.Year >= 1900 AndAlso transactionDate.Year <= 2100
        End If

        Dim s As String = value.ToString().Trim()
        If s = "" Then Return False

        Dim dbl As Double
        If Double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, dbl) Then
            Try
                transactionDate = DateTime.FromOADate(dbl).Date
                Return transactionDate.Year >= 1900 AndAlso transactionDate.Year <= 2100
            Catch
            End Try
        End If

        If DateTime.TryParse(s, CultureInfo.CurrentCulture, DateTimeStyles.None, transactionDate) Then
            transactionDate = transactionDate.Date
            Return transactionDate.Year >= 1900 AndAlso transactionDate.Year <= 2100
        End If

        If DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, transactionDate) Then
            transactionDate = transactionDate.Date
            Return transactionDate.Year >= 1900 AndAlso transactionDate.Year <= 2100
        End If

        Dim formats As String() = {"yyyy-MM-dd", "MM/dd/yyyy", "M/d/yyyy", "MM-dd-yyyy", "M-d-yyyy"}
        If DateTime.TryParseExact(s, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, transactionDate) Then
            transactionDate = transactionDate.Date
            Return transactionDate.Year >= 1900 AndAlso transactionDate.Year <= 2100
        End If

        Return False
    End Function

    Private Function GetSlRecordPointerByDocket(conn As MySqlConnection, tx As MySqlTransaction, docketNumber As String) As Integer
        'VALIDATION
        If conn Is Nothing Then Return 0
        docketNumber = If(docketNumber, "").Trim()
        If docketNumber = "" Then Return 0

        Dim sql As String =
"SELECT pointer
 FROM test_main_nlrc_db.new_sl_records
 WHERE docket_number = @docket_number
 ORDER BY pointer DESC
 LIMIT 1;"

        Using cmd As New MySqlCommand(sql, conn, tx)
            cmd.Parameters.AddWithValue("@docket_number", docketNumber)

            Dim obj As Object = cmd.ExecuteScalar()
            If obj Is Nothing OrElse obj Is DBNull.Value Then Return 0

            Dim ptr As Integer = 0
            Integer.TryParse(obj.ToString(), ptr)

            Return ptr
        End Using
    End Function

    Private Function GetCaseInfoForImport(
    conn As MySqlConnection,
    tx As MySqlTransaction,
    docketNumber As String,
    ByRef caseId As Integer,
    ByRef docketId As Integer
) As Boolean

        caseId = 0
        docketId = 0

        'VALIDATION
        If conn Is Nothing Then Return False
        docketNumber = If(docketNumber, "").Trim()
        If docketNumber = "" Then Return False

        Dim sql As String =
"SELECT
    c.case_id,
    COALESCE(c.docket_id, 0) AS docket_id
 FROM ects.cases c
 WHERE c.docket_number = @docket_number
 LIMIT 1;"

        Using cmd As New MySqlCommand(sql, conn, tx)
            cmd.Parameters.AddWithValue("@docket_number", docketNumber)

            Using r As MySqlDataReader = cmd.ExecuteReader()
                If Not r.Read() Then Return False

                Integer.TryParse(If(r("case_id"), "0").ToString(), caseId)
                Integer.TryParse(If(r("docket_id"), "0").ToString(), docketId)
            End Using
        End Using

        Return caseId > 0
    End Function

    Private Function InsertSlRecordForImport(
    conn As MySqlConnection,
    tx As MySqlTransaction,
    docketNumber As String,
    caseId As Integer,
    docketId As Integer,
    createdBy As Integer
) As Integer

        'VALIDATION
        If conn Is Nothing Then Return 0
        docketNumber = If(docketNumber, "").Trim()
        If docketNumber = "" Then Return 0
        If caseId <= 0 Then Return 0
        If createdBy <= 0 Then Return 0

        Dim insertSql As String =
"INSERT INTO test_main_nlrc_db.new_sl_records
    (series, docket_number, case_id, docket_id, created_by, created_at)
 VALUES
    ('', @docket_number, @case_id, @docket_id, @created_by, CURRENT_TIMESTAMP);"

        Dim newPointer As Integer = 0

        Using cmd As New MySqlCommand(insertSql, conn, tx)
            cmd.Parameters.AddWithValue("@docket_number", docketNumber)
            cmd.Parameters.Add("@case_id", MySqlDbType.Int32).Value = caseId
            cmd.Parameters.Add("@docket_id", MySqlDbType.Int32).Value = docketId
            cmd.Parameters.Add("@created_by", MySqlDbType.Int32).Value = createdBy

            cmd.ExecuteNonQuery()
            newPointer = CInt(cmd.LastInsertedId)
        End Using

        If newPointer <= 0 Then Return 0

        Dim series As String = "S" & newPointer.ToString("00000")

        Dim updateSql As String =
"UPDATE test_main_nlrc_db.new_sl_records
 SET series = @series
 WHERE pointer = @pointer;"

        Using cmd2 As New MySqlCommand(updateSql, conn, tx)
            cmd2.Parameters.AddWithValue("@series", series)
            cmd2.Parameters.Add("@pointer", MySqlDbType.Int32).Value = newPointer
            cmd2.ExecuteNonQuery()
        End Using

        Return newPointer
    End Function

    Private Function GetPayorForImport(conn As MySqlConnection, tx As MySqlTransaction, docketNumber As String) As String
        'VALIDATION
        If conn Is Nothing Then Return ""
        docketNumber = If(docketNumber, "").Trim()
        If docketNumber = "" Then Return ""

        Dim sql As String =
"SELECT
    IF(
        p.company_name = '' OR p.company_name IS NULL,
        IFNULL((
            SELECT TRIM(CONCAT(IFNULL(pr.first_name, ''), ' ', IFNULL(pr.last_name, '')))
            FROM ects.party_representatives pr
            WHERE pr.party_id = p.party_id
            LIMIT 1
        ), ''),
        p.company_name
    ) AS Payor
 FROM ects.cases c
 JOIN ects.case_parties cp
      ON cp.case_id = c.case_id
     AND cp.case_party_type LIKE 'C%'
 JOIN ects.parties p
      ON p.party_id = cp.party_id
 WHERE c.docket_number = @docket_number
 ORDER BY p.party_id ASC
 LIMIT 1;"

        Using cmd As New MySqlCommand(sql, conn, tx)
            cmd.Parameters.AddWithValue("@docket_number", docketNumber)

            Dim obj As Object = cmd.ExecuteScalar()
            If obj Is Nothing OrElse obj Is DBNull.Value Then Return ""

            Return obj.ToString().Trim()
        End Using
    End Function

    Private Function InsertReceiptForImport(
    conn As MySqlConnection,
    tx As MySqlTransaction,
    slRecordsPointer As Integer,
    payor As String,
    typeOfReceipt As String,
    referenceNo As String,
    transactionDate As DateTime,
    createdBy As Integer
) As Integer

        'VALIDATION
        If conn Is Nothing Then Return 0
        If slRecordsPointer <= 0 Then Return 0
        If createdBy <= 0 Then Return 0

        payor = If(payor, "").Trim()
        typeOfReceipt = If(typeOfReceipt, "").Trim()
        referenceNo = If(referenceNo, "").Trim()

        If payor = "" Then Return 0
        If typeOfReceipt = "" Then Return 0
        If referenceNo = "" Then Return 0

        Dim sql As String =
"INSERT INTO test_main_nlrc_db.new_sl_receipt
    (sl_records_pointer, PAYOR, type_of_receipt, reference_no, transaction_date, created_by, created_at)
 VALUES
    (@sl_records_pointer, @payor, @type_of_receipt, @reference_no, @transaction_date, @created_by, CURRENT_TIMESTAMP);"

        Using cmd As New MySqlCommand(sql, conn, tx)
            cmd.Parameters.Add("@sl_records_pointer", MySqlDbType.Int32).Value = slRecordsPointer
            cmd.Parameters.AddWithValue("@payor", payor)
            cmd.Parameters.AddWithValue("@type_of_receipt", typeOfReceipt)
            cmd.Parameters.AddWithValue("@reference_no", referenceNo)
            cmd.Parameters.Add("@transaction_date", MySqlDbType.Date).Value = transactionDate.Date
            cmd.Parameters.Add("@created_by", MySqlDbType.Int32).Value = createdBy

            cmd.ExecuteNonQuery()

            Return CInt(cmd.LastInsertedId)
        End Using
    End Function

    Private Function InsertCollectionForImport(
    conn As MySqlConnection,
    tx As MySqlTransaction,
    slTransactionTypePointer As Integer,
    slReceiptPointer As Integer,
    slRecordsPointer As Integer,
    amount As Decimal,
    createdBy As Integer
) As Boolean

        'VALIDATION
        If conn Is Nothing Then Return False
        If slTransactionTypePointer <= 0 Then Return False
        If slReceiptPointer <= 0 Then Return False
        If slRecordsPointer <= 0 Then Return False
        If amount <= 0D Then Return False
        If createdBy <= 0 Then Return False

        Dim sql As String =
"INSERT INTO test_main_nlrc_db.new_sl_collection
(
    sl_transaction_type_pointer,
    sl_receipt_pointer,
    sl_records_pointer,
    currency_type,
    conversion_rate,
    amount,
    bank_service_charge,
    is_adjustment,
    created_by,
    created_at
)
VALUES
(
    @sl_transaction_type_pointer,
    @sl_receipt_pointer,
    @sl_records_pointer,
    'PHP',
    1,
    @amount,
    0,
    0,
    @created_by,
    CURRENT_TIMESTAMP
);"

        Using cmd As New MySqlCommand(sql, conn, tx)
            cmd.Parameters.Add("@sl_transaction_type_pointer", MySqlDbType.Int32).Value = slTransactionTypePointer
            cmd.Parameters.Add("@sl_receipt_pointer", MySqlDbType.Int32).Value = slReceiptPointer
            cmd.Parameters.Add("@sl_records_pointer", MySqlDbType.Int32).Value = slRecordsPointer
            cmd.Parameters.Add("@amount", MySqlDbType.Decimal).Value = amount
            cmd.Parameters.Add("@created_by", MySqlDbType.Int32).Value = createdBy

            Return cmd.ExecuteNonQuery() > 0
        End Using
    End Function

    Private Function ReceiptAlreadyExistsForImport(
    conn As MySqlConnection,
    tx As MySqlTransaction,
    slRecordsPointer As Integer,
    referenceNo As String
) As Boolean

        'VALIDATION
        If conn Is Nothing Then Return False
        If slRecordsPointer <= 0 Then Return False

        referenceNo = If(referenceNo, "").Trim()
        If referenceNo = "" Then Return False

        Dim sql As String =
"SELECT 1
 FROM test_main_nlrc_db.new_sl_receipt
 WHERE sl_records_pointer = @sl_records_pointer
   AND reference_no = @reference_no
 LIMIT 1;"

        Using cmd As New MySqlCommand(sql, conn, tx)
            cmd.Parameters.Add("@sl_records_pointer", MySqlDbType.Int32).Value = slRecordsPointer
            cmd.Parameters.AddWithValue("@reference_no", referenceNo)

            Dim obj As Object = cmd.ExecuteScalar()
            Return obj IsNot Nothing AndAlso obj IsNot DBNull.Value
        End Using
    End Function

    Private Function ResolveImportTransactionTypePointer(
    conn As MySqlConnection,
    transactionText As String,
    ByRef pointer As Integer,
    ByRef err As String
) As Boolean

        pointer = 0
        err = ""

        transactionText = If(transactionText, "").Trim()

        If transactionText = "" Then
            err = "Missing Transaction Type Pointer / Transaction Type."
            Return False
        End If

        If Integer.TryParse(transactionText, pointer) AndAlso pointer > 0 Then
            If ImportTransactionTypeExists(conn, pointer) Then Return True

            err = "Transaction Type Pointer does not exist or is inactive: " & pointer.ToString()
            Return False
        End If

        Dim normalized As String = transactionText.Trim().ToUpperInvariant()

        If normalized.Contains("MONETARY JUDGMENT") Then
            pointer = 8
        ElseIf normalized.Contains("INJUCTION EXPENSE") OrElse normalized.Contains("INJUNCTION EXPENSE") Then
            pointer = 14
        ElseIf normalized.Contains("EXTRAORDINARY REMEDY BOND") Then
            pointer = 15
        ElseIf normalized.Contains("APPEAL FEE") Then
            pointer = 2
        ElseIf normalized.Contains("LEGAL AND RESEARCH FEE") Then
            pointer = 3
        ElseIf normalized.Contains("DEPOSIT FEE") Then
            pointer = 13
        ElseIf normalized.Contains("EXECUTION FEE") Then
            pointer = 1
        Else
            pointer = GetTransactionTypePointerByName(conn, transactionText)
        End If

        If pointer <= 0 Then
            err = "Cannot resolve Transaction Type: " & transactionText
            Return False
        End If

        If Not ImportTransactionTypeExists(conn, pointer) Then
            err = "Resolved Transaction Type Pointer is inactive or missing: " & pointer.ToString()
            Return False
        End If

        Return True
    End Function

    Private Function ImportTransactionTypeExists(conn As MySqlConnection, pointer As Integer) As Boolean
        If conn Is Nothing Then Return False
        If pointer <= 0 Then Return False

        Dim sql As String =
"SELECT 1
 FROM test_main_nlrc_db.new_sl_transaction_type
 WHERE pointer = @pointer
 LIMIT 1;"

        Using cmd As New MySqlCommand(sql, conn)
            cmd.Parameters.Add("@pointer", MySqlDbType.Int32).Value = pointer

            Dim obj As Object = cmd.ExecuteScalar()
            Return obj IsNot Nothing AndAlso obj IsNot DBNull.Value
        End Using
    End Function

    Private Function GetTransactionTypePointerByName(conn As MySqlConnection, transactionName As String) As Integer
        If conn Is Nothing Then Return 0

        transactionName = If(transactionName, "").Trim()
        If transactionName = "" Then Return 0

        Dim sql As String =
"SELECT pointer
 FROM test_main_nlrc_db.new_sl_transaction_type
 WHERE UPPER(transaction_name) = UPPER(@transaction_name)
 LIMIT 1;"

        Using cmd As New MySqlCommand(sql, conn)
            cmd.Parameters.AddWithValue("@transaction_name", transactionName)

            Dim obj As Object = cmd.ExecuteScalar()
            If obj Is Nothing OrElse obj Is DBNull.Value Then Return 0

            Dim ptr As Integer = 0
            Integer.TryParse(obj.ToString(), ptr)

            Return ptr
        End Using
    End Function
    Private Sub btnRecordsAddRecord_Click(sender As Object, e As EventArgs) Handles btnRecordsAddRecord.Click
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Connection string is not set.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '✅ Use your AppSession.Pointer loader
        Dim createdByPointer As Integer = GetCreatedByPointerFromSession()
        If createdByPointer <= 0 Then
            MessageBox.Show("Invalid logged-in user pointer.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Using dlg As New AddSlRecordDialog(ms_connection2, createdByPointer)
            AddHandler dlg.RecordCreated, Sub()
                                              RefreshDgvRecords()
                                          End Sub

            If dlg.ShowDialog(Me) = DialogResult.OK Then
                MessageBox.Show("Record created: " & dlg.CreatedSeries, "Success",
                        MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If
        End Using
    End Sub

    '✅ Re-add this function (place it in your main form code, same level as other methods)
    Private Function GetCreatedByPointerFromSession() As Integer
        'VALIDATION
        Try
            If AppSession.Pointer <= 0 Then
                Try
                    Dim savedPtr As Integer = My.Settings.SavedUserPointer
                    If savedPtr > 0 Then AppSession.Pointer = savedPtr
                Catch
                End Try
            End If
        Catch
            Return 0
        End Try

        If AppSession.Pointer <= 0 Then Return 0
        Return AppSession.Pointer
    End Function

    Private Sub RefreshDgvRecords()
        'VALIDATION
        If dgvRecords Is Nothing Then Exit Sub
        If String.IsNullOrWhiteSpace(ms_connection2) Then Exit Sub

        Try
            Using conn As New MySql.Data.MySqlClient.MySqlConnection(ms_connection2)
                conn.Open()

                Dim sql As String =
"SELECT
    rec.pointer AS rec_id,
    rec.series,
    c.docket_number,
    c.case_title,
    c.employment_type_flag,
    c.filed_date,
    CONCAT(u.lname, ' ', u.fname) AS Labor_Arbiter,

    (SELECT COUNT(*)
       FROM test_main_nlrc_db.new_sl_collection col
      WHERE col.sl_records_pointer = rec.pointer) AS collection_count,

    (SELECT COUNT(*)
       FROM test_main_nlrc_db.new_sl_disbursement dv
      WHERE dv.new_sl_records_pointer = rec.pointer) AS disbursement_count

FROM test_main_nlrc_db.new_sl_records rec
JOIN ects.cases c ON c.case_id = rec.case_id
JOIN ects_core.users u ON u.user_id = c.process_by
ORDER BY rec.pointer DESC;"

                Using da As New MySql.Data.MySqlClient.MySqlDataAdapter(sql, conn)
                    Dim dt As New DataTable()
                    da.Fill(dt)
                    dgvRecords.DataSource = dt
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Refresh error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Function TryUseConnectionFromLogin() As Boolean
        Try
            'VALIDATION
            If String.IsNullOrWhiteSpace(AppSession.ActiveDbConnectionString) Then
                ms_connection2 = ""
                CurrentServerInUse = ""
                CurrentServerIsAlternate = False
                Return False
            End If

            Dim loginConnStr As String = AppSession.ActiveDbConnectionString.Trim()
            Dim parsedServer As String = GetServerNameFromConnectionString(loginConnStr)

            If String.IsNullOrWhiteSpace(parsedServer) Then
                ms_connection2 = ""
                CurrentServerInUse = ""
                CurrentServerIsAlternate = False
                Return False
            End If

            '=========================================================
            ' IMPORTANT:
            ' Use the exact connection string from Login.vb.
            ' Do NOT compare with My.Settings here.
            ' Do NOT rebuild the string here.
            ' Do NOT open/test the server here.
            '=========================================================
            ms_connection2 = loginConnStr

            CurrentServerInUse = If(AppSession.ActiveDbServerName, "").Trim()

            If String.IsNullOrWhiteSpace(CurrentServerInUse) Then
                CurrentServerInUse = parsedServer
            End If

            CurrentServerIsAlternate = AppSession.ActiveDbServerIsAlternate

            SaveActiveConnectionToSession()

            Return True

        Catch
            ms_connection2 = ""
            CurrentServerInUse = ""
            CurrentServerIsAlternate = False
            Return False
        End Try
    End Function

    Private Function GetServerNameFromConnectionString(connStr As String) As String
        Try
            If String.IsNullOrWhiteSpace(connStr) Then Return ""

            Dim csb As New MySqlConnectionStringBuilder(connStr)
            Return If(csb.Server, "").Trim()

        Catch
            Return ""
        End Try
    End Function

    Private Sub SaveActiveConnectionToSession()
        Try
            AppSession.ActiveDbConnectionString = If(ms_connection2, "")

            If String.IsNullOrWhiteSpace(CurrentServerInUse) Then
                CurrentServerInUse = GetServerNameFromConnectionString(ms_connection2)
            End If

            AppSession.ActiveDbServerName = If(CurrentServerInUse, "")
            AppSession.ActiveDbServerIsAlternate = CurrentServerIsAlternate

        Catch
        End Try
    End Sub

    '=========================================================
    ' DISBURSEMENT: fee autofill control
    '=========================================================
    Private _feesAutoMode As Boolean = False 'Only TRUE after Distribute Equally

    Private Function IsManualFee(tb As TextBox) As Boolean
        'VALIDATION
        If tb Is Nothing Then Return False
        If tb.Tag Is Nothing Then Return False
        Return String.Equals(tb.Tag.ToString(), "MANUAL", StringComparison.OrdinalIgnoreCase)
    End Function

    Private Sub FeeBox_Enter(sender As Object, e As EventArgs)
        Dim tb = TryCast(sender, TextBox)
        If tb Is Nothing Then Exit Sub
        tb.Tag = "MANUAL"
    End Sub

    Private Function GetDocketNumberByRecId(connStr As String, recId As Integer, ByRef docketNumber As String, ByRef err As String) As Boolean
        docketNumber = ""
        err = ""

        If String.IsNullOrWhiteSpace(connStr) Then
            err = "Missing connection string."
            Return False
        End If
        If recId <= 0 Then
            err = "Invalid rec_id."
            Return False
        End If

        Dim sql As String =
"SELECT c.docket_number
 FROM test_main_nlrc_db.new_sl_records rec
 JOIN ects.cases c ON c.case_id = rec.case_id
 WHERE rec.pointer = @rec_id
 LIMIT 1;"

        Try
            Using conn As New MySqlConnection(connStr)
                conn.Open()
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@rec_id", recId)

                    Dim obj = cmd.ExecuteScalar()
                    If obj Is Nothing OrElse obj Is DBNull.Value Then
                        err = "Docket number not found for this record."
                        Return False
                    End If

                    docketNumber = obj.ToString().Trim()
                    If docketNumber = "" Then
                        err = "Docket number is empty for this record."
                        Return False
                    End If
                End Using
            End Using

            Return True

        Catch ex As Exception
            err = "DB error (GetDocketNumberByRecId): " & ex.Message
            Return False
        End Try
    End Function

    Private Function ResolveActiveRecId(ByRef recId As Integer, ByRef err As String) As Boolean
        recId = 0
        err = ""

        '1) Use cached active id
        If _activeRecId > 0 Then
            recId = _activeRecId
            Return True
        End If

        '2) Try current row in dgvRecords (if user is still there)
        If dgvRecords IsNot Nothing AndAlso dgvRecords.CurrentRow IsNot Nothing Then
            If dgvRecords.Columns.Contains("rec_id") Then
                Dim obj = dgvRecords.CurrentRow.Cells("rec_id").Value
                Dim tmp As Integer
                If obj IsNot Nothing AndAlso obj IsNot DBNull.Value AndAlso Integer.TryParse(obj.ToString(), tmp) AndAlso tmp > 0 Then
                    recId = tmp
                    _activeRecId = tmp
                    Return True
                End If
            End If
        End If

        '3) Try resolve from any docket label (fallback)
        Dim dockText As String = ""

        If lblDisbursementDocketNumber IsNot Nothing AndAlso lblDisbursementDocketNumber.Text.Trim() <> "" Then
            dockText = lblDisbursementDocketNumber.Text
        ElseIf lblCollectionDocketNumber IsNot Nothing AndAlso lblCollectionDocketNumber.Text.Trim() <> "" Then
            dockText = lblCollectionDocketNumber.Text
        ElseIf lblAddCollectionDocketNumber IsNot Nothing AndAlso lblAddCollectionDocketNumber.Text.Trim() <> "" Then
            dockText = lblAddCollectionDocketNumber.Text
        ElseIf lblAddDisbursementDocketNumber IsNot Nothing AndAlso lblAddDisbursementDocketNumber.Text.Trim() <> "" Then
            dockText = lblAddDisbursementDocketNumber.Text
        End If

        If dockText <> "" Then
            Dim tmpErr As String = ""
            Dim tmpId As Integer = 0
            If GetRecIdByDocketNumber(ms_connection2, dockText, tmpId, tmpErr) Then
                recId = tmpId
                _activeRecId = tmpId
                Return True
            End If
        End If

        err = "No active record selected. Click Collection/Disbursement from dgvRecords first (or ensure rec_id is available)."
        Return False
    End Function

    Private Const RECORDS_PAGE_SIZE As Integer = 20
    Private _recordsCurrentPage As Integer = 1
    Private _recordsTotalPages As Integer = 1

    Public Sub LoadDgvRecords(dgv As DataGridView, page As Integer)
        'VALIDATION
        If dgv Is Nothing Then Exit Sub
        If tbRecordsPageNo Is Nothing Then Exit Sub
        If btnRecordsPrev Is Nothing Then Exit Sub
        If btnRecordsNext Is Nothing Then Exit Sub

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            If Not TryUseConnectionFromLogin() Then
                MessageBox.Show(
                "No active database connection was received from Login.vb.",
                "Connection Error",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            )
                Exit Sub
            End If
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show(
            "Connection string is not set.",
            "Validation",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning
        )
            Exit Sub
        End If

        If page < 1 Then page = 1

        Try
            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()

                '=========================================================
                ' 1) COUNT TOTAL ROWS
                '=========================================================
                Dim countSql As String =
"SELECT COUNT(*)
FROM test_main_nlrc_db.new_sl_records rec
JOIN ects.cases c ON c.case_id = rec.case_id
JOIN ects_core.users u ON u.user_id = c.process_by;"

                Dim totalRows As Integer = 0

                Using cmdCount As New MySqlCommand(countSql, conn)
                    Dim obj = cmdCount.ExecuteScalar()

                    If obj IsNot Nothing AndAlso obj IsNot DBNull.Value Then
                        Integer.TryParse(obj.ToString(), totalRows)
                    End If
                End Using

                _recordsTotalPages = Math.Max(1, CInt(Math.Ceiling(totalRows / CDbl(RECORDS_PAGE_SIZE))))

                If page > _recordsTotalPages Then page = _recordsTotalPages

                _recordsCurrentPage = page

                Dim offset As Integer = (page - 1) * RECORDS_PAGE_SIZE

                '=========================================================
                ' 2) LOAD PAGE DATA
                '=========================================================
                Dim sql As String =
"SELECT
    rec.pointer AS rec_id,
    rec.series,
    c.docket_number,
    c.case_title,
    c.employment_type_flag,
    c.filed_date,
    CONCAT(u.lname, ' ', u.fname) AS Labor_Arbiter,

    (SELECT COUNT(*) 
       FROM test_main_nlrc_db.new_sl_collection col
      WHERE col.sl_records_pointer = rec.pointer) AS collection_count,

    (SELECT COUNT(*)
       FROM test_main_nlrc_db.new_sl_disbursement_group dv
       JOIN test_main_nlrc_db.new_sl_disbursement db
         ON dv.disbursement_pointer = db.pointer
      WHERE db.new_sl_records_pointer = rec.pointer) AS disbursement_count

FROM test_main_nlrc_db.new_sl_records rec
JOIN ects.cases c ON c.case_id = rec.case_id
JOIN ects_core.users u ON u.user_id = c.process_by

ORDER BY rec.pointer DESC
LIMIT @limit OFFSET @offset;"

                Dim dt As New DataTable()

                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@limit", RECORDS_PAGE_SIZE)
                    cmd.Parameters.AddWithValue("@offset", offset)

                    Using da As New MySqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using

                dgv.SuspendLayout()

                dgv.AutoGenerateColumns = True
                dgv.DataSource = Nothing
                dgv.Columns.Clear()
                dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                dgv.AllowUserToAddRows = False
                dgv.AllowUserToDeleteRows = False
                dgv.ReadOnly = True
                dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect

                dgv.DataSource = dt

                '=========================================================
                ' 3) FORMAT GRID
                '=========================================================
                If dgv.Columns.Contains("collection_count") Then
                    dgv.Columns("collection_count").Visible = False
                End If

                If dgv.Columns.Contains("disbursement_count") Then
                    dgv.Columns("disbursement_count").Visible = False
                End If

                If dgv.Columns.Contains("docket_number") Then
                    dgv.Columns("docket_number").HeaderText = "Docket No."
                End If

                If dgv.Columns.Contains("case_title") Then
                    dgv.Columns("case_title").HeaderText = "Case Title"
                End If

                If dgv.Columns.Contains("employment_type_flag") Then
                    dgv.Columns("employment_type_flag").HeaderText = "Employment Type"
                End If

                If dgv.Columns.Contains("filed_date") Then
                    dgv.Columns("filed_date").HeaderText = "Filed Date"
                    dgv.Columns("filed_date").DefaultCellStyle.Format = "yyyy-MM-dd"
                End If

                If dgv.Columns.Contains("Labor_Arbiter") Then
                    dgv.Columns("Labor_Arbiter").HeaderText = "Labor Arbiter"
                End If

                EnsureActionButtonColumn(dgv, "btnCollection", "Collection")
                EnsureActionButtonColumn(dgv, "btnDisbursement", "Disbursement")
                EnsureActionButtonColumn(dgv, "btnLedger", "Ledger")

                If dgv.Columns.Contains("rec_id") Then
                    dgv.Columns("rec_id").Visible = False
                End If

                dgv.ResumeLayout()

                '=========================================================
                ' 4) UPDATE PAGINATION UI
                '=========================================================
                tbRecordsPageNo.Text = _recordsCurrentPage.ToString() & " / " & _recordsTotalPages.ToString()
                btnRecordsPrev.Enabled = (_recordsCurrentPage > 1)
                btnRecordsNext.Enabled = (_recordsCurrentPage < _recordsTotalPages)

            End Using

        Catch ex As Exception
            MessageBox.Show(
            "Error loading records: " & ex.Message,
            "Load Error",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error
        )
        End Try
    End Sub

    Private Sub btnRecordsPrev_Click(sender As Object, e As EventArgs) Handles btnRecordsPrev.Click
        If _recordsCurrentPage <= 1 Then Exit Sub
        LoadDgvRecords(dgvRecords, _recordsCurrentPage - 1)
    End Sub

    Private Sub btnRecordsNext_Click(sender As Object, e As EventArgs) Handles btnRecordsNext.Click
        If _recordsCurrentPage >= _recordsTotalPages Then Exit Sub
        LoadDgvRecords(dgvRecords, _recordsCurrentPage + 1)
    End Sub

    Private Sub EnsureActionButtonColumn(dgv As DataGridView, colName As String, headerText As String)
        'VALIDATION
        If dgv Is Nothing Then Exit Sub
        If String.IsNullOrWhiteSpace(colName) Then Exit Sub

        If dgv.Columns.Contains(colName) Then Exit Sub

        Dim btnCol As New DataGridViewButtonColumn() With {
        .Name = colName,
        .HeaderText = "",
        .Text = headerText,
        .UseColumnTextForButtonValue = False, ' ✅ per-row text
        .AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells
    }

        dgv.Columns.Add(btnCol)
    End Sub

    Private Sub dgvRecords_CellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs) Handles dgvRecords.CellFormatting
        'VALIDATION
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
        If dgvRecords Is Nothing Then Exit Sub

        Dim colName As String = dgvRecords.Columns(e.ColumnIndex).Name

        If colName = "btnCollection" Then
            Dim n As Integer = GetRowIntValue(dgvRecords, e.RowIndex, "collection_count")
            e.Value = $"View collection ({n})"
            e.FormattingApplied = True

        ElseIf colName = "btnDisbursement" Then
            Dim n As Integer = GetRowIntValue(dgvRecords, e.RowIndex, "disbursement_count")
            e.Value = $"View disbursement ({n})"
            e.FormattingApplied = True

        ElseIf colName = "btnLedger" Then
            e.Value = "View ledger"
            e.FormattingApplied = True
        End If
    End Sub

    Private Function GetRowIntValue(dgv As DataGridView, rowIndex As Integer, columnName As String) As Integer
        'VALIDATION
        If dgv Is Nothing Then Return 0
        If rowIndex < 0 OrElse rowIndex >= dgv.Rows.Count Then Return 0
        If String.IsNullOrWhiteSpace(columnName) Then Return 0
        If Not dgv.Columns.Contains(columnName) Then Return 0

        Dim obj = dgv.Rows(rowIndex).Cells(columnName).Value
        If obj Is Nothing OrElse obj Is DBNull.Value Then Return 0

        Dim n As Integer
        If Integer.TryParse(obj.ToString(), n) Then Return n
        Return 0
    End Function

    Private Sub UpdateCountsForActiveRow(rowIndex As Integer)
        'VALIDATION
        If dgvRecords Is Nothing Then Exit Sub
        If rowIndex < 0 OrElse rowIndex >= dgvRecords.Rows.Count Then Exit Sub
        If Not dgvRecords.Columns.Contains("rec_id") Then Exit Sub

        Dim recIdObj = dgvRecords.Rows(rowIndex).Cells("rec_id").Value
        Dim recId As Integer
        If recIdObj Is Nothing OrElse recIdObj Is DBNull.Value OrElse Not Integer.TryParse(recIdObj.ToString(), recId) Then Exit Sub

        'Update cells based on current grids (quickest)
        If dgvRecords.Columns.Contains("collection_count") AndAlso dgvCollection IsNot Nothing Then
            dgvRecords.Rows(rowIndex).Cells("collection_count").Value = dgvCollection.Rows.Count
        End If
        If dgvRecords.Columns.Contains("disbursement_count") AndAlso dgvDisbursement IsNot Nothing Then
            dgvRecords.Rows(rowIndex).Cells("disbursement_count").Value = dgvDisbursement.Rows.Count
        End If

        dgvRecords.InvalidateRow(rowIndex) 'forces redraw of button text
    End Sub

    Private Sub btnDisbursementViewCollection_Click(sender As Object, e As EventArgs) Handles btnDisbursementViewCollection.Click, btnLedgerViewCollection.Click
        'VALIDATION: required tabs
        If TabControl1 Is Nothing OrElse atpCollection Is Nothing Then
            MessageBox.Show("TabControl or Collection tab not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '1) Try recId from stored variable
        Dim recId As Integer = _activeRecId

        '2) If not available, try resolve from a docket label (use whichever exists in your Disbursement tab)
        If recId <= 0 Then
            Dim dockText As String = ""

            'VALIDATION: choose available label text source
            If lblDisbursementDocketNumber IsNot Nothing AndAlso lblDisbursementDocketNumber.Text.Trim() <> "" Then
                dockText = lblDisbursementDocketNumber.Text
            ElseIf lblAddCollectionDocketNumber IsNot Nothing AndAlso lblAddCollectionDocketNumber.Text.Trim() <> "" Then
                dockText = lblAddCollectionDocketNumber.Text
            ElseIf lblCollectionDocketNumber IsNot Nothing AndAlso lblCollectionDocketNumber.Text.Trim() <> "" Then
                dockText = lblCollectionDocketNumber.Text
            End If

            If dockText = "" Then
                MessageBox.Show("No active record selected. Cannot determine recId.", "Validation",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim tmpErr As String = ""
            If Not GetRecIdByDocketNumber(ms_connection2, dockText, recId, tmpErr) Then
                MessageBox.Show(tmpErr, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            'cache it for later
            _activeRecId = recId
        End If

        'VALIDATION: final recId
        If recId <= 0 Then
            MessageBox.Show("Invalid recId.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Try
            TabControl1.SelectedTab = atpCollection
            LoadCollectionHeader(recId)
            SetActiveCollectionContext(recId)
            LoadCollectionGrid(recId)
            UpdateCollectionTotal() 'optional
        Catch ex As Exception
            MessageBox.Show("Error opening Collection view: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnCollectionViewDisbursement_Click(sender As Object, e As EventArgs) Handles btnCollectionViewDisbursement.Click, btnLedgerViewDisbursement.Click
        'VALIDATION: required tabs
        If TabControl1 Is Nothing OrElse atpDisbursement Is Nothing Then
            MessageBox.Show("TabControl or Collection tab not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '1) Try recId from stored variable
        Dim recId As Integer = _activeRecId

        '2) If not available, try resolve from a docket label (use whichever exists in your Disbursement tab)
        If recId <= 0 Then
            Dim dockText As String = ""

            'VALIDATION: choose available label text source
            If lblCollectionDocketNumber IsNot Nothing AndAlso lblCollectionDocketNumber.Text.Trim() <> "" Then
                dockText = lblCollectionDocketNumber.Text
            ElseIf lblCollectionDocketNumber IsNot Nothing AndAlso lblCollectionDocketNumber.Text.Trim() <> "" Then
                dockText = lblAddCollectionDocketNumber.Text
            ElseIf lblCollectionDocketNumber IsNot Nothing AndAlso lblCollectionDocketNumber.Text.Trim() <> "" Then
                dockText = lblCollectionDocketNumber.Text
            End If

            If dockText = "" Then
                MessageBox.Show("No active record selected. Cannot determine recId.", "Validation",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim tmpErr As String = ""
            If Not GetRecIdByDocketNumber(ms_connection2, dockText, recId, tmpErr) Then
                MessageBox.Show(tmpErr, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            'cache it for later
            _activeRecId = recId
        End If

        'VALIDATION: final recId
        If recId <= 0 Then
            MessageBox.Show("Invalid recId.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Try
            TabControl1.SelectedTab = atpDisbursement
            SetActiveCollectionContext(recId)
            LoadDisbursementGrid(recId)
            UpdateCollectionTotal() 'optional
            UpdateDisbursementTotalCollectionFromDb(recId)
            UpdateDisbursementRemainingAmountFromGrid()
        Catch ex As Exception
            MessageBox.Show("Error opening Collection view: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub


    Private Sub dgvRecords_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvRecords.CellContentClick
        If e.RowIndex < 0 Then Exit Sub

        Dim dgv = DirectCast(sender, DataGridView)

        'VALIDATION: column index
        If e.ColumnIndex < 0 OrElse e.ColumnIndex >= dgv.Columns.Count Then Exit Sub

        Dim colName As String = dgv.Columns(e.ColumnIndex).Name

        'VALIDATION: rec_id exists
        If Not dgv.Columns.Contains("rec_id") Then
            MessageBox.Show("rec_id column not found in dgvRecords. Include rec.pointer AS rec_id in your query.",
                        "Missing Column", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim recIdObj = dgv.Rows(e.RowIndex).Cells("rec_id").Value
        If recIdObj Is Nothing OrElse recIdObj Is DBNull.Value Then
            MessageBox.Show("Invalid rec_id on selected row.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim recId As Integer
        If Not Integer.TryParse(recIdObj.ToString(), recId) OrElse recId <= 0 Then
            MessageBox.Show("Invalid rec_id on selected row.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'ROUTING: which button was clicked?
        Select Case colName

            Case "btnCollection"
                _activeRecId = recId
                TabControl1.SelectedTab = atpCollection
                LoadCollectionHeader(recId)
                SetActiveCollectionContext(recId)
                LoadCollectionGrid(recId)
                UpdateCollectionTotal()

            Case "btnDisbursement"
                _activeRecId = recId
                TabControl1.SelectedTab = atpDisbursement
                LoadDisbursementGrid(recId)
                LoadCollectionHeader(recId)
                SetActiveCollectionContext(recId)
                UpdateDisbursementTotalCollectionFromDb(recId)
                UpdateDisbursementRemainingAmountFromGrid()

            Case "btnLedger"
                OpenLedgerForRecord(recId)
            Case Else
                Exit Sub
        End Select
    End Sub

    Private Sub tbRecordsSearch_TextChanged(sender As Object, e As EventArgs) Handles tbRecordsSearch.TextChanged
        ApplyRecordsSearchFilter()
    End Sub

    Private Sub ApplyRecordsSearchFilter()
        'VALIDATION
        If dgvRecords Is Nothing Then Exit Sub

        Dim dt As DataTable = TryCast(dgvRecords.DataSource, DataTable)
        If dt Is Nothing Then
            Dim bsTry As BindingSource = TryCast(dgvRecords.DataSource, BindingSource)
            If bsTry IsNot Nothing Then dt = TryCast(bsTry.DataSource, DataTable)
        End If

        If dt Is Nothing Then
            'No DataTable backing -> cannot DataView filter
            Exit Sub
        End If

        Dim term As String = If(tbRecordsSearch.Text, "").Trim()

        'Clear filter
        If term = "" Then
            dt.DefaultView.RowFilter = ""
            Return
        End If

        'Escape RowFilter special characters and single quotes
        term = term.Replace("'", "''")
        term = EscapeRowFilterLikeValue(term)

        'Build filter across all visible columns
        Dim parts As New List(Of String)()

        For Each col As DataGridViewColumn In dgvRecords.Columns
            If col Is Nothing Then Continue For
            If Not col.Visible Then Continue For

            Dim colName As String = col.DataPropertyName
            If String.IsNullOrWhiteSpace(colName) Then colName = col.Name

            'VALIDATION: column exists in DataTable
            If Not dt.Columns.Contains(colName) Then Continue For

            parts.Add($"CONVERT([{colName}], 'System.String') LIKE '%{term}%'")
        Next

        If parts.Count = 0 Then
            dt.DefaultView.RowFilter = ""
            Return
        End If

        dt.DefaultView.RowFilter = String.Join(" OR ", parts)
    End Sub



    Private Sub LoadCollectionHeader(recId As Integer)
        Dim sql As String =
"SELECT rec.series,
        c.docket_number,
        c.case_title,
        c.employment_type_flag,
        c.filed_date,
        CONCAT(u.lname, ' ', u.fname) AS labor_arbiter,
        pe.deploy_nature_code,
        (SELECT COUNT(DISTINCT party_id)
           FROM ects.case_parties
          WHERE case_id = c.case_id AND case_party_type LIKE 'P%') AS complainants,
        (SELECT COUNT(DISTINCT party_id)
           FROM ects.case_parties
          WHERE case_id = c.case_id AND case_party_type LIKE 'C%') AS respondents
 FROM test_main_nlrc_db.new_sl_records rec
 JOIN ects.cases c ON c.case_id = rec.case_id
 JOIN ects_core.users u ON u.user_id = c.process_by
 JOIN ects.case_parties cp ON cp.case_id = c.case_id
 JOIN ects.party_employments pe ON pe.party_id = cp.party_id
 WHERE rec.pointer = @rec_id
 LIMIT 1;"

        'Helper: set label text safely
        Dim SetLbl =
        Sub(lbl As Label, txt As String)
            'VALIDATION
            If lbl Is Nothing Then Exit Sub
            lbl.Text = If(txt, "").Trim()
        End Sub

        Try
            'VALIDATION
            If String.IsNullOrWhiteSpace(ms_connection2) Then
                MessageBox.Show("Missing database connection string.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If
            If recId <= 0 Then
                MessageBox.Show("Invalid rec_id.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Using conn As New MySqlConnection(ms_connection2)
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@rec_id", recId)
                    conn.Open()

                    Using r = cmd.ExecuteReader()
                        If Not r.Read() Then Exit Sub

                        Dim series As String = If(r("series"), "").ToString()
                        Dim docket As String = If(r("docket_number"), "").ToString()
                        Dim caseTitle As String = If(r("case_title"), "").ToString()
                        Dim empFlag As String = If(r("employment_type_flag"), "").ToString()

                        Dim filedDateStr As String =
                        If(IsDBNull(r("filed_date")), "", Convert.ToDateTime(r("filed_date")).ToString("yyyy-MM-dd"))

                        Dim arbiter As String = If(r("labor_arbiter"), "").ToString()
                        Dim deployNature As String = If(r("deploy_nature_code"), "").ToString()

                        Dim compl As String = If(IsDBNull(r("complainants")), "0", r("complainants").ToString())
                        Dim resp As String = If(IsDBNull(r("respondents")), "0", r("respondents").ToString())

                        '=====================================================
                        ' ✅ WRITE VALUES ONLY TO THE NEW *1 LABELS
                        '=====================================================

                        'Series
                        SetLbl(lblCollectionSeries1, series)
                        SetLbl(lblDisbursementSeries1, series)
                        SetLbl(lblLedgerSeries1, series)

                        'Docket Number
                        SetLbl(lblCollectionDocketNumber1, docket)
                        SetLbl(lblDisbursementDocketNumber1, docket)
                        SetLbl(lblLedgerDocketNumber1, docket)

                        'Case Title
                        SetLbl(lblCollectionCaseTitle1, caseTitle)
                        SetLbl(lblDisbursementCaseTitle1, caseTitle)
                        SetLbl(lblLedgerCaseTitle1, caseTitle)

                        'LO / OFW
                        SetLbl(lblCollectionLOOFW1, empFlag)
                        SetLbl(lblDisbursementLOOFW1, empFlag)
                        SetLbl(lblLedgerLOOFW1, empFlag)

                        'LB / SB
                        SetLbl(lblCollectionLBSB1, deployNature)
                        SetLbl(lblDisbursementLBSB1, deployNature)
                        SetLbl(lblLedgerLBSB1, deployNature)

                        'Filed Date
                        SetLbl(lblCollectionFiledDate1, filedDateStr)
                        SetLbl(lblDisbursementFiledDate1, filedDateStr)
                        SetLbl(lblLedgerFiledDate1, filedDateStr)

                        'Labor Arbiter
                        SetLbl(lblCollectionLaborArbiter1, arbiter)
                        SetLbl(lblDisbursementLaborArbiter1, arbiter)
                        SetLbl(lblLedgerLaborArbiter1, arbiter)

                        'Complainants
                        SetLbl(lblCollectionComplainant1, compl)
                        SetLbl(lblDisbursementComplainant1, compl)
                        SetLbl(lblLedgerComplainant1, compl)

                        'Respondents
                        SetLbl(lblCollectionRespondent1, resp)
                        SetLbl(lblDisbursementRespondent1, resp)
                        SetLbl(lblLedgerRespondent1, resp)

                    End Using
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading collection header: " & ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

        UpdateCollectionTotal()
    End Sub

    Private Function ParseDecimalFromLabelText(lbl As Label) As Decimal
        'VALIDATION
        If lbl Is Nothing Then Return 0D

        Dim s As String = If(lbl.Text, "").Trim()
        If s = "" Then Return 0D

        'Remove common currency symbols and commas
        s = s.Replace("₱", "").Replace(",", "").Trim()

        Dim d As Decimal
        If Decimal.TryParse(s, Globalization.NumberStyles.Any, Globalization.CultureInfo.CurrentCulture, d) Then Return d
        If Decimal.TryParse(s, Globalization.NumberStyles.Any, Globalization.CultureInfo.InvariantCulture, d) Then Return d

        Return 0D
    End Function

    Private Function GetGridSumAmountAvailable(dgv As DataGridView) As Decimal
        'VALIDATION
        If dgv Is Nothing OrElse dgv.Rows Is Nothing Then Return 0D
        If Not dgv.Columns.Contains("amount_available") Then Return 0D

        Dim sum As Decimal = 0D

        For Each r As DataGridViewRow In dgv.Rows
            If r Is Nothing OrElse r.IsNewRow Then Continue For

            'VOID RULE:
            'status = 0 means cancelled/void, so do NOT deduct from remaining amount.
            If IsVoidDisbursementRow(dgv, r) Then Continue For

            Dim obj As Object = r.Cells("amount_available").Value
            If obj Is Nothing OrElse obj Is DBNull.Value Then Continue For

            Dim s As String = obj.ToString().Trim().Replace("₱", "").Replace(",", "")
            Dim d As Decimal

            If Decimal.TryParse(s, Globalization.NumberStyles.Any, Globalization.CultureInfo.CurrentCulture, d) OrElse
           Decimal.TryParse(s, Globalization.NumberStyles.Any, Globalization.CultureInfo.InvariantCulture, d) Then

                sum += d
            End If
        Next

        Return sum
    End Function

    Public Sub UpdateDisbursementRemainingAmountFromGrid()
        'VALIDATION
        If lblDisbursementRemainingAmount1 Is Nothing Then Exit Sub
        If lblDisbursementTotalCollection1 Is Nothing Then
            lblDisbursementRemainingAmount1.Text = "0.00"
            Exit Sub
        End If
        If dgvDisbursement Is Nothing Then
            lblDisbursementRemainingAmount1.Text = "0.00"
            Exit Sub
        End If

        Dim totalCollection As Decimal = ParseDecimalFromLabelText(lblDisbursementTotalCollection1)
        Dim totalAvail As Decimal = GetGridSumAmountAvailable(dgvDisbursement)

        Dim remaining As Decimal = totalCollection - totalAvail

        'Optional clamp (recommended)
        If remaining < 0D Then remaining = 0D

        lblDisbursementRemainingAmount1.Text = remaining.ToString("N2")
    End Sub

    Private Sub SetHeaderValue(valueLabel As Label, valueText As String)
        'VALIDATION
        If valueLabel Is Nothing Then Exit Sub
        valueLabel.Text = If(valueText, "").Trim()
    End Sub

    Private Sub LoadCollectionGrid(recId As Integer)
        Dim sql As String =
        "SELECT 
       col.pointer AS collection_id,
       rec.pointer AS receipt_id,
       rec.PAYOR AS Payor,
       col.sl_transaction_type_pointer,
       rec.type_of_receipt,
       rec.reference_no,
       rec.transaction_date,
       tr.transaction_name,
       col.currency_type,
       col.conversion_rate,
       col.amount,
       col.bank_service_charge
FROM test_main_nlrc_db.new_sl_collection col
JOIN test_main_nlrc_db.new_sl_receipt rec 
    ON rec.pointer = col.sl_receipt_pointer
JOIN test_main_nlrc_db.new_sl_transaction_type tr 
    ON tr.pointer = col.sl_transaction_type_pointer
WHERE col.sl_records_pointer = @rec_id;"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2)
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@rec_id", recId)
                    Using da As New MySqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            dgvCollection.AutoGenerateColumns = True
            dgvCollection.DataSource = Nothing
            dgvCollection.Columns.Clear()
            dgvCollection.DataSource = dt
            dgvCollection.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dgvCollection.AllowUserToAddRows = False
            dgvCollection.AllowUserToDeleteRows = False
            dgvCollection.ReadOnly = True
            dgvCollection.SelectionMode = DataGridViewSelectionMode.FullRowSelect

            'Hide ID columns
            If dgvCollection.Columns.Contains("collection_id") Then dgvCollection.Columns("collection_id").Visible = False
            If dgvCollection.Columns.Contains("receipt_id") Then dgvCollection.Columns("receipt_id").Visible = False
            If dgvCollection.Columns.Contains("sl_transaction_type_pointer") Then dgvCollection.Columns("sl_transaction_type_pointer").Visible = False

            'Optional: nicer headers
            If dgvCollection.Columns.Contains("type_of_receipt") Then dgvCollection.Columns("type_of_receipt").HeaderText = "Receipt Type"
            If dgvCollection.Columns.Contains("reference_no") Then dgvCollection.Columns("reference_no").HeaderText = "Receipt No."
            If dgvCollection.Columns.Contains("transaction_name") Then dgvCollection.Columns("transaction_name").HeaderText = "Transaction"
            If dgvCollection.Columns.Contains("currency_type") Then dgvCollection.Columns("currency_type").HeaderText = "Currency"
            If dgvCollection.Columns.Contains("conversion_rate") Then dgvCollection.Columns("conversion_rate").HeaderText = "Rate"
            If dgvCollection.Columns.Contains("bank_service_charge") Then dgvCollection.Columns("bank_service_charge").HeaderText = "Bank Charge"
            If dgvCollection.Columns.Contains("transaction_date") Then
                dgvCollection.Columns("transaction_date").HeaderText = "Transaction Date"
                dgvCollection.Columns("transaction_date").DefaultCellStyle.Format = "MM-dd-yyyy"
            End If
            'Formats
            If dgvCollection.Columns.Contains("conversion_rate") Then dgvCollection.Columns("conversion_rate").DefaultCellStyle.Format = "N2"
            If dgvCollection.Columns.Contains("amount") Then dgvCollection.Columns("amount").DefaultCellStyle.Format = "N2"
            If dgvCollection.Columns.Contains("bank_service_charge") Then dgvCollection.Columns("bank_service_charge").DefaultCellStyle.Format = "N2"

            '✅ Add Update button at rightmost
            EnsureCollectionUpdateButtonColumn(dgvCollection)

        Catch ex As Exception
            MessageBox.Show("Error loading dgvCollection: " & ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub EnsureCollectionUpdateButtonColumn(dgv As DataGridView)
        'VALIDATION
        If dgv Is Nothing Then Exit Sub

        Dim colName As String = "btnUpdateCollection"
        If dgv.Columns.Contains(colName) Then Exit Sub

        Dim btnCol As New DataGridViewButtonColumn() With {
        .Name = colName,
        .HeaderText = "",
        .Text = "Update",
        .UseColumnTextForButtonValue = True,
        .AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells
    }
        dgv.Columns.Add(btnCol)
    End Sub

    Private Sub dgvCollection_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvCollection.CellContentClick
        'VALIDATION
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
        If dgvCollection Is Nothing Then Exit Sub

        Dim colName As String = dgvCollection.Columns(e.ColumnIndex).Name
        If Not String.Equals(colName, "btnUpdateCollection", StringComparison.OrdinalIgnoreCase) Then Exit Sub

        Dim r As DataGridViewRow = dgvCollection.Rows(e.RowIndex)
        If r Is Nothing OrElse r.IsNewRow Then Exit Sub

        'VALIDATION: required columns
        If Not dgvCollection.Columns.Contains("collection_id") OrElse Not dgvCollection.Columns.Contains("receipt_id") Then
            MessageBox.Show("Missing required ID columns (collection_id / receipt_id). Reload dgvCollection with IDs.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If Not dgvCollection.Columns.Contains("transaction_date") Then
            MessageBox.Show("Missing transaction_date column. Reload dgvCollection with transaction_date.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim collectionId As Integer = 0
        Dim receiptId As Integer = 0
        Integer.TryParse(If(r.Cells("collection_id").Value, "0").ToString(), collectionId)
        Integer.TryParse(If(r.Cells("receipt_id").Value, "0").ToString(), receiptId)
        If collectionId <= 0 OrElse receiptId <= 0 Then
            MessageBox.Show("Invalid row IDs for update.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'Initial values
        Dim initReceiptType As String = If(r.Cells("type_of_receipt").Value, "").ToString()
        Dim initRefNo As String = If(r.Cells("reference_no").Value, "").ToString()

        Dim initTxnDate As DateTime = Date.Today
        Dim objDt As Object = r.Cells("transaction_date").Value
        If objDt IsNot Nothing AndAlso objDt IsNot DBNull.Value Then
            DateTime.TryParse(objDt.ToString(), initTxnDate)
        End If
        initTxnDate = initTxnDate.Date

        Dim initTxnPtr As Integer = 0
        If dgvCollection.Columns.Contains("sl_transaction_type_pointer") Then
            Integer.TryParse(If(r.Cells("sl_transaction_type_pointer").Value, "0").ToString(), initTxnPtr)
        End If

        Dim initCurrency As String = If(r.Cells("currency_type").Value, "PHP").ToString()
        Dim initRate As Decimal = ToDecimalSafe(If(r.Cells("conversion_rate").Value, "0").ToString())
        Dim initAmt As Decimal = ToDecimalSafe(If(r.Cells("amount").Value, "0").ToString())
        Dim initBank As Decimal = ToDecimalSafe(If(r.Cells("bank_service_charge").Value, "0").ToString())

        'Ensure txn types loaded
        If _dtTransactionTypes Is Nothing OrElse _dtTransactionTypes.Rows.Count = 0 Then
            LoadTransactionTypes()
        End If

        Using dlg As New UpdateCollectionRowDialog(
        connStr:=ms_connection2,
        collectionId:=collectionId,
        receiptId:=receiptId,
        dtTxnTypes:=_dtTransactionTypes,
        initReceiptType:=initReceiptType,
        initReferenceNo:=initRefNo,
        initTransactionDate:=initTxnDate,
        initTxnTypePtr:=initTxnPtr,
        initCurrency:=initCurrency,
        initRate:=initRate,
        initAmount:=initAmt,
        initBankCharge:=initBank
    )
            If dlg.ShowDialog(Me) = DialogResult.OK Then
                RefreshCollectionGrid()
            End If
        End Using
    End Sub

    Public Class UpdateCollectionRowDialog
        Inherits Form

        Private ReadOnly _connStr As String
        Private ReadOnly _collectionId As Integer
        Private ReadOnly _receiptId As Integer
        Private ReadOnly _dtTxn As DataTable

        'Initial values (for change list)
        Private ReadOnly _initReceiptType As String
        Private ReadOnly _initRefNo As String
        Private ReadOnly _initTxnDate As DateTime
        Private ReadOnly _initTxnPtr As Integer
        Private ReadOnly _initCurrency As String
        Private ReadOnly _initRate As Decimal
        Private ReadOnly _initAmount As Decimal
        Private ReadOnly _initBank As Decimal

        'UI
        Private ReadOnly cmbReceiptType As New ComboBox()
        Private ReadOnly tbRefNo As New TextBox()
        Private ReadOnly dtpTxnDate As New DateTimePicker()
        Private ReadOnly cmbTxn As New ComboBox()
        Private ReadOnly cmbCurrency As New ComboBox()
        Private ReadOnly tbRate As New TextBox()
        Private ReadOnly tbAmount As New TextBox()
        Private ReadOnly tbBank As New TextBox()

        Private ReadOnly btnUpdate As New Button()
        Private ReadOnly btnCancel As New Button()

        Public Sub New(connStr As String,
                   collectionId As Integer,
                   receiptId As Integer,
                   dtTxnTypes As DataTable,
                   initReceiptType As String,
                   initReferenceNo As String,
                   initTransactionDate As DateTime,
                   initTxnTypePtr As Integer,
                   initCurrency As String,
                   initRate As Decimal,
                   initAmount As Decimal,
                   initBankCharge As Decimal)

            'VALIDATION
            If String.IsNullOrWhiteSpace(connStr) Then Throw New ArgumentException("connStr is required.")
            If collectionId <= 0 Then Throw New ArgumentException("collectionId must be > 0.")
            If receiptId <= 0 Then Throw New ArgumentException("receiptId must be > 0.")
            If dtTxnTypes Is Nothing Then Throw New ArgumentException("dtTxnTypes is required.")

            _connStr = connStr
            _collectionId = collectionId
            _receiptId = receiptId
            _dtTxn = dtTxnTypes

            _initReceiptType = If(initReceiptType, "").Trim()
            _initRefNo = If(initReferenceNo, "").Trim()
            _initTxnDate = initTransactionDate.Date
            _initTxnPtr = initTxnTypePtr
            _initCurrency = If(initCurrency, "PHP").Trim().ToUpperInvariant()
            _initRate = initRate
            _initAmount = initAmount
            _initBank = initBankCharge

            BuildUI()
            BindData()
        End Sub

        Private Sub BuildUI()
            Me.Text = "Update Collection Row"
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.StartPosition = FormStartPosition.CenterParent
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.Width = 540
            Me.Height = 420

            Dim y As Integer = 15
            Dim lblW As Integer = 130
            Dim xLbl As Integer = 15
            Dim xCtl As Integer = 155
            Dim wCtl As Integer = 350
            Dim hCtl As Integer = 26
            Dim gap As Integer = 10

            Dim MakeLabel = Function(txt As String, top As Integer) As Label
                                Return New Label() With {.Text = txt, .Left = xLbl, .Top = top + 5, .Width = lblW}
                            End Function

            'Receipt Type
            Me.Controls.Add(MakeLabel("Receipt Type:", y))
            cmbReceiptType.Left = xCtl : cmbReceiptType.Top = y : cmbReceiptType.Width = wCtl : cmbReceiptType.Height = hCtl
            cmbReceiptType.DropDownStyle = ComboBoxStyle.DropDownList
            Me.Controls.Add(cmbReceiptType)
            y += hCtl + gap

            'Receipt No
            Me.Controls.Add(MakeLabel("Receipt No:", y))
            tbRefNo.Left = xCtl : tbRefNo.Top = y : tbRefNo.Width = wCtl : tbRefNo.Height = hCtl
            Me.Controls.Add(tbRefNo)
            y += hCtl + gap

            'Transaction Date ✅
            Me.Controls.Add(MakeLabel("Transaction Date:", y))
            dtpTxnDate.Left = xCtl : dtpTxnDate.Top = y : dtpTxnDate.Width = wCtl : dtpTxnDate.Height = hCtl
            dtpTxnDate.Format = DateTimePickerFormat.Custom
            dtpTxnDate.CustomFormat = "yyyy-MM-dd"
            Me.Controls.Add(dtpTxnDate)
            y += hCtl + gap

            'Transaction Type
            Me.Controls.Add(MakeLabel("Transaction:", y))
            cmbTxn.Left = xCtl : cmbTxn.Top = y : cmbTxn.Width = wCtl : cmbTxn.Height = hCtl
            cmbTxn.DropDownStyle = ComboBoxStyle.DropDownList
            Me.Controls.Add(cmbTxn)
            y += hCtl + gap

            'Currency
            Me.Controls.Add(MakeLabel("Currency:", y))
            cmbCurrency.Left = xCtl : cmbCurrency.Top = y : cmbCurrency.Width = wCtl : cmbCurrency.Height = hCtl
            cmbCurrency.DropDownStyle = ComboBoxStyle.DropDownList
            cmbCurrency.Items.AddRange(New Object() {"PHP", "USD"})
            Me.Controls.Add(cmbCurrency)
            y += hCtl + gap

            'Rate
            Me.Controls.Add(MakeLabel("Rate:", y))
            tbRate.Left = xCtl : tbRate.Top = y : tbRate.Width = wCtl : tbRate.Height = hCtl
            Me.Controls.Add(tbRate)
            y += hCtl + gap

            'Amount
            Me.Controls.Add(MakeLabel("Amount:", y))
            tbAmount.Left = xCtl : tbAmount.Top = y : tbAmount.Width = wCtl : tbAmount.Height = hCtl
            Me.Controls.Add(tbAmount)
            y += hCtl + gap

            'Bank Charge
            Me.Controls.Add(MakeLabel("Bank Charge:", y))
            tbBank.Left = xCtl : tbBank.Top = y : tbBank.Width = wCtl : tbBank.Height = hCtl
            Me.Controls.Add(tbBank)
            y += hCtl + 18

            btnUpdate.Text = "Update"
            btnUpdate.Left = xCtl
            btnUpdate.Top = y
            btnUpdate.Width = 140
            AddHandler btnUpdate.Click, AddressOf BtnUpdate_Click

            btnCancel.Text = "Cancel"
            btnCancel.Left = xCtl + 150
            btnCancel.Top = y
            btnCancel.Width = 140
            btnCancel.DialogResult = DialogResult.Cancel

            Me.Controls.Add(btnUpdate)
            Me.Controls.Add(btnCancel)

            Me.AcceptButton = btnUpdate
            Me.CancelButton = btnCancel
        End Sub

        Private Sub BindData()
            'Bind txn types
            Dim bs As New BindingSource()
            bs.DataSource = _dtTxn
            cmbTxn.DataSource = bs
            cmbTxn.DisplayMember = "transaction_name"
            cmbTxn.ValueMember = "pointer"

            'Receipt type list
            cmbReceiptType.Items.Clear()
            cmbReceiptType.Items.AddRange(New Object() {"Official Receipt", "Order of Payment", "Disbursement", "JEV"})

            If cmbReceiptType.Items.Contains(_initReceiptType) Then
                cmbReceiptType.SelectedItem = _initReceiptType
            Else
                cmbReceiptType.SelectedIndex = If(cmbReceiptType.Items.Count > 0, 0, -1)
            End If

            tbRefNo.Text = _initRefNo

            dtpTxnDate.Value = If(_initTxnDate.Year < 1900 OrElse _initTxnDate.Year > 2100, Date.Today, _initTxnDate)

            If _initTxnPtr > 0 Then
                cmbTxn.SelectedValue = _initTxnPtr
            Else
                cmbTxn.SelectedIndex = -1
            End If

            If _initCurrency = "USD" Then
                cmbCurrency.SelectedItem = "USD"
            Else
                cmbCurrency.SelectedItem = "PHP"
            End If

            tbRate.Text = If(_initRate <= 0D, "1", _initRate.ToString("N2"))
            tbAmount.Text = _initAmount.ToString("N2")
            tbBank.Text = _initBank.ToString("N2")
        End Sub

        Private Sub BtnUpdate_Click(sender As Object, e As EventArgs)
            'VALIDATION
            Dim newReceiptType As String = If(cmbReceiptType.Text, "").Trim()
            Dim newRefNo As String = If(tbRefNo.Text, "").Trim()
            Dim newTxnDate As DateTime = dtpTxnDate.Value.Date

            Dim newTxnPtr As Integer = 0
            If cmbTxn.SelectedValue IsNot Nothing Then Integer.TryParse(cmbTxn.SelectedValue.ToString(), newTxnPtr)

            Dim newCurrency As String = If(cmbCurrency.Text, "PHP").Trim().ToUpperInvariant()
            If newCurrency <> "PHP" AndAlso newCurrency <> "USD" Then newCurrency = "PHP"

            Dim newRate As Decimal = ToDec(tbRate.Text, defaultVal:=1D)
            Dim newAmt As Decimal = ToDec(tbAmount.Text, defaultVal:=0D)
            Dim newBank As Decimal = ToDec(tbBank.Text, defaultVal:=0D)

            If String.IsNullOrWhiteSpace(newReceiptType) Then
                MessageBox.Show("Receipt Type is required.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If
            If String.IsNullOrWhiteSpace(newRefNo) Then
                MessageBox.Show("Receipt No is required.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If
            If newTxnDate.Year < 1900 OrElse newTxnDate.Year > 2100 Then
                MessageBox.Show("Invalid Transaction Date.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If
            If newTxnPtr <= 0 Then
                MessageBox.Show("Transaction is required.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If
            If newAmt <= 0D Then
                MessageBox.Show("Amount must be greater than 0.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If newRate <= 0D Then newRate = 1D
            If newCurrency = "PHP" Then newRate = 1D

            If newBank < 0D Then
                MessageBox.Show("Bank Charge cannot be negative.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            'Build change list
            Dim changes As New List(Of String)()

            If Not String.Equals(_initReceiptType, newReceiptType, StringComparison.OrdinalIgnoreCase) Then
                changes.Add($"Receipt Type: '{_initReceiptType}' → '{newReceiptType}'")
            End If
            If Not String.Equals(_initRefNo, newRefNo, StringComparison.OrdinalIgnoreCase) Then
                changes.Add($"Receipt No: '{_initRefNo}' → '{newRefNo}'")
            End If
            If _initTxnDate.Date <> newTxnDate.Date Then
                changes.Add($"Transaction Date: {_initTxnDate:yyyy-MM-dd} → {newTxnDate:yyyy-MM-dd}")
            End If
            If _initTxnPtr <> newTxnPtr Then
                changes.Add($"Transaction Ptr: {_initTxnPtr} → {newTxnPtr}")
            End If
            If Not String.Equals(_initCurrency, newCurrency, StringComparison.OrdinalIgnoreCase) Then
                changes.Add($"Currency: '{_initCurrency}' → '{newCurrency}'")
            End If
            If Math.Round(_initRate, 2) <> Math.Round(newRate, 2) Then
                changes.Add($"Rate: {_initRate:N2} → {newRate:N2}")
            End If
            If Math.Round(_initAmount, 2) <> Math.Round(newAmt, 2) Then
                changes.Add($"Amount: {_initAmount:N2} → {newAmt:N2}")
            End If
            If Math.Round(_initBank, 2) <> Math.Round(newBank, 2) Then
                changes.Add($"Bank Charge: {_initBank:N2} → {newBank:N2}")
            End If

            If changes.Count = 0 Then
                MessageBox.Show("No changes detected.", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Exit Sub
            End If

            Dim msg As String = "Are you sure you want to update this record?" & Environment.NewLine & Environment.NewLine &
                            String.Join(Environment.NewLine, changes)

            Dim confirm = MessageBox.Show(msg, "Confirm Update", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
            If confirm <> DialogResult.Yes Then Exit Sub

            Dim ok As Boolean = UpdateDb(newReceiptType, newRefNo, newTxnDate, newTxnPtr, newCurrency, newRate, newAmt, newBank)
            If ok Then
                MessageBox.Show("Updated successfully.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Me.DialogResult = DialogResult.OK
                Me.Close()
            End If
        End Sub

        Private Function UpdateDb(receiptType As String, refNo As String, txnDate As DateTime, txnPtr As Integer,
                              currency As String, rate As Decimal, amt As Decimal, bank As Decimal) As Boolean
            'VALIDATION
            If String.IsNullOrWhiteSpace(_connStr) Then Return False
            If _collectionId <= 0 OrElse _receiptId <= 0 Then Return False

            Dim updPtr As Integer = AppSession.Pointer
            If updPtr <= 0 Then
                Try : updPtr = My.Settings.SavedUserPointer : Catch : updPtr = 0 : End Try
            End If
            If updPtr <= 0 Then
                MessageBox.Show("Invalid user pointer (updated_by). Please login again.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return False
            End If

            Try
                Using conn As New MySql.Data.MySqlClient.MySqlConnection(_connStr)
                    conn.Open()

                    Using tx = conn.BeginTransaction()
                        Try
                            'Update receipt
                            Dim sqlReceipt As String =
"UPDATE test_main_nlrc_db.new_sl_receipt
 SET type_of_receipt = @type_of_receipt,
     reference_no = @reference_no,
     transaction_date = @transaction_date
 WHERE pointer = @receipt_id;"

                            Using cmdR As New MySql.Data.MySqlClient.MySqlCommand(sqlReceipt, conn, tx)
                                cmdR.Parameters.AddWithValue("@type_of_receipt", receiptType)
                                cmdR.Parameters.AddWithValue("@reference_no", refNo)
                                cmdR.Parameters.AddWithValue("@transaction_date", txnDate)
                                cmdR.Parameters.AddWithValue("@receipt_id", _receiptId)
                                cmdR.ExecuteNonQuery()
                            End Using

                            'Update collection row
                            Dim sqlCol As String =
"UPDATE test_main_nlrc_db.new_sl_collection
 SET sl_transaction_type_pointer = @txn_ptr,
     currency_type = @currency,
     conversion_rate = @rate,
     amount = @amount,
     bank_service_charge = @bank,
     updated_by = @updated_by,
     updated_at = CURRENT_TIMESTAMP
 WHERE pointer = @collection_id;"

                            Using cmdC As New MySql.Data.MySqlClient.MySqlCommand(sqlCol, conn, tx)
                                cmdC.Parameters.AddWithValue("@txn_ptr", txnPtr)
                                cmdC.Parameters.AddWithValue("@currency", currency)
                                cmdC.Parameters.AddWithValue("@rate", rate)
                                cmdC.Parameters.AddWithValue("@amount", amt)
                                cmdC.Parameters.AddWithValue("@bank", bank)
                                cmdC.Parameters.AddWithValue("@collection_id", _collectionId)
                                cmdC.Parameters.AddWithValue("@updated_by", updPtr)
                                cmdC.ExecuteNonQuery()
                            End Using

                            tx.Commit()
                            Return True

                        Catch ex As Exception
                            Try : tx.Rollback() : Catch : End Try
                            MessageBox.Show("Update failed: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                            Return False
                        End Try
                    End Using
                End Using

            Catch ex As Exception
                MessageBox.Show("DB error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return False
            End Try
        End Function

        Private Function ToDec(text As String, defaultVal As Decimal) As Decimal
            If text Is Nothing Then Return defaultVal
            Dim s As String = text.Trim().Replace(",", "").Replace("₱", "")
            If s = "" Then Return defaultVal

            Dim d As Decimal
            If Decimal.TryParse(s, Globalization.NumberStyles.Any, Globalization.CultureInfo.CurrentCulture, d) Then Return d
            If Decimal.TryParse(s, Globalization.NumberStyles.Any, Globalization.CultureInfo.InvariantCulture, d) Then Return d
            Return defaultVal
        End Function
    End Class
    Public Sub LoadDisbursementGrid(recId As Integer)
        'VALIDATION
        If recId <= 0 Then
            MessageBox.Show("LoadDisbursementGrid: Invalid rec_id.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("LoadDisbursementGrid: Missing database connection string.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dgvDisbursement Is Nothing Then
            MessageBox.Show("LoadDisbursementGrid: dgvDisbursement not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
"SELECT 
    dbg.pointer AS disbursement_id,
    db.new_sl_records_pointer,
    dbg.PAYEE,
    dbg.dv_ref_no,
    db.dv_date,
    dbg.amount AS 'Amount',
    dbg.percentage AS '%',
    dbg.amount_available,
    dbg.exec_fee,
    dbg.deposit_fee,
    dbg.tax,
    IFNULL(dbg.status, 1) AS status_value,
    IF(IFNULL(dbg.status, 1) = 1, 'Active', 'Cancelled') AS status,
    dbg.cancellation_date,
    db.exec_basis,
    db.dep_basis,
    db.computation_exec AS auto_exec,
    db.computation_dp AS auto_dp,
    dbg.created_at
FROM test_main_nlrc_db.new_sl_disbursement db
JOIN test_main_nlrc_db.new_sl_disbursement_group dbg
    ON dbg.disbursement_pointer = db.pointer
WHERE db.new_sl_records_pointer = @rec_id
ORDER BY dbg.created_at DESC;"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()

                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.Add("@rec_id", MySqlDbType.Int32).Value = recId

                    Using da As New MySqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            Dim bs As New BindingSource()
            bs.DataSource = dt

            dgvDisbursement.AutoGenerateColumns = True
            dgvDisbursement.DataSource = Nothing
            dgvDisbursement.Columns.Clear()
            dgvDisbursement.DataSource = bs
            dgvDisbursement.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dgvDisbursement.AllowUserToAddRows = False
            dgvDisbursement.AllowUserToDeleteRows = False
            dgvDisbursement.ReadOnly = True
            dgvDisbursement.SelectionMode = DataGridViewSelectionMode.FullRowSelect

            'Hide ID / internal cols
            If dgvDisbursement.Columns.Contains("disbursement_id") Then dgvDisbursement.Columns("disbursement_id").Visible = False
            If dgvDisbursement.Columns.Contains("new_sl_records_pointer") Then dgvDisbursement.Columns("new_sl_records_pointer").Visible = False
            If dgvDisbursement.Columns.Contains("auto_exec") Then dgvDisbursement.Columns("auto_exec").Visible = False
            If dgvDisbursement.Columns.Contains("auto_dp") Then dgvDisbursement.Columns("auto_dp").Visible = False
            If dgvDisbursement.Columns.Contains("dep_basis") Then dgvDisbursement.Columns("dep_basis").Visible = False
            If dgvDisbursement.Columns.Contains("exec_basis") Then dgvDisbursement.Columns("exec_basis").Visible = False
            If dgvDisbursement.Columns.Contains("status_value") Then dgvDisbursement.Columns("status_value").Visible = False

            'Headers
            If dgvDisbursement.Columns.Contains("PAYEE") Then dgvDisbursement.Columns("PAYEE").HeaderText = "Payee"
            If dgvDisbursement.Columns.Contains("dv_ref_no") Then dgvDisbursement.Columns("dv_ref_no").HeaderText = "DV Ref No."
            If dgvDisbursement.Columns.Contains("dv_date") Then dgvDisbursement.Columns("dv_date").HeaderText = "DV Date"
            If dgvDisbursement.Columns.Contains("amount_available") Then dgvDisbursement.Columns("amount_available").HeaderText = "Amount Available"
            If dgvDisbursement.Columns.Contains("exec_fee") Then dgvDisbursement.Columns("exec_fee").HeaderText = "Exec Fee"
            If dgvDisbursement.Columns.Contains("deposit_fee") Then dgvDisbursement.Columns("deposit_fee").HeaderText = "Dep Fee"
            If dgvDisbursement.Columns.Contains("tax") Then dgvDisbursement.Columns("tax").HeaderText = "5% w/ Tax"
            If dgvDisbursement.Columns.Contains("status") Then dgvDisbursement.Columns("status").HeaderText = "Status"
            If dgvDisbursement.Columns.Contains("cancellation_date") Then dgvDisbursement.Columns("cancellation_date").HeaderText = "Cancel Date"
            If dgvDisbursement.Columns.Contains("created_at") Then dgvDisbursement.Columns("created_at").HeaderText = "Created At"

            'Formats
            If dgvDisbursement.Columns.Contains("Amount") Then dgvDisbursement.Columns("Amount").DefaultCellStyle.Format = "N2"
            If dgvDisbursement.Columns.Contains("%") Then dgvDisbursement.Columns("%").DefaultCellStyle.Format = "N2"
            If dgvDisbursement.Columns.Contains("amount_available") Then dgvDisbursement.Columns("amount_available").DefaultCellStyle.Format = "N2"
            If dgvDisbursement.Columns.Contains("exec_fee") Then dgvDisbursement.Columns("exec_fee").DefaultCellStyle.Format = "N2"
            If dgvDisbursement.Columns.Contains("deposit_fee") Then dgvDisbursement.Columns("deposit_fee").DefaultCellStyle.Format = "N2"
            If dgvDisbursement.Columns.Contains("tax") Then dgvDisbursement.Columns("tax").DefaultCellStyle.Format = "N2"

            If dgvDisbursement.Columns.Contains("dv_date") Then dgvDisbursement.Columns("dv_date").DefaultCellStyle.Format = "yyyy-MM-dd"
            If dgvDisbursement.Columns.Contains("cancellation_date") Then dgvDisbursement.Columns("cancellation_date").DefaultCellStyle.Format = "MM/dd/yyyy"
            If dgvDisbursement.Columns.Contains("created_at") Then dgvDisbursement.Columns("created_at").DefaultCellStyle.Format = "yyyy-MM-dd HH:mm"

        Catch ex As Exception
            MessageBox.Show("Error loading disbursement grid: " & ex.Message, "Error",
            MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

        EnsureDisbursementUpdateButtonColumn(dgvDisbursement)
    End Sub

    Private Function IsVoidDisbursementRow(dgv As DataGridView, row As DataGridViewRow) As Boolean
        'VALIDATION
        If dgv Is Nothing Then Return False
        If row Is Nothing OrElse row.IsNewRow Then Return False

        If dgv.Columns.Contains("status_value") Then
            Dim obj As Object = row.Cells("status_value").Value
            If obj Is Nothing OrElse obj Is DBNull.Value Then Return False

            Dim n As Integer
            If Integer.TryParse(obj.ToString(), n) Then
                Return n = 0
            End If
        End If

        If dgv.Columns.Contains("status") Then
            Dim obj As Object = row.Cells("status").Value
            If obj Is Nothing OrElse obj Is DBNull.Value Then Return False

            Dim s As String = obj.ToString().Trim()

            If s = "0" Then Return True
            If String.Equals(s, "Cancelled", StringComparison.OrdinalIgnoreCase) Then Return True
            If String.Equals(s, "Void", StringComparison.OrdinalIgnoreCase) Then Return True
        End If

        Return False
    End Function

    Private Sub EnsureDisbursementUpdateButtonColumn(dgv As DataGridView)
        'VALIDATION
        If dgv Is Nothing Then Exit Sub

        Dim colName As String = "btnUpdateDisbursement"
        If dgv.Columns.Contains(colName) Then Exit Sub

        Dim btnCol As New DataGridViewButtonColumn() With {
        .Name = colName,
        .HeaderText = "",
        .Text = "Update",
        .UseColumnTextForButtonValue = True,
        .AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells
    }

        dgv.Columns.Add(btnCol)
    End Sub

    Private Function GetDgvCellText(dgv As DataGridView, row As DataGridViewRow, ParamArray columnNames As String()) As String
        'VALIDATION
        If dgv Is Nothing Then Return ""
        If row Is Nothing Then Return ""
        If columnNames Is Nothing OrElse columnNames.Length = 0 Then Return ""

        For Each colName As String In columnNames
            If String.IsNullOrWhiteSpace(colName) Then Continue For
            If Not dgv.Columns.Contains(colName) Then Continue For

            Dim obj As Object = row.Cells(colName).Value
            If obj Is Nothing OrElse obj Is DBNull.Value Then Return ""

            Return obj.ToString()
        Next

        Return ""
    End Function

    Private Sub dgvDisbursement_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) Handles dgvDisbursement.CellContentClick
        'VALIDATION
        If e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Exit Sub
        If dgvDisbursement Is Nothing Then Exit Sub

        Dim colName As String = dgvDisbursement.Columns(e.ColumnIndex).Name
        If Not String.Equals(colName, "btnUpdateDisbursement", StringComparison.OrdinalIgnoreCase) Then Exit Sub

        Dim r As DataGridViewRow = dgvDisbursement.Rows(e.RowIndex)
        If r Is Nothing OrElse r.IsNewRow Then Exit Sub

        If Not dgvDisbursement.Columns.Contains("disbursement_id") Then
            MessageBox.Show("Missing disbursement_id column. Reload dgvDisbursement with dbg.pointer AS disbursement_id.",
            "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim disbId As Integer = 0
        Integer.TryParse(If(r.Cells("disbursement_id").Value, "0").ToString(), disbId)

        If disbId <= 0 Then
            MessageBox.Show("Invalid disbursement_id.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim initPayee As String = GetDgvCellText(dgvDisbursement, r, "PAYEE")
        Dim initDvNo As String = GetDgvCellText(dgvDisbursement, r, "dv_ref_no")

        Dim initDvDate As DateTime = Date.Today
        Dim objDateText As String = GetDgvCellText(dgvDisbursement, r, "dv_date")
        If objDateText <> "" Then DateTime.TryParse(objDateText, initDvDate)
        initDvDate = initDvDate.Date
        Dim initAmount As Decimal = ToDecimalSafe(GetDgvCellText(dgvDisbursement, r, "Amount", "amount"))
        Dim initPct As Decimal = ToDecimalSafe(GetDgvCellText(dgvDisbursement, r, "%", "percentage"))
        Dim initAvail As Decimal = ToDecimalSafe(GetDgvCellText(dgvDisbursement, r, "amount_available"))
        Dim initExec As Decimal = ToDecimalSafe(GetDgvCellText(dgvDisbursement, r, "exec_fee"))
        Dim initDep As Decimal = ToDecimalSafe(GetDgvCellText(dgvDisbursement, r, "deposit_fee"))
        Dim initTax As Decimal = ToDecimalSafe(GetDgvCellText(dgvDisbursement, r, "tax"))

        Dim initStatus As String = GetDgvCellText(dgvDisbursement, r, "status_value")

        If initStatus = "0" Then
            initStatus = "Cancelled"
        ElseIf initStatus = "1" Then
            initStatus = "Active"
        Else
            initStatus = GetDgvCellText(dgvDisbursement, r, "status")

            If String.Equals(initStatus, "Cancelled", StringComparison.OrdinalIgnoreCase) Then
                initStatus = "Cancelled"
            Else
                initStatus = "Active"
            End If
        End If

        Dim initCancelDate As Nullable(Of DateTime) = Nothing
        Dim cancelDateText As String = GetDgvCellText(dgvDisbursement, r, "cancellation_date", "cancel_date")

        If Not String.IsNullOrWhiteSpace(cancelDateText) AndAlso
       Not String.Equals(cancelDateText, "Active", StringComparison.OrdinalIgnoreCase) Then

            Dim tmpCancelDate As DateTime
            If DateTime.TryParse(cancelDateText, tmpCancelDate) Then
                initCancelDate = tmpCancelDate.Date
            End If
        End If

        Using dlg As New UpdateDisbursementRowDialog(
        connStr:=ms_connection2,
        disbursementId:=disbId,
        initPayee:=initPayee,
        initDvNo:=initDvNo,
        initDvDate:=initDvDate,
        initAmount:=initAmount,
        initPct:=initPct,
        initAmountAvailable:=initAvail,
        initExecFee:=initExec,
        initDepositFee:=initDep,
        initTax:=initTax,
        initStatus:=initStatus,
        initCancelDate:=initCancelDate
    )

            If dlg.ShowDialog(Me) = DialogResult.OK Then
                If _activeRecId > 0 Then
                    LoadDisbursementGrid(_activeRecId)
                    UpdateDisbursementTotalCollectionFromDb(_activeRecId)
                    UpdateDisbursementRemainingAmountFromGrid()

                    'Also refresh Add Disbursement labels if OP/OR selections exist.
                    If _selectedOPORReceiptIds IsNot Nothing AndAlso _selectedOPORReceiptIds.Count > 0 Then
                        UpdateAddDisbursementTotalCollection_BySelectedReferenceNos(_activeRecId)
                        UpdateAddDisbursementRemainingAmount_BySelectedReferenceNos(_activeRecId)
                        ApplyRemainingAmountButtonRules()
                        ApplyRemainingAmountLockdown()
                    End If
                End If
            End If
        End Using
    End Sub

    Public Class UpdateDisbursementRowDialog
        Inherits Form

        Private ReadOnly _connStr As String
        Private ReadOnly _disbId As Integer

        'Initial values for change detection
        Private ReadOnly _initPayee As String
        Private ReadOnly _initDvNo As String
        Private ReadOnly _initDvDate As DateTime
        Private ReadOnly _initAmount As Decimal
        Private ReadOnly _initPct As Decimal
        Private ReadOnly _initAvail As Decimal
        Private ReadOnly _initExec As Decimal
        Private ReadOnly _initDep As Decimal
        Private ReadOnly _initTax As Decimal
        Private ReadOnly _initStatus As String
        Private ReadOnly _initCancelDate As Nullable(Of DateTime)

        'UI
        Private ReadOnly tbPayee As New TextBox()
        Private ReadOnly tbDvNo As New TextBox()
        Private ReadOnly dtpDvDate As New DateTimePicker()

        Private ReadOnly tbAmount As New TextBox()
        Private ReadOnly tbPct As New TextBox()
        Private ReadOnly tbAvail As New TextBox()
        Private ReadOnly tbExec As New TextBox()
        Private ReadOnly tbDep As New TextBox()
        Private ReadOnly tbTax As New TextBox()

        Private ReadOnly cmbStatus As New ComboBox()
        Private ReadOnly dtpCancelDate As New DateTimePicker()

        Private ReadOnly btnUpdate As New Button()
        Private ReadOnly btnCancel As New Button()

        Public Sub New(connStr As String,
               disbursementId As Integer,
               initPayee As String,
               initDvNo As String,
               initDvDate As DateTime,
               initAmount As Decimal,
               initPct As Decimal,
               initAmountAvailable As Decimal,
               initExecFee As Decimal,
               initDepositFee As Decimal,
               initTax As Decimal,
               initStatus As String,
               initCancelDate As Nullable(Of DateTime))

            'VALIDATION
            If String.IsNullOrWhiteSpace(connStr) Then Throw New ArgumentException("connStr is required.")
            If disbursementId <= 0 Then Throw New ArgumentException("disbursementId must be > 0.")

            _connStr = connStr
            _disbId = disbursementId

            _initPayee = If(initPayee, "").Trim()
            _initDvNo = If(initDvNo, "").Trim()
            _initDvDate = initDvDate.Date

            _initAmount = initAmount
            _initPct = initPct
            _initAvail = initAmountAvailable
            _initExec = initExecFee
            _initDep = initDepositFee
            _initTax = initTax

            _initStatus = If(initStatus, "Active").Trim()

            If String.Equals(_initStatus, "Cancelled", StringComparison.OrdinalIgnoreCase) Then
                _initStatus = "Cancelled"
            Else
                _initStatus = "Active"
            End If

            _initCancelDate = initCancelDate

            BuildUI()
            BindInitial()
        End Sub

        Private Sub BuildUI()
            Me.Text = "Update Disbursement Row"
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.StartPosition = FormStartPosition.CenterParent
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.Width = 560
            Me.Height = 600

            Dim y As Integer = 15
            Dim lblW As Integer = 140
            Dim xLbl As Integer = 15
            Dim xCtl As Integer = 165
            Dim wCtl As Integer = 360
            Dim hCtl As Integer = 26
            Dim gap As Integer = 10

            Dim MakeLabel = Function(txt As String, top As Integer) As Label
                                Return New Label() With {.Text = txt, .Left = xLbl, .Top = top + 5, .Width = lblW}
                            End Function

            'Payee
            Me.Controls.Add(MakeLabel("Payee:", y))
            tbPayee.Left = xCtl : tbPayee.Top = y : tbPayee.Width = wCtl : tbPayee.Height = hCtl
            Me.Controls.Add(tbPayee)
            y += hCtl + gap

            'DV Ref No
            Me.Controls.Add(MakeLabel("DV Ref No:", y))
            tbDvNo.Left = xCtl : tbDvNo.Top = y : tbDvNo.Width = wCtl : tbDvNo.Height = hCtl
            Me.Controls.Add(tbDvNo)
            y += hCtl + gap

            'DV Date
            Me.Controls.Add(MakeLabel("DV Date:", y))
            dtpDvDate.Left = xCtl : dtpDvDate.Top = y : dtpDvDate.Width = wCtl : dtpDvDate.Height = hCtl
            dtpDvDate.Format = DateTimePickerFormat.Custom
            dtpDvDate.CustomFormat = "yyyy-MM-dd"
            Me.Controls.Add(dtpDvDate)
            y += hCtl + gap

            'Amount
            Me.Controls.Add(MakeLabel("Amount:", y))
            tbAmount.Left = xCtl : tbAmount.Top = y : tbAmount.Width = wCtl : tbAmount.Height = hCtl
            Me.Controls.Add(tbAmount)
            y += hCtl + gap

            'Percentage
            Me.Controls.Add(MakeLabel("Percentage (%):", y))
            tbPct.Left = xCtl : tbPct.Top = y : tbPct.Width = wCtl : tbPct.Height = hCtl
            Me.Controls.Add(tbPct)
            y += hCtl + gap

            'Amount Available
            Me.Controls.Add(MakeLabel("Amount Available:", y))
            tbAvail.Left = xCtl : tbAvail.Top = y : tbAvail.Width = wCtl : tbAvail.Height = hCtl
            Me.Controls.Add(tbAvail)
            y += hCtl + gap

            'Exec Fee
            Me.Controls.Add(MakeLabel("Execution Fee:", y))
            tbExec.Left = xCtl : tbExec.Top = y : tbExec.Width = wCtl : tbExec.Height = hCtl
            Me.Controls.Add(tbExec)
            y += hCtl + gap

            'Deposit Fee
            Me.Controls.Add(MakeLabel("Deposit Fee:", y))
            tbDep.Left = xCtl : tbDep.Top = y : tbDep.Width = wCtl : tbDep.Height = hCtl
            Me.Controls.Add(tbDep)
            y += hCtl + gap

            'Tax
            Me.Controls.Add(MakeLabel("5% w/ Tax:", y))
            tbTax.Left = xCtl : tbTax.Top = y : tbTax.Width = wCtl : tbTax.Height = hCtl
            Me.Controls.Add(tbTax)
            y += hCtl + gap

            'Status
            Me.Controls.Add(MakeLabel("Status:", y))
            cmbStatus.Left = xCtl : cmbStatus.Top = y : cmbStatus.Width = wCtl : cmbStatus.Height = hCtl
            cmbStatus.DropDownStyle = ComboBoxStyle.DropDownList
            cmbStatus.Items.AddRange(New Object() {"Active", "Cancelled"})
            AddHandler cmbStatus.SelectedIndexChanged, AddressOf CmbStatus_SelectedIndexChanged
            Me.Controls.Add(cmbStatus)
            y += hCtl + gap

            'Cancel Date
            Me.Controls.Add(MakeLabel("Cancel Date:", y))
            dtpCancelDate.Left = xCtl : dtpCancelDate.Top = y : dtpCancelDate.Width = wCtl : dtpCancelDate.Height = hCtl
            dtpCancelDate.Format = DateTimePickerFormat.Custom
            dtpCancelDate.CustomFormat = "MM/dd/yyyy"
            Me.Controls.Add(dtpCancelDate)
            y += hCtl + 18

            'Add Cheque button - left of Update
            btnAddCheque.Text = "Add/Update Cheque"
            btnAddCheque.Left = xLbl + 20
            btnAddCheque.Top = y
            btnAddCheque.Width = 140
            AddHandler btnAddCheque.Click, AddressOf BtnAddCheque_Click

            btnUpdate.Text = "Update"
            btnUpdate.Left = xCtl + 35
            btnUpdate.Top = y
            btnUpdate.Width = 140
            AddHandler btnUpdate.Click, AddressOf BtnUpdate_Click

            btnCancel.Text = "Cancel"
            btnCancel.Left = xCtl + 200
            btnCancel.Top = y
            btnCancel.Width = 140
            btnCancel.DialogResult = DialogResult.Cancel

            Me.Controls.Add(btnAddCheque)
            Me.Controls.Add(btnUpdate)
            Me.Controls.Add(btnCancel)

            Me.AcceptButton = btnUpdate
            Me.CancelButton = btnCancel
        End Sub

        Private ReadOnly btnAddCheque As New Button()

        Private _chequeNo As String = ""
        Private _chequeDate As Nullable(Of DateTime) = Nothing
        Private _chequeReferenceNo As String = ""

        Private Sub BtnAddCheque_Click(sender As Object, e As EventArgs)
            'VALIDATION
            If String.IsNullOrWhiteSpace(_connStr) Then
                MessageBox.Show("Missing database connection string.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If _disbId <= 0 Then
                MessageBox.Show("Invalid disbursement group pointer.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Try
                Using dlg As New AddChequeDialog(_connStr, _disbId)
                    If dlg.ShowDialog(Me) = DialogResult.OK Then
                        MessageBox.Show("Cheque details saved successfully.",
                                "Success",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information)
                    End If
                End Using

            Catch ex As Exception
                MessageBox.Show("Error opening cheque form: " & ex.Message,
                        "Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
            End Try
        End Sub

        Public Class AddChequeDialog
            Inherits Form

            Private ReadOnly _connStr As String
            Private ReadOnly _disbursementGroupPointer As Integer

            Private ReadOnly tbChequeNo As New TextBox()
            Private ReadOnly dtpChequeDate As New DateTimePicker()
            Private ReadOnly tbReferenceNo As New TextBox()

            Private ReadOnly btnSave As New Button()
            Private ReadOnly btnCancel As New Button()

            Public Sub New(connStr As String, disbursementGroupPointer As Integer)
                'VALIDATION
                If String.IsNullOrWhiteSpace(connStr) Then Throw New ArgumentException("connStr is required.")
                If disbursementGroupPointer <= 0 Then Throw New ArgumentException("disbursementGroupPointer must be > 0.")

                _connStr = connStr
                _disbursementGroupPointer = disbursementGroupPointer

                BuildUI()
                LoadExistingCheque()
            End Sub

            Private Sub BuildUI()
                Me.Text = "Add Cheque"
                Me.FormBorderStyle = FormBorderStyle.FixedDialog
                Me.StartPosition = FormStartPosition.CenterParent
                Me.MaximizeBox = False
                Me.MinimizeBox = False
                Me.Width = 460
                Me.Height = 230

                Dim y As Integer = 20
                Dim lblW As Integer = 120
                Dim xLbl As Integer = 20
                Dim xCtl As Integer = 150
                Dim wCtl As Integer = 260
                Dim hCtl As Integer = 26
                Dim gap As Integer = 12

                Dim MakeLabel = Function(txt As String, top As Integer) As Label
                                    Return New Label() With {
                                .Text = txt,
                                .Left = xLbl,
                                .Top = top + 5,
                                .Width = lblW
                            }
                                End Function

                'Cheque No
                Me.Controls.Add(MakeLabel("Cheque No.:", y))
                tbChequeNo.Left = xCtl
                tbChequeNo.Top = y
                tbChequeNo.Width = wCtl
                tbChequeNo.Height = hCtl
                Me.Controls.Add(tbChequeNo)
                y += hCtl + gap

                'Date
                Me.Controls.Add(MakeLabel("Date:", y))
                dtpChequeDate.Left = xCtl
                dtpChequeDate.Top = y
                dtpChequeDate.Width = wCtl
                dtpChequeDate.Height = hCtl
                dtpChequeDate.Format = DateTimePickerFormat.Custom
                dtpChequeDate.CustomFormat = "MM/dd/yyyy"
                Me.Controls.Add(dtpChequeDate)
                y += hCtl + gap

                'Reference No
                Me.Controls.Add(MakeLabel("Reference No.:", y))
                tbReferenceNo.Left = xCtl
                tbReferenceNo.Top = y
                tbReferenceNo.Width = wCtl
                tbReferenceNo.Height = hCtl
                Me.Controls.Add(tbReferenceNo)
                y += hCtl + 20

                btnSave.Text = "Save"
                btnSave.Left = xCtl
                btnSave.Top = y
                btnSave.Width = 120
                AddHandler btnSave.Click, AddressOf BtnSave_Click

                btnCancel.Text = "Cancel"
                btnCancel.Left = xCtl + 130
                btnCancel.Top = y
                btnCancel.Width = 120
                btnCancel.DialogResult = DialogResult.Cancel

                Me.Controls.Add(btnSave)
                Me.Controls.Add(btnCancel)

                Me.AcceptButton = btnSave
                Me.CancelButton = btnCancel
            End Sub

            Private _existingCheckPointer As Integer = 0

            Private Sub LoadExistingCheque()
                'VALIDATION
                If String.IsNullOrWhiteSpace(_connStr) Then Exit Sub
                If _disbursementGroupPointer <= 0 Then Exit Sub

                _existingCheckPointer = 0

                Dim sql As String =
"SELECT 
    ch.pointer,
    ch.check_number,
    ch.check_date,
    ch.ref_no
FROM test_main_nlrc_db.new_sl_check ch
JOIN test_main_nlrc_db.new_sl_disbursement_group dbg 
    ON dbg.pointer = ch.disbursement_group_pointer
WHERE ch.disbursement_group_pointer = @disbursement_group_pointer
LIMIT 1;"

                Try
                    Using conn As New MySql.Data.MySqlClient.MySqlConnection(_connStr)
                        conn.Open()

                        Using cmd As New MySql.Data.MySqlClient.MySqlCommand(sql, conn)
                            cmd.Parameters.Add("@disbursement_group_pointer", MySqlDbType.Int32).Value = _disbursementGroupPointer

                            Using r As MySql.Data.MySqlClient.MySqlDataReader = cmd.ExecuteReader()
                                If r.Read() Then
                                    Integer.TryParse(If(r("pointer"), "0").ToString(), _existingCheckPointer)

                                    tbChequeNo.Text = If(r("check_number"), "").ToString()
                                    tbReferenceNo.Text = If(r("ref_no"), "").ToString()

                                    If r("check_date") IsNot Nothing AndAlso r("check_date") IsNot DBNull.Value Then
                                        Dim tmpDate As DateTime
                                        If DateTime.TryParse(r("check_date").ToString(), tmpDate) Then
                                            dtpChequeDate.Value = tmpDate.Date
                                        End If
                                    End If
                                End If
                            End Using
                        End Using
                    End Using

                Catch ex As Exception
                    MessageBox.Show("Error loading cheque details: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
                End Try
            End Sub

            Private Sub BtnSave_Click(sender As Object, e As EventArgs)
                'VALIDATION
                Dim newChequeNo As String = If(tbChequeNo.Text, "").Trim()
                Dim newReferenceNo As String = If(tbReferenceNo.Text, "").Trim()
                Dim newChequeDate As DateTime = dtpChequeDate.Value.Date

                If String.IsNullOrWhiteSpace(newChequeNo) Then
                    MessageBox.Show("Cheque No. is required.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                    tbChequeNo.Focus()
                    Exit Sub
                End If

                If newChequeDate.Year < 1900 OrElse newChequeDate.Year > 2100 Then
                    MessageBox.Show("Invalid cheque date.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                    dtpChequeDate.Focus()
                    Exit Sub
                End If

                If String.IsNullOrWhiteSpace(newReferenceNo) Then
                    MessageBox.Show("Reference No. is required.",
                            "Validation",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning)
                    tbReferenceNo.Focus()
                    Exit Sub
                End If

                If SaveCheque(newChequeNo, newChequeDate, newReferenceNo) Then
                    Me.DialogResult = DialogResult.OK
                    Me.Close()
                End If
            End Sub

            Private Function SaveCheque(checkNumber As String,
                            checkDate As DateTime,
                            refNo As String) As Boolean

                'VALIDATION
                If String.IsNullOrWhiteSpace(_connStr) Then Return False
                If _disbursementGroupPointer <= 0 Then Return False

                checkNumber = If(checkNumber, "").Trim()
                refNo = If(refNo, "").Trim()

                If checkNumber = "" Then Return False
                If refNo = "" Then Return False

                Dim userPointer As Integer = 0

                Try
                    userPointer = AppSession.Pointer
                Catch
                    userPointer = 0
                End Try

                If userPointer <= 0 Then
                    Try
                        userPointer = My.Settings.SavedUserPointer
                    Catch
                        userPointer = 0
                    End Try
                End If

                If userPointer <= 0 Then
                    MessageBox.Show("Invalid user pointer. Please login again.",
                        "Validation",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning)
                    Return False
                End If

                Try
                    Using conn As New MySql.Data.MySqlClient.MySqlConnection(_connStr)
                        conn.Open()

                        Using tx As MySql.Data.MySqlClient.MySqlTransaction = conn.BeginTransaction()
                            Try
                                If _existingCheckPointer <= 0 Then
                                    'INSERT if no existing cheque details were found from SELECT
                                    Dim insertSql As String =
"INSERT INTO test_main_nlrc_db.new_sl_check
(
    disbursement_group_pointer,
    check_number,
    check_date,
    ref_no,
    created_at,
    created_by,
    updated_at,
    updated_by
)
VALUES
(
    @disbursement_group_pointer,
    @check_number,
    @check_date,
    @ref_no,
    CURRENT_TIMESTAMP,
    @created_by,
    CURRENT_TIMESTAMP,
    @updated_by
);"

                                    Using cmdInsert As New MySql.Data.MySqlClient.MySqlCommand(insertSql, conn, tx)
                                        cmdInsert.Parameters.Add("@disbursement_group_pointer", MySqlDbType.Int32).Value = _disbursementGroupPointer
                                        cmdInsert.Parameters.AddWithValue("@check_number", checkNumber)
                                        cmdInsert.Parameters.Add("@check_date", MySqlDbType.Date).Value = checkDate.Date
                                        cmdInsert.Parameters.AddWithValue("@ref_no", refNo)
                                        cmdInsert.Parameters.Add("@created_by", MySqlDbType.Int32).Value = userPointer
                                        cmdInsert.Parameters.Add("@updated_by", MySqlDbType.Int32).Value = userPointer

                                        cmdInsert.ExecuteNonQuery()
                                        _existingCheckPointer = CInt(cmdInsert.LastInsertedId)
                                    End Using

                                Else
                                    'UPDATE if existing cheque details were found from SELECT
                                    Dim updateSql As String =
"UPDATE test_main_nlrc_db.new_sl_check
SET
    check_number = @check_number,
    check_date = @check_date,
    ref_no = @ref_no,
    updated_at = CURRENT_TIMESTAMP,
    updated_by = @updated_by
WHERE pointer = @pointer;"

                                    Using cmdUpdate As New MySql.Data.MySqlClient.MySqlCommand(updateSql, conn, tx)
                                        cmdUpdate.Parameters.AddWithValue("@check_number", checkNumber)
                                        cmdUpdate.Parameters.Add("@check_date", MySqlDbType.Date).Value = checkDate.Date
                                        cmdUpdate.Parameters.AddWithValue("@ref_no", refNo)
                                        cmdUpdate.Parameters.Add("@updated_by", MySqlDbType.Int32).Value = userPointer
                                        cmdUpdate.Parameters.Add("@pointer", MySqlDbType.Int32).Value = _existingCheckPointer

                                        cmdUpdate.ExecuteNonQuery()
                                    End Using
                                End If

                                tx.Commit()
                                Return True

                            Catch ex As Exception
                                Try : tx.Rollback() : Catch : End Try

                                MessageBox.Show("Failed to save cheque details: " & ex.Message,
                                    "Database Error",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Error)
                                Return False
                            End Try
                        End Using
                    End Using

                Catch ex As Exception
                    MessageBox.Show("Database error: " & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
                    Return False
                End Try
            End Function
        End Class

        Private Sub BindInitial()
            tbPayee.Text = _initPayee
            tbDvNo.Text = _initDvNo
            dtpDvDate.Value = If(_initDvDate.Year < 1900 OrElse _initDvDate.Year > 2100, Date.Today, _initDvDate)

            tbAmount.Text = _initAmount.ToString("N2")
            tbPct.Text = _initPct.ToString("N2")
            tbAvail.Text = _initAvail.ToString("N2")
            tbExec.Text = _initExec.ToString("N2")
            tbDep.Text = _initDep.ToString("N2")
            tbTax.Text = _initTax.ToString("N2")

            If cmbStatus.Items.Contains(_initStatus) Then
                cmbStatus.SelectedItem = _initStatus
            Else
                cmbStatus.SelectedItem = "Active"
            End If

            If _initCancelDate.HasValue AndAlso
           _initCancelDate.Value.Year >= 1900 AndAlso
           _initCancelDate.Value.Year <= 2100 Then

                dtpCancelDate.Value = _initCancelDate.Value.Date
            Else
                dtpCancelDate.Value = Date.Today
            End If

            ApplyStatusRules()
        End Sub

        Private Sub CmbStatus_SelectedIndexChanged(sender As Object, e As EventArgs)
            ApplyStatusRules()
        End Sub

        Private Sub ApplyStatusRules()
            Dim isCancelled As Boolean =
            String.Equals(If(cmbStatus.Text, "").Trim(), "Cancelled", StringComparison.OrdinalIgnoreCase)

            dtpCancelDate.Enabled = isCancelled
        End Sub

        Private Sub BtnUpdate_Click(sender As Object, e As EventArgs)
            'VALIDATION
            Dim newPayee As String = If(tbPayee.Text, "").Trim()
            Dim newDvNo As String = If(tbDvNo.Text, "").Trim()
            Dim newDvDate As DateTime = dtpDvDate.Value.Date

            If String.IsNullOrWhiteSpace(newPayee) Then
                MessageBox.Show("Payee is required.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(newDvNo) Then
                MessageBox.Show("DV Ref No is required.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If newDvDate.Year < 1900 OrElse newDvDate.Year > 2100 Then
                MessageBox.Show("Invalid DV Date.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim newAmt As Decimal = ToDec(tbAmount.Text, 0D)
            Dim newPct As Decimal = ToDec(tbPct.Text, 0D)
            Dim newAvail As Decimal = ToDec(tbAvail.Text, 0D)
            Dim newExec As Decimal = ToDec(tbExec.Text, 0D)
            Dim newDep As Decimal = ToDec(tbDep.Text, 0D)
            Dim newTax As Decimal = ToDec(tbTax.Text, 0D)

            If newAmt < 0D OrElse newPct < 0D OrElse newAvail < 0D OrElse newExec < 0D OrElse newDep < 0D OrElse newTax < 0D Then
                MessageBox.Show("Numeric fields cannot be negative.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim newStatus As String = If(cmbStatus.Text, "").Trim()

            If newStatus <> "Active" AndAlso newStatus <> "Cancelled" Then
                MessageBox.Show("Status must be Active or Cancelled.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim newCancelDate As Nullable(Of DateTime) = Nothing

            If newStatus = "Cancelled" Then
                newCancelDate = dtpCancelDate.Value.Date

                If newCancelDate.Value.Year < 1900 OrElse newCancelDate.Value.Year > 2100 Then
                    MessageBox.Show("Invalid Cancel Date.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Exit Sub
                End If
            End If

            'Change list
            Dim changes As New List(Of String)()

            If Not String.Equals(_initPayee, newPayee, StringComparison.OrdinalIgnoreCase) Then
                changes.Add($"Payee: '{_initPayee}' → '{newPayee}'")
            End If

            If Not String.Equals(_initDvNo, newDvNo, StringComparison.OrdinalIgnoreCase) Then
                changes.Add($"DV Ref No: '{_initDvNo}' → '{newDvNo}'")
            End If

            If _initDvDate.Date <> newDvDate.Date Then
                changes.Add($"DV Date: {_initDvDate:yyyy-MM-dd} → {newDvDate:yyyy-MM-dd}")
            End If

            If Math.Round(_initAmount, 2) <> Math.Round(newAmt, 2) Then changes.Add($"Amount: {_initAmount:N2} → {newAmt:N2}")
            If Math.Round(_initPct, 2) <> Math.Round(newPct, 2) Then changes.Add($"%: {_initPct:N2} → {newPct:N2}")
            If Math.Round(_initAvail, 2) <> Math.Round(newAvail, 2) Then changes.Add($"Amount Available: {_initAvail:N2} → {newAvail:N2}")
            If Math.Round(_initExec, 2) <> Math.Round(newExec, 2) Then changes.Add($"Exec Fee: {_initExec:N2} → {newExec:N2}")
            If Math.Round(_initDep, 2) <> Math.Round(newDep, 2) Then changes.Add($"Deposit Fee: {_initDep:N2} → {newDep:N2}")
            If Math.Round(_initTax, 2) <> Math.Round(newTax, 2) Then changes.Add($"Tax: {_initTax:N2} → {newTax:N2}")

            If Not String.Equals(_initStatus, newStatus, StringComparison.OrdinalIgnoreCase) Then
                changes.Add($"Status: '{_initStatus}' → '{newStatus}'")
            End If

            Dim oldCancelDateText As String = If(_initCancelDate.HasValue, _initCancelDate.Value.ToString("yyyy-MM-dd"), "")
            Dim newCancelDateText As String = If(newCancelDate.HasValue, newCancelDate.Value.ToString("yyyy-MM-dd"), "")

            If Not String.Equals(oldCancelDateText, newCancelDateText, StringComparison.OrdinalIgnoreCase) Then
                changes.Add($"Cancel Date: '{oldCancelDateText}' → '{newCancelDateText}'")
            End If

            If changes.Count = 0 Then
                MessageBox.Show("No changes detected.", "Info", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Exit Sub
            End If

            Dim msg As String = "Are you sure you want to update this disbursement record?" & Environment.NewLine & Environment.NewLine &
                        String.Join(Environment.NewLine, changes)

            Dim confirm = MessageBox.Show(msg, "Confirm Update", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
            If confirm <> DialogResult.Yes Then Exit Sub

            Dim ok As Boolean = UpdateDb(newPayee, newDvNo, newDvDate, newAmt, newPct, newAvail, newExec, newDep, newTax, newStatus, newCancelDate)

            If ok Then
                MessageBox.Show("Updated successfully.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Me.DialogResult = DialogResult.OK
                Me.Close()
            End If
        End Sub

        Private Function UpdateDb(payee As String, dvNo As String, dvDate As DateTime,
                  amt As Decimal, pct As Decimal, avail As Decimal,
                  execFee As Decimal, depFee As Decimal, tax As Decimal,
                  disbStatus As String, cancelDate As Nullable(Of DateTime)) As Boolean

            'VALIDATION
            If String.IsNullOrWhiteSpace(_connStr) Then Return False
            If _disbId <= 0 Then Return False

            If disbStatus <> "Active" AndAlso disbStatus <> "Cancelled" Then
                MessageBox.Show("Invalid status.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return False
            End If

            Dim statusValue As Integer = 1

            If disbStatus = "Cancelled" Then
                statusValue = 0
            Else
                statusValue = 1
                cancelDate = Nothing
            End If

            Dim updPtr As Integer = 0

            Try
                updPtr = AppSession.Pointer
            Catch
                updPtr = 0
            End Try

            If updPtr <= 0 Then
                Try : updPtr = My.Settings.SavedUserPointer : Catch : updPtr = 0 : End Try
            End If

            If updPtr <= 0 Then
                MessageBox.Show("Invalid user pointer (updated_by). Please login again.", "Validation",
                MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return False
            End If

            Dim sql As String =
"UPDATE test_main_nlrc_db.new_sl_disbursement_group
 SET PAYEE = @payee,
     dv_ref_no = @dv_ref_no,
     amount = @amount,
     percentage = @percentage,
     amount_available = @amount_available,
     exec_fee = @exec_fee,
     deposit_fee = @deposit_fee,
     tax = @tax,
     status = @status,
     cancellation_date = @cancellation_date,
     updated_by = @updated_by,
     updated_at = CURRENT_TIMESTAMP
 WHERE pointer = @pointer;"

            Try
                Using conn As New MySql.Data.MySqlClient.MySqlConnection(_connStr)
                    conn.Open()

                    Using cmd As New MySql.Data.MySqlClient.MySqlCommand(sql, conn)
                        cmd.Parameters.AddWithValue("@payee", payee)
                        cmd.Parameters.AddWithValue("@dv_ref_no", dvNo)
                        cmd.Parameters.AddWithValue("@amount", amt)
                        cmd.Parameters.AddWithValue("@percentage", pct)
                        cmd.Parameters.AddWithValue("@amount_available", avail)
                        cmd.Parameters.AddWithValue("@exec_fee", execFee)
                        cmd.Parameters.AddWithValue("@deposit_fee", depFee)
                        cmd.Parameters.AddWithValue("@tax", tax)

                        cmd.Parameters.Add("@status", MySqlDbType.Int32).Value = statusValue

                        Dim pCancelDate = cmd.Parameters.Add("@cancellation_date", MySqlDbType.Date)

                        If cancelDate.HasValue Then
                            pCancelDate.Value = cancelDate.Value.Date
                        Else
                            pCancelDate.Value = DBNull.Value
                        End If

                        cmd.Parameters.AddWithValue("@updated_by", updPtr)
                        cmd.Parameters.AddWithValue("@pointer", _disbId)

                        cmd.ExecuteNonQuery()
                    End Using
                End Using

                Return True

            Catch ex As Exception
                MessageBox.Show("Update failed: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Return False
            End Try
        End Function

        Private Function ToDec(text As String, defaultVal As Decimal) As Decimal
            If text Is Nothing Then Return defaultVal

            Dim s As String = text.Trim().Replace(",", "").Replace("₱", "")
            If s = "" Then Return defaultVal

            Dim d As Decimal

            If Decimal.TryParse(s, Globalization.NumberStyles.Any, Globalization.CultureInfo.CurrentCulture, d) Then Return d
            If Decimal.TryParse(s, Globalization.NumberStyles.Any, Globalization.CultureInfo.InvariantCulture, d) Then Return d

            Return defaultVal
        End Function
    End Class

    Private _dtTransactionTypes As DataTable = Nothing

    'Load once, then bind to cmbAddCollectionTransactionName1
    Public Sub LoadTransactionTypes()
        Dim sql As String =
"SELECT pointer, transaction_name
 FROM test_main_nlrc_db.new_sl_transaction_type
 WHERE status = 1
 ORDER BY transaction_name ASC;"

        Dim dt As New DataTable()

        Try
            Using conn As New MySqlConnection(ms_connection2) ' use your existing connection string var
                Using cmd As New MySqlCommand(sql, conn)
                    Using da As New MySqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            _dtTransactionTypes = dt

            BindTransactionCombo(cmbAddCollectionTransactionName1)

        Catch ex As Exception
            MessageBox.Show("Error loading transaction types: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    'Bind helper (IMPORTANT: use a new BindingSource per ComboBox to avoid linked selection)
    Private Sub BindTransactionCombo(cmb As ComboBox)
        If _dtTransactionTypes Is Nothing Then Return

        Dim bs As New BindingSource()
        bs.DataSource = _dtTransactionTypes

        With cmb
            .DataSource = Nothing
            .DisplayMember = "transaction_name"
            .ValueMember = "pointer"
            .DataSource = bs
            .SelectedIndex = -1
        End With
    End Sub

    Private _collectionRowCount As Integer = 1 'row 1 already exists
    Private ReadOnly _rowFont As New Font("Tahoma", 10.0F, FontStyle.Regular)
    Private ReadOnly _rowFont1 As New Font("Tahoma", 9.75F, FontStyle.Bold)

    Private Sub btnAddCollectionAddTransaction_Click(sender As Object, e As EventArgs) Handles btnAddCollectionAddTransaction.Click
        AddCollectionTransactionRow()
        WireCollectionTotalHandlers()
        UpdateAddCollectionTotalAmount()
        WireDisbursementFeeManualHandlers()
        WireCollectionHotkeys()
    End Sub

    Private Sub AddCollectionTransactionRow()
        Dim container As Control = pnlAddCollectionRows ' change to atpCollection if no panel

        'VALIDATION: Ensure row 1 controls exist (template)
        If cmbAddCollectionTransactionName1 Is Nothing OrElse cmbAddCollectionCurrency1 Is Nothing Then
            MessageBox.Show("Row 1 controls are missing. Ensure *1 controls exist as template.", "Template Missing",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If tbAddCollectionAmount1 Is Nothing OrElse tbAddCollectionConversion1 Is Nothing OrElse tbAddCollectionBankCharges1 Is Nothing Then
            MessageBox.Show("Textbox templates are missing. Ensure Amount/Conversion/BankCharges *1 exist.", "Template Missing",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If btnAddCollectionDelete1 Is Nothing Then
            MessageBox.Show("Delete button template is missing. Ensure btnAddCollectionDelete1 exists.", "Template Missing",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'Determine next index
        Dim nextIndex As Integer = GetNextCollectionRowIndex(container)

        'Vertical spacing
        Dim vGap As Integer = 6

        'Find Y position: below the last existing row (based on TransactionName combobox)
        Dim lastCmb As ComboBox = TryCast(container.Controls.Find($"cmbAddCollectionTransactionName{nextIndex - 1}", True).
                                      FirstOrDefault(), ComboBox)

        Dim newY As Integer = If(lastCmb IsNot Nothing, lastCmb.Bottom + vGap, cmbAddCollectionTransactionName1.Bottom + vGap)

        '--- Create controls (Tahoma 10pt) ---
        Dim cmbTxn As New ComboBox() With {
        .Name = $"cmbAddCollectionTransactionName{nextIndex}",
        .DropDownStyle = cmbAddCollectionTransactionName1.DropDownStyle,
        .Size = cmbAddCollectionTransactionName1.Size,
        .Location = New Point(cmbAddCollectionTransactionName1.Left, newY),
        .Font = _rowFont
    }
        For Each it In cmbAddCollectionTransactionName1.Items
            cmbTxn.Items.Add(it)
        Next

        Dim cmbCur As New ComboBox() With {
        .Name = $"cmbAddCollectionCurrency{nextIndex}",
        .DropDownStyle = cmbAddCollectionCurrency1.DropDownStyle,
        .Size = cmbAddCollectionCurrency1.Size,
        .Location = New Point(cmbAddCollectionCurrency1.Left, newY),
        .Font = _rowFont
    }
        For Each it In cmbAddCollectionCurrency1.Items
            cmbCur.Items.Add(it)
        Next

        '✅ Default selected item = index 0 (if any items exist)
        If cmbCur.Items.Count > 0 Then
            cmbCur.SelectedIndex = 0
        End If

        Dim tbAmt As New TextBox() With {
        .Name = $"tbAddCollectionAmount{nextIndex}",
        .Size = tbAddCollectionAmount1.Size,
        .Location = New Point(tbAddCollectionAmount1.Left, newY),
        .Font = _rowFont
    }

        Dim tbConv As New TextBox() With {
        .Name = $"tbAddCollectionConversion{nextIndex}",
        .Size = tbAddCollectionConversion1.Size,
        .Location = New Point(tbAddCollectionConversion1.Left, newY),
        .Font = _rowFont,
        .Text = "1"  '✅ default conversion value
    }

        Dim tbBank As New TextBox() With {
        .Name = $"tbAddCollectionBankCharges{nextIndex}",
        .Size = tbAddCollectionBankCharges1.Size,
        .Location = New Point(tbAddCollectionBankCharges1.Left, newY),
        .Font = _rowFont
    }

        WireNumericCommaHandler(tbAmt)
        WireNumericCommaHandler(tbConv)
        WireNumericCommaHandler(tbBank)

        Dim btnDel As New Button() With {
        .Name = $"btnAddCollectionDelete{nextIndex}",
        .Size = btnAddCollectionDelete1.Size,
        .Location = New Point(btnAddCollectionDelete1.Left, newY),
        .Text = If(String.IsNullOrWhiteSpace(btnAddCollectionDelete1.Text), "Delete", btnAddCollectionDelete1.Text),
        .Tag = nextIndex,
        .Font = _rowFont1,
        .ForeColor = Color.Red
    }
        AddHandler btnDel.Click, AddressOf DeleteCollectionRow_Click

        'Add to container
        container.Controls.Add(cmbTxn)
        container.Controls.Add(cmbCur)
        container.Controls.Add(tbAmt)
        container.Controls.Add(tbConv)
        container.Controls.Add(tbBank)
        container.Controls.Add(btnDel)

        _collectionRowCount = Math.Max(_collectionRowCount, nextIndex)

        BindTransactionCombo(cmbTxn)
    End Sub
    Private Sub dgvCollection_DataBindingComplete(sender As Object, e As DataGridViewBindingCompleteEventArgs) Handles dgvCollection.DataBindingComplete
        UpdateCollectionTotal()
    End Sub
    Private Function GetNextCollectionRowIndex(container As Control) As Integer
        Dim maxIndex As Integer = 1

        For Each ctrl As Control In container.Controls
            If ctrl.Name.StartsWith("cmbAddCollectionTransactionName", StringComparison.OrdinalIgnoreCase) Then
                Dim suffix As String = ctrl.Name.Substring("cmbAddCollectionTransactionName".Length)
                Dim n As Integer
                If Integer.TryParse(suffix, n) Then
                    If n > maxIndex Then maxIndex = n
                End If
            End If
        Next

        Return maxIndex + 1
    End Function

    Private Sub DeleteCollectionRow_Click(sender As Object, e As EventArgs)
        Dim btn = DirectCast(sender, Button)
        Dim idx As Integer = CInt(btn.Tag)

        Dim container As Control = pnlAddCollectionRows ' same container

        ' Optional: prevent deleting row 1
        If idx = 1 Then
            MessageBox.Show("Row 1 cannot be deleted.", "Not Allowed", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        RemoveIfExists(container, $"cmbAddCollectionTransactionName{idx}")
        RemoveIfExists(container, $"cmbAddCollectionCurrency{idx}")
        RemoveIfExists(container, $"tbAddCollectionAmount{idx}")
        RemoveIfExists(container, $"tbAddCollectionConversion{idx}")
        RemoveIfExists(container, $"tbAddCollectionBankCharges{idx}")
        RemoveIfExists(container, $"btnAddCollectionDelete{idx}")

        ReflowCollectionRows(container)
    End Sub

    Private Sub ReflowCollectionRows(container As Control)
        Dim indices As New List(Of Integer)

        For Each ctrl As Control In container.Controls
            If ctrl.Name.StartsWith("cmbAddCollectionTransactionName", StringComparison.OrdinalIgnoreCase) Then
                Dim suffix = ctrl.Name.Substring("cmbAddCollectionTransactionName".Length)
                Dim n As Integer
                If Integer.TryParse(suffix, n) AndAlso n >= 2 Then indices.Add(n)
            End If
        Next

        indices.Sort()

        Dim vGap As Integer = 6
        Dim currentY As Integer = cmbAddCollectionTransactionName1.Bottom + vGap

        For Each idx In indices
            Dim cmbTxn = TryCast(container.Controls.Find($"cmbAddCollectionTransactionName{idx}", True).FirstOrDefault(), ComboBox)
            If cmbTxn Is Nothing Then Continue For

            SetRowY(container, idx, currentY)
            currentY = cmbTxn.Bottom + vGap
        Next
    End Sub

    Private Sub SetRowY(container As Control, idx As Integer, y As Integer)
        Dim cmbTxn = container.Controls.Find($"cmbAddCollectionTransactionName{idx}", True).FirstOrDefault()
        Dim cmbCur = container.Controls.Find($"cmbAddCollectionCurrency{idx}", True).FirstOrDefault()
        Dim tbAmt = container.Controls.Find($"tbAddCollectionAmount{idx}", True).FirstOrDefault()
        Dim tbConv = container.Controls.Find($"tbAddCollectionConversion{idx}", True).FirstOrDefault()
        Dim tbBank = container.Controls.Find($"tbAddCollectionBankCharges{idx}", True).FirstOrDefault()
        Dim btnDel = container.Controls.Find($"btnAddCollectionDelete{idx}", True).FirstOrDefault()

        If cmbTxn IsNot Nothing Then cmbTxn.Top = y
        If cmbCur IsNot Nothing Then cmbCur.Top = y
        If tbAmt IsNot Nothing Then tbAmt.Top = y
        If tbConv IsNot Nothing Then tbConv.Top = y
        If tbBank IsNot Nothing Then tbBank.Top = y
        If btnDel IsNot Nothing Then btnDel.Top = y
    End Sub

    ' Put this at form-level so both tabs can use it
    Private _activeDocketNumber As String = ""

    ' Call this when you open the Collection tab (when Collection button is clicked in dgvRecords)
    Private Sub SetActiveCollectionContext(recId As Integer)
        ' (A) If you already have lblCollectionDocketNumber populated like: "Docket Numer : XXXX"
        '     then just read it from there (fastest, no DB hit)
        Dim raw As String = lblCollectionDocketNumber1.Text
        _activeDocketNumber = raw.Replace("Docket Number :", "").Replace("Docket Number :", "").Trim()

        ' (B) Push it to Add Collection tab label
        lblAddCollectionDocketNumber.Text = _activeDocketNumber
    End Sub

    Private Sub tbCollectionSearch_TextChanged(sender As Object, e As EventArgs) Handles tbCollectionSearch.TextChanged
        ApplyCollectionSearchFilter()
    End Sub

    Private Sub ApplyCollectionSearchFilter()
        'VALIDATION
        If dgvCollection Is Nothing Then Exit Sub

        Dim dt As DataTable = TryCast(dgvCollection.DataSource, DataTable)
        If dt Is Nothing Then
            'If you used BindingSource, try this:
            Dim bsTry As BindingSource = TryCast(dgvCollection.DataSource, BindingSource)
            If bsTry IsNot Nothing Then dt = TryCast(bsTry.DataSource, DataTable)
        End If

        If dt Is Nothing Then
            'No DataTable backing -> cannot DataView filter
            Exit Sub
        End If

        Dim term As String = If(tbCollectionSearch.Text, "").Trim()

        'Clear filter
        If term = "" Then
            dt.DefaultView.RowFilter = ""
            Return
        End If

        'Escape RowFilter special characters and single quotes
        term = term.Replace("'", "''")
        term = EscapeRowFilterLikeValue(term)

        'Build filter across all visible columns
        Dim parts As New List(Of String)()

        For Each col As DataGridViewColumn In dgvCollection.Columns
            If col Is Nothing Then Continue For
            If Not col.Visible Then Continue For

            Dim colName As String = col.DataPropertyName
            If String.IsNullOrWhiteSpace(colName) Then colName = col.Name

            'VALIDATION: column exists in DataTable
            If Not dt.Columns.Contains(colName) Then Continue For

            'RowFilter works best with string conversion
            parts.Add($"CONVERT([{colName}], 'System.String') LIKE '%{term}%'")
        Next

        If parts.Count = 0 Then
            dt.DefaultView.RowFilter = ""
            Return
        End If

        dt.DefaultView.RowFilter = String.Join(" OR ", parts)
    End Sub

    'Escapes LIKE wildcard chars in DataView RowFilter: %, _, [, ]
    Private Function EscapeRowFilterLikeValue(value As String) As String
        If value Is Nothing Then Return ""
        value = value.Replace("[", "[[]")
        value = value.Replace("%", "[%]")
        value = value.Replace("_", "[_]")
        Return value
    End Function

    '===========================
    ' BUILD LISTS FROM DYNAMIC CONTROLS (VALIDATED)
    '===========================
    Private Function BuildCollectionRowsFromDynamicControls(
        container As Control,
        ByRef types As List(Of Integer),
        ByRef currencies As List(Of String),
        ByRef amounts As List(Of Decimal),
        ByRef rates As List(Of Decimal),
        ByRef banks As List(Of Decimal),
        ByRef errorMessage As String
    ) As Boolean

        If container Is Nothing Then
            errorMessage = "Container not found."
            Return False
        End If

        types = New List(Of Integer)()
        currencies = New List(Of String)()
        amounts = New List(Of Decimal)()
        rates = New List(Of Decimal)()
        banks = New List(Of Decimal)()

        Dim indices As New List(Of Integer)

        For Each ctrl As Control In container.Controls
            If ctrl.Name.StartsWith("cmbAddCollectionTransactionName", StringComparison.OrdinalIgnoreCase) Then
                Dim suffix = ctrl.Name.Substring("cmbAddCollectionTransactionName".Length)
                Dim n As Integer
                If Integer.TryParse(suffix, n) Then indices.Add(n)
            End If
        Next

        indices = indices.Distinct().ToList()
        indices.Sort()

        If indices.Count = 0 Then
            errorMessage = "No transaction rows found."
            Return False
        End If

        Dim anyValidRow As Boolean = False

        For Each idx In indices
            Dim cmbTxn = TryCast(container.Controls.Find($"cmbAddCollectionTransactionName{idx}", True).FirstOrDefault(), ComboBox)
            Dim cmbCur = TryCast(container.Controls.Find($"cmbAddCollectionCurrency{idx}", True).FirstOrDefault(), ComboBox)
            Dim tbAmt = TryCast(container.Controls.Find($"tbAddCollectionAmount{idx}", True).FirstOrDefault(), TextBox)
            Dim tbRate = TryCast(container.Controls.Find($"tbAddCollectionConversion{idx}", True).FirstOrDefault(), TextBox)
            Dim tbBank = TryCast(container.Controls.Find($"tbAddCollectionBankCharges{idx}", True).FirstOrDefault(), TextBox)

            If cmbTxn Is Nothing Then
                errorMessage = $"Missing Transaction Name combo for row {idx}."
                Return False
            End If
            If cmbCur Is Nothing Then
                errorMessage = $"Missing Currency combo for row {idx}."
                Return False
            End If
            If tbAmt Is Nothing OrElse tbRate Is Nothing OrElse tbBank Is Nothing Then
                errorMessage = $"Missing one or more textbox fields for row {idx}."
                Return False
            End If

            'Skip blank rows
            Dim t As Integer = 0
            If cmbTxn.SelectedValue IsNot Nothing AndAlso Integer.TryParse(cmbTxn.SelectedValue.ToString(), t) AndAlso t > 0 Then
                'ok
            Else
                Continue For
            End If

            Dim cur As String = If(cmbCur.Text, "PHP").Trim().ToUpperInvariant()
            If cur <> "PHP" AndAlso cur <> "USD" Then cur = "PHP"

            Dim amt As Decimal
            If Not Decimal.TryParse(tbAmt.Text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, amt) AndAlso
               Not Decimal.TryParse(tbAmt.Text.Trim(), NumberStyles.Any, CultureInfo.CurrentCulture, amt) Then
                errorMessage = $"Invalid Amount on row {idx}."
                Return False
            End If
            If amt <= 0D Then
                errorMessage = $"Amount must be greater than 0 on row {idx}."
                Return False
            End If

            Dim rate As Decimal
            If tbRate.Text.Trim() = "" Then
                rate = 1D
            ElseIf Not Decimal.TryParse(tbRate.Text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, rate) AndAlso
                   Not Decimal.TryParse(tbRate.Text.Trim(), NumberStyles.Any, CultureInfo.CurrentCulture, rate) Then
                errorMessage = $"Invalid Conversion Rate on row {idx}."
                Return False
            End If
            If cur = "PHP" Then rate = 1D
            If rate <= 0D Then
                errorMessage = $"Conversion Rate must be greater than 0 on row {idx}."
                Return False
            End If

            Dim bank As Decimal
            If tbBank.Text.Trim() = "" Then
                bank = 0D
            ElseIf Not Decimal.TryParse(tbBank.Text.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, bank) AndAlso
                   Not Decimal.TryParse(tbBank.Text.Trim(), NumberStyles.Any, CultureInfo.CurrentCulture, bank) Then
                errorMessage = $"Invalid Bank Service Charge on row {idx}."
                Return False
            End If
            If bank < 0D Then
                errorMessage = $"Bank Service Charge cannot be negative on row {idx}."
                Return False
            End If

            types.Add(t)
            currencies.Add(cur)
            amounts.Add(amt)
            rates.Add(rate)
            banks.Add(bank)

            anyValidRow = True
        Next

        If Not anyValidRow Then
            errorMessage = "No valid transaction rows to save. Please select at least one transaction row."
            Return False
        End If

        Return True
    End Function

    '=========================================================
    ' WITHHOLDING TAX AUTO MODE (5%)
    '=========================================================
    Private Const WHT_RATE As Decimal = 0.05D


    Private Sub UpdateCollectionTotal()
        'VALIDATION
        If dgvCollection Is Nothing Then Exit Sub
        If lblCollectionTotalCollection1 Is Nothing Then Exit Sub

        Dim dt As DataTable = TryCast(dgvCollection.DataSource, DataTable)
        If dt Is Nothing Then
            Dim bsTry As BindingSource = TryCast(dgvCollection.DataSource, BindingSource)
            If bsTry IsNot Nothing Then dt = TryCast(bsTry.DataSource, DataTable)
        End If

        If dt Is Nothing Then
            lblCollectionTotalCollection1.Text = "0.00"
            Exit Sub
        End If

        'VALIDATION: column exists
        If Not dt.Columns.Contains("amount") Then
            lblCollectionTotalCollection1.Text = "0.00"
            Exit Sub
        End If

        Dim total As Decimal = 0D

        'Sum only currently visible (filtered) rows via DefaultView
        For Each drv As DataRowView In dt.DefaultView
            Dim obj = drv("amount")
            If obj Is Nothing OrElse obj Is DBNull.Value Then Continue For

            Dim val As Decimal
            If TypeOf obj Is Decimal Then
                val = CDec(obj)
            ElseIf TypeOf obj Is Double Then
                val = CDec(CDbl(obj))
            ElseIf TypeOf obj Is Single Then
                val = CDec(CSng(obj))
            ElseIf TypeOf obj Is Integer OrElse TypeOf obj Is Long Then
                val = Convert.ToDecimal(obj)
            Else
                'Try parse string
                Dim s As String = obj.ToString().Trim()
                If Not Decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, val) AndAlso
               Not Decimal.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, val) Then
                    Continue For
                End If
            End If

            total += val
        Next

        '✅ value only (caption is in your UI already)
        lblCollectionTotalCollection1.Text = total.ToString("N2")
    End Sub

    '===========================
    ' SAVE (RECEIPT + COLLECTION ROWS) (VALIDATED)
    '===========================
    Public Function SaveCollectionReceiptAndRows(
    connStr As String,
    recId As Integer,
    referenceNo As String,
    typeOfReceipt As String,
    transactionDateText As String,
    payor As String,
    slTransactionTypePointers As List(Of Integer),
    currencyTypes As List(Of String),
    amounts As List(Of Decimal),
    conversionRates As List(Of Decimal),
    bankServiceCharges As List(Of Decimal),
    createdBy As Integer
) As String

        Dim allowedTypes As String() = {"Official Receipt", "Order of Payment", "Disbursement", "JEV"}

        'VALIDATION
        If String.IsNullOrWhiteSpace(connStr) Then Return "{""status"":""error"",""message"":""Missing connection string.""}"
        If recId <= 0 Then Return "{""status"":""error"",""message"":""Invalid rec_id""}"

        referenceNo = If(referenceNo, "").Trim()
        typeOfReceipt = If(typeOfReceipt, "").Trim()
        transactionDateText = If(transactionDateText, "").Trim()
        payor = If(payor, "").Trim()

        If referenceNo = "" OrElse typeOfReceipt = "" OrElse transactionDateText = "" Then
            Return "{""status"":""error"",""message"":""Please fill Receipt No, Receipt Type, and Transaction Date.""}"
        End If

        If payor = "" Then
            Return "{""status"":""error"",""message"":""Please fill Payor.""}"
        End If

        If Not allowedTypes.Contains(typeOfReceipt) Then
            Return "{""status"":""error"",""message"":""Invalid receipt type.""}"
        End If

        If slTransactionTypePointers Is Nothing OrElse slTransactionTypePointers.Count = 0 Then
            Return "{""status"":""error"",""message"":""Please add at least one transaction row.""}"
        End If

        If currencyTypes Is Nothing OrElse amounts Is Nothing OrElse conversionRates Is Nothing OrElse bankServiceCharges Is Nothing Then
            Return "{""status"":""error"",""message"":""One or more row arrays are missing.""}"
        End If

        Dim max As Integer = slTransactionTypePointers.Count
        If currencyTypes.Count < max OrElse amounts.Count < max OrElse conversionRates.Count < max OrElse bankServiceCharges.Count < max Then
            Return "{""status"":""error"",""message"":""Row arrays length mismatch.""}"
        End If

        Dim transactionDate As DateTime
        If Not DateTime.TryParse(transactionDateText, CultureInfo.InvariantCulture, DateTimeStyles.None, transactionDate) Then
            If Not DateTime.TryParseExact(transactionDateText, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, transactionDate) Then
                Return "{""status"":""error"",""message"":""Invalid Transaction Date format.""}"
            End If
        End If

        If createdBy < 0 Then createdBy = 0

        Using conn As New MySqlConnection(connStr)
            conn.Open()

            Using tx As MySqlTransaction = conn.BeginTransaction()
                Try
                    '1) Insert receipt
                    Dim insertReceiptSql As String =
"INSERT INTO test_main_nlrc_db.new_sl_receipt
 (sl_records_pointer, type_of_receipt, reference_no, transaction_date, payor, created_by, created_at)
 VALUES
 (@rec_id, @type_of_receipt, @reference_no, @transaction_date, @payor, @created_by, NOW());"

                    Dim slReceiptPointer As Long

                    Using cmd As New MySqlCommand(insertReceiptSql, conn, tx)
                        cmd.Parameters.AddWithValue("@rec_id", recId)
                        cmd.Parameters.AddWithValue("@type_of_receipt", typeOfReceipt)
                        cmd.Parameters.AddWithValue("@reference_no", referenceNo)
                        cmd.Parameters.AddWithValue("@transaction_date", transactionDate)
                        cmd.Parameters.AddWithValue("@payor", payor)
                        cmd.Parameters.AddWithValue("@created_by", createdBy)

                        Dim affected = cmd.ExecuteNonQuery()
                        If affected <= 0 Then
                            tx.Rollback()
                            Return "{""status"":""error"",""message"":""Failed to insert receipt.""}"
                        End If

                        slReceiptPointer = cmd.LastInsertedId
                        If slReceiptPointer <= 0 Then
                            tx.Rollback()
                            Return "{""status"":""error"",""message"":""Failed to get inserted receipt id.""}"
                        End If
                    End Using

                    '2) Insert collection rows
                    Dim insertCollectionSql As String =
"INSERT INTO test_main_nlrc_db.new_sl_collection
 (sl_transaction_type_pointer, sl_receipt_pointer, sl_records_pointer,
  currency_type, conversion_rate, amount, bank_service_charge,
  is_adjustment, created_by, created_at)
 VALUES
 (@t, @sl_receipt_pointer, @rec_id,
  @cur, @rate, @amt, @bank,
  0, @created_by, NOW());"

                    Dim inserted As Integer = 0

                    Using cmd2 As New MySqlCommand(insertCollectionSql, conn, tx)
                        cmd2.Parameters.Add("@t", MySqlDbType.Int32)
                        cmd2.Parameters.Add("@sl_receipt_pointer", MySqlDbType.Int64)
                        cmd2.Parameters.Add("@rec_id", MySqlDbType.Int32)
                        cmd2.Parameters.Add("@cur", MySqlDbType.VarChar)
                        cmd2.Parameters.Add("@rate", MySqlDbType.Decimal)
                        cmd2.Parameters.Add("@amt", MySqlDbType.Decimal)
                        cmd2.Parameters.Add("@bank", MySqlDbType.Decimal)
                        cmd2.Parameters.Add("@created_by", MySqlDbType.Int32)

                        For i As Integer = 0 To max - 1
                            Dim t As Integer = slTransactionTypePointers(i)
                            If t <= 0 Then Continue For

                            Dim cur As String = If(currencyTypes(i), "PHP").Trim().ToUpperInvariant()
                            If cur <> "PHP" AndAlso cur <> "USD" Then cur = "PHP"

                            Dim amt As Decimal = amounts(i)
                            Dim rate As Decimal = conversionRates(i)
                            Dim bank As Decimal = bankServiceCharges(i)

                            If cur = "PHP" Then rate = 1D

                            cmd2.Parameters("@t").Value = t
                            cmd2.Parameters("@sl_receipt_pointer").Value = slReceiptPointer
                            cmd2.Parameters("@rec_id").Value = recId
                            cmd2.Parameters("@cur").Value = cur
                            cmd2.Parameters("@rate").Value = rate
                            cmd2.Parameters("@amt").Value = amt
                            cmd2.Parameters("@bank").Value = bank
                            cmd2.Parameters("@created_by").Value = createdBy

                            cmd2.ExecuteNonQuery()
                            inserted += 1
                        Next
                    End Using

                    If inserted = 0 Then
                        tx.Rollback()
                        Return "{""status"":""error"",""message"":""No valid transaction rows to save.""}"
                    End If

                    tx.Commit()
                    Return "SUCCESS"

                Catch ex As Exception
                    Try : tx.Rollback() : Catch : End Try
                    Return "{""status"":""error"",""message"":""DB error: " & ex.Message.Replace("""", "'") & """}"
                End Try
            End Using
        End Using
    End Function

    Private _activeRecId As Integer = 0
    '===========================
    ' SAVE BUTTON CLICK (VALIDATED)
    '===========================
    Private Sub btnAddCollectionSave_Click(sender As Object, e As EventArgs) Handles btnAddCollectionSubmit.Click

        '✅ CONFIRMATION (VALIDATED)
        Dim confirm = MessageBox.Show("Are you sure you want to submit these collection entries?",
                              "Confirm Submit",
                              MessageBoxButtons.YesNo,
                              MessageBoxIcon.Question)
        If confirm <> DialogResult.Yes Then Exit Sub

        'VALIDATION: active rec id
        If _activeRecId <= 0 Then
            MessageBox.Show("Invalid rec_id (no active record selected).", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'VALIDATION: required header fields
        Dim referenceNo As String = If(tbAddCollectionReceiptNo.Text, "").Trim()
        Dim typeOfReceipt As String = If(cmbAddCollectionReceiptType.Text, "").Trim()
        Dim payor As String = If(tbAddCollectionPayor.Text, "").Trim()
        Dim transactionDateText As String = dtpAddCollectionTransactionDate.Value.ToString("yyyy-MM-dd")

        If referenceNo = "" AndAlso typeOfReceipt = "" AndAlso payor = "" Then
            MessageBox.Show("Receipt No, Receipt Type, and Payor are required.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            If tbAddCollectionReceiptNo IsNot Nothing Then tbAddCollectionReceiptNo.Focus()
            Exit Sub
        End If

        If referenceNo = "" Then
            MessageBox.Show("Receipt No is required.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            If tbAddCollectionReceiptNo IsNot Nothing Then tbAddCollectionReceiptNo.Focus()
            Exit Sub
        End If

        If typeOfReceipt = "" Then
            MessageBox.Show("Receipt Type is required.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            If cmbAddCollectionReceiptType IsNot Nothing Then cmbAddCollectionReceiptType.Focus()
            Exit Sub
        End If

        If payor = "" Then
            MessageBox.Show("Payor is required.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            If tbAddCollectionPayor IsNot Nothing Then tbAddCollectionPayor.Focus()
            Exit Sub
        End If

        'Build rows from dynamic controls
        Dim types As List(Of Integer) = Nothing
        Dim currencies As List(Of String) = Nothing
        Dim amounts As List(Of Decimal) = Nothing
        Dim rates As List(Of Decimal) = Nothing
        Dim banks As List(Of Decimal) = Nothing
        Dim err As String = ""

        If Not BuildCollectionRowsFromDynamicControls(pnlAddCollectionRows, types, currencies, amounts, rates, banks, err) Then
            MessageBox.Show(err, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '✅ created_by = exact pointer of UAUsername
        Dim createdBy As Integer = AppSession.Pointer

        'fallback to saved pointer (if app restarted)
        If createdBy <= 0 Then
            Try
                createdBy = My.Settings.SavedUserPointer
            Catch
                createdBy = 0
            End Try
        End If

        'last resort: lookup by username
        If createdBy <= 0 Then
            Dim tmpPtr As Integer = 0
            Dim tmpErr As String = ""
            If Not GetUserPointerByUsername(ms_connection2, AppSession.Username, tmpPtr, tmpErr) Then
                MessageBox.Show(tmpErr, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            createdBy = tmpPtr
            AppSession.Pointer = createdBy
            My.Settings.SavedUserPointer = createdBy
            My.Settings.Save()
        End If

        'VALIDATION
        If createdBy <= 0 Then
            MessageBox.Show("Invalid user pointer (created_by). Please login again.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim result As String = SaveCollectionReceiptAndRows(
        connStr:=ms_connection2,
        recId:=_activeRecId,
        referenceNo:=referenceNo,
        typeOfReceipt:=typeOfReceipt,
        transactionDateText:=transactionDateText,
        payor:=payor,
        slTransactionTypePointers:=types,
        currencyTypes:=currencies,
        amounts:=amounts,
        conversionRates:=rates,
        bankServiceCharges:=banks,
        createdBy:=createdBy
    )

        If result = "SUCCESS" Then
            Dim dr = MessageBox.Show("Saved successfully.", "Success",
                             MessageBoxButtons.OK, MessageBoxIcon.Information)

            If dr = DialogResult.OK Then
                ResetAddCollectionPage()
                TabControl1.SelectedTab = atpCollection
                RefreshCollectionGrid()
            End If
        Else
            MessageBox.Show(result, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End If
    End Sub

    Private Sub UpdateAddCollectionTotalAmount()
        'VALIDATION
        If pnlAddCollectionRows Is Nothing Then Exit Sub

        Dim total As Decimal = 0D

        For Each c As Control In pnlAddCollectionRows.Controls
            Dim tb As TextBox = TryCast(c, TextBox)
            If tb Is Nothing OrElse String.IsNullOrWhiteSpace(tb.Name) Then Continue For

            'Only sum Amount fields: tbAddCollectionAmount1,2,3,...
            If tb.Name.StartsWith("tbAddCollectionAmount", StringComparison.OrdinalIgnoreCase) Then
                total += ToDecimalSafe(tb.Text)
            End If
        Next

        If lblAddCollectionTotalAmount IsNot Nothing Then
            lblAddCollectionTotalAmount.Text = total.ToString("N2")
        End If
    End Sub

    'Wire up totals to TextChanged (call this after you add dynamic rows)
    Private Sub WireCollectionTotalHandlers()
        'VALIDATION
        If pnlAddCollectionRows Is Nothing Then Exit Sub

        For Each c As Control In pnlAddCollectionRows.Controls
            Dim tb As TextBox = TryCast(c, TextBox)
            If tb Is Nothing OrElse String.IsNullOrWhiteSpace(tb.Name) Then Continue For

            If tb.Name.StartsWith("tbAddCollectionAmount", StringComparison.OrdinalIgnoreCase) Then
                RemoveHandler tb.TextChanged, AddressOf CollectionAmount_TextChanged
                AddHandler tb.TextChanged, AddressOf CollectionAmount_TextChanged
            End If
        Next
    End Sub

    Private Sub CollectionAmount_TextChanged(sender As Object, e As EventArgs)
        UpdateAddCollectionTotalAmount()
    End Sub

    Private Function GetUserPointerByUsername(connStr As String, username As String, ByRef userPointer As Integer, ByRef err As String) As Boolean
        userPointer = 0
        err = ""

        'VALIDATION
        If String.IsNullOrWhiteSpace(connStr) Then
            err = "Missing connection string."
            Return False
        End If

        username = If(username, "").Trim()
        If username = "" Then
            err = "Missing username."
            Return False
        End If

        Dim sql As String =
"SELECT ua.Pointer
 FROM test_main_nlrc_db.M_UserAccounts ua
 WHERE ua.UAUsername = @u
 LIMIT 1;"

        Try
            Using conn As New MySqlConnection(connStr)
                conn.Open()
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@u", username)

                    Dim obj = cmd.ExecuteScalar()
                    If obj Is Nothing OrElse obj Is DBNull.Value Then
                        err = "User pointer not found."
                        Return False
                    End If

                    Dim tmp As Integer
                    If Not Integer.TryParse(obj.ToString(), tmp) OrElse tmp <= 0 Then
                        err = "Invalid user pointer."
                        Return False
                    End If

                    userPointer = tmp
                    Return True
                End Using
            End Using
        Catch ex As Exception
            err = "DB error (GetUserPointerByUsername): " & ex.Message
            Return False
        End Try
    End Function

    '=========================================================
    ' REFRESH dgvCollection (VALIDATED)
    ' Uses your existing LoadCollectionGrid(recId)
    '=========================================================
    Private Sub RefreshCollectionGrid()
        'VALIDATION
        If _activeRecId <= 0 Then Exit Sub

        If dgvCollection Is Nothing Then
            MessageBox.Show("dgvCollection not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Try
            LoadCollectionGrid(_activeRecId) ' <-- your existing function that loads dgvCollection using recId
        Catch ex As Exception
            MessageBox.Show("Error refreshing collection grid: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub


    '=========================================================
    ' RESET atpAddCollection to original page (VALIDATED)
    ' - clears header fields
    ' - resets date
    ' - removes dynamic rows (keeps row 1)
    ' - resets row 1 controls
    '=========================================================
    Private Sub ResetAddCollectionPage()
        'VALIDATION
        If pnlAddCollectionRows Is Nothing Then
            MessageBox.Show("pnlAddCollectionRows not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '--- reset header inputs ---
        If tbAddCollectionReceiptNo IsNot Nothing Then tbAddCollectionReceiptNo.Clear()
        If tbAddCollectionPayor IsNot Nothing Then tbAddCollectionPayor.Clear()
        If cmbAddCollectionReceiptType IsNot Nothing Then cmbAddCollectionReceiptType.SelectedIndex = -1
        If dtpAddCollectionTransactionDate IsNot Nothing Then dtpAddCollectionTransactionDate.Value = Date.Today

        '--- remove dynamic rows (2..N), keep row 1 ---
        RemoveDynamicAddCollectionRows()

        '--- reset row 1 values ---
        If cmbAddCollectionTransactionName1 IsNot Nothing Then cmbAddCollectionTransactionName1.SelectedIndex = -1
        If cmbAddCollectionCurrency1 IsNot Nothing Then cmbAddCollectionCurrency1.SelectedIndex = -1

        If tbAddCollectionAmount1 IsNot Nothing Then tbAddCollectionAmount1.Clear()

        If tbAddCollectionConversion1 IsNot Nothing Then tbAddCollectionConversion1.Text = "1"
    End Sub


    '=========================================================
    ' REMOVE dynamic rows (VALIDATED)
    ' Deletes controls #2 and above based on name prefix
    '=========================================================
    Private Sub RemoveDynamicAddCollectionRows()
        Dim container As Control = pnlAddCollectionRows
        If container Is Nothing Then Exit Sub

        Dim toRemove As New List(Of Control)

        For Each ctrl As Control In container.Controls
            If ctrl Is Nothing OrElse String.IsNullOrWhiteSpace(ctrl.Name) Then Continue For

            Dim idx As Integer

            ' Transaction Name combo
            If ctrl.Name.StartsWith("cmbAddCollectionTransactionName", StringComparison.OrdinalIgnoreCase) Then
                If Integer.TryParse(ctrl.Name.Substring("cmbAddCollectionTransactionName".Length), idx) AndAlso idx >= 2 Then
                    toRemove.Add(ctrl)
                End If

            ElseIf ctrl.Name.StartsWith("cmbAddCollectionCurrency", StringComparison.OrdinalIgnoreCase) Then
                If Integer.TryParse(ctrl.Name.Substring("cmbAddCollectionCurrency".Length), idx) AndAlso idx >= 2 Then
                    toRemove.Add(ctrl)
                End If

            ElseIf ctrl.Name.StartsWith("tbAddCollectionAmount", StringComparison.OrdinalIgnoreCase) Then
                If Integer.TryParse(ctrl.Name.Substring("tbAddCollectionAmount".Length), idx) AndAlso idx >= 2 Then
                    toRemove.Add(ctrl)
                End If

            ElseIf ctrl.Name.StartsWith("tbAddCollectionConversion", StringComparison.OrdinalIgnoreCase) Then
                If Integer.TryParse(ctrl.Name.Substring("tbAddCollectionConversion".Length), idx) AndAlso idx >= 2 Then
                    toRemove.Add(ctrl)
                End If

            ElseIf ctrl.Name.StartsWith("tbAddCollectionBankCharges", StringComparison.OrdinalIgnoreCase) Then
                If Integer.TryParse(ctrl.Name.Substring("tbAddCollectionBankCharges".Length), idx) AndAlso idx >= 2 Then
                    toRemove.Add(ctrl)
                End If

            ElseIf ctrl.Name.StartsWith("btnAddCollectionDelete", StringComparison.OrdinalIgnoreCase) Then
                If Integer.TryParse(ctrl.Name.Substring("btnAddCollectionDelete".Length), idx) AndAlso idx >= 2 Then
                    toRemove.Add(ctrl)
                End If
            End If
        Next

        'Remove safely
        For Each c As Control In toRemove
            Try
                container.Controls.Remove(c)
                c.Dispose()
            Catch
            End Try
        Next

        'Optional: reflow remaining rows (not strictly needed after deleting all dynamic rows)
    End Sub

    Private Function GetRecIdByDocketNumber(
    connStr As String,
    lblText As String,
    ByRef recId As Integer,
    ByRef err As String
) As Boolean

        recId = 0
        err = ""

        'VALIDATION
        If String.IsNullOrWhiteSpace(connStr) Then
            err = "Missing connection string."
            Return False
        End If

        Dim docket As String = ExtractDocketFromLabel(lblText)
        If docket = "" Then
            err = "Unable to read Docket Number from label."
            Return False
        End If

        Dim sql As String =
"SELECT rec.pointer
 FROM test_main_nlrc_db.new_sl_records rec
 JOIN ects.cases c ON c.case_id = rec.case_id
 WHERE c.docket_number = @docket
 ORDER BY rec.pointer DESC
 LIMIT 1;"

        Try
            Using conn As New MySqlConnection(connStr)
                conn.Open()
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@docket", docket)

                    Dim obj = cmd.ExecuteScalar()
                    If obj Is Nothing OrElse obj Is DBNull.Value Then
                        err = "No record found for this Docket Number."
                        Return False
                    End If

                    Dim tmp As Integer
                    If Not Integer.TryParse(obj.ToString(), tmp) OrElse tmp <= 0 Then
                        err = "Invalid rec_id returned from database."
                        Return False
                    End If

                    recId = tmp
                    Return True
                End Using
            End Using

        Catch ex As Exception
            err = "DB error (GetRecIdByDocketNumber): " & ex.Message
            Return False
        End Try
    End Function
    Private Function ExtractDocketFromLabel(lblText As String) As String
        If String.IsNullOrWhiteSpace(lblText) Then Return ""

        Dim s As String = lblText.Trim()

        ' handle both: "Docket Numer :" and "Docket Number :"
        If s.StartsWith("Docket Numer :", StringComparison.OrdinalIgnoreCase) Then
            s = s.Substring("Docket Numer :".Length).Trim()
        ElseIf s.StartsWith("Docket Number :", StringComparison.OrdinalIgnoreCase) Then
            s = s.Substring("Docket Number :".Length).Trim()
        End If

        Return s
    End Function
    ' Your existing button - now also copies the active docket number
    Private Sub btnCollectionAddCollection_Click(sender As Object, e As EventArgs) Handles btnCollectionAddCollection.Click
        TabControl1.SelectedTab = atpAddCollection
        lblAddCollectionDocketNumber.Text = _activeDocketNumber
        ' when showing AddCollection tab
        Dim tmp As Integer = 0, tmpErr As String = ""
        If GetRecIdByDocketNumber(ms_connection2, lblAddCollectionDocketNumber.Text, tmp, tmpErr) Then
            _activeRecId = tmp
        End If

        WireCollectionTotalHandlers()
        UpdateAddCollectionTotalAmount()
    End Sub

    Private Sub btnAddDisbursementAddTransaction_Click(sender As Object, e As EventArgs) Handles btnAddDisbursementAddTransaction.Click
        AddDisbursementTransactionRow()

        ApplyDvNoPrefixToAllRows()
        UpdateDisbursementPanelScroll()

        WireDisbursementAmountHandlers()
        WireDisbursementPercentageHandlers()
        WireDisbursementAmountAvailableHandlers()
        WireDisbursementNetReleaseHandlers()
        WireDisbursementTotalHandlers()
        WireDisbursementFeeManualHandlers()
        WireDisbursementHotkeys()

        UpdateAddDisbursementTotals()

        If Me.IsHandleCreated Then
            Me.BeginInvoke(New MethodInvoker(Sub()
                                                 RecomputeAllDisbursementRowsFromCurrentTotal()
                                                 UpdateAddDisbursementTotals()
                                             End Sub))
        Else
            RecomputeAllDisbursementRowsFromCurrentTotal()
            UpdateAddDisbursementTotals()
        End If
    End Sub

    Private Sub RecomputeAllDisbursementRows()
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For i As Integer = 1 To 500
            Dim tbAmt = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{i}"), TextBox)
            Dim tbPct = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPercentage{i}"), TextBox)

            If tbAmt Is Nothing AndAlso tbPct Is Nothing Then Exit For

            If tbAmt IsNot Nothing AndAlso ToDecimalSafe(tbAmt.Text) > 0D Then
                ApplyAmountToRow(i)
            ElseIf tbPct IsNot Nothing AndAlso ToDecimalSafe(tbPct.Text) > 0D Then
                ApplyPercentageToRow(i)
            Else
                ComputeNetReleaseForRow(i)
            End If
        Next
    End Sub

    Private Sub DynamicTextbox_KeyDown(sender As Object, e As KeyEventArgs)
        'VALIDATION
        If sender Is Nothing Then Exit Sub
        If e Is Nothing Then Exit Sub
        If Not e.Control Then Exit Sub

        Dim tb As TextBox = TryCast(sender, TextBox)
        If tb Is Nothing Then Exit Sub
        If String.IsNullOrWhiteSpace(tb.Name) Then Exit Sub

        Select Case e.KeyCode
            Case Keys.Up
                If MoveToSiblingTextbox(tb, -1) Then
                    e.SuppressKeyPress = True
                    e.Handled = True
                End If

            Case Keys.Down
                If MoveToSiblingTextbox(tb, 1) Then
                    e.SuppressKeyPress = True
                    e.Handled = True
                End If

            Case Keys.Left
                If MoveToTextboxByColumn(tb, -1) Then
                    e.SuppressKeyPress = True
                    e.Handled = True
                End If

            Case Keys.Right
                If MoveToTextboxByColumn(tb, 1) Then
                    e.SuppressKeyPress = True
                    e.Handled = True
                End If
        End Select
    End Sub

    Private Function MoveToSiblingTextbox(currentTb As TextBox, rowOffset As Integer) As Boolean
        'VALIDATION
        If currentTb Is Nothing Then Return False
        If String.IsNullOrWhiteSpace(currentTb.Name) Then Return False

        Dim idx As Integer = ExtractTrailingIndex(currentTb.Name)
        If idx <= 0 Then Return False

        Dim prefix As String = GetTextboxNamePrefix(currentTb.Name)
        If prefix = "" Then Return False

        Dim targetIdx As Integer = idx + rowOffset
        If targetIdx <= 0 Then Return False

        Dim container As Control = Nothing

        If currentTb.Name.StartsWith("tbAddCollection", StringComparison.OrdinalIgnoreCase) Then
            container = pnlAddCollectionRows
        ElseIf currentTb.Name.StartsWith("tbAddDisbursement", StringComparison.OrdinalIgnoreCase) Then
            container = pnlAddDisbursementRows
        End If

        If container Is Nothing Then Return False

        Dim target As TextBox = TryCast(FindOne(container, prefix & targetIdx.ToString()), TextBox)
        If target Is Nothing OrElse Not target.Visible OrElse Not target.Enabled Then Return False

        target.Focus()
        target.SelectionStart = target.TextLength
        Return True
    End Function

    Private Function MoveToTextboxByColumn(currentTb As TextBox, direction As Integer) As Boolean
        ' direction: -1 = left, 1 = right
        If currentTb Is Nothing Then Return False
        If String.IsNullOrWhiteSpace(currentTb.Name) Then Return False

        Dim idx As Integer = ExtractTrailingIndex(currentTb.Name)
        If idx <= 0 Then Return False

        Dim columns As List(Of String) = Nothing
        Dim container As Control = Nothing

        If currentTb.Name.StartsWith("tbAddCollection", StringComparison.OrdinalIgnoreCase) Then
            container = pnlAddCollectionRows
            columns = New List(Of String) From {
                "tbAddCollectionAmount",
                "tbAddCollectionConversion",
                "tbAddCollectionBankCharges"
            }

        ElseIf currentTb.Name.StartsWith("tbAddDisbursement", StringComparison.OrdinalIgnoreCase) Then
            container = pnlAddDisbursementRows
            columns = New List(Of String) From {
                "tbAddDisbursementPayee",
                "tbAddDisbursementDVNo",
                "tbAddDisbursementAmount",
                "tbAddDisbursementPercentage",
                "tbAddDisbursementAmountAvailable",
                "tbAddDisbursementExecutionFee",
                "tbAddDisbursementDepositFee",
                "tbAddDisbursementWithholdingTax",
                "tbAddDisbursementNetRelease"
            }
        Else
            Return False
        End If

        If container Is Nothing OrElse columns Is Nothing OrElse columns.Count = 0 Then Return False

        Dim currentPrefix As String = GetTextboxNamePrefix(currentTb.Name)
        Dim pos As Integer = columns.IndexOf(currentPrefix)
        If pos < 0 Then Return False

        Dim newPos As Integer = pos + direction
        If newPos < 0 OrElse newPos >= columns.Count Then Return False

        Dim target As TextBox = TryCast(FindOne(container, columns(newPos) & idx.ToString()), TextBox)
        If target Is Nothing OrElse Not target.Visible OrElse Not target.Enabled Then Return False

        target.Focus()
        target.SelectionStart = target.TextLength
        Return True
    End Function

    Private Function GetTextboxNamePrefix(controlName As String) As String
        If String.IsNullOrWhiteSpace(controlName) Then Return ""

        Dim idx As Integer = ExtractTrailingIndex(controlName)
        If idx <= 0 Then Return ""

        Return controlName.Substring(0, controlName.Length - idx.ToString().Length)
    End Function

    Private Sub WireCollectionHotkeys()
        'VALIDATION
        If pnlAddCollectionRows Is Nothing Then Exit Sub

        For Each c As Control In pnlAddCollectionRows.Controls
            Dim tb As TextBox = TryCast(c, TextBox)
            If tb Is Nothing Then Continue For

            If tb.Name.StartsWith("tbAddCollectionAmount", StringComparison.OrdinalIgnoreCase) OrElse
               tb.Name.StartsWith("tbAddCollectionConversion", StringComparison.OrdinalIgnoreCase) OrElse
               tb.Name.StartsWith("tbAddCollectionBankCharges", StringComparison.OrdinalIgnoreCase) Then

                RemoveHandler tb.KeyDown, AddressOf DynamicTextbox_KeyDown
                AddHandler tb.KeyDown, AddressOf DynamicTextbox_KeyDown
            End If
        Next
    End Sub

    Private Sub WireDisbursementHotkeys()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For Each c As Control In pnlAddDisbursementRows.Controls
            Dim tb As TextBox = TryCast(c, TextBox)
            If tb Is Nothing Then Continue For

            If tb.Name.StartsWith("tbAddDisbursementPayee", StringComparison.OrdinalIgnoreCase) OrElse
               tb.Name.StartsWith("tbAddDisbursementDVNo", StringComparison.OrdinalIgnoreCase) OrElse
               tb.Name.StartsWith("tbAddDisbursementAmount", StringComparison.OrdinalIgnoreCase) OrElse
               tb.Name.StartsWith("tbAddDisbursementPercentage", StringComparison.OrdinalIgnoreCase) OrElse
               tb.Name.StartsWith("tbAddDisbursementAmountAvailable", StringComparison.OrdinalIgnoreCase) OrElse
               tb.Name.StartsWith("tbAddDisbursementExecutionFee", StringComparison.OrdinalIgnoreCase) OrElse
               tb.Name.StartsWith("tbAddDisbursementDepositFee", StringComparison.OrdinalIgnoreCase) OrElse
               tb.Name.StartsWith("tbAddDisbursementWithholdingTax", StringComparison.OrdinalIgnoreCase) OrElse
               tb.Name.StartsWith("tbAddDisbursementNetRelease", StringComparison.OrdinalIgnoreCase) Then

                RemoveHandler tb.KeyDown, AddressOf DynamicTextbox_KeyDown
                AddHandler tb.KeyDown, AddressOf DynamicTextbox_KeyDown
            End If
        Next
    End Sub


    Private Sub AddDisbursementTransactionRow()
        Dim container As Control = pnlAddDisbursementRows ' <-- change if your container name differs

        'VALIDATION: container + row1 template controls
        If container Is Nothing Then
            MessageBox.Show("pnlAddDisbursementRows not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If tbAddDisbursementPayee1 Is Nothing OrElse tbAddDisbursementDVNo1 Is Nothing OrElse
       tbAddDisbursementAmount1 Is Nothing OrElse tbAddDisbursementPercentage1 Is Nothing OrElse tbAddDisbursementAmountAvailable1 Is Nothing OrElse
       tbAddDisbursementExecutionFee1 Is Nothing OrElse tbAddDisbursementDepositFee1 Is Nothing OrElse
       tbAddDisbursementWithholdingTax1 Is Nothing OrElse tbAddDisbursementNetRelease1 Is Nothing OrElse
       btnAddDisbursementDelete1 Is Nothing Then

            MessageBox.Show("Row 1 disbursement template controls are missing.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim nextIndex As Integer = GetNextDisbursementRowIndex(container)
        Dim vGap As Integer = 6

        'Find last row DVNo textbox as anchor for Y
        Dim lastDvNo As TextBox = TryCast(FindOne(container, $"tbAddDisbursementDVNo{nextIndex - 1}"), TextBox)
        Dim newY As Integer = If(lastDvNo IsNot Nothing, lastDvNo.Bottom + vGap, tbAddDisbursementDVNo1.Bottom + vGap)

        '--- Create controls (clone size/left from row1, new Top) ---
        Dim tbPayee As New TextBox() With {
        .Name = $"tbAddDisbursementPayee{nextIndex}",
        .Size = tbAddDisbursementPayee1.Size,
        .Location = New Point(tbAddDisbursementPayee1.Left, newY),
        .Font = _rowFont
    }

        Dim tbDVNo As New TextBox() With {
        .Name = $"tbAddDisbursementDVNo{nextIndex}",
        .Size = tbAddDisbursementDVNo1.Size,
        .Location = New Point(tbAddDisbursementDVNo1.Left, newY),
        .Font = _rowFont
    }

        Dim tbAmount As New TextBox() With {
        .Name = $"tbAddDisbursementAmount{nextIndex}",
        .Size = tbAddDisbursementAmount1.Size,
        .Location = New Point(tbAddDisbursementAmount1.Left, newY),
        .Font = _rowFont
    }

        Dim tbPct As New TextBox() With {
        .Name = $"tbAddDisbursementPercentage{nextIndex}",
        .Size = tbAddDisbursementPercentage1.Size,
        .Location = New Point(tbAddDisbursementPercentage1.Left, newY),
        .Font = _rowFont
    }

        Dim tbAvail As New TextBox() With {
        .Name = $"tbAddDisbursementAmountAvailable{nextIndex}",
        .Size = tbAddDisbursementAmountAvailable1.Size,
        .Location = New Point(tbAddDisbursementAmountAvailable1.Left, newY),
        .Font = _rowFont
    }

        Dim tbExec As New TextBox() With {
        .Name = $"tbAddDisbursementExecutionFee{nextIndex}",
        .Size = tbAddDisbursementExecutionFee1.Size,
        .Location = New Point(tbAddDisbursementExecutionFee1.Left, newY),
        .Font = _rowFont
    }

        Dim tbDep As New TextBox() With {
        .Name = $"tbAddDisbursementDepositFee{nextIndex}",
        .Size = tbAddDisbursementDepositFee1.Size,
        .Location = New Point(tbAddDisbursementDepositFee1.Left, newY),
        .Font = _rowFont
    }

        Dim tbTax As New TextBox() With {
        .Name = $"tbAddDisbursementWithholdingTax{nextIndex}",
        .Size = tbAddDisbursementWithholdingTax1.Size,
        .Location = New Point(tbAddDisbursementWithholdingTax1.Left, newY),
        .Font = _rowFont
    }

        Dim tbNet As New TextBox() With {
        .Name = $"tbAddDisbursementNetRelease{nextIndex}",
        .Size = tbAddDisbursementNetRelease1.Size,
        .Location = New Point(tbAddDisbursementNetRelease1.Left, newY),
        .[ReadOnly] = True,
        .Font = _rowFont
    }
        WireNumericCommaHandler(tbAmount)
        WireNumericCommaHandler(tbAvail)
        WireNumericCommaHandler(tbExec)
        WireNumericCommaHandler(tbDep)
        WireNumericCommaHandler(tbTax)
        WireNumericCommaHandler(tbNet)

        Dim btnDel As New Button() With {
        .Name = $"btnAddDisbursementDelete{nextIndex}",
        .Size = btnAddDisbursementDelete1.Size,
        .Location = New Point(btnAddDisbursementDelete1.Left, newY),
        .Text = If(String.IsNullOrWhiteSpace(btnAddDisbursementDelete1.Text), "Delete", btnAddDisbursementDelete1.Text),
        .Tag = nextIndex,
        .Font = _rowFont1,
        .ForeColor = Color.Red
    }
        AddHandler btnDel.Click, AddressOf DeleteDisbursementRow_Click

        '✅ NEW: withholding-tax checkbox (dynamic) aligned to row 1
        If cbAddDisbursementComputeWithholdingTax1 Is Nothing Then
            MessageBox.Show("cbAddDisbursementComputeWithholdingTax1 template checkbox is missing.", "Validation",
                MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim cbGap As Integer = 6

        'Horizontal: left of tax textbox
        Dim cbX As Integer = tbTax.Left - cbAddDisbursementComputeWithholdingTax1.Width - cbGap
        cbX += WHT_CB_X_ADJUST
        If cbX < 0 Then cbX = 0

        'Vertical: match row1 offset from baseline row top
        Dim vOff As Integer = GetWhtCheckboxRowTopOffset()
        Dim cbY As Integer = newY + vOff
        cbY += WHT_CB_Y_ADJUST
        If cbY < newY Then cbY = newY

        Dim cbWht As New CheckBox() With {
    .Name = $"cbAddDisbursementComputeWithholdingTax{nextIndex}",
    .Size = cbAddDisbursementComputeWithholdingTax1.Size,
    .Location = New Point(cbX, cbY),
    .Font = cbAddDisbursementComputeWithholdingTax1.Font,
    .Text = "",           'keep blank to avoid shifting
    .Checked = cbAddDisbursementComputeWithholdingTax1.Checked,
    .AutoSize = False
}
        AddHandler cbWht.CheckedChanged, AddressOf WithholdingTaxCheckChanged

        'Add to container
        container.Controls.Add(tbPayee)
        container.Controls.Add(tbDVNo)
        container.Controls.Add(tbAmount)
        container.Controls.Add(tbPct)
        container.Controls.Add(tbAvail)
        container.Controls.Add(tbExec)
        container.Controls.Add(tbDep)
        container.Controls.Add(tbTax)
        container.Controls.Add(tbNet)
        container.Controls.Add(btnDel)
        container.Controls.Add(cbWht)
        'Optional: enable scrolling if you use it
        UpdateDisbursementPanelScroll()
        WireDisbursementTotalHandlers()
        UpdateAddDisbursementTotals()
        WireDisbursementWithholdingTaxAutoHandlers()
    End Sub

    '=========================================================
    ' WITHHOLDING TAX AUTO MODE + ALIGNMENT
    '=========================================================

    'Manual tweak: (-) left/up, (+) right/down
    Private Const WHT_CB_X_ADJUST As Integer = 5
    Private Const WHT_CB_Y_ADJUST As Integer = 0

    Private Function FindCheckBoxInDisbRows(rowIndex As Integer, baseName As String) As CheckBox
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Return Nothing
        If rowIndex <= 0 Then Return Nothing
        If String.IsNullOrWhiteSpace(baseName) Then Return Nothing

        Return TryCast(pnlAddDisbursementRows.Controls.Find(baseName & rowIndex.ToString(), True).FirstOrDefault(), CheckBox)
    End Function

    Private Sub ComputeWithholdingTaxForRow(idx As Integer)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        If idx <= 0 Then Exit Sub

        Dim cb = FindCheckBoxInDisbRows(idx, "cbAddDisbursementComputeWithholdingTax")
        If cb Is Nothing Then Exit Sub

        Dim tbAvail = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)
        Dim tbExec = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{idx}"), TextBox)
        Dim tbDep = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{idx}"), TextBox)
        Dim tbTax = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)

        If tbAvail Is Nothing OrElse tbExec Is Nothing OrElse tbDep Is Nothing OrElse tbTax Is Nothing Then Exit Sub

        If Not cb.Checked Then
            tbTax.ReadOnly = False
            Exit Sub
        End If

        Dim avail As Decimal = ToDecimalSafe(tbAvail.Text)
        Dim execFee As Decimal = ToDecimalSafe(tbExec.Text)
        Dim depFee As Decimal = ToDecimalSafe(tbDep.Text)

        If avail < 0D Then avail = 0D
        If execFee < 0D Then execFee = 0D
        If depFee < 0D Then depFee = 0D

        Dim taxableBase As Decimal = avail - execFee - depFee
        If taxableBase < 0D Then taxableBase = 0D

        Dim tax As Decimal = Math.Round(taxableBase * WHT_RATE, 2, MidpointRounding.AwayFromZero)

        tbTax.ReadOnly = True
        SafeSetText(tbTax, tax.ToString("N2"))

        ComputeNetReleaseForRow(idx)
        UpdateAddDisbursementTotals()
    End Sub

    Private Sub WithholdingTaxCheckChanged(sender As Object, e As EventArgs)
        Dim cb = TryCast(sender, CheckBox)
        If cb Is Nothing OrElse String.IsNullOrWhiteSpace(cb.Name) Then Exit Sub

        Dim idx As Integer = ExtractTrailingIndex(cb.Name)
        If idx <= 0 Then Exit Sub

        ComputeWithholdingTaxForRow(idx)
    End Sub

    Private Sub AmountAvailableForWHT_TextChanged(sender As Object, e As EventArgs)
        Dim tb = TryCast(sender, TextBox)
        If tb Is Nothing OrElse String.IsNullOrWhiteSpace(tb.Name) Then Exit Sub

        Dim idx As Integer = ExtractTrailingIndex(tb.Name)
        If idx <= 0 Then Exit Sub

        Dim cb = FindCheckBoxInDisbRows(idx, "cbAddDisbursementComputeWithholdingTax")
        If cb IsNot Nothing AndAlso cb.Checked Then
            ComputeWithholdingTaxForRow(idx)
        End If
    End Sub

    Private Sub WireDisbursementWithholdingTaxAutoHandlers()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For Each c As Control In pnlAddDisbursementRows.Controls
            Dim cb As CheckBox = TryCast(c, CheckBox)
            If cb Is Nothing OrElse String.IsNullOrWhiteSpace(cb.Name) Then Continue For

            If cb.Name.StartsWith("cbAddDisbursementComputeWithholdingTax", StringComparison.OrdinalIgnoreCase) AndAlso
           Not cb.Name.Equals("cbAddDisbursementComputeWithholdingTaxCheckAll", StringComparison.OrdinalIgnoreCase) Then

                RemoveHandler cb.CheckedChanged, AddressOf DisbursementWhtRow_CheckedChanged
                AddHandler cb.CheckedChanged, AddressOf DisbursementWhtRow_CheckedChanged
            End If
        Next

        'also keep master correct after wiring
        SyncWhtMasterCheckboxFromRows()
    End Sub

    Private Sub DisbursementWhtRow_CheckedChanged(sender As Object, e As EventArgs)
        If _whtMasterGuard Then Exit Sub

        Dim cb = TryCast(sender, CheckBox)
        If cb Is Nothing OrElse String.IsNullOrWhiteSpace(cb.Name) Then Exit Sub

        Dim idx As Integer = ExtractTrailingIndex(cb.Name)
        If idx <= 0 Then Exit Sub

        Dim tbAvail = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)
        Dim tbTax = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)

        If tbTax Is Nothing Then Exit Sub

        If cb.Checked Then
            '✅ AUTO COMPUTE = 5% of Amount Available
            tbTax.ReadOnly = True

            Dim avail As Decimal = 0D
            If tbAvail IsNot Nothing Then avail = ToDecimalSafe(tbAvail.Text)
            If avail < 0D Then avail = 0D

            Dim wht As Decimal = Math.Round(avail * 0.05D, 2, MidpointRounding.AwayFromZero)
            SafeSetText(tbTax, wht.ToString("N2"))

        Else
            '✅ UNCHECK: remove auto value + allow manual input
            tbTax.ReadOnly = False
            tbTax.Clear()
        End If

        'Update net + totals
        ComputeNetReleaseForRow(idx)
        UpdateAddDisbursementTotals()

        'Sync master checkbox (auto-uncheck if any row unchecked)
        SyncWhtMasterCheckboxFromRows()
    End Sub

    Private Sub cbAddDisbursementComputeWithholdingTaxCheckAll_CheckedChanged(sender As Object, e As EventArgs) _
    Handles cbAddDisbursementComputeWithholdingTaxCheckAll.CheckedChanged

        'VALIDATION
        If cbAddDisbursementComputeWithholdingTaxCheckAll Is Nothing Then Exit Sub
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        If _whtMasterGuard Then Exit Sub

        Dim wantCheckAll As Boolean = cbAddDisbursementComputeWithholdingTaxCheckAll.Checked

        _whtMasterGuard = True
        Try
            If wantCheckAll Then
                '✅ Prompt ONLY when turning ON
                Dim ans = MessageBox.Show("Check withholding tax (5%) for ALL rows?", "Confirm",
                                      MessageBoxButtons.YesNo, MessageBoxIcon.Question)
                If ans <> DialogResult.Yes Then
                    cbAddDisbursementComputeWithholdingTaxCheckAll.Checked = False
                    Exit Sub
                End If

                SetAllWhtRowCheckboxes(True)

            Else
                '✅ Turning OFF: uncheck all (no need to prompt)
                SetAllWhtRowCheckboxes(False)
            End If
        Finally
            _whtMasterGuard = False
        End Try

        'After changes, recompute tax and totals for all rows
        Dim indices As List(Of Integer) = GetAllDisbursementRowIndices()
        For Each idx In indices
            'Trigger row logic manually (since programmatic check might not compute if guards exist)
            Dim cb = GetWhtRowCheckbox(idx)
            If cb IsNot Nothing Then
                'force compute/remove based on state
                DisbursementWhtRow_CheckedChanged(cb, EventArgs.Empty)
            End If
        Next

        'Final sync
        SyncWhtMasterCheckboxFromRows()
    End Sub

    Private Function GetNextDisbursementRowIndex(container As Control) As Integer
        'VALIDATION
        If container Is Nothing Then Return 2

        Dim maxIndex As Integer = 1

        For Each ctrl As Control In container.Controls
            If ctrl Is Nothing OrElse String.IsNullOrWhiteSpace(ctrl.Name) Then Continue For

            If ctrl.Name.StartsWith("tbAddDisbursementDVNo", StringComparison.OrdinalIgnoreCase) Then
                Dim suffix As String = ctrl.Name.Substring("tbAddDisbursementDVNo".Length)
                Dim n As Integer
                If Integer.TryParse(suffix, n) AndAlso n > maxIndex Then maxIndex = n
            End If
        Next

        Return maxIndex + 1
    End Function

    Private Function GetWhtCheckboxRowTopOffset() As Integer
        'VALIDATION
        If cbAddDisbursementComputeWithholdingTax1 Is Nothing Then Return 0
        If tbAddDisbursementDepositFee1 Is Nothing Then Return 0 'baseline row top (row1)

        'Offset of checkbox from the row baseline (row1)
        Return cbAddDisbursementComputeWithholdingTax1.Top - tbAddDisbursementDepositFee1.Top
    End Function

    Private Sub DeleteDisbursementRow_Click(sender As Object, e As EventArgs)
        Dim btn = TryCast(sender, Button)
        If btn Is Nothing OrElse btn.Tag Is Nothing Then Exit Sub

        Dim idx As Integer
        If Not Integer.TryParse(btn.Tag.ToString(), idx) Then Exit Sub

        Dim container As Control = pnlAddDisbursementRows
        If container Is Nothing Then Exit Sub

        'VALIDATION: prevent deleting row 1 (optional)
        If idx = 1 Then
            MessageBox.Show("Row 1 cannot be deleted.", "Not Allowed", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        RemoveIfExists(container, $"tbAddDisbursementPayee{idx}")
        RemoveIfExists(container, $"tbAddDisbursementDVNo{idx}")
        RemoveIfExists(container, $"dtpAddDisbursementDVDate{idx}")
        RemoveIfExists(container, $"tbAddDisbursementAmount{idx}")
        RemoveIfExists(container, $"tbAddDisbursementPercentage{idx}")
        RemoveIfExists(container, $"tbAddDisbursementAmountAvailable{idx}")
        RemoveIfExists(container, $"tbAddDisbursementExecutionFee{idx}")
        RemoveIfExists(container, $"tbAddDisbursementDepositFee{idx}")
        RemoveIfExists(container, $"tbAddDisbursementWithholdingTax{idx}")
        RemoveIfExists(container, $"tbAddDisbursementNetRelease{idx}")
        RemoveIfExists(container, $"btnAddDisbursementDelete{idx}")
        RemoveIfExists(container, $"cbAddDisbursementComputeWithholdingTax{idx}")
        ReflowDisbursementRows(container)
        UpdateDisbursementPanelScroll()

    End Sub

    Private Sub ReflowDisbursementRows(container As Control)
        'VALIDATION
        If container Is Nothing Then Exit Sub
        If tbAddDisbursementDVNo1 Is Nothing Then Exit Sub

        Dim idxSet As New HashSet(Of Integer)()

        For Each ctrl As Control In container.Controls
            If ctrl Is Nothing OrElse String.IsNullOrWhiteSpace(ctrl.Name) Then Continue For
            If ctrl.Name.StartsWith("tbAddDisbursementDVNo", StringComparison.OrdinalIgnoreCase) Then
                Dim suffix = ctrl.Name.Substring("tbAddDisbursementDVNo".Length)
                Dim n As Integer
                If Integer.TryParse(suffix, n) AndAlso n >= 2 Then idxSet.Add(n)
            End If
        Next

        Dim indices As New List(Of Integer)(idxSet)
        indices.Sort()

        Dim vGap As Integer = 6
        Dim currentY As Integer = tbAddDisbursementDVNo1.Bottom + vGap

        For Each idx In indices
            SetDisbursementRowY(container, idx, currentY)

            Dim dvNoCtrl As Control = FindOne(container, $"tbAddDisbursementDVNo{idx}")
            If dvNoCtrl IsNot Nothing Then currentY = dvNoCtrl.Bottom + vGap
        Next
    End Sub

    Private Sub SetDisbursementRowY(container As Control, idx As Integer, y As Integer)
        Dim c1 = FindOne(container, $"tbAddDisbursementPayee{idx}")
        Dim c2 = FindOne(container, $"tbAddDisbursementDVNo{idx}")
        Dim c3 = FindOne(container, $"dtpAddDisbursementDVDate{idx}")
        Dim c4 = FindOne(container, $"tbAddDisbursementAmount{idx}")
        Dim c5 = FindOne(container, $"tbAddDisbursementPercentage{idx}")
        Dim c6 = FindOne(container, $"tbAddDisbursementAmountAvailable{idx}")
        Dim c7 = FindOne(container, $"tbAddDisbursementExecutionFee{idx}")
        Dim c8 = FindOne(container, $"tbAddDisbursementDepositFee{idx}")
        Dim c9 = FindOne(container, $"tbAddDisbursementWithholdingTax{idx}")
        Dim c10 = FindOne(container, $"tbAddDisbursementNetRelease{idx}")
        Dim c11 = FindOne(container, $"btnAddDisbursementDelete{idx}")
        Dim cWht = FindOne(container, $"cbAddDisbursementComputeWithholdingTax{idx}")
        If cWht IsNot Nothing Then cWht.Top = y
        If c1 IsNot Nothing Then c1.Top = y
        If c2 IsNot Nothing Then c2.Top = y
        If c3 IsNot Nothing Then c3.Top = y
        If c4 IsNot Nothing Then c4.Top = y
        If c5 IsNot Nothing Then c5.Top = y
        If c6 IsNot Nothing Then c6.Top = y
        If c7 IsNot Nothing Then c7.Top = y
        If c8 IsNot Nothing Then c8.Top = y
        If c9 IsNot Nothing Then c9.Top = y
        If c10 IsNot Nothing Then c10.Top = y
        If c11 IsNot Nothing Then c11.Top = y
        '✅ keep WHT checkbox aligned beside tax + same row1 vertical offset
        Dim tbTax = FindOne(container, $"tbAddDisbursementWithholdingTax{idx}")
        Dim cbWht = FindOne(container, $"cbAddDisbursementComputeWithholdingTax{idx}")

        If cbWht IsNot Nothing AndAlso tbTax IsNot Nothing Then
            Dim cb As CheckBox = TryCast(cbWht, CheckBox)
            If cb IsNot Nothing Then
                Dim cbGap As Integer = 6
                Dim vOff As Integer = GetWhtCheckboxRowTopOffset()

                cb.Left = (tbTax.Left - cb.Width - cbGap) + WHT_CB_X_ADJUST
                cb.Top = (y + vOff) + WHT_CB_Y_ADJUST
                cb.BringToFront()
            Else
                cbWht.Top = y
            End If
        End If
        WireDisbursementPercentageHandlers()
        WireDisbursementWithholdingTaxAutoHandlers()
    End Sub
    '=========================================================
    ' ✅ WHT checkbox vertical alignment based on row 1 template
    '=========================================================
    Private Function GetWhtCheckboxVerticalOffsetFromRow1() As Integer
        'VALIDATION
        If cbAddDisbursementComputeWithholdingTax1 Is Nothing Then Return 0
        If tbAddDisbursementWithholdingTax1 Is Nothing Then Return 0

        Return cbAddDisbursementComputeWithholdingTax1.Top - tbAddDisbursementWithholdingTax1.Top
    End Function

    '=========================================================
    ' WHT master checkbox guard
    '=========================================================
    Private _whtMasterGuard As Boolean = False

    Private Function GetWhtRowCheckbox(idx As Integer) As CheckBox
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Return Nothing
        If idx <= 0 Then Return Nothing

        Return TryCast(FindOne(pnlAddDisbursementRows, $"cbAddDisbursementComputeWithholdingTax{idx}"), CheckBox)
    End Function

    Private Function GetAllDisbursementRowIndices() As List(Of Integer)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Return New List(Of Integer)()
        Return GetDisbursementRowIndices(pnlAddDisbursementRows)
    End Function

    Private Sub SetAllWhtRowCheckboxes(checked As Boolean)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        Dim indices As List(Of Integer) = GetAllDisbursementRowIndices()
        If indices Is Nothing OrElse indices.Count = 0 Then Exit Sub

        For Each idx In indices
            Dim cb = GetWhtRowCheckbox(idx)
            If cb Is Nothing Then Continue For
            cb.Checked = checked
        Next
    End Sub

    Private Function AreAllWhtRowCheckboxesChecked() As Boolean
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Return False

        Dim indices As List(Of Integer) = GetAllDisbursementRowIndices()
        If indices Is Nothing OrElse indices.Count = 0 Then Return False

        For Each idx In indices
            Dim cb = GetWhtRowCheckbox(idx)
            If cb Is Nothing Then Continue For 'ignore missing
            If Not cb.Checked Then Return False
        Next

        Return True
    End Function

    Private Sub SyncWhtMasterCheckboxFromRows()
        'VALIDATION
        If cbAddDisbursementComputeWithholdingTaxCheckAll Is Nothing Then Exit Sub
        If _whtMasterGuard Then Exit Sub

        _whtMasterGuard = True
        Try
            cbAddDisbursementComputeWithholdingTaxCheckAll.Checked = AreAllWhtRowCheckboxesChecked()
        Finally
            _whtMasterGuard = False
        End Try
    End Sub

    'Helper: find one control by name (searches children too) (VALIDATED)
    Private Function FindOne(container As Control, controlName As String) As Control
        If container Is Nothing OrElse String.IsNullOrWhiteSpace(controlName) Then Return Nothing
        Dim arr As Control() = container.Controls.Find(controlName, True)
        If arr Is Nothing OrElse arr.Length = 0 Then Return Nothing
        Return arr(0)
    End Function

    'Remove helper (VALIDATED)
    Private Sub RemoveIfExists(container As Control, controlName As String)
        If container Is Nothing OrElse String.IsNullOrWhiteSpace(controlName) Then Exit Sub
        Dim arr As Control() = container.Controls.Find(controlName, True)
        If arr IsNot Nothing AndAlso arr.Length > 0 Then
            container.Controls.Remove(arr(0))
            arr(0).Dispose()
        End If
    End Sub

    '=========================================================
    ' OPTIONAL: PANEL SCROLL for disbursement rows (VALIDATED)
    '=========================================================
    Private Sub ConfigureDisbursementPanelScroll()
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        pnlAddDisbursementRows.AutoScroll = True
    End Sub

    Private Sub UpdateDisbursementPanelScroll()
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        Dim bottom As Integer = 0
        For Each c As Control In pnlAddDisbursementRows.Controls
            If c Is Nothing Then Continue For
            bottom = Math.Max(bottom, c.Bottom)
        Next

        pnlAddDisbursementRows.AutoScrollMinSize = New Size(0, bottom + 20)
    End Sub

    Private Sub btnDisbursementAddDisbursement_Click(sender As Object, e As EventArgs) Handles btnDisbursementAddDisbursement.Click
        'VALIDATION: required UI
        If TabControl1 Is Nothing OrElse atpAddDisbursement Is Nothing Then
            MessageBox.Show("TabControl or Add Disbursement tab not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If lblAddDisbursementDocketNumber Is Nothing Then
            MessageBox.Show("lblAddDisbursementDocketNumber not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Missing database connection string.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '✅ Resolve recId from multiple sources (not only _activeRecId)
        Dim recId As Integer = 0
        Dim rerr As String = ""
        If Not ResolveActiveRecId(recId, rerr) Then
            MessageBox.Show(rerr, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '✅ Resolve docket from DB (reliable)
        Dim docketNumber As String = ""
        Dim derr As String = ""
        If Not GetDocketNumberByRecId(ms_connection2, recId, docketNumber, derr) Then
            MessageBox.Show(derr, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'Open tab + set label + load combo
        TabControl1.SelectedTab = atpAddDisbursement
        lblAddDisbursementDocketNumber.Text = docketNumber

        _activeRecId = recId
        LoadDisbursementPartiesToCombo(recId)
        WireDisbursementTotalHandlers()
        UpdateAddDisbursementTotals()
        WireDisbursementNetReleaseHandlers()
        WireDisbursementAmountHandlers()
        WireDisbursementFeeManualHandlers()
        LoadCmbAddDisbursementOPORNo(_activeRecId)
        ApplyRemainingAmountButtonRules()
        ApplyRemainingAmountLockdown()
        If cmbAddDisbursementComputeFromExcecutionFee IsNot Nothing AndAlso cmbAddDisbursementComputeFromExcecutionFee.SelectedIndex < 0 Then
            cmbAddDisbursementComputeFromExcecutionFee.SelectedIndex = 0
        End If
        If cmbAddDisbursementComputeFromDepositFee IsNot Nothing AndAlso cmbAddDisbursementComputeFromDepositFee.SelectedIndex < 0 Then
            cmbAddDisbursementComputeFromDepositFee.SelectedIndex = 0
        End If

        RecomputeSelectedFeeTotalsFromBasis()
    End Sub

    Private Sub OpenLedgerForRecord(recId As Integer)
        'VALIDATION
        If TabControl1 Is Nothing OrElse atpLedger Is Nothing Then
            MessageBox.Show("TabControl or Ledger tab not found.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Missing database connection string.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If recId <= 0 Then
            MessageBox.Show("Invalid recId.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Try
            _activeRecId = recId

            TabControl1.SelectedTab = atpLedger

            LoadCollectionHeader(recId)
            SetActiveCollectionContext(recId)
            UpdateDisbursementTotalCollectionFromDb(recId)
            LoadLedgerGrid(recId)

        Catch ex As Exception
            MessageBox.Show("Error opening Ledger view: " & ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnDisbursementViewLedger_Click(sender As Object, e As EventArgs) Handles btnDisbursementViewLedger.Click
        'VALIDATION
        Dim recId As Integer = _activeRecId

        'Fallback: get recId from the selected disbursement row if available
        If recId <= 0 AndAlso dgvDisbursement IsNot Nothing AndAlso dgvDisbursement.CurrentRow IsNot Nothing Then
            If dgvDisbursement.Columns.Contains("new_sl_records_pointer") Then
                Dim obj = dgvDisbursement.CurrentRow.Cells("new_sl_records_pointer").Value

                If obj IsNot Nothing AndAlso obj IsNot DBNull.Value Then
                    Integer.TryParse(obj.ToString(), recId)
                End If
            End If
        End If

        'Fallback: use your existing resolver
        If recId <= 0 Then
            Dim err As String = ""

            If Not ResolveActiveRecId(recId, err) Then
                MessageBox.Show(err, "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If
        End If

        If recId <= 0 Then
            MessageBox.Show("No valid record selected for Ledger.", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        OpenLedgerForRecord(recId)
    End Sub

    Public Sub LoadDisbursementPartiesToCombo(recId As Integer)
        'VALIDATION
        If recId <= 0 Then
            MessageBox.Show("Invalid rec_id.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Missing connection string.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If cmbAddDisbursementParty Is Nothing Then
            MessageBox.Show("cmbAddDisbursementParty not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
"SELECT 
    p.party_id,
    CONCAT(IFNULL(p.first_name,''), ' ', IFNULL(p.middle_name,''), ' ', IFNULL(p.last_name,'')) AS Payee,
    CONCAT(IFNULL(p.first_name,''), ' ', IFNULL(p.middle_name,''), ' ', IFNULL(p.last_name,''), ' (',
           IF(cp.case_party_type LIKE 'P%', 'Complainant', 'Respondent'), ')') AS Payeee
FROM test_main_nlrc_db.new_sl_records rec
JOIN ects.cases c ON c.case_id = rec.case_id
JOIN ects.case_parties cp ON cp.case_id = c.case_id
JOIN ects.parties p ON p.party_id = cp.party_id
WHERE rec.pointer = @rec_id
  AND cp.case_party_type LIKE 'P%';"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@rec_id", recId)
                    Using da As New MySqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            _dtDisbParties = dt

            'Reset selection state for new load
            _selectedDisbPartyIds.Clear()
            _selectedDisbPartyTexts.Clear()

            EnsureSummaryRow()
            BindDisbursementPartyCombo()

            'Always show summary row by default
            cmbAddDisbursementParty.SelectedValue = SUMMARY_ID

        Catch ex As Exception
            MessageBox.Show("Error loading parties: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BindDisbursementPartyCombo()
        'VALIDATION
        If cmbAddDisbursementParty Is Nothing OrElse _dtDisbParties Is Nothing Then Exit Sub
        If Not _dtDisbParties.Columns.Contains("party_id") OrElse Not _dtDisbParties.Columns.Contains("Payeee") Then
            MessageBox.Show("Party dataset missing required columns.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        _isBindingDisbParty = True
        Try
            Dim bs As New BindingSource()
            bs.DataSource = _dtDisbParties

            cmbAddDisbursementParty.DataSource = Nothing
            cmbAddDisbursementParty.DisplayMember = "Payeee"
            cmbAddDisbursementParty.ValueMember = "party_id"
            cmbAddDisbursementParty.DropDownStyle = ComboBoxStyle.DropDownList ' ✅ as requested
            cmbAddDisbursementParty.DataSource = bs
        Finally
            _isBindingDisbParty = False
        End Try
    End Sub

    Private _reopenDisbPartyDropdown As Boolean = False

    Private Sub cmbAddDisbursementParty_SelectionChangeCommitted(sender As Object, e As EventArgs) Handles cmbAddDisbursementParty.SelectionChangeCommitted
        If _isBindingDisbParty Then Exit Sub

        'VALIDATION
        If cmbAddDisbursementParty Is Nothing OrElse _dtDisbParties Is Nothing Then Exit Sub
        If cmbAddDisbursementParty.SelectedValue Is Nothing Then Exit Sub

        Dim partyId As Integer
        If Not Integer.TryParse(cmbAddDisbursementParty.SelectedValue.ToString(), partyId) Then Exit Sub

        'If user clicks the summary row, do nothing (but keep dropdown open if you want)
        If partyId = SUMMARY_ID Then
            cmbAddDisbursementParty.SelectedValue = SUMMARY_ID
            _reopenDisbPartyDropdown = True
            Exit Sub
        End If

        'Prevent duplicates
        If _selectedDisbPartyIds.Contains(partyId) Then
            cmbAddDisbursementParty.SelectedValue = SUMMARY_ID
            _reopenDisbPartyDropdown = True
            Exit Sub
        End If

        Dim displayText As String = cmbAddDisbursementParty.Text
        If String.IsNullOrWhiteSpace(displayText) Then displayText = "Selected"

        _selectedDisbPartyIds.Add(partyId)
        _selectedDisbPartyTexts.Add(displayText)

        'Remove selected row from the DataTable so it disappears from dropdown
        RemovePartyRowFromSource(partyId)

        'Update summary text and force selection back to summary
        UpdateSummaryRowText()
        RefreshComboBinding()
        cmbAddDisbursementParty.SelectedValue = SUMMARY_ID

        '✅ request dropdown re-open
        _reopenDisbPartyDropdown = True
    End Sub

    Private Sub cmbAddDisbursementParty_DropDownClosed(sender As Object, e As EventArgs) Handles cmbAddDisbursementParty.DropDownClosed
        'VALIDATION
        If cmbAddDisbursementParty Is Nothing Then Exit Sub

        If _reopenDisbPartyDropdown Then
            _reopenDisbPartyDropdown = False

            'Only reopen if there are still selectable rows (more than just SUMMARY)
            If cmbAddDisbursementParty.Items IsNot Nothing AndAlso cmbAddDisbursementParty.Items.Count > 1 Then
                cmbAddDisbursementParty.DroppedDown = True
                cmbAddDisbursementParty.Focus()
            End If
        End If
    End Sub

    Private Sub EnsureSummaryRow()
        'VALIDATION
        If _dtDisbParties Is Nothing Then Exit Sub
        If Not _dtDisbParties.Columns.Contains("party_id") OrElse Not _dtDisbParties.Columns.Contains("Payeee") Then Exit Sub

        'Check if summary exists
        For Each r As DataRow In _dtDisbParties.Rows
            Dim id As Integer
            If r("party_id") IsNot DBNull.Value AndAlso Integer.TryParse(r("party_id").ToString(), id) AndAlso id = SUMMARY_ID Then
                'already exists
                r("Payeee") = "Select parties..."
                Exit Sub
            End If
        Next

        'Insert at top
        Dim row As DataRow = _dtDisbParties.NewRow()
        row("party_id") = SUMMARY_ID
        If _dtDisbParties.Columns.Contains("Payee") Then row("Payee") = ""
        row("Payeee") = "Select parties..."
        _dtDisbParties.Rows.InsertAt(row, 0)
    End Sub

    Private Sub UpdateSummaryRowText()
        'VALIDATION
        If _dtDisbParties Is Nothing Then Exit Sub

        Dim summaryText As String
        If _selectedDisbPartyTexts Is Nothing OrElse _selectedDisbPartyTexts.Count = 0 Then
            summaryText = "Select parties..."
        Else
            'Show joined text; you can shorten if too long
            summaryText = String.Join("; ", _selectedDisbPartyTexts)
            If summaryText.Length > 120 Then summaryText = summaryText.Substring(0, 120) & "..."
        End If

        For Each r As DataRow In _dtDisbParties.Rows
            Dim id As Integer
            If r("party_id") IsNot DBNull.Value AndAlso Integer.TryParse(r("party_id").ToString(), id) AndAlso id = SUMMARY_ID Then
                r("Payeee") = summaryText
                Exit For
            End If
        Next
    End Sub

    Private Sub RemovePartyRowFromSource(partyId As Integer)
        'VALIDATION
        If _dtDisbParties Is Nothing OrElse partyId <= 0 Then Exit Sub
        If Not _dtDisbParties.Columns.Contains("party_id") Then Exit Sub

        For i As Integer = _dtDisbParties.Rows.Count - 1 To 0 Step -1
            Dim id As Integer
            Dim obj = _dtDisbParties.Rows(i)("party_id")
            If obj IsNot Nothing AndAlso obj IsNot DBNull.Value AndAlso Integer.TryParse(obj.ToString(), id) Then
                If id = partyId Then
                    _dtDisbParties.Rows.RemoveAt(i)
                    Exit For
                End If
            End If
        Next
    End Sub

    Private Sub RefreshComboBinding()
        'VALIDATION
        If cmbAddDisbursementParty Is Nothing Then Exit Sub

        'Forces UI refresh when DataTable changes
        Dim cm As CurrencyManager = TryCast(Me.BindingContext(cmbAddDisbursementParty.DataSource), CurrencyManager)
        If cm IsNot Nothing Then cm.Refresh()
    End Sub

    Private Sub RemovePartyRowFromDisbSource(partyId As Integer)
        'VALIDATION
        If partyId <= 0 Then Exit Sub
        If _dtDisbParties Is Nothing Then Exit Sub
        If Not _dtDisbParties.Columns.Contains("party_id") Then Exit Sub

        For i As Integer = _dtDisbParties.Rows.Count - 1 To 0 Step -1
            Dim obj = _dtDisbParties.Rows(i)("party_id")
            Dim id As Integer
            If obj IsNot Nothing AndAlso obj IsNot DBNull.Value AndAlso Integer.TryParse(obj.ToString(), id) Then
                If id = partyId Then
                    _dtDisbParties.Rows.RemoveAt(i)
                    Exit For
                End If
            End If
        Next
    End Sub

    Private Sub UpdateDisbursementPartyComboText()
        'VALIDATION
        If cmbAddDisbursementParty Is Nothing Then Exit Sub
        If _selectedDisbPartyTexts Is Nothing Then Exit Sub

        If _selectedDisbPartyTexts.Count = 0 Then
            cmbAddDisbursementParty.Text = "Select"
        Else
            cmbAddDisbursementParty.Text = String.Join("; ", _selectedDisbPartyTexts)
        End If
    End Sub

    Public Function GetSelectedDisbursementPartyIds() As List(Of Integer)
        Return _selectedDisbPartyIds.ToList() ' if you don't have LINQ, I can rewrite this too
    End Function

    Private Sub btnAddDisbursementPartyClear_Click(sender As Object, e As EventArgs) Handles btnAddDisbursementPartyClear.Click
        'VALIDATION
        If _activeRecId <= 0 Then
            MessageBox.Show("No active record.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        LoadDisbursementPartiesToCombo(_activeRecId)
    End Sub

    Private Sub btnAddDisbursementAddParty_Click(sender As Object, e As EventArgs) Handles btnAddDisbursementAddParty.Click
        FillDisbursementPayeesFromSelectedParties()
        WireDisbursementNetReleaseHandlers()
        WireDisbursementAmountHandlers()
    End Sub

    Private Sub btnAddDisbursementAddAllParty_Click(sender As Object, e As EventArgs) Handles btnAddDisbursementAddAllParty.Click
        'VALIDATION: active record
        If _activeRecId <= 0 Then
            MessageBox.Show("No active record selected (recId). Please open a record first.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'VALIDATION: required controls
        If cmbAddDisbursementParty Is Nothing Then
            MessageBox.Show("cmbAddDisbursementParty not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If pnlAddDisbursementRows Is Nothing Then
            MessageBox.Show("pnlAddDisbursementRows not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If _dtDisbParties Is Nothing Then
            MessageBox.Show("Party list source not loaded.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If btnAddDisbursementAddTransaction Is Nothing Then
            MessageBox.Show("btnAddDisbursementAddTransaction not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'Collect all party rows excluding SUMMARY_ID
        Dim partyRows As New List(Of DataRow)()
        For Each r As DataRow In _dtDisbParties.Rows
            If r Is Nothing Then Continue For

            Dim pid As Integer = 0
            If _dtDisbParties.Columns.Contains("party_id") Then
                Integer.TryParse(r("party_id").ToString(), pid)
            ElseIf _dtDisbParties.Columns.Contains("Pointer") Then
                Integer.TryParse(r("Pointer").ToString(), pid)
            End If

            If pid <= 0 OrElse pid = SUMMARY_ID Then Continue For
            partyRows.Add(r)
        Next

        If partyRows.Count = 0 Then
            MessageBox.Show("No parties available to add.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        'Confirmation
        Dim confirm = MessageBox.Show($"Add ALL parties ({partyRows.Count}) and create matching rows?",
                                  "Confirm Add All",
                                  MessageBoxButtons.YesNo,
                                  MessageBoxIcon.Question)
        If confirm <> DialogResult.Yes Then Exit Sub

        '=========================================================
        ' Add to selected lists + remove from source table
        '=========================================================
        Dim addedPartyTexts As New List(Of String)()
        Dim addedCount As Integer = 0

        _isBindingDisbParty = True
        Try
            For Each r As DataRow In partyRows
                Dim pid As Integer = 0

                If _dtDisbParties.Columns.Contains("party_id") Then
                    Integer.TryParse(r("party_id").ToString(), pid)
                ElseIf _dtDisbParties.Columns.Contains("Pointer") Then
                    Integer.TryParse(r("Pointer").ToString(), pid)
                End If

                If pid <= 0 OrElse pid = SUMMARY_ID Then Continue For

                'Prevent duplicates
                If _selectedDisbPartyIds.Contains(pid) Then Continue For

                Dim text As String = ""
                If _dtDisbParties.Columns.Contains("Payeee") Then
                    text = If(r("Payeee"), "").ToString().Trim()
                ElseIf _dtDisbParties.Columns.Contains("Payee") Then
                    text = If(r("Payee"), "").ToString().Trim()
                Else
                    text = "Selected"
                End If

                If String.IsNullOrWhiteSpace(text) Then text = "Selected"

                _selectedDisbPartyIds.Add(pid)
                _selectedDisbPartyTexts.Add(text)
                addedPartyTexts.Add(text)
                addedCount += 1

                RemovePartyRowFromSource(pid)
            Next

            UpdateSummaryRowText()
            RefreshComboBinding()
            cmbAddDisbursementParty.SelectedValue = SUMMARY_ID
        Finally
            _isBindingDisbParty = False
        End Try

        If addedCount = 0 Then
            MessageBox.Show("No new parties were added (maybe already selected).", "Info",
                        MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        '=========================================================
        ' ✅ Fill existing rows first, only add if not enough
        '=========================================================
        Dim payees As New List(Of String)()
        For Each t In addedPartyTexts
            Dim p As String = StripRoleSuffix(t)
            p = If(p, "").Trim()
            If p <> "" Then payees.Add(p)
        Next

        If payees.Count = 0 Then
            MessageBox.Show("No valid parties to add.", "Validation",
                MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '✅ Use existing rows first (OVERWRITE payee rows 1..N), add only if needed
        FillPayees_UseExistingRowsFirst(payees)

        '✅ DV NO prefix across all rows
        ApplyDvNoPrefixToAllRows()

        '✅ Wire + recompute
        WireDisbursementAmountHandlers()
        WireDisbursementNetReleaseHandlers()
        WireDisbursementTotalHandlers()
        WireDisbursementFeeManualHandlers()

        For Each idx In GetDisbursementRowIndices(pnlAddDisbursementRows)
            ComputeNetReleaseForRow(idx)
        Next

        UpdateAddDisbursementTotals()

        For Each idx In GetDisbursementRowIndices(pnlAddDisbursementRows)
            ComputeNetReleaseForRow(idx)
        Next

        UpdateAddDisbursementTotals()
    End Sub
    Private Function FindTextBoxInDisbRows(rowIndex As Integer, baseName As String) As TextBox
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Return Nothing
        If rowIndex <= 0 Then Return Nothing
        If String.IsNullOrWhiteSpace(baseName) Then Return Nothing

        Return TryCast(pnlAddDisbursementRows.Controls.Find(baseName & rowIndex.ToString(), True).FirstOrDefault(), TextBox)
    End Function

    Private Sub SafeSetText(tb As TextBox, newText As String)
        'VALIDATION
        If tb Is Nothing Then Exit Sub

        '✅ If user is currently editing this textbox, do not overwrite
        If tb.Focused Then Exit Sub

        If tb.Text <> newText Then tb.Text = newText
    End Sub

    '=========================================================
    ' Fill a disbursement row with default values + payee
    ' idx = 1..N (VALIDATED)
    '=========================================================
    Private Function SetDisbursementRowDefaults(idx As Integer, payeeName As String) As Boolean
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Return False
        If idx <= 0 Then Return False

        Dim tbPayee = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPayee{idx}"), TextBox)
        Dim tbDvNo = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDVNo{idx}"), TextBox)

        Dim tbAmt = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{idx}"), TextBox)
        Dim tbPct = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPercentage{idx}"), TextBox)
        Dim tbAvail = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)

        Dim tbExec = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{idx}"), TextBox)
        Dim tbDep = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{idx}"), TextBox)
        Dim tbTax = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)
        Dim tbNet = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementNetRelease{idx}"), TextBox)

        'Row 1 MUST exist; for dynamic rows we do best-effort
        If idx = 1 Then
            If tbPayee Is Nothing OrElse tbDvNo Is Nothing OrElse tbAmt Is Nothing OrElse tbPct Is Nothing OrElse
           tbAvail Is Nothing OrElse tbExec Is Nothing OrElse tbDep Is Nothing OrElse tbTax Is Nothing OrElse tbNet Is Nothing Then
                Return False
            End If
        End If

        If tbPayee IsNot Nothing Then tbPayee.Text = If(payeeName, "").Trim()

        'Set DVNo prefix now (will also be corrected by ApplyDvNoPrefixToAllRows)
        If tbDvNo IsNot Nothing AndAlso dtpAddDisbursementDVDate IsNot Nothing Then
            tbDvNo.Text = dtpAddDisbursementDVDate.Value.Date.ToString("yyyy-MM-")
            tbDvNo.SelectionStart = tbDvNo.TextLength
        End If

        'Defaults for numeric fields (so they are "filled")
        If tbAmt IsNot Nothing Then tbAmt.Clear() ' leave amount empty for user input
        If tbPct IsNot Nothing Then tbPct.Clear() ' leave percentage empty for user input
        If tbAvail IsNot Nothing Then tbAvail.Clear() ' leave available amount empty for user input
        If tbExec IsNot Nothing Then tbExec.Clear() ' leave execution fee empty for user input
        If tbDep IsNot Nothing Then tbDep.Clear() ' leave deposit fee empty for user input
        If tbTax IsNot Nothing Then tbTax.Clear() ' leave tax empty for user input
        If tbNet IsNot Nothing Then tbNet.Clear() ' leave net release empty for user input
        '✅ If this row uses auto WHT, compute it right away
        ComputeWithholdingTaxForRow(idx)
        Return True

    End Function

    '=========================================================
    ' DISBURSEMENT: Fill existing rows first, then add if needed
    '=========================================================
    Private Function GetBlankPayeeRowIndices(container As Control) As List(Of Integer)
        'VALIDATION
        Dim result As New List(Of Integer)()
        If container Is Nothing Then Return result

        Dim indices As List(Of Integer) = GetDisbursementRowIndices(container)
        For Each idx In indices
            Dim tbPayee = TryCast(FindOne(container, $"tbAddDisbursementPayee{idx}"), TextBox)
            If tbPayee Is Nothing Then Continue For

            If String.IsNullOrWhiteSpace(tbPayee.Text) Then
                result.Add(idx)
            End If
        Next

        result.Sort()
        Return result
    End Function
    Private _isBindingOPOR As Boolean = False
    Private Sub LoadCmbAddDisbursementOPORNo(ByVal recId As Integer)
        'VALIDATION
        If recId <= 0 Then
            MessageBox.Show("Invalid recId. Please open/select a record first.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If cmbAddDisbursementOPORNo Is Nothing Then
            MessageBox.Show("cmbAddDisbursementOPORNo control not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Database connection string is not set.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
"SELECT
    r.pointer AS receipt_id,
    r.type_of_receipt,
    r.reference_no,
    CASE
        WHEN UPPER(r.type_of_receipt) = 'OFFICIAL RECEIPT' THEN CONCAT('OR#', r.reference_no)
        WHEN UPPER(r.type_of_receipt) = 'ORDER OF PAYMENT' THEN CONCAT('OP#', r.reference_no)
        WHEN UPPER(r.type_of_receipt) = 'DISBURSEMENT' THEN CONCAT('DV#', r.reference_no)
        WHEN UPPER(r.type_of_receipt) = 'JEV' THEN CONCAT('JEV#', r.reference_no)
        ELSE r.reference_no
    END AS receipt_display
 FROM test_main_nlrc_db.new_sl_receipt r
 WHERE r.sl_records_pointer = @rec_id
 ORDER BY r.reference_no;"

        Try
            _isBindingOPOR = True
            cmbAddDisbursementOPORNo.BeginUpdate()

            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.Add("@rec_id", MySqlDbType.Int32).Value = recId

                    Dim dt As New DataTable()
                    Using da As New MySqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using

                    _dtOPOR = dt
                    BuildOPORMultiSelectPopup()
                    UpdateOPORComboDisplayText()
                    'reset multi-select state every time you load
                    If _selectedOPORReceiptIds IsNot Nothing Then _selectedOPORReceiptIds.Clear()
                    If _selectedOPORTexts IsNot Nothing Then _selectedOPORTexts.Clear()
                    _lastSelectedOPORReceiptId = 0

                    EnsureOPORSummaryRow()
                    BindOPORCombo()

                    cmbAddDisbursementOPORNo.SelectedValue = OPOR_SUMMARY_ID
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Failed to load OP/OR numbers." & Environment.NewLine & ex.Message,
                        "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            cmbAddDisbursementOPORNo.EndUpdate()
            _isBindingOPOR = False
        End Try
    End Sub

    '=== OP/OR Multi-select popup (form-level) ===
    Private _oporDrop As ToolStripDropDown = Nothing
    Private _oporChecked As CheckedListBox = Nothing
    Private _oporPopupGuard As Boolean = False

    Private Sub BuildOPORMultiSelectPopup()
        'VALIDATION
        If cmbAddDisbursementOPORNo Is Nothing Then Exit Sub
        If _dtOPOR Is Nothing OrElse _dtOPOR.Rows.Count = 0 Then Exit Sub
        If Not _dtOPOR.Columns.Contains("receipt_id") OrElse Not _dtOPOR.Columns.Contains("reference_no") Then Exit Sub

        'Dispose previous popup
        Try
            If _oporDrop IsNot Nothing Then
                RemoveHandler _oporDrop.Closed, AddressOf OPORDrop_Closed
                _oporDrop.Close()
                _oporDrop.Dispose()
            End If
        Catch
        End Try
        _oporDrop = Nothing

        Try
            If _oporChecked IsNot Nothing Then
                RemoveHandler _oporChecked.ItemCheck, AddressOf OPORChecked_ItemCheck
                _oporChecked.Dispose()
            End If
        Catch
        End Try
        _oporChecked = Nothing

        _oporChecked = New CheckedListBox() With {
        .BorderStyle = BorderStyle.None,
        .CheckOnClick = True,
        .IntegralHeight = True
    }

        'Populate items
        _oporChecked.Items.Clear()
        For Each r As DataRow In _dtOPOR.Rows
            If r Is Nothing Then Continue For

            Dim id As Integer = 0
            Integer.TryParse(If(r("receipt_id"), "0").ToString(), id)
            If id <= 0 Then Continue For

            Dim refNo As String = If(r("reference_no"), "").ToString().Trim()

            Dim receiptType As String = ""
            If _dtOPOR.Columns.Contains("type_of_receipt") Then
                receiptType = If(r("type_of_receipt"), "").ToString().Trim()
            End If

            Dim displayText As String = ""
            If _dtOPOR.Columns.Contains("receipt_display") Then
                displayText = If(r("receipt_display"), "").ToString().Trim()
            End If

            If displayText = "" Then
                displayText = FormatReceiptDisplayText(receiptType, refNo)
            End If

            _oporChecked.Items.Add(New OPORItem(id, displayText), _selectedOPORReceiptIds.Contains(id))
        Next

        AddHandler _oporChecked.ItemCheck, AddressOf OPORChecked_ItemCheck

        Dim host As New ToolStripControlHost(_oporChecked) With {
        .Margin = Padding.Empty,
        .Padding = Padding.Empty,
        .AutoSize = False
    }
        host.Size = New Size(Math.Max(cmbAddDisbursementOPORNo.Width, 260), 220)

        _oporDrop = New ToolStripDropDown() With {
        .Padding = Padding.Empty,
        .AutoClose = True
    }

        _oporDrop.Items.Add(host)
        AddHandler _oporDrop.Closed, AddressOf OPORDrop_Closed
    End Sub

    Private Sub OPORDrop_Closed(sender As Object, e As ToolStripDropDownClosedEventArgs)
        _oporPopupGuard = False
    End Sub

    'Helper item class (inside Homev2)
    Private Class OPORItem
        Public ReadOnly ReceiptId As Integer
        Public ReadOnly TextValue As String

        Public Sub New(id As Integer, txt As String)
            ReceiptId = id
            TextValue = If(txt, "").Trim()
        End Sub

        Public Overrides Function ToString() As String
            Return TextValue
        End Function
    End Class

    Private Sub cmbAddDisbursementOPORNo_DropDown(sender As Object, e As EventArgs) _
    Handles cmbAddDisbursementOPORNo.DropDown

        '✅ backup kill-switch (some PCs still try to open it)
        cmbAddDisbursementOPORNo.DroppedDown = False
    End Sub

    Private Sub cmbAddDisbursementOPORNo_MouseDown(sender As Object, e As MouseEventArgs) _
    Handles cmbAddDisbursementOPORNo.MouseDown

        'VALIDATION
        If cmbAddDisbursementOPORNo Is Nothing Then Exit Sub
        If _dtOPOR Is Nothing OrElse _dtOPOR.Rows.Count = 0 Then Exit Sub
        If _oporPopupGuard Then Exit Sub

        'Build popup if needed
        If _oporDrop Is Nothing OrElse _oporChecked Is Nothing Then
            BuildOPORMultiSelectPopup()
        End If
        If _oporDrop Is Nothing OrElse _oporChecked Is Nothing Then Exit Sub

        _oporPopupGuard = True
        Try
            '✅ prevent native dropdown from appearing
            cmbAddDisbursementOPORNo.DroppedDown = False

            '✅ show our popup under the combo
            Dim p As Point = cmbAddDisbursementOPORNo.PointToScreen(New Point(0, cmbAddDisbursementOPORNo.Height))
            _oporDrop.Show(p)
        Finally
            _oporPopupGuard = False
        End Try
    End Sub

    Private Sub OPORChecked_ItemCheck(sender As Object, e As ItemCheckEventArgs)
        'VALIDATION
        If _oporChecked Is Nothing Then Exit Sub
        If e Is Nothing Then Exit Sub

        'ItemCheck fires BEFORE the check state changes -> delay update
        Me.BeginInvoke(New Action(Sub()
                                      RefreshOPORSelectionFromChecklist()
                                  End Sub))
    End Sub

    Private Sub RefreshOPORSelectionFromChecklist()
        'VALIDATION
        If _oporChecked Is Nothing Then Exit Sub

        _selectedOPORReceiptIds.Clear()
        _selectedOPORTexts.Clear()

        For Each obj In _oporChecked.CheckedItems
            Dim it As OPORItem = TryCast(obj, OPORItem)
            If it Is Nothing Then Continue For
            If it.ReceiptId <= 0 Then Continue For

            _selectedOPORReceiptIds.Add(it.ReceiptId)
            _selectedOPORTexts.Add(it.TextValue)
            _lastSelectedOPORReceiptId = it.ReceiptId
        Next

        UpdateOPORComboDisplayText()

        If _activeRecId > 0 Then
            UpdateAddDisbursementTotalCollection_BySelectedReferenceNos(_activeRecId)
            UpdateAddDisbursementRemainingAmount_BySelectedReferenceNos(_activeRecId)
        End If
    End Sub

    Private Sub UpdateOPORComboDisplayText()
        'VALIDATION
        If cmbAddDisbursementOPORNo Is Nothing Then Exit Sub

        Dim txt As String
        If _selectedOPORTexts Is Nothing OrElse _selectedOPORTexts.Count = 0 Then
            txt = "Select OP/OR..."
        Else
            txt = String.Join("; ", _selectedOPORTexts)
            If txt.Length > 80 Then txt = txt.Substring(0, 80) & "..."
        End If

        'Show selected list in the ComboBox display
        cmbAddDisbursementOPORNo.Text = txt
    End Sub


    Private Sub BindOPORCombo()
        'VALIDATION
        If cmbAddDisbursementOPORNo Is Nothing OrElse _dtOPOR Is Nothing Then Exit Sub
        If Not _dtOPOR.Columns.Contains("receipt_id") OrElse Not _dtOPOR.Columns.Contains("receipt_display") Then
            MessageBox.Show("OP/OR dataset missing required columns (receipt_id/receipt_display).", "Validation",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        _isBindingOPOR = True
        Try
            Dim bs As New BindingSource()
            bs.DataSource = _dtOPOR

            cmbAddDisbursementOPORNo.DataSource = Nothing
            cmbAddDisbursementOPORNo.DisplayMember = "receipt_display"
            cmbAddDisbursementOPORNo.ValueMember = "receipt_id"
            cmbAddDisbursementOPORNo.DropDownStyle = ComboBoxStyle.DropDownList
            cmbAddDisbursementOPORNo.DataSource = bs
        Finally
            _isBindingOPOR = False
        End Try
    End Sub

    Private Sub EnsureOPORSummaryRow()
        'VALIDATION
        If _dtOPOR Is Nothing Then Exit Sub
        If Not _dtOPOR.Columns.Contains("receipt_id") Then Exit Sub
        If Not _dtOPOR.Columns.Contains("reference_no") Then Exit Sub
        If Not _dtOPOR.Columns.Contains("receipt_display") Then Exit Sub

        'Already exists?
        For Each r As DataRow In _dtOPOR.Rows
            Dim id As Integer
            If r("receipt_id") IsNot DBNull.Value AndAlso Integer.TryParse(r("receipt_id").ToString(), id) AndAlso id = OPOR_SUMMARY_ID Then
                r("reference_no") = "Select OP/OR..."
                r("receipt_display") = "Select OP/OR..."
                Exit Sub
            End If
        Next

        Dim row As DataRow = _dtOPOR.NewRow()
        row("receipt_id") = OPOR_SUMMARY_ID
        row("reference_no") = "Select OP/OR..."
        row("receipt_display") = "Select OP/OR..."
        _dtOPOR.Rows.InsertAt(row, 0)
    End Sub

    Private Sub UpdateOPORSummaryRowText()
        'VALIDATION
        If _dtOPOR Is Nothing Then Exit Sub

        Dim summary As String
        If _selectedOPORTexts Is Nothing OrElse _selectedOPORTexts.Count = 0 Then
            summary = "Select OP/OR..."
        Else
            summary = String.Join("; ", _selectedOPORTexts)
            If summary.Length > 120 Then summary = summary.Substring(0, 120) & "..."
        End If

        For Each r As DataRow In _dtOPOR.Rows
            Dim id As Integer
            If r("receipt_id") IsNot DBNull.Value AndAlso Integer.TryParse(r("receipt_id").ToString(), id) AndAlso id = OPOR_SUMMARY_ID Then
                If _dtOPOR.Columns.Contains("reference_no") Then r("reference_no") = summary
                If _dtOPOR.Columns.Contains("receipt_display") Then r("receipt_display") = summary
                Exit For
            End If
        Next
    End Sub

    Private Sub RemoveOPORRowFromSource(receiptId As Integer)
        'VALIDATION
        If _dtOPOR Is Nothing OrElse receiptId <= 0 Then Exit Sub
        If Not _dtOPOR.Columns.Contains("receipt_id") Then Exit Sub

        For i As Integer = _dtOPOR.Rows.Count - 1 To 0 Step -1
            Dim id As Integer
            Dim obj = _dtOPOR.Rows(i)("receipt_id")
            If obj IsNot Nothing AndAlso obj IsNot DBNull.Value AndAlso Integer.TryParse(obj.ToString(), id) Then
                If id = receiptId Then
                    _dtOPOR.Rows.RemoveAt(i)
                    Exit For
                End If
            End If
        Next
    End Sub

    '=========================================================
    ' ✅ Remaining Amount (lblAddDisbursementRemainingAmount)
    ' - Format: "Remaining Amount : 0.00" (same style as Total Collection)
    ' - Uses your query: SUM(collection) - SUM(disbursement amount_available)
    ' - Works for multiple receipt pointers (IN (...))
    '=========================================================

    Private Sub RefreshOPORComboBinding()
        'VALIDATION
        If cmbAddDisbursementOPORNo Is Nothing Then Exit Sub
        Dim cm As CurrencyManager = TryCast(Me.BindingContext(cmbAddDisbursementOPORNo.DataSource), CurrencyManager)
        If cm IsNot Nothing Then cm.Refresh()
    End Sub

    Private Sub EnsureDisbursementRowsExist(targetRowCount As Integer)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        If targetRowCount <= 0 Then Exit Sub

        Dim currentMax As Integer = GetCurrentDisbursementRowCount()
        If currentMax <= 0 Then currentMax = 1

        While currentMax < targetRowCount
            AddDisbursementTransactionRow()
            currentMax = GetCurrentDisbursementRowCount()

            'Safety
            If currentMax > 200 Then Exit While
        End While

        'Re-wire handlers because we added controls
        WireDisbursementAmountHandlers()
        WireDisbursementNetReleaseHandlers()
        WireDisbursementTotalHandlers()
        WireDisbursementFeeManualHandlers()
        '✅ ensure all dynamic % boxes work
        WireDisbursementPercentageHandlers()
        WireDisbursementWithholdingTaxAutoHandlers()
    End Sub

    Private Sub cmbAddDisbursementOPORNo_SelectionChangeCommitted(sender As Object, e As EventArgs) _
    Handles cmbAddDisbursementOPORNo.SelectionChangeCommitted

        If _isBindingOPOR Then Exit Sub
        Dim id As Integer = 0
        If cmbAddDisbursementOPORNo.SelectedValue IsNot Nothing Then Integer.TryParse(cmbAddDisbursementOPORNo.SelectedValue.ToString(), id)
        If id <= 0 Then Exit Sub

        Dim receiptId As Integer
        If Not Integer.TryParse(cmbAddDisbursementOPORNo.SelectedValue.ToString(), receiptId) Then Exit Sub

        If receiptId > 0 Then _lastSelectedOPORReceiptId = receiptId

        If receiptId = OPOR_SUMMARY_ID Then
            cmbAddDisbursementOPORNo.SelectedValue = OPOR_SUMMARY_ID
            _reopenOPORDropdown = True
            Exit Sub
        End If

        'Prevent duplicates
        If _selectedOPORReceiptIds.Contains(receiptId) Then
            cmbAddDisbursementOPORNo.SelectedValue = OPOR_SUMMARY_ID
            _reopenOPORDropdown = True
            Exit Sub
        End If

        Dim text As String = ""

        If _dtOPOR IsNot Nothing AndAlso _dtOPOR.Columns.Contains("receipt_id") Then
            For Each r As DataRow In _dtOPOR.Rows
                If r Is Nothing Then Continue For

                Integer.TryParse(If(r("receipt_id"), "0").ToString(), id)
                If id <> receiptId Then Continue For

                If _dtOPOR.Columns.Contains("receipt_display") Then
                    text = If(r("receipt_display"), "").ToString().Trim()
                End If

                If text = "" Then
                    Dim receiptType As String = If(If(_dtOPOR.Columns.Contains("type_of_receipt"), r("type_of_receipt"), Nothing), "").ToString().Trim()
                    Dim refNo As String = If(r("reference_no"), "").ToString().Trim()
                    text = FormatReceiptDisplayText(receiptType, refNo)
                End If

                Exit For
            Next
        End If

        If text = "" Then text = "Selected"

        _selectedOPORReceiptIds.Add(receiptId)
        _selectedOPORTexts.Add(text)

        'Remove from dropdown source
        RemoveOPORRowFromSource(receiptId)

        'Update summary + refresh binding
        UpdateOPORSummaryRowText()
        RefreshOPORComboBinding()

        'Return to summary row
        cmbAddDisbursementOPORNo.SelectedValue = OPOR_SUMMARY_ID

        'Reopen dropdown
        _reopenOPORDropdown = True

        '✅ Update label total (sum of selected receipts)
        UpdateAddDisbursementTotalCollection_BySelectedReferenceNos(_activeRecId)
        UpdateAddDisbursementRemainingAmount_BySelectedReferenceNos(_activeRecId)
    End Sub

    Private Sub CloseOPORPopup()
        Try
            If _oporDrop IsNot Nothing AndAlso _oporDrop.Visible Then
                _oporDrop.Close(ToolStripDropDownCloseReason.AppClicked)
            End If
        Catch
        End Try
    End Sub
    Private Sub Homev2_Deactivate(sender As Object, e As EventArgs) Handles Me.Deactivate
        CloseOPORPopup()
    End Sub

    Private Sub Homev2_MouseDown(sender As Object, e As MouseEventArgs) Handles Me.MouseDown
        If _oporDrop Is Nothing OrElse Not _oporDrop.Visible Then Exit Sub

        Dim mousePos As Point = Cursor.Position
        Dim comboRect As Rectangle = cmbAddDisbursementOPORNo.RectangleToScreen(cmbAddDisbursementOPORNo.ClientRectangle)

        If comboRect.Contains(mousePos) Then Exit Sub

        Try
            Dim popupBounds As Rectangle = _oporDrop.Bounds
            If popupBounds.Contains(mousePos) Then Exit Sub
        Catch
        End Try

        CloseOPORPopup()
    End Sub

    Private Sub CloseOPORPopup_OnContainerMouseDown(sender As Object, e As MouseEventArgs) _
Handles TabControl1.MouseDown, atpAddDisbursement.MouseDown, pnlAddDisbursementRows.MouseDown

        If _oporDrop Is Nothing OrElse Not _oporDrop.Visible Then Exit Sub

        Dim mousePos As Point = Cursor.Position
        Dim comboRect As Rectangle = cmbAddDisbursementOPORNo.RectangleToScreen(cmbAddDisbursementOPORNo.ClientRectangle)

        If comboRect.Contains(mousePos) Then Exit Sub

        Try
            Dim popupBounds As Rectangle = _oporDrop.Bounds
            If popupBounds.Contains(mousePos) Then Exit Sub
        Catch
        End Try

        CloseOPORPopup()
    End Sub

    Private Function GetSelectedReferenceNosForTotals(ByRef err As String) As List(Of String)
        err = ""

        Dim refs As New List(Of String)()

        'VALIDATION
        If _selectedOPORReceiptIds Is Nothing OrElse _selectedOPORReceiptIds.Count = 0 Then
            err = "Please select at least one Receipt No."
            Return refs
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            err = "Missing database connection string."
            Return refs
        End If

        Dim pNames As New List(Of String)()

        For i As Integer = 0 To _selectedOPORReceiptIds.Count - 1
            pNames.Add("@id" & i.ToString())
        Next

        Dim sql As String =
"SELECT DISTINCT reference_no
 FROM test_main_nlrc_db.new_sl_receipt
 WHERE pointer IN (" & String.Join(",", pNames) & ")
   AND reference_no IS NOT NULL
   AND reference_no <> '';"

        Try
            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()

                Using cmd As New MySqlCommand(sql, conn)
                    Dim i As Integer = 0

                    For Each receiptId As Integer In _selectedOPORReceiptIds
                        cmd.Parameters.Add(pNames(i), MySqlDbType.Int32).Value = receiptId
                        i += 1
                    Next

                    Using r As MySqlDataReader = cmd.ExecuteReader()
                        While r.Read()
                            Dim refNo As String = If(r("reference_no"), "").ToString().Trim()
                            If refNo <> "" AndAlso Not refs.Contains(refNo) Then
                                refs.Add(refNo)
                            End If
                        End While
                    End Using
                End Using
            End Using

            If refs.Count = 0 Then
                err = "No valid Receipt No found from selected OP/OR."
            End If

        Catch ex As Exception
            err = "DB error while getting selected Receipt No: " & ex.Message
        End Try

        Return refs
    End Function

    Private Sub UpdateAddDisbursementTotalCollection_BySelectedReferenceNos(recId As Integer)
        'VALIDATION
        If lblAddDisbursementTotalCollection Is Nothing Then Exit Sub
        If recId <= 0 OrElse String.IsNullOrWhiteSpace(ms_connection2) Then
            lblAddDisbursementTotalCollection.Text = "Total Collection : 0.00"
            Exit Sub
        End If

        Dim rerr As String = ""
        Dim refs As List(Of String) = GetSelectedReferenceNosForTotals(rerr)
        If refs Is Nothing OrElse refs.Count = 0 Then
            lblAddDisbursementTotalCollection.Text = "Total Collection : 0.00"
            Exit Sub
        End If

        Dim pNames As New List(Of String)()
        For i As Integer = 0 To refs.Count - 1
            pNames.Add("@r" & i.ToString())
        Next

        Dim sql As String =
"SELECT IFNULL(SUM(col.amount),0) AS total_amount
 FROM test_main_nlrc_db.new_sl_receipt rec
 JOIN test_main_nlrc_db.new_sl_collection col
   ON col.sl_receipt_pointer = rec.pointer
 WHERE rec.sl_records_pointer = @rec_id
   AND rec.reference_no IN (" & String.Join(",", pNames) & ");"

        Try
            Dim total As Decimal = 0D

            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.Add("@rec_id", MySqlDbType.Int32).Value = recId

                    For i As Integer = 0 To refs.Count - 1
                        cmd.Parameters.Add(pNames(i), MySqlDbType.VarChar).Value = refs(i)
                    Next

                    Dim obj = cmd.ExecuteScalar()
                    If obj IsNot Nothing AndAlso obj IsNot DBNull.Value Then
                        total = Convert.ToDecimal(obj)
                    End If
                End Using
            End Using

            lblAddDisbursementTotalCollection.Text = "Total Collection : " & total.ToString("N2")

        Catch ex As Exception
            lblAddDisbursementTotalCollection.Text = "Total Collection : 0.00"
            MessageBox.Show("Failed to compute Total Collection." & Environment.NewLine & ex.Message,
                        "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
        UpdateAddDisbursementRemainingAmount_BySelectedReferenceNos(_activeRecId)
    End Sub

    Private Function FormatReceiptDisplayText(typeOfReceipt As String, referenceNo As String) As String
        Dim t As String = If(typeOfReceipt, "").Trim()
        Dim ref As String = If(referenceNo, "").Trim()

        If ref = "" Then ref = "(no ref)"

        Select Case t.ToUpperInvariant()
            Case "OFFICIAL RECEIPT"
                Return "OR#" & ref
            Case "ORDER OF PAYMENT"
                Return "OP#" & ref
            Case "DISBURSEMENT"
                Return "DV#" & ref
            Case "JEV"
                Return "JEV#" & ref
            Case Else
                Return ref
        End Select
    End Function

    Private Sub UpdateAddDisbursementRemainingAmount_BySelectedReferenceNos(recId As Integer)
        'VALIDATION
        If lblAddDisbursementRemainingAmount Is Nothing Then Exit Sub

        If recId <= 0 OrElse String.IsNullOrWhiteSpace(ms_connection2) Then
            lblAddDisbursementRemainingAmount.Text = "Remaining Amount : 0.00"
            Exit Sub
        End If

        Dim rerr As String = ""
        Dim refs As List(Of String) = GetSelectedReferenceNosForTotals(rerr)

        If refs Is Nothing OrElse refs.Count = 0 Then
            lblAddDisbursementRemainingAmount.Text = "Remaining Amount : 0.00"
            Exit Sub
        End If

        Dim pNames As New List(Of String)()

        For i As Integer = 0 To refs.Count - 1
            pNames.Add("@r" & i.ToString())
        Next

        Dim sql As String =
"SELECT
    IFNULL(tc.total_collection, 0.00) - IFNULL(da.total_amount_available, 0.00) AS remaining_amount
FROM
(
    SELECT IFNULL(SUM(col.amount), 0.00) AS total_collection
    FROM test_main_nlrc_db.new_sl_receipt rec
    INNER JOIN test_main_nlrc_db.new_sl_collection col
        ON col.sl_receipt_pointer = rec.pointer
    WHERE rec.sl_records_pointer = @rec_id
      AND rec.reference_no IN (" & String.Join(",", pNames) & ")
) tc
CROSS JOIN
(
    SELECT IFNULL(SUM(x.amount_available), 0.00) AS total_amount_available
    FROM
    (
        SELECT DISTINCT
            dbg.pointer,
            dbg.amount_available
        FROM test_main_nlrc_db.new_sl_receipt rec
        INNER JOIN test_main_nlrc_db.new_sl_db_rec map
            ON map.receipt_pointer = rec.pointer
        INNER JOIN test_main_nlrc_db.new_sl_disbursement db
            ON db.pointer = map.disbursement_pointer
        INNER JOIN test_main_nlrc_db.new_sl_disbursement_group dbg
            ON dbg.disbursement_pointer = db.pointer
        WHERE rec.sl_records_pointer = @rec_id
          AND rec.reference_no IN (" & String.Join(",", pNames) & ")
          AND IFNULL(dbg.status, 1) <> 0
    ) x
) da;"

        Try
            Dim remaining As Decimal = 0D

            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()

                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.Add("@rec_id", MySqlDbType.Int32).Value = recId

                    For i As Integer = 0 To refs.Count - 1
                        cmd.Parameters.Add(pNames(i), MySqlDbType.VarChar).Value = refs(i)
                    Next

                    Dim obj = cmd.ExecuteScalar()

                    If obj IsNot Nothing AndAlso obj IsNot DBNull.Value Then
                        remaining = Convert.ToDecimal(obj)
                    End If
                End Using
            End Using

            If remaining < 0D Then remaining = 0D

            lblAddDisbursementRemainingAmount.Text = "Remaining Amount : " & remaining.ToString("N2")

        Catch ex As Exception
            lblAddDisbursementRemainingAmount.Text = "Remaining Amount : 0.00"

            MessageBox.Show("Failed to compute Remaining Amount." & Environment.NewLine & ex.Message,
                        "Database Error",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub cmbAddDisbursementOPORNo_DropDownClosed(sender As Object, e As EventArgs) _
    Handles cmbAddDisbursementOPORNo.DropDownClosed

        If cmbAddDisbursementOPORNo Is Nothing Then Exit Sub

        If _reopenOPORDropdown Then
            _reopenOPORDropdown = False

            If cmbAddDisbursementOPORNo.Items IsNot Nothing AndAlso cmbAddDisbursementOPORNo.Items.Count > 1 Then
                cmbAddDisbursementOPORNo.DroppedDown = True
                cmbAddDisbursementOPORNo.Focus()
            End If
        End If
    End Sub

    Private Function GetReceiptPointersForSubmit(ByVal recId As Integer, ByRef err As String) As List(Of Integer)
        err = ""
        Dim result As New List(Of Integer)()

        'VALIDATION
        If recId <= 0 Then
            err = "Invalid rec_id."
            Return result
        End If
        If cmbAddDisbursementOPORNo Is Nothing Then
            err = "cmbAddDisbursementOPORNo not found."
            Return result
        End If

        '1) Multi-selected receipts
        Try
            If _selectedOPORReceiptIds IsNot Nothing AndAlso _selectedOPORReceiptIds.Count > 0 Then
                result = _selectedOPORReceiptIds.Where(Function(x) x > 0).ToList()
                If result.Count > 0 Then Return result
            End If
        Catch
        End Try

        '2) ✅ Last selected (needed because combo resets to SUMMARY=0)
        If _lastSelectedOPORReceiptId > 0 Then
            result.Add(_lastSelectedOPORReceiptId)
            Return result
        End If

        '3) Single selected value (if you are NOT using summary row)
        Dim selectedId As Integer = 0
        If cmbAddDisbursementOPORNo.SelectedValue IsNot Nothing Then
            Integer.TryParse(cmbAddDisbursementOPORNo.SelectedValue.ToString(), selectedId)
        End If
        If selectedId > 0 Then
            result.Add(selectedId)
            Return result
        End If

        err = "Please select at least one OP/OR receipt (Receipt No) before submitting."
        Return result
    End Function

    '=========================================================
    ' Helper: remove "(Complainant)" / "(Respondent)" suffix
    '=========================================================
    Private Function StripRoleSuffix(nameWithRole As String) As String
        Dim s As String = If(nameWithRole, "").Trim()
        If s = "" Then Return ""

        Dim p As Integer = s.LastIndexOf("("c)
        If p > 0 Then s = s.Substring(0, p).Trim()

        Return s
    End Function

    Private Sub FillDisbursementPayeesFromSelectedParties()
        'VALIDATION
        If _selectedDisbPartyTexts Is Nothing OrElse _selectedDisbPartyTexts.Count = 0 Then
            MessageBox.Show("Please select at least one party from the dropdown.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If pnlAddDisbursementRows Is Nothing Then
            MessageBox.Show("pnlAddDisbursementRows not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'Build cleaned payee list
        Dim payees As New List(Of String)()
        For Each raw In _selectedDisbPartyTexts
            Dim cleaned As String = RemovePartySuffix(raw)
            cleaned = If(cleaned, "").Trim()
            If cleaned <> "" Then payees.Add(cleaned)
        Next

        If payees.Count = 0 Then
            MessageBox.Show("No valid payees to fill.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '✅ NEW behavior: fill existing rows first, only add if needed
        FillPayees_UseExistingRowsFirst(payees)
    End Sub

    Private Sub FillPayees_UseExistingRowsFirst(payees As List(Of String))
        'VALIDATION
        If payees Is Nothing OrElse payees.Count = 0 Then Exit Sub
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        '1) Ensure we have enough rows (ONLY add if needed)
        Dim currentCount As Integer = GetCurrentDisbursementRowCount()
        If currentCount < 1 Then currentCount = 1

        While currentCount < payees.Count
            AddDisbursementTransactionRow()
            currentCount = GetCurrentDisbursementRowCount()

            'Safety
            If currentCount > 200 Then Exit While
        End While

        '2) Fill rows 1..payees.Count (OVERWRITE existing)
        For i As Integer = 1 To payees.Count
            Dim payeeName As String = If(payees(i - 1), "").Trim()
            If payeeName = "" Then Continue For

            'This sets Payee + DV prefix and clears numeric fields for that row
            SetDisbursementRowDefaults(i, payeeName)
        Next

        '3) OPTIONAL: clear payee for remaining rows beyond selection
        'If you want to keep old rows untouched, comment this block out.
        For i As Integer = payees.Count + 1 To currentCount
            Dim tbPayee = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPayee{i}"), TextBox)
            If tbPayee IsNot Nothing Then tbPayee.Clear()
        Next

        '4) Apply prefix and recompute net + totals
        ApplyDvNoPrefixToAllRows()

        For Each idx In GetDisbursementRowIndices(pnlAddDisbursementRows)
            ComputeNetReleaseForRow(idx)
        Next
        UpdateAddDisbursementTotals()

        '5) Re-wire handlers (because we may have added controls)
        WireDisbursementAmountHandlers()
        WireDisbursementNetReleaseHandlers()
        WireDisbursementTotalHandlers()
        WireDisbursementFeeManualHandlers()
        '✅ ensure % change affects all rows
        WireDisbursementPercentageHandlers()
        WireDisbursementWithholdingTaxAutoHandlers()
    End Sub

    'Counts how many Payee textboxes exist (row count) (VALIDATED)
    Private Function GetCurrentDisbursementRowCount() As Integer
        If pnlAddDisbursementRows Is Nothing Then Return 0

        Dim maxIdx As Integer = 0
        For Each c As Control In pnlAddDisbursementRows.Controls
            If c Is Nothing OrElse String.IsNullOrWhiteSpace(c.Name) Then Continue For
            If c.Name.StartsWith("tbAddDisbursementPayee", StringComparison.OrdinalIgnoreCase) Then
                Dim suffix As String = c.Name.Substring("tbAddDisbursementPayee".Length)
                Dim n As Integer
                If Integer.TryParse(suffix, n) Then
                    If n > maxIdx Then maxIdx = n
                End If
            End If
        Next

        Return If(maxIdx = 0, 1, maxIdx)
    End Function

    Private Function GetSelectedExecutionComputeFromMode() As Integer
        ' 0 = Total Collection
        ' 1 = Available Amount
        ' 2 = Remaining Amount

        If cmbAddDisbursementComputeFromExcecutionFee Is Nothing Then Return 0

        '1) Prefer bound numeric value
        If cmbAddDisbursementComputeFromExcecutionFee.SelectedValue IsNot Nothing Then
            Dim v As Integer
            If Integer.TryParse(cmbAddDisbursementComputeFromExcecutionFee.SelectedValue.ToString(), v) Then
                If v >= 0 AndAlso v <= 2 Then Return v
            End If
        End If

        '2) Fallback to SelectedIndex
        If cmbAddDisbursementComputeFromExcecutionFee.SelectedIndex >= 0 AndAlso
       cmbAddDisbursementComputeFromExcecutionFee.SelectedIndex <= 2 Then
            Return cmbAddDisbursementComputeFromExcecutionFee.SelectedIndex
        End If

        '3) Last fallback to text
        Dim txt As String = If(cmbAddDisbursementComputeFromExcecutionFee.Text, "").Trim().ToLowerInvariant()

        If txt.Contains("amount available") Then Return 1
        If txt.Contains("remaining") Then Return 2

        Return 0
    End Function

    Private Function GetSelectedDepositComputeFromMode() As Integer
        ' 0 = Total Collection
        ' 1 = Available Amount
        ' 2 = Remaining Amount

        If cmbAddDisbursementComputeFromDepositFee Is Nothing Then Return 0

        '1) Prefer bound numeric value
        If cmbAddDisbursementComputeFromDepositFee.SelectedValue IsNot Nothing Then
            Dim v As Integer
            If Integer.TryParse(cmbAddDisbursementComputeFromDepositFee.SelectedValue.ToString(), v) Then
                If v >= 0 AndAlso v <= 2 Then Return v
            End If
        End If

        '2) Fallback to SelectedIndex
        If cmbAddDisbursementComputeFromDepositFee.SelectedIndex >= 0 AndAlso
       cmbAddDisbursementComputeFromDepositFee.SelectedIndex <= 2 Then
            Return cmbAddDisbursementComputeFromDepositFee.SelectedIndex
        End If

        '3) Last fallback to text
        Dim txt As String = If(cmbAddDisbursementComputeFromDepositFee.Text, "").Trim().ToLowerInvariant()

        If txt.Contains("amount available") Then Return 1
        If txt.Contains("remaining") Then Return 2

        Return 0
    End Function

    Private Function GetCurrentExecutionFeePreviewBasis(ByRef sourceName As String) As Decimal
        sourceName = ""

        Dim basis As Decimal = 0D
        Dim mode As Integer = GetSelectedExecutionComputeFromMode()

        Select Case mode
            Case 1
                sourceName = "TOTAL AMOUNT AVAILABLE"
                If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
                    basis = ReadDecimalFromTextBox(tbAddDisbursementTotalAmountAvailable)
                End If

            Case 2
                sourceName = "REMAINING AMOUNT"
                If lblAddDisbursementRemainingAmount IsNot Nothing Then
                    basis = ParseMoneyFromRemainingLabel(lblAddDisbursementRemainingAmount)
                End If

            Case Else
                sourceName = "TOTAL COLLECTION"
                If lblAddDisbursementTotalCollection IsNot Nothing Then
                    basis = ParseMoneyFromLabel(lblAddDisbursementTotalCollection, "Total Collection :")
                End If
        End Select

        If basis < 0D Then basis = 0D
        Return Math.Round(basis, 2, MidpointRounding.AwayFromZero)
    End Function

    Private Function GetCurrentDepositFeePreviewBasis(ByRef sourceName As String) As Decimal
        sourceName = ""

        Dim basis As Decimal = 0D
        Dim mode As Integer = GetSelectedDepositComputeFromMode()

        Select Case mode
            Case 1
                sourceName = "TOTAL AMOUNT AVAILABLE"
                If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
                    basis = ReadDecimalFromTextBox(tbAddDisbursementTotalAmountAvailable)
                End If

            Case 2
                sourceName = "REMAINING AMOUNT"
                If lblAddDisbursementRemainingAmount IsNot Nothing Then
                    basis = ParseMoneyFromRemainingLabel(lblAddDisbursementRemainingAmount)
                End If

            Case Else
                sourceName = "TOTAL COLLECTION"
                If lblAddDisbursementTotalCollection IsNot Nothing Then
                    basis = ParseMoneyFromLabel(lblAddDisbursementTotalCollection, "Total Collection :")
                End If
        End Select

        If basis < 0D Then basis = 0D
        Return Math.Round(basis, 2, MidpointRounding.AwayFromZero)
    End Function

    Private Sub UpdateExecutionFeePreview()
        If _feeTextboxSyncGuard Then Exit Sub
        If tbAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub

        Dim shouldAuto As Boolean = False

        If cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked Then
            shouldAuto = True
        End If

        If Not shouldAuto Then Exit Sub

        Dim sourceName As String = ""
        Dim basisAmount As Decimal = GetCurrentExecutionFeePreviewBasis(sourceName)
        Dim execFee As Decimal = 0D
        Dim execCode As Integer = 0

        _feeTextboxSyncGuard = True
        Try
            execFee = ComputeExecutionFee(basisAmount, execCode)
            If execFee < 0D Then execFee = 0D

            tbAddDisbursementTotalExecutionFee.Text = Math.Round(execFee, 2, MidpointRounding.AwayFromZero).ToString("N2")
            _manualExecPerOrder = False
            _lastExecCode = execCode
        Finally
            _feeTextboxSyncGuard = False
        End Try
    End Sub

    Private Sub UpdateDepositFeePreview()
        If _feeTextboxSyncGuard Then Exit Sub
        If tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub

        Dim shouldAuto As Boolean = False

        If cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked Then
            shouldAuto = True
        End If

        If Not shouldAuto Then Exit Sub

        Dim sourceName As String = ""
        Dim basisAmount As Decimal = GetCurrentDepositFeePreviewBasis(sourceName)
        Dim depFee As Decimal = 0D
        Dim depCode As Integer = 0

        _feeTextboxSyncGuard = True
        Try
            depFee = ComputeDepositFee(basisAmount, depCode)
            If depFee < 0D Then depFee = 0D

            tbAddDisbursementTotalDepositFee.Text = Math.Round(depFee, 2, MidpointRounding.AwayFromZero).ToString("N2")
            _manualDepPerOrder = False
            _lastDepCode = depCode
        Finally
            _feeTextboxSyncGuard = False
        End Try
    End Sub

    Private Sub cmbAddDisbursementComputeFromExcecutionFee_SelectedIndexChanged(sender As Object, e As EventArgs) _
    Handles cmbAddDisbursementComputeFromExcecutionFee.SelectedIndexChanged

        RecomputeSelectedFeeTotalsFromBasis()
    End Sub

    Private Sub cmbAddDisbursementComputeFromDepositFee_SelectedIndexChanged(sender As Object, e As EventArgs) _
    Handles cmbAddDisbursementComputeFromDepositFee.SelectedIndexChanged

        RecomputeSelectedFeeTotalsFromBasis()
    End Sub



    'Removes "(Complainant)" / "(Respondent)" at the end and trims spaces (VALIDATED)
    Private Function RemovePartySuffix(text As String) As String
        If String.IsNullOrWhiteSpace(text) Then Return ""

        Dim s As String = text.Trim()

        'Remove trailing (Complainant) or (Respondent) with optional spaces
        s = Regex.Replace(s, "\s*\((Complainant|Respondent)\)\s*$", "", RegexOptions.IgnoreCase)

        'Also compress double spaces
        s = Regex.Replace(s, "\s{2,}", " ").Trim()

        Return s
    End Function

    Private Sub btnAddDisbursementSubmit_Click(sender As Object, e As EventArgs) Handles btnAddDisbursementSubmit.Click
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Missing database connection string.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If _activeRecId <= 0 Then
            MessageBox.Show("Please select a valid record first.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dtpAddDisbursementDVDate Is Nothing Then
            MessageBox.Show("Disbursement date control not found.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '✅ receipt pointers from selected OP/OR
        Dim receiptPointers As List(Of Integer) = Nothing
        Dim receiptErr As String = ""

        receiptPointers = GetReceiptPointersForSubmit(_activeRecId, receiptErr)

        If receiptPointers Is Nothing Then
            receiptPointers = New List(Of Integer)()
        End If

        receiptPointers = receiptPointers.
    Where(Function(x) x > 0).
    Distinct().
    ToList()

        If receiptPointers.Count = 0 Then
            If String.IsNullOrWhiteSpace(receiptErr) Then
                receiptErr = "Please select at least one OP/OR receipt."
            End If

            MessageBox.Show(receiptErr, "Validation",
                MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '✅ Build disbursement rows
        Dim rows As List(Of DisbursementRow) = Nothing
        Dim err As String = ""

        If Not BuildDisbursementRowsFromDynamicControls(pnlAddDisbursementRows, rows, err) Then
            MessageBox.Show(err, "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If rows Is Nothing OrElse rows.Count = 0 Then
            MessageBox.Show("Please add at least one disbursement row.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '✅ created_by
        Dim createdBy As Integer = AppSession.Pointer

        If createdBy <= 0 Then
            Try
                createdBy = My.Settings.SavedUserPointer
            Catch
                createdBy = 0
            End Try
        End If

        If createdBy <= 0 Then
            Dim tmpPtr As Integer = 0
            Dim tmpErr As String = ""

            If Not GetUserPointerByUsername(ms_connection2, AppSession.Username, tmpPtr, tmpErr) Then
                MessageBox.Show(tmpErr, "Validation",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            createdBy = tmpPtr
            AppSession.Pointer = createdBy
            My.Settings.SavedUserPointer = createdBy
            My.Settings.Save()
        End If

        If createdBy <= 0 Then
            MessageBox.Show("Invalid user pointer (created_by). Please login again.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        '=========================================================
        '✅ Resolve computation codes here
        ' computation_exec:
        '   0 = per order of release
        '   1-7 = computed modes
        '   8 = unchecked / no computation
        '
        ' computation_dp:
        '   0 = per order of release
        '   1-4 = computed modes
        '   5 = unchecked / no computation
        '=========================================================
        Dim autoExec As Integer = 8
        Dim autoDp As Integer = 5

        'EXECUTION FEE
        If cbAddDisbursementExecutionFeeOrderRelease IsNot Nothing AndAlso cbAddDisbursementExecutionFeeOrderRelease.Checked Then
            autoExec = 0
        ElseIf cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked Then
            autoExec = ResolveSelectedExecutionComputationCode()
            If autoExec < 1 OrElse autoExec > 7 Then autoExec = 1
        Else
            autoExec = 8
        End If

        'DEPOSIT FEE
        If cbAddDisbursementDepositFeeOrderRelease IsNot Nothing AndAlso cbAddDisbursementDepositFeeOrderRelease.Checked Then
            autoDp = 0
        ElseIf cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked Then
            autoDp = ResolveSelectedDepositComputationCode()
            If autoDp < 1 OrElse autoDp > 4 Then autoDp = 1
        Else
            autoDp = 5
        End If

        '✅ CONFIRMATION
        Dim confirm = MessageBox.Show("Are you sure you want to submit these disbursement entries?",
                                  "Confirm Submit",
                                  MessageBoxButtons.YesNo,
                                  MessageBoxIcon.Question)
        If confirm <> DialogResult.Yes Then Exit Sub

        Dim result As String = SaveDisbursementRows(
        connStr:=ms_connection2,
        recId:=_activeRecId,
        dvDate:=dtpAddDisbursementDVDate.Value.Date,
        rows:=rows,
        createdBy:=createdBy,
        receiptPointers:=receiptPointers,
        autoExec:=autoExec,
        autoDp:=autoDp
    )

        If result = "SUCCESS" Then
            _isSavingAddDisbursement = True
            _suppressAddDisbursementValidationPrompt = True

            Try
                MessageBox.Show("Disbursement saved successfully.", "Success",
                    MessageBoxButtons.OK, MessageBoxIcon.Information)

                _amountAvailableLimitPromptShown = False

                '✅ refresh disbursement grid first
                If _activeRecId > 0 Then
                    LoadDisbursementGrid(_activeRecId)
                    UpdateDisbursementTotalCollectionFromDb(_activeRecId)
                    UpdateDisbursementRemainingAmountFromGrid()
                End If

                ResetDisbursementComputationFields()

                Try
                    _selectedOPORReceiptIds.Clear()
                Catch
                End Try

                Try
                    _selectedOPORTexts.Clear()
                Catch
                End Try

                _lastSelectedOPORReceiptId = 0

                UpdateAddDisbursementTotals(False)
                ResetAddDisbursementPage()
                TabControl1.SelectedTab = atpDisbursement

            Finally
                _isSavingAddDisbursement = False
                _suppressAddDisbursementValidationPrompt = False
                _amountAvailableLimitPromptShown = False
            End Try
        Else
            MessageBox.Show(result, "Error",
                MessageBoxButtons.OK, MessageBoxIcon.Error)
        End If
    End Sub

    Private Sub ResetDisbursementComputationFields()
        Try
            If cbAddDisbursementDepositFeeOrderRelease IsNot Nothing Then
                cbAddDisbursementDepositFeeOrderRelease.Checked = False
            End If
        Catch
        End Try

        Try
            If cbAddDisbursementExecutionFeeOrderRelease IsNot Nothing Then
                cbAddDisbursementExecutionFeeOrderRelease.Checked = False
            End If
        Catch
        End Try

        Try
            If tbAddDisbursementTotalExecutionFee IsNot Nothing Then
                tbAddDisbursementTotalExecutionFee.Clear()
            End If
        Catch
        End Try

        Try
            If tbAddDisbursementTotalDepositFee IsNot Nothing Then
                tbAddDisbursementTotalDepositFee.Clear()
            End If
        Catch
        End Try

        Try
            If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
                tbAddDisbursementTotalAmountAvailable.Clear()
            End If
        Catch
        End Try
    End Sub

    Private Function ResolveSelectedExecutionComputationCode() As Integer
        'Replace this with your actual combo/radio selection logic if needed.
        'Default safe value:
        Return 1
    End Function

    Private Function ResolveSelectedDepositComputationCode() As Integer
        'Replace this with your actual combo/radio selection logic if needed.
        'Default safe value:
        Return 1
    End Function

    Private Function ParseMoneyFromRemainingLabel(lbl As Label) As Decimal
        'VALIDATION
        If lbl Is Nothing Then Return 0D

        Dim raw As String = If(lbl.Text, "").Trim()
        If raw = "" Then Return 0D

        Dim cleaned As String = raw

        cleaned = Regex.Replace(cleaned, "Remaining\s*Amount", "", RegexOptions.IgnoreCase)
        cleaned = cleaned.Replace(":", "")
        cleaned = cleaned.Replace("₱", "")
        cleaned = cleaned.Replace(",", "")
        cleaned = cleaned.Trim()

        Dim value As Decimal
        If Decimal.TryParse(cleaned, NumberStyles.Any, CultureInfo.CurrentCulture, value) Then
            Return Math.Round(Math.Max(0D, value), 2, MidpointRounding.AwayFromZero)
        End If

        If Decimal.TryParse(cleaned, NumberStyles.Any, CultureInfo.InvariantCulture, value) Then
            Return Math.Round(Math.Max(0D, value), 2, MidpointRounding.AwayFromZero)
        End If

        Return 0D
    End Function

    Private Sub ApplyRemainingAmountButtonRules()
        'VALIDATION
        If lblAddDisbursementRemainingAmount Is Nothing Then Exit Sub

        Dim remaining As Decimal = ParseMoneyFromRemainingLabel(lblAddDisbursementRemainingAmount)

        'Treat <= 0 as no remaining
        Dim hasRemaining As Boolean = (remaining > 0D)

        If btnAddDisbursementSubmit IsNot Nothing Then
            btnAddDisbursementSubmit.Enabled = hasRemaining
        End If

        If btnAddDisbursementAddParty IsNot Nothing Then
            btnAddDisbursementAddParty.Enabled = hasRemaining
        End If

        If btnAddDisbursementAddAllParty IsNot Nothing Then
            btnAddDisbursementAddAllParty.Enabled = hasRemaining
        End If
    End Sub

    Private Sub ApplyRemainingAmountLockdown()
        'VALIDATION
        If lblAddDisbursementRemainingAmount Is Nothing Then Exit Sub

        Dim remaining As Decimal = ParseMoneyFromRemainingLabel(lblAddDisbursementRemainingAmount)

        'Only use remaining amount for hard lock when zero/blank/negative
        Dim allowEdit As Boolean = (remaining > 0D)

        '=====================================================
        ' 1) Row textboxes (Row 1 + dynamic rows)
        '    DO NOT enable/disable ReadOnly here anymore
        '    This is already handled in tbAddDisbursementTotalAmountAvailable_TextChanged
        '=====================================================
        If pnlAddDisbursementRows IsNot Nothing Then
            Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)

            For Each idx In indices
                'Row WHT checkbox (dynamic)
                Dim cbWht = TryCast(FindOne(pnlAddDisbursementRows, $"cbAddDisbursementComputeWithholdingTax{idx}"), CheckBox)
                If cbWht IsNot Nothing Then
                    cbWht.Enabled = allowEdit
                End If
            Next
        End If

        '=====================================================
        ' 2) Totals / header inputs
        '=====================================================
        If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
            tbAddDisbursementTotalAmountAvailable.ReadOnly = Not allowEdit
            tbAddDisbursementTotalAmountAvailable.Enabled = True
        End If

        If tbAddDisbursementTotalDepositFee IsNot Nothing Then
            tbAddDisbursementTotalDepositFee.ReadOnly = Not allowEdit
            tbAddDisbursementTotalDepositFee.Enabled = allowEdit
        End If

        If tbAddDisbursementTotalExecutionFee IsNot Nothing Then
            tbAddDisbursementTotalExecutionFee.ReadOnly = Not allowEdit
            tbAddDisbursementTotalExecutionFee.Enabled = allowEdit
        End If

        If cbAddDisbursementComputeWithholdingTaxCheckAll IsNot Nothing Then
            cbAddDisbursementComputeWithholdingTaxCheckAll.Enabled = allowEdit
        End If

        If cmbAddDisbursementParty IsNot Nothing Then cmbAddDisbursementParty.Enabled = allowEdit
        If btnAddDisbursementAddTransaction IsNot Nothing Then btnAddDisbursementAddTransaction.Enabled = allowEdit
        If btnAddDisbursementDistributeEqually IsNot Nothing Then btnAddDisbursementDistributeEqually.Enabled = allowEdit

        '=====================================================
        ' 4) Keep your existing enable/disable rules
        '=====================================================
        ApplyRemainingAmountButtonRules()
    End Sub

    Private Sub lblAddDisbursementRemainingAmount_TextChanged(sender As Object, e As EventArgs) _
Handles lblAddDisbursementRemainingAmount.TextChanged
        ApplyRemainingAmountLockdown()
        RecomputeSelectedFeeTotalsFromBasis()
    End Sub

    Private Sub tbAddDisbursementTotalAmountAvailable_TextChanged(sender As Object, e As EventArgs) _
Handles tbAddDisbursementTotalAmountAvailable.TextChanged

        'VALIDATION
        If _feeTextboxSyncGuard Then Exit Sub
        If _redistributeFeeGuard Then Exit Sub
        If _recomputeFeeGuard Then Exit Sub
        If tbAddDisbursementTotalAmountAvailable Is Nothing Then Exit Sub

        'If user entered a value in Amount Available,
        'enable Execution Fee / Deposit Fee checkboxes, combo boxes, and Row 1 controls.
        Dim amtAvailText As String = tbAddDisbursementTotalAmountAvailable.Text.Trim()
        Dim amtAvailValue As Decimal = ToDecimalSafe(amtAvailText)

        If amtAvailText <> "" AndAlso amtAvailValue > 0D Then
            If cbAddDisbursementExecutionFee IsNot Nothing Then
                cbAddDisbursementExecutionFee.Enabled = True
            End If

            If cbAddDisbursementDepositFee IsNot Nothing Then
                cbAddDisbursementDepositFee.Enabled = True
            End If

            If cmbAddDisbursementComputeFromExcecutionFee IsNot Nothing Then
                cmbAddDisbursementComputeFromExcecutionFee.Enabled = True
            End If

            If cmbAddDisbursementComputeFromDepositFee IsNot Nothing Then
                cmbAddDisbursementComputeFromDepositFee.Enabled = True
            End If

            If tbAddDisbursementPayee1 IsNot Nothing Then tbAddDisbursementPayee1.Enabled = True
            If tbAddDisbursementDVNo1 IsNot Nothing Then tbAddDisbursementDVNo1.Enabled = True
            If tbAddDisbursementAmount1 IsNot Nothing Then tbAddDisbursementAmount1.Enabled = True
            If tbAddDisbursementPercentage1 IsNot Nothing Then tbAddDisbursementPercentage1.Enabled = True
            If tbAddDisbursementAmountAvailable1 IsNot Nothing Then tbAddDisbursementAmountAvailable1.Enabled = True
            If tbAddDisbursementExecutionFee1 IsNot Nothing Then tbAddDisbursementExecutionFee1.Enabled = True
            If tbAddDisbursementDepositFee1 IsNot Nothing Then tbAddDisbursementDepositFee1.Enabled = True
            If tbAddDisbursementWithholdingTax1 IsNot Nothing Then tbAddDisbursementWithholdingTax1.Enabled = True

        Else
            If cbAddDisbursementExecutionFee IsNot Nothing Then
                cbAddDisbursementExecutionFee.Enabled = False
                cbAddDisbursementExecutionFee.Checked = False
            End If

            If cbAddDisbursementDepositFee IsNot Nothing Then
                cbAddDisbursementDepositFee.Enabled = False
                cbAddDisbursementDepositFee.Checked = False
            End If

            If cbAddDisbursementBoth IsNot Nothing Then
                cbAddDisbursementBoth.Checked = False
            End If

            If cmbAddDisbursementComputeFromExcecutionFee IsNot Nothing Then
                cmbAddDisbursementComputeFromExcecutionFee.Enabled = False
            End If

            If cmbAddDisbursementComputeFromDepositFee IsNot Nothing Then
                cmbAddDisbursementComputeFromDepositFee.Enabled = False
            End If

            If tbAddDisbursementPayee1 IsNot Nothing Then tbAddDisbursementPayee1.Enabled = False
            If tbAddDisbursementDVNo1 IsNot Nothing Then tbAddDisbursementDVNo1.Enabled = False
            If tbAddDisbursementAmount1 IsNot Nothing Then tbAddDisbursementAmount1.Enabled = False
            If tbAddDisbursementPercentage1 IsNot Nothing Then tbAddDisbursementPercentage1.Enabled = False
            If tbAddDisbursementAmountAvailable1 IsNot Nothing Then tbAddDisbursementAmountAvailable1.Enabled = False
            If tbAddDisbursementExecutionFee1 IsNot Nothing Then tbAddDisbursementExecutionFee1.Enabled = False
            If tbAddDisbursementDepositFee1 IsNot Nothing Then tbAddDisbursementDepositFee1.Enabled = False
            If tbAddDisbursementWithholdingTax1 IsNot Nothing Then tbAddDisbursementWithholdingTax1.Enabled = False
        End If

        _recomputeFeeGuard = True
        Try
            '1) Recompute total execution/deposit fee textboxes
            '   based on current combo basis + checkbox mode
            RecomputeSelectedFeeTotalsFromBasis()

            '2) Push the new totals down to the row values
            If (cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked) OrElse
           (cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked) OrElse
           (cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked) Then

                RedistributeExistingFeeRowsFromTotals()
            Else
                RecomputeAllDisbursementFeeColumns()
            End If

            '3) Recompute row amount/avail/net-release using the new total available
            RecomputeAllDisbursementRowsFromCurrentTotal()

            '4) Refresh UI state
            UpdateAddDisbursementTotals()
            ApplyDisbursementFeeEntryRules()
            ApplyDisbursementFeeTotalLabelColors()

        Finally
            _recomputeFeeGuard = False
        End Try
    End Sub

    Private Sub SetAddDisbursementEntryControlsEnabled(enabled As Boolean)
        'VALIDATION
        If Me Is Nothing OrElse Me.IsDisposed Then Exit Sub

        'Top controls
        If cbAddDisbursementExecutionFee IsNot Nothing Then
            cbAddDisbursementExecutionFee.Enabled = enabled
        End If

        If cbAddDisbursementDepositFee IsNot Nothing Then
            cbAddDisbursementDepositFee.Enabled = enabled
        End If

        If cbAddDisbursementExecutionFeeOrderRelease IsNot Nothing Then
            cbAddDisbursementExecutionFeeOrderRelease.Enabled = enabled
        End If

        If cbAddDisbursementDepositFeeOrderRelease IsNot Nothing Then
            cbAddDisbursementDepositFeeOrderRelease.Enabled = enabled
        End If

        If cmbAddDisbursementComputeFromExcecutionFee IsNot Nothing Then
            cmbAddDisbursementComputeFromExcecutionFee.Enabled = enabled
        End If

        If cmbAddDisbursementComputeFromDepositFee IsNot Nothing Then
            cmbAddDisbursementComputeFromDepositFee.Enabled = enabled
        End If

        If tbAddDisbursementTotalExecutionFee IsNot Nothing Then
            tbAddDisbursementTotalExecutionFee.Enabled = enabled
        End If

        If tbAddDisbursementTotalDepositFee IsNot Nothing Then
            tbAddDisbursementTotalDepositFee.Enabled = enabled
        End If

        'Buttons
        If btnAddDisbursementDistributeEqually IsNot Nothing Then
            btnAddDisbursementDistributeEqually.Enabled = enabled
        End If

        If btnAddDisbursementAddTransaction IsNot Nothing Then
            btnAddDisbursementAddTransaction.Enabled = enabled
        End If

        If btnAddDisbursementSubmit IsNot Nothing Then
            btnAddDisbursementSubmit.Enabled = enabled
        End If

        'Dynamic controls inside Add Disbursement page
        If pnlAddDisbursementRows IsNot Nothing Then
            For Each ctrl As Control In pnlAddDisbursementRows.Controls
                If ctrl Is Nothing Then Continue For

                Dim nm As String = If(ctrl.Name, "").Trim()

                If nm.StartsWith("tbAddDisbursementPayee", StringComparison.OrdinalIgnoreCase) _
            OrElse nm.StartsWith("tbAddDisbursementDVNo", StringComparison.OrdinalIgnoreCase) _
            OrElse nm.StartsWith("tbAddDisbursementAmount", StringComparison.OrdinalIgnoreCase) _
            OrElse nm.StartsWith("tbAddDisbursementPercentage", StringComparison.OrdinalIgnoreCase) _
            OrElse nm.StartsWith("tbAddDisbursementAmountAvailable", StringComparison.OrdinalIgnoreCase) _
            OrElse nm.StartsWith("tbAddDisbursementExecutionFee", StringComparison.OrdinalIgnoreCase) _
            OrElse nm.StartsWith("tbAddDisbursementDepositFee", StringComparison.OrdinalIgnoreCase) _
            OrElse nm.StartsWith("tbAddDisbursementWithholdingTax", StringComparison.OrdinalIgnoreCase) _
            OrElse nm.StartsWith("cbAddDisbursementComputeWithholdingTax", StringComparison.OrdinalIgnoreCase) Then

                    ctrl.Enabled = enabled
                End If
            Next
        End If
    End Sub

    Private Function ShouldDisableAddDisbursementEntryControls() As Boolean
        'Disable when Total Amount Available is:
        ' - blank
        ' - <= 0
        ' - > Remaining Amount

        If tbAddDisbursementTotalAmountAvailable Is Nothing Then Return True

        Dim raw As String = If(tbAddDisbursementTotalAmountAvailable.Text, "").Trim()
        If raw = "" Then Return True

        Dim totalAvail As Decimal = ReadDecimalFromTextBox(tbAddDisbursementTotalAmountAvailable)
        Dim remaining As Decimal = GetAddDisbursementRemainingAmountValue()

        If totalAvail <= 0D Then Return True
        If remaining <= 0D Then Return True

        Return False
    End Function

    Private Sub ApplyAddDisbursementEntryControlState()
        Dim shouldDisable As Boolean = ShouldDisableAddDisbursementEntryControls()

        SetAddDisbursementEntryControlsEnabled(Not shouldDisable)

        If shouldDisable Then
            If btnAddDisbursementSubmit IsNot Nothing Then
                btnAddDisbursementSubmit.Enabled = False
            End If
        End If
    End Sub

    Private Function GetAddDisbursementRemainingAmountValue() As Decimal
        Try
            If lblAddDisbursementRemainingAmount Is Nothing Then Return 0D

            Dim raw As String = If(lblAddDisbursementRemainingAmount.Text, "").Trim()
            If raw = "" Then Return 0D

            Dim prefix1 As String = "Remaining Amount :"
            Dim prefix2 As String = "Remaining Amount:"

            If raw.StartsWith(prefix1, StringComparison.OrdinalIgnoreCase) Then
                raw = raw.Substring(prefix1.Length).Trim()
            ElseIf raw.StartsWith(prefix2, StringComparison.OrdinalIgnoreCase) Then
                raw = raw.Substring(prefix2.Length).Trim()
            End If

            raw = raw.Replace("₱", "")
            raw = raw.Replace(",", "")
            raw = raw.Trim()

            Dim value As Decimal = 0D
            If Decimal.TryParse(raw, value) Then
                Return Math.Round(value, 2, MidpointRounding.AwayFromZero)
            End If
        Catch
        End Try

        Return 0D
    End Function

    Private Sub lblAddDisbursementTotalCollection_TextChanged(sender As Object, e As EventArgs) Handles lblAddDisbursementTotalCollection.TextChanged
        RecomputeSelectedFeeTotalsFromBasis()
    End Sub

    Private Sub lblAddDisbursementRemainingAmount_TextChanged_FeeBasis(sender As Object, e As EventArgs) Handles lblAddDisbursementRemainingAmount.TextChanged
        RecomputeSelectedFeeTotalsFromBasis()
    End Sub

    Private Sub lblAddDisbursementTotalCollection_TextChanged_FeeBasis(sender As Object, e As EventArgs) Handles lblAddDisbursementTotalCollection.TextChanged
        RecomputeSelectedFeeTotalsFromBasis()
    End Sub

    Private Sub ApplyDisbursementFeeTotalLabelColors()
        'VALIDATION
        If lblAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub
        If lblAddDisbursementTotalDepositFee Is Nothing Then Exit Sub
        If lblAddDisbursementTotalAmount Is Nothing Then Exit Sub
        If lblAddDisbursementRemainingAmount Is Nothing Then Exit Sub
        If lblAddDisbursementTotalAmountAvailable Is Nothing Then Exit Sub
        If tbAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub
        If tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub
        If tbAddDisbursementTotalAmountAvailable Is Nothing Then Exit Sub

        Dim execLabelValue As Decimal = ExtractTrailingAmount(lblAddDisbursementTotalExecutionFee.Text)
        Dim depLabelValue As Decimal = ExtractTrailingAmount(lblAddDisbursementTotalDepositFee.Text)
        Dim totalAmountValue As Decimal = ExtractTrailingAmount(lblAddDisbursementTotalAmount.Text)
        Dim availTotalValue As Decimal = ExtractTrailingAmount(lblAddDisbursementTotalAmountAvailable.Text)
        Dim remainingAmountValue As Decimal = ExtractTrailingAmount(lblAddDisbursementRemainingAmount.Text)

        Dim execTextValue As Decimal = ParseDecimalOrZero(tbAddDisbursementTotalExecutionFee.Text)
        Dim depTextValue As Decimal = ParseDecimalOrZero(tbAddDisbursementTotalDepositFee.Text)
        Dim availAmountValue As Decimal = ParseDecimalOrZero(tbAddDisbursementTotalAmountAvailable.Text)

        Dim execHasText As Boolean = Not String.IsNullOrWhiteSpace(tbAddDisbursementTotalExecutionFee.Text)
        Dim depHasText As Boolean = Not String.IsNullOrWhiteSpace(tbAddDisbursementTotalDepositFee.Text)
        Dim availHasText As Boolean = Not String.IsNullOrWhiteSpace(tbAddDisbursementTotalAmountAvailable.Text)

        Dim execMatches As Boolean = False
        Dim availMatches As Boolean = False
        Dim depMatches As Boolean = False
        Dim amountMatches As Boolean = False

        '=========================================================
        ' EXECUTION MATCH CHECK
        '=========================================================
        If execHasText Then
            execMatches = (Math.Round(execTextValue, 2) = Math.Round(execLabelValue, 2))
        Else
            execMatches = (Math.Round(execLabelValue, 2) = 0D)
        End If

        '=========================================================
        ' DEPOSIT MATCH CHECK
        '=========================================================
        If depHasText Then
            depMatches = (Math.Round(depTextValue, 2) = Math.Round(depLabelValue, 2))
        Else
            depMatches = (Math.Round(depLabelValue, 2) = 0D)
        End If

        '=========================================================
        ' AVAILABLE AMOUNT CHECK
        '=========================================================
        If availHasText Then
            availMatches = (Math.Round(availAmountValue, 2) = Math.Round(availTotalValue, 2))
        Else
            availMatches = (Math.Round(availTotalValue, 2) = 0D)
        End If

        '=========================================================
        ' REMAINING AMOUNT VS TOTAL AMOUNT CHECK
        '=========================================================
        amountMatches = (Math.Round(remainingAmountValue, 2) = Math.Round(totalAmountValue, 2))

        lblAddDisbursementTotalExecutionFee.ForeColor =
        If(execMatches, Color.Green, Color.Red)

        lblAddDisbursementTotalDepositFee.ForeColor =
        If(depMatches, Color.Green, Color.Red)

        lblAddDisbursementTotalAmount.ForeColor =
        If(amountMatches, Color.Green, Color.Red)

        lblAddDisbursementRemainingAmount.ForeColor =
        If(amountMatches, Color.Green, Color.Red)

        lblAddDisbursementTotalAmountAvailable.ForeColor =
        If(availMatches, Color.Green, Color.Red)
    End Sub

    Private Sub ApplyDisbursementFeeEntryRules()
        'VALIDATION
        If btnAddDisbursementSubmit Is Nothing Then Exit Sub
        If tbAddDisbursementTotalAmountAvailable Is Nothing Then Exit Sub
        If tbAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub
        If tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub
        If lblAddDisbursementTotalAmountAvailable Is Nothing Then Exit Sub
        If lblAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub
        If lblAddDisbursementTotalDepositFee Is Nothing Then Exit Sub
        If lblAddDisbursementRemainingAmount Is Nothing Then Exit Sub
        If lblAddDisbursementTotalAmount Is Nothing Then Exit Sub

        Dim amountTotalText As String = lblAddDisbursementRemainingAmount.Text.Trim()
        Dim availTotalText As String = tbAddDisbursementTotalAmountAvailable.Text.Trim()
        Dim execTotalText As String = tbAddDisbursementTotalExecutionFee.Text.Trim()
        Dim depTotalText As String = tbAddDisbursementTotalDepositFee.Text.Trim()

        Dim amountLabelValue As Decimal = ExtractTrailingAmount(lblAddDisbursementTotalAmount.Text)
        Dim availLabelValue As Decimal = ExtractTrailingAmount(lblAddDisbursementTotalAmountAvailable.Text)
        Dim execLabelValue As Decimal = ExtractTrailingAmount(lblAddDisbursementTotalExecutionFee.Text)
        Dim depLabelValue As Decimal = ExtractTrailingAmount(lblAddDisbursementTotalDepositFee.Text)

        Dim amountTextValue As Decimal = ExtractTrailingAmount(amountTotalText)
        Dim availTextValue As Decimal = ParseDecimalOrZero(availTotalText)
        Dim execTextValue As Decimal = ParseDecimalOrZero(execTotalText)
        Dim depTextValue As Decimal = ParseDecimalOrZero(depTotalText)

        Dim amountHasText As Boolean = Not String.IsNullOrWhiteSpace(amountTotalText)
        Dim availHasText As Boolean = Not String.IsNullOrWhiteSpace(availTotalText)
        Dim execHasText As Boolean = Not String.IsNullOrWhiteSpace(execTotalText)
        Dim depHasText As Boolean = Not String.IsNullOrWhiteSpace(depTotalText)

        Dim amountMatches As Boolean = False
        Dim availMatches As Boolean = False
        Dim execMatches As Boolean = False
        Dim depMatches As Boolean = False

        '=========================================================
        ' REMAINING AMOUNT VS TOTAL AMOUNT CHECK
        '=========================================================
        If amountHasText Then
            amountMatches = (Math.Round(amountTextValue, 2) = Math.Round(amountLabelValue, 2))
        Else
            amountMatches = False
        End If

        '=========================================================
        ' TOTAL AMOUNT AVAILABLE CHECK
        '=========================================================
        If availHasText Then
            availMatches = (Math.Round(availTextValue, 2) = Math.Round(availLabelValue, 2))
        Else
            availMatches = False
        End If

        '=========================================================
        ' EXECUTION MATCH CHECK
        '=========================================================
        If execHasText Then
            execMatches = (Math.Round(execTextValue, 2) = Math.Round(execLabelValue, 2))
        Else
            execMatches = (Math.Round(execLabelValue, 2) = 0D)
        End If

        '=========================================================
        ' DEPOSIT MATCH CHECK
        '=========================================================
        If depHasText Then
            depMatches = (Math.Round(depTextValue, 2) = Math.Round(depLabelValue, 2))
        Else
            depMatches = (Math.Round(depLabelValue, 2) = 0D)
        End If

        '=========================================================
        ' DISABLE SUBMIT IF ANY REQUIRED CHECK DOES NOT MATCH
        '=========================================================
        btnAddDisbursementSubmit.Enabled = (availMatches)

        ApplyExecutionFeeRowReadOnly(Not execHasText)
        ApplyDepositFeeRowReadOnly(Not depHasText)
    End Sub

    Private Sub ApplyExecutionFeeRowReadOnly(makeReadOnly As Boolean)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        If tbAddDisbursementExecutionFee1 IsNot Nothing Then
            tbAddDisbursementExecutionFee1.ReadOnly = makeReadOnly
        End If

        For Each c As Control In pnlAddDisbursementRows.Controls
            Dim tb As TextBox = TryCast(c, TextBox)
            If tb Is Nothing Then Continue For

            If tb.Name.StartsWith("tbAddDisbursementExecutionFee", StringComparison.OrdinalIgnoreCase) Then
                tb.ReadOnly = makeReadOnly
            End If
        Next
    End Sub

    Private Sub ApplyDepositFeeRowReadOnly(makeReadOnly As Boolean)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        If tbAddDisbursementDepositFee1 IsNot Nothing Then
            tbAddDisbursementDepositFee1.ReadOnly = makeReadOnly
        End If

        For Each c As Control In pnlAddDisbursementRows.Controls
            Dim tb As TextBox = TryCast(c, TextBox)
            If tb Is Nothing Then Continue For

            If tb.Name.StartsWith("tbAddDisbursementDepositFee", StringComparison.OrdinalIgnoreCase) Then
                tb.ReadOnly = makeReadOnly
            End If
        Next
    End Sub

    Private Function ParseDecimalOrZero(textValue As String) As Decimal
        'VALIDATION
        If String.IsNullOrWhiteSpace(textValue) Then Return 0D

        Dim cleaned As String = textValue.Replace(",", "").Trim()
        Dim value As Decimal = 0D
        Decimal.TryParse(cleaned, value)
        Return value
    End Function

    Private Function ExtractTrailingAmount(labelText As String) As Decimal
        'VALIDATION
        If String.IsNullOrWhiteSpace(labelText) Then Return 0D

        Dim raw As String = labelText.Trim()

        If raw.Contains(":") Then
            raw = raw.Substring(raw.LastIndexOf(":"c) + 1).Trim()
        End If

        raw = raw.Replace(",", "").Trim()

        Dim value As Decimal = 0D
        Decimal.TryParse(raw, value)
        Return value
    End Function

    Private _recomputeFeeGuard As Boolean = False
    Private _redistributeFeeGuard As Boolean = False
    Private Sub tbAddDisbursementTotalExecutionFee_TextChanged(sender As Object, e As EventArgs) _
Handles tbAddDisbursementTotalExecutionFee.TextChanged

        'VALIDATION
        If _feeTextboxSyncGuard Then Exit Sub
        If _redistributeFeeGuard Then Exit Sub
        If _recomputeFeeGuard Then Exit Sub
        If tbAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub

        If tbAddDisbursementTotalExecutionFee.Focused Then
            If cbAddDisbursementExecutionFee Is Nothing OrElse Not cbAddDisbursementExecutionFee.Checked Then
                _manualExecPerOrder = True
            End If
        End If

        If (cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked) OrElse
       (cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked) OrElse
       (cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked) Then
            RedistributeExistingFeeRowsFromTotals()
        Else
            RecomputeAllDisbursementFeeColumns()
        End If

        UpdateAddDisbursementTotals()
        ApplyDisbursementFeeEntryRules()
        ApplyDisbursementFeeTotalLabelColors()
    End Sub

    Private Sub tbAddDisbursementTotalDepositFee_TextChanged(sender As Object, e As EventArgs) _
Handles tbAddDisbursementTotalDepositFee.TextChanged

        If _feeTextboxSyncGuard Then Exit Sub
        If _redistributeFeeGuard Then Exit Sub
        If _recomputeFeeGuard Then Exit Sub
        If tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub

        If tbAddDisbursementTotalDepositFee.Focused Then
            _manualDepPerOrder = True
        End If

        If (cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked) OrElse
       (cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked) OrElse
       (cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked) Then
            RedistributeExistingFeeRowsFromTotals()
        Else
            RecomputeAllDisbursementFeeColumns()
        End If

        UpdateAddDisbursementTotals()
        ApplyDisbursementFeeEntryRules()
        ApplyDisbursementFeeTotalLabelColors()
    End Sub

    Private Sub lblAddDisbursementTotalExecutionFee_TextChanged(sender As Object, e As EventArgs) _
Handles lblAddDisbursementTotalExecutionFee.TextChanged

        ApplyDisbursementFeeEntryRules()
        ApplyDisbursementFeeTotalLabelColors()
    End Sub

    Private Sub lblAddDisbursementTotalDepositFee_TextChanged(sender As Object, e As EventArgs) _
Handles lblAddDisbursementTotalDepositFee.TextChanged

        ApplyDisbursementFeeEntryRules()
        ApplyDisbursementFeeTotalLabelColors()
    End Sub

    Private _feeTextboxSyncGuard As Boolean = False
    Private _manualExecPerOrder As Boolean = False
    Private _manualDepPerOrder As Boolean = False

    Private Function IsExecAutoChecked() As Boolean
        If cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked Then Return True
        If cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked Then Return True
        Return False
    End Function

    Private Function IsDepAutoChecked() As Boolean
        If cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked Then Return True
        If cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked Then Return True
        Return False
    End Function

    '=========================================================
    ' DATA MODEL
    '=========================================================
    Private Class DisbursementRow
        Public Property Payee As String
        Public Property DvNo As String
        Public Property Amount As Decimal
        Public Property Percentage As String 'varchar(10)
        Public Property AmountAvailable As Decimal
        Public Property ExecFee As Decimal
        Public Property DepositFee As Decimal
        Public Property Tax As Decimal
    End Class

    '=========================================================
    ' BUILD ROWS FROM DYNAMIC CONTROLS (VALIDATED)
    ' - Collects row indices by finding tbAddDisbursementPayee#
    ' - For each index, reads corresponding controls
    ' - Skips empty rows
    ' - Requires at least one valid row
    '=========================================================
    Private Function BuildDisbursementRowsFromDynamicControls(
    container As Control,
    ByRef rows As List(Of DisbursementRow),
    ByRef err As String
) As Boolean

        rows = New List(Of DisbursementRow)()
        err = ""

        'VALIDATION
        If container Is Nothing Then
            err = "Disbursement rows container not found."
            Return False
        End If

        Dim indices As List(Of Integer) = GetDisbursementRowIndices(container)
        If indices.Count = 0 Then
            err = "No rows to save."
            Return False
        End If

        For Each idx In indices
            Dim tbPayee = TryCast(FindOne(container, $"tbAddDisbursementPayee{idx}"), TextBox)
            Dim tbDvNo = TryCast(FindOne(container, $"tbAddDisbursementDVNo{idx}"), TextBox)

            Dim tbAmount = TryCast(FindOne(container, $"tbAddDisbursementAmount{idx}"), TextBox)
            Dim tbPct = TryCast(FindOne(container, $"tbAddDisbursementPercentage{idx}"), TextBox)
            Dim tbAvail = TryCast(FindOne(container, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)

            Dim tbExec = TryCast(FindOne(container, $"tbAddDisbursementExecutionFee{idx}"), TextBox)
            Dim tbDep = TryCast(FindOne(container, $"tbAddDisbursementDepositFee{idx}"), TextBox)
            Dim tbTax = TryCast(FindOne(container, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)

            'VALIDATION: required controls exist for row
            If tbPayee Is Nothing OrElse tbDvNo Is Nothing OrElse
           tbAmount Is Nothing OrElse tbPct Is Nothing OrElse tbAvail Is Nothing OrElse
           tbExec Is Nothing OrElse tbDep Is Nothing OrElse tbTax Is Nothing Then
                err = $"Missing input controls on row #{idx}."
                Return False
            End If

            Dim payee As String = If(tbPayee.Text, "").Trim()
            Dim dvNo As String = If(tbDvNo.Text, "").Trim()

            Dim amt As Decimal = ToDecimalSafe(tbAmount.Text)
            Dim pct As String = If(tbPct.Text, "").Trim()
            Dim avail As Decimal = ToDecimalSafe(tbAvail.Text)

            Dim execFee As Decimal = ToDecimalSafe(tbExec.Text)
            Dim depFee As Decimal = ToDecimalSafe(tbDep.Text)
            Dim tax As Decimal = ToDecimalSafe(tbTax.Text)

            'Skip empty rows
            If payee = "" AndAlso dvNo = "" AndAlso amt = 0D AndAlso pct = "" AndAlso avail = 0D Then
                Continue For
            End If

            rows.Add(New DisbursementRow With {
            .Payee = payee,
            .DvNo = dvNo,
            .Amount = amt,
            .Percentage = pct,
            .AmountAvailable = avail,
            .ExecFee = execFee,
            .DepositFee = depFee,
            .Tax = tax
        })
        Next

        If rows.Count = 0 Then
            err = "No valid rows to save."
            Return False
        End If

        Return True
    End Function

    Private Function GetDisbursementRowIndices(container As Control) As List(Of Integer)
        Dim setIdx As New HashSet(Of Integer)()

        'VALIDATION
        If container Is Nothing Then Return New List(Of Integer)()

        For Each c As Control In container.Controls
            If c Is Nothing OrElse String.IsNullOrWhiteSpace(c.Name) Then Continue For
            If c.Name.StartsWith("tbAddDisbursementPayee", StringComparison.OrdinalIgnoreCase) Then
                Dim suffix As String = c.Name.Substring("tbAddDisbursementPayee".Length)
                Dim n As Integer
                If Integer.TryParse(suffix, n) AndAlso n > 0 Then setIdx.Add(n)
            End If
        Next

        Dim list As New List(Of Integer)(setIdx)
        list.Sort()
        Return list
    End Function

    '=========================================================
    ' SAVE TO DB (TRANSACTION) (VALIDATED)
    '=========================================================
    '=== OP/OR multi-select state (FORM-LEVEL inside Homev2) ===
    Private _dtOPOR As DataTable = Nothing
    Private _selectedOPORReceiptIds As New HashSet(Of Integer)()
    Private _selectedOPORTexts As New List(Of String)()
    Private _reopenOPORDropdown As Boolean = False
    Private Const OPOR_SUMMARY_ID As Integer = 0
    Dim autoExec As Integer = 0
    Dim autoDp As Integer = 0

    Private Function SaveDisbursementRows(
    connStr As String,
    recId As Integer,
    dvDate As DateTime,
    rows As List(Of DisbursementRow),
    createdBy As Integer,
    receiptPointers As List(Of Integer),
    autoExec As Integer,
    autoDp As Integer
) As String

        'VALIDATION
        If String.IsNullOrWhiteSpace(connStr) Then Return "ERROR: Missing connection string"
        If recId <= 0 Then Return "ERROR: Invalid rec_id"
        If rows Is Nothing OrElse rows.Count = 0 Then Return "ERROR: No rows to save"
        If receiptPointers Is Nothing OrElse receiptPointers.Count = 0 Then Return "ERROR: Please select at least one OP/OR receipt."
        If createdBy <= 0 Then Return "ERROR: Invalid created_by"
        If dvDate.Year < 1900 OrElse dvDate.Year > 2100 Then Return "ERROR: Invalid dv_date"

        '=========================================================
        ' Resolve header values from current controls
        '=========================================================
        Dim totalAmountAvailable As Decimal = 0D
        Dim execBasis As Decimal = 0D
        Dim depBasis As Decimal = 0D
        Dim totalExecFee As Decimal = 0D
        Dim totalDepositFee As Decimal = 0D
        Dim computationExec As Integer = 0
        Dim computationDp As Integer = 0

        Dim execBasisSource As String = ""
        Dim depBasisSource As String = ""

        ' NEW: compare label totals vs textbox totals
        Dim execTextFee As Decimal = 0D
        Dim depTextFee As Decimal = 0D
        Dim execMismatch As Boolean = False
        Dim depMismatch As Boolean = False

        '=========================================================
        ' Use the NEW execution-specific / deposit-specific basis readers
        '=========================================================
        execBasis = GetCurrentExecutionFeePreviewBasis(execBasisSource)
        depBasis = GetCurrentDepositFeePreviewBasis(depBasisSource)

        If execBasis < 0D Then execBasis = 0D
        If depBasis < 0D Then depBasis = 0D

        execBasis = Math.Round(execBasis, 2, MidpointRounding.AwayFromZero)
        depBasis = Math.Round(depBasis, 2, MidpointRounding.AwayFromZero)

        '=========================================================
        ' Keep total_amount_available from textbox
        '=========================================================
        If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
            totalAmountAvailable = ReadDecimalFromTextBox(tbAddDisbursementTotalAmountAvailable)
        End If
        If totalAmountAvailable < 0D Then totalAmountAvailable = 0D
        totalAmountAvailable = Math.Round(totalAmountAvailable, 2, MidpointRounding.AwayFromZero)

        '=========================================================
        ' Get TOTAL execution/deposit fee from LABELS instead of textboxes
        '=========================================================
        If lblAddDisbursementTotalExecutionFee IsNot Nothing Then
            totalExecFee = ExtractTrailingAmount(lblAddDisbursementTotalExecutionFee.Text)
        End If
        If totalExecFee < 0D Then totalExecFee = 0D
        totalExecFee = Math.Round(totalExecFee, 2, MidpointRounding.AwayFromZero)

        If lblAddDisbursementTotalDepositFee IsNot Nothing Then
            totalDepositFee = ExtractTrailingAmount(lblAddDisbursementTotalDepositFee.Text)
        End If
        If totalDepositFee < 0D Then totalDepositFee = 0D
        totalDepositFee = Math.Round(totalDepositFee, 2, MidpointRounding.AwayFromZero)

        '=========================================================
        ' Read textbox totals too, so we can detect mismatches
        '=========================================================
        If tbAddDisbursementTotalExecutionFee IsNot Nothing Then
            execTextFee = ReadDecimalFromTextBox(tbAddDisbursementTotalExecutionFee)
        End If
        If execTextFee < 0D Then execTextFee = 0D
        execTextFee = Math.Round(execTextFee, 2, MidpointRounding.AwayFromZero)

        If tbAddDisbursementTotalDepositFee IsNot Nothing Then
            depTextFee = ReadDecimalFromTextBox(tbAddDisbursementTotalDepositFee)
        End If
        If depTextFee < 0D Then depTextFee = 0D
        depTextFee = Math.Round(depTextFee, 2, MidpointRounding.AwayFromZero)

        execMismatch = (totalExecFee <> execTextFee)
        depMismatch = (totalDepositFee <> depTextFee)

        '=========================================================
        ' Save ACTUAL computation codes from the latest fee computation
        '
        ' execution:
        '   0 = per order of release
        '   1-7 = computed modes
        '   8 = unchecked / no computation / mismatch
        '
        ' deposit:
        '   0 = per order of release
        '   1-4 = computed modes
        '   5 = unchecked / no computation / mismatch
        '=========================================================
        If execMismatch Then
            computationExec = 8
        ElseIf cbAddDisbursementExecutionFeeOrderRelease IsNot Nothing AndAlso cbAddDisbursementExecutionFeeOrderRelease.Checked Then
            computationExec = 0
        ElseIf cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked Then
            computationExec = _lastExecCode
            If computationExec < 1 OrElse computationExec > 7 Then
                computationExec = autoExec
                If computationExec < 1 OrElse computationExec > 7 Then computationExec = 1
            End If
        Else
            computationExec = 8
        End If

        If depMismatch Then
            computationDp = 5
        ElseIf cbAddDisbursementDepositFeeOrderRelease IsNot Nothing AndAlso cbAddDisbursementDepositFeeOrderRelease.Checked Then
            computationDp = 0
        ElseIf cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked Then
            computationDp = _lastDepCode
            If computationDp < 1 OrElse computationDp > 4 Then
                computationDp = autoDp
                If computationDp < 1 OrElse computationDp > 4 Then computationDp = 1
            End If
        Else
            computationDp = 5
        End If

        '=========================================================
        ' Parent/Header insert
        '=========================================================
        Dim sqlDisbHeader As String =
"INSERT INTO test_main_nlrc_db.new_sl_disbursement
(
    new_sl_records_pointer,
    dv_date,
    total_amount_available,
    exec_basis,
    total_exec_fee,
    computation_exec,
    dep_basis,
    total_deposit_fee,
    computation_dp,
    is_adjustment,
    created_by,
    created_at
)
VALUES
(
    @rec_id,
    @dv_date,
    @total_amount_available,
    @exec_basis,
    @total_exec_fee,
    @computation_exec,
    @dep_basis,
    @total_deposit_fee,
    @computation_dp,
    0,
    @created_by,
    CURRENT_TIMESTAMP
);"

        '=========================================================
        ' Child/Group insert
        '=========================================================
        Dim sqlDisbGroup As String =
"INSERT INTO test_main_nlrc_db.new_sl_disbursement_group
(
    disbursement_pointer,
    PAYEE,
    dv_ref_no,
    amount,
    percentage,
    amount_available,
    exec_fee,
    deposit_fee,
    tax,
    created_by,
    created_at
)
VALUES
(
    @disbursement_pointer,
    @payee,
    @dv_ref_no,
    @amount,
    @percentage,
    @amount_available,
    @exec_fee,
    @deposit_fee,
    @tax,
    @created_by,
    CURRENT_TIMESTAMP
);"

        '=========================================================
        ' Mapping insert
        '=========================================================
        Dim sqlMap As String =
"INSERT INTO test_main_nlrc_db.new_sl_db_rec
(
    disbursement_pointer,
    receipt_pointer
)
VALUES
(
    @disb_group_ptr,
    @receipt_ptr
);"

        Try
            Using conn As New MySqlConnection(connStr)
                conn.Open()

                Using tx As MySqlTransaction = conn.BeginTransaction()
                    Try
                        Dim inserted As Integer = 0
                        Dim parentDisbursementPtr As Long = 0

                        '=====================================================
                        ' 1) Insert parent/header row
                        '=====================================================
                        Using cmdHeader As New MySqlCommand(sqlDisbHeader, conn, tx)
                            cmdHeader.Parameters.Add("@rec_id", MySqlDbType.Int32).Value = recId
                            cmdHeader.Parameters.Add("@dv_date", MySqlDbType.Date).Value = dvDate.Date
                            cmdHeader.Parameters.Add("@total_amount_available", MySqlDbType.Decimal).Value = totalAmountAvailable
                            cmdHeader.Parameters.Add("@exec_basis", MySqlDbType.Decimal).Value = execBasis
                            cmdHeader.Parameters.Add("@total_exec_fee", MySqlDbType.Decimal).Value = totalExecFee
                            cmdHeader.Parameters.Add("@computation_exec", MySqlDbType.Int32).Value = computationExec
                            cmdHeader.Parameters.Add("@dep_basis", MySqlDbType.Decimal).Value = depBasis
                            cmdHeader.Parameters.Add("@total_deposit_fee", MySqlDbType.Decimal).Value = totalDepositFee
                            cmdHeader.Parameters.Add("@computation_dp", MySqlDbType.Int32).Value = computationDp
                            cmdHeader.Parameters.Add("@created_by", MySqlDbType.Int32).Value = createdBy

                            cmdHeader.ExecuteNonQuery()
                            parentDisbursementPtr = cmdHeader.LastInsertedId
                        End Using

                        If parentDisbursementPtr <= 0 Then
                            tx.Rollback()
                            Return "ERROR: Failed to get inserted disbursement header pointer."
                        End If

                        '=====================================================
                        ' 2) Insert dynamic group rows
                        '=====================================================
                        Using cmdGroup As New MySqlCommand(sqlDisbGroup, conn, tx),
                          cmdMap As New MySqlCommand(sqlMap, conn, tx)

                            cmdGroup.Parameters.Add("@disbursement_pointer", MySqlDbType.Int32)
                            cmdGroup.Parameters.Add("@payee", MySqlDbType.VarChar)
                            cmdGroup.Parameters.Add("@dv_ref_no", MySqlDbType.VarChar)
                            cmdGroup.Parameters.Add("@amount", MySqlDbType.Decimal)
                            cmdGroup.Parameters.Add("@percentage", MySqlDbType.VarChar)
                            cmdGroup.Parameters.Add("@amount_available", MySqlDbType.Decimal)
                            cmdGroup.Parameters.Add("@exec_fee", MySqlDbType.Decimal)
                            cmdGroup.Parameters.Add("@deposit_fee", MySqlDbType.Decimal)
                            cmdGroup.Parameters.Add("@tax", MySqlDbType.Decimal)
                            cmdGroup.Parameters.Add("@created_by", MySqlDbType.Int32)

                            cmdMap.Parameters.Add("@disb_group_ptr", MySqlDbType.Int32)
                            cmdMap.Parameters.Add("@receipt_ptr", MySqlDbType.Int32)

                            For Each r In rows
                                If r Is Nothing Then Continue For
                                If String.IsNullOrWhiteSpace(r.Payee) AndAlso String.IsNullOrWhiteSpace(r.DvNo) Then Continue For

                                cmdGroup.Parameters("@disbursement_pointer").Value = CInt(parentDisbursementPtr)
                                cmdGroup.Parameters("@payee").Value = If(r.Payee, "")
                                cmdGroup.Parameters("@dv_ref_no").Value = If(r.DvNo, "")
                                cmdGroup.Parameters("@amount").Value = Math.Round(r.Amount, 2, MidpointRounding.AwayFromZero)
                                cmdGroup.Parameters("@percentage").Value = If(r.Percentage, "")
                                cmdGroup.Parameters("@amount_available").Value = Math.Round(r.AmountAvailable, 2, MidpointRounding.AwayFromZero)
                                cmdGroup.Parameters("@exec_fee").Value = Math.Round(r.ExecFee, 2, MidpointRounding.AwayFromZero)
                                cmdGroup.Parameters("@deposit_fee").Value = Math.Round(r.DepositFee, 2, MidpointRounding.AwayFromZero)
                                cmdGroup.Parameters("@tax").Value = Math.Round(r.Tax, 2, MidpointRounding.AwayFromZero)
                                cmdGroup.Parameters("@created_by").Value = createdBy

                                cmdGroup.ExecuteNonQuery()

                                For Each receiptPtr As Integer In receiptPointers
                                    If receiptPtr <= 0 Then Continue For

                                    cmdMap.Parameters("@disb_group_ptr").Value = CInt(parentDisbursementPtr)
                                    cmdMap.Parameters("@receipt_ptr").Value = receiptPtr
                                    cmdMap.ExecuteNonQuery()
                                Next

                                inserted += 1
                            Next
                        End Using

                        If inserted = 0 Then
                            tx.Rollback()
                            Return "ERROR: No valid group rows inserted."
                        End If

                        tx.Commit()
                        Return "SUCCESS"

                    Catch ex As Exception
                        Try : tx.Rollback() : Catch : End Try
                        Return "ERROR: " & ex.Message
                    End Try
                End Using
            End Using

        Catch ex As Exception
            Return "ERROR: " & ex.Message
        End Try
    End Function

    Private Sub ResolveAutoFeeFlags(ByRef autoExec As Integer, ByRef autoDp As Integer)
        autoExec = 8   'default when BOTH execution checkboxes are unchecked
        autoDp = 5     'default when BOTH deposit checkboxes are unchecked

        '=========================
        ' EXECUTION FEE
        '=========================
        If cbAddDisbursementExecutionFeeOrderRelease IsNot Nothing AndAlso cbAddDisbursementExecutionFeeOrderRelease.Checked Then
            autoExec = 0

        ElseIf cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked Then
            autoExec = _lastExecCode

        ElseIf cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked Then
            autoExec = _lastExecCode

        Else
            autoExec = 8
        End If

        '=========================
        ' DEPOSIT FEE
        '=========================
        If cbAddDisbursementDepositFeeOrderRelease IsNot Nothing AndAlso cbAddDisbursementDepositFeeOrderRelease.Checked Then
            autoDp = 0

        ElseIf cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked Then
            autoDp = _lastDepCode

        ElseIf cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked Then
            autoDp = _lastDepCode

        Else
            autoDp = 5
        End If
    End Sub

    Private Sub pbAddDisbursementExecCompute_Click(sender As Object, e As EventArgs) Handles pbAddDisbursementExecCompute.Click
        'VALIDATION
        If cbAddDisbursementBoth Is Nothing OrElse cbAddDisbursementExecutionFee Is Nothing Then Exit Sub
        If tbAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub

        Dim allowExec As Boolean =
        (cbAddDisbursementBoth.Checked) OrElse
        (cbAddDisbursementExecutionFee.Checked)

        If Not allowExec Then
            MessageBox.Show("Execution Fee auto-computation is not enabled.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(tbAddDisbursementTotalExecutionFee.Text) Then
            RecomputeSelectedFeeTotalsFromBasis()
        End If

        ShowSupportingComputationPreview_ExecOnly()
    End Sub

    Private Sub pbAddDisbursementDepCompute_Click(sender As Object, e As EventArgs) Handles pbAddDisbursementDepCompute.Click
        'VALIDATION
        If cbAddDisbursementBoth Is Nothing OrElse cbAddDisbursementDepositFee Is Nothing Then Exit Sub
        If tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub

        Dim allowDep As Boolean =
        (cbAddDisbursementBoth.Checked) OrElse
        (cbAddDisbursementDepositFee.Checked)

        If Not allowDep Then
            MessageBox.Show("Deposit Fee auto-computation is not enabled.", "Validation",
                        MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(tbAddDisbursementTotalDepositFee.Text) Then
            RecomputeSelectedFeeTotalsFromBasis()
        End If

        ShowSupportingComputationPreview_DepOnly()
    End Sub

    Private Sub ShowSupportingComputationPreview_ExecOnly()
        'VALIDATION
        If tbAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub
        If tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub

        Dim basisLabel As String = ""
        Dim basisAmount As Decimal = GetCurrentExecutionFeePreviewBasis(basisLabel)
        If basisAmount < 0D Then basisAmount = 0D

        Dim execFee As Decimal = ReadDecimalFromTextBox(tbAddDisbursementTotalExecutionFee)
        Dim depFee As Decimal = ReadDecimalFromTextBox(tbAddDisbursementTotalDepositFee)

        If execFee < 0D Then execFee = 0D
        If depFee < 0D Then depFee = 0D

        Dim execUsesIndependent As Boolean = True
        If cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked Then
            execUsesIndependent = False
        End If

        Using dlg As New SupportingComputationPreviewDialog(
        ownerForm:=Me,
        basisAmount:=basisAmount,
        execFee:=execFee,
        depFee:=depFee,
        showExec:=True,
        showDep:=False,
        basisLabel:=basisLabel,
        execUsesIndependent:=execUsesIndependent,
        depUsesIndependent:=False,
        execPerOrderPrompt:=_manualExecPerOrder,
        depPerOrderPrompt:=_manualDepPerOrder
    )
            dlg.ShowDialog(Me)
        End Using
    End Sub

    Private Sub ShowSupportingComputationPreview_DepOnly()
        'VALIDATION
        If tbAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub
        If tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub

        Dim basisLabel As String = ""
        Dim basisAmount As Decimal = GetCurrentDepositFeePreviewBasis(basisLabel)
        If basisAmount < 0D Then basisAmount = 0D

        Dim execFee As Decimal = ReadDecimalFromTextBox(tbAddDisbursementTotalExecutionFee)
        Dim depFee As Decimal = ReadDecimalFromTextBox(tbAddDisbursementTotalDepositFee)

        If execFee < 0D Then execFee = 0D
        If depFee < 0D Then depFee = 0D

        Dim depUsesIndependent As Boolean = True
        If cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked Then
            depUsesIndependent = False
        End If

        Using dlg As New SupportingComputationPreviewDialog(
        ownerForm:=Me,
        basisAmount:=basisAmount,
        execFee:=execFee,
        depFee:=depFee,
        showExec:=False,
        showDep:=True,
        basisLabel:=basisLabel,
        execUsesIndependent:=False,
        depUsesIndependent:=depUsesIndependent,
        execPerOrderPrompt:=_manualExecPerOrder,
        depPerOrderPrompt:=_manualDepPerOrder
    )
            dlg.ShowDialog(Me)
        End Using
    End Sub

    Private Sub ShowSupportingComputationPreview(showExec As Boolean, showDep As Boolean)
        'VALIDATION
        If Not showExec AndAlso Not showDep Then Exit Sub

        If tbAddDisbursementTotalExecutionFee Is Nothing Then
            MessageBox.Show("tbAddDisbursementTotalExecutionFee not found.", "Validation",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If tbAddDisbursementTotalDepositFee Is Nothing Then
            MessageBox.Show("tbAddDisbursementTotalDepositFee not found.", "Validation",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sourceName As String = ""
        Dim basisAmount As Decimal = GetComputeBasisAmount(sourceName)
        If basisAmount < 0D Then basisAmount = 0D

        Dim execFee As Decimal = ReadDecimalFromTextBox(tbAddDisbursementTotalExecutionFee)
        Dim depFee As Decimal = ReadDecimalFromTextBox(tbAddDisbursementTotalDepositFee)

        Dim execUsesIndependent As Boolean = False
        Dim depUsesIndependent As Boolean = False

        If cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked Then
            execUsesIndependent = False
            depUsesIndependent = False
        Else
            If cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked Then
                execUsesIndependent = True
            End If

            If cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked Then
                depUsesIndependent = True
            End If
        End If

        Using dlg As New SupportingComputationPreviewDialog(
        ownerForm:=Me,
        basisAmount:=basisAmount,
        execFee:=execFee,
        depFee:=depFee,
        showExec:=showExec,
        showDep:=showDep,
        basisLabel:=sourceName,
        execUsesIndependent:=execUsesIndependent,
        depUsesIndependent:=depUsesIndependent,
        execPerOrderPrompt:=_manualExecPerOrder,
        depPerOrderPrompt:=_manualDepPerOrder
    )
            dlg.ShowDialog(Me)
        End Using
    End Sub

    Public Class SupportingComputationPreviewDialog
        Inherits Form

        Private ReadOnly _ownerForm As Homev2
        Private ReadOnly _basisAmount As Decimal
        Private ReadOnly _execFee As Decimal
        Private ReadOnly _depFee As Decimal
        Private ReadOnly _showExec As Boolean
        Private ReadOnly _showDep As Boolean
        Private ReadOnly _basisLabel As String
        Private ReadOnly _execUsesIndependent As Boolean
        Private ReadOnly _depUsesIndependent As Boolean
        Private ReadOnly _execPerOrderPrompt As Boolean
        Private ReadOnly _depPerOrderPrompt As Boolean

        Private ReadOnly pnlCanvas As New Panel()
        Private ReadOnly lblInfo As New Label()
        Private ReadOnly btnClose As New Button()

        Public Sub New(ownerForm As Homev2,
                   basisAmount As Decimal,
                   execFee As Decimal,
                   depFee As Decimal,
                   showExec As Boolean,
                   showDep As Boolean,
                   basisLabel As String,
                   execUsesIndependent As Boolean,
                   depUsesIndependent As Boolean,
                   execPerOrderPrompt As Boolean,
                   depPerOrderPrompt As Boolean)

            If ownerForm Is Nothing Then Throw New ArgumentNullException(NameOf(ownerForm))

            _ownerForm = ownerForm
            _basisAmount = Math.Max(0D, basisAmount)
            _execFee = Math.Max(0D, execFee)
            _depFee = Math.Max(0D, depFee)
            _showExec = showExec
            _showDep = showDep
            _basisLabel = If(basisLabel, "").Trim()
            _execUsesIndependent = execUsesIndependent
            _depUsesIndependent = depUsesIndependent
            _execPerOrderPrompt = execPerOrderPrompt
            _depPerOrderPrompt = depPerOrderPrompt

            BuildUI()
        End Sub

        Private Sub BuildUI()
            Me.Text = "Supporting Computation Preview"
            Me.StartPosition = FormStartPosition.CenterParent
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.Width = 980
            Me.Height = 720
            Me.BackColor = Color.White

            lblInfo.Left = 12
            lblInfo.Top = 12
            lblInfo.Width = 930
            lblInfo.Height = 32
            lblInfo.Font = New Font("Tahoma", 9.0F, FontStyle.Bold)
            lblInfo.Text = $"Basis: {_basisLabel}    Amount: {_basisAmount:N2}"

            pnlCanvas.Left = 12
            pnlCanvas.Top = 50
            pnlCanvas.Width = 940
            pnlCanvas.Height = 580
            pnlCanvas.BorderStyle = BorderStyle.FixedSingle
            pnlCanvas.BackColor = Color.White

            btnClose.Text = "Close"
            btnClose.Width = 140
            btnClose.Height = 32
            btnClose.Left = 812
            btnClose.Top = 640
            btnClose.DialogResult = DialogResult.OK

            AddHandler pnlCanvas.Paint, AddressOf pnlCanvas_Paint

            Me.Controls.Add(lblInfo)
            Me.Controls.Add(pnlCanvas)
            Me.Controls.Add(btnClose)

            Me.AcceptButton = btnClose
            Me.CancelButton = btnClose
        End Sub

        Private Sub pnlCanvas_Paint(sender As Object, e As PaintEventArgs)
            If e Is Nothing OrElse e.Graphics Is Nothing Then Exit Sub
            If pnlCanvas Is Nothing Then Exit Sub

            Dim g As Graphics = e.Graphics
            g.Clear(Color.White)
            g.SmoothingMode = Drawing2D.SmoothingMode.AntiAlias
            g.TextRenderingHint = Drawing.Text.TextRenderingHint.ClearTypeGridFit

            Dim fontTitle As New Font("Tahoma", 10.0F, FontStyle.Bold)
            Dim fontBody As New Font("Tahoma", 9.0F, FontStyle.Regular)

            Dim areaLeft As Integer = 24
            Dim topY As Integer = 24
            Dim areaWidth As Integer = pnlCanvas.ClientSize.Width - 48

            If areaWidth <= 0 Then Exit Sub

            _ownerForm.DrawSupportingComputationBlocks_Flexible(
            g:=g,
            areaLeft:=areaLeft,
            topY:=topY,
            areaWidth:=areaWidth,
            totalCollection:=_basisAmount,
            execFee:=_execFee,
            depFee:=_depFee,
            showExec:=_showExec,
            showDep:=_showDep,
            fontTitle:=fontTitle,
            fontBody:=fontBody,
            execUsesIndependent:=_execUsesIndependent,
            depUsesIndependent:=_depUsesIndependent,
            execPerOrderPrompt:=_execPerOrderPrompt,
            depPerOrderPrompt:=_depPerOrderPrompt
        )
        End Sub
    End Class

    '=========================================================
    ' AUTO-COMMA FORMATTER FOR MONEY/NUMBER TEXTBOXES
    '=========================================================
    Private _numericFormatGuard As Boolean = False

    Private Sub NumericCommaTextBox_TextChanged(sender As Object, e As EventArgs)
        If _numericFormatGuard Then Exit Sub

        Dim tb As TextBox = TryCast(sender, TextBox)
        If tb Is Nothing Then Exit Sub
        If Not tb.Focused Then Exit Sub

        FormatNumericTextBoxWithCommas(tb)
    End Sub

    Private Sub FormatNumericTextBoxWithCommas(tb As TextBox)
        'VALIDATION
        If tb Is Nothing Then Exit Sub

        Dim originalText As String = If(tb.Text, "")
        If originalText = "" Then Exit Sub

        'Remember if user ends with dot
        Dim endsWithDot As Boolean = originalText.EndsWith(".")

        'Count digits before caret so we can restore caret naturally
        Dim originalSel As Integer = tb.SelectionStart
        Dim digitsBeforeCaret As Integer = CountDigits(LeftSafe(originalText, originalSel))

        'Keep only digits and first decimal point
        Dim cleaned As String = CleanNumericInput(originalText)
        If cleaned = "" Then
            _numericFormatGuard = True
            Try
                tb.Clear()
            Finally
                _numericFormatGuard = False
            End Try
            Exit Sub
        End If

        Dim intPart As String = cleaned
        Dim decPart As String = ""

        Dim dotIndex As Integer = cleaned.IndexOf("."c)
        If dotIndex >= 0 Then
            intPart = cleaned.Substring(0, dotIndex)
            decPart = cleaned.Substring(dotIndex + 1)
        End If

        If intPart = "" Then intPart = "0"

        Dim intValue As Decimal
        If Not Decimal.TryParse(intPart, Globalization.NumberStyles.Any, Globalization.CultureInfo.InvariantCulture, intValue) Then
            Exit Sub
        End If

        Dim formattedInt As String = intValue.ToString("#,##0", Globalization.CultureInfo.InvariantCulture)

        Dim finalText As String = formattedInt
        If dotIndex >= 0 Then
            finalText &= "." & decPart
        ElseIf endsWithDot Then
            finalText &= "."
        End If

        If tb.Text = finalText Then Exit Sub

        _numericFormatGuard = True
        Try
            tb.Text = finalText

            'Restore caret based on digit count
            Dim newCaret As Integer = FindCaretFromDigitCount(finalText, digitsBeforeCaret, endsWithDot, originalSel)
            If newCaret < 0 Then newCaret = 0
            If newCaret > tb.TextLength Then newCaret = tb.TextLength
            tb.SelectionStart = newCaret
        Finally
            _numericFormatGuard = False
        End Try
    End Sub

    Private Function CleanNumericInput(text As String) As String
        If String.IsNullOrWhiteSpace(text) Then Return ""

        Dim sb As New System.Text.StringBuilder()
        Dim hasDot As Boolean = False

        For Each ch As Char In text
            If Char.IsDigit(ch) Then
                sb.Append(ch)
            ElseIf ch = "."c AndAlso Not hasDot Then
                sb.Append(ch)
                hasDot = True
            End If
        Next

        Return sb.ToString()
    End Function

    Private Function CountDigits(text As String) As Integer
        If String.IsNullOrEmpty(text) Then Return 0

        Dim n As Integer = 0
        For Each ch As Char In text
            If Char.IsDigit(ch) Then n += 1
        Next
        Return n
    End Function

    Private Function FindCaretFromDigitCount(text As String, digitCount As Integer, endsWithDot As Boolean, oldSel As Integer) As Integer
        If String.IsNullOrEmpty(text) Then Return 0
        If digitCount <= 0 Then
            If endsWithDot AndAlso text.EndsWith(".") Then Return text.Length
            Return 0
        End If

        Dim seenDigits As Integer = 0
        For i As Integer = 0 To text.Length - 1
            If Char.IsDigit(text(i)) Then
                seenDigits += 1
                If seenDigits >= digitCount Then
                    Return i + 1
                End If
            End If
        Next

        Return text.Length
    End Function

    Private Sub WireNumericCommaFormatting()
        WireNumericCommaHandler(tbAddDisbursementAmount1)
        WireNumericCommaHandler(tbAddDisbursementAmountAvailable1)
        WireNumericCommaHandler(tbAddDisbursementExecutionFee1)
        WireNumericCommaHandler(tbAddDisbursementDepositFee1)
        WireNumericCommaHandler(tbAddDisbursementWithholdingTax1)
        WireNumericCommaHandler(tbAddDisbursementNetRelease1)

        WireNumericCommaHandler(tbAddCollectionAmount1)
        WireNumericCommaHandler(tbAddCollectionBankCharges1)
        WireNumericCommaHandler(tbAddCollectionConversion1)

        WireNumericCommaHandler(tbAddDisbursementTotalAmountAvailable)
        WireNumericCommaHandler(tbAddDisbursementTotalExecutionFee)
        WireNumericCommaHandler(tbAddDisbursementTotalDepositFee)
    End Sub

    Private Sub WireNumericCommaHandler(tb As TextBox)
        'VALIDATION
        If tb Is Nothing Then Exit Sub

        RemoveHandler tb.TextChanged, AddressOf NumericCommaTextBox_TextChanged
        AddHandler tb.TextChanged, AddressOf NumericCommaTextBox_TextChanged
    End Sub

    Private Function LeftSafe(text As String, length As Integer) As String
        If text Is Nothing Then Return ""
        If length <= 0 Then Return ""
        If length >= text.Length Then Return text
        Return text.Substring(0, length)
    End Function

    Private Function GetSelectedReceiptPointersForDisbursement() As List(Of Integer)
        If _selectedOPORReceiptIds Is Nothing OrElse _selectedOPORReceiptIds.Count = 0 Then
            Return New List(Of Integer)()
        End If
        Return _selectedOPORReceiptIds.ToList()
    End Function

    '=========================================================
    ' HELPERS (VALIDATED)
    '=========================================================
    Private Function ToDecimalSafe(value As String) As Decimal
        If value Is Nothing Then Return 0D
        Dim s As String = value.Trim().Replace(",", "")
        If s = "" Then Return 0D

        Dim d As Decimal
        If Decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, d) Then Return d
        If Decimal.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, d) Then Return d
        Return 0D
    End Function

    Private _amountAvailableLimitPromptShown As Boolean = False
    Private _suppressAddDisbursementValidationPrompt As Boolean = False
    Private _isClosingAddDisbursement As Boolean = False
    Private _isSavingAddDisbursement As Boolean = False

    Private Function IsAddDisbursementAmountAvailableInvalid(
    ByRef allowedTotalAvail As Decimal,
    ByRef currentTotalAvail As Decimal
) As Boolean

        allowedTotalAvail = 0D
        currentTotalAvail = 0D

        If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
            allowedTotalAvail = ToDecimalSafe(tbAddDisbursementTotalAmountAvailable.Text)
            If allowedTotalAvail < 0D Then allowedTotalAvail = 0D
        End If

        If pnlAddDisbursementRows Is Nothing Then Return False

        For Each idx In GetDisbursementRowIndices(pnlAddDisbursementRows)
            Dim avTb = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)
            If avTb Is Nothing Then Continue For
            currentTotalAvail += ToDecimalSafe(avTb.Text)
        Next

        Return currentTotalAvail > allowedTotalAvail
    End Function

    Private _updateDisbTotalsReentryGuard As Boolean = False

    Private Sub UpdateAddDisbursementTotals(Optional showValidationPrompt As Boolean = True)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        Dim totalAmount As Decimal = 0D
        Dim totalPct As Decimal = 0D
        Dim totalAvail As Decimal = 0D
        Dim totalExec As Decimal = 0D
        Dim totalDep As Decimal = 0D
        Dim totalTax As Decimal = 0D
        Dim totalNet As Decimal = 0D

        Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)
        If indices Is Nothing OrElse indices.Count = 0 Then
            SetDisbursementTotalLabels(0D, 0D, 0D, 0D, 0D, 0D, 0D)

            If btnAddDisbursementSubmit IsNot Nothing Then
                btnAddDisbursementSubmit.Enabled = True
            End If

            _amountAvailableLimitPromptShown = False
            ApplyDisbursementFeeEntryRules()
            ApplyDisbursementFeeTotalLabelColors()
            Exit Sub
        End If

        For Each idx In indices
            Dim amtTb = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{idx}"), TextBox)
            Dim pctTb = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPercentage{idx}"), TextBox)
            Dim avTb = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)
            Dim exTb = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{idx}"), TextBox)
            Dim depTb = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{idx}"), TextBox)
            Dim taxTb = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)
            Dim netTb = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementNetRelease{idx}"), TextBox)

            Dim amt As Decimal = If(amtTb Is Nothing, 0D, ToDecimalSafe(amtTb.Text))
            Dim pct As Decimal = If(pctTb Is Nothing, 0D, ToDecimalSafe(pctTb.Text))
            Dim avl As Decimal = If(avTb Is Nothing, 0D, ToDecimalSafe(avTb.Text))
            Dim exf As Decimal = If(exTb Is Nothing, 0D, ToDecimalSafe(exTb.Text))
            Dim dep As Decimal = If(depTb Is Nothing, 0D, ToDecimalSafe(depTb.Text))
            Dim tax As Decimal = If(taxTb Is Nothing, 0D, ToDecimalSafe(taxTb.Text))
            Dim net As Decimal = If(netTb Is Nothing, 0D, ToDecimalSafe(netTb.Text))

            totalAmount += amt
            totalPct += pct
            totalAvail += avl
            totalExec += exf
            totalDep += dep
            totalTax += tax
            totalNet += net
        Next

        totalAmount = Math.Round(totalAmount, 2, MidpointRounding.AwayFromZero)
        totalPct = Math.Round(totalPct, 3, MidpointRounding.AwayFromZero)
        totalAvail = Math.Round(totalAvail, 2, MidpointRounding.AwayFromZero)
        totalExec = Math.Round(totalExec, 2, MidpointRounding.AwayFromZero)
        totalDep = Math.Round(totalDep, 2, MidpointRounding.AwayFromZero)
        totalTax = Math.Round(totalTax, 2, MidpointRounding.AwayFromZero)
        totalNet = Math.Round(totalNet, 2, MidpointRounding.AwayFromZero)

        SetDisbursementTotalLabels(totalAmount, totalPct, totalAvail, totalExec, totalDep, totalTax, totalNet)

        _amountAvailableLimitPromptShown = False

        ApplyDisbursementFeeEntryRules()
        ApplyDisbursementFeeTotalLabelColors()
    End Sub
    Private Sub UpdateAddDisbursementTotalsSilent()
        Dim oldSuppress As Boolean = _suppressAddDisbursementValidationPrompt
        _suppressAddDisbursementValidationPrompt = True
        Try
            UpdateAddDisbursementTotals(False)
        Finally
            _suppressAddDisbursementValidationPrompt = oldSuppress
        End Try
    End Sub

    Private Sub SetDisbursementTotalLabels(totalAmount As Decimal,
                                      totalPct As Decimal,
                                      totalAvail As Decimal,
                                      totalExec As Decimal,
                                      totalDep As Decimal,
                                      totalTax As Decimal,
                                      totalNet As Decimal)
        'VALIDATION
        If lblAddDisbursementTotalAmount IsNot Nothing Then lblAddDisbursementTotalAmount.Text = totalAmount.ToString("N2")
        If lblAddDisbursementTotalPercentage IsNot Nothing Then lblAddDisbursementTotalPercentage.Text = totalPct.ToString("N2")
        If lblAddDisbursementTotalAmountAvailable IsNot Nothing Then lblAddDisbursementTotalAmountAvailable.Text = totalAvail.ToString("N2")
        If lblAddDisbursementTotalExecutionFee IsNot Nothing Then lblAddDisbursementTotalExecutionFee.Text = totalExec.ToString("N2")
        If lblAddDisbursementTotalDepositFee IsNot Nothing Then lblAddDisbursementTotalDepositFee.Text = totalDep.ToString("N2")
        If lblAddDisbursementTotalWithholdingTax IsNot Nothing Then lblAddDisbursementTotalWithholdingTax.Text = totalTax.ToString("N2")
        If lblAddDisbursementTotalNetRelease IsNot Nothing Then lblAddDisbursementTotalNetRelease.Text = totalNet.ToString("N2")
    End Sub

    '=========================================================
    ' HOOK IT UP: call UpdateAddDisbursementTotals() when values change
    '=========================================================

    'Call this once (e.g., Form Load or after you create dynamic controls)


    Public Sub UpdateDisbursementTotalCollectionFromDb(recId As Integer)
        'VALIDATION
        If recId <= 0 Then Exit Sub
        If String.IsNullOrWhiteSpace(ms_connection2) Then Exit Sub

        Dim sql As String =
"SELECT IFNULL(SUM(col.amount), 0) AS total_amount
 FROM test_main_nlrc_db.new_sl_collection col
 WHERE col.sl_records_pointer = @rec_id;"

        Try
            Dim total As Decimal = 0D

            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.Add("@rec_id", MySqlDbType.Int32).Value = recId
                    Dim obj = cmd.ExecuteScalar()
                    If obj IsNot Nothing AndAlso obj IsNot DBNull.Value Then
                        Decimal.TryParse(obj.ToString(), total)
                    End If
                End Using
            End Using

            Dim valueText As String = total.ToString("N2")

            '✅ Write to NEW labels (value only)
            If lblDisbursementTotalCollection1 IsNot Nothing Then lblDisbursementTotalCollection1.Text = valueText
            If lblLedgerTotalCollection1 IsNot Nothing Then lblLedgerTotalCollection1.Text = valueText

        Catch ex As Exception
            MessageBox.Show("Error computing Total Collection: " & ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub DisbursementTotals_TextChanged(sender As Object, e As EventArgs)
        UpdateAddDisbursementTotals()
    End Sub

    Private Sub dtpAddDisbursementDVDate_ValueChanged(sender As Object, e As EventArgs) Handles dtpAddDisbursementDVDate.ValueChanged
        ApplyDvNoPrefixToAllRows()
    End Sub

    Private Sub ApplyDvNoPrefixToAllRows()
        'VALIDATION
        If dtpAddDisbursementDVDate Is Nothing Then Exit Sub
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        Dim d As DateTime = dtpAddDisbursementDVDate.Value.Date
        If d.Year < 1900 OrElse d.Year > 2100 Then Exit Sub

        Dim prefix As String = d.ToString("yyyy-MM-") '✅ "2026-02-"

        Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)
        If indices Is Nothing OrElse indices.Count = 0 Then Exit Sub

        For Each idx In indices
            Dim tb As TextBox = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDVNo{idx}"), TextBox)
            If tb Is Nothing Then Continue For

            Dim current As String = If(tb.Text, "").Trim()

            'If blank OR already has the same prefix -> force prefix (keep suffix if any)
            If current = "" OrElse current.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) Then
                tb.Text = prefix
                tb.SelectionStart = tb.TextLength
                Continue For
            End If

            'If it has an old yyyy-MM- prefix, replace it with the new one
            If current.Length >= 8 AndAlso Char.IsDigit(current(0)) AndAlso Char.IsDigit(current(1)) AndAlso
           Char.IsDigit(current(2)) AndAlso Char.IsDigit(current(3)) AndAlso current(4) = "-"c AndAlso
           Char.IsDigit(current(5)) AndAlso Char.IsDigit(current(6)) AndAlso current(7) = "-"c Then

                Dim suffix As String = current.Substring(8) 'keep whatever user typed after yyyy-MM-
                tb.Text = prefix & suffix
                tb.SelectionStart = tb.TextLength
            Else
                'No recognizable prefix -> only set prefix when blank (don’t overwrite custom dv no)
                'If you WANT to always force prefix regardless, remove this Else block and just set tb.Text = prefix
            End If
        Next
    End Sub

    Private _isDistributingEqually As Boolean = False

    Private Sub btnAddDisbursementDistributeEqually_Click(sender As Object, e As EventArgs) Handles btnAddDisbursementDistributeEqually.Click
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then
            MessageBox.Show("pnlAddDisbursementRows not found.", "Validation",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)
        If indices Is Nothing OrElse indices.Count = 0 Then
            MessageBox.Show("No disbursement rows found to distribute.", "Validation",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' INCLUDE ROW 1
        Dim targetIndices As List(Of Integer) =
        indices.OrderBy(Function(x) x).ToList()

        If targetIndices Is Nothing OrElse targetIndices.Count = 0 Then
            MessageBox.Show("No rows found to distribute.", "Validation",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim n As Integer = targetIndices.Count
        If n <= 0 Then Exit Sub

        'STRICT BASE = REMAINING AMOUNT ONLY
        If lblAddDisbursementRemainingAmount Is Nothing Then
            MessageBox.Show("lblAddDisbursementRemainingAmount not found.", "Validation",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim remainingAmount As Decimal = ParseMoneyFromRemainingLabel(lblAddDisbursementRemainingAmount)
        remainingAmount = Math.Round(Math.Max(0D, remainingAmount), 2, MidpointRounding.AwayFromZero)

        If remainingAmount <= 0D Then
            MessageBox.Show("Remaining Amount must be greater than 0.", "Validation",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'TOTAL AVAILABLE SOURCE
        Dim totalAvailable As Decimal = 0D
        If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
            totalAvailable = ToDecimalSafe(tbAddDisbursementTotalAmountAvailable.Text)
        ElseIf lblAddDisbursementTotalAmountAvailable IsNot Nothing Then
            totalAvailable = ToDecimalSafe(lblAddDisbursementTotalAmountAvailable.Text)
        Else
            MessageBox.Show("Total Amount Available control not found.", "Validation",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        totalAvailable = Math.Round(Math.Max(0D, totalAvailable), 2, MidpointRounding.AwayFromZero)

        'Totals for Execution Fee & Deposit Fee
        If tbAddDisbursementTotalExecutionFee Is Nothing Then
            MessageBox.Show("tbAddDisbursementTotalExecutionFee not found.", "Validation",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If tbAddDisbursementTotalDepositFee Is Nothing Then
            MessageBox.Show("tbAddDisbursementTotalDepositFee not found.", "Validation",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim totalExecFee As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAddDisbursementTotalExecutionFee.Text)), 2, MidpointRounding.AwayFromZero)
        Dim totalDepFee As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAddDisbursementTotalDepositFee.Text)), 2, MidpointRounding.AwayFromZero)

        Dim confirm = MessageBox.Show(
        $"Distribute equally across {n} row(s) using Remaining Amount = {remainingAmount:N2}?",
        "Confirm Distribution",
        MessageBoxButtons.YesNo,
        MessageBoxIcon.Question)

        If confirm <> DialogResult.Yes Then Exit Sub

        Dim shareAmount As Decimal = Math.Round(remainingAmount / n, 2, MidpointRounding.AwayFromZero)
        Dim shareAvailable As Decimal = Math.Round(totalAvailable / n, 2, MidpointRounding.AwayFromZero)
        Dim shareExec As Decimal = Math.Round(totalExecFee / n, 2, MidpointRounding.AwayFromZero)
        Dim shareDep As Decimal = Math.Round(totalDepFee / n, 2, MidpointRounding.AwayFromZero)
        Dim pctShare As Decimal = Math.Round(100D / n, 3, MidpointRounding.AwayFromZero)

        Dim sumAmount As Decimal = 0D
        Dim sumAvailable As Decimal = 0D
        Dim sumExec As Decimal = 0D
        Dim sumDep As Decimal = 0D
        Dim sumPct As Decimal = 0D

        _isDistributingEqually = True
        _amtRecalcGuard = True
        _pctRecalcGuard = True
        _availRecalcGuard = True

        Try
            For i As Integer = 0 To n - 1
                Dim idx As Integer = targetIndices(i)

                Dim amountVal As Decimal = shareAmount
                Dim availVal As Decimal = shareAvailable
                Dim execVal As Decimal = shareExec
                Dim depVal As Decimal = shareDep
                Dim pctVal As Decimal = pctShare

                If i = n - 1 Then
                    amountVal = Math.Round(remainingAmount - sumAmount, 2, MidpointRounding.AwayFromZero)
                    availVal = Math.Round(totalAvailable - sumAvailable, 2, MidpointRounding.AwayFromZero)
                    execVal = Math.Round(totalExecFee - sumExec, 2, MidpointRounding.AwayFromZero)
                    depVal = Math.Round(totalDepFee - sumDep, 2, MidpointRounding.AwayFromZero)
                    pctVal = Math.Round(100D - sumPct, 3, MidpointRounding.AwayFromZero)
                End If

                Dim tbAmt As TextBox = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{idx}"), TextBox)
                Dim tbPct As TextBox = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPercentage{idx}"), TextBox)
                Dim tbAvail As TextBox = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)
                Dim tbExec As TextBox = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{idx}"), TextBox)
                Dim tbDep As TextBox = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{idx}"), TextBox)
                Dim tbTax As TextBox = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)

                If tbAmt IsNot Nothing Then tbAmt.Text = amountVal.ToString("N2")
                If tbPct IsNot Nothing Then tbPct.Text = pctVal.ToString("N3")
                If tbAvail IsNot Nothing Then tbAvail.Text = availVal.ToString("N2")
                If tbExec IsNot Nothing Then tbExec.Text = execVal.ToString("N2")
                If tbDep IsNot Nothing Then tbDep.Text = depVal.ToString("N2")

                If tbTax IsNot Nothing Then
                    Dim cbWht = TryCast(FindOne(pnlAddDisbursementRows, $"cbAddDisbursementComputeWithholdingTax{idx}"), CheckBox)
                    If cbWht IsNot Nothing AndAlso cbWht.Checked Then
                        Dim wht As Decimal = Math.Round(availVal * 0.05D, 2, MidpointRounding.AwayFromZero)
                        tbTax.Text = wht.ToString("N2")
                    End If
                End If

                sumAmount += amountVal
                sumAvailable += availVal
                sumExec += execVal
                sumDep += depVal
                sumPct += pctVal
            Next
        Finally
            _amtRecalcGuard = False
            _pctRecalcGuard = False
            _availRecalcGuard = False
            _isDistributingEqually = False
        End Try

        For Each idx In targetIndices
            ComputeNetReleaseForRow(idx)
        Next

        UpdateAddDisbursementTotals()
        WireDisbursementWithholdingTaxAutoHandlers()
        ApplyDisbursementFeeEntryRules()
    End Sub

    '=========================================================
    ' % -> recompute row fields (guarded)
    '=========================================================
    Private _pctRecalcGuard As Boolean = False

    Private Sub WireDisbursementPercentageHandlers()
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For i As Integer = 1 To 500
            Dim tbPct = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPercentage{i}"), TextBox)
            If tbPct Is Nothing Then Exit For

            RemoveHandler tbPct.TextChanged, AddressOf DisbursementPercentage_TextChanged
            AddHandler tbPct.TextChanged, AddressOf DisbursementPercentage_TextChanged
        Next
    End Sub

    Private Sub DisbursementAmount_TextChanged(sender As Object, e As EventArgs)
        If _amtRecalcGuard Then Exit Sub
        If _pctRecalcGuard Then Exit Sub

        Dim tb = TryCast(sender, TextBox)
        If tb Is Nothing Then Exit Sub

        Dim suffix As String = tb.Name.Replace("tbAddDisbursementAmount", "").Trim()
        Dim idx As Integer
        If Not Integer.TryParse(suffix, idx) Then Exit Sub

        ' First update totals so lblAddDisbursementTotalAmount is current
        UpdateAddDisbursementTotals()

        ' Then recompute every row against the updated lblAddDisbursementTotalAmount
        If Me.IsHandleCreated Then
            Me.BeginInvoke(New MethodInvoker(Sub()
                                                 RecomputeAllDisbursementRowsFromCurrentTotal()
                                                 UpdateAddDisbursementTotals()
                                             End Sub))
        Else
            RecomputeAllDisbursementRowsFromCurrentTotal()
            UpdateAddDisbursementTotals()
        End If
    End Sub

    Private Function GetOtherDisbursementRowsPercentageSum(currentIdx As Integer) As Decimal
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Return 0D

        Dim total As Decimal = 0D
        Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)
        If indices Is Nothing OrElse indices.Count = 0 Then Return 0D

        For Each idx As Integer In indices
            If idx = currentIdx Then Continue For

            Dim tbPct = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPercentage{idx}"), TextBox)
            If tbPct Is Nothing Then Continue For

            total += Math.Max(0D, ToDecimalSafe(tbPct.Text))
        Next

        Return Math.Round(total, 3, MidpointRounding.AwayFromZero)
    End Function

    Private Sub RecomputeAllDisbursementRowsFromCurrentTotal()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For i As Integer = 1 To 500
            Dim tbAmt = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{i}"), TextBox)
            Dim tbPct = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPercentage{i}"), TextBox)
            Dim tbAvail = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{i}"), TextBox)
            Dim tbExec = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{i}"), TextBox)
            Dim tbDep = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{i}"), TextBox)

            If tbAmt Is Nothing AndAlso tbPct Is Nothing AndAlso tbAvail Is Nothing AndAlso tbExec Is Nothing AndAlso tbDep Is Nothing Then Exit For

            If tbAmt IsNot Nothing AndAlso ToDecimalSafe(tbAmt.Text) > 0D Then
                ApplyAmountToRow(i)
            ElseIf tbPct IsNot Nothing AndAlso ToDecimalSafe(tbPct.Text) > 0D Then
                ApplyPercentageToRow(i)
            Else
                ComputeNetReleaseForRow(i)
            End If
        Next
    End Sub

    Private Sub ApplyPercentageToRow(idx As Integer)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        If idx <= 0 Then Exit Sub
        If lblAddDisbursementTotalAmount Is Nothing Then Exit Sub
        If tbAddDisbursementTotalAmountAvailable Is Nothing AndAlso lblAddDisbursementTotalAmountAvailable Is Nothing Then Exit Sub
        If tbAddDisbursementTotalExecutionFee Is Nothing OrElse tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub

        Dim tbAmt = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{idx}"), TextBox)
        Dim tbPct = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPercentage{idx}"), TextBox)
        Dim tbAvail = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)
        Dim tbExec = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{idx}"), TextBox)
        Dim tbDep = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{idx}"), TextBox)
        Dim tbTax = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)
        Dim cbWht = TryCast(FindOne(pnlAddDisbursementRows, $"cbAddDisbursementComputeWithholdingTax{idx}"), CheckBox)

        If tbAmt Is Nothing OrElse tbPct Is Nothing OrElse tbAvail Is Nothing OrElse tbExec Is Nothing OrElse tbDep Is Nothing Then Exit Sub

        Dim basisAmount As Decimal = Math.Round(Math.Max(0D, ExtractTrailingAmount(lblAddDisbursementTotalAmount.Text)), 2, MidpointRounding.AwayFromZero)

        Dim totalAvailable As Decimal = 0D
        If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
            totalAvailable = ToDecimalSafe(tbAddDisbursementTotalAmountAvailable.Text)
        ElseIf lblAddDisbursementTotalAmountAvailable IsNot Nothing Then
            totalAvailable = ToDecimalSafe(lblAddDisbursementTotalAmountAvailable.Text)
        Else
            Exit Sub
        End If
        totalAvailable = Math.Round(Math.Max(0D, totalAvailable), 2, MidpointRounding.AwayFromZero)

        Dim totalExec As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAddDisbursementTotalExecutionFee.Text)), 2, MidpointRounding.AwayFromZero)
        Dim totalDep As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAddDisbursementTotalDepositFee.Text)), 2, MidpointRounding.AwayFromZero)

        Dim pct As Decimal = ToDecimalSafe(tbPct.Text)
        If pct < 0D Then pct = 0D
        If pct > 100D Then pct = 100D

        Dim otherRowsPct As Decimal = GetOtherDisbursementRowsPercentageSum(idx)
        If otherRowsPct < 0D Then otherRowsPct = 0D

        Dim maxAllowedPct As Decimal = Math.Round(100D - otherRowsPct, 3, MidpointRounding.AwayFromZero)
        If maxAllowedPct < 0D Then maxAllowedPct = 0D

        If pct > maxAllowedPct Then
            pct = maxAllowedPct
        End If

        Dim ratio As Decimal = pct / 100D

        ' amount stays untouched
        Dim newAvail As Decimal = Math.Round(totalAvailable * ratio, 2, MidpointRounding.AwayFromZero)
        Dim newExec As Decimal = Math.Round(totalExec * ratio, 2, MidpointRounding.AwayFromZero)
        Dim newDep As Decimal = Math.Round(totalDep * ratio, 2, MidpointRounding.AwayFromZero)

        _pctRecalcGuard = True
        Try
            SafeSetText(tbPct, Math.Round(pct, 3, MidpointRounding.AwayFromZero).ToString("N3"))
            SafeSetText(tbAvail, newAvail.ToString("N2"))
            SafeSetText(tbExec, newExec.ToString("N2"))
            SafeSetText(tbDep, newDep.ToString("N2"))

            If cbWht IsNot Nothing AndAlso cbWht.Checked AndAlso tbTax IsNot Nothing Then
                tbTax.ReadOnly = True
                Dim wht As Decimal = Math.Round(newAvail * 0.05D, 2, MidpointRounding.AwayFromZero)
                SafeSetText(tbTax, wht.ToString("N2"))
            End If
        Finally
            _pctRecalcGuard = False
        End Try

        ComputeNetReleaseForRow(idx)
    End Sub
    '=========================================================
    ' ✅ Helper: label contains ONLY numeric value (e.g. 123,456.78)
    '=========================================================
    Private Function ParseDecimalFromValueLabel(lbl As Label) As Decimal
        'VALIDATION
        If lbl Is Nothing Then Return 0D

        Dim s As String = If(lbl.Text, "").Trim()
        If s = "" Then Return 0D

        s = s.Replace("₱", "").Replace(",", "").Trim()

        Dim d As Decimal
        If Decimal.TryParse(s, Globalization.NumberStyles.Any, Globalization.CultureInfo.CurrentCulture, d) Then Return d
        If Decimal.TryParse(s, Globalization.NumberStyles.Any, Globalization.CultureInfo.InvariantCulture, d) Then Return d

        Return 0D
    End Function

    Private Sub WireDisbursementTotalHandlers()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For Each c As Control In pnlAddDisbursementRows.Controls
            Dim tb = TryCast(c, TextBox)
            If tb Is Nothing Then Continue For

            If tb.Name.StartsWith("tbAddDisbursementAmount", StringComparison.OrdinalIgnoreCase) OrElse
           tb.Name.StartsWith("tbAddDisbursementPercentage", StringComparison.OrdinalIgnoreCase) OrElse
           tb.Name.StartsWith("tbAddDisbursementAmountAvailable", StringComparison.OrdinalIgnoreCase) OrElse
           tb.Name.StartsWith("tbAddDisbursementExecutionFee", StringComparison.OrdinalIgnoreCase) OrElse
           tb.Name.StartsWith("tbAddDisbursementDepositFee", StringComparison.OrdinalIgnoreCase) OrElse
           tb.Name.StartsWith("tbAddDisbursementWithholdingTax", StringComparison.OrdinalIgnoreCase) OrElse
           tb.Name.StartsWith("tbAddDisbursementNetRelease", StringComparison.OrdinalIgnoreCase) Then

                RemoveHandler tb.TextChanged, AddressOf DisbursementTotals_TextChanged
                AddHandler tb.TextChanged, AddressOf DisbursementTotals_TextChanged
            End If
        Next
    End Sub
    Private Sub WireDisbursementNetReleaseHandlers()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For Each c As Control In pnlAddDisbursementRows.Controls
            Dim tb As TextBox = TryCast(c, TextBox)
            If tb Is Nothing OrElse String.IsNullOrWhiteSpace(tb.Name) Then Continue For

            Dim n As String = tb.Name

            If n.StartsWith("tbAddDisbursementAmountAvailable", StringComparison.OrdinalIgnoreCase) OrElse
           n.StartsWith("tbAddDisbursementExecutionFee", StringComparison.OrdinalIgnoreCase) OrElse
           n.StartsWith("tbAddDisbursementDepositFee", StringComparison.OrdinalIgnoreCase) OrElse
           n.StartsWith("tbAddDisbursementWithholdingTax", StringComparison.OrdinalIgnoreCase) Then

                RemoveHandler tb.TextChanged, AddressOf DisbursementNetRelease_TextChanged
                AddHandler tb.TextChanged, AddressOf DisbursementNetRelease_TextChanged
            End If
        Next
    End Sub

    Private Sub WireDisbursementFeeManualHandlers()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For Each c As Control In pnlAddDisbursementRows.Controls
            Dim tb = TryCast(c, TextBox)
            If tb Is Nothing OrElse String.IsNullOrWhiteSpace(tb.Name) Then Continue For

            If tb.Name.StartsWith("tbAddDisbursementExecutionFee", StringComparison.OrdinalIgnoreCase) OrElse
           tb.Name.StartsWith("tbAddDisbursementDepositFee", StringComparison.OrdinalIgnoreCase) Then

                RemoveHandler tb.Enter, AddressOf FeeBox_Enter
                AddHandler tb.Enter, AddressOf FeeBox_Enter
            End If
        Next
    End Sub

    Private Sub DisbursementNetRelease_TextChanged(sender As Object, e As EventArgs)
        Dim tb = TryCast(sender, TextBox)
        If tb Is Nothing OrElse String.IsNullOrWhiteSpace(tb.Name) Then Exit Sub

        Dim idx As Integer = ExtractTrailingIndex(tb.Name)
        If idx <= 0 Then Exit Sub

        ComputeNetReleaseForRow(idx)
        'Optional: update totals if you want totals to reflect new net release instantly
        UpdateAddDisbursementTotals()
    End Sub

    Private Sub ComputeNetReleaseForRow(idx As Integer)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        If idx <= 0 Then Exit Sub

        Dim tbAvail = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)
        Dim tbExec = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{idx}"), TextBox)
        Dim tbDep = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{idx}"), TextBox)
        Dim tbTax = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)
        Dim tbNet = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementNetRelease{idx}"), TextBox)

        If tbAvail Is Nothing OrElse tbExec Is Nothing OrElse tbDep Is Nothing OrElse tbTax Is Nothing OrElse tbNet Is Nothing Then Exit Sub

        Dim avail As Decimal = ToDecimalSafe(tbAvail.Text)
        Dim execFee As Decimal = ToDecimalSafe(tbExec.Text)
        Dim depFee As Decimal = ToDecimalSafe(tbDep.Text)
        Dim tax As Decimal = ToDecimalSafe(tbTax.Text)

        Dim net As Decimal = avail - (execFee + depFee + tax)

        SafeSetText(tbNet, net.ToString("N2"))
    End Sub

    Private _amtRecalcGuard As Boolean = False

    Private Sub WireDisbursementAmountHandlers()
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For i As Integer = 1 To 500
            Dim tbAmt = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{i}"), TextBox)
            If tbAmt Is Nothing Then Exit For

            RemoveHandler tbAmt.TextChanged, AddressOf DisbursementAmount_TextChanged
            AddHandler tbAmt.TextChanged, AddressOf DisbursementAmount_TextChanged
        Next
    End Sub

    Private Function GetOtherDisbursementRowsAmountSum(currentIdx As Integer) As Decimal
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Return 0D

        Dim total As Decimal = 0D
        Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)
        If indices Is Nothing OrElse indices.Count = 0 Then Return 0D

        For Each idx As Integer In indices
            If idx = currentIdx Then Continue For

            Dim tbAmt = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{idx}"), TextBox)
            If tbAmt Is Nothing Then Continue For

            total += Math.Round(Math.Max(0D, ToDecimalSafe(tbAmt.Text)), 2, MidpointRounding.AwayFromZero)
        Next

        Return Math.Round(total, 2, MidpointRounding.AwayFromZero)
    End Function

    Private _availRecalcGuard As Boolean = False

    Private Sub ApplyAmountToRow(idx As Integer)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        If idx <= 0 Then Exit Sub
        If lblAddDisbursementTotalAmount Is Nothing Then Exit Sub
        If tbAddDisbursementTotalAmountAvailable Is Nothing AndAlso lblAddDisbursementTotalAmountAvailable Is Nothing Then Exit Sub
        If tbAddDisbursementTotalExecutionFee Is Nothing OrElse tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub

        Dim tbAmt = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{idx}"), TextBox)
        Dim tbPct = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPercentage{idx}"), TextBox)
        Dim tbAvail = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)
        Dim tbExec = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{idx}"), TextBox)
        Dim tbDep = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{idx}"), TextBox)
        Dim tbTax = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)
        Dim cbWht = TryCast(FindOne(pnlAddDisbursementRows, $"cbAddDisbursementComputeWithholdingTax{idx}"), CheckBox)

        If tbAmt Is Nothing OrElse tbPct Is Nothing OrElse tbAvail Is Nothing OrElse tbExec Is Nothing OrElse tbDep Is Nothing Then Exit Sub

        Dim amt As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAmt.Text)), 2, MidpointRounding.AwayFromZero)

        ' USE lblAddDisbursementTotalAmount AS BASIS
        Dim basisAmount As Decimal = Math.Round(Math.Max(0D, ExtractTrailingAmount(lblAddDisbursementTotalAmount.Text)), 2, MidpointRounding.AwayFromZero)

        Dim totalAvailable As Decimal = 0D
        If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
            totalAvailable = ToDecimalSafe(tbAddDisbursementTotalAmountAvailable.Text)
        ElseIf lblAddDisbursementTotalAmountAvailable IsNot Nothing Then
            totalAvailable = ToDecimalSafe(lblAddDisbursementTotalAmountAvailable.Text)
        End If
        totalAvailable = Math.Round(Math.Max(0D, totalAvailable), 2, MidpointRounding.AwayFromZero)

        Dim totalExec As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAddDisbursementTotalExecutionFee.Text)), 2, MidpointRounding.AwayFromZero)
        Dim totalDep As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAddDisbursementTotalDepositFee.Text)), 2, MidpointRounding.AwayFromZero)

        ' cap against lblAddDisbursementTotalAmount
        Dim otherRowsAmount As Decimal = GetOtherDisbursementRowsAmountSum(idx)
        If otherRowsAmount < 0D Then otherRowsAmount = 0D

        Dim maxAllowedAmount As Decimal = Math.Round(basisAmount - otherRowsAmount, 2, MidpointRounding.AwayFromZero)
        If maxAllowedAmount < 0D Then maxAllowedAmount = 0D

        If amt > maxAllowedAmount Then
            amt = maxAllowedAmount
        End If

        Dim pct As Decimal = 0D
        If basisAmount > 0D Then
            pct = (amt / basisAmount) * 100D
        End If
        If pct < 0D Then pct = 0D
        If pct > 100D Then pct = 100D

        Dim ratio As Decimal = pct / 100D

        Dim newAvail As Decimal = Math.Round(totalAvailable * ratio, 2, MidpointRounding.AwayFromZero)
        Dim newExec As Decimal = Math.Round(totalExec * ratio, 2, MidpointRounding.AwayFromZero)
        Dim newDep As Decimal = Math.Round(totalDep * ratio, 2, MidpointRounding.AwayFromZero)

        _amtRecalcGuard = True
        Try
            SafeSetText(tbAmt, amt.ToString("N2"))
            SafeSetText(tbPct, Math.Round(pct, 3, MidpointRounding.AwayFromZero).ToString("N3"))
            SafeSetText(tbAvail, newAvail.ToString("N2"))
            SafeSetText(tbExec, newExec.ToString("N2"))
            SafeSetText(tbDep, newDep.ToString("N2"))

            If cbWht IsNot Nothing AndAlso cbWht.Checked AndAlso tbTax IsNot Nothing Then
                tbTax.ReadOnly = True
                Dim wht As Decimal = Math.Round(newAvail * 0.05D, 2, MidpointRounding.AwayFromZero)
                SafeSetText(tbTax, wht.ToString("N2"))
            End If
        Finally
            _amtRecalcGuard = False
        End Try

        ComputeNetReleaseForRow(idx)
    End Sub

    Private Sub RecomputeAllDisbursementFeeColumns()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        If lblAddDisbursementTotalAmount Is Nothing Then Exit Sub
        If tbAddDisbursementTotalExecutionFee Is Nothing OrElse tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub

        Dim totalAmount As Decimal = Math.Round(Math.Max(0D, ExtractTrailingAmount(lblAddDisbursementTotalAmount.Text)), 2, MidpointRounding.AwayFromZero)
        Dim totalExec As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAddDisbursementTotalExecutionFee.Text)), 2, MidpointRounding.AwayFromZero)
        Dim totalDep As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAddDisbursementTotalDepositFee.Text)), 2, MidpointRounding.AwayFromZero)

        For i As Integer = 1 To 500
            Dim tbAmt = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{i}"), TextBox)
            Dim tbExec = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{i}"), TextBox)
            Dim tbDep = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{i}"), TextBox)
            Dim tbAvail = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{i}"), TextBox)
            Dim tbTax = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{i}"), TextBox)
            Dim cbWht = TryCast(FindOne(pnlAddDisbursementRows, $"cbAddDisbursementComputeWithholdingTax{i}"), CheckBox)

            If tbAmt Is Nothing Then Exit For
            If tbExec Is Nothing OrElse tbDep Is Nothing Then Continue For

            Dim amt As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAmt.Text)), 2, MidpointRounding.AwayFromZero)
            Dim pct As Decimal = 0D
            If totalAmount > 0D Then
                pct = amt / totalAmount
            End If

            Dim rowExec As Decimal = Math.Round(totalExec * pct, 2, MidpointRounding.AwayFromZero)
            Dim rowDep As Decimal = Math.Round(totalDep * pct, 2, MidpointRounding.AwayFromZero)

            SafeSetText(tbExec, rowExec.ToString("N2"))
            SafeSetText(tbDep, rowDep.ToString("N2"))

            If cbWht IsNot Nothing AndAlso cbWht.Checked AndAlso tbTax IsNot Nothing AndAlso tbAvail IsNot Nothing Then
                Dim avail As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAvail.Text)), 2, MidpointRounding.AwayFromZero)
                SafeSetText(tbTax, Math.Round(avail * 0.05D, 2, MidpointRounding.AwayFromZero).ToString("N2"))
            End If

            ComputeNetReleaseForRow(i)
        Next

        UpdateAddDisbursementTotals()
    End Sub

    Private Sub RecalculateAllDisbursementPercentagesFromAmounts()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        If lblAddDisbursementTotalAmount Is Nothing Then Exit Sub

        Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)
        If indices Is Nothing OrElse indices.Count = 0 Then Exit Sub

        For Each idx As Integer In indices.OrderBy(Function(x) x)
            ApplyAmountToRow(idx)
        Next

        UpdateAddDisbursementTotals()
        ApplyDisbursementFeeEntryRules()
        ApplyDisbursementFeeTotalLabelColors()
    End Sub

    Private Sub lblAddDisbursementTotalAmount_TextChanged(sender As Object, e As EventArgs) _
Handles lblAddDisbursementTotalAmount.TextChanged

        If _amtRecalcGuard OrElse _pctRecalcGuard OrElse _availRecalcGuard Then Exit Sub
        RecalculateAllDisbursementPercentagesFromAmounts()
    End Sub

    Private Sub DisbursementPercentage_TextChanged(sender As Object, e As EventArgs)
        If _pctRecalcGuard Then Exit Sub

        Dim tb = TryCast(sender, TextBox)
        If tb Is Nothing Then Exit Sub

        Dim suffix As String = tb.Name.Replace("tbAddDisbursementPercentage", "").Trim()
        Dim idx As Integer
        If Not Integer.TryParse(suffix, idx) Then Exit Sub

        ApplyPercentageToRow(idx)
    End Sub

    Private Sub WireDisbursementAmountAvailableHandlers()
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For i As Integer = 1 To 500
            Dim tbAvail = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{i}"), TextBox)
            If tbAvail Is Nothing Then Exit For

            RemoveHandler tbAvail.TextChanged, AddressOf DisbursementAmountAvailable_TextChanged
            AddHandler tbAvail.TextChanged, AddressOf DisbursementAmountAvailable_TextChanged
        Next
    End Sub
    Private Sub DisbursementAmountAvailable_TextChanged(sender As Object, e As EventArgs)
        If _isDistributingEqually OrElse _availRecalcGuard OrElse _amtRecalcGuard OrElse _pctRecalcGuard Then Exit Sub

        Dim tb = TryCast(sender, TextBox)
        If tb Is Nothing OrElse String.IsNullOrWhiteSpace(tb.Name) Then Exit Sub

        Dim idx As Integer = ExtractTrailingIndex(tb.Name)
        If idx <= 0 Then Exit Sub

        'ApplyAmountAvailableToRow(idx)
    End Sub

    'Private Sub ApplyAmountAvailableToRow(idx As Integer)
    '    'VALIDATION
    '    If pnlAddDisbursementRows Is Nothing Then Exit Sub
    '    If idx <= 0 Then Exit Sub
    '    If lblAddDisbursementRemainingAmount Is Nothing Then Exit Sub

    '    'Base for AMOUNT = Remaining Amount
    '    Dim remainingAmount As Decimal = ParseMoneyFromRemainingLabel(lblAddDisbursementRemainingAmount)
    '    If remainingAmount < 0D Then remainingAmount = 0D

    '    'Base for AMOUNT AVAILABLE = Total Amount Available
    '    Dim totalAvailable As Decimal = 0D
    '    If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
    '        totalAvailable = ToDecimalSafe(tbAddDisbursementTotalAmountAvailable.Text)
    '    ElseIf lblAddDisbursementTotalAmountAvailable IsNot Nothing Then
    '        totalAvailable = ToDecimalSafe(lblAddDisbursementTotalAmountAvailable.Text)
    '    Else
    '        Exit Sub
    '    End If
    '    If totalAvailable <= 0D Then Exit Sub

    '    'Totals for Exec/Dep distribution
    '    If tbAddDisbursementTotalExecutionFee Is Nothing OrElse tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub
    '    Dim totalExec As Decimal = ToDecimalSafe(tbAddDisbursementTotalExecutionFee.Text)
    '    Dim totalDep As Decimal = ToDecimalSafe(tbAddDisbursementTotalDepositFee.Text)
    '    If totalExec < 0D Then totalExec = 0D
    '    If totalDep < 0D Then totalDep = 0D

    '    'Row controls
    '    Dim tbAmt = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmount{idx}"), TextBox)
    '    Dim tbPct = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementPercentage{idx}"), TextBox)
    '    Dim tbAvail = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{idx}"), TextBox)
    '    Dim tbExec = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{idx}"), TextBox)
    '    Dim tbDep = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{idx}"), TextBox)
    '    Dim tbTax = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)
    '    Dim cbWht = TryCast(FindOne(pnlAddDisbursementRows, $"cbAddDisbursementComputeWithholdingTax{idx}"), CheckBox)

    '    If tbAmt Is Nothing OrElse tbPct Is Nothing OrElse tbAvail Is Nothing OrElse tbExec Is Nothing OrElse tbDep Is Nothing Then Exit Sub

    '    Dim avail As Decimal = ToDecimalSafe(tbAvail.Text)
    '    If avail < 0D Then avail = 0D

    '    'VALIDATION: total of all row amount_available must not exceed total header available
    '    Dim otherRowsTotal As Decimal = 0D
    '    For Each rowIdx In GetDisbursementRowIndices(pnlAddDisbursementRows)
    '        If rowIdx = idx Then Continue For

    '        Dim otherTb = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementAmountAvailable{rowIdx}"), TextBox)
    '        If otherTb Is Nothing Then Continue For

    '        otherRowsTotal += ToDecimalSafe(otherTb.Text)
    '    Next

    '    Dim allowedForThisRow As Decimal = totalAvailable - otherRowsTotal
    '    If allowedForThisRow < 0D Then allowedForThisRow = 0D

    '    If avail > allowedForThisRow Then
    '        _availRecalcGuard = True
    '        Try
    '            tbAvail.Text = allowedForThisRow.ToString("N2")
    '            tbAvail.SelectionStart = tbAvail.TextLength
    '        Finally
    '            _availRecalcGuard = False
    '        End Try

    '        MessageBox.Show(
    '        "Amount Available exceeds the allowed remaining value." & Environment.NewLine &
    '        "Maximum allowed for this row is: " & allowedForThisRow.ToString("N2"),
    '        "Validation",
    '        MessageBoxButtons.OK,
    '        MessageBoxIcon.Warning
    '    )

    '        avail = allowedForThisRow
    '    End If

    '    'PERCENTAGE derives from Amount Available / Total Available
    '    Dim pct As Decimal = 0D
    '    If totalAvailable > 0D Then
    '        pct = (avail / totalAvailable) * 100D
    '    End If
    '    If pct < 0D Then pct = 0D
    '    If pct > 100D Then pct = 100D

    '    'AMOUNT derives from Remaining Amount using the same pct
    '    Dim newAmt As Decimal = Math.Round(remainingAmount * (pct / 100D), 2, MidpointRounding.AwayFromZero)
    '    Dim newExec As Decimal = Math.Round(totalExec * (pct / 100D), 2, MidpointRounding.AwayFromZero)
    '    Dim newDep As Decimal = Math.Round(totalDep * (pct / 100D), 2, MidpointRounding.AwayFromZero)

    '    _availRecalcGuard = True
    '    Try
    '        SafeSetText(tbPct, Math.Round(pct, 3, MidpointRounding.AwayFromZero).ToString("N3"))
    '        SafeSetText(tbAmt, newAmt.ToString("N2"))

    '        If Not IsManualFee(tbExec) Then SafeSetText(tbExec, newExec.ToString("N2"))
    '        If Not IsManualFee(tbDep) Then SafeSetText(tbDep, newDep.ToString("N2"))

    '        If cbWht IsNot Nothing AndAlso cbWht.Checked AndAlso tbTax IsNot Nothing Then
    '            tbTax.ReadOnly = True
    '            Dim wht As Decimal = Math.Round(avail * 0.05D, 2, MidpointRounding.AwayFromZero)
    '            SafeSetText(tbTax, wht.ToString("N2"))
    '        End If
    '    Finally
    '        _availRecalcGuard = False
    '    End Try

    '    ComputeNetReleaseForRow(idx)
    '    UpdateAddDisbursementTotals()
    'End Sub

    '=========================================================
    ' Helpers (use yours if already present)
    '=========================================================

    Private Function ParseMoneyFromLabel(lbl As Label, Optional prefixToRemove As String = "") As Decimal
        If lbl Is Nothing Then Return 0D

        Dim s As String = If(lbl.Text, "").Trim()
        If s = "" Then Return 0D

        If Not String.IsNullOrWhiteSpace(prefixToRemove) Then
            If s.StartsWith(prefixToRemove, StringComparison.OrdinalIgnoreCase) Then
                s = s.Substring(prefixToRemove.Length).Trim()
            End If
        End If

        s = Regex.Replace(s, "^\s*Total\s*Collection\s*:\s*", "", RegexOptions.IgnoreCase)
        Return ToDecimalSafe(s)
    End Function

    Private Function ExtractTrailingIndex(name As String) As Integer
        If String.IsNullOrWhiteSpace(name) Then Return 0

        Dim i As Integer = name.Length - 1
        While i >= 0 AndAlso Char.IsDigit(name(i))
            i -= 1
        End While

        Dim digits As String = name.Substring(i + 1)
        Dim n As Integer
        If Integer.TryParse(digits, n) Then Return n
        Return 0
    End Function

    Public Sub LoadLedgerGrid(recId As Integer)
        'VALIDATION
        If recId <= 0 Then
            MessageBox.Show("LoadLedgerGrid: Invalid recId.", "Validation",
        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("LoadLedgerGrid: Missing database connection string.", "Validation",
        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If dgvLedger Is Nothing Then
            MessageBox.Show("LoadLedgerGrid: dgvLedger not found.", "Validation",
        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim sql As String =
"WITH check_one AS (
  SELECT *
  FROM (
    SELECT
      ch.pointer,
      ch.disbursement_group_pointer,
      ch.check_number,
      ch.check_date,
      ch.ref_no,
      ch.created_at,
      ch.updated_at,
      ROW_NUMBER() OVER (
        PARTITION BY ch.disbursement_group_pointer
        ORDER BY COALESCE(ch.updated_at, ch.created_at) DESC, ch.pointer DESC
      ) AS rn
    FROM test_main_nlrc_db.new_sl_check ch
  ) x
  WHERE x.rn = 1
)

SELECT
  l.txn_date,
  CASE
    WHEN LAG(l.txn_date) OVER (
           ORDER BY l.txn_date, l.main_sort, l.disb_sort, l.grp_sort, l.row_sort
         ) = l.txn_date
     AND LAG(l.main_sort) OVER (
           ORDER BY l.txn_date, l.main_sort, l.disb_sort, l.grp_sort, l.row_sort
         ) = l.main_sort
     AND LAG(l.disb_sort) OVER (
           ORDER BY l.txn_date, l.main_sort, l.disb_sort, l.grp_sort, l.row_sort
         ) = l.disb_sort
    THEN ''
    ELSE DATE_FORMAT(l.txn_date, '%m/%d/%Y')
  END AS display_date,

  l.particulars,
  l.reference_no,

  CAST(ROUND(l.debit,  2) AS DECIMAL(16,2)) AS debit,
  CAST(ROUND(l.credit, 2) AS DECIMAL(16,2)) AS credit,

  CAST(
    ROUND(
      SUM(COALESCE(l.credit,0) - COALESCE(l.debit,0))
      OVER (
        ORDER BY l.txn_date, l.main_sort, l.disb_sort, l.grp_sort, l.row_sort
        ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
      )
    , 2)
  AS DECIMAL(16,2)) AS balance

FROM (

  /* =======================
     COLLECTION
     ======================= */
  SELECT
    recc.transaction_date AS txn_date,

    tt.transaction_name AS particulars,

    CONCAT(
      CASE
        WHEN recc.type_of_receipt = 'Official Receipt' THEN 'OR#'
        WHEN recc.type_of_receipt = 'Order of Payment' THEN 'OP#'
        ELSE ''
      END,
      recc.reference_no
    ) AS reference_no,

    CASE
      WHEN UPPER(tt.transaction_name) LIKE '%FEE%'
      THEN (COALESCE(col.amount,0) * COALESCE(col.conversion_rate,1))
      ELSE NULL
    END AS debit,

    (COALESCE(col.amount,0) * COALESCE(col.conversion_rate,1)) AS credit,

    1 AS main_sort,
    0 AS disb_sort,
    1 AS grp_sort,
    col.pointer AS row_sort

  FROM test_main_nlrc_db.new_sl_records rec
  JOIN test_main_nlrc_db.new_sl_receipt recc
    ON recc.sl_records_pointer = rec.pointer
  JOIN test_main_nlrc_db.new_sl_collection col
    ON col.sl_receipt_pointer = recc.pointer
  JOIN test_main_nlrc_db.new_sl_transaction_type tt
    ON tt.pointer = col.sl_transaction_type_pointer
  WHERE rec.pointer = @rec_id


  UNION ALL


  /* =======================
     DISBURSEMENT CANCELLATION
     Should appear before new replacement disbursement
     when cancellation date and new DV date are the same.
     ======================= */
  SELECT
    DATE(dv.cancellation_date) AS txn_date,

    CASE
      WHEN NULLIF(ch.check_number, '') IS NOT NULL THEN
        CONCAT(
          'CANCELLATION OF CK#',
          ch.check_number,
          CASE
            WHEN ch.check_date IS NOT NULL
            THEN CONCAT(CHAR(10), 'DTD ', DATE_FORMAT(ch.check_date, '%m/%d/%Y'))
            ELSE ''
          END
        )
      ELSE
        CONCAT('CANCELLATION OF DV#', dv.dv_ref_no)
    END AS particulars,

    CASE
      WHEN NULLIF(ch.ref_no, '') IS NOT NULL THEN ch.ref_no
      WHEN NULLIF(ch.check_number, '') IS NOT NULL THEN CONCAT('CK#', ch.check_number)
      ELSE CONCAT('DV#', dv.dv_ref_no)
    END AS reference_no,

    NULL AS debit,

    (
      COALESCE(dv.amount_available,0)
      - COALESCE(dv.exec_fee,0)
      - COALESCE(dv.deposit_fee,0)
      - COALESCE(dv.tax,0)
    ) AS credit,

    2 AS main_sort,
    dbb.pointer AS disb_sort,
    1 AS grp_sort,
    dv.pointer AS row_sort

  FROM test_main_nlrc_db.new_sl_disbursement_group dv
  LEFT JOIN test_main_nlrc_db.new_sl_disbursement dbb
    ON dbb.pointer = dv.disbursement_pointer
  LEFT JOIN check_one ch
    ON ch.disbursement_group_pointer = dv.pointer
  WHERE dbb.new_sl_records_pointer = @rec_id
    AND COALESCE(dv.status,1) = 0
    AND dv.cancellation_date IS NOT NULL


  UNION ALL


  /* =======================
     DISBURSEMENT PAYEES
     NET RELEASE
     ======================= */
  SELECT
    dbb.dv_date AS txn_date,

    dv.PAYEE AS particulars,

    CONCAT('DV#', dv.dv_ref_no) AS reference_no,

    (
      COALESCE(dv.amount_available,0)
      - COALESCE(dv.exec_fee,0)
      - COALESCE(dv.deposit_fee,0)
      - COALESCE(dv.tax,0)
    ) AS debit,

    NULL AS credit,

    3 AS main_sort,
    dbb.pointer AS disb_sort,
    1 AS grp_sort,
    dv.pointer AS row_sort

  FROM test_main_nlrc_db.new_sl_disbursement_group dv
  LEFT JOIN test_main_nlrc_db.new_sl_disbursement dbb
    ON dbb.pointer = dv.disbursement_pointer
  WHERE dbb.new_sl_records_pointer = @rec_id


  UNION ALL


  /* =======================
     EXECUTION FEE TOTAL
     PER DISBURSEMENT
     ======================= */
  SELECT
    dbb.dv_date AS txn_date,

    'EXECUTION FEE' AS particulars,

    '' AS reference_no,

    SUM(COALESCE(dv.exec_fee,0)) AS debit,

    NULL AS credit,

    3 AS main_sort,
    dbb.pointer AS disb_sort,
    2 AS grp_sort,
    9999991 AS row_sort

  FROM test_main_nlrc_db.new_sl_disbursement_group dv
  LEFT JOIN test_main_nlrc_db.new_sl_disbursement dbb
    ON dbb.pointer = dv.disbursement_pointer
  WHERE dbb.new_sl_records_pointer = @rec_id
  GROUP BY dbb.pointer, dbb.dv_date
  HAVING SUM(COALESCE(dv.exec_fee,0)) > 0


  UNION ALL


  /* =======================
     DEPOSIT FEE TOTAL
     PER DISBURSEMENT
     ======================= */
  SELECT
    dbb.dv_date AS txn_date,

    'DEPOSIT FEE' AS particulars,

    '' AS reference_no,

    SUM(COALESCE(dv.deposit_fee,0)) AS debit,

    NULL AS credit,

    3 AS main_sort,
    dbb.pointer AS disb_sort,
    3 AS grp_sort,
    9999992 AS row_sort

  FROM test_main_nlrc_db.new_sl_disbursement_group dv
  LEFT JOIN test_main_nlrc_db.new_sl_disbursement dbb
    ON dbb.pointer = dv.disbursement_pointer
  WHERE dbb.new_sl_records_pointer = @rec_id
  GROUP BY dbb.pointer, dbb.dv_date
  HAVING SUM(COALESCE(dv.deposit_fee,0)) > 0


  UNION ALL


  /* =======================
     WITHHOLDING TAX TOTAL
     PER DISBURSEMENT
     ======================= */
  SELECT
    dbb.dv_date AS txn_date,

    'WITHHOLDING TAX' AS particulars,

    '' AS reference_no,

    SUM(COALESCE(dv.tax,0)) AS debit,

    NULL AS credit,

    3 AS main_sort,
    dbb.pointer AS disb_sort,
    4 AS grp_sort,
    9999993 AS row_sort

  FROM test_main_nlrc_db.new_sl_disbursement_group dv
  LEFT JOIN test_main_nlrc_db.new_sl_disbursement dbb
    ON dbb.pointer = dv.disbursement_pointer
  WHERE dbb.new_sl_records_pointer = @rec_id
  GROUP BY dbb.pointer, dbb.dv_date
  HAVING SUM(COALESCE(dv.tax,0)) > 0

) l

ORDER BY
  l.txn_date,
  l.main_sort,
  l.disb_sort,
  l.grp_sort,
  l.row_sort;"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()

                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.Add("@rec_id", MySqlDbType.Int32).Value = recId

                    Using da As New MySqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            'Bind
            dgvLedger.AutoGenerateColumns = True
            dgvLedger.DataSource = Nothing
            dgvLedger.Columns.Clear()
            dgvLedger.DataSource = dt
            dgvLedger.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

            'Headers + formatting
            If dgvLedger.Columns.Contains("display_date") Then dgvLedger.Columns("display_date").HeaderText = "Date"
            If dgvLedger.Columns.Contains("particulars") Then dgvLedger.Columns("particulars").HeaderText = "Particulars"
            If dgvLedger.Columns.Contains("reference_no") Then dgvLedger.Columns("reference_no").HeaderText = "Reference No."
            If dgvLedger.Columns.Contains("debit") Then dgvLedger.Columns("debit").HeaderText = "Debit"
            If dgvLedger.Columns.Contains("credit") Then dgvLedger.Columns("credit").HeaderText = "Credit"
            If dgvLedger.Columns.Contains("balance") Then dgvLedger.Columns("balance").HeaderText = "Balance"

            If dgvLedger.Columns.Contains("debit") Then dgvLedger.Columns("debit").DefaultCellStyle.Format = "N2"
            If dgvLedger.Columns.Contains("credit") Then dgvLedger.Columns("credit").DefaultCellStyle.Format = "N2"
            If dgvLedger.Columns.Contains("balance") Then dgvLedger.Columns("balance").DefaultCellStyle.Format = "N2"

            'Hide raw txn_date
            If dgvLedger.Columns.Contains("txn_date") Then dgvLedger.Columns("txn_date").Visible = False

        Catch ex As MySqlException
            MessageBox.Show("LoadLedgerGrid DB error: " & ex.Message, "Error",
        MessageBoxButtons.OK, MessageBoxIcon.Error)
        Catch ex As Exception
            MessageBox.Show("LoadLedgerGrid error: " & ex.Message, "Error",
        MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private _lastExecCode As Integer = 0
    Private _lastDepCode As Integer = 0

    Private Sub cbAddDisbursementExecutionFee_CheckedChanged(sender As Object, e As EventArgs) Handles cbAddDisbursementExecutionFee.CheckedChanged
        If cbAddDisbursementExecutionFee Is Nothing Then Exit Sub
        If _feeTextboxSyncGuard Then Exit Sub
        If _redistributeFeeGuard Then Exit Sub
        If _recomputeFeeGuard Then Exit Sub

        If cbAddDisbursementExecutionFee.Checked Then
            If cbAddDisbursementExecutionFeeOrderRelease IsNot Nothing Then
                cbAddDisbursementExecutionFeeOrderRelease.Checked = False
                cbAddDisbursementExecutionFeeOrderRelease.Enabled = False
            End If
        Else
            If cbAddDisbursementExecutionFeeOrderRelease IsNot Nothing Then
                cbAddDisbursementExecutionFeeOrderRelease.Enabled = True
            End If
        End If

        RecomputeSelectedFeeTotalsFromBasis()
        RedistributeExistingFeeRowsFromTotals()
        RecomputeAllDisbursementRowsFromCurrentTotal()
        ApplyDisbursementFeeEntryRules()
        ApplyDisbursementFeeTotalLabelColors()
        UpdateAddDisbursementTotals()
    End Sub


    Private Sub cbAddDisbursementDepositFee_CheckedChanged(sender As Object, e As EventArgs) Handles cbAddDisbursementDepositFee.CheckedChanged
        If cbAddDisbursementDepositFee Is Nothing Then Exit Sub
        If _feeTextboxSyncGuard Then Exit Sub
        If _redistributeFeeGuard Then Exit Sub
        If _recomputeFeeGuard Then Exit Sub

        If cbAddDisbursementDepositFee.Checked Then
            If cbAddDisbursementDepositFeeOrderRelease IsNot Nothing Then
                cbAddDisbursementDepositFeeOrderRelease.Checked = False
                cbAddDisbursementDepositFeeOrderRelease.Enabled = False
            End If
        Else
            If cbAddDisbursementDepositFeeOrderRelease IsNot Nothing Then
                cbAddDisbursementDepositFeeOrderRelease.Enabled = True
            End If
        End If

        RecomputeSelectedFeeTotalsFromBasis()
        RedistributeExistingFeeRowsFromTotals()
        RecomputeAllDisbursementRowsFromCurrentTotal()
        ApplyDisbursementFeeEntryRules()
        ApplyDisbursementFeeTotalLabelColors()
        UpdateAddDisbursementTotals()
    End Sub

    Private Sub cbAddDisbursementExecutionFeeOrderRelease_CheckedChanged(sender As Object, e As EventArgs) Handles cbAddDisbursementExecutionFeeOrderRelease.CheckedChanged
        If cbAddDisbursementExecutionFeeOrderRelease Is Nothing Then Exit Sub
        If _feeTextboxSyncGuard Then Exit Sub

        If cbAddDisbursementExecutionFeeOrderRelease.Checked Then
            If cbAddDisbursementExecutionFee IsNot Nothing Then
                cbAddDisbursementExecutionFee.Checked = False
                cbAddDisbursementExecutionFee.Enabled = False
            End If
        Else
            If cbAddDisbursementExecutionFee IsNot Nothing Then
                cbAddDisbursementExecutionFee.Enabled = True
            End If
        End If

        RecomputeSelectedFeeTotalsFromBasis()
    End Sub

    Private Sub cbAddDisbursementDepositFeeOrderRelease_CheckedChanged(sender As Object, e As EventArgs) Handles cbAddDisbursementDepositFeeOrderRelease.CheckedChanged
        If cbAddDisbursementDepositFeeOrderRelease Is Nothing Then Exit Sub
        If _feeTextboxSyncGuard Then Exit Sub

        If cbAddDisbursementDepositFeeOrderRelease.Checked Then
            If cbAddDisbursementDepositFee IsNot Nothing Then
                cbAddDisbursementDepositFee.Checked = False
                cbAddDisbursementDepositFee.Enabled = False
            End If
        Else
            If cbAddDisbursementDepositFee IsNot Nothing Then
                cbAddDisbursementDepositFee.Enabled = True
            End If
        End If

        RecomputeSelectedFeeTotalsFromBasis()
    End Sub

    Private Sub cbAddDisbursementBoth_CheckedChanged(sender As Object, e As EventArgs) Handles cbAddDisbursementBoth.CheckedChanged
        If cbAddDisbursementBoth Is Nothing Then Exit Sub
        If _feeTextboxSyncGuard Then Exit Sub
        If _redistributeFeeGuard Then Exit Sub
        If _recomputeFeeGuard Then Exit Sub

        If cbAddDisbursementBoth.Checked Then
            _feeTextboxSyncGuard = True
            Try
                If cbAddDisbursementExecutionFee IsNot Nothing Then cbAddDisbursementExecutionFee.Checked = False
                If cbAddDisbursementDepositFee IsNot Nothing Then cbAddDisbursementDepositFee.Checked = False
            Finally
                _feeTextboxSyncGuard = False
            End Try
        End If

        RecomputeSelectedFeeTotalsFromBasis()
        RedistributeExistingFeeRowsFromTotals()
        RecomputeAllDisbursementRowsFromCurrentTotal()
        ApplyDisbursementFeeEntryRules()
        ApplyDisbursementFeeTotalLabelColors()
        UpdateAddDisbursementTotals()
    End Sub

    Private Function ComputeExecutionFee_Independent(amountAvailable As Decimal,
                                                 depFeeForFormula As Decimal,
                                                 ByRef computationCode As Integer) As Decimal
        'VALIDATION
        computationCode = 0

        If amountAvailable < 0D Then Return 0D
        If depFeeForFormula < 0D Then depFeeForFormula = 0D

        '✅ Per order of release = manual input = computation code 0
        If _manualExecPerOrder Then
            Return Math.Round(ReadDecimalFromTextBox(tbAddDisbursementTotalExecutionFee), 2, MidpointRounding.AwayFromZero)
        End If

        Dim fee As Decimal

        If amountAvailable < 5000D Then
            computationCode = 1
            fee = 200D
        ElseIf amountAvailable < 20000D Then
            computationCode = 2
            fee = 400D
        ElseIf amountAvailable < 50000D Then
            computationCode = 3
            fee = 600D
        ElseIf amountAvailable < 100000D Then
            computationCode = 4
            fee = 800D
        ElseIf amountAvailable < 150000D Then
            computationCode = 5
            fee = 1000D
        Else
            computationCode = 6

            Dim excess As Decimal = amountAvailable - 151000D
            Dim excess1 As Decimal = excess - depFeeForFormula
            If excess1 < 0D Then excess1 = 0D

            Dim excess2 As Decimal = excess1 / 1.01D
            Dim excess3 As Decimal = excess2 * 0.01D
            fee = excess3 + 1000D
        End If

        Return Math.Round(fee, 2, MidpointRounding.AwayFromZero)
    End Function

    Private Function ComputeDepositFee_Independent(amountAvailable As Decimal,
                                               execFeeForFormula As Decimal,
                                               ByRef computationCode As Integer) As Decimal
        'VALIDATION
        computationCode = 0

        If amountAvailable < 0D Then Return 0D
        If execFeeForFormula < 0D Then execFeeForFormula = 0D

        '✅ Per order of release = manual input = computation code 0
        If _manualDepPerOrder Then
            Return Math.Round(ReadDecimalFromTextBox(tbAddDisbursementTotalDepositFee), 2, MidpointRounding.AwayFromZero)
        End If

        Dim fee As Decimal

        If amountAvailable <= 2000D Then
            computationCode = 1
            fee = 20D
        ElseIf amountAvailable <= 18000D Then
            computationCode = 2
            fee = 110D
        Else
            computationCode = 3

            Dim excess As Decimal = amountAvailable - 18110D
            Dim excess1 As Decimal = excess - execFeeForFormula
            If excess1 < 0D Then excess1 = 0D

            Dim excess2 As Decimal = excess1 / 1.005D
            Dim excess3 As Decimal = excess2 * 0.005D
            fee = excess3 + 110D
        End If

        Return Math.Round(fee, 2, MidpointRounding.AwayFromZero)
    End Function

    Private Function ReadDecimalFromTextBox(tb As TextBox) As Decimal
        'VALIDATION
        If tb Is Nothing Then Return 0D
        Dim s As String = If(tb.Text, "").Trim()
        If s = "" Then Return 0D

        s = s.Replace(",", "").Replace("₱", "").Trim()

        Dim d As Decimal
        If Decimal.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, d) Then Return d
        If Decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, d) Then Return d

        Return 0D
    End Function

    Private Sub SolveIndependentExecDepFees(baseAmount As Decimal,
                                        ByRef execFee As Decimal,
                                        ByRef depFee As Decimal,
                                        ByRef execCode As Integer,
                                        ByRef depCode As Integer)
        'VALIDATION
        execFee = 0D
        depFee = 0D
        execCode = 0
        depCode = 0

        If baseAmount < 0D Then Exit Sub
        baseAmount = Math.Round(baseAmount, 2, MidpointRounding.AwayFromZero)

        ' If either side is manual, preserve textbox/manual values outside this solver
        ' This solver is for auto-compute pairing only.

        Dim prevExec As Decimal = -1D
        Dim prevDep As Decimal = -1D

        ' Small fixed-point loop to resolve circular dependency cleanly
        For i As Integer = 1 To 5
            execCode = 0
            depCode = 0

            Dim newExec As Decimal = ComputeExecutionFee_Independent(baseAmount, depFee, execCode)
            Dim newDep As Decimal = ComputeDepositFee_Independent(baseAmount, newExec, depCode)

            newExec = Math.Round(Math.Max(0D, newExec), 2, MidpointRounding.AwayFromZero)
            newDep = Math.Round(Math.Max(0D, newDep), 2, MidpointRounding.AwayFromZero)

            If newExec = prevExec AndAlso newDep = prevDep Then
                execFee = newExec
                depFee = newDep
                Exit For
            End If

            prevExec = newExec
            prevDep = newDep
            execFee = newExec
            depFee = newDep
        Next
    End Sub

    '=========================================================
    ' ✅ Extract numeric from "Total Collection : 123,456.78"
    '=========================================================
    Private Function GetTotalCollectionFromLabel(lbl As Label) As Decimal
        'VALIDATION
        If lbl Is Nothing Then Return 0D

        Dim s As String = If(lbl.Text, "").Trim()
        If s = "" Then Return 0D

        'If label contains ":", take the last part
        Dim parts() As String = s.Split(":"c)
        If parts.Length >= 2 Then
            s = parts(parts.Length - 1).Trim()
        Else
            'Fallback: remove words (case-insensitive) without StringComparison overload
            s = Regex.Replace(s, "total\s*collection", "", RegexOptions.IgnoreCase).Trim()
        End If

        'Remove commas and spaces
        s = s.Replace(",", "").Trim()

        Dim d As Decimal
        If Decimal.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, d) Then Return d
        If Decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, d) Then Return d

        Return 0D
    End Function
    '✅ Call this in: cbAddDisbursementBoth.CheckedChanged
    Private Sub btnAddCollectionClose_Click(sender As Object, e As EventArgs) Handles btnAddCollectionClose.Click
        'Reset AddCollection page before leaving
        ResetAddCollectionPage()
        TabControl1.SelectedTab = atpCollection
    End Sub

    Private Sub btnAddDisbursementClose_Click(sender As Object, e As EventArgs) Handles btnAddDisbursementClose.Click
        _isClosingAddDisbursement = True
        _suppressAddDisbursementValidationPrompt = True

        Try
            _amountAvailableLimitPromptShown = False
            UpdateAddDisbursementTotals(False)
            ResetAddDisbursementPage()
            TabControl1.SelectedTab = atpDisbursement
        Finally
            _isClosingAddDisbursement = False
            _suppressAddDisbursementValidationPrompt = False
        End Try
    End Sub

    Private Sub btnDashboard_Click(sender As Object, e As EventArgs) Handles btnDashboard.Click
        ResetDashboardPage()
        TabControl1.SelectedTab = atpDashboard
    End Sub

    Private Sub btnUser_Click(sender As Object, e As EventArgs) Handles btnUser.Click
        ResetUserPage()
        TabControl1.SelectedTab = atpUser
    End Sub

    Private Sub btnRecords_Click(sender As Object, e As EventArgs) Handles btnRecords.Click
        _isClosingAddDisbursement = True
        _suppressAddDisbursementValidationPrompt = True

        Try
            _amountAvailableLimitPromptShown = False
            UpdateAddDisbursementTotals(False)
            RefreshDgvRecords()
            ResetAddDisbursementPage()
            ResetAddCollectionPage()
            TabControl1.SelectedTab = atpRecords
        Finally
            _isClosingAddDisbursement = False
            _suppressAddDisbursementValidationPrompt = False
        End Try

    End Sub

    Private Sub btnLogout_Click(sender As Object, e As EventArgs) Handles btnLogout.Click
        Dim frm As New Login()
        frm.Show()
        Me.Hide()
    End Sub
    '=========================================================
    ' RESET FUNCTIONS (VALIDATED)
    ' Customize per page based on your actual controls
    '=========================================================

    Private Sub ResetAddDisbursementPage()
        'VALIDATION
        If atpAddDisbursement Is Nothing Then Exit Sub

        'Clear header/inputs
        If lblAddDisbursementDocketNumber IsNot Nothing Then lblAddDisbursementDocketNumber.Text = ""

        If cmbAddDisbursementParty IsNot Nothing Then
            cmbAddDisbursementParty.SelectedIndex = -1
            cmbAddDisbursementParty.Text = ""
        End If

        If lblAddDisbursementTotalCollection IsNot Nothing Then
            lblAddDisbursementTotalCollection.Text = "Total Collection : 0.00"
        End If

        If lblAddDisbursementRemainingAmount IsNot Nothing Then
            lblAddDisbursementRemainingAmount.Text = "Remaining Amount : 0.00"
        End If

        If tbAddDisbursementTotalAmountAvailable IsNot Nothing Then
            tbAddDisbursementTotalAmountAvailable.Clear()
            ' or:
            ' tbAddDisbursementTotalAmountAvailable.Text = "0.00"
        End If

        If cbAddDisbursementComputeWithholdingTax1 IsNot Nothing Then
            cbAddDisbursementComputeWithholdingTax1.Checked = False
        End If

        '✅ fully reset OP/OR multi-select
        ResetDisbursementOPORMultiSelect()

        If _selectedDisbPartyIds IsNot Nothing Then _selectedDisbPartyIds.Clear()
        If _selectedDisbPartyTexts IsNot Nothing Then _selectedDisbPartyTexts.Clear()

        If cbAddDisbursementComputeWithholdingTaxCheckAll IsNot Nothing Then
            cbAddDisbursementComputeWithholdingTaxCheckAll.Checked = False
        End If

        ClearAllDisbursementRowInputs()
        RemoveDynamicDisbursementRowsKeepRow1()
        _lastSelectedOPORReceiptId = 0
        UpdateDisbursementPanelScroll()
        ApplyRemainingAmountButtonRules()
        ResetAllDisbursementWithholdingTaxCheckboxes()
    End Sub

    Private Sub ResetDisbursementOPORMultiSelect()
        'VALIDATION
        If cmbAddDisbursementOPORNo Is Nothing Then Exit Sub

        'Clear selected values
        If _selectedOPORReceiptIds IsNot Nothing Then _selectedOPORReceiptIds.Clear()
        If _selectedOPORTexts IsNot Nothing Then _selectedOPORTexts.Clear()
        _lastSelectedOPORReceiptId = 0
        _reopenOPORDropdown = False
        _isBindingOPOR = False

        'Close and dispose popup
        Try
            If _oporDrop IsNot Nothing Then _oporDrop.Close()
        Catch
        End Try

        Try
            If _oporDrop IsNot Nothing Then _oporDrop.Dispose()
        Catch
        End Try

        _oporDrop = Nothing
        _oporChecked = Nothing

        'Clear combo binding/display
        Try
            cmbAddDisbursementOPORNo.DataSource = Nothing
        Catch
        End Try

        cmbAddDisbursementOPORNo.Items.Clear()
        cmbAddDisbursementOPORNo.SelectedIndex = -1
        cmbAddDisbursementOPORNo.Text = ""
    End Sub

    Private Sub ResetAllDisbursementWithholdingTaxCheckboxes()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)
        If indices Is Nothing OrElse indices.Count = 0 Then Exit Sub

        For Each idx In indices
            Dim cb = FindCheckBoxInDisbRows(idx, "cbAddDisbursementComputeWithholdingTax")
            If cb IsNot Nothing Then
                cb.Checked = False
            End If

            'Make tax box editable again
            Dim tbTax = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)
            If tbTax IsNot Nothing Then tbTax.ReadOnly = False
        Next
    End Sub

    '=========================================================
    ' REMOVE extra dynamic disbursement rows (keeps row 1)
    '=========================================================
    Private Sub RemoveDynamicDisbursementRowsKeepRow1()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        Dim container As Control = pnlAddDisbursementRows
        Dim toRemove As New List(Of Control)

        For Each ctrl As Control In container.Controls
            If ctrl Is Nothing OrElse String.IsNullOrWhiteSpace(ctrl.Name) Then Continue For

            Dim idx As Integer = ExtractTrailingIndex(ctrl.Name)
            If idx >= 2 Then
                '✅ remove dynamic row controls (#2 and above)
                If ctrl.Name.StartsWith("tbAddDisbursement", StringComparison.OrdinalIgnoreCase) OrElse
               ctrl.Name.StartsWith("dtpAddDisbursement", StringComparison.OrdinalIgnoreCase) OrElse
               ctrl.Name.StartsWith("btnAddDisbursementDelete", StringComparison.OrdinalIgnoreCase) OrElse
               ctrl.Name.StartsWith("cbAddDisbursementComputeWithholdingTax", StringComparison.OrdinalIgnoreCase) Then

                    toRemove.Add(ctrl)
                End If

            End If
        Next

        'Remove safely
        For Each c As Control In toRemove
            Try
                container.Controls.Remove(c)
                c.Dispose()
            Catch
            End Try
        Next
        If cbAddDisbursementComputeWithholdingTaxCheckAll IsNot Nothing Then
            cbAddDisbursementComputeWithholdingTaxCheckAll.Checked = False
        End If
        'Reset scroll sizing
        UpdateDisbursementPanelScroll()

        'Re-wire handlers for remaining row 1 controls
        WireDisbursementAmountHandlers()
        WireDisbursementNetReleaseHandlers()
        WireDisbursementTotalHandlers()
        WireDisbursementFeeManualHandlers()

        WireDisbursementPercentageHandlers()
        WireDisbursementWithholdingTaxAutoHandlers()
    End Sub

    '=========================================================
    ' DV NO AUTO-INCREMENT PROMPT (Form level)
    '=========================================================
    Private _dvNoPromptGuard As Boolean = False
    Private _dvNoAutofillGuard As Boolean = False
    Private _lastDvNo1Value As String = ""

    Private Sub tbAddDisbursementDVNo1_Leave(sender As Object, e As EventArgs) Handles tbAddDisbursementDVNo1.Leave
        'VALIDATION
        If _dvNoPromptGuard OrElse _dvNoAutofillGuard Then Exit Sub
        If tbAddDisbursementDVNo1 Is Nothing Then Exit Sub
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        Dim baseText As String = If(tbAddDisbursementDVNo1.Text, "").Trim()
        If baseText = "" Then Exit Sub

        'Avoid prompting if nothing changed
        If String.Equals(baseText, _lastDvNo1Value, StringComparison.Ordinal) Then Exit Sub

        'Need at least 2 rows to increment
        Dim rowCount As Integer = GetCurrentDisbursementRowCount()
        If rowCount <= 1 Then
            _lastDvNo1Value = baseText
            Exit Sub
        End If

        'Must end with a number to increment
        Dim prefix As String = ""
        Dim startNum As Integer = 0
        Dim numWidth As Integer = 0
        If Not TrySplitTrailingNumber(baseText, prefix, startNum, numWidth) Then
            MessageBox.Show("DV Ref No must end with a number to auto-increment (example: 2026-02-0001).",
                        "Auto Increment", MessageBoxButtons.OK, MessageBoxIcon.Information)
            _lastDvNo1Value = baseText
            Exit Sub
        End If

        _dvNoPromptGuard = True
        Try
            Dim ans = MessageBox.Show("Auto-increment DV Ref No for the rows below?",
                                  "Auto Increment",
                                  MessageBoxButtons.YesNo,
                                  MessageBoxIcon.Question)

            If ans <> DialogResult.Yes Then
                _lastDvNo1Value = baseText
                Exit Sub
            End If
        Finally
            _dvNoPromptGuard = False
        End Try

        'Apply increment to DVNo2..N
        _dvNoAutofillGuard = True
        Try
            AutoIncrementDvNoBelow(prefix, startNum, numWidth)
            _lastDvNo1Value = baseText
        Finally
            _dvNoAutofillGuard = False
        End Try
    End Sub

    Private Function TrySplitTrailingNumber(input As String, ByRef prefix As String, ByRef number As Integer, ByRef width As Integer) As Boolean
        prefix = ""
        number = 0
        width = 0

        'VALIDATION
        If String.IsNullOrWhiteSpace(input) Then Return False

        Dim s As String = input.Trim()

        'Find trailing digits
        Dim i As Integer = s.Length - 1
        While i >= 0 AndAlso Char.IsDigit(s(i))
            i -= 1
        End While

        Dim digits As String = s.Substring(i + 1)
        If digits = "" Then Return False

        Dim n As Integer
        If Not Integer.TryParse(digits, n) Then Return False

        prefix = s.Substring(0, i + 1)
        number = n
        width = digits.Length
        Return True
    End Function

    Private Sub AutoIncrementDvNoBelow(prefix As String, startNum As Integer, width As Integer)
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        If width <= 0 Then Exit Sub
        If startNum < 0 Then startNum = 0

        Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)
        If indices Is Nothing OrElse indices.Count <= 1 Then Exit Sub

        indices.Sort()

        Dim nextNum As Integer = startNum

        For Each idx In indices
            If idx <= 1 Then Continue For 'only below row 1

            nextNum += 1

            Dim tb As TextBox = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDVNo{idx}"), TextBox)
            If tb Is Nothing Then Continue For

            '✅ Overwrite rows below (as requested)
            Dim newDv As String = prefix & nextNum.ToString(New String("0"c, width))
            tb.Text = newDv
        Next
    End Sub
    Private Sub ClearAllDisbursementRowInputs()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For Each c As Control In pnlAddDisbursementRows.Controls
            If c Is Nothing OrElse String.IsNullOrWhiteSpace(c.Name) Then Continue For

            'Clear ALL textboxes for every row (1..N)
            Dim tb = TryCast(c, TextBox)
            If tb IsNot Nothing Then
                If c.Name.StartsWith("tbAddDisbursement", StringComparison.OrdinalIgnoreCase) Then
                    tb.Clear()
                End If
            End If

            'Reset ALL datepickers for every row (1..N)
            Dim dtp = TryCast(c, DateTimePicker)
            If dtp IsNot Nothing Then
                If c.Name.StartsWith("dtpAddDisbursement", StringComparison.OrdinalIgnoreCase) Then
                    dtp.Value = Date.Today
                End If
            End If

            '✅ NEW: reset ALL withholding-tax compute checkboxes (row 1 + dynamic rows)
            Dim cb = TryCast(c, CheckBox)
            If cb IsNot Nothing Then
                If c.Name.StartsWith("cbAddDisbursementComputeWithholdingTax", StringComparison.OrdinalIgnoreCase) Then
                    cb.Checked = False
                End If
            End If
        Next

        '✅ Uncheck fee checkboxes (if present)
        If cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked Then
            cbAddDisbursementExecutionFee.Checked = False
        End If

        If cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked Then
            cbAddDisbursementDepositFee.Checked = False
        End If

        If cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked Then
            cbAddDisbursementBoth.Checked = False
        End If

        '✅ NEW: make withholding tax boxes editable again (row 1 + dynamic)
        Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)
        If indices IsNot Nothing AndAlso indices.Count > 0 Then
            For Each idx In indices
                Dim tbTax = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementWithholdingTax{idx}"), TextBox)
                If tbTax IsNot Nothing Then tbTax.ReadOnly = False
            Next
        End If

        If cbAddDisbursementComputeWithholdingTaxCheckAll IsNot Nothing Then
            cbAddDisbursementComputeWithholdingTaxCheckAll.Checked = False
        End If

        'Optional: set numeric defaults for ALL rows after clearing
        SetDisbursementDefaultsAllRows()
    End Sub

    Private Sub SetDisbursementDefaultsAllRows()
        'VALIDATION
        If pnlAddDisbursementRows Is Nothing Then Exit Sub

        For Each c As Control In pnlAddDisbursementRows.Controls
            If c Is Nothing OrElse String.IsNullOrWhiteSpace(c.Name) Then Continue For

            Dim tb = TryCast(c, TextBox)
            If tb Is Nothing Then Continue For

            'Defaults for numeric fields (all rows)
            If c.Name.StartsWith("tbAddDisbursementPercentage", StringComparison.OrdinalIgnoreCase) Then
            ElseIf c.Name.StartsWith("tbAddDisbursementAmountAvailable", StringComparison.OrdinalIgnoreCase) Then
            ElseIf c.Name.StartsWith("tbAddDisbursementExecutionFee", StringComparison.OrdinalIgnoreCase) Then
            ElseIf c.Name.StartsWith("tbAddDisbursementDepositFee", StringComparison.OrdinalIgnoreCase) Then
            ElseIf c.Name.StartsWith("tbAddDisbursementWithholdingTax", StringComparison.OrdinalIgnoreCase) Then
            ElseIf c.Name.StartsWith("tbAddDisbursementNetRelease", StringComparison.OrdinalIgnoreCase) Then
            End If
        Next
    End Sub

    Private Sub ClearDisbursementRow1()
        'VALIDATION: check row 1 controls exist before clearing
        If tbAddDisbursementPayee1 IsNot Nothing Then tbAddDisbursementPayee1.Clear()
        If tbAddDisbursementDVNo1 IsNot Nothing Then tbAddDisbursementDVNo1.Clear()
        If tbAddDisbursementAmount1 IsNot Nothing Then tbAddDisbursementAmount1.Clear()
        If tbAddDisbursementPercentage1 IsNot Nothing Then tbAddDisbursementPercentage1.Clear()
        If tbAddDisbursementAmountAvailable1 IsNot Nothing Then tbAddDisbursementAmountAvailable1.Clear()
        If tbAddDisbursementExecutionFee1 IsNot Nothing Then tbAddDisbursementExecutionFee1.Clear()
        If tbAddDisbursementDepositFee1 IsNot Nothing Then tbAddDisbursementDepositFee1.Clear()
        If tbAddDisbursementWithholdingTax1 IsNot Nothing Then tbAddDisbursementWithholdingTax1.Clear()
        If tbAddDisbursementNetRelease1 IsNot Nothing Then tbAddDisbursementNetRelease1.Clear()
        If cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked Then cbAddDisbursementBoth.Checked = False
    End Sub

    '=========================
    ' PLACEHOLDER resets for other tabs (VALIDATED)
    '=========================
    Private Sub ResetDashboardPage()
        'Add clears here if you have dashboard filters/inputs
    End Sub

    Private Sub ResetUserPage()
        'Add clears here if you have user inputs/search boxes
    End Sub

    Private Sub ResetRecordsPage()
        'Example: clear search box
        If tbRecordsSearch IsNot Nothing Then tbRecordsSearch.Clear()
        'Optional: clear dgvRecords filter
        ApplyRecordsSearchFilter()
    End Sub

    Private Function GetSupportingMaxLineCount(totalCollection As Decimal) As Integer
        'VALIDATION
        If totalCollection < 0D Then Return 2
        Dim execLines As Integer = If(totalCollection >= 150000D, 10, 2)
        Dim depLines As Integer = If(totalCollection > 18000D, 10, 2)
        Return Math.Max(execLines, depLines)
    End Function

    '1) UPDATE FeeLine class
    Private Class FeeLine
        Public Property Label As String
        Public Property Value As String

        '✅ single underline below
        Public Property UnderlineBottom As Boolean

        '✅ line above (inside line box)
        Public Property UnderlineTop As Boolean

        '✅ double underline below
        Public Property UnderlineDoubleBottom As Boolean

        Public Sub New(lbl As String,
               val As String,
               Optional underlineBottom As Boolean = False,
               Optional underlineTop As Boolean = False,
               Optional underlineDoubleBottom As Boolean = False)
            Label = lbl
            Value = val

            '✅ FIX: assign to the properties (Me.)
            Me.UnderlineBottom = underlineBottom
            Me.UnderlineTop = underlineTop
            Me.UnderlineDoubleBottom = underlineDoubleBottom
        End Sub
    End Class

    '=========================================================
    ' BREAKDOWN: SIMPLE EXEC (must match ComputeExecutionFee(a))
    ' Formula when a > 150,000:
    '   exec = ((a - 150,000) / 1000) * 10 + 1000
    '=========================================================
    Private Function BuildExecBreakdown(a As Decimal, execFee As Decimal) As List(Of FeeLine)
        Dim lines As New List(Of FeeLine)

        'VALIDATION
        If a < 0D Then a = 0D
        If execFee < 0D Then execFee = 0D

        lines.Add(New FeeLine("AWARD", MoneyN2(a)))

        If a > 150000D Then
            lines.Add(New FeeLine("LESS:", MoneyParen(150000D)))

            Dim excess As Decimal = a - 150000D
            If excess < 0D Then excess = 0D
            lines.Add(New FeeLine("SUB-TOTAL", MoneyN2(excess), underlineTop:=True))

            lines.Add(New FeeLine("DIVIDE", "1000"))
            Dim divv As Decimal = excess / 1000D
            lines.Add(New FeeLine("SUB-TOTAL", MoneyN2(divv), underlineTop:=True))

            lines.Add(New FeeLine("MULTIPLY", "10", underlineBottom:=True))
            Dim addl As Decimal = divv * 10D
            lines.Add(New FeeLine("ADD'L EXEC. FEE", MoneyN2(addl)))

            lines.Add(New FeeLine("BASE EXEC. FEE", MoneyN2(1000D)))

            lines.Add(New FeeLine("TOTAL EXEC. FEE", MoneyN2(execFee),
                          underlineTop:=True,
                          underlineDoubleBottom:=True))
        Else
            lines.Add(New FeeLine("TOTAL EXEC. FEE", MoneyN2(execFee),
                          underlineTop:=True,
                          underlineDoubleBottom:=True))
        End If

        Return lines
    End Function

    '=========================================================
    ' BREAKDOWN: SIMPLE DEP (must match ComputeDepositFee(a))
    ' Formula when a > 18,000:
    '   dep = (a - 18,000) * 0.005 + 110
    '=========================================================
    Private Function BuildDepBreakdown(a As Decimal, depFee As Decimal) As List(Of FeeLine)
        Dim lines As New List(Of FeeLine)

        'VALIDATION
        If a < 0D Then a = 0D
        If depFee < 0D Then depFee = 0D

        lines.Add(New FeeLine("AWARD", MoneyN2(a)))

        If a > 18000D Then
            lines.Add(New FeeLine("LESS:", MoneyParen(18000D)))

            Dim excess As Decimal = a - 18000D
            If excess < 0D Then excess = 0D
            lines.Add(New FeeLine("SUB-TOTAL", MoneyN2(excess), underlineTop:=True))

            lines.Add(New FeeLine("MULTIPLY", "0.005", underlineBottom:=True))
            Dim addl As Decimal = excess * 0.005D
            lines.Add(New FeeLine("ADD'L DEP. FEE", MoneyN2(addl)))

            lines.Add(New FeeLine("BASE DEP. FEE", MoneyN2(110D)))

            lines.Add(New FeeLine("TOTAL DEP. FEE", MoneyN2(depFee),
                          underlineTop:=True,
                          underlineDoubleBottom:=True))
        Else
            lines.Add(New FeeLine("TOTAL DEP. FEE", MoneyN2(depFee),
                          underlineTop:=True,
                          underlineDoubleBottom:=True))
        End If

        Return lines
    End Function

    Private _dvLastScale As Single = 1.0F
    '4) UPDATE DrawFeeBlock to draw top line + single/double underline
    Private Sub DrawFeeBlock(g As Graphics,
                     x As Integer,
                     y As Integer,
                     w As Integer,
                     lines As List(Of FeeLine),
                     fontBody As Font)
        'VALIDATION
        If g Is Nothing Then Exit Sub
        If w <= 0 Then Exit Sub
        If lines Is Nothing OrElse lines.Count = 0 Then Exit Sub
        If fontBody Is Nothing Then Exit Sub

        Dim lineGap As Integer = 4
        Dim sfRight As New StringFormat() With {
        .Alignment = StringAlignment.Far,
        .LineAlignment = StringAlignment.Near
    }

        Dim valueRight As Integer = x + w

        'Read the current scale directly from the Graphics transform
        Dim sc As Single = 1.0F
        Try
            Dim m As Drawing2D.Matrix = g.Transform
            Dim elems() As Single = m.Elements
            If elems IsNot Nothing AndAlso elems.Length > 0 AndAlso elems(0) > 0.01F Then
                sc = elems(0)
            End If
        Catch
            sc = 1.0F
        End Try

        'Use a slightly thinner line so double underline separates better
        Dim thick As Single = 0.75F / sc
        If thick < 0.8F Then thick = 0.8F
        If thick > 1.0F Then thick = 1.0F

        'Increase spacing so the 2 lines do not merge visually
        Dim gap2 As Single = 3.0F / sc
        If gap2 < 2.2F Then gap2 = 2.2F
        If gap2 > 4.0F Then gap2 = 4.0F

        For Each ln In lines
            'Label (left)
            g.DrawString(ln.Label, fontBody, Brushes.Black, x, y)

            'Value (right)
            g.DrawString(ln.Value, fontBody, Brushes.Black, New RectangleF(x, y, w, 1000), sfRight)

            'Underline should appear under the value area (right side)
            Dim valueAreaLeft As Single = x + (w * 0.55F)

            'Try to align with the value text width (best-effort)
            Dim valW As Single = 0.0F
            Try
                valW = g.MeasureString(ln.Value, fontBody).Width
            Catch
                valW = 0.0F
            End Try

            Dim x1 As Single = If(valW > 0, Math.Max(valueAreaLeft, valueRight - valW), valueAreaLeft)

            'Y positions inside the row band
            Dim topOffset As Single = 4.0F / sc
            If topOffset < 3.0F Then topOffset = 3.0F
            If topOffset > 6.0F Then topOffset = 6.0F

            Dim yTop As Single = y - topOffset

            'Keep underline slightly below the number
            Dim bottomOffset As Single = 0.3F
            Dim yBot As Single = y + fontBody.Height - bottomOffset

            'Top line
            If ln.UnderlineTop Then
                g.FillRectangle(Brushes.Black, x1, yTop, valueRight - x1, thick)
            End If

            'Single underline
            If ln.UnderlineBottom Then
                g.FillRectangle(Brushes.Black, x1, yBot, valueRight - x1, thick)
            End If

            'Double underline
            If ln.UnderlineDoubleBottom Then
                g.FillRectangle(Brushes.Black, x1, yBot, valueRight - x1, thick)
                g.FillRectangle(Brushes.Black, x1, yBot + gap2, valueRight - x1, thick)
            End If

            y += fontBody.Height + lineGap
        Next
    End Sub

    Private Function MeasureWrappedHeight(g As Graphics, text As String, font As Font, maxWidth As Integer) As Integer
        'VALIDATION
        If g Is Nothing Then Return 0
        If font Is Nothing Then Return 0
        If String.IsNullOrEmpty(text) Then Return 0
        If maxWidth <= 0 Then Return 0

        Dim sz As SizeF = g.MeasureString(text, font, maxWidth)
        Return CInt(Math.Ceiling(sz.Height))
    End Function

    Private Sub DrawWrappedString(g As Graphics, text As String, font As Font, brush As Brush, x As Integer, y As Integer, maxWidth As Integer)
        'VALIDATION
        If g Is Nothing Then Exit Sub
        If font Is Nothing Then Exit Sub
        If brush Is Nothing Then Exit Sub
        If String.IsNullOrEmpty(text) Then Exit Sub
        If maxWidth <= 0 Then Exit Sub

        Dim rect As New RectangleF(x, y, maxWidth, 10000)
        g.DrawString(text, font, brush, rect)
    End Sub

    Private Function GetColumnHeaderText(dgv As DataGridView, colName As String) As String
        'VALIDATION
        If dgv Is Nothing OrElse String.IsNullOrWhiteSpace(colName) Then Return colName

        If dgv.Columns.Contains(colName) Then
            Dim h = dgv.Columns(colName).HeaderText
            If Not String.IsNullOrWhiteSpace(h) Then Return h
        End If

        Return colName
    End Function

    Private Function IsNumericColumn(colName As String) As Boolean
        'VALIDATION
        If String.IsNullOrWhiteSpace(colName) Then Return False

        Dim n = colName.ToLowerInvariant()
        Return (n = "amount" OrElse n = "percentage" OrElse n = "amount_available" OrElse n = "exec_fee" OrElse n = "deposit_fee" OrElse n = "tax" OrElse n = "__net_release__")
    End Function

    Private Function SafeCellValue(r As DataGridViewRow, colName As String) As Object
        'VALIDATION
        If r Is Nothing OrElse String.IsNullOrWhiteSpace(colName) Then Return Nothing
        If dgvDisbursement Is Nothing OrElse Not dgvDisbursement.Columns.Contains(colName) Then Return Nothing

        Return r.Cells(colName).Value
    End Function

    Private Function FormatCellValue(colName As String, obj As Object) As String
        'VALIDATION
        If String.IsNullOrWhiteSpace(colName) Then Return ""
        If obj Is Nothing OrElse obj Is DBNull.Value Then Return ""

        If IsNumericColumn(colName) Then
            Dim d As Decimal
            If Decimal.TryParse(obj.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, d) OrElse
               Decimal.TryParse(obj.ToString(), NumberStyles.Any, CultureInfo.CurrentCulture, d) Then
                Return d.ToString("N2")
            End If
        End If

        If colName.IndexOf("date", StringComparison.OrdinalIgnoreCase) >= 0 Then
            Dim dt As DateTime
            If DateTime.TryParse(obj.ToString(), dt) Then Return dt.ToString("yyyy-MM-dd")
        End If

        Return obj.ToString()
    End Function

    Private Function GetRowDecimal(r As DataGridViewRow, colName As String) As Decimal
        'VALIDATION
        If r Is Nothing OrElse String.IsNullOrWhiteSpace(colName) Then Return 0D
        If dgvDisbursement Is Nothing OrElse Not dgvDisbursement.Columns.Contains(colName) Then Return 0D

        Dim obj = r.Cells(colName).Value
        If obj Is Nothing OrElse obj Is DBNull.Value Then Return 0D

        Dim d As Decimal
        If Decimal.TryParse(obj.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, d) OrElse
           Decimal.TryParse(obj.ToString(), NumberStyles.Any, CultureInfo.CurrentCulture, d) Then
            Return d
        End If

        Return 0D
    End Function

    Private Sub DrawCellText(g As Graphics, text As String, f As Font, rect As Rectangle, alignRight As Boolean)
        'VALIDATION
        If g Is Nothing Then Exit Sub
        If f Is Nothing Then Exit Sub
        If rect.Width <= 0 OrElse rect.Height <= 0 Then Exit Sub

        Dim sf As New StringFormat() With {
            .LineAlignment = StringAlignment.Center,
            .Trimming = StringTrimming.EllipsisCharacter
        }
        sf.Alignment = If(alignRight, StringAlignment.Far, StringAlignment.Near)

        Dim pad As Integer = 6
        Dim r As New Rectangle(rect.X + pad, rect.Y, rect.Width - (pad * 2), rect.Height)
        g.DrawString(If(text, ""), f, Brushes.Black, r, sf)
    End Sub

    Private Function ResolveDocketNumberForPreview() As String
        'VALIDATION
        Dim txt As String = ""

        If lblDisbursementDocketNumber1 IsNot Nothing AndAlso lblDisbursementDocketNumber1.Text.Trim() <> "" Then
            txt = lblDisbursementDocketNumber1.Text.Trim()
        ElseIf lblCollectionDocketNumber1 IsNot Nothing AndAlso lblCollectionDocketNumber.Text.Trim() <> "" Then
            txt = lblCollectionDocketNumber.Text.Trim()
        ElseIf lblAddDisbursementDocketNumber IsNot Nothing AndAlso lblAddDisbursementDocketNumber.Text.Trim() <> "" Then
            txt = lblAddDisbursementDocketNumber.Text.Trim()
        End If

        Return ExtractDocketFromLabel(txt)
    End Function

    Private Sub UpdateAddDisbursementTotalCollection_BySelectedReceiptNo(recId As Integer)
        'VALIDATION
        If recId <= 0 Then Exit Sub
        If String.IsNullOrWhiteSpace(ms_connection2) Then Exit Sub
        If lblAddDisbursementTotalCollection Is Nothing Then Exit Sub
        If cmbAddDisbursementOPORNo Is Nothing Then Exit Sub

        Dim refNo As String = If(cmbAddDisbursementOPORNo.SelectedValue, "").ToString().Trim()
        If refNo = "" Then
            lblAddDisbursementTotalCollection.Text = "Total Collection : 0.00"
            Exit Sub
        End If

        'This matches your logic: SUM(col.amount) where rec.pointer IN (receipt pointers...)
        'Receipt pointers are those under the active SL record and with the selected reference_no.
        Dim sql As String =
"SELECT IFNULL(SUM(col.amount),0) AS amount
FROM test_main_nlrc_db.new_sl_receipt rec
JOIN test_main_nlrc_db.new_sl_collection col ON col.sl_receipt_pointer = rec.pointer
WHERE rec.pointer IN (
    SELECT r2.pointer
    FROM test_main_nlrc_db.new_sl_receipt r2
    WHERE r2.sl_records_pointer = @rec_id
      AND r2.reference_no = @ref_no
);"

        Try
            Dim total As Decimal = 0D

            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.Add("@rec_id", MySqlDbType.Int32).Value = recId
                    cmd.Parameters.Add("@ref_no", MySqlDbType.VarChar).Value = refNo

                    Dim obj = cmd.ExecuteScalar()
                    If obj IsNot Nothing AndAlso obj IsNot DBNull.Value Then
                        Decimal.TryParse(obj.ToString(), total)
                    End If
                End Using
            End Using

            lblAddDisbursementTotalCollection.Text = "Total Collection : " & total.ToString("N2")

        Catch ex As Exception
            MessageBox.Show("Failed to compute Total Collection for selected Receipt No." & Environment.NewLine & ex.Message,
                        "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            lblAddDisbursementTotalCollection.Text = "Total Collection : 0.00"
        End Try
    End Sub

    Private Sub cmbAddDisbursementOPORNo_SelectedValueChanged(sender As Object, e As EventArgs) _
    Handles cmbAddDisbursementOPORNo.SelectedValueChanged
        Me.BeginInvoke(New Action(Sub()
                                      UpdateAddDisbursementTotalCollection_BySelectedReferenceNos(_activeRecId)
                                  End Sub))
    End Sub

    Private Function GetComputeBasisAmount(ByRef sourceLabel As String) As Decimal
        sourceLabel = "Total Collection"

        Dim mode As Integer = GetSelectedExecutionComputeFromMode()

        Select Case mode
            Case 1
                sourceLabel = "Available Amount"

                'VALIDATION
                If tbAddDisbursementTotalAmountAvailable Is Nothing Then Return 0D
                Return ReadDecimalFromTextBox(tbAddDisbursementTotalAmountAvailable)

            Case 2
                sourceLabel = "Remaining Amount"

                'VALIDATION
                If lblAddDisbursementRemainingAmount Is Nothing Then Return 0D
                Return ParseMoneyFromRemainingLabel(lblAddDisbursementRemainingAmount)

            Case Else
                sourceLabel = "Total Collection"

                'VALIDATION
                If lblAddDisbursementTotalCollection Is Nothing Then Return 0D
                Return ParseMoneyFromLabel(lblAddDisbursementTotalCollection, "Total Collection :")
        End Select
    End Function

    Private Sub RedistributeExistingFeeRowsFromTotals()
        'VALIDATION
        If _redistributeFeeGuard Then Exit Sub
        If pnlAddDisbursementRows Is Nothing Then Exit Sub
        If tbAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub
        If tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub

        Dim indices As List(Of Integer) = GetDisbursementRowIndices(pnlAddDisbursementRows)
        If indices Is Nothing OrElse indices.Count = 0 Then Exit Sub

        Dim targetExecTotal As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAddDisbursementTotalExecutionFee.Text)), 2, MidpointRounding.AwayFromZero)
        Dim targetDepTotal As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbAddDisbursementTotalDepositFee.Text)), 2, MidpointRounding.AwayFromZero)

        Dim execBoxes As New List(Of Tuple(Of Integer, TextBox, Decimal))()
        Dim depBoxes As New List(Of Tuple(Of Integer, TextBox, Decimal))()

        Dim currentExecTotal As Decimal = 0D
        Dim currentDepTotal As Decimal = 0D

        'Collect current row fee values
        For Each idx As Integer In indices.OrderBy(Function(x) x)
            Dim tbExec = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementExecutionFee{idx}"), TextBox)
            Dim tbDep = TryCast(FindOne(pnlAddDisbursementRows, $"tbAddDisbursementDepositFee{idx}"), TextBox)

            If tbExec IsNot Nothing Then
                Dim execVal As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbExec.Text)), 2, MidpointRounding.AwayFromZero)
                execBoxes.Add(Tuple.Create(idx, tbExec, execVal))
                currentExecTotal += execVal
            End If

            If tbDep IsNot Nothing Then
                Dim depVal As Decimal = Math.Round(Math.Max(0D, ToDecimalSafe(tbDep.Text)), 2, MidpointRounding.AwayFromZero)
                depBoxes.Add(Tuple.Create(idx, tbDep, depVal))
                currentDepTotal += depVal
            End If
        Next

        currentExecTotal = Math.Round(currentExecTotal, 2, MidpointRounding.AwayFromZero)
        currentDepTotal = Math.Round(currentDepTotal, 2, MidpointRounding.AwayFromZero)

        _redistributeFeeGuard = True
        Try
            '=========================================================
            ' EXECUTION FEE REDISTRIBUTION
            '=========================================================
            If execBoxes.Count > 0 Then
                If targetExecTotal <= 0D Then
                    For Each item In execBoxes
                        SafeSetText(item.Item2, "0.00")
                    Next
                ElseIf currentExecTotal > 0D Then
                    Dim runningExec As Decimal = 0D

                    For i As Integer = 0 To execBoxes.Count - 1
                        Dim idx As Integer = execBoxes(i).Item1
                        Dim tbExec As TextBox = execBoxes(i).Item2
                        Dim oldVal As Decimal = execBoxes(i).Item3

                        Dim newVal As Decimal
                        If i < execBoxes.Count - 1 Then
                            newVal = Math.Round((oldVal / currentExecTotal) * targetExecTotal, 2, MidpointRounding.AwayFromZero)
                            runningExec += newVal
                        Else
                            newVal = Math.Round(targetExecTotal - runningExec, 2, MidpointRounding.AwayFromZero)
                            If newVal < 0D Then newVal = 0D
                        End If

                        SafeSetText(tbExec, newVal.ToString("N2"))
                        ComputeNetReleaseForRow(idx)
                    Next
                Else
                    'No existing exec values yet -> fallback to amount/pct-based recompute
                    RecomputeAllDisbursementFeeColumns()
                    Exit Sub
                End If
            End If

            '=========================================================
            ' DEPOSIT FEE REDISTRIBUTION
            '=========================================================
            If depBoxes.Count > 0 Then
                If targetDepTotal <= 0D Then
                    For Each item In depBoxes
                        SafeSetText(item.Item2, "0.00")
                    Next
                ElseIf currentDepTotal > 0D Then
                    Dim runningDep As Decimal = 0D

                    For i As Integer = 0 To depBoxes.Count - 1
                        Dim idx As Integer = depBoxes(i).Item1
                        Dim tbDep As TextBox = depBoxes(i).Item2
                        Dim oldVal As Decimal = depBoxes(i).Item3

                        Dim newVal As Decimal
                        If i < depBoxes.Count - 1 Then
                            newVal = Math.Round((oldVal / currentDepTotal) * targetDepTotal, 2, MidpointRounding.AwayFromZero)
                            runningDep += newVal
                        Else
                            newVal = Math.Round(targetDepTotal - runningDep, 2, MidpointRounding.AwayFromZero)
                            If newVal < 0D Then newVal = 0D
                        End If

                        SafeSetText(tbDep, newVal.ToString("N2"))
                        ComputeNetReleaseForRow(idx)
                    Next
                Else
                    'No existing deposit values yet -> fallback to amount/pct-based recompute
                    RecomputeAllDisbursementFeeColumns()
                    Exit Sub
                End If
            End If

        Finally
            _redistributeFeeGuard = False
        End Try

        UpdateAddDisbursementTotals()
    End Sub

    Private Sub RecomputeSelectedFeeTotalsFromBasis()
        If _feeTextboxSyncGuard Then Exit Sub
        If tbAddDisbursementTotalExecutionFee Is Nothing Then Exit Sub
        If tbAddDisbursementTotalDepositFee Is Nothing Then Exit Sub

        Dim execSource As String = ""
        Dim depSource As String = ""

        Dim execBasis As Decimal = GetCurrentExecutionFeePreviewBasis(execSource)
        Dim depBasis As Decimal = GetCurrentDepositFeePreviewBasis(depSource)

        If execBasis < 0D Then execBasis = 0D
        If depBasis < 0D Then depBasis = 0D

        Dim execCode As Integer = 0
        Dim depCode As Integer = 0
        Dim execFee As Decimal = 0D
        Dim depFee As Decimal = 0D

        _feeTextboxSyncGuard = True
        Try
            If cbAddDisbursementBoth IsNot Nothing AndAlso cbAddDisbursementBoth.Checked Then
                tbAddDisbursementTotalExecutionFee.ReadOnly = True
                tbAddDisbursementTotalDepositFee.ReadOnly = True

                _manualExecPerOrder = False
                _manualDepPerOrder = False

                Dim totalBase As Decimal = Math.Max(execBasis, depBasis)

                If totalBase <= 0D Then
                    _lastExecCode = 0
                    _lastDepCode = 0
                    tbAddDisbursementTotalExecutionFee.Clear()
                    tbAddDisbursementTotalDepositFee.Clear()
                Else
                    SolveExecAndDepositFees(totalBase, execFee, depFee, execCode, depCode)
                    _lastExecCode = execCode
                    _lastDepCode = depCode
                    tbAddDisbursementTotalExecutionFee.Text = execFee.ToString("N2")
                    tbAddDisbursementTotalDepositFee.Text = depFee.ToString("N2")
                End If

                UpdateAddDisbursementTotals()
                Exit Sub
            End If

            If cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked Then
                tbAddDisbursementTotalExecutionFee.ReadOnly = True
                _manualExecPerOrder = False
            Else
                tbAddDisbursementTotalExecutionFee.ReadOnly = False
                _lastExecCode = 0
            End If

            If cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked Then
                tbAddDisbursementTotalDepositFee.ReadOnly = True
                _manualDepPerOrder = False
            Else
                tbAddDisbursementTotalDepositFee.ReadOnly = False
                _lastDepCode = 0
            End If

            '=============================
            ' Independent mode: solve both iteratively
            '=============================
            If (cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked) AndAlso
           (cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked) Then

                Dim prevExec As Decimal = -1D
                Dim prevDep As Decimal = -1D

                execFee = ReadDecimalFromTextBox(tbAddDisbursementTotalExecutionFee)
                depFee = ReadDecimalFromTextBox(tbAddDisbursementTotalDepositFee)

                For i As Integer = 1 To 5
                    Dim execCodeLocal As Integer = 0
                    Dim depCodeLocal As Integer = 0

                    Dim newExec As Decimal = 0D
                    Dim newDep As Decimal = 0D

                    If execBasis > 0D Then
                        newExec = ComputeExecutionFee_Independent(execBasis, depFee, execCodeLocal)
                    End If

                    If depBasis > 0D Then
                        newDep = ComputeDepositFee_Independent(depBasis, newExec, depCodeLocal)
                    End If

                    newExec = Math.Round(Math.Max(0D, newExec), 2, MidpointRounding.AwayFromZero)
                    newDep = Math.Round(Math.Max(0D, newDep), 2, MidpointRounding.AwayFromZero)

                    execFee = newExec
                    depFee = newDep
                    execCode = execCodeLocal
                    depCode = depCodeLocal

                    If execFee = prevExec AndAlso depFee = prevDep Then Exit For

                    prevExec = execFee
                    prevDep = depFee
                Next

                _lastExecCode = execCode
                _lastDepCode = depCode

                tbAddDisbursementTotalExecutionFee.Text = execFee.ToString("N2")
                tbAddDisbursementTotalDepositFee.Text = depFee.ToString("N2")

            Else
                If cbAddDisbursementExecutionFee IsNot Nothing AndAlso cbAddDisbursementExecutionFee.Checked Then
                    If execBasis <= 0D Then
                        _lastExecCode = 0
                        tbAddDisbursementTotalExecutionFee.Clear()
                    Else
                        Dim depForFormula As Decimal = ReadDecimalFromTextBox(tbAddDisbursementTotalDepositFee)
                        execFee = ComputeExecutionFee_Independent(execBasis, depForFormula, execCode)
                        execFee = Math.Round(Math.Max(0D, execFee), 2, MidpointRounding.AwayFromZero)
                        _lastExecCode = execCode
                        tbAddDisbursementTotalExecutionFee.Text = execFee.ToString("N2")
                    End If
                End If

                If cbAddDisbursementDepositFee IsNot Nothing AndAlso cbAddDisbursementDepositFee.Checked Then
                    If depBasis <= 0D Then
                        _lastDepCode = 0
                        tbAddDisbursementTotalDepositFee.Clear()
                    Else
                        Dim execForFormula As Decimal = ReadDecimalFromTextBox(tbAddDisbursementTotalExecutionFee)
                        depFee = ComputeDepositFee_Independent(depBasis, execForFormula, depCode)
                        depFee = Math.Round(Math.Max(0D, depFee), 2, MidpointRounding.AwayFromZero)
                        _lastDepCode = depCode
                        tbAddDisbursementTotalDepositFee.Text = depFee.ToString("N2")
                    End If
                End If
            End If

        Finally
            _feeTextboxSyncGuard = False
        End Try

        UpdateAddDisbursementTotals()
    End Sub

    Private Sub cmbAddDisbursementComputeFrom_SelectionChangeCommitted(sender As Object, e As EventArgs) Handles cmbAddDisbursementComputeFromExcecutionFee.SelectionChangeCommitted
        RecomputeSelectedFeeTotalsFromBasis()
    End Sub

    Private Sub cmbAddDisbursementComputeFromDepositFee_SelectionChangeCommitted(sender As Object, e As EventArgs) _
Handles cmbAddDisbursementComputeFromDepositFee.SelectionChangeCommitted

        RecomputeSelectedFeeTotalsFromBasis()
    End Sub


    Private Function ResolveCaseTitleForPreview() As String
        'VALIDATION
        If lblDisbursementCaseTitle1 IsNot Nothing AndAlso lblDisbursementCaseTitle1.Text.Trim() <> "" Then
            Return lblDisbursementCaseTitle1.Text.Trim()
        End If
        If lblCollectionCaseTitle1 IsNot Nothing AndAlso lblCollectionCaseTitle1.Text.Trim() <> "" Then
            Return lblCollectionCaseTitle1.Text.Trim()
        End If
        Return ""
    End Function

    Private Function ResolveTotalCollectionLabel() As Label
        'VALIDATION
        If lblAddDisbursementTotalCollection IsNot Nothing Then Return lblAddDisbursementTotalCollection
        If lblDisbursementTotalCollection IsNot Nothing Then Return lblDisbursementTotalCollection

        Dim tmp As New Label()
        tmp.Text = "Total Collection : 0.00"
        Return tmp
    End Function

    Private Function MoneyN2(v As Decimal) As String
        Return v.ToString("N2")
    End Function

    Private Function MoneyParen(v As Decimal) As String
        Return "(" & v.ToString("N2") & ")"
    End Function

    '=========================================================
    ' SUPPORTING COMPUTATION (ALWAYS BOTH)
    ' - Uses NON-independent breakdowns
    '   BuildExecBreakdown -> ComputeExecutionFee(a)
    '   BuildDepBreakdown  -> ComputeDepositFee(a)
    '=========================================================
    Private Sub DrawSupportingComputationBlocks(g As Graphics,
                                           areaLeft As Integer,
                                           topY As Integer,
                                           areaWidth As Integer,
                                           totalCollection As Decimal,
                                           execFee As Decimal,
                                           depFee As Decimal,
                                           fontTitle As Font,
                                           fontBody As Font)
        'VALIDATION
        If g Is Nothing Then Exit Sub
        If areaWidth <= 0 Then Exit Sub
        If fontTitle Is Nothing OrElse fontBody Is Nothing Then Exit Sub

        Dim gap As Integer = 60
        Dim blockWidth As Integer = (areaWidth - gap) \ 2
        If blockWidth < 200 Then Exit Sub

        Dim leftX As Integer = areaLeft + ((areaWidth - ((blockWidth * 2) + gap)) \ 2)
        Dim rightX As Integer = leftX + blockWidth + gap

        Dim y As Integer = topY

        g.DrawString("*SUPPORTING COMPUTATION", fontTitle, Brushes.Black, leftX, y)
        y += fontTitle.Height + 8

        Dim execLines As List(Of FeeLine) = BuildExecBreakdown(totalCollection, execFee)
        Dim depLines As List(Of FeeLine) = BuildDepBreakdown(totalCollection, depFee)

        DrawFeeBlock(g, leftX, y, blockWidth, execLines, fontBody)
        DrawFeeBlock(g, rightX, y, blockWidth, depLines, fontBody)
    End Sub

    '=========================================================
    ' SUPPORTING COMPUTATION (FLEXIBLE)
    ' - showExec/showDep decide which blocks to draw
    ' - when both TRUE -> side-by-side
    ' - when one TRUE  -> centered single block
    '
    ' IMPORTANT:
    ' - If useIndependent=True, uses PHOTO/CROSS-SUB formulas:
    '     Exec: BuildExecBreakdown_Independent(a, execFee, depFee)
    '     Dep : BuildDepBreakdown_Independent(a, depFee, execFee)
    ' - Else uses simple formulas:
    '     Exec: BuildExecBreakdown(a, execFee)
    '     Dep : BuildDepBreakdown(a, depFee)
    '=========================================================
    Friend Sub DrawSupportingComputationBlocks_Flexible(g As Graphics,
                                                    areaLeft As Integer,
                                                    topY As Integer,
                                                    areaWidth As Integer,
                                                    totalCollection As Decimal,
                                                    execFee As Decimal,
                                                    depFee As Decimal,
                                                    showExec As Boolean,
                                                    showDep As Boolean,
                                                    fontTitle As Font,
                                                    fontBody As Font,
                                                    execUsesIndependent As Boolean,
                                                    depUsesIndependent As Boolean,
                                                    Optional execPerOrderPrompt As Boolean = False,
                                                    Optional depPerOrderPrompt As Boolean = False)
        If g Is Nothing Then Exit Sub
        If areaWidth <= 0 Then Exit Sub
        If fontTitle Is Nothing OrElse fontBody Is Nothing Then Exit Sub
        If Not showExec AndAlso Not showDep Then Exit Sub

        Dim y As Integer = topY

        g.DrawString("*SUPPORTING COMPUTATION", fontTitle, Brushes.Black, areaLeft, y)
        y += fontTitle.Height + 8

        Dim gap As Integer = 60

        If showExec AndAlso showDep Then
            Dim blockWidth As Integer = (areaWidth - gap) \ 2
            If blockWidth < 200 Then Exit Sub

            Dim leftX As Integer = areaLeft + ((areaWidth - ((blockWidth * 2) + gap)) \ 2)
            Dim rightX As Integer = leftX + blockWidth + gap

            If execPerOrderPrompt Then
                DrawPerOrderReleaseBlock(g, leftX, y, blockWidth, fontTitle, fontBody, "EXECUTION FEE")
            Else
                Dim execLines As List(Of FeeLine)
                If execUsesIndependent Then
                    execLines = BuildExecBreakdown_Independent(totalCollection, execFee, depFee)
                Else
                    execLines = BuildExecBreakdown(totalCollection, execFee)
                End If
                DrawFeeBlock(g, leftX, y, blockWidth, execLines, fontBody)
            End If

            If depPerOrderPrompt Then
                DrawPerOrderReleaseBlock(g, rightX, y, blockWidth, fontTitle, fontBody, "DEPOSIT FEE")
            Else
                Dim depLines As List(Of FeeLine)
                If depUsesIndependent Then
                    depLines = BuildDepBreakdown_Independent(totalCollection, depFee, execFee)
                Else
                    depLines = BuildDepBreakdown(totalCollection, depFee)
                End If
                DrawFeeBlock(g, rightX, y, blockWidth, depLines, fontBody)
            End If

            Exit Sub
        End If

        Dim singleW As Integer = Math.Min(areaWidth, 520)
        If singleW < 260 Then singleW = areaWidth
        Dim singleX As Integer = areaLeft + ((areaWidth - singleW) \ 2)

        If showExec Then
            If execPerOrderPrompt Then
                DrawPerOrderReleaseBlock(g, singleX, y, singleW, fontTitle, fontBody, "EXECUTION FEE")
            Else
                Dim execLines As List(Of FeeLine)
                If execUsesIndependent Then
                    execLines = BuildExecBreakdown_Independent(totalCollection, execFee, depFee)
                Else
                    execLines = BuildExecBreakdown(totalCollection, execFee)
                End If
                DrawFeeBlock(g, singleX, y, singleW, execLines, fontBody)
            End If

        ElseIf showDep Then
            If depPerOrderPrompt Then
                DrawPerOrderReleaseBlock(g, singleX, y, singleW, fontTitle, fontBody, "DEPOSIT FEE")
            Else
                Dim depLines As List(Of FeeLine)
                If depUsesIndependent Then
                    depLines = BuildDepBreakdown_Independent(totalCollection, depFee, execFee)
                Else
                    depLines = BuildDepBreakdown(totalCollection, depFee)
                End If
                DrawFeeBlock(g, singleX, y, singleW, depLines, fontBody)
            End If
        End If
    End Sub

    Private Sub DrawPerOrderReleaseBlock(g As Graphics,
                                     x As Integer,
                                     y As Integer,
                                     w As Integer,
                                     fontTitle As Font,
                                     fontBody As Font,
                                     blockTitle As String)
        If g Is Nothing Then Exit Sub
        If w <= 0 Then Exit Sub
        If fontTitle Is Nothing OrElse fontBody Is Nothing Then Exit Sub

        g.DrawString(blockTitle, fontTitle, Brushes.Black, x, y)
        g.DrawString("Per order of release", fontBody, Brushes.Black, x, y + fontTitle.Height + 12)
    End Sub


    '=========================================================
    ' EXEC BREAKDOWN (PHOTO FORMULA)
    ' ((((Award - (151000 + deposit fee))/1.01)*0.01)+1000
    '=========================================================
    Private Function BuildExecBreakdown_Independent(a As Decimal, execFee As Decimal, depFee As Decimal) As List(Of FeeLine)
        Dim lines As New List(Of FeeLine)

        lines.Add(New FeeLine("AWARD", MoneyN2(a)))

        If a <= 150000D Then
            lines.Add(New FeeLine("TOTAL EXEC. FEE", MoneyN2(execFee),
                          underlineTop:=True,
                          underlineDoubleBottom:=True))
            Return lines
        End If

        lines.Add(New FeeLine("LESS:", MoneyParen(151000D)))
        lines.Add(New FeeLine("DEPOSIT FEE", MoneyParen(depFee)))

        Dim sub1 As Decimal = a - (151000D + depFee)
        If sub1 < 0D Then sub1 = 0D
        lines.Add(New FeeLine("SUB-TOTAL", MoneyN2(sub1), underlineTop:=True))

        lines.Add(New FeeLine("DIVIDE", "1.010"))
        Dim sub2 As Decimal = sub1 / 1.01D
        If sub2 < 0D Then sub2 = 0D
        lines.Add(New FeeLine("SUB-TOTAL", MoneyN2(sub2), underlineTop:=True))

        lines.Add(New FeeLine("MULTIPLY", "0.010", underlineBottom:=True))
        Dim addl As Decimal = sub2 * 0.01D
        If addl < 0D Then addl = 0D
        lines.Add(New FeeLine("ADD'L EXEC. FEE", MoneyN2(addl)))

        lines.Add(New FeeLine("BASE EXEC. FEE", MoneyN2(1000D)))

        lines.Add(New FeeLine("TOTAL EXEC. FEE", MoneyN2(execFee),
                      underlineTop:=True,
                      underlineDoubleBottom:=True))

        Return lines
    End Function

    '=========================================================
    ' BREAKDOWN: PHOTO/CROSS-SUB DEP (must match ComputeDepositFee(total, execFee))
    ' Formula when a > 18,000:
    '   excess = a - 18,110 - execFee
    '   dep    = ( (excess / 1.005) * 0.005 ) + 110
    '=========================================================
    Private Function BuildDepBreakdown_Independent(a As Decimal, depFee As Decimal, execFee As Decimal) As List(Of FeeLine)
        Dim lines As New List(Of FeeLine)

        'VALIDATION
        If a < 0D Then a = 0D
        If depFee < 0D Then depFee = 0D
        If execFee < 0D Then execFee = 0D

        lines.Add(New FeeLine("AWARD", MoneyN2(a)))

        If a > 18000D Then
            lines.Add(New FeeLine("LESS:", MoneyParen(18110D)))
            lines.Add(New FeeLine("EXEC. FEE", MoneyParen(execFee)))

            Dim sub1 As Decimal = a - 18110D - execFee
            If sub1 < 0D Then sub1 = 0D
            lines.Add(New FeeLine("SUB-TOTAL", MoneyN2(sub1), underlineTop:=True))

            lines.Add(New FeeLine("DIVIDE", "1.005"))
            Dim sub2 As Decimal = sub1 / 1.005D
            If sub2 < 0D Then sub2 = 0D
            lines.Add(New FeeLine("SUB-TOTAL", MoneyN2(sub2), underlineTop:=True))

            lines.Add(New FeeLine("MULTIPLY", "0.005", underlineBottom:=True))
            Dim addl As Decimal = sub2 * 0.005D
            If addl < 0D Then addl = 0D
            lines.Add(New FeeLine("ADD'L DEP. FEE", MoneyN2(addl)))

            lines.Add(New FeeLine("BASE DEP. FEE", MoneyN2(110D)))

            lines.Add(New FeeLine("TOTAL DEP. FEE", MoneyN2(depFee),
                          underlineTop:=True,
                          underlineDoubleBottom:=True))
        Else
            lines.Add(New FeeLine("TOTAL DEP. FEE", MoneyN2(depFee),
                          underlineTop:=True,
                          underlineDoubleBottom:=True))
        End If

        Return lines
    End Function

    '=== Printing state (Form level) ===
    Private _dvPrintDoc As PrintDocument
    Private _dvPrintPreview As PrintPreviewDialog
    Private _dvPrintRowIndex As Integer = 0
    Private _dvColWidths As New List(Of Integer)
    Private _dvPrintColumns As New List(Of String)

    '✅ HardMargin compensation (Form level)
    Private _dvHardX As Single = 0
    Private _dvHardY As Single = 0

    Private Sub btnDisbursementDVPreview_Click(sender As Object, e As EventArgs) Handles btnDisbursementDVPreview.Click
        'VALIDATION
        If String.IsNullOrWhiteSpace(ms_connection2) Then
            MessageBox.Show("Missing database connection string.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If TabControl1 Is Nothing OrElse atpDisbursement Is Nothing Then
            MessageBox.Show("Disbursement tab not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'Resolve active recId + docket
        Dim recId As Integer = 0
        Dim rerr As String = ""
        If Not ResolveActiveRecId(recId, rerr) Then
            MessageBox.Show(rerr, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim docket As String = ""
        Dim derr As String = ""
        If Not GetDocketNumberByRecId(ms_connection2, recId, docket, derr) Then
            MessageBox.Show(derr, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        'Open receipt chooser
        Using dlg As New ReceiptNoPickerDialog(ms_connection2, recId, docket)
            Dim dr As DialogResult = dlg.ShowDialog(Me)
            If dr <> DialogResult.OK Then Exit Sub

            Dim receiptId As Integer = dlg.SelectedReceiptId
            Dim selectedDvDate As DateTime? = dlg.SelectedDvDate
            If Not selectedDvDate.HasValue Then
                MessageBox.Show("Please select a valid DV Date.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If
            If receiptId <= 0 Then
                MessageBox.Show("Please select a valid Receipt No.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            'Load disbursement grid filtered to that receipt
            LoadDisbursementGrid_ByReceiptPointerAndDvDate(recId, receiptId, selectedDvDate.Value)

            'Validate that there is data to preview
            Dim hasData As Boolean = False
            If dgvDisbursement IsNot Nothing Then
                For Each r As DataGridViewRow In dgvDisbursement.Rows
                    If r IsNot Nothing AndAlso Not r.IsNewRow Then
                        hasData = True
                        Exit For
                    End If
                Next
            End If
            If Not hasData Then
                MessageBox.Show("No disbursement rows found for the selected Receipt No.", "Info",
                            MessageBoxButtons.OK, MessageBoxIcon.Information)
                Exit Sub
            End If

            'Proceed to preview (your existing preview pipeline)
            _dvPrintRowIndex = 0
            PrepareDvPrintColumnsAndWidths()
            PrepareDvRowsForPrint_SortedByDvRefAsc()

            _dvPrintDoc = New PrintDocument()
            _dvPrintDoc.DefaultPageSettings.PaperSize = GetLetterPaperSize(_dvPrintDoc)
            _dvPrintDoc.DefaultPageSettings.Landscape = True
            _dvPrintDoc.DefaultPageSettings.Margins = New Margins(left:=25, right:=20, top:=40, bottom:=40)
            _dvPrintDoc.DocumentName = "DV Preview"

            AddHandler _dvPrintDoc.BeginPrint, AddressOf DvDoc_BeginPrint
            AddHandler _dvPrintDoc.PrintPage, AddressOf DvDoc_PrintPage

            _dvPrintPreview = New PrintPreviewDialog() With {
            .Document = _dvPrintDoc,
            .Width = 1200,
            .Height = 800
        }

            Try
                _dvPrintPreview.PrintPreviewControl.Zoom = 1.0R
            Catch
            End Try

            Try
                _dvPrintPreview.ShowDialog()
            Catch ex As Exception
                MessageBox.Show("Print preview error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Using
    End Sub

    Private Sub LoadDisbursementGrid_ByReceiptPointerAndDvDate(recId As Integer, receiptId As Integer, dvDate As DateTime)
        'VALIDATION
        If recId <= 0 OrElse receiptId <= 0 Then Exit Sub
        If String.IsNullOrWhiteSpace(ms_connection2) Then Exit Sub
        If dgvDisbursement Is Nothing Then Exit Sub

        Dim sql As String =
"SELECT DISTINCT
    dbg.pointer AS disbursement_id,
    db.new_sl_records_pointer,
    dbg.PAYEE,
    dbg.dv_ref_no,
    db.dv_date,
    dbg.amount AS 'Amount',
    dbg.percentage AS '%',
    dbg.amount_available,
    dbg.exec_fee,
    dbg.deposit_fee,
    dbg.tax,
    db.exec_basis,
    db.dep_basis,
    db.computation_exec AS auto_exec,
    db.computation_dp AS auto_dp,
    dbg.created_at
FROM test_main_nlrc_db.new_sl_disbursement db
JOIN test_main_nlrc_db.new_sl_disbursement_group dbg
    ON dbg.disbursement_pointer = db.pointer
JOIN test_main_nlrc_db.new_sl_db_rec map
    ON map.disbursement_pointer = db.pointer
WHERE db.new_sl_records_pointer = @rec_id
  AND map.receipt_pointer = @receipt_id
  AND DATE(db.dv_date) = DATE(@dv_date)
ORDER BY dbg.created_at DESC;"

        Try
            Dim dt As New DataTable()

            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()
                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.Add("@rec_id", MySqlDbType.Int32).Value = recId
                    cmd.Parameters.Add("@receipt_id", MySqlDbType.Int32).Value = receiptId
                    cmd.Parameters.Add("@dv_date", MySqlDbType.Date).Value = dvDate.Date

                    Using da As New MySqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            Dim bs As New BindingSource()
            bs.DataSource = dt

            dgvDisbursement.AutoGenerateColumns = True
            dgvDisbursement.DataSource = Nothing
            dgvDisbursement.Columns.Clear()
            dgvDisbursement.DataSource = bs
            dgvDisbursement.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            dgvDisbursement.AllowUserToAddRows = False
            dgvDisbursement.AllowUserToDeleteRows = False
            dgvDisbursement.ReadOnly = True
            dgvDisbursement.SelectionMode = DataGridViewSelectionMode.FullRowSelect

            If dgvDisbursement.Columns.Contains("disbursement_id") Then dgvDisbursement.Columns("disbursement_id").Visible = False
            If dgvDisbursement.Columns.Contains("new_sl_records_pointer") Then dgvDisbursement.Columns("new_sl_records_pointer").Visible = False
            If dgvDisbursement.Columns.Contains("auto_exec") Then dgvDisbursement.Columns("auto_exec").Visible = False
            If dgvDisbursement.Columns.Contains("auto_dp") Then dgvDisbursement.Columns("auto_dp").Visible = False
            If dgvDisbursement.Columns.Contains("exec_basis") Then dgvDisbursement.Columns("exec_basis").Visible = False
            If dgvDisbursement.Columns.Contains("dep_basis") Then dgvDisbursement.Columns("dep_basis").Visible = False

            If dgvDisbursement.Columns.Contains("PAYEE") Then dgvDisbursement.Columns("PAYEE").HeaderText = "Payee"
            If dgvDisbursement.Columns.Contains("dv_ref_no") Then dgvDisbursement.Columns("dv_ref_no").HeaderText = "DV Ref No."
            If dgvDisbursement.Columns.Contains("dv_date") Then dgvDisbursement.Columns("dv_date").HeaderText = "DV Date"
            If dgvDisbursement.Columns.Contains("amount_available") Then dgvDisbursement.Columns("amount_available").HeaderText = "Amount Available"
            If dgvDisbursement.Columns.Contains("exec_fee") Then dgvDisbursement.Columns("exec_fee").HeaderText = "Exec Fee"
            If dgvDisbursement.Columns.Contains("deposit_fee") Then dgvDisbursement.Columns("deposit_fee").HeaderText = "Dep Fee"
            If dgvDisbursement.Columns.Contains("tax") Then dgvDisbursement.Columns("tax").HeaderText = "5% w/ Tax"
            If dgvDisbursement.Columns.Contains("created_at") Then dgvDisbursement.Columns("created_at").HeaderText = "Created At"

            If dgvDisbursement.Columns.Contains("Amount") Then dgvDisbursement.Columns("Amount").DefaultCellStyle.Format = "N2"
            If dgvDisbursement.Columns.Contains("%") Then dgvDisbursement.Columns("%").DefaultCellStyle.Format = "N2"
            If dgvDisbursement.Columns.Contains("amount_available") Then dgvDisbursement.Columns("amount_available").DefaultCellStyle.Format = "N2"
            If dgvDisbursement.Columns.Contains("exec_fee") Then dgvDisbursement.Columns("exec_fee").DefaultCellStyle.Format = "N2"
            If dgvDisbursement.Columns.Contains("deposit_fee") Then dgvDisbursement.Columns("deposit_fee").DefaultCellStyle.Format = "N2"
            If dgvDisbursement.Columns.Contains("tax") Then dgvDisbursement.Columns("tax").DefaultCellStyle.Format = "N2"

            If dgvDisbursement.Columns.Contains("dv_date") Then dgvDisbursement.Columns("dv_date").DefaultCellStyle.Format = "yyyy-MM-dd"
            If dgvDisbursement.Columns.Contains("created_at") Then dgvDisbursement.Columns("created_at").DefaultCellStyle.Format = "yyyy-MM-dd HH:mm"

            EnsureDisbursementUpdateButtonColumn(dgvDisbursement)

        Catch ex As Exception
            MessageBox.Show("Error loading disbursement (filtered by receipt + DV date): " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Public Class ReceiptNoPickerDialog
        Inherits Form

        Private ReadOnly _connStr As String
        Private ReadOnly _recId As Integer
        Private ReadOnly _docket As String

        Private ReadOnly lblDocket As New Label()
        Private ReadOnly cmbReceipt As New ComboBox()
        Private ReadOnly btnConfirm As New Button()
        Private ReadOnly btnCancel As New Button()

        Private _dt As DataTable = Nothing

        Private ReadOnly cmbDvDate As New ComboBox()
        Private _dtDvDates As DataTable = Nothing

        Public ReadOnly Property SelectedDvDate As DateTime?
            Get
                If cmbDvDate Is Nothing OrElse cmbDvDate.SelectedValue Is Nothing Then Return Nothing

                Dim dt As DateTime
                If DateTime.TryParse(cmbDvDate.SelectedValue.ToString(), dt) Then
                    Return dt.Date
                End If

                Return Nothing
            End Get
        End Property
        Public ReadOnly Property SelectedReceiptId As Integer
            Get
                Dim id As Integer = 0
                If cmbReceipt.SelectedValue IsNot Nothing Then
                    Integer.TryParse(cmbReceipt.SelectedValue.ToString(), id)
                End If
                Return id
            End Get
        End Property

        Public Sub New(connStr As String, recId As Integer, docketNumber As String)
            'VALIDATION
            If String.IsNullOrWhiteSpace(connStr) Then Throw New ArgumentException("connStr is required.")
            If recId <= 0 Then Throw New ArgumentException("recId must be > 0.")

            _connStr = connStr
            _recId = recId
            _docket = If(docketNumber, "").Trim()

            BuildUI()
            LoadReceipts()
        End Sub

        Private Sub BuildUI()
            Me.Text = "Select Receipt No"
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.StartPosition = FormStartPosition.CenterParent
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.Width = 520
            Me.Height = 270

            lblDocket.Left = 14
            lblDocket.Top = 14
            lblDocket.Width = 470
            lblDocket.Text = "Docket Number : " & _docket

            Dim lblReceipt As New Label() With {
        .Left = 14,
        .Top = 55,
        .Width = 120,
        .Text = "Receipt No:"
    }

            cmbReceipt.Left = 140
            cmbReceipt.Top = 50
            cmbReceipt.Width = 340
            cmbReceipt.DropDownStyle = ComboBoxStyle.DropDownList
            AddHandler cmbReceipt.SelectionChangeCommitted, AddressOf cmbReceipt_SelectionChangeCommitted

            Dim lblDvDate As New Label() With {
        .Left = 14,
        .Top = 95,
        .Width = 120,
        .Text = "DV Date:"
    }

            cmbDvDate.Left = 140
            cmbDvDate.Top = 90
            cmbDvDate.Width = 340
            cmbDvDate.DropDownStyle = ComboBoxStyle.DropDownList
            cmbDvDate.Enabled = False

            btnConfirm.Text = "Confirm"
            btnConfirm.Left = 140
            btnConfirm.Top = 150
            btnConfirm.Width = 160
            AddHandler btnConfirm.Click, AddressOf BtnConfirm_Click

            btnCancel.Text = "Cancel"
            btnCancel.Left = 320
            btnCancel.Top = 150
            btnCancel.Width = 160
            btnCancel.DialogResult = DialogResult.Cancel

            Me.Controls.Add(lblDocket)
            Me.Controls.Add(lblReceipt)
            Me.Controls.Add(cmbReceipt)
            Me.Controls.Add(lblDvDate)
            Me.Controls.Add(cmbDvDate)
            Me.Controls.Add(btnConfirm)
            Me.Controls.Add(btnCancel)

            Me.AcceptButton = btnConfirm
            Me.CancelButton = btnCancel
        End Sub

        Private Sub cmbReceipt_SelectionChangeCommitted(sender As Object, e As EventArgs)
            'VALIDATION
            If cmbReceipt Is Nothing OrElse cmbReceipt.SelectedValue Is Nothing Then
                cmbDvDate.DataSource = Nothing
                cmbDvDate.Items.Clear()
                cmbDvDate.Enabled = False
                Exit Sub
            End If

            Dim receiptId As Integer = 0
            If Not Integer.TryParse(cmbReceipt.SelectedValue.ToString(), receiptId) OrElse receiptId <= 0 Then
                cmbDvDate.DataSource = Nothing
                cmbDvDate.Items.Clear()
                cmbDvDate.Enabled = False
                Exit Sub
            End If

            LoadDvDates(receiptId)
        End Sub

        Private Sub LoadDvDates(receiptId As Integer)
            'VALIDATION
            If receiptId <= 0 Then
                cmbDvDate.DataSource = Nothing
                cmbDvDate.Items.Clear()
                cmbDvDate.Enabled = False
                Exit Sub
            End If

            Dim sql As String =
"SELECT DISTINCT
    dbb.dv_date,
    DATE_FORMAT(dbb.dv_date, '%Y-%m-%d') AS dv_date_text
FROM test_main_nlrc_db.new_sl_db_rec map
JOIN test_main_nlrc_db.new_sl_disbursement dbb
    ON dbb.pointer = map.disbursement_pointer
WHERE map.receipt_pointer = @receipt_id
ORDER BY dbb.dv_date DESC;"

            Try
                Dim dt As New DataTable()

                Using conn As New MySqlConnection(_connStr)
                    conn.Open()
                    Using cmd As New MySqlCommand(sql, conn)
                        cmd.Parameters.Add("@receipt_id", MySqlDbType.Int32).Value = receiptId
                        Using da As New MySqlDataAdapter(cmd)
                            da.Fill(dt)
                        End Using
                    End Using
                End Using

                _dtDvDates = dt

                cmbDvDate.DataSource = Nothing
                cmbDvDate.Items.Clear()

                If _dtDvDates Is Nothing OrElse _dtDvDates.Rows.Count = 0 Then
                    cmbDvDate.Enabled = False
                    Exit Sub
                End If

                cmbDvDate.DisplayMember = "dv_date_text"
                cmbDvDate.ValueMember = "dv_date"
                cmbDvDate.DataSource = _dtDvDates
                cmbDvDate.Enabled = True
                cmbDvDate.SelectedIndex = 0

            Catch ex As Exception
                cmbDvDate.DataSource = Nothing
                cmbDvDate.Items.Clear()
                cmbDvDate.Enabled = False
                MessageBox.Show("Failed to load DV Dates." & Environment.NewLine & ex.Message,
                        "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub

        Private Sub LoadReceipts()
            Dim sql As String =
"SELECT
    r.pointer AS receipt_id,
    CONCAT(
        r.reference_no,
        '  [', r.type_of_receipt, ']  ',
        DATE_FORMAT(r.transaction_date, '%Y-%m-%d')
    ) AS receipt_text
FROM test_main_nlrc_db.new_sl_receipt r
WHERE r.sl_records_pointer = @rec_id
ORDER BY r.reference_no ASC;"

            Try
                Dim dt As New DataTable()
                Using conn As New MySqlConnection(_connStr)
                    conn.Open()
                    Using cmd As New MySqlCommand(sql, conn)
                        cmd.Parameters.Add("@rec_id", MySqlDbType.Int32).Value = _recId
                        Using da As New MySqlDataAdapter(cmd)
                            da.Fill(dt)
                        End Using
                    End Using
                End Using

                _dt = dt

                cmbReceipt.DataSource = Nothing
                cmbReceipt.DisplayMember = "receipt_text"
                cmbReceipt.ValueMember = "receipt_id"
                cmbReceipt.DataSource = _dt

                If cmbReceipt.Items IsNot Nothing AndAlso cmbReceipt.Items.Count > 0 Then
                    cmbReceipt.SelectedIndex = 0

                    Dim firstReceiptId As Integer = 0
                    If cmbReceipt.SelectedValue IsNot Nothing Then
                        Integer.TryParse(cmbReceipt.SelectedValue.ToString(), firstReceiptId)
                    End If

                    If firstReceiptId > 0 Then
                        LoadDvDates(firstReceiptId)
                    Else
                        cmbDvDate.Enabled = False
                    End If
                Else
                    cmbReceipt.SelectedIndex = -1
                    cmbDvDate.Enabled = False
                End If

            Catch ex As Exception
                MessageBox.Show("Failed to load Receipt Nos." & Environment.NewLine & ex.Message,
                            "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub

        Private Sub BtnConfirm_Click(sender As Object, e As EventArgs)
            'VALIDATION
            If cmbReceipt.SelectedValue Is Nothing Then
                MessageBox.Show("Please select a Receipt No.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim id As Integer = 0
            If Not Integer.TryParse(cmbReceipt.SelectedValue.ToString(), id) OrElse id <= 0 Then
                MessageBox.Show("Invalid Receipt selected.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            If cmbDvDate Is Nothing OrElse Not cmbDvDate.Enabled OrElse cmbDvDate.SelectedValue Is Nothing Then
                MessageBox.Show("Please select a DV Date.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Dim dt As DateTime
            If Not DateTime.TryParse(cmbDvDate.SelectedValue.ToString(), dt) Then
                MessageBox.Show("Invalid DV Date selected.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Exit Sub
            End If

            Me.DialogResult = DialogResult.OK
            Me.Close()
        End Sub
    End Class

    Private Sub DvDoc_BeginPrint(sender As Object, e As PrintEventArgs)
        _dvPrintRowIndex = 0

        '✅ Capture printer hard margins (some printers shift output)
        Try
            If _dvPrintDoc IsNot Nothing Then
                _dvHardX = _dvPrintDoc.DefaultPageSettings.HardMarginX
                _dvHardY = _dvPrintDoc.DefaultPageSettings.HardMarginY
            Else
                _dvHardX = 0
                _dvHardY = 0
            End If
        Catch
            _dvHardX = 0
            _dvHardY = 0
        End Try
    End Sub

    Private Sub PrepareDvPrintColumnsAndWidths()
        _dvPrintColumns.Clear()
        _dvColWidths.Clear()

        For Each col As DataGridViewColumn In dgvDisbursement.Columns
            'VALIDATION
            If col Is Nothing Then Continue For
            If Not col.Visible Then Continue For

            '✅ NEW: skip button columns
            If TypeOf col Is DataGridViewButtonColumn Then Continue For
            If col.Name IsNot Nothing AndAlso col.Name.Equals("btnUpdateDisbursement", StringComparison.OrdinalIgnoreCase) Then Continue For

            Dim colName As String = If(col.Name, "").Trim()
            If colName = "" Then Continue For

            '✅ Skip columns you don't want printed
            If colName.Equals("net_release", StringComparison.OrdinalIgnoreCase) Then Continue For
            If colName.Equals("created_at", StringComparison.OrdinalIgnoreCase) Then Continue For
            If colName.Equals("dvdate", StringComparison.OrdinalIgnoreCase) Then Continue For
            If colName.Equals("dv_date", StringComparison.OrdinalIgnoreCase) Then Continue For
            If colName.IndexOf("dvdate", StringComparison.OrdinalIgnoreCase) >= 0 Then Continue For

            '✅ (Optional) skip internal IDs
            If colName.Equals("disbursement_id", StringComparison.OrdinalIgnoreCase) Then Continue For
            If colName.Equals("new_sl_records_pointer", StringComparison.OrdinalIgnoreCase) Then Continue For

            _dvPrintColumns.Add(colName)
        Next

        For Each colName In _dvPrintColumns
            Dim w As Integer = 140

            If colName.Equals("PAYEE", StringComparison.OrdinalIgnoreCase) OrElse colName.Equals("payee", StringComparison.OrdinalIgnoreCase) Then
                w = 400
            ElseIf colName.IndexOf("ref", StringComparison.OrdinalIgnoreCase) >= 0 Then
                w = 100
            ElseIf colName.Equals("percentage", StringComparison.OrdinalIgnoreCase) Then
                w = 50
            ElseIf colName.Equals("amount", StringComparison.OrdinalIgnoreCase) OrElse
                   colName.Equals("amount_available", StringComparison.OrdinalIgnoreCase) OrElse
                   colName.Equals("exec_fee", StringComparison.OrdinalIgnoreCase) OrElse
                   colName.Equals("deposit_fee", StringComparison.OrdinalIgnoreCase) OrElse
                   colName.Equals("tax", StringComparison.OrdinalIgnoreCase) Then
                w = 100
            End If

            _dvColWidths.Add(w)
        Next

        '✅ Keep computed NET RELEASE column at the end
        _dvPrintColumns.Add("__NET_RELEASE__")
        _dvColWidths.Add(100)
    End Sub

    '========================
    ' SIGNATURE SETTINGS (easy to change)
    '========================
    Private _sigCreatedLabel As String = "Prepared by:"
    Private _sigCertifiedLabel As String = "Certified Correct by:"

    Private _sigCreatedName As String = "Kurt S. Monares"
    Private _sigCreatedTitle As String = "Administrative Aide VI"

    Private _sigCertifiedName As String = "Karl Chester E Balatay"
    Private _sigCertifiedTitle As String = "Accountant IV"

    '=========================================================
    ' ✅ ONE-PAGE FIT (Letter Landscape)
    ' - Auto-shrinks EVERYTHING to fit 1 page
    ' - Cancels HardMargins so left matches top/bottom
    '=========================================================
    Dim execFeeCalc As Decimal = 0D
    Dim depFeeCalc As Decimal = 0D
    Private _dvRowsToPrint As New List(Of DataGridViewRow)()
    Private _dvRowsPrepared As Boolean = False

    Private Sub DvDoc_PrintPage(sender As Object, e As PrintPageEventArgs)
        'ROWS + TOTALS
        Dim totAmount As Decimal = 0D
        Dim totAvail As Decimal = 0D
        Dim totExec As Decimal = 0D
        Dim totDep As Decimal = 0D
        Dim totTax As Decimal = 0D
        Dim totNet As Decimal = 0D
        Dim totPct As Decimal = 0D
        Dim pctCount As Integer = 0

        'VALIDATION
        If e Is Nothing OrElse e.Graphics Is Nothing Then Exit Sub
        If dgvDisbursement Is Nothing Then Exit Sub

        Dim g As Graphics = e.Graphics
        g.PageUnit = GraphicsUnit.Display

        Dim basePadding As Integer = 5
        Dim baseRowH As Integer = 22

        Dim fontHdr As New Font("Tahoma", 8.0F, FontStyle.Bold)
        Dim fontBody As New Font("Tahoma", 8.0F, FontStyle.Regular)

        Dim docket As String = ResolveDocketNumberForPreview()
        Dim caseTitle As String = ResolveCaseTitleForPreview()
        Dim titleText As String = "CASE TITLE : " & caseTitle

        Dim fontSmallBold As New Font("Tahoma", 8.0F, FontStyle.Bold)
        Dim fontSmall As New Font("Tahoma", 8.0F, FontStyle.Regular)

        '=========================================================
        ' STRICT SOURCE: print ONLY prepared rows
        '=========================================================
        Dim rowsSrc As New List(Of DataGridViewRow)

        If _dvRowsPrepared AndAlso _dvRowsToPrint IsNot Nothing AndAlso _dvRowsToPrint.Count > 0 Then
            rowsSrc = _dvRowsToPrint.
            Where(Function(rr) rr IsNot Nothing AndAlso Not rr.IsNewRow).
            ToList()
        Else
            e.HasMorePages = False
            Exit Sub
        End If

        If rowsSrc.Count = 0 Then
            e.HasMorePages = False
            Exit Sub
        End If

        '=========================================================
        ' Read saved EXEC / DEP basis directly from DB row/header
        ' This is for SUPPORTING COMPUTATION only
        '=========================================================
        Dim storedExecBasis As Decimal = 0D
        Dim storedDepBasis As Decimal = 0D

        Try
            For Each rr As DataGridViewRow In rowsSrc
                If rr Is Nothing OrElse rr.IsNewRow Then Continue For

                If storedExecBasis <= 0D Then
                    storedExecBasis = GetRowDecimalByNameOrHeader(rr,
                    "exec_basis",
                    "EXEC_BASIS",
                    "Exec Basis")
                End If

                If storedDepBasis <= 0D Then
                    storedDepBasis = GetRowDecimalByNameOrHeader(rr,
                    "dep_basis",
                    "DEP_BASIS",
                    "Dep Basis")
                End If

                If storedExecBasis > 0D AndAlso storedDepBasis > 0D Then Exit For
            Next
        Catch
            storedExecBasis = 0D
            storedDepBasis = 0D
        End Try

        '=========================================================
        ' PRE-SCAN Exec/Dep totals (estimate only for scaling)
        '=========================================================
        Dim preExec As Decimal = 0D
        Dim preDep As Decimal = 0D
        Try
            For Each rr As DataGridViewRow In rowsSrc
                If rr Is Nothing OrElse rr.IsNewRow Then Continue For
                preExec += GetRowDecimalByNameOrHeader(rr, "exec_fee", "Exec Fee", "EXECUTION FEE")
                preDep += GetRowDecimalByNameOrHeader(rr, "deposit_fee", "Dep Fee", "DEPOSIT FEE")
            Next
        Catch
            preExec = 0D
            preDep = 0D
        End Try

        Dim printableRows As Integer = rowsSrc.Count
        Dim titleHeight As Integer = MeasureWrappedHeight(g, titleText, fontHdr, e.MarginBounds.Width)

        'Estimate required height
        Dim requiredH As Integer = 0

        'Header
        requiredH += fontHdr.Height + basePadding
        requiredH += titleHeight + (basePadding * 2)

        'Table (header + rows + totals)
        requiredH += baseRowH
        requiredH += (printableRows * baseRowH)
        requiredH += baseRowH
        requiredH += (basePadding * 3)

        'Summary block
        requiredH += fontHdr.Height + basePadding
        requiredH += fontHdr.Height + basePadding
        requiredH += (fontBody.Height + basePadding) * 3
        requiredH += (fontBody.Height + (basePadding * 2))
        requiredH += fontHdr.Height

        'Rough reserve for supporting computation
        If (Math.Round(preExec, 2, MidpointRounding.AwayFromZero) > 0D) OrElse
       (Math.Round(preDep, 2, MidpointRounding.AwayFromZero) > 0D) Then
            requiredH += fontHdr.Height + (basePadding * 2)
            requiredH += (fontSmallBold.Height + 8)
            requiredH += 10 * (fontSmall.Height + 4)
            requiredH += basePadding
        End If

        Dim scale As Single = 1.0F
        If requiredH > 0 AndAlso requiredH > e.MarginBounds.Height Then
            scale = e.MarginBounds.Height / CSng(requiredH)
        End If

        _dvLastScale = If(scale <= 0.01F, 1.0F, scale)

        'Apply transforms
        g.ResetTransform()

        Try
            g.TranslateTransform(-_dvHardX, -_dvHardY, Drawing2D.MatrixOrder.Append)
        Catch
        End Try

        g.TranslateTransform(e.MarginBounds.Left, e.MarginBounds.Top, Drawing2D.MatrixOrder.Append)
        g.ScaleTransform(scale, scale, Drawing2D.MatrixOrder.Append)

        Dim pageW As Integer = CInt(Math.Floor(e.MarginBounds.Width / scale))
        Dim pageH As Integer = CInt(Math.Floor(e.MarginBounds.Height / scale))

        Dim marginL As Integer = 0
        Dim marginT As Integer = 0

        Dim padding As Integer = basePadding
        Dim rowH As Integer = baseRowH

        Dim y As Integer = marginT

        'HEADER
        g.DrawString("CASE NO : " & docket, fontHdr, Brushes.Black, marginL, y)
        y += fontHdr.Height + padding

        DrawWrappedString(g, titleText, fontHdr, Brushes.Black, marginL, y, pageW)
        y += titleHeight + (padding * 2)

        'TABLE
        Dim tableWidth As Integer = pageW
        Dim colWScaled As List(Of Integer) = BestFitNonPayeeGiveRestToPayee(g, tableWidth)

        Dim scaledTotal As Integer = 0
        For Each w In colWScaled
            scaledTotal += w
        Next

        Dim tableX As Integer = marginL
        If scaledTotal < tableWidth Then
            tableX = marginL + ((tableWidth - scaledTotal) \ 2)
        End If

        Dim tableY As Integer = y

        Dim headerRect As New Rectangle(tableX, tableY, scaledTotal, rowH)
        g.FillRectangle(Brushes.Gainsboro, headerRect)
        g.DrawRectangle(Pens.Black, headerRect)

        Dim x As Integer = tableX
        For i As Integer = 0 To _dvPrintColumns.Count - 1
            Dim colName = _dvPrintColumns(i)
            Dim w = colWScaled(i)

            Dim text As String = ""

            If colName.Equals("__NET_RELEASE__", StringComparison.OrdinalIgnoreCase) Then
                text = "NET RELEASE"
            Else
                text = GetColumnHeaderText(dgvDisbursement, colName)

                'Change DV Ref No. -> DV No.
                Dim key As String = NormCol(colName)
                If key = "dvrefno" OrElse key = "dvref" OrElse colName.IndexOf("dv_ref", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    text = "DV NO."
                End If

                'Force all headers to uppercase
                text = text.ToUpperInvariant()
            End If

            Dim cellRect As New Rectangle(x, tableY, w, rowH)
            g.DrawRectangle(Pens.Black, cellRect)
            DrawCellTextAligned(g, text, fontHdr, cellRect, StringAlignment.Center)
            x += w
        Next

        y = tableY + rowH

        '=========================================================
        ' COMPUTATION CODES (read actual saved values for summary)
        '=========================================================
        Dim execCompCode As Integer = 0
        Dim depCompCode As Integer = 0

        Try
            For Each rr As DataGridViewRow In rowsSrc
                If rr Is Nothing OrElse rr.IsNewRow Then Continue For

                If execCompCode <= 0 Then
                    execCompCode = GetRowIntByNameOrHeader(rr, "auto_exec", "AUTO_EXEC", "Auto Exec")
                End If

                If depCompCode <= 0 Then
                    depCompCode = GetRowIntByNameOrHeader(rr, "auto_dp", "AUTO_DP", "Auto Dp", "auto_dep")
                End If

                If execCompCode > 0 AndAlso depCompCode > 0 Then Exit For
            Next
        Catch
            execCompCode = 0
            depCompCode = 0
        End Try

        '=========================================================
        ' PRINT ROWS + compute totals
        '=========================================================
        _dvPrintRowIndex = 0
        While _dvPrintRowIndex < rowsSrc.Count
            Dim r As DataGridViewRow = rowsSrc(_dvPrintRowIndex)
            _dvPrintRowIndex += 1

            If r Is Nothing OrElse r.IsNewRow Then Continue While

            Dim pct As Decimal = GetRowDecimalByNameOrHeader(r, "percentage", "%", "Percent", "Percentage")
            If pct <> 0D Then
                totPct += pct
                pctCount += 1
            End If

            Dim avail As Decimal = GetRowDecimalByNameOrHeader(r, "amount_available", "Amount Available")
            Dim execFee As Decimal = GetRowDecimalByNameOrHeader(r, "exec_fee", "Exec Fee")
            Dim depFee As Decimal = GetRowDecimalByNameOrHeader(r, "deposit_fee", "Dep Fee")
            Dim tax As Decimal = GetRowDecimalByNameOrHeader(r, "tax", "5% W/ Tax", "5% W/TAX", "Tax")
            Dim net As Decimal = avail - (execFee + depFee + tax)

            totAmount += GetRowDecimalByNameOrHeader(r, "Amount", "Amount")
            totAvail += avail
            totExec += execFee
            totDep += depFee
            totTax += tax
            totNet += net

            x = tableX
            For i As Integer = 0 To _dvPrintColumns.Count - 1
                Dim colName = _dvPrintColumns(i)
                Dim w = colWScaled(i)

                Dim cellRect As New Rectangle(x, y, w, rowH)
                g.DrawRectangle(Pens.Black, cellRect)

                Dim key As String = NormCol(colName)

                If colName.Equals("__NET_RELEASE__", StringComparison.OrdinalIgnoreCase) Then
                    Dim txtNet As String = net.ToString("N2")
                    DrawCellTextAligned(g, txtNet, fontBody, cellRect, StringAlignment.Far)

                ElseIf key = "percentage" OrElse key = "percent" OrElse key = "pct" Then
                    Dim pctVal As Decimal = GetRowDecimalByNameOrHeader(r, "percentage", "%", "Percent", "Percentage")
                    Dim txtPct As String = pctVal.ToString("N2")
                    DrawCellTextAligned(g, txtPct, fontBody, cellRect, StringAlignment.Center)

                ElseIf key = "dvrefno" OrElse key = "dvref" OrElse colName.IndexOf("dv_ref", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    Dim obj = SafeCellValue(r, colName)
                    Dim txtDv As String = FormatCellValue(colName, obj)
                    DrawCellTextAligned(g, txtDv, fontBody, cellRect, StringAlignment.Center)

                Else
                    Dim obj = SafeCellValue(r, colName)
                    Dim txt As String = FormatCellValue(colName, obj)

                    If IsNumericColumn(colName) Then
                        DrawCellTextAligned(g, txt, fontBody, cellRect, StringAlignment.Far)
                    Else
                        DrawCellTextAligned(g, txt, fontBody, cellRect, StringAlignment.Near)
                    End If
                End If

                x += w
            Next

            y += rowH
        End While

        'Totals row
        Dim totalsRect As New Rectangle(tableX, y, scaledTotal, rowH)
        g.FillRectangle(Brushes.WhiteSmoke, totalsRect)
        g.DrawRectangle(Pens.Black, totalsRect)

        x = tableX
        For i As Integer = 0 To _dvPrintColumns.Count - 1
            Dim colName = _dvPrintColumns(i)
            Dim w = colWScaled(i)

            Dim cellRect As New Rectangle(x, y, w, rowH)
            g.DrawRectangle(Pens.Black, cellRect)

            Dim txt As String = ""
            Dim align As StringAlignment = StringAlignment.Near
            Dim key As String = NormCol(colName)

            If i = 0 Then
                txt = "TOTAL"
                align = StringAlignment.Center
            ElseIf key = "amount" Then
                txt = totAmount.ToString("N2") : align = StringAlignment.Far
            ElseIf key = "amountavailable" Then
                txt = totAvail.ToString("N2") : align = StringAlignment.Far
            ElseIf key = "execfee" OrElse key = "executionfee" Then
                txt = totExec.ToString("N2") : align = StringAlignment.Far
            ElseIf key = "depositfee" OrElse key = "depfee" Then
                txt = totDep.ToString("N2") : align = StringAlignment.Far
            ElseIf key = "tax" OrElse key = "wtax" OrElse key = "withholdingtax" OrElse key = "5pctwtax" Then
                txt = totTax.ToString("N2") : align = StringAlignment.Far
            ElseIf key = "percentage" OrElse key = "percent" OrElse key = "pct" Then
                txt = totPct.ToString("N2") : align = StringAlignment.Far
            ElseIf colName.Equals("__NET_RELEASE__", StringComparison.OrdinalIgnoreCase) Then
                txt = totNet.ToString("N2") : align = StringAlignment.Far
            Else
                txt = "" : align = StringAlignment.Near
            End If

            DrawCellTextAligned(g, txt, fontHdr, cellRect, align)
            x += w
        Next

        y += rowH + (padding * 3)

        '=========================================================
        ' SUMMARY BLOCK + SIGNATURES
        ' SUMMARY should show TOTAL AVAILABLE AMOUNT
        '=========================================================
        Dim awardBase As Decimal = 0D
        Dim summaryBasisText As String = "TOTAL AVAILABLE AMOUNT"

        'Summary block always shows total available amount
        awardBase = totAvail
        If awardBase < 0D Then awardBase = 0D

        Dim amountColRight As Integer = marginL + CInt(pageW * 0.55)
        Dim indent As Integer = marginL

        g.DrawString(summaryBasisText, fontHdr, Brushes.Black, marginL, y)
        DrawRightAligned(g, awardBase.ToString("N2"), fontHdr, Brushes.Black, amountColRight, y)
        y += fontHdr.Height + padding

        g.DrawString("LESS", fontHdr, Brushes.Black, marginL, y)
        y += fontHdr.Height + padding

        Dim execLabel As String
        If execCompCode = 0 Then
            execLabel = "EXECUTION FEE (PER ORDER OF RELEASE)"
        Else
            execLabel = "EXECUTION FEE"
        End If

        Dim depLabel As String
        If depCompCode = 0 Then
            depLabel = "DEPOSIT FEE (PER ORDER OF RELEASE)"
        Else
            depLabel = "DEPOSIT FEE"
        End If

        g.DrawString(execLabel, fontBody, Brushes.Black, indent, y)
        DrawRightAligned(g, Math.Round(Math.Max(0D, totExec), 2).ToString("N2"), fontBody, Brushes.Black, amountColRight, y)
        y += fontBody.Height + padding

        g.DrawString(depLabel, fontBody, Brushes.Black, indent, y)
        DrawRightAligned(g, Math.Round(Math.Max(0D, totDep), 2).ToString("N2"), fontBody, Brushes.Black, amountColRight, y)
        y += fontBody.Height + padding

        g.DrawString("5% W/TAX", fontBody, Brushes.Black, indent, y)
        DrawRightAligned(g, Math.Round(Math.Max(0D, totTax), 2).ToString("N2"), fontBody, Brushes.Black, amountColRight, y)
        y += fontBody.Height + (padding * 2)

        g.DrawString("NET RELEASED", fontHdr, Brushes.Black, indent, y)
        DrawRightAligned(g, Math.Round(Math.Max(0D, totNet), 2).ToString("N2"), fontHdr, Brushes.Black, amountColRight, y)

        'SIGNATURES
        Dim sigLeftX As Integer = marginL + CInt(pageW * 0.62)
        Dim sigAreaW As Integer = pageW - (sigLeftX - marginL)
        Dim sigTopY As Integer = y - (fontHdr.Height * 5)

        Dim sigHeightUsed As Integer = DrawDvSignatureBlock(
        g,
        sigLeftX,
        sigTopY,
        sigAreaW,
        fontHdr,
        fontBody
    )

        y += fontHdr.Height + (padding * 2)

        If awardBase <= 0D Then
            awardBase = totAvail
        End If
        If awardBase < 0D Then awardBase = 0D

        '=========================================================
        ' COMPUTATION CODES (read actual saved values)
        ' 0 = per order of release
        ' 1..7 = execution auto computation
        ' 1..4 = deposit auto computation
        ' 8 = execution unchecked / no supporting computation
        ' 5 = deposit unchecked / no supporting computation
        '=========================================================
        Dim execCodes As New List(Of Integer)
        Dim depCodes As New List(Of Integer)

        Try
            For Each rr As DataGridViewRow In rowsSrc
                If rr Is Nothing OrElse rr.IsNewRow Then Continue For

                Dim exCode As Integer = GetRowIntByNameOrHeader(rr, "auto_exec", "AUTO_EXEC", "Auto Exec")
                Dim dpCode As Integer = GetRowIntByNameOrHeader(rr, "auto_dp", "AUTO_DP", "Auto Dp", "auto_dep")

                If exCode >= 0 Then execCodes.Add(exCode)
                If dpCode >= 0 Then depCodes.Add(dpCode)
            Next
        Catch
        End Try

        'EXEC resolution
        If execCodes.Contains(8) Then
            execCompCode = 8
        ElseIf execCodes.Contains(6) Then
            execCompCode = 6
        ElseIf execCodes.Contains(7) Then
            execCompCode = 7
        ElseIf execCodes.Contains(5) Then
            execCompCode = 5
        ElseIf execCodes.Contains(4) Then
            execCompCode = 4
        ElseIf execCodes.Contains(3) Then
            execCompCode = 3
        ElseIf execCodes.Contains(2) Then
            execCompCode = 2
        ElseIf execCodes.Contains(1) Then
            execCompCode = 1
        ElseIf execCodes.Contains(0) Then
            execCompCode = 0
        Else
            execCompCode = 8
        End If

        'DEP resolution
        If depCodes.Contains(5) Then
            depCompCode = 5
        ElseIf depCodes.Contains(3) Then
            depCompCode = 3
        ElseIf depCodes.Contains(4) Then
            depCompCode = 4
        ElseIf depCodes.Contains(2) Then
            depCompCode = 2
        ElseIf depCodes.Contains(1) Then
            depCompCode = 1
        ElseIf depCodes.Contains(0) Then
            depCompCode = 0
        Else
            depCompCode = 5
        End If

        'Show supporting computation ONLY for actual auto-computation formulas
        'Do NOT show when:
        ' - execCompCode = 0 (per order of release)
        ' - execCompCode = 8 (unchecked / disabled)
        ' - depCompCode = 0 (per order of release)
        ' - depCompCode = 5 (unchecked / disabled)
        Dim showExecComp As Boolean = (execCompCode >= 1 AndAlso execCompCode <= 7)
        Dim showDepComp As Boolean = (depCompCode >= 1 AndAlso depCompCode <= 4)
        Dim showAnyComp As Boolean = (showExecComp OrElse showDepComp)

        If showAnyComp Then
            y += fontHdr.Height + (padding * 2)

            Dim storedExec As Decimal = Math.Max(0D, Math.Round(totExec, 2, MidpointRounding.AwayFromZero))
            Dim storedDep As Decimal = Math.Max(0D, Math.Round(totDep, 2, MidpointRounding.AwayFromZero))

            Dim execFeeCalc As Decimal = storedExec
            Dim depFeeCalc As Decimal = storedDep

            Dim execUsesIndependent As Boolean = False
            Dim depUsesIndependent As Boolean = False

            '=========================================================
            ' Separate bases for supporting computation
            ' EXEC block uses exec_basis
            ' DEP block uses dep_basis
            '=========================================================
            Dim execAwardBase As Decimal = storedExecBasis
            Dim depAwardBase As Decimal = storedDepBasis

            If execAwardBase <= 0D Then execAwardBase = totAvail
            If depAwardBase <= 0D Then depAwardBase = totAvail

            If execAwardBase < 0D Then execAwardBase = 0D
            If depAwardBase < 0D Then depAwardBase = 0D

            'EXEC side
            If execCompCode > 0 Then
                Select Case execCompCode
                    Case 6
                        execUsesIndependent = True
                        Dim tmpCode As Integer = 0
                        execFeeCalc = ComputeExecutionFee_Independent(execAwardBase, storedDep, tmpCode)

                    Case 1, 2, 3, 4, 5, 7
                        execUsesIndependent = False
                        Dim tmpCode As Integer = 0
                        execFeeCalc = ComputeExecutionFee(execAwardBase, tmpCode)
                End Select
            End If

            'DEP side
            If depCompCode > 0 Then
                Select Case depCompCode
                    Case 3
                        depUsesIndependent = True
                        Dim tmpCode As Integer = 0
                        depFeeCalc = ComputeDepositFee_Independent(depAwardBase, storedExec, tmpCode)

                    Case 1, 2, 4
                        depUsesIndependent = False
                        Dim tmpCode As Integer = 0
                        depFeeCalc = ComputeDepositFee(depAwardBase, tmpCode)
                End Select
            End If

            execFeeCalc = Math.Round(Math.Max(0D, execFeeCalc), 2, MidpointRounding.AwayFromZero)
            depFeeCalc = Math.Round(Math.Max(0D, depFeeCalc), 2, MidpointRounding.AwayFromZero)

            If showExecComp AndAlso showDepComp Then
                Dim gap As Integer = 60
                Dim blockWidth As Integer = (pageW - gap) \ 2
                Dim leftX As Integer = marginL + ((pageW - ((blockWidth * 2) + gap)) \ 2)
                Dim rightX As Integer = leftX + blockWidth + gap

                g.DrawString("*SUPPORTING COMPUTATION", fontSmallBold, Brushes.Black, marginL, y)
                y += fontSmallBold.Height + 8

                Dim execLines As List(Of FeeLine)
                If execUsesIndependent Then
                    execLines = BuildExecBreakdown_Independent(execAwardBase, execFeeCalc, storedDep)
                Else
                    execLines = BuildExecBreakdown(execAwardBase, execFeeCalc)
                End If
                DrawFeeBlock(g, leftX, y, blockWidth, execLines, fontSmall)

                Dim depLines As List(Of FeeLine)
                If depUsesIndependent Then
                    depLines = BuildDepBreakdown_Independent(depAwardBase, depFeeCalc, storedExec)
                Else
                    depLines = BuildDepBreakdown(depAwardBase, depFeeCalc)
                End If
                DrawFeeBlock(g, rightX, y, blockWidth, depLines, fontSmall)

            ElseIf showExecComp Then
                Dim singleW As Integer = Math.Min(pageW, 520)
                If singleW < 260 Then singleW = pageW
                Dim singleX As Integer = marginL + ((pageW - singleW) \ 2)

                g.DrawString("*SUPPORTING COMPUTATION", fontSmallBold, Brushes.Black, marginL, y)
                y += fontSmallBold.Height + 8

                Dim execLines As List(Of FeeLine)
                If execUsesIndependent Then
                    execLines = BuildExecBreakdown_Independent(execAwardBase, execFeeCalc, storedDep)
                Else
                    execLines = BuildExecBreakdown(execAwardBase, execFeeCalc)
                End If
                DrawFeeBlock(g, singleX, y, singleW, execLines, fontSmall)

            ElseIf showDepComp Then
                Dim singleW As Integer = Math.Min(pageW, 520)
                If singleW < 260 Then singleW = pageW
                Dim singleX As Integer = marginL + ((pageW - singleW) \ 2)

                g.DrawString("*SUPPORTING COMPUTATION", fontSmallBold, Brushes.Black, marginL, y)
                y += fontSmallBold.Height + 8

                Dim depLines As List(Of FeeLine)
                If depUsesIndependent Then
                    depLines = BuildDepBreakdown_Independent(depAwardBase, depFeeCalc, storedExec)
                Else
                    depLines = BuildDepBreakdown(depAwardBase, depFeeCalc)
                End If
                DrawFeeBlock(g, singleX, y, singleW, depLines, fontSmall)
            End If
        End If

        e.HasMorePages = False
    End Sub

    Private Sub PrepareDvRowsForPrintByReceiptAndDate(selectedReceiptNo As String, selectedDvDate As Date)
        'VALIDATION
        _dvRowsToPrint = New List(Of DataGridViewRow)()
        _dvRowsPrepared = False

        If dgvDisbursement Is Nothing Then Exit Sub
        If dgvDisbursement.Rows Is Nothing OrElse dgvDisbursement.Rows.Count = 0 Then Exit Sub
        If String.IsNullOrWhiteSpace(selectedReceiptNo) Then Exit Sub

        Dim receiptNeedle As String = selectedReceiptNo.Trim()

        For Each rr As DataGridViewRow In dgvDisbursement.Rows
            If rr Is Nothing OrElse rr.IsNewRow Then Continue For

            Try
                Dim rowReceipt As String = ""
                Dim rowDvDate As Date = Date.MinValue

                'Receipt no
                Dim objReceipt = SafeCellValue(rr, "receipt_no")
                If objReceipt Is Nothing OrElse Convert.IsDBNull(objReceipt) Then
                    objReceipt = SafeCellValue(rr, "Receipt No")
                End If
                If objReceipt IsNot Nothing AndAlso Not Convert.IsDBNull(objReceipt) Then
                    rowReceipt = Convert.ToString(objReceipt).Trim()
                End If

                'DV date
                Dim objDvDate = SafeCellValue(rr, "dv_date")
                If objDvDate Is Nothing OrElse Convert.IsDBNull(objDvDate) Then
                    objDvDate = SafeCellValue(rr, "DV Date")
                End If

                If objDvDate IsNot Nothing AndAlso Not Convert.IsDBNull(objDvDate) Then
                    Date.TryParse(Convert.ToString(objDvDate), rowDvDate)
                End If

                If String.Equals(rowReceipt, receiptNeedle, StringComparison.OrdinalIgnoreCase) AndAlso
               rowDvDate.Date = selectedDvDate.Date Then

                    _dvRowsToPrint.Add(rr)
                End If

            Catch
                'ignore row errors
            End Try
        Next

        _dvRowsPrepared = (_dvRowsToPrint IsNot Nothing AndAlso _dvRowsToPrint.Count > 0)
    End Sub

    Private Function ResolvePreviewComputationExecCode(rowsSrc As List(Of DataGridViewRow)) As Integer
        'VALIDATION
        If rowsSrc Is Nothing OrElse rowsSrc.Count = 0 Then Return 0

        For Each rr As DataGridViewRow In rowsSrc
            If rr Is Nothing OrElse rr.IsNewRow Then Continue For

            Dim code As Integer = GetRowIntByNameOrHeader(rr, "auto_exec", "AUTO_EXEC", "Auto Exec")
            If code > 0 Then Return code
        Next

        Return 0
    End Function

    Private Function ResolvePreviewComputationDepCode(rowsSrc As List(Of DataGridViewRow)) As Integer
        'VALIDATION
        If rowsSrc Is Nothing OrElse rowsSrc.Count = 0 Then Return 0

        For Each rr As DataGridViewRow In rowsSrc
            If rr Is Nothing OrElse rr.IsNewRow Then Continue For

            Dim code As Integer = GetRowIntByNameOrHeader(rr, "auto_dp", "AUTO_DP", "Auto Dp", "auto_dep")
            If code > 0 Then Return code
        Next

        Return 0
    End Function

    '=========================================================
    ' PHOTO / CROSS-DEPENDENT solver
    ' Exec depends on Dep, Dep depends on Exec
    '=========================================================
    Private Sub SolveExecAndDepositFees_IndependentCross(totalBase As Decimal, ByRef execFee As Decimal, ByRef depFee As Decimal)
        'VALIDATION
        execFee = 0D
        depFee = 0D
        If totalBase < 0D Then Exit Sub

        'Start with a safe initial guess
        execFee = 0D
        depFee = 0D

        'Iterate a few times (enough for stability)
        For i As Integer = 1 To 4
            depFee = ComputeDepositFee(totalBase, execFee)          'PHOTO dep uses execFee
            execFee = ComputeExecutionFee(totalBase, depFee)        'PHOTO exec uses depFee
        Next

        execFee = Math.Round(execFee, 2, MidpointRounding.AwayFromZero)
        depFee = Math.Round(depFee, 2, MidpointRounding.AwayFromZero)
    End Sub

    Private Sub SolveExecAndDepositFees(totalBase As Decimal,
                                    ByRef execFee As Decimal,
                                    ByRef depFee As Decimal,
                                    ByRef computationCode As Integer,
                                    ByRef depComputationCode As Integer)

        'VALIDATION
        If totalBase < 0D Then totalBase = 0D

        execFee = 0D
        depFee = 0D
        computationCode = 0
        depComputationCode = 0

        Dim prevExec As Decimal = -1D
        Dim prevDep As Decimal = -1D

        For i As Integer = 1 To 5
            Dim execCodeLocal As Integer = 0
            Dim depCodeLocal As Integer = 0

            Dim newExec As Decimal = ComputeExecutionFee_Independent(totalBase, depFee, execCodeLocal)
            Dim newDep As Decimal = ComputeDepositFee_Independent(totalBase, newExec, depCodeLocal)

            newExec = Math.Round(Math.Max(0D, newExec), 2, MidpointRounding.AwayFromZero)
            newDep = Math.Round(Math.Max(0D, newDep), 2, MidpointRounding.AwayFromZero)

            execFee = newExec
            depFee = newDep
            computationCode = execCodeLocal
            depComputationCode = depCodeLocal

            If execFee = prevExec AndAlso depFee = prevDep Then Exit For

            prevExec = execFee
            prevDep = depFee
        Next
    End Sub

    '=========================================================
    ' ✅ Independent EXEC FEE
    ' Same brackets as your existing, BUT NO "- depFee"
    '=========================================================
    Private Function ComputeExecutionFee(a As Decimal, ByRef computationCode As Integer) As Decimal
        'VALIDATION
        computationCode = 0

        If a < 0D Then Return 0D

        Dim fee As Decimal

        If a < 5000D Then
            computationCode = 1
            fee = 200D
        ElseIf a < 20000D Then
            computationCode = 2
            fee = 400D
        ElseIf a < 50000D Then
            computationCode = 3
            fee = 600D
        ElseIf a < 100000D Then
            computationCode = 4
            fee = 800D
        ElseIf a < 150000D Then
            computationCode = 5
            fee = 1000D
        Else
            computationCode = 7

            Dim excess As Decimal = a - 150000D
            If excess < 0D Then excess = 0D

            fee = ((excess / 1000D) * 10D) + 1000D
        End If

        Return Math.Round(fee, 2, MidpointRounding.AwayFromZero)
    End Function

    Private Function ComputeDepositFee(a As Decimal, ByRef computationCode As Integer) As Decimal
        'VALIDATION
        computationCode = 0

        If a < 0D Then Return 0D

        Dim fee As Decimal

        If a <= 2000D Then
            computationCode = 1
            fee = 20D
        ElseIf a <= 18000D Then
            computationCode = 2
            fee = 110D
        Else
            computationCode = 4

            Dim excess As Decimal = a - 18000D
            If excess < 0D Then excess = 0D

            fee = (excess * 0.005D) + 110D
        End If

        Return Math.Round(fee, 2, MidpointRounding.AwayFromZero)
    End Function


    Private Function GetRowIntByNameOrHeader(r As DataGridViewRow, ParamArray keys() As String) As Integer
        'VALIDATION
        If r Is Nothing OrElse dgvDisbursement Is Nothing Then Return 0
        If keys Is Nothing OrElse keys.Length = 0 Then Return 0

        For Each k In keys
            If String.IsNullOrWhiteSpace(k) Then Continue For

            Dim obj As Object = GetCellValueByNameOrHeader(dgvDisbursement, r, k)
            If obj Is Nothing OrElse obj Is DBNull.Value Then Continue For

            'Boolean support
            If TypeOf obj Is Boolean Then
                Return If(CBool(obj), 1, 0)
            End If

            'Integer-like values
            If TypeOf obj Is Byte OrElse
           TypeOf obj Is Short OrElse
           TypeOf obj Is Integer OrElse
           TypeOf obj Is Long Then

                Return Convert.ToInt32(obj)
            End If

            'Decimal-like values
            If TypeOf obj Is Decimal OrElse
           TypeOf obj Is Double OrElse
           TypeOf obj Is Single Then

                Return CInt(Math.Truncate(Convert.ToDecimal(obj)))
            End If

            Dim s As String = obj.ToString().Trim()
            If s = "" Then Continue For

            If s.Equals("true", StringComparison.OrdinalIgnoreCase) OrElse
           s.Equals("yes", StringComparison.OrdinalIgnoreCase) Then
                Return 1
            End If

            If s.Equals("false", StringComparison.OrdinalIgnoreCase) OrElse
           s.Equals("no", StringComparison.OrdinalIgnoreCase) Then
                Return 0
            End If

            Dim n As Integer
            If Integer.TryParse(s, n) Then
                Return n
            End If

            Dim d As Decimal
            If Decimal.TryParse(s.Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, d) OrElse
           Decimal.TryParse(s.Replace(",", ""), NumberStyles.Any, CultureInfo.CurrentCulture, d) Then
                Return CInt(Math.Truncate(d))
            End If
        Next

        Return 0
    End Function

    Private Sub PrepareDvRowsForPrint_SortedByDvRefAsc()
        _dvRowsToPrint.Clear()
        _dvRowsPrepared = False

        'VALIDATION
        If dgvDisbursement Is Nothing Then Exit Sub
        If dgvDisbursement.Rows Is Nothing Then Exit Sub

        Dim seenIds As New HashSet(Of Integer)

        For Each r As DataGridViewRow In dgvDisbursement.Rows
            If r Is Nothing OrElse r.IsNewRow Then Continue For

            Dim disbId As Integer = 0
            If dgvDisbursement.Columns.Contains("disbursement_id") Then
                Integer.TryParse(If(r.Cells("disbursement_id").Value, "0").ToString(), disbId)
            End If

            'Skip duplicates by disbursement row id
            If disbId > 0 Then
                If seenIds.Contains(disbId) Then Continue For
                seenIds.Add(disbId)
            End If

            _dvRowsToPrint.Add(r)
        Next

        If _dvRowsToPrint.Count = 0 Then Exit Sub

        _dvRowsToPrint = _dvRowsToPrint.
        OrderBy(Function(rr)
                    Dim dvRef As String = SafeGetString(rr, "dv_ref_no", "DV Ref No", "DV REF NO", "DVRefNo")
                    Return ParseDvRefSortable(dvRef)
                End Function).
        ThenBy(Function(rr) rr.Index).
        ToList()

        _dvRowsPrepared = True
    End Sub

    Private Sub DrawCellTextAligned(g As Graphics, text As String, f As Font, rect As Rectangle, align As StringAlignment)
        'VALIDATION
        If g Is Nothing Then Exit Sub
        If f Is Nothing Then Exit Sub
        If rect.Width <= 0 OrElse rect.Height <= 0 Then Exit Sub

        Dim sf As New StringFormat() With {
        .LineAlignment = StringAlignment.Center,
        .Trimming = StringTrimming.EllipsisCharacter,
        .Alignment = align
    }

        Dim pad As Integer = 6
        Dim r As New Rectangle(rect.X + pad, rect.Y, rect.Width - (pad * 2), rect.Height)
        g.DrawString(If(text, ""), f, Brushes.Black, r, sf)
    End Sub

    '=========================================================
    ' BestFitNonPayeeGiveRestToPayee (COMPILED)
    ' ✅ PAYEE is slightly reduced (reserve space) + body wrapping handled in PrintPage
    ' ✅ % column fits 100.00 (+ extra pad)
    ' ✅ Big money cols fit 999,999,999.99 : amount, amount_available, __NET_RELEASE__
    ' ✅ Small money cols fit 999,999.99 : exec_fee, deposit_fee, tax
    '=========================================================
    Private Function BestFitNonPayeeGiveRestToPayee(g As Graphics, tableWidth As Integer) As List(Of Integer)
        'VALIDATION
        Dim result As New List(Of Integer)
        If g Is Nothing Then Return result
        If tableWidth <= 0 Then Return result
        If dgvDisbursement Is Nothing Then Return result
        If _dvPrintColumns Is Nothing OrElse _dvPrintColumns.Count = 0 Then Return result

        Dim fontHdr As New Font("Tahoma", 8.0F, FontStyle.Bold)
        Dim fontBody As New Font("Tahoma", 8.0F, FontStyle.Regular)

        Dim cellPad As Integer = 14
        Dim sampleMax As Integer = 40

        'Find PAYEE index via normalization (Payee/PAYEE)
        Dim payeeIdx As Integer = -1
        For i As Integer = 0 To _dvPrintColumns.Count - 1
            If NormCol(_dvPrintColumns(i)) = "payee" Then
                payeeIdx = i
                Exit For
            End If
        Next

        '✅ % column fits 100.00 (slightly wider)
        Dim pctTemplate As String = "100.00"
        Dim pctExtraPad As Integer = 10
        Dim pctDesired As Integer = CInt(Math.Ceiling(g.MeasureString(pctTemplate, fontBody).Width)) + cellPad + pctExtraPad

        'Build initial best-fit widths
        For i As Integer = 0 To _dvPrintColumns.Count - 1
            Dim colName As String = _dvPrintColumns(i)

            If i = payeeIdx Then
                result.Add(0) 'PAYEE handled later
                Continue For
            End If

            Dim headerText As String = If(colName = "__NET_RELEASE__", "NET RELEASE", GetColumnHeaderText(dgvDisbursement, colName))
            Dim headerDesired As Integer = CInt(Math.Ceiling(g.MeasureString(headerText, fontHdr).Width)) + cellPad
            Dim desired As Integer = headerDesired

            Dim sampled As Integer = 0
            For Each r As DataGridViewRow In dgvDisbursement.Rows
                If r Is Nothing OrElse r.IsNewRow Then Continue For

                Dim txt As String = ""
                If colName.Equals("__NET_RELEASE__", StringComparison.OrdinalIgnoreCase) Then
                    Dim avail As Decimal = GetRowDecimalByNameOrHeader(r, "amount_available", "Amount Available")
                    Dim execFee As Decimal = GetRowDecimalByNameOrHeader(r, "exec_fee", "Exec Fee", "Execution Fee")
                    Dim depFee As Decimal = GetRowDecimalByNameOrHeader(r, "deposit_fee", "Dep Fee", "Deposit Fee")
                    Dim tax As Decimal = GetRowDecimalByNameOrHeader(r, "tax", "5% W/ Tax", "5% W/TAX", "Tax")
                    Dim net As Decimal = avail - (execFee + depFee + tax)
                    txt = net.ToString("N2")
                Else
                    txt = FormatCellValue(colName, SafeCellValue(r, colName))
                End If

                If Not String.IsNullOrWhiteSpace(txt) Then
                    Dim w As Integer = CInt(Math.Ceiling(g.MeasureString(txt, fontBody).Width)) + cellPad
                    If w > desired Then desired = w
                End If

                sampled += 1
                If sampled >= sampleMax Then Exit For
            Next

            Dim key As String = NormCol(colName)

            'Default clamps
            Dim minW As Integer = If(IsNumericColumn(colName), 65, 80)
            Dim maxW As Integer = If(IsNumericColumn(colName), 160, 260)

            '✅ Fixed % width
            If key = "percentage" OrElse key = "pct" OrElse colName.Contains("%") Then
                desired = pctDesired
                minW = desired
                maxW = desired
            End If

            'Guarantee header fits
            If maxW < headerDesired Then maxW = headerDesired
            If minW < headerDesired Then minW = headerDesired

            desired = Math.Max(minW, Math.Min(maxW, desired))
            result.Add(desired)
        Next

        '=========================================================
        ' ✅ FORCE MONEY WIDTH GROUPS (using normalized keys)
        ' Big money: Amount, Amount Available, Net Release -> 999,999,999.99
        ' Small money: Exec Fee, Dep Fee, Tax -> 999,999.99
        '=========================================================
        Dim bigMoneyTemplate As String = "999,999,999.99"
        Dim smallMoneyTemplate As String = "999,999.99"

        Dim bigMoneyDesired As Integer = CInt(Math.Ceiling(g.MeasureString(bigMoneyTemplate, fontBody).Width)) + cellPad
        Dim smallMoneyDesired As Integer = CInt(Math.Ceiling(g.MeasureString(smallMoneyTemplate, fontBody).Width)) + cellPad

        'Safety clamps (optional)
        If bigMoneyDesired < 150 Then bigMoneyDesired = 150
        If smallMoneyDesired < 120 Then smallMoneyDesired = 120

        For i As Integer = 0 To _dvPrintColumns.Count - 1
            If i = payeeIdx Then Continue For

            Dim key As String = NormCol(_dvPrintColumns(i))

            'Big money
            If key = "amount" OrElse key = "amountavailable" OrElse _dvPrintColumns(i).Equals("__NET_RELEASE__", StringComparison.OrdinalIgnoreCase) Then
                result(i) = bigMoneyDesired
            End If

            'Small money
            If key = "execfee" OrElse key = "executionfee" OrElse
           key = "depositfee" OrElse key = "depfee" OrElse
           key = "tax" OrElse key = "wtax" OrElse key = "withholdingtax" OrElse key = "5pctwtax" Then
                result(i) = smallMoneyDesired
            End If
        Next

        '=========================================================
        ' PAYEE width = remaining, with a small reserve
        '=========================================================
        If payeeIdx >= 0 Then
            Dim used As Integer = 0
            For i As Integer = 0 To result.Count - 1
                If i = payeeIdx Then Continue For
                used += result(i)
            Next

            Dim payeeMin As Integer = 220
            Dim reserve As Integer = 30
            Dim payeeW As Integer = Math.Max(payeeMin, (tableWidth - used) - reserve)

            'If overflow, squeeze widest non-payee columns (last resort)
            If used + payeeW > tableWidth Then
                Dim overflow As Integer = (used + payeeW) - tableWidth

                While overflow > 0
                    Dim idxToReduce As Integer = -1
                    Dim maxVal As Integer = -1

                    For i As Integer = 0 To result.Count - 1
                        If i = payeeIdx Then Continue For
                        If result(i) > maxVal Then
                            maxVal = result(i)
                            idxToReduce = i
                        End If
                    Next

                    If idxToReduce = -1 Then Exit While

                    Dim minW As Integer = If(IsNumericColumn(_dvPrintColumns(idxToReduce)), 65, 80)
                    If result(idxToReduce) <= minW Then Exit While

                    result(idxToReduce) -= 1
                    overflow -= 1
                End While

                used = 0
                For i As Integer = 0 To result.Count - 1
                    If i = payeeIdx Then Continue For
                    used += result(i)
                Next

                payeeW = Math.Max(payeeMin, (tableWidth - used) - reserve)
            End If

            result(payeeIdx) = payeeW
        Else
            result = ScaleWidthsToFit(result, tableWidth, _dvPrintColumns)
        End If

        Return result
    End Function

    Private Function SafeGetString(r As DataGridViewRow, ParamArray keys() As String) As String
        'VALIDATION
        If r Is Nothing OrElse dgvDisbursement Is Nothing Then Return ""

        For Each k In keys
            If String.IsNullOrWhiteSpace(k) Then Continue For

            Dim obj As Object = GetCellValueByNameOrHeader(dgvDisbursement, r, k)
            If obj Is Nothing OrElse obj Is DBNull.Value Then Continue For

            Dim s As String = obj.ToString().Trim()
            If s <> "" Then Return s
        Next

        Return ""
    End Function

    'Extracts a sortable number from DV Ref No like "2026-02-000123" or "DV#2026-02-000123"
    Private Function ParseDvRefSortable(dvRef As String) As Long
        If String.IsNullOrWhiteSpace(dvRef) Then Return Long.MaxValue

        Dim s As String = dvRef.Trim()

        'Remove common prefixes like "DV#" if present
        If s.StartsWith("DV#", StringComparison.OrdinalIgnoreCase) Then
            s = s.Substring(3).Trim()
        End If

        'Keep only digits
        Dim digits As String = ""
        For Each ch As Char In s
            If Char.IsDigit(ch) Then digits &= ch
        Next

        If digits = "" Then Return Long.MaxValue

        Dim n As Long
        If Long.TryParse(digits, n) Then Return n

        Return Long.MaxValue
    End Function

    Private Function NormCol(colName As String) As String
        'VALIDATION
        If String.IsNullOrWhiteSpace(colName) Then Return ""
        Dim s As String = colName.Trim().ToLowerInvariant()

        'Remove common separators
        s = s.Replace(" ", "").Replace("_", "")

        'Normalize special symbols/words
        s = s.Replace("%", "pct")     'so "%" becomes "pct"
        s = s.Replace("/", "")        'remove slash
        s = s.Replace("\", "")        'remove backslash
        s = s.Replace("with", "w")    'optional normalization

        Return s
    End Function

    Private Function ComputeNetReleaseFromRow(r As DataGridViewRow) As Decimal
        'VALIDATION
        If r Is Nothing OrElse dgvDisbursement Is Nothing Then Return 0D

        Dim avail As Decimal = GetRowDecimalByNameOrHeader(r,
                                                      "amount_available", "Amount Available",
                                                      "amountavailable", "AMOUNT AVAILABLE")

        Dim execFee As Decimal = GetRowDecimalByNameOrHeader(r,
                                                         "exec_fee", "Execution Fee",
                                                         "execfee", "Exec Fee", "EXECUTION FEE")

        Dim depFee As Decimal = GetRowDecimalByNameOrHeader(r,
                                                        "deposit_fee", "Deposit Fee",
                                                        "depositfee", "Dep Fee", "DEPOSIT FEE")

        Dim tax As Decimal = GetRowDecimalByNameOrHeader(r, "tax", "5% w/ Tax", "5% W/ Tax", "5% w/ tax", "5% W/TAX")

        Dim net As Decimal = avail - execFee - depFee - tax
        Return Math.Round(net, 2, MidpointRounding.AwayFromZero)
    End Function

    Private Function DrawDvSignatureBlock(g As Graphics,
                                     leftX As Integer,
                                     topY As Integer,
                                     areaWidth As Integer,
                                     fontHdr As Font,
                                     fontBody As Font) As Integer
        'VALIDATION
        If g Is Nothing Then Return 0
        If fontHdr Is Nothing OrElse fontBody Is Nothing Then Return 0
        If areaWidth <= 0 Then Return 0

        Dim gap As Integer = 50
        Dim colW As Integer = (areaWidth - gap) \ 2
        If colW < 180 Then colW = 180

        Dim x1 As Integer = leftX
        Dim x2 As Integer = leftX + colW + gap

        Dim y As Integer = topY

        'Top labels
        g.DrawString(_sigCreatedLabel, fontHdr, Brushes.Black, x1, y)
        g.DrawString(_sigCertifiedLabel, fontHdr, Brushes.Black, x2, y)
        y += fontHdr.Height + 24 'space for signatures

        'Names
        g.DrawString(_sigCreatedName, fontBody, Brushes.Black, x1, y)
        g.DrawString(_sigCertifiedName, fontBody, Brushes.Black, x2, y)
        y += fontBody.Height + 4

        'Titles
        g.DrawString(_sigCreatedTitle, fontBody, Brushes.Black, x1, y)
        g.DrawString(_sigCertifiedTitle, fontBody, Brushes.Black, x2, y)

        'Return height used
        Return (fontHdr.Height + 24) + (fontBody.Height + 4) + fontBody.Height
    End Function
    '=========================================================
    ' HELPERS YOU NEED TO HAVE (you already have most of these)
    ' - GetLetterPaperSize
    ' - ScaleWidthsToFit (PAYEE priority)
    ' - GetPrintableDvRowCount
    ' - MeasureWrappedHeight / DrawWrappedString / DrawRightAligned
    ' - GetColumnHeaderText / SafeCellValue / FormatCellValue
    ' - GetRowDecimal / DrawCellText / IsNumericColumn
    ' - ResolveDocketNumberForPreview / ResolveCaseTitleForPreview
    ' - ResolveTotalCollectionLabel / ParseMoneyFromLabel / ExtractDocketFromLabel
    '=========================================================

    Private Function GetPrintableDvRowCount(dgv As DataGridView) As Integer
        'VALIDATION
        If dgv Is Nothing OrElse dgv.Rows Is Nothing Then Return 0
        Dim c As Integer = 0
        For Each r As DataGridViewRow In dgv.Rows
            If r Is Nothing OrElse r.IsNewRow Then Continue For
            c += 1
        Next
        Return c
    End Function

    Private Function ScaleWidthsToFit(originalWidths As List(Of Integer),
                                     targetWidth As Integer,
                                     columns As List(Of String)) As List(Of Integer)
        'VALIDATION
        If originalWidths Is Nothing OrElse columns Is Nothing Then Return New List(Of Integer)()
        If originalWidths.Count = 0 OrElse columns.Count = 0 Then Return New List(Of Integer)()
        If originalWidths.Count <> columns.Count Then Return New List(Of Integer)(originalWidths)
        If targetWidth <= 0 Then Return New List(Of Integer)(originalWidths)

        Dim n As Integer = originalWidths.Count

        Dim payeeIdx As Integer = -1
        For i As Integer = 0 To columns.Count - 1
            If columns(i) IsNot Nothing AndAlso columns(i).Equals("payee", StringComparison.OrdinalIgnoreCase) Then
                payeeIdx = i
                Exit For
            End If
        Next

        Dim scaled As New List(Of Integer)(originalWidths)

        Dim mins As New List(Of Integer)
        For i As Integer = 0 To n - 1
            Dim name As String = If(columns(i), "")
            Dim m As Integer = 40
            If i = payeeIdx Then
                m = 180
            ElseIf IsNumericColumn(name) OrElse name.IndexOf("ref", StringComparison.OrdinalIgnoreCase) >= 0 Then
                m = 55
            ElseIf name.Equals("percentage", StringComparison.OrdinalIgnoreCase) Then
                m = 45
            Else
                m = 50
            End If

            mins.Add(m)
            scaled(i) = Math.Max(m, scaled(i))
        Next

        Dim sumW As Integer = 0
        For Each w In scaled : sumW += w : Next

        If sumW > targetWidth Then
            Dim overflow As Integer = sumW - targetWidth

            Dim passOrder As New List(Of Func(Of Integer, Boolean)) From {
                Function(i) i <> payeeIdx AndAlso IsNumericColumn(columns(i)),
                Function(i) i <> payeeIdx AndAlso columns(i).IndexOf("ref", StringComparison.OrdinalIgnoreCase) >= 0,
                Function(i) i <> payeeIdx,
                Function(i) i = payeeIdx
            }

            For Each canShrink In passOrder
                If overflow <= 0 Then Exit For

                Dim changed As Boolean = True
                While overflow > 0 AndAlso changed
                    changed = False
                    For i As Integer = n - 1 To 0 Step -1
                        If overflow <= 0 Then Exit For
                        If Not canShrink(i) Then Continue For
                        If scaled(i) > mins(i) Then
                            scaled(i) -= 1
                            overflow -= 1
                            changed = True
                        End If
                    Next
                End While
            Next
        End If

        sumW = 0
        For Each w In scaled : sumW += w : Next

        If sumW < targetWidth AndAlso payeeIdx >= 0 Then
            scaled(payeeIdx) += (targetWidth - sumW)
        End If

        Return scaled
    End Function

    '=========================================================
    ' LEDGER PRINT PREVIEW (Portrait Letter) - SUBSIDIARY LEDGER
    ' - Header values are DYNAMIC (Series/CaseTitle/Docket/Payee)
    ' - Rows come from dgvLedger
    '=========================================================

    '=== Printing state (Form level) ===
    Private _ledgerDoc As PrintDocument
    Private _ledgerPreview As PrintPreviewDialog
    Private _ledgerRowIndex As Integer = 0

    '✅ ONE shared settings instance (Form level)
    Private _ledgerSettings As New LedgerPreviewSettings()

    '=========================================================
    ' SETTINGS CLASS (easy to change quickly)
    '=========================================================
    Private Class LedgerPreviewSettings
        Public Property AccountingFormNo As String = "Accounting Form No. 78"
        Public Property Title As String = "SUBSIDIARY LEDGER"
        Public Property BankLabelRight As String = "LBP - 99999"

        'Info box fields (left/right)
        Public Property EntityNameLabel As String = "Entity Name"
        Public Property EntityNameValue As String = "National Labor Relations Commission"

        Public Property FundClusterLabel As String = "Fund Cluster"
        Public Property FundClusterValue As String = "07 308 603"

        Public Property AccountOfLabel As String = "Account of"
        Public Property AccountOfValue As String = ""

        Public Property CaseNoLabel As String = "Case No"
        Public Property CaseNoValue As String = ""

        Public Property GLLabel As String = "GL"
        Public Property GLValue As String = "2040101000"

        Public Property ComplainantLabel As String = "Complainant"
        Public Property ComplainantValue As String = ""

        Public Property SLLabel As String = "SL"
        Public Property SLValue As String = "99999"

        'Footer
        Public Property FooterPrefix As String = "System Generated - "
    End Class

    '=========================================================
    ' BUTTON CLICK: btnLedgerPreview
    '=========================================================
    Private Sub btnLedgerPreview_Click(sender As Object, e As EventArgs) Handles btnLedgerPreview.Click
        'VALIDATION
        If dgvLedger Is Nothing Then
            MessageBox.Show("dgvLedger not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim hasData As Boolean = False
        For Each r As DataGridViewRow In dgvLedger.Rows
            If r IsNot Nothing AndAlso Not r.IsNewRow Then
                hasData = True
                Exit For
            End If
        Next

        If Not hasData Then
            MessageBox.Show("No ledger rows to preview.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Exit Sub
        End If

        '✅ IMPORTANT: apply dynamic header values BEFORE printing
        ApplyLedgerPreviewSettingsFromUI()

        _ledgerRowIndex = 0

        _ledgerDoc = New PrintDocument()
        _ledgerDoc.DocumentName = "Subsidiary Ledger Preview"
        _ledgerDoc.DefaultPageSettings.Landscape = False
        _ledgerDoc.DefaultPageSettings.PaperSize = GetLetterPaperSize(_ledgerDoc)
        _ledgerDoc.DefaultPageSettings.Margins = New Margins(40, 40, 40, 40)

        AddHandler _ledgerDoc.BeginPrint, AddressOf Ledger_BeginPrint
        AddHandler _ledgerDoc.PrintPage, AddressOf Ledger_PrintPage

        _ledgerPreview = New PrintPreviewDialog() With {
        .Document = _ledgerDoc,
        .Width = 1200,
        .Height = 800
    }

        Try
            _ledgerPreview.PrintPreviewControl.Zoom = 1.0R
        Catch
        End Try

        Try
            _ledgerPreview.ShowDialog()
        Catch ex As Exception
            MessageBox.Show("Print preview error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    '=========================================================
    ' APPLY DYNAMIC HEADER VALUES
    '=========================================================
    Private Sub ApplyLedgerPreviewSettingsFromUI()
        'VALIDATION
        If _ledgerSettings Is Nothing Then _ledgerSettings = New LedgerPreviewSettings()

        If lblLedgerSeries Is Nothing Then
            MessageBox.Show("lblLedgerSeries not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If lblLedgerCaseTitle Is Nothing Then
            MessageBox.Show("lblLedgerCaseTitle not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If lblLedgerDocketNumber Is Nothing Then
            MessageBox.Show("lblLedgerDocketNumber not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If
        If dgvDisbursement Is Nothing Then
            MessageBox.Show("dgvDisbursement not found.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim seriesNo As String = ExtractAfterColon(lblLedgerSeries1.Text)
        If String.IsNullOrWhiteSpace(seriesNo) Then seriesNo = "00000"

        Dim caseTitle As String = ExtractAfterColon(lblLedgerCaseTitle1.Text)
        Dim docketNo As String = ExtractAfterColon(lblLedgerDocketNumber1.Text)

        Dim payee As String = GetFirstPayeeFromDisbursement()

        '✅ LBP (UCPB) - {series}
        _ledgerSettings.BankLabelRight = "LBP - " & seriesNo

        '✅ Account of -> Case Title
        _ledgerSettings.AccountOfValue = caseTitle

        '✅ Case No -> Docket Number
        _ledgerSettings.CaseNoValue = docketNo

        Dim complainant As String = ExtractComplainantFromCaseTitle(If(lblLedgerCaseTitle1.Text, ""))
        _ledgerSettings.ComplainantValue = complainant

        '✅ SL -> series
        _ledgerSettings.SLValue = seriesNo
    End Sub

    Private Function ExtractAfterColon(text As String) As String
        'VALIDATION
        If String.IsNullOrWhiteSpace(text) Then Return ""
        Dim s As String = text.Trim()
        Dim parts() As String = s.Split(":"c)
        If parts.Length >= 2 Then Return parts(parts.Length - 1).Trim()
        Return s
    End Function

    Private Function GetFirstPayeeFromDisbursement() As String
        'VALIDATION
        If dgvDisbursement Is Nothing Then Return ""

        Dim payeeCol As String = ""
        If dgvDisbursement.Columns.Contains("payee") Then
            payeeCol = "payee"
        ElseIf dgvDisbursement.Columns.Contains("PAYEE") Then
            payeeCol = "PAYEE"
        End If

        For Each r As DataGridViewRow In dgvDisbursement.Rows
            If r Is Nothing OrElse r.IsNewRow Then Continue For

            If payeeCol <> "" Then
                Dim obj = r.Cells(payeeCol).Value
                If obj IsNot Nothing AndAlso obj IsNot DBNull.Value Then
                    Dim s As String = obj.ToString().Trim()
                    If s <> "" Then Return s
                End If
            End If
        Next

        Return ""
    End Function

    '=========================================================
    ' PRINTPAGE
    '=========================================================

    Private _ledgerHardX As Single = 0
    Private _ledgerHardY As Single = 0

    Private Sub Ledger_BeginPrint(sender As Object, e As PrintEventArgs)
        _ledgerRowIndex = 0

        '✅ Capture printer hard margins (fixes far-right output)
        Try
            If _ledgerDoc IsNot Nothing Then
                _ledgerHardX = _ledgerDoc.DefaultPageSettings.HardMarginX
                _ledgerHardY = _ledgerDoc.DefaultPageSettings.HardMarginY
            Else
                _ledgerHardX = 0
                _ledgerHardY = 0
            End If
        Catch
            _ledgerHardX = 0
            _ledgerHardY = 0
        End Try
    End Sub
    Private Sub Ledger_PrintPage(sender As Object, e As PrintPageEventArgs)
        'VALIDATION
        If e Is Nothing OrElse e.Graphics Is Nothing Then Exit Sub
        If dgvLedger Is Nothing Then Exit Sub

        Dim g As Graphics = e.Graphics
        g.PageUnit = GraphicsUnit.Display

        Dim mb = e.MarginBounds

        '✅ Reset + cancel hard margins + move origin to margin bounds
        g.ResetTransform()
        Try
            g.TranslateTransform(-_ledgerHardX, -_ledgerHardY, Drawing2D.MatrixOrder.Append)
        Catch
        End Try
        g.TranslateTransform(mb.Left, mb.Top, Drawing2D.MatrixOrder.Append)

        '✅ 0-based drawing inside margins
        Dim bounds0 As New Rectangle(0, 0, mb.Width, mb.Height)
        Dim xL As Integer = 0
        Dim y As Integer = 0
        Dim xR As Integer = mb.Width

        Dim padding As Integer = 6

        Dim fontSmall As New Font("Tahoma", 8.0F, FontStyle.Regular)
        Dim fontSmallBold As New Font("Tahoma", 8.0F, FontStyle.Bold)
        Dim fontTitle As New Font("Tahoma", 12.0F, FontStyle.Bold)
        Dim fontBody As New Font("Tahoma", 8.5F, FontStyle.Regular)
        Dim fontBodyBold As New Font("Tahoma", 8.5F, FontStyle.Bold)

        'HEADER LINE 1
        g.DrawString(_ledgerSettings.AccountingFormNo, fontSmallBold, Brushes.Black, xL, y)
        DrawRightAligned(g, _ledgerSettings.BankLabelRight, fontSmallBold, Brushes.Black, xR, y)
        y += fontSmallBold.Height + padding

        'TITLE (center)
        DrawCentered(g, _ledgerSettings.Title, fontTitle, Brushes.Black, bounds0, y)
        y += fontTitle.Height + padding

        '========================
        ' INFO BOX
        '========================
        Dim padBox As Integer = 8
        Dim lineH As Integer = fontSmall.Height + 4

        Dim gapAfterAccountOf As Integer = CInt(lineH * 0.8)
        Dim infoBoxH As Integer = (padBox * 2) + (4 * lineH) + gapAfterAccountOf + 6

        Dim infoRect As New Rectangle(xL, y, bounds0.Width, infoBoxH)
        g.DrawRectangle(Pens.Black, infoRect)

        'Two-column layout
        Dim colGap As Integer = 20
        Dim leftW As Integer = CInt(bounds0.Width * 0.62)
        Dim rightW As Integer = bounds0.Width - leftW - colGap

        Dim leftX As Integer = xL + 8
        Dim rightX As Integer = xL + leftW + colGap

        '----- LEFT COLUMN
        Dim infoYLeft As Integer = y + padBox

        DrawLabelValue(g, _ledgerSettings.EntityNameLabel, _ledgerSettings.EntityNameValue,
                   leftX, infoYLeft, leftW - 16, fontSmallBold, fontSmall)
        infoYLeft += lineH

        Dim shortCaseTitle As String = ResolveShortLedgerCaseTitle()

        DrawLabelValue(g, _ledgerSettings.AccountOfLabel, shortCaseTitle,
           leftX, infoYLeft, leftW - 16, fontSmallBold, fontSmall)

        Dim extraCaseNoDrop As Integer = 10

        infoYLeft += lineH + gapAfterAccountOf + extraCaseNoDrop

        DrawLabelValue(g, _ledgerSettings.CaseNoLabel, _ledgerSettings.CaseNoValue,
                   leftX, infoYLeft, leftW - 16, fontSmallBold, fontSmall)
        infoYLeft += lineH

        DrawLabelValue(g, _ledgerSettings.ComplainantLabel, _ledgerSettings.ComplainantValue,
                   leftX, infoYLeft, leftW - 16, fontSmallBold, fontSmall)

        '----- RIGHT COLUMN
        Dim infoYRightTop As Integer = y + padBox
        DrawLabelValue(g, _ledgerSettings.FundClusterLabel, _ledgerSettings.FundClusterValue,
                   rightX, infoYRightTop, rightW - 8, fontSmallBold, fontSmall)

        Dim yGL As Integer = (y + padBox) + (2 * lineH) + gapAfterAccountOf + CInt(extraCaseNoDrop * 0.8)
        Dim ySL As Integer = (y + padBox) + (3 * lineH) + gapAfterAccountOf + extraCaseNoDrop

        DrawLabelValue(g, _ledgerSettings.GLLabel, _ledgerSettings.GLValue,
                   rightX, yGL, rightW - 8, fontSmallBold, fontSmall)

        DrawLabelValue(g, _ledgerSettings.SLLabel, _ledgerSettings.SLValue,
                   rightX, ySL, rightW - 8, fontSmallBold, fontSmall)

        y += infoBoxH + padding

        '=========================================================
        ' TABLE HEADER
        '=========================================================
        Dim rowH As Integer = 22

        'Base proportions
        Dim wDate As Integer = CInt(bounds0.Width * 0.1)
        Dim wPart As Integer = CInt(bounds0.Width * 0.32)
        Dim wRef As Integer = CInt(bounds0.Width * 0.16)
        Dim wDebit As Integer = CInt(bounds0.Width * 0.14)
        Dim wCredit As Integer = CInt(bounds0.Width * 0.14)
        Dim wBal As Integer = bounds0.Width - (wDate + wPart + wRef + wDebit + wCredit)

        Dim refTemplate As String = "DV#2026-02-999999"
        Dim refPad As Integer = 12
        Dim refDesired As Integer = CInt(Math.Ceiling(g.MeasureString(refTemplate, fontBody).Width)) + refPad

        If wRef < refDesired Then
            Dim need As Integer = refDesired - wRef

            Dim partMin As Integer = 120
            Dim takeFromPart As Integer = Math.Min(need, Math.Max(0, wPart - partMin))
            wPart -= takeFromPart
            wRef += takeFromPart
            need -= takeFromPart

            If need > 0 Then
                Dim balMin As Integer = 90
                Dim takeFromBal As Integer = Math.Min(need, Math.Max(0, wBal - balMin))
                wBal -= takeFromBal
                wRef += takeFromBal
                need -= takeFromBal
            End If

            If need > 0 Then
                Dim dateMin As Integer = 60
                Dim takeFromDate As Integer = Math.Min(need, Math.Max(0, wDate - dateMin))
                wDate -= takeFromDate
                wRef += takeFromDate
                need -= takeFromDate
            End If

            wBal = bounds0.Width - (wDate + wPart + wRef + wDebit + wCredit)
            If wBal < 60 Then wBal = 60
        End If

        Dim colXs As Integer() = {
        xL,
        xL + wDate,
        xL + wDate + wPart,
        xL + wDate + wPart + wRef,
        xL + wDate + wPart + wRef + wDebit,
        xL + wDate + wPart + wRef + wDebit + wCredit
    }

        Dim headerRect As New Rectangle(xL, y, bounds0.Width, rowH)
        g.FillRectangle(Brushes.Gainsboro, headerRect)
        g.DrawRectangle(Pens.Black, headerRect)

        DrawCell(g, "Date", fontBodyBold, New Rectangle(colXs(0), y, wDate, rowH), alignRight:=False, center:=True)
        DrawCell(g, "Particulars", fontBodyBold, New Rectangle(colXs(1), y, wPart, rowH), alignRight:=False, center:=True)
        DrawCell(g, "Reference No.", fontBodyBold, New Rectangle(colXs(2), y, wRef, rowH), alignRight:=False, center:=True)
        DrawCell(g, "Debit", fontBodyBold, New Rectangle(colXs(3), y, wDebit, rowH), alignRight:=False, center:=True)
        DrawCell(g, "Credit", fontBodyBold, New Rectangle(colXs(4), y, wCredit, rowH), alignRight:=False, center:=True)
        DrawCell(g, "Balance", fontBodyBold, New Rectangle(colXs(5), y, wBal, rowH), alignRight:=False, center:=True)

        y += rowH

        'ROWS from dgvLedger
        Dim footerH As Integer = 40

        While _ledgerRowIndex < dgvLedger.Rows.Count
            Dim r = dgvLedger.Rows(_ledgerRowIndex)

            If r Is Nothing OrElse r.IsNewRow Then
                _ledgerRowIndex += 1
                Continue While
            End If

            'Use display_date directly so repeated dates stay blank
            Dim vDate As String = ""
            If dgvLedger.Columns.Contains("display_date") Then
                Try
                    vDate = If(r.Cells("display_date").Value, "").ToString().Trim()
                Catch
                    vDate = ""
                End Try
            End If

            Dim vPart As String = SafeText(dgvLedger, r, "particulars")
            Dim partLines As List(Of String) = SplitLedgerParticularLines(vPart)

            If partLines Is Nothing OrElse partLines.Count = 0 Then
                partLines = New List(Of String) From {""}
            End If

            Dim vRef As String = SafeText(dgvLedger, r, "reference_no")

            Dim vDebit As String = FormatMoney(SafeDecimal(dgvLedger, r, "debit"))
            Dim vCredit As String = FormatMoney(SafeDecimal(dgvLedger, r, "credit"))
            Dim vBal As String = FormatMoneyAllowZero(SafeDecimal(dgvLedger, r, "balance"))

            'If the full particulars entry cannot fit, move it to the next page.
            Dim neededH As Integer = partLines.Count * rowH

            If y + neededH + footerH > bounds0.Height Then
                e.HasMorePages = True
                Return
            End If

            For lineIndex As Integer = 0 To partLines.Count - 1
                Dim isFirstLine As Boolean = (lineIndex = 0)

                Dim printDate As String = If(isFirstLine, vDate, "")
                Dim printPart As String = partLines(lineIndex)
                Dim printRef As String = If(isFirstLine, vRef, "")
                Dim printDebit As String = If(isFirstLine, vDebit, "")
                Dim printCredit As String = If(isFirstLine, vCredit, "")
                Dim printBal As String = If(isFirstLine, vBal, "")

                g.DrawRectangle(Pens.Black, New Rectangle(colXs(0), y, wDate, rowH))
                g.DrawRectangle(Pens.Black, New Rectangle(colXs(1), y, wPart, rowH))
                g.DrawRectangle(Pens.Black, New Rectangle(colXs(2), y, wRef, rowH))
                g.DrawRectangle(Pens.Black, New Rectangle(colXs(3), y, wDebit, rowH))
                g.DrawRectangle(Pens.Black, New Rectangle(colXs(4), y, wCredit, rowH))
                g.DrawRectangle(Pens.Black, New Rectangle(colXs(5), y, wBal, rowH))

                DrawCell(g, printDate, fontBody, New Rectangle(colXs(0), y, wDate, rowH), alignRight:=False, center:=True)
                DrawCell(g, printPart, fontBody, New Rectangle(colXs(1), y, wPart, rowH), alignRight:=False, center:=False)
                DrawCell(g, printRef, fontBody, New Rectangle(colXs(2), y, wRef, rowH), alignRight:=False, center:=True)
                DrawCell(g, printDebit, fontBody, New Rectangle(colXs(3), y, wDebit, rowH), alignRight:=False, center:=True)
                DrawCell(g, printCredit, fontBody, New Rectangle(colXs(4), y, wCredit, rowH), alignRight:=False, center:=True)
                DrawCell(g, printBal, fontBody, New Rectangle(colXs(5), y, wBal, rowH), alignRight:=False, center:=True)

                y += rowH
            Next

            _ledgerRowIndex += 1
        End While

        'Fill remaining grid lines
        While y + rowH + footerH <= bounds0.Height
            g.DrawRectangle(Pens.Black, New Rectangle(colXs(0), y, wDate, rowH))
            g.DrawRectangle(Pens.Black, New Rectangle(colXs(1), y, wPart, rowH))
            g.DrawRectangle(Pens.Black, New Rectangle(colXs(2), y, wRef, rowH))
            g.DrawRectangle(Pens.Black, New Rectangle(colXs(3), y, wDebit, rowH))
            g.DrawRectangle(Pens.Black, New Rectangle(colXs(4), y, wCredit, rowH))
            g.DrawRectangle(Pens.Black, New Rectangle(colXs(5), y, wBal, rowH))
            y += rowH
        End While

        'FOOTER
        Dim footerText As String = _ledgerSettings.FooterPrefix & DateTime.Now.ToString("MM/dd/yy HH:mm")
        DrawCentered(g, footerText, fontBodyBold, Brushes.Black, bounds0, bounds0.Height - (fontBodyBold.Height + 8))

        e.HasMorePages = False
    End Sub

    Private Function SplitLedgerParticularLines(value As String) As List(Of String)
        Dim result As New List(Of String)()

        value = If(value, "")

        'Normalize all line breaks
        value = value.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)

        Dim lines As String() = value.Split(New Char() {ControlChars.Lf}, StringSplitOptions.None)

        For Each line As String In lines
            result.Add(If(line, "").Trim())
        Next

        If result.Count = 0 Then result.Add("")

        Return result
    End Function

    Private Function GetFirstRespondentByDocket(docketNo As String) As String
        'VALIDATION
        If String.IsNullOrWhiteSpace(docketNo) Then Return ""
        If String.IsNullOrWhiteSpace(ms_connection2) Then Return ""

        Dim sql As String =
"SELECT
    UPPER(
        IF(
            p.company_name IS NULL OR p.company_name = '',
            CONCAT(p.last_name, ', ', p.first_name),
            p.company_name
        )
    ) AS FirstRespondent
FROM ects.cases c
JOIN ects.case_parties cp
    ON c.case_id = cp.case_id
   AND cp.case_party_type LIKE 'C%'
JOIN ects.parties p
    ON p.party_id = cp.party_id
WHERE c.docket_number = @docket_no
ORDER BY p.party_id ASC
LIMIT 1;"

        Try
            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()

                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.Add("@docket_no", MySqlDbType.VarChar).Value = docketNo.Trim()

                    Dim obj = cmd.ExecuteScalar()
                    If obj Is Nothing OrElse obj Is DBNull.Value Then Return ""

                    Return obj.ToString().Trim()
                End Using
            End Using
        Catch
            Return ""
        End Try
    End Function

    Private Function KeepOnlyFirstRespondentName(value As String) As String
        If String.IsNullOrWhiteSpace(value) Then Return ""

        Dim s As String = value.Trim()

        Dim slashIndex As Integer = s.IndexOf("/"c)
        If slashIndex >= 0 Then
            s = s.Substring(0, slashIndex).Trim()
        End If

        Return s
    End Function

    Private Function ExtractLedgerDocketNumber(rawValue As String) As String
        If String.IsNullOrWhiteSpace(rawValue) Then Return ""

        Dim s As String = rawValue.Trim()

        s = System.Text.RegularExpressions.Regex.Replace(s, "CASE\s*NO\.?", "", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
        s = System.Text.RegularExpressions.Regex.Replace(s, "DOCKET\s*NO\.?", "", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
        s = s.Replace(":", "").Trim()

        Return s
    End Function
    Private Function ResolveShortLedgerCaseTitle() As String
        Dim docketNo As String = ExtractLedgerDocketNumber(_ledgerSettings.CaseNoValue)

        '1) Try DB first
        If Not String.IsNullOrWhiteSpace(docketNo) Then
            Dim firstRespondent As String = GetFirstRespondentByDocket(docketNo)
            If Not String.IsNullOrWhiteSpace(firstRespondent) Then
                Return KeepOnlyFirstRespondentName(firstRespondent)
            End If
        End If

        '2) Fallback: extract from AccountOfValue
        Dim fullTitle As String = If(_ledgerSettings.AccountOfValue, "").Trim()
        If fullTitle = "" Then Return ""

        Dim vsIndex As Integer = fullTitle.IndexOf(" VS ", StringComparison.OrdinalIgnoreCase)
        If vsIndex >= 0 Then
            fullTitle = fullTitle.Substring(vsIndex + 4).Trim()
        End If

        Return KeepOnlyFirstRespondentName(fullTitle)
    End Function

    Private Function SafeLedgerDisplayDate(dgv As DataGridView, r As DataGridViewRow) As String
        'VALIDATION
        If dgv Is Nothing OrElse r Is Nothing Then Return ""

        '1) Prefer the already formatted display_date from SQL
        If dgv.Columns.Contains("display_date") Then
            Dim obj = r.Cells("display_date").Value
            If obj IsNot Nothing AndAlso obj IsNot DBNull.Value Then
                Dim s As String = obj.ToString().Trim()
                If s <> "" Then Return s
            End If
        End If

        '2) Fallback to txn_date raw date
        If dgv.Columns.Contains("txn_date") Then
            Dim obj = r.Cells("txn_date").Value
            If obj IsNot Nothing AndAlso obj IsNot DBNull.Value Then
                If TypeOf obj Is DateTime Then
                    Return DirectCast(obj, DateTime).ToString("MM/dd/yyyy")
                End If

                Dim dt As DateTime
                If DateTime.TryParse(obj.ToString(), dt) Then
                    Return dt.ToString("MM/dd/yyyy")
                End If
            End If
        End If

        '3) Final fallback
        Return ""
    End Function

    '=========================================================
    ' HELPERS
    '=========================================================
    Private Function GetLetterPaperSize(doc As PrintDocument) As PaperSize
        'VALIDATION
        If doc Is Nothing Then Return New PaperSize("Letter", 850, 1100)
        Try
            For Each ps As PaperSize In doc.PrinterSettings.PaperSizes
                If ps IsNot Nothing AndAlso ps.Kind = PaperKind.Letter Then Return ps
            Next
        Catch
        End Try
        Return New PaperSize("Letter", 850, 1100)
    End Function

    Private Sub DrawRightAligned(g As Graphics, text As String, font As Font, brush As Brush, rightX As Integer, y As Integer)
        'VALIDATION
        If g Is Nothing OrElse font Is Nothing OrElse brush Is Nothing Then Exit Sub
        Dim sf As New StringFormat() With {.Alignment = StringAlignment.Far, .LineAlignment = StringAlignment.Near}
        g.DrawString(If(text, ""), font, brush, New RectangleF(0, y, rightX, 1000), sf)
    End Sub

    Private Sub DrawCentered(g As Graphics, text As String, font As Font, brush As Brush, bounds As Rectangle, y As Integer)
        'VALIDATION
        If g Is Nothing OrElse font Is Nothing OrElse brush Is Nothing Then Exit Sub
        Dim sf As New StringFormat() With {.Alignment = StringAlignment.Center, .LineAlignment = StringAlignment.Near}
        g.DrawString(If(text, ""), font, brush, New RectangleF(bounds.Left, y, bounds.Width, 1000), sf)
    End Sub

    Private Sub DrawLabelValue(g As Graphics, label As String, value As String, x As Integer, y As Integer, maxWidth As Integer, fontLabel As Font, fontValue As Font)
        'VALIDATION
        If g Is Nothing OrElse fontLabel Is Nothing OrElse fontValue Is Nothing Then Exit Sub
        If maxWidth <= 0 Then Exit Sub

        Dim labelText As String = label & " : "
        g.DrawString(labelText, fontLabel, Brushes.Black, x, y)

        Dim labelW As Integer = CInt(Math.Ceiling(g.MeasureString(labelText, fontLabel).Width))
        Dim valueX As Integer = x + labelW
        Dim valueW As Integer = Math.Max(10, maxWidth - labelW)

        g.DrawString(If(value, ""), fontValue, Brushes.Black, New RectangleF(valueX, y, valueW, 1000))
    End Sub

    Private Sub DrawCell(g As Graphics, text As String, font As Font, rect As Rectangle, alignRight As Boolean, center As Boolean)
        'VALIDATION
        If g Is Nothing OrElse font Is Nothing Then Exit Sub
        If rect.Width <= 0 OrElse rect.Height <= 0 Then Exit Sub

        Dim sf As New StringFormat() With {.LineAlignment = StringAlignment.Center, .Trimming = StringTrimming.EllipsisCharacter}
        sf.Alignment = If(center, StringAlignment.Center, If(alignRight, StringAlignment.Far, StringAlignment.Near))

        Dim pad As Integer = 5
        Dim r As New Rectangle(rect.X + pad, rect.Y, rect.Width - (pad * 2), rect.Height)
        g.DrawString(If(text, ""), font, Brushes.Black, r, sf)
    End Sub

    Private Function SafeText(dgv As DataGridView, r As DataGridViewRow, colName As String) As String
        'VALIDATION
        If dgv Is Nothing OrElse r Is Nothing OrElse String.IsNullOrWhiteSpace(colName) Then Return ""
        If Not dgv.Columns.Contains(colName) Then Return ""
        Dim obj = r.Cells(colName).Value
        If obj Is Nothing OrElse obj Is DBNull.Value Then Return ""
        Return obj.ToString()
    End Function

    Private Function SafeDecimal(dgv As DataGridView, r As DataGridViewRow, colName As String) As Decimal
        'VALIDATION
        If dgv Is Nothing OrElse r Is Nothing OrElse String.IsNullOrWhiteSpace(colName) Then Return 0D
        If Not dgv.Columns.Contains(colName) Then Return 0D
        Dim obj = r.Cells(colName).Value
        If obj Is Nothing OrElse obj Is DBNull.Value Then Return 0D

        Dim d As Decimal
        If Decimal.TryParse(obj.ToString(), NumberStyles.Any, CultureInfo.CurrentCulture, d) Then Return d
        If Decimal.TryParse(obj.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, d) Then Return d
        Return 0D
    End Function

    Private Function FormatMoney(v As Decimal) As String
        'VALIDATION
        'For Ledger Print Page: show blank instead of 0.00
        If Math.Round(v, 2, MidpointRounding.AwayFromZero) = 0D Then Return ""

        Return v.ToString("N2")
    End Function

    Private Function FormatMoneyAllowZero(v As Decimal) As String
        'VALIDATION
        'For Ledger Print Page: show blank instead of 0.00
        Return FormatMoney(v)
    End Function

    Private Function SafeDateText(dgv As DataGridView, r As DataGridViewRow, ParamArray colNames() As String) As String
        'VALIDATION
        If dgv Is Nothing OrElse r Is Nothing Then Return ""
        If colNames Is Nothing OrElse colNames.Length = 0 Then Return ""

        For Each colName As String In colNames
            If String.IsNullOrWhiteSpace(colName) Then Continue For
            If Not dgv.Columns.Contains(colName) Then Continue For

            Dim obj = r.Cells(colName).Value
            If obj Is Nothing OrElse obj Is DBNull.Value Then Continue For

            'If already DateTime
            If TypeOf obj Is DateTime Then
                Return DirectCast(obj, DateTime).ToString("dd/MM/yyyy")
            End If

            'Try parse from string
            Dim s As String = obj.ToString().Trim()
            If s = "" Then Continue For

            Dim dt As DateTime
            If DateTime.TryParse(s, dt) Then
                Return dt.ToString("dd/MM/yyyy")
            End If

            'Fallback: show raw
            Return s
        Next

        Return ""
    End Function
    Private Function GetCellValueByNameOrHeader(dgv As DataGridView, r As DataGridViewRow, key As String) As Object
        'VALIDATION
        If dgv Is Nothing OrElse r Is Nothing Then Return Nothing
        If String.IsNullOrWhiteSpace(key) Then Return Nothing

        'Try by column Name
        If dgv.Columns.Contains(key) Then
            Return r.Cells(key).Value
        End If

        'Try by HeaderText
        For Each c As DataGridViewColumn In dgv.Columns
            If c Is Nothing Then Continue For
            If String.Equals(c.HeaderText, key, StringComparison.OrdinalIgnoreCase) Then
                Return r.Cells(c.Index).Value
            End If
        Next

        Return Nothing
    End Function

    Private Function GetRowDecimalByNameOrHeader(r As DataGridViewRow, ParamArray keys() As String) As Decimal
        'VALIDATION
        If dgvDisbursement Is Nothing OrElse r Is Nothing Then Return 0D
        If keys Is Nothing OrElse keys.Length = 0 Then Return 0D

        For Each k In keys
            If String.IsNullOrWhiteSpace(k) Then Continue For

            Dim obj = GetCellValueByNameOrHeader(dgvDisbursement, r, k)
            If obj Is Nothing OrElse obj Is DBNull.Value Then Continue For

            Dim s As String = obj.ToString().Trim().Replace(",", "").Replace("₱", "")
            Dim d As Decimal
            If Decimal.TryParse(s, NumberStyles.Any, CultureInfo.CurrentCulture, d) Then Return d
            If Decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, d) Then Return d
        Next

        Return 0D
    End Function

    Private Function SafeDateTextByNameOrHeader(dgv As DataGridView, r As DataGridViewRow, ParamArray keys() As String) As String
        'VALIDATION
        If dgv Is Nothing OrElse r Is Nothing Then Return ""
        If keys Is Nothing OrElse keys.Length = 0 Then Return ""

        For Each k As String In keys
            If String.IsNullOrWhiteSpace(k) Then Continue For

            Dim obj As Object = GetCellValueByNameOrHeader(dgv, r, k)
            If obj Is Nothing OrElse obj Is DBNull.Value Then Continue For

            If TypeOf obj Is DateTime Then
                Return DirectCast(obj, DateTime).ToString("MM/dd/yyyy")
            End If

            Dim s As String = obj.ToString().Trim()
            If s = "" Then Continue For

            Dim dt As DateTime
            If DateTime.TryParse(s, dt) Then
                Return dt.ToString("MM/dd/yyyy")
            End If

            Return s
        Next

        Return ""
    End Function

    Private Function ExtractComplainantFromCaseTitle(lblText As String) As String
        'VALIDATION
        If String.IsNullOrWhiteSpace(lblText) Then Return ""

        Dim s As String = lblText.Trim()

        'Remove "Case Title :" prefix if present
        Dim idxColon As Integer = s.IndexOf(":", StringComparison.OrdinalIgnoreCase)
        If idxColon >= 0 Then
            s = s.Substring(idxColon + 1).Trim()
        End If

        'Cut at " vs " or "vs." or "vs" (case-insensitive)
        Dim cut As Integer = IndexOfAnyWord(s, New String() {" vs ", " vs.", " vs", "vs ", "vs.", "vs"})
        If cut >= 0 Then
            s = s.Substring(0, cut).Trim()
        End If

        'Cut at "et.al" / "et al" / "et. al." etc.
        Dim cutEt As Integer = IndexOfAnyWord(s, New String() {"et.al", "et al", "et. al", "et. al."})
        If cutEt >= 0 Then
            s = s.Substring(0, cutEt).Trim()
        End If

        'Clean extra commas/spaces
        s = s.Trim().Trim(","c).Trim()

        Return s
    End Function

    Private Function IndexOfAnyWord(text As String, needles As String()) As Integer
        'VALIDATION
        If String.IsNullOrWhiteSpace(text) Then Return -1
        If needles Is Nothing OrElse needles.Length = 0 Then Return -1

        Dim best As Integer = -1
        For Each n In needles
            If String.IsNullOrWhiteSpace(n) Then Continue For
            Dim i As Integer = text.IndexOf(n, StringComparison.OrdinalIgnoreCase)
            If i >= 0 Then
                If best = -1 OrElse i < best Then best = i
            End If
        Next
        Return best
    End Function
End Class

Public Class AddSlRecordDialog
    Inherits Form

    Private ReadOnly _connStr As String
    Private ReadOnly _createdBy As Integer

    'UI
    Private ReadOnly tbDocket As New TextBox()
    Private ReadOnly btnSearch As New Button()
    Private ReadOnly btnCreate As New Button()
    Private ReadOnly btnCancel As New Button()

    Private ReadOnly lblCaseTitle As New Label()
    Private ReadOnly lblEmpFlag As New Label()
    Private ReadOnly lblFiledDate As New Label()
    Private ReadOnly lblArbiter As New Label()

    Public Event RecordCreated As EventHandler

    'Data found
    Private _caseId As Integer = 0
    Private _docketId As Integer = 0
    Private _docketNumber As String = ""

    '✅ Store created series safely (no reflection)
    Private _createdSeries As String = ""
    Public ReadOnly Property CreatedSeries As String
        Get
            Return _createdSeries
        End Get
    End Property

    Public Sub New(connStr As String, createdByPointer As Integer)
        'VALIDATION
        If String.IsNullOrWhiteSpace(connStr) Then Throw New ArgumentException("connStr is required.")
        If createdByPointer <= 0 Then Throw New ArgumentException("createdByPointer must be > 0.")

        _connStr = connStr
        _createdBy = createdByPointer

        BuildUi()
    End Sub

    Private Sub BuildUi()
        'VALIDATION
        Me.Text = "Add SL Record"
        Me.FormBorderStyle = FormBorderStyle.FixedDialog
        Me.StartPosition = FormStartPosition.CenterParent
        Me.MaximizeBox = False
        Me.MinimizeBox = False
        Me.Width = 560
        Me.Height = 300

        Dim lblPrompt As New Label() With {.Text = "Docket Number:", .AutoSize = True, .Left = 16, .Top = 18}

        tbDocket.Left = 120
        tbDocket.Top = 14
        tbDocket.Width = 260
        tbDocket.CharacterCasing = CharacterCasing.Upper

        btnSearch.Text = "Search"
        btnSearch.Left = 390
        btnSearch.Top = 12
        btnSearch.Width = 130
        AddHandler btnSearch.Click, AddressOf BtnSearch_Click

        'Details box
        Dim gb As New GroupBox() With {.Text = "Case Details", .Left = 16, .Top = 50, .Width = 504, .Height = 140}

        lblCaseTitle.AutoSize = True : lblCaseTitle.Left = 12 : lblCaseTitle.Top = 25 : lblCaseTitle.Text = "Case Title: -"
        lblEmpFlag.AutoSize = True : lblEmpFlag.Left = 12 : lblEmpFlag.Top = 50 : lblEmpFlag.Text = "Employment Type Flag: -"
        lblFiledDate.AutoSize = True : lblFiledDate.Left = 12 : lblFiledDate.Top = 75 : lblFiledDate.Text = "Filed Date: -"
        lblArbiter.AutoSize = True : lblArbiter.Left = 12 : lblArbiter.Top = 100 : lblArbiter.Text = "Labor Arbiter: -"

        gb.Controls.Add(lblCaseTitle)
        gb.Controls.Add(lblEmpFlag)
        gb.Controls.Add(lblFiledDate)
        gb.Controls.Add(lblArbiter)

        btnCreate.Text = "Create"
        btnCreate.Left = 270
        btnCreate.Top = 205
        btnCreate.Width = 120
        btnCreate.Enabled = False
        AddHandler btnCreate.Click, AddressOf BtnCreate_Click

        btnCancel.Text = "Cancel"
        btnCancel.Left = 400
        btnCancel.Top = 205
        btnCancel.Width = 120
        btnCancel.DialogResult = DialogResult.Cancel

        Me.Controls.Add(lblPrompt)
        Me.Controls.Add(tbDocket)
        Me.Controls.Add(btnSearch)
        Me.Controls.Add(gb)
        Me.Controls.Add(btnCreate)
        Me.Controls.Add(btnCancel)

        Me.AcceptButton = btnSearch
        Me.CancelButton = btnCancel
    End Sub

    Private Sub BtnSearch_Click(sender As Object, e As EventArgs)
        'VALIDATION
        Dim docket As String = If(tbDocket.Text, "").Trim()
        If String.IsNullOrWhiteSpace(docket) Then
            MessageBox.Show("Please enter a docket number.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Try
            Using conn As New MySqlConnection(_connStr)
                conn.Open()

                Dim sql As String =
"SELECT
    c.case_id,
    COALESCE(c.docket_id, 0) AS docket_id,
    c.docket_number,
    c.case_title,
    c.employment_type_flag,
    c.filed_date,
    CONCAT(u.lname, ' ', u.fname) AS Labor_Arbiter
FROM ects.cases c
JOIN ects_core.users u ON u.user_id = c.process_by
WHERE c.docket_number = @docket
LIMIT 1;"

                Using cmd As New MySqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@docket", docket)

                    '✅ PASTE YOUR BLOCK HERE (REPLACES your old ExecuteReader code)
                    Dim found As Boolean = False
                    Dim tmpCaseId As Integer = 0
                    Dim tmpDocketId As Integer = 0
                    Dim tmpDocketNo As String = ""
                    Dim tmpCaseTitle As String = ""
                    Dim tmpEmpFlag As String = ""
                    Dim tmpFiledText As String = "-"
                    Dim tmpArbiter As String = ""

                    Using rd = cmd.ExecuteReader()
                        If rd.Read() Then
                            found = True

                            tmpCaseId = Convert.ToInt32(rd("case_id"))
                            tmpDocketId = Convert.ToInt32(rd("docket_id"))
                            tmpDocketNo = Convert.ToString(rd("docket_number"))
                            tmpCaseTitle = Convert.ToString(rd("case_title"))
                            tmpEmpFlag = Convert.ToString(rd("employment_type_flag"))

                            If rd("filed_date") IsNot DBNull.Value Then
                                Dim dt As DateTime
                                If DateTime.TryParse(rd("filed_date").ToString(), dt) Then
                                    tmpFiledText = dt.ToString("yyyy-MM-dd")
                                Else
                                    tmpFiledText = rd("filed_date").ToString()
                                End If
                            End If

                            tmpArbiter = Convert.ToString(rd("Labor_Arbiter"))
                        End If
                    End Using

                    If Not found Then
                        MessageBox.Show("No matching case found for that docket number.", "Not Found",
                                    MessageBoxButtons.OK, MessageBoxIcon.Information)
                        ClearSearchUI()
                        Exit Sub
                    End If

                    '✅ Now safe to query again (reader is closed)
                    If DocketAlreadyExistsInSlRecords(conn, Nothing, tmpDocketNo) Then
                        MessageBox.Show("This docket number already has an existing SL record.", "Existing Record",
                                    MessageBoxButtons.OK, MessageBoxIcon.Information)
                        ClearSearchUI()
                        Exit Sub
                    End If

                    '✅ Assign to fields + show details
                    _caseId = tmpCaseId
                    _docketId = tmpDocketId
                    _docketNumber = tmpDocketNo

                    lblCaseTitle.Text = "Case Title: " & tmpCaseTitle
                    lblEmpFlag.Text = "Employment Type Flag: " & tmpEmpFlag
                    lblFiledDate.Text = "Filed Date: " & tmpFiledText
                    lblArbiter.Text = "Labor Arbiter: " & tmpArbiter

                    btnCreate.Enabled = (_caseId > 0)
                End Using
            End Using

        Catch ex As Exception
            MessageBox.Show("Search error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub BtnCreate_Click(sender As Object, e As EventArgs)
        'VALIDATION
        If _caseId <= 0 Then
            MessageBox.Show("Please search and select a valid case first.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        If _createdBy <= 0 Then
            MessageBox.Show("Invalid created_by pointer.", "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        Dim ms_connection2 As String = _connStr

        Try
            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()

                Using tx = conn.BeginTransaction()
                    '1) Insert record (series will be set after we get pointer)
                    Dim insertSql As String =
"INSERT INTO test_main_nlrc_db.new_sl_records
    (series, docket_number, case_id, docket_id, created_by, created_at)
VALUES
    ('', @docket_number, @case_id, @docket_id, @created_by, CURRENT_TIMESTAMP);"

                    Dim newPointer As Long

                    Using cmd As New MySqlCommand(insertSql, conn, tx)
                        cmd.Parameters.AddWithValue("@docket_number", If(_docketNumber, ""))
                        cmd.Parameters.AddWithValue("@case_id", _caseId)
                        cmd.Parameters.AddWithValue("@docket_id", _docketId)
                        cmd.Parameters.AddWithValue("@created_by", _createdBy)

                        cmd.ExecuteNonQuery()
                        newPointer = cmd.LastInsertedId
                    End Using

                    If newPointer <= 0 Then
                        tx.Rollback()
                        MessageBox.Show("Insert failed (no pointer returned).", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                        Exit Sub
                    End If

                    '2) Update series = S + 5 digits
                    Dim series As String = "S" & newPointer.ToString("00000")

                    Dim updateSql As String =
"UPDATE test_main_nlrc_db.new_sl_records
 SET series = @series
WHERE pointer = @pointer;"

                    Using cmd2 As New MySqlCommand(updateSql, conn, tx)
                        cmd2.Parameters.AddWithValue("@series", series)
                        cmd2.Parameters.AddWithValue("@pointer", newPointer)
                        cmd2.ExecuteNonQuery()
                    End Using

                    tx.Commit()

                    '✅ Save series for caller (NO reflection)
                    _createdSeries = series
                    RaiseEvent RecordCreated(Me, EventArgs.Empty)
                    Me.DialogResult = DialogResult.OK
                    Me.Close()
                End Using
            End Using

        Catch ex As MySqlException
            MessageBox.Show("Database error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Catch ex As Exception
            MessageBox.Show("Create error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
    Private Function DocketAlreadyExistsInSlRecords(conn As MySqlConnection, tx As MySqlTransaction, docket As String) As Boolean
        'VALIDATION
        If conn Is Nothing Then Return False
        If String.IsNullOrWhiteSpace(docket) Then Return False

        Dim sql As String =
"SELECT 1
   FROM test_main_nlrc_db.new_sl_records
  WHERE docket_number = @docket
  LIMIT 1;"

        Using cmd As New MySqlCommand(sql, conn)
            If tx IsNot Nothing Then cmd.Transaction = tx
            cmd.Parameters.AddWithValue("@docket", docket.Trim())

            Dim obj = cmd.ExecuteScalar()
            Return (obj IsNot Nothing)
        End Using
    End Function

    Private Sub ClearSearchUI()
        'VALIDATION
        If tbDocket Is Nothing Then Exit Sub
        If btnCreate Is Nothing Then Exit Sub
        If lblCaseTitle Is Nothing Then Exit Sub
        If lblEmpFlag Is Nothing Then Exit Sub
        If lblFiledDate Is Nothing Then Exit Sub
        If lblArbiter Is Nothing Then Exit Sub

        tbDocket.Clear()
        btnCreate.Enabled = False

        lblCaseTitle.Text = "Case Title: -"
        lblEmpFlag.Text = "Employment Type Flag: -"
        lblFiledDate.Text = "Filed Date: -"
        lblArbiter.Text = "Labor Arbiter: -"

        _caseId = 0
        _docketId = 0
        _docketNumber = ""
    End Sub

    Private ReadOnly _dgvExisting As DataGridView
    Public Sub New(connStr As String, createdByPointer As Integer, dgvExisting As DataGridView)
        _connStr = connStr
        _createdBy = createdByPointer
        _dgvExisting = dgvExisting
        BuildUi()
    End Sub


End Class

