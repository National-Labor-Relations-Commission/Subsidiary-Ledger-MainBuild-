Imports System.Data
Imports System.Drawing.Drawing2D
Imports System.Globalization
Imports System.IO
Imports System.Windows.Forms
Imports Myqslconnector
Imports MySql.Data.MySqlClient
Public Class Home

    Public ms_connection2 As String
    Private awardsTable As DataTable
    Private _recordsView As DataView
    Private _recordsBS As New BindingSource()
    Private _currentDocket As String = ""
    Private _currentTxnPtr As Integer = 0

    Private Const PAGE_SIZE As Integer = 30

    Private _recordsPage As Integer = 1
    Private _recordsTotalPages As Integer = 1

    Private _usersPage As Integer = 1
    Private _usersTotalPages As Integer = 1

    Private Const BSP_URL As String = "https://www.bsp.gov.ph/statistics/external/day99_data.aspx"

    Private Sub OpenBspLink()
        Try
            Process.Start(New ProcessStartInfo(BSP_URL) With {.UseShellExecute = True})
        Catch ex As Exception
            MessageBox.Show("Unable to open link: " & ex.Message, "Open Link",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
    Private Sub lblBSPConversionLink1_Click(sender As Object, e As EventArgs) Handles lblBSPConversionLink1.Click
        OpenBspLink()
    End Sub

    Private Sub lblBSPConversionLink2_Click(sender As Object, e As EventArgs) Handles lblBSPConversionLink2.Click
        OpenBspLink()
    End Sub

    Private Sub lblBSPConversionLink3_Click(sender As Object, e As EventArgs) Handles lblBSPConversionLink3.Click
        OpenBspLink()
    End Sub
    Private Sub SetCurrentDocket(docket As String)
        _currentDocket = docket.Trim()

        ' reflect it on all tabs that show it
        If lblCaseNo1 IsNot Nothing Then lblCaseNo1.Text = _currentDocket      ' tpTransaction
        'If lblCaseNoAdd IsNot Nothing Then lblCaseNoAdd.Text = _currentDocket  ' tpAddTransaction (create label if you want)
        'If lblCaseNoUpd IsNot Nothing Then lblCaseNoUpd.Text = _currentDocket  ' tpUpdateTransaction
    End Sub

    Private Sub EnableTransparentPagesOverImage()
        For Each tp As TabPage In TabControl1.TabPages
            AddHandler tp.Paint, AddressOf TabPage_PaintFromParentImage
            tp.BackColor = Color.Transparent
        Next

        AddHandler TabControl1.ControlAdded, AddressOf TabControl1_ControlAdded
        SetDoubleBuffered(TabControl1, True)
        AddHandler Me.Resize, Sub() InvalidateAllPages()
    End Sub

    Private Sub TabControl1_ControlAdded(sender As Object, e As ControlEventArgs)
        Dim tp = TryCast(e.Control, TabPage)
        If tp IsNot Nothing Then
            AddHandler tp.Paint, AddressOf TabPage_PaintFromParentImage
            tp.BackColor = Color.Transparent
        End If
    End Sub

    Private Sub InvalidateAllPages()
        For Each tp As TabPage In TabControl1.TabPages
            tp.Invalidate()
        Next
    End Sub

    Private Sub TabPage_PaintFromParentImage(sender As Object, e As PaintEventArgs)
        Dim tp = DirectCast(sender, TabPage)
        Dim host As Control = GetBackgroundHost(tp)
        If host Is Nothing OrElse host.BackgroundImage Is Nothing Then Return

        Dim img = host.BackgroundImage
        Dim r = tp.ClientRectangle

        ' offset of TabPage relative to the host with the image
        Dim tpOnScreen = tp.PointToScreen(Point.Empty)
        Dim hostOnScreen = host.PointToScreen(Point.Empty)
        Dim dx As Integer = tpOnScreen.X - hostOnScreen.X
        Dim dy As Integer = tpOnScreen.Y - hostOnScreen.Y

        Select Case host.BackgroundImageLayout
            Case ImageLayout.Tile
                Using tb As New TextureBrush(img, WrapMode.Tile)
                    tb.TranslateTransform(-dx, -dy)
                    e.Graphics.FillRectangle(tb, r)
                End Using

            Case ImageLayout.Center
                Dim x = (host.ClientSize.Width - img.Width) \ 2
                Dim y = (host.ClientSize.Height - img.Height) \ 2
                e.Graphics.DrawImage(img, x - dx, y - dy, img.Width, img.Height)

            Case ImageLayout.Stretch
                e.Graphics.DrawImage(img, -dx, -dy, host.ClientSize.Width, host.ClientSize.Height)

            Case ImageLayout.Zoom
                Dim sx As Single = host.ClientSize.Width / CSng(img.Width)
                Dim sy As Single = host.ClientSize.Height / CSng(img.Height)
                Dim scale As Single = Math.Min(sx, sy)
                Dim w As Integer = CInt(img.Width * scale)
                Dim h As Integer = CInt(img.Height * scale)
                Dim x As Integer = (host.ClientSize.Width - w) \ 2
                Dim y As Integer = (host.ClientSize.Height - h) \ 2
                e.Graphics.DrawImage(img, x - dx, y - dy, w, h)

            Case Else ' ImageLayout.None
                e.Graphics.DrawImage(img, -dx, -dy, img.Width, img.Height)
        End Select
    End Sub

    Private Function GetBackgroundHost(c As Control) As Control
        Dim cur As Control = c
        While cur IsNot Nothing
            If cur.BackgroundImage IsNot Nothing Then Return cur
            cur = cur.Parent
        End While
        Return Nothing
    End Function

    Private Sub Home_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Me.ControlBox = False

        Dim ms_server = My.Settings.Server
        Dim ms_database = My.Settings.Database
        Dim ms_username = My.Settings.Username
        Dim ms_password = My.Settings.Password

        tbUsername1.Text = AppSession.Username
        lblWelcome.Text = AppSession.Username
        Dim ptr As Integer = AppSession.Pointer
        Dim uaModule As String = AppSession.UAModule
        ms_connection2 = "Data Source='" & ms_server & "';Initial Catalog='" & ms_database & "';User ID=" & ms_username & ";Password=" & ms_password & ";Convert Zero Datetime=True;default command timeout=6000"
        _currentDocket = lblCaseNo1.Text.Trim()

        Dim names = GetCollectionNames()
        LoadCollectionTypesUnbound(names)
        Dim names1 = GetTransactionNames()
        LoadTransactionNamesUnbound(names1)
        LoadCurrenciesUnbound({"PHP", "USD"})
        tbOthers.Visible = False
        btnOOP.Visible = False
        UpdateOthersVisibility() ' in case a default is already selected
        LoadAwardsIntoGrid()
        EnableTransparentPagesOverImage()
        LoadReferenceNumberUnbound(GetReferenceNo())
        LoadTransactionTypeUnbound({"-- Select Transaction Type --", "Collection", "Disbursement"})
        LoadUsersIntoGrid()

        ' Keep preview == paper and use only these margins
        _printDoc.DefaultPageSettings.Margins = New Printing.Margins(10, 40, 10, 60)
        '                left=10  right=40 top=10 bottom=60  (hundredths of an inch)
        _printDoc.OriginAtMargins = True
        _preview.UseAntiAlias = True
        ConfigurePageForLetter()

    End Sub

    ' 1) Fetch collection names from DB into a List(Of String)
    Private Function GetCollectionNames() As List(Of String)
        Dim list As New List(Of String)()

        Const sql As String = "
        SELECT pointer, transaction_name FROM main_nlrc_db.sl_transaction_type WHERE transaction_type = 'AW';"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                conn.Open()
                Using r = cmd.ExecuteReader()
                    While r.Read()
                        Dim name As String = Convert.ToString(r("transaction_name")).Trim()
                        If name <> "" Then list.Add(name)
                    End While
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading collection types: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

        Return list
    End Function

    ' 1) Fetch collection names from DB into a List(Of String)
    Private Function GetTransactionNames() As List(Of String)
        Dim list As New List(Of String)()

        Const sql As String = "
        SELECT * FROM main_nlrc_db.sl_transaction_type WHERE transaction_type in('ALL','AW');"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                conn.Open()
                Using r = cmd.ExecuteReader()
                    While r.Read()
                        Dim name As String = Convert.ToString(r("transaction_name")).Trim()
                        If name <> "" Then list.Add(name)
                    End While
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Error loading transaction names: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

        Return list
    End Function

    ' 1) Fetch collection names from DB into a List(Of String)
    Private Function GetReferenceNo() As List(Of String)
        Dim results As New List(Of String)()
        If String.IsNullOrWhiteSpace(_currentDocket) Then Return results

        Const sql As String = "
        SELECT rc.reference_no
        FROM main_nlrc_db.sl_receipt rc
        INNER JOIN main_nlrc_db.sl_records r ON r.pointer = rc.sl_records_pointer
        WHERE r.docket_number = @d
          AND rc.reference_no IS NOT NULL AND rc.reference_no <> ''
        ORDER BY rc.reference_no;"

        Using conn As New MySql.Data.MySqlClient.MySqlConnection(ms_connection2),
          cmd As New MySql.Data.MySqlClient.MySqlCommand(sql, conn)
            cmd.Parameters.Add("@d", MySql.Data.MySqlClient.MySqlDbType.VarChar, 100).Value = _currentDocket
            conn.Open()
            Using r = cmd.ExecuteReader()
                While r.Read()
                    results.Add(r.GetValue(0).ToString().Trim())
                End While
            End Using
        End Using
        Return results
    End Function

    Private Sub RefreshReferenceCombosForCurrentDocket()
        Dim refs = GetReferenceNo()
        LoadReferenceNumberUnbound(refs)
    End Sub

    ' 2) Unbound loader (mirrors LoadCurrenciesUnbound pattern)
    Private Sub LoadCollectionTypesUnbound(collections As IEnumerable(Of String))
        cmbCollectionType.BeginUpdate()

        cmbCollectionType.Items.Clear()
        cmbCollectionType.DropDownStyle = ComboBoxStyle.DropDownList
        cmbCollectionType.DrawMode = DrawMode.OwnerDrawFixed

        ' placeholder at index 0
        cmbCollectionType.Items.Add("-- Select Collection Type --")


        For Each c In collections
            If Not String.IsNullOrWhiteSpace(c) Then
                cmbCollectionType.Items.Add(c.Trim())
            End If
        Next

        cmbCollectionType.SelectedIndex = 0
        cmbCollectionType.EndUpdate()
    End Sub
    Private Sub LoadTransactionNamesUnbound(transactions As IEnumerable(Of String))
        cmbTransactionName.BeginUpdate()
        cmbTransactionName1.BeginUpdate()


        cmbTransactionName.Items.Clear()
        cmbTransactionName.DropDownStyle = ComboBoxStyle.DropDownList
        cmbTransactionName.DrawMode = DrawMode.OwnerDrawFixed

        cmbTransactionName1.Items.Clear()
        cmbTransactionName1.DropDownStyle = ComboBoxStyle.DropDownList
        cmbTransactionName1.DrawMode = DrawMode.OwnerDrawFixed

        ' placeholder at index 0
        cmbTransactionName.Items.Add("-- Select Transaction Name --")
        cmbTransactionName1.Items.Add("-- Select Transaction Name --")


        For Each c In transactions
            If Not String.IsNullOrWhiteSpace(c) Then
                cmbTransactionName.Items.Add(c.Trim())
                cmbTransactionName1.Items.Add(c.Trim())
            End If
        Next
        cmbTransactionName.SelectedIndex = 0
        cmbTransactionName.EndUpdate()

        cmbTransactionName1.SelectedIndex = 0
        cmbTransactionName1.EndUpdate()
    End Sub

    ' 3) Helper to check placeholder
    Private Function IsCollectionPlaceholder(index As Integer) As Boolean
        Return index = 0
    End Function

    ' 4) Center text + gray placeholder (owner-draw)
    Private Sub cmbCollectionType_DrawItem(sender As Object, e As DrawItemEventArgs) _
    Handles cmbCollectionType.DrawItem

        e.DrawBackground()

        Dim txt As String = If(e.Index >= 0,
                           cmbCollectionType.GetItemText(cmbCollectionType.Items(e.Index)),
                           cmbCollectionType.Text)

        Dim isSelected = (e.State And DrawItemState.Selected) = DrawItemState.Selected
        Dim fore As Color =
        If(e.Index >= 0 AndAlso IsCollectionPlaceholder(e.Index),
           SystemColors.GrayText,
           If(isSelected, SystemColors.HighlightText, e.ForeColor))

        TextRenderer.DrawText(
        e.Graphics,
        txt,
        e.Font,
        e.Bounds,
        fore,
        TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.SingleLine
    )

        e.DrawFocusRectangle()
    End Sub
    Private Sub LoadTransactionTypeUnbound(transactions As IEnumerable(Of String))
        cmbTransactionType.BeginUpdate()
        cmbTransactionType1.BeginUpdate()


        cmbTransactionType.Items.Clear()
        cmbTransactionType.DropDownStyle = ComboBoxStyle.DropDownList
        cmbTransactionType.DrawMode = DrawMode.OwnerDrawFixed

        cmbTransactionType1.Items.Clear()
        cmbTransactionType1.DropDownStyle = ComboBoxStyle.DropDownList
        cmbTransactionType1.DrawMode = DrawMode.OwnerDrawFixed

        For Each c In transactions
            If Not String.IsNullOrWhiteSpace(c) Then
                cmbTransactionType.Items.Add(c.Trim())
                cmbTransactionType1.Items.Add(c.Trim())
            End If
        Next
        cmbTransactionType.SelectedIndex = 0
        cmbTransactionType.EndUpdate()

        cmbTransactionType1.SelectedIndex = 0
        cmbTransactionType1.EndUpdate()
    End Sub
    Private Sub cmbTransactionType_DrawItem(sender As Object, e As DrawItemEventArgs) _
    Handles cmbTransactionType.DrawItem, cmbTransactionType1.DrawItem

        e.DrawBackground()

        Dim txt As String = If(e.Index >= 0,
                           cmbTransactionType.GetItemText(cmbTransactionType.Items(e.Index)),
                           cmbTransactionType.Text)
        Dim txt1 As String = If(e.Index >= 0,
                           cmbTransactionType1.GetItemText(cmbTransactionType1.Items(e.Index)),
                           cmbTransactionType1.Text)

        Dim isSelected = (e.State And DrawItemState.Selected) = DrawItemState.Selected
        Dim fore As Color =
        If(e.Index >= 0 AndAlso IsPlaceholderIndex(e.Index),
           SystemColors.GrayText,
           If(isSelected, SystemColors.HighlightText, e.ForeColor))

        TextRenderer.DrawText(
        e.Graphics,
        txt,
        e.Font,
        e.Bounds,
        fore,
        TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.SingleLine
    )
        TextRenderer.DrawText(
        e.Graphics,
        txt1,
        e.Font,
        e.Bounds,
        fore,
        TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.SingleLine
    )

        e.DrawFocusRectangle()
    End Sub

    ' ----- (Optional) prevent acting on the placeholder selection -----
    Private Sub cmbTransactionType_SelectionChangeCommitted(sender As Object, e As EventArgs) _
    Handles cmbTransactionType.SelectionChangeCommitted
        If IsPlaceholderIndex(cmbTransactionType.SelectedIndex) Then Exit Sub
        ' TODO: your logic when a real reference is chosen (if any)
    End Sub

    Private Sub cmbTransactionType1_SelectionChangeCommitted(sender As Object, e As EventArgs) _
    Handles cmbTransactionType1.SelectionChangeCommitted
        If IsPlaceholderIndex(cmbTransactionType1.SelectedIndex) Then Exit Sub
        ' TODO: your logic when a real reference is chosen (if any)
    End Sub

    Private Sub cmbTransactionName_DrawItem(sender As Object, e As DrawItemEventArgs) _
    Handles cmbTransactionName.DrawItem, cmbTransactionName1.DrawItem

        e.DrawBackground()

        Dim txt As String = If(e.Index >= 0,
                           cmbTransactionName.GetItemText(cmbTransactionName.Items(e.Index)),
                           cmbTransactionName.Text)

        Dim txt1 As String = If(e.Index >= 0,
                           cmbTransactionName1.GetItemText(cmbTransactionName1.Items(e.Index)),
                           cmbTransactionName1.Text)

        Dim isSelected = (e.State And DrawItemState.Selected) = DrawItemState.Selected
        Dim fore As Color =
        If(e.Index >= 0 AndAlso IsCollectionPlaceholder(e.Index),
           SystemColors.GrayText,
           If(isSelected, SystemColors.HighlightText, e.ForeColor))

        TextRenderer.DrawText(
        e.Graphics,
        txt,
        e.Font,
        e.Bounds,
        fore,
        TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.SingleLine
    )
        TextRenderer.DrawText(
        e.Graphics,
        txt1,
        e.Font,
        e.Bounds,
        fore,
        TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.SingleLine
    )

        e.DrawFocusRectangle()
    End Sub

    Private Sub LoadReferenceNumberUnbound(referenceNos As IEnumerable(Of String))
        cmbReferenceNo.BeginUpdate()
        cmbReferenceNo1.BeginUpdate()


        ' Clear + basic setup
        For Each cmb In New ComboBox() {cmbReferenceNo, cmbReferenceNo1}
            cmb.Items.Clear()
            cmb.DropDownStyle = ComboBoxStyle.DropDownList
            cmb.DrawMode = DrawMode.Normal   ' use OwnerDraw only if you have DrawItem handler
            cmb.Items.Add("-- Select Reference Number --")
        Next

        ' Add items
        For Each c In referenceNos
            If Not String.IsNullOrWhiteSpace(c) Then
                Dim v = c.Trim()
                cmbReferenceNo.Items.Add(v)
                cmbReferenceNo1.Items.Add(v)

            End If
        Next

        ' Default to placeholder
        cmbReferenceNo.SelectedIndex = 0 : cmbReferenceNo.EndUpdate()
        cmbReferenceNo1.SelectedIndex = 0 : cmbReferenceNo1.EndUpdate()
    End Sub

    Private Sub ComboReference_DrawItem(sender As Object, e As DrawItemEventArgs) _
    Handles cmbReferenceNo.DrawItem, cmbReferenceNo1.DrawItem
        e.DrawBackground()
        If e.Index < 0 Then Return
        Dim combo = DirectCast(sender, ComboBox)
        Dim txt = combo.GetItemText(combo.Items(e.Index))
        Dim isSelected = (e.State And DrawItemState.Selected) = DrawItemState.Selected
        Dim isPlaceholder = (e.Index = 0)
        Dim fore As Color = If(isPlaceholder, SystemColors.GrayText,
                           If(isSelected, SystemColors.HighlightText, combo.ForeColor))
        TextRenderer.DrawText(e.Graphics, txt, combo.Font, e.Bounds, fore,
                          TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.SingleLine)
        e.DrawFocusRectangle()
    End Sub

    Private Sub cmbReferenceNo_SelectionChangeCommitted(sender As Object, e As EventArgs) _
    Handles cmbReferenceNo.SelectionChangeCommitted

        If cmbReferenceNo.SelectedIndex <= 0 Then
            tbPayor.Text = ""
            Exit Sub
        End If

        Dim refNo As String = cmbReferenceNo.SelectedItem.ToString().Trim()
        tbPayor.Text = GetPayorByRefFromDb(refNo)
    End Sub

    Private Sub cmbReferenceNo1_SelectionChangeCommitted(sender As Object, e As EventArgs) _
    Handles cmbReferenceNo1.SelectionChangeCommitted

        If cmbReferenceNo1.SelectedIndex <= 0 Then
            tbPayor1.Text = ""
            Exit Sub
        End If

        Dim refNo As String = cmbReferenceNo1.SelectedItem.ToString().Trim()
        tbPayor1.Text = GetPayorByRefFromDb(refNo)
    End Sub
    Private Sub LoadCurrenciesUnbound(currencies As IEnumerable(Of String))
        cmbCurrencyType.BeginUpdate()
        cmbCurrencyType1.BeginUpdate()

        cmbCurrencyType.Items.Clear()
        cmbCurrencyType.DropDownStyle = ComboBoxStyle.DropDownList
        cmbCurrencyType.DrawMode = DrawMode.OwnerDrawFixed

        cmbCurrencyType1.Items.Clear()
        cmbCurrencyType1.DropDownStyle = ComboBoxStyle.DropDownList
        cmbCurrencyType1.DrawMode = DrawMode.OwnerDrawFixed

        cmbCurrencyType2.Items.Clear()
        cmbCurrencyType2.DropDownStyle = ComboBoxStyle.DropDownList
        cmbCurrencyType2.DrawMode = DrawMode.OwnerDrawFixed

        ' placeholder at index 0
        cmbCurrencyType.Items.Add("-- Select Currency Type --")
        cmbCurrencyType1.Items.Add("-- Select Currency Type --")
        cmbCurrencyType2.Items.Add("-- Select Currency Type --")

        ' add your unbound items (sorted optional)
        For Each c In currencies
            If Not String.IsNullOrWhiteSpace(c) Then
                cmbCurrencyType.Items.Add(c.Trim())
                cmbCurrencyType1.Items.Add(c.Trim())
                cmbCurrencyType2.Items.Add(c.Trim())
            End If
        Next

        cmbCurrencyType.SelectedIndex = 0
        cmbCurrencyType.EndUpdate()

        cmbCurrencyType1.SelectedIndex = 0
        cmbCurrencyType1.EndUpdate()

        cmbCurrencyType2.SelectedIndex = 0
        cmbCurrencyType2.EndUpdate()
    End Sub

    ' 2) Owner-draw: center text + gray placeholder
    Private Function IsPlaceholder(index As Integer) As Boolean
        Return index = 0
    End Function

    Private Function IsPlaceholderIndex(index As Integer) As Boolean
        Return index = 0
    End Function


    Private Sub cmbCurrencyType_DrawItem(sender As Object, e As DrawItemEventArgs) _
    Handles cmbCurrencyType.DrawItem, cmbCurrencyType1.DrawItem, cmbCurrencyType2.DrawItem

        e.DrawBackground()

        Dim txt As String = If(e.Index >= 0, cmbCurrencyType.GetItemText(cmbCurrencyType.Items(e.Index)),
                                         cmbCurrencyType.Text)
        Dim txt1 As String = If(e.Index >= 0, cmbCurrencyType1.GetItemText(cmbCurrencyType1.Items(e.Index)),
                                         cmbCurrencyType1.Text)
        Dim txt2 As String = If(e.Index >= 0, cmbCurrencyType2.GetItemText(cmbCurrencyType2.Items(e.Index)),
                                         cmbCurrencyType1.Text)

        Dim isSelected = (e.State And DrawItemState.Selected) = DrawItemState.Selected
        Dim fore As Color = If(e.Index >= 0 AndAlso IsPlaceholder(e.Index),
                           SystemColors.GrayText,
                           If(isSelected, SystemColors.HighlightText, e.ForeColor))

        TextRenderer.DrawText(
        e.Graphics,
        txt,
        e.Font,
        e.Bounds,
        fore,
        TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.SingleLine
    )
        TextRenderer.DrawText(
        e.Graphics,
        txt1,
        e.Font,
        e.Bounds,
        fore,
        TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.SingleLine
    )
        TextRenderer.DrawText(
        e.Graphics,
        txt2,
        e.Font,
        e.Bounds,
        fore,
        TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter Or TextFormatFlags.SingleLine
    )
        e.DrawFocusRectangle()
    End Sub

    ' 3) Set conversion rate to 1 only when a real currency is chosen
    Private Sub cmbCurrencyType_SelectionChangeCommitted(sender As Object, e As EventArgs) _
    Handles cmbCurrencyType.SelectionChangeCommitted
        If IsPlaceholder(cmbCurrencyType.SelectedIndex) Then Exit Sub
        tbConversionRate.Text = "1"
    End Sub
    Private Sub cmbCurrencyType1_SelectionChangeCommitted(sender As Object, e As EventArgs) _
    Handles cmbCurrencyType1.SelectionChangeCommitted
        If IsPlaceholder(cmbCurrencyType1.SelectedIndex) Then Exit Sub
        tbConversionRate1.Text = "1"
    End Sub

    Private Sub UpdateOthersVisibility()
        Dim showIt As Boolean = False

        If cmbCollectionType.SelectedIndex >= 0 AndAlso Not IsCollectionPlaceholder(cmbCollectionType.SelectedIndex) Then
            Dim selText As String = cmbCollectionType.GetItemText(cmbCollectionType.SelectedItem).Trim()
            showIt = selText.Equals("Others", StringComparison.OrdinalIgnoreCase)
        End If

        tbOthers.Visible = showIt
        If showIt Then
            tbOthers.Focus()
            tbOthers.SelectAll()
        Else
            tbOthers.Clear() ' optional: remove previous value when hiding
        End If
    End Sub

    ' --- 3) Call the helper whenever the user changes the selection
    Private Sub cmbCollectionType_SelectionChangeCommitted(sender As Object, e As EventArgs) _
    Handles cmbCollectionType.SelectionChangeCommitted
        UpdateOthersVisibility()
    End Sub

    ' (Optional) also handle programmatic changes (e.g., setting SelectedIndex in code)
    Private Sub cmbCollectionType_SelectedIndexChanged(sender As Object, e As EventArgs) _
    Handles cmbCollectionType.SelectedIndexChanged
        UpdateOthersVisibility()
    End Sub

    Public Sub LoadAwardsIntoGrid()
        Const sql As String = "select
        slr.series as 'Series', c.docket_number as 'Docket Number', c.employment_type_flag as 'Employment Type', pe.deploy_nature_code as 'Local / OFW', c.filed_date as 'Filed Date', 
        UPPER(concat(u.lname, ', ', u.fname, ' ', if(u.mname = '' or u.mname is null, '', u.mname))) as 'Labor Arbiter'
        from main_nlrc_db.sl_records slr
        join ects.cases c on c.case_id = slr.case_id
        join ects.case_parties cp on cp.case_id = c.case_id
        join ects.party_employments pe on pe.party_id = cp.party_id
        join ects_core.users u on u.user_id = c.process_by;"
        Dim dt As New DataTable()

        Try
            Using conn As New MySqlConnection(ms_connection2),
              da As New MySqlDataAdapter(sql, conn)
                da.Fill(dt)
            End Using

            With dvgRecords
                .AutoGenerateColumns = True
                .DataSource = dt
                .ReadOnly = True
                .AllowUserToAddRows = False
                .AllowUserToDeleteRows = False
                .MultiSelect = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .RowHeadersVisible = False
                .ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True
            End With

            ' Add the Action column with a default image (pass Nothing if you’ll per-row set later)
            EnsureActionColumn(GetDefaultActionImage())

            ' Ensure it's rightmost after binding
            If dvgRecords.Columns.Contains("ColAction") Then
                dvgRecords.Columns("ColAction").DisplayIndex = dvgRecords.Columns.Count - 1
            End If

        Catch ex As Exception
            MessageBox.Show("Failed to load awards: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    ' Choose your default icon source here
    Private Function GetDefaultActionImage() As Image
        ' If you have a project resource:
        Return My.Resources.analysis1

        ' If using a file:
        'Return SafeLoadImage("C:\Users\JosephMartinChua\source\repos\Subsidiary Ledger (MainBuild)\Subsidiary Ledger (MainBuild)\bin\Debug\analysis.png")

        'Return Nothing ' placeholder if you don't have an image yet
    End Function

    Private Function SafeLoadImage(path As String) As Image
        If Not File.Exists(path) Then Return Nothing
        Dim bytes = File.ReadAllBytes(path)
        Using ms As New MemoryStream(bytes)
            Return Image.FromStream(ms)   ' avoids file locking
        End Using
    End Function

    ' ---- Adds the rightmost image column named "colAction" (once) ----
    Private Sub EnsureActionColumn(Optional defaultImg As Image = Nothing)
        Const actionColName As String = "colAction"
        If dvgRecords.Columns.Contains(actionColName) Then Exit Sub

        Dim col As New DataGridViewImageColumn With {
        .Name = actionColName,
        .HeaderText = "View",
        .ImageLayout = DataGridViewImageCellLayout.Zoom
    }

        ' If you pass an Image here, it becomes the default for all cells.
        If defaultImg IsNot Nothing Then
            col.Image = defaultImg
            col.DefaultCellStyle.NullValue = defaultImg   ' show even when cell value is Nothing
        End If

        dvgRecords.Columns.Add(col)
        dvgRecords.Columns(actionColName).Width = 40
        dvgRecords.Columns(actionColName).ReadOnly = True
        dvgRecords.Columns(actionColName).ToolTipText = "Click"
    End Sub

    ' ---- Keeps the action column on the far right even after rebinds ----
    Private Sub MoveActionColumnRight()
        Const actionColName As String = "colAction"
        If dvgRecords.Columns.Contains(actionColName) Then
            dvgRecords.Columns(actionColName).DisplayIndex = dvgRecords.Columns.Count - 1
        End If
    End Sub

    ' ---- (Optional) Fill every Action cell with your icon once you have it ----
    Public Sub SetActionIcon(iconImg As Image)
        Const actionColName As String = "colAction"
        If Not dvgRecords.Columns.Contains(actionColName) Then Return
        For Each r As DataGridViewRow In dvgRecords.Rows
            If Not r.IsNewRow Then
                r.Cells(actionColName).Value = iconImg
            End If
        Next
    End Sub

    Private Sub dvgRecords_DataBindingComplete(sender As Object, e As DataGridViewBindingCompleteEventArgs) _
    Handles dvgRecords.DataBindingComplete

        Const actionColName As String = "colAction"
        If dvgRecords.Columns.Contains(actionColName) Then
            dvgRecords.Columns(actionColName).DisplayIndex = dvgRecords.Columns.Count - 1
        End If

        ' Make rows tall enough for the icon
        dvgRecords.RowTemplate.Height = 16
        For Each r As DataGridViewRow In dvgRecords.Rows
            r.Height = 16
        Next
    End Sub

    ' Find a column by its HeaderText (case-insensitive). Returns -1 if not found.
    Private Function GetColIndexByHeader(dgv As DataGridView, header As String) As Integer
        For i As Integer = 0 To dgv.Columns.Count - 1
            Dim h = If(dgv.Columns(i).HeaderText, "")
            If String.Equals(h, header, StringComparison.OrdinalIgnoreCase) Then
                Return i
            End If
        Next
        Return -1
    End Function

    Private Sub dvgRecords_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) _
    Handles dvgRecords.CellContentClick

        If e.RowIndex < 0 Then Exit Sub
        If dvgRecords.Columns(e.ColumnIndex).Name <> "colAction" Then Exit Sub  ' your action image column

        ' Locate the "docket_name" column by its HeaderText
        Dim colIdx As Integer = GetColIndexByHeader(dvgRecords, "Docket Number")
        Dim docketName As String = ""

        If colIdx >= 0 Then
            Dim v = dvgRecords.Rows(e.RowIndex).Cells(colIdx).Value
            If v IsNot Nothing AndAlso v IsNot DBNull.Value Then
                docketName = v.ToString().Trim()
            End If
        End If

        ' Switch tab and show it
        TabControl1.SelectedTab = tpTransaction
        lblCaseNo1.Text = docketName   ' the value you pulled from that row/header
        LoadTransactionsForDocket(docketName)
    End Sub

    Private Sub btnAddCase_Click(sender As Object, e As EventArgs) Handles btnAddCase.Click
        Dim docket As String = tbSearchCase.Text.Trim()

        If docket = "" Then
            MessageBox.Show("Please enter a docket number.", "Required",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            tbSearchCase.Focus()
            Exit Sub
        End If

        Dim inECTS As Boolean = False
        Dim inSL As Boolean = False

        Try
            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()

                ' EXISTS in ects.cases?
                Using cmd As New MySqlCommand("
                SELECT EXISTS(SELECT 1 FROM ects.cases WHERE docket_number = @d) AS x;", conn)
                    cmd.Parameters.Add("@d", MySqlDbType.VarChar, 100).Value = docket
                    inECTS = Convert.ToInt32(cmd.ExecuteScalar()) = 1
                End Using

                ' EXISTS in main_nlrc_db.sl_award?
                Using cmd As New MySqlCommand("
                SELECT EXISTS(SELECT 1 FROM main_nlrc_db.sl_records WHERE docket_number = @d) AS x;", conn)
                    cmd.Parameters.Add("@d", MySqlDbType.VarChar, 100).Value = docket
                    inSL = Convert.ToInt32(cmd.ExecuteScalar()) = 1
                End Using
            End Using

        Catch ex As MySqlException
            MessageBox.Show("Database error: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        Catch ex As Exception
            MessageBox.Show("Unexpected error: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End Try

        ' --- Scenario handling ---
        If inECTS AndAlso Not inSL Then
            ' Scenario #1
            Dim resp = ShowThemedPrompt("No records found in the SL" & Environment.NewLine & "Do you want to add an Award?",
                                        "No SL record", MessageBoxButtons.YesNo)
            If resp = DialogResult.Yes Then
                TabControl1.SelectedTab = tpAward
                tbCaseNumber.Text = docket
                tbCaseNumber.SelectionStart = tbCaseNumber.TextLength
                RefreshReferenceCombosForCurrentDocket()
            End If

        ElseIf inECTS AndAlso inSL Then
            ' Scenario #2
            Dim resp = ShowThemedPrompt("Records found in the SL" & Environment.NewLine & "Do you want to view the transaction?",
                                    "SL record found", MessageBoxButtons.YesNo)
            If resp = DialogResult.Yes Then
                TabControl1.SelectedTab = tpTransaction
                lblCaseNo1.Text = docket
                LoadTransactionsForDocket(docket)
            End If

        ElseIf Not inECTS AndAlso Not inSL Then
            ' Scenario #3
            Call ShowThemedPrompt("No records found in both ECTS and SL",
                      "No records", MessageBoxButtons.OK)

        Else
            ' Edge case (not in your spec): Found in SL but not in ECTS.
            ' If you want to ignore this, delete this block.
            Dim resp = ShowThemedPrompt("Record found in the SL only." & Environment.NewLine & "Do you want to view the transaction?",
                                        "SL only", MessageBoxButtons.YesNo)
            If resp = DialogResult.Yes Then
                TabControl1.SelectedTab = tpTransaction
                lblCaseNo1.Text = docket
            End If
        End If
    End Sub

    Private Function ShowThemedPrompt(text As String,
                                  title As String,
                                  buttons As MessageBoxButtons) As DialogResult
        ' --- dialog shell ---
        Dim dlg As New Form With {
        .Text = title,
        .FormBorderStyle = FormBorderStyle.FixedDialog,
        .StartPosition = FormStartPosition.CenterParent,
        .MinimizeBox = False,
        .MaximizeBox = False,
        .ShowInTaskbar = False,
        .BackgroundImage = My.Resources.background,
        .BackgroundImageLayout = ImageLayout.Stretch,
        .ClientSize = New Size(300, 200),
        .KeyPreview = True
    }

        ' --- message text ---
        Dim lbl As New Label With {
        .AutoSize = False,
        .BackColor = Color.Transparent,
        .Font = New Font("Arial", 12.0!, FontStyle.Bold),
        .Text = text,
        .Location = New Point(50, 16),
        .Size = New Size(dlg.ClientSize.Width - 36, 120)
    }

        ' --- buttons ---
        Dim btn1 As New Button With {.Width = 96, .Height = 30}
        Dim btn2 As New Button With {.Width = 96, .Height = 30}

        Dim drOK As DialogResult = DialogResult.OK
        Dim drYes As DialogResult = DialogResult.Yes
        Dim drNo As DialogResult = DialogResult.No
        Dim bottomY As Integer = dlg.ClientSize.Height - 50

        Select Case buttons
            Case MessageBoxButtons.YesNo
                btn1.Text = "Yes" : btn1.DialogResult = drYes
                btn2.Text = "No" : btn2.DialogResult = drNo
                btn1.Location = New Point(dlg.ClientSize.Width - 210, bottomY)
                btn2.Location = New Point(dlg.ClientSize.Width - 108, bottomY)
                dlg.AcceptButton = btn1 : dlg.CancelButton = btn2
                dlg.Controls.AddRange({lbl, btn1, btn2})

            Case MessageBoxButtons.OK
                btn1.Text = "OK" : btn1.DialogResult = drOK
                btn1.Location = New Point(dlg.ClientSize.Width - 108, bottomY)
                dlg.AcceptButton = btn1 : dlg.CancelButton = btn1
                dlg.Controls.AddRange({lbl, btn1})

            Case Else
                ' Fallback: behave like OK
                btn1.Text = "OK" : btn1.DialogResult = drOK
                btn1.Location = New Point(dlg.ClientSize.Width - 108, bottomY)
                dlg.AcceptButton = btn1 : dlg.CancelButton = btn1
                dlg.Controls.AddRange({lbl, btn1})
        End Select

        Dim result = dlg.ShowDialog(Me)
        dlg.Dispose()
        Return result
    End Function

    Public Sub LoadTransactionsForDocket(docket As String)
        docket = docket?.Trim()
        If String.IsNullOrEmpty(docket) Then
            dvgTransaction.DataSource = Nothing
            Return
        End If
        EnsureTxnActionColumn(GetDefaultTxnActionImage())
        KeepTxnActionRight()
        Const sql As String = "
        SELECT tr.pointer as 'Pointer', rc.transaction_date as `Transaction date`,
        tr.type 'Transaction Type', rc.reference_no as `Reference Number`, rc.payor as 'Payor', tt.transaction_name as `Transaction name`, tr.amount as `Amount`,  tr.currency_type as 'Currency',
        tr.conversion_rate as 'Conversion Rate', tr.bank_service_charge as 'Bank Service Charge'
        FROM `main_nlrc_db`.`sl_receipt` rc
        JOIN `main_nlrc_db`.`sl_transactions` tr ON tr.sl_receipt_pointer = rc.pointer
        JOIN `main_nlrc_db`.`sl_transaction_type` tt ON tt.pointer = tr.transaction_type_pointer
        JOIN `main_nlrc_db`.`sl_records` records ON records.pointer = tr.sl_records_pointer
        WHERE records.docket_number = @d -- change NCR-05-00833-24
        order by rc.transaction_date;"

        Dim dt As New DataTable()

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@d", MySqlDbType.VarChar, 100).Value = docket
                Using da As New MySqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using

            With dvgTransaction
                .AutoGenerateColumns = True
                .DataSource = dt
                .ReadOnly = True
                .AllowUserToAddRows = False
                .AllowUserToDeleteRows = False
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .MultiSelect = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .RowHeadersVisible = False
                .ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True
            End With

            ' Optional: tell the user if no rows
            If dt.Rows.Count = 0 Then
                ' You can show a status label if you have one, or:
                ' MessageBox.Show("No transactions found for this docket.", "Info",
                '                 MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If

        Catch ex As MySqlException
            MessageBox.Show("Database error while loading transactions: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Catch ex As Exception
            MessageBox.Show("Unexpected error while loading transactions: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    ' Call this right after you fill your DataTable for dvgRecords:
    '   Dim dt As New DataTable()
    '   da.Fill(dt)
    '   HookRecordsGrid(dt)
    Private Sub HookRecordsGrid(dt As DataTable)
        If dt Is Nothing Then Exit Sub

        ' If your DB column is "docket_number" and you want to filter by display name "Docket Number",
        ' rename it once so RowFilter can use [Docket Number].
        If dt.Columns.Contains("docket_number") AndAlso Not dt.Columns.Contains("Docket Number") Then
            dt.Columns("docket_number").ColumnName = "Docket Number"
        End If

        dt.CaseSensitive = False ' case-insensitive LIKE

        _recordsView = dt.DefaultView
        _recordsBS.DataSource = _recordsView
        dvgRecords.DataSource = _recordsBS

        ' Apply initial filter if tbSearch already has text
        ApplySearchFilter_Docket()
    End Sub

    ' Escape special characters for DataView.RowFilter LIKE
    Private Shared Function EscapeRowFilterLike(s As String) As String
        If s Is Nothing Then Return ""
        Return s.Replace("'", "''").
             Replace("[", "[[]").
             Replace("%", "[%]").
             Replace("*", "[*]").
             Replace("#", "[#]").
             Replace("_", "[_]").
             Replace("?", "[?]")
    End Function

    ' Apply filter using tbSearch.Text to the "Docket Number" column
    Private Sub ApplySearchFilter_Docket()
        If _recordsView Is Nothing Then Exit Sub

        Dim term As String = If(tbSearch IsNot Nothing, tbSearch.Text.Trim(), "")
        If term = "" Then
            _recordsView.RowFilter = "" ' clear filter
            Exit Sub
        End If

        Dim esc As String = EscapeRowFilterLike(term)

        ' If you DID NOT rename the column above, change [Docket Number] -> [docket_number]
        _recordsView.RowFilter =
        "CONVERT([Docket Number], 'System.String') LIKE '%" & esc & "%'"
    End Sub

    ' Wire tbSearch to filter live and on Enter
    Private Sub tbSearch_TextChanged(sender As Object, e As EventArgs) Handles tbSearch.TextChanged
        ApplySearchFilter_Docket()
    End Sub

    Private Sub tbSearch_KeyDown(sender As Object, e As KeyEventArgs) Handles tbSearch.KeyDown
        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True
            ApplySearchFilter_Docket()
        End If
    End Sub

    Private Sub KeepActionRight()
        Const actionColName As String = "colAction"
        If dvgRecords.Columns.Contains(actionColName) Then
            dvgRecords.Columns(actionColName).DisplayIndex = dvgRecords.Columns.Count - 1
        End If
        dvgRecords.RowTemplate.Height = 36
        For Each r As DataGridViewRow In dvgRecords.Rows
            r.Height = 36
        Next
    End Sub

    ' ---- 1) Add the Action column (once) and keep it on the far right ----
    Private Sub EnsureTxnActionColumn(Optional defaultImg As Image = Nothing)
        Const colName As String = "colTxnAction"
        If dvgTransaction.Columns.Contains(colName) Then Exit Sub

        Dim col As New DataGridViewImageColumn With {
        .Name = colName,
        .HeaderText = "Update",
        .ImageLayout = DataGridViewImageCellLayout.Zoom
    }

        If defaultImg IsNot Nothing Then
            col.Image = defaultImg
            col.DefaultCellStyle.NullValue = defaultImg ' show even if Value is Nothing
        End If

        dvgTransaction.Columns.Add(col)
        dvgTransaction.Columns(colName).Width = 40
        dvgTransaction.Columns(colName).ReadOnly = True
        dvgTransaction.Columns(colName).ToolTipText = "Open update"
    End Sub

    Private Sub KeepTxnActionRight()
        Const colName As String = "colTxnAction"
        If dvgTransaction.Columns.Contains(colName) Then
            dvgTransaction.Columns(colName).DisplayIndex = dvgTransaction.Columns.Count - 1
        End If
        dvgTransaction.RowTemplate.Height = 36
        For Each r As DataGridViewRow In dvgTransaction.Rows
            r.Height = 36
        Next
    End Sub

    ' Keep the Action column rightmost after (re)binding
    Private Sub dvgTransaction_DataBindingComplete(sender As Object, e As DataGridViewBindingCompleteEventArgs) _
    Handles dvgTransaction.DataBindingComplete
        KeepTxnActionRight()
    End Sub

    ' ---- 2) Call EnsureTxnActionColumn right after you bind dvgTransaction ----
    ' In your LoadTransactionsForDocket(...) AFTER .DataSource = dt :
    '   EnsureTxnActionColumn(GetDefaultTxnActionImage())
    '   KeepTxnActionRight()

    Private Function GetDefaultTxnActionImage() As Image
        ' Prefer a project resource, e.g.: Return My.Resources.edit ' or wrench/view icon
        Return My.Resources.written_paper
    End Function

    ' ---- 3) Handle clicks on the Action image: go to tpUpdateTransaction ----
    Private Sub dvgTransaction_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) _
    Handles dvgTransaction.CellContentClick
        If e.RowIndex < 0 OrElse dvgTransaction.Columns(e.ColumnIndex).Name <> "colTxnAction" Then Exit Sub

        _currentDocket = lblCaseNo1.Text.Trim()
        Dim ptr = GetTxnPointerFromRow(e.RowIndex)
        PopulateUpdateTransactionFromPointer(ptr)

        UpdateRefs() ' make sure cmbReferenceNo1 has items

        ' select the clicked row’s reference in cmbReferenceNo1
        Dim refCol = GetColIndexByHeaderOrName(dvgTransaction, "Reference Number", "reference_no", "ReferenceNumber")
        If refCol >= 0 Then
            Dim refNo = dvgTransaction.Rows(e.RowIndex).Cells(refCol).Value?.ToString().Trim()
            If Not String.IsNullOrEmpty(refNo) Then SelectOrAddComboItem(cmbReferenceNo1, refNo)
        End If

        If dvgTransaction.Columns(e.ColumnIndex).Name = "colTxnAction" AndAlso e.RowIndex >= 0 Then
            _currentTxnPtr = CInt(dvgTransaction.Rows(e.RowIndex).Cells("pointer").Value) ' adjust column name if needed
            TabControl1.SelectedTab = tpUpdateTransaction
        End If

        TabControl1.SelectedTab = tpUpdateTransaction
    End Sub
    Private Sub UpdateRefs()
        Dim refs = GetReferenceNo()          ' uses _currentDocket / lblCaseNo1 / tbSearchCase
        LoadReferenceNumberUnbound(refs)     ' fills BOTH cmbReferenceNo and cmbReferenceNo1
    End Sub
    ' Find a column by HeaderText (case-insensitive) or by known Names
    Private Function GetColIndexByHeaderOrName(dgv As DataGridView,
                                           header As String,
                                           ParamArray altNames() As String) As Integer
        If dgv Is Nothing Then Return -1
        ' Try header text
        For i As Integer = 0 To dgv.Columns.Count - 1
            If String.Equals(dgv.Columns(i).HeaderText, header, StringComparison.OrdinalIgnoreCase) Then
                Return i
            End If
        Next
        ' Try column names
        For Each n In altNames
            If dgv.Columns.Contains(n) Then Return dgv.Columns(n).Index
        Next
        Return -1
    End Function

    ' --- Helper: select value in ComboBox; add after placeholder if not present ---
    Private Sub SelectOrAddComboItem(cmb As ComboBox, value As String)
        If cmb Is Nothing OrElse String.IsNullOrWhiteSpace(value) Then Exit Sub
        Dim v = value.Trim()
        Dim idx = cmb.FindStringExact(v)
        If idx >= 0 Then
            cmb.SelectedIndex = idx
        Else
            ' insert after placeholder (index 0) if present
            Dim insertAt As Integer = If(cmb.Items.Count > 0 AndAlso cmb.Items(0).ToString().StartsWith("--"), 1, cmb.Items.Count)
            cmb.Items.Insert(insertAt, v)
            cmb.SelectedIndex = insertAt
        End If
    End Sub

    Private Function GetPayorByRefFromDb(refNo As String) As String
        If String.IsNullOrWhiteSpace(refNo) Then Return ""

        Const sql As String = "
        SELECT payor
        FROM main_nlrc_db.sl_receipt
        WHERE reference_no = @ref
        LIMIT 1;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)
                cmd.Parameters.Add("@ref", MySqlDbType.VarChar, 100).Value = refNo.Trim()
                conn.Open()
                Dim result = cmd.ExecuteScalar()
                Return If(result IsNot Nothing AndAlso result IsNot DBNull.Value, result.ToString().Trim(), "")
            End Using
        Catch ex As Exception
            System.Windows.Forms.MessageBox.Show("Error getting Payor: " & ex.Message, "Error",
                                             System.Windows.Forms.MessageBoxButtons.OK,
                                             System.Windows.Forms.MessageBoxIcon.Error)
            Return ""
        End Try
    End Function


    ' Pull the sl_transactions primary key (assumed column name "pointer")
    Private Function GetTxnPointerFromRow(rowIndex As Integer) As Integer
        ' Prefer by column Name
        If dvgTransaction.Columns.Contains("Pointer") Then
            Dim v = dvgTransaction.Rows(rowIndex).Cells("Pointer").Value
            Dim n As Integer
            If v IsNot Nothing AndAlso v IsNot DBNull.Value AndAlso Integer.TryParse(v.ToString(), n) Then
                Return n
            End If
        End If

        ' Fallback: look up by HeaderText if Name differs
        For i As Integer = 0 To dvgTransaction.Columns.Count - 1
            Dim hdr = If(dvgTransaction.Columns(i).HeaderText, "")
            If String.Equals(hdr, "Pointer", StringComparison.OrdinalIgnoreCase) Then
                Dim v = dvgTransaction.Rows(rowIndex).Cells(i).Value
                Dim n As Integer
                If v IsNot Nothing AndAlso v IsNot DBNull.Value AndAlso Integer.TryParse(v.ToString(), n) Then
                    Return n
                End If
            End If
        Next
        Return 0
    End Function

    ' Query the DB for this transaction and push values into controls
    Private Function PopulateUpdateTransactionFromPointer(txnPointer As Integer) As Boolean
        Const sql As String = "
        SELECT
            tr.type,
            rc.reference_no,
            tt.transaction_name,
            rc.payor,
            tr.amount,
            tr.currency_type,
            tr.conversion_rate,
            tr.bank_service_charge
        FROM `main_nlrc_db`.`sl_receipt` rc
        LEFT JOIN `main_nlrc_db`.`sl_transactions` tr ON tr.sl_receipt_pointer = rc.pointer
        LEFT JOIN `main_nlrc_db`.`sl_transaction_type` tt ON tt.pointer = tr.transaction_type_pointer
        LEFT JOIN `main_nlrc_db`.`sl_records` records ON records.pointer = tr.sl_records_pointer
        WHERE tr.pointer = @ptr
        LIMIT 1;"

        Try
            Using conn As New MySql.Data.MySqlClient.MySqlConnection(ms_connection2),
              cmd As New MySql.Data.MySqlClient.MySqlCommand(sql, conn)

                cmd.Parameters.Add("@ptr", MySql.Data.MySqlClient.MySqlDbType.Int32).Value = txnPointer
                conn.Open()

                Using r = cmd.ExecuteReader()
                    If Not r.Read() Then Return False

                    ' Read by column name with null safety + correct types
                    Dim vType As String = If(r.IsDBNull(r.GetOrdinal("type")), "", r.GetString("type").Trim())
                    Dim vRefNo As String = If(r.IsDBNull(r.GetOrdinal("reference_no")), "", r.GetString("reference_no").Trim())
                    Dim vTxnName As String = If(r.IsDBNull(r.GetOrdinal("transaction_name")), "", r.GetString("transaction_name").Trim())
                    Dim vPayor As String = If(r.IsDBNull(r.GetOrdinal("payor")), "", r.GetString("payor").Trim())
                    Dim vAmount As Decimal = If(r.IsDBNull(r.GetOrdinal("amount")), 0D, Convert.ToDecimal(r("amount")))
                    Dim vCurrency As String = If(r.IsDBNull(r.GetOrdinal("currency_type")), "", r.GetString("currency_type").Trim())
                    Dim vConvRate As Decimal = If(r.IsDBNull(r.GetOrdinal("conversion_rate")), 0D, Convert.ToDecimal(r("conversion_rate")))
                    Dim vBsc As Decimal = If(r.IsDBNull(r.GetOrdinal("bank_service_charge")), 0D, Convert.ToDecimal(r("bank_service_charge")))

                    ' Populate controls
                    SetComboByText(cmbTransactionType1, vType)
                    SelectOrAddComboItem(cmbReferenceNo1, vRefNo)
                    SetComboByText(cmbTransactionName1, vTxnName)
                    tbPayor1.Text = vPayor
                    tbAmount2.Text = vAmount.ToString("0.##")
                    SetComboByText(cmbCurrencyType2, vCurrency)
                    tbConversionRate2.Text = $"{vConvRate}"
                    tbBankServiceCharge1.Text = vBsc.ToString("0.##")
                End Using
            End Using

            Return True

        Catch ex As MySql.Data.MySqlClient.MySqlException
            System.Windows.Forms.MessageBox.Show("Database error while loading transaction: " & ex.Message,
                                             "Error",
                                             System.Windows.Forms.MessageBoxButtons.OK,
                                             System.Windows.Forms.MessageBoxIcon.Error)
        Catch ex As Exception
            System.Windows.Forms.MessageBox.Show("Unexpected error while loading transaction: " & ex.Message,
                                             "Error",
                                             System.Windows.Forms.MessageBoxButtons.OK,
                                             System.Windows.Forms.MessageBoxIcon.Error)
        End Try

        Return False
    End Function

    ' Sets a DropDownList ComboBox to a value by its visible text (shows plain text if not found)
    Private Sub SetComboByText(cmb As ComboBox, value As String)
        If cmb Is Nothing Then Exit Sub
        If String.IsNullOrEmpty(value) Then
            cmb.SelectedIndex = -1
            cmb.Text = ""
            Exit Sub
        End If

        Dim idx = cmb.FindStringExact(value)
        If idx >= 0 Then
            cmb.SelectedIndex = idx
        Else
            ' If item not in list, still display it
            Dim prev = cmb.DropDownStyle
            cmb.DropDownStyle = ComboBoxStyle.DropDown
            cmb.Text = value
            cmb.DropDownStyle = prev
        End If
    End Sub

    ' Call this whenever you want to (re)load the users grid
    Public Sub LoadUsersIntoGrid()
        Const sql As String = "
        SELECT duf.EMP_N as 'Employee ID', duf.FIRST_M as 'First Name' , duf.MIDDLE_M as 'Middle Name',  duf.LAST_M as 'Last Name', mu.UAUsername as 'Username', duf.BIRTH_D as 'Birth Date', 
        duf.MOBILEPHONE as 'Contact Info', duf.EMAIL as 'Email Address' FROM main_nlrc_db.M_UserAccounts as mu
        LEFT JOIN db_nlrc_intranet.user_info as duf on mu.EMID = duf.EMP_N
        WHERE mu.UAModule IN ('SLS','SLV', 'SLE');"

        Dim dt As New DataTable()

        Try
            Using conn As New MySqlConnection(ms_connection2),
              da As New MySqlDataAdapter(sql, conn)
                da.Fill(dt)
            End Using

            With dvgUser
                .DataSource = dt

                ' add the Update image column once
                If Not .Columns.Contains("Update") Then
                    Dim col As New DataGridViewImageColumn With {
                    .Name = "Update",
                    .HeaderText = "Update",
                    .ImageLayout = DataGridViewImageCellLayout.Zoom,
                    .ReadOnly = True,
                    .Width = 40
                }
                    ' use your icon resource
                    col.Image = My.Resources.written_paper
                    col.DefaultCellStyle.NullValue = My.Resources.written_paper
                    .Columns.Add(col)
                End If

                ' keep it on the far right
                .Columns("Update").DisplayIndex = .Columns.Count - 1

                .ReadOnly = True
                .AllowUserToAddRows = False
                .AllowUserToDeleteRows = False
                .SelectionMode = DataGridViewSelectionMode.FullRowSelect
                .MultiSelect = False
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
                .RowHeadersVisible = False
            End With

            HideSensitiveColumns()

        Catch ex As MySqlException
            MessageBox.Show("Failed to load users: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
        Catch ex As Exception
            MessageBox.Show("Unexpected error: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dvgUser_CellContentClick(sender As Object, e As DataGridViewCellEventArgs) _
    Handles dvgUser.CellContentClick

        If e.RowIndex < 0 Then Exit Sub
        If dvgUser.Columns(e.ColumnIndex).Name <> "Update" Then Exit Sub

        ' get UAUsername from the clicked row
        Dim username As String = ""
        If dvgUser.Columns.Contains("Username") Then
            Dim v = dvgUser.Rows(e.RowIndex).Cells("Username").Value
            If v IsNot Nothing AndAlso v IsNot DBNull.Value Then
                username = v.ToString().Trim()
            End If
        End If

        If String.IsNullOrEmpty(username) Then
            MessageBox.Show("Unable to get UAUsername from the selected row.",
                        "Update User", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' go to update tab and populate tbUsername3
        TabControl1.SelectedTab = tpUpdateUser
        tbUsername3.Text = username

        ' optional: load more details by username
        LoadUserDetailsByUsername(username)
    End Sub

    Private Sub LoadUserDetailsByUsername(username As String)
        Const sql As String = "
        SELECT pointer, UAUsername
        FROM main_nlrc_db.M_UserAccounts
        WHERE UAUsername = @u
        LIMIT 1;"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@u", MySqlDbType.VarChar, 100).Value = username
                conn.Open()

                Using r As MySqlDataReader = cmd.ExecuteReader()
                    If r.Read() Then
                        ' tbUsername3 already set; set other fields if present on your form
                        ' Examples (rename controls to match yours):
                        ' lblPointer3.Text = r("pointer").ToString()
                        ' tbEmail3.Text   = If(r.IsDBNull(r.GetOrdinal("UAEmail")), "", r.GetString("UAEmail"))
                        ' SetComboByText(cmbUserModule3, If(r.IsDBNull(r.GetOrdinal("UAModule")), "", r.GetString("UAModule")))
                    Else
                        MessageBox.Show("User not found.", "Update User",
                                    MessageBoxButtons.OK, MessageBoxIcon.Information)
                    End If
                End Using
            End Using
        Catch ex As Exception
            System.Windows.Forms.MessageBox.Show(
            "Failed to load user details: " & ex.Message,
            "Error",
            System.Windows.Forms.MessageBoxButtons.OK,
            System.Windows.Forms.MessageBoxIcon.Error)
        End Try
    End Sub

    ' Hide password (and any other sensitive fields you don’t want visible)
    Private Sub HideSensitiveColumns()
        If dvgUser.Columns.Contains("UAPassword") Then
            dvgUser.Columns("UAPassword").Visible = False
        End If

        ' Optional: hide internal columns if you don’t need them visible
        ' If dvgUser.Columns.Contains("Pointer") Then dvgUser.Columns("Pointer").Visible = False
    End Sub

    Private Sub btnDisplay_Click(sender As Object, e As EventArgs) Handles btnDisplay.Click
        Dim docket As String = lblCaseNo1.Text.Trim()

        If docket = "" Then
            MessageBox.Show("No docket number to display. Please select a case first.",
                        "Display", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' 1) Copy the docket number to your ledger textbox
        tbCaseNumber1.Text = docket

        ' 2) Fill fixed fields
        tbNLRC.Text = "National Labor Relations Commission"
        tbFundCluster.Text = "07 308 603"
        tbAccountCode.Text = "2040101000"

        ' 3) Fetch Payor(s)
        Try
            tbPayor2.Text = GetPayorsForDocket(docket)
        Catch ex As Exception
            MessageBox.Show("Error while loading payors: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            tbPayor2.Text = "N/A"
        End Try

        ' 4) Fetch Complainant(s)
        Try
            tbComplainant.Text = GetComplainantForDocket(docket)
        Catch ex As Exception
            MessageBox.Show("Error while loading complainant: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            tbComplainant.Text = "N/A"
        End Try

        ' 5) Fetch Series from sl_records
        Try
            Const sqlSeries As String = "
            SELECT series
            FROM main_nlrc_db.sl_records
            WHERE docket_number = @d
            LIMIT 1;"

            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sqlSeries, conn)
                cmd.Parameters.Add("@d", MySqlDbType.VarChar, 100).Value = docket
                conn.Open()
                Dim obj = cmd.ExecuteScalar()
                tbSeries.Text = If(obj IsNot Nothing AndAlso obj IsNot DBNull.Value, obj.ToString().Trim(), "")
            End Using
        Catch ex As MySqlException
            MessageBox.Show("Database error while loading series: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            tbSeries.Text = ""
        Catch ex As Exception
            MessageBox.Show("Unexpected error while loading series: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            tbSeries.Text = ""
        End Try

        ' 6) Go to the Ledger tab
        TabControl1.SelectedTab = tpLedger
        tbCaseNumber1.Focus()
        tbCaseNumber1.SelectionStart = tbCaseNumber1.TextLength
        LoadLedgerForDocket_NoUserVars(docket)
    End Sub

    Private Sub LoadLedgerForDocket_NoUserVars(docket As String)
        If String.IsNullOrWhiteSpace(docket) Then
            MessageBox.Show("No docket number.", "Ledger",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' 1) Get raw rows (include type + amount; order COLLECTION first per date) ----
        Dim sql As String =
        "SELECT " & vbCrLf &
        "    rc.transaction_date, " & vbCrLf &
        "    tt.transaction_name, " & vbCrLf &
        "    rc.reference_no, " & vbCrLf &
        "    tr.type AS tr_type, " & vbCrLf &
        "    ROUND(tr.amount, 2) AS tr_amount " & vbCrLf &
        "FROM main_nlrc_db.sl_receipt rc " & vbCrLf &
        "JOIN main_nlrc_db.sl_transactions     tr ON tr.sl_receipt_pointer   = rc.pointer " & vbCrLf &
        "JOIN main_nlrc_db.sl_transaction_type tt ON tt.pointer              = tr.transaction_type_pointer " & vbCrLf &
        "JOIN main_nlrc_db.sl_records       r  ON r.pointer                  = tr.sl_records_pointer " & vbCrLf &
        "WHERE r.docket_number = @d " & vbCrLf &
        "ORDER BY " & vbCrLf &
        "  rc.transaction_date, " & vbCrLf &
        "  CASE " & vbCrLf &
        "    WHEN tr.type = 'COLLECTION' " & vbCrLf &
        "         AND LOWER(tt.transaction_name) NOT LIKE '%fee%' THEN 0   " & vbCrLf &
        "    WHEN LOWER(tt.transaction_name) LIKE '%fee%' THEN 1           " & vbCrLf &
        "    WHEN tr.type = 'DISBURSEMENT' THEN 2                          " & vbCrLf &
        "    ELSE 3 " & vbCrLf &
        "  END, " & vbCrLf &
        "  rc.reference_no, " & vbCrLf &
        "  tt.transaction_name;"

        Dim raw As New DataTable()

        Try
            Using conn As New MySql.Data.MySqlClient.MySqlConnection(ms_connection2),
              da As New MySql.Data.MySqlClient.MySqlDataAdapter(sql, conn)

                da.SelectCommand.Parameters.Add("@d", MySql.Data.MySqlClient.MySqlDbType.VarChar, 100).Value = docket
                da.Fill(raw)
            End Using
        Catch ex As Exception
            MessageBox.Show("Failed to load ledger data: " & ex.Message, "Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End Try

        ' 2) Build display table --------------------------------------------------------
        Dim dt As New DataTable()
        dt.Columns.Add("Date", GetType(String))
        dt.Columns.Add("Particulars", GetType(String))
        dt.Columns.Add("Reference No.", GetType(String))
        dt.Columns.Add("Debit", GetType(String))
        dt.Columns.Add("Credit", GetType(String))
        dt.Columns.Add("Balance", GetType(String))

        Dim prevDate As Date? = Nothing
        Dim prevRef As String = Nothing
        Dim bal As Decimal = 0D

        For Each r As DataRow In raw.Rows
            Dim d As Date = If(IsDBNull(r("transaction_date")), Date.MinValue, CDate(r("transaction_date")))
            Dim name As String = If(IsDBNull(r("transaction_name")), "", r("transaction_name").ToString().Trim())
            Dim ref As String = If(IsDBNull(r("reference_no")), "", r("reference_no").ToString().Trim())
            Dim typ As String = If(IsDBNull(r("tr_type")), "", r("tr_type").ToString().Trim())
            Dim amt As Decimal = If(IsDBNull(r("tr_amount")), 0D, Convert.ToDecimal(r("tr_amount")))

            Dim isFeeName As Boolean = (name.IndexOf("fee", StringComparison.OrdinalIgnoreCase) >= 0)

            Dim debit As Decimal = 0D
            Dim credit As Decimal = 0D

            ' RULES:
            ' - DISBURSEMENT: always debit-only (even if "fee")
            ' - COLLECTION + fee: show both debit and credit
            ' - COLLECTION non-fee: credit-only
            If String.Equals(typ, "DISBURSEMENT", StringComparison.OrdinalIgnoreCase) Then
                debit = amt

            ElseIf String.Equals(typ, "COLLECTION", StringComparison.OrdinalIgnoreCase) Then
                If isFeeName Then
                    debit = amt
                    credit = amt
                Else
                    credit = amt
                End If
            End If

            ' running balance (credit - debit)
            bal += credit - debit

            ' show date only on first row of that date
            Dim dateCell As String =
            If(prevDate.HasValue AndAlso prevDate.Value = d, "", d.ToString("dd/MM/yyyy"))

            ' show ref only on first row of that reference
            Dim refCell As String =
            If(String.Equals(prevRef, ref, StringComparison.OrdinalIgnoreCase), "", ref)

            ' blank out zeros for debit/credit
            Dim debitCell As String = If(debit = 0D, "", debit.ToString("0.##"))
            Dim creditCell As String = If(credit = 0D, "", credit.ToString("0.##"))
            Dim balCell As String = bal.ToString("0.##")

            dt.Rows.Add(dateCell, name, refCell, debitCell, creditCell, balCell)

            prevDate = d
            prevRef = ref
        Next

        ' 3) Bind to grid ---------------------------------------------------------------
        With dvgLedger
            .DataSource = dt
            .ReadOnly = True
            .AllowUserToAddRows = False
            .AllowUserToDeleteRows = False
            .MultiSelect = False
            .SelectionMode = DataGridViewSelectionMode.FullRowSelect
            .RowHeadersVisible = False
            .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill

            If .Columns.Contains("Debit") Then .Columns("Debit").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
            If .Columns.Contains("Credit") Then .Columns("Credit").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
            If .Columns.Contains("Balance") Then .Columns("Balance").DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
        End With
    End Sub


    ' Helper: prefer companies; else respondents; join multiple with ", "
    Private Function GetPayorsForDocket(docket As String) As String
        Const sql As String = "
        SELECT 
            p.company_name, 
            CONCAT(p.last_name, ', ', p.first_name, ' ', p.middle_name) AS Respondent
        FROM ects.parties p
        JOIN ects.case_parties cp ON cp.party_id = p.party_id
        JOIN ects.cases c        ON c.case_id  = cp.case_id
        WHERE c.docket_number = @d
          AND cp.case_party_type LIKE 'C%';"

        Dim companies As New List(Of String)()
        Dim persons As New List(Of String)()

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@d", MySqlDbType.VarChar, 100).Value = docket
                conn.Open()

                Using r = cmd.ExecuteReader()
                    While r.Read()
                        ' company_name
                        If Not r.IsDBNull(0) Then
                            Dim c = r.GetString(0).Trim()
                            If c <> "" Then companies.Add(c)
                        End If

                        ' Respondent (Last, First Middle)
                        If Not r.IsDBNull(1) Then
                            Dim resp = r.GetString(1).Trim()
                            If resp <> "" Then persons.Add(resp)
                        End If
                    End While
                End Using
            End Using
        Catch ex As Exception
            ' Optional: log or show; then fall through to "N/A"
        End Try

        If companies.Count > 0 Then
            Return String.Join(", ", companies)
        ElseIf persons.Count > 0 Then
            Return String.Join(", ", persons)
        Else
            Return "N/A"
        End If
    End Function

    Private Function GetComplainantForDocket(docket As String) As String
        Const sql As String = "
        SELECT  
            CONCAT(p.last_name, ', ', p.first_name, ' ', p.middle_name) AS Complainant
        FROM ects.parties p
        JOIN ects.case_parties cp ON cp.party_id = p.party_id
        JOIN ects.cases c        ON c.case_id  = cp.case_id
        WHERE c.docket_number = @d
          AND cp.case_party_type LIKE 'P%';"

        Dim companies As New List(Of String)()
        Dim persons As New List(Of String)()

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@d", MySqlDbType.VarChar, 100).Value = docket
                conn.Open()

                Using r = cmd.ExecuteReader()
                    While r.Read()
                        ' company_name
                        If Not r.IsDBNull(0) Then
                            Dim c = r.GetString(0).Trim()
                            If c <> "" Then companies.Add(c)
                        End If

                        ' Respondent (Last, First Middle)
                        If Not r.IsDBNull(1) Then
                            Dim resp = r.GetString(1).Trim()
                            If resp <> "" Then persons.Add(resp)
                        End If
                    End While
                End Using
            End Using
        Catch ex As Exception
            ' Optional: log or show; then fall through to "N/A"
        End Try

        If companies.Count > 0 Then
            Return String.Join(", ", companies)
        ElseIf persons.Count > 0 Then
            Return String.Join(", ", persons)
        Else
            Return "N/A"
        End If
    End Function

    Private Function ShowAddReferenceDialog(
    ByRef refNo As String,
    ByRef dateText As String,
    ByRef pay As String,
    ByRef receiptType As String) As DialogResult

        Dim dlg As New Form With {
        .Text = "Add Reference",
        .FormBorderStyle = FormBorderStyle.FixedDialog,
        .StartPosition = FormStartPosition.CenterParent,
        .MinimizeBox = False, .MaximizeBox = False,
        .ShowInTaskbar = False,
        .ClientSize = New Size(360, 230),
        .BackgroundImage = My.Resources.background,
        .BackgroundImageLayout = ImageLayout.Stretch
    }

        ' === Receipt Type (left) ===
        Dim lblReceiptType As New Label With {.Text = "Receipt Type", .AutoSize = True, .Location = New Point(16, 16),
                                          .BackColor = Color.Transparent, .Font = New Font("Arial", 12.0!, FontStyle.Bold)}
        Dim cmbReceiptType As New ComboBox With {.Location = New Point(16, 36), .Width = 150,
                                             .DropDownStyle = ComboBoxStyle.DropDownList, .Font = New Font("Arial", 12.0!)}
        cmbReceiptType.Items.AddRange(New Object() {"Official Receipt", "Order of Payment", "Disbursement"})
        If cmbReceiptType.Items.Count > 0 Then cmbReceiptType.SelectedIndex = 0

        ' --- Reference Number (right, narrower) ---
        Dim refLeft As Integer = 16 + 150 + 16
        Dim lblRef As New Label With {.Text = "Reference Number", .AutoSize = True, .Location = New Point(refLeft, 16),
                                  .BackColor = Color.Transparent, .Font = New Font("Arial", 12.0!, FontStyle.Bold)}
        Dim txtRef As New TextBox With {.Location = New Point(refLeft, 36), .Width = 150, .Font = New Font("Arial", 12.0!)}

        ' --- Date row ---
        Dim lblDate As New Label With {.Text = "Transaction Date", .AutoSize = True, .Location = New Point(16, 72),
                                   .BackColor = Color.Transparent, .Font = New Font("Arial", 12.0!, FontStyle.Bold)}
        Dim pnlDate As New Panel With {.Location = New Point(16, 92), .Size = New Size(320, 26)}
        Dim txtDate As New TextBox With {.BorderStyle = BorderStyle.FixedSingle, .Dock = DockStyle.Fill, .Font = New Font("Arial", 12.0!)}
        Dim btnCal As New Button With {.Dock = DockStyle.Right, .Width = 26, .FlatStyle = FlatStyle.Flat, .TabStop = False, .Text = ""}
        btnCal.FlatAppearance.BorderSize = 0
        btnCal.ImageAlign = ContentAlignment.MiddleCenter
        btnCal.Image = My.Resources.calendar
        pnlDate.Controls.Add(txtDate)
        pnlDate.Controls.Add(btnCal)

        ' --- Payor row ---
        Dim lblPay As New Label With {.Text = "Payor", .AutoSize = True, .Location = New Point(16, 128),
                                  .BackColor = Color.Transparent, .Font = New Font("Arial", 12.0!, FontStyle.Bold)}
        Dim txtPay As New TextBox With {.Location = New Point(16, 148), .Width = 320, .Font = New Font("Arial", 12.0!)}

        ' --- Buttons ---
        Dim btnSave As New Button With {.Text = "Save", .Width = 90, .Height = 28, .Location = New Point(164, 190)}
        Dim btnCancel As New Button With {.Text = "Cancel", .Width = 90, .Height = 28, .Location = New Point(256, 190)}

        ' Calendar dropdown
        Dim cal As New MonthCalendar With {.MaxSelectionCount = 1}
        Dim host As New ToolStripControlHost(cal) With {.AutoSize = False, .Size = cal.Size}
        Dim drop As New ToolStripDropDown()
        drop.Items.Add(host)

        AddHandler btnCal.Click,
        Sub(sender As Object, e As EventArgs)
            Dim screen As Point = pnlDate.PointToScreen(New Point(pnlDate.Width - btnCal.Width, pnlDate.Height))
            drop.Show(screen)
            cal.Focus()
        End Sub

        AddHandler cal.DateSelected,
        Sub(sender As Object, e As DateRangeEventArgs)
            txtDate.Text = e.Start.ToString("MM-dd-yyyy")
            drop.Close()
        End Sub

        ' ---- Use locals inside lambdas (avoid ByRef capture errors) ----
        Dim tmpRef As String = refNo
        Dim tmpDate As String = dateText
        Dim tmpPay As String = pay
        Dim tmpType As String = receiptType

        AddHandler btnCancel.Click,
        Sub(sender As Object, e As EventArgs)
            dlg.DialogResult = DialogResult.Cancel
            dlg.Close()
        End Sub

        AddHandler btnSave.Click,
        Sub(sender As Object, e As EventArgs)
            tmpRef = txtRef.Text.Trim()
            tmpDate = txtDate.Text.Trim()
            tmpPay = txtPay.Text.Trim()
            tmpType = If(cmbReceiptType.SelectedItem, "").ToString().Trim()
            dlg.DialogResult = DialogResult.OK
            dlg.Close()
        End Sub

        ' Add controls & show
        dlg.Controls.AddRange({
        lblReceiptType, cmbReceiptType,
        lblRef, txtRef,
        lblDate, pnlDate,
        lblPay, txtPay,
        btnSave, btnCancel
    })

        ' Keep date text visible beside icon
        txtDate.CreateControl()
        SendMessage(txtDate.Handle, EM_SETMARGINS, EC_RIGHTMARGIN, (btnCal.Width << 16))

        SetDoubleBuffered(dlg, True)

        Dim result As DialogResult = dlg.ShowDialog(Me)
        dlg.Dispose()

        If result = DialogResult.OK Then
            refNo = tmpRef
            dateText = tmpDate
            pay = tmpPay
            receiptType = tmpType
        End If
        Return result
    End Function

    Private Sub btnAddRef_Click(sender As Object, e As EventArgs) Handles btnAddRef.Click, btnAddRef1.Click
        Dim refNo As String = ""
        Dim dateText As String = ""
        Dim pay As String = ""
        Dim receiptType As String = ""

        If ShowAddReferenceDialog(refNo, dateText, pay, receiptType) <> DialogResult.OK Then Exit Sub

        ' Try saving; show validation/duplicate messages as needed
        If Not TrySaveReceipt(_currentDocket, receiptType, refNo, dateText, pay) Then
            RefreshCurrent()
            ' Optional: re-open the dialog or just stop
        Else
            ' Optional: refresh transactions & combos after successful insert
            If Not String.IsNullOrWhiteSpace(_currentDocket) Then
                LoadTransactionsForDocket(_currentDocket)
                UpdateRefs() ' calls GetReferenceNo + LoadReferenceNumberUnbound
            End If
        End If
    End Sub

    Private Function TrySaveReceipt(docket As String,
                                receiptType As String,
                                refNo As String,
                                dateText As String,
                                pay As String) As Boolean
        ' ---- 1) Validate inputs ----
        If String.IsNullOrWhiteSpace(docket) Then
            System.Windows.Forms.MessageBox.Show("No docket selected.", "Required",
            MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return False
        End If

        If String.IsNullOrWhiteSpace(receiptType) OrElse
       String.IsNullOrWhiteSpace(refNo) OrElse
       String.IsNullOrWhiteSpace(dateText) OrElse
       String.IsNullOrWhiteSpace(pay) Then

            System.Windows.Forms.MessageBox.Show("All fields are required: Receipt Type, Reference Number, Transaction Date, and Payor.",
            "Required", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return False
        End If

        ' Parse date (your dialog uses MM-dd-yyyy)
        Dim dt As DateTime
        If Not DateTime.TryParseExact(dateText.Trim(), "MM-dd-yyyy", CultureInfo.InvariantCulture,
                                  DateTimeStyles.None, dt) Then
            System.Windows.Forms.MessageBox.Show("Invalid Transaction Date. Use MM-DD-YYYY.",
            "Invalid Date", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return False
        End If

        ' ---- 2) Check duplicate reference_no ----
        Const sqlExists As String = "
        SELECT EXISTS(SELECT 1 FROM main_nlrc_db.sl_receipt WHERE reference_no = @ref) AS x;"

        ' ---- 3) Insert receipt (with subquery for sl_records_pointer) ----
        Const sqlInsert As String = "
        INSERT INTO main_nlrc_db.sl_receipt
            (sl_records_pointer, type_of_receipt, reference_no, transaction_date, payor)
        VALUES
            ((SELECT pointer FROM main_nlrc_db.sl_records WHERE docket_number = @d LIMIT 1),
             @type, @ref, @date, @pay);"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmdExists As New MySqlCommand(sqlExists, conn),
              cmdInsert As New MySqlCommand(sqlInsert, conn)

                conn.Open()

                ' duplicate check
                cmdExists.Parameters.Add("@ref", MySqlDbType.VarChar, 100).Value = refNo.Trim()
                Dim isDup As Boolean = (Convert.ToInt32(cmdExists.ExecuteScalar()) = 1)
                If isDup Then
                    System.Windows.Forms.MessageBox.Show("Reference Number already exists. Please provide a unique Reference Number.",
                    "Duplicate", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return False
                End If

                ' insert
                cmdInsert.Parameters.Add("@d", MySqlDbType.VarChar, 100).Value = docket.Trim()
                cmdInsert.Parameters.Add("@type", MySqlDbType.VarChar, 50).Value = receiptType.Trim()
                cmdInsert.Parameters.Add("@ref", MySqlDbType.VarChar, 100).Value = refNo.Trim()
                cmdInsert.Parameters.Add("@date", MySqlDbType.Date).Value = dt.Date  ' store as DATE; use DateTime if column is DATETIME
                cmdInsert.Parameters.Add("@pay", MySqlDbType.VarChar, 200).Value = pay.Trim()

                Dim rows As Integer = cmdInsert.ExecuteNonQuery()
                If rows <= 0 Then
                    System.Windows.Forms.MessageBox.Show("Insert failed (no rows affected).",
                    "Save", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return False
                End If
            End Using

            System.Windows.Forms.MessageBox.Show("Receipt saved successfully.",
            "Save", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return True

        Catch ex As MySqlException
            ' Handle missing docket (subquery returning NULL) / FK issues
            System.Windows.Forms.MessageBox.Show("Database error while saving receipt: " & ex.Message,
            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Catch ex As Exception
            System.Windows.Forms.MessageBox.Show("Unexpected error while saving receipt: " & ex.Message,
            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

        Return False
    End Function

    ' P/Invoke for right text margin inside textbox
    Private Const EM_SETMARGINS As Integer = &HD3
    Private Const EC_RIGHTMARGIN As Integer = &H2
    <System.Runtime.InteropServices.DllImport("user32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Auto)>
    Private Shared Function SendMessage(hWnd As IntPtr, msg As Integer, wParam As Integer, lParam As Integer) As IntPtr
    End Function

    ' Double-buffer a control (helps when using background images)
    Private Sub SetDoubleBuffered(ctrl As Control, enabled As Boolean)
        Dim pi = GetType(Control).GetProperty("DoubleBuffered",
        Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic)
        If pi IsNot Nothing Then pi.SetValue(ctrl, enabled, Nothing)
    End Sub

    Private Sub btnAddTransaction_Click(sender As Object, e As EventArgs) Handles btnAddTransaction.Click
        If Not String.IsNullOrWhiteSpace(lblCaseNo1.Text) Then
            SetCurrentDocket(lblCaseNo1.Text)    ' ensure _currentDocket is set
        End If
        UpdateRefs()
        TabControl1.SelectedTab = tpAddTransaction
        ' optional: refresh any combos on add tab that need the docket
        RefreshReferenceCombosForCurrentDocket()
    End Sub
    Private Sub btnAddUser_Click(sender As Object, e As EventArgs) Handles btnAddUser.Click
        TabControl1.SelectedTab = tpAddUser
    End Sub

    Private Sub btnLogout_Click(sender As Object, e As EventArgs) Handles btnLogout.Click
        Dim frm As New Login()
        frm.Show()
        Me.Close()
    End Sub
    Private Sub RefreshCurrent()
        If String.IsNullOrWhiteSpace(_currentDocket) Then Exit Sub
        LoadTransactionsForDocket(_currentDocket)                 ' reload grid
        LoadReferenceNumberUnbound(GetReferenceNo())              ' reload both combos
    End Sub

    Private Sub btnAward_Click(sender As Object, e As EventArgs) Handles btnAward.Click
        ' ---- 0) Presence-only validation (no content/format checks) ----
        Dim seriesTxt = tbSeries1.Text.Trim()
        Dim docketTxt = tbCaseNumber.Text.Trim()
        Dim refNoTxt = tbReferenceNo.Text.Trim()
        Dim payorTxt = tbPayor3.Text.Trim()
        Dim collTypeTxt = cmbCollectionType.Text.Trim()
        Dim currencyTxt = cmbCurrencyType.Text.Trim()
        Dim amtTxt = tbAmount.Text.Trim()
        Dim convTxt = tbConversionRate.Text.Trim()

        Dim missing As New List(Of String)
        If seriesTxt = "" Then missing.Add("• Series")
        If docketTxt = "" Then missing.Add("• Docket Number")
        If refNoTxt = "" Then missing.Add("• Reference Number")
        If payorTxt = "" Then missing.Add("• Payor")
        If collTypeTxt = "" OrElse collTypeTxt.StartsWith("--") Then missing.Add("• Collection Type")
        If currencyTxt = "" OrElse currencyTxt.StartsWith("--") Then missing.Add("• Currency Type")
        If amtTxt = "" Then missing.Add("• Amount")
        If convTxt = "" Then missing.Add("• Conversion Rate")

        If missing.Count > 0 Then
            MessageBox.Show("Please complete the following fields:" & Environment.NewLine &
                        String.Join(Environment.NewLine, missing),
                        "Missing Input", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' Optional: duplicate reference check
        If ReferenceExists(refNoTxt) Then
            MessageBox.Show("Reference Number already exists. Please enter a unique Reference Number.",
                        "Duplicate Reference", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' ---- NEW: confirmation prompt before proceeding ----
        Dim summary As String =
$"Series: {seriesTxt}
Docket No.: {docketTxt}
Reference No.: {refNoTxt}
Transaction Date: {dtpTransactionDate.Value:MM-dd-yyyy}
Payor: {payorTxt}
Collection Type: {collTypeTxt}
Amount: {amtTxt}
Currency: {currencyTxt}
Conversion Rate: {convTxt}"

        Dim confirm = MessageBox.Show(
        "Are you sure you want to save this AWARD with the following details?" &
        Environment.NewLine & Environment.NewLine & summary,
        "Confirm Save", MessageBoxButtons.YesNo, MessageBoxIcon.Question)

        If confirm <> DialogResult.Yes Then Exit Sub

        ' ---- Progress dialog ----
        Dim pf As New Form With {
        .Text = "Saving…",
        .FormBorderStyle = FormBorderStyle.FixedDialog,
        .ControlBox = False,
        .StartPosition = FormStartPosition.CenterParent,
        .ClientSize = New Size(360, 90),
        .ShowInTaskbar = False
    }
        Dim lbl As New Label With {.AutoSize = False, .Text = "Starting…", .Dock = DockStyle.Top, .Height = 40, .TextAlign = ContentAlignment.MiddleLeft}
        Dim pb As New ProgressBar With {.Dock = DockStyle.Bottom, .Height = 20, .Minimum = 0, .Maximum = 100, .Style = ProgressBarStyle.Continuous}
        pf.Controls.Add(lbl) : pf.Controls.Add(pb)
        pf.Show() : pf.Refresh()

        Dim recordsPtr As Long = 0
        Dim receiptPtr As Long = 0
        Dim txnTypePtr As Long = 0

        Try
            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()
                Using tx = conn.BeginTransaction()

                    ' ---- Step 1: sl_records ----
                    UpdateProgress(lbl, pb, "Step 1/3: Creating record in SL…", 10)
                    Using cmd As New MySqlCommand("
                    INSERT INTO main_nlrc_db.sl_records
                        (series, docket_number, case_id, docket_id, created_by)
                    VALUES
                        (@series, @docket, 
                         (SELECT case_id  FROM ects.cases WHERE docket_number = @docket LIMIT 1),
                         (SELECT docket_id FROM ects.cases WHERE docket_number = @docket LIMIT 1),
                         @createdBy);", conn, tx)
                        cmd.Parameters.Add("@series", MySqlDbType.VarChar, 100).Value = seriesTxt
                        cmd.Parameters.Add("@docket", MySqlDbType.VarChar, 100).Value = docketTxt
                        cmd.Parameters.Add("@createdBy", MySqlDbType.Int32).Value = AppSession.Pointer
                        cmd.ExecuteNonQuery()
                    End Using
                    Using cmdId As New MySqlCommand("SELECT LAST_INSERT_ID();", conn, tx)
                        recordsPtr = Convert.ToInt64(cmdId.ExecuteScalar())
                    End Using
                    If recordsPtr <= 0 Then Throw New Exception("Failed to get sl_records pointer.")
                    UpdateProgress(lbl, pb, "Step 1/3: SL record created.", 33)

                    ' transaction_type_pointer by name
                    Using cmdTxnType As New MySqlCommand("
                    SELECT pointer 
                    FROM main_nlrc_db.sl_transaction_type
                    WHERE transaction_name = @name LIMIT 1;", conn, tx)
                        cmdTxnType.Parameters.Add("@name", MySqlDbType.VarChar, 100).Value = collTypeTxt
                        Dim obj = cmdTxnType.ExecuteScalar()
                        If obj Is Nothing OrElse obj Is DBNull.Value Then
                            Throw New Exception("Collection Type not found: " & collTypeTxt)
                        End If
                        txnTypePtr = Convert.ToInt64(obj)
                    End Using

                    ' ---- Step 2a: sl_receipt ----
                    UpdateProgress(lbl, pb, "Step 2/3: Saving receipt…", 45)
                    Using cmd As New MySqlCommand("
                    INSERT INTO main_nlrc_db.sl_receipt
                        (sl_records_pointer, type_of_receipt, reference_no, transaction_date, payor, created_by)
                    VALUES
                        (@recPtr, 'Order of Payment', @refNo, @txDate, @payor, @createdBy);", conn, tx)
                        cmd.Parameters.Add("@recPtr", MySqlDbType.Int64).Value = recordsPtr
                        cmd.Parameters.Add("@refNo", MySqlDbType.VarChar, 100).Value = refNoTxt
                        cmd.Parameters.Add("@txDate", MySqlDbType.Date).Value = dtpTransactionDate.Value.Date
                        cmd.Parameters.Add("@payor", MySqlDbType.VarChar, 200).Value = payorTxt
                        cmd.Parameters.Add("@createdBy", MySqlDbType.Int32).Value = AppSession.Pointer
                        cmd.ExecuteNonQuery()
                    End Using
                    Using cmdId As New MySqlCommand("SELECT LAST_INSERT_ID();", conn, tx)
                        receiptPtr = Convert.ToInt64(cmdId.ExecuteScalar())
                    End Using
                    If receiptPtr <= 0 Then Throw New Exception("Failed to get sl_receipt pointer.")
                    UpdateProgress(lbl, pb, "Step 2/3: Receipt saved.", 66)

                    ' ---- Step 2b: sl_transactions ----
                    UpdateProgress(lbl, pb, "Step 3/3: Saving transaction…", 80)
                    Using cmd As New MySqlCommand("
                    INSERT INTO main_nlrc_db.sl_transactions
                        (type, sl_records_pointer, transaction_type_pointer, sl_receipt_pointer, amount, currency_type, conversion_rate, created_by)
                    VALUES
                        ('AWARD', @recPtr, @txnTypePtr, @receiptPtr, @amt, @ccy, @conv, @createdBy);", conn, tx)
                        cmd.Parameters.Add("@recPtr", MySqlDbType.Int64).Value = recordsPtr
                        cmd.Parameters.Add("@txnTypePtr", MySqlDbType.Int64).Value = txnTypePtr
                        cmd.Parameters.Add("@receiptPtr", MySqlDbType.Int64).Value = receiptPtr
                        cmd.Parameters.Add("@amt", MySqlDbType.VarChar, 50).Value = amtTxt   ' presence-only
                        cmd.Parameters.Add("@ccy", MySqlDbType.VarChar, 10).Value = currencyTxt
                        cmd.Parameters.Add("@conv", MySqlDbType.VarChar, 50).Value = convTxt
                        cmd.Parameters.Add("@createdBy", MySqlDbType.Int32).Value = AppSession.Pointer
                        cmd.ExecuteNonQuery()
                    End Using

                    tx.Commit()
                End Using
            End Using

            UpdateProgress(lbl, pb, "Done.", 100)
            MessageBox.Show("Award saved successfully.", "Saved", MessageBoxButtons.OK, MessageBoxIcon.Information)

            ' ---- NEW: refresh dvgRecords after insert ----
            RefreshDvgRecords()

            ' (optional) also refresh the current docket's transactions/combos if you use that view
            RefreshCurrent()

            TabControl1.SelectedTab = tpRecords

        Catch ex As MySqlException
            MessageBox.Show("Database error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Catch ex As Exception
            MessageBox.Show("Unexpected error: " & ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Finally
            pf.Close()
            pf.Dispose()
        End Try
    End Sub

    Private Sub RefreshDvgRecords()
        Try
            LoadAwardsIntoGrid()
        Catch ex As Exception
            System.Windows.Forms.MessageBox.Show("Failed to refresh records: " & ex.Message,
                                             "Refresh",
                                             System.Windows.Forms.MessageBoxButtons.OK,
                                             System.Windows.Forms.MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub UpdateProgress(lbl As Label, pb As ProgressBar, status As String, value As Integer)
        lbl.Text = status
        If value < pb.Minimum Then value = pb.Minimum
        If value > pb.Maximum Then value = pb.Maximum
        pb.Value = value
        lbl.Refresh()
        pb.Refresh()
        Application.DoEvents()
    End Sub

    Private Function ReferenceExists(refNo As String) As Boolean
        Const sql As String = "SELECT EXISTS(SELECT 1 FROM main_nlrc_db.sl_receipt WHERE reference_no = @r) AS x;"
        Try
            Using conn As New MySqlConnection(ms_connection2),
                  cmd As New MySqlCommand(sql, conn)
                cmd.Parameters.Add("@r", MySqlDbType.VarChar, 100).Value = refNo.Trim()
                conn.Open()
                Return Convert.ToInt32(cmd.ExecuteScalar()) = 1
            End Using
        Catch
            Return False ' on error, let the main flow handle it
        End Try
    End Function

    Private Sub btnAdd1_Click(sender As Object, e As EventArgs) Handles btnAdd1.Click
        ' --- Resolve the docket (from label or state) ---
        Dim docketTxt As String = If(lblCaseNo1 IsNot Nothing, lblCaseNo1.Text.Trim(), "")
        If String.IsNullOrWhiteSpace(docketTxt) AndAlso Not String.IsNullOrWhiteSpace(_currentDocket) Then
            docketTxt = _currentDocket.Trim()
        End If

        ' --- Gather inputs (presence-only requirement) ---
        Dim typeTxt = cmbTransactionType.Text.Trim()
        Dim txnNameTxt = cmbTransactionName.Text.Trim()
        Dim refNoTxt = cmbReferenceNo.Text.Trim()
        Dim amtTxt = tbAmount1.Text.Trim()
        Dim ccyTxt = cmbCurrencyType1.Text.Trim()
        Dim convTxt = tbConversionRate1.Text.Trim()
        Dim bscTxt = tbBankServiceCharge.Text.Trim() ' optional

        ' NEW: adjustment flag (1 checked, 0 unchecked)
        Dim adjVal As Integer = If(cbAdjustmentAddTransaction.Checked, 1, 0)

        ' --- Required: all must be non-empty (except bank service charge) ---
        If String.IsNullOrWhiteSpace(docketTxt) OrElse
       String.IsNullOrWhiteSpace(typeTxt) OrElse
       String.IsNullOrWhiteSpace(txnNameTxt) OrElse
       String.IsNullOrWhiteSpace(refNoTxt) OrElse
       String.IsNullOrWhiteSpace(amtTxt) OrElse
       String.IsNullOrWhiteSpace(ccyTxt) OrElse
       String.IsNullOrWhiteSpace(convTxt) Then

            MessageBox.Show("All required fields must be filled.", "Required",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' --- confirmation prompt ---
        Dim summary As New System.Text.StringBuilder()
        summary.AppendLine($"Docket No.: {docketTxt}")
        summary.AppendLine($"Type: {typeTxt}")
        summary.AppendLine($"Transaction Name: {txnNameTxt}")
        summary.AppendLine($"Reference No.: {refNoTxt}")
        summary.AppendLine($"Amount: {amtTxt}")
        summary.AppendLine($"Currency: {ccyTxt}")
        summary.AppendLine($"Conversion Rate: {convTxt}")
        If Not String.IsNullOrWhiteSpace(bscTxt) Then summary.AppendLine($"Bank Service Charge: {bscTxt}")
        summary.AppendLine($"Adjustment: {If(adjVal = 1, "Checked", "Unchecked")}")

        Dim confirm = MessageBox.Show(
        "Are you sure you want to add this transaction with the following details?" &
        Environment.NewLine & Environment.NewLine & summary.ToString(),
        "Confirm Add Transaction",
        MessageBoxButtons.YesNo,
        MessageBoxIcon.Question
    )
        If confirm <> DialogResult.Yes Then Exit Sub

        ' --- Insert (parameters + subqueries for pointers) ---
        Const sql As String = "
    INSERT INTO main_nlrc_db.sl_transactions
    (type, sl_records_pointer, transaction_type_pointer, sl_receipt_pointer,
     amount, currency_type, conversion_rate, bank_service_charge, is_adjustment, created_by)
    VALUES
    (
     @type,
     (SELECT pointer
      FROM main_nlrc_db.sl_records
      WHERE docket_number = @docket
      LIMIT 1),

     (SELECT pointer
      FROM main_nlrc_db.sl_transaction_type
      WHERE TRIM(transaction_name) COLLATE utf8mb4_general_ci
            = TRIM(@txnName)       COLLATE utf8mb4_general_ci
      ORDER BY pointer
      LIMIT 1),

     (SELECT pointer
      FROM main_nlrc_db.sl_receipt
      WHERE reference_no = @refNo
      LIMIT 1),

     @amt, @ccy, @conv, @bsc, @adj, @createdBy
    );"

        Try
            Using conn As New MySqlConnection(ms_connection2),
              cmd As New MySqlCommand(sql, conn)

                cmd.Parameters.Add("@type", MySqlDbType.VarChar, 50).Value = typeTxt
                cmd.Parameters.Add("@docket", MySqlDbType.VarChar, 100).Value = docketTxt
                cmd.Parameters.Add("@txnName", MySqlDbType.VarChar, 150).Value = txnNameTxt
                cmd.Parameters.Add("@refNo", MySqlDbType.VarChar, 100).Value = refNoTxt
                cmd.Parameters.Add("@createdBy", MySqlDbType.Int32).Value = AppSession.Pointer

                ' Presence-only: send as strings; DB will coerce/validate
                cmd.Parameters.Add("@amt", MySqlDbType.VarChar, 50).Value = amtTxt
                cmd.Parameters.Add("@ccy", MySqlDbType.VarChar, 10).Value = ccyTxt
                cmd.Parameters.Add("@conv", MySqlDbType.VarChar, 50).Value = convTxt

                If String.IsNullOrWhiteSpace(bscTxt) Then
                    cmd.Parameters.Add("@bsc", MySqlDbType.VarChar).Value = DBNull.Value
                Else
                    cmd.Parameters.Add("@bsc", MySqlDbType.VarChar, 50).Value = bscTxt
                End If

                ' NEW: is_adjustment
                cmd.Parameters.Add("@adj", MySqlDbType.Int32).Value = adjVal

                conn.Open()
                cmd.ExecuteNonQuery()
            End Using

            MessageBox.Show("Transaction added.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
            RefreshCurrent()
            RefreshDvgRecords()
            TabControl1.SelectedTab = tpTransaction

        Catch ex As MySqlException
            MessageBox.Show("Database error while adding transaction: " & ex.Message,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        Catch ex As Exception
            MessageBox.Show("Unexpected error while adding transaction: " & ex.Message,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub btnUpdateTransaction_Click(sender As Object, e As EventArgs) Handles btnUpdateTransaction.Click
        Dim p = _currentTxnPtr
        If p <= 0 Then
            MessageBox.Show("No transaction selected.", "Update", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' NEW values from the Update tab (presence-only)
        Dim nType = cmbTransactionType1.Text.Trim()
        Dim nTxnName = cmbTransactionName1.Text.Trim()
        Dim nRef = cmbReferenceNo1.Text.Trim()
        Dim nAmt = tbAmount2.Text.Trim()
        Dim nCcy = cmbCurrencyType2.Text.Trim()
        Dim nConv = tbConversionRate2.Text.Trim()
        Dim nBsc = tbBankServiceCharge1.Text.Trim()

        ' NEW: adjustment flag
        Dim nAdj As Integer = If(cbAdjustmentUpdateTransaction.Checked, 1, 0)

        If String.IsNullOrWhiteSpace(nType) OrElse
       String.IsNullOrWhiteSpace(nTxnName) OrElse
       String.IsNullOrWhiteSpace(nRef) OrElse
       String.IsNullOrWhiteSpace(nAmt) OrElse
       String.IsNullOrWhiteSpace(nCcy) OrElse
       String.IsNullOrWhiteSpace(nConv) Then
            MessageBox.Show("All required fields must be filled.", "Required", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Exit Sub
        End If

        ' Load OLD values, show changes, confirm, then UPDATE
        Const sqlSelect As String = "
    SELECT tr.type, tt.transaction_name, rc.reference_no,
           tr.amount, tr.currency_type, tr.conversion_rate, tr.bank_service_charge,
           IFNULL(tr.is_adjustment, 0) AS is_adjustment
    FROM main_nlrc_db.sl_transactions tr
    LEFT JOIN main_nlrc_db.sl_transaction_type tt ON tt.pointer = tr.transaction_type_pointer
    LEFT JOIN main_nlrc_db.sl_receipt rc ON rc.pointer = tr.sl_receipt_pointer
    WHERE tr.pointer = @p
    LIMIT 1;"

        Const sqlUpdate As String = "
    UPDATE main_nlrc_db.sl_transactions
    SET
        `type` = @type,
        `transaction_type_pointer` = (SELECT pointer FROM main_nlrc_db.sl_transaction_type WHERE transaction_name = @txnName LIMIT 1),
        `sl_receipt_pointer`      = (SELECT pointer FROM main_nlrc_db.sl_receipt         WHERE reference_no   = @refNo   LIMIT 1),
        `amount` = @amt,
        `currency_type` = @ccy,
        `conversion_rate` = @conv,
        `bank_service_charge` = @bsc,
        `is_adjustment` = @adj
    WHERE pointer = @p;"

        Try
            Using conn As New MySqlConnection(ms_connection2)
                conn.Open()

                ' --- fetch old ---
                Dim oType = "", oTxnName = "", oRef = "", oAmt = "", oCcy = "", oConv = "", oBsc = ""
                Dim oAdj As Integer = 0

                Using cmd As New MySqlCommand(sqlSelect, conn)
                    cmd.Parameters.Add("@p", MySqlDbType.Int32).Value = p
                    Using r = cmd.ExecuteReader()
                        If r.Read() Then
                            oType = If(TryCast(r(0), String), "").Trim()
                            oTxnName = If(TryCast(r(1), String), "").Trim()
                            oRef = If(TryCast(r(2), String), "").Trim()
                            oAmt = Convert.ToString(r(3)).Trim()
                            oCcy = If(TryCast(r(4), String), "").Trim()
                            oConv = Convert.ToString(r(5)).Trim()
                            oBsc = Convert.ToString(r(6)).Trim()
                            oAdj = If(IsDBNull(r(7)), 0, Convert.ToInt32(r(7)))
                        Else
                            MessageBox.Show("Transaction not found.", "Update", MessageBoxButtons.OK, MessageBoxIcon.Error)
                            Exit Sub
                        End If
                    End Using
                End Using

                ' --- build simple change list ---
                Dim diffs As New List(Of String)
                If oType <> nType Then diffs.Add($"Type: {oType} → {nType}")
                If oTxnName <> nTxnName Then diffs.Add($"Transaction Name: {oTxnName} → {nTxnName}")
                If oRef <> nRef Then diffs.Add($"Reference No.: {oRef} → {nRef}")
                If oAmt <> nAmt Then diffs.Add($"Amount: {oAmt} → {nAmt}")
                If oCcy <> nCcy Then diffs.Add($"Currency: {oCcy} → {nCcy}")
                If oConv <> nConv Then diffs.Add($"Conversion Rate: {oConv} → {nConv}")
                If oBsc <> nBsc Then diffs.Add($"Bank Service Charge: {oBsc} → {nBsc}")

                Dim oAdjText As String = If(oAdj = 1, "Checked", "Unchecked")
                Dim nAdjText As String = If(nAdj = 1, "Checked", "Unchecked")
                If oAdj <> nAdj Then diffs.Add($"Adjustment: {oAdjText} → {nAdjText}")

                If diffs.Count = 0 Then
                    MessageBox.Show("No changes detected.", "Update", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Exit Sub
                End If

                Dim confirm = MessageBox.Show(
                "Apply the following changes?" & Environment.NewLine &
                String.Join(Environment.NewLine, diffs),
                "Confirm Update", MessageBoxButtons.YesNo, MessageBoxIcon.Question)

                If confirm <> DialogResult.Yes Then Exit Sub

                ' --- update ---
                Using cmd As New MySqlCommand(sqlUpdate, conn)
                    cmd.Parameters.Add("@type", MySqlDbType.VarChar, 50).Value = nType
                    cmd.Parameters.Add("@txnName", MySqlDbType.VarChar, 150).Value = nTxnName
                    cmd.Parameters.Add("@refNo", MySqlDbType.VarChar, 100).Value = nRef

                    ' presence-only as requested (kept as VarChar)
                    cmd.Parameters.Add("@amt", MySqlDbType.VarChar, 50).Value = nAmt

                    cmd.Parameters.Add("@ccy", MySqlDbType.VarChar, 10).Value = nCcy
                    cmd.Parameters.Add("@conv", MySqlDbType.VarChar, 50).Value = nConv

                    If String.IsNullOrWhiteSpace(nBsc) Then
                        cmd.Parameters.Add("@bsc", MySqlDbType.VarChar).Value = DBNull.Value
                    Else
                        cmd.Parameters.Add("@bsc", MySqlDbType.VarChar, 50).Value = nBsc
                    End If

                    cmd.Parameters.Add("@adj", MySqlDbType.Int32).Value = nAdj
                    cmd.Parameters.Add("@p", MySqlDbType.Int32).Value = p

                    Dim rows = cmd.ExecuteNonQuery()
                    If rows <= 0 Then
                        MessageBox.Show("No rows updated. The record may have changed or been removed.",
                                "Update", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Exit Sub
                    End If
                End Using
            End Using

            MessageBox.Show("Transaction updated.", "Update", MessageBoxButtons.OK, MessageBoxIcon.Information)
            RefreshCurrent()
            RefreshDvgRecords()
            TabControl1.SelectedTab = tpTransaction

        Catch ex As MySqlException
            MessageBox.Show("Database error while updating: " & ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error)
        Catch ex As Exception
            MessageBox.Show("Unexpected error while updating: " & ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub
    Private Sub LoadRecordsPage(page As Integer)
        If page < 1 Then page = 1

        Dim totalRows As Long = 0
        Try
            Using conn As New MySql.Data.MySqlClient.MySqlConnection(ms_connection2)
                conn.Open()

                ' Total count
                Using cmdCnt As New MySql.Data.MySqlClient.MySqlCommand("
                SELECT COUNT(*) FROM main_nlrc_db.sl_award;", conn)
                    totalRows = Convert.ToInt64(cmdCnt.ExecuteScalar())
                End Using

                _recordsTotalPages = Math.Max(1, CInt(Math.Ceiling(totalRows / CDbl(PAGE_SIZE))))
                If page > _recordsTotalPages Then page = _recordsTotalPages

                Dim skip As Integer = (page - 1) * PAGE_SIZE

                ' Page query (adjust ORDER BY to your key; using docket_number for example)
                Const sqlPage As String = "
                SELECT *
                FROM main_nlrc_db.sl_award
                ORDER BY docket_number
                LIMIT @take OFFSET @skip;"

                Dim dt As New DataTable()
                Using da As New MySql.Data.MySqlClient.MySqlDataAdapter(sqlPage, conn)
                    da.SelectCommand.Parameters.Add("@take", MySql.Data.MySqlClient.MySqlDbType.Int32).Value = PAGE_SIZE
                    da.SelectCommand.Parameters.Add("@skip", MySql.Data.MySqlClient.MySqlDbType.Int32).Value = skip
                    da.Fill(dt)
                End Using

                dvgRecords.DataSource = dt
                _recordsPage = page

                ' reflect page #
                If tbRecordPage IsNot Nothing Then tbRecordPage.Text = _recordsPage.ToString()

                UpdateRecordPagerUI()
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading Records page: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub UpdateRecordPagerUI()
        btnRecordPrev.Enabled = (_recordsPage > 1)
        btnRecordNext.Enabled = (_recordsPage < _recordsTotalPages)
        ' Optional: show "(page X of Y)" somewhere if you have a label
        ' lblRecordPages.Text = $"{_recordsPage} / {_recordsTotalPages}"
    End Sub
    Private Sub LoadUsersPage(page As Integer)
        If page < 1 Then page = 1

        Dim totalRows As Long = 0
        Try
            Using conn As New MySql.Data.MySqlClient.MySqlConnection(ms_connection2)
                conn.Open()

                ' Total count (respect your filter)
                Using cmdCnt As New MySql.Data.MySqlClient.MySqlCommand("
                SELECT COUNT(*)
                FROM main_nlrc_db.M_UserAccounts
                WHERE UAModule IN ('SLS','SLV','SLE');", conn)
                    totalRows = Convert.ToInt64(cmdCnt.ExecuteScalar())
                End Using

                _usersTotalPages = Math.Max(1, CInt(Math.Ceiling(totalRows / CDbl(PAGE_SIZE))))
                If page > _usersTotalPages Then page = _usersTotalPages

                Dim skip As Integer = (page - 1) * PAGE_SIZE

                Const sqlPage As String = "
                SELECT *
                FROM main_nlrc_db.M_UserAccounts
                WHERE UAModule IN ('SLS','SLV','SLE')
                ORDER BY UAUsername
                LIMIT @take OFFSET @skip;"

                Dim dt As New DataTable()
                Using da As New MySql.Data.MySqlClient.MySqlDataAdapter(sqlPage, conn)
                    da.SelectCommand.Parameters.Add("@take", MySql.Data.MySqlClient.MySqlDbType.Int32).Value = PAGE_SIZE
                    da.SelectCommand.Parameters.Add("@skip", MySql.Data.MySqlClient.MySqlDbType.Int32).Value = skip
                    da.Fill(dt)
                End Using

                dvgUser.DataSource = dt
                _usersPage = page

                If tbUserPage IsNot Nothing Then tbUserPage.Text = _usersPage.ToString()

                UpdateUserPagerUI()
            End Using

        Catch ex As Exception
            MessageBox.Show("Error loading Users page: " & ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub UpdateUserPagerUI()
        btnUserPrev.Enabled = (_usersPage > 1)
        btnUserNext.Enabled = (_usersPage < _usersTotalPages)
        ' Optional: lblUserPages.Text = $"{_usersPage} / {_usersTotalPages}"
    End Sub


    Private Sub btnTransaction_Click(sender As Object, e As EventArgs) Handles btnTransaction.Click, btnCancel1.Click, btnCancel.Click
        TabControl1.SelectedTab = tpTransaction
    End Sub

    Private Sub btnCancel2_Click(sender As Object, e As EventArgs) Handles btnCancel2.Click
        TabControl1.SelectedTab = tpRecords
        LoadAwardsIntoGrid()
    End Sub

    Private Sub lblWelcome_Click(sender As Object, e As EventArgs) Handles lblWelcome.Click
        TabControl1.SelectedTab = tpProfile
    End Sub
    Private Sub btnRefresh1_Click(sender As Object, e As EventArgs) Handles btnRefresh1.Click
        LoadAwardsIntoGrid()
        tbSearch.Clear()
    End Sub

    Private Sub btnDashboard_Click(sender As Object, e As EventArgs) Handles btnDashboard.Click
        TabControl1.SelectedTab = tpDashboard
    End Sub

    Private Sub btnRecords1_Click(sender As Object, e As EventArgs) Handles btnRecords1.Click, btnRecords2.Click, btnBackRecords.Click
        TabControl1.SelectedTab = tpRecords
        LoadAwardsIntoGrid()
    End Sub

    Private Sub btnOOP_Click(sender As Object, e As EventArgs) Handles btnOOP.Click
        TabControl1.SelectedTab = tpOOP
    End Sub

    Private Sub btnUser_Click(sender As Object, e As EventArgs) Handles btnUser.Click
        TabControl1.SelectedTab = tpUser
    End Sub

    ' ====== Printing fields ======
    Private WithEvents _printDoc As New Printing.PrintDocument()
    Private _preview As New PrintPreviewDialog()
    Private _rows As New List(Of LedgerRow)
    Private _printRowIndex As Integer = 0
    Private _pageNumber As Integer = 0

    Private Class LedgerRow
        Public Property TxnDate As String
        Public Property Particulars As String
        Public Property RefNo As String
        Public Property Debit As String
        Public Property Credit As String
        Public Property Balance As String
    End Class

    ' Build printable rows from your grid
    Private Sub _printDoc_PrintPage(sender As Object, e As Printing.PrintPageEventArgs) Handles _printDoc.PrintPage
        Dim g = e.Graphics
        g.PageUnit = GraphicsUnit.Display

        ' Strictly use the margin rect (preview == paper)
        Dim L As Integer = e.MarginBounds.Left
        Dim T As Integer = e.MarginBounds.Top
        Dim R As Integer = e.MarginBounds.Right
        Dim B As Integer = e.MarginBounds.Bottom
        Dim W As Integer = e.MarginBounds.Width

        ' Fonts (balanced sizes to avoid crowding)
        Dim fTiny As New Font("Arial", 9, FontStyle.Regular)
        Dim fTop As New Font("Arial", 9, FontStyle.Bold)
        Dim fTopBold As New Font("Arial", 10, FontStyle.Bold)
        Dim fTitle As New Font("Arial", 16, FontStyle.Bold)
        Dim fBold As New Font("Arial", 10, FontStyle.Bold)
        Dim fCell As New Font("Arial", 9, FontStyle.Regular)
        Dim fLBP As New Font("Arial", 14, FontStyle.Bold)

        ' ---- Top strip (tighter to top/left) ----
        Dim y As Integer = T                       ' start exactly at top margin
        g.DrawString("Accounting Form No. 78", fTop, Brushes.Black, L, y)

        Dim slText As String = $"LBP (UCPB) - {tbSeries.Text.Trim()}"
        Dim szSL = g.MeasureString(slText, fLBP)
        g.DrawString(slText, fLBP, Brushes.Black, R - szSL.Width, y)

        ' Title (smaller vertical gap)
        y += CInt(g.MeasureString("X", fTop).Height) + 4
        Dim title As String = "SUBSIDIARY LEDGER"
        Dim szTitle = g.MeasureString(title, fTitle)
        g.DrawString(title, fTitle, Brushes.Black, L + (W - szTitle.Width) \ 2, y)

        ' ---- Entity box (pulled up slightly) ----
        y += CInt(szTitle.Height) + 8
        Dim boxH As Integer = 92
        Dim boxRect As New Rectangle(L, y, W, boxH)
        g.DrawRectangle(Pens.Black, boxRect)

        ' Inside the box: two columns
        Dim leftColX As Integer = L + 8
        Dim rightColX As Integer = L + CInt(W * 0.62)   ' push right column farther right
        Dim lh As Integer = CInt(g.MeasureString("X", fBold).Height) + 2
        Dim lineY As Integer = y + 6

        g.DrawString("Entity Name : ", fBold, Brushes.Black, leftColX, lineY)
        g.DrawString(tbNLRC.Text.Trim(), fBold, Brushes.Black, leftColX + 100, lineY)
        g.DrawString("Fund Cluster : ", fBold, Brushes.Black, rightColX, lineY)
        g.DrawString(tbFundCluster.Text.Trim(), fBold, Brushes.Black, rightColX + 110, lineY)

        lineY += lh
        g.DrawString("Account of : ", fBold, Brushes.Black, leftColX, lineY)
        g.DrawString(tbPayor2.Text.Trim(), fBold, Brushes.Black, leftColX + 100, lineY)
        g.DrawString("Account Code", fBold, Brushes.Black, rightColX, lineY)

        lineY += lh
        g.DrawString("Case No  : ", fBold, Brushes.Black, leftColX, lineY)
        g.DrawString(tbCaseNumber1.Text.Trim(), fBold, Brushes.Black, leftColX + 100, lineY)
        g.DrawString("GL : ", fBold, Brushes.Black, rightColX, lineY)
        g.DrawString(tbAccountCode.Text.Trim(), fBold, Brushes.Black, rightColX + 30, lineY)

        lineY += lh
        g.DrawString("Complainant : ", fBold, Brushes.Black, leftColX, lineY)
        g.DrawString(tbComplainant.Text.Trim(), fBold, Brushes.Black, leftColX + 100, lineY)
        g.DrawString("SL : ", fBold, Brushes.Black, rightColX, lineY)
        g.DrawString(tbSeries.Text.Trim(), fBold, Brushes.Black, rightColX + 30, lineY)

        ' ---- Table header (reduced gap) ----
        y = boxRect.Bottom + 8
        Dim rowH As Integer = 22

        ' Percent widths so they always fit the margin width
        Dim wDate As Integer = CInt(W * 0.15)
        Dim wPart As Integer = CInt(W * 0.25)
        Dim wRef As Integer = CInt(W * 0.2)
        Dim wDebit As Integer = CInt(W * 0.125)
        Dim wCredit As Integer = CInt(W * 0.125)
        Dim wBalance As Integer = W - (wDate + wPart + wRef + wDebit + wCredit)

        Dim x As Integer = L
        g.DrawRectangle(Pens.Black, New Rectangle(L, y, W, rowH))

        Dim colRects = New Rectangle() {
        New Rectangle(x, y, wDate, rowH),
        New Rectangle(x + wDate, y, wPart, rowH),
        New Rectangle(x + wDate + wPart, y, wRef, rowH),
        New Rectangle(x + wDate + wPart + wRef, y, wDebit, rowH),
        New Rectangle(x + wDate + wPart + wRef + wDebit, y, wCredit, rowH),
        New Rectangle(x + wDate + wPart + wRef + wDebit + wCredit, y, wBalance, rowH)
    }

        Dim headers = {"Date", "Particulars", "Reference No.", "Debit", "Credit", "Balance"}
        For i = 0 To colRects.Length - 1
            g.DrawRectangle(Pens.Black, colRects(i))
            TextCentered(g, headers(i), fBold, Brushes.Black, colRects(i))
        Next
        y += rowH

        ' ---- Body rows with paging ----
        _pageNumber += 1
        While _printRowIndex < _rows.Count
            If y + rowH > B - 40 Then Exit While

            Dim row As LedgerRow = _rows(_printRowIndex)

            Dim rDate As New Rectangle(L, y, wDate, rowH)
            Dim rPart As New Rectangle(L + wDate, y, wPart, rowH)
            Dim rRef As New Rectangle(rPart.Right, y, wRef, rowH)
            Dim rDeb As New Rectangle(rRef.Right, y, wDebit, rowH)
            Dim rCre As New Rectangle(rDeb.Right, y, wCredit, rowH)
            Dim rBal As New Rectangle(rCre.Right, y, wBalance, rowH)

            g.DrawRectangle(Pens.Black, rDate)
            g.DrawRectangle(Pens.Black, rPart)
            g.DrawRectangle(Pens.Black, rRef)
            g.DrawRectangle(Pens.Black, rDeb)
            g.DrawRectangle(Pens.Black, rCre)
            g.DrawRectangle(Pens.Black, rBal)

            TextLeft(g, SafeStr(row.TxnDate), fCell, rDate, 6)
            TextLeft(g, SafeStr(row.Particulars), fCell, rPart, 6)
            TextLeft(g, SafeStr(row.RefNo), fCell, rRef, 6)
            TextRight(g, SafeStr(row.Debit), fCell, rDeb, 6)
            TextRight(g, SafeStr(row.Credit), fCell, rCre, 6)
            TextRight(g, SafeStr(row.Balance), fCell, rBal, 6)

            y += rowH
            _printRowIndex += 1
        End While

        ' ---- Footer inside bottom margin ----
        Dim footText = $"System Generated - {DateTime.Now:MM/dd/yy HH:mm}"
        Dim fh = CInt(g.MeasureString("X", fTop).Height)
        Dim footerY As Integer = B - fh

        Dim szFoot = g.MeasureString(footText, fLBP)
        g.DrawString(footText, fLBP, Brushes.Black, L + (W - szFoot.Width) \ 2, footerY)

        ' ---- Fill with blank rows up to the footer on the LAST page ----
        If _printRowIndex >= _rows.Count Then
            ' same stop margin you used for paging
            Dim stopY As Integer = B - 40

            While y + rowH <= stopY
                ' Build the same rectangles as your data rows
                Dim rDate As New Rectangle(L, y, wDate, rowH)
                Dim rPart As New Rectangle(L + wDate, y, wPart, rowH)
                Dim rRef As New Rectangle(rPart.Right, y, wRef, rowH)
                Dim rDeb As New Rectangle(rRef.Right, y, wDebit, rowH)
                Dim rCre As New Rectangle(rDeb.Right, y, wCredit, rowH)
                Dim rBal As New Rectangle(rCre.Right, y, wBalance, rowH)

                ' Draw borders only (no text)
                g.DrawRectangle(Pens.Black, rDate)
                g.DrawRectangle(Pens.Black, rPart)
                g.DrawRectangle(Pens.Black, rRef)
                g.DrawRectangle(Pens.Black, rDeb)
                g.DrawRectangle(Pens.Black, rCre)
                g.DrawRectangle(Pens.Black, rBal)

                y += rowH
            End While
        End If

        e.HasMorePages = (_printRowIndex < _rows.Count)
    End Sub

    ' ====== small helpers for text drawing ======
    Private Sub TextCentered(g As Graphics, s As String, f As Font, br As Brush, r As Rectangle)
        Dim sz = g.MeasureString(s, f)
        Dim x = r.Left + (r.Width - sz.Width) \ 2
        Dim y = r.Top + (r.Height - sz.Height) \ 2
        g.DrawString(s, f, br, x, y)
    End Sub

    Private Sub TextLeft(g As Graphics, s As String, f As Font, r As Rectangle, pad As Integer)
        Dim y = r.Top + (r.Height - g.MeasureString("X", f).Height) \ 2
        g.DrawString(s, f, Brushes.Black, r.Left + pad, y)
    End Sub

    Private Sub TextRight(g As Graphics, s As String, f As Font, r As Rectangle, pad As Integer)
        Dim sz = g.MeasureString(s, f)
        Dim x = r.Right - pad - sz.Width
        Dim y = r.Top + (r.Height - sz.Height) \ 2
        g.DrawString(s, f, Brushes.Black, x, y)
    End Sub

    Private Function SafeStr(o As Object) As String
        If o Is Nothing OrElse o Is DBNull.Value Then Return ""
        Return o.ToString().Trim()
    End Function

    Private Sub btnPreview_Click(sender As Object, e As EventArgs) Handles btnPreview.Click
        BuildLedgerRows()
        'If _rows.Count = 0 Then
        '    MessageBox.Show("Nothing to preview.", "Print Preview",
        '                MessageBoxButtons.OK, MessageBoxIcon.Information)
        '    Exit Sub
        'End If

        ConfigurePageForLetter()   ' your existing setup (Letter, margins, OriginAtMargins=True)
        NudgeLayoutLeft(15)        ' try 10 (0.10"); adjust to taste: 6=~1.5mm, 12=~3mm

        _printRowIndex = 0 : _pageNumber = 0
        _preview.Document = _printDoc
        _preview.WindowState = FormWindowState.Maximized
        _preview.ShowDialog(Me)
    End Sub

    Private Sub BuildLedgerRows()
        _rows.Clear()

        Dim g As DataGridView = dvgLedger
        If g Is Nothing OrElse g.Columns.Count = 0 Then Exit Sub

        ' Try name-based mapping first
        Dim idxDate As Integer = GetColIndex(g, {"Date"})
        Dim idxPart As Integer = GetColIndex(g, {"Particulars"})
        Dim idxRef As Integer = GetColIndex(g, {"Reference No.", "Reference No", "Reference"})
        Dim idxDebit As Integer = GetColIndex(g, {"Debit"})
        Dim idxCredit As Integer = GetColIndex(g, {"Credit"})
        Dim idxBal As Integer = GetColIndex(g, {"Balance"})

        ' Fallback to first 6 visible columns if any are missing
        Dim vis As New List(Of Integer)
        For Each c As DataGridViewColumn In g.Columns
            If c.Visible Then vis.Add(c.Index)
        Next
        If vis.Count >= 6 Then
            If idxDate = -1 Then idxDate = vis(0)
            If idxPart = -1 Then idxPart = vis(1)
            If idxRef = -1 Then idxRef = vis(2)
            If idxDebit = -1 Then idxDebit = vis(3)
            If idxCredit = -1 Then idxCredit = vis(4)
            If idxBal = -1 Then idxBal = vis(5)
        End If

        For Each r As DataGridViewRow In g.Rows
            If r.IsNewRow Then Continue For
            Dim lr As New LedgerRow With {
            .TxnDate = CellText(r, idxDate),
            .Particulars = CellText(r, idxPart),
            .RefNo = CellText(r, idxRef),
            .Debit = CellText(r, idxDebit),
            .Credit = CellText(r, idxCredit),
            .Balance = CellText(r, idxBal)
        }
            _rows.Add(lr)
        Next

        ' Reset paging for preview/print
        _printRowIndex = 0
        _pageNumber = 0
    End Sub

    ' Helper: get column index by any of several possible header texts
    Private Function GetColIndex(grid As DataGridView, names As IEnumerable(Of String)) As Integer
        For Each n In names
            For Each c As DataGridViewColumn In grid.Columns
                If c.Visible AndAlso String.Equals(c.HeaderText.Trim(), n, StringComparison.OrdinalIgnoreCase) Then
                    Return c.Index
                End If
                ' also allow Name property match
                If c.Visible AndAlso String.Equals(c.Name.Trim(), n, StringComparison.OrdinalIgnoreCase) Then
                    Return c.Index
                End If
            Next
        Next
        Return -1
    End Function

    ' Helper: safe cell -> trimmed string
    Private Function CellText(row As DataGridViewRow, colIndex As Integer) As String
        If colIndex < 0 OrElse colIndex >= row.Cells.Count Then Return ""
        Dim v = row.Cells(colIndex).Value
        If v Is Nothing OrElse v Is DBNull.Value Then Return ""
        Return Convert.ToString(v).Trim()
    End Function
    ' Ask for printer ONLY when user actually prints from the preview toolbar
    Private Sub _printDoc_BeginPrint(sender As Object, e As Printing.PrintEventArgs) Handles _printDoc.BeginPrint
        _printRowIndex = 0 : _pageNumber = 0
        If e.PrintAction = Printing.PrintAction.PrintToPrinter Then
            Using dlg As New PrintDialog With {.UseEXDialog = True, .Document = _printDoc}
                If dlg.ShowDialog(Me) <> DialogResult.OK Then e.Cancel = True : Exit Sub
                _printDoc.PrinterSettings = dlg.PrinterSettings
                ConfigurePageForLetter()  ' re-apply Letter + base margins
                NudgeLayoutLeft(15)       ' same nudge so preview == print
            End Using
        End If
    End Sub
    Private Sub ConfigurePageForLetter()
        ' Pick Letter paper from the installed printer
        Dim letter As Printing.PaperSize =
            _printDoc.PrinterSettings.PaperSizes.Cast(Of Printing.PaperSize)().
                FirstOrDefault(Function(p) p.Kind = Printing.PaperKind.Letter)

        Dim ps As New Printing.PageSettings()
        If letter IsNot Nothing Then ps.PaperSize = letter Else ps.PaperSize = New Printing.PaperSize("Letter", 850, 1100) ' 1/100"
        ps.Landscape = False

        ' Margins in 1/100" — tuned to match your reference screenshot
        ' ~0.30" left/right/top, ~0.75" bottom for the footer
        ps.Margins = New Printing.Margins(30, 30, 30, 75)

        _printDoc.DefaultPageSettings = ps
        _printDoc.OriginAtMargins = True

        ' Make preview render like paper
        _preview.UseAntiAlias = True

        ' Ensure the printer uses the same defaults when actually printing
        __printDoc.DefaultPageSettings = ps
        _printDoc.OriginAtMargins = True
    End Sub
    ' e.g., move 0.10" (10 hundredths) to the left
    Private Sub NudgeLayoutLeft(Optional hundredths As Integer = 15)
        With _printDoc.DefaultPageSettings.Margins
            .Left = Math.Max(0, .Left - hundredths) ' smaller left margin
            .Right += hundredths                    ' larger right margin
        End With
    End Sub
End Class

