Imports System.Data
Imports System.Data.SqlClient
Imports System.Drawing
Imports System.Linq
Imports System.Web.Security
Imports Newtonsoft.Json.Linq

Public Class _Default_TE
    Inherits Page

    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString
    Private Const CardScopeKey As String = "HomeDashboardCard"
    Private inRole As String = ""
    Private inProc As String = ""
    Private inLoc As String = ""
    Private inAccountNo As String = ""
    Private accountScoped As Boolean
    Private ReadOnly Property UseAccountLocation As Boolean
        Get
            Return inRole = "GL" OrElse inRole = "OP"
        End Get
    End Property

    Protected Sub Page_Load(sender As Object, e As EventArgs) Handles Me.Load
        accountScoped = User.Identity.IsAuthenticated
        Dim identity As FormsIdentity = TryCast(User.Identity, FormsIdentity)
        If identity IsNot Nothing AndAlso accountScoped Then
            Dim userData As JObject = JObject.Parse(identity.Ticket.UserData)
            inRole = If(userData.Value(Of String)("Position"), "")
            inProc = If(userData.Value(Of String)("Process"), "")
            inLoc = If(userData.Value(Of String)("Location"), "")
            inAccountNo = If(userData.Value(Of String)("AccountNo"), "")
        End If
        If Not IsPostBack Then
            getBMStatus()
            getBMClassification()
            ddlProcID.SelectedValue = "0"
            ddlLocID.SelectedValue = "0"
            ddlStatus.SelectedValue = "0"
            ddlBmClass.SelectedValue = "0"
            Dim today As DateTime = DateTime.Now.Date
            tbxDateFrom.Text = New DateTime(today.Year, today.Month, 1).ToShortDateString()
            tbxDateTo.Text = today.ToShortDateString()
            displayStatistics()
            LoadBMList()
        End If
    End Sub

    Private Shared ReadOnly CompositeCategories As String() = {
        "PERIODIC INSPECTION", "FYI INVESTIGATION", "OFFLINE SUPPORT INVESTIGATION",
        "OS IMPROVEMENT INVESTIGATION", "NEW DEVICE INVESTIGATION", "TE IMPROVEMENT INVESTIGATION"}
    Private Shared ReadOnly CompositeStages As String() = {"WAITING", "ONGOING", "ON-HOLD", "DONE BM"}
    Private Shared ReadOnly CompositeStatusIds As String() = {"2", "3", "21,22", "4,11,12,13,14"}

    Private Function CompositeKey(categoryId As Integer, stageIndex As Integer) As String
        Return "BM_" & categoryId.ToString(System.Globalization.CultureInfo.InvariantCulture) & "_" &
            stageIndex.ToString(System.Globalization.CultureInfo.InvariantCulture)
    End Function

    Private Function TryCompositeStatus(ByRef categoryId As Integer, ByRef stageIndex As Integer) As Boolean
        For stage As Integer = 0 To CompositeStages.Length - 1
            For category As Integer = 0 To CompositeCategories.Length - 1
                If ddlStatus.SelectedValue = CompositeKey(category + 7, stage) Then
                    categoryId = category + 7
                    stageIndex = stage
                    Return True
                End If
            Next
        Next
        Return False
    End Function

    Private Sub getBMStatus()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT * FROM TEStatus WHERE BMStatusEnabled=1", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlStatus.DataSource = oCmd.ExecuteReader()
                    ddlStatus.DataTextField = "BMStatus"
                    ddlStatus.DataValueField = "BMStatusID"
                    ddlStatus.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlStatus.Items.Insert(0, New ListItem("All BM Request", "0"))
            ddlStatus.Items.Insert(ddlStatus.Items.Count, New ListItem("PENDING BM", "(2, 3, 21, 22)"))

            'change BMStatusID from "4,11,14" to "11,12,13,14" rev 10/27/2020
            ddlStatus.Items.Insert(ddlStatus.Items.Count, New ListItem("DONE BM", "(4, 11, 12, 13, 14)"))

            'Add Item for status cancelled query  rev 11/06/2020
            If ddlStatus.Items.FindByValue("30") Is Nothing Then ddlStatus.Items.Add(New ListItem("CANCELLED REQUEST", "30"))

            For stage As Integer = 0 To CompositeStages.Length - 1
                For category As Integer = 0 To CompositeCategories.Length - 1
                    ddlStatus.Items.Add(New ListItem(CompositeCategories(category) & " " & CompositeStages(stage), CompositeKey(category + 7, stage)))
                Next
            Next

        End If
    End Sub

    Private Sub getBMClassification()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT * FROM PMCategory", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBmClass.DataSource = oCmd.ExecuteReader()
                    ddlBmClass.DataTextField = "PMCategory"
                    ddlBmClass.DataValueField = "PMCategoryID"
                    ddlBmClass.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBmClass.Items.Insert(0, New ListItem("All BM Classification", "0"))
        End If
    End Sub

    Private Sub SyncCompositeClassification()
        Dim categoryId As Integer, stageIndex As Integer
        If TryCompositeStatus(categoryId, stageIndex) Then
            If ViewState("PreviousCompositeClass") Is Nothing Then ViewState("PreviousCompositeClass") = ddlBmClass.SelectedValue
            Dim categoryValue As String = categoryId.ToString(System.Globalization.CultureInfo.InvariantCulture)
            If ddlBmClass.Items.FindByValue(categoryValue) IsNot Nothing Then ddlBmClass.SelectedValue = categoryValue
            ddlBmClass.Enabled = False
            ddlBmClass.ToolTip = "Classification is included in the selected BM STATUS."
        Else
            If ViewState("PreviousCompositeClass") IsNot Nothing Then
                Dim previous As String = CStr(ViewState("PreviousCompositeClass"))
                If ddlBmClass.Items.FindByValue(previous) IsNot Nothing Then ddlBmClass.SelectedValue = previous
                ViewState.Remove("PreviousCompositeClass")
            End If
            ddlBmClass.Enabled = True
            ddlBmClass.ToolTip = ""
        End If
    End Sub

    Private Sub LoadBMList(Optional resetPage As Boolean = False)
        SyncCompositeClassification()
        Dim fromDate As DateTime, toDate As DateTime
        If Not DateTime.TryParse(tbxDateFrom.Text, fromDate) OrElse
            Not DateTime.TryParse(tbxDateTo.Text, toDate) OrElse
            fromDate.Date > toDate.Date Then
            lblFilterError.Text = "Enter a valid date range."
            Return
        End If

        If resetPage Then GridView1.PageIndex = 0
        Dim results As New DataTable()
        Dim sqlFields As String = "DISTINCT Priority, TestNoNG, LotNG, QAction, (SELECT bm.BoxNo FROM dbo.TEBMMaintenance AS bm WHERE bm.bmID = g.bmID) AS BoxNo, (SELECT bm.ReqTestNoNG FROM dbo.TEBMMaintenance AS bm WHERE bm.bmID = g.bmID) AS ReqTestNoNG, OPPosition, Designation, CellLine, RepairedByStart, TestFlow, TesterNo, bmID, [Process], [Location], IIF(BMStatusID=14,AccPMCategory,PMCategory) AS PMCategory, BMStatusID, MCType, MCStatus, MCNo, PkgName, DeviceName, LOTNo, RequestItem, RequestedBy, TimeOfRequest, GLConfirmOPReqBy, GLConfirmOPReqDate, PMConfirmGLOPReqDate, BMStatus, PMConfirmGLOPReqBy, StartOfRepair, EndOfRepair, RepairedByEnd, SpecialDevName, BMCaseDefectModeName, CurrentTE, BMProblem, EndBMBy "
        Using connection As New SqlConnection(connStr)
            Using command As New SqlCommand("SELECT " & sqlFields & " FROM gridTEData AS g WHERE Location LIKE '%%'", connection)
                If ddlProcID.SelectedIndex <> 0 Then
                    command.CommandText &= " AND Process = @Process"
                    command.Parameters.Add("@Process", SqlDbType.NVarChar, 50).Value = ddlProcID.SelectedValue
                End If
                If ddlLocID.SelectedIndex <> 0 Then
                    command.CommandText &= " AND Location = @Location"
                    command.Parameters.Add("@Location", SqlDbType.NVarChar, 50).Value = ddlLocID.SelectedValue
                End If
                command.CommandText &= " AND CONVERT(date, OccurrenceDate) BETWEEN @FromDate AND @ToDate"
                command.Parameters.Add("@FromDate", SqlDbType.Date).Value = fromDate.Date
                command.Parameters.Add("@ToDate", SqlDbType.Date).Value = toDate.Date

                Dim categoryId As Integer, stageIndex As Integer, statusId As Integer
                If TryCompositeStatus(categoryId, stageIndex) Then
                    command.CommandText &= " AND BMStatusID IN (" & CompositeStatusIds(stageIndex) & ") AND PMCategoryID = @Category"
                    command.Parameters.Add("@Category", SqlDbType.Int).Value = categoryId
                Else
                    Select Case ddlStatus.SelectedValue
                        Case "(2, 3, 21, 22)"
                            command.CommandText &= " AND BMStatusID IN (2, 3, 21, 22)"
                        Case "(4, 11, 12, 13, 14)"
                            command.CommandText &= " AND BMStatusID IN (4, 11, 12, 13, 14)"
                        Case Else
                            If Integer.TryParse(ddlStatus.SelectedValue, statusId) AndAlso statusId > 0 Then
                                command.CommandText &= " AND BMStatusID = @Status"
                                command.Parameters.Add("@Status", SqlDbType.Int).Value = statusId
                            End If
                    End Select
                    If Integer.TryParse(ddlBmClass.SelectedValue, categoryId) AndAlso categoryId > 0 Then
                        command.CommandText &= " AND PMCategoryID = @Category"
                        command.Parameters.Add("@Category", SqlDbType.Int).Value = categoryId
                    Else
                        ' Match the ordinary TE Dashboard list; keep unclassified requests.
                        command.CommandText &= " AND (PMCategoryID IS NULL OR PMCategoryID NOT IN ('7','8','9','10','11','12'))"
                    End If
                End If

                Dim cardIndex As Integer
                If ViewState(CardScopeKey) IsNot Nothing AndAlso Integer.TryParse(Convert.ToString(ViewState(CardScopeKey)), cardIndex) AndAlso
                    cardIndex >= 0 AndAlso cardIndex <= 5 Then
                    command.CommandText &= " AND EXISTS (SELECT 1 FROM dbo.TEBMMaintenance AS bm WHERE bm.bmID = g.bmID AND " &
                        TECardStatistics.CardCondition(cardIndex, accountScoped) & ")"
                    If cardIndex >= 4 AndAlso accountScoped Then command.Parameters.AddWithValue("@AccountNo", inAccountNo)
                    If cardIndex < 4 Then
                        If UseAccountLocation Then
                            command.CommandText &= " AND g.Process = @CardProcess AND g.Location = @CardLocation"
                            command.Parameters.AddWithValue("@CardProcess", inProc)
                            command.Parameters.AddWithValue("@CardLocation", inLoc)
                        ElseIf ddlProcID.SelectedValue = "0" Then
                            command.CommandText &= " AND g.Process IN " & TECardStatistics.SupportedProcesses
                        End If
                    End If
                End If

                If cbQuality.Checked Then command.CommandText &= " AND Priority = 'QUALITY BM'"
                Dim term As String = tbxSearch.Text.Trim()
                If term <> "" Then
                    Dim bmId As Integer
                    Dim bmCriteria As String = ""
                    If Integer.TryParse(term, bmId) AndAlso bmId > 0 Then
                        bmCriteria = "bmID = @BMID OR "
                        command.Parameters.Add("@BMID", SqlDbType.Int).Value = bmId
                    End If
                    command.CommandText &= " AND (" & bmCriteria & "MCNo LIKE @Search OR DeviceName LIKE @Search OR LOTNo LIKE @Search OR PkgName LIKE @Search OR TesterNo LIKE @Search OR RepairedByEnd LIKE @Search OR TestNoNG LIKE @Search)"
                    command.Parameters.Add("@Search", SqlDbType.NVarChar, -1).Value = "%" & term & "%"
                End If
                command.CommandText &= " ORDER BY TimeOfRequest ASC, bmID ASC"
                Using adapter As New SqlDataAdapter(command)
                    adapter.Fill(results)
                End Using
            End Using
        End Using

        Dim pageSize As Integer
        If Not Integer.TryParse(ddlPageSize.SelectedValue, pageSize) OrElse
            (pageSize <> 10 AndAlso pageSize <> 50 AndAlso pageSize <> 100) Then pageSize = 10
        GridView1.PageSize = pageSize
        Dim lastPage As Integer = Math.Max(0, CInt(Math.Ceiling(results.Rows.Count / CDbl(pageSize))) - 1)
        GridView1.PageIndex = Math.Min(GridView1.PageIndex, lastPage)
        GridView1.DataSource = results
        GridView1.DataBind()
        UpdateGridPager(results.Rows.Count, pageSize)

        For Each row As GridViewRow In GridView1.Rows
            Select Case row.Cells(1).Text
                Case "PRIORITY"
                    row.ForeColor = Color.Blue
                    row.Font.Bold = True
                Case "QUALITY BM"
                    row.ForeColor = Color.Red
                    row.Font.Bold = True
                Case "INTERNAL TE DEFECT"
                    row.ForeColor = Color.DarkViolet
                    row.Font.Bold = True
            End Select
        Next
    End Sub

    Protected Sub FiltersChanged(sender As Object, e As EventArgs) Handles ddlProcID.SelectedIndexChanged, ddlLocID.SelectedIndexChanged,
        ddlStatus.SelectedIndexChanged, ddlBmClass.SelectedIndexChanged, ddlPageSize.SelectedIndexChanged,
        cbQuality.CheckedChanged, tbxDateFrom.TextChanged, tbxDateTo.TextChanged, btnFind.Click
        If sender Is ddlStatus OrElse sender Is ddlBmClass Then ViewState.Remove(CardScopeKey)
        If accountScoped AndAlso (sender Is ddlProcID OrElse sender Is ddlLocID) Then displayStatistics()
        LoadBMList(resetPage:=True)
    End Sub

    Protected Sub CardStatus_Click(sender As Object, e As EventArgs)
        Dim cardIndex As Integer
        If Not Integer.TryParse(DirectCast(sender, LinkButton).CommandArgument, cardIndex) OrElse
            cardIndex < 0 OrElse cardIndex > 5 Then Return

        Dim statuses As String() = {"1", "1", "(2, 3, 21, 22)", "4", "12", "13"}
        Dim status As String = statuses(cardIndex)
        ddlStatus.SelectedValue = If(ddlStatus.Items.FindByValue(status) IsNot Nothing, status, "0")
        If cardIndex >= 4 AndAlso accountScoped AndAlso ddlLocID.Items.FindByValue(inLoc) IsNot Nothing Then
            ddlLocID.SelectedValue = inLoc
        ElseIf cardIndex < 4 AndAlso UseAccountLocation Then
            If ddlProcID.Items.FindByValue(inProc) IsNot Nothing Then ddlProcID.SelectedValue = inProc
            If ddlLocID.Items.FindByValue(inLoc) IsNot Nothing Then ddlLocID.SelectedValue = inLoc
        End If
        ViewState(CardScopeKey) = cardIndex
        LoadBMList(resetPage:=True)
    End Sub

    Protected Sub tmrRefrehData_Tick(sender As Object, e As EventArgs)
        displayStatistics()
        LoadBMList()
    End Sub

    Private Sub UpdateGridPager(totalEntries As Integer, pageSize As Integer)
        Dim pageCount As Integer = CInt(Math.Ceiling(totalEntries / CDbl(pageSize)))
        Dim currentPage As Integer = GridView1.PageIndex + 1

        pnlGridEmpty.Visible = totalEntries = 0
        If totalEntries = 0 Then
            lblGridResults.Text = "Showing 0 entries"
        Else
            Dim firstEntry As Integer = (currentPage - 1) * pageSize + 1
            Dim lastEntry As Integer = Math.Min(firstEntry + pageSize - 1, totalEntries)
            lblGridResults.Text = String.Format("Showing {0:N0}–{1:N0} of {2:N0} entries", firstEntry, lastEntry, totalEntries)
        End If

        btnGridFirst.Enabled = currentPage > 1 AndAlso pageCount > 0
        btnGridPrevious.Enabled = btnGridFirst.Enabled
        btnGridNext.Enabled = currentPage < pageCount
        btnGridLast.Enabled = btnGridNext.Enabled

        ' Keep up to five numeric page buttons around the current page.
        Dim firstPage As Integer = Math.Max(1, Math.Min(currentPage - 2, pageCount - 4))
        rptGridPages.DataSource = Enumerable.Range(firstPage, Math.Min(5, pageCount))
        rptGridPages.DataBind()
    End Sub

    Protected Sub GridPager_Command(sender As Object, e As CommandEventArgs) Handles btnGridFirst.Command, btnGridPrevious.Command, btnGridNext.Command, btnGridLast.Command
        NavigateGridPage(Convert.ToString(e.CommandArgument))
    End Sub

    Protected Sub GridPager_ItemCommand(sender As Object, e As RepeaterCommandEventArgs) Handles rptGridPages.ItemCommand
        If e.CommandName = "Page" Then NavigateGridPage(Convert.ToString(e.CommandArgument))
    End Sub

    Private Sub NavigateGridPage(argument As String)
        Dim pageCount As Integer = GridView1.PageCount
        If pageCount <= 1 Then Return

        Dim target As Integer
        Select Case argument
            Case "First"
                target = 0
            Case "Previous"
                target = GridView1.PageIndex - 1
            Case "Next"
                target = GridView1.PageIndex + 1
            Case "Last"
                target = pageCount - 1
            Case Else
                Dim pageNumber As Integer
                If Not Integer.TryParse(argument, pageNumber) OrElse pageNumber < 1 OrElse pageNumber > pageCount Then Return
                target = pageNumber - 1
        End Select

        GridView1.PageIndex = Math.Max(0, Math.Min(target, pageCount - 1))
        LoadBMList()
    End Sub

    Private Sub displayStatistics()
        ' Guests see general operational totals for every supported process and location.
        Dim selectedProcess As String = If(Not accountScoped, "0", If(UseAccountLocation, inProc, ddlProcID.SelectedValue))
        Dim selectedLocation As String = If(Not accountScoped, "0", If(UseAccountLocation, inLoc, ddlLocID.SelectedValue))
        Dim counts As String() = TECardStatistics.ReadCounts(connStr, selectedProcess, selectedLocation,
            Not UseAccountLocation AndAlso selectedProcess = "0", Not UseAccountLocation AndAlso selectedLocation = "0", inAccountNo, accountScoped)
        lblGLTotal.Text = counts(0)
        lblTEretGL.Text = counts(1)
        lblPMTotal.Text = counts(2)
        lblPMPETotal.Text = counts(3)
        lblRettoTETotal.Text = counts(4)
        lblRettoAccTotal.Text = counts(5)
    End Sub
End Class
