Imports System.Data
Imports System.Data.SqlClient
Imports System.Drawing
Imports System.Linq

Public Class _Default_TE
    Inherits Page

    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString

    Protected Sub Page_Load(sender As Object, e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            getBMStatus()
            getBMClassification()
            ' Preserve Home's original active-BM scope across all dates.
            ddlStatus.SelectedValue = "HOME_PENDING"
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
            ddlStatus.Items.Insert(1, New ListItem("HOME PENDING BM", "HOME_PENDING"))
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
        Dim hasFrom As Boolean = Not String.IsNullOrWhiteSpace(tbxDateFrom.Text)
        Dim hasTo As Boolean = Not String.IsNullOrWhiteSpace(tbxDateTo.Text)
        If (hasFrom AndAlso Not DateTime.TryParse(tbxDateFrom.Text, fromDate)) OrElse
            (hasTo AndAlso Not DateTime.TryParse(tbxDateTo.Text, toDate)) OrElse
            (hasFrom AndAlso hasTo AndAlso fromDate.Date > toDate.Date) Then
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
                If hasFrom Then
                    command.CommandText &= " AND CONVERT(date, OccurrenceDate) >= @FromDate"
                    command.Parameters.Add("@FromDate", SqlDbType.Date).Value = fromDate.Date
                End If
                If hasTo Then
                    command.CommandText &= " AND CONVERT(date, OccurrenceDate) <= @ToDate"
                    command.Parameters.Add("@ToDate", SqlDbType.Date).Value = toDate.Date
                End If

                Dim categoryId As Integer, stageIndex As Integer, statusId As Integer
                If TryCompositeStatus(categoryId, stageIndex) Then
                    command.CommandText &= " AND BMStatusID IN (" & CompositeStatusIds(stageIndex) & ") AND PMCategoryID = @Category"
                    command.Parameters.Add("@Category", SqlDbType.Int).Value = categoryId
                Else
                    Select Case ddlStatus.SelectedValue
                        Case "HOME_PENDING"
                            command.CommandText &= " AND BMStatusID IN (2, 3, 21)"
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
        getGLPMEEStats()
    End Sub

    Protected Sub FiltersChanged(sender As Object, e As EventArgs) Handles ddlProcID.SelectedIndexChanged, ddlLocID.SelectedIndexChanged,
        ddlStatus.SelectedIndexChanged, ddlBmClass.SelectedIndexChanged, ddlPageSize.SelectedIndexChanged,
        cbQuality.CheckedChanged, tbxDateFrom.TextChanged, tbxDateTo.TextChanged, btnFind.Click
        LoadBMList(resetPage:=True)
    End Sub

    Protected Sub btnRefreshStats_Click(sender As Object, e As EventArgs) Handles btnRefreshStats.Click
        LoadBMList()
    End Sub

    Protected Sub tmrRefrehData_Tick(sender As Object, e As EventArgs)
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

    Private Sub getGLPMEEStats()
        Dim oConn As New SqlConnection
        Dim fromDate As String = Me.tbxDateFrom.Text
        Dim toDate As String = Me.tbxDateTo.Text
        Dim isNoProc As Boolean = False
        Dim Loc As String = " AND Location ='" & Me.ddlLocID.SelectedItem.Text & "'"
        If ddlLocID.SelectedIndex = 0 Then
            Loc = " "
        End If

        Dim Proc As String = " AND Process ='" & Me.ddlProcID.SelectedItem.Text & "'"
        If ddlProcID.SelectedIndex = 0 Then
            Proc = " "
        End If

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim Sql As String = ""
        Sql = "SELECT * FROM viewTEWaitingForApproval Where Location <> ''" & Loc & Proc
        'If ddlProcID.SelectedValue <> "0" Then
        'If ddlProcID.SelectedItem.Text = "FL" Then
        '    Sql = "SELECT * FROM viewFLWaitingForApproval Where Location ='" & Me.ddlLocID.SelectedItem.Text & "'"
        'ElseIf ddlProcID.SelectedItem.Text = "TP" Then
        '    Sql = "SELECT * FROM viewTPWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        'ElseIf ddlProcID.SelectedItem.Text = "EDS" Then
        '    Sql = "SELECT * FROM viewEDSWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        'ElseIf ddlProcID.SelectedItem.Text = "DB" Then
        '    Sql = "SELECT * FROM viewDBWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        'ElseIf ddlProcID.SelectedItem.Text = "MP" Then
        '    Sql = "SELECT * FROM viewMPWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        'ElseIf ddlProcID.SelectedItem.Text = "WB" Then
        '    Sql = "SELECT * FROM viewWBWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        'ElseIf ddlProcID.SelectedItem.Text = "PL" Then
        '    Sql = "SELECT * FROM viewPLWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        'ElseIf ddlProcID.SelectedItem.Text = "FT" Then
        '    Sql = "SELECT * FROM viewFTWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        'Else
        '    Sql = "(SELECT * FROM viewFLWaitingForApproval) "
        '    Sql += " UNION "
        '    Sql += "(SELECT * FROM viewTPWaitingForApproval) "
        '    Sql += " UNION "
        '    Sql += "(SELECT * FROM viewEDSWaitingForApproval) "
        '    Sql += " UNION "
        '    Sql += "(SELECT * FROM viewDBWaitingForApproval) "
        '    Sql += " UNION "
        '    Sql += "(SELECT * FROM viewMPWaitingForApproval) "
        '    Sql += " UNION "
        '    Sql += "(SELECT * FROM viewWBWaitingForApproval) "
        '    Sql += " UNION "
        '    Sql += "(SELECT * FROM viewPLWaitingForApproval) "
        '    Sql += " UNION "
        '    Sql += "(SELECT * FROM viewFTWaitingForApproval) "
        '    isNoProc = True
        'End If

        'End If

        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)
        Dim val1 As Integer = 0
        Dim val2 As Integer = 0
        Dim val3 As Integer = 0
        Dim val4 As Integer = 0
        lblGLTotal.Text = val1
        lblPMTotal.Text = val2
        lblGLCTotal.Text = val3
        lblRET2TE.Text = val4
        Do While DR.Read
            If ddlProcID.SelectedIndex <> 0 Or Me.ddlLocID.SelectedIndex <> 0 Then
                lblGLTotal.Text = DR("WaitingForGLApprovalTotal").ToString
                lblPMTotal.Text = DR("WaitingForPMApprovalTotal").ToString
                'lblEETotal.Text = DR("WaitingForEEApprovalTotal").ToString
                lblGLCTotal.Text = DR("PMRepairDoneTotal") + DR("PERepairDoneTotal")
                lblRET2TE.Text = DR("GLReturnedToPMTotal").ToString

                'lblStatTotal1.Text = DR("WaitingForGLApprovalTotal").ToString
                'lblStatTotal4.Text = DR("WaitingForPMApprovalTotal").ToString 'lblStatTotal2.Text = DR("WaitingForPMApprovalTotal").ToString
                'lblStatTotal7.Text = DR("OnGoingPMTotal").ToString 'lblStatTotal3.Text = DR("OnGoingPMTotal").ToString
                'lblStatTotal13.Text = DR("PMRepairDoneTotal").ToString 'lblStatTotal4.Text = DR("PMRepairDoneTotal").ToString
                'lblStatTotal5.Text = DR("GLReturnedToPMTotal").ToString
                'lblStatTotal8.Text = DR("WaitingForEEApprovalTotal").ToString 'lblStatTotal6.Text = DR("WaitingForEEApprovalTotal").ToString
                'lblStatTotal10.Text = DR("OngoingPERepairTotal").ToString 'lblStatTotal7.Text = DR("OngoingPERepairTotal").ToString
                'lblStatTotal16.Text = DR("PERepairDoneTotal").ToString 'lblStatTotal8.Text = DR("PERepairDoneTotal").ToString
                'lblStatTotal3.Text = DR("ReturnedToPETotal").ToString 'lblStatTotal9.Text = DR("ReturnedToPETotal").ToString
                'lblStatTotal11.Text = DR("PMTurnoverApprovalTotal").ToString 'lblStatTotal10.Text = DR("PMTurnoverApprovalTotal").ToString
                'lblStatTotal2.Text = DR("AccApprovalTotal").ToString 'lblStatTotal11.Text = DR("AccApprovalTotal").ToString
                'lblStatTotal14.Text = DR("AccReturnedtoPM").ToString 'lblStatTotal12.Text = DR("AccReturnedtoPM").ToString
                'lblStatTotal17.Text = DR("PMReturnedtoPM").ToString 'lblStatTotal13.Text = DR("PMReturnedtoPM").ToString
                'lblStatTotal6.Text = DR("BMClosed").ToString 'lblStatTotal14.Text = DR("BMClosed").ToString
                'lblStatTotal15.Text = DR("BMInvalid").ToString
                'lblStatTotal12.Text = DR("BMVoid").ToString 'lblStatTotal16.Text = DR("BMVoid").ToString
                'lblStatTotal9.Text = DR("BMOcapResolved").ToString 'lblStatTotal17.Text = DR("BMOcapResolved").ToString
            Else
                'Temporary remove the += due to it doubles the value count of the reading 10-14-2020
                val1 = CInt(DR("WaitingForGLApprovalTotal").ToString)
                val2 = CInt(DR("WaitingForPMApprovalTotal").ToString)
                val3 = CInt(DR("PMRepairDoneTotal").ToString) + CInt(DR("PERepairDoneTotal").ToString)
                val4 = CInt(DR("GLReturnedToPMTotal").ToString)

                If val1 <> "0" Then
                    lblGLTotal.Text = val1
                Else
                End If

                If val2 <> "0" Then
                    lblPMTotal.Text = val2
                Else
                End If

                If val3 <> "0" Then
                    lblGLCTotal.Text = val3
                Else
                End If

                If val4 <> "0" Then
                    lblRET2TE.Text = val4
                Else
                End If
                '===========================================10/14/2020================================

                'lblGLTotal.Text = "0"
                'lblPMTotal.Text = "0"
                'lblEETotal.Text = "0"

                'lblStatTotal1.Text = "0"
                'lblStatTotal2.Text = "0"
                'lblStatTotal3.Text = "0"
                'lblStatTotal4.Text = "0"
                'lblStatTotal5.Text = "0"
                'lblStatTotal6.Text = "0"
                'lblStatTotal7.Text = "0"
                'lblStatTotal8.Text = "0"
                'lblStatTotal9.Text = "0"
                'lblStatTotal10.Text = "0"
                'lblStatTotal11.Text = "0"
                'lblStatTotal12.Text = "0"
                'lblStatTotal13.Text = "0"
                'lblStatTotal14.Text = "0"
                'lblStatTotal15.Text = "0"
                'lblStatTotal16.Text = "0"
                'lblStatTotal17.Text = "0"

            End If

        Loop

        If DR.HasRows = False Then
            lblGLTotal.Text = "0"
            lblPMTotal.Text = "0"
            'lblEETotal.Text = "0"

            'lblStatTotal1.Text = "0"
            'lblStatTotal2.Text = "0"
            'lblStatTotal3.Text = "0"
            'lblStatTotal4.Text = "0"
            'lblStatTotal5.Text = "0"
            'lblStatTotal6.Text = "0"
            'lblStatTotal7.Text = "0"
            'lblStatTotal8.Text = "0"
            'lblStatTotal9.Text = "0"
            'lblStatTotal10.Text = "0"
            'lblStatTotal11.Text = "0"
            'lblStatTotal12.Text = "0"
            'lblStatTotal13.Text = "0"
            'lblStatTotal14.Text = "0"
            'lblStatTotal15.Text = "0"
            'lblStatTotal16.Text = "0"
            'lblStatTotal17.Text = "0"
        End If

        oConn.Close()
    End Sub
End Class
