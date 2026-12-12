Imports System.Data.SqlClient

Public Class _Default
    Inherits Page
    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        Me.getBMStatus()
        Me.getProcess()
        Me.getLocation("FL")
        If Not Me.IsPostBack() Then
            Me.tbxDateFrom.Text = DateTime.Now.AddDays(-7).ToShortDateString
            Me.tbxDateTo.Text = DateTime.Now.ToShortDateString
            Me.ddlProcessList.SelectedValue = 2
            Me.LoadBMList("")
        End If

    End Sub

    Private Sub getLocation(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT LocID, LocName FROM Location WHERE Process='" & proc & "'", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlLocID.DataSource = oCmd.ExecuteReader()
                    ddlLocID.DataTextField = "LocName"
                    ddlLocID.DataValueField = "LocID"
                    ddlLocID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlLocID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getProcess()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT ProcessID, ProcessName FROM Process", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlProcID.DataSource = oCmd.ExecuteReader()
                    ddlProcID.DataTextField = "ProcessName"
                    ddlProcID.DataValueField = "ProcessID"
                    ddlProcID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlProcID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMStatus()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT * FROM BMStatus WHERE BMStatusEnabled=1", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlProcessList.DataSource = oCmd.ExecuteReader()
                    ddlProcessList.DataTextField = "BMStatus"
                    ddlProcessList.DataValueField = "BMStatusID"
                    ddlProcessList.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlProcessList.Items.Insert(0, New ListItem("All BM Request", "0"))
        End If
    End Sub

    Protected Sub ddlProcessList_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlProcessList.SelectedIndexChanged
        Me.DoSearchNow()
    End Sub

    Public Overrides Sub VerifyRenderingInServerForm(control As Control)
        ' Confirms that an HtmlForm control is rendered for the specified ASP.NET
        '           server control at run time.     

    End Sub

    Private Sub displayStatistics()

        'Me.getGLPMEEStats(ddlLocID.SelectedValue)

    End Sub

    Private Sub LoadBMList(searchCriteria As String)
        Dim SqlDataSource1 As New SqlDataSource()

        'nath 2022
        Dim fromDate As String = Convert.ToDateTime(Me.tbxDateFrom.Text).ToString("yyyy-MM-dd HH:mm:ss")
        Dim toDate As String = Convert.ToDateTime(Me.tbxDateFrom.Text).ToString("yyyy-MM-dd HH:mm:ss")

        'Dim fromDate As String = Me.tbxDateFrom.Text
        'Dim toDate As String = Me.tbxDateTo.Text

        SqlDataSource1.ID = "SqlDataSource1"
        'Me.Page.Controls.Add(SqlDataSource1)
        SqlDataSource1.ConnectionString = Me.connStr

        Dim sqlFields As String = " bmID, [Process], [Location], IIF(BMStatusID=14,AccPMCategory,PMCategory) AS PMCategory, MCNo, MCType, PkgName, DeviceName, LOTNo, RequestItem, RequestedBy, TimeOfRequest, BMStatusID, GLConfirmOPReqBy, GLConfirmOPReqDate, PMConfirmGLOPReqDate, BMStatus, PMConfirmGLOPReqBy, StartOfRepair, EndOfRepair, RepairedByEnd, SpecialDevName, BMCaseDefectModeName "

        Dim strRTimeA As String = ""
        Dim strRTimeB As String = ""
        Dim strRTimeC As String = ""

        strRTimeA += " FORMAT((Convert(decimal,DATEDIFF(minute,a.TimeOfRequest, IIF(a.GLConfirmOPReqBy is null,SYSDATETIME(),a.GLConfirmOPReqDate))) ),'###.##') AS RequestElapsed"
        strRTimeA += ", FORMAT((Convert(decimal,DATEDIFF(minute,a.GLConfirmOPReqDate, IIF(a.PMConfirmGLOPReqBy is null,SYSDATETIME(),a.PMConfirmGLOPReqDate))) ),'###.##') AS RequestElapsed2"
        strRTimeA += ", FORMAT((Convert(decimal,DATEDIFF(minute,a.StartOfRepair, IIF(a.RepairedByEnd is null,SYSDATETIME(),a.EndOfRepair))) ),'###.##') AS RequestElapsed3 "


        strRTimeB += " FORMAT((Convert(decimal,DATEDIFF(minute,b.TimeOfRequest, IIF(b.GLConfirmOPReqBy is null,SYSDATETIME(),b.GLConfirmOPReqDate))) ),'###.##') AS RequestElapsed"
        strRTimeB += ", FORMAT((Convert(decimal,DATEDIFF(minute,b.GLConfirmOPReqDate, IIF(b.PMConfirmGLOPReqBy is null,SYSDATETIME(),b.PMConfirmGLOPReqDate))) ),'###.##') AS RequestElapsed2"
        strRTimeB += ", FORMAT((Convert(decimal,DATEDIFF(minute,b.StartOfRepair, IIF(b.RepairedByEnd is null,SYSDATETIME(),b.EndOfRepair))) ),'###.##') AS RequestElapsed3 "

        strRTimeC += " FORMAT((Convert(decimal,DATEDIFF(minute,c.TimeOfRequest, IIF(c.GLConfirmOPReqBy is null,SYSDATETIME(),c.GLConfirmOPReqDate))) ),'###.##') AS RequestElapsed"
        strRTimeC += ", FORMAT((Convert(decimal,DATEDIFF(minute,c.GLConfirmOPReqDate, IIF(c.PMConfirmGLOPReqBy is null,SYSDATETIME(),c.PMConfirmGLOPReqDate))) ),'###.##') AS RequestElapsed2"
        strRTimeC += ", FORMAT((Convert(decimal,DATEDIFF(minute,c.StartOfRepair, IIF(c.RepairedByEnd is null,SYSDATETIME(),c.EndOfRepair))) ),'###.##') AS RequestElapsed3 "

        'debug this part
        'strRTime = strRTime & ",' '  AS RequestElapsed2 "
        'strRTime = strRtime & ", ' ' AS RequestElapsed3 "


        Dim sqlWhereLoc As String = " AND Location='" & Me.ddlLocID.SelectedItem.Text & "' "
        Dim sqlWhereProc As String = " AND Process='" & Me.ddlProcID.SelectedItem.Text & "' "
        If Me.ddlProcID.SelectedValue = "0" Then sqlWhereProc = ""
        If Me.ddlLocID.SelectedValue = "0" Then sqlWhereLoc = ""


        'SqlDataSource1.SelectCommand = "SELECT *," & strRTime & " FROM grid" & Me.ddlProcID.SelectedItem.Text & "Data WHERE  CONVERT(DATE,OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "' " & sqlWhereLoc & " " & sqlWhereProc & " " & searchCriteria & " ORDER BY TimeofRequest DESC"

        Dim sqlAllProc As String = ""
        Dim dateRangecrit As String = " CONVERT(DATE,OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  "
        If ddlProcessList.SelectedValue <> "14" Then
            'Alter the dateRangeCrit value due to the "AND" nothing special
            dateRangecrit = " bmID <> 0 "
        End If
        Select Case Me.ddlProcID.SelectedItem.Text
            Case "FL"
                sqlAllProc += "SELECT " & sqlFields & "," & strRTimeA & " FROM gridFLData AS a WHERE " & dateRangecrit & searchCriteria & "  " & sqlWhereProc & "  " & sqlWhereLoc & "  "
                Me.getGLPMEEStats()
            Case "TP"
                sqlAllProc += "SELECT " & sqlFields & "," & strRTimeB & " FROM gridTPData AS b WHERE " & dateRangecrit & " " & searchCriteria & "  " & sqlWhereProc & "  " & sqlWhereLoc & "  "
                Me.getGLPMEEStats()
            Case "EDS"
                sqlAllProc += "SELECT " & sqlFields & "," & strRTimeC & " FROM gridEDSData AS c WHERE " & dateRangecrit & " " & searchCriteria & " " & sqlWhereProc & "  " & sqlWhereLoc & "  "
                Me.getGLPMEEStats()
            Case "DB"
                sqlAllProc += "SELECT " & sqlFields & "," & strRTimeC & " FROM gridDBData AS c WHERE " & dateRangecrit & " " & searchCriteria & " " & sqlWhereProc & "  " & sqlWhereLoc & "  "
                Me.getGLPMEEStats()
            Case "MP"
                sqlAllProc += "SELECT " & sqlFields & "," & strRTimeC & " FROM gridMPData AS c WHERE " & dateRangecrit & " " & searchCriteria & " " & sqlWhereProc & "  " & sqlWhereLoc & "  "
                Me.getGLPMEEStats()
            Case "PL"
                sqlAllProc += "SELECT " & sqlFields & "," & strRTimeC & " FROM gridPLData AS c WHERE " & dateRangecrit & " " & searchCriteria & " " & sqlWhereProc & "  " & sqlWhereLoc & "  "
                Me.getGLPMEEStats()
            Case "WB"
                sqlAllProc += "SELECT " & sqlFields & "," & strRTimeC & " FROM gridWBData AS c WHERE " & dateRangecrit & " " & searchCriteria & " " & sqlWhereProc & "  " & sqlWhereLoc & "  "
                Me.getGLPMEEStats()
            Case "FT"
                sqlAllProc += "SELECT " & sqlFields & "," & strRTimeC & " FROM gridFTData AS c WHERE " & dateRangecrit & " " & searchCriteria & " " & sqlWhereProc & "  " & sqlWhereLoc & "  "
                Me.getGLPMEEStats()
            Case Else
                sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeA & " FROM gridFLData AS a WHERE CONVERT(DATE,a.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & " " & sqlWhereProc & "  )  "
                sqlAllProc += " UNION "
                sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridTPData AS b WHERE CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & " " & sqlWhereProc & "  )  "
                sqlAllProc += " UNION "
                sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeC & " FROM gridEDSData AS c WHERE CONVERT(DATE,c.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & " " & sqlWhereProc & "  )  "
                sqlAllProc += " UNION "
                sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeC & " FROM gridDBData AS c WHERE CONVERT(DATE,c.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & " " & sqlWhereProc & "  )  "
                sqlAllProc += " UNION "
                sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeC & " FROM gridMPData AS c WHERE CONVERT(DATE,c.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & " " & sqlWhereProc & "  )  "
                sqlAllProc += " UNION "
                sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeC & " FROM gridPLData AS c WHERE CONVERT(DATE,c.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & " " & sqlWhereProc & "  )  "
                sqlAllProc += " UNION "
                sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeC & " FROM gridWBData AS c WHERE CONVERT(DATE,c.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & " " & sqlWhereProc & "  )  "
                sqlAllProc += " UNION "
                sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeC & " FROM gridFTData AS c WHERE CONVERT(DATE,c.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & " " & sqlWhereProc & "  )  "
                Me.getGLPMEEStats()
                Me.getOverAllEEStats()
        End Select

        SqlDataSource1.SelectCommand = sqlAllProc

        GridView1.DataSource = SqlDataSource1
        GridView1.DataBind()

    End Sub

    Protected Sub ddlProcID_SelectedIndexChanged(sender As Object, e As EventArgs)
        If Me.IsPostBack() Then
            Me.DoSearchNow()

            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT LocID, LocName FROM Location WHERE Process='" & ddlProcID.SelectedItem.Text & "'", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlLocID.DataSource = oCmd.ExecuteReader()
                    ddlLocID.DataTextField = "LocName"
                    ddlLocID.DataValueField = "LocID"
                    ddlLocID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlLocID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Protected Sub ddlLocID_SelectedIndexChanged(sender As Object, e As EventArgs)
        Me.DoSearchNow()
    End Sub

    Protected Sub tbxDateFrom_TextChanged(sender As Object, e As EventArgs)
        Me.DoSearchNow()

    End Sub

    Protected Sub tbxDateTo_TextChanged(sender As Object, e As EventArgs)
        Me.DoSearchNow()
    End Sub

    Protected Sub GridView1_PageIndexChanging(sender As Object, e As GridViewPageEventArgs)
        GridView1.PageIndex = e.NewPageIndex
        LoadBMList(Me.hfSearchCrit.Value)
    End Sub

    Private Sub DoSearchNow()
        If Me.IsPostBack() Then
            Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "

            If Me.ddlProcessList.SelectedValue = "0" Then
                _searchCriteria = ""
            End If
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If
    End Sub

    Private Sub getGLPMEEStats()
        Dim oConn As New SqlConnection
        Dim fromDate As String = Me.tbxDateFrom.Text
        Dim toDate As String = Me.tbxDateTo.Text
        Dim isNoProc As Boolean = False

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim Sql As String = ""

        'If ddlProcID.SelectedValue <> "0" Then
        If ddlProcID.SelectedItem.Text = "FL" Then
            Sql = "SELECT * FROM viewFLWaitingForApproval Where Location ='" & Me.ddlLocID.SelectedItem.Text & "'"
        ElseIf ddlProcID.SelectedItem.Text = "TP" Then
            Sql = "SELECT * FROM viewTPWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        ElseIf ddlProcID.SelectedItem.Text = "EDS" Then
            Sql = "SELECT * FROM viewEDSWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        ElseIf ddlProcID.SelectedItem.Text = "DB" Then
            Sql = "SELECT * FROM viewDBWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        ElseIf ddlProcID.SelectedItem.Text = "MP" Then
            Sql = "SELECT * FROM viewMPWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        ElseIf ddlProcID.SelectedItem.Text = "WB" Then
            Sql = "SELECT * FROM viewWBWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        ElseIf ddlProcID.SelectedItem.Text = "PL" Then
            Sql = "SELECT * FROM viewPLWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        ElseIf ddlProcID.SelectedItem.Text = "FT" Then
            Sql = "SELECT * FROM viewFTWaitingForApproval Where Location='" & Me.ddlLocID.SelectedItem.Text & "'"
        Else
            Sql = "(SELECT * FROM viewFLWaitingForApproval) "
            Sql += " UNION "
            Sql += "(SELECT * FROM viewTPWaitingForApproval) "
            Sql += " UNION "
            Sql += "(SELECT * FROM viewEDSWaitingForApproval) "
            Sql += " UNION "
            Sql += "(SELECT * FROM viewDBWaitingForApproval) "
            Sql += " UNION "
            Sql += "(SELECT * FROM viewMPWaitingForApproval) "
            Sql += " UNION "
            Sql += "(SELECT * FROM viewWBWaitingForApproval) "
            Sql += " UNION "
            Sql += "(SELECT * FROM viewPLWaitingForApproval) "
            Sql += " UNION "
            Sql += "(SELECT * FROM viewFTWaitingForApproval) "
            isNoProc = True
        End If

        'End If

        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            If ddlProcID.SelectedValue <> "0" And Me.ddlLocID.SelectedValue <> "0" And isNoProc = False Then
                lblGLTotal.Text = DR("WaitingForGLApprovalTotal").ToString
                lblPMTotal.Text = DR("WaitingForPMApprovalTotal").ToString
                lblEETotal.Text = DR("WaitingForEEApprovalTotal").ToString
                lblGLCTotal.Text = DR("PMRepairDoneTotal") + DR("PERepairDoneTotal")

                lblStatTotal1.Text = DR("WaitingForGLApprovalTotal").ToString
                lblStatTotal4.Text = DR("WaitingForPMApprovalTotal").ToString 'lblStatTotal2.Text = DR("WaitingForPMApprovalTotal").ToString
                lblStatTotal7.Text = DR("OnGoingPMTotal").ToString 'lblStatTotal3.Text = DR("OnGoingPMTotal").ToString
                lblStatTotal13.Text = DR("PMRepairDoneTotal").ToString 'lblStatTotal4.Text = DR("PMRepairDoneTotal").ToString
                lblStatTotal5.Text = DR("GLReturnedToPMTotal").ToString
                lblStatTotal8.Text = DR("WaitingForEEApprovalTotal").ToString 'lblStatTotal6.Text = DR("WaitingForEEApprovalTotal").ToString
                lblStatTotal10.Text = DR("OngoingPERepairTotal").ToString 'lblStatTotal7.Text = DR("OngoingPERepairTotal").ToString
                lblStatTotal16.Text = DR("PERepairDoneTotal").ToString 'lblStatTotal8.Text = DR("PERepairDoneTotal").ToString
                lblStatTotal3.Text = DR("ReturnedToPETotal").ToString 'lblStatTotal9.Text = DR("ReturnedToPETotal").ToString
                lblStatTotal11.Text = DR("PMTurnoverApprovalTotal").ToString 'lblStatTotal10.Text = DR("PMTurnoverApprovalTotal").ToString
                lblStatTotal2.Text = DR("AccApprovalTotal").ToString 'lblStatTotal11.Text = DR("AccApprovalTotal").ToString
                lblStatTotal14.Text = DR("AccReturnedtoPM").ToString 'lblStatTotal12.Text = DR("AccReturnedtoPM").ToString
                lblStatTotal17.Text = DR("PMReturnedtoPM").ToString 'lblStatTotal13.Text = DR("PMReturnedtoPM").ToString
                lblStatTotal6.Text = DR("BMClosed").ToString 'lblStatTotal14.Text = DR("BMClosed").ToString
                lblStatTotal15.Text = DR("BMInvalid").ToString
                lblStatTotal12.Text = DR("BMVoid").ToString 'lblStatTotal16.Text = DR("BMVoid").ToString
                lblStatTotal9.Text = DR("BMOcapResolved").ToString 'lblStatTotal17.Text = DR("BMOcapResolved").ToString
            Else
                lblGLTotal.Text = "0"
                lblPMTotal.Text = "0"
                lblEETotal.Text = "0"

                lblStatTotal1.Text = "0"
                lblStatTotal2.Text = "0"
                lblStatTotal3.Text = "0"
                lblStatTotal4.Text = "0"
                lblStatTotal5.Text = "0"
                lblStatTotal6.Text = "0"
                lblStatTotal7.Text = "0"
                lblStatTotal8.Text = "0"
                lblStatTotal9.Text = "0"
                lblStatTotal10.Text = "0"
                lblStatTotal11.Text = "0"
                lblStatTotal12.Text = "0"
                lblStatTotal13.Text = "0"
                lblStatTotal14.Text = "0"
                lblStatTotal15.Text = "0"
                lblStatTotal16.Text = "0"
                lblStatTotal17.Text = "0"

            End If

        Loop

        If DR.HasRows = False Then
            lblGLTotal.Text = "0"
            lblPMTotal.Text = "0"
            lblEETotal.Text = "0"

            lblStatTotal1.Text = "0"
            lblStatTotal2.Text = "0"
            lblStatTotal3.Text = "0"
            lblStatTotal4.Text = "0"
            lblStatTotal5.Text = "0"
            lblStatTotal6.Text = "0"
            lblStatTotal7.Text = "0"
            lblStatTotal8.Text = "0"
            lblStatTotal9.Text = "0"
            lblStatTotal10.Text = "0"
            lblStatTotal11.Text = "0"
            lblStatTotal12.Text = "0"
            lblStatTotal13.Text = "0"
            lblStatTotal14.Text = "0"
            lblStatTotal15.Text = "0"
            lblStatTotal16.Text = "0"
            lblStatTotal17.Text = "0"
        End If

        oConn.Close()
    End Sub

    Private Sub getOverAllEEStats()
        Dim oConn As New SqlConnection
        Dim myTotal As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT * FROM viewProcBMTotal"
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            lblEETotal.Text = CInt(DR("FLTotal").ToString) + CInt(DR("TPTotal").ToString) + CInt(DR("EDSTotal").ToString)
        Loop
        oConn.Close()
    End Sub

    Protected Sub btnRefreshStats_Click(sender As Object, e As EventArgs)
        Me.DoSearchNow()
    End Sub

    Protected Sub tmrRefrehData_Tick(sender As Object, e As EventArgs)
        Me.DoSearchNow()
    End Sub

    Protected Sub lblStatus1_Click(sender As Object, e As EventArgs)
        Dim lbProc As LinkButton = sender
        Dim lbData As String = lbProc.Text
        Select Case lbData
            Case "GL APPROVAL"
                Me.ddlProcessList.SelectedValue = 1
            Case "PM WAITING"
                Me.ddlProcessList.SelectedValue = 2
            Case "ON GOING ADJUSTMENT"
                Me.ddlProcessList.SelectedValue = 3
            Case "PM REPAIR DONE"
                Me.ddlProcessList.SelectedValue = 4
            Case "RETURN TO PM"
                Me.ddlProcessList.SelectedValue = 5
            Case "PE TURNOVER APPROVAL"
                Me.ddlProcessList.SelectedValue = 6
            Case "ON GOING PE REPAIR"
                Me.ddlProcessList.SelectedValue = 7
            Case "PE REPAIR DONE"
                Me.ddlProcessList.SelectedValue = 8
            Case "RETURN TO PE"
                Me.ddlProcessList.SelectedValue = 9
            Case "PM TURNOVER APPROVAL"
                Me.ddlProcessList.SelectedValue = 10
            Case "ACCREDITOR APPROVAL"
                Me.ddlProcessList.SelectedValue = 11
            Case "ACCREDITOR RETURNED TO PM"
                Me.ddlProcessList.SelectedValue = 12
            Case "PM RETURNED TO ACCREDITOR"
                Me.ddlProcessList.SelectedValue = 13
            Case "BM CLOSED"
                Me.ddlProcessList.SelectedValue = 14
            Case "INVALID REQUEST"
                Me.ddlProcessList.SelectedValue = 30
            Case "VOID BM REQUEST"
                Me.ddlProcessList.SelectedValue = 31
            Case "OCAP BM RESOLVED"
                Me.ddlProcessList.SelectedValue = 15
        End Select

        Me.DoSearchNow()

    End Sub
End Class