Imports System.Web
Imports System.Web.UI
Imports Microsoft.AspNet.Identity
Imports Microsoft.AspNet.Identity.EntityFramework
Imports Microsoft.AspNet.Identity.Owin
Imports Microsoft.Owin.Security
Imports Owin
Imports Newtonsoft.Json.Linq
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports System.Drawing

Public Class TEDashBoard
    Inherits System.Web.UI.Page
    Dim inRole As String = String.Empty
    Dim inProc As String = String.Empty
    Dim inLoc As String = String.Empty
    Protected inAccountNo As String = String.Empty
    Dim sqlWhereLoc As String = String.Empty
    Dim sqlWhereProc As String = String.Empty
    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString
    Dim sqlQuery As String = String.Empty

    'Temporary Additional Parameters for EDS-CSP Project rev 11/16/2021
    Dim TElist As New List(Of String)
    Dim TEbmID As String
    Dim TimeOfRequest As String
    Dim GLConfirmOPReqDate As String
    Dim StartOfRepair As String
    Dim EndOfRepair As String
    Dim DateDiffHours As String
    Dim DateDiffDays As String
    Dim FirstShiftIn As Integer = 0
    Dim FirstShiftOut As Integer = 0
    Dim SecondShiftIn As Integer = 0
    Dim SecondShiftOut As Integer = 0
    Dim Remain As Integer = 0
    Dim count As Integer = 0
    Dim FiveHrs As Integer = 0
    Dim TenHrs As Integer = 0
    Dim TwentyFourHrs As Integer = 0
    Dim FourtyEightHrs As Integer = 0


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        If Me.Page.User.Identity.IsAuthenticated = False Then
            Response.Redirect("~/Process/Account/Login.aspx")
        End If

        If Me.Page.User.Identity.IsAuthenticated Then

            Dim mp As MasterPage = Page.Master
            Dim f As Object = mp.FindControl("frm").FindControl("lv1").Controls(0)
            CType(f.FindControl("imgBtnSwitch"), ImageButton).ImageUrl = "~/Assets/Images/PM.png" 'Change from  TE.png to PM.png 6/19/2020

            'CType(Master.Master.FindControl("MainContent").FindControl("imgBtnSwitch"), ImageButton).ImageUrl = "~/Assets/Images/TE.jpg"
            'Master.ImgButtonURL = "~/Assets/Images/TE.jpg"
            'For Each ib As Control In Master.Controls
            '    If (TypeOf ib Is ImageButton) Then
            '        CType(ib, ImageButton).ImageUrl = "~/Assets/Images/TE.jpg"
            '    End If
            'Next

            Dim _ID As FormsIdentity = User.Identity
            Dim _Ticket As FormsAuthenticationTicket = _ID.Ticket
            Dim joUserData As JObject = JObject.Parse(_Ticket.UserData)

            Me.inRole = joUserData("Position")
            Me.inProc = joUserData("Process")
            Me.inLoc = joUserData("Location")
            Me.inAccountNo = joUserData("AccountNo")


            userData_Position.Text = Me.inRole
            userData_Process.Text = Me.inProc
            userData_Location.Text = Me.inLoc

            If Not Me.IsPostBack() Then
                Session.Remove("_recID")
                Session.Remove("_skillLevel")
            End If

            'TE Table Request Count view temporary OFF rev 11/12/2021 
            Me.TETableRequestCount.Visible = True

            'If Not IsPostBack Then
            '    Me.getLocation("")
            '    Me.getLocation(inProc)
            'Else
            '    Me.getLocation(ddlProcID.SelectedItem.Text)
            '    If ddlProcID.SelectedValue <> "0" Then
            '        userData_Process.Text = ddlProcID.SelectedItem.Text
            '    Else
            '        userData_Process.Text = inProc
            '    End If
            'End If

            'Panel2.Visible = False
            Me.getBMStatus()
            'Me.getProcess()
            Me.getBMCase(Me.inProc)
            Me.getBMClassification()
            Me.FillBMRawDataDownloader()

            If Not Me.IsPostBack() Then
                'Temporary remove and must set to the first date of the year.
                'Me.tbxDateFrom.Text = DateTime.Now.AddMonths(-1).ToShortDateString

                Dim year As New DateTime(DateTime.Now.Year, DateTime.Now.Month, 1)
                Me.tbxDateFrom.Text = year.ToShortDateString

                Me.tbxDateTo.Text = DateTime.Now.ToShortDateString
                ddlProcID.SelectedValue = If(ddlProcID.Items.FindByValue(Me.inProc) IsNot Nothing, Me.inProc, "0")


                If Me.inRole = "TEI" Or Me.inRole = "TES" Or Me.inRole = "TED" Then
                    ddlLocID.SelectedValue = 0
                Else
                    ddlLocID.SelectedValue = If(ddlLocID.Items.FindByValue(Me.inLoc) IsNot Nothing, Me.inLoc, "0")
                End If

                Dim uProc As String = ""

                If Me.inRole = "OP" Then
                    SelectAvailableStatus("1") '1 GL APPROVAL
                    sqlWhereLoc = " AND Location='" & inLoc & "' "
                    sqlWhereProc = " AND Process='" & inProc & "' "
                    uProc = "'1'"
                ElseIf Me.inRole = "TE" Then
                    SelectAvailableStatus("(2, 3, 21, 22)") 'From "2 = PM WAITING" to "(2, 3, 21) = PENDING PM" 6/16/2021
                    'sqlWhereLoc = " AND Location='" & inLoc & "' "
                    'sqlWhereProc = " AND Process='" & inProc & "' "
                    sqlWhereLoc = "  "
                    sqlWhereProc = "  " 'Remove location/ process criteria, requested by Jayson Vibora [TE]
                    uProc = "'2','3','21', '22'" '"'2','3','4','5','13'" 'Requested by Sir Mark to display only PM Waiting
                ElseIf Me.inRole = "GL" Then
                    SelectAvailableStatus("1") '1 GL APPROVAL
                    sqlWhereLoc = " AND Location='" & inLoc & "' "
                    sqlWhereProc = " AND Process='" & inProc & "' "
                    uProc = "'1','4'" '"'1','2','3','4','5','6','7','8'" 'Requested by Sir Mark to Display Only GL Approval
                ElseIf Me.inRole = "TEI" Or Me.inRole = "PEI" Then
                    SelectAvailableStatus("11") '11 ACCREDITOR APPROVAL
                    sqlWhereLoc = " AND Location='" & inLoc & "' "
                    sqlWhereProc = " AND Process='" & inProc & "' "
                    uProc = "11" '"'2','3','11','12','13','14'" Requested by Sir Mark to display only Accreditor Approval
                ElseIf Me.inRole = "TES" Then
                    SelectAvailableStatus("32")
                    sqlWhereLoc = " AND Location='" & inLoc & "' "
                    sqlWhereProc = " AND Process='" & inProc & "' "
                    uProc = "32"
                ElseIf Me.inRole = "TED" Then
                    SelectAvailableStatus("14")
                    sqlWhereLoc = " AND Location='" & inLoc & "' "
                    sqlWhereProc = " AND Process='" & inProc & "' "
                    uProc = "14"
                End If

                Dim _searchCriteria As String = StatusListCriteria(uProc)

                If ddlStatus.SelectedValue = "0" Then
                    _searchCriteria = ""
                End If

                initSqlSearchCrit.Value = _searchCriteria

                Me.hfSearchCrit.Value = _searchCriteria

                Me.LoadBMList(_searchCriteria)

                If Me.inProc = "TE" Or Me.inProc = "TEI" Or Me.inProc = "TES" Or Me.inProc = "TED" Then
                    Me.lblPMAndonCount.Text = getPMAndonCount(Me.inProc, Me.inLoc)
                End If

            End If

            'If Me.inProc <> "PE" Then
            '    Me.lblPMAndonCount.Text = getPMAndonCount(Me.inProc, Me.inLoc)
            'End If
        End If

        'Me.displayStatistics()

    End Sub

    Private Sub SelectAvailableStatus(value As String)
        ddlStatus.SelectedValue = If(ddlStatus.Items.FindByValue(value) IsNot Nothing, value, "0")
    End Sub

    Private Function StatusListCriteria(statusIds As String) As String
        If String.IsNullOrWhiteSpace(statusIds) OrElse ddlStatus.SelectedValue = "0" Then Return String.Empty
        Return " AND (BMStatusID IN (" & statusIds & ")) "
    End Function

    Private Sub displayTEStatistic()
        Dim temp_fromDate As Date = Date.Now
        Dim temp_toDate As Date = Date.Now

        Dim prev_fromDate As Date = temp_fromDate.AddDays(-1)
        Dim prev_toDate As Date = temp_toDate.AddDays(-1)

        ' First Shift
        Dim fs_fromDate As DateTime = New DateTime(temp_fromDate.Year, temp_fromDate.Month, temp_fromDate.Day, 8, 0, 0)
        Dim fs_toDate As DateTime = New DateTime(temp_toDate.Year, temp_toDate.Month, temp_toDate.Day, 19, 59, 59)

        ' Second Shift
        Dim ss_fromDate As DateTime = New DateTime(temp_fromDate.Year, temp_fromDate.Month, temp_fromDate.Day, 20, 0, 0)
        Dim ss_toDate As DateTime = New DateTime(temp_toDate.Year, temp_toDate.Month, temp_toDate.Day, 7, 59, 59).AddDays(1)


        Dim locationTemp As String = ""
        If ddlLocID.SelectedValue = "0" Then
            locationTemp = "%"
        Else
            locationTemp = ddlLocID.SelectedValue
        End If

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("sp_GetTEStats", oConn)
                oConn.Open()
                Dim sda As SqlDataAdapter = New SqlDataAdapter(oCmd)
                oCmd.CommandType = CommandType.StoredProcedure
                oCmd.Parameters.AddWithValue("@date1_fs", fs_fromDate)
                oCmd.Parameters.AddWithValue("@date2_fs", fs_toDate)
                oCmd.Parameters.AddWithValue("@date3_ss", ss_fromDate)
                oCmd.Parameters.AddWithValue("@date4_ss", ss_toDate)
                oCmd.Parameters.AddWithValue("@location", locationTemp)
                Using TEtable As New DataTable()
                    sda.Fill(TEtable)
                    If TEtable.Rows.Count > 0 Then
                        lblTO.Text = TEtable.Rows(0).Item("T.O").ToString
                        lblIN_1.Text = TEtable.Rows(0).Item("F_in").ToString
                        lblOUT_1.Text = TEtable.Rows(0).Item("F_out").ToString
                        lblIN_2.Text = TEtable.Rows(0).Item("S_in").ToString
                        lblOUT_2.Text = TEtable.Rows(0).Item("S_out").ToString
                        lblRemain.Text = TEtable.Rows(0).Item("Remain").ToString
                        lblHrs_1.Text = TEtable.Rows(0).Item("6hrs").ToString
                        lblHrs_2.Text = TEtable.Rows(0).Item("12hrs").ToString
                        lblHrs_3.Text = TEtable.Rows(0).Item("24hrs").ToString
                        lblHrs_4.Text = TEtable.Rows(0).Item("48hrs").ToString
                    End If
                    oConn.Close()
                End Using
            End Using
        End Using


    End Sub

    Private Sub displayStatistics()
        'Preserve the original operational scope: first four counts follow process/location;
        'the last two follow the signed-in account across the supported TE processes.
        Dim useAccountScope As Boolean = inRole = "GL" OrElse inRole = "OP"
        Dim selectedProcess As String = If(useAccountScope, inProc, ddlProcID.SelectedValue)
        Dim selectedLocation As String = If(useAccountScope, inLoc, ddlLocID.SelectedValue)
        Dim scope As String = "((@AllProcesses = 1 AND Process IN ('FL','FT','TP','EDS','MEMS')) OR (@AllProcesses = 0 AND Process = @Process)) AND " &
                              "((@AllLocations = 1 AND Location LIKE '%%') OR (@AllLocations = 0 AND Location = @Location))"

        Dim query As String = "SELECT " &
            "COUNT(CASE WHEN BMStatusID = 1 AND TEtoGLReturnBy IS NULL AND TEtoGLReturnDate IS NULL AND " & scope & " THEN 1 END), " &
            "COUNT(CASE WHEN BMStatusID = 1 AND TEtoGLReturnBy IS NOT NULL AND TEtoGLReturnDate IS NOT NULL AND " & scope & " THEN 1 END), " &
            "COUNT(CASE WHEN BMStatusID IN (2,3,21,22) AND " & scope & " THEN 1 END), " &
            "COUNT(CASE WHEN BMStatusID = 4 AND " & scope & " THEN 1 END), " &
            "COUNT(CASE WHEN BMStatusID = 12 AND CurrentTE = @AccountNo AND Process IN ('FL','FT','TP','EDS','MEMS') THEN 1 END), " &
            "COUNT(CASE WHEN BMStatusID = 13 AND AccreditorReturnToPMBy = @AccountNo AND Process IN ('FL','FT','TP','EDS','MEMS') THEN 1 END) " &
            "FROM dbo.TEBMMaintenance WHERE BMStatusID IN (1,2,3,4,12,13,21,22)"

        Try
            Using conn As New SqlConnection(connStr)
                Using cmd As New SqlCommand(query, conn)
                    cmd.Parameters.AddWithValue("@Process", selectedProcess)
                    cmd.Parameters.AddWithValue("@Location", selectedLocation)
                    cmd.Parameters.Add("@AllProcesses", SqlDbType.Bit).Value = Not useAccountScope AndAlso selectedProcess = "0"
                    cmd.Parameters.Add("@AllLocations", SqlDbType.Bit).Value = Not useAccountScope AndAlso selectedLocation = "0"
                    cmd.Parameters.AddWithValue("@AccountNo", inAccountNo)
                    conn.Open()
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            lblGLTotal.Text = reader.GetInt32(0).ToString()
                            lblTEretGL.Text = reader.GetInt32(1).ToString()
                            lblPMTotal.Text = reader.GetInt32(2).ToString()
                            lblPMPETotal.Text = reader.GetInt32(3).ToString()
                            lblRettoTETotal.Text = reader.GetInt32(4).ToString()
                            lblRettoAccTotal.Text = reader.GetInt32(5).ToString()
                        End If
                    End Using
                End Using
            End Using
        Catch ex As SqlException
            'A failed count must not be displayed as a genuine zero.
            System.Diagnostics.Trace.TraceError("TE dashboard indicator query failed (SQL error {0}).", ex.Number)
            lblGLTotal.Text = "N/A"
            lblTEretGL.Text = "N/A"
            lblPMTotal.Text = "N/A"
            lblPMPETotal.Text = "N/A"
            lblRettoTETotal.Text = "N/A"
            lblRettoAccTotal.Text = "N/A"
        End Try
    End Sub

    Private Sub LoadBMList(searchCriteria As String)
        Dim compositeCriteria As String = BuildCompositeCriteria()
        If compositeCriteria IsNot Nothing Then
            searchCriteria = compositeCriteria
            hfSearchCrit.Value = compositeCriteria
        End If
        If Me.inProc = "TE" Or Me.inProc = "TEI" Then
            Me.lblPMAndonCount.Text = getPMAndonCount(Me.inProc, Me.inLoc)
        End If


        displayStatistics()

        'Had to put this method for the TECount rev 11/15/2021
        displayTEStatistic()

        Dim SqlDataSource1 As New SqlDataSource()
        Dim fromDate As String = Me.tbxDateFrom.Text
        Dim toDate As String = Me.tbxDateTo.Text
        Dim specialCritDev As String = ""

        SqlDataSource1.ID = "SqlDataSource1"
        'Me.Page.Controls.Add(SqlDataSource1)
        SqlDataSource1.ConnectionString = Me.connStr

        'ADD column on the PM Category format for the requested MCStatus 11/10/2020
        Dim sqlFields As String = "DISTINCT Priority, TestNoNG, LotNG, QAction, (SELECT bm.BoxNo FROM dbo.TEBMMaintenance AS bm WHERE bm.bmID = g.bmID) AS BoxNo, (SELECT bm.ReqTestNoNG FROM dbo.TEBMMaintenance AS bm WHERE bm.bmID = g.bmID) AS ReqTestNoNG, OPPosition, Designation, CellLine, RepairedByStart, TestFlow, TesterNo, bmID, [Process], [Location], IIF(BMStatusID=14,AccPMCategory,PMCategory) AS PMCategory, BMStatusID, MCType, MCStatus, MCNo, PkgName, DeviceName, LOTNo, RequestItem, RequestedBy, TimeOfRequest, GLConfirmOPReqBy, GLConfirmOPReqDate, PMConfirmGLOPReqDate, BMStatus, PMConfirmGLOPReqBy, StartOfRepair, EndOfRepair, RepairedByEnd, SpecialDevName, BMCaseDefectModeName, CurrentTE, BMProblem, EndBMBy "

        Dim strRTime As String = ""
        Dim strRTimeA As String = ""
        Dim strRTimeB As String = ""

        strRTime += " FORMAT((Convert(decimal,DATEDIFF(minute,TimeOfRequest, IIF(GLConfirmOPReqBy is null,SYSDATETIME(),GLConfirmOPReqDate))) ),'###.##') AS RequestElapsed"
        strRTime += ", FORMAT((Convert(decimal,DATEDIFF(minute,GLConfirmOPReqDate, IIF(PMConfirmGLOPReqBy is null,SYSDATETIME(),PMConfirmGLOPReqDate))) ),'###.##') AS RequestElapsed2"
        strRTime += ", FORMAT((Convert(decimal,DATEDIFF(minute,StartOfRepair, IIF(RepairedByEnd is null,SYSDATETIME(),EndOfRepair))) ),'###.##') AS RequestElapsed3 "

        'for PE or EE only
        If inRole = "EE" Or Me.inRole = "PE" Or inRole = "CC" Or inRole = "VIS" Then
            strRTimeA += " FORMAT((Convert(decimal,DATEDIFF(minute,a.TimeOfRequest, IIF(a.GLConfirmOPReqBy is null,SYSDATETIME(),a.GLConfirmOPReqDate))) ),'###.##') AS RequestElapsed"
            strRTimeA += ", FORMAT((Convert(decimal,DATEDIFF(minute,a.GLConfirmOPReqDate, IIF(a.PMConfirmGLOPReqBy is null,SYSDATETIME(),a.PMConfirmGLOPReqDate))) ),'###.##') AS RequestElapsed2"
            strRTimeA += ", FORMAT((Convert(decimal,DATEDIFF(minute,a.StartOfRepair, IIF(a.RepairedByEnd is null,SYSDATETIME(),a.EndOfRepair))) ),'###.##') AS RequestElapsed3 "

            strRTimeB += " FORMAT((Convert(decimal,DATEDIFF(minute,b.TimeOfRequest, IIF(b.GLConfirmOPReqBy is null,SYSDATETIME(),b.GLConfirmOPReqDate))) ),'###.##') AS RequestElapsed"
            strRTimeB += ", FORMAT((Convert(decimal,DATEDIFF(minute,b.GLConfirmOPReqDate, IIF(b.PMConfirmGLOPReqBy is null,SYSDATETIME(),b.PMConfirmGLOPReqDate))) ),'###.##') AS RequestElapsed2"
            strRTimeB += ", FORMAT((Convert(decimal,DATEDIFF(minute,b.StartOfRepair, IIF(b.RepairedByEnd is null,SYSDATETIME(),b.EndOfRepair))) ),'###.##') AS RequestElapsed3 "
        End If


        'debug this part
        'strRTime = strRTime & ",' '  AS RequestElapsed2 "
        'strRTime = strRtime & ", ' ' AS RequestElapsed3 "
        'If inRole = "TE" Or inRole = "TEI" Then


        If ddlLocID.SelectedIndex = "0" Then
                sqlWhereLoc = "Location LIKE '%%' "
            Else
                sqlWhereLoc = "Location='" & ddlLocID.SelectedValue & "' "
            End If



        'Else
        '    sqlWhereLoc = "Location='" & inLoc & "' "
        'End If

        'If ddlLocID.SelectedValue = "0" And userData_Location.Text <> "<    >" And (inRole <> "OP" And inRole <> "GL") Then sqlWhereLoc = ""
        'sqlWhereProc = " AND Process='" & inProc & "' "


        If ddlProcID.SelectedIndex = "0" Then
            sqlWhereProc = ""
        Else
            sqlWhereProc = " AND Process='" & ddlProcID.SelectedValue & "' "
        End If

        If cbIsSpecialDev.Checked = True Then
            specialCritDev = " AND SpecialDevName IS NOT Null "
        End If

        If tbxDeviceName.Text <> "" Then
            specialCritDev += " AND DeviceName LIKE '%" & tbxDeviceName.Text & "%' "
        End If

        Dim dateRangecrit As String = "Convert(DATE,OccurrenceDate) BETWEEN '" & fromDate & " 07:30:00 ' AND '" & toDate & " 07:30:00 ' AND"

        'added dateRangecrit in the query for additinal parameter 9-7-2020
        'NOTE: Replace the arrangement of the "TimeofRequest" From DESC to ASC rev 10/16/2020
        'SqlDataSource1.SelectCommand = "SELECT " & sqlFields & ", " & strRTime & " FROM gridTEData AS g WHERE " & dateRangecrit & Me.sqlWhereLoc & " " & Me.sqlWhereProc & " " & searchCriteria & specialCritDev & " ORDER BY TimeofRequest DESC"
        Dim rawQUery As String = "SELECT " & sqlFields & " FROM gridTEData AS g WHERE " & Me.sqlWhereLoc & " " & Me.sqlWhereProc & " " & searchCriteria & specialCritDev & " ORDER BY TimeofRequest DESC"
        SqlDataSource1.SelectCommand = "SELECT " & sqlFields & " FROM gridTEData AS g WHERE " & dateRangecrit & " " & Me.sqlWhereLoc & " " & Me.sqlWhereProc & " " & searchCriteria & specialCritDev & " ORDER BY TimeofRequest ASC"

        GridView1.DataSource = SqlDataSource1
        GridView1.DataBind()

        HiddenField1.Value = SqlDataSource1.SelectCommand.ToString

        For Each grow As GridViewRow In GridView1.Rows
            If grow.Cells(2).Text = "PRIORITY" Then
                grow.ForeColor = Color.Blue
                grow.Font.Bold = True
            ElseIf grow.Cells(2).Text = "QUALITY BM" Then
                grow.ForeColor = Color.Red
                grow.Font.Bold = True
            ElseIf grow.Cells(2).Text = "INTERNAL TE DEFECT" Then
                grow.ForeColor = Color.DarkViolet
                grow.Font.Bold = True
            End If
        Next
    End Sub

    Private Sub exportToCSV()
        Using con As New SqlConnection(Me.connStr)
            Using cmd As New SqlCommand(HiddenField1.Value)
                Using sda As New SqlDataAdapter()
                    cmd.Connection = con
                    sda.SelectCommand = cmd
                    Using dtSpecialDevice As New DataTable
                        sda.Fill(dtSpecialDevice)
                        If dtSpecialDevice.Rows.Count > 0 Then
                            'Build the CSV file data as a Comma separated string.
                            Dim csv As String = String.Empty
                            Dim notIncludedCOl As Integer = 4
                            Dim iCtr As Integer = 0
                            For Each column As DataColumn In dtSpecialDevice.Columns
                                'Add the Header row for CSV file.
                                If iCtr < (dtSpecialDevice.Columns.Count - notIncludedCOl) Then
                                    csv += column.ColumnName + ","c
                                End If

                                iCtr += 1
                            Next

                            'Add new line.
                            csv += vbCr & vbLf

                            For Each row As DataRow In dtSpecialDevice.Rows
                                Dim aCtr As Integer = 0
                                For Each column As DataColumn In dtSpecialDevice.Columns
                                    'Add the Data rows.
                                    If aCtr < (dtSpecialDevice.Columns.Count - notIncludedCOl) Then
                                        csv += row(column.ColumnName).ToString().Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                    End If
                                    aCtr += 1
                                Next

                                'Add new line.
                                csv += vbCr & vbLf

                            Next

                            'Download the CSV file.
                            Response.Clear()
                            Response.Buffer = True
                            Dim categoryId As Integer, stageIndex As Integer
                            Dim fileName As String = If(TryCompositeStatus(categoryId, stageIndex), BuildRawDataFileName(), "TE_RawDataDownload.csv")
                            Response.AddHeader("content-disposition", "attachment;filename=" & fileName)
                            Response.Charset = ""
                            Response.ContentType = "application/text"
                            Response.Output.Write(csv)
                            Response.Flush()
                            Response.End()
                        End If
                    End Using
                End Using
            End Using
        End Using

    End Sub

    Protected Sub GridView1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles GridView1.SelectedIndexChanged
        Dim _ID As FormsIdentity = User.Identity
        Dim _Ticket As FormsAuthenticationTicket = _ID.Ticket
        Dim joUserData As JObject = JObject.Parse(_Ticket.UserData)
        Dim strTemp As String = String.Empty

        If joUserData.ContainsKey(GridView1.SelectedRow.Cells(10).Text) Then
            strTemp = joUserData(GridView1.SelectedRow.Cells(10).Text)
        Else
            strTemp = "No License"
        End If

        Session("_skillLevel") = strTemp

        Session("_recID") = GridView1.SelectedValue

        'Session("Process") = GridView1.SelectedRow.Cells(1).Text

        Response.Redirect("~\Process\TE\eRequest.aspx?recID=" & GridView1.SelectedValue)

    End Sub

    Private Function getPMAndonCount(myProcess As String, myLocation As String) As String

        Dim fLoc As String = " AND [Location]='" & myLocation & "'"
        Dim fProc As String = " AND Process = '" & myProcess & "'"

        If ddlLocID.SelectedIndex = 0 Then
            fLoc = " AND bmID <> '0' "
        Else
            fLoc = " AND Location = '" + ddlLocID.SelectedValue + "'"
        End If

        If ddlProcID.SelectedIndex = 0 Then
            fProc = " AND bmID <> '0' "
        Else
            fProc = " AND Process = '" + ddlProcID.SelectedValue + "'"
        End If

        Using oConn As New SqlConnection(connStr)

            Using oCmd As New SqlCommand("SELECT COUNT(GLAndon) AS rCount FROM TEBMMaintenance WHERE GLAndon='YES' " & fLoc & " " & fProc & " AND BMStatusID in ('3', '21') ", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        Return myReader("rCount").ToString()
                    End If
                End While

                Return "0"

                oConn.Close()
            End Using
        End Using
    End Function

    Private Sub getLocation(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT LocID, LocName FROM Location WHERE Process='" & proc & "' ORDER BY Process", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlLocID.DataSource = oCmd.ExecuteReader()
                    ddlLocID.DataTextField = "LocName"
                    ddlLocID.DataValueField = "LocID"
                    ddlLocID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlLocID.Items.Insert(0, New ListItem("All Location", "0"))
        End If
    End Sub

    Private Sub getBMCase(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT [BMCaseID], [BMCase] FROM [TECase] WHERE Process='" & proc & "' ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlFilter.DataSource = oCmd.ExecuteReader()
                    ddlFilter.DataTextField = "BMCase"
                    ddlFilter.DataValueField = "BMCaseID"
                    ddlFilter.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlFilter.Items.Insert(0, New ListItem("Select", "0"))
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

    ' These are dashboard filter keys only, never persisted workflow status IDs.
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

    Private Function BuildCompositeCriteria(Optional includeGridSearch As Boolean = True) As String
        Dim categoryId As Integer, stageIndex As Integer
        If Not TryCompositeStatus(categoryId, stageIndex) Then Return Nothing

        Dim criteria As String = " AND PMCategoryID = " &
            categoryId.ToString(System.Globalization.CultureInfo.InvariantCulture) &
            " AND BMStatusID IN (" & CompositeStatusIds(stageIndex) & ") "

        If ddlProcID.SelectedValue <> "0" Then
            criteria &= " AND Process = '" & ddlProcID.SelectedValue.Replace("'", "''") & "' "
        End If
        If ddlLocID.SelectedValue <> "0" Then
            criteria &= " AND Location = '" & ddlLocID.SelectedValue.Replace("'", "''") & "' "
        End If
        If cbQuality.Checked Then
            criteria &= " AND Priority = 'QUALITY BM' "
        End If
        ' The raw-data view does not expose bmID, RequestItem or TestNoNG.
        ' Preserve the separate category-download scope; grid search applies to the grid CSV.
        If includeGridSearch Then
            criteria &= BuildCompositeSearchCriteria()
        End If
        Return criteria
    End Function

    Private Function BuildCompositeSearchCriteria() As String
        Dim criteria As String = ""
        If tbxSearch.Text <> "" Then
            Dim term As String = tbxSearch.Text.Replace("'", "''")
            Dim bmId As Integer
            Dim bmIdCriteria As String = ""
            If Integer.TryParse(tbxSearch.Text.Trim(), bmId) AndAlso bmId > 0 Then
                bmIdCriteria = "bmID = " & bmId.ToString(System.Globalization.CultureInfo.InvariantCulture) & " OR "
            End If
            criteria &= " AND (" & bmIdCriteria & "mcNo LIKE '%" & term &
                "%' OR DeviceName LIKE '%" & term & "%' OR LOTNo LIKE '%" & term &
                "%' OR PkgName LIKE '%" & term & "%' OR TesterNo LIKE '%" & term &
                "%' OR RepairedByEnd LIKE '%" & term & "%' OR TestNoNG LIKE '%" & term & "%') "
        End If
        If ddlFilter.SelectedValue <> "0" AndAlso ddlFilter.SelectedItem IsNot Nothing Then
            criteria &= " AND RequestItem = '" & ddlFilter.SelectedItem.Text.Replace("'", "''") & "' "
        End If
        Return criteria
    End Function

    Private Function ReloadComposite(Optional resetPage As Boolean = True) As Boolean
        Dim criteria As String = BuildCompositeCriteria()
        If criteria Is Nothing Then Return False
        If resetPage Then GridView1.PageIndex = 0
        initSqlSearchCrit.Value = "0"
        LoadBMList(criteria)
        Return True
    End Function

    Private Const DoneBMStatusValue As String = "(4, 11, 12, 13, 14)"

    ' All BM Classification retains the original TE Maintenance scope.
    Private Function DoneBMRawCategory() As String
        Dim categoryId As Integer
        If Integer.TryParse(ddlBmClass.SelectedValue, categoryId) AndAlso
            categoryId >= 7 AndAlso categoryId <= 12 Then
            Return categoryId.ToString(System.Globalization.CultureInfo.InvariantCulture)
        End If
        Return "0"
    End Function

    Private Function EffectiveRawCategory() As String
        If ddlStatus.SelectedValue = DoneBMStatusValue Then Return DoneBMRawCategory()
        Return ddlRawData.SelectedValue
    End Function

    Private Function FYIDatabaseLabel() As String
        Dim item As ListItem = ddlBmClass.Items.FindByValue("8")
        If item Is Nothing Then Return "PMCategoryID 8 not found in PMCategory; verify mapping before deployment."
        Return "PMCategoryID 8 database label: " & item.Text & ". Legacy raw-data label: YIELD GROUP. Verify FYI/FQI mapping."
    End Function

    ' A composite status owns its classification. Lock the redundant selectors
    ' while it is active, and restore the independent selections on exit.
    Private Sub SyncCompositeSelectors()
        Dim ordinaryDone As Boolean = ddlStatus.SelectedValue = DoneBMStatusValue
        ' Restore the independent raw-data selection before entering another mode.
        If Not ordinaryDone AndAlso ViewState("PreviousDoneRaw") IsNot Nothing Then
            Dim previousRaw As String = CStr(ViewState("PreviousDoneRaw"))
            If ddlRawData.Items.FindByValue(previousRaw) IsNot Nothing Then ddlRawData.SelectedValue = previousRaw
            ddlRawData.Enabled = True
            ddlRawData.ToolTip = ""
            ViewState.Remove("PreviousDoneRaw")
        End If

        Dim categoryId As Integer, stageIndex As Integer
        If TryCompositeStatus(categoryId, stageIndex) Then
            If ViewState("PreviousCompositeClass") Is Nothing Then
                ViewState("PreviousCompositeClass") = ddlBmClass.SelectedValue
                ViewState("PreviousCompositeRaw") = ddlRawData.SelectedValue
            End If
            Dim categoryValue As String = categoryId.ToString(System.Globalization.CultureInfo.InvariantCulture)
            If ddlBmClass.Items.FindByValue(categoryValue) IsNot Nothing Then
                ddlBmClass.SelectedValue = categoryValue
            End If
            ddlBmClass.Enabled = False
            ddlBmClass.ToolTip = "Classification is included in the selected BM STATUS."
            Dim rawItem As ListItem = ddlRawData.Items.FindByValue("COMPOSITE")
            If rawItem Is Nothing Then
                rawItem = New ListItem("", "COMPOSITE")
                ddlRawData.Items.Add(rawItem)
            End If
            rawItem.Text = ddlStatus.SelectedItem.Text
            ddlRawData.SelectedValue = "COMPOSITE"
            ddlRawData.Enabled = False
            ddlRawData.ToolTip = "Raw data follows the selected BM STATUS and date, process, location and quality filters."
            If categoryId = 8 Then ddlRawData.ToolTip &= " " & FYIDatabaseLabel()
        ElseIf ViewState("PreviousCompositeClass") IsNot Nothing Then
            Dim oldClass As String = CStr(ViewState("PreviousCompositeClass"))
            Dim oldRaw As String = CStr(ViewState("PreviousCompositeRaw"))
            If ddlBmClass.Items.FindByValue(oldClass) IsNot Nothing Then ddlBmClass.SelectedValue = oldClass
            Dim rawItem As ListItem = ddlRawData.Items.FindByValue("COMPOSITE")
            If rawItem IsNot Nothing Then ddlRawData.Items.Remove(rawItem)
            If ddlRawData.Items.FindByValue(oldRaw) IsNot Nothing Then ddlRawData.SelectedValue = oldRaw
            ddlBmClass.Enabled = True
            ddlRawData.Enabled = True
            ddlBmClass.ToolTip = ""
            ddlRawData.ToolTip = ""
            ViewState.Remove("PreviousCompositeClass")
            ViewState.Remove("PreviousCompositeRaw")
        End If

        If ordinaryDone Then
            If ViewState("PreviousDoneRaw") Is Nothing Then ViewState("PreviousDoneRaw") = ddlRawData.SelectedValue
            Dim rawCategory As String = DoneBMRawCategory()
            If ddlRawData.Items.FindByValue(rawCategory) IsNot Nothing Then ddlRawData.SelectedValue = rawCategory
            ddlRawData.Enabled = False
            ddlRawData.ToolTip = "For Done BM, raw data follows BM Classification. All BM Classification exports TE Maintenance only."
            If rawCategory = "8" Then ddlRawData.ToolTip &= " " & FYIDatabaseLabel()
        End If
    End Sub

    Protected Sub SyncCompositeSelectors_PreRender(sender As Object, e As EventArgs) Handles Me.PreRender
        SyncCompositeSelectors()
    End Sub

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
            ddlStatus.Items.Insert(ddlStatus.Items.Count, New ListItem("CANCELLED REQUEST", "30"))

            For stage As Integer = 0 To CompositeStages.Length - 1
                For category As Integer = 0 To CompositeCategories.Length - 1
                    ddlStatus.Items.Add(New ListItem(CompositeCategories(category) & " " & CompositeStages(stage), CompositeKey(category + 7, stage)))
                Next
            Next

        End If
    End Sub

    Protected Sub ddlStatus_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlStatus.SelectedIndexChanged, ddlBmClass.SelectedIndexChanged
        SyncCompositeSelectors()
        If ReloadComposite() Then Return
        If Me.IsPostBack() Then
            Dim _searchCriteria As String = String.Empty
            If ddlStatus.SelectedValue = "(2, 3, 21, 22)" Then
                _searchCriteria = " AND BMStatusID in " & ddlStatus.SelectedValue & " "
            ElseIf ddlStatus.SelectedValue = "(4, 11, 12, 13, 14)" Then
                _searchCriteria = " AND BMStatusID in " & ddlStatus.SelectedValue & " "
            ElseIf ddlStatus.SelectedValue = "12" Then
                'Additional criteria for the Request returned Accreditor to TE monitoring 6/10/2021 
                _searchCriteria = " AND BMStatusID='" & ddlStatus.SelectedValue & "' AND CurrentTE='" & inAccountNo & "' "
            Else

                If ddlStatus.SelectedValue = 0 Then
                    _searchCriteria = " "
                Else
                    _searchCriteria = " AND BMStatusID='" & ddlStatus.SelectedValue & "' "
                End If


            End If

            If ddlStatus.SelectedValue <> "11" And ddlStatus.SelectedValue <> "32" Then
                If ddlBmClass.SelectedValue = 7 Then
                    _searchCriteria += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
                ElseIf ddlBmClass.SelectedValue = 8 Then
                    _searchCriteria += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
                ElseIf ddlBmClass.SelectedValue = 9 Then
                    _searchCriteria += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
                ElseIf ddlBmClass.SelectedValue = 10 Then
                    _searchCriteria += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
                ElseIf ddlBmClass.SelectedValue = 11 Then
                    _searchCriteria += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
                ElseIf ddlBmClass.SelectedValue = 12 Then
                    _searchCriteria += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
                Else
                    _searchCriteria += " And PMCategoryID Not In ('7','8','9','10','11','12')  "
                End If
            End If




            'If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " And Process='" & ddlProcID.SelectedItem.Text & "' "
            'If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

            If ddlProcID.SelectedValue <> "0" Then
                'additional settings on the "ALL" value in the query 9-7-2020
                If ddlProcID.SelectedItem.Text = "ALL" Then
                    _searchCriteria += " AND Process IN ('FL','FT','TP','EDS','MEMS')"
                Else
                    _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
                End If

            End If

            'If Me.ddlStatus.SelectedValue = "0" Then
            '    _searchCriteria = ""
            'End If
            initSqlSearchCrit.Value = "0"
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If
    End Sub

    Public Overrides Sub VerifyRenderingInServerForm(control As Control)
        ' Confirms that an HtmlForm control is rendered for the specified ASP.NET
        '           server control at run time.     
        '  
    End Sub

    Protected Sub btnExportMHExcel_Click(sender As Object, e As EventArgs) Handles btnExportMHExcel.Click
        Dim compositeCriteria As String = BuildCompositeCriteria(False)
        If compositeCriteria IsNot Nothing Then
            If cbIsSpecialDev.Checked Then
                LoadBMList(BuildCompositeCriteria())
                exportToCSV()
            Else
                ExportFLRawData(compositeCriteria)
            End If
            Return
        End If
        'If GridView1.Rows.Count > 0 Then
        '    'Try
        '    '    GridView1.Columns(0).Visible = False
        '    '    Response.ClearContent()
        '    '    Response.Buffer = True
        '    '    Response.AddHeader("content-disposition", String.Format("attachment; filename={0}", "MachineHistory.xls"))
        '    '    Response.ContentEncoding = Encoding.UTF8
        '    '    Response.ContentType = "application/ms-excel"
        '    '    Dim sw As New StringWriter()
        '    '    Dim htw As New HtmlTextWriter(sw)
        '    '    GridView1.RenderControl(htw)
        '    '    Response.Write(sw.ToString())
        '    '    Response.[End]()

        '    'Catch ex As Exception
        '    'Finally
        '    '    GridView1.Columns(0).Visible = True
        '    'End Try
        'End If

        If cbIsSpecialDev.Checked = True Then
            exportToCSV()
            Exit Sub
        End If


        Dim _searchStat As String = String.Empty

        'additional ElseIF statement that will screen query from "=" to "IN" value 11/6/2020
        If ddlStatus.SelectedValue = "(4, 11, 12, 13, 14)" Or ddlStatus.SelectedValue = "(2, 3, 21, 22)" Then
            _searchStat = " AND BMStatusID in " & ddlStatus.SelectedValue & " "
        ElseIf ddlStatus.SelectedValue = "12" Then
            'Additional criteria for the Request returned Accreditor to TE monitoring 6/10/2021 
            _searchStat = " AND BMStatusID='" & ddlStatus.SelectedValue & "' AND CurrentTE='" & inAccountNo & "' "
        ElseIf ddlStatus.SelectedValue = "0" Then
            _searchStat = ""
        Else
            _searchStat = " AND BMStatusID= " & ddlStatus.SelectedValue & " "
        End If

        Dim rawCategory As String = EffectiveRawCategory()
        If rawCategory = "0" Then
            _searchStat += " And PMCategoryID Not In ('7','8','9','10','11','12')  "
        Else
            _searchStat += " AND PMCategoryID=" & rawCategory & " "
        End If

        'If ddlBmClass.SelectedValue = 7 Then
        '    _searchStat += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
        'ElseIf ddlBmClass.SelectedValue = 8 Then
        '    _searchStat += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
        'ElseIf ddlBmClass.SelectedValue = 9 Then
        '    _searchStat += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
        'ElseIf ddlBmClass.SelectedValue = 10 Then
        '    _searchStat += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
        'ElseIf ddlBmClass.SelectedValue = 11 Then
        '    _searchStat += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
        'ElseIf ddlBmClass.SelectedValue = 12 Then
        '    _searchStat += " AND PMCategoryID=" & ddlBmClass.SelectedValue & " "
        'Else
        '    _searchStat += " And PMCategoryID Not In ('7','8','9','10','11','12')  "
        'End If


        'If ddlStatus.SelectedValue = 3 Then
        Dim _searchCriteria As String = _searchStat

        If ddlProcID.SelectedValue <> "0" Then
            'additional settings on the "ALL" value in the query 9-3-2020
            If ddlProcID.SelectedValue = "0" Then
                _searchCriteria += " AND Process IN ('FL','FT','TP','EDS','MEMS')"
            Else
                _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            End If
        End If

        If ddlLocID.SelectedIndex = "0" Then
            _searchCriteria += " AND Location LIKE '%%' "
        Else
            _searchCriteria += " AND Location= '" & ddlLocID.SelectedValue & "' "
        End If

        'If Me.ddlStatus.SelectedValue = "0" Then
        '    Dim myCrit As String = ""
        '    If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
        '    If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedValue.ToString() & "' "

        '    _searchCriteria = myCrit
        'End If

        'If initSqlSearchCrit.Value <> "0" Then
        '    ExportFLRawData(initSqlSearchCrit.Value)
        'Else
        ExportFLRawData(_searchCriteria)
        ' End If



    End Sub

    Protected Sub GridView1_PageIndexChanging(sender As Object, e As GridViewPageEventArgs)
        GridView1.PageIndex = e.NewPageIndex
        LoadBMList(Me.hfSearchCrit.Value)
    End Sub

    Protected Sub tbxDateFrom_TextChanged(sender As Object, e As EventArgs) Handles tbxDateFrom.TextChanged
        If ReloadComposite() Then Return
        If Me.IsPostBack() Then

            Dim _searchCriteria As String = String.Empty

            'additional ElseIF statement that will screen query from "=" to "IN" value 11/6/2020
            If ddlStatus.SelectedValue = "(4, 11, 12, 13, 14)" Or ddlStatus.SelectedValue = "(2, 3, 21, 22)" Then
                _searchCriteria = " AND BMStatusID IN " & ddlStatus.SelectedValue & " "
            ElseIf ddlStatus.SelectedValue = "12" Then
                'Additional criteria for the Request returned Accreditor to TE monitoring 6/10/2021 
                _searchCriteria = " AND BMStatusID = '" & ddlStatus.SelectedValue & "' AND CurrentTE='" & inAccountNo & "' "
            ElseIf ddlStatus.SelectedValue = "0" Then 'Add this code for checking when the selected value set to ALL
                _searchCriteria = ""
            Else
                _searchCriteria = " AND BMStatusID=" & ddlStatus.SelectedValue & " "
            End If

            If ddlProcID.SelectedValue <> "0" Then
                'additional settings on the "ALL" value in the query 9-7-2020
                If ddlProcID.SelectedItem.Text = "ALL" Then
                    _searchCriteria += " AND Process IN ('FL','FT','TP','EDS','MEMS')"
                Else
                    _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
                End If
            End If

            If ddlLocID.SelectedIndex = "0" Then
                _searchCriteria += " AND Location LIKE '%%' "
            Else
                _searchCriteria += " AND Location= '" & ddlLocID.SelectedValue & "' "
            End If

            'Temporary remove the "ddlLocID.SelectedValue.ToString()" due to not working had to use the "Location like = '%%' 6/10/2021"
            'If ddlLocID.SelectedValue <> "0" Then _searchCriteria += ""
            'If Me.ddlStatus.SelectedValue = "0" Then
            '    Dim myCrit As String = ""
            '    If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            '    If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedValue.ToString() & "' "

            '    _searchCriteria = myCrit
            'End If

            initSqlSearchCrit.Value = "0"
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If
    End Sub

    Protected Sub tbxDateTo_TextChanged(sender As Object, e As EventArgs) Handles tbxDateTo.TextChanged
        If ReloadComposite() Then Return
        If Me.IsPostBack() Then
            Dim _searchCriteria As String

            If ddlStatus.SelectedValue = "12" Then
                'Additional criteria for the Request returned Accreditor to TE monitoring 6/10/2021 
                '_searchCriteria = " AND BMStatusID IN " & ddlStatus.SelectedValue & " AND CurrentTE='" & inAccountNo & "' "
                _searchCriteria = " AND BMStatusID = " & ddlStatus.SelectedValue & " "
            ElseIf ddlStatus.SelectedValue = "(2, 3, 21, 22)" Or ddlStatus.SelectedValue = "(2, 3, 21, 22)" Or ddlStatus.SelectedValue = "(4, 11, 12, 13, 14)" Then
                _searchCriteria = " AND BMStatusID IN " & ddlStatus.SelectedValue & " "
            Else
                _searchCriteria = " AND BMStatusID ='" & ddlStatus.SelectedValue & "' "
            End If

            If ddlProcID.SelectedValue <> "0" Then
                'additional settings on the "ALL" value in the query 9-7-2020
                If ddlProcID.SelectedItem.Text = "ALL" Then
                    _searchCriteria += " AND Process IN ('FL','FT','TP','EDS','MEMS')"
                Else
                    _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
                End If
            End If
            If ddlLocID.SelectedValue <> "0" Then
                _searchCriteria += " AND Location='" & ddlLocID.SelectedValue.ToString() & "' "
            End If

            If Me.ddlStatus.SelectedValue = "0" Then
                Dim myCrit As String = ""
                If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
                If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedValue.ToString() & "' "

                _searchCriteria = myCrit
            End If

            initSqlSearchCrit.Value = "0"
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If
    End Sub

    'Protected Sub ddlLocID_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlLocID.SelectedIndexChanged
    '    If Me.IsPostBack() Then
    '        Dim _searchCriteria As String = " AND BMStatusID=" & ddlStatus.SelectedValue & " "
    '        If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
    '        If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

    '        If Me.ddlStatus.SelectedValue = "0" Then
    '            Dim myCrit As String = ""
    '            If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
    '            If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

    '            _searchCriteria = myCrit
    '        End If
    '        initSqlSearchCrit.Value = "0"
    '        Me.hfSearchCrit.Value = _searchCriteria
    '        Me.LoadBMList(_searchCriteria)
    '    End If
    'End Sub

    Private Sub getOverAllEEStats()
        Dim oConn As New SqlConnection
        Dim myTotal As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "select case when COUNT(BMStatusID) <0 then 0 else COUNT(BMStatusID) end BMCount from TEBMMaintenance WHERE BMStatusID = 6"
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        'Do While DR.Read
        '    'lblEETotal.Text = CInt(DR("FLTotal").ToString) + CInt(DR("TPTotal").ToString) + CInt(DR("EDSTotal").ToString)
        '    lblEETotal.Text = DR("BMCount").ToString()
        'Loop
        oConn.Close()
    End Sub

    'Protected Sub ddlProcID_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlProcID.SelectedIndexChanged
    '    'If Me.IsPostBack() Then
    '    '    'Dim _searchCriteria As String = " AND BMStatusID=" & ddlStatus.SelectedValue & " "
    '    '    'If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
    '    '    'If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

    '    '    'If Me.ddlStatus.SelectedValue = "0" Then
    '    '    '    Dim myCrit As String = ""
    '    '    '    If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
    '    '    '    If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

    '    '    '    _searchCriteria = myCrit
    '    '    'End If
    '    '    'Me.hfSearchCrit.Value = _searchCriteria
    '    '    'Me.LoadBMList(_searchCriteria)

    '    '    'Using oConn As New SqlConnection(connStr)
    '    '    '    Using oCmd As New SqlCommand("SELECT LocID, LocName FROM Location WHERE Process='" & ddlProcID.SelectedItem.Text & "'", oConn)
    '    '    '        oCmd.CommandType = CommandType.Text
    '    '    '        oConn.Open()
    '    '    '        ddlLocID.DataSource = oCmd.ExecuteReader()
    '    '    '        ddlLocID.DataTextField = "LocName"
    '    '    '        ddlLocID.DataValueField = "LocID"
    '    '    '        ddlLocID.DataBind()
    '    '    '        oConn.Close()
    '    '    '    End Using
    '    '    'End Using
    '    '    'initSqlSearchCrit.Value = "0"
    '    '    'ddlLocID.Items.Insert(0, New ListItem("ALL LOCATIONS", "0"))
    '    'End If
    'End Sub

    Private Function BuildRawDataFileName() As String
        Dim categoryId As Integer, stageIndex As Integer
        Dim category As String = If(ddlRawData.SelectedItem IsNot Nothing, ddlRawData.SelectedItem.Text, "DONE BM")
        If TryCompositeStatus(categoryId, stageIndex) Then
            category = ddlStatus.SelectedItem.Text
        ElseIf ddlStatus.SelectedValue = DoneBMStatusValue Then
            Dim rawItem As ListItem = ddlRawData.Items.FindByValue(DoneBMRawCategory())
            If rawItem IsNot Nothing Then category = rawItem.Text
        End If
        Dim process As String = If(ddlProcID.SelectedValue = "0", "ALL", ddlProcID.SelectedValue)
        Dim location As String = If(ddlLocID.SelectedValue = "0", "ALL", ddlLocID.SelectedValue)

        Return "TE_RawData_" & RawDataFilePart(category) &
            "_" & RawDataFilePart(process) &
            "_" & RawDataFilePart(location) &
            "_" & RawDataFileDate(tbxDateFrom.Text) &
            "_to_" & RawDataFileDate(tbxDateTo.Text) & ".csv"
    End Function

    Private Function RawDataFilePart(value As String) As String
        'Keep response filenames ASCII-safe and free of header/path separators.
        Dim part As String = System.Text.RegularExpressions.Regex.Replace(value.ToUpperInvariant(), "[^A-Z0-9-]+", "_").Trim("_"c)
        Return If(part.Length = 0, "UNKNOWN", part)
    End Function

    Private Function RawDataFileDate(value As String) As String
        Dim selectedDate As DateTime
        If DateTime.TryParse(value, selectedDate) Then
            Return selectedDate.ToString("yyyyMMdd", System.Globalization.CultureInfo.InvariantCulture)
        End If
        Return RawDataFilePart(value)
    End Function

    Private Sub ExportFLRawData(_critSQL As String)
        Dim fromDate As String = Me.tbxDateFrom.Text
        Dim toDate As String = Me.tbxDateTo.Text

        If inRole = "PE" Or inRole = "TE" Then

            'If ddlProcID.SelectedValue = "0" Or ddlLocID.SelectedValue = "0" Then
            '    ExportDataFromGrid(fromDate, toDate)
            '    Exit Sub
            'End If


            If ddlLocID.SelectedValue <> "0" Then
                sqlWhereLoc = " AND Location='" & ddlLocID.SelectedValue.ToString() & "' "
            Else
                sqlWhereLoc = ""
            End If

            If ddlProcID.SelectedValue <> "0" Then
                sqlWhereProc = " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            Else
                sqlWhereProc = ""
            End If

        Else
            sqlWhereLoc = " AND Location='" & inLoc & "' "
            If ddlLocID.SelectedIndex = "0" Then sqlWhereLoc = ""
            sqlWhereProc = " AND Process='" & inProc & "' "
        End If

        'Retain the legacy export eligibility rules; the filename now reflects the
        'selected filters rather than the signed-in process alone.
        Select Case Me.inProc
            Case "FL", "TP", "EDS", "DB", "MP", "FT", "PL", "WB", "DC", "PE", "TE"
                'Supported raw data export processes.
            Case Else
                Exit Sub
        End Select

        Dim rawDataFileName As String = BuildRawDataFileName()

        Dim dateRangeforBMClosed = ""
        'If ddlProcessList.SelectedValue = "14" Then
        dateRangeforBMClosed = " Convert(Date, OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "' "
        'Else
        'dateRangeforBMClosed = " BMStatusID <> 0 "
        'End If
        Dim sqlStrCmd As String = "SELECT * FROM TEFinalRawData_Ver2 WHERE " & dateRangeforBMClosed & _critSQL '& " " & Me.sqlWhereProc & " " & Me.sqlWhereLoc
        Using con As New SqlConnection(Me.connStr)
            Using cmd As New SqlCommand(sqlStrCmd)
                Using sda As New SqlDataAdapter()
                    cmd.Connection = con
                    sda.SelectCommand = cmd
                    Using dt As New DataTable()
                        sda.Fill(dt)

                        'Build the CSV file data as a Comma separated string.
                        Dim csv As String = String.Empty

                        'Adjust notIncludedCOl from 4 to 3 so we can view the additional coloumn needed 10-6-2020
                        Dim notIncludedCOl As Integer = 0

                        Dim iCtr As Integer = 0
                        For Each column As DataColumn In dt.Columns
                            'Add the Header row for CSV file.
                            If iCtr < (dt.Columns.Count - notIncludedCOl) Then
                                csv += column.ColumnName + ","c
                            End If

                            iCtr += 1
                        Next

                        'Add new line.
                        csv += vbCr & vbLf

                        Dim rCtr As Integer = 0
                        For Each row As DataRow In dt.Rows
                            Dim aCtr As Integer = 0
                            For Each column As DataColumn In dt.Columns
                                'Add the Data rows.
                                If aCtr < (dt.Columns.Count - notIncludedCOl) Then
                                    'additional function to support csv file to change date format code rev 10/15/2020
                                    If column.ColumnName = "RequestDate" Or column.ColumnName = "EndDate" Then
                                        Dim edate = row(column.ColumnName).ToString()
                                        If edate <> "" Then
                                            Dim expenddt As Date = Date.ParseExact(edate, "dd/MM/yyyy", System.Globalization.DateTimeFormatInfo.InvariantInfo)
                                            csv += expenddt.ToString("MM/dd/yyyy").Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                        Else
                                            GoTo here
                                        End If

                                        'additional function to support csv file to add a date for the request time cutoff code rev 11/10/2020
                                    ElseIf column.ColumnName = "DAY" Then
                                        Dim rows() As DataRow = dt.Select()
                                        Dim searchedValue As String

                                        'Had to add error trap when the searchedValue is set to null 6/9/2021
                                        Try
                                            searchedValue = rows(rCtr).Item("EndTime")
                                        Catch
                                            searchedValue = ""
                                        End Try

                                        'RAW Data report for all status and must be filtered for no ENDTIME Request 6/3/2021 ====================
                                        If searchedValue = "" Then

                                            '=== Had to remove this 12/29/2021 ==='
                                            'GoTo here

                                            '===Temporary Put this function if data has no End Date and Time it will register the request date 12/29/2021==='
                                            Dim SDay As String = rows(rCtr).Item("RequestDate")
                                            Dim SelDay As Date = Date.ParseExact(SDay, "dd/MM/yyyy", System.Globalization.DateTimeFormatInfo.InvariantInfo)
                                            SDay = SelDay.ToString("dd")
                                            csv += SDay.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                        Else

                                            Dim EDay As String = rows(rCtr).Item("EndDate")
                                            Dim EndDay As Date = Date.ParseExact(EDay, "dd/MM/yyyy", System.Globalization.DateTimeFormatInfo.InvariantInfo)
                                            Dim EMonth As String = EndDay.ToString("MM")
                                            Dim EDate As String = EndDay.ToString("dd")
                                            Dim Eyear As String = EndDay.ToString("yyyy")

                                            searchedValue = searchedValue.Substring(0, 2)
                                            If Integer.Parse(searchedValue) <= 7 Then
                                                Dim Day As String = EDate - 1

                                                If EDate = 1 Then
                                                    If EMonth = 1 Then
                                                        Day = DateTime.DaysInMonth(Integer.Parse(Eyear) - 1, 12).ToString()
                                                    Else
                                                        Day = DateTime.DaysInMonth(Integer.Parse(Eyear), Integer.Parse(EMonth) - 1).ToString()
                                                    End If
                                                End If

                                                csv += Day.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                            Else
                                                csv += EDate.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                                'GoTo here
                                            End If


                                            '===Temporary Disable this function due to New format of the date in the RAW Data 01/14/2022==='
                                            'Dim EDay As String = rows(rCtr).Item("EndDate")
                                            'Dim EndDay As Date = Date.ParseExact(EDay, "dd/MM/yyyy", System.Globalization.DateTimeFormatInfo.InvariantInfo)
                                            'EDay = EndDay.ToString("dd")
                                            'csv += EDay.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c


                                            '===Temporary Disable this function due to New format of the date in the RAW Data 12/29/2021==='                                                                                   
                                            'searchedValue = searchedValue.Substring(0, 2)
                                            'If Integer.Parse(searchedValue) <= 7 Then
                                            '    Dim Day As String = Integer.Parse(row(column.ColumnName).ToString()) - 1

                                            '    If Integer.Parse(row(column.ColumnName).ToString()) = 1 Then
                                            '        If Integer.Parse(row("MONTH").ToString()) = 1 Then
                                            '            Day = DateTime.DaysInMonth(Integer.Parse(row("YEAR").ToString()) - 1, 12).ToString()
                                            '        Else
                                            '            Day = DateTime.DaysInMonth(Integer.Parse(row("YEAR").ToString()), Integer.Parse(row("MONTH").ToString()) - 1).ToString()
                                            '        End If
                                            '    End If

                                            '    csv += Day.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                            'Else
                                            '    GoTo here
                                            'End If

                                        End If


                                        '=====================================================================
                                        'searchedValue = rows(rCtr).Item("EndTime")  =====>'Temporary Remove 6/4/2021
                                        'searchedValue = searchedValue.Substring(0, 2)  =====>'Temporary Remove 6/4/2021
                                        'searchedValue = Integer.Parse(searchedValue) - 12
                                        'If Integer.Parse(searchedValue) <= 7 Then   =====>'Temporary Remove 6/4/2021
                                        '    Dim Day As String = Integer.Parse(row(column.ColumnName).ToString()) - 1
                                        '    If Integer.Parse(row(column.ColumnName).ToString()) = 1 Then
                                        '        If Integer.Parse(row("MONTH").ToString()) = 1 Then
                                        '            Day = DateTime.DaysInMonth(Integer.Parse(row("YEAR").ToString()) - 1, 12).ToString()
                                        '        Else
                                        '            Day = DateTime.DaysInMonth(Integer.Parse(row("YEAR").ToString()), Integer.Parse(row("MONTH").ToString()) - 1).ToString()
                                        '        End If
                                        '    End If
                                        '    csv += Day.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                        'Else
                                        '    GoTo here
                                        'End If  =====>'Temporary Remove 6/4/2021

                                    ElseIf column.ColumnName = "MONTH" Then
                                        Dim rows() As DataRow = dt.Select()
                                        Dim searchedValue As String

                                        'Had to add error trap when the searchedValue is set to null 6/9/2021
                                        Try
                                            searchedValue = rows(rCtr).Item("EndTime")
                                        Catch
                                            searchedValue = ""
                                        End Try

                                        'RAW Data report for all status and must be filtered for no ENDTIME Request 6/3/2021 ====================
                                        If searchedValue = "" Then

                                            '=== Had to remove this 12/29/2021 ==='
                                            'GoTo here

                                            '===Temporary Put this function if data has no End Date and Time it will register the request date 12/29/2021==='
                                            Dim SDay As String = rows(rCtr).Item("RequestDate")
                                            Dim SelDay As Date = Date.ParseExact(SDay, "dd/MM/yyyy", System.Globalization.DateTimeFormatInfo.InvariantInfo)
                                            SDay = SelDay.ToString("MM")
                                            csv += SDay.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                        Else

                                            Dim EDay As String = rows(rCtr).Item("EndDate")
                                            Dim EndDay As Date = Date.ParseExact(EDay, "dd/MM/yyyy", System.Globalization.DateTimeFormatInfo.InvariantInfo)
                                            Dim EMonth As String = EndDay.ToString("MM")
                                            Dim EDate As String = EndDay.ToString("dd")

                                            searchedValue = searchedValue.Substring(0, 2)

                                            If Integer.Parse(searchedValue) <= 7 Then
                                                Dim Month As String = EMonth
                                                If EDate = 1 Then
                                                    If EMonth = 1 Then
                                                        Month = "12"
                                                    Else
                                                        Month = (Integer.Parse(EMonth) - 1).ToString()
                                                    End If
                                                End If
                                                csv += Month.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                            Else
                                                csv += EMonth.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                                'GoTo here
                                            End If

                                            '===Temporary Disable this function due to New format of the date in the RAW Data 01/14/2022===' 
                                            'Dim EDay As String = rows(rCtr).Item("EndDate")
                                            'Dim EndDay As Date = Date.ParseExact(EDay, "dd/MM/yyyy", System.Globalization.DateTimeFormatInfo.InvariantInfo)
                                            'EDay = EndDay.ToString("MM")
                                            'csv += EDay.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c

                                            '===Temporary Disable this function due to New format of the date in the RAW Data 12/29/2021===' 
                                            'searchedValue = searchedValue.Substring(0, 2)
                                            'If Integer.Parse(searchedValue) <= 7 Then
                                            '    Dim Day As String = Integer.Parse(row("MONTH").ToString())
                                            '    If Integer.Parse(row("DAY").ToString()) = 1 Then
                                            '        If Integer.Parse(row("MONTH").ToString()) = 1 Then
                                            '            Day = "12"
                                            '        Else
                                            '            Day = (Integer.Parse(row("MONTH").ToString()) - 1).ToString()
                                            '        End If
                                            '    End If
                                            '    csv += Day.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                            'Else
                                            '    GoTo here
                                            'End If

                                        End If


                                        '=====================================================================
                                        'searchedValue = searchedValue.Substring(0, 2)  =====>'Temporary Remove 6/4/2021
                                        'searchedValue = Integer.Parse(searchedValue) - 12
                                        'If Integer.Parse(searchedValue) <= 7 Then    =====>'Temporary Remove 6/4/2021
                                        '    Dim Day As String = Integer.Parse(row("MONTH").ToString())
                                        '    If Integer.Parse(row("DAY").ToString()) = 1 Then
                                        '        If Integer.Parse(row("MONTH").ToString()) = 1 Then
                                        '            Day = "12"
                                        '        Else
                                        '            Day = (Integer.Parse(row("MONTH").ToString()) - 1).ToString()
                                        '        End If
                                        '    End If
                                        '    csv += Day.Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                        'Else
                                        '    GoTo here
                                        'End If   =====>'Temporary Remove 6/4/2021

                                    Else
here:
                                        csv += row(column.ColumnName).ToString().Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                                    End If
                                    '==================================================================================
                                End If
                                aCtr += 1
                            Next
                            'Add new line.
                            csv += vbCr & vbLf
                            rCtr += 1
                        Next

                        'Download the CSV file.
                        Response.Clear()
                        Response.Buffer = True
                        Response.AddHeader("content-disposition", "attachment;filename=" & rawDataFileName)
                        Response.Charset = ""
                        Response.ContentType = "application/text"
                        Response.Output.Write(csv)
                        Response.Flush()
                        Response.End()
                    End Using
                End Using
            End Using
        End Using
    End Sub

    Private Sub ExportDataFromGrid(ByVal d_from As String, ByVal d_to As String)
        Dim compositeCriteria As String = BuildCompositeCriteria(False)
        If compositeCriteria IsNot Nothing Then
            ExportFLRawData(compositeCriteria)
            Return
        End If
        Dim dateRangeforBMClosed As String = " Convert(Date, OccurrenceDate) BETWEEN '" & d_from & "' AND '" & d_to & "' "
        Dim whereBMStat As String
        If ddlStatus.SelectedIndex = 0 Then
            whereBMStat = ""
        Else

            If ddlStatus.SelectedValue = "(4, 11, 12, 13, 14)" Or ddlStatus.SelectedValue = "(2, 3, 21, 22)" Then
                whereBMStat = " AND BMStatusID IN " & ddlStatus.SelectedValue & " "
            ElseIf ddlStatus.SelectedValue = "12" Then

                whereBMStat = " AND BMStatusID = '" & ddlStatus.SelectedValue & "' "
            ElseIf ddlStatus.SelectedValue = "0" Then 'Add this code for checking when the selected value set to ALL
                whereBMStat = ""
            Else
                whereBMStat = " AND BMStatusID= '" & ddlStatus.SelectedValue & "' "
            End If

            '  whereBMStat = " AND BMStatusID in " & ddlStatus.SelectedValue
        End If
        Dim FullQuery As String
        Dim con As New SqlConnection(Me.connStr)
        Dim cmd As New SqlCommand()
        Dim sda As New SqlDataAdapter()
        Dim dt As New DataTable()
        cmd.Connection = con
        con.Open()
        If ddlLocID.SelectedValue <> "0" Then
            sqlWhereLoc = " AND Location='" & ddlLocID.SelectedValue.ToString() & "' "
        Else
            sqlWhereLoc = ""
        End If

        If ddlProcID.SelectedValue <> "0" Then
            FullQuery = "Select * from grid" & ddlProcID.SelectedValue & "Data where " & dateRangeforBMClosed & sqlWhereLoc & whereBMStat & " AND TURNOVER is not Null"
            sda.SelectCommand = cmd
            sda.Fill(dt)
        Else
            For Each prc As ListItem In ddlProcID.Items
                If prc.Value <> "0" Then
                    FullQuery = "Select * from grid" & prc.Text & "Data where " & dateRangeforBMClosed & sqlWhereLoc & whereBMStat & " And TURNOVER Is Not Null"
                    cmd.CommandText = FullQuery
                    sda.SelectCommand = cmd
                    sda.Fill(dt)
                End If
            Next
        End If
        con.Close()
        Dim st As String = dt.Rows.Count.ToString()
        Dim csv As String = String.Empty
        Dim notIncludedCOl As Integer = 4
        Dim iCtr As Integer = 0
        For Each column As DataColumn In dt.Columns
            'Add the Header row for CSV file.
            If iCtr < (dt.Columns.Count - notIncludedCOl) Then
                csv += column.ColumnName + ","c
            End If

            iCtr += 1
        Next

        'Add new line.
        csv += vbCr & vbLf

        For Each row As DataRow In dt.Rows
            Dim aCtr As Integer = 0
            For Each column As DataColumn In dt.Columns
                'Add the Data rows.
                If aCtr < (dt.Columns.Count - notIncludedCOl) Then
                    csv += row(column.ColumnName).ToString().Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                End If
                aCtr += 1
            Next

            'Add new line.
            csv += vbCr & vbLf

        Next

        'Download the CSV file.
        Response.Clear()
        Response.Buffer = True
        Response.AddHeader("content-disposition", "attachment;filename=EEData_" & DateTime.Now.ToShortDateString() & ".csv")
        Response.Charset = ""
        Response.ContentType = "application/text"
        Response.Output.Write(csv)
        Response.Flush()
        Response.End()

    End Sub

    Private Function getProcCodes(procCodeID As String, tableName As String, procCodeIDCrit As String, retValue As String) As String
        Dim oConn As New SqlConnection
        Dim pCodes As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT " & retValue & " FROM " & tableName & " Where " & procCodeIDCrit & "=" & procCodeID & ""
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            pCodes = DR(retValue).ToString
        Loop
        oConn.Close()

        Return pCodes

    End Function

    Protected Sub btnRefreshStats_Click(sender As Object, e As EventArgs) Handles btnRefreshStats.Click
        'Me.displayStatistics()
        Me.doRefreshDetails()

    End Sub

    Protected Sub tmrRefreshStats_Tick(sender As Object, e As EventArgs) Handles tmrRefreshStats.Tick
        'Me.displayStatistics()
        Me.doRefreshDetails()
        If Me.inProc = "TE" Or Me.inProc = "TEI" Then
            Me.lblPMAndonCount.Text = getPMAndonCount(Me.inProc, Me.inLoc)
        End If
    End Sub

    Private Sub doRefreshDetails()
        If ReloadComposite(False) Then Return
        If Me.IsPostBack() Then
            'Dim _searchCriteria As String = " And BMStatusID=" & ddlProcessList.SelectedValue & " "
            'If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " And Process='" & ddlProcID.SelectedItem.Text & "' "
            'If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

            'If Me.ddlProcessList.SelectedValue = "0" Then
            '    Dim myCrit As String = ""
            '    If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            '    If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

            '    _searchCriteria = myCrit
            'End If

            Dim uProc As String = ""

            If Me.inRole = "OP" Then
                SelectAvailableStatus("1") '1 GL APPROVAL
                uProc = "'1'"
            ElseIf Me.inRole = "TE" Then
                SelectAvailableStatus("(2, 3, 21, 22)") 'From "2 = PM WAITING" to "(2, 3, 21) = PENDING PM" 6/16/2021
                uProc = "'2','3','21'" '"'2','3','4','5','13'" 'Requested by Sir Mark to display only PM Waiting
            ElseIf Me.inRole = "CC" Or Me.inRole = "VIS" Then
                SelectAvailableStatus("7") '6 PE TURNOVER APPROVAL
                uProc = "'7'" '"'10','6','7','8'" 'Requested by Sir Mark to Display only PE Turnover Approval
            ElseIf Me.inRole = "GL" Then
                SelectAvailableStatus("1") '1 GL APPROVAL
                uProc = "'1','4'" '"'1','2','3','4','5','6','7','8'" 'Requested by Sir Mark to Display Only GL Approval
            ElseIf Me.inRole = "TEI" Then
                SelectAvailableStatus("11") '1 GL APPROVAL
                uProc = "'11'" '"'1','2','3','4','5','6','7','8'" 'Requested by Sir Mark to Display Only GL Approval
            ElseIf Me.inRole = "TES"
                SelectAvailableStatus("32") '1 GL APPROVAL
                uProc = "'32'" '"'1','2','3','4','5','6','7','8'" 'Requested by Sir Mark to Display Only GL Approval
            ElseIf Me.inRole = "TED"
                SelectAvailableStatus("14") '1 GL APPROVAL
                uProc = "'14'" '"'1','2','3','4','5','6','7','8'" 'Requested by Sir Mark to Display Only GL Approval
            End If

            If String.IsNullOrWhiteSpace(uProc) Then SelectAvailableStatus("0")
            Dim _searchCriteria As String = " "

            'If cbQuality.Checked = True Then
            '    _searchCriteria += " AND (BMStatusID in (2,3,4,14,11,13) and (priority = 'QUALITY BM')) "
            'Else
            _searchCriteria += StatusListCriteria(uProc)
            'End If



            GridView1.PageIndex = 0
            initSqlSearchCrit.Value = "0"
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If
    End Sub

    Protected Sub btnFind_Click(sender As Object, e As EventArgs) Handles btnFind.Click
        If ReloadComposite() Then Return
        GridView1.PageIndex = 0
        Dim _searchCriteria As String = ""
        If Me.tbxSearch.Text <> "" Then
            'additional criteria on searching in the table "TesterNo" and "TestNoNG" and "Device Name" and "Machine No" and "Test No" rev 6/2/2021
            Dim searchText As String = tbxSearch.Text.Replace("'", "''")
            Dim bmId As Integer
            Dim bmIdCriteria As String = ""
            If Integer.TryParse(tbxSearch.Text.Trim(), bmId) AndAlso bmId > 0 Then
                bmIdCriteria = "bmID = " & bmId.ToString(System.Globalization.CultureInfo.InvariantCulture) & " OR "
            End If
            _searchCriteria += " AND (" & bmIdCriteria & "mcNo LIKE '%" & searchText & "%' OR DeviceName LIKE '%" & searchText & "%' OR LOTNo LIKE '%" & searchText & "%' OR PkgName LIKE '%" & searchText & "%' OR TesterNo LIKE '%" & searchText & "%' OR RepairedByEnd LIKE '%" & searchText & "%' OR TestNoNG LIKE '%" & searchText & "%') "

            If Me.ddlFilter.SelectedValue <> "0" Then
                _searchCriteria += " AND RequestItem='" & ddlFilter.SelectedItem.Text & "' "
            End If

            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        ElseIf Me.ddlFilter.SelectedValue <> "0" And Me.tbxSearch.Text = "" Then
            _searchCriteria += " AND RequestItem='" & ddlFilter.SelectedItem.Text & "' "
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        Else
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If


    End Sub

    Protected Sub GridView1_RowDataBound(sender As Object, e As GridViewRowEventArgs)
        If e.Row.RowIndex >= 0 Then
            If e.Row.Cells(8).Text = e.Row.Cells(24).Text Then
                e.Row.Cells(8).ForeColor = Color.Blue
                e.Row.Cells(8).Font.Bold = True
            End If
            If e.Row.Cells(10).Text = e.Row.Cells(25).Text Then
                e.Row.Cells(10).ForeColor = Color.Red
                e.Row.Cells(10).Font.Bold = True
            End If
        End If

    End Sub

    Protected Sub cbIsSpecialDev_CheckedChanged(sender As Object, e As EventArgs) Handles cbIsSpecialDev.CheckedChanged
        If ReloadComposite() Then Return
        'Me.LoadBMList("")
        Me.doRefreshDetails()
    End Sub

    Protected Sub lblPMAndonCount_Click(sender As Object, e As EventArgs) Handles lblPMAndonCount.Click
        Dim categoryId As Integer, stageIndex As Integer
        If TryCompositeStatus(categoryId, stageIndex) Then ddlStatus.SelectedValue = "0"
        Me.LoadBMList(" AND GLAndon='YES' ")
    End Sub

    Protected Sub lblGLTotal_Click(sender As Object, e As EventArgs) Handles lblGLTotal.Click

        'Me.ddlStatus.SelectedValue = 1 '1 GL APPROVAL
        'Dim _searchCriteria As String = " AND BMStatusID=" & ddlStatus.SelectedValue & " "

        Me.ddlStatus.SelectedValue = 1 '1 GL APPROVAL
        Dim _searchCriteria As String

        If ddlProcID.SelectedValue = "0" Then
            _searchCriteria = " AND BMStatusID = '1' AND TEtoGLReturnBy IS NULL AND TEtoGLReturnDate IS NULL AND Process IN ('FL','FT','TP','EDS','MEMS')"
        Else
            _searchCriteria = " AND BMStatusID = '1' AND TEtoGLReturnBy IS NULL AND TEtoGLReturnDate IS NULL AND Process = '" & ddlProcID.SelectedItem.Text & "' "
        End If

        Me.LoadBMList(_searchCriteria)

    End Sub

    Protected Sub lblPMTotal_Click(sender As Object, e As EventArgs) Handles lblPMTotal.Click
        Me.ddlStatus.SelectedValue = "(2, 3, 21, 22)" '1 GL APPROVAL
        Dim _searchCriteria As String = " AND BMStatusID IN" & ddlStatus.SelectedValue & " "

        'sqlWhereLoc = " AND Location='" & inLoc & "' "
        'sqlWhereProc = " AND Process='" & inProc & "' "
        Me.LoadBMList(_searchCriteria)
    End Sub

    'Protected Sub lblEETotal_Click(sender As Object, e As EventArgs) Handles lblEETotal.Click
    '    Me.ddlProcessList.SelectedValue = 6 '1 GL APPROVAL
    '    Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "

    '    'sqlWhereLoc = " AND Location='" & inLoc & "' "
    '    'sqlWhereProc = " AND Process='" & inProc & "' "
    '    Me.LoadBMList(_searchCriteria)
    'End Sub

    Protected Sub lblPMPETotal_Click(sender As Object, e As EventArgs)
        Me.ddlStatus.SelectedValue = 4 '1 GL APPROVAL
        Dim _searchCriteria As String = " AND BMStatusID=4 "

        'sqlWhereLoc = " AND Location='" & inLoc & "' "
        'sqlWhereProc = " AND Process='" & inProc & "' "
        Me.LoadBMList(_searchCriteria)
    End Sub

    Protected Sub lblRettoTETotal_Click(sender As Object, e As EventArgs) Handles lblRettoTETotal.Click
        'Had to change it's monitoring target from ReturnedGLtoTE it's ReturnedACCtoTE 6/10/2021
        Me.ddlStatus.SelectedValue = 12 '1 GL APPROVAL
        Me.ddlLocID.SelectedValue = Me.inLoc
        Dim _searchCriteria As String = " AND BMStatusID='12' AND CurrentTE='" + inAccountNo + "'  AND Process IN ('FL','FT','TP','EDS','MEMS')"

        'sqlWhereLoc = " AND Location='" & inLoc & "' "
        'sqlWhereProc = " AND Process='" & inProc & "' "
        Me.LoadBMList(_searchCriteria)
    End Sub

    Protected Sub lblRettoAccTotal_Click(sender As Object, e As EventArgs) Handles lblRettoAccTotal.Click
        'Had to change it's monitoring target from ReturnedGLtoTE it's ReturnedACCtoTE 6/10/2021
        Me.ddlStatus.SelectedValue = If(ddlStatus.Items.FindByValue("13") IsNot Nothing, "13", "0")
        Me.ddlLocID.SelectedValue = Me.inLoc
        Dim _searchCriteria As String = " AND BMStatusID='13' AND AccreditorReturnToPMBy='" + inAccountNo + "'  AND Process IN ('FL','FT','TP','EDS','MEMS')"

        'sqlWhereLoc = " AND Location='" & inLoc & "' "
        'sqlWhereProc = " AND Process='" & inProc & "' "
        Me.LoadBMList(_searchCriteria)

    End Sub

    Protected Sub GridView1_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView1.RowCommand
        If e.CommandName = "Setting" Then
            Dim arg As String = e.CommandArgument.ToString
            Dim BMID As Integer = Convert.ToInt32(e.CommandArgument.ToString)
            getSettingData(e.CommandArgument)
            lblID.Text = BMID.ToString()
            Panel2.Visible = True
            modalPriority.Show()
        End If
    End Sub

    Private Sub getSettingData(id As String)
        Using oConn As New SqlConnection(Me.connStr)
            oConn.Open()
            Using oCmd As New SqlCommand("Select Priority, BMProblem from TEBMMaintenance where bmID = '" & id & "'", oConn)
                Dim reader As SqlDataReader = oCmd.ExecuteReader()
                While reader.Read()
                    ddlPriority.SelectedValue = reader("Priority").ToString()
                    ddlBMProblem.SelectedValue = reader("BMProblem").ToString()
                End While
            End Using
            oConn.Close()
        End Using
    End Sub

    Protected Sub btnSave_Click(sender As Object, e As EventArgs) Handles btnSave.Click
        SavePriority()
        If ReloadComposite() Then Return
        'Dim _searchCriteria As String = " AND (BMStatusID='" & ddlStatus.SelectedValue & "') " 'Debug error on query - Migs 9/13/2021
        Dim _searchCriteria As String = StatusListCriteria(ddlStatus.SelectedValue.Replace("(", "").Replace(")", ""))
        LoadBMList(_searchCriteria)
    End Sub

    Private Sub SavePriority()
        Using oConn As New SqlConnection(Me.connStr)
            oConn.Open()
            Using oCmd As New SqlCommand("Update TEBMMaintenance set Priority = '" & ddlPriority.SelectedValue & "' where bmID = '" & lblID.Text & "'", oConn)
                oCmd.ExecuteNonQuery()
            End Using
            oConn.Close()
        End Using
    End Sub

    Protected Sub ddlProcID_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlProcID.SelectedIndexChanged
        If ReloadComposite() Then Return
        Me.doRefreshDetails()
    End Sub

    Protected Sub ddlLocID_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlLocID.SelectedIndexChanged
        If ReloadComposite() Then Return
        Me.doRefreshDetails()
    End Sub

    Protected Sub btnSaveBMProblem_Click(sender As Object, e As EventArgs) Handles btnSaveBMProblem.Click
        SaveBMProblem()
        If ReloadComposite() Then Return
        'Dim _searchCriteria As String = " AND (BMStatusID='" & ddlStatus.SelectedValue & "') " 'Debug error on query - Migs 9/13/2021
        Dim _searchCriteria As String = StatusListCriteria(ddlStatus.SelectedValue.Replace("(", "").Replace(")", ""))
        LoadBMList(_searchCriteria)
    End Sub

    Private Sub SaveBMProblem()
        Using oConn As New SqlConnection(Me.connStr)
            oConn.Open()
            Using oCmd As New SqlCommand("Update TEBMMaintenance set BMProblem = '" & ddlBMProblem.SelectedValue & "' where bmID = '" & lblID.Text & "'", oConn)
                oCmd.ExecuteNonQuery()
            End Using
            oConn.Close()
        End Using
    End Sub

    Protected Sub lblTEretGL_Click(sender As Object, e As EventArgs) Handles lblTEretGL.Click

        'Additional Function on monitoring on the Return request of the TE to the GL 6/15/2021
        Me.ddlStatus.SelectedValue = 1 '1 GL APPROVAL
        Dim _searchCriteria As String

        If ddlProcID.SelectedValue = "0" Then
            _searchCriteria = " AND BMStatusID = '1' AND TEtoGLReturnBy IS NOT NULL AND TEtoGLReturnDate IS NOT NULL AND Process IN ('FL','FT','TP','EDS','MEMS')"
        Else
            _searchCriteria = " AND BMStatusID = '1' AND TEtoGLReturnBy IS NOT NULL AND TEtoGLReturnDate IS NOT NULL AND Process = '" & ddlProcID.SelectedItem.Text & "' "
        End If

        'sqlWhereLoc = " And Location ='" & inLoc & "' "
        'sqlWhereProc = " AND Process='" & inProc & "' "
        Me.LoadBMList(_searchCriteria)
    End Sub

    Protected Sub cbQuality_CheckedChanged(sender As Object, e As EventArgs) Handles cbQuality.CheckedChanged
        If ReloadComposite() Then Return


        Dim uProc As String = ""

        Me.ddlStatus.SelectedValue = 0

        Dim _searchCriteria As String = " "

        If cbQuality.Checked = True Then
            _searchCriteria += " AND (BMStatusID in (2,3,4,14,11,13) and (priority = 'QUALITY BM')) "

            initSqlSearchCrit.Value = "0"
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        Else
            Me.doRefreshDetails()
        End If




    End Sub
    Private Sub FillBMRawDataDownloader()

        If Not Me.IsPostBack Then
            ddlRawData.Items.Insert(0, New ListItem("DONE BM", "0"))
            ddlRawData.Items.Insert(1, New ListItem("PERIODIC INSPECTION DONE BM", "7"))
            ' Retain legacy category 8; FYI/FQI business mapping requires database verification.
            ddlRawData.Items.Insert(2, New ListItem("FYI INVESTIGATION DONE BM", "8"))
            ddlRawData.Items(2).Attributes("title") = FYIDatabaseLabel()
            ddlRawData.Items.Insert(3, New ListItem("OFFLINE SUPPORT DONE BM", "9"))
            ddlRawData.Items.Insert(4, New ListItem("OS IMPROVEMENT DONE BM", "10"))
            ddlRawData.Items.Insert(5, New ListItem("NEW DEVICE DONE BM", "11"))
            ddlRawData.Items.Insert(6, New ListItem("TE IMPROVEMENT DONE BM", "12"))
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

    Protected Sub ddlBmClass_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlBmClass.SelectedIndexChanged
        '  Me.doRefreshDetails()
    End Sub

    Protected Sub ddlRawData_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlRawData.SelectedIndexChanged
        'If Me.IsPostBack() Then
        '    Me.FillBMRawDataDownloader()
        'End If
    End Sub
End Class