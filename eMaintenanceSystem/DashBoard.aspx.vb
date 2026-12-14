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

Public Class DashBoard
    Inherits System.Web.UI.Page
    Dim inRole As String = String.Empty
    Dim inProc As String = String.Empty
    Dim inLoc As String = String.Empty
    Dim sqlWhereLoc As String = String.Empty
    Dim sqlWhereProc As String = String.Empty
    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString

    Dim sqlQuery As String = String.Empty

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        Response.Redirect("~/TEDashBoard.aspx")

        If Me.Page.User.Identity.IsAuthenticated = False Then
            Response.Redirect("~/Process/Account/Login.aspx")
        End If

        If Me.Page.User.Identity.IsAuthenticated Then

            Dim mp As MasterPage = Page.Master
            Dim f As Object = mp.FindControl("frm").FindControl("lv1").Controls(0)
            CType(f.FindControl("imgBtnSwitch"), ImageButton).ImageUrl = "~/Assets/Images/TE.png" 'change from PM.png to TE.png 6/19/2018

            Dim _ID As FormsIdentity = User.Identity
            Dim _Ticket As FormsAuthenticationTicket = _ID.Ticket
            Dim joUserData As JObject = JObject.Parse(_Ticket.UserData)

            Me.inRole = joUserData("Position")
            Me.inProc = joUserData("Process")
            Me.inLoc = joUserData("Location")

            userData_Position.Text = Me.inRole
            userData_Process.Text = Me.inProc
            userData_Location.Text = Me.inLoc

            'Me.LoadBMList("")

            If Not Me.IsPostBack() Then
                Session.Remove("_recID")
                Session.Remove("_skillLevel")
            End If


            If Not IsPostBack Then
                Me.getLocation("")
                If inRole = "PE" Or inRole = "PEI" Or inRole = "CC" Or inRole = "VIS" Then
                    userData_Process.Text = "<    >"
                End If
                If inRole = "PE" Or inRole = "PEI" Or inRole = "CC" Or inRole = "VIS" Or (inRole = "PM" And inProc = "DB") Or (inRole = "PMI" And inProc = "DB") Or (inRole = "PM" And inProc = "MP") Or (inRole = "PMI" And inProc = "MP") Or (inRole = "PM" And inProc = "TP") Or (inRole = "PMI" And inProc = "TP") Or (inRole = "PM" And inProc = "FL") Or (inRole = "PMI" And inProc = "FL") Or (inRole = "PM" And inProc = "PL") Or (inRole = "PMI" And inProc = "PL") Or (inRole = "PM" And inProc = "WB") Or (inRole = "PMI" And inProc = "WB") Or (inRole = "PM" And inProc = "FT") Or (inRole = "PMI" And inProc = "FT") Or (inRole = "PM" And inProc = "DC") Or (inRole = "PMI" And inProc = "DC") Then
                    userData_Location.Text = "<    >"
                End If

                If inRole = "PE" Or inRole = "PEI" Or (inRole = "PM" And inProc = "DB") Or (inRole = "PMI" And inProc = "DB") Or (inRole = "PM" And inProc = "MP") Or (inRole = "PMI" And inProc = "MP") Or (inRole = "PM" And inProc = "TP") Or (inRole = "PMI" And inProc = "TP") Or (inRole = "PM" And inProc = "FL") Or (inRole = "PMI" And inProc = "FL") Or (inRole = "PM" And inProc = "PL") Or (inRole = "PMI" And inProc = "PL") Or (inRole = "PM" And inProc = "FT") Or (inRole = "PMI" And inProc = "FT") Or (inRole = "PM" And inProc = "WB") Or (inRole = "PMI" And inProc = "WB") Or (inRole = "PM" And inProc = "DC") Or (inRole = "PMI" And inProc = "DC") Then
                    Me.getLocation(inProc)
                End If

            Else
                Me.getLocation(ddlProcID.SelectedItem.Text)
                If inRole = "PE" Or inRole = "PEI" Or inRole = "CC" Or inRole = "VIS" Then
                    If ddlProcID.SelectedValue <> "0" Then
                        userData_Process.Text = ddlProcID.SelectedItem.Text
                    End If
                End If
                If inRole = "PE" Or inRole = "PEI" Or inRole = "CC" Or inRole = "VIS" Or (inRole = "PM" And inProc = "DB") Or (inRole = "PMI" And inProc = "DB") Or (inRole = "PM" And inProc = "MP") Or (inRole = "PMI" And inProc = "MP") Or (inRole = "PM" And inProc = "TP") Or (inRole = "PMI" And inProc = "TP") Or (inRole = "PM" And inProc = "FL") Or (inRole = "PMI" And inProc = "FL") Or (inRole = "PM" And inProc = "PL") Or (inRole = "PMI" And inProc = "PL") Or (inRole = "PM" And inProc = "FT") Or (inRole = "PMI" And inProc = "FT") Or (inRole = "PM" And inProc = "WB") Or (inRole = "PMI" And inProc = "WB") Or (inRole = "PM" And inProc = "DC") Or (inRole = "PMI" And inProc = "DC") Then
                    If ddlLocID.SelectedValue <> "0" Then
                        userData_Location.Text = ddlLocID.SelectedItem.Text
                        inLoc = ddlLocID.SelectedItem.Text

                    End If
                End If
            End If


            Me.getBMStatus()
            Me.getProcess()
            Me.getBMCase(Me.inProc)


            If Not Me.IsPostBack() Then
                Me.tbxDateFrom.Text = DateTime.Now.AddDays(-15).ToShortDateString
                Me.tbxDateTo.Text = DateTime.Now.ToShortDateString

                Dim uProc As String = ""

                If Me.inRole = "OP" Then
                    Me.ddlProcessList.SelectedValue = 1 '1 GL APPROVAL
                    sqlWhereLoc = " AND Location='" & inLoc & "' "
                    sqlWhereProc = " AND Process='" & inProc & "' "
                    uProc = "'1'"
                ElseIf Me.inRole = "PM" Then
                    Me.ddlProcessList.SelectedValue = 2 '2 PM WAITING
                    sqlWhereLoc = " AND Location='" & inLoc & "' "
                    sqlWhereProc = " AND Process='" & inProc & "' "
                    uProc = "2" '"'2','3','4','5','13'" 'Requested by Sir Mark to display only PM Waiting
                ElseIf Me.inRole = "PE" Then
                    Me.ddlProcessList.SelectedValue = 6 '6 PE TURNOVER APPROVAL
                    uProc = "6" '"'10','6','7','8'" 'Requested by Sir Mark to Display only PE Turnover Approval
                ElseIf Me.inRole = "CC" Or Me.inRole = "VIS" Then
                    Me.ddlProcessList.SelectedValue = 7 '6 PE TURNOVER APPROVAL
                    uProc = "7" '"'10','6','7','8'" 'Requested by Sir Mark to Display only PE Turnover Approval
                ElseIf Me.inRole = "GL" Then
                    Me.ddlProcessList.SelectedValue = 1 '1 GL APPROVAL
                    sqlWhereLoc = " AND Location='" & inLoc & "' "
                    sqlWhereProc = " AND Process='" & inProc & "' "
                    uProc = "1" '"'1','2','3','4','5','6','7','8'" 'Requested by Sir Mark to Display Only GL Approval
                ElseIf Me.inRole = "PMI" Or Me.inRole = "PEI" Then
                    Me.ddlProcessList.SelectedValue = 11 '11 ACCREDITOR APPROVAL
                    sqlWhereLoc = " AND Location='" & inLoc & "' "
                    sqlWhereProc = " AND Process='" & inProc & "' "
                    uProc = "11" '"'2','3','11','12','13','14'" Requested by Sir Mark to display only Accreditor Approval
                End If

                Dim _searchCriteria As String = " AND (BMStatusID in (" & uProc & ")) "

                If ddlProcessList.SelectedValue = "0" Then
                    _searchCriteria = ""
                End If

                initSqlSearchCrit.Value = _searchCriteria

                Me.hfSearchCrit.Value = _searchCriteria

                Me.LoadBMList(_searchCriteria)


            End If

            If Me.inProc <> "PE" Then
                Me.lblPMAndonCount.Text = getPMAndonCount(Me.inProc, Me.inLoc)
            End If
        End If

        Me.displayStatistics()

    End Sub

    Private Sub displayStatistics()
        If Not IsPostBack Then
            If inRole = "PE" Or inRole = "EE" Or inRole = "CC" Or inRole = "VIS" Then
                Me.getGLPMEEStats(inLoc)
                If ddlProcID.SelectedValue = "0" Or ddlLocID.SelectedValue = "0" Then
                    Me.getOverAllEEStats()
                End If

            Else
                Me.getGLPMEEStats(inLoc)

            End If

        Else
            If inRole = "PE" Or inRole = "EE" Or inRole = "CC" Or inRole = "VIS" Then
                Me.getGLPMEEStats(inLoc)
                Me.getOverAllEEStats()
                If ddlProcID.SelectedValue = "0" Or ddlLocID.SelectedValue = "0" Then
                    Me.getOverAllEEStats()
                End If
            Else
                Me.getGLPMEEStats(ddlLocID.SelectedItem.Text)
            End If
            'Me.getOverAllEEStats()
        End If


        If inRole = "EE" Or inRole = "PE" Or inRole = "CC" Or inRole = "VIS" Then
            If ddlLocID.SelectedValue = 0 Then
                lblGLTotal.Text = "0"
                lblPMTotal.Text = "0"
            End If
        End If
    End Sub

    Private Sub LoadBMList(searchCriteria As String)
        Dim SqlDataSource1 As New SqlDataSource()

        'nath 2022
        Dim fromDate As String = Convert.ToDateTime(Me.tbxDateFrom.Text).ToString("yyyy-MM-dd HH:mm:ss")
        Dim toDate As String = Convert.ToDateTime(Me.tbxDateFrom.Text).ToString("yyyy-MM-dd HH:mm:ss")

        'Dim fromDate As String = Me.tbxDateFrom.Text
        'Dim toDate As String = Me.tbxDateTo.Text

        Dim specialCritDev As String = ""

        SqlDataSource1.ID = "SqlDataSource1"
        Me.Page.Controls.Add(SqlDataSource1)
        SqlDataSource1.ConnectionString = Me.connStr

        Dim sqlFields As String = "DISTINCT bmID, [Process], [Location], IIF(BMStatusID=14,AccPMCategory,PMCategory) AS PMCategory, MCNo, MCType, PkgName, DeviceName, LOTNo, RequestItem, RequestedBy, TimeOfRequest, BMStatusID, GLConfirmOPReqBy, GLConfirmOPReqDate, PMConfirmGLOPReqDate, BMStatus, PMConfirmGLOPReqBy, StartOfRepair, EndOfRepair, RepairedByEnd, SpecialDevName, BMCaseDefectModeName "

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
        'strRTime = strRTime & ", ' ' AS RequestElapsed3 "

        sqlWhereLoc = " AND Location='" & inLoc & "' "
        If ddlLocID.SelectedValue = "0" And userData_Location.Text <> "<    >" And (inRole <> "OP" And inRole <> "GL") Then sqlWhereLoc = ""
        sqlWhereProc = " AND Process='" & inProc & "' "

        If cbIsSpecialDev.Checked = True Then
            specialCritDev = " AND SpecialDevName IS NOT Null "
        End If

        If tbxDeviceName.Text <> "" Then
            specialCritDev += " AND DeviceName LIKE '%" & tbxDeviceName.Text & "%' "
        End If

        Dim dateRangecrit As String = " CONVERT(DATE,OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  "
        'If ddlProcessList.SelectedValue <> "14" Then
        '    dateRangecrit = " bmID > 0 "
        'End If

        If Me.inRole = "OP" Then
            'BMStatusID 1 is for Operator and for GL Approval '(BMStatusID not in ('2','3','4','5','6','7','8','9','12','13','14','15','30')) and  'OccurrenceDate BETWEEN '" & Me.tbxDateFrom.Text & "' AND '" & Me.tbxDateTo.Text & "'
            SqlDataSource1.SelectCommand = "SELECT " & sqlFields & ", " & strRTime & " FROM grid" & Me.inProc & "Data WHERE " & dateRangecrit & Me.sqlWhereLoc & " " & Me.sqlWhereProc & " " & searchCriteria & specialCritDev & " ORDER BY TimeofRequest DESC"
        ElseIf Me.inRole = "GL" Then
            'BMStatusID 1 is for Operator and for GL Approval. BMStatus 2 is for PM to Accept the task 'BMStatusID IN ('1', '2','3','4','5','6','7','8','9','12','30') AND BMStatusID not in ('13','14','15')  and 
            SqlDataSource1.SelectCommand = "SELECT " & sqlFields & ", " & strRTime & "  FROM grid" & Me.inProc & "Data WHERE " & dateRangecrit & Me.sqlWhereLoc & " " & Me.sqlWhereProc & " " & searchCriteria & specialCritDev & " ORDER BY TimeofRequest DESC"
        ElseIf Me.inRole = "PM" Then
            'BMStatusID 1 is for Operator and for GL Approval. BMStatus 2 is for PM to Accept the task 'BMStatusID IN ('2', '3','4','5','6','7','8','9','12','30') AND BMStatusID not in ('13','14','15') and 
            SqlDataSource1.SelectCommand = "SELECT " & sqlFields & ", " & strRTime & " FROM grid" & Me.inProc & "Data WHERE " & dateRangecrit & Me.sqlWhereLoc & " " & Me.sqlWhereProc & " " & searchCriteria & specialCritDev & " ORDER BY TimeofRequest DESC"
        ElseIf Me.inRole = "PE" Then
            'BMStatusID 1 is for Operator and for GL Approval. BMStatus 2 is for PM to Accept the task 'BMStatusID IN ('6','7','8','9','30') AND BMStatusID not in ('13','14','15') and 
            Dim sqlAllProc As String = ""
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeA & " FROM gridFLData AS a WHERE (Turnover='VIS' OR Turnover='CC' OR turnover='PE' OR turnover='EE') AND CONVERT(DATE,a.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridTPData AS b WHERE (Turnover='VIS' OR Turnover='CC' OR turnover='PE' OR turnover='EE') AND CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridEDSData AS b WHERE (Turnover='VIS' OR Turnover='CC' OR turnover='PE' OR turnover='EE') AND CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridFTData AS b WHERE (Turnover='VIS' OR Turnover='CC' OR turnover='PE' OR turnover='EE') AND CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridDBData AS b WHERE (Turnover='VIS' OR Turnover='CC' OR turnover='PE' OR turnover='EE') AND CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridMPData AS b WHERE (Turnover='VIS' OR Turnover='CC' OR turnover='PE' OR turnover='EE') AND CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridPLData AS b WHERE (Turnover='VIS' OR Turnover='CC' OR turnover='PE' OR turnover='EE') AND CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridWBData AS b WHERE (Turnover='VIS' OR Turnover='CC' OR turnover='PE' OR turnover='EE') AND CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            SqlDataSource1.SelectCommand = sqlAllProc
        ElseIf inRole = "CC" Or inRole = "VIS" Then
            'BMStatusID 1 is for Operator and for GL Approval. BMStatus 2 is for PM to Accept the task 'BMStatusID IN ('6','7','8','9','30') AND BMStatusID not in ('13','14','15') and 
            Dim sqlAllProc As String = ""
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeA & " FROM gridFLData AS a WHERE CONVERT(DATE,a.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridTPData AS b WHERE  CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridEDSData AS b WHERE CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridFTData AS b WHERE CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridDBData AS b WHERE  CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridMPData AS b WHERE CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridPLData AS b WHERE CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            sqlAllProc += " UNION "
            sqlAllProc += "(SELECT " & sqlFields & "," & strRTimeB & " FROM gridWBData AS b WHERE CONVERT(DATE,b.OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "'  " & searchCriteria & specialCritDev & "  )  "
            SqlDataSource1.SelectCommand = sqlAllProc
        ElseIf Me.inRole = "PMI" Then
            'BMStatusID 1 is for Operator and for GL Approval. BMStatus 2 is for PM to Accept the task ' BMStatusID IN ('2', '3','4','5','6','7','8','9','10','11','12','13','30') AND BMStatusID not in ('14','15') a
            SqlDataSource1.SelectCommand = "SELECT " & sqlFields & "," & strRTime & " FROM grid" & Me.inProc & "Data WHERE " & dateRangecrit & searchCriteria & " " & Me.sqlWhereLoc & " " & Me.sqlWhereProc & specialCritDev & " ORDER BY TimeofRequest DESC"
        ElseIf Me.inRole = "PEI" Then
            'BMStatusID 1 is for Operator and for GL Approval. BMStatus 2 is for PM to Accept the task 'BMStatusID IN ('2', '3','4','5','30') AND BMStatusID not in ('13','14','15') and 
            SqlDataSource1.SelectCommand = "SELECT " & sqlFields & "," & strRTime & " FROM grid" & Me.inProc & "Data WHERE (Turnover='VIS' OR Turnover='CC' OR turnover='PE' OR turnover='EE') AND " & dateRangecrit & searchCriteria & " " & Me.sqlWhereLoc & " " & Me.sqlWhereProc & specialCritDev & "  ORDER BY TimeofRequest DESC"

        End If

        GridView1.DataSource = SqlDataSource1
        GridView1.DataBind()

        HiddenField1.Value = SqlDataSource1.SelectCommand.ToString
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
                            Response.AddHeader("content-disposition", "attachment;filename=RawDataDownload.csv")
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

        If joUserData.ContainsKey(GridView1.SelectedRow.Cells(5).Text) Then
            strTemp = joUserData(GridView1.SelectedRow.Cells(5).Text)
        Else
            strTemp = "No License"
        End If

        Session("_skillLevel") = strTemp

        Session("_recID") = GridView1.SelectedValue

        Response.Redirect("~\Process\TE\eRequest.aspx?recID=" & GridView1.SelectedValue)

    End Sub

    Private Function getPMAndonCount(myProcess As String, myLocation As String) As String
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT COUNT(*) AS rCount FROM " & myProcess & "BMMaintenance WHERE PMAndon='With' AND [Location]='" & myLocation & "' ", oConn)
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
            ddlLocID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCase(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT [BMCaseID], [BMCase] FROM [BMCase] WHERE Process='" & proc & "' ", oConn)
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
        If Me.IsPostBack() Then
            Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "
            If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

            If Me.ddlProcessList.SelectedValue = "0" Then _searchCriteria = ""
            initSqlSearchCrit.Value = "0"
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If
    End Sub

    Public Overrides Sub VerifyRenderingInServerForm(control As Control)
        ' Confirms that an HtmlForm control is rendered for the specified ASP.NET
        '           server control at run time.     

    End Sub

    Protected Sub btnExportMHExcel_Click(sender As Object, e As EventArgs) Handles btnExportMHExcel.Click
        If GridView1.Rows.Count > 0 Then
            'Try
            '    GridView1.Columns(0).Visible = False
            '    Response.ClearContent()
            '    Response.Buffer = True
            '    Response.AddHeader("content-disposition", String.Format("attachment; filename={0}", "MachineHistory.xls"))
            '    Response.ContentEncoding = Encoding.UTF8
            '    Response.ContentType = "application/ms-excel"
            '    Dim sw As New StringWriter()
            '    Dim htw As New HtmlTextWriter(sw)
            '    GridView1.RenderControl(htw)
            '    Response.Write(sw.ToString())
            '    Response.[End]()

            'Catch ex As Exception
            'Finally
            '    GridView1.Columns(0).Visible = True
            'End Try
        End If

        If cbIsSpecialDev.Checked = True Then
            exportToCSV()
            Exit Sub
        End If

        Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "
        If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
        If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

        If Me.ddlProcessList.SelectedValue = "0" Then
            Dim myCrit As String = ""
            If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

            _searchCriteria = myCrit
        End If

        If initSqlSearchCrit.Value <> "0" Then
            ExportFLRawData(initSqlSearchCrit.Value)
        Else
            ExportFLRawData(_searchCriteria)
        End If



    End Sub

    Protected Sub GridView1_PageIndexChanging(sender As Object, e As GridViewPageEventArgs)
        GridView1.PageIndex = e.NewPageIndex
        LoadBMList(Me.hfSearchCrit.Value)
    End Sub

    Protected Sub tbxDateFrom_TextChanged(sender As Object, e As EventArgs)
        If Me.IsPostBack() Then
            Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "
            If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

            If Me.ddlProcessList.SelectedValue = "0" Then
                Dim myCrit As String = ""
                If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
                If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

                _searchCriteria = myCrit
            End If
            initSqlSearchCrit.Value = "0"
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If
    End Sub

    Protected Sub tbxDateTo_TextChanged(sender As Object, e As EventArgs)
        If Me.IsPostBack() Then
            Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "
            If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

            If Me.ddlProcessList.SelectedValue = "0" Then
                Dim myCrit As String = ""
                If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
                If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

                _searchCriteria = myCrit
            End If
            initSqlSearchCrit.Value = "0"
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If
    End Sub

    Protected Sub ddlLocID_SelectedIndexChanged(sender As Object, e As EventArgs)
        If Me.IsPostBack() Then
            Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "
            If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

            If Me.ddlProcessList.SelectedValue = "0" Then
                Dim myCrit As String = ""
                If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
                If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

                _searchCriteria = myCrit
            End If
            initSqlSearchCrit.Value = "0"
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If
    End Sub

    Private Sub getGLPMEEStats(gLocation As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT * FROM viewFLWaitingForApproval Where Location='" & gLocation & "'"
        If inRole = "PE" Then

            If ddlProcID.SelectedValue <> "0" Then
                If ddlProcID.SelectedItem.Text = "FL" Then
                    Sql = "SELECT * FROM viewFLWaitingForApproval Where Location='" & gLocation & "'"
                ElseIf ddlProcID.SelectedItem.Text = "TP" Then
                    Sql = "SELECT * FROM viewTPWaitingForApproval Where Location='" & gLocation & "'"
                ElseIf ddlProcID.SelectedItem.Text = "EDS" Then
                    Sql = "SELECT * FROM viewEDSWaitingForApproval Where Location='" & gLocation & "'"
                ElseIf ddlProcID.SelectedItem.Text = "DB" Then
                    Sql = "SELECT * FROM viewDBWaitingForApproval Where Location='" & gLocation & "'"
                ElseIf ddlProcID.SelectedItem.Text = "MP" Then
                    Sql = "SELECT * FROM viewMPWaitingForApproval Where Location='" & gLocation & "'"
                ElseIf ddlProcID.SelectedItem.Text = "PL" Then
                    Sql = "SELECT * FROM viewPLWaitingForApproval Where Location='" & gLocation & "'"
                ElseIf ddlProcID.SelectedItem.Text = "FT" Then
                    Sql = "SELECT * FROM viewFTWaitingForApproval Where Location='" & gLocation & "'"
                ElseIf ddlProcID.SelectedItem.Text = "WB" Then
                    Sql = "SELECT * FROM viewWBWaitingForApproval Where Location='" & gLocation & "'"
                ElseIf ddlProcID.SelectedItem.Text = "DC" Then
                    Sql = "SELECT * FROM viewDCWaitingForApproval Where Location='" & gLocation & "'"
                End If

            End If
        Else
            If inProc = "FL" Then
                Sql = "SELECT * FROM viewFLWaitingForApproval Where Location='" & gLocation & "'"
            ElseIf inProc = "TP" Then
                Sql = "SELECT * FROM viewTPWaitingForApproval Where Location='" & gLocation & "'"
            ElseIf inProc = "EDS" Then
                Sql = "SELECT * FROM viewEDSWaitingForApproval Where Location='" & gLocation & "'"
            ElseIf inProc = "DB" Then
                Sql = "SELECT * FROM viewDBWaitingForApproval Where Location='" & gLocation & "'"
            ElseIf inProc = "MP" Then
                Sql = "SELECT * FROM viewMPWaitingForApproval Where Location='" & gLocation & "'"
            ElseIf inProc = "FT" Then
                Sql = "SELECT * FROM viewFTWaitingForApproval Where Location='" & gLocation & "'"
            ElseIf inProc = "PL" Then
                Sql = "SELECT * FROM viewPLWaitingForApproval Where Location='" & gLocation & "'"
            ElseIf inProc = "WB" Then
                Sql = "SELECT * FROM viewWBWaitingForApproval Where Location='" & gLocation & "'"
            ElseIf inProc = "DC" Then
                Sql = "SELECT * FROM viewDCWaitingForApproval Where Location='" & gLocation & "'"
            End If
        End If


        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            lblGLTotal.Text = DR("WaitingForGLApprovalTotal").ToString
            lblPMTotal.Text = DR("WaitingForPMApprovalTotal").ToString
            lblPMPETotal.Text = DR("PMRepairDoneTotal") + DR("PERepairDoneTotal")
        Loop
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

    Protected Sub ddlProcID_SelectedIndexChanged(sender As Object, e As EventArgs)
        If Me.IsPostBack() Then
            Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "
            If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

            If Me.ddlProcessList.SelectedValue = "0" Then
                Dim myCrit As String = ""
                If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
                If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

                _searchCriteria = myCrit
            End If
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)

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
            initSqlSearchCrit.Value = "0"
            ddlLocID.Items.Insert(0, New ListItem("ALL LOCATIONS", "0"))
        End If
    End Sub

    Private Sub ExportFLRawData(_critSQL As String)

        'nath 2022

        Dim fromDate As String = Convert.ToDateTime(Me.tbxDateFrom.Text).ToString("yyyy-MM-dd HH:mm:ss")
        Dim toDate As String = Convert.ToDateTime(Me.tbxDateFrom.Text).ToString("yyyy-MM-dd HH:mm:ss")

        'Dim fromDate As String = Me.tbxDateFrom.Text
        'Dim toDate As String = Me.tbxDateTo.Text

        If inRole = "PE" Then

            If ddlProcID.SelectedValue = 0 Or ddlLocID.SelectedValue = 0 Then
                ExportDataFromGrid(fromDate, toDate)
                Exit Sub
            End If


            If ddlLocID.SelectedValue <> 0 Then
                sqlWhereLoc = " AND Location='" & ddlLocID.SelectedItem.Text & "' "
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
            If ddlLocID.SelectedValue = 0 Then sqlWhereLoc = ""
            sqlWhereProc = " AND Process='" & inProc & "' "
        End If

        Dim TargetViewRawData As String = ""

        If Me.inProc = "FL" Then
            If Me.inRole = "PE" Then
                TargetViewRawData = Me.ddlProcID.SelectedItem.Text & "FinalBMRawData"
            Else
                TargetViewRawData = "FLFinalBMRawData"
            End If
        ElseIf Me.inProc = "TP" Then
            If Me.inRole = "PE" Then
                TargetViewRawData = Me.ddlProcID.SelectedItem.Text & "FinalBMRawData"
            Else
                TargetViewRawData = "TPFinalBMRawData"
            End If
        ElseIf Me.inProc = "EDS" Then
            If Me.inRole = "PE" Then
                TargetViewRawData = Me.ddlProcID.SelectedItem.Text & "FinalBMRawData"
            Else
                TargetViewRawData = "EDSFinalBMRawData"
            End If
        ElseIf Me.inProc = "DB" Then
            If Me.inRole = "PE" Then
                TargetViewRawData = Me.ddlProcID.SelectedItem.Text & "FinalBMRawData"
            Else
                TargetViewRawData = "DBFinalBMRawData"
            End If
        ElseIf Me.inProc = "MP" Then
            If Me.inRole = "PE" Then
                TargetViewRawData = Me.ddlProcID.SelectedItem.Text & "FinalBMRawData"
            Else
                TargetViewRawData = "MPFinalBMRawData"
            End If
        ElseIf Me.inProc = "FT" Then
            If Me.inRole = "PE" Then
                TargetViewRawData = Me.ddlProcID.SelectedItem.Text & "FinalBMRawData"
            Else
                TargetViewRawData = "FTFinalBMRawData"
            End If
        ElseIf Me.inProc = "PL" Then
            If Me.inRole = "PE" Then
                TargetViewRawData = Me.ddlProcID.SelectedItem.Text & "FinalBMRawData"
            Else
                TargetViewRawData = "PLFinalBMRawData"
            End If
        ElseIf Me.inProc = "WB" Then
            If Me.inRole = "PE" Then
                TargetViewRawData = Me.ddlProcID.SelectedItem.Text & "FinalBMRawData"
            Else
                TargetViewRawData = "WBFinalBMRawData"
            End If
        ElseIf Me.inProc = "DC" Then
            If Me.inRole = "PE" Then
                TargetViewRawData = Me.ddlProcID.SelectedItem.Text & "FinalBMRawData"
            Else
                TargetViewRawData = "DCFinalBMRawData"
            End If
        ElseIf Me.inProc = "PE" Then
            TargetViewRawData = Me.ddlProcID.SelectedItem.Text & "FinalBMRawData"
        Else
            Exit Sub 'once 
        End If

        Dim dateRangeforBMClosed = ""
        'If ddlProcessList.SelectedValue = "14" Then
        dateRangeforBMClosed = " Convert(Date, OccurrenceDate) BETWEEN '" & fromDate & "' AND '" & toDate & "' "
        'Else
        'dateRangeforBMClosed = " BMStatusID <> 0 "
        'End If

        Dim sqlStrCmd As String = "SELECT * FROM " & TargetViewRawData & " WHERE bmID<>0 AND " & dateRangeforBMClosed & _critSQL & " " & Me.sqlWhereProc & " " & Me.sqlWhereLoc
        Using con As New SqlConnection(Me.connStr)
            Using cmd As New SqlCommand(sqlStrCmd)
                Using sda As New SqlDataAdapter()
                    cmd.Connection = con
                    sda.SelectCommand = cmd
                    Using dt As New DataTable()
                        sda.Fill(dt)

                        'Build the CSV file data as a Comma separated string.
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
                        Response.AddHeader("content-disposition", "attachment;filename=" & TargetViewRawData & ".csv")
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
        Dim dateRangeforBMClosed As String = " Convert(Date, OccurrenceDate) BETWEEN '" & d_from & "' AND '" & d_to & "' "
        Dim whereBMStat As String
        If ddlProcessList.SelectedIndex = 0 Then
            whereBMStat = ""
        Else
            whereBMStat = " AND BMStatusID = " & ddlProcessList.SelectedValue
        End If
        Dim FullQuery As String
        Dim con As New SqlConnection(Me.connStr)
        Dim cmd As New SqlCommand()
        Dim sda As New SqlDataAdapter()
        Dim dt As New DataTable()
        cmd.Connection = con
        con.Open()
        If ddlLocID.SelectedValue <> 0 Then
            sqlWhereLoc = " AND Location='" & ddlLocID.SelectedItem.Text & "' "
        Else
            sqlWhereLoc = ""
        End If

        If ddlProcID.SelectedValue <> "0" Then
            FullQuery = "Select * from grid" & ddlProcID.SelectedValue & "Data where " & dateRangeforBMClosed & sqlWhereLoc & whereBMStat & " AND TURNOVER is not Null"
            sda.SelectCommand = cmd
            sda.Fill(dt)
        Else
            For Each prc As ListItem In ddlProcID.Items
                If prc.Value <> 0 Then
                    FullQuery = "Select * from grid" & prc.Text & "Data where " & dateRangeforBMClosed & sqlWhereLoc & whereBMStat & " AND TURNOVER is not Null"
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

    Protected Sub btnRefreshStats_Click(sender As Object, e As EventArgs)
        Me.displayStatistics()
        Me.doRefreshDetails()
        If Me.inProc <> "PE" Then
            Me.lblPMAndonCount.Text = getPMAndonCount(Me.inProc, Me.inLoc)
        End If

    End Sub

    Protected Sub tmrRefreshStats_Tick(sender As Object, e As EventArgs)
        Me.displayStatistics()
        Me.doRefreshDetails()
        If Me.inProc <> "PE" Then
            Me.lblPMAndonCount.Text = getPMAndonCount(Me.inProc, Me.inLoc)
        End If
    End Sub

    Private Sub doRefreshDetails()
        If Me.IsPostBack() Then
            Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "
            If ddlProcID.SelectedValue <> "0" Then _searchCriteria += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
            If ddlLocID.SelectedValue <> "0" Then _searchCriteria += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

            If Me.ddlProcessList.SelectedValue = "0" Then
                Dim myCrit As String = ""
                If ddlProcID.SelectedValue <> "0" Then myCrit += " AND Process='" & ddlProcID.SelectedItem.Text & "' "
                If ddlLocID.SelectedValue <> "0" Then myCrit += " AND Location='" & ddlLocID.SelectedItem.Text & "' "

                _searchCriteria = myCrit
            End If
            initSqlSearchCrit.Value = "0"
            Me.hfSearchCrit.Value = _searchCriteria
            Me.LoadBMList(_searchCriteria)
        End If
    End Sub

    Protected Sub btnFind_Click(sender As Object, e As EventArgs) Handles btnFind.Click
        Dim _searchCriteria As String = ""
        If Me.tbxSearch.Text <> "" Then
            _searchCriteria += " AND (mcNo LIKE '%" & tbxSearch.Text & "%' OR DeviceName LIKE '%" & tbxSearch.Text & "%' OR LOTNo LIKE '%" & tbxSearch.Text & "%' OR PkgName LIKE '%" & tbxSearch.Text & "%') "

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
            If e.Row.Cells(7).Text = e.Row.Cells(23).Text Then
                e.Row.Cells(7).ForeColor = Color.Blue
                e.Row.Cells(7).Font.Bold = True
            End If
            If e.Row.Cells(9).Text = e.Row.Cells(24).Text Then
                e.Row.Cells(9).ForeColor = Color.Red
                e.Row.Cells(9).Font.Bold = True
            End If
        End If

    End Sub

    Protected Sub cbIsSpecialDev_CheckedChanged(sender As Object, e As EventArgs) Handles cbIsSpecialDev.CheckedChanged
        Me.LoadBMList("")
    End Sub

    Protected Sub lblPMAndonCount_Click(sender As Object, e As EventArgs) Handles lblPMAndonCount.Click
        Me.LoadBMList(" AND PMAndon='With' ")
    End Sub

    Protected Sub lblGLTotal_Click(sender As Object, e As EventArgs)

        Me.ddlProcessList.SelectedValue = 1 '1 GL APPROVAL
        Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "

        'sqlWhereLoc = " AND Location='" & inLoc & "' "
        'sqlWhereProc = " AND Process='" & inProc & "' "
        Me.LoadBMList(_searchCriteria)
    End Sub

    Protected Sub lblPMTotal_Click(sender As Object, e As EventArgs)
        Me.ddlProcessList.SelectedValue = 2 '1 GL APPROVAL
        Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "

        'sqlWhereLoc = " AND Location='" & inLoc & "' "
        'sqlWhereProc = " AND Process='" & inProc & "' "
        Me.LoadBMList(_searchCriteria)
    End Sub

    Protected Sub lblEETotal_Click(sender As Object, e As EventArgs)
        Me.ddlProcessList.SelectedValue = 6 '1 GL APPROVAL
        Dim _searchCriteria As String = " AND BMStatusID=" & ddlProcessList.SelectedValue & " "

        'sqlWhereLoc = " AND Location='" & inLoc & "' "
        'sqlWhereProc = " AND Process='" & inProc & "' "
        Me.LoadBMList(_searchCriteria)
    End Sub

    Protected Sub lblPMPETotal_Click(sender As Object, e As EventArgs)
        Me.ddlProcessList.SelectedValue = 4 '1 GL APPROVAL
        Dim _searchCriteria As String = " AND (BMStatusID=4 OR BMStatusID=8) "

        'sqlWhereLoc = " AND Location='" & inLoc & "' "
        'sqlWhereProc = " AND Process='" & inProc & "' "
        Me.LoadBMList(_searchCriteria)
    End Sub
End Class