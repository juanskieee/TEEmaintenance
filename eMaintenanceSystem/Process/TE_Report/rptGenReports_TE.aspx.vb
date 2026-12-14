Imports System.Data.SqlClient
Imports System.Drawing
Imports System.Web.UI.DataVisualization.Charting
Imports System.Text.RegularExpressions
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports System.IO

Public Class Report_TE
    Inherits System.Web.UI.Page

    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString
    Dim oConn As SqlConnection
    Dim oCmd As SqlCommand
    Dim inRole As String = String.Empty
    Dim inProc As String = String.Empty
    Dim inLoc As String = String.Empty
    Dim inAccountNo As String = String.Empty
    Dim GraphBMCon As Chart


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Me.Page.User.Identity.IsAuthenticated = False Then Response.Redirect("~/Account/Login.aspx")

        If Me.Page.User.Identity.IsAuthenticated Then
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
        End If

        If Not IsPostBack Then
            Me.tbxDateFrom.Text = Convert.ToDateTime(DateTime.Now.Month & "-" & 1 & "-" & DateTime.Now.Year).ToShortDateString
            Me.tbxDateTo.Text = DateTime.Now.ToShortDateString

            getProcess()
            getLocation()
            generateWW()
            getPMCategory()
            ddlWWFrom.SelectedValue = 16
            ddlWWTo.SelectedValue = 52

            loadInitGraph()

            ddlCMonth.SelectedValue = DateTime.Now.Month

        End If

    End Sub

    Private Sub loadInitGraph()
        If ddlDuration.SelectedValue = "MONTHLY" Then

            Me.chartPerBMPoint.Titles("titleALL").Text = "PER BM POINT"
            Me.chartPerBMPoint.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            Me.chartPerBMPoint.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            Me.chartPerBMPoint.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            Me.chartPerBMPoint.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            Me.chartPerBMPoint.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            Me.chartPerBMPoint.ChartAreas("ChartArea1").BorderWidth = 2
            Me.chartPerBMPoint.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            Me.chartLongBM.Titles("titleALL").Text = "LONG BM (10H over) CONDITION"
            Me.chartLongBM.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            Me.chartLongBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            Me.chartLongBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            Me.chartLongBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            Me.chartLongBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            Me.chartLongBM.ChartAreas("ChartArea1").BorderWidth = 2
            Me.chartLongBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            Me.chartOCCMC.Titles("titleALL").Text = "OCC/ MACHINE CONDITION"
            Me.chartOCCMC.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            Me.chartOCCMC.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            Me.chartOCCMC.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            Me.chartOCCMC.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            Me.chartOCCMC.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            Me.chartOCCMC.ChartAreas("ChartArea1").BorderWidth = 2
            Me.chartOCCMC.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            'Me.chartMTTR.Titles("titleALL").Text = "MONTHLY MTTR TRANSITION"
            'Me.chartMTTR.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            'Me.chartMTTR.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            'Me.chartMTTR.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            'Me.chartMTTR.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            'Me.chartMTTR.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            'Me.chartMTTR.ChartAreas("ChartArea1").BorderWidth = 2
            'Me.chartMTTR.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            ''Me.chartMTTR.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'Me.chartMTTRPP.Titles("titleALL").Text = "MONTHLY MTTR TRANSITION PER PERSON"
            'Me.chartMTTRPP.ChartAreas("ChartArea1").AxisX.Title = "EMPlOYEE NO."
            'Me.chartMTTRPP.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            'Me.chartMTTRPP.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            'Me.chartMTTRPP.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            'Me.chartMTTRPP.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            'Me.chartMTTRPP.ChartAreas("ChartArea1").BorderWidth = 2
            'Me.chartMTTRPP.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            ''Me.chartMTTRPP.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'Me.chartWT.Titles("titleALL").Text = "MONTHLY WAITING TIME TRANSITION"
            'Me.chartWT.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            'Me.chartWT.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            'Me.chartWT.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            'Me.chartWT.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            'Me.chartWT.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            'Me.chartWT.ChartAreas("ChartArea1").BorderWidth = 2
            'Me.chartWT.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            ''Me.chartWT.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'Me.chartLBM.Titles("titleALL").Text = "MONTHLY LONG BM TIME TRANSITION (4Hrs)"
            'Me.chartLBM.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            'Me.chartLBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            'Me.chartLBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            'Me.chartLBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            'Me.chartLBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            'Me.chartLBM.ChartAreas("ChartArea1").BorderWidth = 2
            'Me.chartLBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            ''Me.chartLBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'Me.chartRBM.Titles("titleALL").Text = "MONTHLY RE-OCCURING BM TRANSITION"
            'Me.chartRBM.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            'Me.chartRBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            'Me.chartRBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            'Me.chartRBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            'Me.chartRBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            'Me.chartRBM.ChartAreas("ChartArea1").BorderWidth = 2
            'Me.chartRBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            ''Me.chartRBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'Me.chartQBM.Titles("titleALL").Text = "MONTHLY QUALITY RELATED TRANSITION"
            'Me.chartQBM.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            'Me.chartQBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            'Me.chartQBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            'Me.chartQBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            'Me.chartQBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            'Me.chartQBM.ChartAreas("ChartArea1").BorderWidth = 2
            'Me.chartQBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            ''Me.chartQBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'Me.chartCP.Titles("titleALL").Text = "MONTHLY BM WITH CHANGE PARTS TRANSITION"
            'Me.chartCP.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            'Me.chartCP.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            'Me.chartCP.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            'Me.chartCP.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            'Me.chartCP.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            'Me.chartCP.ChartAreas("ChartArea1").BorderWidth = 2
            'Me.chartCP.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            ''Me.chartCP.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'Me.chartQTYBM.Titles("titleALL").Text = "MONTHLY QUANTITY BM TRANSITION"
            'Me.chartQTYBM.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            'Me.chartQTYBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            'Me.chartQTYBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            'Me.chartQTYBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            'Me.chartQTYBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            'Me.chartQTYBM.ChartAreas("ChartArea1").BorderWidth = 2
            'Me.chartQTYBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            ''Me.chartQTYBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'Me.chartAKAPENBM.Titles("titleALL").Text = "MONTHLY AKAPEN BM TRANSITION"
            'Me.chartAKAPENBM.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            'Me.chartAKAPENBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            'Me.chartAKAPENBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            'Me.chartAKAPENBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            'Me.chartAKAPENBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            'Me.chartAKAPENBM.ChartAreas("ChartArea1").BorderWidth = 2
            'Me.chartAKAPENBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            ''Me.chartAKAPENBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'Me.chartAllProc.Titles("titleALL").Text = "ALL Process MONTHLY EG:MTTR BM TRANSITION"
            ''Me.chartAllProc.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            'Me.chartAllProc.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            'Me.chartAllProc.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            'Me.chartAllProc.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            'Me.chartAllProc.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            'Me.chartAllProc.ChartAreas("ChartArea1").BorderWidth = 2
            'Me.chartAllProc.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            ''Me.chartAllProc.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'Me.chartMTTR.ChartAreas("ChartArea1").AxisY.Minimum = 0
            'Me.chartMTTRPP.ChartAreas("ChartArea1").AxisY.Minimum = 0
            'Me.chartMTTRPP.ChartAreas("ChartArea1").AxisX.Interval = 1
            'Me.chartAllProc.ChartAreas("ChartArea1").AxisY.Minimum = 0
            'Me.chartWT.ChartAreas("ChartArea1").AxisY.Minimum = 0
            'Me.chartLBM.ChartAreas("ChartArea1").AxisY.Minimum = 0
            'Me.chartRBM.ChartAreas("ChartArea1").AxisY.Minimum = 0
            'Me.chartQBM.ChartAreas("ChartArea1").AxisY.Minimum = 0
            'Me.chartCP.ChartAreas("ChartArea1").AxisY.Minimum = 0
            'Me.chartCP.ChartAreas("ChartArea1").AxisX.Interval = 1
            'Me.chartQTYBM.ChartAreas("ChartArea1").AxisY.Minimum = 0
            'Me.chartQTYBM.ChartAreas("ChartArea1").AxisX.Interval = 1
            'Me.chartAKAPENBM.ChartAreas("ChartArea1").AxisY.Minimum = 0
            'Me.chartAKAPENBM.ChartAreas("ChartArea1").AxisX.Interval = 1
            'Me.chartAKAPENBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'ElseIf ddlDuration.SelectedValue = "WEEKLY" Then
            '    ddlCMonth.Enabled = False
            '    ddlYear.Enabled = False

            '    Me.chartMTTR.Titles("titleALL").Text = "WEEKLY MTTR TRANSITION"
            '    Me.chartMTTR.ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            '    Me.chartMTTR.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartMTTR.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartMTTR.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartMTTR.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartMTTR.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartMTTR.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartMTTR.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartMTTRPP.Titles("titleALL").Text = "WEEKLY MTTR TRANSITION PER PERSON"
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartMTTRPP.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartWT.Titles("titleALL").Text = "WEEKLY WAITING TIME TRANSITION"
            '    Me.chartWT.ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            '    Me.chartWT.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartWT.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartWT.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartWT.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartWT.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartWT.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartWT.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartLBM.Titles("titleALL").Text = "WEEKLY LONG BM TIME TRANSITION (4Hrs)"
            '    Me.chartLBM.ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            '    Me.chartLBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartLBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartLBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartLBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartLBM.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartLBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartLBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartRBM.Titles("titleALL").Text = "WEEKLY RE-OCCURING BM TRANSITION"
            '    Me.chartRBM.ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            '    Me.chartRBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartRBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartRBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartRBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartRBM.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartRBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartRBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartQBM.Titles("titleALL").Text = "WEEKLY QUALITY RELATED TRANSITION"
            '    Me.chartQBM.ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            '    Me.chartQBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartQBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartQBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartQBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartQBM.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartQBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartQBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartCP.Titles("titleALL").Text = "WEEKLY BM WITH CHANGE PARTS TRANSITION"
            '    Me.chartCP.ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            '    Me.chartCP.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartCP.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartCP.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartCP.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartCP.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartCP.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartCP.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartQTYBM.Titles("titleALL").Text = "WEEKLY QUANTITY BM TRANSITION"
            '    Me.chartQTYBM.ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            '    Me.chartQTYBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartQTYBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartQTYBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartQTYBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartQTYBM.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartQTYBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartQTYBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Dim wwMin As Integer = 16
            '    Dim wwMax As Integer = 52

            '    If IsPostBack() Then
            '        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            '            wwMin = 16
            '            wwMax = 52
            '        Else
            '            wwMin = ddlWWFrom.SelectedValue
            '            wwMax = ddlWWTo.SelectedValue
            '        End If

            '    Else

            '    End If

            '    chartMTTR.ChartAreas("ChartArea1").AxisX.Minimum = wwMin
            '    chartMTTR.ChartAreas("ChartArea1").AxisX.Maximum = wwMax
            '    chartMTTR.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Number
            '    chartMTTR.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    'chartMTTR.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    chartMTTRPP.ChartAreas("ChartArea1").AxisX.Minimum = wwMin 'DateTime.MinValue.Day
            '    chartMTTRPP.ChartAreas("ChartArea1").AxisX.Maximum = wwMax
            '    chartMTTRPP.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Number
            '    chartMTTRPP.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    'chartMTTRPP.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    chartWT.ChartAreas("ChartArea1").AxisX.Minimum = wwMin 'DateTime.MinValue.Day
            '    chartWT.ChartAreas("ChartArea1").AxisX.Maximum = wwMax
            '    chartWT.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Number
            '    chartWT.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    'chartWT.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    chartLBM.ChartAreas("ChartArea1").AxisX.Minimum = wwMin 'DateTime.MinValue.Day
            '    chartLBM.ChartAreas("ChartArea1").AxisX.Maximum = wwMax
            '    chartLBM.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Number
            '    chartLBM.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    'chartLBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    chartRBM.ChartAreas("ChartArea1").AxisX.Minimum = wwMin 'DateTime.MinValue.Day
            '    chartRBM.ChartAreas("ChartArea1").AxisX.Maximum = wwMax
            '    chartRBM.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Number
            '    chartRBM.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    'chartRBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    chartQBM.ChartAreas("ChartArea1").AxisX.Minimum = wwMin 'DateTime.MinValue.Day
            '    chartQBM.ChartAreas("ChartArea1").AxisX.Maximum = wwMax
            '    chartQBM.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Number
            '    chartQBM.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    'chartQBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    chartCP.ChartAreas("ChartArea1").AxisX.Minimum = wwMin 'DateTime.MinValue.Day
            '    chartCP.ChartAreas("ChartArea1").AxisX.Maximum = wwMax
            '    chartCP.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Number
            '    chartCP.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    'chartCP.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    chartQTYBM.ChartAreas("ChartArea1").AxisX.Minimum = wwMin 'DateTime.MinValue.Day
            '    chartQTYBM.ChartAreas("ChartArea1").AxisX.Maximum = wwMax
            '    chartQTYBM.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Number
            '    chartQTYBM.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    'chartQTYBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            'ElseIf ddlDuration.SelectedValue = "DAILY" Then
            '    ddlCMonth.Enabled = False
            '    ddlYear.Enabled = False

            '    Me.chartMTTR.Titles("titleALL").Text = "DAILY MTTR TRANSITION"
            '    Me.chartMTTR.ChartAreas("ChartArea1").AxisX.Title = "DAY"
            '    Me.chartMTTR.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartMTTR.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartMTTR.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartMTTR.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartMTTR.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartMTTR.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartMTTR.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartMTTRPP.Titles("titleALL").Text = "DAILY MTTR FOR PERSON TRANSITION"
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").AxisX.Title = "DAY"
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartMTTRPP.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartMTTRPP.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartWT.Titles("titleALL").Text = "DAILY WAITING TIME TRANSITION"
            '    Me.chartWT.ChartAreas("ChartArea1").AxisX.Title = "DAY"
            '    Me.chartWT.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartWT.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartWT.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartWT.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartWT.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartWT.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartWT.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartLBM.Titles("titleALL").Text = "DAILY LONG BM TIME TRANSITION (4Hrs)"
            '    Me.chartLBM.ChartAreas("ChartArea1").AxisX.Title = "DAY"
            '    Me.chartLBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartLBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartLBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartLBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartLBM.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartLBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartLBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartRBM.Titles("titleALL").Text = "DAILY RE-OCCURING BM TRANSITION"
            '    Me.chartRBM.ChartAreas("ChartArea1").AxisX.Title = "DAY"
            '    Me.chartRBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartRBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartRBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartRBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartRBM.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartRBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartRBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartQBM.Titles("titleALL").Text = "DAILY QUALITY RELATED TRANSITION"
            '    Me.chartQBM.ChartAreas("ChartArea1").AxisX.Title = "DAY"
            '    Me.chartQBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartQBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartQBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartQBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartQBM.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartQBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartQBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartCP.Titles("titleALL").Text = "DAILY BM WITH CHANGE PART TRANSITION"
            '    Me.chartCP.ChartAreas("ChartArea1").AxisX.Title = "DAY"
            '    Me.chartCP.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartCP.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartCP.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartCP.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartCP.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartCP.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            '    'Me.chartCP.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    Me.chartQTYBM.Titles("titleALL").Text = "DAILY QUANTITY BM TRANSITION"
            '    Me.chartQTYBM.ChartAreas("ChartArea1").AxisX.Title = "DAY"
            '    Me.chartQTYBM.ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            '    Me.chartQTYBM.ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            '    Me.chartQTYBM.ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            '    Me.chartQTYBM.ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            '    Me.chartQTYBM.ChartAreas("ChartArea1").BorderWidth = 2
            '    Me.chartQTYBM.ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid


            '    'chartMTTR.ChartAreas("ChartArea1").AxisX.Minimum = 0
            '    'chartMTTR.ChartAreas("ChartArea1").AxisX.Maximum = DateTime.MaxValue.Day
            '    chartMTTR.ChartAreas("ChartArea1").AxisX.IntervalType = DateTimeIntervalType.Days
            '    chartMTTR.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    chartMTTR.ChartAreas("ChartArea1").AxisX.LabelStyle.Angle = -80
            '    chartMTTR.ChartAreas("ChartArea1").AxisX.LabelStyle.Format = "MMM-dd"
            '    'chartMTTR.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    chartMTTRPP.ChartAreas("ChartArea1").AxisX.Minimum = 0 'DateTime.MinValue.Day
            '    chartMTTRPP.ChartAreas("ChartArea1").AxisX.Maximum = DateTime.MaxValue.Day
            '    chartMTTRPP.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Number
            '    chartMTTRPP.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    'chartMTTRPP.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    'chartWT.ChartAreas("ChartArea1").AxisX.Minimum = 0 'DateTime.MinValue.Day
            '    'chartWT.ChartAreas("ChartArea1").AxisX.Maximum = DateTime.MaxValue.Day
            '    chartWT.ChartAreas("ChartArea1").AxisX.IntervalType = DateTimeIntervalType.Days
            '    chartWT.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    chartWT.ChartAreas("ChartArea1").AxisX.LabelStyle.Angle = -80
            '    chartWT.ChartAreas("ChartArea1").AxisX.LabelStyle.Format = "MMM-dd"
            '    'chartWT.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    'chartLBM.ChartAreas("ChartArea1").AxisX.Minimum = 0 'DateTime.MinValue.Day
            '    'chartLBM.ChartAreas("ChartArea1").AxisX.Maximum = DateTime.MaxValue.Day
            '    chartLBM.ChartAreas("ChartArea1").AxisX.IntervalType = DateTimeIntervalType.Days
            '    chartLBM.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    chartLBM.ChartAreas("ChartArea1").AxisX.LabelStyle.Angle = -80
            '    chartLBM.ChartAreas("ChartArea1").AxisX.LabelStyle.Format = "MMM-dd"
            '    'chartLBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    chartRBM.ChartAreas("ChartArea1").AxisX.Minimum = 0 'DateTime.MinValue.Day
            '    chartRBM.ChartAreas("ChartArea1").AxisX.Maximum = DateTime.MaxValue.Day
            '    chartRBM.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Number
            '    chartRBM.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    'chartRBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    'chartQBM.ChartAreas("ChartArea1").AxisX.Minimum = 0 'DateTime.MinValue.Day
            '    'chartQBM.ChartAreas("ChartArea1").AxisX.Maximum = DateTime.MaxValue.Day
            '    chartQBM.ChartAreas("ChartArea1").AxisX.IntervalType = DateTimeIntervalType.Days
            '    chartQBM.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    chartQBM.ChartAreas("ChartArea1").AxisX.LabelStyle.Angle = -80
            '    chartQBM.ChartAreas("ChartArea1").AxisX.LabelStyle.Format = "MMM-dd"
            '    'chartQBM.ChartAreas("ChartArea1").AxisY.Maximum = 400

            '    'chartCP.ChartAreas("ChartArea1").AxisX.Minimum = 0 'DateTime.MinValue.Day
            '    'chartCP.ChartAreas("ChartArea1").AxisX.Maximum = DateTime.MaxValue.Day
            '    chartCP.ChartAreas("ChartArea1").AxisX.IntervalType = DateTimeIntervalType.Days
            '    chartCP.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    chartCP.ChartAreas("ChartArea1").AxisX.LabelStyle.Angle = -80
            '    chartCP.ChartAreas("ChartArea1").AxisX.LabelStyle.Format = "MMM-dd"


            '    chartQTYBM.ChartAreas("ChartArea1").AxisX.IntervalType = DateTimeIntervalType.Days
            '    chartQTYBM.ChartAreas("ChartArea1").AxisX.Interval = 1
            '    chartQTYBM.ChartAreas("ChartArea1").AxisX.LabelStyle.Angle = -80
            '    chartQTYBM.ChartAreas("ChartArea1").AxisX.LabelStyle.Format = "MMM-dd"



        End If
    End Sub

    Private Sub loadDataGraph()
        If IsPostBack Then 'tosky

            Me.loadInitGraph()

            If ddlDuration.SelectedValue = "MONTHLY" Then
                If cbMcType.Checked = True Then
                    loadChartMTTRMcType()
                    loadChartWTMcType()
                    loadChartLBMMcType()
                    loadChartRBMMcType()
                    loadChartQBMMcType()
                    loadChartCPMcType()
                    loadChartQTYBMMcType()
                    loadChartAKAPENBMMcType()
                    'loadChartMTTRPPMcType() - Not Applicable
                ElseIf cbBMCase.Checked = True Then
                    loadChartMTTRBMCase()
                    loadChartWTBMCase()
                    loadChartLBMBMCase()
                    loadChartRBMBMCase()
                    loadChartQBMBMCase()
                    loadChartCPBMCase()
                    loadChartQTYBMBMCase()
                    loadChartAKAPENBMCase()
                ElseIf cbMcUnit.Checked = True Then
                    loadChartMTTRBMcUnit()
                    loadChartWTMcUnit()
                    loadChartLBMMcUnit()
                    loadChartRBMMcUnit()
                    loadChartQBMMcUnit()
                    loadChartCPMcUnit()
                    loadChartQTYBMMcUnit()
                    loadChartAKAPENBMMcUnit()
                ElseIf cbMcNo.Checked = True Then
                    loadChartMTTRMachine()
                    loadChartWTMachine()
                    loadChartLBMMachine()
                    loadChartRBMMachine()
                    loadChartQBMMachine()
                    loadChartCPMachine()
                    loadChartQTYBMMachine()
                    loadChartAKAPENBMMachine()
                ElseIf cbPackage.Checked = True Then
                    loadChartMTTRPackage()
                    loadChartWTPackage()
                    loadChartLBMPackage()
                    loadChartRBMPackage()
                    loadChartQBMPackage()
                    loadChartCPPackage()
                    loadChartQTYBMPackage()
                    loadChartAKAPENBMPackage()
                Else
                    If ddlProcID.SelectedValue <> "0" Then
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR" Then doLoadMTTRGraph(chartMTTR, ddlProcID.SelectedItem.Text)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM WAITING TIME" Then doLoadWTGraph(chartWT, ddlProcID.SelectedItem.Text)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "LONG BM" Then doLoadLBMGraph(chartLBM, ddlProcID.SelectedItem.Text)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "RE-OCCURRING BM" Then doLoadRBMGraph(chartRBM, ddlProcID.SelectedItem.Text)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUALITY BM" Then doLoadQBMGraph(chartQBM, ddlProcID.SelectedItem.Text)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR PER PERSON" Then doLoadMTTRPPGraph(chartMTTRPP, ddlProcID.SelectedItem.Text)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "CHANGE PARTS" Then doLoadCPGraph(chartCP, ddlProcID.SelectedItem.Text)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUANTITY BM" Then doLoadQtyBMGraph(chartQTYBM, ddlProcID.SelectedItem.Text)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "AKAPEN BM" Then doLoadAKAPENBMGraph(chartAKAPENBM, ddlProcID.SelectedItem.Text)
                        If ddlReportType.SelectedValue = "0" And ddlReportType.SelectedValue = "BM PER MACHINE" Then getALLBMRate(chartBMRate, ddlProcID.SelectedItem.Text) 'getBMRate()

                    ElseIf ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                        Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
                        Dim chartList() As Chart = {chartALL1, chartALL2, chartALL3, chartALL4, chartALL5, chartALL6, chartALL7, chartALL8, chartALL9, chartALL10}
                        Dim iCtr As Integer = 0
                        For Each Proc As String In arrProc
                            If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR" Then doLoadMTTRGraph(chartList(iCtr), Proc)
                            If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM WAITING TIME" Then doLoadWTGraph(chartList(iCtr), Proc)
                            If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "LONG BM" Then doLoadLBMGraph(chartList(iCtr), Proc)
                            If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "RE-OCCURRING BM" Then doLoadRBMGraph(chartList(iCtr), Proc)
                            If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUALITY BM" Then doLoadQBMGraph(chartList(iCtr), Proc)
                            If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR PER PERSON" Then doLoadMTTRPPGraph(chartList(iCtr), Proc)
                            If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "CHANGE PARTS" Then doLoadCPGraph(chartList(iCtr), Proc)
                            If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUANTITY BM" Then doLoadQtyBMGraph(chartList(iCtr), Proc)
                            If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "AKAPEN BM" Then doLoadAKAPENBMGraph(chartList(iCtr), Proc)
                            If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM PER MACHINE" Then getALLBMRate(chartList(iCtr), Proc)
                            chartList(iCtr).Visible = True
                            iCtr += 1
                        Next
                    ElseIf ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue <> "0" Then
                        If ddlReportType.SelectedValue = "MTTR" Then loadChartAllProcMTTR()
                        If ddlReportType.SelectedValue = "BM WAITING TIME" Then loadChartAllProcWT()
                        If ddlReportType.SelectedValue = "LONG BM" Then loadChartAllProcLBM()
                        If ddlReportType.SelectedValue = "RE-OCCURRING BM" Then loadChartAllProcRBM()
                        If ddlReportType.SelectedValue = "QUALITY BM" Then loadChartAllProcQBM()
                        If ddlReportType.SelectedValue = "CHANGE PARTS" Then loadChartAllProcCPBM()
                        If ddlReportType.SelectedValue = "QUANTITY BM" Then loadChartAllProcQTYBM()
                        If ddlReportType.SelectedValue = "AKAPEN BM" Then loadChartAllProcAKAPENBM()
                    End If
                End If

            ElseIf ddlDuration.SelectedValue = "WEEKLY" Then
                If ddlProcID.SelectedValue <> "0" Then
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR" Then doLoadWWMTTRGraph(chartMTTR, ddlProcID.SelectedItem.Text)
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM WAITING TIME" Then doLoadWWWTGraph(chartWT, ddlProcID.SelectedItem.Text)
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "LONG BM" Then doLoadWWLBMGraph(chartLBM, ddlProcID.SelectedItem.Text)
                    'If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "RE-OCCURRING" Then doLoadWWRBMGraph()
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUALITY BM" Then doLoadWWQBMGraph(chartQBM, ddlProcID.SelectedItem.Text)
                    'If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR PER PERSON" Then doLoadWWMTTRPPGraph()
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "CHANGE PARTS" Then doLoadWWCPGraph(chartCP, ddlProcID.SelectedItem.Text)
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUANTITY BM" Then doLoadWWQTYBMGraph(chartQTYBM, ddlProcID.SelectedItem.Text)
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "AKAPEN BM" Then doLoadWWAKAPENBMGraph(chartAKAPENBM, ddlProcID.SelectedItem.Text)
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM PER MACHINE" Then getALLBMRateWeekly(chartBMRate, ddlProcID.SelectedItem.Text)
                ElseIf ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                    Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
                    Dim chartList() As Chart = {chartALL1, chartALL2, chartALL3, chartALL4, chartALL5, chartALL6, chartALL7, chartALL8, chartALL9, chartALL10}
                    Dim iCtr As Integer = 0
                    For Each Proc As String In arrProc
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR" Then doLoadWWMTTRGraph(chartList(iCtr), Proc)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM WAITING TIME" Then doLoadWWWTGraph(chartList(iCtr), Proc)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "LONG BM" Then doLoadWWLBMGraph(chartList(iCtr), Proc)
                        'If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "RE-OCCURRING" Then doLoadWWRBMGraph()
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUALITY BM" Then doLoadWWQBMGraph(chartList(iCtr), Proc)
                        'If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR PER PERSON" Then doLoadWWMTTRPPGraph()
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "CHANGE PARTS" Then doLoadWWCPGraph(chartList(iCtr), Proc)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUANTITY BM" Then doLoadWWQTYBMGraph(chartList(iCtr), Proc)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "AKAPEN BM" Then doLoadWWAKAPENBMGraph(chartList(iCtr), Proc)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM PER MACHINE" Then getALLBMRateWeekly(chartList(iCtr), Proc)

                        chartList(iCtr).Visible = True
                        iCtr += 1
                    Next
                ElseIf ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue <> "0" Then
                    'If ddlReportType.SelectedValue = "MTTR" Then loadChartAllProcMTTRWeekly()
                End If


            ElseIf ddlDuration.SelectedValue = "DAILY" Then
                If ddlProcID.SelectedValue <> 0 Then
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR" Then doLoadDailyMTTRGraph(chartMTTR, ddlProcID.SelectedItem.Text)
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM WAITING TIME" Then doLoadDailyWTGraph(chartWT, ddlProcID.SelectedItem.Text)
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "LONG BM" Then doLoadDailyLBMGraph(chartLBM, ddlProcID.SelectedItem.Text)
                    'If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "RE-OCCURRING" Then doLoadDailyRBMGraph()
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUALITY BM" Then doLoadDailyQBMGraph(chartQBM, ddlProcID.SelectedItem.Text)
                    'If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR PER PERSON" Then doLoadDailyMTTRPPGraph()
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "CHANGE PARTS" Then doLoadDailyCPBMGraph(chartCP, ddlProcID.SelectedItem.Text)
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUANTITY BM" Then doLoadDailyQTYBMGraph(chartQTYBM, ddlProcID.SelectedItem.Text)
                    If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "AKAPEN BM" Then doLoadDailyAKAPENBMGraph(chartAKAPENBM, ddlProcID.SelectedItem.Text)
                    'If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM PER MACHINE" Then getBMRate()

                Else
                    Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
                    Dim chartList() As Chart = {chartALL1, chartALL2, chartALL3, chartALL4, chartALL5, chartALL6, chartALL7, chartALL8, chartALL9, chartALL10}
                    Dim iCtr As Integer = 0
                    For Each Proc As String In arrProc
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR" Then doLoadDailyMTTRGraph(chartList(iCtr), Proc)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM WAITING TIME" Then doLoadDailyWTGraph(chartList(iCtr), Proc)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "LONG BM" Then doLoadDailyLBMGraph(chartList(iCtr), Proc)
                        'If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "RE-OCCURRING" Then doLoadDailyRBMGraph()
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUALITY BM" Then doLoadDailyQBMGraph(chartList(iCtr), Proc)
                        'If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "MTTR PER PERSON" Then doLoadDailyMTTRPPGraph()
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "CHANGE PARTS" Then doLoadDailyCPBMGraph(chartList(iCtr), Proc)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "QUANTITY BM" Then doLoadDailyQTYBMGraph(chartList(iCtr), Proc)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "AKAPEN BM" Then doLoadDailyAKAPENBMGraph(chartList(iCtr), Proc)
                        If ddlReportType.SelectedValue = "0" Or ddlReportType.SelectedValue = "BM PER MACHINE" Then getBMRate()

                        chartList(iCtr).Visible = True
                        iCtr += 1
                    Next
                End If
            Else
            End If
        End If
    End Sub

    Private Sub generateWW()
        Dim newListItem As ListItem

        For i As Integer = 1 To 52
            newListItem = New ListItem(i.ToString, i.ToString)
            ddlWWFrom.Items.Add(newListItem)

        Next

        For x As Integer = 1 To 52
            newListItem = New ListItem(x.ToString, x.ToString)
            ddlWWTo.Items.Add(newListItem)

        Next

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
            ddlProcID.Items.Insert(0, New ListItem("ALL PROCESS", "0"))


        End If
    End Sub

    Private Sub getLocation()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)

                'Temporary remove this Query to include the EDS-CSP Process 02/04/2022
                'Using oCmd As New SqlCommand("SELECT REPLACE(REPLACE(LocName,'LSI1-2F','LSI1'),'LSI3-2F','LSI3') AS LocNameRep, LocName FROM Location WHERE Process='FL' ORDER BY LocName", oConn)

                Using oCmd As New SqlCommand("SELECT REPLACE(REPLACE(LocName,'LSI1-2F','LSI1'),'LSI3-2F','LSI3') AS LocNameRep, LocName FROM Location WHERE Process IN ('FL','EDS','CSP') ORDER BY LocName", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlLocID.DataSource = oCmd.ExecuteReader()
                    ddlLocID.DataTextField = "LocNameRep"
                    ddlLocID.DataValueField = "LocName"
                    ddlLocID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlLocID.Items.Insert(0, New ListItem("ALL LOCATION", "0"))
        End If
    End Sub

    Private Sub getPMCategory()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT PMCategoryID, PMCategory FROM PMCategory", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlPMCategory.DataSource = oCmd.ExecuteReader()
                    ddlPMCategory.DataTextField = "PMCategory"
                    ddlPMCategory.DataValueField = "PMCategoryID"
                    ddlPMCategory.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlPMCategory.SelectedValue = 1
        End If
    End Sub

    Protected Sub btnDLoadGenRPT_Click(sender As Object, e As EventArgs)
        DownloadControlIndecesReports()
    End Sub

    Private Function isNullChangeToZero(MyValue As String) As Integer
        If MyValue = "" Then
            Return 0
        Else
            Return CInt(MyValue)
        End If
    End Function

    Private Function isNullChangeNeg(MyValue As String) As Integer
        If MyValue = "" Or MyValue = "0" Then
            Return -1
        Else
            Return Convert.ToInt32(MyValue)
        End If
    End Function

    Private Sub DownloadControlIndecesReports()
        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")

        Dim targetTemplate As String = ""

        targetTemplate = "GraphIndices.xlsx"

        Dim wb As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/" & targetTemplate))
        Dim ws As ExcelWorksheet = wb.Worksheets.ActiveWorksheet
        Dim TemplatePath As String = Server.MapPath("~/Images/Pictures/")
        Dim Filename As String = ""

        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTR As String = "SELECT * FROM viewReportsFLMTTR Where YearRequested='2019'"
        Dim DC_MTTR As New SqlCommand(Sql_MTTR, oConn)
        Dim DR_MTTR = (DC_MTTR.ExecuteReader)

        Dim pathToResources As String = TemplatePath

        Do While DR_MTTR.Read
            ws.Cells("E79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString)
            ws.Cells("F79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString)
            ws.Cells("G79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString)
            ws.Cells("H79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString)
            ws.Cells("I79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_AUG").ToString)
            ws.Cells("J79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_SEP").ToString)
            ws.Cells("K79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_OCT").ToString)
            ws.Cells("L79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_NOV").ToString)
            ws.Cells("M79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_DEC").ToString)
            ws.Cells("N79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_JAN").ToString)
            ws.Cells("O79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_FEB").ToString)
            ws.Cells("P79").Value = isNullChangeToZero(DR_MTTR("LSI1_2F_MAR").ToString)

            ws.Cells("E80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_APR").ToString)
            ws.Cells("F80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_MAY").ToString)
            ws.Cells("G80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_JUN").ToString)
            ws.Cells("H80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_JUL").ToString)
            ws.Cells("I80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_AUG").ToString)
            ws.Cells("J80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_SEP").ToString)
            ws.Cells("K80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_OCT").ToString)
            ws.Cells("L80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_NOV").ToString)
            ws.Cells("M80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_DEC").ToString)
            ws.Cells("N80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_JAN").ToString)
            ws.Cells("O80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_FEB").ToString)
            ws.Cells("P80").Value = isNullChangeToZero(DR_MTTR("LSI2_1F2F_MAR").ToString)

            ws.Cells("E81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString)
            ws.Cells("F81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString)
            ws.Cells("G81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString)
            ws.Cells("H81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString)
            ws.Cells("I81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_AUG").ToString)
            ws.Cells("J81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_SEP").ToString)
            ws.Cells("K81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_OCT").ToString)
            ws.Cells("L81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_NOV").ToString)
            ws.Cells("M81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_DEC").ToString)
            ws.Cells("N81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_JAN").ToString)
            ws.Cells("O81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_FEB").ToString)
            ws.Cells("P81").Value = isNullChangeToZero(DR_MTTR("LSI2_3F_MAR").ToString)

            ws.Cells("E82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString)
            ws.Cells("F82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString)
            ws.Cells("G82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString)
            ws.Cells("H82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString)
            ws.Cells("I82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_AUG").ToString)
            ws.Cells("J82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_SEP").ToString)
            ws.Cells("K82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_OCT").ToString)
            ws.Cells("L82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_NOV").ToString)
            ws.Cells("M82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_DEC").ToString)
            ws.Cells("N82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_JAN").ToString)
            ws.Cells("O82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_FEB").ToString)
            ws.Cells("P82").Value = isNullChangeToZero(DR_MTTR("LSI3_2F_MAR").ToString)

        Loop
        oConn.Close()


        oConn.Open()
        Dim Sql_WT As String = "SELECT * FROM viewReportsFLWT Where YearRequested='2019'"
        Dim DC_WT As New SqlCommand(Sql_WT, oConn)
        Dim DR_WT = (DC_WT.ExecuteReader)

        Do While DR_WT.Read
            ws.Cells("E87").Value = isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString)
            ws.Cells("F87").Value = isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString)
            ws.Cells("G87").Value = isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString)
            ws.Cells("H87").Value = isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString)
            ws.Cells("I87").Value = isNullChangeToZero(DR_WT("LSI1_2F_AUG").ToString)
            ws.Cells("J87").Value = isNullChangeToZero(DR_WT("LSI1_2F_SEP").ToString)
            ws.Cells("K87").Value = isNullChangeToZero(DR_WT("LSI1_2F_OCT").ToString)
            ws.Cells("L87").Value = isNullChangeToZero(DR_WT("LSI1_2F_NOV").ToString)
            ws.Cells("M87").Value = isNullChangeToZero(DR_WT("LSI1_2F_DEC").ToString)
            ws.Cells("N87").Value = isNullChangeToZero(DR_WT("LSI1_2F_JAN").ToString)
            ws.Cells("O87").Value = isNullChangeToZero(DR_WT("LSI1_2F_FEB").ToString)
            ws.Cells("P87").Value = isNullChangeToZero(DR_WT("LSI1_2F_MAR").ToString)

            ws.Cells("E88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_APR").ToString)
            ws.Cells("F88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_MAY").ToString)
            ws.Cells("G88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_JUN").ToString)
            ws.Cells("H88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_JUL").ToString)
            ws.Cells("I88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_AUG").ToString)
            ws.Cells("J88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_SEP").ToString)
            ws.Cells("K88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_OCT").ToString)
            ws.Cells("L88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_NOV").ToString)
            ws.Cells("M88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_DEC").ToString)
            ws.Cells("N88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_JAN").ToString)
            ws.Cells("O88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_FEB").ToString)
            ws.Cells("P88").Value = isNullChangeToZero(DR_WT("LSI2_1F2F_MAR").ToString)

            ws.Cells("E89").Value = isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString)
            ws.Cells("F89").Value = isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString)
            ws.Cells("G89").Value = isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString)
            ws.Cells("H89").Value = isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString)
            ws.Cells("I89").Value = isNullChangeToZero(DR_WT("LSI2_3F_AUG").ToString)
            ws.Cells("J89").Value = isNullChangeToZero(DR_WT("LSI2_3F_SEP").ToString)
            ws.Cells("K89").Value = isNullChangeToZero(DR_WT("LSI2_3F_OCT").ToString)
            ws.Cells("L89").Value = isNullChangeToZero(DR_WT("LSI2_3F_NOV").ToString)
            ws.Cells("M89").Value = isNullChangeToZero(DR_WT("LSI2_3F_DEC").ToString)
            ws.Cells("N89").Value = isNullChangeToZero(DR_WT("LSI2_3F_JAN").ToString)
            ws.Cells("O89").Value = isNullChangeToZero(DR_WT("LSI2_3F_FEB").ToString)
            ws.Cells("P89").Value = isNullChangeToZero(DR_WT("LSI2_3F_MAR").ToString)

            ws.Cells("E90").Value = isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString)
            ws.Cells("F90").Value = isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString)
            ws.Cells("G90").Value = isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString)
            ws.Cells("H90").Value = isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString)
            ws.Cells("I90").Value = isNullChangeToZero(DR_WT("LSI3_2F_AUG").ToString)
            ws.Cells("J90").Value = isNullChangeToZero(DR_WT("LSI3_2F_SEP").ToString)
            ws.Cells("K90").Value = isNullChangeToZero(DR_WT("LSI3_2F_OCT").ToString)
            ws.Cells("L90").Value = isNullChangeToZero(DR_WT("LSI3_2F_NOV").ToString)
            ws.Cells("M90").Value = isNullChangeToZero(DR_WT("LSI3_2F_DEC").ToString)
            ws.Cells("N90").Value = isNullChangeToZero(DR_WT("LSI3_2F_JAN").ToString)
            ws.Cells("O90").Value = isNullChangeToZero(DR_WT("LSI3_2F_FEB").ToString)
            ws.Cells("P90").Value = isNullChangeToZero(DR_WT("LSI3_2F_MAR").ToString)
        Loop

        oConn.Close()

        oConn.Open()
        Dim Sql_LBM As String = "SELECT * FROM viewReportsFLLBM Where YearRequested='2019'"
        Dim DC_LBM As New SqlCommand(Sql_LBM, oConn)
        Dim DR_LBM = (DC_LBM.ExecuteReader)

        Do While DR_LBM.Read
            ws.Cells("E95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString)
            ws.Cells("F95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString)
            ws.Cells("G95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString)
            ws.Cells("H95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString)
            ws.Cells("I95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_AUG").ToString)
            ws.Cells("J95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_SEP").ToString)
            ws.Cells("K95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_OCT").ToString)
            ws.Cells("L95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_NOV").ToString)
            ws.Cells("M95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_DEC").ToString)
            ws.Cells("N95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_JAN").ToString)
            ws.Cells("O95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_FEB").ToString)
            ws.Cells("P95").Value = isNullChangeToZero(DR_LBM("LSI1_2F_MAR").ToString)

            ws.Cells("E96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_APR").ToString)
            ws.Cells("F96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_MAY").ToString)
            ws.Cells("G96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_JUN").ToString)
            ws.Cells("H96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_JUL").ToString)
            ws.Cells("I96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_AUG").ToString)
            ws.Cells("J96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_SEP").ToString)
            ws.Cells("K96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_OCT").ToString)
            ws.Cells("L96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_NOV").ToString)
            ws.Cells("M96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_DEC").ToString)
            ws.Cells("N96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_JAN").ToString)
            ws.Cells("O96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_FEB").ToString)
            ws.Cells("P96").Value = isNullChangeToZero(DR_LBM("LSI2_1F2F_MAR").ToString)

            ws.Cells("E97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString)
            ws.Cells("F97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString)
            ws.Cells("G97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString)
            ws.Cells("H97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString)
            ws.Cells("I97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_AUG").ToString)
            ws.Cells("J97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_SEP").ToString)
            ws.Cells("K97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_OCT").ToString)
            ws.Cells("L97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_NOV").ToString)
            ws.Cells("M97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_DEC").ToString)
            ws.Cells("N97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_JAN").ToString)
            ws.Cells("O97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_FEB").ToString)
            ws.Cells("P97").Value = isNullChangeToZero(DR_LBM("LSI2_3F_MAR").ToString)

            ws.Cells("E98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString)
            ws.Cells("F98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString)
            ws.Cells("G98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString)
            ws.Cells("H98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString)
            ws.Cells("I98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_AUG").ToString)
            ws.Cells("J98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_SEP").ToString)
            ws.Cells("K98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_OCT").ToString)
            ws.Cells("L98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_NOV").ToString)
            ws.Cells("M98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_DEC").ToString)
            ws.Cells("N98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_JAN").ToString)
            ws.Cells("O98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_FEB").ToString)
            ws.Cells("P98").Value = isNullChangeToZero(DR_LBM("LSI3_2F_MAR").ToString)
        Loop

        oConn.Close()

        oConn.Open()
        Dim Sql_RBM As String = "SELECT * FROM viewReportsFLRBM Where YearRequested='2019'"
        Dim DC_RBM As New SqlCommand(Sql_RBM, oConn)
        Dim DR_RBM = (DC_RBM.ExecuteReader)

        Do While DR_RBM.Read
            ws.Cells("E103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString)
            ws.Cells("F103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString)
            ws.Cells("G103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString)
            ws.Cells("H103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString)
            ws.Cells("I103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_AUG").ToString)
            ws.Cells("J103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_SEP").ToString)
            ws.Cells("K103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_OCT").ToString)
            ws.Cells("L103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_NOV").ToString)
            ws.Cells("M103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_DEC").ToString)
            ws.Cells("N103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_JAN").ToString)
            ws.Cells("O103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_FEB").ToString)
            ws.Cells("P103").Value = isNullChangeToZero(DR_RBM("LSI1_2F_MAR").ToString)

            ws.Cells("E104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_APR").ToString)
            ws.Cells("F104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_MAY").ToString)
            ws.Cells("G104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_JUN").ToString)
            ws.Cells("H104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_JUL").ToString)
            ws.Cells("I104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_AUG").ToString)
            ws.Cells("J104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_SEP").ToString)
            ws.Cells("K104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_OCT").ToString)
            ws.Cells("L104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_NOV").ToString)
            ws.Cells("M104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_DEC").ToString)
            ws.Cells("N104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_JAN").ToString)
            ws.Cells("O104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_FEB").ToString)
            ws.Cells("P104").Value = isNullChangeToZero(DR_RBM("LSI2_1F2F_MAR").ToString)

            ws.Cells("E105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString)
            ws.Cells("F105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString)
            ws.Cells("G105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString)
            ws.Cells("H105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString)
            ws.Cells("I105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_AUG").ToString)
            ws.Cells("J105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_SEP").ToString)
            ws.Cells("K105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_OCT").ToString)
            ws.Cells("L105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_NOV").ToString)
            ws.Cells("M105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_DEC").ToString)
            ws.Cells("N105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_JAN").ToString)
            ws.Cells("O105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_FEB").ToString)
            ws.Cells("P105").Value = isNullChangeToZero(DR_RBM("LSI2_3F_MAR").ToString)

            ws.Cells("E106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString)
            ws.Cells("F106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString)
            ws.Cells("G106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString)
            ws.Cells("H106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString)
            ws.Cells("I106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_AUG").ToString)
            ws.Cells("J106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_SEP").ToString)
            ws.Cells("K106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_OCT").ToString)
            ws.Cells("L106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_NOV").ToString)
            ws.Cells("M106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_DEC").ToString)
            ws.Cells("N106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_JAN").ToString)
            ws.Cells("O106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_FEB").ToString)
            ws.Cells("P106").Value = isNullChangeToZero(DR_RBM("LSI3_2F_MAR").ToString)
        Loop

        oConn.Close()

        oConn.Open()
        Dim Sql_QBM As String = "SELECT * FROM viewReportsFLQBM Where YearRequested='2019'"
        Dim DC_QBM As New SqlCommand(Sql_QBM, oConn)
        Dim DR_QBM = (DC_QBM.ExecuteReader)

        Do While DR_QBM.Read
            ws.Cells("E111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString)
            ws.Cells("F111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString)
            ws.Cells("G111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString)
            ws.Cells("H111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString)
            ws.Cells("I111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_AUG").ToString)
            ws.Cells("J111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_SEP").ToString)
            ws.Cells("K111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_OCT").ToString)
            ws.Cells("L111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_NOV").ToString)
            ws.Cells("M111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_DEC").ToString)
            ws.Cells("N111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_JAN").ToString)
            ws.Cells("O111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_FEB").ToString)
            ws.Cells("P111").Value = isNullChangeToZero(DR_QBM("LSI1_2F_MAR").ToString)

            ws.Cells("E112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_APR").ToString)
            ws.Cells("F112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_MAY").ToString)
            ws.Cells("G112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_JUN").ToString)
            ws.Cells("H112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_JUL").ToString)
            ws.Cells("I112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_AUG").ToString)
            ws.Cells("J112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_SEP").ToString)
            ws.Cells("K112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_OCT").ToString)
            ws.Cells("L112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_NOV").ToString)
            ws.Cells("M112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_DEC").ToString)
            ws.Cells("N112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_JAN").ToString)
            ws.Cells("O112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_FEB").ToString)
            ws.Cells("P112").Value = isNullChangeToZero(DR_QBM("LSI2_1F2F_MAR").ToString)

            ws.Cells("E113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString)
            ws.Cells("F113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString)
            ws.Cells("G113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString)
            ws.Cells("H113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString)
            ws.Cells("I113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_AUG").ToString)
            ws.Cells("J113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_SEP").ToString)
            ws.Cells("K113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_OCT").ToString)
            ws.Cells("L113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_NOV").ToString)
            ws.Cells("M113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_DEC").ToString)
            ws.Cells("N113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_JAN").ToString)
            ws.Cells("O113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_FEB").ToString)
            ws.Cells("P113").Value = isNullChangeToZero(DR_QBM("LSI2_3F_MAR").ToString)

            ws.Cells("E114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString)
            ws.Cells("F114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString)
            ws.Cells("G114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString)
            ws.Cells("H114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString)
            ws.Cells("I114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_AUG").ToString)
            ws.Cells("J114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_SEP").ToString)
            ws.Cells("K114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_OCT").ToString)
            ws.Cells("L114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_NOV").ToString)
            ws.Cells("M114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_DEC").ToString)
            ws.Cells("N114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_JAN").ToString)
            ws.Cells("O114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_FEB").ToString)
            ws.Cells("P114").Value = isNullChangeToZero(DR_QBM("LSI3_2F_MAR").ToString)
        Loop

        oConn.Close()


        ws.PrintOptions.BottomMargin = (0)
        ws.PrintOptions.LeftMargin = (0)
        ws.PrintOptions.TopMargin = (0)
        ws.PrintOptions.RightMargin = (0)
        ws.PrintOptions.FitToPage = False
        ws.PrintOptions.PaperType = PaperType.A4
        ws.PrintOptions.HorizontalCentered = True
        ws.PrintOptions.VerticalCentered = True
        ws.PrintOptions.Portrait = True

        Dim response As HttpResponse = Me.Response
        wb.Save(response, "ControlIndecesReports.xlsx")



    End Sub

    Private Sub doLoadWWMTTRPPGraph()
        Dim oConn As New SqlConnection
        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If
        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTRPP_LSI1_2F As String = "SELECT * FROM viewReportsWWFLMTTRPP WHERE Process='FL' AND Location='LSI1-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
        Dim DC_MTTRPP_LSI1_2F As New SqlCommand(Sql_MTTRPP_LSI1_2F, oConn)
        Dim DR_MTTRPP_LSI1_2F = (DC_MTTRPP_LSI1_2F.ExecuteReader)

        Do While DR_MTTRPP_LSI1_2F.Read
            Dim mySeries1 As String = DR_MTTRPP_LSI1_2F("RepairedByEnd").ToString & "-LSI1-2F" '& "-" & DR_MTTRPP_LSI1_2F("myDay").ToString

            If chartMTTRPP.Series.IndexOf(mySeries1) = -1 Then
                chartMTTRPP.Series.Add(mySeries1)
                'chartMTTRPP.Series(mySeries1).Color = Color.Blue
                chartMTTRPP.Series(mySeries1).ChartType = SeriesChartType.Column
                chartMTTRPP.Series(mySeries1).IsValueShownAsLabel = True
                chartMTTRPP.Series(mySeries1).IsVisibleInLegend = True
                chartMTTRPP.Series(mySeries1).Legend = "myLegend"

            End If

            chartMTTRPP.Series(mySeries1).Points.AddXY(DR_MTTRPP_LSI1_2F("WWNo"), isNullChangeToZero(DR_MTTRPP_LSI1_2F("BMTime").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTRPP_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLMTTRPP WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
        Dim DC_MTTRPP_LSI2_1F2F As New SqlCommand(Sql_MTTRPP_LSI2_1F2F, oConn)
        Dim DR_MTTRPP_LSI2_1F2F = (DC_MTTRPP_LSI2_1F2F.ExecuteReader)

        Do While DR_MTTRPP_LSI2_1F2F.Read
            'get ave of all bm per month
            Dim mySeries2 As String = DR_MTTRPP_LSI2_1F2F("RepairedByEnd").ToString & "-LSI2-1F2F" '& "-" & DR_MTTRPP_LSI2_1F2F("myDay").ToString
            If chartMTTRPP.Series.IndexOf(mySeries2) = -1 Then
                chartMTTRPP.Series.Add(mySeries2)
                'chartMTTRPP.Series(mySeries2).Color = Color.Orange
                chartMTTRPP.Series(mySeries2).ChartType = SeriesChartType.Column
                chartMTTRPP.Series(mySeries2).IsValueShownAsLabel = True
                chartMTTRPP.Series(mySeries2).IsVisibleInLegend = False
                chartMTTRPP.Series(mySeries2).Legend = "myLegend"
            End If
            chartMTTRPP.Series(mySeries2).Points.AddXY(DR_MTTRPP_LSI2_1F2F("WWNo"), isNullChangeToZero(DR_MTTRPP_LSI2_1F2F("BMTime").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTRPP_LSI2_3F As String = "SELECT * FROM viewReportsWWFLMTTRPP WHERE Process='FL' AND Location='LSI2-3F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
        Dim DC_MTTRPP_LSI2_3F As New SqlCommand(Sql_MTTRPP_LSI2_3F, oConn)
        Dim DR_MTTRPP_LSI2_3F = (DC_MTTRPP_LSI2_3F.ExecuteReader)

        Do While DR_MTTRPP_LSI2_3F.Read
            'get ave of all bm per month
            Dim mySeries3 As String = DR_MTTRPP_LSI2_3F("RepairedByEnd").ToString & "-LSI2-3F" '& "-" & DR_MTTRPP_LSI2_3F("myDay").ToString
            If chartMTTRPP.Series.IndexOf(mySeries3) = -1 Then
                chartMTTRPP.Series.Add(mySeries3)
                'chartMTTRPP.Series(mySeries3).Color = Color.Green
                chartMTTRPP.Series(mySeries3).ChartType = SeriesChartType.Column
                chartMTTRPP.Series(mySeries3).IsValueShownAsLabel = True
                chartMTTRPP.Series(mySeries3).IsVisibleInLegend = True
                chartMTTRPP.Series(mySeries3).Legend = "myLegend"
            End If

            chartMTTRPP.Series(mySeries3).Points.AddXY(DR_MTTRPP_LSI2_3F("WWNo"), isNullChangeToZero(DR_MTTRPP_LSI2_3F("BMTime").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTRPP_LSI3_2F As String = "SELECT * FROM viewReportsWWFLMTTRPP WHERE Process='FL' AND Location='LSI3-2F'"
        Dim DC_MTTRPP_LSI3_2F As New SqlCommand(Sql_MTTRPP_LSI3_2F, oConn)
        Dim DR_MTTRPP_LSI3_2F = (DC_MTTRPP_LSI3_2F.ExecuteReader)

        Do While DR_MTTRPP_LSI3_2F.Read
            'get ave of all bm per month
            Dim mySeries4 As String = DR_MTTRPP_LSI3_2F("RepairedByEnd").ToString & "-LSI3-2F" '& "-" & DR_MTTRPP_LSI3_2F("myDay").ToString
            If chartMTTRPP.Series.IndexOf(mySeries4) = -1 Then
                chartMTTRPP.Series.Add(mySeries4)
                'chartMTTRPP.Series(mySeries4).Color = Color.Yellow
                chartMTTRPP.Series(mySeries4).ChartType = SeriesChartType.Column
                chartMTTRPP.Series(mySeries4).IsValueShownAsLabel = True
                chartMTTRPP.Series(mySeries4).IsVisibleInLegend = True
                chartMTTRPP.Series(mySeries4).Legend = "myLegend"

            End If


            chartMTTRPP.Series(mySeries4).Points.AddXY(DR_MTTRPP_LSI3_2F("WWNo"), isNullChangeToZero(DR_MTTRPP_LSI3_2F("BMTime").ToString))
        Loop
        oConn.Close()

    End Sub

    Private Sub doLoadWWMTTRGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection
        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " WEEKLY MTTR TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 400
            End If


            .ChartAreas("ChartArea1").AxisX.Minimum = wwMin
            .ChartAreas("ChartArea1").AxisX.Maximum = wwMax

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With


        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_MTTR_LSI1_2F As String = "SELECT * FROM viewReportsWWFLMTTR WHERE Process='FL' AND Location='LSI1-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_MTTR_LSI1_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
				FROM dbo." & ProcName & "BMMaintenance AS a
				WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") 
				GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_MTTR_LSI1_2F As New SqlCommand(Sql_MTTR_LSI1_2F, oConn)
            Dim DR_MTTR_LSI1_2F = (DC_MTTR_LSI1_2F.ExecuteReader)

            Do While DR_MTTR_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(DR_MTTR_LSI1_2F("WWNo"), isNullChangeToZero(DR_MTTR_LSI1_2F("BMTime").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_MTTR_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLMTTR WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_MTTR_LSI2_1F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
				FROM dbo." & ProcName & "BMMaintenance AS a
				WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") 
				GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_MTTR_LSI2_1F As New SqlCommand(Sql_MTTR_LSI2_1F, oConn)
            Dim DR_MTTR_LSI2_1F = (DC_MTTR_LSI2_1F.ExecuteReader)

            Do While DR_MTTR_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(DR_MTTR_LSI2_1F("WWNo"), isNullChangeToZero(DR_MTTR_LSI2_1F("BMTime").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_MTTR_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLMTTR WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_MTTR_LSI2_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
				FROM dbo." & ProcName & "BMMaintenance AS a
				WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") 
				GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_MTTR_LSI2_2F As New SqlCommand(Sql_MTTR_LSI2_2F, oConn)
            Dim DR_MTTR_LSI2_2F = (DC_MTTR_LSI2_2F.ExecuteReader)

            Do While DR_MTTR_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(DR_MTTR_LSI2_2F("WWNo"), isNullChangeToZero(DR_MTTR_LSI2_2F("BMTime").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_MTTR_LSI2_3F As String = "SELECT * FROM viewReportsWWFLMTTR WHERE Process='FL' AND Location='LSI2-3F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_MTTR_LSI2_3F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
				FROM dbo." & ProcName & "BMMaintenance AS a
				WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") 
				GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_MTTR_LSI2_3F As New SqlCommand(Sql_MTTR_LSI2_3F, oConn)
            Dim DR_MTTR_LSI2_3F = (DC_MTTR_LSI2_3F.ExecuteReader)

            Do While DR_MTTR_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(DR_MTTR_LSI2_3F("WWNo"), isNullChangeToZero(DR_MTTR_LSI2_3F("BMTime").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_MTTR_LSI3_2F As String = "SELECT * FROM viewReportsWWFLMTTR WHERE Process='FL' AND Location='LSI3-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_MTTR_LSI3_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
				FROM dbo." & ProcName & "BMMaintenance AS a
				WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND Location='LSI3-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") 
				GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_MTTR_LSI3_2F As New SqlCommand(Sql_MTTR_LSI3_2F, oConn)
            Dim DR_MTTR_LSI3_2F = (DC_MTTR_LSI3_2F.ExecuteReader)

            Do While DR_MTTR_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(DR_MTTR_LSI3_2F("WWNo"), isNullChangeToZero(DR_MTTR_LSI3_2F("BMTime").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadDailyMTTRPPGraph()
        Dim oConn As New SqlConnection

        Dim critMonth As String = " AND myYear='" & Me.ddlYear.SelectedValue & "' AND myMonth='" & Me.ddlMonth.SelectedValue & "' "
        If ddlMonth.SelectedValue = 0 Then
            critMonth = " AND myYear='" & Me.ddlYear.SelectedValue & "' AND myMonth='" & DateTime.Now.Month & "' "
        End If


        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTRPP_LSI1_2F As String = "SELECT * FROM viewReportsDailyFLMTTRPP WHERE Process='FL' AND Location='LSI1-2F' " & critMonth
        Dim DC_MTTRPP_LSI1_2F As New SqlCommand(Sql_MTTRPP_LSI1_2F, oConn)
        Dim DR_MTTRPP_LSI1_2F = (DC_MTTRPP_LSI1_2F.ExecuteReader)

        'chartMTTR.ChartAreas("ChartArea1").AxisX

        Do While DR_MTTRPP_LSI1_2F.Read
            'get ave of all bm per month
            Dim mySeries1 As String = DR_MTTRPP_LSI1_2F("RepairedByEnd").ToString & "-LSI1-2F" '& "-" & DR_MTTRPP_LSI1_2F("myDay").ToString

            If chartMTTRPP.Series.IndexOf(mySeries1) = -1 Then
                chartMTTRPP.Series.Add(mySeries1)
                'chartMTTRPP.Series(mySeries1).Color = Color.Blue
                chartMTTRPP.Series(mySeries1).ChartType = SeriesChartType.Column
                chartMTTRPP.Series(mySeries1).IsValueShownAsLabel = True
                chartMTTRPP.Series(mySeries1).IsVisibleInLegend = True
                chartMTTRPP.Series(mySeries1).Legend = "myLegend"
                'chartMTTRPP.Series(mySeries1).XValueType = ChartValueType.Date
            End If



            chartMTTRPP.Series(mySeries1).Points.AddXY(DR_MTTRPP_LSI1_2F("myDay"), isNullChangeToZero(DR_MTTRPP_LSI1_2F("BMTime").ToString))
            'chartMTTRPP.Series(mySeries1).axis
            'chartMTTRPP.ChartAreas("ChartArea1").AxisY.CustomLabels.Add(DR_MTTRPP_LSI1_2F("myDay"), DR_MTTRPP_LSI1_2F("myDay"), DR_MTTRPP_LSI1_2F("RepairedByEnd").ToString, DR_MTTRPP_LSI1_2F("myDay"), LabelMarkStyle.LineSideMark)
            'chartMTTRPP.ChartAreas("ChartArea1").AxisX.CustomLabels(element).GridTicks = GridTickTypes.All

        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTRPP_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLMTTRPP WHERE Process='FL' AND Location='LSI2-1F2F'  " & critMonth
        Dim DC_MTTRPP_LSI2_1F2F As New SqlCommand(Sql_MTTRPP_LSI2_1F2F, oConn)
        Dim DR_MTTRPP_LSI2_1F2F = (DC_MTTRPP_LSI2_1F2F.ExecuteReader)

        Do While DR_MTTRPP_LSI2_1F2F.Read
            Dim mySeries2 As String = DR_MTTRPP_LSI2_1F2F("RepairedByEnd").ToString & "-LSI2-1F2F" '& "-" & DR_MTTRPP_LSI2_1F2F("myDay").ToString
            If chartMTTRPP.Series.IndexOf(mySeries2) = -1 Then
                chartMTTRPP.Series.Add(mySeries2)
                'chartMTTRPP.Series(mySeries2).Color = Color.Orange
                chartMTTRPP.Series(mySeries2).ChartType = SeriesChartType.Column
                chartMTTRPP.Series(mySeries2).IsValueShownAsLabel = True
                chartMTTRPP.Series(mySeries2).IsVisibleInLegend = False
                chartMTTRPP.Series(mySeries2).Legend = "myLegend"
            End If


            chartMTTRPP.Series(mySeries2).Points.AddXY(DR_MTTRPP_LSI2_1F2F("myDay"), isNullChangeToZero(DR_MTTRPP_LSI2_1F2F("BMTime").ToString))
            'chartMTTRPP.ChartAreas("ChartArea1").AxisX.CustomLabels.Add(DR_MTTRPP_LSI2_1F2F("myDay"), DR_MTTRPP_LSI2_1F2F("myDay"), DR_MTTRPP_LSI2_1F2F("RepairedByEnd").ToString, 1, LabelMarkStyle.None)
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTRPP_LSI2_3F As String = "Select * FROM viewReportsDailyFLMTTRPP WHERE Process='FL' AND Location='LSI2-3F' " & critMonth
        Dim DC_MTTRPP_LSI2_3F As New SqlCommand(Sql_MTTRPP_LSI2_3F, oConn)
        Dim DR_MTTRPP_LSI2_3F = (DC_MTTRPP_LSI2_3F.ExecuteReader)

        Do While DR_MTTRPP_LSI2_3F.Read
            Dim mySeries3 As String = DR_MTTRPP_LSI2_3F("RepairedByEnd").ToString & "-LSI2-3F" '& "-" & DR_MTTRPP_LSI2_3F("myDay").ToString
            If chartMTTRPP.Series.IndexOf(mySeries3) = -1 Then
                chartMTTRPP.Series.Add(mySeries3)
                'chartMTTRPP.Series(mySeries3).Color = Color.Green
                chartMTTRPP.Series(mySeries3).ChartType = SeriesChartType.Column
                chartMTTRPP.Series(mySeries3).IsValueShownAsLabel = True
                chartMTTRPP.Series(mySeries3).IsVisibleInLegend = True
                chartMTTRPP.Series(mySeries3).Legend = "myLegend"
            End If


            chartMTTRPP.Series(mySeries3).Points.AddXY(DR_MTTRPP_LSI2_3F("myDay"), isNullChangeToZero(DR_MTTRPP_LSI2_3F("BMTime").ToString))
            'chartMTTRPP.ChartAreas("ChartArea1").AxisX.CustomLabels.Add(DR_MTTRPP_LSI2_3F("myDay"), DR_MTTRPP_LSI2_3F("myDay"), DR_MTTRPP_LSI2_3F("RepairedByEnd").ToString, 1, LabelMarkStyle.None)
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTRPP_LSI3_2F As String = "SELECT * FROM viewReportsDailyFLMTTRPP WHERE Process='FL' AND Location='LSI3-2F' " & critMonth
        Dim DC_MTTRPP_LSI3_2F As New SqlCommand(Sql_MTTRPP_LSI3_2F, oConn)
        Dim DR_MTTRPP_LSI3_2F = (DC_MTTRPP_LSI3_2F.ExecuteReader)

        Do While DR_MTTRPP_LSI3_2F.Read
            'get ave of all bm per month
            Dim mySeries4 As String = DR_MTTRPP_LSI3_2F("RepairedByEnd").ToString & "-LSI3-2F" '& "-" & DR_MTTRPP_LSI3_2F("myDay").ToString
            If chartMTTRPP.Series.IndexOf(mySeries4) = -1 Then
                chartMTTRPP.Series.Add(mySeries4)
                'chartMTTRPP.Series(mySeries4).Color = Color.Yellow
                chartMTTRPP.Series(mySeries4).ChartType = SeriesChartType.Column
                chartMTTRPP.Series(mySeries4).IsValueShownAsLabel = True
                chartMTTRPP.Series(mySeries4).IsVisibleInLegend = True
                chartMTTRPP.Series(mySeries4).Legend = "myLegend"

            End If

            chartMTTRPP.Series(mySeries4).Points.AddXY(DR_MTTRPP_LSI3_2F("myDay"), isNullChangeToZero(DR_MTTRPP_LSI3_2F("BMTime").ToString))
            'chartMTTRPP.ChartAreas("ChartArea1").AxisX.CustomLabels.Add(DR_MTTRPP_LSI3_2F("myDay"), DR_MTTRPP_LSI3_2F("myDay"), DR_MTTRPP_LSI3_2F("RepairedByEnd").ToString, 1, LabelMarkStyle.None)
        Loop
        oConn.Close()


    End Sub

    Private Sub doLoadDailyMTTRGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        Dim critMonth As String = " AND EndOfRepair BETWEEN '" & tbxDateFrom.Text & " 6:00:00 AM' AND '" & Convert.ToDateTime(tbxDateTo.Text).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM' "


        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " DAILY MTTR TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "DAYS"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 400

            End If

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_MTTR_LSI1_2F As String = "SELECT * FROM viewReportsDailyFLMTTR WHERE Process='FL' AND Location='LSI1-2F' " & critMonth
            Dim Sql_MTTR_LSI1_2F As String = "SELECT DAY(EndOfRepair) AS myDay,MONTH(EndOfRepair) AS myMonth,Year(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair),MONTH(EndOfRepair),Year(EndOfRepair), Process, Location"
            Dim DC_MTTR_LSI1_2F As New SqlCommand(Sql_MTTR_LSI1_2F, oConn)
            Dim DR_MTTR_LSI1_2F = (DC_MTTR_LSI1_2F.ExecuteReader)

            'chartMTTR.ChartAreas("ChartArea1").AxisX

            Do While DR_MTTR_LSI1_2F.Read
                'get ave of all bm per month
                ChartName.Series("Series1").Points.AddXY(Convert.ToDateTime(DR_MTTR_LSI1_2F("myMonth") & "-" & DR_MTTR_LSI1_2F("myYear") & "-" & DR_MTTR_LSI1_2F("myDay")), isNullChangeToZero(DR_MTTR_LSI1_2F("BMTime").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_MTTR_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLMTTR WHERE Process='FL' AND Location='LSI2-1F2F'  " & critMonth
            Dim Sql_MTTR_LSI2_1F As String = "SELECT DAY(EndOfRepair) AS myDay,MONTH(EndOfRepair) AS myMonth,Year(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair),MONTH(EndOfRepair),Year(EndOfRepair), Process, Location"
            Dim DC_MTTR_LSI2_1F As New SqlCommand(Sql_MTTR_LSI2_1F, oConn)
            Dim DR_MTTR_LSI2_1F = (DC_MTTR_LSI2_1F.ExecuteReader)

            Do While DR_MTTR_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(Convert.ToDateTime(DR_MTTR_LSI2_1F("myMonth") & "-" & DR_MTTR_LSI2_1F("myYear") & "-" & DR_MTTR_LSI2_1F("myDay")), isNullChangeToZero(DR_MTTR_LSI2_1F("BMTime").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_MTTR_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLMTTR WHERE Process='FL' AND Location='LSI2-1F2F'  " & critMonth
            Dim Sql_MTTR_LSI2_2F As String = "SELECT DAY(EndOfRepair) AS myDay,MONTH(EndOfRepair) AS myMonth,Year(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair),MONTH(EndOfRepair),Year(EndOfRepair), Process, Location"
            Dim DC_MTTR_LSI2_2F As New SqlCommand(Sql_MTTR_LSI2_2F, oConn)
            Dim DR_MTTR_LSI2_2F = (DC_MTTR_LSI2_2F.ExecuteReader)

            Do While DR_MTTR_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(Convert.ToDateTime(DR_MTTR_LSI2_2F("myMonth") & "-" & DR_MTTR_LSI2_2F("myYear") & "-" & DR_MTTR_LSI2_2F("myDay")), isNullChangeToZero(DR_MTTR_LSI2_2F("BMTime").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_MTTR_LSI2_3F As String = "Select * FROM viewReportsDailyFLMTTR WHERE Process='FL' AND Location='LSI2-3F' " & critMonth
            Dim Sql_MTTR_LSI2_3F As String = "SELECT DAY(EndOfRepair) AS myDay,MONTH(EndOfRepair) AS myMonth,Year(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair),MONTH(EndOfRepair),Year(EndOfRepair), Process, Location"
            Dim DC_MTTR_LSI2_3F As New SqlCommand(Sql_MTTR_LSI2_3F, oConn)
            Dim DR_MTTR_LSI2_3F = (DC_MTTR_LSI2_3F.ExecuteReader)

            Do While DR_MTTR_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(Convert.ToDateTime(DR_MTTR_LSI2_3F("myMonth") & "-" & DR_MTTR_LSI2_3F("myYear") & "-" & DR_MTTR_LSI2_3F("myDay")), isNullChangeToZero(DR_MTTR_LSI2_3F("BMTime").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_MTTR_LSI3_2F As String = "SELECT * FROM viewReportsDailyFLMTTR WHERE Process='FL' AND Location='LSI3-2F' " & critMonth
            Dim Sql_MTTR_LSI3_2F As String = "SELECT DAY(EndOfRepair) AS myDay,MONTH(EndOfRepair) AS myMonth,Year(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI3-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair),MONTH(EndOfRepair),Year(EndOfRepair), Process, Location"
            Dim DC_MTTR_LSI3_2F As New SqlCommand(Sql_MTTR_LSI3_2F, oConn)
            Dim DR_MTTR_LSI3_2F = (DC_MTTR_LSI3_2F.ExecuteReader)

            Do While DR_MTTR_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(Convert.ToDateTime(DR_MTTR_LSI3_2F("myMonth") & "-" & DR_MTTR_LSI3_2F("myYear") & "-" & DR_MTTR_LSI3_2F("myDay")), isNullChangeToZero(DR_MTTR_LSI3_2F("BMTime").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadCPGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " MONTHLY CHANGE PARTS BM TRANSITION "
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 200

            End If


            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Then chartCP.Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then chartCP.Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then chartCP.Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then chartCP.Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then chartCP.Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If
        End With

        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim arrLocations() As String = {"LSI1-1F", "LSI1-2F", "LSI2-1F", "LSI2-2F", "LSI2-3F", "LSI3-2F"}

        'Dim Sql_CP As String = "SELECT * FROM viewReportsFLCP Where PROCESS='FL' AND myYear='2019'"
        Dim Sql_CP As String = "SELECT YEAR(EndOfRepair) AS myYear, Process
									,(SELECT LSValue1
																	FROM            dbo.LookupSettings
																	WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'CP')) AS LSI1_2F2017,
									 (SELECT        LSValue1
																	FROM            dbo.LookupSettings AS LookupSettings_3
																	WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'CP')) AS LSI2_1F2017,
																	(SELECT        LSValue1
																	FROM            dbo.LookupSettings AS LookupSettings_3
																	WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'CP')) AS LSI2_2F2017,
									 (SELECT        LSValue1
																	FROM            dbo.LookupSettings AS LookupSettings_2
																	WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'CP')) AS LSI2_3F2017,
									 (SELECT        LSValue1
																	FROM            dbo.LookupSettings AS LookupSettings_1
																	WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'CP')) AS LSI3_2F2017,
									 (SELECT        LSValue1
																	FROM            dbo.LookupSettings AS LookupSettings_4
																	WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'CP')) AS LSI1_2F2018,
									 (SELECT        LSValue1
																	FROM            dbo.LookupSettings AS LookupSettings_3
																	WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'CP')) AS LSI2_1F2018,
																	(SELECT        LSValue1
																	FROM            dbo.LookupSettings AS LookupSettings_3
																	WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'CP')) AS LSI2_2F2018,
									 (SELECT        LSValue1
																	FROM            dbo.LookupSettings AS LookupSettings_2
																	WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'CP')) AS LSI2_3F2018,
									 (SELECT        LSValue1
																	FROM            dbo.LookupSettings AS LookupSettings_1
																	WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'CP')) AS LSI3_2F2018 "

        For Each strLocation As String In arrLocations
            Dim iCtr As Integer = 0
            For Each strMonths As Integer In arrMonths
                Dim startDate As String = DateTime.Now.Year.ToString() & "-" & strMonths & "-01" & " 06:00:00 AM"
                Dim endDate As String = Convert.ToDateTime(strMonths & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(strMonths)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

                Sql_CP += " ,(SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty
									FROM dbo." & ProcName & "BMMaintenance AS b
									WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND b.Process=a.Process " & sqlCrit & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND Location='" & strLocation & "' AND year(EndOfRepair)=year(a.EndOfRepair) AND 
																((ChangePartsInsNewReworked1 <> '') OR
																(ChangePartsInsNewReworked2 <> '') OR
																(ChangePartsInsNewReworked3 <> '') OR
																(ChangePartsInsNewReworked4 <> '') OR
																(ChangePartsInsNewReworked5 <> ''))
																GROUP BY MONTH(EndOfRepair))  AS totalBMCount_" & strLocation.Replace("-", "") & "_" & arrMonthName(iCtr) & " "
                iCtr += 1
            Next
        Next


        Sql_CP += "From dbo." & ProcName & "BMMaintenance AS a
									WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' 
									GROUP BY YEAR(EndOfRepair), Process"
        Dim DC_CP As New SqlCommand(Sql_CP, oConn)
        Dim DR_CP = (DC_CP.ExecuteReader)

        Dim aveCP_LSI1_2F As Integer = 0
        Dim aveCP_LSI2_1F As Integer = 0
        Dim aveCP_LSI2_2F As Integer = 0
        Dim aveCP_LSI2_3F As Integer = 0
        Dim aveCP_LSI3_2F As Integer = 0


        Do While DR_CP.Read

            Dim tCP_2017 As Integer = isNullChangeToZero(DR_CP("LSI1_2F2017").ToString) + isNullChangeToZero(DR_CP("LSI2_1F2017").ToString) + isNullChangeToZero(DR_CP("LSI2_2F2017").ToString) + isNullChangeToZero(DR_CP("LSI2_3F2017").ToString) + isNullChangeToZero(DR_CP("LSI3_2F2017").ToString)
            Dim tCP_2018 As Integer = isNullChangeToZero(DR_CP("LSI1_2F2018").ToString) + isNullChangeToZero(DR_CP("LSI2_1F2018").ToString) + isNullChangeToZero(DR_CP("LSI2_2F2018").ToString) + isNullChangeToZero(DR_CP("LSI2_3F2018").ToString) + isNullChangeToZero(DR_CP("LSI3_2F2018").ToString)

            Dim tCP_APR As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString)
            Dim tCP_MAY As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString)
            Dim tCP_JUN As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString)
            Dim tCP_JUL As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUL").ToString)
            Dim tCP_AUG As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_AUG").ToString)
            Dim tCP_SEP As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_SEP").ToString)
            Dim tCP_OCT As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_OCT").ToString)
            Dim tCP_NOV As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_NOV").ToString)
            Dim tCP_DEC As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_DEC").ToString)
            Dim tCP_JAN As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JAN").ToString)
            Dim tCP_FEB As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_FEB").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_FEB").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_FEB").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_FEB").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_FEB").ToString)
            Dim tCP_MAR As Integer = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAR").ToString)

            If ddlLocID.SelectedValue <> "0" Then
                Dim fldStart As String = ""
                Dim fldStart2 As String = ""
                'If ddlLocID.SelectedValue = "LSI2-1F" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                '    fldStart = "LSI21F2F"
                '    fldStart2 = "LSI2_1F2F"
                'Else
                'Please revised darwin 
                '-------------------------------
                If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                    If ddlLocID.SelectedValue = "LSI1-1F" Then
                        fldStart = "LSI12F"
                        fldStart2 = "LSI1_2F"
                    Else
                        fldStart = ddlLocID.SelectedValue.Replace("-", "")
                        fldStart2 = ddlLocID.SelectedValue.Replace("-", "_")
                    End If
                Else
                    fldStart = ddlLocID.SelectedValue.Replace("-", "")
                    fldStart2 = ddlLocID.SelectedValue.Replace("-", "_")
                End If

                'End If
                tCP_2017 = isNullChangeToZero(DR_CP(fldStart2 & "2017").ToString)
                tCP_2018 = isNullChangeToZero(DR_CP(fldStart2 & "2018").ToString)

                tCP_APR = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_APR").ToString)
                tCP_MAY = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_MAY").ToString)
                tCP_JUN = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_JUN").ToString)
                tCP_JUL = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_JUL").ToString)
                tCP_AUG = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_AUG").ToString)
                tCP_SEP = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_SEP").ToString)
                tCP_OCT = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_OCT").ToString)
                tCP_NOV = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_NOV").ToString)
                tCP_DEC = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_DEC").ToString)
                tCP_JAN = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_JAN").ToString)
                tCP_FEB = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_FEB").ToString)
                tCP_MAR = isNullChangeToZero(DR_CP("totalBMCount_" & fldStart & "_MAR").ToString)

            End If


            Dim myMonth As String = DateTime.Now.Month.ToString

            Select Case (myMonth)
                Case "4"
                    aveCP_LSI1_2F = isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString)
                    aveCP_LSI2_1F = isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString)
                    aveCP_LSI2_2F = isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString)
                    aveCP_LSI2_3F = isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString)
                    aveCP_LSI3_2F = isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString)

                Case "5"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString)) / 2
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString)) / 2
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString)) / 2
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString)) / 2
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString)) / 2
                Case "6"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString)) / 3
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString)) / 3
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString)) / 3
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString)) / 3
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString)) / 3
                Case "7"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString)) / 4
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUL").ToString)) / 4
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUL").ToString)) / 4
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUL").ToString)) / 4
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUL").ToString)) / 4
                Case "8"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_AUG").ToString)) / 5
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_AUG").ToString)) / 5
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_AUG").ToString)) / 5
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_AUG").ToString)) / 5
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_AUG").ToString)) / 5
                Case "9"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_SEP").ToString)) / 6
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_SEP").ToString)) / 6
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_SEP").ToString)) / 6
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_SEP").ToString)) / 6
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_SEP").ToString)) / 6
                Case "10"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_OCT").ToString)) / 7
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_OCT").ToString)) / 7
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_OCT").ToString)) / 7
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_OCT").ToString)) / 7
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_OCT").ToString)) / 7
                Case "11"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_NOV").ToString)) / 8
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_NOV").ToString)) / 8
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_NOV").ToString)) / 8
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_NOV").ToString)) / 8
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_NOV").ToString)) / 8
                Case "12"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_DEC").ToString)) / 9
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_DEC").ToString)) / 9
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_DEC").ToString)) / 9
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_DEC").ToString)) / 9
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_DEC").ToString)) / 9
                Case "1"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JAN").ToString)) / 10
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JAN").ToString)) / 10
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JAN").ToString)) / 10
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JAN").ToString)) / 10
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JAN").ToString)) / 10
                Case "2"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_FEB").ToString)) / 11
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_FEB").ToString)) / 11
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_FEB").ToString)) / 11
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_FEB").ToString)) / 11
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_FEB").ToString)) / 11
                Case "3"
                    aveCP_LSI1_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI12F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_FEB").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI12F_MAR").ToString)) / 12
                    aveCP_LSI2_1F = (isNullChangeToZero(DR_CP("totalBMCount_LSI21F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_FEB").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI21F_MAR").ToString)) / 12
                    aveCP_LSI2_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI22F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_FEB").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI22F_MAR").ToString)) / 12
                    aveCP_LSI2_3F = (isNullChangeToZero(DR_CP("totalBMCount_LSI23F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_FEB").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI23F_MAR").ToString)) / 12
                    aveCP_LSI3_2F = (isNullChangeToZero(DR_CP("totalBMCount_LSI32F_APR").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAY").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JUL").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_AUG").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_SEP").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_OCT").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_NOV").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_DEC").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_JAN").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_FEB").ToString) + isNullChangeToZero(DR_CP("totalBMCount_LSI32F_MAR").ToString)) / 12
            End Select

            '---------------------------------------------------------
            If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_CP("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_CP("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveCP_LSI1_2F)
                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_CP("totalBMCount_LSI11F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With

                End If
            Else
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_CP("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_CP("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveCP_LSI1_2F)
                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_CP("totalBMCount_LSI12F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With

                End If
            End If


            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
                'Bar
                With ChartName
                    .Series("Series7").Points.AddXY("2017", isNullChangeNeg(DR_CP("LSI2_1F2017").ToString))
                    .Series("Series7").Points.AddXY("2018", isNullChangeNeg(DR_CP("LSI2_1F2018").ToString))
                    .Series("Series7").Points.AddXY("2019", aveCP_LSI2_1F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series7").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_CP("totalBMCount_LSI21F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                'Bar
                With ChartName
                    .Series("Series2").Points.AddXY("2017", isNullChangeNeg(DR_CP("LSI2_2F2017").ToString))
                    .Series("Series2").Points.AddXY("2018", isNullChangeNeg(DR_CP("LSI2_2F2018").ToString))
                    .Series("Series2").Points.AddXY("2019", aveCP_LSI2_1F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series2").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_CP("totalBMCount_LSI22F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
                'Bar
                With ChartName
                    .Series("Series3").Points.AddXY("2017", isNullChangeNeg(DR_CP("LSI2_3F2017").ToString))
                    .Series("Series3").Points.AddXY("2018", isNullChangeNeg(DR_CP("LSI2_3F2018").ToString))
                    .Series("Series3").Points.AddXY("2019", aveCP_LSI2_3F)
                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series3").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_CP("totalBMCount_LSI23F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
                'Bar
                With ChartName
                    chartCP.Series("Series4").Points.AddXY("2017", isNullChangeNeg(DR_CP("LSI3_2F2017").ToString))
                    chartCP.Series("Series4").Points.AddXY("2018", isNullChangeNeg(DR_CP("LSI3_2F2018").ToString))
                    chartCP.Series("Series4").Points.AddXY("2019", aveCP_LSI3_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series4").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_CP("totalBMCount_LSI32F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Then
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", If(tCP_2017 >= 5, (tCP_2017 / 5), -1))
                    .Series("Series6").Points.AddXY("2018", If(tCP_2018 >= 5, (tCP_2018 / 5), -1))
                    .Series("Series6").Points.AddXY("2019", ((aveCP_LSI1_2F + aveCP_LSI2_1F + aveCP_LSI2_2F + aveCP_LSI2_3F + aveCP_LSI3_2F) / 5))
                    .Series("Series6").Points.AddXY("APR", If(tCP_APR >= 5, (tCP_APR / 5), -1))
                    .Series("Series6").Points.AddXY("MAY", If(tCP_MAY >= 5, (tCP_MAY / 5), -1))
                    .Series("Series6").Points.AddXY("JUN", If(tCP_JUN >= 5, (tCP_JUN / 5), -1))
                    .Series("Series6").Points.AddXY("JUL", If(tCP_JUL >= 5, (tCP_JUL / 5), -1))
                    .Series("Series6").Points.AddXY("AUG", If(tCP_AUG >= 5, (tCP_AUG / 5), -1))
                    .Series("Series6").Points.AddXY("SEP", If(tCP_SEP >= 5, (tCP_SEP / 5), -1))
                    .Series("Series6").Points.AddXY("OCT", If(tCP_OCT >= 5, (tCP_OCT / 5), -1))
                    .Series("Series6").Points.AddXY("NOV", If(tCP_NOV >= 5, (tCP_NOV / 5), -1))
                    .Series("Series6").Points.AddXY("DEC", If(tCP_DEC >= 5, (tCP_DEC / 5), -1))
                    .Series("Series6").Points.AddXY("JAN", If(tCP_JAN >= 5, (tCP_JAN / 5), -1))
                    .Series("Series6").Points.AddXY("FEB", If(tCP_FEB >= 5, (tCP_FEB / 5), -1))
                    .Series("Series6").Points.AddXY("MAR", If(tCP_MAR >= 5, (tCP_MAR / 5), -1))

                End With

            Else
                Dim myAve As Integer = 0
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    myAve = aveCP_LSI1_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-1F" Then
                    myAve = aveCP_LSI2_1F
                ElseIf ddlLocID.SelectedValue = "LSI2-2F" Then
                    myAve = aveCP_LSI2_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-3F" Then
                    myAve = aveCP_LSI2_3F
                ElseIf ddlLocID.SelectedValue = "LSI3-2F" Then
                    myAve = aveCP_LSI3_2F
                End If
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", tCP_2017)
                    .Series("Series6").Points.AddXY("2018", tCP_2018)
                    .Series("Series6").Points.AddXY("2019", myAve)
                    .Series("Series6").Points.AddXY("APR", tCP_APR)
                    .Series("Series6").Points.AddXY("MAY", tCP_MAY)
                    .Series("Series6").Points.AddXY("JUN", tCP_JUN)
                    .Series("Series6").Points.AddXY("JUL", tCP_JUL)
                    .Series("Series6").Points.AddXY("AUG", tCP_AUG)
                    .Series("Series6").Points.AddXY("SEP", tCP_SEP)
                    .Series("Series6").Points.AddXY("OCT", tCP_OCT)
                    .Series("Series6").Points.AddXY("NOV", tCP_NOV)
                    .Series("Series6").Points.AddXY("DEC", tCP_DEC)
                    .Series("Series6").Points.AddXY("JAN", tCP_JAN)
                    .Series("Series6").Points.AddXY("FEB", tCP_FEB)
                    .Series("Series6").Points.AddXY("MAR", tCP_MAR)

                End With

            End If

        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_CP_Target As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='TARGET' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='CP'"
        Dim DC_CP_Target As New SqlCommand(Sql_CP_Target, oConn)
        Dim DR_CP_Target = (DC_CP_Target.ExecuteReader)


        Do While DR_CP_Target.Read
            'Line
            ChartName.Series("Series5").Points.AddXY(DR_CP_Target("LSOption1").ToString, isNullChangeNeg(DR_CP_Target("LSValue1").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_CP_Action As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='ACTION LINE' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='CP'"
        Dim DC_CP_Action As New SqlCommand(Sql_CP_Action, oConn)
        Dim DR_CP_Action = (DC_CP_Action.ExecuteReader)


        Do While DR_CP_Action.Read
            'Line
            ChartName.Series("Series8").Points.AddXY(DR_CP_Action("LSOption1").ToString, isNullChangeNeg(DR_CP_Action("LSValue1").ToString))
        Loop
        oConn.Close()

        ChartName.Series("Series6").SmartLabelStyle.CalloutLineAnchorCapStyle = LineAnchorCapStyle.None

        If ChartName.Series("Series1").Points.Count = 0 And ChartName.Series("Series7").Points.Count = 0 And ChartName.Series("Series2").Points.Count = 0 And ChartName.Series("Series3").Points.Count = 0 And ChartName.Series("Series4").Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadQtyBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If
        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        If cbIsINSPNPMRelated.Checked = True Then
            sqlCrit += "AND BMINSPN='PM Related' "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " MONTHLY QUANTITY BM TRANSITION "
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                If ddlPMEE.SelectedItem.Text = "EE" Then
                    .ChartAreas("ChartArea1").AxisY.Maximum = 300
                Else
                    .ChartAreas("ChartArea1").AxisY.Maximum = 1000
                End If


            End If


            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If
        End With

        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim arrLocations() As String = {"LSI1-1F", "LSI1-2F", "LSI2-1F", "LSI2-2F", "LSI2-3F", "LSI3-2F"}

        'Dim Sql_QTYBM As String = "SELECT * FROM viewReportsFLQBM Where YearRequested='2019'"
        Dim Sql_QTYBM As String = "SELECT        YEAR(EndOfRepair) AS YearRequested, Process,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI1_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI2_1F2017,
							   (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI2_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI2_3F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI3_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_4
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI1_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI2_1F2018,
							   (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI2_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI2_3F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI3_2F2018 "

        For Each strLocation As String In arrLocations
            Dim iCtr As Integer = 0
            For Each strMonths As Integer In arrMonths
                Dim startDate As String = DateTime.Now.Year.ToString() & "-" & strMonths & "-01" & " 06:00:00 AM"
                Dim endDate As String = Convert.ToDateTime(strMonths & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(strMonths)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

                Sql_QTYBM += " ,(SELECT COUNT(bmID) AS QtyBM
							   FROM dbo." & ProcName & "BMMaintenance AS b
							   WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND b.Process=a.Process " & sqlCrit & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(a.EndOfRepair) = YEAR(EndOfRepair)) AND (Location = '" & strLocation & "')) AS " & strLocation.Replace("-", "_") & "_" & arrMonthName(iCtr) & " "
                iCtr += 1
            Next
        Next

        Sql_QTYBM += " From dbo." & ProcName & "BMMaintenance AS a
				WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' 
				GROUP BY YEAR(EndOfRepair), Process"
        Dim DC_QBM As New SqlCommand(Sql_QTYBM, oConn)
        Dim DR_QtyBM = (DC_QBM.ExecuteReader)

        Dim aveQtyBM_LSI1_2F As Integer = 0
        Dim aveQtyBM_LSI2_1F As Integer = 0
        Dim aveQtyBM_LSI2_2F As Integer = 0
        Dim aveQtyBM_LSI2_3F As Integer = 0
        Dim aveQtyBM_LSI3_2F As Integer = 0


        Do While DR_QtyBM.Read

            Dim tQtyBM_2017 As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F2017").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F2017").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F2017").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F2017").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F2017").ToString)
            Dim tQtyBM_2018 As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F2018").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F2018").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F2018").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F2018").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F2018").ToString)

            Dim tQtyBM_APR As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString)
            Dim tQtyBM_MAY As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString)
            Dim tQtyBM_JUN As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString)
            Dim tQtyBM_JUL As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUL").ToString)
            Dim tQtyBM_AUG As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_AUG").ToString)
            Dim tQtyBM_SEP As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_SEP").ToString)
            Dim tQtyBM_OCT As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_OCT").ToString)
            Dim tQtyBM_NOV As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_NOV").ToString)
            Dim tQtyBM_DEC As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_DEC").ToString)
            Dim tQtyBM_JAN As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JAN").ToString)
            Dim tQtyBM_FEB As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_FEB").ToString)
            Dim tQtyBM_MAR As Integer = isNullChangeToZero(DR_QtyBM("LSI1_2F_MAR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAR").ToString)


            If ddlLocID.SelectedValue <> "0" Then

                Dim fldStart As String = ""
                'If ddlLocID.SelectedValue = "LSI2-1F" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                '    fldStart = "LSI2_1F2F"
                'Else
                'Please revised darwin 
                '-------------------------------
                If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                    If ddlLocID.SelectedValue = "LSI1-1F" Then
                        fldStart = "LSI1_2F"
                    Else
                        fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                    End If
                Else
                    fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                End If
                'End If

                tQtyBM_2017 = isNullChangeToZero(DR_QtyBM(fldStart & "2017").ToString)
                tQtyBM_2018 = isNullChangeToZero(DR_QtyBM(fldStart & "2018").ToString)

                tQtyBM_APR = isNullChangeToZero(DR_QtyBM(fldStart & "_APR").ToString)
                tQtyBM_MAY = isNullChangeToZero(DR_QtyBM(fldStart & "_MAY").ToString)
                tQtyBM_JUN = isNullChangeToZero(DR_QtyBM(fldStart & "_JUN").ToString)
                tQtyBM_JUL = isNullChangeToZero(DR_QtyBM(fldStart & "_JUL").ToString)
                tQtyBM_AUG = isNullChangeToZero(DR_QtyBM(fldStart & "_AUG").ToString)
                tQtyBM_SEP = isNullChangeToZero(DR_QtyBM(fldStart & "_SEP").ToString)
                tQtyBM_OCT = isNullChangeToZero(DR_QtyBM(fldStart & "_OCT").ToString)
                tQtyBM_NOV = isNullChangeToZero(DR_QtyBM(fldStart & "_NOV").ToString)
                tQtyBM_DEC = isNullChangeToZero(DR_QtyBM(fldStart & "_DEC").ToString)
                tQtyBM_JAN = isNullChangeToZero(DR_QtyBM(fldStart & "_JAN").ToString)
                tQtyBM_FEB = isNullChangeToZero(DR_QtyBM(fldStart & "_FEB").ToString)
                tQtyBM_MAR = isNullChangeToZero(DR_QtyBM(fldStart & "_MAR").ToString)

            End If

            Dim myMonth As String = DateTime.Now.Month.ToString

            Select Case (myMonth)
                Case "4"
                    aveQtyBM_LSI1_2F = isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString)
                    aveQtyBM_LSI2_1F = isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString)
                    aveQtyBM_LSI2_2F = isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString)
                    aveQtyBM_LSI2_3F = isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString)
                    aveQtyBM_LSI3_2F = isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString)

                Case "5"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString)) / 2
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString)) / 2
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString)) / 2
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString)) / 2
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString)) / 2
                Case "6"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString)) / 3
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString)) / 3
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString)) / 3
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString)) / 3
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString)) / 3
                Case "7"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString)) / 4
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUL").ToString)) / 4
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUL").ToString)) / 4
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUL").ToString)) / 4
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUL").ToString)) / 4
                Case "8"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_AUG").ToString)) / 5
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_AUG").ToString)) / 5
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_AUG").ToString)) / 5
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_AUG").ToString)) / 5
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_AUG").ToString)) / 5
                Case "9"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_SEP").ToString)) / 6
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_SEP").ToString)) / 6
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_SEP").ToString)) / 6
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_SEP").ToString)) / 6
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_SEP").ToString)) / 6
                Case "10"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_OCT").ToString)) / 7
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_OCT").ToString)) / 7
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_OCT").ToString)) / 7
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_OCT").ToString)) / 7
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_OCT").ToString)) / 7
                Case "11"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_NOV").ToString)) / 8
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_NOV").ToString)) / 8
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_NOV").ToString)) / 8
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_NOV").ToString)) / 8
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_NOV").ToString)) / 8
                Case "12"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_DEC").ToString)) / 9
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_DEC").ToString)) / 9
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_DEC").ToString)) / 9
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_DEC").ToString)) / 9
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_DEC").ToString)) / 9
                Case "1"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JAN").ToString)) / 10
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JAN").ToString)) / 10
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JAN").ToString)) / 10
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JAN").ToString)) / 10
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JAN").ToString)) / 10
                Case "2"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_FEB").ToString)) / 11
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_FEB").ToString)) / 11
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_FEB").ToString)) / 11
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_FEB").ToString)) / 11
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_FEB").ToString)) / 11
                Case "3"
                    aveQtyBM_LSI1_2F = (isNullChangeToZero(DR_QtyBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_QtyBM("LSI1_2F_MAR").ToString)) / 12
                    aveQtyBM_LSI2_1F = (isNullChangeToZero(DR_QtyBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_1F_MAR").ToString)) / 12
                    aveQtyBM_LSI2_2F = (isNullChangeToZero(DR_QtyBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_2F_MAR").ToString)) / 12
                    aveQtyBM_LSI2_3F = (isNullChangeToZero(DR_QtyBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_QtyBM("LSI2_3F_MAR").ToString)) / 12
                    aveQtyBM_LSI3_2F = (isNullChangeToZero(DR_QtyBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_FEB").ToString) + isNullChangeToZero(DR_QtyBM("LSI3_2F_MAR").ToString)) / 12
            End Select

            '---------------------------------------------------------
            If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_QtyBM("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_QtyBM("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveQtyBM_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QtyBM("LSI1_1F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With
                End If
            Else
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_QtyBM("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_QtyBM("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveQtyBM_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QtyBM("LSI1_2F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With
                End If
            End If


            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
                'Bar
                With ChartName
                    .Series("Series7").Points.AddXY("2017", isNullChangeNeg(DR_QtyBM("LSI2_1F2017").ToString))
                    .Series("Series7").Points.AddXY("2018", isNullChangeNeg(DR_QtyBM("LSI2_1F2018").ToString))
                    .Series("Series7").Points.AddXY("2019", aveQtyBM_LSI2_1F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series7").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QtyBM("LSI2_1F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With
            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                'Bar
                With ChartName
                    .Series("Series2").Points.AddXY("2017", isNullChangeNeg(DR_QtyBM("LSI2_2F2017").ToString))
                    .Series("Series2").Points.AddXY("2018", isNullChangeNeg(DR_QtyBM("LSI2_2F2018").ToString))
                    .Series("Series2").Points.AddXY("2019", aveQtyBM_LSI2_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series2").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QtyBM("LSI2_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With
            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
                'Bar
                With ChartName
                    .Series("Series3").Points.AddXY("2017", isNullChangeNeg(DR_QtyBM("LSI2_3F2017").ToString))
                    .Series("Series3").Points.AddXY("2018", isNullChangeNeg(DR_QtyBM("LSI2_3F2018").ToString))
                    .Series("Series3").Points.AddXY("2019", aveQtyBM_LSI2_3F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series3").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QtyBM("LSI2_3F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
                'Bar
                With ChartName
                    .Series("Series4").Points.AddXY("2017", isNullChangeNeg(DR_QtyBM("LSI3_2F2017").ToString))
                    .Series("Series4").Points.AddXY("2018", isNullChangeNeg(DR_QtyBM("LSI3_2F2018").ToString))
                    .Series("Series4").Points.AddXY("2019", aveQtyBM_LSI3_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series4").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QtyBM("LSI3_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next

                End With
            End If

            If ddlLocID.SelectedValue = "0" Then
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", If(tQtyBM_2017 >= 5, (tQtyBM_2017 / 5), -1))
                    .Series("Series6").Points.AddXY("2018", If(tQtyBM_2018 >= 5, (tQtyBM_2018 / 5), -1))
                    .Series("Series6").Points.AddXY("2019", ((aveQtyBM_LSI1_2F + aveQtyBM_LSI2_1F + aveQtyBM_LSI2_2F + aveQtyBM_LSI2_3F + aveQtyBM_LSI3_2F) / 5))
                    .Series("Series6").Points.AddXY("APR", If(tQtyBM_APR >= 5, (tQtyBM_APR / 5), -1))
                    .Series("Series6").Points.AddXY("MAY", If(tQtyBM_MAY >= 5, (tQtyBM_MAY / 5), -1))
                    .Series("Series6").Points.AddXY("JUN", If(tQtyBM_JUN >= 5, (tQtyBM_JUN / 5), -1))
                    .Series("Series6").Points.AddXY("JUL", If(tQtyBM_JUL >= 5, (tQtyBM_JUL / 5), -1))
                    .Series("Series6").Points.AddXY("AUG", If(tQtyBM_AUG >= 5, (tQtyBM_AUG / 5), -1))
                    .Series("Series6").Points.AddXY("SEP", If(tQtyBM_SEP >= 5, (tQtyBM_SEP / 5), -1))
                    .Series("Series6").Points.AddXY("OCT", If(tQtyBM_OCT >= 5, (tQtyBM_OCT / 5), -1))
                    .Series("Series6").Points.AddXY("NOV", If(tQtyBM_NOV >= 5, (tQtyBM_NOV / 5), -1))
                    .Series("Series6").Points.AddXY("DEC", If(tQtyBM_DEC >= 5, (tQtyBM_DEC / 5), -1))
                    .Series("Series6").Points.AddXY("JAN", If(tQtyBM_JAN >= 5, (tQtyBM_JAN / 5), -1))
                    .Series("Series6").Points.AddXY("FEB", If(tQtyBM_FEB >= 5, (tQtyBM_FEB / 5), -1))
                    .Series("Series6").Points.AddXY("MAR", If(tQtyBM_MAR >= 5, (tQtyBM_MAR / 5), -1))
                End With
            Else
                Dim myAve As Integer = 0
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    myAve = aveQtyBM_LSI1_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-1F" Then
                    myAve = aveQtyBM_LSI2_1F
                ElseIf ddlLocID.SelectedValue = "LSI2-2F" Then
                    myAve = aveQtyBM_LSI2_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-3F" Then
                    myAve = aveQtyBM_LSI2_3F
                ElseIf ddlLocID.SelectedValue = "LSI3-2F" Then
                    myAve = aveQtyBM_LSI3_2F
                End If
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", tQtyBM_2017)
                    .Series("Series6").Points.AddXY("2018", tQtyBM_2018)
                    .Series("Series6").Points.AddXY("2019", myAve)
                    .Series("Series6").Points.AddXY("APR", tQtyBM_APR)
                    .Series("Series6").Points.AddXY("MAY", tQtyBM_MAY)
                    .Series("Series6").Points.AddXY("JUN", tQtyBM_JUN)
                    .Series("Series6").Points.AddXY("JUL", tQtyBM_JUL)
                    .Series("Series6").Points.AddXY("AUG", tQtyBM_AUG)
                    .Series("Series6").Points.AddXY("SEP", tQtyBM_SEP)
                    .Series("Series6").Points.AddXY("OCT", tQtyBM_OCT)
                    .Series("Series6").Points.AddXY("NOV", tQtyBM_NOV)
                    .Series("Series6").Points.AddXY("DEC", tQtyBM_DEC)
                    .Series("Series6").Points.AddXY("JAN", tQtyBM_JAN)
                    .Series("Series6").Points.AddXY("FEB", tQtyBM_FEB)
                    .Series("Series6").Points.AddXY("MAR", tQtyBM_MAR)
                End With


            End If

        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_QTYBM_Target As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='TARGET' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='QTYBM'"
        Dim DC_QBM_Target As New SqlCommand(Sql_QTYBM_Target, oConn)
        Dim DR_QtyBM_Target = (DC_QBM_Target.ExecuteReader)


        Do While DR_QtyBM_Target.Read
            'Line
            ChartName.Series("Series5").Points.AddXY(DR_QtyBM_Target("LSOption1").ToString, isNullChangeNeg(DR_QtyBM_Target("LSValue1").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_QTYBM_Action As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='ACTION LINE' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='QTYBM'"
        Dim DC_QBM_Action As New SqlCommand(Sql_QTYBM_Action, oConn)
        Dim DR_QtyBM_Action = (DC_QBM_Action.ExecuteReader)


        Do While DR_QtyBM_Action.Read
            'Line
            ChartName.Series("Series8").Points.AddXY(DR_QtyBM_Action("LSOption1").ToString, isNullChangeNeg(DR_QtyBM_Action("LSValue1").ToString))
        Loop
        oConn.Close()

        ChartName.Series("Series6").SmartLabelStyle.CalloutLineAnchorCapStyle = LineAnchorCapStyle.None

        If ChartName.Series("Series1").Points.Count = 0 And ChartName.Series("Series7").Points.Count = 0 And ChartName.Series("Series2").Points.Count = 0 And ChartName.Series("Series3").Points.Count = 0 And ChartName.Series("Series4").Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub doLoadAKAPENBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If
        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName

            .Titles("titleALL").Text = ProcName & " MONTHLY AKAPEN BM TRANSITION "
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 200
            End If


            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If
        End With

        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim arrLocations() As String = {"LSI1-1F", "LSI1-2F", "LSI2-1F", "LSI2-2F", "LSI2-3F", "LSI3-2F"}

        'Dim Sql_AKAPENBM As String = "SELECT * FROM viewReportsFLQBM Where YearRequested='2019'"
        Dim Sql_AKAPENBM As String = "SELECT        YEAR(EndOfRepair) AS YearRequested, Process,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI1_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI2_1F2017,
							   (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI2_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI2_3F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI3_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_4
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI1_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI2_1F2018,
							   (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI2_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI2_3F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI3_2F2018 "

        For Each strLocation As String In arrLocations
            Dim iCtr As Integer = 0
            For Each strMonths As Integer In arrMonths
                Dim startDate As String = DateTime.Now.Year.ToString() & "-" & strMonths & "-01" & " 06:00:00 AM"
                Dim endDate As String = Convert.ToDateTime(strMonths & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(strMonths)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

                Sql_AKAPENBM += " ,(SELECT COUNT(bmID) AS QtyBM
							   FROM dbo." & ProcName & "BMMaintenance AS b
							   WHERE b.AccreditorRemarks <> '' AND BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND b.Process=a.Process " & sqlCrit & " AND (BMStatusID IN (14)) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(a.EndOfRepair) = YEAR(EndOfRepair)) AND (Location = '" & strLocation & "')) AS " & strLocation.Replace("-", "_") & "_" & arrMonthName(iCtr) & " "
                iCtr += 1
            Next
        Next
        Sql_AKAPENBM += " From dbo." & ProcName & "BMMaintenance AS a
				Where a.AccreditorRemarks <> '' AND BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process ='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "'
				Group BY YEAR(EndOfRepair), Process"
        Dim DC_AKAPENBM As New SqlCommand(Sql_AKAPENBM, oConn)
        Dim DR_AKAPENBM = (DC_AKAPENBM.ExecuteReader)

        Dim aveAKAPENBM_LSI1_2F As Integer = 0
        Dim aveAKAPENBM_LSI2_1F As Integer = 0
        Dim aveAKAPENBM_LSI2_2F As Integer = 0
        Dim aveAKAPENBM_LSI2_3F As Integer = 0
        Dim aveAKAPENBM_LSI3_2F As Integer = 0


        Do While DR_AKAPENBM.Read

            Dim tAKAPENBM_2017 As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F2017").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F2017").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F2017").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F2017").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F2017").ToString)
            Dim tAKAPENBM_2018 As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F2018").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F2018").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F2018").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F2018").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F2018").ToString)

            Dim tAKAPENBM_APR As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString)
            Dim tAKAPENBM_MAY As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString)
            Dim tAKAPENBM_JUN As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString)
            Dim tAKAPENBM_JUL As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUL").ToString)
            Dim tAKAPENBM_AUG As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_AUG").ToString)
            Dim tAKAPENBM_SEP As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_SEP").ToString)
            Dim tAKAPENBM_OCT As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_OCT").ToString)
            Dim tAKAPENBM_NOV As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_NOV").ToString)
            Dim tAKAPENBM_DEC As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_DEC").ToString)
            Dim tAKAPENBM_JAN As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JAN").ToString)
            Dim tAKAPENBM_FEB As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_FEB").ToString)
            Dim tAKAPENBM_MAR As Integer = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAR").ToString)


            If ddlLocID.SelectedValue <> "0" Then

                Dim fldStart As String = ""
                'If ddlLocID.SelectedValue = "LSI2-1F" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                '    fldStart = "LSI2_1F2F"
                'Else
                'Please revised darwin 
                '-------------------------------
                If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                    If ddlLocID.SelectedValue = "LSI1-1F" Then
                        fldStart = "LSI1_2F"
                    Else
                        fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                    End If
                Else
                    fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                End If
                'End If

                tAKAPENBM_2017 = isNullChangeToZero(DR_AKAPENBM(fldStart & "2017").ToString)
                tAKAPENBM_2018 = isNullChangeToZero(DR_AKAPENBM(fldStart & "2018").ToString)

                tAKAPENBM_APR = isNullChangeToZero(DR_AKAPENBM(fldStart & "_APR").ToString)
                tAKAPENBM_MAY = isNullChangeToZero(DR_AKAPENBM(fldStart & "_MAY").ToString)
                tAKAPENBM_JUN = isNullChangeToZero(DR_AKAPENBM(fldStart & "_JUN").ToString)
                tAKAPENBM_JUL = isNullChangeToZero(DR_AKAPENBM(fldStart & "_JUL").ToString)
                tAKAPENBM_AUG = isNullChangeToZero(DR_AKAPENBM(fldStart & "_AUG").ToString)
                tAKAPENBM_SEP = isNullChangeToZero(DR_AKAPENBM(fldStart & "_SEP").ToString)
                tAKAPENBM_OCT = isNullChangeToZero(DR_AKAPENBM(fldStart & "_OCT").ToString)
                tAKAPENBM_NOV = isNullChangeToZero(DR_AKAPENBM(fldStart & "_NOV").ToString)
                tAKAPENBM_DEC = isNullChangeToZero(DR_AKAPENBM(fldStart & "_DEC").ToString)
                tAKAPENBM_JAN = isNullChangeToZero(DR_AKAPENBM(fldStart & "_JAN").ToString)
                tAKAPENBM_FEB = isNullChangeToZero(DR_AKAPENBM(fldStart & "_FEB").ToString)
                tAKAPENBM_MAR = isNullChangeToZero(DR_AKAPENBM(fldStart & "_MAR").ToString)

            End If

            Dim myMonth As String = DateTime.Now.Month.ToString

            Select Case (myMonth)
                Case "4"
                    aveAKAPENBM_LSI1_2F = isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString)
                    aveAKAPENBM_LSI2_1F = isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString)
                    aveAKAPENBM_LSI2_2F = isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString)
                    aveAKAPENBM_LSI2_3F = isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString)
                    aveAKAPENBM_LSI3_2F = isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString)

                Case "5"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString)) / 2
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString)) / 2
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString)) / 2
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString)) / 2
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString)) / 2
                Case "6"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString)) / 3
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString)) / 3
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString)) / 3
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString)) / 3
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString)) / 3
                Case "7"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString)) / 4
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUL").ToString)) / 4
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUL").ToString)) / 4
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUL").ToString)) / 4
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUL").ToString)) / 4
                Case "8"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_AUG").ToString)) / 5
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_AUG").ToString)) / 5
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_AUG").ToString)) / 5
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_AUG").ToString)) / 5
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_AUG").ToString)) / 5
                Case "9"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_SEP").ToString)) / 6
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_SEP").ToString)) / 6
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_SEP").ToString)) / 6
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_SEP").ToString)) / 6
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_SEP").ToString)) / 6
                Case "10"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_OCT").ToString)) / 7
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_OCT").ToString)) / 7
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_OCT").ToString)) / 7
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_OCT").ToString)) / 7
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_OCT").ToString)) / 7
                Case "11"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_NOV").ToString)) / 8
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_NOV").ToString)) / 8
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_NOV").ToString)) / 8
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_NOV").ToString)) / 8
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_NOV").ToString)) / 8
                Case "12"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_DEC").ToString)) / 9
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_DEC").ToString)) / 9
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_DEC").ToString)) / 9
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_DEC").ToString)) / 9
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_DEC").ToString)) / 9
                Case "1"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JAN").ToString)) / 10
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JAN").ToString)) / 10
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JAN").ToString)) / 10
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JAN").ToString)) / 10
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JAN").ToString)) / 10
                Case "2"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_FEB").ToString)) / 11
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_FEB").ToString)) / 11
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_FEB").ToString)) / 11
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_FEB").ToString)) / 11
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_FEB").ToString)) / 11
                Case "3"
                    aveAKAPENBM_LSI1_2F = (isNullChangeToZero(DR_AKAPENBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI1_2F_MAR").ToString)) / 12
                    aveAKAPENBM_LSI2_1F = (isNullChangeToZero(DR_AKAPENBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_1F_MAR").ToString)) / 12
                    aveAKAPENBM_LSI2_2F = (isNullChangeToZero(DR_AKAPENBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_2F_MAR").ToString)) / 12
                    aveAKAPENBM_LSI2_3F = (isNullChangeToZero(DR_AKAPENBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI2_3F_MAR").ToString)) / 12
                    aveAKAPENBM_LSI3_2F = (isNullChangeToZero(DR_AKAPENBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_FEB").ToString) + isNullChangeToZero(DR_AKAPENBM("LSI3_2F_MAR").ToString)) / 12
            End Select

            '---------------------------------------------------------
            If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_AKAPENBM("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_AKAPENBM("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveAKAPENBM_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_AKAPENBM("LSI1_1F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With

                End If


            Else
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_AKAPENBM("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_AKAPENBM("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveAKAPENBM_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_AKAPENBM("LSI1_2F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With

                End If


            End If
            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
                'Bar
                With ChartName
                    .Series("Series7").Points.AddXY("2017", isNullChangeNeg(DR_AKAPENBM("LSI2_1F2017").ToString))
                    .Series("Series7").Points.AddXY("2018", isNullChangeNeg(DR_AKAPENBM("LSI2_1F2018").ToString))
                    .Series("Series7").Points.AddXY("2019", aveAKAPENBM_LSI2_1F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series7").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_AKAPENBM("LSI2_1F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                'Bar
                With ChartName
                    .Series("Series2").Points.AddXY("2017", isNullChangeNeg(DR_AKAPENBM("LSI2_2F2017").ToString))
                    .Series("Series2").Points.AddXY("2018", isNullChangeNeg(DR_AKAPENBM("LSI2_2F2018").ToString))
                    .Series("Series2").Points.AddXY("2019", aveAKAPENBM_LSI2_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series2").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_AKAPENBM("LSI2_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With
            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
                'Bar
                With ChartName
                    .Series("Series3").Points.AddXY("2017", isNullChangeNeg(DR_AKAPENBM("LSI2_3F2017").ToString))
                    .Series("Series3").Points.AddXY("2018", isNullChangeNeg(DR_AKAPENBM("LSI2_3F2018").ToString))
                    .Series("Series3").Points.AddXY("2019", aveAKAPENBM_LSI2_3F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series3").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_AKAPENBM("LSI2_3F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With
            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
                'Bar
                With ChartName
                    .Series("Series4").Points.AddXY("2017", isNullChangeNeg(DR_AKAPENBM("LSI3_2F2017").ToString))
                    .Series("Series4").Points.AddXY("2018", isNullChangeNeg(DR_AKAPENBM("LSI3_2F2018").ToString))
                    .Series("Series4").Points.AddXY("2019", aveAKAPENBM_LSI3_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series4").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_AKAPENBM("LSI3_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next

                End With
            End If

            If ddlLocID.SelectedValue = "0" Then
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", If(tAKAPENBM_2017 >= 5, (tAKAPENBM_2017 / 5), -1))
                    .Series("Series6").Points.AddXY("2018", If(tAKAPENBM_2018 >= 5, (tAKAPENBM_2018 / 5), -1))
                    .Series("Series6").Points.AddXY("2019", ((aveAKAPENBM_LSI1_2F + aveAKAPENBM_LSI2_1F + aveAKAPENBM_LSI2_2F + aveAKAPENBM_LSI2_3F + aveAKAPENBM_LSI3_2F) / 5))
                    .Series("Series6").Points.AddXY("APR", If(tAKAPENBM_APR >= 5, (tAKAPENBM_APR / 5), -1))
                    .Series("Series6").Points.AddXY("MAY", If(tAKAPENBM_MAY >= 5, (tAKAPENBM_MAY / 5), -1))
                    .Series("Series6").Points.AddXY("JUN", If(tAKAPENBM_JUN >= 5, (tAKAPENBM_JUN / 5), -1))
                    .Series("Series6").Points.AddXY("JUL", If(tAKAPENBM_JUL >= 5, (tAKAPENBM_JUL / 5), -1))
                    .Series("Series6").Points.AddXY("AUG", If(tAKAPENBM_AUG >= 5, (tAKAPENBM_AUG / 5), -1))
                    .Series("Series6").Points.AddXY("SEP", If(tAKAPENBM_SEP >= 5, (tAKAPENBM_SEP / 5), -1))
                    .Series("Series6").Points.AddXY("OCT", If(tAKAPENBM_OCT >= 5, (tAKAPENBM_OCT / 5), -1))
                    .Series("Series6").Points.AddXY("NOV", If(tAKAPENBM_NOV >= 5, (tAKAPENBM_NOV / 5), -1))
                    .Series("Series6").Points.AddXY("DEC", If(tAKAPENBM_DEC >= 5, (tAKAPENBM_DEC / 5), -1))
                    .Series("Series6").Points.AddXY("JAN", If(tAKAPENBM_JAN >= 5, (tAKAPENBM_JAN / 5), -1))
                    .Series("Series6").Points.AddXY("FEB", If(tAKAPENBM_FEB >= 5, (tAKAPENBM_FEB / 5), -1))
                    .Series("Series6").Points.AddXY("MAR", If(tAKAPENBM_MAR >= 5, (tAKAPENBM_MAR / 5), -1))
                End With


            Else
                Dim myAve As Integer = 0
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    myAve = aveAKAPENBM_LSI1_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-1F" Then
                    myAve = aveAKAPENBM_LSI2_1F
                ElseIf ddlLocID.SelectedValue = "LSI2-2F" Then
                    myAve = aveAKAPENBM_LSI2_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-3F" Then
                    myAve = aveAKAPENBM_LSI2_3F
                ElseIf ddlLocID.SelectedValue = "LSI3-2F" Then
                    myAve = aveAKAPENBM_LSI3_2F
                End If
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", tAKAPENBM_2017)
                    .Series("Series6").Points.AddXY("2018", tAKAPENBM_2018)
                    .Series("Series6").Points.AddXY("2019", myAve)
                    .Series("Series6").Points.AddXY("APR", tAKAPENBM_APR)
                    .Series("Series6").Points.AddXY("MAY", tAKAPENBM_MAY)
                    .Series("Series6").Points.AddXY("JUN", tAKAPENBM_JUN)
                    .Series("Series6").Points.AddXY("JUL", tAKAPENBM_JUL)
                    .Series("Series6").Points.AddXY("AUG", tAKAPENBM_AUG)
                    .Series("Series6").Points.AddXY("SEP", tAKAPENBM_SEP)
                    .Series("Series6").Points.AddXY("OCT", tAKAPENBM_OCT)
                    .Series("Series6").Points.AddXY("NOV", tAKAPENBM_NOV)
                    .Series("Series6").Points.AddXY("DEC", tAKAPENBM_DEC)
                    .Series("Series6").Points.AddXY("JAN", tAKAPENBM_JAN)
                    .Series("Series6").Points.AddXY("FEB", tAKAPENBM_FEB)
                    .Series("Series6").Points.AddXY("MAR", tAKAPENBM_MAR)
                End With


            End If

        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_AKAPENBM_Target As String = "Select LSOption1, LSValue1 FROM LookupSettings WHERE LSName='TARGET' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='QBM'"
        Dim DC_AKAPENBM_Target As New SqlCommand(Sql_AKAPENBM_Target, oConn)
        Dim DR_AKAPENBM_Target = (DC_AKAPENBM_Target.ExecuteReader)


        Do While DR_AKAPENBM_Target.Read
            'Line
            ChartName.Series("Series5").Points.AddXY(DR_AKAPENBM_Target("LSOption1").ToString, isNullChangeNeg(DR_AKAPENBM_Target("LSValue1").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_AKAPENBM_Action As String = "Select LSOption1, LSValue1 FROM LookupSettings WHERE LSName='ACTION LINE' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='QBM'"
        Dim DC_AKAPENBM_Action As New SqlCommand(Sql_AKAPENBM_Action, oConn)
        Dim DR_AKAPENBM_Action = (DC_AKAPENBM_Action.ExecuteReader)


        Do While DR_AKAPENBM_Action.Read
            'Line
            ChartName.Series("Series8").Points.AddXY(DR_AKAPENBM_Action("LSOption1").ToString, isNullChangeNeg(DR_AKAPENBM_Action("LSValue1").ToString))
        Loop
        oConn.Close()


        ChartName.Series("Series6").SmartLabelStyle.CalloutLineAnchorCapStyle = LineAnchorCapStyle.None

        If ChartName.Series("Series1").Points.Count = 0 And ChartName.Series("Series7").Points.Count = 0 And ChartName.Series("Series2").Points.Count = 0 And ChartName.Series("Series3").Points.Count = 0 And ChartName.Series("Series4").Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub doLoadMTTRPPGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection
        Dim sqlStr As String = ""
        Dim selectedMonth As Integer = 0

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If
        If ddlLocID.SelectedValue <> "0" And ddlLocID.Items.Count <> 0 Then
            sqlCrit += " AND Location='" & ddlLocID.SelectedValue & "'  "
        End If
        If ddlCMonth.SelectedValue <> "0" Then
            'sqlCrit += " AND MONTH(EndOfRepair)=" & ddlCMonth.SelectedValue & "  "
            selectedMonth = ddlCMonth.SelectedValue
            Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
            Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, selectedMonth) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"
            sqlCrit += " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') "
        Else
            'sqlCrit += " And Month(EndOfRepair) = " & DateTime.Now.Month & "  "
            selectedMonth = DateTime.Now.Month
            Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
            Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, selectedMonth) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"
            sqlCrit += " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " MONTHLY MTTR PER PERSON TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 400
            End If


            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If
        End With

        'For idx As Integer = 1 To 12
        'Dim mySeriesName As String = MonthName(selectedMonth)
        Dim mySeriesName As String = "Series1"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        'sqlStr = "SELECT * FROM viewReportsFLMTTRPP WHERE Process='FL' ORDER BY myMonth, BMTime, Location "
        sqlStr = "SELECT RepairedByEnd, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS BMTime
				FROM dbo." & ProcName & "BMMaintenance AS a
				WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND BMStatusID in (4,8,11,12,13,14)
				GROUP BY RepairedByEnd, MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location
				ORDER BY BMTime DESC, myMonth, Location"
        Dim Sql_MTTRPP_LSI1_2F As String = sqlStr
        Dim DC_MTTRPP_LSI1_2F As New SqlCommand(Sql_MTTRPP_LSI1_2F, oConn)
        Dim DR_MTTRPP_LSI1_2F = (DC_MTTRPP_LSI1_2F.ExecuteReader)

        'If DR_MTTRPP_LSI1_2F.HasRows Then
        Dim idCtr As Integer = 0
        Do While DR_MTTRPP_LSI1_2F.Read
            'Dim mySeries1 As String = "JAN" 'convertAbMonth(DR_MTTRPP_LSI1_2F("myMonth")) 'DR_MTTRPP_LSI1_2F("RepairedByEnd").ToString & "-LSI1-2F" '& "-" & DR_MTTRPP_LSI1_2F("myDay").ToString

            ChartName.Series(mySeriesName).Points.AddXY(DR_MTTRPP_LSI1_2F("RepairedByEnd"), isNullChangeToZero(DR_MTTRPP_LSI1_2F("BMTime").ToString))
            ''Dim newColor As Color = chartMTTRPP.Series(convertAbMonth(DR_MTTRPP_LSI1_2F("myMonth"))).Color
            ChartName.Series(mySeriesName).Points(idCtr).Color = getLocColorEquiv(DR_MTTRPP_LSI1_2F("Location"))
            idCtr += 1
        Loop
        oConn.Close()

    End Sub

    Private Function getSeriesColorValue(seriesNo As Integer) As Color
        Select Case seriesNo
            Case 1
                Return Color.Blue
            Case 2
                Return Color.Orange
            Case 3
                Return Color.Green
            Case 4
                Return Color.Yellow
            Case 5
                Return Color.Pink
            Case 6
                Return Color.Brown
            Case 7
                Return Color.Violet
            Case 8
                Return Color.Gray
            Case 9
                Return Color.SkyBlue
            Case 10
                Return Color.DarkBlue
            Case 11
                Return Color.DarkGreen
            Case 12
                Return Color.Gold
        End Select
    End Function

    Private Function getLocColorEquiv(loc As String) As Color
        Select Case loc
            Case "LSI1-2F"
                Return Color.Violet
            Case "LSI2-1F"
                Return Color.Brown
            Case "LSI2-2F"
                Return Color.Green
            Case "LSI2-3F"
                Return Color.Orange
            Case "LSI3-2F"
                Return Color.Blue
        End Select

    End Function

    Private Function convertAbMonth(myMonth As Integer) As String
        Select Case (myMonth)
            Case 1
                Return "JAN"
            Case 2
                Return "FEB"
            Case 3
                Return "MAR"
            Case 4
                Return "APR"
            Case 5
                Return "MAY"
            Case 6
                Return "JUN"
            Case 7
                Return "JUL"
            Case 8
                Return "AUG"
            Case 9
                Return "SEP"
            Case 10
                Return "OCT"
            Case 11
                Return "NOV"
            Case 12
                Return "DEC"
            Case 2017
                Return "2017"
        End Select
        Return ""
    End Function

    Private Sub doLoadMTTRGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()


        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName

            .Titles("titleALL").Text = ProcName & " MONTHLY MTTR TRANSITION "
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 400
            End If

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim arrLocations() As String = {"LSI1-1F", "LSI1-2F", "LSI2-1F", "LSI2-2F", "LSI2-3F", "LSI3-2F"}


        'Dim Sql_MTTR As String = "SELECT * FROM viewReportsFLMTTR Where YearRequested='2019'"
        Dim Sql_MTTR As String = "Select Year(EndOfRepair) As YearRequested, Process,
							 (SELECT        LSValue1
							   From dbo.LookupSettings
							   Where (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'MTTR')) AS LSI1_2F2017,
							 (Select LSValue1
							   From dbo.LookupSettings AS LookupSettings_3
							   Where (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'MTTR')) AS LSI2_1F2017,
							 (Select LSValue1
							   From dbo.LookupSettings AS LookupSettings_6
							   Where (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'MTTR')) AS LSI2_2F2017,
							 (Select LSValue1
							   From dbo.LookupSettings AS LookupSettings_2
							   Where (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'MTTR')) AS LSI2_3F2017,
							 (Select LSValue1
							   From dbo.LookupSettings AS LookupSettings_1
							   Where (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'MTTR')) AS LSI3_2F2017,
							 (Select LSValue1
							   From dbo.LookupSettings AS LookupSettings_4
							   Where (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'MTTR')) AS LSI1_2F2018,
							 (Select LSValue1
							   From dbo.LookupSettings AS LookupSettings_3
							   Where (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'MTTR')) AS LSI2_1F2018,
							 (Select LSValue1
							   From dbo.LookupSettings AS LookupSettings_5
							   Where (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'MTTR')) AS LSI2_2F2018, 
							 (Select LSValue1
							   From dbo.LookupSettings AS LookupSettings_2
							   Where (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'MTTR')) AS LSI2_3F2018,
							 (Select LSValue1
							   From dbo.LookupSettings AS LookupSettings_1
							   Where (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'MTTR')) AS LSI3_2F2018 "


        For Each strLocation As String In arrLocations
            Dim iCtr As Integer = 0
            For Each strMonths As Integer In arrMonths
                Dim startDate As String = DateTime.Now.Year.ToString() & "-" & strMonths & "-01" & " 06:00:00 AM"
                Dim endDate As String = Convert.ToDateTime(strMonths & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(strMonths)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

                If ddlPMEE.SelectedItem.Text = "PM" Then 'todarwin
                    Sql_MTTR += " ,(Select SUM(DateDiff(Minute, StartOfRepair, IIF(b.Turnover='PE' OR b.Turnover='EE' OR b.Turnover='CC' OR b.Turnover='VIS',PMTurnOvertoPEDate,EndOfRepair))) / COUNT(bmID) As RepairTime
							   From dbo." & ProcName & "BMMaintenance AS b
							   Where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND  b.Process=a.Process " & sqlCrit & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') And Year(a.EndOfRepair) = Year(EndOfRepair) And BMStatusID In (4,8,11,12,13,14) And Location = '" & strLocation & "') AS " & strLocation.Replace("-", "_") & "_" & arrMonthName(iCtr) & " "
                Else
                    Sql_MTTR += " ,(Select SUM(DateDiff(Minute, IIF(b.Turnover='PE' OR b.Turnover='EE' OR b.Turnover='CC' OR b.Turnover='VIS',PEConfirmPMTurnoverDate,Null), IIF(b.Turnover='PE' OR b.Turnover='EE' OR b.Turnover='CC' OR b.Turnover='VIS',EndOfRepair,Null))) / COUNT(bmID) As RepairTime
							   From dbo." & ProcName & "BMMaintenance AS b
							   Where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND  b.Process=a.Process " & sqlCrit & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') And Year(a.EndOfRepair) = Year(EndOfRepair) And BMStatusID In (4,8,11,12,13,14) And Location = '" & strLocation & "') AS " & strLocation.Replace("-", "_") & "_" & arrMonthName(iCtr) & " "
                End If


                iCtr += 1
            Next
        Next

        Sql_MTTR += " From dbo." & ProcName & "BMMaintenance AS a
		WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' 
		Group By Year(EndOfRepair), Process"


        Dim DC_MTTR As New SqlCommand(Sql_MTTR, oConn)
        Dim DR_MTTR = (DC_MTTR.ExecuteReader)

        Dim aveMTTR_LSI1_2F As Integer = 0
        Dim aveMTTR_LSI2_1F As Integer = 0
        Dim aveMTTR_LSI2_2F As Integer = 0
        Dim aveMTTR_LSI2_3F As Integer = 0
        Dim aveMTTR_LSI3_2F As Integer = 0


        Do While DR_MTTR.Read
            'get ave of all bm per month


            Dim tMTTR_2017 As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F2017").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F2017").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F2017").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F2017").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F2017").ToString)
            Dim tMTTR_2018 As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F2018").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F2018").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F2018").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F2018").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F2018").ToString)

            Dim tMTTR_APR As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString)
            Dim tMTTR_MAY As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString)
            Dim tMTTR_JUN As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString)
            Dim tMTTR_JUL As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString)
            Dim tMTTR_AUG As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_AUG").ToString)
            Dim tMTTR_SEP As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_SEP").ToString)
            Dim tMTTR_OCT As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_OCT").ToString)
            Dim tMTTR_NOV As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_NOV").ToString)
            Dim tMTTR_DEC As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_DEC").ToString)
            Dim tMTTR_JAN As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JAN").ToString)
            Dim tMTTR_FEB As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_FEB").ToString)
            Dim tMTTR_MAR As Integer = isNullChangeToZero(DR_MTTR("LSI1_2F_MAR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAR").ToString)

            If ddlLocID.SelectedValue <> "0" Then
                Dim fldStart As String = ""
                'If ddlLocID.SelectedValue = "LSI2-1F" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                '    fldStart = "LSI2_1F2F"
                'Else

                'Please revised darwin 
                '-------------------------------
                If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                    If ddlLocID.SelectedValue = "LSI1-1F" Then
                        fldStart = "LSI1_2F"
                    Else
                        fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                    End If
                Else
                    fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                End If

                '-------------------------------

                'End If

                tMTTR_2017 = isNullChangeToZero(DR_MTTR(fldStart & "2017").ToString)
                tMTTR_2018 = isNullChangeToZero(DR_MTTR(fldStart & "2018").ToString)

                tMTTR_APR = isNullChangeToZero(DR_MTTR(fldStart & "_APR").ToString)
                tMTTR_MAY = isNullChangeToZero(DR_MTTR(fldStart & "_MAY").ToString)
                tMTTR_JUN = isNullChangeToZero(DR_MTTR(fldStart & "_JUN").ToString)
                tMTTR_JUL = isNullChangeToZero(DR_MTTR(fldStart & "_JUL").ToString)
                tMTTR_AUG = isNullChangeToZero(DR_MTTR(fldStart & "_AUG").ToString)
                tMTTR_SEP = isNullChangeToZero(DR_MTTR(fldStart & "_SEP").ToString)
                tMTTR_OCT = isNullChangeToZero(DR_MTTR(fldStart & "_OCT").ToString)
                tMTTR_NOV = isNullChangeToZero(DR_MTTR(fldStart & "_NOV").ToString)
                tMTTR_DEC = isNullChangeToZero(DR_MTTR(fldStart & "_DEC").ToString)
                tMTTR_JAN = isNullChangeToZero(DR_MTTR(fldStart & "_JAN").ToString)
                tMTTR_FEB = isNullChangeToZero(DR_MTTR(fldStart & "_FEB").ToString)
                tMTTR_MAR = isNullChangeToZero(DR_MTTR(fldStart & "_MAR").ToString)

            End If

            Dim myMonth As String = DateTime.Now.Month.ToString

            Select Case (myMonth)
                Case "4"
                    aveMTTR_LSI1_2F = isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString)
                    aveMTTR_LSI2_1F = isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString)
                    aveMTTR_LSI2_2F = isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString)
                    aveMTTR_LSI2_3F = isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString)
                    aveMTTR_LSI3_2F = isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString)

                Case "5"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString)) / 2
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString)) / 2
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString)) / 2
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString)) / 2
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString)) / 2
                Case "6"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString)) / 3
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString)) / 3
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString)) / 3
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString)) / 3
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString)) / 3
                Case "7"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString)) / 4
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUL").ToString)) / 4
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUL").ToString)) / 4
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString)) / 4
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString)) / 4
                Case "8"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_AUG").ToString)) / 5
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_AUG").ToString)) / 5
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_AUG").ToString)) / 5
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_AUG").ToString)) / 5
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_AUG").ToString)) / 5
                Case "9"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_SEP").ToString)) / 6
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_SEP").ToString)) / 6
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_SEP").ToString)) / 6
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_SEP").ToString)) / 6
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_SEP").ToString)) / 6
                Case "10"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_OCT").ToString)) / 7
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_OCT").ToString)) / 7
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_OCT").ToString)) / 7
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_OCT").ToString)) / 7
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_OCT").ToString)) / 7
                Case "11"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_NOV").ToString)) / 8
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_NOV").ToString)) / 8
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_NOV").ToString)) / 8
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_NOV").ToString)) / 8
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_NOV").ToString)) / 8
                Case "12"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_DEC").ToString)) / 9
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_DEC").ToString)) / 9
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_DEC").ToString)) / 9
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_DEC").ToString)) / 9
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_DEC").ToString)) / 9
                Case "1"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JAN").ToString)) / 10
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JAN").ToString)) / 10
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JAN").ToString)) / 10
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JAN").ToString)) / 10
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JAN").ToString)) / 10
                Case "2"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_FEB").ToString)) / 11
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_FEB").ToString)) / 11
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_FEB").ToString)) / 11
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_FEB").ToString)) / 11
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_FEB").ToString)) / 11
                Case "3"
                    aveMTTR_LSI1_2F = (isNullChangeToZero(DR_MTTR("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_MTTR("LSI1_2F_MAR").ToString)) / 12
                    aveMTTR_LSI2_1F = (isNullChangeToZero(DR_MTTR("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_MTTR("LSI2_1F_MAR").ToString)) / 12
                    aveMTTR_LSI2_2F = (isNullChangeToZero(DR_MTTR("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_MTTR("LSI2_2F_MAR").ToString)) / 12
                    aveMTTR_LSI2_3F = (isNullChangeToZero(DR_MTTR("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_MTTR("LSI2_3F_MAR").ToString)) / 12
                    aveMTTR_LSI3_2F = (isNullChangeToZero(DR_MTTR("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_FEB").ToString) + isNullChangeToZero(DR_MTTR("LSI3_2F_MAR").ToString)) / 12
            End Select

            '---------------------------------------------------------
            If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    'Column Graph
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_MTTR("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_MTTR("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveMTTR_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_MTTR("LSI1_1F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next

                    End With

                End If
            Else
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Then
                    'Column Graph
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_MTTR("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_MTTR("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveMTTR_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_MTTR("LSI1_2F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next

                    End With

                End If
            End If




            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
                'Column Graph
                With ChartName
                    .Series("Series7").Points.AddXY("2017", isNullChangeNeg(DR_MTTR("LSI2_1F2017").ToString))
                    .Series("Series7").Points.AddXY("2018", isNullChangeNeg(DR_MTTR("LSI2_1F2018").ToString))
                    .Series("Series7").Points.AddXY("2019", aveMTTR_LSI2_1F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series7").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_MTTR("LSI2_1F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next

                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                'Column Graph
                With ChartName
                    .Series("Series2").Points.AddXY("2017", isNullChangeNeg(DR_MTTR("LSI2_2F2017").ToString))
                    .Series("Series2").Points.AddXY("2018", isNullChangeNeg(DR_MTTR("LSI2_2F2018").ToString))
                    .Series("Series2").Points.AddXY("2019", aveMTTR_LSI2_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series2").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_MTTR("LSI2_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next

                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
                'Column Graph
                With ChartName
                    .Series("Series3").Points.AddXY("2017", isNullChangeNeg(DR_MTTR("LSI2_3F2017").ToString))
                    .Series("Series3").Points.AddXY("2018", isNullChangeNeg(DR_MTTR("LSI2_3F2018").ToString))
                    .Series("Series3").Points.AddXY("2019", aveMTTR_LSI2_3F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series3").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_MTTR("LSI2_3F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If


            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
                'Column Graph
                With ChartName
                    .Series("Series4").Points.AddXY("2017", isNullChangeNeg(DR_MTTR("LSI3_2F2017").ToString))
                    .Series("Series4").Points.AddXY("2018", isNullChangeNeg(DR_MTTR("LSI3_2F2018").ToString))
                    .Series("Series4").Points.AddXY("2019", aveMTTR_LSI3_2F)
                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series4").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_MTTR("LSI3_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With


            End If

            'lINE
            If ddlLocID.SelectedValue = "0" Then
                With ChartName
                    .Series("Series6").Points.AddXY("2017", If(tMTTR_2017 >= 5, (tMTTR_2017 / 5), 0))
                    .Series("Series6").Points.AddXY("2018", If(tMTTR_2018 >= 5, (tMTTR_2018 / 5), 0))
                    .Series("Series6").Points.AddXY("2019", ((aveMTTR_LSI1_2F + aveMTTR_LSI2_1F + aveMTTR_LSI2_2F + aveMTTR_LSI2_3F + aveMTTR_LSI3_2F) / 5))
                    .Series("Series6").Points.AddXY("APR", If(tMTTR_APR >= 5, (tMTTR_APR / 5), 0))
                    .Series("Series6").Points.AddXY("MAY", If(tMTTR_MAY >= 5, CInt((tMTTR_MAY / 4)), 0))
                    .Series("Series6").Points.AddXY("JUN", If(tMTTR_JUN >= 5, (tMTTR_JUN / 5), 0))
                    .Series("Series6").Points.AddXY("JUL", If(tMTTR_JUL >= 5, (tMTTR_JUL / 5), 0))
                    .Series("Series6").Points.AddXY("AUG", If(tMTTR_AUG >= 5, (tMTTR_AUG / 5), 0))
                    .Series("Series6").Points.AddXY("SEP", If(tMTTR_SEP >= 5, (tMTTR_SEP / 5), 0))
                    .Series("Series6").Points.AddXY("OCT", If(tMTTR_OCT >= 5, (tMTTR_OCT / 5), 0))
                    .Series("Series6").Points.AddXY("NOV", If(tMTTR_NOV >= 5, (tMTTR_NOV / 5), 0))
                    .Series("Series6").Points.AddXY("DEC", If(tMTTR_DEC >= 5, (tMTTR_DEC / 5), 0))
                    .Series("Series6").Points.AddXY("JAN", If(tMTTR_JAN >= 5, (tMTTR_JAN / 5), 0))
                    .Series("Series6").Points.AddXY("FEB", If(tMTTR_FEB >= 5, (tMTTR_FEB / 5), 0))
                    .Series("Series6").Points.AddXY("MAR", If(tMTTR_MAR >= 5, (tMTTR_MAR / 5), 0))
                End With

            Else
                Dim myAve As Integer = 0
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    myAve = aveMTTR_LSI1_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-1F" Then
                    myAve = aveMTTR_LSI2_1F
                ElseIf ddlLocID.SelectedValue = "LSI2-2F" Then
                    myAve = aveMTTR_LSI2_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-3F" Then
                    myAve = aveMTTR_LSI2_3F
                ElseIf ddlLocID.SelectedValue = "LSI3-2F" Then
                    myAve = aveMTTR_LSI3_2F
                End If

                With ChartName
                    .Series("Series6").Points.AddXY("2017", tMTTR_2017)
                    .Series("Series6").Points.AddXY("2018", tMTTR_2018)
                    .Series("Series6").Points.AddXY("2019", (myAve))
                    .Series("Series6").Points.AddXY("APR", tMTTR_APR)
                    .Series("Series6").Points.AddXY("MAY", tMTTR_MAY)
                    .Series("Series6").Points.AddXY("JUN", tMTTR_JUN)
                    .Series("Series6").Points.AddXY("JUL", tMTTR_JUL)
                    .Series("Series6").Points.AddXY("AUG", tMTTR_AUG)
                    .Series("Series6").Points.AddXY("SEP", tMTTR_SEP)
                    .Series("Series6").Points.AddXY("OCT", tMTTR_OCT)
                    .Series("Series6").Points.AddXY("NOV", tMTTR_NOV)
                    .Series("Series6").Points.AddXY("DEC", tMTTR_DEC)
                    .Series("Series6").Points.AddXY("JAN", tMTTR_JAN)
                    .Series("Series6").Points.AddXY("FEB", tMTTR_FEB)
                    .Series("Series6").Points.AddXY("MAR", tMTTR_MAR)
                End With
            End If


        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTR_Target As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='TARGET' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='MTTR'"
        Dim DC_MTTR_Target As New SqlCommand(Sql_MTTR_Target, oConn)
        Dim DR_MTTR_Target = (DC_MTTR_Target.ExecuteReader)


        Do While DR_MTTR_Target.Read
            'Line
            ChartName.Series("Series5").Points.AddXY(DR_MTTR_Target("LSOption1").ToString, isNullChangeNeg(DR_MTTR_Target("LSValue1").ToString))
        Loop
        oConn.Close()

        ChartName.Series("Series6").SmartLabelStyle.CalloutLineAnchorCapStyle = LineAnchorCapStyle.None

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_MTTR_Action As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='ACTION LINE' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='MTTR'"
        Dim DC_MTTR_Action As New SqlCommand(Sql_MTTR_Action, oConn)
        Dim DR_MTTR_Action = (DC_MTTR_Action.ExecuteReader)


        Do While DR_MTTR_Action.Read
            'Line
            ChartName.Series("Series8").Points.AddXY(DR_MTTR_Action("LSOption1").ToString, isNullChangeNeg(DR_MTTR_Action("LSValue1").ToString))
        Loop
        oConn.Close()

        ChartName.Series("Series6").SmartLabelStyle.CalloutLineAnchorCapStyle = LineAnchorCapStyle.None


        If ChartName.Series("Series1").Points.Count = 0 And ChartName.Series("Series7").Points.Count = 0 And ChartName.Series("Series2").Points.Count = 0 And ChartName.Series("Series3").Points.Count = 0 And ChartName.Series("Series4").Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadWWWTGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection
        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " WEEKLY WAITING TIME BM TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 400
            End If


            .ChartAreas("ChartArea1").AxisX.Minimum = wwMin
            .ChartAreas("ChartArea1").AxisX.Maximum = wwMax

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If
        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_WT_LSI1_2F As String = "SELECT * FROM viewReportsWWFLWT WHERE Process='FL' AND Location='LSI1-2F'  AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_WT_LSI1_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS BMTime
					FROM dbo." & ProcName & "BMMaintenance AS a
					WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ")
					GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_WT_LSI1_2F As New SqlCommand(Sql_WT_LSI1_2F, oConn)
            Dim DR_WT_LSI1_2F = (DC_WT_LSI1_2F.ExecuteReader)

            Do While DR_WT_LSI1_2F.Read
                'get ave of all bm per month
                ChartName.Series("Series1").Points.AddXY(DR_WT_LSI1_2F("WWNo"), (isNullChangeToZero(DR_WT_LSI1_2F("BMTime").ToString)))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_WT_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLWT WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_WT_LSI2_1F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS BMTime
					FROM dbo." & ProcName & "BMMaintenance AS a
					WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ")
					GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_WT_LSI2_1F As New SqlCommand(Sql_WT_LSI2_1F, oConn)
            Dim DR_WT_LSI2_1F = (DC_WT_LSI2_1F.ExecuteReader)

            Do While DR_WT_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(DR_WT_LSI2_1F("WWNo"), (isNullChangeToZero(DR_WT_LSI2_1F("BMTime").ToString)))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_WT_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLWT WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_WT_LSI2_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS BMTime
					FROM dbo." & ProcName & "BMMaintenance AS a
					WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ")
					GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_WT_LSI2_2F As New SqlCommand(Sql_WT_LSI2_2F, oConn)
            Dim DR_WT_LSI2_2F = (DC_WT_LSI2_2F.ExecuteReader)

            Do While DR_WT_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(DR_WT_LSI2_2F("WWNo"), (isNullChangeToZero(DR_WT_LSI2_2F("BMTime").ToString)))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_WT_LSI2_3F As String = "SELECT * FROM viewReportsWWFLWT WHERE Process='FL' AND Location='LSI2-3F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_WT_LSI2_3F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS BMTime
					FROM dbo." & ProcName & "BMMaintenance AS a
					WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ")
					GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_WT_LSI2_3F As New SqlCommand(Sql_WT_LSI2_3F, oConn)
            Dim DR_WT_LSI2_3F = (DC_WT_LSI2_3F.ExecuteReader)

            Do While DR_WT_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(DR_WT_LSI2_3F("WWNo"), (isNullChangeToZero(DR_WT_LSI2_3F("BMTime").ToString)))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_WT_LSI3_2F As String = "SELECT * FROM viewReportsWWFLWT WHERE Process='FL' AND Location='LSI3-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_WT_LSI3_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS BMTime
					FROM dbo." & ProcName & "BMMaintenance AS a
					WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND Location='LSI3-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ")
					GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_WT_LSI3_2F As New SqlCommand(Sql_WT_LSI3_2F, oConn)
            Dim DR_WT_LSI3_2F = (DC_WT_LSI3_2F.ExecuteReader)

            Do While DR_WT_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(DR_WT_LSI3_2F("WWNo"), (isNullChangeToZero(DR_WT_LSI3_2F("BMTime").ToString)))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadDailyWTGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        Dim critMonth As String = " AND EndOfRepair BETWEEN '" & tbxDateFrom.Text & " 6:00:00 AM' AND '" & Convert.ToDateTime(tbxDateTo.Text).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM' "

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " DAILY WAITING TIME BM TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "DAYS"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 400
            End If


            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_WT_LSI1_2F As String = "SELECT * FROM viewReportsDailyFLWT WHERE Process='FL' AND Location='LSI1-2F' " & critMonth
            Dim Sql_WT_LSI1_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS BMTime
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_WT_LSI1_2F As New SqlCommand(Sql_WT_LSI1_2F, oConn)
            Dim DR_WT_LSI1_2F = (DC_WT_LSI1_2F.ExecuteReader)

            Do While DR_WT_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(Convert.ToDateTime(DR_WT_LSI1_2F("myMonth") & "-" & DR_WT_LSI1_2F("myYear") & "-" & DR_WT_LSI1_2F("myDay")), (isNullChangeToZero(DR_WT_LSI1_2F("BMTime").ToString)))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_WT_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLWT WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_WT_LSI2_1F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS BMTime
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_WT_LSI2_1F As New SqlCommand(Sql_WT_LSI2_1F, oConn)
            Dim DR_WT_LSI2_1F = (DC_WT_LSI2_1F.ExecuteReader)

            Do While DR_WT_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(Convert.ToDateTime(DR_WT_LSI2_1F("myMonth") & "-" & DR_WT_LSI2_1F("myYear") & "-" & DR_WT_LSI2_1F("myDay")), (isNullChangeToZero(DR_WT_LSI2_1F("BMTime").ToString)))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_WT_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLWT WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_WT_LSI2_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS BMTime
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_WT_LSI2_2F As New SqlCommand(Sql_WT_LSI2_2F, oConn)
            Dim DR_WT_LSI2_2F = (DC_WT_LSI2_2F.ExecuteReader)

            Do While DR_WT_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(Convert.ToDateTime(DR_WT_LSI2_2F("myMonth") & "-" & DR_WT_LSI2_2F("myYear") & "-" & DR_WT_LSI2_2F("myDay")), (isNullChangeToZero(DR_WT_LSI2_2F("BMTime").ToString)))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_WT_LSI2_3F As String = "SELECT * FROM viewReportsDailyFLWT WHERE Process='FL' AND Location='LSI2-3F' " & critMonth
            Dim Sql_WT_LSI2_3F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS BMTime
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_WT_LSI2_3F As New SqlCommand(Sql_WT_LSI2_3F, oConn)
            Dim DR_WT_LSI2_3F = (DC_WT_LSI2_3F.ExecuteReader)

            Do While DR_WT_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(Convert.ToDateTime(DR_WT_LSI2_3F("myMonth") & "-" & DR_WT_LSI2_3F("myYear") & "-" & DR_WT_LSI2_3F("myDay")), (isNullChangeToZero(DR_WT_LSI2_3F("BMTime").ToString)))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_WT_LSI3_2F As String = "SELECT * FROM viewReportsDailyFLWT WHERE Process='FL' AND Location='LSI3-2F' " & critMonth
            Dim Sql_WT_LSI3_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS BMTime
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI3-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_WT_LSI3_2F As New SqlCommand(Sql_WT_LSI3_2F, oConn)
            Dim DR_WT_LSI3_2F = (DC_WT_LSI3_2F.ExecuteReader)

            Do While DR_WT_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(Convert.ToDateTime(DR_WT_LSI3_2F("myMonth") & "-" & DR_WT_LSI3_2F("myYear") & "-" & DR_WT_LSI3_2F("myDay")), (isNullChangeToZero(DR_WT_LSI3_2F("BMTime").ToString)))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadWTGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName

            .Titles("titleALL").Text = ProcName & " MONTHLY WAITING TIME BM TRANSITION "
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 400

            End If

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If
        End With

        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim arrLocations() As String = {"LSI1-1F", "LSI1-2F", "LSI2-1F", "LSI2-2F", "LSI2-3F", "LSI3-2F"}


        'Dim Sql_WT As String = "SELECT * FROM viewReportsFLWT Where YearRequested='2019'"
        Dim Sql_WT As String = "SELECT        YEAR(EndOfRepair) AS YearRequested, Process,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'WT')) AS LSI1_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_5
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'WT')) AS LSI2_1F2017,
							   (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'WT')) AS LSI2_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'WT')) AS LSI2_3F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'WT')) AS LSI3_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_4
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'WT')) AS LSI1_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_6
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'WT')) AS LSI2_1F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'WT')) AS LSI2_2F2018, 
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'WT')) AS LSI2_3F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'WT')) AS LSI3_2F2018 "

        For Each strLocation As String In arrLocations
            Dim iCtr As Integer = 0
            For Each strMonths As Integer In arrMonths
                Dim startDate As String = DateTime.Now.Year.ToString() & "-" & strMonths & "-01" & " 06:00:00 AM"
                Dim endDate As String = Convert.ToDateTime(strMonths & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(strMonths)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"
                If ddlPMEE.SelectedItem.Text = "PM" Then
                    Sql_WT += " ,(SELECT SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS WaitingTime
							   FROM dbo." & ProcName & "BMMaintenance AS b
							   WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND b.Process=a.Process " & sqlCrit & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(a.EndOfRepair) = YEAR(EndOfRepair)) AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (Location = '" & strLocation & "')) AS " & strLocation.Replace("-", "_") & "_" & arrMonthName(iCtr) & " "
                Else
                    Sql_WT += " ,(SELECT SUM(DATEDIFF(minute, PMTurnOvertoPEDate, PEConfirmPMTurnoverDate)) / COUNT(bmID) AS WaitingTime
							   FROM dbo." & ProcName & "BMMaintenance AS b
							   WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND b.Process=a.Process " & sqlCrit & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(a.EndOfRepair) = YEAR(EndOfRepair)) AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (Location = '" & strLocation & "')) AS " & strLocation.Replace("-", "_") & "_" & arrMonthName(iCtr) & " "

                End If

                iCtr += 1
            Next
        Next

        Sql_WT += " FROM dbo." & ProcName & "BMMaintenance AS a
					WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' 
					Group BY YEAR(EndOfRepair), Process"
        Dim DC_WT As New SqlCommand(Sql_WT, oConn)
        Dim DR_WT = (DC_WT.ExecuteReader)

        Dim aveWT_LSI1_2F As Integer = 0
        Dim aveWT_LSI2_1F As Integer = 0
        Dim aveWT_LSI2_2F As Integer = 0
        Dim aveWT_LSI2_3F As Integer = 0
        Dim aveWT_LSI3_2F As Integer = 0

        Do While DR_WT.Read

            Dim tWT_2017 As Integer = isNullChangeToZero(DR_WT("LSI1_2F2017").ToString) + isNullChangeToZero(DR_WT("LSI2_1F2017").ToString) + isNullChangeToZero(DR_WT("LSI2_2F2017").ToString) + isNullChangeToZero(DR_WT("LSI2_3F2017").ToString) + isNullChangeToZero(DR_WT("LSI3_2F2017").ToString)
            Dim tWT_2018 As Integer = isNullChangeToZero(DR_WT("LSI1_2F2018").ToString) + isNullChangeToZero(DR_WT("LSI2_1F2018").ToString) + isNullChangeToZero(DR_WT("LSI2_2F2018").ToString) + isNullChangeToZero(DR_WT("LSI2_3F2018").ToString) + isNullChangeToZero(DR_WT("LSI3_2F2018").ToString)

            Dim tWT_APR As Integer = isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString)
            Dim tWT_MAY As Integer = isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString)
            Dim tWT_JUN As Integer = isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString)
            Dim tWT_JUL As Integer = isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString)
            Dim tWT_AUG As Integer = isNullChangeToZero(DR_WT("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_AUG").ToString)
            Dim tWT_SEP As Integer = isNullChangeToZero(DR_WT("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_SEP").ToString)
            Dim tWT_OCT As Integer = isNullChangeToZero(DR_WT("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_OCT").ToString)
            Dim tWT_NOV As Integer = isNullChangeToZero(DR_WT("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_NOV").ToString)
            Dim tWT_DEC As Integer = isNullChangeToZero(DR_WT("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_DEC").ToString)
            Dim tWT_JAN As Integer = isNullChangeToZero(DR_WT("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JAN").ToString)
            Dim tWT_FEB As Integer = isNullChangeToZero(DR_WT("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_FEB").ToString)
            Dim tWT_MAR As Integer = isNullChangeToZero(DR_WT("LSI1_2F_MAR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAR").ToString)


            If ddlLocID.SelectedValue <> "0" Then

                Dim fldStart As String = ""

                'Please revised darwin 
                '-------------------------------
                If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                    If ddlLocID.SelectedValue = "LSI1-1F" Then
                        fldStart = "LSI1_2F"
                    Else
                        fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                    End If
                Else
                    fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                End If

                tWT_2017 = isNullChangeToZero(DR_WT(fldStart & "2017").ToString)
                tWT_2018 = isNullChangeToZero(DR_WT(fldStart & "2018").ToString)

                tWT_APR = isNullChangeToZero(DR_WT(fldStart & "_APR").ToString)
                tWT_MAY = isNullChangeToZero(DR_WT(fldStart & "_MAY").ToString)
                tWT_JUN = isNullChangeToZero(DR_WT(fldStart & "_JUN").ToString)
                tWT_JUL = isNullChangeToZero(DR_WT(fldStart & "_JUL").ToString)
                tWT_AUG = isNullChangeToZero(DR_WT(fldStart & "_AUG").ToString)
                tWT_SEP = isNullChangeToZero(DR_WT(fldStart & "_SEP").ToString)
                tWT_OCT = isNullChangeToZero(DR_WT(fldStart & "_OCT").ToString)
                tWT_NOV = isNullChangeToZero(DR_WT(fldStart & "_NOV").ToString)
                tWT_DEC = isNullChangeToZero(DR_WT(fldStart & "_DEC").ToString)
                tWT_JAN = isNullChangeToZero(DR_WT(fldStart & "_JAN").ToString)
                tWT_FEB = isNullChangeToZero(DR_WT(fldStart & "_FEB").ToString)
                tWT_MAR = isNullChangeToZero(DR_WT(fldStart & "_MAR").ToString)

            End If

            Dim myMonth As String = DateTime.Now.Month.ToString

            Select Case (myMonth)
                Case "4"
                    aveWT_LSI1_2F = isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString)
                    aveWT_LSI2_1F = isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString)
                    aveWT_LSI2_2F = isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString)
                    aveWT_LSI2_3F = isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString)
                    aveWT_LSI3_2F = isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString)

                Case "5"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString)) / 2
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString)) / 2
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString)) / 2
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString)) / 2
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString)) / 2
                Case "6"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString)) / 3
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString)) / 3
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString)) / 3
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString)) / 3
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString)) / 3
                Case "7"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString)) / 4
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUL").ToString)) / 4
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUL").ToString)) / 4
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString)) / 4
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString)) / 4
                Case "8"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_AUG").ToString)) / 5
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_AUG").ToString)) / 5
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_AUG").ToString)) / 5
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_AUG").ToString)) / 5
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_AUG").ToString)) / 5
                Case "9"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_SEP").ToString)) / 6
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_SEP").ToString)) / 6
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_SEP").ToString)) / 6
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_SEP").ToString)) / 6
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_SEP").ToString)) / 6
                Case "10"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_OCT").ToString)) / 7
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_OCT").ToString)) / 7
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_OCT").ToString)) / 7
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_OCT").ToString)) / 7
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_OCT").ToString)) / 7
                Case "11"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_NOV").ToString)) / 8
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_NOV").ToString)) / 8
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_NOV").ToString)) / 8
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_NOV").ToString)) / 8
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_NOV").ToString)) / 8
                Case "12"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_DEC").ToString)) / 9
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_DEC").ToString)) / 9
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_DEC").ToString)) / 9
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_DEC").ToString)) / 9
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_DEC").ToString)) / 9
                Case "1"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JAN").ToString)) / 10
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JAN").ToString)) / 10
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JAN").ToString)) / 10
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JAN").ToString)) / 10
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JAN").ToString)) / 10
                Case "2"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_FEB").ToString)) / 11
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_FEB").ToString)) / 11
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_FEB").ToString)) / 11
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_FEB").ToString)) / 11
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_FEB").ToString)) / 11
                Case "3"
                    aveWT_LSI1_2F = (isNullChangeToZero(DR_WT("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_WT("LSI1_2F_MAR").ToString)) / 12
                    aveWT_LSI2_1F = (isNullChangeToZero(DR_WT("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_WT("LSI2_1F_MAR").ToString)) / 12
                    aveWT_LSI2_2F = (isNullChangeToZero(DR_WT("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_WT("LSI2_2F_MAR").ToString)) / 12
                    aveWT_LSI2_3F = (isNullChangeToZero(DR_WT("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_WT("LSI2_3F_MAR").ToString)) / 12
                    aveWT_LSI3_2F = (isNullChangeToZero(DR_WT("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_FEB").ToString) + isNullChangeToZero(DR_WT("LSI3_2F_MAR").ToString)) / 12
            End Select

            '---------------------------------------------------------

            'Bar
            If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_WT("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_WT("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveWT_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_WT("LSI1_1F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With
                End If
            Else
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Then
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_WT("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_WT("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveWT_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_WT("LSI1_2F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With
                End If
            End If




            'Bar
            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
                With ChartName
                    .Series("Series7").Points.AddXY("2017", isNullChangeNeg(DR_WT("LSI2_1F2017").ToString))
                    .Series("Series7").Points.AddXY("2018", isNullChangeNeg(DR_WT("LSI2_1F2018").ToString))
                    .Series("Series7").Points.AddXY("2019", aveWT_LSI2_1F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series7").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_WT("LSI2_1F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            'Bar
            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                With ChartName
                    .Series("Series2").Points.AddXY("2017", isNullChangeNeg(DR_WT("LSI2_2F2017").ToString))
                    .Series("Series2").Points.AddXY("2018", isNullChangeNeg(DR_WT("LSI2_2F2018").ToString))
                    .Series("Series2").Points.AddXY("2019", aveWT_LSI2_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series2").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_WT("LSI2_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
                'Bar
                With ChartName
                    .Series("Series3").Points.AddXY("2017", isNullChangeNeg(DR_WT("LSI2_3F2017").ToString))
                    .Series("Series3").Points.AddXY("2018", isNullChangeNeg(DR_WT("LSI2_3F2018").ToString))
                    .Series("Series3").Points.AddXY("2019", aveWT_LSI2_3F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series3").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_WT("LSI2_3F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
                'Bar
                With ChartName
                    .Series("Series4").Points.AddXY("2017", isNullChangeNeg(DR_WT("LSI3_2F2017").ToString))
                    .Series("Series4").Points.AddXY("2018", isNullChangeNeg(DR_WT("LSI3_2F2018").ToString))
                    .Series("Series4").Points.AddXY("2019", aveWT_LSI3_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series4").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_WT("LSI3_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next

                End With

            End If

            'lINE
            If ddlLocID.SelectedValue = "0" Then
                With ChartName
                    .Series("Series6").Points.AddXY("2017", If(tWT_2017 >= 5, (tWT_2017 / 5), 0))
                    .Series("Series6").Points.AddXY("2018", If(tWT_2018 >= 5, (tWT_2018 / 5), 0))
                    .Series("Series6").Points.AddXY("2019", ((aveWT_LSI1_2F + aveWT_LSI2_1F + aveWT_LSI2_2F + aveWT_LSI2_3F + aveWT_LSI3_2F) / 5))
                    .Series("Series6").Points.AddXY("APR", If(tWT_APR >= 5, (tWT_APR / 5), 0))
                    .Series("Series6").Points.AddXY("MAY", If(tWT_MAY >= 5, (tWT_MAY / 5), 0))
                    .Series("Series6").Points.AddXY("JUN", If(tWT_JUN >= 5, (tWT_JUN / 5), 0))
                    .Series("Series6").Points.AddXY("JUL", If(tWT_JUL >= 5, (tWT_JUL / 5), 0))
                    .Series("Series6").Points.AddXY("AUG", If(tWT_AUG >= 5, (tWT_AUG / 5), 0))
                    .Series("Series6").Points.AddXY("SEP", If(tWT_SEP >= 5, (tWT_SEP / 5), 0))
                    .Series("Series6").Points.AddXY("OCT", If(tWT_OCT >= 5, (tWT_OCT / 5), 0))
                    .Series("Series6").Points.AddXY("NOV", If(tWT_NOV >= 5, (tWT_NOV / 5), 0))
                    .Series("Series6").Points.AddXY("DEC", If(tWT_DEC >= 5, (tWT_DEC / 5), 0))
                    .Series("Series6").Points.AddXY("JAN", If(tWT_JAN >= 5, (tWT_JAN / 5), 0))
                    .Series("Series6").Points.AddXY("FEB", If(tWT_FEB >= 5, (tWT_FEB / 5), 0))
                    .Series("Series6").Points.AddXY("MAR", If(tWT_MAR >= 5, (tWT_MAR / 5), 0))
                End With

            Else
                Dim myAve As Integer = 0
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    myAve = aveWT_LSI1_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-1F" Then
                    myAve = aveWT_LSI2_1F
                ElseIf ddlLocID.SelectedValue = "LSI2-2F" Then
                    myAve = aveWT_LSI2_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-3F" Then
                    myAve = aveWT_LSI2_3F
                ElseIf ddlLocID.SelectedValue = "LSI3-2F" Then
                    myAve = aveWT_LSI3_2F
                End If

                With ChartName
                    .Series("Series6").Points.AddXY("2017", tWT_2017)
                    .Series("Series6").Points.AddXY("2018", tWT_2018)
                    .Series("Series6").Points.AddXY("2019", myAve)
                    .Series("Series6").Points.AddXY("APR", tWT_APR)
                    .Series("Series6").Points.AddXY("MAY", tWT_MAY)
                    .Series("Series6").Points.AddXY("JUN", tWT_JUN)
                    .Series("Series6").Points.AddXY("JUL", tWT_JUL)
                    .Series("Series6").Points.AddXY("AUG", tWT_AUG)
                    .Series("Series6").Points.AddXY("SEP", tWT_SEP)
                    .Series("Series6").Points.AddXY("OCT", tWT_OCT)
                    .Series("Series6").Points.AddXY("NOV", tWT_NOV)
                    .Series("Series6").Points.AddXY("DEC", tWT_DEC)
                    .Series("Series6").Points.AddXY("JAN", tWT_JAN)
                    .Series("Series6").Points.AddXY("FEB", tWT_FEB)
                    .Series("Series6").Points.AddXY("MAR", tWT_MAR)
                End With

            End If

        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_WT_Target As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='TARGET' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='WT'"
        Dim DC_WT_Target As New SqlCommand(Sql_WT_Target, oConn)
        Dim DR_WT_Target = (DC_WT_Target.ExecuteReader)


        Do While DR_WT_Target.Read
            'Line
            ChartName.Series("Series5").Points.AddXY(DR_WT_Target("LSOption1").ToString, isNullChangeNeg(DR_WT_Target("LSValue1").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_WT_Action As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='ACTION LINE' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='WT'"
        Dim DC_WT_Action As New SqlCommand(Sql_WT_Action, oConn)
        Dim DR_WT_Action = (DC_WT_Action.ExecuteReader)


        Do While DR_WT_Action.Read
            'Line
            ChartName.Series("Series8").Points.AddXY(DR_WT_Action("LSOption1").ToString, isNullChangeNeg(DR_WT_Action("LSValue1").ToString))
        Loop
        oConn.Close()

        ChartName.Series("Series6").SmartLabelStyle.CalloutLineAnchorCapStyle = LineAnchorCapStyle.None

        If ChartName.Series("Series1").Points.Count = 0 And ChartName.Series("Series7").Points.Count = 0 And ChartName.Series("Series2").Points.Count = 0 And ChartName.Series("Series3").Points.Count = 0 And ChartName.Series("Series4").Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadWWLBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection
        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " WEEKLY LONG BM TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 200
            End If


            .ChartAreas("ChartArea1").AxisX.Minimum = wwMin
            .ChartAreas("ChartArea1").AxisX.Maximum = wwMax

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_LBM_LSI1_2F As String = "SELECT * FROM viewReportsWWFLLBM WHERE Process='FL' AND Location='LSI1-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_LBM_LSI1_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ")
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_LBM_LSI1_2F As New SqlCommand(Sql_LBM_LSI1_2F, oConn)
            Dim DR_LBM_LSI1_2F = (DC_LBM_LSI1_2F.ExecuteReader)

            Do While DR_LBM_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(DR_LBM_LSI1_2F("WWNo"), isNullChangeToZero(DR_LBM_LSI1_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_LBM_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLLBM WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_LBM_LSI2_1F As String = "SELECT        COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ")
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_LBM_LSI2_1F As New SqlCommand(Sql_LBM_LSI2_1F, oConn)
            Dim DR_LBM_LSI2_1F = (DC_LBM_LSI2_1F.ExecuteReader)

            Do While DR_LBM_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(DR_LBM_LSI2_1F("WWNo"), isNullChangeToZero(DR_LBM_LSI2_1F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_LBM_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLLBM WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_LBM_LSI2_2F As String = "SELECT        COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ")
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_LBM_LSI2_2F As New SqlCommand(Sql_LBM_LSI2_2F, oConn)
            Dim DR_LBM_LSI2_2F = (DC_LBM_LSI2_2F.ExecuteReader)

            Do While DR_LBM_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(DR_LBM_LSI2_2F("WWNo"), isNullChangeToZero(DR_LBM_LSI2_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_LBM_LSI2_3F As String = "SELECT * FROM viewReportsWWFLLBM WHERE Process='FL' AND Location='LSI2-3F'AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_LBM_LSI2_3F As String = "SELECT        COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ")
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_LBM_LSI2_3F As New SqlCommand(Sql_LBM_LSI2_3F, oConn)
            Dim DR_LBM_LSI2_3F = (DC_LBM_LSI2_3F.ExecuteReader)

            Do While DR_LBM_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(DR_LBM_LSI2_3F("WWNo"), isNullChangeToZero(DR_LBM_LSI2_3F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_LBM_LSI3_2F As String = "SELECT * FROM viewReportsWWFLLBM WHERE Process='FL' AND Location='LSI3-2F'AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_LBM_LSI3_2F As String = "SELECT        COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND Location='LSI3-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ")
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_LBM_LSI3_2F As New SqlCommand(Sql_LBM_LSI3_2F, oConn)
            Dim DR_LBM_LSI3_2F = (DC_LBM_LSI3_2F.ExecuteReader)

            Do While DR_LBM_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(DR_LBM_LSI3_2F("WWNo"), isNullChangeToZero(DR_LBM_LSI3_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadDailyLBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        Dim critMonth As String = " AND EndOfRepair BETWEEN '" & tbxDateFrom.Text & " 6:00:00 AM' AND '" & Convert.ToDateTime(tbxDateTo.Text).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM' "

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " DAILY LONG BM TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "DAYS"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 200
            End If


            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_LBM_LSI1_2F As String = "SELECT * FROM viewReportsDailyFLLBM WHERE Process='FL' AND Location='LSI1-2F' " & critMonth
            Dim Sql_LBM_LSI1_2F As String = "SELECT DAY(EndOfRepair) AS myDay,MONTH(EndOfRepair) AS myMonth,YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS LongBM
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240)
						GROUP BY DAY(EndOfRepair),MONTH(EndOfRepair),YEAR(EndOfRepair), Process, Location"
            Dim DC_LBM_LSI1_2F As New SqlCommand(Sql_LBM_LSI1_2F, oConn)
            Dim DR_LBM_LSI1_2F = (DC_LBM_LSI1_2F.ExecuteReader)

            Do While DR_LBM_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(Convert.ToDateTime(DR_LBM_LSI1_2F("myMonth") & "-" & DR_LBM_LSI1_2F("myYear") & "-" & DR_LBM_LSI1_2F("myDay")), isNullChangeToZero(DR_LBM_LSI1_2F("LongBM").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_LBM_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLLBM WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_LBM_LSI2_1F As String = "SELECT DAY(EndOfRepair) AS myDay,MONTH(EndOfRepair) AS myMonth,YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS LongBM
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240)
						GROUP BY DAY(EndOfRepair),MONTH(EndOfRepair),YEAR(EndOfRepair), Process, Location"
            Dim DC_LBM_LSI2_1F As New SqlCommand(Sql_LBM_LSI2_1F, oConn)
            Dim DR_LBM_LSI2_1F = (DC_LBM_LSI2_1F.ExecuteReader)

            Do While DR_LBM_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(Convert.ToDateTime(DR_LBM_LSI2_1F("myMonth") & "-" & DR_LBM_LSI2_1F("myYear") & "-" & DR_LBM_LSI2_1F("myDay")), isNullChangeToZero(DR_LBM_LSI2_1F("LongBM").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_LBM_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLLBM WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_LBM_LSI2_2F As String = "SELECT DAY(EndOfRepair) AS myDay,MONTH(EndOfRepair) AS myMonth,YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS LongBM
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240)
						GROUP BY DAY(EndOfRepair),MONTH(EndOfRepair),YEAR(EndOfRepair), Process, Location"
            Dim DC_LBM_LSI2_2F As New SqlCommand(Sql_LBM_LSI2_2F, oConn)
            Dim DR_LBM_LSI2_2F = (DC_LBM_LSI2_2F.ExecuteReader)

            Do While DR_LBM_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(Convert.ToDateTime(DR_LBM_LSI2_2F("myMonth") & "-" & DR_LBM_LSI2_2F("myYear") & "-" & DR_LBM_LSI2_2F("myDay")), isNullChangeToZero(DR_LBM_LSI2_2F("LongBM").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_LBM_LSI2_3F As String = "SELECT * FROM viewReportsDailyFLLBM WHERE Process='FL' AND Location='LSI2-3F' " & critMonth
            Dim Sql_LBM_LSI2_3F As String = "SELECT DAY(EndOfRepair) AS myDay,MONTH(EndOfRepair) AS myMonth,YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS LongBM
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240)
						GROUP BY DAY(EndOfRepair),MONTH(EndOfRepair),YEAR(EndOfRepair), Process, Location"
            Dim DC_LBM_LSI2_3F As New SqlCommand(Sql_LBM_LSI2_3F, oConn)
            Dim DR_LBM_LSI2_3F = (DC_LBM_LSI2_3F.ExecuteReader)

            Do While DR_LBM_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(Convert.ToDateTime(DR_LBM_LSI2_3F("myMonth") & "-" & DR_LBM_LSI2_3F("myYear") & "-" & DR_LBM_LSI2_3F("myDay")), isNullChangeToZero(DR_LBM_LSI2_3F("LongBM").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_LBM_LSI3_2F As String = "SELECT * FROM viewReportsDailyFLLBM WHERE Process='FL' AND Location='LSI3-2F' " & critMonth
            Dim Sql_LBM_LSI3_2F As String = "SELECT DAY(EndOfRepair) AS myDay,MONTH(EndOfRepair) AS myMonth,YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS LongBM
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI3-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240)
						GROUP BY DAY(EndOfRepair),MONTH(EndOfRepair),YEAR(EndOfRepair), Process, Location"
            Dim DC_LBM_LSI3_2F As New SqlCommand(Sql_LBM_LSI3_2F, oConn)
            Dim DR_LBM_LSI3_2F = (DC_LBM_LSI3_2F.ExecuteReader)

            Do While DR_LBM_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(Convert.ToDateTime(DR_LBM_LSI3_2F("myMonth") & "-" & DR_LBM_LSI3_2F("myYear") & "-" & DR_LBM_LSI3_2F("myDay")), isNullChangeToZero(DR_LBM_LSI3_2F("LongBM").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadLBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " MONTHLY LONG TIME BM TRANSITION "
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 200

            End If

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If
        End With

        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim arrLocations() As String = {"LSI1-1F", "LSI1-2F", "LSI2-1F", "LSI2-2F", "LSI2-3F", "LSI3-2F"}


        'Dim Sql_LBM As String = "SELECT * FROM viewReportsFLLBM Where YearRequested='2019'"
        Dim Sql_LBM As String = "SELECT        YEAR(EndOfRepair) AS YearRequested, Process,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'LBM')) AS LSI1_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_5
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'LBM')) AS LSI2_1F2017,
							   (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'LBM')) AS LSI2_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'LBM')) AS LSI2_3F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'LBM')) AS LSI3_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_4
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'LBM')) AS LSI1_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'LBM')) AS LSI2_1F2018,
							   (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_6
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'LBM')) AS LSI2_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'LBM')) AS LSI2_3F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'LBM')) AS LSI3_2F2018 "


        For Each strLocation As String In arrLocations
            Dim iCtr As Integer = 0
            For Each strMonths As Integer In arrMonths
                Dim startDate As String = DateTime.Now.Year.ToString() & "-" & strMonths & "-01" & " 06:00:00 AM"
                Dim endDate As String = Convert.ToDateTime(strMonths & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(strMonths)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"
                If ddlPMEE.SelectedItem.Text = "PM" Then
                    Sql_LBM += " ,(SELECT COUNT(bmID) AS LongBM
							   FROM dbo." & ProcName & "BMMaintenance AS b
							   WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND b.Process=a.Process " & sqlCrit & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, StartOfRepair, IIF(b.Turnover='PE' OR b.Turnover='EE' OR b.Turnover='CC' OR b.Turnover='VIS',PMTurnOvertoPEDate,EndOfRepair)) >= " & ddlLBMVar.SelectedValue & ") AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(a.EndOfRepair) = YEAR(EndOfRepair)) AND (Location = '" & strLocation & "')) AS " & strLocation.Replace("-", "_") & "_" & arrMonthName(iCtr) & " "
                Else
                    Sql_LBM += " ,(SELECT COUNT(bmID) AS LongBM
							   FROM dbo." & ProcName & "BMMaintenance AS b
							   WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND b.Process=a.Process " & sqlCrit & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (DATEDIFF(minute, PEConfirmPMTurnoverDate, IIF(b.Turnover='PE' OR b.Turnover='EE' OR b.Turnover='CC' OR b.Turnover='VIS',EndOfRepair,Null)) >= " & ddlLBMVar.SelectedValue & ") AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(a.EndOfRepair) = YEAR(EndOfRepair)) AND (Location = '" & strLocation & "')) AS " & strLocation.Replace("-", "_") & "_" & arrMonthName(iCtr) & " "
                End If
                iCtr += 1
            Next
        Next

        Sql_LBM += " FROM dbo." & ProcName & "BMMaintenance AS a
					WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' 
					GROUP BY YEAR(EndOfRepair), Process"


        Dim DC_LBM As New SqlCommand(Sql_LBM, oConn)
        Dim DR_LBM = (DC_LBM.ExecuteReader)

        Dim aveLBM_LSI1_2F As Integer = 0
        Dim aveLBM_LSI2_1F As Integer = 0
        Dim aveLBM_LSI2_2F As Integer = 0
        Dim aveLBM_LSI2_3F As Integer = 0
        Dim aveLBM_LSI3_2F As Integer = 0


        Do While DR_LBM.Read

            Dim tLBM_2017 As Integer = isNullChangeToZero(DR_LBM("LSI1_2F2017").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F2017").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F2017").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F2017").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F2017").ToString)
            Dim tLBM_2018 As Integer = isNullChangeToZero(DR_LBM("LSI1_2F2018").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F2018").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F2018").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F2018").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F2018").ToString)

            Dim tLBM_APR As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString)
            Dim tLBM_MAY As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString)
            Dim tLBM_JUN As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString)
            Dim tLBM_JUL As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString)
            Dim tLBM_AUG As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_AUG").ToString)
            Dim tLBM_SEP As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_SEP").ToString)
            Dim tLBM_OCT As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_OCT").ToString)
            Dim tLBM_NOV As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_NOV").ToString)
            Dim tLBM_DEC As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_DEC").ToString)
            Dim tLBM_JAN As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JAN").ToString)
            Dim tLBM_FEB As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_FEB").ToString)
            Dim tLBM_MAR As Integer = isNullChangeToZero(DR_LBM("LSI1_2F_MAR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAR").ToString)

            If ddlLocID.SelectedValue <> "0" Then
                Dim fldStart As String = ""
                'If ddlLocID.SelectedValue = "LSI2-1F" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                'fldStart = "LSI2_1F2F"
                '    Else
                'Please revised darwin 
                '-------------------------------
                If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                    If ddlLocID.SelectedValue = "LSI1-1F" Then
                        fldStart = "LSI1_2F"
                    Else
                        fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                    End If
                Else
                    fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                End If
                'End If

                tLBM_2017 = isNullChangeToZero(DR_LBM(fldStart & "2017").ToString)
                tLBM_2018 = isNullChangeToZero(DR_LBM(fldStart & "2018").ToString)

                tLBM_APR = isNullChangeToZero(DR_LBM(fldStart & "_APR").ToString)
                tLBM_MAY = isNullChangeToZero(DR_LBM(fldStart & "_MAY").ToString)
                tLBM_JUN = isNullChangeToZero(DR_LBM(fldStart & "_JUN").ToString)
                tLBM_JUL = isNullChangeToZero(DR_LBM(fldStart & "_JUL").ToString)
                tLBM_AUG = isNullChangeToZero(DR_LBM(fldStart & "_AUG").ToString)
                tLBM_SEP = isNullChangeToZero(DR_LBM(fldStart & "_SEP").ToString)
                tLBM_OCT = isNullChangeToZero(DR_LBM(fldStart & "_OCT").ToString)
                tLBM_NOV = isNullChangeToZero(DR_LBM(fldStart & "_NOV").ToString)
                tLBM_DEC = isNullChangeToZero(DR_LBM(fldStart & "_DEC").ToString)
                tLBM_JAN = isNullChangeToZero(DR_LBM(fldStart & "_JAN").ToString)
                tLBM_FEB = isNullChangeToZero(DR_LBM(fldStart & "_FEB").ToString)
                tLBM_MAR = isNullChangeToZero(DR_LBM(fldStart & "_MAR").ToString)
            End If


            Dim myMonth As String = DateTime.Now.Month.ToString

            Select Case (myMonth)
                Case "4"
                    aveLBM_LSI1_2F = isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString)
                    aveLBM_LSI2_1F = isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString)
                    aveLBM_LSI2_2F = isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString)
                    aveLBM_LSI2_3F = isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString)
                    aveLBM_LSI3_2F = isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString)

                Case "5"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString)) / 2
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString)) / 2
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString)) / 2
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString)) / 2
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString)) / 2
                Case "6"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString)) / 3
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString)) / 3
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString)) / 3
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString)) / 3
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString)) / 3
                Case "7"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString)) / 4
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUL").ToString)) / 4
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUL").ToString)) / 4
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString)) / 4
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString)) / 4
                Case "8"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_AUG").ToString)) / 5
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_AUG").ToString)) / 5
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_AUG").ToString)) / 5
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_AUG").ToString)) / 5
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_AUG").ToString)) / 5
                Case "9"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_SEP").ToString)) / 6
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_SEP").ToString)) / 6
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_SEP").ToString)) / 6
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_SEP").ToString)) / 6
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_SEP").ToString)) / 6
                Case "10"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_OCT").ToString)) / 7
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_OCT").ToString)) / 7
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_OCT").ToString)) / 7
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_OCT").ToString)) / 7
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_OCT").ToString)) / 7
                Case "11"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_NOV").ToString)) / 8
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_NOV").ToString)) / 8
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_NOV").ToString)) / 8
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_NOV").ToString)) / 8
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_NOV").ToString)) / 8
                Case "12"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_DEC").ToString)) / 9
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_DEC").ToString)) / 9
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_DEC").ToString)) / 9
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_DEC").ToString)) / 9
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_DEC").ToString)) / 9
                Case "1"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JAN").ToString)) / 10
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JAN").ToString)) / 10
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JAN").ToString)) / 10
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JAN").ToString)) / 10
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JAN").ToString)) / 10
                Case "2"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_FEB").ToString)) / 11
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_FEB").ToString)) / 11
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_FEB").ToString)) / 11
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_FEB").ToString)) / 11
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_FEB").ToString)) / 11
                Case "3"
                    aveLBM_LSI1_2F = (isNullChangeToZero(DR_LBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_LBM("LSI1_2F_MAR").ToString)) / 12
                    aveLBM_LSI2_1F = (isNullChangeToZero(DR_LBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_LBM("LSI2_1F_MAR").ToString)) / 12
                    aveLBM_LSI2_2F = (isNullChangeToZero(DR_LBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_LBM("LSI2_2F_MAR").ToString)) / 12
                    aveLBM_LSI2_3F = (isNullChangeToZero(DR_LBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_LBM("LSI2_3F_MAR").ToString)) / 12
                    aveLBM_LSI3_2F = (isNullChangeToZero(DR_LBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_FEB").ToString) + isNullChangeToZero(DR_LBM("LSI3_2F_MAR").ToString)) / 12
            End Select

            '---------------------------------------------------------

            If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_LBM("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_LBM("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveLBM_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_LBM("LSI1_1F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With
                End If
            Else
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_LBM("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_LBM("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveLBM_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_LBM("LSI1_2F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With
                End If
            End If



            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
                'Bar
                With ChartName
                    .Series("Series7").Points.AddXY("2017", isNullChangeNeg(DR_LBM("LSI2_1F2017").ToString))
                    .Series("Series7").Points.AddXY("2018", isNullChangeNeg(DR_LBM("LSI2_1F2018").ToString))
                    .Series("Series7").Points.AddXY("2019", aveLBM_LSI2_1F)
                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series7").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_LBM("LSI2_1F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                'Bar
                With ChartName
                    .Series("Series2").Points.AddXY("2017", isNullChangeNeg(DR_LBM("LSI2_2F2017").ToString))
                    .Series("Series2").Points.AddXY("2018", isNullChangeNeg(DR_LBM("LSI2_2F2018").ToString))
                    .Series("Series2").Points.AddXY("2019", aveLBM_LSI2_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series2").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_LBM("LSI2_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
                'Bar
                With ChartName
                    .Series("Series3").Points.AddXY("2017", isNullChangeNeg(DR_LBM("LSI2_3F2017").ToString))
                    .Series("Series3").Points.AddXY("2018", isNullChangeNeg(DR_LBM("LSI2_3F2018").ToString))
                    .Series("Series3").Points.AddXY("2019", aveLBM_LSI2_3F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series3").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_LBM("LSI2_3F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
                'Bar
                With ChartName
                    .Series("Series4").Points.AddXY("2017", isNullChangeNeg(DR_LBM("LSI3_2F2017").ToString))
                    .Series("Series4").Points.AddXY("2018", isNullChangeNeg(DR_LBM("LSI3_2F2018").ToString))
                    .Series("Series4").Points.AddXY("2019", aveLBM_LSI3_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series4").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_LBM("LSI3_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Then
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", If(tLBM_2017 >= 5, (tLBM_2017 / 5), -1))
                    .Series("Series6").Points.AddXY("2018", If(tLBM_2018 >= 5, (tLBM_2018 / 5), -1))
                    .Series("Series6").Points.AddXY("2019", ((aveLBM_LSI1_2F + aveLBM_LSI2_1F + aveLBM_LSI2_2F + aveLBM_LSI2_3F + aveLBM_LSI3_2F) / 5))
                    .Series("Series6").Points.AddXY("APR", If(tLBM_APR >= 5, (tLBM_APR / 5), -1))
                    .Series("Series6").Points.AddXY("MAY", If(tLBM_MAY >= 5, (tLBM_MAY / 5), -1))
                    .Series("Series6").Points.AddXY("JUN", If(tLBM_JUN >= 5, (tLBM_JUN / 5), -1))
                    .Series("Series6").Points.AddXY("JUL", If(tLBM_JUL >= 5, (tLBM_JUL / 5), -1))
                    .Series("Series6").Points.AddXY("AUG", If(tLBM_AUG >= 5, (tLBM_AUG / 5), -1))
                    .Series("Series6").Points.AddXY("SEP", If(tLBM_SEP >= 5, (tLBM_SEP / 5), -1))
                    .Series("Series6").Points.AddXY("OCT", If(tLBM_OCT >= 5, (tLBM_OCT / 5), -1))
                    .Series("Series6").Points.AddXY("NOV", If(tLBM_NOV >= 5, (tLBM_NOV / 5), -1))
                    .Series("Series6").Points.AddXY("DEC", If(tLBM_DEC >= 5, (tLBM_DEC / 5), -1))
                    .Series("Series6").Points.AddXY("JAN", If(tLBM_JAN >= 5, (tLBM_JAN / 5), -1))
                    .Series("Series6").Points.AddXY("FEB", If(tLBM_FEB >= 5, (tLBM_FEB / 5), -1))
                    .Series("Series6").Points.AddXY("MAR", If(tLBM_MAR >= 5, (tLBM_MAR / 5), -1))
                End With

            Else
                Dim myAve As Integer = 0
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    myAve = aveLBM_LSI1_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-1F" Then
                    myAve = aveLBM_LSI2_1F
                ElseIf ddlLocID.SelectedValue = "LSI2-2F" Then
                    myAve = aveLBM_LSI2_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-3F" Then
                    myAve = aveLBM_LSI2_3F
                ElseIf ddlLocID.SelectedValue = "LSI3-2F" Then
                    myAve = aveLBM_LSI3_2F
                End If
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", tLBM_2017)
                    .Series("Series6").Points.AddXY("2018", tLBM_2018)
                    .Series("Series6").Points.AddXY("2019", myAve)
                    .Series("Series6").Points.AddXY("APR", tLBM_APR)
                    .Series("Series6").Points.AddXY("MAY", tLBM_MAY)
                    .Series("Series6").Points.AddXY("JUN", tLBM_JUN)
                    .Series("Series6").Points.AddXY("JUL", tLBM_JUL)
                    .Series("Series6").Points.AddXY("AUG", tLBM_AUG)
                    .Series("Series6").Points.AddXY("SEP", tLBM_SEP)
                    .Series("Series6").Points.AddXY("OCT", tLBM_OCT)
                    .Series("Series6").Points.AddXY("NOV", tLBM_NOV)
                    .Series("Series6").Points.AddXY("DEC", tLBM_DEC)
                    .Series("Series6").Points.AddXY("JAN", tLBM_JAN)
                    .Series("Series6").Points.AddXY("FEB", tLBM_FEB)
                    .Series("Series6").Points.AddXY("MAR", tLBM_MAR)
                End With

            End If


        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_LBM_Target As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='TARGET' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='LBM'"
        Dim DC_LBM_Target As New SqlCommand(Sql_LBM_Target, oConn)
        Dim DR_LBM_Target = (DC_LBM_Target.ExecuteReader)


        Do While DR_LBM_Target.Read
            'Line
            ChartName.Series("Series5").Points.AddXY(DR_LBM_Target("LSOption1").ToString, isNullChangeNeg(DR_LBM_Target("LSValue1").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_LBM_Action As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='ACTION LINE' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='LBM'"
        Dim DC_LBM_Action As New SqlCommand(Sql_LBM_Action, oConn)
        Dim DR_LBM_Action = (DC_LBM_Action.ExecuteReader)


        Do While DR_LBM_Action.Read
            'Line
            ChartName.Series("Series8").Points.AddXY(DR_LBM_Action("LSOption1").ToString, isNullChangeNeg(DR_LBM_Action("LSValue1").ToString))
        Loop
        oConn.Close()

        ChartName.Series("Series6").SmartLabelStyle.CalloutLineAnchorCapStyle = LineAnchorCapStyle.None

        If ChartName.Series("Series1").Points.Count = 0 And ChartName.Series("Series7").Points.Count = 0 And ChartName.Series("Series2").Points.Count = 0 And ChartName.Series("Series3").Points.Count = 0 And ChartName.Series("Series4").Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub doLoadWWRBMGraph()
        Dim oConn As New SqlConnection
        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If
        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_RBM_LSI1_2F As String = "SELECT WWNo, COUNT(*) AS totalReOccurBM FROM viewReportsWWFLRBM WHERE totalBMCount > 0 AND Process='FL' AND Location='LSI1-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") GROUP by WWNo"
        Dim DC_RBM_LSI1_2F As New SqlCommand(Sql_RBM_LSI1_2F, oConn)
        Dim DR_RBM_LSI1_2F = (DC_RBM_LSI1_2F.ExecuteReader)

        Do While DR_RBM_LSI1_2F.Read
            'get ave of all bm per month

            chartRBM.Series("Series1").Points.AddXY(DR_RBM_LSI1_2F("WWNo"), isNullChangeToZero(DR_RBM_LSI1_2F("totalReOccurBM").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_RBM_LSI2_1F2F As String = "SELECT  WWNo, COUNT(*) AS totalReOccurBM FROM viewReportsWWFLRBM WHERE totalBMCount > 0 AND Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ")  GROUP by WWNo "
        Dim DC_RBM_LSI2_1F2F As New SqlCommand(Sql_RBM_LSI2_1F2F, oConn)
        Dim DR_RBM_LSI2_1F2F = (DC_RBM_LSI2_1F2F.ExecuteReader)

        Do While DR_RBM_LSI2_1F2F.Read
            'get ave of all bm per month

            chartRBM.Series("Series2").Points.AddXY(DR_RBM_LSI2_1F2F("WWNo"), isNullChangeToZero(DR_RBM_LSI2_1F2F("totalReOccurBM").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_RBM_LSI2_3F As String = "SELECT  WWNo, COUNT(*) AS totalReOccurBM FROM viewReportsWWFLRBM WHERE totalBMCount > 0 AND Process='FL' AND Location='LSI2-3F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ")  GROUP by WWNo "
        Dim DC_RBM_LSI2_3F As New SqlCommand(Sql_RBM_LSI2_3F, oConn)
        Dim DR_RBM_LSI2_3F = (DC_RBM_LSI2_3F.ExecuteReader)

        Do While DR_RBM_LSI2_3F.Read
            'get ave of all bm per month

            chartRBM.Series("Series3").Points.AddXY(DR_RBM_LSI2_3F("WWNo"), isNullChangeToZero(DR_RBM_LSI2_3F("totalReOccurBM").ToString))
        Loop
        oConn.Close()


        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_RBM_LSI3_2F As String = "SELECT  WWNo, COUNT(*) AS totalReOccurBM FROM viewReportsWWFLRBM WHERE totalBMCount > 0 AND Process='FL' AND Location='LSI3-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ")  GROUP by WWNo "
        Dim DC_RBM_LSI3_2F As New SqlCommand(Sql_RBM_LSI3_2F, oConn)
        Dim DR_RBM_LSI3_2F = (DC_RBM_LSI3_2F.ExecuteReader)

        Do While DR_RBM_LSI3_2F.Read
            'get ave of all bm per month

            chartRBM.Series("Series4").Points.AddXY(DR_RBM_LSI3_2F("WWNo"), isNullChangeToZero(DR_RBM_LSI3_2F("totalReOccurBM").ToString))
        Loop
        oConn.Close()

    End Sub

    Private Sub doLoadDailyRBMGraph()
        Dim oConn As New SqlConnection

        Dim critMonth As String = " AND myYear='" & Me.ddlYear.SelectedValue & "' AND myMonth='" & Me.ddlMonth.SelectedValue & "' "
        If ddlMonth.SelectedValue = 0 Then
            critMonth = " AND myYear='" & Me.ddlYear.SelectedValue & "' AND myMonth='" & DateTime.Now.Month & "' "
        End If


        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_RBM_LSI1_2F As String = "SELECT myDay, COUNT(*) as totalReOccurBM FROM viewReportsDailyFLRBM WHERE totalBMCount > 0 AND Process='FL' AND Location='LSI1-2F' " & critMonth & " GROUP BY myDay "
        Dim DC_RBM_LSI1_2F As New SqlCommand(Sql_RBM_LSI1_2F, oConn)
        Dim DR_RBM_LSI1_2F = (DC_RBM_LSI1_2F.ExecuteReader)

        Do While DR_RBM_LSI1_2F.Read
            'get ave of all bm per month

            chartRBM.Series("Series1").Points.AddXY(DR_RBM_LSI1_2F("myDay"), isNullChangeToZero(DR_RBM_LSI1_2F("totalReOccurBM").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_RBM_LSI2_1F2F As String = "SELECT myDay, COUNT(*) as totalReOccurBM  FROM viewReportsDailyFLRBM WHERE totalBMCount > 0 AND Process='FL' AND Location='LSI2-1F2F' " & critMonth & " GROUP BY myDay "
        Dim DC_RBM_LSI2_1F2F As New SqlCommand(Sql_RBM_LSI2_1F2F, oConn)
        Dim DR_RBM_LSI2_1F2F = (DC_RBM_LSI2_1F2F.ExecuteReader)

        Do While DR_RBM_LSI2_1F2F.Read
            'get ave of all bm per month

            chartRBM.Series("Series2").Points.AddXY(DR_RBM_LSI2_1F2F("myDay"), isNullChangeToZero(DR_RBM_LSI2_1F2F("totalReOccurBM").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_RBM_LSI2_3F As String = "SELECT myDay, COUNT(*) as totalReOccurBM FROM viewReportsDailyFLRBM WHERE totalBMCount > 0 AND Process='FL' AND Location='LSI2-3F' " & critMonth & " GROUP BY myDay "
        Dim DC_RBM_LSI2_3F As New SqlCommand(Sql_RBM_LSI2_3F, oConn)
        Dim DR_RBM_LSI2_3F = (DC_RBM_LSI2_3F.ExecuteReader)

        Do While DR_RBM_LSI2_3F.Read
            'get ave of all bm per month

            chartRBM.Series("Series3").Points.AddXY(DR_RBM_LSI2_3F("myDay"), isNullChangeToZero(DR_RBM_LSI2_3F("totalReOccurBM").ToString))
        Loop
        oConn.Close()


        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_RBM_LSI3_2F As String = "SELECT myDay, COUNT(*) as totalReOccurBM  FROM viewReportsDailyFLRBM WHERE totalBMCount > 0 AND Process='FL' AND Location='LSI3-2F' " & critMonth & " GROUP BY myDay "
        Dim DC_RBM_LSI3_2F As New SqlCommand(Sql_RBM_LSI3_2F, oConn)
        Dim DR_RBM_LSI3_2F = (DC_RBM_LSI3_2F.ExecuteReader)

        Do While DR_RBM_LSI3_2F.Read
            'get ave of all bm per month

            chartRBM.Series("Series4").Points.AddXY(DR_RBM_LSI3_2F("myDay"), isNullChangeToZero(DR_RBM_LSI3_2F("totalReOccurBM").ToString))
        Loop
        oConn.Close()

    End Sub

    Private Sub doLoadRBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " MONTHLY RE-OCCURING BM TRANSITION "
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 80
            End If


            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If
        End With

        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim arrLocations() As String = {"LSI1-1F", "LSI1-2F", "LSI2-1F", "LSI2-2F", "LSI2-3F", "LSI3-2F"}

        'Dim Sql_RBM As String = "SELECT * FROM viewReportsFLRBM Where YearRequested='2019'"
        Dim Sql_RBM As String = "SELECT        YEAR(EndOfRepair) AS YearRequested, Process,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'RBM')) AS LSI1_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_7
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'RBM')) AS LSI2_1F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'RBM')) AS LSI2_2F2017,   
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'RBM')) AS LSI2_3F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'RBM')) AS LSI3_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_4
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'RBM')) AS LSI1_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'RBM')) AS LSI2_1F2018,
							   (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'RBM')) AS LSI2_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'RBM')) AS LSI2_3F2018, 
							(SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'RBM')) AS LSI3_2F2018 "

        For Each strLocation As String In arrLocations
            Dim iCtr As Integer = 0
            For Each strMonths As Integer In arrMonths
                Dim startDate As String = DateTime.Now.Year.ToString() & "-" & strMonths & "-01" & " 06:00:00 AM"
                Dim endDate As String = Convert.ToDateTime(strMonths & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(strMonths)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

                Sql_RBM += " ,(SELECT COUNT(bmID) AS ReOccurringBM
							   FROM dbo." & ProcName & "BMMaintenance AS b
							   WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND b.Process=a.Process " & sqlCrit & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND
															 ((SELECT COUNT(bmID) AS myCount
																 FROM dbo." & ProcName & "BMMaintenance
																 WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND (b.bmID <> bmID) AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (b.BMCaseID = BMCaseID) AND (b.MCNo = MCNo) AND (b.Location = Location) AND (b.Process = Process) AND 
																						  (EndOfRepair BETWEEN b.EndOfRepair AND DATEADD(DAY, 3, b.EndOfRepair))) > 1) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(a.EndOfRepair) = YEAR(EndOfRepair)) AND 
														 (Location = '" & strLocation & "')) AS " & strLocation.Replace("-", "_") & "_" & arrMonthName(iCtr) & " "
                iCtr += 1
            Next
        Next

        Sql_RBM += "From dbo." & ProcName & "BMMaintenance AS a
				WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' 
				GROUP BY YEAR(EndOfRepair), Process"

        Dim DC_RBM As New SqlCommand(Sql_RBM, oConn)
        Dim DR_RBM = (DC_RBM.ExecuteReader)

        Dim aveRBM_LSI1_2F As Integer = 0
        Dim aveRBM_LSI2_1F As Integer = 0
        Dim aveRBM_LSI2_2F As Integer = 0
        Dim aveRBM_LSI2_3F As Integer = 0
        Dim aveRBM_LSI3_2F As Integer = 0


        Do While DR_RBM.Read

            Dim tRBM_2017 As Integer = isNullChangeToZero(DR_RBM("LSI1_2F2017").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F2017").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F2017").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F2017").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F2017").ToString)
            Dim tRBM_2018 As Integer = isNullChangeToZero(DR_RBM("LSI1_2F2018").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F2018").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F2018").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F2018").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F2018").ToString)

            Dim tRBM_APR As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString)
            Dim tRBM_MAY As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString)
            Dim tRBM_JUN As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString)
            Dim tRBM_JUL As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString)
            Dim tRBM_AUG As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_AUG").ToString)
            Dim tRBM_SEP As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_SEP").ToString)
            Dim tRBM_OCT As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_OCT").ToString)
            Dim tRBM_NOV As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_NOV").ToString)
            Dim tRBM_DEC As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_DEC").ToString)
            Dim tRBM_JAN As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JAN").ToString)
            Dim tRBM_FEB As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_FEB").ToString)
            Dim tRBM_MAR As Integer = isNullChangeToZero(DR_RBM("LSI1_2F_MAR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAR").ToString)

            If ddlLocID.SelectedValue <> "0" Then

                Dim fldStart As String = ""
                'If ddlLocID.SelectedValue = "LSI2-1F" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                '    fldStart = "LSI2_1F2F"
                'Else
                'Please revised darwin 
                '-------------------------------
                If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                    If ddlLocID.SelectedValue = "LSI1-1F" Then
                        fldStart = "LSI1_2F"
                    Else
                        fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                    End If
                Else
                    fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                End If
                'End If

                tRBM_2017 = isNullChangeToZero(DR_RBM(fldStart & "2017").ToString)
                tRBM_2018 = isNullChangeToZero(DR_RBM(fldStart & "2018").ToString)

                tRBM_APR = isNullChangeToZero(DR_RBM(fldStart & "_APR").ToString)
                tRBM_MAY = isNullChangeToZero(DR_RBM(fldStart & "_MAY").ToString)
                tRBM_JUN = isNullChangeToZero(DR_RBM(fldStart & "_JUN").ToString)
                tRBM_JUL = isNullChangeToZero(DR_RBM(fldStart & "_JUL").ToString)
                tRBM_AUG = isNullChangeToZero(DR_RBM(fldStart & "_AUG").ToString)
                tRBM_SEP = isNullChangeToZero(DR_RBM(fldStart & "_SEP").ToString)
                tRBM_OCT = isNullChangeToZero(DR_RBM(fldStart & "_OCT").ToString)
                tRBM_NOV = isNullChangeToZero(DR_RBM(fldStart & "_NOV").ToString)
                tRBM_DEC = isNullChangeToZero(DR_RBM(fldStart & "_DEC").ToString)
                tRBM_JAN = isNullChangeToZero(DR_RBM(fldStart & "_JAN").ToString)
                tRBM_FEB = isNullChangeToZero(DR_RBM(fldStart & "_FEB").ToString)
                tRBM_MAR = isNullChangeToZero(DR_RBM(fldStart & "_MAR").ToString)
            End If


            Dim myMonth As String = DateTime.Now.Month.ToString

            Select Case (myMonth)
                Case "4"
                    aveRBM_LSI1_2F = isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString)
                    aveRBM_LSI2_1F = isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString)
                    aveRBM_LSI2_2F = isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString)
                    aveRBM_LSI2_3F = isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString)
                    aveRBM_LSI3_2F = isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString)

                Case "5"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString)) / 2
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString)) / 2
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString)) / 2
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString)) / 2
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString)) / 2
                Case "6"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString)) / 3
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString)) / 3
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString)) / 3
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString)) / 3
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString)) / 3
                Case "7"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString)) / 4
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUL").ToString)) / 4
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUL").ToString)) / 4
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString)) / 4
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString)) / 4
                Case "8"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_AUG").ToString)) / 5
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_AUG").ToString)) / 5
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_AUG").ToString)) / 5
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_AUG").ToString)) / 5
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_AUG").ToString)) / 5
                Case "9"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_SEP").ToString)) / 6
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_SEP").ToString)) / 6
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_SEP").ToString)) / 6
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_SEP").ToString)) / 6
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_SEP").ToString)) / 6
                Case "10"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_OCT").ToString)) / 7
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_OCT").ToString)) / 7
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_OCT").ToString)) / 7
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_OCT").ToString)) / 7
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_OCT").ToString)) / 7
                Case "11"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_NOV").ToString)) / 8
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_NOV").ToString)) / 8
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_NOV").ToString)) / 8
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_NOV").ToString)) / 8
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_NOV").ToString)) / 8
                Case "12"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_DEC").ToString)) / 9
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_DEC").ToString)) / 9
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_DEC").ToString)) / 9
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_DEC").ToString)) / 9
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_DEC").ToString)) / 9
                Case "1"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JAN").ToString)) / 10
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JAN").ToString)) / 10
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JAN").ToString)) / 10
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JAN").ToString)) / 10
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JAN").ToString)) / 10
                Case "2"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_FEB").ToString)) / 11
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_FEB").ToString)) / 11
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_FEB").ToString)) / 11
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_FEB").ToString)) / 11
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_FEB").ToString)) / 11
                Case "3"
                    aveRBM_LSI1_2F = (isNullChangeToZero(DR_RBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_RBM("LSI1_2F_MAR").ToString)) / 12
                    aveRBM_LSI2_1F = (isNullChangeToZero(DR_RBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_RBM("LSI2_1F_MAR").ToString)) / 12
                    aveRBM_LSI2_2F = (isNullChangeToZero(DR_RBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_RBM("LSI2_2F_MAR").ToString)) / 12
                    aveRBM_LSI2_3F = (isNullChangeToZero(DR_RBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_RBM("LSI2_3F_MAR").ToString)) / 12
                    aveRBM_LSI3_2F = (isNullChangeToZero(DR_RBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_FEB").ToString) + isNullChangeToZero(DR_RBM("LSI3_2F_MAR").ToString)) / 12
            End Select

            '---------------------------------------------------------
            If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_RBM("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_RBM("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveRBM_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_RBM("LSI1_1F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With

                End If

            Else
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_RBM("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_RBM("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveRBM_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_RBM("LSI1_2F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With

                End If

            End If


            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
                'Bar
                With ChartName
                    .Series("Series7").Points.AddXY("2017", isNullChangeNeg(DR_RBM("LSI2_1F2017").ToString))
                    .Series("Series7").Points.AddXY("2018", isNullChangeNeg(DR_RBM("LSI2_1F2018").ToString))
                    .Series("Series7").Points.AddXY("2019", aveRBM_LSI2_1F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series7").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_RBM("LSI2_1F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                'Bar
                With ChartName
                    .Series("Series2").Points.AddXY("2017", isNullChangeNeg(DR_RBM("LSI2_2F2017").ToString))
                    .Series("Series2").Points.AddXY("2018", isNullChangeNeg(DR_RBM("LSI2_2F2018").ToString))
                    .Series("Series2").Points.AddXY("2019", aveRBM_LSI2_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series2").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_RBM("LSI2_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
                'Bar
                With ChartName
                    .Series("Series3").Points.AddXY("2017", isNullChangeNeg(DR_RBM("LSI2_3F2017").ToString))
                    .Series("Series3").Points.AddXY("2018", isNullChangeNeg(DR_RBM("LSI2_3F2018").ToString))
                    .Series("Series3").Points.AddXY("2019", aveRBM_LSI2_3F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series3").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_RBM("LSI2_3F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
                'Bar
                With ChartName
                    .Series("Series4").Points.AddXY("2017", isNullChangeNeg(DR_RBM("LSI3_2F2017").ToString))
                    .Series("Series4").Points.AddXY("2018", isNullChangeNeg(DR_RBM("LSI3_2F2018").ToString))
                    .Series("Series4").Points.AddXY("2019", aveRBM_LSI3_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series4").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_RBM("LSI3_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Then
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", If(tRBM_2017 >= 5, (tRBM_2017 / 5), -1))
                    .Series("Series6").Points.AddXY("2018", If(tRBM_2018 >= 5, (tRBM_2018 / 5), -1))
                    .Series("Series6").Points.AddXY("2019", ((aveRBM_LSI1_2F + aveRBM_LSI2_1F + aveRBM_LSI2_2F + aveRBM_LSI2_3F + aveRBM_LSI3_2F) / 4))
                    .Series("Series6").Points.AddXY("APR", If(tRBM_APR >= 5, (tRBM_APR / 5), -1))
                    .Series("Series6").Points.AddXY("MAY", If(tRBM_MAY >= 5, (tRBM_MAY / 5), -1))
                    .Series("Series6").Points.AddXY("JUN", If(tRBM_JUN >= 5, (tRBM_JUN / 5), -1))
                    .Series("Series6").Points.AddXY("JUL", If(tRBM_JUL >= 5, (tRBM_JUL / 5), -1))
                    .Series("Series6").Points.AddXY("AUG", If(tRBM_AUG >= 5, (tRBM_AUG / 5), -1))
                    .Series("Series6").Points.AddXY("SEP", If(tRBM_SEP >= 5, (tRBM_SEP / 5), -1))
                    .Series("Series6").Points.AddXY("OCT", If(tRBM_OCT >= 5, (tRBM_OCT / 5), -1))
                    .Series("Series6").Points.AddXY("NOV", If(tRBM_NOV >= 5, (tRBM_NOV / 5), -1))
                    .Series("Series6").Points.AddXY("DEC", If(tRBM_DEC >= 5, (tRBM_DEC / 5), -1))
                    .Series("Series6").Points.AddXY("JAN", If(tRBM_JAN >= 5, (tRBM_JAN / 5), -1))
                    .Series("Series6").Points.AddXY("FEB", If(tRBM_FEB >= 5, (tRBM_FEB / 5), -1))
                    .Series("Series6").Points.AddXY("MAR", If(tRBM_MAR >= 5, (tRBM_MAR / 5), -1))
                End With

            Else
                Dim myAve As Integer = 0
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    myAve = aveRBM_LSI1_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-1F" Then
                    myAve = aveRBM_LSI2_1F
                ElseIf ddlLocID.SelectedValue = "LSI2-2F" Then
                    myAve = aveRBM_LSI2_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-3F" Then
                    myAve = aveRBM_LSI2_3F
                ElseIf ddlLocID.SelectedValue = "LSI3-2F" Then
                    myAve = aveRBM_LSI3_2F
                End If
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", tRBM_2017)
                    .Series("Series6").Points.AddXY("2018", tRBM_2018)
                    .Series("Series6").Points.AddXY("2019", myAve)
                    .Series("Series6").Points.AddXY("APR", tRBM_APR)
                    .Series("Series6").Points.AddXY("MAY", tRBM_MAY)
                    .Series("Series6").Points.AddXY("JUN", tRBM_JUN)
                    .Series("Series6").Points.AddXY("JUL", tRBM_JUL)
                    .Series("Series6").Points.AddXY("AUG", tRBM_AUG)
                    .Series("Series6").Points.AddXY("SEP", tRBM_SEP)
                    .Series("Series6").Points.AddXY("OCT", tRBM_OCT)
                    .Series("Series6").Points.AddXY("NOV", tRBM_NOV)
                    .Series("Series6").Points.AddXY("DEC", tRBM_DEC)
                    .Series("Series6").Points.AddXY("JAN", tRBM_JAN)
                    .Series("Series6").Points.AddXY("FEB", tRBM_FEB)
                    .Series("Series6").Points.AddXY("MAR", tRBM_MAR)

                End With

            End If

        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_RBM_Target As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='TARGET' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='RBM'"
        Dim DC_RBM_Target As New SqlCommand(Sql_RBM_Target, oConn)
        Dim DR_RBM_Target = (DC_RBM_Target.ExecuteReader)


        Do While DR_RBM_Target.Read
            'Line
            ChartName.Series("Series5").Points.AddXY(DR_RBM_Target("LSOption1").ToString, isNullChangeNeg(DR_RBM_Target("LSValue1").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_RBM_Action As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='ACTION LINE' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='RBM'"
        Dim DC_RBM_Action As New SqlCommand(Sql_RBM_Action, oConn)
        Dim DR_RBM_Action = (DC_RBM_Action.ExecuteReader)


        Do While DR_RBM_Action.Read
            'Line
            ChartName.Series("Series8").Points.AddXY(DR_RBM_Action("LSOption1").ToString, isNullChangeNeg(DR_RBM_Action("LSValue1").ToString))
        Loop
        oConn.Close()

        ChartName.Series("Series6").SmartLabelStyle.CalloutLineAnchorCapStyle = LineAnchorCapStyle.None

        If ChartName.Series("Series1").Points.Count = 0 And ChartName.Series("Series7").Points.Count = 0 And ChartName.Series("Series2").Points.Count = 0 And ChartName.Series("Series3").Points.Count = 0 And ChartName.Series("Series4").Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadWWCPGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection
        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " WEEKLY CHANGE PARTS TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 200
            End If


            .ChartAreas("ChartArea1").AxisX.Minimum = wwMin
            .ChartAreas("ChartArea1").AxisX.Maximum = wwMax

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_CP_LSI1_2F As String = "SELECT * FROM viewReportsWWFLCP WHERE Process='FL' AND Location='LSI1-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_CP_LSI1_2F As String = "SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty,COUNT(bmID) AS totalBMCount, { fn WEEK(EndOfRepair) } AS WWNo, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ((ChangePartsInsNewReworked1 <> '') OR
								  (ChangePartsInsNewReworked2 <> '') OR
								  (ChangePartsInsNewReworked3 <> '') OR
								  (ChangePartsInsNewReworked4 <> '') OR
								  (ChangePartsInsNewReworked5 <> ''))
						GROUP BY { fn WEEK(EndOfRepair) }, MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_CP_LSI1_2F As New SqlCommand(Sql_CP_LSI1_2F, oConn)
            Dim DR_CP_LSI1_2F = (DC_CP_LSI1_2F.ExecuteReader)

            Do While DR_CP_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(DR_CP_LSI1_2F("WWNo"), isNullChangeToZero(DR_CP_LSI1_2F("totalCPQty").ToString))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_CP_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLCP WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_CP_LSI2_1F As String = "SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty,COUNT(bmID) AS totalBMCount, { fn WEEK(EndOfRepair) } AS WWNo, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ((ChangePartsInsNewReworked1 <> '') OR
								  (ChangePartsInsNewReworked2 <> '') OR
								  (ChangePartsInsNewReworked3 <> '') OR
								  (ChangePartsInsNewReworked4 <> '') OR
								  (ChangePartsInsNewReworked5 <> ''))
						GROUP BY { fn WEEK(EndOfRepair) }, MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_CP_LSI2_1F As New SqlCommand(Sql_CP_LSI2_1F, oConn)
            Dim DR_CP_LSI2_1F = (DC_CP_LSI2_1F.ExecuteReader)

            Do While DR_CP_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(DR_CP_LSI2_1F("WWNo"), isNullChangeToZero(DR_CP_LSI2_1F("totalCPQty").ToString))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_CP_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLCP WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_CP_LSI2_2F As String = "SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty,COUNT(bmID) AS totalBMCount, { fn WEEK(EndOfRepair) } AS WWNo, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ((ChangePartsInsNewReworked1 <> '') OR
								  (ChangePartsInsNewReworked2 <> '') OR
								  (ChangePartsInsNewReworked3 <> '') OR
								  (ChangePartsInsNewReworked4 <> '') OR
								  (ChangePartsInsNewReworked5 <> ''))
						GROUP BY { fn WEEK(EndOfRepair) }, MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_CP_LSI2_2F As New SqlCommand(Sql_CP_LSI2_2F, oConn)
            Dim DR_CP_LSI2_2F = (DC_CP_LSI2_2F.ExecuteReader)

            Do While DR_CP_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(DR_CP_LSI2_2F("WWNo"), isNullChangeToZero(DR_CP_LSI2_2F("totalCPQty").ToString))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_CP_LSI2_3F As String = "SELECT * FROM viewReportsWWFLCP WHERE Process='FL' AND Location='LSI2-3F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_CP_LSI2_3F As String = "SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty,COUNT(bmID) AS totalBMCount, { fn WEEK(EndOfRepair) } AS WWNo, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ((ChangePartsInsNewReworked1 <> '') OR
								  (ChangePartsInsNewReworked2 <> '') OR
								  (ChangePartsInsNewReworked3 <> '') OR
								  (ChangePartsInsNewReworked4 <> '') OR
								  (ChangePartsInsNewReworked5 <> ''))
						GROUP BY { fn WEEK(EndOfRepair) }, MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_CP_LSI2_3F As New SqlCommand(Sql_CP_LSI2_3F, oConn)
            Dim DR_CP_LSI2_3F = (DC_CP_LSI2_3F.ExecuteReader)

            Do While DR_CP_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(DR_CP_LSI2_3F("WWNo"), isNullChangeToZero(DR_CP_LSI2_3F("totalCPQty").ToString))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_CP_LSI3_2F As String = "SELECT * FROM viewReportsWWFLCP WHERE Process='FL' AND Location='LSI3-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_CP_LSI3_2F As String = "SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty,COUNT(bmID) AS totalBMCount, { fn WEEK(EndOfRepair) } AS WWNo, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location='LSI3-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ((ChangePartsInsNewReworked1 <> '') OR
								  (ChangePartsInsNewReworked2 <> '') OR
								  (ChangePartsInsNewReworked3 <> '') OR
								  (ChangePartsInsNewReworked4 <> '') OR
								  (ChangePartsInsNewReworked5 <> ''))
						GROUP BY { fn WEEK(EndOfRepair) }, MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_CP_LSI3_2F As New SqlCommand(Sql_CP_LSI3_2F, oConn)
            Dim DR_CP_LSI3_2F = (DC_CP_LSI3_2F.ExecuteReader)

            Do While DR_CP_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(DR_CP_LSI3_2F("WWNo"), isNullChangeToZero(DR_CP_LSI3_2F("totalCPQty").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadWWQBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection
        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " WEEKLY QUALITY BM TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 100
            End If


            .ChartAreas("ChartArea1").AxisX.Minimum = wwMin
            .ChartAreas("ChartArea1").AxisX.Maximum = wwMax

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI1_2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI1-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI1_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2)
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI1_2F As New SqlCommand(Sql_QBM_LSI1_2F, oConn)
            Dim DR_QBM_LSI1_2F = (DC_QBM_LSI1_2F.ExecuteReader)

            Do While DR_QBM_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(DR_QBM_LSI1_2F("WWNo"), isNullChangeToZero(DR_QBM_LSI1_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI2_1F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2)
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI2_1F As New SqlCommand(Sql_QBM_LSI2_1F, oConn)
            Dim DR_QBM_LSI2_1F = (DC_QBM_LSI2_1F.ExecuteReader)

            Do While DR_QBM_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(DR_QBM_LSI2_1F("WWNo"), isNullChangeToZero(DR_QBM_LSI2_1F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI2_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2)
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI2_2F As New SqlCommand(Sql_QBM_LSI2_2F, oConn)
            Dim DR_QBM_LSI2_2F = (DC_QBM_LSI2_2F.ExecuteReader)

            Do While DR_QBM_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(DR_QBM_LSI2_2F("WWNo"), isNullChangeToZero(DR_QBM_LSI2_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_3F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI2-3F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI2_3F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2)
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI2_3F As New SqlCommand(Sql_QBM_LSI2_3F, oConn)
            Dim DR_QBM_LSI2_3F = (DC_QBM_LSI2_3F.ExecuteReader)

            Do While DR_QBM_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(DR_QBM_LSI2_3F("WWNo"), isNullChangeToZero(DR_QBM_LSI2_3F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI3_2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI3-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI3_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location='LSI2-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2)
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI3_2F As New SqlCommand(Sql_QBM_LSI3_2F, oConn)
            Dim DR_QBM_LSI3_2F = (DC_QBM_LSI3_2F.ExecuteReader)

            Do While DR_QBM_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(DR_QBM_LSI3_2F("WWNo"), isNullChangeToZero(DR_QBM_LSI3_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadWWQTYBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection
        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        If cbIsINSPNPMRelated.Checked = True Then
            sqlCrit += "AND BMINSPN='PM Related'"
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " WEEKLY QUANTITY BM TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                If ddlPMEE.SelectedItem.Text = "EE" Then
                    .ChartAreas("ChartArea1").AxisY.Maximum = 300
                Else
                    .ChartAreas("ChartArea1").AxisY.Maximum = 1000
                End If
            End If

            .ChartAreas("ChartArea1").AxisX.Minimum = wwMin
            .ChartAreas("ChartArea1").AxisX.Maximum = wwMax

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI1_2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI1-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI1_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI1_2F As New SqlCommand(Sql_QBM_LSI1_2F, oConn)
            Dim DR_QBM_LSI1_2F = (DC_QBM_LSI1_2F.ExecuteReader)

            Do While DR_QBM_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(DR_QBM_LSI1_2F("WWNo"), isNullChangeToZero(DR_QBM_LSI1_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI2_1F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI2_1F As New SqlCommand(Sql_QBM_LSI2_1F, oConn)
            Dim DR_QBM_LSI2_1F = (DC_QBM_LSI2_1F.ExecuteReader)

            Do While DR_QBM_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(DR_QBM_LSI2_1F("WWNo"), isNullChangeToZero(DR_QBM_LSI2_1F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI2_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI2_2F As New SqlCommand(Sql_QBM_LSI2_2F, oConn)
            Dim DR_QBM_LSI2_2F = (DC_QBM_LSI2_2F.ExecuteReader)

            Do While DR_QBM_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(DR_QBM_LSI2_2F("WWNo"), isNullChangeToZero(DR_QBM_LSI2_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_3F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI2-3F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI2_3F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) 
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI2_3F As New SqlCommand(Sql_QBM_LSI2_3F, oConn)
            Dim DR_QBM_LSI2_3F = (DC_QBM_LSI2_3F.ExecuteReader)

            Do While DR_QBM_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(DR_QBM_LSI2_3F("WWNo"), isNullChangeToZero(DR_QBM_LSI2_3F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI3_2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI3-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI3_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location='LSI2-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) 
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI3_2F As New SqlCommand(Sql_QBM_LSI3_2F, oConn)
            Dim DR_QBM_LSI3_2F = (DC_QBM_LSI3_2F.ExecuteReader)

            Do While DR_QBM_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(DR_QBM_LSI3_2F("WWNo"), isNullChangeToZero(DR_QBM_LSI3_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadWWAKAPENBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection
        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " WEEKLY AKAPEN BM TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "WORK WEEK"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 200

            End If

            .ChartAreas("ChartArea1").AxisX.Minimum = wwMin
            .ChartAreas("ChartArea1").AxisX.Maximum = wwMax

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI1_2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI1-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI1_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location='LSI1-2F' AND (BMStatusID IN (14))
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI1_2F As New SqlCommand(Sql_QBM_LSI1_2F, oConn)
            Dim DR_QBM_LSI1_2F = (DC_QBM_LSI1_2F.ExecuteReader)

            Do While DR_QBM_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(DR_QBM_LSI1_2F("WWNo"), isNullChangeToZero(DR_QBM_LSI1_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI2_1F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND (Location='LSI2-1F') AND (BMStatusID IN (14))
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI2_1F As New SqlCommand(Sql_QBM_LSI2_1F, oConn)
            Dim DR_QBM_LSI2_1F = (DC_QBM_LSI2_1F.ExecuteReader)

            Do While DR_QBM_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(DR_QBM_LSI2_1F("WWNo"), isNullChangeToZero(DR_QBM_LSI2_1F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI2_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND (Location='LSI2-2F') AND (BMStatusID IN (14))
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI2_2F As New SqlCommand(Sql_QBM_LSI2_2F, oConn)
            Dim DR_QBM_LSI2_2F = (DC_QBM_LSI2_2F.ExecuteReader)

            Do While DR_QBM_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(DR_QBM_LSI2_2F("WWNo"), isNullChangeToZero(DR_QBM_LSI2_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_3F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI2-3F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI2_3F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location='LSI2-3F' AND (BMStatusID IN (14)) 
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI2_3F As New SqlCommand(Sql_QBM_LSI2_3F, oConn)
            Dim DR_QBM_LSI2_3F = (DC_QBM_LSI2_3F.ExecuteReader)

            Do While DR_QBM_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(DR_QBM_LSI2_3F("WWNo"), isNullChangeToZero(DR_QBM_LSI2_3F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI3_2F As String = "SELECT * FROM viewReportsWWFLQBM WHERE Process='FL' AND Location='LSI3-2F' AND (WWNo BETWEEN " & wwMin & " AND " & wwMax & ") "
            Dim Sql_QBM_LSI3_2F As String = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo
						FROM dbo." & ProcName & "BMMaintenance AS a
						WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") AND Location='LSI2-2F' AND (BMStatusID IN (14)) 
						GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"
            Dim DC_QBM_LSI3_2F As New SqlCommand(Sql_QBM_LSI3_2F, oConn)
            Dim DR_QBM_LSI3_2F = (DC_QBM_LSI3_2F.ExecuteReader)

            Do While DR_QBM_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(DR_QBM_LSI3_2F("WWNo"), isNullChangeToZero(DR_QBM_LSI3_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadDailyCPBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        Dim critMonth As String = " AND EndOfRepair BETWEEN '" & tbxDateFrom.Text & " 6:00:00 AM' AND '" & Convert.ToDateTime(tbxDateTo.Text).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM' "

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " DAILY MTTR TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "DAYS"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 200
            End If


            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_CP_LSI1_2F As String = "SELECT * FROM viewReportsDailyFLChangeParts WHERE Process='FL' AND Location='LSI1-2F' " & critMonth
            Dim Sql_CP_LSI1_2F As String = "SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty, COUNT(bmID) AS totalBMCount, DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location
							FROM  dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ((ChangePartsInsNewReworked1 <> '') OR
								  (ChangePartsInsNewReworked2 <> '') OR
								  (ChangePartsInsNewReworked3 <> '') OR
								  (ChangePartsInsNewReworked4 <> '') OR
								  (ChangePartsInsNewReworked5 <> ''))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_CP_LSI1_2F As New SqlCommand(Sql_CP_LSI1_2F, oConn)
            Dim DR_CP_LSI1_2F = (DC_CP_LSI1_2F.ExecuteReader)

            Do While DR_CP_LSI1_2F.Read
                'get ave of all bm per month

                chartCP.Series("Series1").Points.AddXY(Convert.ToDateTime(DR_CP_LSI1_2F("myMonth") & "-" & DR_CP_LSI1_2F("myYear") & "-" & DR_CP_LSI1_2F("myDay")), isNullChangeToZero(DR_CP_LSI1_2F("totalCPQty").ToString))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_CP_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLChangeParts WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_CP_LSI2_1F As String = "SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty, COUNT(bmID) AS totalBMCount, DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location
							FROM  dbo." & ProcName & "BMMaintenance AS a
							WHERE PMCategoryID=1 AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ((ChangePartsInsNewReworked1 <> '') OR
								  (ChangePartsInsNewReworked2 <> '') OR
								  (ChangePartsInsNewReworked3 <> '') OR
								  (ChangePartsInsNewReworked4 <> '') OR
								  (ChangePartsInsNewReworked5 <> ''))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_CP_LSI2_1F As New SqlCommand(Sql_CP_LSI2_1F, oConn)
            Dim DR_CP_LSI2_1F = (DC_CP_LSI2_1F.ExecuteReader)

            Do While DR_CP_LSI2_1F.Read
                'get ave of all bm per month

                chartCP.Series("Series7").Points.AddXY(Convert.ToDateTime(DR_CP_LSI2_1F("myMonth") & "-" & DR_CP_LSI2_1F("myYear") & "-" & DR_CP_LSI2_1F("myDay")), isNullChangeToZero(DR_CP_LSI2_1F("totalCPQty").ToString))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_CP_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLChangeParts WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_CP_LSI2_2F As String = "SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty, COUNT(bmID) AS totalBMCount, DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location
							FROM  dbo." & ProcName & "BMMaintenance AS a
							WHERE PMCategoryID=1 AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ((ChangePartsInsNewReworked1 <> '') OR
								  (ChangePartsInsNewReworked2 <> '') OR
								  (ChangePartsInsNewReworked3 <> '') OR
								  (ChangePartsInsNewReworked4 <> '') OR
								  (ChangePartsInsNewReworked5 <> ''))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_CP_LSI2_2F As New SqlCommand(Sql_CP_LSI2_2F, oConn)
            Dim DR_CP_LSI2_2F = (DC_CP_LSI2_2F.ExecuteReader)

            Do While DR_CP_LSI2_2F.Read
                'get ave of all bm per month

                chartCP.Series("Series2").Points.AddXY(Convert.ToDateTime(DR_CP_LSI2_2F("myMonth") & "-" & DR_CP_LSI2_2F("myYear") & "-" & DR_CP_LSI2_2F("myDay")), isNullChangeToZero(DR_CP_LSI2_2F("totalCPQty").ToString))
            Loop
            oConn.Close()

        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            Dim Sql_CP_LSI2_3F As String = "SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty, COUNT(bmID) AS totalBMCount, DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location
							FROM  dbo." & ProcName & "BMMaintenance AS a
							WHERE PMCategoryID=1 AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ((ChangePartsInsNewReworked1 <> '') OR
								  (ChangePartsInsNewReworked2 <> '') OR
								  (ChangePartsInsNewReworked3 <> '') OR
								  (ChangePartsInsNewReworked4 <> '') OR
								  (ChangePartsInsNewReworked5 <> ''))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_CP_LSI2_3F As New SqlCommand(Sql_CP_LSI2_3F, oConn)
            Dim DR_CP_LSI2_3F = (DC_CP_LSI2_3F.ExecuteReader)

            Do While DR_CP_LSI2_3F.Read
                'get ave of all bm per month

                chartCP.Series("Series3").Points.AddXY(Convert.ToDateTime(DR_CP_LSI2_3F("myMonth") & "-" & DR_CP_LSI2_3F("myYear") & "-" & DR_CP_LSI2_3F("myDay")), isNullChangeToZero(DR_CP_LSI2_3F("totalCPQty").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_CP_LSI3_2F As String = "SELECT * FROM viewReportsDailyFLChangeParts WHERE Process='FL' AND Location='LSI3-2F' " & critMonth
            Dim Sql_CP_LSI3_2F As String = "SELECT SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty, COUNT(bmID) AS totalBMCount, DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location
							FROM  dbo.FLBMMaintenance AS a
							WHERE PMCategoryID=1 AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI3-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ((ChangePartsInsNewReworked1 <> '') OR
								  (ChangePartsInsNewReworked2 <> '') OR
								  (ChangePartsInsNewReworked3 <> '') OR
								  (ChangePartsInsNewReworked4 <> '') OR
								  (ChangePartsInsNewReworked5 <> ''))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_CP_LSI3_2F As New SqlCommand(Sql_CP_LSI3_2F, oConn)
            Dim DR_CP_LSI3_2F = (DC_CP_LSI3_2F.ExecuteReader)

            Do While DR_CP_LSI3_2F.Read
                'get ave of all bm per month

                chartCP.Series("Series4").Points.AddXY(Convert.ToDateTime(DR_CP_LSI3_2F("myMonth") & "-" & DR_CP_LSI3_2F("myYear") & "-" & DR_CP_LSI3_2F("myDay")), isNullChangeToZero(DR_CP_LSI3_2F("totalCPQty").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadDailyQBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        Dim critMonth As String = " AND EndOfRepair BETWEEN '" & tbxDateFrom.Text & " 6:00:00 AM' AND '" & Convert.ToDateTime(tbxDateTo.Text).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM' "

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " DAILY QUALITY BM TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "DAYS"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 100
            End If


            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI1_2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI1-2F' " & critMonth
            Dim Sql_QBM_LSI1_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2)
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI1_2F As New SqlCommand(Sql_QBM_LSI1_2F, oConn)
            Dim DR_QBM_LSI1_2F = (DC_QBM_LSI1_2F.ExecuteReader)

            Do While DR_QBM_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI1_2F("myMonth") & "-" & DR_QBM_LSI1_2F("myYear") & "-" & DR_QBM_LSI1_2F("myDay")), isNullChangeToZero(DR_QBM_LSI1_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_QBM_LSI2_1F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2)
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI2_1F As New SqlCommand(Sql_QBM_LSI2_1F, oConn)
            Dim DR_QBM_LSI2_1F = (DC_QBM_LSI2_1F.ExecuteReader)

            Do While DR_QBM_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI2_1F("myMonth") & "-" & DR_QBM_LSI2_1F("myYear") & "-" & DR_QBM_LSI2_1F("myDay")), isNullChangeToZero(DR_QBM_LSI2_1F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_QBM_LSI2_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2)
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI2_2F As New SqlCommand(Sql_QBM_LSI2_2F, oConn)
            Dim DR_QBM_LSI2_2F = (DC_QBM_LSI2_2F.ExecuteReader)

            Do While DR_QBM_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI2_2F("myMonth") & "-" & DR_QBM_LSI2_2F("myYear") & "-" & DR_QBM_LSI2_2F("myDay")), isNullChangeToZero(DR_QBM_LSI2_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_3F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI2-3F' " & critMonth
            Dim Sql_QBM_LSI2_3F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2)
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI2_3F As New SqlCommand(Sql_QBM_LSI2_3F, oConn)
            Dim DR_QBM_LSI2_3F = (DC_QBM_LSI2_3F.ExecuteReader)

            Do While DR_QBM_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI2_3F("myMonth") & "-" & DR_QBM_LSI2_3F("myYear") & "-" & DR_QBM_LSI2_3F("myDay")), isNullChangeToZero(DR_QBM_LSI2_3F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI3_2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI3-2F' " & critMonth
            Dim Sql_QBM_LSI3_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI3-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2)
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI3_2F As New SqlCommand(Sql_QBM_LSI3_2F, oConn)
            Dim DR_QBM_LSI3_2F = (DC_QBM_LSI3_2F.ExecuteReader)

            Do While DR_QBM_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI3_2F("myMonth") & "-" & DR_QBM_LSI3_2F("myYear") & "-" & DR_QBM_LSI3_2F("myDay")), isNullChangeToZero(DR_QBM_LSI3_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadDailyQTYBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        Dim critMonth As String = " AND EndOfRepair BETWEEN '" & tbxDateFrom.Text & " 6:00:00 AM' AND '" & Convert.ToDateTime(tbxDateTo.Text).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM' "

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        If cbIsINSPNPMRelated.Checked = True Then
            sqlCrit += "AND BMINSPN='PM Related'"
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " DAILY QUANTITY BM TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "DAYS"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                If ddlPMEE.SelectedItem.Text = "EE" Then
                    .ChartAreas("ChartArea1").AxisY.Maximum = 300
                Else
                    .ChartAreas("ChartArea1").AxisY.Maximum = 1000
                End If
            End If


            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI1_2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI1-2F' " & critMonth
            Dim Sql_QBM_LSI1_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location LIKE 'LSI1%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI1_2F As New SqlCommand(Sql_QBM_LSI1_2F, oConn)
            Dim DR_QBM_LSI1_2F = (DC_QBM_LSI1_2F.ExecuteReader)

            Do While DR_QBM_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI1_2F("myMonth") & "-" & DR_QBM_LSI1_2F("myYear") & "-" & DR_QBM_LSI1_2F("myDay")), isNullChangeToZero(DR_QBM_LSI1_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_QBM_LSI2_1F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-1F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI2_1F As New SqlCommand(Sql_QBM_LSI2_1F, oConn)
            Dim DR_QBM_LSI2_1F = (DC_QBM_LSI2_1F.ExecuteReader)

            Do While DR_QBM_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI2_1F("myMonth") & "-" & DR_QBM_LSI2_1F("myYear") & "-" & DR_QBM_LSI2_1F("myDay")), isNullChangeToZero(DR_QBM_LSI2_1F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_QBM_LSI2_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-2F') AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI2_2F As New SqlCommand(Sql_QBM_LSI2_2F, oConn)
            Dim DR_QBM_LSI2_2F = (DC_QBM_LSI2_2F.ExecuteReader)

            Do While DR_QBM_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI2_2F("myMonth") & "-" & DR_QBM_LSI2_2F("myYear") & "-" & DR_QBM_LSI2_2F("myDay")), isNullChangeToZero(DR_QBM_LSI2_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_3F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI2-3F' " & critMonth
            Dim Sql_QBM_LSI2_3F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI2-3F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI2_3F As New SqlCommand(Sql_QBM_LSI2_3F, oConn)
            Dim DR_QBM_LSI2_3F = (DC_QBM_LSI2_3F.ExecuteReader)

            Do While DR_QBM_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI2_3F("myMonth") & "-" & DR_QBM_LSI2_3F("myYear") & "-" & DR_QBM_LSI2_3F("myDay")), isNullChangeToZero(DR_QBM_LSI2_3F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI3_2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI3-2F' " & critMonth
            Dim Sql_QBM_LSI3_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI3-2F' AND (BMStatusID IN (4, 8, 11, 12, 13, 14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI3_2F As New SqlCommand(Sql_QBM_LSI3_2F, oConn)
            Dim DR_QBM_LSI3_2F = (DC_QBM_LSI3_2F.ExecuteReader)

            Do While DR_QBM_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI3_2F("myMonth") & "-" & DR_QBM_LSI3_2F("myYear") & "-" & DR_QBM_LSI3_2F("myDay")), isNullChangeToZero(DR_QBM_LSI3_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadDailyAKAPENBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        Dim critMonth As String = " AND EndOfRepair BETWEEN '" & tbxDateFrom.Text & " 6:00:00 AM' AND '" & Convert.ToDateTime(tbxDateTo.Text).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM' "

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " DAILY MTTR TRANSITION "
            .ChartAreas("ChartArea1").AxisX.Title = "DAYS"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 200
            End If

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If

        End With

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI1_2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI1-2F' " & critMonth
            Dim Sql_QBM_LSI1_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location LIKE 'LSI1%' AND (BMStatusID IN (14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI1_2F As New SqlCommand(Sql_QBM_LSI1_2F, oConn)
            Dim DR_QBM_LSI1_2F = (DC_QBM_LSI1_2F.ExecuteReader)

            Do While DR_QBM_LSI1_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series1").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI1_2F("myMonth") & "-" & DR_QBM_LSI1_2F("myYear") & "-" & DR_QBM_LSI1_2F("myDay")), isNullChangeToZero(DR_QBM_LSI1_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_QBM_LSI2_1F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-1F') AND (BMStatusID IN (14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI2_1F As New SqlCommand(Sql_QBM_LSI2_1F, oConn)
            Dim DR_QBM_LSI2_1F = (DC_QBM_LSI2_1F.ExecuteReader)

            Do While DR_QBM_LSI2_1F.Read
                'get ave of all bm per month

                ChartName.Series("Series7").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI2_1F("myMonth") & "-" & DR_QBM_LSI2_1F("myYear") & "-" & DR_QBM_LSI2_1F("myDay")), isNullChangeToZero(DR_QBM_LSI2_1F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_1F2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI2-1F2F' " & critMonth
            Dim Sql_QBM_LSI2_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND (Location='LSI2-2F') AND (BMStatusID IN (14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI2_2F As New SqlCommand(Sql_QBM_LSI2_2F, oConn)
            Dim DR_QBM_LSI2_2F = (DC_QBM_LSI2_2F.ExecuteReader)

            Do While DR_QBM_LSI2_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series2").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI2_2F("myMonth") & "-" & DR_QBM_LSI2_2F("myYear") & "-" & DR_QBM_LSI2_2F("myDay")), isNullChangeToZero(DR_QBM_LSI2_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI2_3F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI2-3F' " & critMonth
            Dim Sql_QBM_LSI2_3F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI2-3F' AND (BMStatusID IN (14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI2_3F As New SqlCommand(Sql_QBM_LSI2_3F, oConn)
            Dim DR_QBM_LSI2_3F = (DC_QBM_LSI2_3F.ExecuteReader)

            Do While DR_QBM_LSI2_3F.Read
                'get ave of all bm per month

                ChartName.Series("Series3").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI2_3F("myMonth") & "-" & DR_QBM_LSI2_3F("myYear") & "-" & DR_QBM_LSI2_3F("myDay")), isNullChangeToZero(DR_QBM_LSI2_3F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()
            'Dim Sql_QBM_LSI3_2F As String = "SELECT * FROM viewReportsDailyFLQBM WHERE Process='FL' AND Location='LSI3-2F' " & critMonth
            Dim Sql_QBM_LSI3_2F As String = "SELECT DAY(EndOfRepair) AS myDay, MONTH(EndOfRepair) AS myMonth, YEAR(EndOfRepair) AS myYear, Process, Location, COUNT(bmID) AS totalBMCount
							FROM dbo." & ProcName & "BMMaintenance AS a
							WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & critMonth & " AND Location='LSI3-2F' AND (BMStatusID IN (14))
							GROUP BY DAY(EndOfRepair), MONTH(EndOfRepair), YEAR(EndOfRepair), Process, Location"
            Dim DC_QBM_LSI3_2F As New SqlCommand(Sql_QBM_LSI3_2F, oConn)
            Dim DR_QBM_LSI3_2F = (DC_QBM_LSI3_2F.ExecuteReader)

            Do While DR_QBM_LSI3_2F.Read
                'get ave of all bm per month

                ChartName.Series("Series4").Points.AddXY(Convert.ToDateTime(DR_QBM_LSI3_2F("myMonth") & "-" & DR_QBM_LSI3_2F("myYear") & "-" & DR_QBM_LSI3_2F("myDay")), isNullChangeToZero(DR_QBM_LSI3_2F("totalBMCount").ToString))
            Loop
            oConn.Close()
        End If

        If ChartName.Series(0).Points.Count = 0 And ChartName.Series(1).Points.Count = 0 And ChartName.Series(2).Points.Count = 0 And ChartName.Series(3).Points.Count = 0 And ChartName.Series(4).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub doLoadQBMGraph(ChartName As Chart, ProcName As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        With ChartName
            .Titles("titleALL").Text = ProcName & " MONTHLY QUALITY BM TRANSITION "
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                .ChartAreas("ChartArea1").AxisY.Maximum = 100
            End If

            .Series("Series1").IsVisibleInLegend = False
            .Series("Series7").IsVisibleInLegend = False
            .Series("Series2").IsVisibleInLegend = False
            .Series("Series3").IsVisibleInLegend = False
            .Series("Series4").IsVisibleInLegend = False

            If ddlLocID.SelectedValue <> "0" Then
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then .Series("Series1").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-1F" Then .Series("Series7").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-2F" Then .Series("Series2").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI2-3F" Then .Series("Series3").IsVisibleInLegend = True
                If ddlLocID.SelectedValue = "LSI3-2F" Then .Series("Series4").IsVisibleInLegend = True
            Else
                .Series("Series1").IsVisibleInLegend = True
                .Series("Series7").IsVisibleInLegend = True
                .Series("Series2").IsVisibleInLegend = True
                .Series("Series3").IsVisibleInLegend = True
                .Series("Series4").IsVisibleInLegend = True
            End If
        End With

        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim arrLocations() As String = {"LSI1-1F", "LSI1-2F", "LSI2-1F", "LSI2-2F", "LSI2-3F", "LSI3-2F"}


        'Dim Sql_QBM As String = "SELECT * FROM viewReportsFLQBM Where YearRequested='2019'"
        Dim Sql_QBM As String = "SELECT        YEAR(EndOfRepair) AS YearRequested, Process,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI1_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI2_1F2017,
							   (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI2_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI2_3F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2017') AND (LSOption2 = 'QBM')) AS LSI3_2F2017,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_4
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI1-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI1_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI2_1F2018,
							   (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_3
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-1F/LSI2-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI2_2F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_2
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI2-3F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI2_3F2018,
							 (SELECT        LSValue1
							   FROM            dbo.LookupSettings AS LookupSettings_1
							   WHERE        (LSProcess = '" & ProcName & "') AND (LSLocation = 'LSI3-2F') AND (LSName = 'BENCHMARK') AND (LSType = 'REPORTS') AND (LSOption1 = '2018') AND (LSOption2 = 'QBM')) AS LSI3_2F2018 "

        For Each strLocation As String In arrLocations
            Dim iCtr As Integer = 0
            For Each strMonths As Integer In arrMonths
                Dim startDate As String = DateTime.Now.Year.ToString() & "-" & strMonths & "-01" & " 06:00:00 AM"
                Dim endDate As String = Convert.ToDateTime(strMonths & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(strMonths)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

                Sql_QBM += " ,(SELECT COUNT(bmID) AS QualityBM
							   FROM dbo." & ProcName & "BMMaintenance AS b
							   WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND b.Process=a.Process " & sqlCrit & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (AcredBMContentID = 2) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') And (YEAR(a.EndOfRepair) = YEAR(EndOfRepair)) AND (Location = '" & strLocation & "')) AS " & strLocation.Replace("-", "_") & "_" & arrMonthName(iCtr) & " "
                iCtr += 1
            Next
        Next

        Sql_QBM += " From  dbo." & ProcName & "BMMaintenance AS a
				WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND a.Process='" & ProcName & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' 
				GROUP BY YEAR(EndOfRepair), Process"
        Dim DC_QBM As New SqlCommand(Sql_QBM, oConn)
        Dim DR_QBM = (DC_QBM.ExecuteReader)

        Dim aveQBM_LSI1_2F As Integer = 0
        Dim aveQBM_LSI2_1F As Integer = 0
        Dim aveQBM_LSI2_2F As Integer = 0
        Dim aveQBM_LSI2_3F As Integer = 0
        Dim aveQBM_LSI3_2F As Integer = 0


        Do While DR_QBM.Read

            Dim tQBM_2017 As Integer = isNullChangeToZero(DR_QBM("LSI1_2F2017").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F2017").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F2017").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F2017").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F2017").ToString)
            Dim tQBM_2018 As Integer = isNullChangeToZero(DR_QBM("LSI1_2F2018").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F2018").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F2018").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F2018").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F2018").ToString)

            Dim tQBM_APR As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString)
            Dim tQBM_MAY As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString)
            Dim tQBM_JUN As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString)
            Dim tQBM_JUL As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString)
            Dim tQBM_AUG As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_AUG").ToString)
            Dim tQBM_SEP As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_SEP").ToString)
            Dim tQBM_OCT As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_OCT").ToString)
            Dim tQBM_NOV As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_NOV").ToString)
            Dim tQBM_DEC As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_DEC").ToString)
            Dim tQBM_JAN As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JAN").ToString)
            Dim tQBM_FEB As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_FEB").ToString)
            Dim tQBM_MAR As Integer = isNullChangeToZero(DR_QBM("LSI1_2F_MAR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAR").ToString)


            If ddlLocID.SelectedValue <> "0" Then

                Dim fldStart As String = ""
                'If ddlLocID.SelectedValue = "LSI2-1F" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                '    fldStart = "LSI2_1F2F"
                'Else
                'Please revised darwin 
                '-------------------------------
                If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                    If ddlLocID.SelectedValue = "LSI1-1F" Then
                        fldStart = "LSI1_2F"
                    Else
                        fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                    End If
                Else
                    fldStart = ddlLocID.SelectedValue.Replace("-", "_")
                End If
                'End If

                tQBM_2017 = isNullChangeToZero(DR_QBM(fldStart & "2017").ToString)
                tQBM_2018 = isNullChangeToZero(DR_QBM(fldStart & "2018").ToString)

                tQBM_APR = isNullChangeToZero(DR_QBM(fldStart & "_APR").ToString)
                tQBM_MAY = isNullChangeToZero(DR_QBM(fldStart & "_MAY").ToString)
                tQBM_JUN = isNullChangeToZero(DR_QBM(fldStart & "_JUN").ToString)
                tQBM_JUL = isNullChangeToZero(DR_QBM(fldStart & "_JUL").ToString)
                tQBM_AUG = isNullChangeToZero(DR_QBM(fldStart & "_AUG").ToString)
                tQBM_SEP = isNullChangeToZero(DR_QBM(fldStart & "_SEP").ToString)
                tQBM_OCT = isNullChangeToZero(DR_QBM(fldStart & "_OCT").ToString)
                tQBM_NOV = isNullChangeToZero(DR_QBM(fldStart & "_NOV").ToString)
                tQBM_DEC = isNullChangeToZero(DR_QBM(fldStart & "_DEC").ToString)
                tQBM_JAN = isNullChangeToZero(DR_QBM(fldStart & "_JAN").ToString)
                tQBM_FEB = isNullChangeToZero(DR_QBM(fldStart & "_FEB").ToString)
                tQBM_MAR = isNullChangeToZero(DR_QBM(fldStart & "_MAR").ToString)

            End If

            Dim myMonth As String = DateTime.Now.Month.ToString

            Select Case (myMonth)
                Case "4"
                    aveQBM_LSI1_2F = isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString)
                    aveQBM_LSI2_1F = isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString)
                    aveQBM_LSI2_2F = isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString)
                    aveQBM_LSI2_3F = isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString)
                    aveQBM_LSI3_2F = isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString)

                Case "5"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString)) / 2
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString)) / 2
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString)) / 2
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString)) / 2
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString)) / 2
                Case "6"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString)) / 3
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString)) / 3
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString)) / 3
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString)) / 3
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString)) / 3
                Case "7"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString)) / 4
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUL").ToString)) / 4
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUL").ToString)) / 4
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString)) / 4
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString)) / 4
                Case "8"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_AUG").ToString)) / 5
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_AUG").ToString)) / 5
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_AUG").ToString)) / 5
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_AUG").ToString)) / 5
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_AUG").ToString)) / 5
                Case "9"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_SEP").ToString)) / 6
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_SEP").ToString)) / 6
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_SEP").ToString)) / 6
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_SEP").ToString)) / 6
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_SEP").ToString)) / 6
                Case "10"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_OCT").ToString)) / 7
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_OCT").ToString)) / 7
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_OCT").ToString)) / 7
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_OCT").ToString)) / 7
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_OCT").ToString)) / 7
                Case "11"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_NOV").ToString)) / 8
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_NOV").ToString)) / 8
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_NOV").ToString)) / 8
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_NOV").ToString)) / 8
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_NOV").ToString)) / 8
                Case "12"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_DEC").ToString)) / 9
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_DEC").ToString)) / 9
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_DEC").ToString)) / 9
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_DEC").ToString)) / 9
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_DEC").ToString)) / 9
                Case "1"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JAN").ToString)) / 10
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JAN").ToString)) / 10
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JAN").ToString)) / 10
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JAN").ToString)) / 10
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JAN").ToString)) / 10
                Case "2"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_FEB").ToString)) / 11
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_FEB").ToString)) / 11
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_FEB").ToString)) / 11
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_FEB").ToString)) / 11
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_FEB").ToString)) / 11
                Case "3"
                    aveQBM_LSI1_2F = (isNullChangeToZero(DR_QBM("LSI1_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_FEB").ToString) + isNullChangeToZero(DR_QBM("LSI1_2F_MAR").ToString)) / 12
                    aveQBM_LSI2_1F = (isNullChangeToZero(DR_QBM("LSI2_1F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_FEB").ToString) + isNullChangeToZero(DR_QBM("LSI2_1F_MAR").ToString)) / 12
                    aveQBM_LSI2_2F = (isNullChangeToZero(DR_QBM("LSI2_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_FEB").ToString) + isNullChangeToZero(DR_QBM("LSI2_2F_MAR").ToString)) / 12
                    aveQBM_LSI2_3F = (isNullChangeToZero(DR_QBM("LSI2_3F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_FEB").ToString) + isNullChangeToZero(DR_QBM("LSI2_3F_MAR").ToString)) / 12
                    aveQBM_LSI3_2F = (isNullChangeToZero(DR_QBM("LSI3_2F_APR").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAY").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JUL").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_AUG").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_SEP").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_OCT").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_NOV").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_DEC").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_JAN").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_FEB").ToString) + isNullChangeToZero(DR_QBM("LSI3_2F_MAR").ToString)) / 12
            End Select

            '---------------------------------------------------------
            If ddlProcID.SelectedItem.Text = "MP" Or ddlProcID.SelectedItem.Text = "DB" Then
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_QBM("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_QBM("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveQBM_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QBM("LSI1_1F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With
                End If
            Else
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI1-2F" Then
                    'Bar
                    With ChartName
                        .Series("Series1").Points.AddXY("2017", isNullChangeNeg(DR_QBM("LSI1_2F2017").ToString))
                        .Series("Series1").Points.AddXY("2018", isNullChangeNeg(DR_QBM("LSI1_2F2018").ToString))
                        .Series("Series1").Points.AddXY("2019", aveQBM_LSI1_2F)

                        Dim iCtr As Integer = 0
                        For Each iMonths As Integer In arrMonths
                            .Series("Series1").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QBM("LSI1_2F_" & arrMonthName(iCtr)).ToString))
                            iCtr += 1
                        Next
                    End With
                End If
            End If


            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-1F" Then
                'Bar
                With ChartName
                    .Series("Series7").Points.AddXY("2017", isNullChangeNeg(DR_QBM("LSI2_1F2017").ToString))
                    .Series("Series7").Points.AddXY("2018", isNullChangeNeg(DR_QBM("LSI2_1F2018").ToString))
                    .Series("Series7").Points.AddXY("2019", aveQBM_LSI2_1F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series7").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QBM("LSI2_1F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-2F" Then
                'Bar
                With ChartName
                    .Series("Series2").Points.AddXY("2017", isNullChangeNeg(DR_QBM("LSI2_2F2017").ToString))
                    .Series("Series2").Points.AddXY("2018", isNullChangeNeg(DR_QBM("LSI2_2F2018").ToString))
                    .Series("Series2").Points.AddXY("2019", aveQBM_LSI2_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series2").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QBM("LSI2_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI2-3F" Then
                'Bar
                With ChartName
                    .Series("Series3").Points.AddXY("2017", isNullChangeNeg(DR_QBM("LSI2_3F2017").ToString))
                    .Series("Series3").Points.AddXY("2018", isNullChangeNeg(DR_QBM("LSI2_3F2018").ToString))
                    .Series("Series3").Points.AddXY("2019", aveQBM_LSI2_3F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series3").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QBM("LSI2_3F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With
            End If

            If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue = "LSI3-2F" Then
                'Bar
                With ChartName
                    .Series("Series4").Points.AddXY("2017", isNullChangeNeg(DR_QBM("LSI3_2F2017").ToString))
                    .Series("Series4").Points.AddXY("2018", isNullChangeNeg(DR_QBM("LSI3_2F2018").ToString))
                    .Series("Series4").Points.AddXY("2019", aveQBM_LSI3_2F)

                    Dim iCtr As Integer = 0
                    For Each iMonths As Integer In arrMonths
                        .Series("Series4").Points.AddXY(arrMonthName(iCtr), isNullChangeNeg(DR_QBM("LSI3_2F_" & arrMonthName(iCtr)).ToString))
                        iCtr += 1
                    Next
                End With

            End If

            If ddlLocID.SelectedValue = "0" Then
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", If(tQBM_2017 >= 5, (tQBM_2017 / 5), -1))
                    .Series("Series6").Points.AddXY("2018", If(tQBM_2018 >= 5, (tQBM_2018 / 5), -1))
                    .Series("Series6").Points.AddXY("2019", ((aveQBM_LSI1_2F + aveQBM_LSI2_1F + aveQBM_LSI2_2F + aveQBM_LSI2_3F + aveQBM_LSI3_2F) / 5))
                    .Series("Series6").Points.AddXY("APR", If(tQBM_APR >= 5, (tQBM_APR / 5), -1))
                    .Series("Series6").Points.AddXY("MAY", If(tQBM_MAY >= 5, (tQBM_MAY / 5), -1))
                    .Series("Series6").Points.AddXY("JUN", If(tQBM_JUN >= 5, (tQBM_JUN / 5), -1))
                    .Series("Series6").Points.AddXY("JUL", If(tQBM_JUL >= 5, (tQBM_JUL / 5), -1))
                    .Series("Series6").Points.AddXY("AUG", If(tQBM_AUG >= 5, (tQBM_AUG / 5), -1))
                    .Series("Series6").Points.AddXY("SEP", If(tQBM_SEP >= 5, (tQBM_SEP / 5), -1))
                    .Series("Series6").Points.AddXY("OCT", If(tQBM_OCT >= 5, (tQBM_OCT / 5), -1))
                    .Series("Series6").Points.AddXY("NOV", If(tQBM_NOV >= 5, (tQBM_NOV / 5), -1))
                    .Series("Series6").Points.AddXY("DEC", If(tQBM_DEC >= 5, (tQBM_DEC / 5), -1))
                    .Series("Series6").Points.AddXY("JAN", If(tQBM_JAN >= 5, (tQBM_JAN / 5), -1))
                    .Series("Series6").Points.AddXY("FEB", If(tQBM_FEB >= 5, (tQBM_FEB / 5), -1))
                    .Series("Series6").Points.AddXY("MAR", If(tQBM_MAR >= 5, (tQBM_MAR / 5), -1))

                End With

            Else
                Dim myAve As Integer = 0
                If ddlLocID.SelectedValue = "LSI1-2F" Or ddlLocID.SelectedValue = "LSI1-1F" Then
                    myAve = aveQBM_LSI1_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-1F" Then
                    myAve = aveQBM_LSI2_1F
                ElseIf ddlLocID.SelectedValue = "LSI2-2F" Then
                    myAve = aveQBM_LSI2_2F
                ElseIf ddlLocID.SelectedValue = "LSI2-3F" Then
                    myAve = aveQBM_LSI2_3F
                ElseIf ddlLocID.SelectedValue = "LSI3-2F" Then
                    myAve = aveQBM_LSI3_2F
                End If
                'lINE
                With ChartName
                    .Series("Series6").Points.AddXY("2017", tQBM_2017)
                    .Series("Series6").Points.AddXY("2018", tQBM_2018)
                    .Series("Series6").Points.AddXY("2019", myAve)
                    .Series("Series6").Points.AddXY("APR", tQBM_APR)
                    .Series("Series6").Points.AddXY("MAY", tQBM_MAY)
                    .Series("Series6").Points.AddXY("JUN", tQBM_JUN)
                    .Series("Series6").Points.AddXY("JUL", tQBM_JUL)
                    .Series("Series6").Points.AddXY("AUG", tQBM_AUG)
                    .Series("Series6").Points.AddXY("SEP", tQBM_SEP)
                    .Series("Series6").Points.AddXY("OCT", tQBM_OCT)
                    .Series("Series6").Points.AddXY("NOV", tQBM_NOV)
                    .Series("Series6").Points.AddXY("DEC", tQBM_DEC)
                    .Series("Series6").Points.AddXY("JAN", tQBM_JAN)
                    .Series("Series6").Points.AddXY("FEB", tQBM_FEB)
                    .Series("Series6").Points.AddXY("MAR", tQBM_MAR)

                End With

            End If

        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_QBM_Target As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='TARGET' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='QBM'"
        Dim DC_QBM_Target As New SqlCommand(Sql_QBM_Target, oConn)
        Dim DR_QBM_Target = (DC_QBM_Target.ExecuteReader)


        Do While DR_QBM_Target.Read
            'Line
            ChartName.Series("Series5").Points.AddXY(DR_QBM_Target("LSOption1").ToString, isNullChangeNeg(DR_QBM_Target("LSValue1").ToString))
        Loop
        oConn.Close()

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql_QBM_Action As String = "SELECT LSOption1, LSValue1 FROM LookupSettings WHERE LSName='ACTION LINE' AND LSType='REPORTS' AND LSProcess='FL' AND LSOption2='QBM'"
        Dim DC_QBM_Action As New SqlCommand(Sql_QBM_Action, oConn)
        Dim DR_QBM_Action = (DC_QBM_Action.ExecuteReader)


        Do While DR_QBM_Action.Read
            'Line
            ChartName.Series("Series8").Points.AddXY(DR_QBM_Action("LSOption1").ToString, isNullChangeNeg(DR_QBM_Action("LSValue1").ToString))
        Loop
        oConn.Close()

        ChartName.Series("Series6").SmartLabelStyle.CalloutLineAnchorCapStyle = LineAnchorCapStyle.None

        If ChartName.Series("Series1").Points.Count = 0 And ChartName.Series("Series7").Points.Count = 0 And ChartName.Series("Series2").Points.Count = 0 And ChartName.Series("Series3").Points.Count = 0 And ChartName.Series("Series4").Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            ChartName.Annotations.Add(Annotation)
        End If

    End Sub

    Protected Sub ddlDuration_SelectedIndexChanged(sender As Object, e As EventArgs)
        If ddlDuration.SelectedValue = "MONTHLY" Then

            ddlMonth.SelectedValue = DateTime.Now.Month
            ddlCMonth.Enabled = True
            ddlYear.Enabled = True

            If cbMcType.Checked = True Or cbBMCase.Checked = True Or cbMcUnit.Checked = True Or cbMcNo.Checked = True Or cbPackage.Checked = True Then
                ddlCMonth.Enabled = True
                If cbMcType.Checked = True Then
                    cbMcType.Enabled = True
                    ddlMCTypeID.Enabled = True
                Else
                    cbMcType.Enabled = False
                    ddlMCTypeID.Enabled = False
                End If

                If cbBMCase.Checked = True Then
                    cbBMCase.Enabled = True
                    ddlBMCase.Enabled = True
                Else
                    cbBMCase.Enabled = False
                    ddlBMCase.Enabled = False
                End If

                If cbMcNo.Checked = True Then
                    cbMcNo.Enabled = True
                    ddlMCNo.Enabled = True
                Else
                    cbMcNo.Enabled = False
                    ddlMCNo.Enabled = False
                End If

                If cbPackage.Checked = True Then
                    cbPackage.Enabled = True
                    ddlPackage.Enabled = True
                Else
                    cbPackage.Enabled = False
                    ddlPackage.Enabled = False
                End If
            Else
                Me.getMCType()
                cbMcType.Enabled = True
                ddlMCTypeID.Enabled = True
                Me.getBMCase()
                cbBMCase.Enabled = True
                ddlBMCase.Enabled = True
                Me.getMcUnit()
                cbMcUnit.Enabled = True
                ddlMcUnit.Enabled = True
                Me.getMacList()
                cbMcNo.Enabled = True
                ddlMCNo.Enabled = True
                Me.getPackage()
                cbPackage.Enabled = True
                ddlPackage.Enabled = True
            End If

        ElseIf ddlDuration.SelectedValue = "WEEKLY" Then
            ddlWWFrom.SelectedValue = "16"
            ddlWWTo.SelectedValue = "52"

            ddlCMonth.Enabled = False
            ddlYear.Enabled = True
            disabledSearchFilters()
            ddlDuration.SelectedValue = "WEEKLY"
            ddlDuration.Enabled = True
        ElseIf ddlDuration.SelectedValue = "DAILY" Then
            Me.tbxDateFrom.Text = Convert.ToDateTime(DateTime.Now.Month & "-" & 1 & "-" & DateTime.Now.Year).ToShortDateString
            Me.tbxDateTo.Text = DateTime.Now.ToShortDateString

            ddlCMonth.Enabled = False
            ddlYear.Enabled = False
            disabledSearchFilters()
            ddlDuration.SelectedValue = "DAILY"
            ddlDuration.Enabled = True
        End If

        Dim culture As System.Globalization.CultureInfo = System.Globalization.CultureInfo.CurrentCulture
        Dim intWeek As Integer = culture.Calendar.GetWeekOfYear(DateTime.Now, System.Globalization.CalendarWeekRule.FirstFourDayWeek, DayOfWeek.Monday)
        ddlWWTo.SelectedValue = intWeek

    End Sub
    Private Sub getBMRate()
        Dim bmrateDataSource As SqlDataSource
        Dim bmrateTable As New DataTable
        Dim viewBMRate As New DataView

        Dim dtTemp As New DataTable
        Dim viewTemp As New DataView
        Dim dataSource As New SqlDataSource

        'chartBMRate.ChartAreas("ChartArea2").AxisX.Minimum = 0
        'chartBMRate.ChartAreas("ChartArea2").AxisX.Maximum = 31
        'chartBMRate.ChartAreas("ChartArea2").AxisX.Interval = 1

        If ddlLocID.SelectedIndex = 0 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [DayRequested],[MonthDay],[MonthRequested],[LSI21F],[LSI22F],[LSI23F],[LSI11F],[LSI12F],[LSI32F] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            viewBMRate.RowFilter = "LSI23F > 0 OR LSI22F > 0 OR LSI21F > 0 OR LSI12F > 0 OR LSI11F > 0 OR LSI32F > 0"
            bmrateTable = viewBMRate.ToTable

            chart1.Visible = False
            chartBMRate.Visible = True
            chartBMRate.Series(0).XValueMember = "MonthDay"
            chartBMRate.Series(0).YValueMembers = "LSI23F"
            chartBMRate.Series(1).YValueMembers = "LSI22F"
            chartBMRate.Series(2).YValueMembers = "LSI21F"
            chartBMRate.Series(3).YValueMembers = "LSI12F"
            chartBMRate.Series(4).YValueMembers = "LSI11F"
            chartBMRate.Series(5).YValueMembers = "LSI32F"
            chartBMRate.DataSource = bmrateTable
            chartBMRate.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 1 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI12F],[LSI12FBM],[LSI12FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable

            chart1.Visible = True
            chartBMRate.Visible = False
            'chart1.Titles(0).Text = "DAILY BM RATE TRANSITION N=" & bmrateTable
            chart1.Series(0).Color = Color.RoyalBlue
            chart1.Series(0).LegendText = "LSI1-2F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI12F"
            chart1.Series(1).YValueMembers = "LSI12FBM"
            chart1.Series(2).YValueMembers = "LSI12FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 2 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI21F],[LSI21FBM],[LSI21FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.OrangeRed
            chart1.Series(0).LegendText = "LSI2-1F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI21F"
            chart1.Series(1).YValueMembers = "LSI21FBM"
            chart1.Series(2).YValueMembers = "LSI21FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 3 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI22F],[LSI22FBM],[LSI22FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.Goldenrod
            chart1.Series(0).LegendText = "LSI2-2F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI22F"
            chart1.Series(1).YValueMembers = "LSI22FBM"
            chart1.Series(2).YValueMembers = "LSI22FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 4 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI23F],[LSI23FBM],[LSI23FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.DodgerBlue
            chart1.Series(0).LegendText = "LSI2-3F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI23F"
            chart1.Series(1).YValueMembers = "LSI23FBM"
            chart1.Series(2).YValueMembers = "LSI23FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 5 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI32F],[LSI32FBM],[LSI32FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.MidnightBlue
            chart1.Series(0).LegendText = "LSI3-2F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI32F"
            chart1.Series(1).YValueMembers = "LSI32FBM"
            chart1.Series(2).YValueMembers = "LSI32FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        End If

    End Sub

    Private Sub getALLBMRate(ChartName As Chart, ProcName As String)
        Dim bmrateDataSource As SqlDataSource
        Dim bmrateTable As New DataTable
        Dim viewBMRate As New DataView

        Dim dtTemp As New DataTable
        Dim viewTemp As New DataView
        Dim dataSource As New SqlDataSource

        'ChartName.ChartAreas("ChartArea1").AxisX.Minimum = 0
        'chartBMRate.ChartAreas("ChartArea2").AxisX.Maximum = 31
        'ChartName.ChartAreas("ChartArea1").AxisX.Interval = 1
        'ChartName.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Months
        If ddlLocID.SelectedIndex = 0 Then

            'Dim sqlStr As String = "SELECT MonthRequested, LSI21FBM, LSI21FMC, FORMAT(COALESCE(CAST(LSI21FBM As Decimal) / NULLIF(CAST(LSI21FMC As Decimal), 0), 0), 'N2') AS LSI21F, LSI22FBM, LSI22FMC, 
            '             FORMAT(COALESCE(CAST(LSI22FBM As Decimal) / NULLIF(CAST(LSI22FMC As Decimal), 0), 0), 'N2') AS LSI22F, LSI23FBM, LSI23FMC, FORMAT(COALESCE (CAST(LSI23FBM AS DECIMAL) 
            '             / NULLIF(CAST(LSI23FMC As Decimal), 0), 0), 'N2') AS LSI23F, LSI11FBM, LSI11FMC, FORMAT(COALESCE (CAST(LSI11FBM AS DECIMAL) / NULLIF (CAST(LSI11FMC AS DECIMAL), 0), 0), 'N2') AS LSI11F, LSI12FBM, LSI12FMC, 
            '             FORMAT(COALESCE(CAST(LSI12FBM As Decimal) / NULLIF(CAST(LSI12FMC As Decimal), 0), 0), 'N2') AS LSI12F, LSI32FBM, LSI32FMC, FORMAT(COALESCE (CAST(LSI32FBM AS DECIMAL) 
            '             / NULLIF(CAST(LSI32FMC As Decimal), 0), 0), 'N2') AS LSI32F
            '            From dbo.view" & ProcName & "BMPerMachine WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' "

            Dim sqlStr As String = "SELECT 
										MonthRequested, myMonth,
										FORMAT(SUM(COALESCE(CAST(LSI21FBM As Decimal) / NULLIF(CAST(LSI21FMC As Decimal), 0), 0)),'N2') AS LSI21F,
										FORMAT(SUM(COALESCE(CAST(LSI22FBM As Decimal) / NULLIF(CAST(LSI22FMC As Decimal), 0), 0)),'N2') AS LSI22F, 
										FORMAT(SUM(COALESCE (CAST(LSI23FBM AS DECIMAL) / NULLIF(CAST(LSI23FMC As Decimal), 0), 0)),'N2') AS LSI23F, 
										FORMAT(SUM(COALESCE (CAST(LSI11FBM AS DECIMAL) / NULLIF (CAST(LSI11FMC AS DECIMAL), 0), 0)),'N2') AS LSI11F, 
										FORMAT(SUM(COALESCE(CAST(LSI12FBM As Decimal) / NULLIF(CAST(LSI12FMC As Decimal), 0), 0)),'N2') AS LSI12F,  
										FORMAT(SUM(COALESCE (CAST(LSI32FBM AS DECIMAL) / NULLIF(CAST(LSI32FMC As Decimal), 0), 0)),'N2') AS LSI32F
									FROM dbo.view" & ProcName & "BMPerMachine
									WHERE  MonthRequested IS NOT null                                     
									GROUP BY MonthRequested, myMonth "

            bmrateDataSource = New SqlDataSource(Me.connStr, sqlStr)

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable

            chart1.Visible = False
            chartBMRate.Visible = False 'if all flrs

            ChartName.Titles("titleALL").Text = ProcName & " MONTHLY BM PER MACHINE TRANSITION "
            'ChartName.ChartAreas("ChartArea1").AxisX.Title = "DATE"
            'ChartName.ChartAreas("ChartArea1").AxisY.Title = "BM PER MAC"

            ChartName.Series(0).XValueMember = "MonthRequested"
            ChartName.Series(0).YValueMembers = "LSI23F"
            ChartName.Series(1).YValueMembers = "LSI22F"
            ChartName.Series(2).YValueMembers = "LSI21F"
            ChartName.Series(3).YValueMembers = "LSI12F"
            ChartName.Series(4).YValueMembers = "LSI11F"
            ChartName.Series(5).YValueMembers = "LSI32F"
            ChartName.DataSource = bmrateTable
            ChartName.DataBind()

            If ChartName.Series(0).Points.Count = 0 Then
                Dim Annotation As TextAnnotation = New TextAnnotation()
                Annotation.X = 15
                Annotation.Y = 30
                Annotation.Text = "No Data"
                Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
                Annotation.ForeColor = Color.Gray
                ChartName.Annotations.Add(Annotation)
            End If

            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 1 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI12F],[LSI12FBM],[LSI12FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable

            chart1.Visible = True
            chartBMRate.Visible = False
            'chart1.Titles(0).Text = "DAILY BM RATE TRANSITION N=" & bmrateTable
            chart1.Series(0).Color = Color.RoyalBlue
            chart1.Series(0).LegendText = "LSI1-2F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI12F"
            chart1.Series(1).YValueMembers = "LSI12FBM"
            chart1.Series(2).YValueMembers = "LSI12FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 2 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI21F],[LSI21FBM],[LSI21FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.OrangeRed
            chart1.Series(0).LegendText = "LSI2-1F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI21F"
            chart1.Series(1).YValueMembers = "LSI21FBM"
            chart1.Series(2).YValueMembers = "LSI21FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 3 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI22F],[LSI22FBM],[LSI22FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.Goldenrod
            chart1.Series(0).LegendText = "LSI2-2F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI22F"
            chart1.Series(1).YValueMembers = "LSI22FBM"
            chart1.Series(2).YValueMembers = "LSI22FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 4 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI23F],[LSI23FBM],[LSI23FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.DodgerBlue
            chart1.Series(0).LegendText = "LSI2-3F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI23F"
            chart1.Series(1).YValueMembers = "LSI23FBM"
            chart1.Series(2).YValueMembers = "LSI23FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 5 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI32F],[LSI32FBM],[LSI32FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.MidnightBlue
            chart1.Series(0).LegendText = "LSI3-2F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI32F"
            chart1.Series(1).YValueMembers = "LSI32FBM"
            chart1.Series(2).YValueMembers = "LSI32FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        End If

    End Sub

    Private Sub getALLBMRateWeekly(ChartName As Chart, ProcName As String)
        Dim bmrateDataSource As SqlDataSource
        Dim bmrateTable As New DataTable
        Dim viewBMRate As New DataView
        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If

        Dim dtTemp As New DataTable
        Dim viewTemp As New DataView
        Dim dataSource As New SqlDataSource

        'ChartName.ChartAreas("ChartArea1").AxisX.Minimum = 0
        'chartBMRate.ChartAreas("ChartArea2").AxisX.Maximum = 31
        'ChartName.ChartAreas("ChartArea1").AxisX.Interval = 1
        'ChartName.ChartAreas("ChartArea1").AxisX.IntervalType = IntervalType.Months
        If ddlLocID.SelectedIndex = 0 Then

            'Dim sqlStr As String = "SELECT MonthRequested, LSI21FBM, LSI21FMC, FORMAT(COALESCE(CAST(LSI21FBM As Decimal) / NULLIF(CAST(LSI21FMC As Decimal), 0), 0), 'N2') AS LSI21F, LSI22FBM, LSI22FMC, 
            '             FORMAT(COALESCE(CAST(LSI22FBM As Decimal) / NULLIF(CAST(LSI22FMC As Decimal), 0), 0), 'N2') AS LSI22F, LSI23FBM, LSI23FMC, FORMAT(COALESCE (CAST(LSI23FBM AS DECIMAL) 
            '             / NULLIF(CAST(LSI23FMC As Decimal), 0), 0), 'N2') AS LSI23F, LSI11FBM, LSI11FMC, FORMAT(COALESCE (CAST(LSI11FBM AS DECIMAL) / NULLIF (CAST(LSI11FMC AS DECIMAL), 0), 0), 'N2') AS LSI11F, LSI12FBM, LSI12FMC, 
            '             FORMAT(COALESCE(CAST(LSI12FBM As Decimal) / NULLIF(CAST(LSI12FMC As Decimal), 0), 0), 'N2') AS LSI12F, LSI32FBM, LSI32FMC, FORMAT(COALESCE (CAST(LSI32FBM AS DECIMAL) 
            '             / NULLIF(CAST(LSI32FMC As Decimal), 0), 0), 'N2') AS LSI32F
            '            From dbo.view" & ProcName & "BMPerMachine WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' "

            Dim sqlStr As String = "SELECT 
										myWW, myYear,
										FORMAT(SUM(COALESCE(CAST(LSI21FBM As Decimal) / NULLIF(CAST(LSI21FMC As Decimal), 0), 0)),'N2') AS LSI21F,
										FORMAT(SUM(COALESCE(CAST(LSI22FBM As Decimal) / NULLIF(CAST(LSI22FMC As Decimal), 0), 0)),'N2') AS LSI22F, 
										FORMAT(SUM(COALESCE (CAST(LSI23FBM AS DECIMAL) / NULLIF(CAST(LSI23FMC As Decimal), 0), 0)),'N2') AS LSI23F, 
										FORMAT(SUM(COALESCE (CAST(LSI11FBM AS DECIMAL) / NULLIF (CAST(LSI11FMC AS DECIMAL), 0), 0)),'N2') AS LSI11F, 
										FORMAT(SUM(COALESCE(CAST(LSI12FBM As Decimal) / NULLIF(CAST(LSI12FMC As Decimal), 0), 0)),'N2') AS LSI12F,  
										FORMAT(SUM(COALESCE (CAST(LSI32FBM AS DECIMAL) / NULLIF(CAST(LSI32FMC As Decimal), 0), 0)),'N2') AS LSI32F
									FROM dbo.view" & ProcName & "BMPerMachineWW
									WHERE  myWW IS NOT null AND myWW BETWEEN " & ddlWWFrom.SelectedItem.Text & " AND " & ddlWWTo.SelectedItem.Text & "   
									Group BY myWW, myYear "

            bmrateDataSource = New SqlDataSource(Me.connStr, sqlStr)
            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)

            bmrateTable = viewBMRate.ToTable

            chart1.Visible = False
            chartBMRate.Visible = False 'if all flrs

            ChartName.ChartAreas(0).AxisX.Minimum = wwMin
            ChartName.ChartAreas(0).AxisX.Maximum = wwMax

            ChartName.Titles("titleALL").Text = ProcName & " WEEKLY BM PER MACHINE TRANSITION "
            'ChartName.ChartAreas("ChartArea1").AxisX.Title = "Date"
            'ChartName.ChartAreas("ChartArea1").AxisY.Title = "BM PER MAC"

            ChartName.Series(0).XValueMember = "myWW"
            ChartName.Series(0).YValueMembers = "LSI23F"
            ChartName.Series(1).XValueMember = "myWW"
            ChartName.Series(1).YValueMembers = "LSI22F"
            ChartName.Series(2).XValueMember = "myWW"
            ChartName.Series(2).YValueMembers = "LSI21F"
            ChartName.Series(3).XValueMember = "myWW"
            ChartName.Series(3).YValueMembers = "LSI12F"
            ChartName.Series(4).XValueMember = "myWW"
            ChartName.Series(4).YValueMembers = "LSI11F"
            ChartName.Series(5).XValueMember = "myWW"
            ChartName.Series(5).YValueMembers = "LSI32F"
            ChartName.DataSource = bmrateTable
            ChartName.DataBind()

            If ChartName.Series(0).Points.Count = 0 Then
                Dim Annotation As TextAnnotation = New TextAnnotation()
                Annotation.X = 15
                Annotation.Y = 30
                Annotation.Text = "No Data"
                Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
                Annotation.ForeColor = Color.Gray
                ChartName.Annotations.Add(Annotation)
            End If

            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 1 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "Select TOP 1000 [MonthDay], [LSI12F], [LSI12FBM], [LSI12FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable

            chart1.Visible = True
            chartBMRate.Visible = False
            'chart1.Titles(0).Text = "DAILY BM RATE TRANSITION N=" & bmrateTable
            chart1.Series(0).Color = Color.RoyalBlue
            chart1.Series(0).LegendText = "LSI1-2F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI12F"
            chart1.Series(1).YValueMembers = "LSI12FBM"
            chart1.Series(2).YValueMembers = "LSI12FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 2 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI21F],[LSI21FBM],[LSI21FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.OrangeRed
            chart1.Series(0).LegendText = "LSI2-1F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI21F"
            chart1.Series(1).YValueMembers = "LSI21FBM"
            chart1.Series(2).YValueMembers = "LSI21FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 3 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI22F],[LSI22FBM],[LSI22FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.Goldenrod
            chart1.Series(0).LegendText = "LSI2-2F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI22F"
            chart1.Series(1).YValueMembers = "LSI22FBM"
            chart1.Series(2).YValueMembers = "LSI22FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 4 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI23F],[LSI23FBM],[LSI23FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.DodgerBlue
            chart1.Series(0).LegendText = "LSI2-3F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI23F"
            chart1.Series(1).YValueMembers = "LSI23FBM"
            chart1.Series(2).YValueMembers = "LSI23FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        ElseIf ddlLocID.SelectedIndex = 5 Then
            bmrateDataSource = New SqlDataSource(Me.connStr, "SELECT TOP 1000 [MonthDay],[LSI32F],[LSI32FBM],[LSI32FMC] FROM [eMaintenanceSystemDB].[dbo].[viewBMRate2] WHERE MonthRequested = '" & ddlCMonth.SelectedItem.Text & "' ")

            viewBMRate = CType(bmrateDataSource.[Select](DataSourceSelectArguments.Empty), DataView)
            bmrateTable = viewBMRate.ToTable
            chart1.Visible = True
            chartBMRate.Visible = False
            chart1.Series(0).Color = Color.MidnightBlue
            chart1.Series(0).LegendText = "LSI3-2F"
            chart1.Series(0).XValueMember = "MonthDay"
            chart1.Series(0).YValueMembers = "LSI32F"
            chart1.Series(1).YValueMembers = "LSI32FBM"
            chart1.Series(2).YValueMembers = "LSI32FMC"
            chart1.DataSource = bmrateTable
            chart1.DataBind()
            bmrateDataSource.Dispose()
        End If

    End Sub

    Protected Sub ddlProcID_SelectedIndexChanged(sender As Object, e As EventArgs)
        If IsPostBack Then

            If ddlProcID.SelectedValue <> "0" Then
                Using oConn As New SqlConnection(connStr)
                    Using oCmd As New SqlCommand("SELECT DISTINCT REPLACE(REPLACE([Location],'LSI1-2F','LSI1'),'LSI3-2F','LSI3') AS LocNameRep, [Location] FROM [" & ddlProcID.SelectedItem.Text & "BMMaintenance] WHERE Process='" & ddlProcID.SelectedItem.Text & "' ORDER BY [Location]", oConn)
                        oCmd.CommandType = CommandType.Text
                        oConn.Open()
                        ddlLocID.DataSource = oCmd.ExecuteReader()
                        ddlLocID.DataTextField = "LocNameRep"
                        ddlLocID.DataValueField = "Location"
                        ddlLocID.DataBind()
                        oConn.Close()
                    End Using
                End Using
                ddlLocID.Items.Insert(0, New ListItem("ALL LOCATION", "0"))
            Else
                Using oConn As New SqlConnection(connStr)
                    Using oCmd As New SqlCommand("SELECT REPLACE(REPLACE(LocName,'LSI1-2F','LSI1'),'LSI3-2F','LSI3') AS LocNameRep, LocName FROM Location WHERE Process='FL' ORDER BY LocName", oConn)
                        oCmd.CommandType = CommandType.Text
                        oConn.Open()
                        ddlLocID.DataSource = oCmd.ExecuteReader()
                        ddlLocID.DataTextField = "LocNameRep"
                        ddlLocID.DataValueField = "LocName"
                        ddlLocID.DataBind()
                        oConn.Close()
                    End Using
                End Using
                ddlLocID.Items.Insert(0, New ListItem("ALL LOCATION", "0"))
            End If

            If ddlProcID.SelectedValue = "0" Then
                ddlReportType.SelectedValue = "0"
                ddlLocID.SelectedValue = "0"
                If ddlReportType.SelectedValue = "0" And ddlLocID.SelectedValue = "0" Then
                    Me.disabledSearchFilters()
                Else

                End If
            Else
                If ddlLocID.SelectedValue <> "0" Then
                    'Me.disabledSearchFilters()
                    If ddlReportType.SelectedValue <> "0" Then

                        ddlCMonth.Enabled = False
                        If cbMcType.Checked = True Or cbBMCase.Checked = True Or cbMcUnit.Checked = True Or cbMcNo.Checked = True Or cbPackage.Checked = True Then
                            ddlCMonth.Enabled = True
                        End If

                        Me.ddlDuration.Enabled = True
                        Me.getMCType()
                        cbMcType.Enabled = True
                        ddlMCTypeID.Enabled = True
                        Me.getBMCase()
                        cbBMCase.Enabled = True
                        ddlBMCase.Enabled = True
                        Me.getMcUnit()
                        cbMcUnit.Enabled = True
                        ddlMcUnit.Enabled = True
                        Me.getMacList()
                        cbMcNo.Enabled = True
                        ddlMCNo.Enabled = True
                        Me.getPackage()
                        cbPackage.Enabled = True
                        ddlPackage.Enabled = True
                    ElseIf ddlReportType.SelectedItem.Text = "MTTR PER PERSON" Then
                        Me.ddlCMonth.Enabled = True
                        Me.ddlDuration.Enabled = False
                    ElseIf ddlReportType.SelectedItem.Text = "BM PER MACHINE" Then
                        Me.ddlCMonth.Enabled = True
                        Me.ddlDuration.Enabled = False
                    End If

                Else
                    If ddlReportType.SelectedValue = "0" Then
                        Me.ddlDuration.Enabled = True
                    ElseIf ddlReportType.SelectedItem.Text = "MTTR PER PERSON" Then
                        Me.ddlDuration.Enabled = False
                        Me.ddlCMonth.Enabled = True
                    ElseIf ddlReportType.SelectedItem.Text = "BM PER MACHINE" Then
                        Me.ddlCMonth.Enabled = True
                        Me.ddlDuration.Enabled = False
                    Else
                        Me.ddlDuration.Enabled = True
                        Me.ddlCMonth.Enabled = True
                    End If
                End If

                If ddlDuration.SelectedItem.Text = "MONTHLY" Then
                    Me.ddlCMonth.Enabled = True
                End If

            End If

        End If


        'If IsPostBack = True Then
        '    Using oConn As New SqlConnection(connStr)
        '        Using oCmd As New SqlCommand("SELECT REPLACE(REPLACE(LocName,'LSI1-2F','LSI1'),'LSI3-2F','LSI3') AS LocNameRep, LocName FROM Location WHERE PROCESS='" & ddlProcID.SelectedItem.Text & "' ORDER BY LocName ", oConn)
        '            oCmd.CommandType = CommandType.Text
        '            oConn.Open()
        '            ddlLocID.DataSource = oCmd.ExecuteReader()
        '            ddlLocID.DataTextField = "LocNameRep"
        '            ddlLocID.DataValueField = "LocName"
        '            ddlLocID.DataBind()
        '            oConn.Close()
        '        End Using
        '    End Using
        '    ddlLocID.Items.Insert(0, New ListItem("All Location", "0"))
        'End If

    End Sub

    Protected Sub ddlLocID_SelectedIndexChanged(sender As Object, e As EventArgs)
        If ddlProcID.SelectedValue = "0" Then
            If ddlReportType.SelectedValue = "0" Then
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue <> "0" Then
                    Me.disabledSearchFilters()
                End If
            Else
                If ddlLocID.SelectedValue = "0" Then
                    Me.disabledSearchFilters()
                    ddlDuration.Enabled = True
                    ddlCMonth.Enabled = False
                Else
                    Me.ddlCMonth.Enabled = True
                    Me.ddlDuration.SelectedValue = "MONTHLY"
                    Me.ddlDuration.Enabled = False
                End If
            End If
        Else
            If ddlReportType.SelectedValue = "0" Then
                If ddlLocID.SelectedValue = "0" Then
                    Me.disabledSearchFilters()
                    Me.ddlDuration.Enabled = True
                Else
                    If ddlDuration.SelectedItem.Text <> "MONTHLY" Then
                        Me.disabledSearchFilters()
                    End If
                End If
            Else
                If ddlLocID.SelectedValue = "0" Then
                    If ddlReportType.SelectedItem.Text = "MTTR PER PERSON" Then
                        Me.disabledSearchFilters()
                        Me.ddlCMonth.Enabled = True
                        Me.ddlDuration.Enabled = False
                    ElseIf ddlReportType.SelectedItem.Text = "BM PER MACHINE" Then
                        Me.disabledSearchFilters()
                        Me.ddlCMonth.Enabled = True
                        Me.ddlDuration.Enabled = False
                    Else
                        Me.disabledSearchFilters()
                        ddlDuration.Enabled = True
                    End If

                Else
                    If ddlReportType.SelectedItem.Text = "MTTR PER PERSON" Then
                        Me.disabledSearchFilters()
                        Me.ddlCMonth.Enabled = True
                        Me.ddlDuration.Enabled = False
                    ElseIf ddlReportType.SelectedItem.Text = "BM PER MACHINE" Then
                        Me.disabledSearchFilters()
                        Me.ddlCMonth.Enabled = True
                        Me.ddlDuration.Enabled = False
                    Else
                        If ddlDuration.SelectedItem.Text = "MONTHLY" Then
                            Me.ddlDuration.Enabled = True
                            ddlCMonth.Enabled = False
                            If cbMcType.Checked = True Or cbBMCase.Checked = True Or cbMcUnit.Checked = True Or cbMcNo.Checked = True Or cbPackage.Checked = True Then
                                ddlCMonth.Enabled = True
                                If cbMcType.Checked = True Then
                                    cbMcType.Enabled = True
                                    ddlMCTypeID.Enabled = True
                                Else
                                    cbMcType.Enabled = False
                                    ddlMCTypeID.Enabled = False
                                End If

                                If cbBMCase.Checked = True Then
                                    cbBMCase.Enabled = True
                                    ddlBMCase.Enabled = True
                                Else
                                    cbBMCase.Enabled = False
                                    ddlBMCase.Enabled = False
                                End If

                                If cbMcNo.Checked = True Then
                                    cbMcNo.Enabled = True
                                    ddlMCNo.Enabled = True
                                Else
                                    cbMcNo.Enabled = False
                                    ddlMCNo.Enabled = False
                                End If

                                If cbPackage.Checked = True Then
                                    cbPackage.Enabled = True
                                    ddlPackage.Enabled = True
                                Else
                                    cbPackage.Enabled = False
                                    ddlPackage.Enabled = False
                                End If
                            Else
                                Me.getMCType()
                                cbMcType.Enabled = True
                                ddlMCTypeID.Enabled = True
                                Me.getBMCase()
                                cbBMCase.Enabled = True
                                ddlBMCase.Enabled = True
                                Me.getMcUnit()
                                cbMcUnit.Enabled = True
                                ddlMcUnit.Enabled = True
                                Me.getMacList()
                                cbMcNo.Enabled = True
                                ddlMCNo.Enabled = True
                                Me.getPackage()
                                cbPackage.Enabled = True
                                ddlPackage.Enabled = True
                            End If

                        ElseIf ddlDuration.SelectedItem.Text = "WEEKLY" Then
                            disabledSearchFilters()
                            ddlDuration.Enabled = True
                            ddlDuration.SelectedValue = "WEEKLY"
                        ElseIf ddlDuration.SelectedItem.Text = "DAILY" Then
                            disabledSearchFilters()
                            ddlDuration.Enabled = True
                            ddlDuration.SelectedValue = "DAILY"
                        End If

                    End If

                End If
            End If

            If ddlDuration.SelectedItem.Text = "MONTHLY" Then
                Me.ddlCMonth.Enabled = True
            End If

        End If
        'If IsPostBack Then
        '    Me.getMCType()
        '    If ddlLocID.SelectedValue <> "0" Then
        '        cbMcType.Enabled = True
        '    End If
        'End If
    End Sub

    Protected Sub ddlMCTypeID_SelectedIndexChanged(sender As Object, e As EventArgs)
        Me.getBMCase()
        Me.getMcUnit()
        Me.getMacList()
        Me.getPackage()
    End Sub

    Private Sub getMacList()
        Dim sqlStr As String = ""
        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND a.MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If

        sqlStr += "SELECT DISTINCT MCNo
				   FROM [" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a INNER JOIN BMMCUnit AS b ON(a.BMUnitID=b.BMMCUnitID) 
				   WHERE a.Process='" & ddlProcID.SelectedItem.Text & "' AND a.Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & " ORDER BY MCNo "


        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand(sqlStr, oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                ddlMCNo.DataSource = oCmd.ExecuteReader()
                ddlMCNo.DataTextField = "MCNo"
                ddlMCNo.DataValueField = "MCNo"
                ddlMCNo.DataBind()
                oConn.Close()
            End Using
        End Using
        ddlMCNo.Items.Insert(0, New ListItem("All Machine", "0"))

    End Sub
    Private Sub getMCType()
        Dim sqlStr As String = "SELECT DISTINCT a.MCType FROM " & ddlProcID.SelectedItem.Text & "BMMaintenance AS a WHERE a.Process='" & ddlProcID.SelectedItem.Text & "' AND a.Location='" & ddlLocID.SelectedValue & "'  AND bmstatusid in (4, 8, 11, 12, 13, 14) ORDER BY a.MCType"

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand(sqlStr, oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                ddlMCTypeID.DataSource = oCmd.ExecuteReader()
                ddlMCTypeID.DataTextField = "MCType"
                ddlMCTypeID.DataValueField = "MCType"
                ddlMCTypeID.DataBind()
                oConn.Close()
            End Using
        End Using
        ddlMCTypeID.Items.Insert(0, New ListItem("All MC Type", "0"))
    End Sub


    Private Sub getBMCase()
        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND a.MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If

        Dim sqlStr As String = "SELECT DISTINCT RequestItem FROM [FLBMMaintenance] AS a WHERE a.Process='" & ddlProcID.SelectedItem.Text & "' AND a.Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & " ORDER BY a.RequestItem"

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand(sqlStr, oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                ddlBMCase.DataSource = oCmd.ExecuteReader()
                ddlBMCase.DataTextField = "RequestItem"
                ddlBMCase.DataValueField = "RequestItem"
                ddlBMCase.DataBind()
                oConn.Close()
            End Using
        End Using
        ddlBMCase.Items.Insert(0, New ListItem("All BM Case", "0"))
    End Sub

    Private Sub getMcUnit()
        Dim sqlStr As String = ""
        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND a.MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If


        sqlStr += "SELECT DISTINCT b.BMMCUnit
				   FROM [FLBMMaintenance] AS a INNER JOIN BMMCUnit AS b ON(a.BMUnitID=b.BMMCUnitID) 
				   WHERE a.Process='" & ddlProcID.SelectedItem.Text & "' AND a.Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & " ORDER BY b.BMMCUnit "

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand(sqlStr, oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                ddlMcUnit.DataSource = oCmd.ExecuteReader()
                ddlMcUnit.DataTextField = "BMMCUnit"
                ddlMcUnit.DataValueField = "BMMCUnit"
                ddlMcUnit.DataBind()
                oConn.Close()
            End Using
        End Using
        ddlMcUnit.Items.Insert(0, New ListItem("ALL Mc Unit", "0"))
    End Sub

    Private Sub getPackage()
        Dim sqlStr As String = ""
        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND a.MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If

        sqlStr += "SELECT DISTINCT a.PkgName
				   FROM [FLBMMaintenance] AS a INNER JOIN BMMCUnit AS b ON(a.BMUnitID=b.BMMCUnitID) 
				   WHERE a.Process='" & ddlProcID.SelectedItem.Text & "' AND a.Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & " ORDER BY a.PkgName "

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand(sqlStr, oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                ddlPackage.DataSource = oCmd.ExecuteReader()
                ddlPackage.DataTextField = "PkgName"
                ddlPackage.DataValueField = "PkgName"
                ddlPackage.DataBind()
                oConn.Close()
            End Using
        End Using
        ddlPackage.Items.Insert(0, New ListItem("All Package", "0"))
    End Sub

    Protected Sub ddlMCNo_SelectedIndexChanged(sender As Object, e As EventArgs)
        If IsPostBack Then

        End If
    End Sub

    Protected Sub btnUpdate_Click(sender As Object, e As EventArgs) Handles btnUpdate.Click
        If IsPostBack Then
            'If ddlProcID.SelectedValue = "0" Then Exit Sub
            'loadDataGraph() 
            load_TEDataGraph()
        End If
    End Sub

    Private Sub load_TEDataGraph()
        If IsPostBack Then
            Me.loadInitGraph()
            Dim nProc As String = inProc
            Dim nLoc As String = inLoc
            If inRole = "TE" Or inRole = "TEI" Then
                nProc = ddlProc.SelectedItem.Text
                nLoc = ddlLocID.SelectedItem.Text
            End If

            If ddlReportType.SelectedValue <> "0" And nProc <> "" And nLoc <> "" Then
                If ddlReportType.SelectedValue = "PER BM POINT" Then
                    doLoadPerBMPointGraph(chartPerBMPoint, nLoc, nProc)
                ElseIf ddlReportType.SelectedValue = "LONG BM (10H over) CONDITION" Then
                    doLoadLongBMGraph(chartLongBM, nLoc, nProc)
                ElseIf ddlReportType.SelectedValue = "OCC/ MACHINE CONDITION" Then
                    doLoadOCCMCGraph(chartOCCMC, nLoc, nProc)
                ElseIf ddlReportType.SelectedValue = "STOPTIME CONDITION" Then
                    doLoadSTOPTIMECONGraph(chartSTOPTIMECON, nLoc, nProc)
                ElseIf ddlReportType.SelectedValue = "BM CONDITION" Then
                    doLoadBMCon(chartBMCon, nLoc, nProc)
                End If

            End If
        End If
    End Sub

    Private Sub doLoadBMCon(ChartName As Chart, selected_Loc As String, selected_Proc As String)
        Dim SQL_Main1_IN As String = "", SQL_Main1_OUT = ""
        Dim SQL_Main2 As String = ""
        Dim SQL_Main3 As String = ""
        Dim SQL_SubMain1 As String = ""
        Dim SQL_SubMain2 As String = ""
        Dim SQL_SubMain3 As String = ""
        Dim SQL_SelectedMonth1_IN As String = "", SQL_SelectedMonth1_OUT = ""
        Dim SQL_SelectedMonth2 As String = ""
        Dim f_SQL_Main As String = "", f_SQL_SelectedMonth = ""
        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"60th", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim oConn As New SqlConnection
        oConn = New SqlConnection(Me.connStr)
        oConn.Open()


        With ChartName
            .Titles("titleALL").Text = "BM CONDITION"
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 1
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            .Series("Series1").YAxisType = AxisType.Primary
            .Series("Series2").YAxisType = AxisType.Primary
            .Series("Series3").YAxisType = AxisType.Secondary
            '.ChartAreas("ChartArea1").AxisY2.Enabled = AxisEnabled.True
            '.ChartAreas("ChartArea1").AxisY2.Interval = 5
            .ChartAreas("ChartArea1").AxisY2.LineColor = Color.Transparent

            .ChartAreas("ChartArea1").AxisY2.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY2.Enabled = AxisEnabled.True
            .ChartAreas("ChartArea1").AxisY2.IsStartedFromZero = .ChartAreas("ChartArea1").AxisY.IsStartedFromZero

            .ChartAreas("ChartArea1").AxisY.Minimum = 0

            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                If ddlPMEE.SelectedItem.Text = "EE" Then
                    .ChartAreas("ChartArea1").AxisY.Maximum = 300
                Else
                    .ChartAreas("ChartArea1").AxisY.Maximum = 1000
                End If


            End If

            Dim SQL_Sub1_IN As String = "", SQL_Sub1_OUT = ""
            Dim SQL_Sub2 As String = ""
            Dim LastDayOfMonth As String = DateTime.DaysInMonth(ddlYear.SelectedValue, ddlCMonth.SelectedValue)

            If ddlLocID.SelectedValue <> "0" Then
                If ddlCMonth.SelectedValue <> "0" Then
                    'Get IN and OUT
                    Dim nMon As Integer = 1
                    For Each monNum In arrMonths
                        If monNum = CInt(ddlCMonth.SelectedValue) Then
                            SQL_SelectedMonth1_IN = "WITH DateTable
AS
(
    SELECT CAST('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & "01' AS Date) AS [DATE]
    UNION ALL
    SELECT DATEADD(dd, 1, [DATE])
    FROM DateTable
    WHERE DATEADD(dd, 1, [DATE]) < cast('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & LastDayOfMonth & "' as Date)
)
SELECT CONVERT(VARCHAR(10), dt.[DATE], 101) as DATE, ISNULL(COUNT(bmID),0) as Data
FROM [DateTable] dt
LEFT JOIN TEBMMaintenance md
ON CONVERT(VARCHAR(10), md.[StartOfRepair], 111) = CONVERT(VARCHAR(10), dt.[DATE], 111)
WHERE (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND md.StartOfRepair is not null AND md.Process = '" & selected_Proc & "' AND md.Location like '%" & selected_Loc & "%' OR md.bmID IS NULL
GROUP BY dt.[DATE], md.StartOfRepair, md.EndOfRepair, md.bmID, md.GLConfirmOPReqDate, md.PMConfirmGLOPReqDate
ORDER BY dt.[DATE]"
                            SQL_SelectedMonth1_OUT = "WITH DateTable
AS
(
    SELECT CAST('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & "01' AS Date) AS [DATE]
    UNION ALL
    SELECT DATEADD(dd, 1, [DATE])
    FROM DateTable
    WHERE DATEADD(dd, 1, [DATE]) < cast('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & LastDayOfMonth & "' as Date)
)
SELECT CONVERT(VARCHAR(10), dt.[DATE], 101) as DATE, ISNULL(COUNT(bmID),0) as Data
FROM [DateTable] dt
LEFT JOIN TEBMMaintenance md
ON CONVERT(VARCHAR(10), md.[EndOfRepair], 111) = CONVERT(VARCHAR(10), dt.[DATE], 111)
WHERE (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND md.StartOfRepair is not null AND md.EndOfRepair is not null AND md.Process = '" & selected_Proc & "' AND md.Location like '%" & selected_Loc & "%' OR md.bmID IS NULL
GROUP BY dt.[DATE], md.StartOfRepair, md.EndOfRepair, md.bmID, md.GLConfirmOPReqDate, md.PMConfirmGLOPReqDate
ORDER BY dt.[DATE]"
                            SQL_Sub1_IN += ", ISNULL((select COUNT(bmID) from TEBMMaintenance b WHERE StartOfRepair is not null AND MONTH(b.StartOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(StartOfRepair) = YEAR(a.StartOfRepair)  AND (Process = a.Process) AND (Location = a.Location)),0) as " & arrMonthName(nMon)
                            SQL_Sub1_OUT += ", ISNULL((select COUNT(bmID) from TEBMMaintenance b WHERE StartOfRepair is not null and EndOfRepair is not null AND MONTH(b.EndOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair) AND (Process = a.Process) AND (Location = a.Location)),0) as " & arrMonthName(nMon)
                        Else
                            SQL_Sub1_IN += ", ISNULL((select COUNT(bmID) from TEBMMaintenance b WHERE StartOfRepair is not null AND MONTH(b.StartOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(StartOfRepair) = YEAR(a.StartOfRepair) AND (Process = a.Process) AND (Location = a.Location)),0) as " & arrMonthName(nMon)
                            SQL_Sub1_OUT += ", ISNULL((select COUNT(bmID) from TEBMMaintenance b WHERE StartOfRepair is not null and EndOfRepair is not null AND MONTH(b.EndOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair) AND (Process = a.Process) AND (Location = a.Location)),0) as " & arrMonthName(nMon)
                        End If
                        nMon += 1

                    Next
                    SQL_Main1_IN = "select (ISNULL(COUNT(bmID), 0)  / count(DISTINCT MONTH(a.StartOfRepair) + YEAR(a.StartOfRepair) * 12)) AS [60th] " & SQL_Sub1_IN & " FROM TEBMMaintenance AS a
                                WHERE  a.StartOfRepair is not null AND YEAR(a.StartOfRepair) = '" & ddlYear.SelectedValue & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND a.Process = '" & selected_Proc & "' AND a.Location like '%" & selected_Loc & "%' GROUP BY YEAR(a.StartOfRepair), (a.Process), (a.Location)"
                    SQL_Main1_OUT = "select (ISNULL(COUNT(bmID), 0)  / count(DISTINCT MONTH(a.EndOfRepair) + YEAR(a.EndOfRepair) * 12)) AS [60th] " & SQL_Sub1_OUT & " FROM TEBMMaintenance AS a
                                WHERE  a.StartOfRepair is not null and a.EndOfRepair is not null AND YEAR(a.EndOfRepair) = '" & ddlYear.SelectedValue & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND a.Process = '" & selected_Proc & "' AND a.Location like '%" & selected_Loc & "%' GROUP BY YEAR(a.EndOfRepair), (a.Process), (a.Location)"

                    '
                    nMon = 1
                    For Each monNum In arrMonths
                        If monNum = CInt(ddlCMonth.SelectedValue) Then
                            SQL_SelectedMonth2 = "WITH DateTable
AS
(
    SELECT CAST('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & "01' AS Date) AS [DATE]
    UNION ALL
    SELECT DATEADD(dd, 1, [DATE])
    FROM DateTable
    WHERE DATEADD(dd, 1, [DATE]) < cast('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & LastDayOfMonth & "' as Date)
)
SELECT CONVERT(VARCHAR(10), dt.[DATE], 101) as DATE, COUNT(md.bmID) + (SELECT COUNT(bmID) FROM TEBMMaintenance WHERE  StartOfRepair is not null AND EndOfRepair is null AND Process = '" & selected_Proc & "' AND Location like '%" & selected_Loc & "%' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND CONVERT(VARCHAR(10), dt.[DATE], 111) < DATEADD(day,-1,CONVERT(VARCHAR(10), dt.[DATE], 111))) as Data
FROM [DateTable] dt
LEFT JOIN TEBMMaintenance md
ON CONVERT(VARCHAR(10), md.[EndOfRepair], 111) = CONVERT(VARCHAR(10), dt.[DATE], 111)
WHERE (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND md.StartOfRepair is not null  AND md.EndOfRepair is null AND md.Process = '" & selected_Proc & "' AND md.Location like '%" & selected_Loc & "%' OR md.bmID IS NULL
GROUP BY dt.[DATE]
ORDER BY dt.[DATE]"
                            SQL_Sub2 += ", ISNULL((select COUNT(bmID) + (SELECT COUNT(bmID) FROM TEBMMaintenance WHERE  StartOfRepair is not null AND EndOfRepair is null AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND MONTH(StartOfRepair) < " & monNum & ") from TEBMMaintenance b WHERE b.StartOfRepair is not null  AND b.EndOfRepair is null and MONTH(b.StartOfRepair) = " & monNum & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(StartOfRepair) = YEAR(a.StartOfRepair) AND (Process = a.Process) AND (Location = a.Location)), 0) as " & arrMonthName(nMon)
                        Else
                            If nMon = 1 Then
                                SQL_Sub2 += " ISNULL((select COUNT(bmID) + (SELECT COUNT(bmID) FROM TEBMMaintenance WHERE  StartOfRepair is not null AND EndOfRepair is null AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND MONTH(StartOfRepair) < " & monNum & ") from TEBMMaintenance b WHERE b.StartOfRepair is not null  AND b.EndOfRepair is null and MONTH(b.StartOfRepair) = " & monNum & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(StartOfRepair) = YEAR(a.StartOfRepair) AND (Process = a.Process) AND (Location = a.Location)), 0) as " & arrMonthName(nMon)
                            Else
                                SQL_Sub2 += ", ISNULL((select COUNT(bmID) + (SELECT COUNT(bmID) FROM TEBMMaintenance WHERE  StartOfRepair is not null AND EndOfRepair is null AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND MONTH(StartOfRepair) < " & monNum & ") from TEBMMaintenance b WHERE b.StartOfRepair is not null  AND b.EndOfRepair is null and MONTH(b.StartOfRepair) = " & monNum & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(StartOfRepair) = YEAR(a.StartOfRepair) AND (Process = a.Process) AND (Location = a.Location)), 0) as " & arrMonthName(nMon)
                            End If

                        End If
                        nMon += 1

                    Next
                    SQL_Main2 = "select " & SQL_Sub2 & " FROM TEBMMaintenance AS a
                                WHERE  YEAR(a.StartOfRepair) = '" & ddlYear.SelectedValue & "' or bmID is null GROUP BY YEAR(a.StartOfRepair), (a.Process), (a.Location)"

                    SQL_Main3 = "select COALESCE(NULLIF(COUNT(a.bmID) + (SELECT COUNT(bmID) FROM TEBMMaintenance WHERE  StartOfRepair is not null AND EndOfRepair is null AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(StartOfRepair) < " & ddlYear.SelectedValue & " AND Process = '" & selected_Proc & "' AND Location like '%" & selected_Loc & "%' or bmID IS NULL), 0)  / count(DISTINCT MONTH(a.StartOfRepair) + YEAR(a.StartOfRepair) * 12), 0) AS [60th] FROM TEBMMaintenance AS a
                                WHERE  StartOfRepair is not null AND EndOfRepair is null AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) and YEAR(a.StartOfRepair) = '" & ddlYear.SelectedValue & "' AND a.Process = '" & selected_Proc & "' AND a.Location like '%" & selected_Loc & "%' or bmID is null"

                End If
            Else

            End If
        End With
        Dim cmd1 As New SqlCommand(SQL_Main1_IN & " UNION ALL " & SQL_Main1_OUT, oConn)
        Dim sda1 As New SqlDataAdapter(cmd1)
        Dim dt1 As New DataTable()
        sda1.Fill(dt1)

        Dim cmd2 As New SqlCommand(SQL_SelectedMonth1_IN, oConn)
        Dim sda2 As New SqlDataAdapter(cmd2)
        Dim dt2 As New DataTable()
        sda2.Fill(dt2)

        Dim cmd3 As New SqlCommand(SQL_Main2, oConn)
        Dim sda3 As New SqlDataAdapter(cmd3)
        Dim dt3 As New DataTable()
        sda3.Fill(dt3)

        Dim cmd4 As New SqlCommand(SQL_SelectedMonth2, oConn)
        Dim sda4 As New SqlDataAdapter(cmd4)
        Dim dt4 As New DataTable()
        sda4.Fill(dt4)

        Dim cmd5 As New SqlCommand(SQL_SelectedMonth1_OUT, oConn)
        Dim sda5 As New SqlDataAdapter(cmd5)
        Dim dt5 As New DataTable()
        sda5.Fill(dt5)

        Dim cmd6 As New SqlCommand(SQL_Main3, oConn)
        Dim sda6 As New SqlDataAdapter(cmd6)
        Dim dt6 As New DataTable()
        sda6.Fill(dt6)

        'Detect if the button RAW is activated



        Dim cnt_Month As Integer = 0
        For Each dc As DataColumn In dt1.Columns
            If dt1.Rows.Count > 0 And dt2.Rows.Count > 0 And dt5.Rows.Count > 0 Then
                If dc.Caption = ddlCMonth.SelectedItem.Text Then
                    ChartName.Series("Series1").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(1)(cnt_Month)))
                    ChartName.Series("Series2").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(0)(cnt_Month)))

                    'Temporary remove this item due to error encountered 7/23/2021
                    'For i As Integer = 0 To dt2.Rows.Count - 1
                    '    ChartName.Series("Series1").Points.AddXY(dt2(i)(0), dt2(i)(1))
                    '    ChartName.Series("Series2").Points.AddXY(dt5(i)(0), dt5(i)(1))
                    'Next

                    For i As Integer = 0 To dt2.Rows.Count - 1
                        ChartName.Series("Series1").Points.AddXY(dt2(i)(0), dt2(i)(1))
                    Next

                    For d As Integer = 0 To dt5.Rows.Count - 1
                        ChartName.Series("Series2").Points.AddXY(dt5(d)(0), dt5(d)(1))
                    Next

                Else
                    ChartName.Series("Series1").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(1)(cnt_Month)))
                    ChartName.Series("Series2").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(0)(cnt_Month)))
                End If
                cnt_Month += 1
            End If
        Next

        cnt_Month = 0
        For Each dc As DataColumn In dt3.Columns
            If dt3.Rows.Count > 0 And dt4.Rows.Count > 0 And dt6.Rows.Count > 0 Then
                If dc.Caption = ddlCMonth.SelectedItem.Text Then
                    ChartName.Series("Series3").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt3.Rows(0)(cnt_Month)))
                    For i As Integer = 0 To dt4.Rows.Count - 1
                        ChartName.Series("Series3").Points.AddXY(dt4(i)(0), isNullChangeToZero(dt4(i)(1)))
                    Next

                Else
                    If cnt_Month = 0 Then
                        ChartName.Series("Series3").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt6.Rows(0)(cnt_Month)))
                    Else
                        ChartName.Series("Series3").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt3.Rows(0)(cnt_Month)))
                    End If

                End If
                cnt_Month += 1
            End If
        Next

        'Additional code to save Chart Image for report purpose that will be transfer to excel 7/29/2020
        ChartName.SaveImage(imgReportPath(ddlProc.SelectedItem.ToString(), ddlLocID.SelectedItem.ToString(), "chartBMCon", ddlCMonth.SelectedItem.ToString(), ddlYear.SelectedValue.ToString()), ChartImageFormat.Png)

    End Sub

    Private Function imgReportPath(Process As String, LocID As String, ChartName As String, Month As String, Year As String) As String

        Dim strFolder As String
        Dim filename As String
        strFolder = Server.MapPath("~/Upload/GraphReport/TE/")
        filename = Process + "_" + LocID + "_" + ChartName + Month + Year + ".png"
        Return strFolder + filename

    End Function

    Private Sub doLoadSTOPTIMECONGraph(ChartName As Chart, selected_Loc As String, selected_Proc As String)
        Dim SQL_Main1 As String = ""
        Dim SQL_Main2 As String = ""
        Dim SQL_SubMain1 As String = ""
        Dim SQL_SubMain2 As String = ""
        Dim SQL_SubMain3 As String = ""
        Dim SQL_SelectedMonth1 As String = ""
        Dim SQL_SelectedMonth2 As String = ""
        Dim f_SQL_Main As String = ""
        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"60th", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim oConn As New SqlConnection
        oConn = New SqlConnection(Me.connStr)
        oConn.Open()


        With ChartName
            .Titles("titleALL").Text = "STOPTIME CONDITION"
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 1
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            .Series("Series1").YAxisType = AxisType.Primary
            .Series("Series2").YAxisType = AxisType.Primary
            .Series("Series3").YAxisType = AxisType.Secondary
            '.ChartAreas("ChartArea1").AxisY2.Enabled = AxisEnabled.True
            '.ChartAreas("ChartArea1").AxisY2.Interval = 5
            .ChartAreas("ChartArea1").AxisY2.LineColor = Color.Transparent

            .ChartAreas("ChartArea1").AxisY2.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY2.Enabled = AxisEnabled.True
            .ChartAreas("ChartArea1").AxisY2.IsStartedFromZero = .ChartAreas("ChartArea1").AxisY.IsStartedFromZero

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                If ddlPMEE.SelectedItem.Text = "EE" Then
                    .ChartAreas("ChartArea1").AxisY.Maximum = 300
                Else
                    .ChartAreas("ChartArea1").AxisY.Maximum = 1000
                End If


            End If

            Dim SQL_Sub1 As String = ""
            Dim SQL_Sub2 As String = ""
            Dim LastDayOfMonth As String = DateTime.DaysInMonth(ddlYear.SelectedValue, ddlCMonth.SelectedValue)

            If ddlLocID.SelectedValue <> "0" Then
                If ddlCMonth.SelectedValue <> "0" Then
                    'Get RT + WT
                    Dim nMon As Integer = 1
                    For Each monNum In arrMonths
                        If monNum = CInt(ddlCMonth.SelectedValue) Then
                            SQL_SelectedMonth1 = "WITH DateTable
AS
(
    SELECT CAST('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & "01' AS Date) AS [DATE]
    UNION ALL
    SELECT DATEADD(dd, 1, [DATE])
    FROM DateTable
    WHERE DATEADD(dd, 1, [DATE]) < cast('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & LastDayOfMonth & "' as Date)
)
SELECT CONVERT(VARCHAR(10), dt.[DATE], 101) as DATE, ISNULL(SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)), 0) as RT, ISNULL(SUM(DATEDIFF(minute, GLConfirmOPReqDate, PMConfirmGLOPReqDate)),0) as WT
FROM [DateTable] dt
LEFT JOIN TEBMMaintenance md
ON CONVERT(VARCHAR(10), md.[EndOfRepair], 111) = CONVERT(VARCHAR(10), dt.[DATE], 111)
WHERE (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND md.Process = '" & selected_Proc & "' AND md.Location like '%" & selected_Loc & "%' OR md.bmID IS NULL
GROUP BY dt.[DATE], md.StartOfRepair, md.EndOfRepair, md.bmID, md.GLConfirmOPReqDate, md.PMConfirmGLOPReqDate
ORDER BY dt.[DATE]"
                            SQL_Sub1 += ", ISNULL((select SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) from TEBMMaintenance b WHERE MONTH(b.EndOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair) AND (Process = a.Process) AND (Location = a.Location)),0) as " & arrMonthName(nMon)
                        Else
                            SQL_Sub1 += ", ISNULL((select SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair))  from TEBMMaintenance b WHERE MONTH(b.EndOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair) AND (Process = a.Process) AND (Location = a.Location)),0) as " & arrMonthName(nMon)
                        End If
                        nMon += 1

                    Next
                    SQL_Main1 = "select (ISNULL(SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)), 0)  / count(DISTINCT MONTH(a.EndOfRepair) + YEAR(a.EndOfRepair) * 12)) AS [60th] " & SQL_Sub1 & " FROM TEBMMaintenance AS a
                                WHERE YEAR(a.EndOfRepair) = '" & ddlYear.SelectedValue & "' AND a.Process = '" & selected_Proc & "' AND a.Location like '%" & selected_Loc & "%' GROUP BY YEAR(a.EndOfRepair), (a.Process), (a.Location)"

                    Dim DupSQL_Main As String = SQL_Main1.Replace("StartOfRepair", "GLConfirmOPReqDate").Replace("EndOfRepair", "PMConfirmGLOPReqDate")
                    f_SQL_Main = SQL_Main1 & " UNION " & DupSQL_Main
                    'Get BM Loss
                    nMon = 1
                    For Each monNum In arrMonths
                        If monNum = CInt(ddlCMonth.SelectedValue) Then
                            SQL_SelectedMonth2 = "WITH DateTable
AS
(
    SELECT CAST('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & "01' AS Date) AS [DATE]
    UNION ALL
    SELECT DATEADD(dd, 1, [DATE])
    FROM DateTable
    WHERE DATEADD(dd, 1, [DATE]) < cast('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & LastDayOfMonth & "' as Date)
)
SELECT CONVERT(VARCHAR(10), dt.[DATE], 101) as DATE, ISNULL((select COUNT(bmID)  * (SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) + SUM(DATEDIFF(minute, GLConfirmOPReqDate, PMConfirmGLOPReqDate))) / (((SELECT COUNT(MCNo) from MCList where MCLocation = '" & selected_Loc & "' and ProcessID = '" & GetProcessID(selected_Proc) & "') - count(bmID)) * 23.25 * 60) * 100), 0) as BMLoss
FROM [DateTable] dt
LEFT JOIN TEBMMaintenance md
ON CONVERT(VARCHAR(10), md.[EndOfRepair], 111) = CONVERT(VARCHAR(10), dt.[DATE], 111)
WHERE (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND md.Process = '" & selected_Proc & "' AND md.Location like '%" & selected_Loc & "%' OR md.bmID IS NULL
GROUP BY dt.[DATE]
ORDER BY dt.[DATE]"
                            SQL_Sub2 += ", ISNULL((select COUNT(bmID)  * (SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) + SUM(DATEDIFF(minute, GLConfirmOPReqDate, PMConfirmGLOPReqDate))) / (((SELECT COUNT(MCNo) from MCList where MCLocation = '" & selected_Loc & "' and ProcessID = '" & GetProcessID(selected_Proc) & "') - count(bmID)) * 23.25 * 60) * 100 from TEBMMaintenance b WHERE MONTH(b.EndOfRepair) = " & monNum & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair) AND StartOfRepair is not null and EndOfRepair is not null), 0) as " & arrMonthName(nMon)
                        Else
                            SQL_Sub2 += ", ISNULL((select COUNT(bmID)  * (SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) + SUM(DATEDIFF(minute, GLConfirmOPReqDate, PMConfirmGLOPReqDate))) / (((SELECT COUNT(MCNo) from MCList where MCLocation = '" & selected_Loc & "' and ProcessID = '" & GetProcessID(selected_Proc) & "') - count(bmID)) * 23.25 * 60) * 100 from TEBMMaintenance b WHERE MONTH(b.EndOfRepair) = " & monNum & " AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair) AND StartOfRepair is not null and EndOfRepair is not null), 0) as " & arrMonthName(nMon)
                        End If
                        nMon += 1

                    Next
                    SQL_Main2 = "select ((select COUNT(bmID)  * (SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) + SUM(DATEDIFF(minute, GLConfirmOPReqDate, PMConfirmGLOPReqDate))) / (((SELECT COUNT(MCNo) from MCList where MCLocation = '" & selected_Loc & "' and ProcessID = '" & GetProcessID(selected_Proc) & "') - count(bmID)) * 23.25 * 60) * 100)  / count(DISTINCT MONTH(a.EndOfRepair) + YEAR(a.EndOfRepair) * 12)) AS [60th] " & SQL_Sub2 & " FROM TEBMMaintenance AS a
                                WHERE (a.StartOfRepair is not null AND a.EndOfRepair is not null) AND YEAR(a.EndOfRepair) = '" & ddlYear.SelectedValue & "' AND a.Process = '" & selected_Proc & "' AND a.Location like '%" & selected_Loc & "%' GROUP BY YEAR(a.EndOfRepair), (a.Process), (a.Location)"

                End If


            Else

            End If
        End With
        Dim cmd1 As New SqlCommand(f_SQL_Main, oConn)
        Dim sda1 As New SqlDataAdapter(cmd1)
        Dim dt1 As New DataTable()
        sda1.Fill(dt1)

        Dim cmd2 As New SqlCommand(SQL_SelectedMonth1, oConn)
        Dim sda2 As New SqlDataAdapter(cmd2)
        Dim dt2 As New DataTable()
        sda2.Fill(dt2)

        Dim cmd3 As New SqlCommand(SQL_Main2, oConn)
        Dim sda3 As New SqlDataAdapter(cmd3)
        Dim dt3 As New DataTable()
        sda3.Fill(dt3)

        Dim cmd4 As New SqlCommand(SQL_SelectedMonth2, oConn)
        Dim sda4 As New SqlDataAdapter(cmd4)
        Dim dt4 As New DataTable()
        sda4.Fill(dt4)

        Dim cnt_Month As Integer = 0
        For Each dc As DataColumn In dt1.Columns
            If dt1.Rows.Count > 1 And dt2.Rows.Count > 0 Then
                If dc.Caption = ddlCMonth.SelectedItem.Text Then
                    ChartName.Series("Series1").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(0)(cnt_Month)))
                    ChartName.Series("Series2").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(1)(cnt_Month)))
                    For i As Integer = 0 To dt2.Rows.Count - 1
                        ChartName.Series("Series1").Points.AddXY(dt2(i)(0), dt2(i)(1))
                        ChartName.Series("Series2").Points.AddXY(dt2(i)(0), dt2(i)(2))
                    Next
                Else
                    ChartName.Series("Series1").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(0)(cnt_Month)))
                    ChartName.Series("Series2").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(1)(cnt_Month)))
                End If
                cnt_Month += 1
            End If


        Next

        cnt_Month = 0
        For Each dc As DataColumn In dt3.Columns
            If dt3.Rows.Count > 0 And dt4.Rows.Count > 0 Then
                If dc.Caption = ddlCMonth.SelectedItem.Text Then
                    ChartName.Series("Series3").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt3.Rows(0)(cnt_Month)).ToString("##"))
                    For i As Integer = 0 To dt4.Rows.Count - 1
                        ChartName.Series("Series3").Points.AddXY(dt4(i)(0), isNullChangeToZero(dt4(i)(1)).ToString("##"))
                    Next
                Else
                    Dim nVal As Integer = Math.Truncate(100 * isNullChangeToZero(dt3.Rows(0)(cnt_Month))) / 100
                    ChartName.Series("Series3").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt3.Rows(0)(cnt_Month)))
                End If
                cnt_Month += 1
            End If
        Next

        'Additional code to save Chart Image for report purpose that will be transfer to excel 7/29/2020
        ChartName.SaveImage(imgReportPath(ddlProc.SelectedItem.ToString(), ddlLocID.SelectedItem.ToString(), "chartSTOPTIMECON", ddlCMonth.SelectedItem.ToString(), ddlYear.SelectedValue.ToString()), ChartImageFormat.Png)

    End Sub

    Private Sub doLoadOCCMCGraph(ChartName As Chart, selected_Loc As String, selected_Proc As String)
        Dim SQL_Main1 As String = ""
        Dim SQL_Main2 As String = ""
        Dim SQL_SubMain1 As String = ""
        Dim SQL_SubMain2 As String = ""
        Dim SQL_SubMain3 As String = ""
        Dim SQL_SelectedMonth1 As String = ""
        Dim SQL_SelectedMonth2 As String = ""
        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"60th", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim oConn As New SqlConnection
        oConn = New SqlConnection(Me.connStr)
        oConn.Open()


        With ChartName
            .Titles("titleALL").Text = "OCC/ MACHINE CONDITION"
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 1
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            .ChartAreas("ChartArea1").AxisY.Interval = 20
            .Series("Series1").YAxisType = AxisType.Primary
            .Series("Series5").YAxisType = AxisType.Secondary
            '.ChartAreas("ChartArea1").AxisY2.Enabled = AxisEnabled.True
            '.ChartAreas("ChartArea1").AxisY2.Interval = 5
            .ChartAreas("ChartArea1").AxisY2.LineColor = Color.Transparent

            .ChartAreas("ChartArea1").AxisY2.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY2.Enabled = AxisEnabled.True
            .ChartAreas("ChartArea1").AxisY2.IsStartedFromZero = .ChartAreas("ChartArea1").AxisY.IsStartedFromZero

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                If ddlPMEE.SelectedItem.Text = "EE" Then
                    .ChartAreas("ChartArea1").AxisY.Maximum = 300
                Else
                    .ChartAreas("ChartArea1").AxisY.Maximum = 1000
                End If


            End If

            Dim SQL_Sub1 As String = ""
            Dim SQL_Sub2 As String = ""
            Dim LastDayOfMonth As String = DateTime.DaysInMonth(ddlYear.SelectedValue, ddlCMonth.SelectedValue)

            If ddlLocID.SelectedValue <> "0" Then
                If ddlCMonth.SelectedValue <> "0" Then
                    'Get Active MC
                    Dim nMon As Integer = 1
                    For Each monNum In arrMonths
                        If monNum = CInt(ddlCMonth.SelectedValue) Then
                            SQL_SelectedMonth1 = "WITH DateTable
AS
(
    SELECT CAST('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & "01' AS Date) AS [DATE]
    UNION ALL
    SELECT DATEADD(dd, 1, [DATE])
    FROM DateTable
    WHERE DATEADD(dd, 1, [DATE]) < cast('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & LastDayOfMonth & "' as Date)
)
SELECT CONVERT(VARCHAR(10), dt.[DATE], 101) as DATE, (select COUNT(MCNo) from MCList where MCLocation = '" & selected_Loc & "' and ProcessID = '" & GetProcessID(selected_Proc) & "') - count(md.bmID) as TotalActiveMC
FROM [DateTable] dt
LEFT JOIN TEBMMaintenance md
ON CONVERT(VARCHAR(10), md.[EndOfRepair], 111) = CONVERT(VARCHAR(10), dt.[DATE], 111)
WHERE (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND md.Process = '" & selected_Proc & "' AND md.Location like '%" & selected_Loc & "%' OR md.bmID IS NULL
GROUP BY dt.[DATE]
ORDER BY dt.[DATE]"
                            SQL_Sub1 += ", ISNULL((select (SELECT COUNT(MCNo) from MCList where MCLocation = '" & selected_Loc & "' and ProcessID = '" & GetProcessID(selected_Proc) & "') - count(b.bmID) from TEBMMaintenance b WHERE MONTH(b.EndOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair)),0) as " & arrMonthName(nMon)
                        Else
                            SQL_Sub1 += ", ISNULL((select (SELECT COUNT(MCNo) from MCList where MCLocation = '" & selected_Loc & "' and ProcessID = '" & GetProcessID(selected_Proc) & "') - count(b.bmID) from TEBMMaintenance b WHERE MONTH(b.EndOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair)),0) as " & arrMonthName(nMon)
                        End If
                        nMon += 1

                    Next
                    SQL_Main1 = "select ((select COUNT(MCNo) from MCList where MCLocation = '" & selected_Loc & "' and ProcessID = '" & GetProcessID(selected_Proc) & "') - count(a.bmID)  / count(DISTINCT MONTH(a.EndOfRepair) + YEAR(a.EndOfRepair) * 12)) AS [60th] " & SQL_Sub1 & " FROM TEBMMaintenance AS a
                                WHERE YEAR(a.EndOfRepair) = '" & ddlYear.SelectedValue & "' GROUP BY YEAR(a.EndOfRepair)"


                    'Get Occ/Mc
                    nMon = 1
                    For Each monNum In arrMonths
                        If monNum = CInt(ddlCMonth.SelectedValue) Then
                            SQL_SelectedMonth2 = "WITH DateTable
AS
(
    SELECT CAST('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & "01' AS Date) AS [DATE]
    UNION ALL
    SELECT DATEADD(dd, 1, [DATE])
    FROM DateTable
    WHERE DATEADD(dd, 1, [DATE]) < cast('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & LastDayOfMonth & "' as Date)
)
SELECT CONVERT(VARCHAR(10), dt.[DATE], 101) as DATE, count(md.bmID)
FROM [DateTable] dt
LEFT JOIN TEBMMaintenance md
ON CONVERT(VARCHAR(10), md.[EndOfRepair], 111) = CONVERT(VARCHAR(10), dt.[DATE], 111)
WHERE (StartOfRepair is not null AND EndOfRepair is not null) and (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND md.Process = '" & selected_Proc & "' AND md.Location like '%" & selected_Loc & "%'  OR md.bmID IS NULL
GROUP BY dt.[DATE]
ORDER BY dt.[DATE]"
                            SQL_Sub2 += ", ISNULL((select count(b.bmID) from TEBMMaintenance b WHERE (StartOfRepair is not null AND EndOfRepair is not null) AND MONTH(b.EndOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair) AND (Process = a.Process) AND (Location = a.Location)),0) as " & arrMonthName(nMon)
                        Else
                            SQL_Sub2 += ", ISNULL((select count(b.bmID) from TEBMMaintenance b WHERE (StartOfRepair is not null AND EndOfRepair is not null) AND MONTH(b.EndOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair) AND (Process = a.Process) AND (Location = a.Location)),0) as " & arrMonthName(nMon)
                        End If
                        nMon += 1

                    Next
                    SQL_Main2 = "select (count(a.bmID)  / count(DISTINCT MONTH(a.EndOfRepair) + YEAR(a.EndOfRepair) * 12)) AS [60th] " & SQL_Sub2 & " FROM TEBMMaintenance AS a
                                WHERE (a.StartOfRepair is not null AND a.EndOfRepair is not null) AND a.Process = '" & selected_Proc & "' AND a.Location like '%" & selected_Loc & "%' AND YEAR(a.EndOfRepair) = '" & ddlYear.SelectedValue & "' GROUP BY YEAR(a.EndOfRepair), (a.Process), (a.Location)"
                End If
            Else

            End If
        End With
        Dim cmd1 As New SqlCommand(SQL_Main1, oConn)
        Dim sda1 As New SqlDataAdapter(cmd1)
        Dim dt1 As New DataTable()
        sda1.Fill(dt1)

        Dim cmd2 As New SqlCommand(SQL_SelectedMonth1, oConn)
        Dim sda2 As New SqlDataAdapter(cmd2)
        Dim dt2 As New DataTable()
        sda2.Fill(dt2)

        Dim cmd3 As New SqlCommand(SQL_Main2, oConn)
        Dim sda3 As New SqlDataAdapter(cmd3)
        Dim dt3 As New DataTable()
        sda3.Fill(dt3)

        Dim cmd4 As New SqlCommand(SQL_SelectedMonth2, oConn)
        Dim sda4 As New SqlDataAdapter(cmd4)
        Dim dt4 As New DataTable()
        sda4.Fill(dt4)

        Dim cnt_Month As Integer = 0
        For Each dc As DataColumn In dt1.Columns
            If dt1.Rows.Count > 0 Then
                If dc.Caption = ddlCMonth.SelectedItem.Text Then
                    ChartName.Series("Series1").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(0)(cnt_Month)))
                    For i As Integer = 0 To dt2.Rows.Count - 1
                        ChartName.Series("Series1").Points.AddXY(dt2(i)(0), dt2(i)(1))
                    Next

                Else
                    ChartName.Series("Series1").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(0)(cnt_Month)))
                End If
                cnt_Month += 1
            End If
        Next

        cnt_Month = 0
        Dim S1 As Series = ChartName.Series("Series5")
        S1.Label = "#VALY"
        S1.LabelForeColor = Color.Black
        S1("LabelStyle") = "Bottom"
        For Each dc As DataColumn In dt3.Columns
            If dt3.Rows.Count > 0 Then
                If dc.Caption = ddlCMonth.SelectedItem.Text Then
                    Dim res As Decimal = isNullChangeToZero(dt3.Rows(0)(cnt_Month)) / isNullChangeToZero(dt1.Rows(0)(cnt_Month))
                    ChartName.Series("Series5").Points.AddXY(arrMonthName(cnt_Month).ToString(), Math.Round(res, 2, MidpointRounding.AwayFromZero))
                    For i As Integer = 0 To dt4.Rows.Count - 1
                        Dim res_d As Decimal = dt4(i)(1) / dt2(i)(1)
                        ChartName.Series("Series5").Points.AddXY(dt4(i)(0), Math.Round(res_d, 2, MidpointRounding.AwayFromZero))
                    Next

                Else
                    Dim res As Decimal = isNullChangeToZero(dt3.Rows(0)(cnt_Month)) / isNullChangeToZero(dt1.Rows(0)(cnt_Month))
                    ChartName.Series("Series5").Points.AddXY(arrMonthName(cnt_Month).ToString(), Math.Round(res, 2, MidpointRounding.AwayFromZero))
                End If
                cnt_Month += 1

            End If
        Next

        'Additional code to save Chart Image for report purpose that will be transfer to excel 7/29/2020
        ChartName.SaveImage(imgReportPath(ddlProc.SelectedItem.ToString(), ddlLocID.SelectedItem.ToString(), "chartOCCMC", ddlCMonth.SelectedItem.ToString(), ddlYear.SelectedValue.ToString()), ChartImageFormat.Png)

        'Dim area1 As ChartArea = ChartName.ChartAreas.Add("ChartAreaCopy_Series1")
        'area1.BackColor = Color.Transparent
        'area1.BorderColor = Color.Transparent
        'area1.Position.FromRectangleF(ChartName.ChartAreas(0).Position.ToRectangleF())
        'area1.InnerPlotPosition.FromRectangleF(ChartName.ChartAreas(0).InnerPlotPosition.ToRectangleF())
        'area1.AxisX.MajorGrid.Enabled = False
        'area1.AxisX.MajorTickMark.Enabled = False
        'area1.AxisX.LabelStyle.Enabled = False
        'area1.AxisY.MajorGrid.Enabled = False
        'area1.AxisY.MajorTickMark.Enabled = False
        'area1.AxisY.LabelStyle.Enabled = False

        'area1.AxisY2.Enabled = AxisEnabled.True
        'area1.AxisY2.LabelStyle.Enabled = True
        'area1.AxisY2.LabelStyle.Enabled = True

        '' Create a copy of specified series, and change Y Values to categories

        'Dim seriesCopy As Series = ChartName.Series.Add("Series1_Copy")
        'seriesCopy.ChartType = SeriesChartType.Line

        'cnt_Month = 0


        '' Hide copied series
        ''seriesCopy.IsVisibleInLegend = False
        ''seriesCopy.Color = Color.Transparent
        ''seriesCopy.BorderColor = Color.Transparent

        ''Drop it in the chart to make the area show (only the AxisY2 should appear)
        'seriesCopy.ChartArea = area1.Name

    End Sub

    Private Function GetProcessID(selected_Proc As String) As String
        Dim matchingvalue = ddlProc.Items.FindByText(selected_Proc)
        Return matchingvalue.Value
    End Function

    Private Sub doLoadLongBMGraph(ChartName As Chart, selected_Loc As String, selected_Proc As String)
        Dim SQL_Main As String = ""
        Dim SQL_SubMain1 As String = ""
        Dim SQL_SubMain2 As String = ""
        Dim SQL_SubMain3 As String = ""
        Dim SQL_SelectedMonth As String = ""
        Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
        Dim arrMonthName() As String = {"60th", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}
        Dim oConn As New SqlConnection
        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        With ChartName
            .Titles("titleALL").Text = " - LONG BM (10H over) Condition"
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid
            .ChartAreas("ChartArea1").AxisY.Interval = 2

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                If ddlPMEE.SelectedItem.Text = "EE" Then
                    .ChartAreas("ChartArea1").AxisY.Maximum = 300
                Else
                    .ChartAreas("ChartArea1").AxisY.Maximum = 1000
                End If
            End If


            Dim SQL_Sub As String = ""
            Dim LastDayOfMonth As String = DateTime.DaysInMonth(ddlYear.SelectedValue, ddlCMonth.SelectedValue)

            If ddlLocID.SelectedValue <> "0" Then
                If ddlCMonth.SelectedValue <> "0" Then
                    Dim nMon As Integer = 1
                    For Each monNum In arrMonths
                        If monNum = CInt(ddlCMonth.SelectedValue) Then
                            SQL_SelectedMonth = "WITH DateTable
AS
(
    SELECT CAST('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & "01' AS Date) AS [DATE]
    UNION ALL
    SELECT DATEADD(dd, 1, [DATE])
    FROM DateTable
    WHERE DATEADD(dd, 1, [DATE]) < cast('" & ddlYear.SelectedValue & ddlCMonth.SelectedValue & LastDayOfMonth & "' as Date)
)
SELECT CONVERT(VARCHAR(10), dt.[DATE], 101) as DATE, COUNT(md.bmID) AS TOTAL
FROM [DateTable] dt
LEFT JOIN TEBMMaintenance md
ON CONVERT(VARCHAR(10), md.[EndOfRepair], 111) = CONVERT(VARCHAR(10), dt.[DATE], 111)
WHERE DATEDIFF(minute, md.StartOfRepair, md.EndOfRepair) >= 10 AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND md.Process = '" & selected_Proc & "' AND md.Location like '%" & selected_Loc & "%' OR md.bmID IS NULL
GROUP BY dt.[DATE]
ORDER BY dt.[DATE]"
                            SQL_Sub += ", ISNULL((Select COUNT(bmID) from TEBMMaintenance where DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 600 AND MONTH(EndOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair) AND (Process = a.Process) AND (Location = a.Location) GROUP BY MONTH(EndOfRepair), Process, Location),0) as " & arrMonthName(nMon)
                        Else
                            SQL_Sub += ", ISNULL((Select COUNT(bmID) from TEBMMaintenance where DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 600 AND MONTH(EndOfRepair) = '" & monNum & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND YEAR(EndOfRepair) = YEAR(a.EndOfRepair) AND (Process = a.Process) AND (Location = a.Location) GROUP BY MONTH(EndOfRepair), Process, Location),0) as " & arrMonthName(nMon)
                        End If
                        nMon += 1
                    Next
                    SQL_Main = "SELECT COUNT(a.bmID) / count(DISTINCT MONTH(a.EndOfRepair) + YEAR(a.EndOfRepair) * 12) as [60th] " & SQL_Sub & " FROM TEBMMaintenance AS a
                                WHERE YEAR(a.EndOfRepair) = '" & ddlYear.SelectedValue & "' AND a.Process = '" & selected_Proc & "' AND a.Location like '%" & selected_Loc & "%' GROUP BY YEAR(a.EndOfRepair), a.Process, a.Location"

                End If
            Else

            End If
        End With
        Dim cmd1 As New SqlCommand(SQL_Main, oConn)
        Dim sda1 As New SqlDataAdapter(cmd1)
        Dim dt1 As New DataTable()
        sda1.Fill(dt1)

        Dim cmd2 As New SqlCommand(SQL_SelectedMonth, oConn)
        Dim sda2 As New SqlDataAdapter(cmd2)
        Dim dt2 As New DataTable()
        sda2.Fill(dt2)

        Dim cnt_Month As Integer = 0
        For Each dc As DataColumn In dt1.Columns
            If dt1.Rows.Count > 0 Then
                If dc.Caption = ddlCMonth.SelectedItem.Text Then
                    If dt1.Rows.Count > 0 Then
                        ChartName.Series("Series1").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(0)(cnt_Month)))
                    End If

                    For i As Integer = 0 To dt2.Rows.Count - 1
                        If dt2.Rows.Count > 0 Then
                            ChartName.Series("Series1").Points.AddXY(dt2(i)(0), dt2(i)(1))
                        End If

                    Next

                Else
                    If dt1.Rows.Count > 0 Then
                        ChartName.Series("Series1").Points.AddXY(arrMonthName(cnt_Month).ToString(), isNullChangeToZero(dt1.Rows(0)(cnt_Month)))
                    End If

                End If
                cnt_Month += 1
            End If
        Next

        'Additional code to save Chart Image for report purpose that will be transfer to excel 7/29/2020
        ChartName.SaveImage(imgReportPath(ddlProc.SelectedItem.ToString(), ddlLocID.SelectedItem.ToString(), "chartLongBM", ddlCMonth.SelectedItem.ToString(), ddlYear.SelectedValue.ToString()), ChartImageFormat.Png)



    End Sub

    Private Sub doLoadPerBMPointGraph(ChartName As Chart, selected_Loc As String, selected_Proc As String)
        Dim SQL_Main As String = ""
        Dim SQL_SubMain1 As String = ""
        Dim SQL_SubMain2 As String = ""
        Dim SQL_SubMain3 As String = ""
        Dim oConn As New SqlConnection
        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        With ChartName
            .Titles("titleALL").Text = selected_Loc & " - BM POINT "
            '.ChartAreas("ChartArea1").AxisX.Title = "MONTH"
            .ChartAreas("ChartArea1").AxisX.MajorGrid.Enabled = False
            .ChartAreas("ChartArea1").AxisY.MajorGrid.Enabled = True
            .ChartAreas("ChartArea1").AxisY.MajorGrid.LineDashStyle = ChartDashStyle.Dot
            .ChartAreas("ChartArea1").BorderColor = Color.DarkGray
            .ChartAreas("ChartArea1").BorderWidth = 2
            .ChartAreas("ChartArea1").BorderDashStyle = ChartDashStyle.Solid

            .ChartAreas("ChartArea1").AxisY.Minimum = 0
            If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then
                If ddlPMEE.SelectedItem.Text = "EE" Then
                    .ChartAreas("ChartArea1").AxisY.Maximum = 300
                Else
                    .ChartAreas("ChartArea1").AxisY.Maximum = 1000
                End If


            End If

            Dim arrMonths() As Integer = {4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3}
            Dim arrMonthName() As String = {"APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}


            If ddlLocID.SelectedValue <> "0" Then
                If ddlCMonth.SelectedValue <> "0" Then
                    SQL_Main = "SELECT dbo.TEPoint.BMPoint, COUNT(dbo.TEBMMaintenance.bmID) AS BMCount FROM dbo.TEBMMaintenance LEFT OUTER JOIN dbo.TEPoint ON dbo.TEBMMaintenance.BMPointID = dbo.TEPoint.BMPointID WHERE (dbo.TEBMMaintenance.BMPointID IS NOT NULL) AND (dbo.TEBMMaintenance.BMPointID <> '0') AND (dbo.TEBMMaintenance.BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (MONTH(dbo.TEBMMaintenance.EndOfRepair) = '" & ddlCMonth.SelectedValue & "') AND (YEAR(dbo.TEBMMaintenance.EndOfRepair) = '" & ddlYear.SelectedValue & "') AND (dbo.TEBMMaintenance.Process = '" + selected_Proc + "') AND (dbo.TEBMMaintenance.Location LIKE '%" & selected_Loc & "%') GROUP BY dbo.TEPoint.BMPoint"
                End If
            Else


            End If
        End With
        Dim cmd As New SqlCommand(SQL_Main, oConn)
        Dim sda As New SqlDataAdapter(cmd)
        Dim dt As New DataTable()
        sda.Fill(dt)
        With ChartName
            .Series("Series1").Points.DataBindXY(dt.DefaultView, "BMPoint", dt.DefaultView, "BMCount")
        End With

        'Additional code to save Chart Image for report purpose that will be transfer to excel 7/29/2020
        ChartName.SaveImage(imgReportPath(ddlProc.SelectedItem.ToString(), ddlLocID.SelectedItem.ToString(), "chartPerBMPoint", ddlCMonth.SelectedItem.ToString(), ddlYear.SelectedValue.ToString()), ChartImageFormat.Png)


    End Sub

    Protected Sub btnExportData_Click(sender As Object, e As EventArgs) Handles btnExportData.Click

        'Temporarily Disabled due to simulation of extracting the RAW Data.
        'If ddlProcID.SelectedValue = "0" Then Exit Sub
        ''If ddlDuration.SelectedItem.Text = "MONTHLY" Then
        'exportRawDataMonthly()
        ''End If


        If IsPostBack Then
            'Temporarily Disabled due to simulation of extracting the RAW Data.
            'load_TEDataGraph()

            exportRawDataMonthly()
        End If







    End Sub

    Private Sub exportRawDataMonthly()

        'If ddlProcID.SelectedValue = "0" Then Exit Sub
        If ddlProc.SelectedValue = "0" Then Exit Sub

        Dim sqlCrit As String = ""

        If ddlMCTypeID.SelectedValue <> "0" And ddlMCTypeID.Items.Count <> 0 Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" And ddlMCNo.Items.Count <> 0 Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" And ddlPackage.Items.Count <> 0 Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If
        If ddlLocID.SelectedValue <> "0" And ddlLocID.Items.Count <> 0 Then
            sqlCrit += " AND Location='" & ddlLocID.SelectedValue & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" And ddlBMCase.Items.Count <> 0 Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" And ddlMcUnit.Items.Count <> 0 Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlLocID.SelectedValue <> "0" And ddlLocID.Items.Count <> 0 Then
            sqlCrit += " AND a.Location='" & ddlLocID.SelectedValue & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        'If cbMcType.Checked = True Or cbBMCase.Checked = True Or cbMcUnit.Checked = True Or cbMcNo.Checked = True Or cbPackage.Checked = True Then
        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        sqlCrit += " And (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') "
        'End If

        Dim sqlStr As String = "SELECT a.Process, a.Location, MCNo AS [Machine Number], RequestItem AS [BM Case], b.BMMCUnit AS [MC Unit], MCType AS [Machine Type], PkgName AS [Package], RepairedByEnd AS [Employee No.], OccurrenceDate AS [Requested Date],GLConfirmOPReqDate AS [GL Request Approval],StartOfRepair AS [PM Start of Repair], IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',PMTurnOvertoPEDate,EndOfRepair) AS [PM End of Repair], DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair) AS [PM Waiting Time], DATEDIFF(minute,startofrepair,IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',PMTurnOvertoPEDate,EndOfRepair)) AS [PM Total Repair Time], IIF(DATEDIFF(minute,startofrepair,IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',PMTurnOvertoPEDate,EndOfRepair)) >= 240,'Yes','No') AS [PM isLong BM]
					,IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',PEConfirmPMTurnoverDate,Null) AS [EE Start of Repair]
					,IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',EndOfRepair,Null) AS [EE End of Repair]
					,DATEDIFF(minute, IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',PMTurnOvertoPEDate,Null), IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',PEConfirmPMTurnoverDate,Null)) AS [EE Waiting Time]
					,DATEDIFF(minute,IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',PEConfirmPMTurnoverDate,Null),IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',EndOfRepair,Null)) AS [EE Total Repair Time]
					,IIF(DATEDIFF(minute,IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',PEConfirmPMTurnoverDate,Null),IIF(a.Turnover='PE' OR a.Turnover='EE' OR a.Turnover='CC' OR a.Turnover='VIS',EndOfRepair,Null)) >= 240,'Yes','No') AS [EE isLong BM]
					,(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS [Total QTY Change Parts]
					,Why1,Why2,Why3
					,Treatment1,TreatmentBefore1,TreatmentAfter1,TreatmentBy1,TreatmentDate1
					,Treatment2,TreatmentBefore2,TreatmentAfter2,TreatmentBy2,TreatmentDate2
					,Treatment3,TreatmentBefore3,TreatmentAfter3,TreatmentBy3,TreatmentDate3
					,Treatment4,TreatmentBefore4,TreatmentAfter4,TreatmentBy4,TreatmentDate4
					,Treatment5,TreatmentBefore5,TreatmentAfter5,TreatmentBy5,TreatmentDate5
					,Treatment6,TreatmentBefore6,TreatmentAfter6,TreatmentBy6,TreatmentDate6
					,Treatment7,TreatmentBefore7,TreatmentAfter7,TreatmentBy7,TreatmentDate8
					,Treatment8,TreatmentBefore8,TreatmentAfter8,TreatmentBy8,TreatmentDate8
					,Treatment9,TreatmentBefore9,TreatmentAfter9,TreatmentBy9,TreatmentDate9
					,Treatment10,TreatmentBefore10,TreatmentAfter10,TreatmentBy10,TreatmentDate10
					,Treatment11,TreatmentBefore11,TreatmentAfter11,TreatmentBy11,TreatmentDate11
					,Treatment12,TreatmentBefore12,TreatmentAfter12,TreatmentBy12,TreatmentDate12
					,Treatment13,TreatmentBefore13,TreatmentAfter13,TreatmentBy13,TreatmentDate13
					,Treatment14,TreatmentBefore14,TreatmentAfter14,TreatmentBy14,TreatmentDate14
					FROM " & ddlProcID.SelectedItem.Text & "BMMaintenance AS a
					INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
					WHERE a.BMCategoryID=" & ddlPMCategory.SelectedValue & " AND bmstatusid in (4, 8, 11, 12, 13, 14) AND YEAR(EndOfRepair)=" & ddlYear.SelectedItem.Text & "  AND a.Process='" & ddlProcID.SelectedItem.Text & "' " & sqlCrit & " 
					ORDER BY EndOfRepair,Location ASC "

        Dim TargetViewRawData As String = ddlProcID.SelectedItem.Text & "ReportsRawData"

        Using con As New SqlConnection(Me.connStr)
            Using cmd As New SqlCommand(sqlStr)
                Using sda As New SqlDataAdapter()
                    cmd.Connection = con
                    sda.SelectCommand = cmd
                    Using dt As New DataTable()
                        sda.Fill(dt)

                        'Build the CSV file data as a Comma separated string.
                        Dim csv As String = String.Empty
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

                        For Each row As DataRow In dt.Rows
                            Dim aCtr As Integer = 0
                            For Each column As DataColumn In dt.Columns
                                'Add the Data rows.
                                If aCtr < (dt.Columns.Count - notIncludedCOl) Then
                                    'csv += row(column.ColumnName).ToString().Replace(",", ";") + ","c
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

    Protected Sub ddlBMCase_SelectedIndexChanged(sender As Object, e As EventArgs)
        If IsPostBack Then

        End If
    End Sub

    Protected Sub ddlMcUnit_SelectedIndexChanged(sender As Object, e As EventArgs)
        If IsPostBack Then

        End If
    End Sub

    Private Sub loadChartMTTRMcType()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY [MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartMTTR.ChartAreas("ChartArea1").AxisX.Title = "MACHINE TYPE"
        chartMTTR.Series(seriesID).XValueMember = "MCType"
        chartMTTR.Series(seriesID).YValueMembers = "RepairTime"
        chartMTTR.DataSource = dbDTable
        chartMTTR.DataBind()
        dbDSource.Dispose()

        If chartMTTR.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartMTTR.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartMTTRBMCase()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [RequestItem], [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] 
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND c.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY [RequestItem],[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartMTTR.ChartAreas("ChartArea1").AxisX.Title = "BM CASE"
        chartMTTR.Series(seriesID).XValueMember = "RequestItem"
        chartMTTR.Series(seriesID).YValueMembers = "RepairTime"
        chartMTTR.DataSource = dbDTable
        chartMTTR.DataBind()
        dbDSource.Dispose()

        If chartMTTR.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartMTTR.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartMTTRBMcUnit()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT b.BMMCUnit,[MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY b.BMMCUnit,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartMTTR.ChartAreas("ChartArea1").AxisX.Title = "BM UNIT"
        chartMTTR.Series(seriesID).XValueMember = "BMMCUnit"
        chartMTTR.Series(seriesID).YValueMembers = "RepairTime"
        chartMTTR.DataSource = dbDTable
        chartMTTR.DataBind()
        dbDSource.Dispose()

        If chartMTTR.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartMTTR.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartMTTRMachine()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT MCNo, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY MCNo,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartMTTR.ChartAreas("ChartArea1").AxisX.Title = "MACHINE NUMBER"
        chartMTTR.Series(seriesID).XValueMember = "MCNo"
        chartMTTR.Series(seriesID).YValueMembers = "RepairTime"
        chartMTTR.DataSource = dbDTable
        chartMTTR.DataBind()
        dbDSource.Dispose()

        If chartMTTR.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartMTTR.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartMTTRPackage()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT PkgName, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY PkgName,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartMTTR.ChartAreas("ChartArea1").AxisX.Title = "PACKAGE Number"
        chartMTTR.Series(seriesID).XValueMember = "PkgName"
        chartMTTR.Series(seriesID).YValueMembers = "RepairTime"
        chartMTTR.DataSource = dbDTable
        chartMTTR.DataBind()
        dbDSource.Dispose()

        If chartMTTR.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartMTTR.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartWTMcType()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY [MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartWT.ChartAreas("ChartArea1").AxisX.Title = "MACHINE TYPE"
        chartWT.Series(seriesID).XValueMember = "MCType"
        chartWT.Series(seriesID).YValueMembers = "RepairTime"
        chartWT.DataSource = dbDTable
        chartWT.DataBind()
        dbDSource.Dispose()

        If chartWT.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartWT.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartWTBMCase()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [RequestItem], [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND c.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY [RequestItem],[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartWT.ChartAreas("ChartArea1").AxisX.Title = "BM CASE"
        chartWT.Series(seriesID).XValueMember = "RequestItem"
        chartWT.Series(seriesID).YValueMembers = "RepairTime"
        chartWT.DataSource = dbDTable
        chartWT.DataBind()
        dbDSource.Dispose()

        If chartWT.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartWT.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartWTMcUnit()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT b.BMMCUnit,[MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY b.BMMCUnit,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartWT.ChartAreas("ChartArea1").AxisX.Title = "BM UNIT"
        chartWT.Series(seriesID).XValueMember = "BMMCUnit"
        chartWT.Series(seriesID).YValueMembers = "RepairTime"
        chartWT.DataSource = dbDTable
        chartWT.DataBind()
        dbDSource.Dispose()

        If chartWT.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartWT.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartWTMachine()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT MCNo, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY MCNo,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartWT.ChartAreas("ChartArea1").AxisX.Title = "MACHINE NUMBER"
        chartWT.Series(seriesID).XValueMember = "MCNo"
        chartWT.Series(seriesID).YValueMembers = "RepairTime"
        chartWT.DataSource = dbDTable
        chartWT.DataBind()
        dbDSource.Dispose()

        If chartWT.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartWT.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartWTPackage()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT PkgName, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY PkgName,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)
        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartWT.ChartAreas("ChartArea1").AxisX.Title = "PACKAGE Number"
        chartWT.Series(seriesID).XValueMember = "PkgName"
        chartWT.Series(seriesID).YValueMembers = "RepairTime"
        chartWT.DataSource = dbDTable
        chartWT.DataBind()
        dbDSource.Dispose()

        If chartWT.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartWT.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartLBMBMCase()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [RequestItem], [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND c.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240 " & sqlCrit & "
			GROUP BY [RequestItem],[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartLBM.ChartAreas("ChartArea1").AxisX.Title = "BM CASE"
        chartLBM.Series(seriesID).XValueMember = "RequestItem"
        chartLBM.Series(seriesID).YValueMembers = "BMCount"
        chartLBM.DataSource = dbDTable
        chartLBM.DataBind()
        dbDSource.Dispose()

        If chartLBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartLBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartLBMMcUnit()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT b.BMMCUnit,[MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount     
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240 " & sqlCrit & "
			GROUP BY b.BMMCUnit,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartLBM.ChartAreas("ChartArea1").AxisX.Title = "BM UNIT"
        chartLBM.Series(seriesID).XValueMember = "BMMCUnit"
        chartLBM.Series(seriesID).YValueMembers = "BMCount"
        chartLBM.DataSource = dbDTable
        chartLBM.DataBind()
        dbDSource.Dispose()

        If chartLBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartLBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartLBMMachine()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT MCNo, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair) >= 240 " & sqlCrit & "
			GROUP BY MCNo,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartLBM.ChartAreas("ChartArea1").AxisX.Title = "MACHINE NUMBER"
        chartLBM.Series(seriesID).XValueMember = "MCNo"
        chartLBM.Series(seriesID).YValueMembers = "BMCount"
        chartLBM.DataSource = dbDTable
        chartLBM.DataBind()
        dbDSource.Dispose()

        If chartLBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartLBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartLBMPackage()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT PkgName, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair) >= 240 " & sqlCrit & "
			GROUP BY PkgName,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)
        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartLBM.ChartAreas("ChartArea1").AxisX.Title = "PACKAGE NUMBER"
        chartLBM.Series(seriesID).XValueMember = "PkgName"
        chartLBM.Series(seriesID).YValueMembers = "BMCount"
        chartLBM.DataSource = dbDTable
        chartLBM.DataBind()
        dbDSource.Dispose()

        If chartLBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartLBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartRBMMcType()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT COUNT(bmID) AS ReOccurringBM, MCType
			FROM dbo." & ddlProcID.SelectedItem.Text & "BMMaintenance AS b
			WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND b.Process='" & ddlProcID.SelectedItem.Text & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) 
				AND
			   ((SELECT COUNT(bmID) AS myCount
				 FROM dbo." & ddlProcID.SelectedItem.Text & "BMMaintenance
				 WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (b.bmID <> bmID) AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (b.BMCaseID = BMCaseID) AND (b.MCNo = MCNo) AND (b.Location = Location) AND (b.Process = Process) AND 
				 (EndOfRepair BETWEEN b.EndOfRepair AND DATEADD(DAY, 7, b.EndOfRepair))) > 1) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(b.EndOfRepair) = " & ddlYear.SelectedItem.Text & ") AND 
				 (Location = '" & ddlLocID.SelectedValue & "') " & sqlCrit & "
			GROUP BY MCType "

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartRBM.ChartAreas("ChartArea1").AxisX.Title = "MACHINE TYPE"
        chartRBM.Series(seriesID).XValueMember = "MCType"
        chartRBM.Series(seriesID).YValueMembers = "ReOccurringBM"
        chartRBM.DataSource = dbDTable
        chartRBM.DataBind()
        dbDSource.Dispose()

        If chartRBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartRBM.Annotations.Add(Annotation)
        End If

    End Sub

    Private Sub loadChartRBMBMCase()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT COUNT(bmID) AS ReOccurringBM, RequestItem
			FROM dbo.FLBMMaintenance AS b
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=b.BMUnitID)
			WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND b.Process='" & ddlProcID.SelectedItem.Text & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) 
				AND
			   ((SELECT COUNT(bmID) AS myCount
				 FROM dbo." & ddlProcID.SelectedItem.Text & "BMMaintenance
				 WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (b.bmID <> bmID) AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (b.BMCaseID = BMCaseID) AND (b.MCNo = MCNo) AND (b.Location = Location) AND (b.Process = Process) AND 
				 (EndOfRepair BETWEEN b.EndOfRepair AND DATEADD(DAY, 7, b.EndOfRepair))) > 1) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(b.EndOfRepair) = " & ddlYear.SelectedItem.Text & ") AND 
				 (Location = '" & ddlLocID.SelectedValue & "') " & sqlCrit & "
			GROUP BY RequestItem "

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartRBM.ChartAreas("ChartArea1").AxisX.Title = "BM CASE"
        chartRBM.Series(seriesID).XValueMember = "RequestItem"
        chartRBM.Series(seriesID).YValueMembers = "ReOccurringBM"
        chartRBM.DataSource = dbDTable
        chartRBM.DataBind()
        dbDSource.Dispose()

        If chartRBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartRBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartRBMMcUnit()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT COUNT(bmID) AS ReOccurringBM, c.BMMCUnit
			FROM dbo." & ddlProcID.SelectedItem.Text & "BMMaintenance AS b
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=b.BMUnitID)
			WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND b.Process='" & ddlProcID.SelectedItem.Text & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) 
				AND
			   ((SELECT COUNT(bmID) AS myCount
				 FROM dbo." & ddlProcID.SelectedItem.Text & "BMMaintenance
				 WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (b.bmID <> bmID) AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (b.BMCaseID = BMCaseID) AND (b.MCNo = MCNo) AND (b.Location = Location) AND (b.Process = Process) AND 
				 (EndOfRepair BETWEEN b.EndOfRepair AND DATEADD(DAY, 7, b.EndOfRepair))) > 1) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(b.EndOfRepair) = " & ddlYear.SelectedItem.Text & ") AND 
				 (Location = '" & ddlLocID.SelectedValue & "') " & sqlCrit & "
			GROUP BY c.BMMCUnit "

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartRBM.ChartAreas("ChartArea1").AxisX.Title = "BM UNIT"
        chartRBM.Series(seriesID).XValueMember = "BMMCUnit"
        chartRBM.Series(seriesID).YValueMembers = "ReOccurringBM"
        chartRBM.DataSource = dbDTable
        chartRBM.DataBind()
        dbDSource.Dispose()

        If chartRBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartRBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartRBMMachine()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT COUNT(bmID) AS ReOccurringBM, MCNo
			FROM dbo." & ddlProcID.SelectedItem.Text & "BMMaintenance AS b
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=b.BMUnitID)
			WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND b.Process='" & ddlProcID.SelectedItem.Text & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) 
				AND
			   ((SELECT COUNT(bmID) AS myCount
				 FROM dbo." & ddlProcID.SelectedItem.Text & "BMMaintenance
				 WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (b.bmID <> bmID) AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (b.BMCaseID = BMCaseID) AND (b.MCNo = MCNo) AND (b.Location = Location) AND (b.Process = Process) AND 
				 (EndOfRepair BETWEEN b.EndOfRepair AND DATEADD(DAY, 7, b.EndOfRepair))) > 1) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(b.EndOfRepair) = " & ddlYear.SelectedItem.Text & ") AND 
				 (Location = '" & ddlLocID.SelectedValue & "') " & sqlCrit & "
			GROUP BY MCNo "

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartRBM.ChartAreas("ChartArea1").AxisX.Title = "MACHINE NUMBER"
        chartRBM.Series(seriesID).XValueMember = "MCNo"
        chartRBM.Series(seriesID).YValueMembers = "ReOccurringBM"
        chartRBM.DataSource = dbDTable
        chartRBM.DataBind()
        dbDSource.Dispose()

        If chartRBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartRBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartRBMPackage()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT COUNT(bmID) AS ReOccurringBM, PkgName
			FROM dbo." & ddlProcID.SelectedItem.Text & "BMMaintenance AS b
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=b.BMUnitID)
			WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND b.Process='" & ddlProcID.SelectedItem.Text & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) 
				AND
			   ((SELECT COUNT(bmID) AS myCount
				 FROM dbo." & ddlProcID.SelectedItem.Text & "BMMaintenance
				 WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (b.bmID <> bmID) AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (b.BMCaseID = BMCaseID) AND (b.MCNo = MCNo) AND (b.Location = Location) AND (b.Process = Process) AND 
				 (EndOfRepair BETWEEN b.EndOfRepair AND DATEADD(DAY, 7, b.EndOfRepair))) > 1) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(b.EndOfRepair) = " & ddlYear.SelectedItem.Text & ") AND 
				 (Location = '" & ddlLocID.SelectedValue & "') " & sqlCrit & "
			GROUP BY PkgName "

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)
        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartRBM.ChartAreas("ChartArea1").AxisX.Title = "PACKAGE NUMBER"
        chartRBM.Series(seriesID).XValueMember = "PkgName"
        chartRBM.Series(seriesID).YValueMembers = "ReOccurringBM"
        chartRBM.DataSource = dbDTable
        chartRBM.DataBind()
        dbDSource.Dispose()

        If chartRBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartRBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartLBMMcType()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240 " & sqlCrit & "
			GROUP BY [MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartLBM.ChartAreas("ChartArea1").AxisX.Title = "MACHINE TYPE"
        chartLBM.Series(seriesID).XValueMember = "MCType"
        chartLBM.Series(seriesID).YValueMembers = "BMCount"
        chartLBM.DataSource = dbDTable
        chartLBM.DataBind()
        dbDSource.Dispose()

        If chartLBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartLBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartQBMMcType()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND (AcredBMContentID = 2) " & sqlCrit & "
			GROUP BY [MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartQBM.ChartAreas("ChartArea1").AxisX.Title = "MACHINE TYPE"
        chartQBM.Series(seriesID).XValueMember = "MCType"
        chartQBM.Series(seriesID).YValueMembers = "BMCount"
        chartQBM.DataSource = dbDTable
        chartQBM.DataBind()
        dbDSource.Dispose()

        If chartQBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartQBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartQBMBMCase()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [RequestItem], [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND c.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND (AcredBMContentID = 2) " & sqlCrit & "
			GROUP BY [RequestItem],[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartQBM.ChartAreas("ChartArea1").AxisX.Title = "BM CASE"
        chartQBM.Series(seriesID).XValueMember = "RequestItem"
        chartQBM.Series(seriesID).YValueMembers = "BMCount"
        chartQBM.DataSource = dbDTable
        chartQBM.DataBind()
        dbDSource.Dispose()

        If chartQBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartQBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartQBMMcUnit()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT b.BMMCUnit,[MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount     
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND (AcredBMContentID = 2) " & sqlCrit & "
			GROUP BY b.BMMCUnit,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartQBM.ChartAreas("ChartArea1").AxisX.Title = "BM UNIT"
        chartQBM.Series(seriesID).XValueMember = "BMMCUnit"
        chartQBM.Series(seriesID).YValueMembers = "BMCount"
        chartQBM.DataSource = dbDTable
        chartQBM.DataBind()
        dbDSource.Dispose()

        If chartQBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartQBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartQBMMachine()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT MCNo, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND (AcredBMContentID = 2) " & sqlCrit & "
			GROUP BY MCNo,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartQBM.ChartAreas("ChartArea1").AxisX.Title = "MACHINE NUMBER"
        chartQBM.Series(seriesID).XValueMember = "MCNo"
        chartQBM.Series(seriesID).YValueMembers = "BMCount"
        chartQBM.DataSource = dbDTable
        chartQBM.DataBind()
        dbDSource.Dispose()

        If chartQBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartQBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartQBMPackage()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT PkgName, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND (AcredBMContentID = 2) " & sqlCrit & "
			GROUP BY PkgName,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)
        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartQBM.ChartAreas("ChartArea1").AxisX.Title = "PACKAGE NUMBER"
        chartQBM.Series(seriesID).XValueMember = "PkgName"
        chartQBM.Series(seriesID).YValueMembers = "BMCount"
        chartQBM.DataSource = dbDTable
        chartQBM.DataBind()
        dbDSource.Dispose()

        If chartQBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartQBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartCPMcType()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			AND (ChangePartsInsNewReworked1 <> '' OR ChangePartsInsNewReworked2 <> '' OR ChangePartsInsNewReworked3 <> '' OR ChangePartsInsNewReworked4 <> '' OR ChangePartsInsNewReworked5 <> '' ) 
			GROUP BY [MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY totalCPQty DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartCP.ChartAreas("ChartArea1").AxisX.Title = "MACHINE TYPE"
        chartCP.Series(seriesID).XValueMember = "MCType"
        chartCP.Series(seriesID).YValueMembers = "totalCPQty"
        chartCP.DataSource = dbDTable
        chartCP.DataBind()
        dbDSource.Dispose()

        If chartCP.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartCP.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartCPBMCase()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT [RequestItem], [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND c.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			AND (ChangePartsInsNewReworked1 <> '' OR ChangePartsInsNewReworked2 <> '' OR ChangePartsInsNewReworked3 <> '' OR ChangePartsInsNewReworked4 <> '' OR ChangePartsInsNewReworked5 <> '' ) 
			GROUP BY [RequestItem],[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY totalCPQty DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartCP.ChartAreas("ChartArea1").AxisX.Title = "BM CASE"
        chartCP.Series(seriesID).XValueMember = "RequestItem"
        chartCP.Series(seriesID).YValueMembers = "totalCPQty"
        chartCP.DataSource = dbDTable
        chartCP.DataBind()
        dbDSource.Dispose()

        If chartCP.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartCP.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartCPMcUnit()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT b.BMMCUnit,[MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty      
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			AND (ChangePartsInsNewReworked1 <> '' OR ChangePartsInsNewReworked2 <> '' OR ChangePartsInsNewReworked3 <> '' OR ChangePartsInsNewReworked4 <> '' OR ChangePartsInsNewReworked5 <> '' ) 
			GROUP BY b.BMMCUnit,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY totalCPQty DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartCP.ChartAreas("ChartArea1").AxisX.Title = "BM UNIT"
        chartCP.Series(seriesID).XValueMember = "BMMCUnit"
        chartCP.Series(seriesID).YValueMembers = "totalCPQty"
        chartCP.DataSource = dbDTable
        chartCP.DataBind()
        dbDSource.Dispose()

        If chartCP.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartCP.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartCPMachine()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT MCNo, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty     
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			AND (ChangePartsInsNewReworked1 <> '' OR ChangePartsInsNewReworked2 <> '' OR ChangePartsInsNewReworked3 <> '' OR ChangePartsInsNewReworked4 <> '' OR ChangePartsInsNewReworked5 <> '' ) 
			GROUP BY MCNo,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY totalCPQty DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartCP.ChartAreas("ChartArea1").AxisX.Title = "MACHINE NUMBER"
        chartCP.Series(seriesID).XValueMember = "MCNo"
        chartCP.Series(seriesID).YValueMembers = "totalCPQty"
        chartCP.DataSource = dbDTable
        chartCP.DataBind()
        dbDSource.Dispose()

        If chartCP.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartCP.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartCPPackage()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT PkgName, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			AND (ChangePartsInsNewReworked1 <> '' OR ChangePartsInsNewReworked2 <> '' OR ChangePartsInsNewReworked3 <> '' OR ChangePartsInsNewReworked4 <> '' OR ChangePartsInsNewReworked5 <> '' ) 
			GROUP BY PkgName,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY totalCPQty DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)
        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartCP.ChartAreas("ChartArea1").AxisX.Title = "PACKAGE NUMBER"
        chartCP.Series(seriesID).XValueMember = "PkgName"
        chartCP.Series(seriesID).YValueMembers = "totalCPQty"
        chartCP.DataSource = dbDTable
        chartCP.DataBind()
        dbDSource.Dispose()

        If chartCP.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartCP.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartQTYBMMcType()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If


        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY [MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartQTYBM.ChartAreas("ChartArea1").AxisX.Title = "MACHINE TYPE"
        chartQTYBM.Series(seriesID).XValueMember = "MCType"
        chartQTYBM.Series(seriesID).YValueMembers = "BMCount"
        chartQTYBM.DataSource = dbDTable
        chartQTYBM.DataBind()
        dbDSource.Dispose()

        If chartQTYBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartQTYBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartQTYBMBMCase()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT [RequestItem], [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND c.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY [RequestItem],[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartQTYBM.ChartAreas("ChartArea1").AxisX.Title = "BM CASE"
        chartQTYBM.Series(seriesID).XValueMember = "RequestItem"
        chartQTYBM.Series(seriesID).YValueMembers = "BMCount"
        chartQTYBM.DataSource = dbDTable
        chartQTYBM.DataBind()
        dbDSource.Dispose()

        If chartQTYBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartQTYBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartQTYBMMcUnit()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT b.BMMCUnit,[MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount     
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY b.BMMCUnit,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartQTYBM.ChartAreas("ChartArea1").AxisX.Title = "BM UNIT"
        chartQTYBM.Series(seriesID).XValueMember = "BMMCUnit"
        chartQTYBM.Series(seriesID).YValueMembers = "BMCount"
        chartQTYBM.DataSource = dbDTable
        chartQTYBM.DataBind()
        dbDSource.Dispose()

        If chartQTYBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartQTYBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartQTYBMMachine()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT MCNo, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY MCNo,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartQTYBM.ChartAreas("ChartArea1").AxisX.Title = "MACHINE NUMBER"
        chartQTYBM.Series(seriesID).XValueMember = "MCNo"
        chartQTYBM.Series(seriesID).YValueMembers = "BMCount"
        chartQTYBM.DataSource = dbDTable
        chartQTYBM.DataBind()
        dbDSource.Dispose()

        If chartQTYBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartQTYBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartQTYBMPackage()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT PkgName, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY PkgName,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)
        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartQTYBM.ChartAreas("ChartArea1").AxisX.Title = "PACKAGE NUMBER"
        chartQTYBM.Series(seriesID).XValueMember = "PkgName"
        chartQTYBM.Series(seriesID).YValueMembers = "BMCount"
        chartQTYBM.DataSource = dbDTable
        chartQTYBM.DataBind()
        dbDSource.Dispose()

        If chartQTYBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartQTYBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartMTTRPPMcType()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If

        Dim sqlStr As String = "SELECT [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[FLBMMaintenance]
			where MONTH([EndOfRepair])=" & ddlCMonth.SelectedValue & " AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY [MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartMTTRPP.ChartAreas("ChartArea1").AxisX.Title = "MACHINE TYPE"
        chartMTTRPP.Series(seriesID).XValueMember = "MCType"
        chartMTTRPP.Series(seriesID).YValueMembers = "RepairTime"
        chartMTTRPP.DataSource = dbDTable
        chartMTTRPP.DataBind()
        dbDSource.Dispose()
    End Sub


    Private Sub loadChartAKAPENBMMcType()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"



        Dim sqlStr As String = "SELECT [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			where AccreditorRemarks <> '' AND BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (14) " & sqlCrit & "
			GROUP BY [MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartAKAPENBM.ChartAreas("ChartArea1").AxisX.Title = "MACHINE TYPE"
        chartAKAPENBM.Series(seriesID).XValueMember = "MCType"
        chartAKAPENBM.Series(seriesID).YValueMembers = "BMCount"
        chartAKAPENBM.DataSource = dbDTable
        chartAKAPENBM.DataBind()
        dbDSource.Dispose()

        If chartAKAPENBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartAKAPENBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartAKAPENBMCase()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND c.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT [RequestItem], [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance]
			INNER JOIN BMMCUnit AS c ON(c.BMMCUnitID=BMUnitID)
			where AccreditorRemarks <> '' AND BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND c.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (14) " & sqlCrit & "
			GROUP BY [RequestItem],[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartAKAPENBM.ChartAreas("ChartArea1").AxisX.Title = "BM CASE"
        chartAKAPENBM.Series(seriesID).XValueMember = "RequestItem"
        chartAKAPENBM.Series(seriesID).YValueMembers = "BMCount"
        chartAKAPENBM.DataSource = dbDTable
        chartAKAPENBM.DataBind()
        dbDSource.Dispose()

        If chartAKAPENBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartAKAPENBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartAKAPENBMMcUnit()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT b.BMMCUnit,[MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount     
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where a.AccreditorRemarks <> '' AND BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (14) " & sqlCrit & "
			GROUP BY b.BMMCUnit,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartAKAPENBM.ChartAreas("ChartArea1").AxisX.Title = "BM UNIT"
        chartAKAPENBM.Series(seriesID).XValueMember = "BMMCUnit"
        chartAKAPENBM.Series(seriesID).YValueMembers = "BMCount"
        chartAKAPENBM.DataSource = dbDTable
        chartAKAPENBM.DataBind()
        dbDSource.Dispose()

        If chartAKAPENBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartAKAPENBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartAKAPENBMMachine()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim sqlStr As String = "SELECT MCNo, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where a.AccreditorRemarks <> '' AND BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (14) " & sqlCrit & "
			GROUP BY MCNo,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)

        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartAKAPENBM.ChartAreas("ChartArea1").AxisX.Title = "MACHINE NUMBER"
        chartAKAPENBM.Series(seriesID).XValueMember = "MCNo"
        chartAKAPENBM.Series(seriesID).YValueMembers = "BMCount"
        chartAKAPENBM.DataSource = dbDTable
        chartAKAPENBM.DataBind()
        dbDSource.Dispose()

        If chartAKAPENBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartAKAPENBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartAKAPENBMPackage()
        Dim dbDSource As SqlDataSource
        Dim dbDTable As New DataTable
        Dim dbDView As New DataView

        Dim sqlCrit As String = ""
        If ddlMCTypeID.SelectedValue <> "0" Then
            sqlCrit += " AND MCType='" & ddlMCTypeID.SelectedItem.Text & "' "
        End If
        If ddlBMCase.SelectedValue <> "0" Then
            sqlCrit += " AND RequestItem='" & ddlBMCase.SelectedItem.Text & "' "
        End If
        If ddlMcUnit.SelectedValue <> "0" Then
            sqlCrit += " AND b.BMMCUnit='" & ddlMcUnit.SelectedItem.Text & "' "
        End If
        If ddlMCNo.SelectedValue <> "0" Then
            sqlCrit += " AND MCNo='" & ddlMCNo.SelectedItem.Text & "' "
        End If
        If ddlPackage.SelectedValue <> "0" Then
            sqlCrit += " AND PkgName='" & ddlPackage.SelectedItem.Text & "' "
        End If

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim sqlStr As String = "SELECT PkgName, [MCType], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & ddlProcID.SelectedItem.Text & "BMMaintenance] AS a
				INNER JOIN BMMCUnit AS b ON(b.BMMCUnitID=a.BMUnitID)
			where a.AccreditorRemarks <> '' AND BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND a.Process='" & ddlProcID.SelectedItem.Text & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (14) " & sqlCrit & "
			GROUP BY PkgName,[MCType],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

        dbDSource = New SqlDataSource(Me.connStr, sqlStr)
        dbDView = CType(dbDSource.[Select](DataSourceSelectArguments.Empty), DataView)
        dbDTable = dbDView.ToTable

        Dim seriesID As Integer = Me.getSeriesID()
        chartAKAPENBM.ChartAreas("ChartArea1").AxisX.Title = "PACKAGE NUMBER"
        chartAKAPENBM.Series(seriesID).XValueMember = "PkgName"
        chartAKAPENBM.Series(seriesID).YValueMembers = "BMCount"
        chartAKAPENBM.DataSource = dbDTable
        chartAKAPENBM.DataBind()
        dbDSource.Dispose()

        If chartAKAPENBM.Series(seriesID).Points.Count = 0 Then
            Dim Annotation As TextAnnotation = New TextAnnotation()
            Annotation.X = 15
            Annotation.Y = 30
            Annotation.Text = "No Data"
            Annotation.Font = New Font(New FontFamily("Verdana"), 40.0F, FontStyle.Bold)
            Annotation.ForeColor = Color.Gray
            chartAKAPENBM.Annotations.Add(Annotation)
        End If
    End Sub

    Private Sub loadChartAllProcMTTR()

        Dim sqlCrit As String = ""
        Dim sqlStr As String = ""
        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"


        Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
        Dim arrCSeries() As String = {"Series1", "Series2", "Series3", "Series4", "Series5", "Series6", "Series8", "Series9", "Series10"}

        Dim iCtr As Integer = 0
        For Each Proc As String In arrProc
            sqlStr = "SELECT [Process], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS RepairTime    
				FROM [eMaintenanceSystemDB].[dbo].[" & Proc & "BMMaintenance]
				where BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Location='" & ddlLocID.SelectedValue & "' AND Process='" & Proc & "' AND bmstatusid in (4, 8, 11, 12, 13, 14)  AND " & sqlCrit & "
				GROUP BY [Process], MONTH([EndOfRepair]),YEAR([EndOfRepair])
				ORDER BY RepairTime DESC"

            oConn = New SqlConnection(connStr)
            oConn.Open()
            Dim DC As New SqlCommand(sqlStr, oConn)
            Dim DR As SqlDataReader = DC.ExecuteReader
            Dim myRepairTime As String = 0

            If DR.HasRows Then
                Do While DR.Read
                    chartAllProc.Series(0).Points.AddXY(Proc, isNullChangeToZero(DR("RepairTime")))
                Loop
                oConn.Close()
            Else
                chartAllProc.Series(0).Points.AddXY(Proc, 0)

            End If

            chartAllProc.Series(0).Points(iCtr).Color = getSeriesColorValue(iCtr + 1)
            iCtr += 1
        Next

        Me.chartAllProc.Titles("titleALL").Text = ddlLocID.SelectedItem.Text & " MONTHLY MTTR TIME TRANSITION"



    End Sub

    Private Sub loadChartAllProcWT()

        Dim sqlCrit As String = ""
        Dim sqlStr As String = ""

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
        Dim arrCSeries() As String = {"Series1", "Series2", "Series3", "Series4", "Series5", "Series6", "Series8", "Series9", "Series10"}

        Dim iCtr As Integer = 0
        For Each Proc As String In arrProc
            sqlStr = "SELECT [PROCESS], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(DATEDIFF(minute, GLConfirmOPReqDate, StartOfRepair)) / COUNT(bmID) AS RepairTime    
			FROM [eMaintenanceSystemDB].[dbo].[" & Proc & "BMMaintenance]
			where  BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & Proc & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY [PROCESS],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY RepairTime DESC"

            oConn = New SqlConnection(connStr)
            oConn.Open()
            Dim DC As New SqlCommand(sqlStr, oConn)
            Dim DR As SqlDataReader = DC.ExecuteReader
            Dim myRepairTime As String = 0

            If DR.HasRows Then
                Do While DR.Read
                    chartAllProc.Series(0).Points.AddXY(Proc, isNullChangeToZero(DR("RepairTime")))
                Loop
                oConn.Close()
            Else
                chartAllProc.Series(0).Points.AddXY(Proc, 0)

            End If

            chartAllProc.Series(0).Points(iCtr).Color = getSeriesColorValue(iCtr + 1)
            iCtr += 1
        Next

        Me.chartAllProc.Titles("titleALL").Text = ddlLocID.SelectedItem.Text & " MONTHLY WAITING TIME TRANSITION"

    End Sub

    Private Sub loadChartAllProcLBM()

        Dim sqlCrit As String = ""
        Dim sqlStr As String = ""
        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
        Dim arrCSeries() As String = {"Series1", "Series2", "Series3", "Series4", "Series5", "Series6", "Series8", "Series9", "Series10"}

        Dim iCtr As Integer = 0
        For Each Proc As String In arrProc
            sqlStr = "SELECT [Process], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & Proc & "BMMaintenance]
			WHERE  BMCategoryID=" & ddlPMCategory.SelectedValue & "  AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & Proc & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND DATEDIFF(minute, StartOfRepair, EndOfRepair) >= 240 " & sqlCrit & "
			GROUP BY [Process],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

            oConn = New SqlConnection(connStr)
            oConn.Open()
            Dim DC As New SqlCommand(sqlStr, oConn)
            Dim DR As SqlDataReader = DC.ExecuteReader
            Dim myRepairTime As String = 0

            If DR.HasRows Then
                Do While DR.Read
                    chartAllProc.Series(0).Points.AddXY(Proc, isNullChangeToZero(DR("BMCount")))
                Loop
                oConn.Close()
            Else
                chartAllProc.Series(0).Points.AddXY(Proc, 0)

            End If

            chartAllProc.Series(0).Points(iCtr).Color = getSeriesColorValue(iCtr + 1)
            iCtr += 1
        Next

        Me.chartAllProc.Titles("titleALL").Text = ddlLocID.SelectedItem.Text & " MONTHLY LONG TIME BM TRANSITION"

    End Sub

    Private Sub loadChartAllProcRBM()

        Dim sqlCrit As String = ""
        Dim sqlStr As String = ""

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
        Dim arrCSeries() As String = {"Series1", "Series2", "Series3", "Series4", "Series5", "Series6", "Series8", "Series9", "Series10"}

        Dim iCtr As Integer = 0
        For Each Proc As String In arrProc
            sqlStr = "SELECT COUNT(bmID) AS BMCount, [Process]
			FROM dbo." & Proc & "BMMaintenance AS b
			WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND b.Process='" & Proc & "' AND Location='" & ddlLocID.SelectedValue & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) 
				AND
			   ((SELECT COUNT(bmID) AS myCount
				 FROM dbo." & Proc & "BMMaintenance
				 WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (b.bmID <> bmID) AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND (b.BMCaseID = BMCaseID) AND (b.MCNo = MCNo) AND (b.Location = Location) AND (b.Process = Process) AND 
				 (EndOfRepair BETWEEN b.EndOfRepair AND DATEADD(DAY, 7, b.EndOfRepair))) > 1) AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND (YEAR(b.EndOfRepair) = " & ddlYear.SelectedItem.Text & ") AND 
				 (Location = '" & ddlLocID.SelectedValue & "') " & sqlCrit & "
			GROUP BY [Process] "

            oConn = New SqlConnection(connStr)
            oConn.Open()
            Dim DC As New SqlCommand(sqlStr, oConn)
            Dim DR As SqlDataReader = DC.ExecuteReader
            Dim myRepairTime As String = 0

            If DR.HasRows Then
                Do While DR.Read
                    chartAllProc.Series(0).Points.AddXY(Proc, isNullChangeToZero(DR("BMCount")))
                Loop
                oConn.Close()
            Else
                chartAllProc.Series(0).Points.AddXY(Proc, 0)

            End If

            chartAllProc.Series(0).Points(iCtr).Color = getSeriesColorValue(iCtr + 1)
            iCtr += 1
        Next

        Me.chartAllProc.Titles("titleALL").Text = ddlLocID.SelectedItem.Text & " MONTHLY RE-OCCURRING BM TRANSITION"

    End Sub

    Private Sub loadChartAllProcQBM()

        Dim sqlCrit As String = ""
        Dim sqlStr As String = ""

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
        Dim arrCSeries() As String = {"Series1", "Series2", "Series3", "Series4", "Series5", "Series6", "Series8", "Series9", "Series10"}

        Dim iCtr As Integer = 0
        For Each Proc As String In arrProc
            sqlStr = "SELECT [Process], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & Proc & "BMMaintenance]
			WHERE BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & Proc & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) AND (AcredBMContentID = 2) " & sqlCrit & "
			GROUP BY [Process],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

            oConn = New SqlConnection(connStr)
            oConn.Open()
            Dim DC As New SqlCommand(sqlStr, oConn)
            Dim DR As SqlDataReader = DC.ExecuteReader
            Dim myRepairTime As String = 0

            If DR.HasRows Then
                Do While DR.Read
                    chartAllProc.Series(0).Points.AddXY(Proc, isNullChangeToZero(DR("BMCount")))
                Loop
                oConn.Close()
            Else
                chartAllProc.Series(0).Points.AddXY(Proc, 0)

            End If

            chartAllProc.Series(0).Points(iCtr).Color = getSeriesColorValue(iCtr + 1)
            iCtr += 1
        Next

        Me.chartAllProc.Titles("titleALL").Text = ddlLocID.SelectedItem.Text & " MONTHLY QUALITY BM TRANSITION"

    End Sub

    Private Sub loadChartAllProcCPBM()

        Dim sqlCrit As String = ""
        Dim sqlStr As String = ""

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
        Dim arrCSeries() As String = {"Series1", "Series2", "Series3", "Series4", "Series5", "Series6", "Series8", "Series9", "Series10"}

        Dim iCtr As Integer = 0
        For Each Proc As String In arrProc
            sqlStr = "SELECT [Process], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, SUM(CAST(ChangePartsQty1 AS int) + CAST(ChangePartsQty2 AS int) + CAST(ChangePartsQty3 AS int) + CAST(ChangePartsQty4 AS int) + CAST(ChangePartsQty5 AS int)) AS totalCPQty    
			FROM [eMaintenanceSystemDB].[dbo].[" & Proc & "BMMaintenance]
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & Proc & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			AND (ChangePartsInsNewReworked1 <> '' OR ChangePartsInsNewReworked2 <> '' OR ChangePartsInsNewReworked3 <> '' OR ChangePartsInsNewReworked4 <> '' OR ChangePartsInsNewReworked5 <> '' ) 
			GROUP BY [Process],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY totalCPQty DESC"

            oConn = New SqlConnection(connStr)
            oConn.Open()
            Dim DC As New SqlCommand(sqlStr, oConn)
            Dim DR As SqlDataReader = DC.ExecuteReader
            Dim myRepairTime As String = 0

            If DR.HasRows Then
                Do While DR.Read
                    chartAllProc.Series(0).Points.AddXY(Proc, isNullChangeToZero(DR("totalCPQty")))
                Loop
                oConn.Close()
            Else
                chartAllProc.Series(0).Points.AddXY(Proc, 0)

            End If

            chartAllProc.Series(0).Points(iCtr).Color = getSeriesColorValue(iCtr + 1)
            iCtr += 1
        Next

        Me.chartAllProc.Titles("titleALL").Text = ddlLocID.SelectedItem.Text & " MONTHLY CHANGE PARTS BM TRANSITION"

    End Sub

    Private Sub loadChartAllProcQTYBM()

        Dim sqlCrit As String = ""
        Dim sqlStr As String = ""

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
        Dim arrCSeries() As String = {"Series1", "Series2", "Series3", "Series4", "Series5", "Series6", "Series8", "Series9", "Series10"}

        Dim iCtr As Integer = 0
        For Each Proc As String In arrProc
            sqlStr = "SELECT [Process], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & Proc & "BMMaintenance]
			where BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & Proc & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (4, 8, 11, 12, 13, 14) " & sqlCrit & "
			GROUP BY [Process],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

            oConn = New SqlConnection(connStr)
            oConn.Open()
            Dim DC As New SqlCommand(sqlStr, oConn)
            Dim DR As SqlDataReader = DC.ExecuteReader
            Dim myRepairTime As String = 0

            If DR.HasRows Then
                Do While DR.Read
                    chartAllProc.Series(0).Points.AddXY(Proc, isNullChangeToZero(DR("BMCount")))
                Loop
                oConn.Close()
            Else
                chartAllProc.Series(0).Points.AddXY(Proc, 0)

            End If

            chartAllProc.Series(0).Points(iCtr).Color = getSeriesColorValue(iCtr + 1)
            iCtr += 1
        Next

        Me.chartAllProc.Titles("titleALL").Text = ddlLocID.SelectedItem.Text & " MONTHLY QUANTITY BM TRANSITION"

    End Sub

    Private Sub loadChartAllProcAKAPENBM()

        Dim sqlCrit As String = ""
        Dim sqlStr As String = ""

        If ddlPMEE.SelectedValue = "EE" Then
            sqlCrit += " AND (Turnover = 'PE' OR Turnover = 'CC' OR Turnover = 'VIS') "
        Else
            sqlCrit += " AND (Turnover is null OR Turnover = 'PM') "
        End If

        Dim selectedMonth As String = ddlCMonth.SelectedValue.ToString()

        Dim startDate As String = DateTime.Now.Year.ToString() & "-" & selectedMonth & "-01" & " 06:00:00 AM"
        Dim endDate As String = Convert.ToDateTime(selectedMonth & "-" & DateTime.DaysInMonth(DateTime.Now.Year, Convert.ToInt16(selectedMonth)) & "-" & Date.Now.Year).AddDays(1).ToString("yyyy-MM-dd") & " 05:59:00 AM"

        Dim arrProc() As String = {"EDS", "DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP"}
        Dim arrCSeries() As String = {"Series1", "Series2", "Series3", "Series4", "Series5", "Series6", "Series8", "Series9", "Series10"}

        Dim iCtr As Integer = 0
        For Each Proc As String In arrProc
            sqlStr = "SELECT [Process], MONTH([EndOfRepair]) AS myMonth, YEAR([EndOfRepair]) AS myYear, COUNT(bmID) AS BMCount    
			FROM [eMaintenanceSystemDB].[dbo].[" & Proc & "BMMaintenance]
			where AccreditorRemarks <> '' AND BMCategoryID=" & ddlPMCategory.SelectedValue & " AND (EndOfRepair BETWEEN '" & startDate & "' AND '" & endDate & "') AND YEAR([EndOfRepair])=" & ddlYear.SelectedValue & " AND Process='" & Proc & "' AND Location='" & ddlLocID.SelectedValue & "' AND bmstatusid in (14) " & sqlCrit & "
			GROUP BY [Process],MONTH([EndOfRepair]),YEAR([EndOfRepair])
			ORDER BY BMCount DESC"

            oConn = New SqlConnection(connStr)
            oConn.Open()
            Dim DC As New SqlCommand(sqlStr, oConn)
            Dim DR As SqlDataReader = DC.ExecuteReader
            Dim myRepairTime As String = 0

            If DR.HasRows Then
                Do While DR.Read
                    chartAllProc.Series(0).Points.AddXY(Proc, isNullChangeToZero(DR("BMCount")))
                Loop
                oConn.Close()
            Else
                chartAllProc.Series(0).Points.AddXY(Proc, 0)

            End If

            chartAllProc.Series(0).Points(iCtr).Color = getSeriesColorValue(iCtr + 1)
            iCtr += 1
        Next

        Me.chartAllProc.Titles("titleALL").Text = ddlLocID.SelectedItem.Text & " MONTHLY AKAPEN BM TRANSITION"

    End Sub

    Private Sub loadChartAllProcMTTRWeekly()

        Dim sqlCrit As String = ""
        Dim sqlStr As String = ""

        Dim wwMin As Integer = 16
        Dim wwMax As Integer = 52
        If ddlWWFrom.SelectedValue = 1 And ddlWWTo.SelectedValue = 1 Then
            wwMin = 16
            wwMax = 52
        Else
            wwMin = ddlWWFrom.SelectedValue
            wwMax = ddlWWTo.SelectedValue
        End If

        Dim arrProc() As String = {"DC", "DB", "WB", "MP", "PL", "FL", "FT", "TP", "EDS"}
        Dim arrCSeries() As String = {"Series1", "Series2", "Series3", "Series4", "Series5", "Series6", "Series8", "Series9", "Series10"}

        Dim iCtr As Integer = 0
        For Each Proc As String In arrProc
            sqlStr = "SELECT COUNT(bmID) AS totalBMCount, Process, Location, { fn WEEK(EndOfRepair) } AS WWNo, SUM(DATEDIFF(minute, StartOfRepair, EndOfRepair)) / COUNT(bmID) AS RepairTime
				FROM dbo." & Proc & "BMMaintenance AS a
				WHERE a.Process='" & Proc & "' AND Year(a.EndOfRepair)='" & ddlYear.SelectedItem.Text & "' " & sqlCrit & " AND Location='" & ddlLocID.SelectedValue & "' AND (BMStatusID IN (4, 8, 11, 12, 13, 14)) AND ({ fn WEEK(EndOfRepair) } BETWEEN " & wwMin & " AND " & wwMax & ") 
				GROUP BY { fn WEEK(EndOfRepair) }, Process, Location"

            oConn = New SqlConnection(connStr)
            oConn.Open()
            Dim DC As New SqlCommand(sqlStr, oConn)
            Dim DR As SqlDataReader = DC.ExecuteReader
            Dim myRepairTime As String = 0

            If DR.HasRows Then
                Do While DR.Read
                    chartAllProc.Series(0).Points.AddXY(Proc, isNullChangeToZero(DR("RepairTime")))
                Loop
                oConn.Close()
            Else
                chartAllProc.Series(0).Points.AddXY(Proc, 0)

            End If

            chartAllProc.Series(0).Points(iCtr).Color = getSeriesColorValue(iCtr + 1)
            iCtr += 1
        Next

        Me.chartAllProc.Titles("titleALL").Text = ddlLocID.SelectedItem.Text & " WEEKLY MTTR TIME TRANSITION"

    End Sub

    Private Function getSeriesID() As Integer
        Select Case ddlLocID.SelectedValue
            Case "LSI1", "LSI1-2F"
                Return 4
            Case "LSI2-1F"
                Return 3
            Case "LSI2-2F"
                Return 2
            Case "LSI2-3F"
                Return 1
            Case "LSI3", "LSI3-2F"
                Return 0
        End Select
        Return 0
    End Function

    Private Sub enabledFilters(McType As Boolean, BMCase As Boolean, McUnit As Boolean, McNo As Boolean, Package As Boolean)
        cbMcType.Enabled = McType
        ddlMCTypeID.Enabled = McType
        cbBMCase.Enabled = BMCase
        ddlBMCase.Enabled = BMCase
        cbMcUnit.Enabled = McUnit
        ddlMcUnit.Enabled = McUnit
        cbMcNo.Enabled = McNo
        ddlMCNo.Enabled = McNo
        cbPackage.Enabled = Package
        ddlPackage.Enabled = Package

    End Sub

    Protected Sub cbBMCase_CheckedChanged(sender As Object, e As EventArgs)
        If cbBMCase.Checked = True Then
            enabledFilters(False, True, False, False, False)
            ddlCMonth.Enabled = True
        Else
            enabledFilters(True, True, True, True, True)
            ddlCMonth.Enabled = False
        End If
    End Sub

    Protected Sub cbMcType_CheckedChanged(sender As Object, e As EventArgs)
        If cbMcType.Checked = True Then
            enabledFilters(True, False, False, False, False)
            ddlCMonth.Enabled = True
        Else
            enabledFilters(True, True, True, True, True)
            ddlCMonth.Enabled = False
        End If
    End Sub

    Protected Sub cbMcUnit_CheckedChanged(sender As Object, e As EventArgs)
        If cbMcUnit.Checked = True Then
            enabledFilters(False, False, True, False, False)
            ddlCMonth.Enabled = True
        Else
            enabledFilters(True, True, True, True, True)
            ddlCMonth.Enabled = False
        End If
    End Sub

    Protected Sub cbMcNo_CheckedChanged(sender As Object, e As EventArgs)
        If cbMcNo.Checked = True Then
            enabledFilters(False, False, False, True, False)
            ddlCMonth.Enabled = True
        Else
            enabledFilters(True, True, True, True, True)
            ddlCMonth.Enabled = False
        End If
    End Sub

    Protected Sub cbPackage_CheckedChanged(sender As Object, e As EventArgs)
        If cbPackage.Checked = True Then
            enabledFilters(False, False, False, False, True)
            ddlCMonth.Enabled = True
        Else
            enabledFilters(True, True, True, True, True)
            ddlCMonth.Enabled = False
        End If
    End Sub

    Protected Sub ddlReportType_SelectedIndexChanged(sender As Object, e As EventArgs)
        If ddlProcID.SelectedValue = "0" Then
            If ddlReportType.SelectedValue = "0" Then
                If ddlLocID.SelectedValue = "0" Or ddlLocID.SelectedValue <> "0" Then
                    Me.disabledSearchFilters()
                End If
            ElseIf ddlReportType.SelectedItem.Text = "BM PER MACHINE" Then
                Me.disabledSearchFilters()
                Me.ddlDuration.Enabled = True
                Me.ddlCMonth.Enabled = False
                Me.cbIsINSPNPMRelated.Enabled = False
            ElseIf ddlReportType.SelectedItem.Text = "QUANTITY BM" Then
                Me.cbIsINSPNPMRelated.Enabled = True
                Me.ddlCMonth.Enabled = True
            Else
                If ddlLocID.SelectedValue = "0" Then
                    Me.disabledSearchFilters()
                    ddlDuration.Enabled = True
                Else
                    Me.cbIsINSPNPMRelated.Enabled = False
                    Me.ddlCMonth.Enabled = True
                End If
            End If
        Else
            If ddlReportType.SelectedValue = "0" Then
                If ddlLocID.SelectedValue = "0" Then
                    Me.disabledSearchFilters()
                    ddlDuration.Enabled = True
                End If
            ElseIf ddlReportType.SelectedItem.Text = "MTTR PER PERSON" Then
                Me.disabledSearchFilters()
                Me.ddlDuration.Enabled = False
                Me.ddlCMonth.Enabled = True
            ElseIf ddlReportType.SelectedItem.Text = "BM PER MACHINE" Then
                Me.disabledSearchFilters()
                Me.ddlDuration.Enabled = False
                Me.ddlCMonth.Enabled = True
            ElseIf ddlReportType.SelectedItem.Text = "QUANTITY BM" Then
                Me.cbIsINSPNPMRelated.Enabled = True
                Me.ddlCMonth.Enabled = True
            Else
                If ddlLocID.SelectedValue = "0" Then
                    Me.disabledSearchFilters()
                    ddlDuration.Enabled = True
                    'sky
                Else
                    Me.ddlDuration.Enabled = True
                    ddlCMonth.Enabled = False
                    If cbMcType.Checked = True Or cbBMCase.Checked = True Or cbMcUnit.Checked = True Or cbMcNo.Checked = True Or cbPackage.Checked = True Then
                        ddlCMonth.Enabled = True

                        If cbMcType.Checked = True Then
                            cbMcType.Enabled = True
                            ddlMCTypeID.Enabled = True
                        Else
                            cbMcType.Enabled = False
                            ddlMCTypeID.Enabled = False
                        End If

                        If cbBMCase.Checked = True Then
                            cbBMCase.Enabled = True
                            ddlBMCase.Enabled = True
                        Else
                            cbBMCase.Enabled = False
                            ddlBMCase.Enabled = False
                        End If

                        If cbMcNo.Checked = True Then
                            cbMcNo.Enabled = True
                            ddlMCNo.Enabled = True
                        Else
                            cbMcNo.Enabled = False
                            ddlMCNo.Enabled = False
                        End If

                        If cbPackage.Checked = True Then
                            cbPackage.Enabled = True
                            ddlPackage.Enabled = True
                        Else
                            cbPackage.Enabled = False
                            ddlPackage.Enabled = False
                        End If
                    Else
                        Me.getMCType()
                        cbMcType.Enabled = True
                        ddlMCTypeID.Enabled = True
                        Me.getBMCase()
                        cbBMCase.Enabled = True
                        ddlBMCase.Enabled = True
                        Me.getMcUnit()
                        cbMcUnit.Enabled = True
                        ddlMcUnit.Enabled = True
                        Me.getMacList()
                        cbMcNo.Enabled = True
                        ddlMCNo.Enabled = True
                        Me.getPackage()
                        cbPackage.Enabled = True
                        ddlPackage.Enabled = True
                    End If



                End If
            End If
            If ddlDuration.SelectedItem.Text = "MONTHLY" Then
                Me.ddlCMonth.Enabled = True
            End If

        End If
    End Sub

    Private Sub LoadReOccurringConfigDays()

    End Sub

    Private Sub disabledSearchFilters()
        ddlDuration.SelectedValue = "MONTHLY"
        ddlCMonth.SelectedValue = DateTime.Now().Month
        cbMcType.Checked = False
        If ddlMCTypeID.Items.Count > 0 Then ddlMCTypeID.SelectedValue = 0
        cbBMCase.Checked = False
        If ddlBMCase.Items.Count > 0 Then ddlBMCase.SelectedValue = 0
        cbMcUnit.Checked = False
        If ddlMcUnit.Items.Count > 0 Then ddlMcUnit.SelectedValue = 0
        cbMcNo.Checked = False
        If ddlMCNo.Items.Count > 0 Then ddlMCNo.SelectedValue = 0
        cbMcUnit.Checked = False
        If ddlMcUnit.Items.Count > 0 Then ddlMcUnit.SelectedValue = 0

        ddlDuration.Enabled = False
        ddlCMonth.Enabled = False
        cbMcType.Enabled = False
        ddlMCTypeID.Enabled = False
        cbBMCase.Enabled = False
        ddlBMCase.Enabled = False
        cbMcUnit.Enabled = False
        ddlMcUnit.Enabled = False
        cbMcType.Enabled = False
        ddlMCTypeID.Enabled = False
        cbBMCase.Enabled = False
        ddlBMCase.Enabled = False
        cbMcUnit.Enabled = False
        ddlMcUnit.Enabled = False
        cbMcNo.Enabled = False
        ddlMCNo.Enabled = False
        cbPackage.Enabled = False
        ddlPackage.Enabled = False
        cbIsINSPNPMRelated.Enabled = False
    End Sub

    Private Sub ddlCMonth_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlCMonth.SelectedIndexChanged

    End Sub

    Protected Sub btnDownload_Click(sender As Object, e As EventArgs) Handles btnDownload.Click
        'Make a code procedure that will save the image chart to excel 7/29/2021

        Dim charttype As String = String.Empty
        Dim strFolder As String = Server.MapPath("~/Upload/GraphReport/TE/")

        Select Case ddlReportType.SelectedValue
            Case "PER BM POINT"
                charttype = "chartPerBMPoint"
            Case "LONG BM (10H over) CONDITION"
                charttype = "chartLongBM"
            Case "OCC/ MACHINE CONDITION"
                charttype = "chartOCCMC"
            Case "STOPTIME CONDITION"
                charttype = "chartSTOPTIMECON"
            Case "BM CONDITION"
                charttype = "chartBMCon"
        End Select

        If String.IsNullOrEmpty(charttype) Then
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "DownloadReportValidation", "alert('Please select a supported report type.');", True)
            Return
        End If

        Dim Filename As String = ddlProc.SelectedItem.ToString() + ddlLocID.SelectedItem.ToString() + "_" + charttype + ddlCMonth.SelectedItem.ToString() + ddlYear.SelectedValue.ToString()
        Dim pathchart As String = imgReportPath(ddlProc.SelectedItem.ToString(), ddlLocID.SelectedItem.ToString(), charttype, ddlCMonth.SelectedItem.ToString(), ddlYear.SelectedValue.ToString())

        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")
        Dim targetTemplate As String = "GraphTemplate.xlsx"

        Dim wb As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/" & targetTemplate))
        Dim ws As ExcelWorksheet = wb.Worksheets.ActiveWorksheet
        Dim ws_WorDetails As ExcelWorksheet = wb.Worksheets.Item(0)
        Dim ws_Action As ExcelWorksheet = wb.Worksheets.Item(0)

        ws.Cells("A1").Value = ddlReportType.SelectedValue.ToString()
        ws.Pictures.Add(pathchart, "B6", 9.17, 3.06, LengthUnit.Inch)

        ws.PrintOptions.BottomMargin = (0)
        ws.PrintOptions.LeftMargin = (0)
        ws.PrintOptions.TopMargin = (0)
        ws.PrintOptions.RightMargin = (0)
        ws.PrintOptions.FitToPage = False
        ws.PrintOptions.PaperType = PaperType.A4
        ws.PrintOptions.HorizontalCentered = True
        ws.PrintOptions.VerticalCentered = True
        ws.PrintOptions.Portrait = True

        wb.Save(Response, Filename + ".xlsx")


    End Sub
End Class