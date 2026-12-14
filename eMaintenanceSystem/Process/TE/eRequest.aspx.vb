
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE
    Inherits System.Web.UI.Page

    'Sir Migz updated Source Code 2/8/2021 Based Copy

    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString
    Dim oConn As SqlConnection
    Dim oCmd As SqlCommand
    Dim inRole As String = String.Empty
    Dim inProc As String = String.Empty
    Dim AlertMsg As String = String.Empty
    Dim inProcID As String = String.Empty
    Dim inLoc As String = String.Empty
    Dim TEAccept As String = String.Empty
    Protected inAccountNo As String = String.Empty
    Dim _recID As Integer = 0
    Dim _skillLevel As String = String.Empty


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Page.MaintainScrollPositionOnPostBack = True
        If Me.Page.User.Identity.IsAuthenticated = False Then Response.Redirect("~/Account/Login.aspx")

        If Me.Page.User.Identity.IsAuthenticated Then
            Dim _ID As FormsIdentity = User.Identity
            Dim _Ticket As FormsAuthenticationTicket = _ID.Ticket
            Dim joUserData As JObject = JObject.Parse(_Ticket.UserData)

            Me.inRole = joUserData("Position")
            Me.inLoc = joUserData("Location")
            Me.inProc = joUserData("Process")
            Me.inAccountNo = joUserData("AccountNo")
            Me._recID = Session("_recID")

            Me._skillLevel = Session("_skillLevel")

            userData_Position.Text = Me.inRole
            userData_Process.Text = Me.inProc
            userData_Location.Text = Me.inLoc

            hfLocation.Value = Me.inLoc

            Dim mp As MasterPage = Page.Master
            Dim f As Object = mp.FindControl("frm").FindControl("lv1").Controls(0)
            If (HttpContext.Current.Request.Url.AbsolutePath.Contains("TE")) Then
                CType(f.FindControl("imgBtnSwitch"), ImageButton).ImageUrl = "~/Assets/Images/TE.png"
            Else
                CType(f.FindControl("imgBtnSwitch"), ImageButton).ImageUrl = "~/Assets/Images/PM.png"
            End If

        End If

        Me.initButtons()

        If userData_Position.Text = "EE" Or userData_Position.Text = "PE" Or userData_Position.Text = "PM" Or userData_Position.Text = "TEI" Or userData_Position.Text = "PEI" Or userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Or userData_Position.Text = "TE" Or userData_Position.Text = "GL" Or userData_Position.Text = "TES" Or userData_Position.Text = "TED" Then
            Me.getMcList(Me.inProc, Me.inLoc, True)
        Else
            Me.getMcList(Me.inProc, Me.inLoc, False)
        End If

        'If userData_Position.Text = "EE" Or userData_Position.Text = "PE" Or userData_Position.Text = "PM" Or userData_Position.Text = "TEI" Or userData_Position.Text = "PEI" Or userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Or userData_Position.Text = "TE" Or userData_Position.Text = "GL" Then
        '    Me.getTEList(Me.inProc, Me.inLoc, True)
        'Else
        '    Me.getTEList(Me.inProc, Me.inLoc, False)
        'End If

        If Not Me.IsPostBack Then
            Dim MachineType As String = ""
            If Me._recID > 0 Then
                MachineType = Me.getMacType(Me._recID)
                If Me.inRole = "PE" Or Me.inRole = "CC" Or Me.inRole = "VIS" Then
                    setBMRecProcLoc(Me._recID.ToString)
                End If
            End If

            'load all combo box data from db

            Me.getPMCategory()
            Me.getPMWhy()
            Me.getAccreditorPMCategory()
            Me.getPMCategory_SummaryTab()
            'Me.getSubProcess()
            Me.getRequestItem(Me.inProc, MachineType)
            Me.getAccRequestItem(Me.inProc, tbxTesterType.Text)
            Me.getBMContent_SummaryTab(Me.inProc)
            Me.getBMContent_Accreditors(Me.inProc)

            Me.getBMCUnit_OP(Me.inProc, MachineType)
            Me.getBMCUnit_Accreditors(Me.inProc, MachineType)
            Me.getBMCUnitSpecific_SummaryTab(Me.inProc)
            Me.getBMCUnit_SummaryTab(Me.inProc, MachineType)

            'Me.getBMCPoint_Accreditors(Me.inProc, MachineType)
            Me.getBMWorkContent_SummaryTab(Me.inProc)
            Me.getBMWorkContent_Accreditors(Me.inProc)
            Me.getBMCause_SummaryTab(Me.inProc)
            Me.getBMCause_Accreditors(Me.inProc)
            Me.getBMCauseSpecific_Accreditors(Me.inProc)
            Me.getPrevMeasure_SummaryTab(Me.inProc)
            Me.getPrevMeasure_Accreditors(Me.inProc)
            'Me.get4M_Accreditors()
            'Me.getBMCPoint_SummaryTab(Me.inProc, MachineType)
            Me.getBMCase_SummaryTab(Me.inProc, MachineType)
            Me.LoadOCAP()
            If Me._recID > 0 Then
                'This would be the part that it would load all of the data request to
                'the page 6-18-2020
                Me.getFormData(Me._recID)
                'Session.Remove("_recID")
            Else
                txtReqProc.Text = userData_Process.Text

            End If
            Me.DataHandlerField()
            Me.getRequestItem(Me.inProc, tbxTesterType.Text)
            Me.getAccRequestItem(Me.inProc, tbxTesterType.Text)
            'Me.getBMCPoint_SummaryTab(Me.inProc, tbxTesterType.Text)

            'Me.getPMCategory_SummaryTab()

            'Activate panels on Evidence Image rev 10/21/2020
            Me.setPanelAccess(Me.inRole)
        Else
            Me.getBMCUnit_OP(Me.inProc, tbxTesterType.Text)
        End If

        Me.enabledOtherPanels()

        'ADD additional method for the EDS/CSP Form Setup 11/03/2021
        EDSnCSP_FrmAdjustment()
        disableComboBox()
    End Sub
End Class
