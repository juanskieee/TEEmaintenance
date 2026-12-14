Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData

Public Class eRequest_PL
    Inherits System.Web.UI.Page

    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString
    Dim oConn As SqlConnection
    Dim oCmd As SqlCommand
    Dim inRole As String = String.Empty
    Dim inProc As String = String.Empty
    Dim inLoc As String = String.Empty
    Protected inAccountNo As String = String.Empty
    Dim _recID As Integer = 0
    Dim _skillLevel As String = String.Empty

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
            Me._recID = Session("_recID")

            Me._skillLevel = Session("_skillLevel")

            userData_Position.Text = Me.inRole
            userData_Process.Text = Me.inProc
            userData_Location.Text = Me.inLoc
        End If

        Me.initButtons()

        If userData_Position.Text = "EE" Or userData_Position.Text = "PE" Or userData_Position.Text = "PM" Or userData_Position.Text = "PMI" Or userData_Position.Text = "PEI" Or userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then
            Me.getMcList(Me.inProc, Me.inLoc, True)
        Else
            Me.getMcList(Me.inProc, Me.inLoc, False)
        End If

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
            Me.getSubProcess()
            Me.getRequestItem(Me.inProc, MachineType)
            Me.getAccRequestItem(Me.inProc, tbxMCType.Text)
            Me.getBMContent_SummaryTab(Me.inProc)
            Me.getBMContent_Accreditors(Me.inProc)
            Me.getBMCUnit_SummaryTab(Me.inProc, MachineType)
            Me.getBMCUnit_OP(Me.inProc, MachineType)
            Me.getBMCUnit_Accreditors(Me.inProc, MachineType)
            Me.getBMCUnitSpecific_SummaryTab(Me.inProc)
            Me.getBMCPoint_SummaryTab(Me.inProc)
            Me.getBMCPoint_Accreditors(Me.inProc)
            Me.getBMWorkContent_SummaryTab(Me.inProc)
            Me.getBMWorkContent_Accreditors(Me.inProc)
            Me.getBMCause_SummaryTab(Me.inProc)
            Me.getBMCause_Accreditors(Me.inProc)
            Me.getBMCauseSpecific_Accreditors(Me.inProc)
            Me.getPrevMeasure_SummaryTab(Me.inProc)
            Me.getPrevMeasure_Accreditors(Me.inProc)
            Me.get4M_SummaryTab()
            Me.get4M_Accreditors()

            If Me._recID > 0 Then
                Me.getFormData(Me._recID)
                'Session.Remove("_recID")

            End If

            Me.getRequestItem(Me.inProc, tbxMCType.Text)
            Me.getAccRequestItem(Me.inProc, tbxMCType.Text)

            Me.setPanelAccess(Me.inRole)
        Else
            Me.getBMCUnit_OP(Me.inProc, tbxMCType.Text)
        End If

        Me.enabledOtherPanels()

    End Sub

    Private Sub setBMRecProcLoc(_bmID As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr As String = "SELECT Process as inProc, Location as inLoc FROM ViewPLData WHERE bmID=" & _bmID

        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)

        Do While emDR.Read

            'Must override the Process and Location in case PE or EE will log
            Me.inProc = emDR("inProc").ToString
            Me.inLoc = emDR("inLoc").ToString
        Loop
        emDR.Close()
    End Sub

    Private Function getBMTemplate(mcTYpe As String) As String
        Dim retData As String = ""
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT BMTemplate FROM MCType where MCType='" + mcTYpe + "'", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        retData = myReader("BMTemplate").ToString
                    End If
                End While


                oConn.Close()
            End Using
        End Using
        Return retData
    End Function

    Private Sub setPanelAccess(inRole As String)

        Select Case (UCase(inRole))
            Case "OP"
                Me.enabledPanelsOP()
                Exit Select
            Case "GL"
                Me.enabledPanelsGL()
                Exit Select
            Case "PM"
                Me.enabledPanelsPM()
                Exit Select
            Case "PMI"
                Me.enabledPanelsPMIncharge()
                Exit Select
            Case "PE"
                Me.enabledPanelsPE()
                Exit Select
            Case "PEI"
                Me.enabledPanelsPEIncharge()
                Exit Select
            Case "EE"
                Me.enabledPanelsPE()
                Exit Select
            Case "CC"
                Me.enabledPanelsCC()
                Exit Select
            Case "VIS"
                Me.enabledPanelsVIS()
                Exit Select
        End Select
        If UCase(inRole) <> "OP" And UCase(inRole) <> "GL" Then
            Dim desc As String = ""
            lblSkill.Visible = True
            If Me._skillLevel = "2" Then
                desc = "Junior - Can conduct BM repair but need confirmation of Senior Level."
                Me.btnPMEndRepair.Visible = False
                Me.btnPEEndRepair.Visible = False
                lblSkill.ForeColor = Drawing.Color.Orange
            ElseIf Me._skillLevel = "3" Then
                desc = "Senior - Can conduct BM repair."
                lblSkill.ForeColor = Drawing.Color.LimeGreen
            ElseIf Me._skillLevel = "4" Then
                desc = "Specialist - Can conduct BM repair and can teach to other PM."
                lblSkill.ForeColor = Drawing.Color.Green
            Else
                If Me._skillLevel = "1" Then
                    desc = "Beginner - Cannot conduct BM repair."
                Else
                    desc = "No License - Cannot conduct BM repair."
                End If

                lblSkill.ForeColor = Drawing.Color.Red
                ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
                Me.cbtnPMApproveGLOPReq.Visible = False
                Me.cbtnPMApproveGLOPReq_Invalid.Visible = False
                Me.btnPMTurnovertoPE.Visible = False
                Me.btnPMSaveData.Visible = False
                Me.btnPMEndRepair.Visible = False
                Me.btnOnHold.Visible = False
                Me.btnConfirmPERepairDone.Visible = False
                Me.btnContinue.Visible = False
                Me.cbtnPEApprovePMTurnover.Visible = False
                Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
                Me.btnPETurnovertoCellcon.Visible = False
                Me.btnPETurnovertoNinshiki.Visible = False
                Me.btnPESaveData.Visible = False
                Me.btnPEEndRepair.Visible = False
                Me.btnPESTurnovertoEE.Visible = False
                Me.btnChangeCurrentPE.Visible = False
            End If
            lblSkill.Text = "Skill Level: " & desc
        Else
            lblSkill.Visible = False
        End If
    End Sub

    Private Sub enabledPanelsVIS()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Response.Redirect("~/DashBoard.aspx")

        ElseIf Me.lblBMStatusID.Text = "7" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(True, True, True, True, True, True, True, True, False, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.btnPESaveData.Visible = True
            Me.btnPEEndRepair.Visible = True
            Me.btnPESTurnovertoEE.Visible = True
            Me.btnChangeCurrentPE.Visible = True

            Me.ddlQCDataAfter1.Enabled = True
            Me.ddlQCDataAfter2.Enabled = True
            Me.ddlQCDataAfter3.Enabled = True
            Me.ddlQCDataAfter4.Enabled = True
            Me.ddlQCDataAfter5.Enabled = True
            Me.ddlQCDataAfter6.Enabled = True
            Me.ddlQCDataAfter7.Enabled = True
            Me.ddlQCDataAfter8.Enabled = True
            Me.ddlQCDataAfter9.Enabled = True

            Me.isNotQuality2.Enabled = True

        Else

            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)


            Me.btnPrintPDF.Visible = True
            Me.btnPrintEMPDF.Visible = True
            btnPrintEMExcel.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.pnlDetailOfReq.Enabled = False
        End If

        Me.pnlDetailOfReq.Enabled = False
    End Sub

    Private Sub enabledPanelsCC()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnGLResolvedOPReq.Visible = False
            Response.Redirect("~/DashBoard.aspx")

        ElseIf Me.lblBMStatusID.Text = "7" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(True, True, True, True, True, True, True, True, False, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.ModalPanel_cbtnGLResolvedOPReq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            If Me.lblTurnover.Text = "CC" Or Me.lblTurnover.Text = "VIS" Then
                Me.btnPESaveData.Visible = True
                Me.btnPEEndRepair.Visible = True
                Me.btnPESTurnovertoEE.Visible = True
                Me.btnChangeCurrentPE.Visible = True
            End If


            Me.ddlQCDataAfter1.Enabled = True
            Me.ddlQCDataAfter2.Enabled = True
            Me.ddlQCDataAfter3.Enabled = True
            Me.ddlQCDataAfter4.Enabled = True
            Me.ddlQCDataAfter5.Enabled = True
            Me.ddlQCDataAfter6.Enabled = True
            Me.ddlQCDataAfter7.Enabled = True
            Me.ddlQCDataAfter8.Enabled = True
            Me.ddlQCDataAfter9.Enabled = True

            Me.isNotQuality2.Enabled = True

        Else
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)


            Me.btnPrintPDF.Visible = True
            Me.btnPrintEMPDF.Visible = True
            btnPrintEMExcel.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.ModalPanel_cbtnGLResolvedOPReq.Visible = False
            Me.pnlDetailOfReq.Enabled = False
        End If

        Me.pnlDetailOfReq.Enabled = False
    End Sub

    Private Sub initButtons()
        'Me.cbtnGLApproveOPReq.Visible = False
        'Me.cbtnPMApproveGLOPReq.Visible = False
        'Me.cbtnPMApproveGLOPReq_Invalid.Visible = False
        'Me.ModalPanel_cbtnGLApproveOPReq_Invalid.Visible = False
        'Me.cbtnPEApprovePMTurnover.Visible = False
        'Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
        'Me.cbtnPMConfirmPEDone.Visible = False
        'Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
    End Sub

    Private Sub VisibleSystemTab(DetailsOfRequest As Boolean, DetailsofPM As Boolean, TreatmentCountermeasure As Boolean, ReplacedParts As Boolean, QualityConfirmation As Boolean, Summary As Boolean, EvidenceMaking As Boolean, Ocap As Boolean, TSC As Boolean, MachineMaintenanceHistory As Boolean, Accreditors As Boolean)
        tpDetailsOfRequest.Visible = DetailsOfRequest
        tpDetailsofPM.Visible = DetailsofPM
        tpTreatmentCountermeasure.Visible = TreatmentCountermeasure
        tpReplacedParts.Visible = ReplacedParts
        tpQualityConfirmation.Visible = QualityConfirmation
        tpSummary.Visible = Summary
        tpEvidenceMaking.Visible = EvidenceMaking
        tpOcap.Visible = Ocap
        tpTSC.Visible = TSC
        tpMachineMaintenanceHistory.Visible = MachineMaintenanceHistory
        tpAccreditors.Visible = Accreditors
    End Sub

    Private Sub EnabledSystemTabPanel(DetailOfReq As Boolean, DetailsofPM As Boolean, TreatmentCMeasure As Boolean, ReplacedParts As Boolean, QualityConfirmation As Boolean, Summary As Boolean, EvidenceMaking As Boolean, OCap As Boolean, TSC As Boolean, MMHistory As Boolean, Accreditors As Boolean)
        pnlDetailOfReq.Enabled = DetailOfReq
        pnlReplacedParts.Enabled = DetailsofPM
        pnlTreatmentCMeasure.Enabled = TreatmentCMeasure
        pnlReplacedParts.Enabled = ReplacedParts
        pnlQualityConfirmation.Enabled = QualityConfirmation
        pnlSummary.Enabled = Summary
        pnlEvidenceMaking.Enabled = EvidenceMaking
        pnlOCap.Enabled = OCap
        pnlTSC.Enabled = TSC
        pnlMMHistory.Enabled = MMHistory
        pnlAccreditors.Enabled = Accreditors
    End Sub


    Private Sub enabledPanelsOP()

        If Me.lblBMStatusID.Text = "0" Then
            'Command Button Enabled
            btnGLConf.Visible = True

            'Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'Enabled/Disabled Fields
            'Enable appropriate fields for OP
            tbxLotNoReqForInsp.Enabled = False
            tbxDeviceforInspection.Enabled = False
            ddlQCDataBefore1.Enabled = True
            ddlQCDataAfter1.Enabled = False
            ddlQCDataQuality1.Enabled = False
            ddlQCDataBefore2.Enabled = True
            ddlQCDataAfter2.Enabled = False
            ddlQCDataQuality2.Enabled = False
            ddlQCDataBefore3.Enabled = True
            ddlQCDataAfter3.Enabled = False
            ddlQCDataQuality3.Enabled = False
            ddlQCDataBefore4.Enabled = True
            ddlQCDataAfter4.Enabled = False
            ddlQCDataQuality4.Enabled = False
            ddlQCDataBefore5.Enabled = True
            ddlQCDataAfter5.Enabled = False
            ddlQCDataQuality5.Enabled = False
            ddlQCDataBefore6.Enabled = True
            ddlQCDataAfter6.Enabled = False
            ddlQCDataQuality6.Enabled = False
            ddlQCDataBefore7.Enabled = True
            ddlQCDataAfter7.Enabled = False
            ddlQCDataQuality7.Enabled = False
            ddlQCDataBefore8.Enabled = True
            ddlQCDataAfter8.Enabled = False
            ddlQCDataQuality8.Enabled = False
            ddlQCDataBefore9.Enabled = True
            ddlQCDataAfter9.Enabled = False
            ddlQCDataQuality9.Enabled = False

            Me.isNotQuality1.Enabled = True
        Else
            btnGLConf.Visible = False

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, If(tpOcap.Visible = True, True, False), False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

        End If


    End Sub

    Private Sub enabledPanelsGL()
        If Me.lblBMStatusID.Text = "0" Then
            'Command Button Enabled
            btnGLConf.Visible = True

            'Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'Enabled/Disabled Fields
            'Enable appropriate fields for OP
            tbxLotNoReqForInsp.Enabled = False
            tbxDeviceforInspection.Enabled = False
            ddlQCDataBefore1.Enabled = True
            ddlQCDataAfter1.Enabled = False
            ddlQCDataBefore2.Enabled = True
            ddlQCDataAfter2.Enabled = False
            ddlQCDataBefore3.Enabled = True
            ddlQCDataAfter3.Enabled = False
            ddlQCDataBefore4.Enabled = True
            ddlQCDataAfter4.Enabled = False
            ddlQCDataBefore5.Enabled = True
            ddlQCDataAfter5.Enabled = False
            ddlQCDataBefore6.Enabled = True
            ddlQCDataAfter6.Enabled = False
            ddlQCDataBefore7.Enabled = True
            ddlQCDataAfter7.Enabled = False
            ddlQCDataBefore8.Enabled = True
            ddlQCDataAfter8.Enabled = False
            ddlQCDataBefore9.Enabled = True
            ddlQCDataAfter9.Enabled = False


            Me.isNotQuality1.Enabled = True
            rdbGLAndon.Enabled = True
            rdbGLAndon2.Enabled = True

        ElseIf Me.lblBMStatusID.Text = "1" Then
            'Command Button Enabled
            cbtnGLApproveOPReq.Visible = True
            btnGLInvalidOPReq.Visible = True
            cbtnGLResolvedOPReq.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, If(tpOcap.Visible = True, True, False), False, False, False)
            EnabledSystemTabPanel(True, False, False, False, False, False, False, False, False, False, False)

            'Enabled/Disabled Fields
            tbxLotNoReqForInsp.Enabled = False
            tbxDeviceforInspection.Enabled = False
            ddlQCDataBefore1.Enabled = True
            ddlQCDataAfter1.Enabled = False
            ddlQCDataBefore2.Enabled = True
            ddlQCDataAfter2.Enabled = False
            ddlQCDataBefore3.Enabled = True
            ddlQCDataAfter3.Enabled = False
            ddlQCDataBefore4.Enabled = True
            ddlQCDataAfter4.Enabled = False
            ddlQCDataBefore5.Enabled = True
            ddlQCDataAfter5.Enabled = False
            ddlQCDataBefore6.Enabled = True
            ddlQCDataAfter6.Enabled = False
            ddlQCDataBefore7.Enabled = True
            ddlQCDataAfter7.Enabled = False
            ddlQCDataBefore8.Enabled = True
            ddlQCDataAfter8.Enabled = False
            ddlQCDataBefore9.Enabled = True
            ddlQCDataAfter9.Enabled = False

            rdbGLAndon.Enabled = True

            ddlMCNo.Enabled = False
            ddlBMCategory.Enabled = False
            ddlSubProcess.Enabled = False
            ddlMCStatus.Enabled = False
            tbxMCType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            ddlNGDetectionCircumtances.Enabled = False
            'tbxRequestContent.Enabled = False
            tbxOccurrenceFreq.Enabled = False
            tbxOccurrenceFreqQty.Enabled = False
            tbxOccurrenceFreqLotFrame.Enabled = False
            rdbAQI.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = True
            rdbGLAndon2.Enabled = True


            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = True

        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, If(tpOcap.Visible = True, True, False), False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False
        ElseIf Me.lblBMStatusID.Text = "4" Or Me.lblBMStatusID.Text = "8" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(True, False, False, False, True, False, False, False, False, True, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'Enabled/Disabled Fields
            Me.tbxLotNoReqForInsp.Enabled = False
            Me.tbxDeviceforInspection.Enabled = False
            Me.ddlQCDataBefore1.Enabled = False
            Me.ddlQCDataAfter1.Enabled = False
            Me.ddlQCDataQuality1.Enabled = True
            Me.ddlQCDataBefore2.Enabled = False
            Me.ddlQCDataAfter2.Enabled = False
            Me.ddlQCDataQuality2.Enabled = True
            Me.ddlQCDataBefore3.Enabled = False
            Me.ddlQCDataAfter3.Enabled = False
            Me.ddlQCDataQuality3.Enabled = True
            Me.ddlQCDataBefore4.Enabled = False
            Me.ddlQCDataAfter4.Enabled = False
            Me.ddlQCDataQuality4.Enabled = True
            Me.ddlQCDataBefore5.Enabled = False
            Me.ddlQCDataAfter5.Enabled = False
            Me.ddlQCDataQuality5.Enabled = True
            Me.ddlQCDataBefore6.Enabled = False
            Me.ddlQCDataAfter6.Enabled = False
            Me.ddlQCDataQuality6.Enabled = True
            Me.ddlQCDataBefore7.Enabled = False
            Me.ddlQCDataAfter7.Enabled = False
            Me.ddlQCDataQuality7.Enabled = True
            Me.ddlQCDataBefore8.Enabled = False
            Me.ddlQCDataAfter8.Enabled = False
            Me.ddlQCDataQuality8.Enabled = True
            Me.ddlQCDataBefore9.Enabled = False
            Me.ddlQCDataAfter9.Enabled = False
            Me.ddlQCDataQuality9.Enabled = True

            ddlMCNo.Enabled = False
            ddlBMCategory.Enabled = False
            ddlSubProcess.Enabled = False
            ddlMCStatus.Enabled = False
            tbxMCType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            ddlNGDetectionCircumtances.Enabled = False
            'tbxRequestContent.Enabled = False
            tbxOccurrenceFreq.Enabled = False
            tbxOccurrenceFreqQty.Enabled = False
            tbxOccurrenceFreqLotFrame.Enabled = False
            rdbAQI.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = True
            rdbGLAndon2.Enabled = True

            Me.btnGLConfirmPMDone.Visible = True

            'Disabled as per sir Arman GL must request those documents from PM
            'Me.btnGLReturntoPM.Visible = True
            'Me.btnPrintPDF.Visible = True
            'Me.btnPrintEMPDF.Visible = True
            'Me.btnPrintEMExcel.Visible = True

            isNotQuality3.Enabled = True

        Else
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'btnPrintEMPDF.Visible = True
            'btnPrintEMExcel.Visible = True
        End If

    End Sub

    Private Sub enabledPanelsPM()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPMApproveGLOPReq.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnGLResolvedOPReq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False
            Response.Redirect("~/DashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, If(tpOcap.Visible = True, True, False), False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            Me.ModalPanel_cbtnGLResolvedOPReq.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True


        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            Me.ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'Enabled/Disabled Fields
            tbxLotNoReqForInsp.Enabled = True
            tbxDeviceforInspection.Enabled = True

            ddlQCDataBefore1.Enabled = False
            ddlQCDataAfter1.Enabled = True
            ddlQCDataQuality1.Enabled = False
            ddlQCDataBefore2.Enabled = False
            ddlQCDataAfter2.Enabled = True
            ddlQCDataQuality2.Enabled = False
            ddlQCDataBefore3.Enabled = False
            ddlQCDataAfter3.Enabled = True
            ddlQCDataQuality3.Enabled = False
            ddlQCDataBefore4.Enabled = False
            ddlQCDataAfter4.Enabled = True
            ddlQCDataQuality4.Enabled = False
            ddlQCDataBefore5.Enabled = False
            ddlQCDataAfter5.Enabled = True
            ddlQCDataQuality5.Enabled = False
            ddlQCDataBefore6.Enabled = False
            ddlQCDataAfter6.Enabled = True
            ddlQCDataQuality6.Enabled = False
            ddlQCDataBefore7.Enabled = False
            ddlQCDataAfter7.Enabled = True
            ddlQCDataQuality7.Enabled = False
            ddlQCDataBefore8.Enabled = False
            ddlQCDataAfter8.Enabled = True
            ddlQCDataQuality8.Enabled = False
            ddlQCDataBefore9.Enabled = False
            ddlQCDataAfter9.Enabled = True
            ddlQCDataQuality9.Enabled = False


            Me.btnPMTurnovertoPE.Visible = True
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True
            Me.btnOnHold.Visible = True
            Me.isNotQuality2.Enabled = True
        ElseIf Me.lblBMStatusID.Text = "4" Then
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            Me.ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'Me.btnGLReturntoPM.Visible = True
            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True
        ElseIf Me.lblBMStatusID.Text = "5" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            Me.ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'Enabled/Disabled Fields
            tbxLotNoReqForInsp.Enabled = True
            tbxDeviceforInspection.Enabled = True
            ddlQCDataBefore1.Enabled = False
            ddlQCDataAfter1.Enabled = True
            ddlQCDataBefore2.Enabled = False
            ddlQCDataAfter2.Enabled = True
            ddlQCDataBefore3.Enabled = False
            ddlQCDataAfter3.Enabled = True
            ddlQCDataBefore4.Enabled = False
            ddlQCDataAfter4.Enabled = True
            ddlQCDataBefore5.Enabled = False
            ddlQCDataAfter5.Enabled = True
            ddlQCDataBefore6.Enabled = False
            ddlQCDataAfter6.Enabled = True
            ddlQCDataBefore7.Enabled = False
            ddlQCDataAfter7.Enabled = True
            ddlQCDataBefore8.Enabled = False
            ddlQCDataAfter8.Enabled = True
            ddlQCDataBefore9.Enabled = False
            ddlQCDataAfter9.Enabled = True

            Me.btnPMTurnovertoPE.Visible = True
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True

            'ElseIf Me.lblBMStatusID.Text = "8" Then
            '    Me.cbtnPMConfirmPEDone.Visible = True
            '    Me.ModalPanel_cbtnPMConfirmPEDone.Visible = True
        ElseIf Me.lblBMStatusID.Text = "10" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "11" Then
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'Me.btnGLReturntoPM.Visible = True
            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True
        ElseIf Me.lblBMStatusID.Text = "12" Then
            Me.btnPMRetAcc.Visible = True

            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            Me.ddlAccreditorI4MID.Enabled = False
            Me.tbxAccreditorRemarks.Enabled = False
            Me.tbxAccreditorPMReply.Enabled = True

            Me.ddlAcceditorBMCategory.Enabled = False
            Me.ddlAccBMContentID.Enabled = False
            Me.ddlAccRequestItem.Enabled = False
            Me.ddlACCBMUnitID.Enabled = False
            Me.ddlBMUnitSpciID.Enabled = False
            Me.ddlBMACCPointID.Enabled = False
            Me.ddlBMACCWorkContentID.Enabled = False
            Me.ddlBMACCCauseID.Enabled = False
            Me.ddlBMACCCauseSpeciID.Enabled = False
            'Me.ddlACCPrevMeasureID.Enabled = False
            Me.ddlAcredINSPN.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "19" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'Enabled/Disabled Fields
            Me.tbxLotNoReqForInsp.Enabled = False
            Me.tbxDeviceforInspection.Enabled = False
            Me.ddlQCDataBefore1.Enabled = False
            Me.ddlQCDataAfter1.Enabled = False
            Me.ddlQCDataQuality1.Enabled = True
            Me.ddlQCDataBefore2.Enabled = False
            Me.ddlQCDataAfter2.Enabled = False
            Me.ddlQCDataQuality2.Enabled = True
            Me.ddlQCDataBefore3.Enabled = False
            Me.ddlQCDataAfter3.Enabled = False
            Me.ddlQCDataQuality3.Enabled = True
            Me.ddlQCDataBefore4.Enabled = False
            Me.ddlQCDataAfter4.Enabled = False
            Me.ddlQCDataQuality4.Enabled = True
            Me.ddlQCDataBefore5.Enabled = False
            Me.ddlQCDataAfter5.Enabled = False
            Me.ddlQCDataQuality5.Enabled = True
            Me.ddlQCDataBefore6.Enabled = False
            Me.ddlQCDataAfter6.Enabled = False
            Me.ddlQCDataQuality6.Enabled = True
            Me.ddlQCDataBefore7.Enabled = False
            Me.ddlQCDataAfter7.Enabled = False
            Me.ddlQCDataQuality7.Enabled = True
            Me.ddlQCDataBefore8.Enabled = False
            Me.ddlQCDataAfter8.Enabled = False
            Me.ddlQCDataQuality8.Enabled = True
            Me.ddlQCDataBefore9.Enabled = False
            Me.ddlQCDataAfter9.Enabled = False
            Me.ddlQCDataQuality9.Enabled = True

            ddlMCNo.Enabled = False
            ddlBMCategory.Enabled = False
            ddlSubProcess.Enabled = False
            ddlMCStatus.Enabled = False
            tbxMCType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            ddlNGDetectionCircumtances.Enabled = False
            'tbxRequestContent.Enabled = False
            tbxOccurrenceFreq.Enabled = False
            tbxOccurrenceFreqQty.Enabled = False
            tbxOccurrenceFreqLotFrame.Enabled = False
            rdbAQI.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = False

            Me.btnGLConfirmPMDone.Visible = False

            'Disabled as per sir Arman GL must request those documents from PM
            'Me.btnGLReturntoPM.Visible = True
            'Me.btnPrintPDF.Visible = True
            'Me.btnPrintEMPDF.Visible = True
            'Me.btnPrintEMExcel.Visible = True

            isNotQuality3.Enabled = False

            btnConfirmPERepairDone.Visible = True
        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, If(tpOcap.Visible = True, True, False), False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            btnContinue.Visible = True

        Else
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True
        End If

    End Sub

    Private Sub enabledPanelsPMIncharge()
        If Me.lblBMStatusID.Text = "0" Then
            Me.btnPMIConfirmedDone.Visible = False
            Response.Redirect("~/DashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, If(tpOcap.Visible = True, True, False), False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True


        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'Enabled/Disabled Fields
            tbxLotNoReqForInsp.Enabled = True
            tbxDeviceforInspection.Enabled = True
            ddlQCDataBefore1.Enabled = False
            ddlQCDataAfter1.Enabled = True
            ddlQCDataBefore2.Enabled = False
            ddlQCDataAfter2.Enabled = True
            ddlQCDataBefore3.Enabled = False
            ddlQCDataAfter3.Enabled = True
            ddlQCDataBefore4.Enabled = False
            ddlQCDataAfter4.Enabled = True
            ddlQCDataBefore5.Enabled = False
            ddlQCDataAfter5.Enabled = True
            ddlQCDataBefore6.Enabled = False
            ddlQCDataAfter6.Enabled = True
            ddlQCDataBefore7.Enabled = False
            ddlQCDataAfter7.Enabled = True
            ddlQCDataBefore8.Enabled = False
            ddlQCDataAfter8.Enabled = True
            ddlQCDataBefore9.Enabled = False
            ddlQCDataAfter9.Enabled = True

            Me.btnPMTurnovertoPE.Visible = True
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True
            Me.btnOnHold.Visible = True
            Me.isNotQuality2.Enabled = True

        ElseIf Me.lblBMStatusID.Text = "11" Then
            Me.btnPMIConfirmedDone.Visible = True
            Me.btnAccRetPM.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.ModalPanel_cbtnGLResolvedOPReq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "12" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "13" Then
            Me.btnPMIConfirmedDone.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), False, True)
            EnabledSystemTabPanel(False, False, False, False, False, True, False, False, False, True, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "14" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            btnContinue.Visible = True
        Else

            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.btnPMIConfirmedDone.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

        End If

        Me.btnPrintPDF.Visible = True
        Me.btnPrintExcel.Visible = True
        Me.btnPrintEMPDF.Visible = True
        Me.btnPrintEMExcel.Visible = True
        Me.pnlDetailOfReq.Enabled = False
    End Sub

    Private Sub enabledPanelsPEIncharge()
        If Me.lblBMStatusID.Text = "0" Then
            Me.btnPMIConfirmedDone.Visible = False
            Response.Redirect("~/DashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, If(tpOcap.Visible = True, True, False), False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True


        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            'Enabled/Disabled Fields
            tbxLotNoReqForInsp.Enabled = True
            tbxDeviceforInspection.Enabled = True
            ddlQCDataBefore1.Enabled = False
            ddlQCDataAfter1.Enabled = True
            ddlQCDataBefore2.Enabled = False
            ddlQCDataAfter2.Enabled = True
            ddlQCDataBefore3.Enabled = False
            ddlQCDataAfter3.Enabled = True
            ddlQCDataBefore4.Enabled = False
            ddlQCDataAfter4.Enabled = True
            ddlQCDataBefore5.Enabled = False
            ddlQCDataAfter5.Enabled = True
            ddlQCDataBefore6.Enabled = False
            ddlQCDataAfter6.Enabled = True
            ddlQCDataBefore7.Enabled = False
            ddlQCDataAfter7.Enabled = True
            ddlQCDataBefore8.Enabled = False
            ddlQCDataAfter8.Enabled = True
            ddlQCDataBefore9.Enabled = False
            ddlQCDataAfter9.Enabled = True

            Me.btnPMTurnovertoPE.Visible = True
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True

            Me.isNotQuality2.Enabled = True

        ElseIf Me.lblBMStatusID.Text = "11" Then
            Me.btnPMIConfirmedDone.Visible = True
            Me.btnAccRetPM.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.ModalPanel_cbtnGLResolvedOPReq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "12" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "13" Then
            Me.btnPMIConfirmedDone.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), False, True)
            EnabledSystemTabPanel(False, False, False, False, False, True, False, False, False, False, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "14" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

        Else

            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.btnPMIConfirmedDone.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

        End If

        Me.btnPrintPDF.Visible = True
        Me.btnPrintExcel.Visible = True
        Me.btnPrintEMPDF.Visible = True
        Me.btnPrintEMExcel.Visible = True
        Me.pnlDetailOfReq.Enabled = False
    End Sub

    Private Sub enabledPanelsPE()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Response.Redirect("~/DashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "6" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, True, False, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = True


        ElseIf Me.lblBMStatusID.Text = "7" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, False)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, True, False, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = True

            If Me.lblTurnover.Text = "EE" Or Me.lblTurnover.Text = "PE" Then
                Me.btnPESaveData.Visible = True
                Me.btnPEEndRepair.Visible = True
            End If

            Me.btnPETurnovertoCellcon.Visible = True
            Me.btnPETurnovertoNinshiki.Visible = True
            Me.btnChangeCurrentPE.Visible = True

            ddlQCDataBefore1.Enabled = False
            ddlQCDataAfter1.Enabled = True
            ddlQCDataBefore2.Enabled = False
            ddlQCDataAfter2.Enabled = True
            ddlQCDataBefore3.Enabled = False
            ddlQCDataAfter3.Enabled = True
            ddlQCDataBefore4.Enabled = False
            ddlQCDataAfter4.Enabled = True
            ddlQCDataBefore5.Enabled = False
            ddlQCDataAfter5.Enabled = True
            ddlQCDataBefore5.Enabled = False
            ddlQCDataAfter6.Enabled = True
            ddlQCDataBefore7.Enabled = False
            ddlQCDataAfter7.Enabled = True
            ddlQCDataBefore8.Enabled = False
            ddlQCDataAfter8.Enabled = True
            ddlQCDataBefore9.Enabled = False
            ddlQCDataAfter9.Enabled = True

            isNotQuality1.Enabled = False
            isNotQuality2.Enabled = True
            isNotQuality3.Enabled = False


        ElseIf Me.lblBMStatusID.Text = "9" Then
            Me.cbtnPEApprovePMTurnover.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = True
            ModalPanel_cbtnGLResolvedOPReq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, If(tpOcap.Visible = True, True, False), False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            btnContinue.Visible = True


        Else

            VisibleSystemTab(True, True, True, True, True, True, True, If(tpOcap.Visible = True, True, False), If(tpTSC.Visible = True, True, False), True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, True)


            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            btnPrintEMExcel.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_cbtnGLResolvedOPReq.Visible = False
            Me.pnlDetailOfReq.Enabled = False

            Me.btnPMIConfirmedDone.Visible = True
            Me.btnAccRetPM.Visible = True
        End If

        Me.pnlDetailOfReq.Enabled = False

    End Sub

    Private Sub enabledOtherPanels()
        'Me.TabPanel7.Visible = False 'to hide tab TIME DETAILS
    End Sub

    Private Sub getMcList(vProc As String, vLoc As String, isEE As Boolean)
        Dim strcCrit = " AND b.ProcessName='" & vProc & "' AND a.MCLocation='" & vLoc & "'"
        If isEE Then
            strcCrit = " "
        End If
       

        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("select a.MCNo,b.ProcessName from MCList a inner join Process AS b on(a.ProcessID=b.ProcessID) WHERE isActive=1 " & strcCrit & " order by a.MCNo ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlMCNo.DataSource = oCmd.ExecuteReader()
                    ddlMCNo.DataTextField = "MCNO"
                    ddlMCNo.DataValueField = "MCNO"
                    ddlMCNo.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlMCNo.Items.Insert(0, New ListItem("Select", "0"))

        End If
    End Sub

    Private Sub getPMCategory()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT PMCategoryID, PMCategory FROM PMCategory", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMCategory.DataSource = oCmd.ExecuteReader()
                    ddlBMCategory.DataTextField = "PMCategory"
                    ddlBMCategory.DataValueField = "PMCategoryID"
                    ddlBMCategory.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMCategory.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getPMWhy()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMWhyID, BMWhy FROM BMWhy", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlWhy4.DataSource = oCmd.ExecuteReader()
                    ddlWhy4.DataTextField = "BMWhy"
                    ddlWhy4.DataValueField = "BMWhyID"
                    ddlWhy4.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlWhy4.Items.Insert(0, New ListItem("Select", "0"))
        End If

    End Sub



    Private Function getProcName(ProcID As String) As String
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr As String = "SELECT ProcessName FROM ProcessID=" & ProcID

        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)
        Dim procName As String = ""

        Do While emDR.Read

            procName = emDR("ProcessName").ToString

        Loop
        emDR.Close()
        Return procName
    End Function

    Private Function getMacType(bmID As String) As String
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim mSQLStr As String = "SELECT MCType FROM ViewPLData WHERE bmID=" & bmID

        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)
        Dim MachineType As String = ""

        Do While emDR.Read

            MachineType = emDR("MCType").ToString

        Loop
        emDR.Close()
        Return MachineType
    End Function

    Private Function getBMWhyInfo(BMWhyID As String, retField As String) As String
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr As String = "SELECT " & retField & " FROM BMWhy WHERE BMWhyID=" & BMWhyID

        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)
        Dim retData As String = ""

        Do While emDR.Read

            retData = emDR(retField).ToString

        Loop
        emDR.Close()
        Return retData
    End Function

    Private Sub getEMInfo(bmID As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr As String = "SELECT *  FROM viewPLEMaking WHERE bmID=" & bmID

        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)
        Dim retData As String = ""

        Do While emDR.Read

            rblBMEvidence_TCConfirm1.SelectedValue = emDR("BMEvidence_TCConfirm1").ToString
            rblBMEvidence_TCConfirm2.SelectedValue = emDR("BMEvidence_TCConfirm2").ToString
            rblBMEvidence_TCConfirm3.SelectedValue = emDR("BMEvidence_TCConfirm3").ToString

        Loop
        emDR.Close()

    End Sub

    Private Sub getAccreditorPMCategory()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT PMCategoryID, PMCategory FROM PMCategory", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlAcceditorBMCategory.DataSource = oCmd.ExecuteReader()
                    ddlAcceditorBMCategory.DataTextField = "PMCategory"
                    ddlAcceditorBMCategory.DataValueField = "PMCategoryID"
                    ddlAcceditorBMCategory.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlAcceditorBMCategory.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getPMCategory_SummaryTab()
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
            ddlPMCategory.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMContent_SummaryTab(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMContentID, BMContent FROM BMContent WHERE Process='" & proc & "' ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMContentID.DataSource = oCmd.ExecuteReader()
                    ddlBMContentID.DataTextField = "BMContent"
                    ddlBMContentID.DataValueField = "BMContentID"
                    ddlBMContentID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMContentID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMContent_Accreditors(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMContentID, BMContent FROM BMContent WHERE Process='" & proc & "' ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlAccBMContentID.DataSource = oCmd.ExecuteReader()
                    ddlAccBMContentID.DataTextField = "BMContent"
                    ddlAccBMContentID.DataValueField = "BMContentID"
                    ddlAccBMContentID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlAccBMContentID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCUnit_SummaryTab(vProc As String, MCType As String)
        If Not Me.IsPostBack Then
            Dim critMCType As String = ""

            If MCType = "" Then
                critMCType = ""
            Else
                critMCType = " AND b.MCType='" & MCType & "' "
            End If

            Dim strSQL As String
            If userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then
                strSQL = " "
            Else
                strSQL = "AND a.Process='" & vProc & "'"
            End If



            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT a.BMMCUnit, a.BMMCUnitID FROM BMMCUnit a inner join MCType b on(a.MCTypeID=b.MCTypeID) WHERE a.BMMCUnitID > 0 " & strSQL & critMCType, oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMUnitID.DataSource = oCmd.ExecuteReader()
                    ddlBMUnitID.DataTextField = "BMMCUnit"
                    ddlBMUnitID.DataValueField = "BMMCUnitID"
                    ddlBMUnitID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMUnitID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCUnit_Accreditors(vProc As String, MCType As String)
        If Not Me.IsPostBack Then
            Dim critMCType As String = ""

            If MCType = "" Then
                critMCType = ""
            Else
                critMCType = " AND b.MCType='" & MCType & "' "
            End If

            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT a.BMMCUnit, a.BMMCUnitID FROM BMMCUnit a inner join MCType b on(a.MCTypeID=b.MCTypeID) WHERE a.Process='" & vProc & "' " & critMCType, oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlACCBMUnitID.DataSource = oCmd.ExecuteReader()
                    ddlACCBMUnitID.DataTextField = "BMMCUnit"
                    ddlACCBMUnitID.DataValueField = "BMMCUnitID"
                    ddlACCBMUnitID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlACCBMUnitID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCUnit_OP(vProc As String, MCType As String)
        If Not Me.IsPostBack Then
            Dim critMCType As String = ""

            If MCType = "" Then
                critMCType = ""
            Else
                critMCType = " AND b.MCType='" & MCType & "' "
            End If

            Dim strSQL As String
            If userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then
                strSQL = " "
            Else
                strSQL = " AND a.Process='" & vProc & "'"
            End If

            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT a.BMMCUnit, a.BMMCUnitID FROM BMMCUnit a inner join MCType b on(a.MCTypeID=b.MCTypeID) where a.BMMCUnitID > 0 " & strSQL & critMCType, oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    DDLOPBMUnitID.DataSource = oCmd.ExecuteReader()
                    DDLOPBMUnitID.DataTextField = "BMMCUnit"
                    DDLOPBMUnitID.DataValueField = "BMMCUnitID"
                    DDLOPBMUnitID.DataBind()

                    oConn.Close()
                    oConn.Open()

                    tbxMCUnit1.DataSource = oCmd.ExecuteReader()
                    tbxMCUnit1.DataTextField = "BMMCUnit"
                    tbxMCUnit1.DataValueField = "BMMCUnitID"
                    tbxMCUnit1.DataBind()

                    oConn.Close()
                    oConn.Open()

                    tbxMCUnit2.DataSource = oCmd.ExecuteReader()
                    tbxMCUnit2.DataTextField = "BMMCUnit"
                    tbxMCUnit2.DataValueField = "BMMCUnitID"
                    tbxMCUnit2.DataBind()

                    oConn.Close()
                    oConn.Open()

                    tbxMCUnit3.DataSource = oCmd.ExecuteReader()
                    tbxMCUnit3.DataTextField = "BMMCUnit"
                    tbxMCUnit3.DataValueField = "BMMCUnitID"
                    tbxMCUnit3.DataBind()

                    oConn.Close()
                End Using
            End Using
            DDLOPBMUnitID.Items.Insert(0, New ListItem("Select", "0"))
            tbxMCUnit1.Items.Insert(0, New ListItem("Select", "0"))
            tbxMCUnit2.Items.Insert(0, New ListItem("Select", "0"))
            tbxMCUnit3.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCUnitSpecific_SummaryTab(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMMCUnitSpeciID, BMMCUnitSpeci FROM BMMCUnitSpecific", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMUnitSpciID.DataSource = oCmd.ExecuteReader()
                    ddlBMUnitSpciID.DataTextField = "BMMCSpeciUnit"
                    ddlBMUnitSpciID.DataValueField = "BMMCSpeciUnitID"
                    ddlBMUnitSpciID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMUnitSpciID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCPoint_SummaryTab(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMPointID, BMPoint FROM BMPoint WHERE Process='" & vProc & "' ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMPointID.DataSource = oCmd.ExecuteReader()
                    ddlBMPointID.DataTextField = "BMPoint"
                    ddlBMPointID.DataValueField = "BMPointID"
                    ddlBMPointID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMPointID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCPoint_Accreditors(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMPointID, BMPoint FROM BMPoint WHERE Process='" & vProc & "' ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMACCPointID.DataSource = oCmd.ExecuteReader()
                    ddlBMACCPointID.DataTextField = "BMPoint"
                    ddlBMACCPointID.DataValueField = "BMPointID"
                    ddlBMACCPointID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMACCPointID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMWorkContent_SummaryTab(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMWorkContentID, BMWorkContent FROM BMWorkContent WHERE Process='" & vProc & "' ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMWorkContentID.DataSource = oCmd.ExecuteReader()
                    ddlBMWorkContentID.DataTextField = "BMWorkContent"
                    ddlBMWorkContentID.DataValueField = "BMWorkContentID"
                    ddlBMWorkContentID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMWorkContentID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMWorkContent_Accreditors(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMWorkContentID, BMWorkContent FROM BMWorkContent WHERE Process='" & vProc & "' ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMACCWorkContentID.DataSource = oCmd.ExecuteReader()
                    ddlBMACCWorkContentID.DataTextField = "BMWorkContent"
                    ddlBMACCWorkContentID.DataValueField = "BMWorkContentID"
                    ddlBMACCWorkContentID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMACCWorkContentID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCause_SummaryTab(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMCauseID, BMCause FROM BMCause WHERE Process='" & vProc & "' ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMCauseID.DataSource = oCmd.ExecuteReader()
                    ddlBMCauseID.DataTextField = "BMCause"
                    ddlBMCauseID.DataValueField = "BMCauseID"
                    ddlBMCauseID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMCauseID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCause_Accreditors(vProc As String)
        'If Not Me.IsPostBack Then
        '    Using oConn As New SqlConnection(connStr)
        '        Using oCmd As New SqlCommand("SELECT BMCauseID, BMCause FROM BMCause WHERE Process='" & vProc & "' ", oConn)
        '            oCmd.CommandType = CommandType.Text
        '            oConn.Open()
        '            ddlBMACCCauseID.DataSource = oCmd.ExecuteReader()
        '            ddlBMACCCauseID.DataTextField = "BMCause"
        '            ddlBMACCCauseID.DataValueField = "BMCauseID"
        '            ddlBMACCCauseID.DataBind()
        '            oConn.Close()
        '        End Using
        '    End Using
        '    ddlBMACCCauseID.Items.Insert(0, New ListItem("Select", "0"))
        'End If
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMWhyID, BMWhy FROM BMWhy ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMACCCauseID.DataSource = oCmd.ExecuteReader()
                    ddlBMACCCauseID.DataTextField = "BMWhy"
                    ddlBMACCCauseID.DataValueField = "BMWhyID"
                    ddlBMACCCauseID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMACCCauseID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCauseSpecific_Accreditors(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMCauseSpeciID, BMCauseSpeci FROM BMCauseSpecific", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMACCCauseSpeciID.DataSource = oCmd.ExecuteReader()
                    ddlBMACCCauseSpeciID.DataTextField = "BMCauseSpeci"
                    ddlBMACCCauseSpeciID.DataValueField = "BMCauseSpeciID"
                    ddlBMACCCauseSpeciID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMACCCauseSpeciID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getPrevMeasure_SummaryTab(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT PREVMeasureID, PREVMeasure FROM PREVMeasure WHERE Process='" & vProc & "' ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlPrevMeasureID.DataSource = oCmd.ExecuteReader()
                    ddlPrevMeasureID.DataTextField = "PREVMeasure"
                    ddlPrevMeasureID.DataValueField = "PREVMeasureID"
                    ddlPrevMeasureID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlPrevMeasureID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getPrevMeasure_Accreditors(vProc As String)
        'If Not Me.IsPostBack Then
        '    Using oConn As New SqlConnection(connStr)
        '        Using oCmd As New SqlCommand("SELECT PREVMeasureID, PREVMeasure FROM PREVMeasure WHERE Process='" & vProc & "' ", oConn)
        '            oCmd.CommandType = CommandType.Text
        '            oConn.Open()
        '            ddlACCPrevMeasureID.DataSource = oCmd.ExecuteReader()
        '            ddlACCPrevMeasureID.DataTextField = "PREVMeasure"
        '            ddlACCPrevMeasureID.DataValueField = "PREVMeasureID"
        '            ddlACCPrevMeasureID.DataBind()
        '            oConn.Close()
        '        End Using
        '    End Using
        '    ddlACCPrevMeasureID.Items.Insert(0, New ListItem("Select", "0"))
        'End If
    End Sub

    Private Sub get4M_SummaryTab()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT I4MID, I4M FROM I4M", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlI4MID.DataSource = oCmd.ExecuteReader()
                    ddlI4MID.DataTextField = "I4M"
                    ddlI4MID.DataValueField = "I4MID"
                    ddlI4MID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlI4MID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub get4M_Accreditors()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT I4MID, CONCAT(I4MType,'->',I4M) AS I4M FROM I4M", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlAccreditorI4MID.DataSource = oCmd.ExecuteReader()
                    ddlAccreditorI4MID.DataTextField = "I4M"
                    ddlAccreditorI4MID.DataValueField = "I4MID"
                    ddlAccreditorI4MID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlAccreditorI4MID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getSubProcess()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT SubProcessID,SubProcess FROM SubProcess", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlSubProcess.DataSource = oCmd.ExecuteReader()
                    ddlSubProcess.DataTextField = "SubProcess"
                    ddlSubProcess.DataValueField = "SubProcessID"
                    ddlSubProcess.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlSubProcess.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getRequestItem(vProc As String, MCType As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Dim strSQL As String
                If userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then
                    strSQL = " "
                Else
                    strSQL = " WHERE a.Process='" & vProc & "' AND b.MCType='" & MCType & "' "
                End If
                Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [BMCase] a INNER JOIN [MCType] b on(a.MCTypeID=b.MCTypeID) " & strSQL & " ORDER BY a.BMCase", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlRequestItem.DataSource = oCmd.ExecuteReader()
                    ddlRequestItem.DataTextField = "BMCase"
                    ddlRequestItem.DataValueField = "BMCaseID"
                    Try
                        ddlRequestItem.DataBind()


                    Catch ex As Exception
                        ddlRequestItem.Items.Insert(0, New ListItem("BMCase", "BMCaseID"))
                    End Try
                    oConn.Close()
                End Using
            End Using
            ddlRequestItem.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getAccRequestItem(vProc As String, MCType As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)

                Dim strSQL As String
                If userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then
                    strSQL = " "
                Else
                    strSQL = " WHERE a.Process='" & vProc & "' AND b.MCType='" & MCType & "' "
                End If

                Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [BMCase] a INNER JOIN [MCType] b on(a.MCTypeID=b.MCTypeID)  " & strSQL & " ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlAccRequestItem.DataSource = oCmd.ExecuteReader()
                    ddlAccRequestItem.DataTextField = "BMCase"
                    ddlAccRequestItem.DataValueField = "BMCaseID"
                    Try
                        ddlAccRequestItem.DataBind()
                    Catch ex As Exception
                        ddlAccRequestItem.Items.Insert(0, New ListItem("BMCase", "BMCaseID"))
                    End Try

                    oConn.Close()
                End Using
            End Using
            ddlAccRequestItem.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getFormData(recID As Integer)

        Dim SqlDataSource1 As New SqlDataSource()
        SqlDataSource1.ID = "SqlDataSource1"
        Me.Page.Controls.Add(SqlDataSource1)
        SqlDataSource1.ConnectionString = Me.connStr

        SqlDataSource1.SelectCommand = "SELECT * FROM ViewPLData WHERE bmID=" & recID.ToString()

        Dim dv As DataView = DirectCast(SqlDataSource1.Select(DataSourceSelectArguments.Empty), DataView)
        For Each drv As DataRowView In dv
            'DETAILS OF REQUEST
            ddlSubProcess.SelectedValue = drv("SubProcessID").ToString
            ddlBMCategory.SelectedValue = drv("PMCategoryID").ToString
            ddlMCNo.SelectedValue = drv("MCNo").ToString
            ddlMCStatus.SelectedValue = drv("MCStatus").ToString
            tbxMCType.Text = drv("MCType").ToString
            DDLOPBMUnitID.SelectedValue = drv("OPBMUnitID").ToString
            ddlRequestItem.SelectedValue = drv("BMCaseID").ToString
            tbxDateOfOccurrence.Text = drv("OccurrenceDate").ToString
            'Me.tbxRequestContent.Text = drv("RequestContent").ToString
            Me.ddlNGDetectionCircumtances.SelectedValue = drv("NGDetectionCircumtances").ToString
            tbxOccurrenceFreq.Text = drv("OccurrenceFreq").ToString
            Me.tbxOccurrenceFreqQty.Text = drv("OccurrenceFreqQuantity").ToString
            Me.tbxOccurrenceFreqLotFrame.Text = drv("OccurrenceFreqLotFrame").ToString
            rdbAQI.SelectedValue = drv("AQI").ToString
            rdbAndon.SelectedValue = drv("Andon").ToString
            rdbGLAndon.SelectedValue = drv("GLAndon").ToString
            rdbGLAndon2.SelectedValue = drv("GLAndon2").ToString
            lblBMStatusID.Text = drv("BMStatusID").ToString
            lblbmID.Text = drv("bmID").ToString
            ddlPMCategory.SelectedValue = drv("BMCategoryID").ToString
            tbxLot1.Text = drv("LotNo1").ToString
            tbxLot2.Text = drv("LotNo2").ToString
            tbxLot3.Text = drv("LotNo3").ToString
            tbxLot4.Text = drv("LotNo4").ToString
            tbxWhyCN.Text = drv("WhyCN").ToString()
            tbxHOWCN.Text = drv("HowCN").ToString()
            'tbxWHATCN.Text = drv("WhyCN").ToString()
            If drv("Illustration").ToString() <> "" Then
                txtIllustration.Text = drv("Illustration").ToString()
                imgIllustration.ImageUrl = txtIllustration.Text
            End If

            ddlPrioritization.SelectedValue = drv("Prioritization").ToString()
            ddlTRC.SelectedValue = drv("TRC").ToString()
            ddlAQI.SelectedValue = drv("AQIYN").ToString()
            tbxOtherQuality.Text = drv("OtherQuality").ToString()

            'DETAILS OF PM
            Me.tbxSituation.Text = drv("Situation").ToString
            Me.tbxWhy1.Text = drv("Why1").ToString
            Me.tbxWhy2.Text = drv("Why2").ToString
            Me.tbxWhy3.Text = drv("Why3").ToString
            Me.ddlWhy4.SelectedValue = drv("Why4").ToString

            tbxSummaryBMWhy.Text = ddlWhy4.SelectedItem.Text
            tbxSummaryBM4M.Text = Me.getBMWhyInfo(ddlWhy4.SelectedValue, "BM4M")

            tbxDummyOut.Text = drv("DummyOut").ToString
            tbxDummyIn.Text = drv("DummyIn").ToString
            ddlOccurenceRatePM.Text = drv("OccurenceRatePM").ToString
            tbxOccurenceRatePM1.Text = drv("OccurenceRatePM1").ToString
            tbxOccurenceRatePM2.Text = drv("OccurenceRatePM2").ToString
            ddlOPConfAfterWork.Text = drv("OPConfAfterWork").ToString
            ddlPMConfAfterWork.Text = drv("PMConfAfterWork").ToString
            ddlWorkCheck.Text = drv("WorkCheck").ToString
            tbxWorkCheckBefore.Text = drv("WorkCheckBefore").ToString
            tbxWorkCheckAfter.Text = drv("WorkCheckAfter").ToString
            ddlReOccurenceMode.Text = drv("ReOccurenceMode").ToString
            tbxRoBMTimes.Text = drv("RoBMTimes").ToString
            ddlPMReqInsp.Text = drv("PMReqInsp").ToString
            ddl5SMaintenance.Text = drv("FiveSMaintenance").ToString
            ddlSafetyCheck.Text = drv("SafetyCheck").ToString
            ddlReqToOtherSec.Text = drv("ReqToOtherSec").ToString
            tbxIfYes.Text = drv("IfYes").ToString
            tbxShiftLeader.Text = drv("GLConfirmOPReqDate").ToString
            tbxVeteranPM.Text = drv("EndOfRepair").ToString
            tbxInCharge.Text = drv("EndOfRepair").ToString
            tbxManager.Text = drv("EndBM").ToString
            'ddlOtherUnitCheck.Text = drv("OtherUnitCheck").ToString

            lblTurnover.Text = drv("Turnover").ToString

            If drv("MCStatGood") IsNot DBNull.Value Then
                Me.tbxMCStatGood.Checked = CBool(drv("MCStatGood"))
            End If

            If drv("MCStatNG") IsNot DBNull.Value Then
                Me.tbxMCStatNG.Checked = CBool(drv("MCStatNG"))
            End If

            If drv("MCStatTotal") IsNot DBNull.Value Then
                Me.tbxMCStatTotal.Checked = CBool(drv("MCStatTotal"))
            End If

            Me.SetOtherUnitCheckData(drv("OtherUnitCheck").ToString)
            If drv("PMMiss") IsNot DBNull.Value Then

                Me.chbxPMMiss.Checked = CBool(drv("PMMiss"))
            End If

            lblGLResolvedRemarks.Text = drv("GLResolvedRemarks").ToString
            lblGLResolvedRemarksDate.Text = drv("GLResolvedOPReqDate").ToString
            lblGLResolvedRemarksBy.Text = drv("GLResolvedOPReqBy").ToString

            'Me.rbnDummyInUOM.SelectedValue = drv("DummyInUOM").ToString
            'Me.tbxDummyIn.Text = drv("DummyIn").ToString
            'Me.rbnDummyOutUOM.SelectedValue = drv("DummyInUOM").ToString
            'Me.tbxDummyOut.Text = drv("DummyOut").ToString
            'Me.rbnDroppedWork.SelectedValue = drv("DroppedWork").ToString

            'If drv("DroppedWork").ToString = "With" Then
            '    tbxDroppedWorkBeforePM.Enabled = True
            '    tbxDroppeWorkAfterPM.Enabled = True
            'ElseIf drv("DroppedWork").ToString = "Without" Then
            '    tbxDroppedWorkBeforePM.Text = ""
            '    tbxDroppeWorkAfterPM.Text = ""
            '    tbxDroppedWorkBeforePM.Enabled = False
            '    tbxDroppeWorkAfterPM.Enabled = False
            'End If

            'Me.tbxDroppedWorkBeforePM.Text = drv("DroppedWorkBeforePM").ToString
            'Me.tbxDroppeWorkAfterPM.Text = drv("DroppeWorkAfterPM").ToString

            'Me.tbxItemValueChecked.Text = drv("ItemValueChecked").ToString
            'Me.tbxChangedValueChecked.Text = drv("ChangedValueChecked").ToString

            Me.ddlRPMRelAdj.SelectedValue = drv("RPMRelAdj").ToString

            If drv("RPMRelAdj").ToString = "Yes" Then
                tbxRPMStandard.Enabled = True
                tbxRPMBefore.Enabled = True
                tbxRPMAfter.Enabled = True
            ElseIf drv("RPMRelAdj").ToString = "No" Then
                tbxRPMStandard.Text = ""
                tbxRPMBefore.Text = ""
                tbxRPMAfter.Text = ""
                tbxRPMStandard.Enabled = False
                tbxRPMBefore.Enabled = False
                tbxRPMAfter.Enabled = False
            End If

            Me.tbxRPMStandard.Text = drv("RPMStandard").ToString
            Me.tbxRPMBefore.Text = drv("RPMBefore").ToString
            Me.tbxRPMAfter.Text = drv("RPMAfter").ToString
            Me.rbnInspectionReq.SelectedValue = drv("InspectionReq").ToString
            If drv("InspectionReq").ToString = "Yes" Then
                rblInspResults.Enabled = True
                rblInspResults2.Enabled = True
                tbxInspValue.Enabled = True
                tbxInspValue2.Enabled = True
            ElseIf drv("InspectionReq").ToString = "No" Then
                rblInspResults.Enabled = False
                rblInspResults2.Enabled = False
                tbxInspValue.Enabled = False
                tbxInspValue2.Enabled = False
            End If
            Me.tbxInspQtyNeeded.Text = drv("InspQtyNeeded").ToString
            Me.tbxCheckItem.Text = drv("CheckItem").ToString
            'Me.tbxCheckItem1.Text = drv("CheckItem1").ToString
            'Me.tbxCheckItem2.Text = drv("CheckItem2").ToString
            'Me.tbxCheckItem3.Text = drv("CheckItem3").ToString
            Me.tbxRequesttoPD.Text = drv("RequesttoPD").ToString
            Me.tbxPDConfirmation.Text = drv("PDConfirmation").ToString
            Me.tbxInspValue.Text = drv("InspValue").ToString
            Me.rblInspResults.Text = drv("InspResults").ToString
            Me.tbxInspValue2.Text = drv("InspValue2").ToString
            Me.rblInspResults2.Text = drv("InspResults2").ToString

            Me.tbxInspResults.Text = drv("InspectionResults").ToString
            Me.tbxPDTreatmentIncharge.Text = drv("PDTreatmentIncharge").ToString

            'Treatment and Countermeasure
            Me.tbxTreatment1.Text = drv("Treatment1").ToString
            If Me.tbxTreatment1.Text = "" Then
                Me.tbxTreatment1.Enabled = True
            Else
                Me.tbxTreatment1.Enabled = False
            End If
            Me.tbxTreatment2.Text = drv("Treatment2").ToString
            If Me.tbxTreatment2.Text = "" Then
                Me.tbxTreatment2.Enabled = True
            Else
                Me.tbxTreatment2.Enabled = False
            End If
            Me.tbxTreatment3.Text = drv("Treatment3").ToString
            If Me.tbxTreatment3.Text = "" Then
                Me.tbxTreatment3.Enabled = True
            Else
                Me.tbxTreatment3.Enabled = False
            End If
            Me.tbxTreatment4.Text = drv("Treatment4").ToString
            If Me.tbxTreatment4.Text = "" Then
                Me.tbxTreatment4.Enabled = True
            Else
                Me.tbxTreatment4.Enabled = False
            End If
            Me.tbxTreatment5.Text = drv("Treatment5").ToString
            If Me.tbxTreatment5.Text = "" Then
                Me.tbxTreatment5.Enabled = True
            Else
                Me.tbxTreatment5.Enabled = False
            End If
            Me.tbxTreatment6.Text = drv("Treatment6").ToString
            If Me.tbxTreatment6.Text = "" Then
                Me.tbxTreatment6.Enabled = True
            Else
                Me.tbxTreatment6.Enabled = False
            End If
            Me.tbxTreatment7.Text = drv("Treatment7").ToString
            If Me.tbxTreatment7.Text = "" Then
                Me.tbxTreatment7.Enabled = True
            Else
                Me.tbxTreatment7.Enabled = False
            End If
            Me.tbxTreatment8.Text = drv("Treatment8").ToString
            If Me.tbxTreatment8.Text = "" Then
                Me.tbxTreatment8.Enabled = True
            Else
                Me.tbxTreatment8.Enabled = False
            End If
            Me.tbxTreatment9.Text = drv("Treatment9").ToString
            If Me.tbxTreatment9.Text = "" Then
                Me.tbxTreatment9.Enabled = True
            Else
                Me.tbxTreatment9.Enabled = False
            End If
            Me.tbxTreatment10.Text = drv("Treatment10").ToString
            If Me.tbxTreatment10.Text = "" Then
                Me.tbxTreatment10.Enabled = True
            Else
                Me.tbxTreatment10.Enabled = False
            End If
            Me.tbxTreatment11.Text = drv("Treatment11").ToString
            If Me.tbxTreatment11.Text = "" Then
                Me.tbxTreatment11.Enabled = True
            Else
                Me.tbxTreatment11.Enabled = False
            End If
            Me.tbxTreatment12.Text = drv("Treatment12").ToString
            If Me.tbxTreatment12.Text = "" Then
                Me.tbxTreatment12.Enabled = True
            Else
                Me.tbxTreatment12.Enabled = False
            End If
            Me.tbxTreatment13.Text = drv("Treatment13").ToString
            If Me.tbxTreatment13.Text = "" Then
                Me.tbxTreatment13.Enabled = True
            Else
                Me.tbxTreatment13.Enabled = False
            End If
            Me.tbxTreatment14.Text = drv("Treatment14").ToString
            If Me.tbxTreatment14.Text = "" Then
                Me.tbxTreatment14.Enabled = True
            Else
                Me.tbxTreatment14.Enabled = False
            End If
            Me.tbxTreatmentBefore1.Text = drv("TreatmentBefore1").ToString
            If Me.tbxTreatmentBefore1.Text = "" Then
                Me.tbxTreatmentBefore1.Enabled = True
            Else
                Me.tbxTreatmentBefore1.Enabled = False
            End If
            Me.tbxTreatmentBefore2.Text = drv("TreatmentBefore2").ToString
            If Me.tbxTreatmentBefore2.Text = "" Then
                Me.tbxTreatmentBefore2.Enabled = True
            Else
                Me.tbxTreatmentBefore2.Enabled = False
            End If
            Me.tbxTreatmentBefore3.Text = drv("TreatmentBefore3").ToString
            If Me.tbxTreatmentBefore3.Text = "" Then
                Me.tbxTreatmentBefore3.Enabled = True
            Else
                Me.tbxTreatmentBefore3.Enabled = False
            End If
            Me.tbxTreatmentBefore4.Text = drv("TreatmentBefore4").ToString
            If Me.tbxTreatmentBefore4.Text = "" Then
                Me.tbxTreatmentBefore4.Enabled = True
            Else
                Me.tbxTreatmentBefore4.Enabled = False
            End If
            Me.tbxTreatmentBefore5.Text = drv("TreatmentBefore5").ToString
            If Me.tbxTreatmentBefore5.Text = "" Then
                Me.tbxTreatmentBefore5.Enabled = True
            Else
                Me.tbxTreatmentBefore5.Enabled = False
            End If
            Me.tbxTreatmentBefore6.Text = drv("TreatmentBefore6").ToString
            If Me.tbxTreatmentBefore6.Text = "" Then
                Me.tbxTreatmentBefore6.Enabled = True
            Else
                Me.tbxTreatmentBefore6.Enabled = False
            End If
            Me.tbxTreatmentBefore7.Text = drv("TreatmentBefore7").ToString
            If Me.tbxTreatmentBefore7.Text = "" Then
                Me.tbxTreatmentBefore7.Enabled = True
            Else
                Me.tbxTreatmentBefore7.Enabled = False
            End If
            Me.tbxTreatmentBefore8.Text = drv("TreatmentBefore8").ToString
            If Me.tbxTreatmentBefore8.Text = "" Then
                Me.tbxTreatmentBefore8.Enabled = True
            Else
                Me.tbxTreatmentBefore8.Enabled = False
            End If
            Me.tbxTreatmentBefore9.Text = drv("TreatmentBefore9").ToString
            If Me.tbxTreatmentBefore9.Text = "" Then
                Me.tbxTreatmentBefore9.Enabled = True
            Else
                Me.tbxTreatmentBefore9.Enabled = False
            End If
            Me.tbxTreatmentBefore10.Text = drv("TreatmentBefore10").ToString
            If Me.tbxTreatmentBefore10.Text = "" Then
                Me.tbxTreatmentBefore10.Enabled = True
            Else
                Me.tbxTreatmentBefore10.Enabled = False
            End If
            Me.tbxTreatmentBefore11.Text = drv("TreatmentBefore11").ToString
            If Me.tbxTreatmentBefore11.Text = "" Then
                Me.tbxTreatmentBefore11.Enabled = True
            Else
                Me.tbxTreatmentBefore11.Enabled = False
            End If
            Me.tbxTreatmentBefore12.Text = drv("TreatmentBefore12").ToString
            If Me.tbxTreatmentBefore12.Text = "" Then
                Me.tbxTreatmentBefore12.Enabled = True
            Else
                Me.tbxTreatmentBefore12.Enabled = False
            End If
            Me.tbxTreatmentBefore13.Text = drv("TreatmentBefore13").ToString
            If Me.tbxTreatmentBefore13.Text = "" Then
                Me.tbxTreatmentBefore13.Enabled = True
            Else
                Me.tbxTreatmentBefore13.Enabled = False
            End If
            Me.tbxTreatmentBefore14.Text = drv("TreatmentBefore14").ToString
            If Me.tbxTreatmentBefore14.Text = "" Then
                Me.tbxTreatmentBefore14.Enabled = True
            Else
                Me.tbxTreatmentBefore14.Enabled = False
            End If
            Me.tbxTreatmentAfter1.Text = drv("TreatmentAfter1").ToString
            If Me.tbxTreatmentAfter1.Text = "" Then
                Me.tbxTreatmentAfter1.Enabled = True
            Else
                Me.tbxTreatmentAfter1.Enabled = False
            End If
            Me.tbxTreatmentAfter2.Text = drv("TreatmentAfter2").ToString
            If Me.tbxTreatmentAfter2.Text = "" Then
                Me.tbxTreatmentAfter2.Enabled = True
            Else
                Me.tbxTreatmentAfter2.Enabled = False
            End If
            Me.tbxTreatmentAfter3.Text = drv("TreatmentAfter3").ToString
            If Me.tbxTreatmentAfter3.Text = "" Then
                Me.tbxTreatmentAfter3.Enabled = True
            Else
                Me.tbxTreatmentAfter3.Enabled = False
            End If
            Me.tbxTreatmentAfter4.Text = drv("TreatmentAfter4").ToString
            If Me.tbxTreatmentAfter4.Text = "" Then
                Me.tbxTreatmentAfter4.Enabled = True
            Else
                Me.tbxTreatmentAfter4.Enabled = False
            End If
            Me.tbxTreatmentAfter5.Text = drv("TreatmentAfter5").ToString
            If Me.tbxTreatmentAfter5.Text = "" Then
                Me.tbxTreatmentAfter5.Enabled = True
            Else
                Me.tbxTreatmentAfter5.Enabled = False
            End If
            Me.tbxTreatmentAfter6.Text = drv("TreatmentAfter6").ToString
            If Me.tbxTreatmentAfter6.Text = "" Then
                Me.tbxTreatmentAfter6.Enabled = True
            Else
                Me.tbxTreatmentAfter6.Enabled = False
            End If
            Me.tbxTreatmentAfter7.Text = drv("TreatmentAfter7").ToString
            If Me.tbxTreatmentAfter7.Text = "" Then
                Me.tbxTreatmentAfter7.Enabled = True
            Else
                Me.tbxTreatmentAfter7.Enabled = False
            End If
            Me.tbxTreatmentAfter8.Text = drv("TreatmentAfter8").ToString
            If Me.tbxTreatmentAfter8.Text = "" Then
                Me.tbxTreatmentAfter8.Enabled = True
            Else
                Me.tbxTreatmentAfter8.Enabled = False
            End If
            Me.tbxTreatmentAfter9.Text = drv("TreatmentAfter9").ToString
            If Me.tbxTreatmentAfter9.Text = "" Then
                Me.tbxTreatmentAfter9.Enabled = True
            Else
                Me.tbxTreatmentAfter9.Enabled = False
            End If
            Me.tbxTreatmentAfter10.Text = drv("TreatmentAfter10").ToString
            If Me.tbxTreatmentAfter10.Text = "" Then
                Me.tbxTreatmentAfter10.Enabled = True
            Else
                Me.tbxTreatmentAfter10.Enabled = False
            End If
            Me.tbxTreatmentAfter11.Text = drv("TreatmentAfter11").ToString
            If Me.tbxTreatmentAfter11.Text = "" Then
                Me.tbxTreatmentAfter11.Enabled = True
            Else
                Me.tbxTreatmentAfter11.Enabled = False
            End If
            Me.tbxTreatmentAfter12.Text = drv("TreatmentAfter12").ToString
            If Me.tbxTreatmentAfter12.Text = "" Then
                Me.tbxTreatmentAfter12.Enabled = True
            Else
                Me.tbxTreatmentAfter12.Enabled = False
            End If
            Me.tbxTreatmentAfter13.Text = drv("TreatmentAfter13").ToString
            If Me.tbxTreatmentAfter13.Text = "" Then
                Me.tbxTreatmentAfter13.Enabled = True
            Else
                Me.tbxTreatmentAfter13.Enabled = False
            End If
            Me.tbxTreatmentAfter14.Text = drv("TreatmentAfter14").ToString
            If Me.tbxTreatmentAfter14.Text = "" Then
                Me.tbxTreatmentAfter14.Enabled = True
            Else
                Me.tbxTreatmentAfter14.Enabled = False
            End If
            Me.tbxTreatmentBy1.Text = drv("TreatmentBy1").ToString
            Me.tbxTreatmentBy2.Text = drv("TreatmentBy2").ToString
            Me.tbxTreatmentBy3.Text = drv("TreatmentBy3").ToString
            Me.tbxTreatmentBy4.Text = drv("TreatmentBy4").ToString
            Me.tbxTreatmentBy5.Text = drv("TreatmentBy5").ToString
            Me.tbxTreatmentBy6.Text = drv("TreatmentBy6").ToString
            Me.tbxTreatmentBy7.Text = drv("TreatmentBy7").ToString
            Me.tbxTreatmentBy8.Text = drv("TreatmentBy8").ToString
            Me.tbxTreatmentBy9.Text = drv("TreatmentBy9").ToString
            Me.tbxTreatmentBy10.Text = drv("TreatmentBy10").ToString
            Me.tbxTreatmentBy11.Text = drv("TreatmentBy11").ToString
            Me.tbxTreatmentBy12.Text = drv("TreatmentBy12").ToString
            Me.tbxTreatmentBy13.Text = drv("TreatmentBy13").ToString
            Me.tbxTreatmentBy14.Text = drv("TreatmentBy14").ToString
            Me.tbxTreatmentDate1.Text = drv("TreatmentDate1").ToString
            Me.tbxTreatmentDate2.Text = drv("TreatmentDate2").ToString
            Me.tbxTreatmentDate3.Text = drv("TreatmentDate3").ToString
            Me.tbxTreatmentDate4.Text = drv("TreatmentDate4").ToString
            Me.tbxTreatmentDate5.Text = drv("TreatmentDate5").ToString
            Me.tbxTreatmentDate6.Text = drv("TreatmentDate6").ToString
            Me.tbxTreatmentDate7.Text = drv("TreatmentDate7").ToString
            Me.tbxTreatmentDate8.Text = drv("TreatmentDate8").ToString
            Me.tbxTreatmentDate9.Text = drv("TreatmentDate9").ToString
            Me.tbxTreatmentDate10.Text = drv("TreatmentDate10").ToString
            Me.tbxTreatmentDate11.Text = drv("TreatmentDate11").ToString
            Me.tbxTreatmentDate12.Text = drv("TreatmentDate12").ToString
            Me.tbxTreatmentDate13.Text = drv("TreatmentDate13").ToString
            Me.tbxTreatmentDate14.Text = drv("TreatmentDate14").ToString
            Me.tbxMajorTreatment.Text = drv("MajorTreatment").ToString
            Me.tbxConditionAfterAdj.Text = drv("ConditionAfterAdj").ToString
            Me.tbxConditionAfterAdjMin.Text = drv("ConditionAfterAdjMin").ToString
            Me.tbxConditionAfterAdjMax.Text = drv("ConditionAfterAdjMax").ToString

            Me.tbxConBeforeAfterAdjItem1.Text = drv("ConBeforeAfterAdjItem1").ToString
            Me.tbxConBeforeAfterAdjValue1.Text = drv("ConBeforeAfterAdjValue1").ToString
            Me.tbxConBeforeAfterAdjItem2.Text = drv("ConBeforeAfterAdjItem2").ToString
            Me.tbxConBeforeAfterAdjValue2.Text = drv("ConBeforeAfterAdjValue2").ToString
            Me.tbxConBeforeAfterAdjItem3.Text = drv("ConBeforeAfterAdjItem3").ToString
            Me.tbxConBeforeAfterAdjValue3.Text = drv("ConBeforeAfterAdjValue3").ToString
            Me.tbxConBeforeAfterAdjItem4.Text = drv("ConBeforeAfterAdjItem1").ToString
            Me.tbxConBeforeAfterAdjValue4.Text = drv("ConBeforeAfterAdjValue4").ToString
            Me.tbxConBeforeAfterAdjItem5.Text = drv("ConBeforeAfterAdjItem2").ToString
            Me.tbxConBeforeAfterAdjValue5.Text = drv("ConBeforeAfterAdjValue5").ToString
            Me.tbxConBeforeAfterAdjItem6.Text = drv("ConBeforeAfterAdjItem3").ToString
            Me.tbxConBeforeAfterAdjValue6.Text = drv("ConBeforeAfterAdjValue6").ToString

            'Replace Parts
            'Me.ddlICSocketUsed.SelectedValue = drv("ICSocketUsed").ToString
            'Me.ddlICSocketReplaced.SelectedValue = drv("ICSocketReplaced").ToString
            'Me.ddlLeadClamperUsed.SelectedValue = drv("LeadClamperUsed").ToString
            'Me.ddlLeadClamperReplaced.SelectedValue = drv("LeadClamperReplaced").ToString
            'Me.ddlPositioningBlockUsed.SelectedValue = drv("PositioningBlockUsed").ToString
            'Me.ddlPositioningBlockReplaced.SelectedValue = drv("PositioningBlockReplaced").ToString
            'Me.ddlChuckPressBarUsed.SelectedValue = drv("ChuckPressBarUsed").ToString
            'Me.ddlChuckPressBarReplaced.SelectedValue = drv("ChuckPressBarReplaced").ToString
            'Me.ddlFlangeUsed.SelectedValue = drv("ColletUsed").ToString
            'Me.ddlFlangeReplaced.SelectedValue = drv("ColletReplaced").ToString
            'Me.ddlColletAdherePadUsed.SelectedValue = drv("PositionerBlockUsed").ToString
            'Me.ddlColletAdherePadReplaced.SelectedValue = drv("PositionerBlockReplaced").ToString
            'Me.ddlChuckTJigTUsed.SelectedValue = drv("WorkPusherUsed").ToString
            'Me.ddlChuckTJigTReplaced.SelectedValue = drv("WorkPusherReplaced").ToString
            'Me.ddlWorkFailUsed.SelectedValue = drv("WorkFailUsed").ToString
            'Me.ddlWorkFailReplaced.SelectedValue = drv("WorkFailReplaced").ToString
            'Me.ddlWorkGuideUsed.SelectedValue = drv("WorkGuideUsed").ToString
            'Me.ddlWorkGuideReplaced.SelectedValue = drv("WorkGuideReplaced").ToString
            'Me.ddlUnloadShooterUsed.SelectedValue = drv("UnloadShooterUsed").ToString
            'Me.ddlUnloadShooterReplaced.SelectedValue = drv("UnloadShooterReplaced").ToString
            'Me.ddlShooterCoverUsed.SelectedValue = drv("ShooterCoverUsed").ToString
            'Me.ddlShooterCoverReplaced.SelectedValue = drv("ShooterCoverReplaced").ToString
            'Me.ddlEscapeShooterUsed.SelectedValue = drv("EscapeShooterUsed").ToString
            'Me.ddlEscapeShooterReplaced.SelectedValue = drv("EscapeShooterReplaced").ToString
            'Me.ddlDambarPusherPinUsed.SelectedValue = drv("DambarPusherPinUsed").ToString
            'Me.ddlDambarPusherPinReplaced.SelectedValue = drv("DambarPusherPinReplaced").ToString
            'Me.ddlBuruiPusherShooterUsed.SelectedValue = drv("BuruiPusherShooterUsed").ToString
            'Me.ddlBuruiPusherShooterReplaced.SelectedValue = drv("BuruiPusherShooterReplaced").ToString
            'Me.ddlBunruiPusherUsed.SelectedValue = drv("BunruiPusherUsed").ToString
            'Me.ddlBunruiPusherReplaced.SelectedValue = drv("BunruiPusherReplaced").ToString

            Me.tbxChangePartsName1.Text = drv("ChangePartsName1").ToString
            Me.tbxChangePartsName2.Text = drv("ChangePartsName2").ToString
            Me.tbxChangePartsName3.Text = drv("ChangePartsName3").ToString
            Me.tbxChangePartsName4.Text = drv("ChangePartsName4").ToString
            Me.tbxChangePartsName5.Text = drv("ChangePartsName5").ToString
            Me.tbxChangePartsType1.Text = drv("ChangePartsType1").ToString
            Me.tbxChangePartsType2.Text = drv("ChangePartsType2").ToString
            Me.tbxChangePartsType3.Text = drv("ChangePartsType3").ToString
            Me.tbxChangePartsType4.Text = drv("ChangePartsType4").ToString
            Me.tbxChangePartsType5.Text = drv("ChangePartsType5").ToString
            Me.tbxChangePartsQty1.Text = drv("ChangePartsQty1").ToString
            Me.tbxChangePartsQty2.Text = drv("ChangePartsQty2").ToString
            Me.tbxChangePartsQty3.Text = drv("ChangePartsQty3").ToString
            Me.tbxChangePartsQty4.Text = drv("ChangePartsQty4").ToString
            Me.tbxChangePartsQty5.Text = drv("ChangePartsQty5").ToString
            Me.rblChangePartsNewReworked1.SelectedValue = If(drv("ChangePartsName1").ToString IsNot "", drv("ChangePartsNewReworked1").ToString, "0")
            Me.rblChangePartsNewReworked2.SelectedValue = If(drv("ChangePartsName2").ToString IsNot "", drv("ChangePartsNewReworked2").ToString, "0")
            Me.rblChangePartsNewReworked3.SelectedValue = If(drv("ChangePartsName3").ToString IsNot "", drv("ChangePartsNewReworked3").ToString, "0")
            Me.rblChangePartsNewReworked4.SelectedValue = If(drv("ChangePartsName4").ToString IsNot "", drv("ChangePartsNewReworked4").ToString, "0")
            Me.rblChangePartsNewReworked5.SelectedValue = If(drv("ChangePartsName5").ToString IsNot "", drv("ChangePartsNewReworked5").ToString, "0")
            Me.rblChangePartsInsNewReworked1.SelectedValue = If(drv("ChangePartsName1").ToString IsNot "", drv("ChangePartsInsNewReworked1").ToString, "0")
            Me.rblChangePartsInsNewReworked2.SelectedValue = If(drv("ChangePartsName2").ToString IsNot "", drv("ChangePartsInsNewReworked2").ToString, "0")
            Me.rblChangePartsInsNewReworked3.SelectedValue = If(drv("ChangePartsName3").ToString IsNot "", drv("ChangePartsInsNewReworked3").ToString, "0")
            Me.rblChangePartsInsNewReworked4.SelectedValue = If(drv("ChangePartsName4").ToString IsNot "", drv("ChangePartsInsNewReworked4").ToString, "0")
            Me.rblChangePartsInsNewReworked5.SelectedValue = If(drv("ChangePartsName5").ToString IsNot "", drv("ChangePartsInsNewReworked5").ToString, "0")
            Me.tbxChangePartsDate1.Text = If(drv("ChangePartsDate1").ToString = "", String.Empty, CDate(drv("ChangePartsDate1").ToString).ToShortDateString)
            Me.tbxChangePartsDate2.Text = If(drv("ChangePartsDate2").ToString = "", String.Empty, CDate(drv("ChangePartsDate2").ToString).ToShortDateString)
            Me.tbxChangePartsDate3.Text = If(drv("ChangePartsDate3").ToString = "", String.Empty, CDate(drv("ChangePartsDate3").ToString).ToShortDateString)
            Me.tbxChangePartsDate4.Text = If(drv("ChangePartsDate4").ToString = "", String.Empty, CDate(drv("ChangePartsDate4").ToString).ToShortDateString)
            Me.tbxChangePartsDate5.Text = If(drv("ChangePartsDate5").ToString = "", String.Empty, CDate(drv("ChangePartsDate5").ToString).ToShortDateString)
            Me.tbxChangePartsMonths1.Text = drv("ChangePartsMonthDay1").ToString
            Me.tbxChangePartsMonths2.Text = drv("ChangePartsMonthDay2").ToString
            Me.tbxChangePartsMonths3.Text = drv("ChangePartsMonthDay3").ToString
            Me.tbxChangePartsMonths4.Text = drv("ChangePartsMonthDay4").ToString
            Me.tbxChangePartsMonths5.Text = drv("ChangePartsMonthDay5").ToString


            Me.ddlPkgDevFixed.SelectedValue = drv("PkgDevFixed").ToString
            Me.ddlPartsRepCommon.SelectedValue = drv("PartsRepCommon").ToString
            Me.ddlSetSTDCommon.SelectedValue = drv("SetSTDCommon").ToString

            Me.tbxPKGDev1A.Text = drv("PKGDev1A").ToString
            Me.tbxPKGDev1B.Text = drv("PKGDev1B").ToString
            Me.tbxPKGDev2A.Text = drv("PKGDev2A").ToString
            Me.tbxPKGDev2B.Text = drv("PKGDev2B").ToString
            Me.tbxPKGDev3A.Text = drv("PKGDev3A").ToString
            Me.tbxPKGDev3B.Text = drv("PKGDev3B").ToString
            Me.tbxPKGDev4A.Text = drv("PKGDev4A").ToString
            Me.tbxPKGDev4B.Text = drv("PKGDev4B").ToString
            Me.tbxPKGDev5A.Text = drv("PKGDev5A").ToString
            Me.tbxPKGDev5B.Text = drv("PKGDev5B").ToString

            'Quality Confirmation
            Me.tbxLotNoReqForInsp.Text = drv("LotNoForInspection").ToString
            Me.tbxDeviceforInspection.Text = drv("DeviceforInspection").ToString
            Me.SetQCData(drv("QCData").ToString)



            'Summary
            Me.SetCPData(drv("CPData").ToString)
            Me.tbxCurrentPM.Text = drv("PMConfirmGLOPReqBy").ToString

            If drv("BMCategoryID").ToString() <> "0" Then
                Me.ddlPMCategory.SelectedValue = drv("BMCategoryID").ToString()
            End If

            Me.tbxBMCase.Text = drv("BMCase").ToString

            Me.ddlBMContentID.SelectedValue = drv("BMContentID").ToString
            If drv("BMUnitID").ToString = "0" Then
                Me.ddlBMUnitID.SelectedValue = drv("OPBMUnitID").ToString
            Else
                Me.ddlBMUnitID.SelectedValue = drv("BMUnitID").ToString
            End If
            Me.ddlBMPointID.SelectedValue = drv("BMPointID").ToString
            Me.ddlBMWorkContentID.SelectedValue = drv("BMWorkContentID").ToString
            Me.ddlBMCauseID.SelectedValue = drv("BMCauseID").ToString
            Me.ddlPrevMeasureID.SelectedValue = drv("PrevMeasureID").ToString
            Me.ddlI4MID.SelectedValue = drv("I4MID").ToString
            'Me.rdbPMAndon.SelectedValue = drv("PMAndon").ToString
            Me.ddlPMRemarks.SelectedValue = drv("PMRemarks").ToString

            'Machine history
            LoadBMList(drv("MCNo").ToString)

            'Accreditor
            lblLOTNo.Text = drv("LOTNO").ToString
            lblDeviceName.Text = drv("DeviceName").ToString
            lblPkgName.Text = drv("PkgName").ToString
            lblMCNo.Text = drv("MCNo").ToString
            lblOccurrenceDate.Text = drv("OccurrenceDate").ToString
            lblRequestedBy.Text = drv("RequestedBy").ToString
            lblMCLocation.Text = drv("MCLocation").ToString
            lblMCType.Text = drv("MCType").ToString

            ddlAccreditorI4MID.SelectedValue = drv("AccreditorI4MID").ToString
            tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlWhy4.SelectedValue, "BM4M")

            tbxAccreditorRemarks.Text = drv("AccreditorRemarks").ToString
            tbxAccreditorPMReply.Text = drv("AccreditorPMReply").ToString

            If drv("BMStatusID").ToString = "30" Then
                If drv("GLConfirmOPReqReason").ToString <> "" Then
                    lblInvalidRemarks.Text = drv("GLConfirmOPReqReason").ToString
                    lblInvalidValidatedBy.Text = drv("GLConfirmOPReqBy").ToString
                    lblInvalidDate.Text = drv("GLConfirmOPReqDate").ToString
                End If
                If drv("PMConfirmGLOPReason").ToString <> "" Then
                    lblInvalidRemarks.Text = drv("PMConfirmGLOPReason").ToString
                    lblInvalidValidatedBy.Text = drv("PMConfirmGLOPReqBy").ToString
                    lblInvalidDate.Text = drv("PMConfirmGLOPReqDate").ToString
                End If

            End If
            'Evidence Making
            LoadEvidenceMaking(drv("bmID").ToString)
            If isOCAPExist(drv("BMCaseID").ToString) = True Then
                'OCAP
                LoadOCAP(drv("BMCaseID").ToString)
                Me.tpOcap.Visible = True

                SetOCAPData(drv("OCAPData").ToString)

            Else
                Me.tpOcap.Visible = False
            End If

            If isTSCExist(drv("BMCaseID").ToString) = True Then
                LoadTSC(drv("BMCaseID").ToString)
                tpTSC.Visible = True

                If Not drv("TSCData").ToString() = "" Then
                    SetTSCData(drv("TSCData").ToString)
                End If
            Else
                tpTSC.Visible = False
            End If

            If drv("BMStatusID").ToString = "14" Then
                Me.ddlAcceditorBMCategory.SelectedValue = drv("AcredPMCategoryID").ToString
                Me.tbxAccreditorBMCategory.Text = Me.ddlPMCategory.SelectedItem.Text
                Me.ddlAccBMContentID.SelectedValue = drv("AcredBMContentID").ToString
                Me.tbxAccBMContentID.Text = Me.ddlBMContentID.SelectedItem.Text
                Me.ddlAccRequestItem.SelectedValue = drv("AcredBMCaseID").ToString
                Me.tbxAccRequestItem.Text = Me.ddlRequestItem.SelectedItem.Text
                Me.ddlACCBMUnitID.SelectedValue = drv("AcredBMMCUnitID").ToString
                Me.tbxACCBMUnitID.Text = Me.ddlBMUnitID.SelectedItem.Text
                Me.ddlBMUnitSpciID.SelectedValue = drv("AcredBMMCUnitSpeciID").ToString
                Me.tbxBMUnitSpciID.Text = "N/A"
                Me.ddlBMACCPointID.SelectedValue = drv("AcredBMPointID").ToString
                Me.tbxBMACCPointID.Text = Me.ddlBMPointID.SelectedItem.Text
                Me.ddlBMACCWorkContentID.SelectedValue = drv("AcredBMWorkContentID").ToString
                Me.tbxBMACCWorkContentID.Text = Me.ddlBMWorkContentID.SelectedItem.Text
                Me.ddlBMACCCauseID.SelectedValue = drv("AcredBMCauseID").ToString
                Me.tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlBMACCCauseID.SelectedValue, "BM4M")
                Me.tbxBMACCCauseID.Text = Me.tbxSummaryBMWhy.Text
                Me.ddlBMACCCauseSpeciID.SelectedValue = drv("AcredBMCauseSpeciID").ToString
                Me.tbxBMACCCauseSpeciID.Text = "N/A"
                'Me.ddlACCPrevMeasureID.SelectedValue = drv("AcredPREVMeasureID").ToString
                'Me.tbxACCPrevMeasureID.Text = Me.ddlPrevMeasureID.SelectedItem.Text
                Me.ddlAcredINSPN.SelectedValue = drv("AcredINSPN").ToString
                Me.ddlBMINSPN.SelectedValue = drv("BMINSPN").ToString
                Me.tbxACCbmID.Text = "N/A"
                Me.tbxAcredINSPN.Text = drv("BMINSPN").ToString
            Else
                Me.ddlAccBMContentID.SelectedValue = drv("BMContentID").ToString
                Me.ddlACCBMUnitID.SelectedValue = drv("BMUnitID").ToString
                Me.ddlBMACCPointID.SelectedValue = drv("BMPointID").ToString
                Me.ddlBMACCCauseID.SelectedValue = drv("Why4").ToString
                Me.tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlBMACCCauseID.SelectedValue, "BM4M")
                Me.tbxBMACCCauseID.Text = Me.tbxSummaryBMWhy.Text
                'Me.ddlACCPrevMeasureID.SelectedValue = drv("PrevMeasureID").ToString
                Me.ddlAcceditorBMCategory.SelectedValue = drv("PMCategoryID")
                Me.ddlBMACCWorkContentID.SelectedValue = drv("BMWorkContentID").ToString
                Me.ddlAccRequestItem.SelectedValue = drv("BMCaseID").ToString
                Me.ddlAcredINSPN.SelectedValue = drv("BMINSPN").ToString
                Me.ddlBMINSPN.SelectedValue = drv("BMINSPN").ToString

                Me.tbxAccreditorBMCategory.Text = Me.ddlPMCategory.SelectedItem.Text
                Me.tbxAccBMContentID.Text = Me.ddlBMContentID.SelectedItem.Text
                Me.tbxAccRequestItem.Text = Me.ddlRequestItem.SelectedItem.Text
                Me.tbxACCBMUnitID.Text = Me.ddlBMUnitID.SelectedItem.Text
                Me.tbxBMUnitSpciID.Text = "N/A"
                Me.tbxBMACCPointID.Text = Me.ddlBMPointID.SelectedItem.Text
                Me.tbxBMACCWorkContentID.Text = Me.ddlBMWorkContentID.SelectedItem.Text
                Me.tbxBMACCCauseSpeciID.Text = "N/A"
                'Me.tbxACCPrevMeasureID.Text = Me.ddlPrevMeasureID.SelectedItem.Text
                Me.tbxACCbmID.Text = "N/A"
                Me.tbxAcredINSPN.Text = drv("BMINSPN").ToString

            End If

            If drv("isNotQuality1").ToString = "Yes" Then
                Me.isNotQuality1.Checked = True
                isNotQualityFound.Text = "1"
            Else
                Me.isNotQuality1.Checked = False
                isNotQualityFound.Text = ""
                If ddlQCDataBefore1.SelectedValue <> "0" Or ddlQCDataBefore2.SelectedValue <> "0" Or ddlQCDataBefore3.SelectedValue <> "0" Or ddlQCDataBefore4.SelectedValue <> "0" Or ddlQCDataBefore5.SelectedValue <> "0" Or ddlQCDataBefore6.SelectedValue <> "0" Or ddlQCDataBefore7.SelectedValue <> "0" Or ddlQCDataBefore8.SelectedValue <> "0" Or ddlQCDataBefore9.SelectedValue <> "0" Then
                    isNotQualityFound.Text = "1"
                End If
            End If

            If drv("isNotQuality2").ToString = "Yes" Then
                Me.isNotQuality2.Checked = True
                isNotQualityFound2.Text = "1"
            Else
                Me.isNotQuality2.Checked = False
                isNotQualityFound2.Text = ""
                If ddlQCDataAfter1.SelectedValue <> "0" Or ddlQCDataAfter2.SelectedValue <> "0" Or ddlQCDataAfter3.SelectedValue <> "0" Or ddlQCDataAfter4.SelectedValue <> "0" Or ddlQCDataAfter5.SelectedValue <> "0" Or ddlQCDataAfter6.SelectedValue <> "0" Or ddlQCDataAfter7.SelectedValue <> "0" Or ddlQCDataAfter8.SelectedValue <> "0" Or ddlQCDataAfter9.SelectedValue <> "0" Then
                    isNotQualityFound2.Text = "1"
                End If
            End If

            If drv("isNotQuality3").ToString = "Yes" Then
                Me.isNotQuality3.Checked = True
                isNotQualityFound3.Text = "1"
            Else
                Me.isNotQuality3.Checked = False
                isNotQualityFound3.Text = ""
                If ddlQCDataQuality1.SelectedValue <> "0" Or ddlQCDataQuality2.SelectedValue <> "0" Or ddlQCDataQuality3.SelectedValue <> "0" Or ddlQCDataQuality4.SelectedValue <> "0" Or ddlQCDataQuality5.SelectedValue <> "0" Or ddlQCDataQuality6.SelectedValue <> "0" Or ddlQCDataQuality7.SelectedValue <> "0" Or ddlQCDataQuality8.SelectedValue <> "0" Or ddlQCDataQuality9.SelectedValue <> "0" Then
                    isNotQualityFound3.Text = "1"
                End If
            End If


            getEMInfo(lblbmID.Text)

            tbxIsHandlingBM.Text = getEMPOngoingBM()

            lblLastBMContinue.Text = drv("LastBMContinue").ToString
            lblLastBMStop.Text = drv("LastBMStop").ToString
            lblbmIDONHOLD.Text = getEMPOngoingBMID()
            lblTotalStopTime.Text = drv("TotalStopTime").ToString


        Next

        'Destroy session
        'Session.RemoveAll()

    End Sub


    Protected Sub btnGLConf_Click(sender As Object, e As EventArgs) Handles btnGLConf.Click

        Dim _ID As Integer = 0
        Dim _occDate As DateTime

        'Page.Validate()
        Me.FailureText.Text = ""
        'If Page.IsValid = True Then

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPMRequest", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("SubProcessID", ddlSubProcess.SelectedValue)
                oCmd.Parameters.AddWithValue("PMCategoryID", ddlBMCategory.SelectedValue)
                oCmd.Parameters.AddWithValue("MCNo", ddlMCNo.SelectedItem.Text)
                oCmd.Parameters.AddWithValue("MCStatus", ddlMCStatus.SelectedValue)
                oCmd.Parameters.AddWithValue("MCType", tbxMCType.Text)
                oCmd.Parameters.AddWithValue("OPBMUnitID", DDLOPBMUnitID.SelectedValue)
                oCmd.Parameters.AddWithValue("RequestItem", ddlRequestItem.SelectedItem.Text)
                'PES-Migs For BM reference 
                _occDate = DateTime.Now
                oCmd.Parameters.AddWithValue("OccurrenceDate", _occDate)
                oCmd.Parameters.AddWithValue("NGDetectionCircumtances", ddlNGDetectionCircumtances.Text)

                'If (isOCAPExist(ddlRequestItem.SelectedValue)) Then
                ' oCmd.Parameters.AddWithValue("RequestContent", tbxRequestContent.Text & Environment.NewLine & GetOCAPDATAAbnormal())
                'Else
                oCmd.Parameters.AddWithValue("RequestContent", "") 'tbxRequestContent.Text)
                'End If
                oCmd.Parameters.AddWithValue("OccurrenceFreq", tbxOccurrenceFreq.Text)
                oCmd.Parameters.AddWithValue("OccurrenceFreqQuantity", tbxOccurrenceFreqQty.Text)
                oCmd.Parameters.AddWithValue("OccurrenceFreqLotFrame", tbxOccurrenceFreqLotFrame.Text)
                oCmd.Parameters.AddWithValue("AQI", rdbAQI.SelectedValue)
                oCmd.Parameters.AddWithValue("Andon", rdbAndon.SelectedValue)
                oCmd.Parameters.AddWithValue("TimeOfRequest", DateTime.Now)
                oCmd.Parameters.AddWithValue("RequestedBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("BMStatusID", "1")
                oCmd.Parameters.AddWithValue("BMCaseID", ddlRequestItem.SelectedValue)

                If (isOCAPExist(ddlRequestItem.SelectedValue)) Then
                    oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())
                Else
                    oCmd.Parameters.AddWithValue("OCAPData", "")
                End If

                oCmd.Parameters.AddWithValue("QCData", Me.getQCData())

                oCmd.Parameters.AddWithValue("Process", Me.inProc)
                oCmd.Parameters.AddWithValue("Location", Me.inLoc)

                If Me.isNotQuality1.Checked = True Then
                    oCmd.Parameters.AddWithValue("isNotQuality1", "Yes")
                Else
                    oCmd.Parameters.AddWithValue("isNotQuality1", "No")
                End If

                oCmd.Parameters.AddWithValue("LotNo1", tbxLot1.Text)
                oCmd.Parameters.AddWithValue("LotNo2", tbxLot2.Text)
                oCmd.Parameters.AddWithValue("LotNo3", tbxLot3.Text)
                oCmd.Parameters.AddWithValue("LotNo4", tbxLot4.Text)
                oCmd.Parameters.AddWithValue("WhatCN", ddlRequestItem.SelectedValue.TrimEnd) ' tbxWHATCN.Text)
                oCmd.Parameters.AddWithValue("HowCN", tbxHOWCN.Text)
                oCmd.Parameters.AddWithValue("WhyCN", tbxWhyCN.Text)
                oCmd.Parameters.AddWithValue("Prioritization", ddlPrioritization.SelectedValue)
                oCmd.Parameters.AddWithValue("TRC", ddlTRC.SelectedValue)
                oCmd.Parameters.AddWithValue("AQIYN", ddlAQI.SelectedValue)
                oCmd.Parameters.AddWithValue("Illustration", txtIllustration.Text) 'tbxIllustration.Text)
                oCmd.Parameters.AddWithValue("OtherQuality", tbxOtherQuality.Text)

                oConn.Open()

                Dim reader As SqlDataReader = oCmd.ExecuteReader()
                reader.Read()

                _ID = Convert.ToInt32(reader("ID"))

                oConn.Close()

                Me.PMSaveBMData()

                Select Case _ID
                    Case -1
                        Me.FailureText.Text = "This Machine already have an Ongoing BM Request... Please Select Another BM Category..."

                        Dim MyScript As String = "alert('This Machine already have an Ongoing BM Request... Please Select Another BM Category...');"
                        ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "BM REQUEST", MyScript, True)

                        Exit Select
                    Case 0
                        'PES-Migs For Viewer
                        Dim _bmReference As String = ""
                        _bmReference = "PL" & Format(_occDate, "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
                        PLNewRequest(_bmReference, ddlBMCategory.SelectedItem.Text, ddlMCStatus.SelectedItem.Text,
                                     ddlRequestItem.SelectedItem.Text, tbxOccurrenceFreq.Text, tbxOccurrenceFreqLotFrame.Text,
                                     tbxOccurrenceFreqQty.Text, ddlMCNo.SelectedItem.Text, tbxMCType.Text & "***", "",
                                     tbxLot1.Text, "", _occDate, Me.inAccountNo, rdbAQI.SelectedValue.ToUpper,
                                     rdbAndon.SelectedValue.ToString.ToUpper, Me.inLoc, _occDate.Date)

                        'MsgBox("You have successfully submitted a BM Request.", vbOKOnly, "BM Request")
                        'use as auto logout after creating a request
                        If inRole = "OP" Then
                            Session.Abandon() 'this will abandon all created session

                            'Dim Page As String = "~/Account/Login.aspx"
                            'Dim myStringVariable As String = "You have successfully submitted BM Request!"
                            'ClientScript.RegisterStartupScript(Me.GetType(), "BM Request", "alert('" & myStringVariable & "'); Response.Redirect('Login.aspx' );", True)

                            Dim MyScript As String = "alert('You have successfully submitted BM Request. Please Login Again!');window.top.location='../../Account/Login.aspx';"
                            ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "BM REQUEST", MyScript, True)
                            Exit Select

                        ElseIf inRole = "GL" Then

                            Dim MyScript As String = "alert('You have successfully submitted BM Request.');window.top.location='../../Dashboard.aspx';"
                            ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "BM REQUEST", MyScript, True)

                            'Response.Redirect("~/DashBoard.aspx")
                            Exit Select
                        End If

                End Select
            End Using
        End Using
        'Else
        '    Me.FailureText.Text = "Some Fields are missing."

        'End If

    End Sub

    Private Sub PMUpdateEMTCSC()
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPMUpdateEMTCSC", oConn) 'spFLPMSaveBMData for Actual and Test_spFLPMSaveBMData for Debugging

                oCmd.CommandType = CommandType.StoredProcedure


                oCmd.Parameters.AddWithValue("bmID", lblbmID.Text)
                oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm1", rblBMEvidence_TCConfirm1.SelectedValue)
                oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm2", rblBMEvidence_TCConfirm2.SelectedValue)
                oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm3", rblBMEvidence_TCConfirm3.SelectedValue)
                oCmd.Parameters.AddWithValue("Process", "PL")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using
    End Sub

    Private Sub PMSaveBMData()
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPMSaveBMData", oConn) 'spFLPMSaveBMData for Actual and Test_spFLPMSaveBMData for Debugging

                oCmd.CommandType = CommandType.StoredProcedure


                oCmd.Parameters.AddWithValue("SubProcessID", ddlSubProcess.SelectedValue)
                'oCmd.Parameters.AddWithValue("PMCategoryID", ddlBMCategory.SelectedValue)
                oCmd.Parameters.AddWithValue("MCNo", ddlMCNo.SelectedItem.Text)
                oCmd.Parameters.AddWithValue("MCStatus", ddlMCStatus.SelectedValue)
                oCmd.Parameters.AddWithValue("MCType", tbxMCType.Text)
                oCmd.Parameters.AddWithValue("OPBMUnitID", DDLOPBMUnitID.SelectedValue)
                oCmd.Parameters.AddWithValue("RequestItem", ddlRequestItem.SelectedItem.Text)
                oCmd.Parameters.AddWithValue("NGDetectionCircumtances", ddlNGDetectionCircumtances.Text)
                oCmd.Parameters.AddWithValue("RequestContent", "") 'tbxRequestContent.Text)
                oCmd.Parameters.AddWithValue("OccurrenceFreq", tbxOccurrenceFreq.Text)
                oCmd.Parameters.AddWithValue("OccurrenceFreqQuantity", tbxOccurrenceFreqQty.Text)
                oCmd.Parameters.AddWithValue("OccurrenceFreqLotFrame", tbxOccurrenceFreqLotFrame.Text)
                oCmd.Parameters.AddWithValue("AQI", rdbAQI.SelectedValue)
                oCmd.Parameters.AddWithValue("Andon", rdbAndon.SelectedValue)
                oCmd.Parameters.AddWithValue("BMCaseID", ddlRequestItem.SelectedValue)

                'Details of PM
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("Situation", Me.tbxSituation.Text)
                oCmd.Parameters.AddWithValue("Why1", Me.tbxWhy1.Text)
                oCmd.Parameters.AddWithValue("Why2", Me.tbxWhy2.Text)
                oCmd.Parameters.AddWithValue("Why3", Me.tbxWhy3.Text)
                oCmd.Parameters.AddWithValue("Why4", Me.ddlWhy4.Text)


                'oCmd.Parameters.AddWithValue("UseDummyFrames", Me.rbnUseDummyFrames.SelectedValue)
                oCmd.Parameters.AddWithValue("DummyIn", Me.tbxDummyIn.Text)
                'oCmd.Parameters.AddWithValue("DummyInUOM", Me.rbnDummyInUOM.SelectedValue)
                oCmd.Parameters.AddWithValue("DummyOut", Me.tbxDummyOut.Text)
                'oCmd.Parameters.AddWithValue("DummyOutUOM ", Me.rbnDummyOutUOM.SelectedValue)
                'oCmd.Parameters.AddWithValue("DroppedWork ", Me.rbnDroppedWork.SelectedValue)
                'oCmd.Parameters.AddWithValue("DroppedWorkBeforePM ", Me.tbxDroppedWorkBeforePM.Text)
                'oCmd.Parameters.AddWithValue("DroppeWorkAfterPM ", Me.tbxDroppeWorkAfterPM.Text)
                'oCmd.Parameters.AddWithValue("ItemValueChecked ", Me.tbxItemValueChecked.Text)
                'oCmd.Parameters.AddWithValue("ChangedValueChecked ", Me.tbxChangedValueChecked.Text)
                oCmd.Parameters.AddWithValue("RPMRelAdj ", Me.ddlRPMRelAdj.SelectedValue)
                oCmd.Parameters.AddWithValue("RPMStandard ", Me.tbxRPMStandard.Text)
                oCmd.Parameters.AddWithValue("RPMBefore ", Me.tbxRPMBefore.Text)
                oCmd.Parameters.AddWithValue("RPMAfter ", Me.tbxRPMAfter.Text)
                oCmd.Parameters.AddWithValue("InspectionReq", Me.rbnInspectionReq.SelectedValue)
                oCmd.Parameters.AddWithValue("InspQtyNeeded", Me.tbxInspQtyNeeded.Text)
                oCmd.Parameters.AddWithValue("CheckItem", Me.tbxCheckItem.Text)
                oCmd.Parameters.AddWithValue("CheckItem1", "") 'Me.tbxCheckItem1.Text)
                oCmd.Parameters.AddWithValue("CheckItem2", "") 'Me.tbxCheckItem2.Text)
                oCmd.Parameters.AddWithValue("CheckItem3", "") 'Me.tbxCheckItem3.Text)
                oCmd.Parameters.AddWithValue("RequesttoPD", Me.tbxRequesttoPD.Text)
                oCmd.Parameters.AddWithValue("PDConfirmation", Me.tbxPDConfirmation.Text)
                oCmd.Parameters.AddWithValue("InspValue", Me.tbxInspValue.Text)
                oCmd.Parameters.AddWithValue("InspResults", Me.rblInspResults.SelectedValue)
                oCmd.Parameters.AddWithValue("InspValue2", Me.tbxInspValue2.Text)
                oCmd.Parameters.AddWithValue("InspResults2", Me.rblInspResults2.SelectedValue)
                oCmd.Parameters.AddWithValue("InspectionResults", Me.tbxInspResults.Text)
                oCmd.Parameters.AddWithValue("PDTreatmentIncharge", Me.tbxPDTreatmentIncharge.Text)


                oCmd.Parameters.AddWithValue("OccurenceRatePM", Me.ddlOccurenceRatePM.Text)
                oCmd.Parameters.AddWithValue("OccurenceRatePM1", Me.tbxOccurenceRatePM1.Text)
                oCmd.Parameters.AddWithValue("OccurenceRatePM2", Me.tbxOccurenceRatePM2.Text)
                oCmd.Parameters.AddWithValue("OPConfAfterWork", Me.ddlOPConfAfterWork.Text)
                oCmd.Parameters.AddWithValue("PMConfAfterWork", Me.ddlPMConfAfterWork.Text)
                oCmd.Parameters.AddWithValue("WorkCheck", Me.ddlWorkCheck.Text)
                oCmd.Parameters.AddWithValue("WorkCheckBefore", Me.tbxWorkCheckBefore.Text)
                oCmd.Parameters.AddWithValue("WorkCheckAfter", Me.tbxWorkCheckAfter.Text)
                oCmd.Parameters.AddWithValue("ReOccurenceMode", Me.ddlReOccurenceMode.Text)
                oCmd.Parameters.AddWithValue("RoBMTimes", Me.tbxRoBMTimes.Text)
                oCmd.Parameters.AddWithValue("PMReqInsp", Me.ddlPMReqInsp.Text)
                oCmd.Parameters.AddWithValue("FiveSMaintenance", Me.ddl5SMaintenance.Text)
                oCmd.Parameters.AddWithValue("SafetyCheck", Me.ddlSafetyCheck.Text)
                oCmd.Parameters.AddWithValue("ReqToOtherSec", Me.ddlReqToOtherSec.Text)
                oCmd.Parameters.AddWithValue("IfYes", Me.tbxIfYes.Text)
                oCmd.Parameters.AddWithValue("ShiftLeader", "") 'Me.tbxShiftLeader.Text)
                oCmd.Parameters.AddWithValue("VeteranPM", "") 'Me.tbxVeteranPM.Text)
                oCmd.Parameters.AddWithValue("InCharge", "") 'Me.tbxInCharge.Text)
                oCmd.Parameters.AddWithValue("Manager", "") 'Me.tbxManager.Text)
                oCmd.Parameters.AddWithValue("OtherUnitCheck", getOtherUnitCheckData())

                Dim MCStatGood As Boolean
                If tbxMCStatGood.Checked Then
                    MCStatGood = True
                Else
                    MCStatGood = False
                End If
                oCmd.Parameters.AddWithValue("MCStatGood", MCStatGood)

                Dim _MCStatNG As Boolean
                If tbxMCStatNG.Checked Then
                    _MCStatNG = True
                Else
                    _MCStatNG = False
                End If
                oCmd.Parameters.AddWithValue("MCStatNG", _MCStatNG)

                Dim _MCStatTotal As Boolean
                If tbxMCStatTotal.Checked Then
                    _MCStatTotal = True
                Else
                    _MCStatTotal = False
                End If
                oCmd.Parameters.AddWithValue("MCStatTotal", _MCStatTotal)


                Dim PMVal As Boolean
                If chbxPMMiss.Checked Then
                    PMVal = True
                Else
                    PMVal = False
                End If
                oCmd.Parameters.AddWithValue("PMMiss", PMVal)

                'Treatment and Countermeasure
                oCmd.Parameters.AddWithValue("Treatment1", Me.tbxTreatment1.Text)
                oCmd.Parameters.AddWithValue("Treatment2", Me.tbxTreatment2.Text)
                oCmd.Parameters.AddWithValue("Treatment3", Me.tbxTreatment3.Text)
                oCmd.Parameters.AddWithValue("Treatment4", Me.tbxTreatment4.Text)
                oCmd.Parameters.AddWithValue("Treatment5", Me.tbxTreatment5.Text)
                oCmd.Parameters.AddWithValue("Treatment6", Me.tbxTreatment6.Text)
                oCmd.Parameters.AddWithValue("Treatment7", Me.tbxTreatment7.Text)
                oCmd.Parameters.AddWithValue("Treatment8", Me.tbxTreatment8.Text)
                oCmd.Parameters.AddWithValue("Treatment9", Me.tbxTreatment9.Text)
                oCmd.Parameters.AddWithValue("Treatment10", Me.tbxTreatment10.Text)
                oCmd.Parameters.AddWithValue("Treatment11", Me.tbxTreatment11.Text)
                oCmd.Parameters.AddWithValue("Treatment12", Me.tbxTreatment12.Text)
                oCmd.Parameters.AddWithValue("Treatment13", Me.tbxTreatment13.Text)
                oCmd.Parameters.AddWithValue("Treatment14", Me.tbxTreatment14.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore1", Me.tbxTreatmentBefore1.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore2", Me.tbxTreatmentBefore2.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore3", Me.tbxTreatmentBefore3.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore4", Me.tbxTreatmentBefore4.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore5", Me.tbxTreatmentBefore5.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore6", Me.tbxTreatmentBefore6.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore7", Me.tbxTreatmentBefore7.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore8", Me.tbxTreatmentBefore8.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore9", Me.tbxTreatmentBefore9.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore10", Me.tbxTreatmentBefore10.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore11", Me.tbxTreatmentBefore11.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore12", Me.tbxTreatmentBefore12.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore13", Me.tbxTreatmentBefore13.Text)
                oCmd.Parameters.AddWithValue("TreatmentBefore14", Me.tbxTreatmentBefore14.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter1", Me.tbxTreatmentAfter1.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter2", Me.tbxTreatmentAfter2.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter3", Me.tbxTreatmentAfter3.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter4", Me.tbxTreatmentAfter4.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter5", Me.tbxTreatmentAfter5.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter6", Me.tbxTreatmentAfter6.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter7", Me.tbxTreatmentAfter7.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter8", Me.tbxTreatmentAfter8.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter9", Me.tbxTreatmentAfter9.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter10", Me.tbxTreatmentAfter10.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter11", Me.tbxTreatmentAfter11.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter12", Me.tbxTreatmentAfter12.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter13", Me.tbxTreatmentAfter13.Text)
                oCmd.Parameters.AddWithValue("TreatmentAfter14", Me.tbxTreatmentAfter14.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy1", Me.tbxTreatmentBy1.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy2", Me.tbxTreatmentBy2.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy3", Me.tbxTreatmentBy3.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy4", Me.tbxTreatmentBy4.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy5", Me.tbxTreatmentBy5.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy6", Me.tbxTreatmentBy6.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy7", Me.tbxTreatmentBy7.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy8", Me.tbxTreatmentBy8.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy9", Me.tbxTreatmentBy9.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy10", Me.tbxTreatmentBy10.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy11", Me.tbxTreatmentBy11.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy12", Me.tbxTreatmentBy12.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy13", Me.tbxTreatmentBy13.Text)
                oCmd.Parameters.AddWithValue("TreatmentBy14", Me.tbxTreatmentBy14.Text)
                oCmd.Parameters.AddWithValue("TreatmentDate1", If(Me.tbxTreatment1.Text = "", DBNull.Value, Me.tbxTreatmentDate1.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate2", If(Me.tbxTreatment2.Text = "", DBNull.Value, Me.tbxTreatmentDate2.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate3", If(Me.tbxTreatment3.Text = "", DBNull.Value, Me.tbxTreatmentDate3.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate4", If(Me.tbxTreatment4.Text = "", DBNull.Value, Me.tbxTreatmentDate4.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate5", If(Me.tbxTreatment5.Text = "", DBNull.Value, Me.tbxTreatmentDate5.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate6", If(Me.tbxTreatment6.Text = "", DBNull.Value, Me.tbxTreatmentDate6.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate7", If(Me.tbxTreatment7.Text = "", DBNull.Value, Me.tbxTreatmentDate7.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate8", If(Me.tbxTreatment8.Text = "", DBNull.Value, Me.tbxTreatmentDate8.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate9", If(Me.tbxTreatment9.Text = "", DBNull.Value, Me.tbxTreatmentDate9.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate10", If(Me.tbxTreatment10.Text = "", DBNull.Value, Me.tbxTreatmentDate10.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate11", If(Me.tbxTreatment11.Text = "", DBNull.Value, Me.tbxTreatmentDate11.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate12", If(Me.tbxTreatment12.Text = "", DBNull.Value, Me.tbxTreatmentDate12.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate13", If(Me.tbxTreatment13.Text = "", DBNull.Value, Me.tbxTreatmentDate13.Text))
                oCmd.Parameters.AddWithValue("TreatmentDate14", If(Me.tbxTreatment14.Text = "", DBNull.Value, Me.tbxTreatmentDate14.Text))
                oCmd.Parameters.AddWithValue("MajorTreatment", Me.tbxMajorTreatment.Text)
                oCmd.Parameters.AddWithValue("ConditionAfterAdj", Me.tbxConditionAfterAdj.Text)
                oCmd.Parameters.AddWithValue("ConditionAfterAdjMin", Me.tbxConditionAfterAdjMin.Text)
                oCmd.Parameters.AddWithValue("ConditionAfterAdjMax", Me.tbxConditionAfterAdjMax.Text)

                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjItem1", Me.tbxConBeforeAfterAdjItem1.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjValue1", Me.tbxConBeforeAfterAdjValue1.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjItem2", Me.tbxConBeforeAfterAdjItem2.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjValue2", Me.tbxConBeforeAfterAdjValue2.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjItem3", Me.tbxConBeforeAfterAdjItem3.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjValue3", Me.tbxConBeforeAfterAdjValue3.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjItem4", Me.tbxConBeforeAfterAdjItem1.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjValue4", Me.tbxConBeforeAfterAdjValue4.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjItem5", Me.tbxConBeforeAfterAdjItem2.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjValue5", Me.tbxConBeforeAfterAdjValue5.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjItem6", Me.tbxConBeforeAfterAdjItem3.Text)
                oCmd.Parameters.AddWithValue("ConBeforeAfterAdjValue6", Me.tbxConBeforeAfterAdjValue6.Text)


                'Replace parts


                oCmd.Parameters.AddWithValue("ChangePartsName1", Me.tbxChangePartsName1.Text)
                oCmd.Parameters.AddWithValue("ChangePartsName2", Me.tbxChangePartsName2.Text)
                oCmd.Parameters.AddWithValue("ChangePartsName3", Me.tbxChangePartsName3.Text)
                oCmd.Parameters.AddWithValue("ChangePartsName4", Me.tbxChangePartsName4.Text)
                oCmd.Parameters.AddWithValue("ChangePartsName5", Me.tbxChangePartsName5.Text)
                oCmd.Parameters.AddWithValue("ChangePartsType1", Me.tbxChangePartsType1.Text)
                oCmd.Parameters.AddWithValue("ChangePartsType2", Me.tbxChangePartsType2.Text)
                oCmd.Parameters.AddWithValue("ChangePartsType3", Me.tbxChangePartsType3.Text)
                oCmd.Parameters.AddWithValue("ChangePartsType4", Me.tbxChangePartsType4.Text)
                oCmd.Parameters.AddWithValue("ChangePartsType5", Me.tbxChangePartsType5.Text)
                oCmd.Parameters.AddWithValue("ChangePartsQty1", Me.tbxChangePartsQty1.Text)
                oCmd.Parameters.AddWithValue("ChangePartsQty2", Me.tbxChangePartsQty2.Text)
                oCmd.Parameters.AddWithValue("ChangePartsQty3", Me.tbxChangePartsQty3.Text)
                oCmd.Parameters.AddWithValue("ChangePartsQty4", Me.tbxChangePartsQty4.Text)
                oCmd.Parameters.AddWithValue("ChangePartsQty5", Me.tbxChangePartsQty5.Text)
                oCmd.Parameters.AddWithValue("ChangePartsNewReworked1", Me.rblChangePartsNewReworked1.SelectedValue)
                oCmd.Parameters.AddWithValue("ChangePartsNewReworked2", Me.rblChangePartsNewReworked2.SelectedValue)
                oCmd.Parameters.AddWithValue("ChangePartsNewReworked3", Me.rblChangePartsNewReworked3.SelectedValue)
                oCmd.Parameters.AddWithValue("ChangePartsNewReworked4", Me.rblChangePartsNewReworked4.SelectedValue)
                oCmd.Parameters.AddWithValue("ChangePartsNewReworked5", Me.rblChangePartsNewReworked5.SelectedValue)
                oCmd.Parameters.AddWithValue("ChangePartsInsNewReworked1", Me.rblChangePartsInsNewReworked1.SelectedValue)
                oCmd.Parameters.AddWithValue("ChangePartsInsNewReworked2", Me.rblChangePartsInsNewReworked2.SelectedValue)
                oCmd.Parameters.AddWithValue("ChangePartsInsNewReworked3", Me.rblChangePartsInsNewReworked3.SelectedValue)
                oCmd.Parameters.AddWithValue("ChangePartsInsNewReworked4", Me.rblChangePartsInsNewReworked4.SelectedValue)
                oCmd.Parameters.AddWithValue("ChangePartsInsNewReworked5", Me.rblChangePartsInsNewReworked5.SelectedValue)
                oCmd.Parameters.AddWithValue("ChangePartsDate1", If(Me.tbxChangePartsDate1.Text = "", DBNull.Value, Me.tbxChangePartsDate1.Text))
                oCmd.Parameters.AddWithValue("ChangePartsDate2", If(Me.tbxChangePartsDate2.Text = "", DBNull.Value, Me.tbxChangePartsDate2.Text))
                oCmd.Parameters.AddWithValue("ChangePartsDate3", If(Me.tbxChangePartsDate3.Text = "", DBNull.Value, Me.tbxChangePartsDate3.Text))
                oCmd.Parameters.AddWithValue("ChangePartsDate4", If(Me.tbxChangePartsDate4.Text = "", DBNull.Value, Me.tbxChangePartsDate4.Text))
                oCmd.Parameters.AddWithValue("ChangePartsDate5", If(Me.tbxChangePartsDate5.Text = "", DBNull.Value, Me.tbxChangePartsDate5.Text))
                oCmd.Parameters.AddWithValue("ChangePartsMonthDay1", Me.tbxChangePartsMonths1.Text)
                oCmd.Parameters.AddWithValue("ChangePartsMonthDay2", Me.tbxChangePartsMonths2.Text)
                oCmd.Parameters.AddWithValue("ChangePartsMonthDay3", Me.tbxChangePartsMonths3.Text)
                oCmd.Parameters.AddWithValue("ChangePartsMonthDay4", Me.tbxChangePartsMonths4.Text)
                oCmd.Parameters.AddWithValue("ChangePartsMonthDay5", Me.tbxChangePartsMonths5.Text)

                oCmd.Parameters.AddWithValue("PkgDevFixed", Me.ddlPkgDevFixed.SelectedValue)
                oCmd.Parameters.AddWithValue("PartsRepCommon", Me.ddlPartsRepCommon.SelectedValue)
                oCmd.Parameters.AddWithValue("SetSTDCommon", Me.ddlSetSTDCommon.SelectedValue)

                oCmd.Parameters.AddWithValue("PKGDev1A", Me.tbxPKGDev1A.Text)
                oCmd.Parameters.AddWithValue("PKGDev1B", Me.tbxPKGDev1B.Text)
                oCmd.Parameters.AddWithValue("PKGDev2A", Me.tbxPKGDev2A.Text)
                oCmd.Parameters.AddWithValue("PKGDev2B", Me.tbxPKGDev2B.Text)
                oCmd.Parameters.AddWithValue("PKGDev3A", Me.tbxPKGDev3A.Text)
                oCmd.Parameters.AddWithValue("PKGDev3B", Me.tbxPKGDev3B.Text)
                oCmd.Parameters.AddWithValue("PKGDev4A", Me.tbxPKGDev4A.Text)
                oCmd.Parameters.AddWithValue("PKGDev4B", Me.tbxPKGDev4B.Text)
                oCmd.Parameters.AddWithValue("PKGDev5A", Me.tbxPKGDev5A.Text)
                oCmd.Parameters.AddWithValue("PKGDev5B", Me.tbxPKGDev5B.Text)


                'Quality Confirmation
                oCmd.Parameters.AddWithValue("LotNoForInspection", Me.tbxLotNoReqForInsp.Text)
                oCmd.Parameters.AddWithValue("DeviceforInspection", Me.tbxDeviceforInspection.Text)
                oCmd.Parameters.AddWithValue("QCData", Me.getQCData())
                oCmd.Parameters.AddWithValue("CPData", Me.GetCPData())

                'Summary
                Dim strPMCategory As String = Me.ddlBMCategory.SelectedValue
                If ddlPMCategory.SelectedValue <> ddlBMCategory.SelectedValue Then
                    strPMCategory = Me.ddlPMCategory.SelectedValue
                End If

                oCmd.Parameters.AddWithValue("BMContentID", Me.ddlBMContentID.SelectedValue)
                oCmd.Parameters.AddWithValue("BMUnitID", Me.ddlBMUnitID.SelectedValue)
                oCmd.Parameters.AddWithValue("BMPointID", Me.ddlBMPointID.SelectedValue)
                oCmd.Parameters.AddWithValue("BMWorkContentID", Me.ddlBMWorkContentID.SelectedValue)
                oCmd.Parameters.AddWithValue("BMCauseID", Me.ddlBMCauseID.SelectedValue)
                oCmd.Parameters.AddWithValue("PrevMeasureID", Me.ddlPrevMeasureID.SelectedValue)
                oCmd.Parameters.AddWithValue("I4MID", Me.ddlI4MID.SelectedValue)
                oCmd.Parameters.AddWithValue("PMAndon", "") 'Me.rdbPMAndon.SelectedValue)
                oCmd.Parameters.AddWithValue("PMRemarks", Me.ddlPMRemarks.Text)

                'Machine History

                If (isTSCExist(ddlRequestItem.SelectedValue)) Then
                    oCmd.Parameters.AddWithValue("TSCData", GetTSCData())
                Else
                    oCmd.Parameters.AddWithValue("TSCData", "")
                End If

                If (isOCAPExist(ddlRequestItem.SelectedValue)) Then
                    oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())
                Else
                    oCmd.Parameters.AddWithValue("OCAPData", "")
                End If

                Dim strBMCategory As String = Me.ddlPMCategory.SelectedValue
                If Me.ddlAcceditorBMCategory.SelectedValue <> Me.ddlPMCategory.SelectedValue Then
                    strPMCategory = Me.ddlAcceditorBMCategory.SelectedValue
                    strBMCategory = Me.ddlAcceditorBMCategory.SelectedValue
                End If

                oCmd.Parameters.AddWithValue("PMCategoryID", strPMCategory)

                oCmd.Parameters.AddWithValue("BMCategoryID", strBMCategory)

                oCmd.Parameters.AddWithValue("AcredPMCategoryID", Me.ddlAcceditorBMCategory.SelectedValue)

                oCmd.Parameters.AddWithValue("AcredBMContentID", Me.ddlAccBMContentID.SelectedValue)
                oCmd.Parameters.AddWithValue("AcredBMCaseID", Me.ddlAccRequestItem.SelectedValue)
                oCmd.Parameters.AddWithValue("AcredBMMCUnitID", Me.ddlACCBMUnitID.SelectedValue)
                oCmd.Parameters.AddWithValue("AcredBMMCUnitSpeciID", Me.ddlBMUnitSpciID.SelectedValue)
                oCmd.Parameters.AddWithValue("AcredBMPointID", Me.ddlBMACCPointID.SelectedValue)
                oCmd.Parameters.AddWithValue("AcredBMWorkContentID", Me.ddlBMACCWorkContentID.SelectedValue)
                oCmd.Parameters.AddWithValue("AcredBMCauseID", Me.ddlBMACCCauseID.SelectedValue)
                oCmd.Parameters.AddWithValue("AcredBMCauseSpeciID", Me.ddlBMACCCauseSpeciID.SelectedValue)
                oCmd.Parameters.AddWithValue("AcredPREVMeasureID", "") 'Me.ddlACCPrevMeasureID.SelectedValue)
                oCmd.Parameters.AddWithValue("AcredbmID", "0")
                oCmd.Parameters.AddWithValue("AcredINSPN", Me.ddlAcredINSPN.SelectedValue)
                oCmd.Parameters.AddWithValue("BMINSPN", Me.ddlBMINSPN.SelectedValue)

                oCmd.Parameters.AddWithValue("AccreditorI4MID", Me.ddlAccreditorI4MID.SelectedValue)
                oCmd.Parameters.AddWithValue("AccreditorRemarks", Me.tbxAccreditorRemarks.Text)
                oCmd.Parameters.AddWithValue("AccreditorPMReply", Me.tbxAccreditorPMReply.Text)

                If isNotQuality2.Checked = True Then
                    oCmd.Parameters.AddWithValue("isNotQuality2", "Yes")
                Else
                    oCmd.Parameters.AddWithValue("isNotQuality2", "No")
                End If

                If isNotQuality3.Checked = True Then
                    oCmd.Parameters.AddWithValue("isNotQuality3", "Yes")
                Else
                    oCmd.Parameters.AddWithValue("isNotQuality3", "No")
                End If


                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()


            End Using
        End Using

        'this will update evidence Troubleshooting Checksheet Confirmation
        Me.PMUpdateEMTCSC()

    End Sub

    Private Function GetConCheckData() As String
        Dim strData As String = ""
        'strData += Me.ddlConChecker1.SelectedValue & "," & Me.ddlConChecker2.SelectedValue & "," & Me.ddlConChecker3.SelectedValue & "," & Me.ddlConChecker4.SelectedValue

        Return strData
    End Function

    Protected Sub btnPMSaveData_Click(sender As Object, e As EventArgs) Handles btnPMSaveData.Click
        Me.PMSaveBMData()
        'Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub btnPESaveData_Click(sender As Object, e As EventArgs) Handles btnPESaveData.Click
        Me.PMSaveBMData()
        'Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub btnPMEndRepair_Click(sender As Object, e As EventArgs) Handles btnPMEndRepair.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPMEndBMRepair", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "4")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("EndOfRepair", DateTime.Now)
                oCmd.Parameters.AddWithValue("RepairedByEnd", Me.inAccountNo)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        PMSaveBMData() 'Save BM Informations

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLOPConfirm(_bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")


    End Sub

    Protected Sub btnGLConfirmPMDone_Click(sender As Object, e As EventArgs) Handles btnGLConfirmPMDone.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLGLConfirmPMRepairDone", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "11")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("GLRepairConfirmation", DateTime.Now)
                oCmd.Parameters.AddWithValue("GLRepairConfirmationBy", Me.inAccountNo)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        PMSaveBMData()

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLOPConfirm(_bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub btnGLReturntoPM_Click(sender As Object, e As EventArgs) Handles btnGLReturntoPM.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLUpdateBMStatus", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "5")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

                Response.Redirect("~/DashBoard.aspx")

            End Using
        End Using
    End Sub

    Protected Sub btnPMIConfirmedDone_Click(sender As Object, e As EventArgs) Handles btnPMIConfirmedDone.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLAccreditorConfirmFinalBMRepair", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "14")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("EndBM", DateTime.Now)
                oCmd.Parameters.AddWithValue("EndBMBy", Me.inAccountNo)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using

            PMSaveBMData() 'Save BM Data 

            Response.Redirect("~/DashBoard.aspx")


        End Using
    End Sub

    Protected Sub btnPEConfirmPMTurnover_Click(sender As Object, e As EventArgs) Handles btnPEConfirmPMTurnover.Click
        Dim cReason As String
        Dim cStatus As String

        If Me.rblisValidRequest.SelectedValue = "Invalid" Then
            cReason = Me.tbxPEConfirmPMTurnoverReason.Text
            cStatus = "30"
        Else
            cReason = ""
            cStatus = "7"
        End If

        If lblBMStatusID.Text <> "7" Or (lblBMStatusID.Text = "7" And Me.rblisValidRequest.SelectedValue = "Invalid") Then
            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spPLPEConfirmPMTurnoverReq", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure

                    oCmd.Parameters.AddWithValue("BMStatusID", cStatus)
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                    oCmd.Parameters.AddWithValue("PEConfirmPMTurnoverReq", Me.rblisValidRequest.SelectedValue)
                    oCmd.Parameters.AddWithValue("PEConfirmPMTurnoverReason", cReason)
                    oCmd.Parameters.AddWithValue("PEConfirmPMTurnoverBy", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("PEConfirmPMTurnoverDate", DateTime.Now)

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using
            PMSaveBMData()
            'PES-Migs For Viewer
            Dim _bmReference As String = ""
            _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text

            If Me.rblisValidRequest.SelectedValue = "Invalid" Then
                PLInvalid(_bmReference)
            Else
                PLOngoingPE(Me.inAccountNo, DateTime.Now, _bmReference)
            End If
            'PES-Migs For Viewer

            Response.Redirect("~/DashBoard.aspx")
        End If
    End Sub

    Protected Sub btnPETurnoverToPM_Click(sender As Object, e As EventArgs) Handles btnPETurnoverToPM.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPETurnovertoPM", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "10")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("PETurnOverPMBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("PETurnOverPMDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("Turnover", "PM")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using
        PMSaveBMData()
        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLPEDone(Me.inAccountNo, DateTime.Now, _bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub btnPEEndRepair_Click(sender As Object, e As EventArgs) Handles btnPEEndRepair.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPEEndBMRepair", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "19") 'oCmd.Parameters.AddWithValue("BMStatusID", "8")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("EndOfRepair", DateTime.Now)
                oCmd.Parameters.AddWithValue("RepairedByEnd", Me.inAccountNo)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        Me.PMSaveBMData()

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLPEDone(Me.inAccountNo, DateTime.Now, _bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")

    End Sub

    Protected Sub btnPMConfirmPEDone_Click(sender As Object, e As EventArgs) Handles btnPMConfirmPEDone.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLUpdateBMStatus", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "4")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

                Response.Redirect("~/DashBoard.aspx")

            End Using
        End Using
    End Sub

    Protected Sub btnPMReturnToPE_Click(sender As Object, e As EventArgs) Handles btnPMReturnToPE.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLUpdateBMStatus", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "9")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

                Response.Redirect("~/DashBoard.aspx")

            End Using
        End Using
    End Sub

    Protected Sub cbtnGLApproveOPReq_Click(sender As Object, e As EventArgs) Handles cbtnGLApproveOPReq.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLGLConfirmOPReq", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "2")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("GLConfirmOPReq", "VALID")
                oCmd.Parameters.AddWithValue("GLConfirmOPReqReason", "")
                oCmd.Parameters.AddWithValue("GLConfirmOPReqBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("GLConfirmOPReqDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("GLAndon", Me.rdbGLAndon.SelectedValue)
                oCmd.Parameters.AddWithValue("GLAndon2", Me.rdbGLAndon2.SelectedValue)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        Me.PMSaveBMData() 'Save All Data to PM DB

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLGLApproval(Me.inAccountNo, DateTime.Now, "GOOD", "", _bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")

    End Sub

    Protected Sub btnConfirmStartPM_Invalid_Click(sender As Object, e As EventArgs) Handles btnConfirmStartPM_Invalid.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPMConfirmGLOPReq", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "30")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("PMConfirmGLOPReq", "INVALID")
                oCmd.Parameters.AddWithValue("PMConfirmGLOPReason", Me.tbPMInvalidReason.Text)
                oCmd.Parameters.AddWithValue("PMConfirmGLOPReqBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("PMConfirmGLOPReqDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("StartOfRepair", DateTime.Now)
                oCmd.Parameters.AddWithValue("RepairedByStart", "")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLInvalid(_bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub cbtnPMApproveGLOPReq_Click(sender As Object, e As EventArgs) Handles cbtnPMApproveGLOPReq.Click
        If Me.tbxIsHandlingBM.Text = "0" Then
            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spPLPMConfirmGLOPReq", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure

                    oCmd.Parameters.AddWithValue("BMStatusID", "3")
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                    oCmd.Parameters.AddWithValue("PMConfirmGLOPReq", "VALID")
                    oCmd.Parameters.AddWithValue("PMConfirmGLOPReason", "")
                    oCmd.Parameters.AddWithValue("PMConfirmGLOPReqBy", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("PMConfirmGLOPReqDate", DateTime.Now)
                    oCmd.Parameters.AddWithValue("StartOfRepair", DateTime.Now)
                    oCmd.Parameters.AddWithValue("RepairedByStart", Me.inAccountNo)

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using
        Else

            insertBMStopLogs(Me.lblbmIDONHOLD.Text, inProc, inLoc, inAccountNo, DateTime.Now, "ON-HOLD")

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("UPDATE PLBMMaintenance SET CurrentPM='" & inAccountNo & "', LastBMStop='" & DateTime.Now & "' WHERE bmID=" & Me.lblbmIDONHOLD.Text, oConn)

                    oCmd.CommandType = CommandType.Text

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spPLUpdateBMStatus", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure

                    oCmd.Parameters.AddWithValue("BMStatusID", "21")
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmIDONHOLD.Text)

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using
        End If


        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLPMApproval(Me.inAccountNo, DateTime.Now, _bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub btnPMTurnovertoPE_Click(sender As Object, e As EventArgs) Handles btnPMTurnovertoPE.Click
        If tbxWhy1.Text = "" Or tbxWhy2.Text = "" Or tbxTreatment1.Text = "" Or tbxTreatment2.Text = "" Then
            Dim myscript As String = "alert('You must atleast filled up two Why and two Treatment, Please try again...');"
            ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "BM REQUEST", myscript, True)
            Exit Sub
        End If
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPMTurnovertoPE", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "6")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("PMTurnOvertoPEBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("PMTurnOvertoPEDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("Turnover", "PE")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using
        PMSaveBMData()
        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLRequestToPE(Me.inAccountNo, DateTime.Now, _bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")
    End Sub

    Private Sub LoadBMList(MCNo As String)
        Dim SqlDataSource1_BMList As New SqlDataSource()
        Dim _BMStatusID As String = "1"

        SqlDataSource1_BMList.ID = "SqlDataSource1_BMList"
        Me.Page.Controls.Add(SqlDataSource1_BMList)
        SqlDataSource1_BMList.ConnectionString = Me.connStr


        SqlDataSource1_BMList.SelectCommand = "SELECT * FROM gridPLMachineHistory WHERE MCNo='" + MCNo + "'  ORDER BY TimeofRequest DESC"


        GridView1.DataSource = SqlDataSource1_BMList
        GridView1.DataBind()

    End Sub

    Private Sub LoadEvidenceMaking(bmID As String)
        Dim SqlDataSource1_EvidenceMaking As New SqlDataSource()

        SqlDataSource1_EvidenceMaking.ID = "SqlDataSource1_EvidenceMaking"
        'Me.Page.Controls.Add(SqlDataSource1_EvidenceMaking)
        SqlDataSource1_EvidenceMaking.ConnectionString = Me.connStr


        SqlDataSource1_EvidenceMaking.SelectCommand = "SELECT * FROM gridEvidenceMaking WHERE bmID='" + bmID + "' AND Process='PL'  ORDER BY BMEvidenceID"


        GridView2.DataSource = SqlDataSource1_EvidenceMaking
        GridView2.DataBind()

        If getTOp6EMaking(bmID) >= 6 Then
            BMEvidence_RCount.Text = "6"
        Else
            BMEvidence_RCount.Text = ""
        End If

    End Sub

    Private Function getTOp6EMaking(bmID_ As String) As Integer
        Dim totRec As Integer = 0

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr As String = "SELECT TOP 2 * From BMEvidenceMaking Where BMEvidence_Category = 'PROBLEM POINT / PHENOMENON' and bmID=" & bmID_ & " and Process = 'PL' "
        mSQLStr += "UNION Select TOP 2 * From BMEvidenceMaking Where BMEvidence_Category = 'ACTION TAKEN / EVIDENCE AFTER ADJUSTMENT' and bmID=" & bmID_ & " and Process = 'PL' "
        mSQLStr += "UNION Select TOP 2 * From BMEvidenceMaking Where BMEvidence_Category = 'BEFORE AND AFTER QUALITY CONFIRMATION' and bmID=" & bmID_ & " and Process = 'PL' "

        Dim sqlEM As String = mSQLStr
        Dim emDC As New SqlCommand(sqlEM, oConn)
        Dim emDR = (emDC.ExecuteReader)

        Do While emDR.Read
            totRec += 1
        Loop
        emDR.Close()


        Return totRec

    End Function

    Private Sub LoadTSC(BMCaseID As String)
        Dim SqlDataSource1_TSC As New SqlDataSource()

        SqlDataSource1_TSC.ID = "SqlDataSource1_TSC"
        Me.Page.Controls.Add(SqlDataSource1_TSC)
        SqlDataSource1_TSC.ConnectionString = Me.connStr


        SqlDataSource1_TSC.SelectCommand = "SELECT * FROM gridTSC WHERE BMCaseID=" & BMCaseID & " ORDER BY BMTscID"


        GridView3.DataSource = SqlDataSource1_TSC
        GridView3.DataBind()

    End Sub

    Private Sub LoadOCAP(BMCaseID As String)
        Dim SqlDataSource1_OCAP As New SqlDataSource()

        SqlDataSource1_OCAP.ID = "SqlDataSource1_OCAP"
        Me.Page.Controls.Add(SqlDataSource1_OCAP)
        SqlDataSource1_OCAP.ConnectionString = Me.connStr


        SqlDataSource1_OCAP.SelectCommand = "SELECT * FROM gridBMOCAP WHERE BMCaseID=" & BMCaseID & " ORDER BY BMOCAPID"


        GridView4.DataSource = SqlDataSource1_OCAP
        GridView4.DataBind()

    End Sub

    Protected Sub GridView1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles GridView1.SelectedIndexChanged

    End Sub

    Protected Sub btnUpdateEMaking_Click(sender As Object, e As EventArgs) Handles btnUpdateEMaking.Click
        Dim strFileName As String
        Dim strFilePath As String = ""
        Dim strFolder As String

        strFolder = "~/Upload/Evidence/PL/"

        'Get the name of the file that is posted.
        strFileName = oFile.PostedFile.FileName
        strFileName = Guid.NewGuid().ToString()  'Path.GetFileName(strFileName)

        'Create the directory if it does not exist.
        If (Not Directory.Exists(strFolder)) Then
            'Directory.CreateDirectory(strFolder)
        End If

        If oFile.HasFile = True Then
            'Save the uploaded file to the server.
            strFilePath = strFolder & strFileName & ".jpg"

            If File.Exists(Server.MapPath(strFilePath)) Then
                lblUploadResult.Text = strFileName & " already exists on the server!"
            Else
                oFile.PostedFile.SaveAs(Server.MapPath(strFilePath))
                lblUploadResult.Text = strFileName & " has been successfully uploaded."
            End If
        End If
        'Display the result of the upload.
        frmConfirmation.Visible = True


        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPMUpdateEvidence", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("BMEvidenceID", Me.hfBMEvidenceID.Value)
                oCmd.Parameters.AddWithValue("BMEvidence_Title", tbxBMEvidence_Title.Text)
                oCmd.Parameters.AddWithValue("BMEvidence_Desc", tbxBMEvidence_Desc.Text)
                oCmd.Parameters.AddWithValue("BMEvidence_Category", tbxBMEvidence_Category.SelectedValue)
                oCmd.Parameters.AddWithValue("BMEvidence_DateTime", DateTime.Now)

                If oFile.HasFile = True Then
                    oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", strFilePath)
                    oCmd.Parameters.AddWithValue("BMEvidence_UploadedBy", Me.inAccountNo)
                Else
                    oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", hfBMEvidence_ImgFile.Value)
                    oCmd.Parameters.AddWithValue("BMEvidence_UploadedBy", hfBMEvidence_UploadedBy.Value)
                End If

                oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm1", rblBMEvidence_TCConfirm1.SelectedValue)
                oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm2", rblBMEvidence_TCConfirm2.SelectedValue)
                oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm3", rblBMEvidence_TCConfirm3.SelectedValue)

                oCmd.Parameters.AddWithValue("Process", "PL")
                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        tbxBMEvidence_Title.Text = ""
        tbxBMEvidence_Desc.Text = ""
        tbxBMEvidence_Category.SelectedIndex = 0
        oFile.Attributes.Clear()

        hfBMEvidence_UploadedBy.Value = ""
        hfBMEvidence_ImgFile.Value = ""
        hfBMEvidenceID.Value = ""

        btnUpdateEMaking.Enabled = False
        btnUpload.Enabled = True

        Me.LoadEvidenceMaking(Me.lblbmID.Text)
    End Sub

    Protected Sub btnUpload_Click(sender As Object, e As EventArgs) Handles btnUpload.Click
        Dim strFileName As String
        Dim strFilePath As String
        Dim strFolder As String

        strFolder = "~/Upload/Evidence/PL/"

        'Get the name of the file that is posted.
        strFileName = oFile.PostedFile.FileName
        strFileName = Guid.NewGuid().ToString()  'Path.GetFileName(strFileName)

        'Create the directory if it does not exist.
        If (Not Directory.Exists(strFolder)) Then
            'Directory.CreateDirectory(strFolder)
        End If

        If oFile.HasFile = False Then
            Exit Sub
        End If


        'Save the uploaded file to the server.
        strFilePath = strFolder & strFileName & ".jpg"

        If File.Exists(Server.MapPath(strFilePath)) Then
            lblUploadResult.Text = strFileName & " already exists on the server!"
        Else
            oFile.PostedFile.SaveAs(Server.MapPath(strFilePath))
            lblUploadResult.Text = strFileName & " has been successfully uploaded."
        End If

        'Display the result of the upload.
        frmConfirmation.Visible = True


        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPMSaveEvidence", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("BMEvidence_Title", tbxBMEvidence_Title.Text)
                oCmd.Parameters.AddWithValue("BMEvidence_Desc", tbxBMEvidence_Desc.Text)
                oCmd.Parameters.AddWithValue("BMEvidence_Category", tbxBMEvidence_Category.SelectedValue)
                oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", strFilePath)
                oCmd.Parameters.AddWithValue("BMEvidence_DateTime", DateTime.Now)
                oCmd.Parameters.AddWithValue("BMEvidence_UploadedBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm1", Me.rblBMEvidence_TCConfirm1.SelectedValue)
                oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm2", Me.rblBMEvidence_TCConfirm2.SelectedValue)
                oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm3", Me.rblBMEvidence_TCConfirm3.SelectedValue)
                oCmd.Parameters.AddWithValue("Process", "PL")
                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        tbxBMEvidence_Title.Text = ""
        tbxBMEvidence_Desc.Text = ""
        tbxBMEvidence_Category.SelectedIndex = 0
        oFile.Attributes.Clear()

        Me.LoadEvidenceMaking(Me.lblbmID.Text)

    End Sub


    Private Sub BMPrint(bmID As String, isPdf As Boolean)
        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")

        Dim targetTemplate As String = "PLTemplate.xlsx"


        Dim wb As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/" & targetTemplate))
        Dim ws As ExcelWorksheet = wb.Worksheets.ActiveWorksheet
        Dim TemplatePath As String = Server.MapPath("~/Images/Pictures/")
        Dim Filename As String = ""

        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT * FROM ViewPLData Where bmID ='" & lblbmID.Text & "'"
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Dim pathToResources As String = TemplatePath

        Do While DR.Read
            ws.Cells("AO2").Value = DR("Andon").ToString
            ws.Cells("AU2").Value = DR("GLAndon").ToString
            ws.Cells("BA2").Value = DR("PMAndon").ToString
            ws.Cells("BG2").Value = DR("GLAndon2")

            If DR("PMCategoryID").ToString = "1" Then 'BM
                ws.Cells("J11").Style.Font.Weight = ExcelFont.BoldWeight
                ws.Cells("J11").Style.Font.UnderlineStyle = UnderlineStyle.Single
            ElseIf DR("PMCategoryID").ToString = "2" Then 'PM
                ws.Cells("N11").Style.Font.Weight = ExcelFont.BoldWeight
                ws.Cells("N11").Style.Font.UnderlineStyle = UnderlineStyle.Single
            ElseIf DR("PMCategoryID").ToString = "3" Then 'CM
                ws.Cells("R11").Style.Font.Weight = ExcelFont.BoldWeight
                ws.Cells("R11").Style.Font.UnderlineStyle = UnderlineStyle.Single
            ElseIf DR("PMCategoryID").ToString = "4" Then 'Set-up/TC
                ws.Cells("V11").Style.Font.Weight = ExcelFont.BoldWeight
                ws.Cells("V11").Style.Font.UnderlineStyle = UnderlineStyle.Single
            Else 'Others
                ws.Cells("AA11").Style.Font.Weight = ExcelFont.BoldWeight
                ws.Cells("AA11").Style.Font.UnderlineStyle = UnderlineStyle.Single
            End If

            'If DR("MCStatus").ToString = "Running" Then
            '    ws.Cells("C10").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("C10").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'Else
            '    ws.Cells("F10").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("F10").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'End If

            'If DR("NGDetectionCircumtances").ToString = "Alarm Occurs" Then
            '    ws.Cells("K11").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("K11").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'ElseIf DR("NGDetectionCircumtances").ToString = "BM Occurs" Then
            '    ws.Cells("O11").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("O11").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'ElseIf DR("NGDetectionCircumtances").ToString = "Ninshiki NG" Then
            '    ws.Cells("S11").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("S11").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'ElseIf DR("NGDetectionCircumtances").ToString = "OP Inspection" Then
            '    ws.Cells("K12").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("K12").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'ElseIf DR("NGDetectionCircumtances").ToString = "QC Inspection" Then
            '    ws.Cells("O12").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("O12").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'ElseIf DR("NGDetectionCircumtances").ToString = "Others" Then
            '    ws.Cells("S12").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("S12").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'End If

            ws.Cells("AO5").Value = DR("RequestedBy").ToString 'OP ID No.
            ws.Cells("AO5").Style.WrapText = True
            ws.Cells("AU5").Value = DR("GLConfirmOPReqBy").ToString 'GL ID No.
            If (DR("PMConfirmGLOPReqBy").ToString = DR("RepairedByEnd").ToString) Then
                ws.Cells("BA5").Value = DR("PMConfirmGLOPReqBy").ToString()  'PM ID No.
            Else
                ws.Cells("BA5").Value = DR("PMConfirmGLOPReqBy").ToString() & ", " & DR("RepairedByEnd").ToString()
            End If
            ws.Cells("BG5").Value = DR("GLRepairConfirmationBy").ToString 'GL ID No.
            ws.Cells("BN5").Value = DR("EndBMBy").ToString 'PM ID No.
            'ws.Cells("AS74").Value = DR("EndBMBy").ToString 'PM ID No.

            'If DR("GLRepairConfirmationBy").ToString <> "" Then
            '    ws.Cells("AD68").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'End If

            'If DR("RepairedByEnd").ToString() <> "" Then
            '    ws.Cells("AD70").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'End If

            ws.Cells("BA13").Value = DR("MCNo").ToString 'M/C No
            ws.Cells("BA12").Value = DR("MCType").ToString 'M/CT ype
            'ws.Cells("AK14").Value = DR("LineLoc").ToString 'Field Name Change to Line Loc - 6-3-2019
            'ws.Cells("AK16").Value = DR("LOTNo").ToString 'Lot No
            'ws.Cells("AK18").Value = DR("DeviceName").ToString 'Device Name
            'ws.Cells("AK20").Value = DR("OccurrenceDate").ToString 'Time Requested
            'ws.Cells("AA20").Value = DR("WaferNo").ToString 'Wafer No / New Field Added - 6-3-2019
            ws.Cells("BA18").Value = DR("StartOfRepair").ToString 'Time Start
            ws.Cells("BA19").Value = DR("EndOfRepair").ToString 'Time Ended 
            ws.Cells("H12").Value = DDLOPBMUnitID.SelectedItem.Text

            ws.Cells("AA21").Value = DR("LotNo1").ToString
            ws.Cells("AA22").Value = DR("LotNo2").ToString
            ws.Cells("AJ21").Value = DR("LotNo3").ToString
            ws.Cells("AJ22").Value = DR("LotNo4").ToString

            ws.Cells("H13").Value = ddlRequestItem.SelectedItem.Text
            ws.Cells("H15").Value = DR("HowCN").ToString
            ws.Cells("H17").Value = DR("WhyCN").ToString
            'ws.Cells("D17").Value = DR("RequestContent").ToString
            'ws.Cells("E23").Value = DR("ConditionAfterAdj").ToString & " " & DR("ConditionAfterAdjMin").ToString & "/" & DR("ConditionAfterAdjMax").ToString
            'ws.Cells("R20").Value = DR("AQI").ToString

            If (DR("TRC").ToString = "Yes") Then
                ws.Cells("S22").Style.Font.UnderlineStyle = UnderlineStyle.Single
            Else
                ws.Cells("U22").Style.Font.UnderlineStyle = UnderlineStyle.Single
            End If

            If (DR("AQIYN").ToString = "Yes") Then
                ws.Cells("V22").Style.Font.UnderlineStyle = UnderlineStyle.Single
            Else
                ws.Cells("X22").Style.Font.UnderlineStyle = UnderlineStyle.Single
            End If

            ws.Cells("K19").Value = DR("OccurrenceFreqQuantity").ToString & " / " & DR("OccurrenceFreqLotFrame").ToString
            ws.Cells("S19").Value = DR("OccurrenceFreq").ToString

            ws.Cells("M21").Value = DR("Prioritization")

            ws.Cells("L70").Value = DR("OccurenceRatePM")
            ws.Cells("D70").Value = DR("OccurenceRatePM1") & "\" & DR("OccurenceRatePM2")

            If DR("OPConfAfterWork").ToString = "Passed" Then
                ws.Cells("AD68").Style.Font.UnderlineStyle = UnderlineStyle.Single
            Else
                ws.Cells("AH68").Style.Font.UnderlineStyle = UnderlineStyle.Single
            End If

            If DR("PMConfAfterWork").ToString = "Passed" Then
                ws.Cells("AD70").Style.Font.UnderlineStyle = UnderlineStyle.Single
            Else
                ws.Cells("AH70").Style.Font.UnderlineStyle = UnderlineStyle.Single
            End If


            ws.Cells("BA30").Value = DR("WorkCheck")
            ws.Cells("AX34").Value = DR("WorkCheckBefore")
            ws.Cells("BH34").Value = DR("WorkCheckAfter")

            If DR("ReOccurenceMode").ToString = "None" Then
                ws.Cells("AM60").Style.Font.UnderlineStyle = UnderlineStyle.Single
            Else
                ws.Cells("AX60").Style.Font.UnderlineStyle = UnderlineStyle.Single
            End If

            ws.Cells("AZ24").Value = DR("DummyIn")
            ws.Cells("BL24").Value = DR("DummyOut")

            ws.Cells("BK61").Value = DR("RoBMTimes")
            ws.Cells("BA64").Value = DR("PMReqInsp")
            ws.Cells("AS65").Value = DR("FiveSMaintenance")
            ws.Cells("BG65").Value = DR("SafetyCheck")
            ws.Cells("AU66").Value = DR("ReqToOtherSec")
            ws.Cells("BD66").Value = DR("IfYes")

            ws.Cells("U64").Value = DR("InspectionResults") '
            ws.Cells("AW81").Value = tbxShiftLeader.Text
            ws.Cells("AW82").Value = tbxVeteranPM.Text
            ws.Cells("AW83").Value = tbxInCharge.Text
            ws.Cells("BI81").Value = tbxManager.Text
            If CBool(DR("MCStatGood")) Then
                ws.Cells("BM78").Value = "✔"
            End If

            If CBool(DR("MCStatNG")) Then
                ws.Cells("BM79").Value = "✔"
            End If

            If CBool(DR("MCStatTotal")) Then
                ws.Cells("BM80").Value = "✔"
            End If


            ws.Cells("K23").Value = DR("Situation")
            ws.Cells("G26").Value = DR("Why1")
            ws.Cells("G32").Value = DR("Why2")
            ws.Cells("G38").Value = DR("Why3")
            'ws.Cells("G32").Value = ddlWhy4.SelectedItem.Text
            ws.Cells("AK24").Value = Me.getBMWhyInfo(DR("Why4"), "BM4M")
            ws.Cells("AK30").Value = DR("AccreditorRemarks").ToString

            If DR("AccreditorRemarks").ToString <> "" Then
                ws.Cells(32, 36).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
            End If

            ws.Cells("AK44").Value = DR("AccreditorPMReply").ToString

            'ws.Cells("D70").Value = DR("ConditionAfterAdjMin").ToString & " / " & DR("ConditionAfterAdjMax").ToString
            'ws.Cells("K20").Value = DR("ConditionAfterAdj").ToString

            If DR("BMINSPN").ToString = "Non-Related" Then
                ws.Cells("BB85").Style.Font.UnderlineStyle = UnderlineStyle.Single
            ElseIf DR("BMINSPN").ToString = "PM Related" Then
                ws.Cells("BB86").Style.Font.UnderlineStyle = UnderlineStyle.Single
            ElseIf DR("BMINSPN").ToString = "OPM Related" Then
                ws.Cells("BK85").Style.Font.UnderlineStyle = UnderlineStyle.Single
            ElseIf DR("BMINSPN").ToString = "Others" Then
                ws.Cells("BK86").Style.Font.UnderlineStyle = UnderlineStyle.Single
            End If

            Dim CMethod As String = ""
            Dim ocapJudgement As String = ""
            Dim ocapmcnt As Integer = 0
            For Each gvr As GridViewRow In GridView4.Rows

                CMethod = gvr.Cells(1).Text
                ocapJudgement = CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue
                If ocapJudgement = "ABNORMAL" Then
                    ocapmcnt += 1

                    If ocapmcnt = 1 Then
                        ws.Cells("S14").Value = CMethod
                        ws.Cells("AA14").Value = ocapJudgement
                    ElseIf ocapmcnt = 2 Then
                        ws.Cells("S16").Value = CMethod
                        ws.Cells("AA16").Value = ocapJudgement
                    ElseIf ocapmcnt = 3 Then
                        ws.Cells("S18").Value = CMethod
                        ws.Cells("AA18").Value = ocapJudgement
                    End If

                End If



            Next



            Dim arrTSCData() As String = DR("TSCData").ToString().Split("|")
            If (arrTSCData.Length > 1) Then
                Dim arrResult() As String = arrTSCData(0).Split(",")
                Dim arrRemarks() As String = arrTSCData(1).Split(",")
                Dim arrActualValue() As String = arrTSCData(2).Split(",")
                Dim arrAction() As String = arrTSCData(3).Split(",")
                Dim arrAfterTreatment() As String = arrTSCData(4).Split(",")


                Dim xCtr As Integer = 0
                For i As Integer = 0 To arrResult.Length - 1
                    If arrAction(i) <> "" And arrActualValue(i) <> "" And arrAfterTreatment(i) <> "" Then
                        If xCtr = 0 Then
                            ws.Cells("E35").Value = arrAction(i)
                            ws.Cells("T35").Value = arrActualValue(i)
                            ws.Cells("V35").Value = arrAfterTreatment(i)
                        ElseIf xCtr = 1 Then
                            ws.Cells("E36").Value = arrAction(i)
                            ws.Cells("T36").Value = arrActualValue(i)
                            ws.Cells("V36").Value = arrAfterTreatment(i)
                        ElseIf xCtr = 2 Then
                            ws.Cells("E37").Value = arrAction(i)
                            ws.Cells("T37").Value = arrActualValue(i)
                            ws.Cells("V37").Value = arrAfterTreatment(i)
                        ElseIf xCtr = 3 Then
                            ws.Cells("E38").Value = arrAction(i)
                            ws.Cells("T38").Value = arrActualValue(i)
                            ws.Cells("V38").Value = arrAfterTreatment(i)
                        ElseIf xCtr = 4 Then
                            ws.Cells("E39").Value = arrAction(i)
                            ws.Cells("T39").Value = arrActualValue(i)
                            ws.Cells("V39").Value = arrAfterTreatment(i)
                        End If

                        xCtr += 1
                    End If
                Next

            End If

            ws.Cells("D50").Value = DR("Treatment1").ToString
            ws.Cells("O50").Value = DR("TreatmentBefore1").ToString
            ws.Cells("R50").Value = DR("TreatmentAfter1").ToString
            'If DR("Treatment6").ToString IsNot "" Then majorCauseContent = DR("Treatment6").ToString

            ws.Cells("D52").Value = DR("Treatment2").ToString
            ws.Cells("O52").Value = DR("TreatmentBefore2").ToString
            ws.Cells("R52").Value = DR("TreatmentAfter2").ToString
            'If DR("Treatment7").ToString IsNot "" Then majorCauseContent = DR("Treatment7").ToString

            ws.Cells("D54").Value = DR("Treatment3").ToString
            ws.Cells("O54").Value = DR("TreatmentBefore3").ToString
            ws.Cells("R54").Value = DR("TreatmentAfter3").ToString
            'If DR("Treatment8").ToString IsNot "" Then majorCauseContent = DR("Treatment8").ToString

            ws.Cells("D56").Value = DR("Treatment4").ToString
            ws.Cells("O56").Value = DR("TreatmentBefore4").ToString
            ws.Cells("R56").Value = DR("TreatmentAfter4").ToString
            'If DR("Treatment9").ToString IsNot "" Then majorCauseContent = DR("Treatment9").ToString

            ws.Cells("D58").Value = DR("Treatment5").ToString
            ws.Cells("O58").Value = DR("TreatmentBefore5").ToString
            ws.Cells("R58").Value = DR("TreatmentAfter5").ToString
            'If DR("Treatment10").ToString IsNot "" Then majorCauseContent = DR("Treatment10").ToString

            ws.Cells("D60").Value = DR("Treatment6").ToString
            ws.Cells("O60").Value = DR("TreatmentBefore6").ToString
            ws.Cells("R60").Value = DR("TreatmentAfter6").ToString
            'If DR("Treatment11").ToString IsNot "" Then majorCauseContent = DR("Treatment11").ToString

            ws.Cells("D61").Value = DR("Treatment7").ToString
            ws.Cells("O61").Value = DR("TreatmentBefore7").ToString
            ws.Cells("R61").Value = DR("TreatmentAfter7").ToString
            'If DR("Treatment12").ToString IsNot "" Then majorCauseContent = DR("Treatment12").ToString

            ws.Cells("D62").Value = DR("Treatment8").ToString
            ws.Cells("O62").Value = DR("TreatmentBefore8").ToString
            ws.Cells("R62").Value = DR("TreatmentAfter8").ToString
            'If DR("Treatment13").ToString IsNot "" Then majorCauseContent = DR("Treatment13").ToString

            ws.Cells("D63").Value = DR("Treatment9").ToString
            ws.Cells("O63").Value = DR("TreatmentBefore9").ToString
            ws.Cells("R63").Value = DR("TreatmentAfter9").ToString
            'If DR("Treatment14").ToString IsNot "" Then majorCauseContent = DR("Treatment14").ToString

            ws.Cells("D64").Value = DR("Treatment10").ToString
            ws.Cells("O64").Value = DR("TreatmentBefore10").ToString
            ws.Cells("R64").Value = DR("TreatmentAfter10").ToString

            ws.Cells("D65").Value = DR("Treatment11").ToString
            ws.Cells("O65").Value = DR("TreatmentBefore11").ToString
            ws.Cells("R65").Value = DR("TreatmentAfter11").ToString


            ws.Cells("N66").Value = DR("MajorTreatment").ToString

            ws.Cells("AN73").Value = DR("ChangePartsName1").ToString
            ws.Cells("AV73").Value = DR("ChangePartsType1").ToString
            ws.Cells("BE73").Value = DR("ChangePartsQty1").ToString
            ws.Cells("BI73").Value = If(DR("ChangePartsName1").ToString IsNot "", DR("ChangePartsNewReworked1").ToString, "")

            ws.Cells("AN74").Value = DR("ChangePartsName2").ToString
            ws.Cells("AV74").Value = DR("ChangePartsType2").ToString
            ws.Cells("BE74").Value = DR("ChangePartsQty2").ToString
            ws.Cells("BE74").Value = If(DR("ChangePartsName2").ToString IsNot "", DR("ChangePartsNewReworked2").ToString, "")

            ws.Cells("AN75").Value = DR("ChangePartsName3").ToString
            ws.Cells("AV75").Value = DR("ChangePartsType3").ToString
            ws.Cells("BE75").Value = DR("ChangePartsQty3").ToString
            ws.Cells("BE75").Value = If(DR("ChangePartsName3").ToString IsNot "", DR("ChangePartsNewReworked3").ToString, "")

            'ws.Cells("AF62").Value = DR("ChangePartsName4").ToString
            'ws.Cells("AL62").Value = DR("ChangePartsType4").ToString
            'ws.Cells("AT62").Value = DR("ChangePartsQty4").ToString
            'ws.Cells("AV62").Value = If(DR("ChangePartsName4").ToString IsNot "", DR("ChangePartsNewReworked4").ToString, "")

            'ws.Cells("AF63").Value = DR("ChangePartsName5").ToString
            'ws.Cells("AL63").Value = DR("ChangePartsType5").ToString
            'ws.Cells("AT63").Value = DR("ChangePartsQty5").ToString
            'ws.Cells("AV63").Value = If(DR("ChangePartsName5").ToString IsNot "", DR("ChangePartsNewReworked5").ToString, "")

            Dim wtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("OccurrenceDate").ToString), CDate(DR("PMConfirmGLOPReqDate").ToString)) 'convert it to min instead of hour
            ws.Cells("BA21").Value = wtTotal.ToString 'WT
            Dim rtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) 'convert it to min instead of hour
            'ws.Cells("AW26").Value = rtTotal.ToString 'RT

            'ws.Cells("AJ29").Value = DR("DummyIn").ToString
            'ws.Cells("AT29").Value = DR("DummyOut").ToString

            'If DR("MotionSafetyCoverSwitch").ToString = "Passed" Then
            '    ws.Cells("AN47").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'ElseIf DR("MotionSafetyCoverSwitch").ToString = "Failed" Then
            '    ws.Cells("AP47").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'End If

            'ws.Pictures.Add(Server.MapPath(Me.RetPFImg(DR("MotionSafetyCoverSwitch").ToString)), "AS47", 72, 24, LengthUnit.Pixel)

            'ws.Pictures.Add(Server.MapPath(Me.RetPFImg(DR("Check5SAfterPMWork").ToString)), "AF52", 72, 24, LengthUnit.Pixel)

            'ws.Pictures.Add(Server.MapPath(Me.RetPFImg(DR("SelconReg").ToString)), "AF52", 72, 24, LengthUnit.Pixel)

            'ws.Cells("AI52").Value = DR("SelconRegValue").ToString

            'ws.Cells("AR51").Value = DR("PrevAdjStatus").ToString

            'ws.Cells("AS52").Value = DR("PrevAdjValue").ToString

            'sky

            'If DR("InspectionReq") = "Yes" Then
            '    ws.Cells("AB46").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'ElseIf DR("InspResults") = "No" Then
            '    ws.Cells("AD46").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'End If

            ws.Cells("AC46").Value = DR("InspectionReq").ToString

            ws.Cells("AB50").Value = DR("InspQtyNeeded").ToString

            ws.Cells("AB53").Value = DR("CheckItem").ToString
            'ws.Cells("AB49").Value = DR("CheckItem1").ToString
            'ws.Cells("X50").Value = DR("CheckItem2").ToString
            'ws.Cells("AB50").Value = DR("CheckItem3").ToString

            ws.Cells("L72").Value = DR("LotNoForInspection").ToString
            ws.Cells("AB72").Value = DR("DeviceforInspection").ToString

            ws.Cells("B85").Value = DR("RepairedByEnd").ToString

            ws.Cells("G85").Value = Me.getProcCodes(DR("BMCategoryID").ToString, "PMCategory", "PMCategoryID", "PMCategory")
            ws.Cells("L85").Value = Me.getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent")
            ws.Cells("Q85").Value = Me.getProcCodes(DR("BMCaseID").ToString, "BMCase", "BMCaseID", "BMCase")
            ws.Cells("V85").Value = Me.getProcCodes(DR("BMUnitID").ToString, "BMMCUnit", "BMMCUnitID", "BMMCUnit")
            ws.Cells("AA85").Value = Me.getProcCodes(DR("BMPointID").ToString, "BMPoint", "BMPointID", "BMPoint")
            ws.Cells("AF85").Value = Me.getProcCodes(DR("BMWorkContentID").ToString, "BMWorkContent", "BMWorkContentID", "BMWorkContent")
            ws.Cells("AK85").Value = Me.getProcCodes(DR("Why4").ToString, "BMWhy", "BMWhyID", "BMWhy")
            ws.Cells("AP85").Value = ddlPrevMeasureID.SelectedItem.Text

            ws.Pictures.Add(Server.MapPath(DR("Illustration").ToString), "Z13", 205, 145, LengthUnit.Pixel)

            If ddlBMContentID.SelectedItem.Text = "QUALITY" Then
                ws.Cells("AC59").Value = "Yes"
            Else
                ws.Cells("AC59").Value = "No"
            End If

            Dim _OtherUnitCheckData As String = DR("OtherUnitCheck").ToString
            If _OtherUnitCheckData <> "" Then
                Dim arrOtherUnitCheckData() As String = _OtherUnitCheckData.Split("|")
                If arrOtherUnitCheckData.Length = 3 Then
                    Dim arrOtherUnitCheckDataVal1() As String = arrOtherUnitCheckData(0).Split(",")
                    If tbxMCUnit1.SelectedItem.Text <> "Select" Then
                        ws.Cells("AN77").Value = tbxMCUnit1.SelectedItem.Text
                    End If
                    ws.Cells("AV77").Value = arrOtherUnitCheckDataVal1(1)
                    ws.Cells("AX77").Value = arrOtherUnitCheckDataVal1(2)
                    If arrOtherUnitCheckDataVal1(3) <> "0" Then
                        ws.Cells("AZ77").Value = arrOtherUnitCheckDataVal1(3)
                    End If

                    Dim arrOtherUnitCheckDataVal2() As String = arrOtherUnitCheckData(1).Split(",")
                    If tbxMCUnit2.SelectedItem.Text <> "Select" Then
                        ws.Cells("AN78").Value = tbxMCUnit2.SelectedItem.Text
                    End If
                    ws.Cells("AV78").Value = arrOtherUnitCheckDataVal2(1)
                    ws.Cells("AX78").Value = arrOtherUnitCheckDataVal2(2)
                    If arrOtherUnitCheckDataVal2(3) <> "0" Then
                        ws.Cells("AZ78").Value = arrOtherUnitCheckDataVal2(3)
                    End If

                    Dim arrOtherUnitCheckDataVal3() As String = arrOtherUnitCheckData(2).Split(",")
                    If tbxMCUnit3.SelectedItem.Text <> "Select" Then
                        ws.Cells("AN79").Value = tbxMCUnit3.SelectedItem.Text
                    End If
                    ws.Cells("AV79").Value = arrOtherUnitCheckDataVal3(1)
                    ws.Cells("AZ79").Value = arrOtherUnitCheckDataVal3(2)
                    If arrOtherUnitCheckDataVal3(3) <> "0" Then
                        ws.Cells("AZ79").Value = arrOtherUnitCheckDataVal3(3)

                    End If
                End If
            End If

            ws.Cells("J83").Value = DR("OtherQuality").ToString()

            Dim _QCData As String = DR("QCData").ToString
            If _QCData <> "" Then
                Dim arrQCData() As String = _QCData.Split("|")
                If arrQCData.Length = 9 Then
                    Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal1(0))), "W75", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal1(1))), "AC75", 72, 24, LengthUnit.Pixel)

                    Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal2(0))), "W76", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal2(1))), "AC76", 72, 24, LengthUnit.Pixel)

                    Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal3(0))), "W77", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal3(1))), "AC77", 72, 24, LengthUnit.Pixel)

                    Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal4(0))), "W78", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal4(1))), "AC78", 72, 24, LengthUnit.Pixel)

                    Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal5(0))), "W79", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal5(1))), "AC79", 72, 24, LengthUnit.Pixel)

                    Dim arrQCDataVal6() As String = arrQCData(5).Split(",")
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal6(0))), "W80", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal6(1))), "AC80", 72, 24, LengthUnit.Pixel)

                    Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal7(0))), "W81", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal7(1))), "AC81", 72, 24, LengthUnit.Pixel)

                    Dim arrQCDataVal8() As String = arrQCData(7).Split(",")
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal8(0))), "W82", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal8(1))), "AC82", 72, 24, LengthUnit.Pixel)

                    Dim arrQCDataVal9() As String = arrQCData(8).Split(",")
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal9(0))), "W83", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrQCDataVal9(1))), "AC83", 72, 24, LengthUnit.Pixel)

                End If
            End If

            Dim _CPData As String = DR("CPData").ToString
            If _CPData <> "" Then
                Dim arrCPData() As String = _CPData.Split("|")
                If arrCPData.Length = 3 Then
                    Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                    Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                    Dim arrCPDataVal3() As String = arrCPData(2).Split(",")

                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal1(0))), "AQ54", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal1(1))), "AV54", 72, 24, LengthUnit.Pixel)

                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal2(0))), "AQ55", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal2(1))), "AV55", 72, 24, LengthUnit.Pixel)

                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal3(0))), "AQ56", 72, 24, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal3(1))), "AV56", 72, 24, LengthUnit.Pixel)

                End If
            End If
            'ws.Cells("Z20").Value = tbxKanagataNo.Text

            'If DR("DroppedWork").ToString = "With" Then
            'ws.Cells("AI34").Value = DR("DroppedWorkBeforePM").ToString
            'ws.Cells("AS34").Value = DR("DroppeWorkAfterPM").ToString
            'End If

            ws.Cells("AW44").Value = DR("ConBeforeAfterAdjItem1").ToString
            ws.Cells("BB44").Value = DR("ConBeforeAfterAdjValue1").ToString
            ws.Cells("AW47").Value = DR("ConBeforeAfterAdjItem2").ToString
            ws.Cells("BB47").Value = DR("ConBeforeAfterAdjValue2").ToString
            ws.Cells("AW50").Value = DR("ConBeforeAfterAdjItem3").ToString
            ws.Cells("BB50").Value = DR("ConBeforeAfterAdjValue3").ToString

            ws.Cells("BI44").Value = DR("ConBeforeAfterAdjItem1").ToString
            ws.Cells("BN44").Value = DR("ConBeforeAfterAdjValue4").ToString
            ws.Cells("BI47").Value = DR("ConBeforeAfterAdjItem2").ToString
            ws.Cells("BN47").Value = DR("ConBeforeAfterAdjValue5").ToString
            ws.Cells("BI50").Value = DR("ConBeforeAfterAdjItem3").ToString
            ws.Cells("BN50").Value = DR("ConBeforeAfterAdjValue6").ToString

            If DR("RPMRelAdj").ToString = "Yes" Then
                'ws.Cells("AM48").Style.Font.Weight = ExcelFont.BoldWeight
                ws.Cells("BC67").Style.Font.UnderlineStyle = UnderlineStyle.Single
            ElseIf DR("RPMRelAdj").ToString = "No" Then
                'ws.Cells("AO48").Style.Font.Weight = ExcelFont.BoldWeight
                ws.Cells("BJ67").Style.Font.UnderlineStyle = UnderlineStyle.Single
            End If

            ws.Cells("AK70").Value = DR("RPMStandard").ToString
            ws.Cells("AV70").Value = DR("RPMBefore").ToString
            ws.Cells("BG70").Value = DR("RPMAfter").ToString


            'ws.Cells("AS41").Value = DR("ReqSATInsp").ToString
            'If DR("ReqSATInsp").ToString = "With" Then
            '    ws.Pictures.Add(Server.MapPath(Me.RetPFImg(DR("SATInspResultStatus").ToString)), "AM42", 72, 24, LengthUnit.Pixel)
            '    ws.Cells("AQ42").Value = DR("SATInspResult").ToString
            'End If

            'ws.Pictures.Add(Server.MapPath(Me.RetPFImg(DR("CheckSensorColorNo").ToString)), "AS43", 72, 24, LengthUnit.Pixel).Position.Mode = PositioningMode.Move


            'ws.Pictures.Add(Server.MapPath(Me.RetPFImg(DR("CheckSensorReaction").ToString)), "AS45", 72, 24, LengthUnit.Pixel)

            'If DR("PkgDevFixed").ToString = "" Then
            'ElseIf DR("PkgDevFixed").ToString = "YES" Then
            '    ws.Cells("AS66").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("AS66").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'ElseIf DR("PkgDevFixed").ToString = "NO" Then
            '    ws.Cells("AX66").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("AX66").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'End If

            'If DR("PartsRepCommon").ToString = "" Then
            'ElseIf DR("PartsRepCommon").ToString = "YES" Then
            '    ws.Cells("AS68").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("AS68").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'ElseIf DR("PartsRepCommon").ToString = "NO" Then
            '    ws.Cells("AX68").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("AX68").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'End If

            'If DR("SetSTDCommon").ToString = "" Then
            'ElseIf DR("SetSTDCommon").ToString = "YES" Then
            '    ws.Cells("AS70").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("AS70").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'ElseIf DR("SetSTDCommon").ToString = "NO" Then
            '    ws.Cells("AX70").Style.Font.Weight = ExcelFont.BoldWeight
            '    ws.Cells("AX70").Style.Font.UnderlineStyle = UnderlineStyle.Single
            'End If

            'ws.Cells("AF73").Value = DR("PKGDev1A").ToString
            'ws.Cells("AL73").Value = DR("PKGDev1B").ToString
            'ws.Cells("AF74").Value = DR("PKGDev2A").ToString
            'ws.Cells("AL74").Value = DR("PKGDev2B").ToString
            'ws.Cells("AF75").Value = DR("PKGDev3A").ToString
            'ws.Cells("AL75").Value = DR("PKGDev3B").ToString
            'ws.Cells("AF76").Value = DR("PKGDev4A").ToString
            'ws.Cells("AL76").Value = DR("PKGDev4B").ToString
            'ws.Cells("AF77").Value = DR("PKGDev5A").ToString
            'ws.Cells("AL77").Value = DR("PKGDev5B").ToString


            ws.Cells("U59").Value = DR("RequesttoPD").ToString
            ws.Cells("AC59").Value = DR("PDConfirmation").ToString
            If DR("InspectionResults").ToString = "Yes" Then
                ws.Cells("AE46").Style.Font.UnderlineStyle = UnderlineStyle.Single
            Else
                ws.Cells("AI46").Style.Font.UnderlineStyle = UnderlineStyle.Single
            End If
            ws.Cells("AC64").Value = DR("PDTreatmentIncharge").ToString
            ws.Cells("X61").Value = DR("InspValue").ToString
            'ws.Cells("W53").Value = DR("InspResults").ToString
            ws.Cells("AF61").Value = DR("InspValue2").ToString
            'ws.Cells("AC53").Value = DR("InspResults2").ToString

            If DR("BMStatusID") = "14" Then
                If DR("AcredPMCategoryID").ToString <> DR("BMCategoryID").ToString Then
                    'ws.Cells(72, 4).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    ws.Cells("G85").Value = Me.getProcCodes(DR("AcredPMCategoryID").ToString, "PMCategory", "PMCategoryID", "PMCategory")
                End If

                If DR("AcredBMContentID").ToString <> DR("BMContentID").ToString Then
                    'ws.Cells(72, 7).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    ws.Cells("L85").Value = Me.getProcCodes(DR("AcredBMContentID").ToString, "BMContent", "BMContentID", "BMContent")


                    'ws.Cells(59, 29).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    'If ddlAccBMContentID.SelectedItem.Text = "QUALITY" Then
                    '    ws.Cells("AC59").Value = "Yes"
                    'Else
                    '    ws.Cells("AC59").Value = "No"
                    'End If

                End If

                If DR("AcredBMCaseID").ToString <> DR("BMCaseID").ToString Then
                    'ws.Cells(72, 10).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    ws.Cells("Q85").Value = Me.getProcCodes(DR("AcredBMCaseID").ToString, "BMCase", "BMCaseID", "BMCase")
                End If

                If DR("AcredBMMCUnitID").ToString <> DR("BMUnitID").ToString Then
                    'ws.Cells(72, 13).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    ws.Cells("V85").Value = Me.getProcCodes(DR("AcredBMMCUnitID").ToString, "BMMCUnit", "BMMCUnitID", "BMMCUnit")
                End If

                If DR("AcredBMPointID").ToString <> DR("BMPointID").ToString Then
                    'ws.Cells(72, 16).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    ws.Cells("AA85").Value = Me.getProcCodes(DR("AcredBMPointID").ToString, "BMPoint", "BMPointID", "BMPoint")
                End If

                If DR("AcredBMWorkContentID").ToString <> DR("BMWorkContentID").ToString Then
                    'ws.Cells(72, 19).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    ws.Cells("AF85").Value = Me.getProcCodes(DR("AcredBMWorkContentID").ToString, "BMWorkContent", "BMWorkContentID", "BMWorkContent")
                End If

                If DR("Why4").ToString <> DR("AcredBMCauseID").ToString Then
                    'ws.Cells(72, 22).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    ws.Cells("AK85").Value = Me.getProcCodes(DR("AcredBMCauseID").ToString, "BMWhy", "BMWhyID", "BMWhy")
                End If

                'If DR("AcredPREVMeasureID").ToString <> DR("PrevMeasureID").ToString Then
                '    ws.Cells(72, 25).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '    ws.Cells("AP85").Value = Me.getProcCodes(DR("AcredPREVMeasureID").ToString, "PREVMeasure", "PREVMeasureID", "PREVMeasure")
                'End If
            End If

            If DR("PMRemarks").ToString = "Pass" Then
                ws.Cells("AX84").Value = "✔"
            ElseIf DR("PMRemarks").ToString = "Fail" Then
                ws.Cells("AX85").Value = "✔"
            ElseIf DR("PMRemarks").ToString = "Fail->Pass" Then
                ws.Cells("AX86").Value = "✔"
            End If

            'sky
            'Change Parts
            'ws.Cells("AF59").Value = DR("ChangePartsName1") 'Item Name
            'ws.Cells("AL59").Value = DR("ChangePartsType1") 'Type
            'ws.Cells("AT59").Value = DR("ChangePartsQty1") 'QTY
            'ws.Cells("AV59").Value = DR("ChangePartsNewReworked1") 'New / Reworked
            'ws.Cells("AF60").Value = DR("ChangePartsName2") 'Item Name
            'ws.Cells("AL60").Value = DR("ChangePartsType2") 'Type
            'ws.Cells("AT60").Value = DR("ChangePartsQty2") 'QTY
            ''ws.Cells("AV60").Value = DR("ChangePartsNewReworked2") 'New / Reworked
            'ws.Cells("AF61").Value = DR("ChangePartsName3") 'Item Name
            'ws.Cells("AL61").Value = DR("ChangePartsType3") 'Type/
            'ws.Cells("AT61").Value = DR("ChangePartsQty3") 'QTY
            'ws.Cells("AV61").Value = DR("ChangePartsNewReworked3") 'New / Reworked
            'ws.Cells("AF62").Value = DR("ChangePartsName4") 'Item Name
            'ws.Cells("AL62").Value = DR("ChangePartsType4") 'Type
            'ws.Cells("AT62").Value = DR("ChangePartsQty4") 'QTY
            'ws.Cells("AV62").Value = DR("ChangePartsNewReworked4") 'New / Reworked
            'ws.Cells("AF63").Value = DR("ChangePartsName5") 'Item Name
            'ws.Cells("AL63").Value = DR("ChangePartsType5") 'Type
            'ws.Cells("AT63").Value = DR("ChangePartsQty5") 'QTY
            'ws.Cells("AV63").Value = DR("ChangePartsNewReworked5") 'New / Reworked

            '"✔" "☑" Ⓐ,Ⓑ, Ⓒ

            'ws.Pictures.Add(Server.MapPath("~\Assets\Images\FL\FLMC.jpg"), "A22")

            'ws.Cells("A10").Style.IsTextVertical = True
            'ws.Cells("A10").Style.ShrinkToFit = True
            'ws.Cells("A22").Style.Rotation = 75
            'ws.Cells("A22").Style.VerticalAlignment =
            'ws.Cells("A22").Style.IsTextVertical = True
            'ws.Cells("A22").Style.ShrinkToFit = True
            'ws.Cells("A22").Style.Rotation 
            'ws.Cells("A22").Style.WrapText = True
            ' ws.Cells("A22").Style.VerticalAlignment = VerticalAlignmentStyle.Justify
            'ws.Cells("A59").Style.IsTextVertical = True
            'ws.Cells("A59").Style.ShrinkToFit = True
            'ws.Cells("C22").Style.IsTextVertical = True
            'ws.Cells("C22").Style.ShrinkToFit = True
            'ws.Cells("C26").Style.IsTextVertical = True
            'ws.Cells("C26").Style.ShrinkToFit = True
            'ws.Cells("C33").Style.IsTextVertical = True
            'ws.Cells("C33").Style.ShrinkToFit = True
            'ws.Cells("C55").Style.IsTextVertical = True
            'ws.Cells("C55").Style.ShrinkToFit = True
            'ws.Cells("C62").Style.IsTextVertical = True
            'ws.Cells("C62").Style.ShrinkToFit = True
            'ws.Cells("C65").Style.IsTextVertical = True
            'ws.Cells("C65").Style.ShrinkToFit = True
            'ws.Cells("C68").Style.IsTextVertical = True
            'ws.Cells("C68").Style.ShrinkToFit = True
            'ws.Cells("Q62").Style.IsTextVertical = True
            'ws.Cells("Q62").Style.ShrinkToFit = True
            'ws.Cells("Q64").Style.IsTextVertical = True
            'ws.Cells("Q64").Style.ShrinkToFit = True
            'ws.Cells("Q66").Style.IsTextVertical = True
            'ws.Cells("Q66").Style.ShrinkToFit = True
            'ws.Cells("AF53").Style.IsTextVertical = True
            'ws.Cells("AF53").Style.ShrinkToFit = True
            'ws.Cells("C55").Style.IsTextVertical = True
            'ws.Cells("C55").Style.ShrinkToFit = True

            'Total Waiting Time/Stop Time
            ws.Cells("BA22").Value = DR("TotalStopTime").ToString


            ws.Cells("M72").Style.ShrinkToFit = True 'Position
            'ws.Cells("D72").Style.ShrinkToFit = True 'PM Category
            ws.Cells("G72").Style.ShrinkToFit = True 'BM Content
            ws.Cells("J72").Style.ShrinkToFit = True 'Case
            ws.Cells("M74").Style.ShrinkToFit = True 'Machine Unit
            ws.Cells("P74").Style.ShrinkToFit = True 'Position
            ws.Cells("S72").Style.ShrinkToFit = True 'Work Content
            ws.Cells("V72").Style.ShrinkToFit = True 'BM Cause
            ws.Cells("Y72").Style.ShrinkToFit = True 'Preventive Measure


            ws.PrintOptions.BottomMargin = (0)
            ws.PrintOptions.LeftMargin = (0)
            ws.PrintOptions.TopMargin = (0)
            ws.PrintOptions.RightMargin = (0)
            ws.PrintOptions.FitToPage = True
            ws.PrintOptions.PaperType = PaperType.A4
            ws.PrintOptions.HorizontalCentered = True
            ws.PrintOptions.VerticalCentered = True
            ws.PrintOptions.Portrait = True



            Dim response As HttpResponse = Me.Response
            If isPdf = True Then
                wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".pdf", New PdfSaveOptions() With {.SelectionType = SelectionType.EntireFile})
            Else
                wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".xlsx")
            End If

        Loop
        oConn.Close()


    End Sub

    Private Function getProcCodes(procCodeID As String, tableName As String, procCodeIDCrit As String, retValue As String) As String
        Dim oConn As New SqlConnection
        Dim pCodes As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "Select " & retValue & " FROM " & tableName & " Where " & procCodeIDCrit & "=" & procCodeID & ""
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            pCodes = DR(retValue).ToString
        Loop
        oConn.Close()

        Return pCodes

    End Function

    Private Function RetPFImg(valPF As String) As String
        Select Case valPF.Trim
            Case "Passed"
                Return "~/Assets/Images/PBox2.png"
            Case "Failed"
                Return "~/Assets/Images/FBox2.png"
            Case Else
                Return "~/Assets/Images/PFNBox2.png"
        End Select
    End Function

    Private Function RetABCImg(valABC As String) As String
        Select Case valABC.Trim
            Case "A"
                Return "~/Assets/Images/ABox.png"
            Case "B"
                Return "~/Assets/Images/BBox.png"
            Case "C"
                Return "~/Assets/Images/CBox.png"
            Case Else
                Return "~/Assets/Images/NBox.png"
        End Select
    End Function

    Private Function RetABCVal(valABC As String, origABC As String, wsCells As String) As String
        Select Case origABC.Trim
            Case "A"
                If valABC = origABC Then
                    Return "Ⓐ"
                Else
                    Return origABC
                End If
            Case "B"
                If valABC = origABC Then
                    Return "Ⓑ"
                Else
                    Return origABC
                End If
            Case "C"
                If valABC = origABC Then
                    Return "Ⓒ"
                Else
                    Return origABC
                End If
            Case Else
                Return origABC
        End Select
    End Function

    Protected Sub btnPrintPDF_Click(sender As Object, e As EventArgs) Handles btnPrintPDF.Click
        BMPrint(Me.lblbmID.Text, True)
    End Sub

    Private Function isOCAPExist(BMCaseID As String)
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("Select COUNT(*) As rCount FROM gridBMOCAP WHERE BMCaseID='" & BMCaseID & "' ", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        If myReader("rCount").ToString() = "0" Then
                            Return False
                        Else
                            Return True
                        End If
                    End If
                End While

                Return False

                oConn.Close()
            End Using
        End Using

    End Function

    Private Function isTSCExist(BMCaseID As String)
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("Select COUNT(*) As rCount FROM gridTSC WHERE BMCaseID='" & BMCaseID & "' ", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        If myReader("rCount").ToString() = "0" Then
                            Return False
                        Else
                            Return True
                        End If
                    End If
                End While

                Return False

                oConn.Close()
            End Using
        End Using

    End Function

    Private Function GetOCAPData() As String
        Dim txtValue As String = ""
        Dim ddlValue As String = ""
        Dim ocapData As String = ""

        For Each gvr As GridViewRow In GridView4.Rows

            txtValue += CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Text & ","
            ddlValue += CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue & ","

        Next
        ocapData = txtValue & "|" & ddlValue

        Return ocapData
    End Function

    Private Function GetOCAPDATAAbnormal() As String
        Dim txtValue As String = ""
        Dim ddlValue As String = ""
        Dim ocapDataAB As String = ""
        Dim ictr As Integer

        For Each gvr As GridViewRow In GridView4.Rows
            ictr = gvr.RowIndex
            txtValue = CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Text
            If CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue = "ABNORMAL" Then
                ocapDataAB += GridView4.Rows(ictr).Cells(0).Text & " - ABNORMAL (" & txtValue & ") , "
            End If

        Next

        Return ocapDataAB
    End Function

    Private Sub SetOCAPData(_OCAPData As String)
        Dim arrOCAPData() As String = _OCAPData.ToString().Split("|")

        If arrOCAPData.Length = 2 Then
            Dim arrRemarks() As String = arrOCAPData(0).Split(",")
            Dim arrResult() As String = arrOCAPData(1).Split(",")

            Dim i = 0
            For Each gvr As GridViewRow In GridView4.Rows
                If i < arrResult.Length Then
                    CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Text = arrRemarks(i)
                    CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue = arrResult(i)
                End If
                i += 1
            Next
        End If
    End Sub
    Private Sub SetCPData(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 3 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                'Me.ddlCPDataUsed1.SelectedValue = arrCPDataVal1(0)
                'Me.ddlCPDataReplaced1.SelectedValue = arrCPDataVal1(1)

                'Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                'Me.ddlCPDataUsed2.SelectedValue = arrCPDataVal2(0)
                'Me.ddlCPDataReplaced2.SelectedValue = arrCPDataVal2(1)

                'Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                'Me.ddlCPDataUsed3.SelectedValue = arrCPDataVal3(0)
                'Me.ddlCPDataReplaced3.SelectedValue = arrCPDataVal3(1)
            End If
        End If
    End Sub

    Private Function GetCPData() As String
        Dim strData As String = ""
        'strData += Me.ddlCPDataUsed1.SelectedValue & "," & Me.ddlCPDataReplaced1.SelectedValue
        'strData += "|" & Me.ddlCPDataUsed2.SelectedValue & "," & Me.ddlCPDataReplaced2.SelectedValue
        'strData += "|" & Me.ddlCPDataUsed3.SelectedValue & "," & Me.ddlCPDataReplaced3.SelectedValue

        Return strData
    End Function

    Private Sub SetQCData(_QCData As String)
        If _QCData <> "" Then
            If _QCData <> "" Then
                Dim arrQCData() As String = _QCData.Split("|")
                If arrQCData.Length = 9 Then
                    Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                    Me.ddlQCDataBefore1.SelectedValue = arrQCDataVal1(0)
                    Me.ddlQCDataAfter1.SelectedValue = arrQCDataVal1(1)
                    Me.ddlQCDataQuality1.SelectedValue = arrQCDataVal1(2)

                    Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                    Me.ddlQCDataBefore2.SelectedValue = arrQCDataVal2(0)
                    Me.ddlQCDataAfter2.SelectedValue = arrQCDataVal2(1)
                    Me.ddlQCDataQuality2.SelectedValue = arrQCDataVal2(2)

                    Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                    Me.ddlQCDataBefore3.SelectedValue = arrQCDataVal3(0)
                    Me.ddlQCDataAfter3.SelectedValue = arrQCDataVal3(1)
                    Me.ddlQCDataQuality3.SelectedValue = arrQCDataVal3(2)

                    Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                    Me.ddlQCDataBefore4.SelectedValue = arrQCDataVal4(0)
                    Me.ddlQCDataAfter4.SelectedValue = arrQCDataVal4(1)
                    Me.ddlQCDataQuality4.SelectedValue = arrQCDataVal4(2)

                    Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                    Me.ddlQCDataBefore5.SelectedValue = arrQCDataVal5(0)
                    Me.ddlQCDataAfter5.SelectedValue = arrQCDataVal5(1)
                    Me.ddlQCDataQuality5.SelectedValue = arrQCDataVal5(2)

                    Dim arrQCDataVal6() As String = arrQCData(5).Split(",")
                    Me.ddlQCDataBefore6.SelectedValue = arrQCDataVal6(0)
                    Me.ddlQCDataAfter6.SelectedValue = arrQCDataVal6(1)
                    Me.ddlQCDataQuality6.SelectedValue = arrQCDataVal6(2)

                    Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                    Me.ddlQCDataBefore7.SelectedValue = arrQCDataVal7(0)
                    Me.ddlQCDataAfter7.SelectedValue = arrQCDataVal7(1)
                    Me.ddlQCDataQuality7.SelectedValue = arrQCDataVal7(2)

                    Dim arrQCDataVal8() As String = arrQCData(7).Split(",")
                    Me.ddlQCDataBefore8.SelectedValue = arrQCDataVal8(0)
                    Me.ddlQCDataAfter8.SelectedValue = arrQCDataVal8(1)
                    Me.ddlQCDataQuality8.SelectedValue = arrQCDataVal8(2)

                    Dim arrQCDataVal9() As String = arrQCData(8).Split(",")
                    Me.ddlQCDataBefore9.SelectedValue = arrQCDataVal9(0)
                    Me.ddlQCDataAfter9.SelectedValue = arrQCDataVal9(1)
                    Me.ddlQCDataQuality9.SelectedValue = arrQCDataVal9(2)

                End If
            End If
        End If
    End Sub

    Private Sub SetOtherUnitCheckData(_OtherUnitCheckData As String)
        If _OtherUnitCheckData <> "" Then
            If _OtherUnitCheckData <> "" Then
                Dim arrOtherUnitCheckData() As String = _OtherUnitCheckData.Split("|")
                If arrOtherUnitCheckData.Length = 3 Then
                    Dim arrOtherUnitCheckDataVal1() As String = arrOtherUnitCheckData(0).Split(",")
                    Me.tbxMCUnit1.SelectedValue = arrOtherUnitCheckDataVal1(0)
                    Me.tbxMCGood1.Text = arrOtherUnitCheckDataVal1(1)
                    Me.tbxMCNG1.Text = arrOtherUnitCheckDataVal1(2)
                    Me.tbxMCActionDone1.SelectedValue = arrOtherUnitCheckDataVal1(3)

                    Dim arrOtherUnitCheckDataVal2() As String = arrOtherUnitCheckData(1).Split(",")
                    Me.tbxMCUnit2.SelectedValue = arrOtherUnitCheckDataVal2(0)
                    Me.tbxMCGood2.Text = arrOtherUnitCheckDataVal2(1)
                    Me.tbxMCNG2.Text = arrOtherUnitCheckDataVal2(2)
                    Me.tbxMCActionDone2.SelectedValue = arrOtherUnitCheckDataVal2(3)

                    Dim arrOtherUnitCheckDataVal3() As String = arrOtherUnitCheckData(2).Split(",")
                    Me.tbxMCUnit3.SelectedValue = arrOtherUnitCheckDataVal3(0)
                    Me.tbxMCGood3.Text = arrOtherUnitCheckDataVal3(1)
                    Me.tbxMCNG3.Text = arrOtherUnitCheckDataVal3(2)
                    Me.tbxMCActionDone3.SelectedValue = arrOtherUnitCheckDataVal3(3)

                End If
            End If
        End If
    End Sub

    Private Function getQCData() As String
        Dim strData As String = ""
        strData += Me.ddlQCDataBefore1.SelectedValue & "," & Me.ddlQCDataAfter1.SelectedValue & "," & Me.ddlQCDataQuality1.SelectedValue
        strData += "|" & Me.ddlQCDataBefore2.SelectedValue & "," & Me.ddlQCDataAfter2.SelectedValue & "," & Me.ddlQCDataQuality2.SelectedValue
        strData += "|" & Me.ddlQCDataBefore3.SelectedValue & "," & Me.ddlQCDataAfter3.SelectedValue & "," & Me.ddlQCDataQuality3.SelectedValue
        strData += "|" & Me.ddlQCDataBefore4.SelectedValue & "," & Me.ddlQCDataAfter4.SelectedValue & "," & Me.ddlQCDataQuality4.SelectedValue
        strData += "|" & Me.ddlQCDataBefore5.SelectedValue & "," & Me.ddlQCDataAfter5.SelectedValue & "," & Me.ddlQCDataQuality5.SelectedValue
        strData += "|" & Me.ddlQCDataBefore6.SelectedValue & "," & Me.ddlQCDataAfter6.SelectedValue & "," & Me.ddlQCDataQuality6.SelectedValue
        strData += "|" & Me.ddlQCDataBefore7.SelectedValue & "," & Me.ddlQCDataAfter7.SelectedValue & "," & Me.ddlQCDataQuality7.SelectedValue
        strData += "|" & Me.ddlQCDataBefore8.SelectedValue & "," & Me.ddlQCDataAfter8.SelectedValue & "," & Me.ddlQCDataQuality8.SelectedValue
        strData += "|" & Me.ddlQCDataBefore9.SelectedValue & "," & Me.ddlQCDataAfter9.SelectedValue & "," & Me.ddlQCDataQuality9.SelectedValue

        Return strData
    End Function

    Private Function getOtherUnitCheckData() As String
        Dim strData As String = ""
        strData += Me.tbxMCUnit1.SelectedValue & "," & Me.tbxMCGood1.Text & "," & Me.tbxMCNG1.Text & "," & Me.tbxMCActionDone1.SelectedValue
        strData += "|" & Me.tbxMCUnit2.SelectedValue & "," & Me.tbxMCGood2.Text & "," & Me.tbxMCNG2.Text & "," & Me.tbxMCActionDone2.SelectedValue
        strData += "|" & Me.tbxMCUnit3.SelectedValue & "," & Me.tbxMCGood3.Text & "," & Me.tbxMCNG3.Text & "," & Me.tbxMCActionDone3.SelectedValue

        Return strData
    End Function

    Private Function GetTSCData() As String
        Dim ddlValue As String = ""
        Dim ddlValue2 As String = ""
        Dim ddlValue3 As String = ""
        Dim ddlValue4 As String = ""
        Dim ddlValue5 As String = ""
        Dim tscData As String = ""

        For Each gvr As GridViewRow In GridView3.Rows

            ddlValue += CType(gvr.FindControl("rblTSCResult"), RadioButtonList).SelectedValue & ","
            ddlValue2 += CType(gvr.FindControl("tbxTSCRemarks"), TextBox).Text & ","
            ddlValue3 += CType(gvr.FindControl("tbxTSCActualValue"), TextBox).Text & ","
            ddlValue4 += CType(gvr.FindControl("tbxTSCAction"), TextBox).Text & ","
            ddlValue5 += CType(gvr.FindControl("tbxTSCAfterTreatment"), TextBox).Text & ","
        Next
        tscData = ddlValue & "|" & ddlValue2 & "|" & ddlValue3 & "|" & ddlValue4 & "|" & ddlValue5

        Return tscData
    End Function

    Private Sub SetTSCData(_TSCData As String)
        Dim arrTSCData() As String = _TSCData.ToString().Split("|")
        If (arrTSCData.Length = 5) Then
            Dim arrResult() As String = arrTSCData(0).Split(",")
            Dim arrRemarks() As String = arrTSCData(1).Split(",")
            Dim arrActualValue() As String = arrTSCData(2).Split(",")
            Dim arrAction() As String = arrTSCData(3).Split(",")
            Dim arrAfterTreatment() As String = arrTSCData(4).Split(",")

            Dim i = 0
            For Each gvr As GridViewRow In GridView3.Rows
                If i < arrResult.Length Then
                    CType(gvr.FindControl("rblTSCResult"), RadioButtonList).SelectedValue = arrResult(i)
                    CType(gvr.FindControl("tbxTSCRemarks"), TextBox).Text = arrRemarks(i)
                    CType(gvr.FindControl("tbxTSCActualValue"), TextBox).Text = arrActualValue(i)
                    CType(gvr.FindControl("tbxTSCAction"), TextBox).Text = arrAction(i)
                    CType(gvr.FindControl("tbxTSCAfterTreatment"), TextBox).Text = arrAfterTreatment(i)
                End If

                i += 1
            Next
        End If

    End Sub

    Protected Sub btnGLInvalidOPReqOK_Click(sender As Object, e As EventArgs) Handles btnGLInvalidOPReqOK.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLGLConfirmOPReq", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "30")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("GLConfirmOPReq", "INVALID REQUEST")
                oCmd.Parameters.AddWithValue("GLConfirmOPReqReason", Me.tbxGLInvalidReason.Text)
                oCmd.Parameters.AddWithValue("GLConfirmOPReqBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("GLConfirmOPReqDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("GLAndon", Me.rdbGLAndon.SelectedValue)
                oCmd.Parameters.AddWithValue("GLAndon2", Me.rdbGLAndon2.SelectedValue)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLInvalid(_bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub cbtnPMApproveGLOPReq_Invalid_Click(sender As Object, e As EventArgs) Handles cbtnPMApproveGLOPReq_Invalid.Click

    End Sub

    Protected Sub btnAccRetPM_Click(sender As Object, e As EventArgs) Handles btnAccRetPM.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLAccreditorReturntoPM", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "12")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("AccreditorRetunToPMDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("AccreditorReturnToPMBy", Me.inAccountNo)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using

            PMSaveBMData() 'Save BM Data 

            Response.Redirect("~/DashBoard.aspx")


        End Using
    End Sub

    Protected Sub btnPMRetAcc_Click(sender As Object, e As EventArgs) Handles btnPMRetAcc.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPMReturntoAccreditor", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "13")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("PMReturnToAccreditorDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("PMReturnToAccreditorBy", Me.inAccountNo)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using

            PMSaveBMData() 'Save BM Data 

            Response.Redirect("~/DashBoard.aspx")


        End Using
    End Sub

    Protected Sub rblisValidRequest_SelectedIndexChanged(sender As Object, e As EventArgs) Handles rblisValidRequest.SelectedIndexChanged
        If Me.rblisValidRequest.SelectedValue = "Invalid" Then
            Me.tbxPEConfirmPMTurnoverReason.Enabled = True
            Me.mpePEApprovePMTurnover.Show()
        Else
            Me.tbxPEConfirmPMTurnoverReason.Enabled = False
            Me.tbxPEConfirmPMTurnoverReason.Text = ""
            Me.mpePEApprovePMTurnover.Show()
        End If
    End Sub

    Protected Sub PendingRecordsGridview2_RowDeleting(sender As Object, e As GridViewDeleteEventArgs) Handles GridView2.RowDeleting
        Dim BMEvidenceID As Integer = Convert.ToInt32(GridView2.DataKeys(e.RowIndex).Values(0))
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("DELETE FROM BMEvidenceMaking WHERE BMEvidenceID=" & BMEvidenceID, oConn)

                'oCmd.Parameters.AddWithValue("@BMEvidenceID", BMEvidenceID)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using

            Me.LoadEvidenceMaking(Me.lblbmID.Text)
            'Response.Redirect(Request.RawUrl)
            btnUpdateEMaking.Enabled = False
        End Using
    End Sub

    Protected Sub GridView2_RowCommand(sender As Object, e As GridViewCommandEventArgs)

        Dim ass As String = e.CommandArgument.ToString

        Dim BMEvidenceID As Integer = Convert.ToInt32(e.CommandArgument)

        Dim SqlDataSource1 As New SqlDataSource()
        SqlDataSource1.ID = "SqlDataSource1"

        SqlDataSource1.ConnectionString = Me.connStr

        SqlDataSource1.SelectCommand = "SELECT * FROM viewPLEMaking WHERE BMEvidenceID=" & BMEvidenceID.ToString()

        Dim dv As DataView = DirectCast(SqlDataSource1.Select(DataSourceSelectArguments.Empty), DataView)
        For Each drv As DataRowView In dv
            'DETAILS OF REQUEST
            tbxBMEvidence_Title.Text = drv("BMEvidence_Title").ToString
            tbxBMEvidence_Desc.Text = drv("BMEvidence_Desc").ToString
            tbxBMEvidence_Category.SelectedValue = drv("BMEvidence_Category").ToString
            hfBMEvidence_ImgFile.Value = drv("BMEvidence_ImgFile").ToString
            hfBMEvidence_UploadedBy.Value = drv("BMEvidence_UploadedBy").ToString
            hfBMEvidenceID.Value = BMEvidenceID.ToString
            rblBMEvidence_TCConfirm1.SelectedValue = drv("BMEvidence_TCConfirm1").ToString
            rblBMEvidence_TCConfirm2.SelectedValue = drv("BMEvidence_TCConfirm2").ToString
            rblBMEvidence_TCConfirm3.SelectedValue = drv("BMEvidence_TCConfirm3").ToString
        Next

        btnUpdateEMaking.Enabled = True
        btnUpload.Enabled = False

    End Sub

    Public Overrides Sub VerifyRenderingInServerForm(control As Control)
        ' Confirms that an HtmlForm control is rendered for the specified ASP.NET
        '           server control at run time.     

    End Sub


    Protected Sub btnExportMHExcel_Click(sender As Object, e As EventArgs) Handles btnExportMHExcel.Click
        If GridView1.Rows.Count > 0 Then
            Try
                'GridView1.Columns(0).Visible = False
                'Response.ClearContent()
                'Response.Buffer = True
                'Response.AddHeader("content-disposition", String.Format("attachment; filename={0}", "MachineHistory.xls"))
                'Response.ContentEncoding = Encoding.UTF8
                'Response.ContentType = "application/ms-excel"
                'Dim sw As New StringWriter()
                'Dim htw As New HtmlTextWriter(sw)
                'GridView1.RenderControl(htw)
                'Response.Write(sw.ToString())
                'Response.[End]()

                Dim dt = New DataTable()
                Using oConn As New SqlConnection(connStr)
                    Using oCmd As New SqlCommand("SELECT * FROM gridPLMachineHistory WHERE MCNo='" + ddlMCNo.SelectedItem.Text + "'  ORDER BY TimeofRequest DESC", oConn)
                        Using sda As New SqlDataAdapter()
                            sda.SelectCommand = oCmd
                            sda.Fill(dt)
                        End Using
                    End Using
                    oConn.Close()
                End Using
                '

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
                Response.AddHeader("content-disposition", "attachment;filename=" & ddlMCNo.SelectedItem.Text & "_History.csv")
                Response.Charset = ""
                Response.ContentType = "application/text"
                Response.Output.Write(csv)
                Response.Flush()
                Response.End()

            Catch ex As Exception
            Finally
                GridView1.Columns(0).Visible = True
            End Try
        End If
    End Sub


    Protected Sub tbxTreatment1_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment1.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment1.Text IsNot "" Then
                Me.tbxTreatmentBy1.Text = Me.inAccountNo
                Me.tbxTreatmentDate1.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy1.Text = ""
                Me.tbxTreatmentDate1.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment2_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment2.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment2.Text IsNot "" Then
                Me.tbxTreatmentBy2.Text = Me.inAccountNo
                Me.tbxTreatmentDate2.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy2.Text = ""
                Me.tbxTreatmentDate2.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment3_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment3.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment3.Text IsNot "" Then
                Me.tbxTreatmentBy3.Text = Me.inAccountNo
                Me.tbxTreatmentDate3.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy3.Text = ""
                Me.tbxTreatmentDate3.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment4_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment4.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment4.Text IsNot "" Then
                Me.tbxTreatmentBy4.Text = Me.inAccountNo
                Me.tbxTreatmentDate4.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy4.Text = ""
                Me.tbxTreatmentDate4.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment5_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment5.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment5.Text IsNot "" Then
                Me.tbxTreatmentBy5.Text = Me.inAccountNo
                Me.tbxTreatmentDate5.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy5.Text = ""
                Me.tbxTreatmentDate5.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment6_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment6.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment6.Text IsNot "" Then
                Me.tbxTreatmentBy6.Text = Me.inAccountNo
                Me.tbxTreatmentDate6.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy6.Text = ""
                Me.tbxTreatmentDate6.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment7_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment7.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment7.Text IsNot "" Then
                Me.tbxTreatmentBy7.Text = Me.inAccountNo
                Me.tbxTreatmentDate7.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy7.Text = ""
                Me.tbxTreatmentDate7.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment8_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment8.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment8.Text IsNot "" Then
                Me.tbxTreatmentBy8.Text = Me.inAccountNo
                Me.tbxTreatmentDate8.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy8.Text = ""
                Me.tbxTreatmentDate8.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment9_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment9.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment9.Text IsNot "" Then
                Me.tbxTreatmentBy9.Text = Me.inAccountNo
                Me.tbxTreatmentDate9.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy9.Text = ""
                Me.tbxTreatmentDate9.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment10_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment10.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment10.Text IsNot "" Then
                Me.tbxTreatmentBy10.Text = Me.inAccountNo
                Me.tbxTreatmentDate10.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy10.Text = ""
                Me.tbxTreatmentDate10.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment11_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment11.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment11.Text IsNot "" Then
                Me.tbxTreatmentBy11.Text = Me.inAccountNo
                Me.tbxTreatmentDate11.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy11.Text = ""
                Me.tbxTreatmentDate11.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment12_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment12.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment12.Text IsNot "" Then
                Me.tbxTreatmentBy12.Text = Me.inAccountNo
                Me.tbxTreatmentDate12.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy12.Text = ""
                Me.tbxTreatmentDate12.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment13_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment13.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment13.Text IsNot "" Then
                Me.tbxTreatmentBy13.Text = Me.inAccountNo
                Me.tbxTreatmentDate13.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy13.Text = ""
                Me.tbxTreatmentDate13.Text = DateTime.Now
            End If
        End If
    End Sub

    Protected Sub tbxTreatment14_TextChanged(sender As Object, e As EventArgs) Handles tbxTreatment14.TextChanged
        If Me.IsPostBack Then
            If tbxTreatment14.Text IsNot "" Then
                Me.tbxTreatmentBy14.Text = Me.inAccountNo
                Me.tbxTreatmentDate14.Text = DateTime.Now
            Else
                Me.tbxTreatmentBy14.Text = ""
                Me.tbxTreatmentDate14.Text = DateTime.Now
            End If
        End If
    End Sub

    Private Function ComputeDateReplaced(pDate As String) As String
        If Me.IsPostBack Then
            If tbxChangePartsDate1.Text IsNot "" Then
                Dim mInterval As Long = DateDiff(DateInterval.Month, CDate(pDate), Date.Now)
                If mInterval < 1 Then
                    Dim dInterval As Long = DateDiff(DateInterval.Day, CDate(pDate), Date.Now)
                    Return dInterval.ToString & " DAY(s)"
                Else
                    Return mInterval.ToString & " MONTH(s)"
                End If
            Else
                Return ""
            End If
        End If
        Return ""
    End Function

    Protected Sub tbxChangePartsDate1_TextChanged(sender As Object, e As EventArgs) Handles tbxChangePartsDate1.TextChanged
        Me.tbxChangePartsMonths1.Text = ComputeDateReplaced(Me.tbxChangePartsDate1.Text)
    End Sub

    Protected Sub tbxChangePartsDate2_TextChanged(sender As Object, e As EventArgs) Handles tbxChangePartsDate2.TextChanged
        Me.tbxChangePartsMonths2.Text = ComputeDateReplaced(Me.tbxChangePartsDate2.Text)
    End Sub

    Protected Sub tbxChangePartsDate3_TextChanged(sender As Object, e As EventArgs) Handles tbxChangePartsDate3.TextChanged
        Me.tbxChangePartsMonths3.Text = ComputeDateReplaced(Me.tbxChangePartsDate3.Text)
    End Sub

    Protected Sub tbxChangePartsDate4_TextChanged(sender As Object, e As EventArgs) Handles tbxChangePartsDate4.TextChanged
        Me.tbxChangePartsMonths4.Text = ComputeDateReplaced(Me.tbxChangePartsDate4.Text)
    End Sub

    Protected Sub tbxChangePartsDate5_TextChanged(sender As Object, e As EventArgs) Handles tbxChangePartsDate5.TextChanged
        Me.tbxChangePartsMonths5.Text = ComputeDateReplaced(Me.tbxChangePartsDate5.Text)
    End Sub

    Protected Sub ddlOCAPResult_SelectedIndexChanged(sender As Object, e As EventArgs)

        Dim _ddlOCAPResult As DropDownList = (CType(sender, DropDownList))
        Dim isHitTreated As Boolean = False

        If Me.IsPostBack Then
            For Each gvr As GridViewRow In GridView4.Rows

                If CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue = "TREATED" Then
                    isHitTreated = True
                ElseIf CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue = "0" Then
                    If isHitTreated Then
                        CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = False
                        CType(gvr.FindControl("rfvOCAPResult"), RequiredFieldValidator).Enabled = False
                        CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Enabled = False
                    Else
                        CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = True
                        CType(gvr.FindControl("rfvOCAPResult"), RequiredFieldValidator).Enabled = True
                        CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Enabled = True
                    End If
                End If

            Next
        End If

    End Sub

    Protected Sub cbtnGLResolvedOPReq_Click(sender As Object, e As EventArgs) Handles cbtnGLResolvedOPReq.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLGLResolvedOPReq", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "15")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("GLResolvedOPReq", "RESOLVED")
                oCmd.Parameters.AddWithValue("GLResolvedOPReqBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("GLResolvedOPReqDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("GLResolvedRemarks", tbxGLResolvedRemarks.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLInvalid(_bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub btnEMPrintPDF_Click(sender As Object, e As EventArgs) Handles btnEMPrintPDF.Click
        Me.EMakingPrint(Me.lblbmID.Text, True)
    End Sub

    Private Sub EMakingPrint(bmID As String, isPdf As Boolean)
        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")
        Dim wb As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/EvidenceMaking.xlsx"))
        Dim ws As ExcelWorksheet = wb.Worksheets.ActiveWorksheet
        Dim noImage As String = "~/Assets/Images/noimage.png"
        Dim Filename As String = ""

        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr As String = "SELECT TOP 2 * From BMEvidenceMaking Where BMEvidence_Category = 'PROBLEM POINT / PHENOMENON' and bmID=" & bmID & " and Process = 'PL' ORDER BY BMEvidenceID "
        Dim mSQLStr2 As String = "Select TOP 2 * From BMEvidenceMaking Where BMEvidence_Category = 'ACTION TAKEN / EVIDENCE AFTER ADJUSTMENT' and bmID=" & bmID & " and Process = 'PL' ORDER BY BMEvidenceID "
        Dim mSQLStr3 As String = "Select TOP 2 * From BMEvidenceMaking Where BMEvidence_Category = 'BEFORE AND AFTER QUALITY CONFIRMATION' and bmID=" & bmID & " and Process = 'PL'  ORDER BY BMEvidenceID "



        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)
        Dim remarksData(2) As String
        Dim imagesData(2) As String
        Dim tsc1 As String = ""
        Dim tsc2 As String = ""
        Dim tsc3 As String = ""

        Dim iCnt As Integer = 0
        Do While emDR.Read
            remarksData(iCnt) = emDR("BMEvidence_Desc").ToString
            imagesData(iCnt) = emDR("BMEvidence_ImgFile").ToString
            iCnt += 1
        Loop
        emDR.Close()

        Dim emDC2 As New SqlCommand(mSQLStr2, oConn)
        Dim emDR2 As SqlDataReader = (emDC2.ExecuteReader)
        Dim remarksData2(2) As String
        Dim imagesData2(2) As String

        Dim iCnt2 As Integer = 0
        Do While emDR2.Read
            remarksData2(iCnt2) = emDR2("BMEvidence_Desc").ToString
            imagesData2(iCnt2) = emDR2("BMEvidence_ImgFile").ToString
            iCnt2 += 1
        Loop
        emDR2.Close()


        Dim emDC3 As New SqlCommand(mSQLStr3, oConn)
        Dim emDR3 As SqlDataReader = (emDC3.ExecuteReader)
        Dim remarksData3(2) As String
        Dim imagesData3(2) As String

        Dim iCnt3 As Integer = 0
        Do While emDR3.Read
            remarksData3(iCnt3) = emDR3("BMEvidence_Desc").ToString
            imagesData3(iCnt3) = emDR3("BMEvidence_ImgFile").ToString
            tsc1 = emDR3("BMEvidence_TCConfirm1").ToString
            tsc2 = emDR3("BMEvidence_TCConfirm2").ToString
            tsc3 = emDR3("BMEvidence_TCConfirm3").ToString
            iCnt3 += 1
        Loop
        emDR3.Close()

        Dim Sql As String = "SELECT * FROM ViewPLData Where bmID ='" & bmID & "'"
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)


        Do While DR.Read
            ws.Cells("D5").Value = DR("MCNo").ToString 'Mc no
            ws.Cells("D6").Value = DR("MCType").ToString 'Mc type
            ws.Cells("D7").Value = DR("PkgName").ToString 'Package
            ws.Cells("D8").Value = DR("DeviceName").ToString 'Device Name
            ws.Cells("H5").Value = DR("LOTNo").ToString 'Lot No
            ws.Cells("H6").Value = DR("PMConfirmGLOPReqBy") 'DR("Andon").ToString 'PM No
            ws.Cells("H7").Value = ddlRequestItem.SelectedItem.Text 'BM Name
            ws.Cells("K5").Value = CDate(DR("OccurrenceDate").ToString).ToShortDateString 'Date
            ws.Cells("K6").Value = DR("StartOfRepair").ToString 'Start Time
            ws.Cells("K7").Value = DR("EndOfRepair").ToString 'End Time
            ws.Cells("F10").Value = DR("ChangePartsName1").ToString 'Name of Parts Replaced
            ws.Cells("F11").Value = DR("ChangePartsType1").ToString 'Specification

            If DR("AQI").ToString = "With" Then
                ws.Cells("K11").Value = "✔"
            ElseIf DR("AQI").ToString = "Without" Then
                ws.Cells("M11").Value = "✔"
            End If

            If DR("InspectionReq").ToString = "Yes" Then
                ws.Cells("K10").Value = "✔"
            ElseIf DR("InspectionReq").ToString = "No" Then
                ws.Cells("M10").Value = "✔"
            End If

            ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesData(0))), Server.MapPath(imagesData(0)), Server.MapPath(noImage)), "C21", 301, 266, LengthUnit.Pixel)
            ws.Cells("F21").Value = remarksData(0)
            ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesData(1))), Server.MapPath(imagesData(1)), Server.MapPath(noImage)), "H21", 299, 266, LengthUnit.Pixel)
            ws.Cells("K21").Value = remarksData(1)
            ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesData2(0))), Server.MapPath(imagesData2(0)), Server.MapPath(noImage)), "C25", 301, 266, LengthUnit.Pixel)
            ws.Cells("F25").Value = remarksData2(0)
            ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesData2(1))), Server.MapPath(imagesData2(1)), Server.MapPath(noImage)), "H25", 299, 266, LengthUnit.Pixel)
            ws.Cells("K25").Value = remarksData2(1)
            ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesData3(0))), Server.MapPath(imagesData3(0)), Server.MapPath(noImage)), "C30", 301, 266, LengthUnit.Pixel)
            ws.Cells("F30").Value = remarksData3(0)
            ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesData3(1))), Server.MapPath(imagesData3(1)), Server.MapPath(noImage)), "H30", 299, 266, LengthUnit.Pixel)
            ws.Cells("K30").Value = remarksData3(1)

            If tsc1 = "Yes" Then
                ws.Cells("K15").Value = "✔"
            ElseIf tsc1 = "No" Then
                ws.Cells("M15").Value = "✔"
            End If
            If tsc2 = "Yes" Then
                ws.Cells("K16").Value = "✔"
            ElseIf tsc2 = "No" Then
                ws.Cells("M16").Value = "✔"
            End If
            If tsc3 = "Yes" Then
                ws.Cells("K17").Value = "✔"
            ElseIf tsc3 = "No" Then
                ws.Cells("M17").Value = "✔"
            End If

            ws.PrintOptions.BottomMargin = (0)
            ws.PrintOptions.LeftMargin = 0
            ws.PrintOptions.TopMargin = 0
            ws.PrintOptions.RightMargin = (0)
            ws.PrintOptions.FitToPage = True
            ws.PrintOptions.PaperType = PaperType.A4
            ws.PrintOptions.HorizontalCentered = True
            ws.PrintOptions.VerticalCentered = True
            ws.PrintOptions.Portrait = True

            Dim response As HttpResponse = Me.Response
            If isPdf = True Then
                wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".pdf", New PdfSaveOptions() With {.SelectionType = SelectionType.EntireFile})
            Else
                wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".xlsx")
            End If

        Loop
        oConn.Close()


    End Sub

    Protected Sub ddlBMContentID_SelectedIndexChanged(sender As Object, e As EventArgs)
        If ddlBMContentID.SelectedValue = 2 Then
            cbQualityIssue.Checked = True
            cbQualityIssue.Visible = True
            If isNotQuality1.Checked = True Then
                ddlQCDataBefore1.Enabled = True
                ddlQCDataAfter1.Enabled = True
                ddlQCDataBefore2.Enabled = True
                ddlQCDataAfter2.Enabled = True
                ddlQCDataBefore3.Enabled = True
                ddlQCDataAfter3.Enabled = True
                ddlQCDataBefore4.Enabled = True
                ddlQCDataAfter4.Enabled = True
                ddlQCDataBefore5.Enabled = True
                ddlQCDataAfter5.Enabled = True
                ddlQCDataBefore6.Enabled = True
                ddlQCDataAfter6.Enabled = True
                ddlQCDataBefore7.Enabled = True
                ddlQCDataAfter7.Enabled = True
                ddlQCDataBefore8.Enabled = True
                ddlQCDataAfter8.Enabled = True
                ddlQCDataBefore9.Enabled = True
                ddlQCDataAfter9.Enabled = True

                isNotQuality1.Enabled = True
            End If

        Else
            cbQualityIssue.Checked = False
            cbQualityIssue.Visible = False

            ddlQCDataBefore1.Enabled = False
            ddlQCDataAfter1.Enabled = True
            ddlQCDataBefore2.Enabled = False
            ddlQCDataAfter2.Enabled = True
            ddlQCDataBefore3.Enabled = False
            ddlQCDataAfter3.Enabled = True
            ddlQCDataBefore4.Enabled = False
            ddlQCDataAfter4.Enabled = True
            ddlQCDataBefore5.Enabled = False
            ddlQCDataAfter5.Enabled = True
            ddlQCDataBefore6.Enabled = False
            ddlQCDataAfter6.Enabled = True
            ddlQCDataBefore7.Enabled = False
            ddlQCDataAfter7.Enabled = True
            ddlQCDataBefore8.Enabled = False
            ddlQCDataAfter8.Enabled = True
            ddlQCDataBefore9.Enabled = False
            ddlQCDataAfter9.Enabled = True


            isNotQuality1.Enabled = False
        End If
    End Sub

    Protected Sub rbnUseDummyFrames_SelectedIndexChanged(sender As Object, e As EventArgs)
        'Remove 5/28/2019 
        'If rbnUseDummyFrames.SelectedValue = "Yes" Then
        '    tbxDummyIn.Enabled = True
        '    rbnDummyInUOM.Enabled = True
        '    tbxDummyOut.Enabled = True
        '    rbnDummyOutUOM.Enabled = True
        'ElseIf rbnUseDummyFrames.SelectedValue = "No" Then
        '    tbxDummyIn.Enabled = False
        '    rbnDummyInUOM.Enabled = False
        '    tbxDummyOut.Enabled = False
        '    rbnDummyOutUOM.Enabled = False
        '    tbxDummyOut.Text = ""
        'End If
    End Sub

    Protected Sub btnPrintEMPDF_Click(sender As Object, e As EventArgs)
        Me.EMakingPrint(Me.lblbmID.Text, True)
    End Sub

    Private Function checkOnBMMac(mcNo As String, myBMCategory As String) As Boolean
        Dim myBMCategory_ As String = myBMCategory

        If myBMCategory_ = "0" Then
            myBMCategory_ = "1"
        End If

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT COUNT(bmID) AS onBM FROM PLBMMaintenance  where  (BMStatusID in ('1','2','3','4','5','6','7','8','9','10')) AND MCNo='" + Me.ddlMCNo.Text + "' AND Process='" & Me.inProc & "' AND Location='" & Me.inLoc & "' AND PMCategoryID=" & myBMCategory_, oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        If myReader("onBM").ToString = "0" Then
                            Return False
                        Else
                            Return True
                        End If
                    End If
                End While

                Return False
                oConn.Close()
            End Using
        End Using
    End Function

    Protected Sub ddlMCNo_SelectedIndexChanged1(sender As Object, e As EventArgs) Handles ddlMCNo.SelectedIndexChanged

        If checkOnBMMac(ddlMCNo.SelectedValue, ddlBMCategory.SelectedValue) = True Then

            Me.FailureText.Text = "Machine " & ddlMCNo.SelectedValue & " already have an Ongoing BM Request... Please Select Another BM Category..."

            Dim MyScript As String = "alert('Machine " & ddlMCNo.Text & "already have an Ongoing BM Request... Please Select Another BM Category...');"
            ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "BM REQUEST", MyScript, True)

            ddlMCNo.SelectedValue = 0

            Exit Sub
        Else
            Me.FailureText.Text = ""
        End If

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT a.MCType, a.BMTemplate FROM MCType a inner join MCList b on a.MCTypeID = b.MCTypeID where b.MCNo='" + Me.ddlMCNo.Text + "' AND b.MCLocation='" & Me.inLoc & "' ", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        tbxMCType.Text = myReader("MCType").ToString()
                        Me.LoadBMList(Me.ddlMCNo.Text)
                    End If
                End While


                oConn.Close()
            End Using
        End Using

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT a.BMMCUnit, a.BMMCUnitID FROM BMMCUnit a inner join MCType b on(a.MCTypeID=b.MCTypeID) WHERE b.MCType='" & Me.tbxMCType.Text & "' ", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                DDLOPBMUnitID.DataSource = oCmd.ExecuteReader()
                DDLOPBMUnitID.DataTextField = "BMMCUnit"
                DDLOPBMUnitID.DataValueField = "BMMCUnitID"
                DDLOPBMUnitID.DataBind()

                'Change from BMUNIT to DEFECTIVE UNIT
                '
                '
                '
                oConn.Close()
            End Using
        End Using
        DDLOPBMUnitID.Items.Insert(0, New ListItem("Select", "0"))


        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [BMCase] a INNER JOIN [MCType] b on(a.MCTypeID=b.MCTypeID) WHERE b.MCType='" & Me.tbxMCType.Text & "' ORDER BY a.BMCase", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                ddlRequestItem.DataSource = oCmd.ExecuteReader()
                ddlRequestItem.DataTextField = "BMCase"
                ddlRequestItem.DataValueField = "BMCaseID"
                ddlRequestItem.DataBind()
                oConn.Close()
            End Using
        End Using
        ddlRequestItem.Items.Insert(0, New ListItem("Select", "0"))

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [BMCase] a INNER JOIN [MCType] b on(a.MCTypeID=b.MCTypeID) WHERE b.MCType='" & Me.tbxMCType.Text & "' ORDER BY a.BMCase ", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                ddlAccRequestItem.DataSource = oCmd.ExecuteReader()
                ddlAccRequestItem.DataTextField = "BMCase"
                ddlAccRequestItem.DataValueField = "BMCaseID"
                ddlAccRequestItem.DataBind()
                oConn.Close()
            End Using
        End Using
        ddlAccRequestItem.Items.Insert(0, New ListItem("Select", "0"))

    End Sub

    Protected Sub DDLOPBMUnitID_SelectedIndexChanged(sender As Object, e As EventArgs)
        'If isOCAPExist(DDLOPBMUnitID.SelectedValue) = True Then
        '    'OCAP
        '    LoadOCAP(DDLOPBMUnitID.SelectedValue.ToString)
        '    Me.tpOcap.Visible = True

        'Else
        '    Me.tpOcap.Visible = False
        'End If
    End Sub

    Protected Sub rbnInspectionReq_SelectedIndexChanged(sender As Object, e As EventArgs) Handles rbnInspectionReq.SelectedIndexChanged
        If rbnInspectionReq.SelectedValue = "Yes" Then
            'tbxLotNoReqForInsp.Text = tbxLOTNo.Text
            'tbxDeviceforInspection.Text = tbxDeviceName.Text

            rblInspResults.Enabled = True
            rblInspResults2.Enabled = True
            tbxInspValue.Enabled = True
            tbxInspValue2.Enabled = True
        ElseIf rbnInspectionReq.SelectedValue = "No" Then
            tbxLotNoReqForInsp.Text = ""
            tbxDeviceforInspection.Text = ""
            rblInspResults.Enabled = False
            rblInspResults.SelectedValue = 0
            rblInspResults2.Enabled = False
            rblInspResults2.SelectedValue = 0
            tbxInspValue.Enabled = False
            tbxInspValue2.Enabled = False
            tbxInspValue.Text = ""
            tbxInspValue2.Text = ""
        End If
    End Sub

    Protected Sub rbnDroppedWork_SelectedIndexChanged(sender As Object, e As EventArgs)
        'If rbnDroppedWork.SelectedValue = "With" Then
        '    tbxDroppedWorkBeforePM.Enabled = True
        '    tbxDroppeWorkAfterPM.Enabled = True
        'ElseIf rbnDroppedWork.SelectedValue = "Without" Then
        '    tbxDroppedWorkBeforePM.Text = ""
        '    tbxDroppeWorkAfterPM.Text = ""
        '    tbxDroppedWorkBeforePM.Enabled = False
        '    tbxDroppeWorkAfterPM.Enabled = False
        'End If
    End Sub

    Protected Sub ddlRPMRelAdj_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlRPMRelAdj.SelectedIndexChanged
        If ddlRPMRelAdj.SelectedValue = "Yes" Then
            tbxRPMStandard.Enabled = True
            tbxRPMBefore.Enabled = True
            tbxRPMAfter.Enabled = True
        ElseIf ddlRPMRelAdj.SelectedValue = "No" Then
            tbxRPMStandard.Text = ""
            tbxRPMBefore.Text = ""
            tbxRPMAfter.Text = ""
            tbxRPMStandard.Enabled = False
            tbxRPMBefore.Enabled = False
            tbxRPMAfter.Enabled = False
        End If
    End Sub

    Protected Sub ddlWhy4_SelectedIndexChanged(sender As Object, e As EventArgs)
        tbxSummaryBMWhy.Text = ddlWhy4.SelectedItem.Text
        tbxSummaryBM4M.Text = Me.getBMWhyInfo(ddlWhy4.SelectedValue, "BM4M")
    End Sub

    Protected Sub ddlBMACCCauseID_SelectedIndexChanged(sender As Object, e As EventArgs)
        tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlBMACCCauseID.SelectedValue, "BM4M")
    End Sub

    Protected Sub ddlRequestItem_SelectedIndexChanged(sender As Object, e As EventArgs)
        If isOCAPExist(ddlRequestItem.SelectedValue) = True Then
            'OCAP
            LoadOCAP(ddlRequestItem.SelectedValue.ToString)
            Me.tpOcap.Visible = True

        Else
            Me.tpOcap.Visible = False
        End If
    End Sub

    Protected Sub rblInspResults_SelectedIndexChanged(sender As Object, e As EventArgs) Handles rblInspResults.SelectedIndexChanged
        rblInspResults2.SelectedValue = rblInspResults.SelectedValue
    End Sub

    Protected Sub rblInspResults2_SelectedIndexChanged(sender As Object, e As EventArgs)
        rblInspResults.SelectedValue = rblInspResults2.SelectedValue
    End Sub

    Protected Sub btnEMPrintExcell_Click(sender As Object, e As EventArgs)
        Me.EMakingPrint(Me.lblbmID.Text, False)
    End Sub

    Protected Sub btnPrintEMExcel_Click(sender As Object, e As EventArgs)
        Me.EMakingPrint(Me.lblbmID.Text, False)
    End Sub

    Protected Sub btnPrintExcel_Click(sender As Object, e As EventArgs) Handles btnPrintExcel.Click
        BMPrint(Me.lblbmID.Text, False)
    End Sub

    Private Sub IsQualityExist1()
        If isNotQuality1.Checked = True Then
            ddlQCDataBefore1.SelectedValue = 0
            ddlQCDataBefore2.SelectedValue = 0
            ddlQCDataBefore3.SelectedValue = 0
            ddlQCDataBefore4.SelectedValue = 0
            ddlQCDataBefore5.SelectedValue = 0
            ddlQCDataBefore6.SelectedValue = 0
            ddlQCDataBefore7.SelectedValue = 0
            ddlQCDataBefore8.SelectedValue = 0
            ddlQCDataBefore9.SelectedValue = 0
            isNotQualityFound.Text = "1"
        Else
            isNotQualityFound.Text = ""
        End If
    End Sub

    Private Sub IsQualityExist1A()
        If isNotQuality1.Checked = True Then
            'ddlQCDataBefore1.SelectedValue = 0
            'ddlQCDataBefore2.SelectedValue = 0
            'ddlQCDataBefore3.SelectedValue = 0
            'ddlQCDataBefore4.SelectedValue = 0
            'ddlQCDataBefore5.SelectedValue = 0
            'ddlQCDataBefore6.SelectedValue = 0
            'ddlQCDataBefore7.SelectedValue = 0
            'ddlQCDataBefore8.SelectedValue = 0
            'ddlQCDataBefore9.SelectedValue = 0
            'ddlQCDataBefore10.SelectedValue = 0
            'ddlQCDataBefore11.SelectedValue = 0
            'ddlQCDataBefore12.SelectedValue = 0
            'ddlQCDataBefore13.SelectedValue = 0
            'ddlQCDataBefore14.SelectedValue = 0
            'ddlQCDataBefore15.SelectedValue = 0
            'ddlQCDataBefore16.SelectedValue = 0
            'ddlQCDataBefore17.SelectedValue = 0
            'ddlQCDataBefore18.SelectedValue = 0
            isNotQualityFound.Text = "1"
        Else
            isNotQualityFound.Text = ""
        End If
    End Sub

    Private Sub IsQualityExist2()
        If isNotQuality2.Checked = True Then
            ddlQCDataAfter1.SelectedValue = 0
            ddlQCDataAfter2.SelectedValue = 0
            ddlQCDataAfter3.SelectedValue = 0
            ddlQCDataAfter4.SelectedValue = 0
            ddlQCDataAfter5.SelectedValue = 0
            ddlQCDataAfter6.SelectedValue = 0
            ddlQCDataAfter7.SelectedValue = 0
            ddlQCDataAfter8.SelectedValue = 0
            ddlQCDataAfter9.SelectedValue = 0

            isNotQualityFound2.Text = "1"
        Else
            isNotQualityFound2.Text = ""
        End If
    End Sub

    Private Sub IsQualityExist2A()
        If isNotQuality2.Checked = True Then
            'ddlQCDataAfter1.SelectedValue = 0
            'ddlQCDataAfter2.SelectedValue = 0
            'ddlQCDataAfter3.SelectedValue = 0
            'ddlQCDataAfter4.SelectedValue = 0
            'ddlQCDataAfter5.SelectedValue = 0
            'ddlQCDataAfter6.SelectedValue = 0
            'ddlQCDataAfter7.SelectedValue = 0
            'ddlQCDataAfter8.SelectedValue = 0
            'ddlQCDataAfter9.SelectedValue = 0
            'ddlQCDataAfter10.SelectedValue = 0
            'ddlQCDataAfter11.SelectedValue = 0
            'ddlQCDataAfter12.SelectedValue = 0
            'ddlQCDataAfter13.SelectedValue = 0
            'ddlQCDataAfter14.SelectedValue = 0
            'ddlQCDataAfter15.SelectedValue = 0
            'ddlQCDataAfter16.SelectedValue = 0
            'ddlQCDataAfter17.SelectedValue = 0
            'ddlQCDataAfter18.SelectedValue = 0
            isNotQualityFound2.Text = "1"
        Else
            isNotQualityFound2.Text = ""
        End If
    End Sub

    Private Sub IsQualityExist3()
        If isNotQuality3.Checked = True Then
            ddlQCDataQuality1.SelectedValue = 0
            ddlQCDataQuality2.SelectedValue = 0
            ddlQCDataQuality3.SelectedValue = 0
            ddlQCDataQuality4.SelectedValue = 0
            ddlQCDataQuality5.SelectedValue = 0
            ddlQCDataQuality6.SelectedValue = 0
            ddlQCDataQuality7.SelectedValue = 0
            ddlQCDataQuality8.SelectedValue = 0
            ddlQCDataQuality9.SelectedValue = 0

            isNotQualityFound3.Text = "1"
        Else
            isNotQualityFound3.Text = ""
        End If
    End Sub

    Private Sub IsQualityExist3A()
        If isNotQuality3.Checked = True Then

            isNotQualityFound3.Text = "1"
        Else
            isNotQualityFound3.Text = ""
        End If
    End Sub

    Private Sub doValidateQuality1()
        Dim isFilledup As Boolean = False
        If IsPostBack Then
            If ddlQCDataBefore1.SelectedValue <> "0" Or ddlQCDataBefore2.SelectedValue <> "0" Or ddlQCDataBefore3.SelectedValue <> "0" Or ddlQCDataBefore4.SelectedValue <> "0" Or ddlQCDataBefore5.SelectedValue <> "0" Or ddlQCDataBefore6.SelectedValue <> "0" Or ddlQCDataBefore7.SelectedValue <> "0" Or ddlQCDataBefore8.SelectedValue <> "0" Or ddlQCDataBefore9.SelectedValue <> "0" Then
                isFilledup = True
            End If

            If isFilledup = True Then
                isNotQuality1.Checked = False
                isNotQualityFound.Text = "1"
            Else
                isNotQualityFound.Text = ""
            End If

        End If
    End Sub

    Private Sub doValidateQuality1A()
        Dim isFilledup As Boolean = False
        If IsPostBack Then
            If ddlQCDataBefore1.SelectedValue <> "0" Or ddlQCDataBefore2.SelectedValue <> "0" Or ddlQCDataBefore3.SelectedValue <> "0" Or ddlQCDataBefore4.SelectedValue <> "0" Or ddlQCDataBefore5.SelectedValue <> "0" Or ddlQCDataBefore6.SelectedValue <> "0" Or ddlQCDataBefore7.SelectedValue <> "0" Or ddlQCDataBefore8.SelectedValue <> "0" Or ddlQCDataBefore9.SelectedValue <> "0" Then
                isFilledup = True
            End If

            If isFilledup = True Then
                isNotQuality1.Checked = False
                isNotQualityFound.Text = "1"
            Else
                isNotQualityFound.Text = ""
            End If

        End If
    End Sub

    Private Sub doValidateQuality2()
        Dim isFilledup As Boolean = False
        If IsPostBack Then
            If ddlQCDataAfter1.SelectedValue <> "0" Or ddlQCDataAfter2.SelectedValue <> "0" Or ddlQCDataAfter3.SelectedValue <> "0" Or ddlQCDataAfter4.SelectedValue <> "0" Or ddlQCDataAfter5.SelectedValue <> "0" Or ddlQCDataAfter6.SelectedValue <> "0" Or ddlQCDataAfter7.SelectedValue <> "0" Or ddlQCDataAfter8.SelectedValue <> "0" Or ddlQCDataAfter9.SelectedValue <> "0" Then
                isFilledup = True
            End If

            If isFilledup = True Then
                isNotQuality2.Checked = False
                isNotQualityFound2.Text = "1"
            Else
                isNotQualityFound2.Text = ""
            End If

        End If
    End Sub

    Private Sub doValidateQuality2A()
        Dim isFilledup As Boolean = False
        If IsPostBack Then
            If ddlQCDataAfter1.SelectedValue <> "0" Or ddlQCDataAfter2.SelectedValue <> "0" Or ddlQCDataAfter3.SelectedValue <> "0" Or ddlQCDataAfter4.SelectedValue <> "0" Or ddlQCDataAfter5.SelectedValue <> "0" Or ddlQCDataAfter6.SelectedValue <> "0" Or ddlQCDataAfter7.SelectedValue <> "0" Or ddlQCDataAfter8.SelectedValue <> "0" Or ddlQCDataAfter9.SelectedValue <> "0" Then
                isFilledup = True
            End If

            If isFilledup = True Then
                isNotQuality2.Checked = False
                isNotQualityFound2.Text = "1"
            Else
                isNotQualityFound2.Text = ""
            End If

        End If
    End Sub

    Private Sub doValidateQuality3()
        Dim isFilledup As Boolean = False
        If IsPostBack Then
            If ddlQCDataQuality1.SelectedValue <> "0" Or ddlQCDataQuality2.SelectedValue <> "0" Or ddlQCDataQuality3.SelectedValue <> "0" Or ddlQCDataQuality4.SelectedValue <> "0" Or ddlQCDataQuality5.SelectedValue <> "0" Or ddlQCDataQuality6.SelectedValue <> "0" Or ddlQCDataQuality7.SelectedValue <> "0" Or ddlQCDataQuality8.SelectedValue <> "0" Or ddlQCDataQuality9.SelectedValue <> "0" Then
                isFilledup = True
            End If

            If isFilledup = True Then
                isNotQuality3.Checked = False
                isNotQualityFound3.Text = "1"
            Else
                isNotQualityFound3.Text = ""
            End If

        End If
    End Sub

    Private Sub doValidateQuality3A()
        Dim isFilledup As Boolean = False
        If IsPostBack Then
            If ddlQCDataQuality1.SelectedValue <> "0" Or ddlQCDataQuality2.SelectedValue <> "0" Or ddlQCDataQuality3.SelectedValue <> "0" Or ddlQCDataQuality4.SelectedValue <> "0" Or ddlQCDataQuality5.SelectedValue <> "0" Or ddlQCDataQuality6.SelectedValue <> "0" Or ddlQCDataQuality7.SelectedValue <> "0" Or ddlQCDataQuality8.SelectedValue <> "0" Or ddlQCDataQuality9.SelectedValue <> "0" Then
                isFilledup = True
            End If

            If isFilledup = True Then
                isNotQuality3.Checked = False
                isNotQualityFound3.Text = "1"
            Else
                isNotQualityFound3.Text = ""
            End If

        End If
    End Sub

    Protected Sub ddlQualityCheckEvent1_SelectedIndexChanged(sender As Object, e As EventArgs)
        doValidateQuality1()
    End Sub

    Protected Sub isNotQuality1_CheckedChanged(sender As Object, e As EventArgs)
        If isNotQuality1.Checked Then
            IsQualityExist1()
        Else
            IsQualityExist1A()
        End If
    End Sub

    Protected Sub ddlQualityCheckEvent2_SelectedIndexChanged(sender As Object, e As EventArgs)
        doValidateQuality2A()

    End Sub

    Protected Sub isNotQuality2_CheckedChanged(sender As Object, e As EventArgs)
        IsQualityExist2A()
    End Sub

    Protected Sub ddlQualityCheckEvent3_SelectedIndexChanged(sender As Object, e As EventArgs)
        doValidateQuality3A()

    End Sub

    Protected Sub isNotQuality3_CheckedChanged(sender As Object, e As EventArgs)
        IsQualityExist3A()

    End Sub

    Protected Sub ddlAccBMContentID_SelectedIndexChanged(sender As Object, e As EventArgs)
        If ddlAccBMContentID.SelectedValue = "2" Then
            If isNotQuality1.Checked = True Then
                ddlQCDataBefore1.Enabled = True
                ddlQCDataBefore2.Enabled = True
                ddlQCDataBefore3.Enabled = True
                ddlQCDataBefore4.Enabled = True
                ddlQCDataBefore5.Enabled = True
                ddlQCDataBefore6.Enabled = True
                ddlQCDataBefore7.Enabled = True
                ddlQCDataBefore8.Enabled = True
                ddlQCDataBefore9.Enabled = True


                isNotQuality1.Enabled = True
            Else
                ddlQCDataBefore1.Enabled = False
                ddlQCDataBefore2.Enabled = False
                ddlQCDataBefore3.Enabled = False
                ddlQCDataBefore4.Enabled = False
                ddlQCDataBefore5.Enabled = False
                ddlQCDataBefore6.Enabled = False
                ddlQCDataBefore7.Enabled = False
                ddlQCDataBefore8.Enabled = False
                ddlQCDataBefore9.Enabled = False

                isNotQuality1.Enabled = False
            End If
            If isNotQuality2.Checked = True Then
                ddlQCDataAfter1.Enabled = True
                ddlQCDataAfter2.Enabled = True
                ddlQCDataAfter3.Enabled = True
                ddlQCDataAfter4.Enabled = True
                ddlQCDataAfter5.Enabled = True
                ddlQCDataAfter6.Enabled = True
                ddlQCDataAfter7.Enabled = True
                ddlQCDataAfter8.Enabled = True
                ddlQCDataAfter9.Enabled = True


                isNotQuality2.Enabled = True
            Else
                ddlQCDataAfter1.Enabled = False
                ddlQCDataAfter2.Enabled = False
                ddlQCDataAfter3.Enabled = False
                ddlQCDataAfter4.Enabled = False
                ddlQCDataAfter5.Enabled = False
                ddlQCDataAfter6.Enabled = False
                ddlQCDataAfter7.Enabled = False
                ddlQCDataAfter8.Enabled = False
                ddlQCDataAfter9.Enabled = False

                isNotQuality2.Enabled = False
            End If

            If isNotQuality1.Enabled = True Or isNotQuality2.Enabled = True Then
                EnabledSystemTabPanel(False, False, False, False, True, False, False, False, False, False, True)
            End If

        Else
            ddlQCDataBefore1.Enabled = False
            ddlQCDataAfter1.Enabled = False
            ddlQCDataBefore2.Enabled = False
            ddlQCDataAfter2.Enabled = False
            ddlQCDataBefore3.Enabled = False
            ddlQCDataAfter3.Enabled = False
            ddlQCDataBefore4.Enabled = False
            ddlQCDataAfter4.Enabled = False
            ddlQCDataBefore5.Enabled = False
            ddlQCDataAfter5.Enabled = False
            ddlQCDataBefore6.Enabled = False
            ddlQCDataAfter6.Enabled = False
            ddlQCDataBefore7.Enabled = False
            ddlQCDataAfter7.Enabled = False
            ddlQCDataBefore8.Enabled = False
            ddlQCDataAfter8.Enabled = False
            ddlQCDataBefore9.Enabled = False
            ddlQCDataAfter9.Enabled = False

            isNotQuality1.Enabled = False
            isNotQuality2.Enabled = False

            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, True)

        End If
    End Sub

    Protected Sub tbxAcceptQRCode1_TextChanged(sender As Object, e As EventArgs) Handles tbxAcceptQRCode1.TextChanged
        Dim lotInfoQRCode As String
        If Me.IsPostBack Then
            lotInfoQRCode = tbxAcceptQRCode1.Text
            If lotInfoQRCode.Length > 1 Then
                Me.tbxLot1.Text = lotInfoQRCode.Substring(30, 10).Trim.ToUpper
                'Me.tbxDeviceName.Text = lotInfoQRCode.Substring(166, 20).Trim.ToUpper
                Me.tbxPKGName1.Text = lotInfoQRCode.Substring(0, 10).Trim.ToUpper
                Me.tbxAcceptQRCode1.Text = ""
            End If

            'lotInfoQRCode = System.Text.RegularExpressions.Regex.Split(tbxAcceptQRCode.Text, "\s+")
            'If lotInfoQRCode.Length > 1 Then
            '    Me.tbxLOTNo.Text = lotInfoQRCode(1).Trim().Substring(0, 10).ToUpper
            '    Me.tbxDeviceName.Text = lotInfoQRCode(11).Trim().ToUpper
            '    Me.tbxPKGName.Text = lotInfoQRCode(10).Trim().ToUpper
            '    Me.tbxAcceptQRCode.Text = ""
            'End If
        End If
    End Sub

    Protected Sub tbxAcceptQRCode2_TextChanged(sender As Object, e As EventArgs) Handles tbxAcceptQRCode2.TextChanged
        Dim lotInfoQRCode As String
        If Me.IsPostBack Then
            lotInfoQRCode = tbxAcceptQRCode2.Text
            If lotInfoQRCode.Length > 1 Then
                Me.tbxLot2.Text = lotInfoQRCode.Substring(30, 10).Trim.ToUpper
                'Me.tbxDeviceName.Text = lotInfoQRCode.Substring(166, 20).Trim.ToUpper
                Me.tbxPKGName2.Text = lotInfoQRCode.Substring(0, 10).Trim.ToUpper
                Me.tbxAcceptQRCode2.Text = ""
            End If

            'lotInfoQRCode = System.Text.RegularExpressions.Regex.Split(tbxAcceptQRCode.Text, "\s+")
            'If lotInfoQRCode.Length > 1 Then
            '    Me.tbxLOTNo.Text = lotInfoQRCode(1).Trim().Substring(0, 10).ToUpper
            '    Me.tbxDeviceName.Text = lotInfoQRCode(11).Trim().ToUpper
            '    Me.tbxPKGName.Text = lotInfoQRCode(10).Trim().ToUpper
            '    Me.tbxAcceptQRCode.Text = ""
            'End If
        End If
    End Sub

    Protected Sub tbxAcceptQRCode3_TextChanged(sender As Object, e As EventArgs) Handles tbxAcceptQRCode3.TextChanged
        Dim lotInfoQRCode As String
        If Me.IsPostBack Then
            lotInfoQRCode = tbxAcceptQRCode3.Text
            If lotInfoQRCode.Length > 1 Then
                Me.tbxLot3.Text = lotInfoQRCode.Substring(30, 10).Trim.ToUpper
                'Me.tbxDeviceName.Text = lotInfoQRCode.Substring(166, 20).Trim.ToUpper
                Me.tbxPKGName3.Text = lotInfoQRCode.Substring(0, 10).Trim.ToUpper
                Me.tbxAcceptQRCode3.Text = ""
            End If

            'lotInfoQRCode = System.Text.RegularExpressions.Regex.Split(tbxAcceptQRCode.Text, "\s+")
            'If lotInfoQRCode.Length > 1 Then
            '    Me.tbxLOTNo.Text = lotInfoQRCode(1).Trim().Substring(0, 10).ToUpper
            '    Me.tbxDeviceName.Text = lotInfoQRCode(11).Trim().ToUpper
            '    Me.tbxPKGName.Text = lotInfoQRCode(10).Trim().ToUpper
            '    Me.tbxAcceptQRCode.Text = ""
            'End If
        End If
    End Sub

    Protected Sub tbxAcceptQRCode4_TextChanged(sender As Object, e As EventArgs) Handles tbxAcceptQRCode4.TextChanged
        Dim lotInfoQRCode As String
        If Me.IsPostBack Then
            lotInfoQRCode = tbxAcceptQRCode4.Text
            If lotInfoQRCode.Length > 1 Then
                Me.tbxLot4.Text = lotInfoQRCode.Substring(30, 10).Trim.ToUpper
                'Me.tbxDeviceName.Text = lotInfoQRCode.Substring(166, 20).Trim.ToUpper
                Me.tbxPKGName4.Text = lotInfoQRCode.Substring(0, 10).Trim.ToUpper
                Me.tbxAcceptQRCode4.Text = ""
            End If

            'lotInfoQRCode = System.Text.RegularExpressions.Regex.Split(tbxAcceptQRCode.Text, "\s+")
            'If lotInfoQRCode.Length > 1 Then
            '    Me.tbxLOTNo.Text = lotInfoQRCode(1).Trim().Substring(0, 10).ToUpper
            '    Me.tbxDeviceName.Text = lotInfoQRCode(11).Trim().ToUpper
            '    Me.tbxPKGName.Text = lotInfoQRCode(10).Trim().ToUpper
            '    Me.tbxAcceptQRCode.Text = ""
            'End If
        End If
    End Sub

    Protected Sub fuIllustration_Load(sender As Object, e As EventArgs) Handles fuIllustration.Load
        Dim strFileName As String
        Dim strFilePath As String = ""
        Dim strFolder As String

        strFolder = "~/Upload/Illustration/PL//"

        'Get the name of the file that is posted.
        If Me.IsPostBack = True Then
            strFileName = fuIllustration.PostedFile.FileName
            strFileName = Guid.NewGuid().ToString()
            If fuIllustration.HasFile = True Then
                'Save the uploaded file to the server.
                strFilePath = strFolder & strFileName & ".jpg"
                txtIllustration.Text = strFilePath
                fuIllustration.SaveAs(Server.MapPath(strFilePath))
                imgIllustration.ImageUrl = strFilePath
            End If
        End If
    End Sub

    Protected Sub ddlWorkCheck_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlWorkCheck.SelectedIndexChanged
        If ddlWorkCheck.SelectedValue = "With" Then
            tbxWorkCheckBefore.Enabled = True
            tbxWorkCheckAfter.Enabled = True
        Else
            tbxWorkCheckBefore.Text = ""
            tbxWorkCheckAfter.Text = ""
            tbxWorkCheckBefore.Enabled = False
            tbxWorkCheckAfter.Enabled = False
        End If
    End Sub

    Protected Sub ddlReOccurenceMode_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlReOccurenceMode.SelectedIndexChanged
        If ddlReOccurenceMode.SelectedValue = "Re-occurrence BM" Then
            tbxRoBMTimes.Enabled = True
        Else
            tbxRoBMTimes.Text = ""
            tbxRoBMTimes.Enabled = False

        End If
    End Sub

    Protected Sub ddlReqToOtherSec_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlReqToOtherSec.SelectedIndexChanged
        If ddlReqToOtherSec.SelectedValue = "Yes" Then
            tbxIfYes.Enabled = True
        Else
            tbxIfYes.Text = ""
            tbxIfYes.Enabled = False
        End If
    End Sub

    Protected Sub ddlAQI_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlAQI.SelectedIndexChanged
        If ddlAQI.SelectedValue = "Yes" Then
            rdbAQI.SelectedIndex = 0
        Else
            rdbAQI.SelectedIndex = 1
        End If
    End Sub

    Protected Sub ddlTRC_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlTRC.SelectedIndexChanged
        If ddlTRC.SelectedValue = "Yes" Then
            rdbAndon.SelectedIndex = 0
        Else
            rdbAndon.SelectedIndex = 1
        End If
    End Sub

    Protected Sub btnGLResolvedConf_Click(sender As Object, e As EventArgs) Handles btnGLResolvedConf.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLGLResolvedOPReq", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "15")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("GLResolvedRemarks", Me.tbxGLResolvedRemarks.Text)
                oCmd.Parameters.AddWithValue("GLResolvedOPReqBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("GLResolvedOPReqDate", DateTime.Now)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLInvalid(_bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub btnPETurnovertoCellcon_Click(sender As Object, e As EventArgs)
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPETurnovertoPESCelcon", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "7")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("TurnoverPM", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("TimeTurnover", DateTime.Now)
                oCmd.Parameters.AddWithValue("Turnover", "CC")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        PMSaveBMData()

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLTurnover("Selcon", _bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub btnPETurnovertoNinshiki_Click(sender As Object, e As EventArgs)
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPETurnovertoPESCelcon", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "7")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("TurnoverPM", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("TimeTurnover", DateTime.Now)
                oCmd.Parameters.AddWithValue("Turnover", "VIS")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        PMSaveBMData()

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLTurnover("Ninshiki", _bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")
    End Sub

    Protected Sub btnPESTurnovertoEE_Click(sender As Object, e As EventArgs)
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLPETurnovertoPESCelcon", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "7")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("TurnoverPM", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("TimeTurnover", DateTime.Now)
                oCmd.Parameters.AddWithValue("Turnover", "EE")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        PMSaveBMData()

        'PES-Migs For Viewer
        Dim _bmReference As String = ""
        _bmReference = "PL" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLot1.Text
        PLTurnover("EE", _bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/DashBoard.aspx")

    End Sub

    Protected Sub btnConfirmPERepairDone_Click(sender As Object, e As EventArgs)
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLUpdateBMStatus", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "8")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

                Response.Redirect("~/DashBoard.aspx")

            End Using
        End Using
    End Sub

    Private Function getEMPOngoingBM() As String
        Dim oConn As New SqlConnection
        Dim myCount As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT COUNT(bmID) myCount FROM PLBMMaintenance WHERE BMStatusID IN (3) AND CurrentPM='" & Me.inAccountNo & "' "
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            myCount = DR("myCount").ToString
        Loop
        oConn.Close()

        Return myCount

    End Function

    Private Function getEMPOngoingBMID() As String
        Dim oConn As New SqlConnection
        Dim mybmID As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT bmID FROM PLBMMaintenance WHERE BMStatusID IN (3) AND CurrentPM='" & Me.inAccountNo & "' "
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            mybmID = DR("bmID").ToString
        Loop
        oConn.Close()

        Return mybmID

    End Function

    Protected Sub btnContinue_Click(sender As Object, e As EventArgs)
        Dim TotalStopTime As String = 0
        Dim LastBMStop As DateTime = Convert.ToDateTime(lblLastBMStop.Text)

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLUpdateBMStatus", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "3")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        Dim TotalStopTime_ As String = lblTotalStopTime.Text
        If TotalStopTime_ = "" Then TotalStopTime_ = "0"
        TotalStopTime = (DateDiff(DateInterval.Minute, LastBMStop, DateTime.Now) + Convert.ToInt32(TotalStopTime_)).ToString()

        insertBMStopLogs(Me.lblbmID.Text, inProc, inLoc, inAccountNo, DateTime.Now, "CONTINUE")

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("UPDATE PLBMMaintenance SET CurrentPM='" & inAccountNo & "', LastBMContinue='" & DateTime.Now & "',TotalStopTime=" & TotalStopTime & " WHERE bmID=" & Me.lblbmID.Text, oConn)

                oCmd.CommandType = CommandType.Text

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

                Response.Redirect("~/DashBoard.aspx")

            End Using
        End Using

    End Sub

    Protected Sub btnOnHold_Click(sender As Object, e As EventArgs)
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPLUpdateBMStatus", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "21")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        insertBMStopLogs(Me.lblbmID.Text, inProc, inLoc, inAccountNo, DateTime.Now, "ON-HOLD")

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("UPDATE PLBMMaintenance SET CurrentPM='" & inAccountNo & "', LastBMStop='" & DateTime.Now & "' WHERE bmID=" & Me.lblbmID.Text, oConn)

                oCmd.CommandType = CommandType.Text

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

                Response.Redirect("~/DashBoard.aspx")

            End Using
        End Using
    End Sub

    Private Sub insertBMStopLogs(bmID_ As String, Process_ As String, Location_ As String, BMStopTimeLogsBy_ As String, BMStopTimeLogsDate_ As DateTime, BMStopTimeLogsStatus_ As String)
        Dim sqlInsert As String = "INSERT INTO BMStopTimeLogs(bmID, Process, Location,BMStopTimeLogsBy,BMStopTimeLogsDate, BMStopTimeLogsStatus) VALUES(" & bmID_ & ",'" & Process_ & "','" & Location_ & "','" & BMStopTimeLogsBy_ & "','" & BMStopTimeLogsDate_ & "','" & BMStopTimeLogsStatus_ & "') "
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand(sqlInsert, oConn)

                oCmd.CommandType = CommandType.Text

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using
    End Sub

    Protected Sub GridView1_PageIndexChanging(sender As Object, e As GridViewPageEventArgs) Handles GridView1.PageIndexChanging
        GridView1.PageIndex = e.NewPageIndex
        Me.LoadBMList(Me.ddlMCNo.Text)
    End Sub

    Protected Sub btnChangeCurrentPE_Click(sender As Object, e As EventArgs)
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("UPDATE PLBMMaintenance SET CurrentPM='" & inAccountNo & "' WHERE bmID=" & Me.lblbmID.Text, oConn)

                oCmd.CommandType = CommandType.Text

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using
    End Sub
End Class