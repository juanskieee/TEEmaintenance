
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Private Sub setPanelAccess(inRole As String)

        'This is where the Tab enables per role
        Select Case (UCase(inRole))
            Case "OP"
                Me.enabledPanelsOP()
                Exit Select
            Case "GL"
                Me.enabledPanelsGL()
                Exit Select
            Case "TE"
                Me.enabledPanelsTE()
                Exit Select
            Case "TEI", "TED", "TES"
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
        'If UCase(inRole) <> "OP" And UCase(inRole) <> "GL" Then
        '    Dim desc As String = ""
        '    lblSkill.Visible = True
        '    If Me._skillLevel = "2" Then
        '        desc = "Junior - Can conduct BM repair but need confirmation of Senior Level."
        '        Me.btnPMEndRepair.Visible = False
        '        Me.btnPEEndRepair.Visible = False
        '        lblSkill.ForeColor = Drawing.Color.Orange
        '    ElseIf Me._skillLevel = "3" Then
        '        desc = "Senior - Can conduct BM repair."
        '        lblSkill.ForeColor = Drawing.Color.LimeGreen
        '    ElseIf Me._skillLevel = "4" Then
        '        desc = "Specialist - Can conduct BM repair and can teach to other PM."
        '        lblSkill.ForeColor = Drawing.Color.Green
        '    Else
        '        If Me._skillLevel = "1" Then
        '            desc = "Beginner - Cannot conduct BM repair."
        '        Else9
        '            desc = "No License - Cannot conduct BM repair."
        '        End If

        '        lblSkill.ForeColor = Drawing.Color.Red
        '        ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
        '        Me.cbtnPMApproveGLOPReq.Visible = False
        '        Me.cbtnPMApproveGLOPReq_Invalid.Visible = False
        '        Me.btnPMTurnovertoPE.Visible = False
        '        Me.btnPMSaveData.Visible = False
        '        Me.btnPMEndRepair.Visible = False
        '        Me.btnOnHold.Visible = False
        '        Me.btnConfirmPERepairDone.Visible = False
        '        Me.btnContinue.Visible = False
        '        Me.cbtnPEApprovePMTurnover.Visible = False
        '        Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
        '        Me.btnPETurnovertoCellcon.Visible = False
        '        Me.btnPETurnovertoNinshiki.Visible = False
        '        Me.btnPESaveData.Visible = False
        '        Me.btnPEEndRepair.Visible = False
        '        Me.btnPESTurnovertoEE.Visible = False
        '        Me.btnChangeCurrentPE.Visible = False
        '    End If
        '    lblSkill.Text = "Skill Level: " & desc
        'Else
        '    lblSkill.Visible = False
        'End If
    End Sub

    Private Sub enabledPanelsVIS()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")

        ElseIf Me.lblBMStatusID.Text = "7" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(True, True, True, True, True, True, True, True, False, True, False, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.btnPESaveData.Visible = False
            Me.btnPEEndRepair.Visible = False
            Me.btnPESTurnovertoEE.Visible = False
            Me.btnChangeCurrentPE.Visible = False


        Else

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)


            Me.btnPrintPDF.Visible = True
            Me.btnPrintEMPDF.Visible = True
            btnPrintEMExcel.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.pnlQualityConfirmation.Enabled = False
        End If

        Me.pnlQualityConfirmation.Enabled = False
    End Sub

    Private Sub enabledPanelsCC()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")

        ElseIf Me.lblBMStatusID.Text = "7" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(True, True, True, True, True, True, True, True, False, True, False, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            If Me.lblTurnover.Text = "CC" Or Me.lblTurnover.Text = "VIS" Then
                Me.btnPESaveData.Visible = False
                Me.btnPEEndRepair.Visible = False
                Me.btnPESTurnovertoEE.Visible = False
                Me.btnChangeCurrentPE.Visible = False
            End If


        Else
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)


            Me.btnPrintPDF.Visible = True
            Me.btnPrintEMPDF.Visible = True
            btnPrintEMExcel.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.pnlQualityConfirmation.Enabled = False
        End If

        Me.pnlQualityConfirmation.Enabled = False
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

    Private Sub VisibleSystemTab(DetailsOfRequest As Boolean, DetailsofPM As Boolean, TreatmentCountermeasure As Boolean, ReplacedParts As Boolean, QualityConfirmation As Boolean, Summary As Boolean, EvidenceMaking As Boolean, Ocap As Boolean, TSC As Boolean, MachineMaintenanceHistory As Boolean, Accreditors As Boolean, Analysis As Boolean)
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
        tpAnalysis.Visible = Analysis
        tpAccreditors.Visible = Accreditors
    End Sub

    Private Sub EnabledSystemTabPanel(DetailOfReq As Boolean, DetailsofPM As Boolean, TreatmentCMeasure As Boolean, ReplacedParts As Boolean, QualityConfirmation As Boolean, Summary As Boolean, EvidenceMaking As Boolean, OCap As Boolean, TSC As Boolean, MMHistory As Boolean, Accreditors As Boolean, Analysis As Boolean)
        pnlQualityConfirmation.Enabled = DetailOfReq
        pnlDetailsofPM.Enabled = DetailsofPM
        pnlTreatmentCMeasure.Enabled = TreatmentCMeasure
        pnlReplacedParts.Enabled = ReplacedParts
        pnlQualityConfirmation.Enabled = QualityConfirmation
        pnlSummary.Enabled = Summary
        pnlEvidenceMaking.Enabled = EvidenceMaking
        pnlOCap.Enabled = OCap
        pnlTSC.Enabled = TSC
        pnlDetailOfReq.Enabled = MMHistory
        pnlAccreditors.Enabled = Accreditors
        pnlAnalysis.Enabled = Analysis
    End Sub
    Private Sub disableComboBox()

        Dim arr() As DropDownList = {tbxQProd1, tbxQProd2, tbxQProd3, tbxQProd4, tbxQProd5, tbxQProd6, tbxQProd7, tbxQProd8, tbxQProd9, tbxQProd10, tbxQProd11, tbxQProd12, tbxEDSCS1Pprod, ddlQJudgement1, ddlQJudgement2, ddlQJudgement3, ddlQJudgement4, ddlQJudgement5, ddlQJudgement6, ddlQJudgement7, ddlQJudgement8, ddlQJudgement9, ddlQJudgement10, ddlQJudgement11, ddlQJudgement12, ddlQJudgement14, tbxEDSCSP1quality, ddOverdrive, ddTEJudgment, ddlMittomonaiClaim, ddGLJudgment, ddlQc1, ddlQc2}

        For i = 0 To arr.Count - 1

            For Each item As ListItem In arr(i).Items
                If item.Value = "0" Then
                    item.Attributes.Add("disabled", "disabled")
                End If
                If item.Value = "No" Then
                    item.Attributes.Add("disabled", "disabled")
                End If
                If item.Value = "Fail" Then
                    item.Attributes.Add("disabled", "disabled")
                End If
                If item.Value = "Pass" Then
                    item.Attributes.Add("disabled", "disabled")
                End If
            Next

        Next

    End Sub
End Class
