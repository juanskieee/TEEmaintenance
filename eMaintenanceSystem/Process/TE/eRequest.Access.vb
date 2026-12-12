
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


    Private Sub enabledPanelsOP()

        If Me.lblBMStatusID.Text = "0" Then
            'Command Button Enabled
            btnGLConf.Visible = True

            'Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, False, False, False, True, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            'Control the datagrid view inside components disabled the OCAP Remarks when in the first request. 2/2/2021
            Dim i As Integer
            For Each gvr As GridViewRow In GridView4.Rows

                CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = True
                CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Enabled = False
                CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Enabled = False
                i += 1
            Next


            'Enabled/Disabled Fields
            'Enable appropriate fields for OP
            tbxCheckedBy2.Enabled = False
            tbxPass2.Enabled = False
            tbxFail2.Enabled = False
            tbxTTL2.Enabled = False
            tbxVisual2.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = False

            Me.txtWDSetupQty.Enabled = False
            Me.txtWDWIPQty.Enabled = False
            Me.txtWDBoxBoardQty.Enabled = False

            Me.tbxBinCat.Enabled = False

            'Additional code for disabling this textbox rev 4/13/2022
            Me.tbxVisual1.Enabled = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False


            tbxCheckedBy1.Text = inAccountNo
        Else
            btnGLConf.Visible = False

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, False, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False

            Me.txtWDSetupQty.Enabled = False
            Me.txtWDWIPQty.Enabled = False
            Me.txtWDBoxBoardQty.Enabled = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

        End If


    End Sub

    Private Sub enabledPanelsGL()
        If Me.lblBMStatusID.Text = "0" Then
            'Command Button Enabled
            btnGLConf.Visible = True

            'Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, False, False, False, True, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Dim i As Integer
            For Each gvr As GridViewRow In GridView4.Rows

                CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = True
                'nath 2022
                CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Enabled = True
                CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Enabled = True
                i += 1
            Next

            'Enabled/Disabled Fields
            'Enable appropriate fields for OP

            rdbAQI.Enabled = True
            rdbAndon.Enabled = True
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

            tbxCheckedBy1.Text = inAccountNo

        ElseIf Me.lblBMStatusID.Text = "1" Then

            Dim i As Integer
            For Each gvr As GridViewRow In GridView4.Rows

                CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = False
                'nath 2022
                CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Enabled = True
                CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Enabled = True
                i += 1
            Next

            'Command Button Enabled
            btnGLInvalidOPReq.Visible = True
            cbtnGLResolvedOPReq.Visible = True

            'Add function on this when the request returned by TE to GL then proceed button will be not visible. 1/18/2022
            If lblTEtoGLReturnBy.Text <> "" And lblTEtoGLDate.Text <> "" Then
                cbtnGLApproveOPReq.Visible = False
            Else
                cbtnGLApproveOPReq.Visible = True
            End If

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, False, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(True, False, False, False, False, False, False, True, False, False, False, False)

            'Enabled/Disabled Fields

            rdbGLAndon.Enabled = True

            ddlMCNo.Enabled = True
            ddlOPClassification.Enabled = True
            ddlMCStatus.Enabled = True
            tbxTesterType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxLOTNo.Enabled = False
            tbxDeviceName.Enabled = False
            tbxPKGName.Enabled = False
            tbxAcceptQRCode.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            tbxGLConfirmOPReq.Enabled = False

            Me.tbxBinCat.Enabled = False

            rdbAQI.Enabled = False
            rdbAndon.Enabled = True
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = False

            tbxCheckedBy2.Enabled = False
            tbxPass2.Enabled = False
            tbxFail2.Enabled = False
            tbxTTL2.Enabled = False
            tbxVisual2.Enabled = False

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLResolved.Visible = True
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

            'Additional code for disabling this textbox rev 4/13/2022
            Me.tbxVisual1.Enabled = False

            ddProbe.Enabled = True
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "4" Or Me.lblBMStatusID.Text = "8" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(True, True, False, False, True, False, False, True, False, True, False, False)
            tpEvidenceMakingAfter.Visible = True

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            'Enabled/Disabled Fields

            ddlMCNo.Enabled = False
            ddlOPClassification.Enabled = False
            ddlMCStatus.Enabled = False
            tbxTesterType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxLOTNo.Enabled = False
            tbxDeviceName.Enabled = False
            tbxPKGName.Enabled = False
            tbxAcceptQRCode.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            tbxGLConfirmOPReq.Enabled = False
            rdbAQI.Enabled = False

            'check disable rdbGLAndon and enable rdbGLAndon2 rev 10/15/2020
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = True
            tbxTesterNo.Enabled = False
            tbxCellLine.Enabled = False
            ddlMCNo.Enabled = False
            ddlOPClassification.Enabled = False
            ddlMCStatus.Enabled = False
            tbxTesterType.Enabled = False
            tbxOSTester.Enabled = False
            tbxFTProgram.Enabled = False
            tbxLOTNo.Enabled = False
            tbxDeviceName.Enabled = False
            tbxPKGName.Enabled = False
            tbxShipmentDate.Enabled = False
            tbxTestNoNG.Enabled = False
            tbxLotNG.Enabled = False
            tbxKeepSample.Enabled = False
            tbxBinCat.Enabled = False

            ddlOPRemarks.Enabled = False
            ddlDesignation.Enabled = False
            ddlSetup.Enabled = False
            ddlOPPosition.Enabled = False
            ddlTestFlow.Enabled = False

            Me.chkboxDUT1.Enabled = False
            Me.chkboxDUT2.Enabled = False
            Me.chkboxDUT3.Enabled = False
            Me.chkboxDUT4.Enabled = False
            Me.chkboxDUT5.Enabled = False
            Me.chkboxDUT6.Enabled = False
            Me.chkboxDUT7.Enabled = False
            Me.chkboxDUT8.Enabled = False
            Me.chkboxDUT9.Enabled = False

            Me.chkbin6.Enabled = False
            Me.chkbin7.Enabled = False
            Me.chkbin8.Enabled = False
            Me.chkbin9.Enabled = False
            Me.chkbin10.Enabled = False
            Me.chkbin11.Enabled = False
            Me.chkbin12.Enabled = False
            Me.chkbin13.Enabled = False
            Me.chkbin14.Enabled = False
            Me.chkbin15.Enabled = False
            Me.chkbin16.Enabled = False
            Me.chkbin17.Enabled = False
            Me.chkbin18.Enabled = False
            Me.chkbin19.Enabled = False
            Me.chkbin29.Enabled = False
            Me.chkbin30.Enabled = False
            Me.chkbin31.Enabled = False
            Me.chkbin32.Enabled = False

            tbxBoardBox.Enabled = False
            tbxSubDUT.Enabled = False
            tbxFreq.Enabled = False

            Me.txtProbeRngBefore.Enabled = False
            Me.txtProbeRngAfter.Enabled = False
            Me.txtIronPlateBefore.Enabled = False
            Me.txtIronPlateAfter.Enabled = False
            Me.txtEDSDutNg.Enabled = False
            Me.txtEDSDutCount.Enabled = False
            Me.txtStopAddX.Enabled = False
            Me.txtStopAddY.Enabled = False
            Me.txtStartAddX.Enabled = True
            Me.txtStartAddY.Enabled = True

            tbxLotSampleConfirmation1.Enabled = True

            ddlMittomonaiClaim.Enabled = False
            tbxLotSlipvsOIS.Enabled = False
            tbxLoadOIS.Enabled = False
            tbxLoadTestFlow.Enabled = False
            tbxFTADisk.Enabled = False
            tbxExternalAccessories.Enabled = False
            tbxLastTestNoCheck.Enabled = False
            tbxDropICCheckAfterWork.Enabled = False
            tbxDropICCheckBy.Enabled = False
            tbxBoxChangedfrom.Enabled = False
            tbxBoxChangedTo.Enabled = False
            tbxTesterChangeFrom.Enabled = False
            tbxTesterChangeTo.Enabled = False
            ddlQItemsYN1.Enabled = False
            ddlQItemsYN2.Enabled = False
            ddlQItemsYN3.Enabled = False
            ddlQItemsYN4.Enabled = False
            ddlQItemsYN5.Enabled = False
            ddProbe.Enabled = True
            ddlQItemsNoIC.Enabled = False

            ddlQJudgement1.Enabled = False
            ddlQJudgement2.Enabled = False
            ddlQJudgement3.Enabled = False
            ddlQJudgement4.Enabled = False
            ddlQJudgement5.Enabled = False
            ddlQJudgement6.Enabled = False
            ddlQJudgement7.Enabled = False
            ddlQJudgement8.Enabled = False
            ddlQJudgement9.Enabled = False
            ddlQJudgement10.Enabled = False
            ddlQJudgement11.Enabled = False
            ddlQJudgement12.Enabled = False
            ddlQJudgement13.Enabled = False
            ddTEJudgment.Enabled = False
            ddlQc2.Enabled = False

            'Added new drop down list box item for the new revision rev 4/18/2022
            ddlCPUtest.Enabled = False

            tbxStoAdY.Enabled = False
            tbxStoAdX.Enabled = False
            tbxTEX.Enabled = False
            tbxTEY.Enabled = False
            tbxPDGLX.Enabled = True
            tbxPDGLY.Enabled = True



            tbxWaferMapA.Enabled = False
            tbxWaferMapNOD.Enabled = False



            Me.tbxEDSCS1Pprod.Enabled = True
            Me.tbxEDSCSP1quality.Enabled = False

            tbxQProd1.Enabled = True
            tbxQProd2.Enabled = True
            tbxQProd3.Enabled = True
            tbxQProd4.Enabled = True
            tbxQProd5.Enabled = True
            tbxQProd6.Enabled = True
            tbxQProd7.Enabled = True
            tbxQProd8.Enabled = True
            tbxQProd9.Enabled = True
            tbxQProd10.Enabled = True
            tbxQProd11.Enabled = True
            tbxQProd12.Enabled = True
            tbxQProd14.Enabled = True
            tbxQProd13.Enabled = True
            ddlQc1.Enabled = True
            ddGLJudgment.Enabled = True

            tbxE1.Enabled = False
            tbxE2.Enabled = False
            tbxE3.Enabled = False
            tbxE4.Enabled = False
            tbxE5.Enabled = False

            tbxNGU1.Enabled = False
            tbxNGU2.Enabled = False
            tbxNGU3.Enabled = False
            tbxNGU4.Enabled = False
            tbxNGU5.Enabled = False


            Me.btnGLConfirmPMDone.Visible = True

            'Include Button Return to TE for the TERepair Done Status July-03-2020
            'Remove Button Return to TE for TERpair Done Status as per sir Jayson V. June, 9 2021
            Me.btnGLReturntoPM.Visible = False

            'Disabled as per sir Arman GL must request those documents from PM
            'Me.btnGLReturntoPM.Visible = True
            'Me.btnPrintPDF.Visible = True
            'Me.btnPrintEMPDF.Visible = True
            'Me.btnPrintEMExcel.Visible = True

            tbxCheckedBy1.Enabled = False
            tbxPass1.Enabled = False
            tbxFail1.Enabled = False
            tbxTTL1.Enabled = False
            tbxVisual1.Enabled = False

            tbxCheckedBy2.Enabled = False
            tbxPass2.Enabled = False
            tbxFail2.Enabled = False
            tbxTTL2.Enabled = False
            tbxVisual2.Enabled = False

            Me.tbxGLJudgment.Enabled = False
            Me.tbxTEJudgment.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = True

            Me.tbxCI_A3.Enabled = False
            Me.tbxCI_A4.Enabled = False
            Me.tbxCI_A5.Enabled = False
            Me.tbxCI_A6.Enabled = False
            Me.tbxCI_A7.Enabled = False

            Me.tbxCI_B1.Enabled = False
            Me.tbxCI_B2.Enabled = False
            Me.tbxCI_B3.Enabled = False
            Me.tbxCI_B4.Enabled = False
            Me.tbxCI_B5.Enabled = False
            Me.tbxCI_B6.Enabled = False

            Me.tbxCI_C1.Enabled = False
            Me.tbxCI_C2.Enabled = False
            Me.tbxCI_C3.Enabled = False
            Me.tbxCI_C4.Enabled = False
            Me.tbxCI_C5.Enabled = False
            Me.tbxCI_C6.Enabled = False
            Me.tbxCI_C7.Enabled = False
            Me.tbxCI_C8.Enabled = False

            Me.tbxSpecs1.Enabled = False
            Me.tbxSpecs2.Enabled = False
            Me.tbxSpecs3.Enabled = False

            Me.tbxARBefore1.Enabled = False
            Me.tbxARBefore2.Enabled = False
            Me.tbxARBefore3.Enabled = False

            Me.tbxARAfter1.Enabled = False
            Me.tbxARAfter2.Enabled = False
            Me.tbxARAfter3.Enabled = False

            Me.tbxDropICCheck.Enabled = False
            Me.tbxReqTestNoNG.Enabled = False

            VR_Number1.Enabled = False
            VR_Number2.Enabled = False
            VR_Number3.Enabled = False

            CheckBox2.Enabled = False
            CheckBox3.Enabled = False
            tbxQProd1.Visible = True
            tbxQProd4.Visible = True
            tbxQProd8.Visible = True




            If lblPriority.Text = "QUALITY BM" Then
                tbxRequestTo.Visible = True
                tbxGLConf.Visible = True
                tbxRemarksGL.Visible = True
                tbxChangePoint.Visible = True

                tbxRequestTo.Enabled = False
                tbxGLConf.Enabled = True
                tbxRemarksGL.Enabled = True
                tbxChangePoint.Enabled = False
            Else
                tbxRequestTo.Visible = True
                tbxGLConf.Visible = True
                tbxRemarksGL.Visible = True
                tbxChangePoint.Visible = True

                tbxRequestTo.Enabled = False
                tbxGLConf.Enabled = False
                tbxRemarksGL.Enabled = False
                tbxChangePoint.Enabled = False
            End If

        Else
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)
            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            'btnPrintEMPDF.Visible = True
            'btnPrintEMExcel.Visible = True

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False
        End If

    End Sub

    Private Sub enabledPanelsPM()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPMApproveGLOPReq.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True


        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False, True)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Enabled/Disabled Fields



            Me.btnPMTurnovertoPE.Visible = False
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True
            Me.btnOnHold.Visible = True

        ElseIf Me.lblBMStatusID.Text = "4" Then
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Me.btnGLReturntoPM.Visible = True
            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True
        ElseIf Me.lblBMStatusID.Text = "5" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False, True)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Enabled/Disabled Fields


            Me.btnPMTurnovertoPE.Visible = False
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True

            'ElseIf Me.lblBMStatusID.Text = "8" Then
            '    Me.cbtnPMConfirmPEDone.Visible = True
            '    Me.ModalPanel_cbtnPMConfirmPEDone.Visible = True
        ElseIf Me.lblBMStatusID.Text = "10" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "11" Then
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Me.btnGLReturntoPM.Visible = True
            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True


        ElseIf Me.lblBMStatusID.Text = "12" Then
            Me.btnPMRetAcc.Visible = True

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.ddlAccreditorI4MID.Enabled = False
            Me.tbxAccreditorRemarks.Enabled = False
            Me.tbxSectRemarks.Enabled = False
            Me.tbxDeptManager.Enabled = False
            Me.tbxAccreditorPMReply.Enabled = True

            Me.ddlAcceditorBMCategory.Enabled = False
            'Me.ddlAccBMContentID.Enabled = False
            Me.ddlAccRequestItem.Enabled = False
            Me.ddlACCBMUnitID.Enabled = False
            Me.ddlBMUnitSpciID.Enabled = False
            Me.ddlBMACCPointID.Enabled = False
            Me.ddlBMACCWorkContentID.Enabled = False
            Me.ddlBMACCCauseID.Enabled = False
            Me.ddlBMACCCauseSpeciID.Enabled = False
            Me.ddlACCPrevMeasureID.Enabled = False
            Me.ddlAcredINSPN.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "4" Or Me.lblBMStatusID.Text = "8" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Enabled/Disabled Fields


            ddlMCNo.Enabled = False
            ddlOPClassification.Enabled = False
            ddlMCStatus.Enabled = False
            tbxTesterType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxLOTNo.Enabled = False
            tbxDeviceName.Enabled = False
            tbxPKGName.Enabled = False
            tbxAcceptQRCode.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            tbxGLConfirmOPReq.Enabled = False
            rdbAQI.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = True
            rdbGLAndon2.Enabled = True


            Me.btnGLConfirmPMDone.Visible = False

            'Disabled as per sir Arman GL must request those documents from PM
            'Me.btnGLReturntoPM.Visible = True
            'Me.btnPrintPDF.Visible = True
            'Me.btnPrintEMPDF.Visible = True
            'Me.btnPrintEMExcel.Visible = True


            btnConfirmPERepairDone.Visible = False
        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Enabled/Disabled Fields



            'Me.btnPMTurnovertoPE.visible = False
            'Me.btnPMSaveData.Visible = True
            'Me.btnPMEndRepair.Visible = True

            'Me.isNotQuality2.Enabled = True

            btnConfirmPERepairDone.Visible = False

        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            btnContinue.Visible = True

        Else
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True
        End If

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

    Private Sub enabledPanelsTE()

        If ddlOPClassification.SelectedValue = 7 Then
            tbPMCheckSheet.Visible = True
        End If

        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPMApproveGLOPReq.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, False, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(True, False, False, False, False, False, True, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False

            ModalPanel_TEtoGL.Visible = True


            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.cbtnReturnToPDGL.Visible = True


            'Enable [DOR] panel for TE but only Classification Data only 6-3-2021 ======

            Me.tbxTesterNo.Enabled = False
            Me.tbxCellLine.Enabled = False
            Me.ddlMCNo.Enabled = False
            Me.ddlOPClassification.Enabled = True
            Me.ddlMCStatus.Enabled = False
            Me.tbxTesterType.Enabled = False
            Me.tbxOSTester.Enabled = False
            Me.tbxFTProgram.Enabled = False

            Me.tbxLOTNo.Enabled = False
            Me.tbxDeviceName.Enabled = False
            Me.tbxPKGName.Enabled = False
            Me.tbxShipmentDate.Enabled = False
            Me.tbxAcceptQRCode.Enabled = False
            Me.btnNoQR.Enabled = False

            Me.rdbAQI.Enabled = False
            Me.rdbAndon.Enabled = False
            Me.rdbGLAndon2.Enabled = False

            Me.tbxDateOfOccurrence.Enabled = False
            Me.tbxGLConfirmOPReq.Enabled = False
            Me.tbxTestNoNG.Enabled = False
            Me.tbxLotNG.Enabled = False
            Me.tbxKeepSample.Enabled = False
            Me.ddlOPRemarks.Enabled = False
            Me.ddlDesignation.Enabled = False
            Me.ddlSetup.Enabled = False
            Me.tbxOPOthers.Enabled = False
            Me.ddlOPPosition.Enabled = False
            Me.ddlTestFlow.Enabled = False

            Me.chkboxDUT1.Enabled = False
            Me.chkboxDUT2.Enabled = False
            Me.chkboxDUT3.Enabled = False
            Me.chkboxDUT4.Enabled = False
            Me.chkboxDUT5.Enabled = False
            Me.chkboxDUT6.Enabled = False
            Me.chkboxDUT7.Enabled = False
            Me.chkboxDUT8.Enabled = False
            Me.chkboxDUT9.Enabled = False

            Me.chkbin6.Enabled = False
            Me.chkbin7.Enabled = False
            Me.chkbin8.Enabled = False
            Me.chkbin9.Enabled = False
            Me.chkbin10.Enabled = False
            Me.chkbin11.Enabled = False
            Me.chkbin12.Enabled = False
            Me.chkbin13.Enabled = False
            Me.chkbin14.Enabled = False
            Me.chkbin15.Enabled = False
            Me.chkbin16.Enabled = False
            Me.chkbin17.Enabled = False
            Me.chkbin18.Enabled = False
            Me.chkbin19.Enabled = False
            Me.chkbin29.Enabled = False
            Me.chkbin30.Enabled = False
            Me.chkbin31.Enabled = False
            Me.chkbin32.Enabled = False
            Me.tbxBinCat.Enabled = False

            'Me.tbxDUT1.Enabled = False
            'Me.tbxDUT2.Enabled = False
            'Me.tbxDUT3.Enabled = False
            'Me.tbxDUT4.Enabled = False
            'Me.tbxDUT5.Enabled = False
            'Me.tbxDUT6.Enabled = False
            'Me.tbxDUT7.Enabled = False
            'Me.tbxDUT8.Enabled = False

            tbxBoardBox.Enabled = False

            'Me.tbxBoxNo1.Enabled = False
            'Me.tbxBoxNo2.Enabled = False
            'Me.tbxBoxNo3.Enabled = False
            'Me.tbxBoxNo4.Enabled = False
            'Me.tbxBoxNo5.Enabled = False
            'Me.tbxBoxNo6.Enabled = False
            'Me.tbxBoxNo7.Enabled = False
            'Me.tbxBoxNo8.Enabled = False

            Me.tbxSubDUT.Enabled = False
            Me.tbxFreq.Enabled = False
            Me.btnTEretSktPDGL.Visible = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.tbxCheckedBy1.Enabled = False
            Me.tbxPass1.Enabled = False
            Me.tbxFail1.Enabled = False
            Me.tbxTTL1.Enabled = False
            Me.tbxVisual1.Enabled = False
            Me.tbxTESign.Enabled = False
            Me.tbxPDSign1.Enabled = False

            Me.tbxCheckedBy2.Enabled = False
            Me.tbxPass2.Enabled = False
            Me.tbxFail2.Enabled = False
            Me.tbxTTL2.Enabled = False
            Me.tbxVisual2.Enabled = False
            Me.tbxPDSign2.Enabled = False
            '=========================================================================

        ElseIf Me.lblBMStatusID.Text = "3" Then

            If (CheckBeforeEvidence()) Then
                ' ddlECondition_After.Items.FindByValue("AFTER").Enabled = True
                'Visble/Enabled/Disabled System Tab
                VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
                tpEvidenceMakingAfter.Visible = True

                ModalPanel_cbtnPEApprovePMTurnover.Visible = False
                ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
                ModalPanel_cbtnPMConfirmPEDone.Visible = False
                ModalPanel_GLInvalidOPReeq.Visible = False
                ModalPanel_GLResolved.Visible = False
                ModalPanel_TEtoGL.Visible = False

                ModalPanel_TEtoGL.Visible = False
                Me.cbtnReturnToPDGL.Visible = False

                'Enabled/Disabled Fields
                Me.btnPMTurnovertoPE.Visible = False
                Me.btnPMEndRepair.Visible = False 'Disable this button due to it alwasy accidentally click rev 12/28/2021

                'Additional function button visible and enabled only to the TE Assigned and to other TE 2/8/2021
                If tbxCurrentPM.Text = inAccountNo Then
                    EnabledSystemTabPanel(True, True, True, True, True, True, True, False, True, True, False, True)
                    pnlEvidenceMaking_After.Enabled = True
                    Me.btnOnHold.Visible = True
                    Me.btnPMSaveData.Visible = True
                    Me.btnUpload.Enabled = True
                    Me.btnPMEndRepair.Visible = True

                    'lblSocketPDOnHold_Date ON HOLD where set to 1 time only 6/30/2021
                    If Me.lblSocketPDOnHold_Date.Text = "" And Me.lblSocketPDOnHold_Release.Text = "" Then

                        Me.btnTEretSktPDGL.Visible = True
                    Else
                        Me.btnTEretSktPDGL.Visible = False

                    End If

                Else
                    'EnabledSystemTabPanel(True, True, True, True, True, True, True, False, True, True, False, True)
                    VisibleSystemTab(True, True, True, False, False, False, True, True, If(tpTSC.Visible = False, False, False), False, False, False)
                    tpEvidenceMakingAfter.Visible = False
                    EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, False, False, False)
                    pnlEvidenceMaking_After.Enabled = False
                    Me.btnPMSaveData.Visible = False
                    Me.btnOnHold.Visible = False
                    Me.btnUpload.Enabled = False
                    Me.btnPMEndRepair.Visible = False
                    'Me.btnOnHold.Visible = True
                    'Me.btnPMSaveData.Visible = True
                    'Me.btnUpload.Enabled = True
                    'Me.btnPMEndRepair.Visible = True
                    'Me.btnTEretSktPDGL.Visible = False
                End If



                If lblPriority.Text = "QUALITY BM" Then
                    tbxRequestTo.Visible = True
                    tbxGLConf.Visible = True
                    tbxRemarksGL.Visible = True
                    tbxChangePoint.Visible = True

                    tbxRequestTo.Enabled = True
                    tbxGLConf.Enabled = False
                    tbxRemarksGL.Enabled = False
                    tbxChangePoint.Enabled = True
                Else
                    tbxRequestTo.Visible = True
                    tbxGLConf.Visible = True
                    tbxRemarksGL.Visible = True
                    tbxChangePoint.Visible = True

                    tbxRequestTo.Enabled = False
                    tbxGLConf.Enabled = False
                    tbxRemarksGL.Enabled = False
                    tbxChangePoint.Enabled = False
                End If




                cbtnPMApproveGLOPReq.Visible = False

                Tb1.Enabled = False
                tbxTestNoNG.Enabled = False
                tbxCellLine.Enabled = False
                tbxLotNG.Enabled = False
                tbxKeepSample.Enabled = False
                ddlOPRemarks.Enabled = True
                ddlDesignation.Enabled = False
                ddlSetup.Enabled = False
                ddlOPPosition.Enabled = False
                ddlTestFlow.Enabled = False

                tbxBinCat.Enabled = False

                tbxStoAdY.Enabled = True
                tbxStoAdX.Enabled = True
                tbxTEX.Enabled = True
                tbxTEY.Enabled = True
                tbxPDGLX.Enabled = False
                tbxPDGLY.Enabled = False

                tbxE1.Enabled = False
                tbxE2.Enabled = False
                tbxE3.Enabled = False
                tbxE4.Enabled = False
                tbxE5.Enabled = False

                tbxNGU1.Enabled = False
                tbxNGU2.Enabled = False
                tbxNGU3.Enabled = False
                tbxNGU4.Enabled = False
                tbxNGU5.Enabled = False

                chkbin6.Enabled = False
                chkbin7.Enabled = False
                chkbin8.Enabled = False
                chkbin9.Enabled = False
                chkbin10.Enabled = False
                chkbin11.Enabled = False
                chkbin12.Enabled = False
                chkbin13.Enabled = False
                chkbin14.Enabled = False
                chkbin15.Enabled = False
                chkbin16.Enabled = False
                chkbin17.Enabled = False
                chkbin18.Enabled = False
                chkbin19.Enabled = False
                chkbin29.Enabled = False
                chkbin30.Enabled = False
                chkbin31.Enabled = False
                Me.chkbin32.Enabled = False
                chkboxDUT1.Enabled = False
                chkboxDUT2.Enabled = False
                chkboxDUT3.Enabled = False
                chkboxDUT4.Enabled = False
                chkboxDUT5.Enabled = False
                chkboxDUT6.Enabled = False
                chkboxDUT7.Enabled = False
                chkboxDUT8.Enabled = False
                chkboxDUT9.Enabled = False

                'tbxDUT1.Enabled = False
                'tbxDUT2.Enabled = False
                'tbxDUT3.Enabled = False
                'tbxDUT4.Enabled = False
                'tbxDUT5.Enabled = False
                'tbxDUT6.Enabled = False
                'tbxDUT7.Enabled = False
                'tbxDUT8.Enabled = False

                tbxBoardBox.Enabled = False

                'tbxBoxNo1.Enabled = False
                'tbxBoxNo2.Enabled = False
                'tbxBoxNo3.Enabled = False
                'tbxBoxNo4.Enabled = False
                'tbxBoxNo5.Enabled = False
                'tbxBoxNo6.Enabled = False
                'tbxBoxNo7.Enabled = False
                'tbxBoxNo8.Enabled = False

                tbxSubDUT.Enabled = False
                tbxFreq.Enabled = False

                tbxCheckedBy1.Enabled = False
                tbxPass1.Enabled = False
                tbxFail1.Enabled = False
                tbxTTL1.Enabled = False
                tbxVisual1.Enabled = False

                tbxCheckedBy2.Enabled = False
                tbxPass2.Enabled = False
                tbxFail2.Enabled = False
                tbxTTL2.Enabled = False
                tbxVisual2.Enabled = False

                rdbAQI.Enabled = False
                rdbAndon.Enabled = False
                rdbGLAndon.Enabled = True
                rdbGLAndon2.Enabled = False

                'EDS-CSP Update data rev 11/05/2021
                If Me.txtReqProc.Text = "EDS" Then

                    'EDS-CSP Update data rev 11/05/2021

                    Me.ddlFPCheck.Enabled = False
                    Me.txtProbeRngBefore.Enabled = False
                    Me.txtProbeRngAfter.Enabled = False
                    Me.txtIronPlateBefore.Enabled = False
                    Me.txtIronPlateAfter.Enabled = False
                    Me.txtEDSDutNg.Enabled = False
                    Me.txtEDSDutCount.Enabled = False
                    Me.txtStopAddX.Enabled = False
                    Me.txtStopAddY.Enabled = False
                    Me.txtStartAddX.Enabled = False
                    Me.txtStartAddY.Enabled = False

                    tbxWafer.Enabled = False

                Else

                End If

                tbxQProd1.Enabled = False
                tbxQProd2.Enabled = False
                tbxQProd3.Enabled = False
                tbxQProd4.Enabled = False
                tbxQProd5.Enabled = False
                tbxQProd6.Enabled = False
                tbxQProd7.Enabled = False
                tbxQProd8.Enabled = False
                tbxQProd9.Enabled = False
                tbxQProd10.Enabled = False
                tbxQProd11.Enabled = False
                tbxQProd12.Enabled = False
                tbxQProd13.Enabled = False
                ddGLJudgment.Enabled = False

                Me.tbxEDSCS1Pprod.Enabled = False
                Me.tbxEDSCSP1quality.Enabled = True

                Me.tbxGLJudgment.Enabled = False
                Me.tbxTEJudgment.Enabled = False

                'Additional function modification for Evidence making process 7/7/2021
                Me.btnUpload.Enabled = False
                Me.btnUpdateEMaking.Enabled = False
                Me.oFile.Enabled = False
                Me.tbxBMEvidence_Category.Enabled = True
                Me.ddlECondition.Enabled = False
                Me.ddlCN.Enabled = False
                Me.tbxBMEvidence_Desc.Enabled = False

                Me.tbxBMEvidence_Category_After.Enabled = True
                Me.ddlECondition_After.Enabled = False
                Me.ddlCN_after.Enabled = False
                Me.tbxBMEvidence_Desc_After.Enabled = False
                Me.btnUpload_After.Enabled = False

                Me.txtSetupQTY.Enabled = False
                Me.txtWIPQTY.Enabled = False
                Me.txtBOXBOARDQTY.Enabled = False

                Me.lblGLTesterQRScan.Visible = False
                Me.txtGLtoTEIQRValid.Visible = False
                Me.lblPleasescanQR.Visible = False
                Me.txtGLtoTEIQRValid.Enabled = False

                'For further testing how to lock request so that other can't access the request 8-20-2020

            Else
                'Visble/Enabled/Disabled System Tab
                'ddlECondition.Items.FindByValue("AFTER").Enabled = True ' false
                VisibleSystemTab(True, False, False, False, False, False, True, True, False, False, False, False)
                EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, False, False, False)

                cbtnPMApproveGLOPReq.Visible = False

                ModalPanel_cbtnPEApprovePMTurnover.Visible = False
                ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
                ModalPanel_cbtnPMConfirmPEDone.Visible = False
                ModalPanel_GLInvalidOPReeq.Visible = False
                ModalPanel_GLResolved.Visible = False

                ModalPanel_TEtoGL.Visible = False
                Me.cbtnReturnToPDGL.Visible = False

                'Enabled/Disabled Fields

                Me.btnPMTurnovertoPE.Visible = False
                Me.btnPMSaveData.Visible = True
                Me.btnPMEndRepair.Visible = False

                'Additional function button visible and enabled only to the TE Assigned and to other TE 2/8/2021
                If tbxCurrentPM.Text = inAccountNo Then
                    Me.btnOnHold.Visible = True
                    Me.btnPMSaveData.Visible = True
                    Me.btnUpload.Enabled = True
                    Me.btnPMEndRepair.Visible = False 'Disable this button due to it alwasy accidentally click rev 12/28/2021

                    'lblSocketPDOnHold_Date ON HOLD where set to 1 time only 6/30/2021
                    If Me.lblSocketPDOnHold_Date.Text = "" And Me.lblSocketPDOnHold_Release.Text = "" Then

                        Me.btnTEretSktPDGL.Visible = True
                    Else
                        Me.btnTEretSktPDGL.Visible = False

                    End If

                Else
                    If TEAccept = Me.inAccountNo Then
                        Me.btnPMSaveData.Visible = True
                        Me.btnOnHold.Visible = True
                        Me.btnUpload.Enabled = True
                        Me.btnPMEndRepair.Visible = False
                        Me.btnTEretSktPDGL.Visible = True
                    Else

                        Me.btnPMSaveData.Visible = False
                        Me.btnOnHold.Visible = False
                        Me.btnUpload.Enabled = False
                        Me.btnPMEndRepair.Visible = False
                        Me.btnTEretSktPDGL.Visible = False
                    End If
                End If

                'EDS-CSP Update data rev 11/05/2021
                If Me.txtReqProc.Text = "EDS" Then

                    'EDS-CSP Update data rev 11/05/2021

                    Me.ddlFPCheck.Enabled = False
                    Me.txtProbeRngBefore.Enabled = False
                    Me.txtProbeRngAfter.Enabled = False
                    Me.txtIronPlateBefore.Enabled = False
                    Me.txtIronPlateAfter.Enabled = False
                    Me.txtEDSDutNg.Enabled = False
                    Me.txtEDSDutCount.Enabled = False
                    Me.txtStopAddX.Enabled = False
                    Me.txtStopAddY.Enabled = False
                    Me.txtStartAddX.Enabled = False
                    Me.txtStartAddY.Enabled = False

                Else
                End If

                'Additional function modification for Evidence making process 7/7/2021
                'tr_Rem.Style("display") = "none"
                'tbxBMEvidence_Desc.Visible = False

                'tr_Con.Style("display") = "none"
                'ddlECondition.Visible = False

                'tr_CN.Style("display") = "none"
                'ddlCN.Visible = False

                tr_Rem.Style("display") = "content"
                tbxBMEvidence_Desc.Visible = True

                tr_Con.Style("display") = "content"
                ddlECondition.Visible = True

                tr_CN.Style("display") = "content"
                ddlCN.Visible = True

                Me.txtSetupQTY.Enabled = False
                Me.txtWIPQTY.Enabled = False
                Me.txtBOXBOARDQTY.Enabled = False

                Me.btnUpload.Enabled = False
                Me.btnUpdateEMaking.Enabled = False
                Me.oFile.Enabled = False
                Me.tbxBMEvidence_Category.Enabled = True
                Me.ddlECondition.Enabled = False
                Me.ddlCN.Enabled = False
                Me.tbxBMEvidence_Desc.Enabled = False

                Me.lblGLTesterQRScan.Visible = False
                Me.txtGLtoTEIQRValid.Visible = False
                Me.lblPleasescanQR.Visible = False
                Me.txtGLtoTEIQRValid.Enabled = False

            End If


        ElseIf Me.lblBMStatusID.Text = "4" Then
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)
            tpEvidenceMakingAfter.Visible = True
            pnlEvidenceMaking_After.Enabled = True
            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            'Me.btnGLReturntoPM.Visible = True
            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "5" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False, True)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            'Enabled/Disabled Fields


            Me.btnPMTurnovertoPE.Visible = False
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True

            'For further testing how to lock request so that other can't access the request 8-20-2020

            'ElseIf Me.lblBMStatusID.Text = "8" Then
            '    Me.cbtnPMConfirmPEDone.Visible = True
            '    Me.ModalPanel_cbtnPMConfirmPEDone.Visible = True

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "10" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True
            Me.btnTEretSktPDGL.Visible = False

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "11" Then
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            'Me.btnGLReturntoPM.Visible = True
            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False
            Me.btnTEretSktPDGL.Visible = False

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False


        ElseIf Me.lblBMStatusID.Text = "12" Then

            If Me.inAccountNo = tbxCurrentPM.Text Then
                Me.btnPMRetAcc.Visible = True
                Me.tbxAccreditorPMReply.Enabled = True
                EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, False, True, True)
            Else
                Me.tbxAccreditorPMReply.Enabled = False
                Me.btnPMRetAcc.Visible = False
                EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            End If
            tpEvidenceMakingAfter.Visible = True
            pnlEvidenceMaking_After.Enabled = True
            'temporary remove the currentTE only capable in returning the BM request to the Accreditor rev 12/4/2020
            'Me.btnPMRetAcc.Visible = True

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False

            Me.ddlAccreditorI4MID.Enabled = False
            Me.tbxAccreditorRemarks.Enabled = False
            Me.tbxSectRemarks.Enabled = False
            Me.tbxDeptManager.Enabled = False


            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.ddlAcceditorBMCategory.Enabled = False
            'Me.ddlAccBMContentID.Enabled = True
            Me.ddlAccRequestItem.Enabled = False
            Me.ddlACCBMUnitID.Enabled = False
            Me.ddlBMUnitSpciID.Enabled = False
            Me.ddlBMACCPointID.Enabled = False
            Me.ddlBMACCWorkContentID.Enabled = False
            Me.ddlBMACCCauseID.Enabled = False
            Me.ddlBMACCCauseSpeciID.Enabled = False
            Me.ddlACCPrevMeasureID.Enabled = False
            Me.ddlAcredINSPN.Enabled = False

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

            'Additional disabling function for button rev 10/22/2020
            'Me.btnUpload.Enabled = False
            'Me.btnUpdateEMaking.Enabled = False
            'Me.oFile.Enabled = False
            'Me.tbxBMEvidence_Category.Enabled = False
            'Me.ddlECondition.Enabled = False
            'Me.ddlCN.Enabled = False
            'Me.tbxBMEvidence_Desc.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False


        ElseIf Me.lblBMStatusID.Text = "4" Or Me.lblBMStatusID.Text = "8" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False

            'Enabled/Disabled Fields

            ddlMCNo.Enabled = False
            ddlOPClassification.Enabled = False
            ddlMCStatus.Enabled = False
            tbxTesterType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxLOTNo.Enabled = False
            tbxDeviceName.Enabled = False
            tbxPKGName.Enabled = False
            tbxAcceptQRCode.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            tbxGLConfirmOPReq.Enabled = False
            rdbAQI.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = True
            rdbGLAndon2.Enabled = True

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If


            Me.btnGLConfirmPMDone.Visible = False

            'Disabled as per sir Arman GL must request those documents from PM
            'Me.btnGLReturntoPM.Visible = True
            'Me.btnPrintPDF.Visible = True
            'Me.btnPrintEMPDF.Visible = True
            'Me.btnPrintEMExcel.Visible = True

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            btnConfirmPERepairDone.Visible = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            'Enabled/Disabled Fields

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            'Me.btnPMTurnovertoPE.visible = False
            'Me.btnPMSaveData.Visible = True
            'Me.btnPMEndRepair.Visible = True

            'Me.isNotQuality2.Enabled = True

            btnConfirmPERepairDone.Visible = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "15" Then
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)


            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Me.btnPrintPDF.Visible = False
            Me.btnPrintExcel.Visible = False
            Me.btnPrintEMPDF.Visible = False
            Me.btnPrintEMExcel.Visible = False

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False
            Me.btnTEretSktPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False


        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            'Had to set WorkDetails for the OnHold BM for TE
            VisibleSystemTab(True, True, True, False, False, False, True, False, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False
            btnContinue.Visible = True

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "22" Then
            'Visble/Enabled/Disabled System Tab
            'Had to set WorkDetails for the OnHold BM for TE
            VisibleSystemTab(True, True, True, False, False, False, True, False, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False
            btnContinue.Visible = True

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        Else
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False
            Me.btnTEretSktPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        End If

    End Sub

    Private Function CheckBeforeEvidence() As Boolean
        Dim _ComUpload As Integer = 0
        Dim oConn As New SqlConnection(connStr)
        Dim oCmd1 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'PHENOMENON' AND Condition = 'BEFORE'", oConn)
        Dim oCmd2 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'MACHINE COUNTER AND VISUAL BIN' AND Condition = 'BEFORE'", oConn)
        Dim oCmd3 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'PROGRAM LOADED' AND Condition = 'BEFORE'", oConn)
        Dim oCmd4 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'TEST BOARD' AND Condition = 'BEFORE'", oConn)
        oConn.Open()
        _ComUpload += oCmd1.ExecuteScalar()
        _ComUpload += oCmd2.ExecuteScalar()
        _ComUpload += oCmd3.ExecuteScalar()
        _ComUpload += oCmd4.ExecuteScalar()
        oConn.Close()

        If (_ComUpload >= 4) Then
            lblEvidenc_AfterRef.Text = "1"
            Return True
        Else
            lblEvidenc_AfterRef.Text = "0"
            Return False
        End If
    End Function

    Private Sub enabledPanelsPMIncharge()
        TabContainer1.ActiveTabIndex = 13
        If Me.lblBMStatusID.Text = "0" Then
            Me.btnPMIConfirmedDone.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, True, False, False, False, False)

            'Temporary change this function due to adjustment made by the EndUser rev 5/4/2022
            'EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False, True)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            'Enabled/Disabled Fields


            Me.btnPMTurnovertoPE.Visible = False
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = False
            Me.btnOnHold.Visible = False

            'Temporary add this change function due to adjustment made by the EndUser rev 5/4/2022
            'If (Me.inAccountNo = "4017" And Me.inRole = "TEI") Or (Me.inAccountNo = "2739" And Me.inRole = "TEI") Or
            '   (Me.inAccountNo = "8184" And Me.inRole = "TEI") Or (Me.inAccountNo = "8318" And Me.inRole = "TEI") Then
            '    Me.txtWDSetupQty.Enabled = True
            '    Me.txtWDWIPQty.Enabled = True
            '    Me.txtWDBoxBoardQty.Enabled = True
            '    Me.GridView4.Enabled = False
            'Else
            Me.txtWDSetupQty.Enabled = False
            Me.txtWDWIPQty.Enabled = False
            Me.txtWDBoxBoardQty.Enabled = False
            Me.GridView4.Enabled = False

            ' End If

            'Temporary Disable this function due to adjustment made by the EndUser rev 5/4/2022
            'Me.btnPMTurnovertoPE.Visible = False
            'Me.btnPMSaveData.Visible = True
            'Me.btnPMEndRepair.Visible = True
            'Me.btnOnHold.Visible = True

        ElseIf Me.lblBMStatusID.Text = "11" Or Me.lblBMStatusID.Text = "32" Then

            If Me.lblBMStatusID.Text = "32" Then

                If Me.inRole = "TES" Then
                    EnabledSystemTabPanel(True, False, False, False, False, False, True, False, False, True, True, False)
                    Me.btnPMIConfirmedDone.Visible = False
                    Me.btnSMICheck.Visible = False
                    Me.btnSMIConfirm.Visible = True
                    Me.btnSMIReturnToTE.Visible = True
                    Me.btnDMIConfirm.Visible = False

                    Me.tbxAccreditorRemarks.Enabled = False
                    Me.tbxSectRemarks.Enabled = True
                    Me.tbxDeptManager.Enabled = False
                    tbxAccreditorPMReply.Enabled = False

                Else
                    EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)
                End If
            Else
                If Me.inRole = "TEI" Then
                    EnabledSystemTabPanel(True, False, False, False, False, False, True, False, False, True, True, False)
                    Me.btnSMICheck.Visible = True
                    Me.btnPMIConfirmedDone.Visible = True
                    Me.btnSMIConfirm.Visible = False
                    Me.btnSMIReturnToTE.Visible = False
                    Me.btnDMIConfirm.Visible = False

                    Me.tbxAccreditorRemarks.Enabled = True
                    Me.tbxSectRemarks.Enabled = False
                    Me.tbxDeptManager.Enabled = False
                    tbxAccreditorPMReply.Enabled = False
                Else
                    EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)
                End If

            End If

            Me.btnAccRetPM.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)

            tpEvidenceMakingAfter.Visible = True
            pnlEvidenceMaking_After.Enabled = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            Tb1.Enabled = False
            Tb2.Enabled = False

            rdbAQI.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = False

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True



        ElseIf Me.lblBMStatusID.Text = "12" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "13" Then
            Me.btnPMIConfirmedDone.Visible = True
            Me.btnSMICheck.Visible = True
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), False, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, True, True, False, False, True, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "14" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)


            If Me.userData_Position.Text = "TE" Or Me.userData_Position.Text = "TEI" Or Me.userData_Position.Text = "TES" Then
                EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)
            ElseIf Me.userData_Position.Text = "TED"
                EnabledSystemTabPanel(True, False, False, False, False, False, True, False, False, True, True, False)
                Me.tbxDeptManager.Enabled = True
                Me.btnDMIConfirm.Visible = True
            Else

                tbxAccreditorRemarks.Enabled = False
                Me.btnSaveComment.Visible = True
                EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, True, False)
                ddlAccreditorI4MID.Enabled = False
                tbxAccreditorPMReply.Enabled = False
                Me.ddlAcceditorBMCategory.Enabled = False
                Me.ddlAccRequestItem.Enabled = False
                Me.ddlACCBMUnitID.Enabled = False
                Me.ddlBMUnitSpciID.Enabled = False
                Me.ddlBMACCPointID.Enabled = False
                Me.ddlBMACCWorkContentID.Enabled = False
                Me.ddlBMACCCauseID.Enabled = False
                Me.ddlBMACCCauseSpeciID.Enabled = False
                Me.ddlACCPrevMeasureID.Enabled = False
                Me.ddlAcredINSPN.Enabled = False

                If Me.userData_Position.Text = "TED" Then
                    tbxSectRemarks.Enabled = False
                    tbxDeptManager.Enabled = True

                ElseIf Me.userData_Position.Text = "TES" Then

                    tbxSectRemarks.Enabled = True
                    tbxDeptManager.Enabled = False
                Else
                    EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)
                End If
            End If

            tpEvidenceMakingAfter.Visible = True
            pnlEvidenceMaking_After.Enabled = True

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True


        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            btnContinue.Visible = True

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        Else

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.btnPMIConfirmedDone.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        End If

        'Temporary Disable this function due to adjustment made by the EndUser rev 5/4/2022

        'Me.btnPrintPDF.Visible = True
        'Me.btnPrintExcel.Visible = True
        'Me.btnPrintEMPDF.Visible = True
        'Me.btnPrintEMExcel.Visible = True

        'Me.pnlDetailOfReq.Enabled = False
    End Sub

    Private Sub enabledPanelsPEIncharge()

        If Me.lblBMStatusID.Text = "0" Then
            Me.btnPMIConfirmedDone.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True


        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False, True)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Enabled/Disabled Fields


            Me.btnPMTurnovertoPE.Visible = False
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True


        ElseIf Me.lblBMStatusID.Text = "11" Then
            Me.btnPMIConfirmedDone.Visible = True
            Me.btnSMICheck.Visible = True
            Me.btnAccRetPM.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "12" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "13" Then
            Me.btnPMIConfirmedDone.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), False, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, True, False, False, False, True, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "14" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

        Else

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.btnPMIConfirmedDone.Visible = False

        End If

        Me.btnPrintPDF.Visible = True
        Me.btnPrintExcel.Visible = True
        Me.btnPrintEMPDF.Visible = True
        Me.btnPrintEMExcel.Visible = True
        Me.pnlQualityConfirmation.Enabled = False
    End Sub

    Private Sub enabledPanelsPE()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "6" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, True, False, True, False, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = True

        ElseIf Me.lblBMStatusID.Text = "7" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, True, False, True, False, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = True
            If Me.lblTurnover.Text = "EE" Or Me.lblTurnover.Text = "PE" Then
                Me.btnPESaveData.Visible = False
                Me.btnPEEndRepair.Visible = False
            End If

            Me.btnPETurnovertoCellcon.Visible = False
            Me.btnPETurnovertoNinshiki.Visible = False
            Me.btnChangeCurrentPE.Visible = False



        ElseIf Me.lblBMStatusID.Text = "9" Then
            Me.cbtnPEApprovePMTurnover.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = True

        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            btnContinue.Visible = True


        Else

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, True, False)

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            btnPrintEMExcel.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.pnlQualityConfirmation.Enabled = False

            Me.btnPMIConfirmedDone.Visible = True
            Me.btnSMICheck.Visible = True
            Me.btnAccRetPM.Visible = True
        End If

        Me.pnlQualityConfirmation.Enabled = False

    End Sub

    Private Sub enabledOtherPanels()
        'Me.TabPanel7.Visible = False 'to hide tab TIME DETAILS
    End Sub

End Class
