
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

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
End Class
