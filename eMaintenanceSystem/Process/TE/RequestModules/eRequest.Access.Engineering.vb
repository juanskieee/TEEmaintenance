
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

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
