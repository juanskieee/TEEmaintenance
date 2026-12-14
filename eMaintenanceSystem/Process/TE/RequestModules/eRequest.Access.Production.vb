
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE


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
End Class
