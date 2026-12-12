
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE
    Private Sub getFormData(recID As Integer)

        Dim SqlDataSource1 As New SqlDataSource()
        SqlDataSource1.ID = "SqlDataSource1"
        Me.Page.Controls.Add(SqlDataSource1)
        SqlDataSource1.ConnectionString = Me.connStr

        SqlDataSource1.SelectCommand = "SELECT * FROM ViewTEData_Test WHERE bmID=" & recID.ToString()

        Dim dv As DataView = DirectCast(SqlDataSource1.Select(DataSourceSelectArguments.Empty), DataView)
        For Each drv As DataRowView In dv
            'DETAILS OF REQUEST

            ddlOPClassification.SelectedValue = drv("PMCategoryID").ToString
            ddlMCNo.SelectedValue = drv("MCNo").ToString
            ddlMCStatus.SelectedValue = drv("MCStatus").ToString

            If ddlMCStatus.SelectedValue = "On-Stop" Then
                tbxQProd6.Visible = False

                ddlQJudgement14.Enabled = False
                ddlQJudgement14.BackColor = Color.LightGray
                ddlQJudgement14.SelectedIndex = 0


            Else
                tbxQProd6.Visible = True
                ddlQJudgement14.Enabled = True
                ddlQJudgement14.BackColor = Color.White
            End If

            lblPriority.Text = drv("Priority").ToString
            Dim sd As Date = drv("ShipmentDate").ToString
            tbxShipmentDate.Text = sd.ToString("yyyy-MM-dd")
            tbxTesterType.Text = drv("MCType").ToString
            DDLOPBMUnitID.SelectedValue = drv("OPBMUnitID").ToString
            ddBMCase.SelectedValue = drv("BMCaseID").ToString
            tbxLOTNo.Text = drv("LOTNo").ToString
            tbxPKGName.Text = drv("PkgName").ToString
            tbxDeviceName.Text = drv("DeviceName").ToString
            tbxDateOfOccurrence.Text = drv("OccurrenceDate").ToString
            tbxGLConfirmOPReq.Text = drv("GLConfirmOPReqDate").ToString
            rdbAQI.SelectedValue = drv("AQI").ToString
            rdbAndon.SelectedValue = drv("Andon").ToString
            rdbGLAndon.SelectedValue = drv("GLAndon").ToString
            rdbGLAndon2.SelectedValue = drv("GLAndon2").ToString
            lblBMStatusID.Text = drv("BMStatusID").ToString
            lblbmID.Text = drv("bmID").ToString
            ddlPMCategory.SelectedValue = drv("BMCategoryID").ToString
            lblTurnover.Text = drv("Turnover").ToString

            'add in formload the OSProgram and FTProgram 6-18-2020
            tbxOSTester.Text = drv("OSProgram").ToString
            tbxFTProgram.Text = drv("FTProgram").ToString

            'add this data for EDS-CSP Filtering request process rev 11/05/2021
            Me.txtReqProc.Text = drv("Process").ToString

            tbxCellLine.Text = drv("CellLine").ToString
            tbxTesterNo.Text = drv("TesterNo").ToString
            tbxTestNoNG.Text = drv("TestNoNG").ToString
            tbxLotNG.Text = drv("LotNG").ToString
            tbxKeepSample.Text = drv("KeepSample").ToString
            ddlOPRemarks.SelectedValue = drv("OPRemarks").ToString
            ddlDesignation.SelectedValue = drv("Designation").ToString
            ddlSetup.SelectedValue = drv("Setup").ToString
            tbxOPOthers.Text = drv("OPOthers").ToString
            ddlOPPosition.SelectedValue = drv("OPPosition").ToString
            ddlTestFlow.SelectedValue = drv("TestFlow").ToString

            setDUT(drv("DUT").ToString)
            setBoxNo(drv("BoxNo").ToString)
            setBinCat(drv("BinCat").ToString)
            'Temporary remove due to adjustment made in the BinCat 6/21/2021
            'tbxBinCat.Text = drv("BinCat").ToString

            tbxSubDUT.Text = drv("SubDUT").ToString
            tbxFreq.Text = drv("Freq").ToString
            tbxPDSign2.Text = drv("GLRepairConfirmationBy").ToString

            'Details on the one who are GL Approved request 8-19-2020
            tbxPDSign1.Text = drv("PDSign1").ToString

            'Details on CWC were the one assign in accepting the request 7-28-2020
            tbxTESign.Text = drv("RepairedByStart").ToString


            'Checking of the SOCKETPD ON Hold request 6-29-2021
            lblSocketPDOnHold_Date.Text = drv("SKCTPDOnHoldDate").ToString()
            lblSocketPDOnHold_Release.Text = drv("SKCTPDReleaseDate").ToString()

            'This will handle old record that don't have SocketPDtime value but they need to open the BM history request so 
            'this could trigger and let the value save to it's record. 7-5-2021
            lblTotalSocketPDtime.Text = drv("TotalSKCTPDtime").ToString()
            If lblBMStatusID.Text = "14" And lblTotalSocketPDtime.Text = "" Then
                SetSocketPDvalue()
            End If
            '==============================================================================================================

            SetItemTotalQTYData(drv("ItemTotalQTYData").ToString())
            SetExternalAccessoriesData(drv("ExternalAccessoriesData").ToString())

            'DETAILS OF PM
            Me.tbxWhy1.Text = drv("Why1").ToString
            Me.tbxWhy2.Text = drv("Why2").ToString
            Me.tbxWhy3.Text = drv("Why3").ToString

            If String.IsNullOrWhiteSpace(drv("Why5").ToString) Then
                Me.tbxWhy5.Text = ""
            Else
                Me.tbxWhy5.Text = drv("Why5").ToString
            End If


            Me.ddlWhy4.SelectedValue = drv("Why4").ToString
            txt4M_PM.Text = Me.getBMWhyInfo(ddlWhy4.SelectedValue, "BM4M")
            tbxSummaryBMWhy.Text = ddlWhy4.SelectedItem.Text

            ddlMittomonaiClaim.SelectedValue = drv("MittomonaiClaim").ToString
            Me.tbxTEReceived.Text = drv("PMConfirmGLOPReqDate").ToString
            Me.tbxDropICCheck.Text = drv("DropICCheck").ToString
            Me.tbxDropICTreatedBy.Text = drv("DropICTreatedBy").ToString
            Me.tbxReqTestNoNG.Text = drv("ReqTestNoNG").ToString
            Me.tbxLotSampleNG1.Text = drv("LotSampleNG").ToString
            Me.tbxLotSampleUntested1.Text = drv("LotSampleUntested").ToString
            Me.tbxLotSampleUntested1.Text = drv("LotSampleTTL").ToString

            Me.tbxStoAdX.Text = drv("StopAddressX").ToString
            Me.tbxStoAdY.Text = drv("StopAddressY").ToString
            Me.tbxTEX.Text = drv("TEX").ToString
            Me.tbxTEY.Text = drv("TEY").ToString
            Me.tbxPDGLX.Text = drv("PDGLX").ToString
            Me.tbxPDGLY.Text = drv("PDGLY").ToString

            tbxWafer.Text = drv("DORWaferNo").ToString

            Me.tbxWaferMapA.Text = drv("WaferMapAnswer").ToString
            Me.tbxWaferMapNOD.Text = drv("WaferMapNOD").ToString

            If tbxLotSampleUntested1.Text <> "" Then
                txtCT12.Text = "1"
            Else
                txtCT12.Text = ""
            End If

            'Temporary Disable this due to changes made to the Details of Request 4/18/2022
            'Me.tbxLotSampleConfirmation1.Text = drv("TESign").ToString
            'Me.tbxLotSampleConfirmation2.Text = drv("TESign").ToString
            'Me.tbxLotSampleConfirmation3.Text = drv("TESign").ToString
            'Me.tbxLotSampleConfirmation4.Text = drv("TESign").ToString
            'Me.tbxLotSampleConfirmation5.Text = drv("TESign").ToString

            SetUntestedSample(drv("UntestedSample").ToString())

            Me.tbxPMUnknown.Text = drv("PMUnknown").ToString
            SetCheckItemData(drv("CheckItemData").ToString())
            SetAdjustedRecordData(drv("AdjustedRecordData").ToString())
            Set4MData(drv("FourMData").ToString())

            Me.ddl4m.SelectedValue = drv("FourM").ToString

            If drv("FourM").ToString = "1" Then

                'ddCauseOptions.Items.Insert(0, "OP")
                'ddCauseOptions.Items.Insert(1, "TE")
                'ddCauseOptions.Items.Insert(2, "OTHER")
                ddCauseOptions.Items.Add("OP")
                ddCauseOptions.Items.Add("TE")
                ddCauseOptions.Items.Add("OTHER")


            ElseIf drv("FourM").ToString = "2" Then
                'ddCauseOptions.Items.Insert(0, "TESTER")
                'ddCauseOptions.Items.Insert(1, "BOX")
                'ddCauseOptions.Items.Insert(2, "OTHER")

                ddCauseOptions.Items.Add("TESTER")
                ddCauseOptions.Items.Add("BOX")
                ddCauseOptions.Items.Add("OTHER")


            ElseIf drv("FourM").ToString = "3" Then
                ddCauseOptions.Items.Add("FORCE")
                ddCauseOptions.Items.Add("NATURAL")
                ddCauseOptions.Items.Add("ELECTRICAL")

                'ddCauseOptions.Items.Insert(0, "FORCE")
                'ddCauseOptions.Items.Insert(1, "NATURAL")
                'ddCauseOptions.Items.Insert(2, "ELECTRICAL")

            ElseIf drv("FourM").ToString = "4" Then

                'ddCauseOptions.Items.Insert(0, "STANDARD")
                'ddCauseOptions.Items.Insert(1, "PREVENTION")
                'ddCauseOptions.Items.Insert(2, "OTHER")


                ddCauseOptions.Items.Add("STANDARD")
                ddCauseOptions.Items.Add("PREVENTION")
                ddCauseOptions.Items.Add("OTHER")

            End If

            ddCauseOptions.SelectedValue = tbx4MCause1.Text
            ddPrevOptions.SelectedValue = tbx4MPrev1.Text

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

            'Work Details
            tbxE4.Text = drv("TESign").ToString
            setDataHandlerCounter(drv("DataHandlerCounter").ToString)

            Me.tbxWD1.Text = drv("WD1").ToString
            Me.tbxWD2.Text = drv("WD2").ToString
            Me.tbxWD3.Text = drv("WD3").ToString
            Me.tbxWD4.Text = drv("WD4").ToString
            Me.tbxWD5.Text = drv("WD5").ToString
            Me.tbxWD6.Text = drv("WD6").ToString
            Me.tbxWD7.Text = drv("WD7").ToString
            Me.tbxWD8.Text = drv("WD8").ToString
            Me.tbxWD9.Text = drv("WD9").ToString
            Me.tbxWD10.Text = drv("WD10").ToString

            'Additional Field on Work Details Time Start 7/1/2021
            'Additional Changes in Work Details that can input manual Date and Time 8/10/2021
            Datetimeload(Me.tbxWDate1, Me.tbxTime1, drv("WDate1").ToString)
            Datetimeload(Me.tbxWDate2, Me.tbxTime2, drv("WDate2").ToString)
            Datetimeload(Me.tbxWDate3, Me.tbxTime3, drv("WDate3").ToString)
            Datetimeload(Me.tbxWDate4, Me.tbxTime4, drv("WDate4").ToString)
            Datetimeload(Me.tbxWDate5, Me.tbxTime5, drv("WDate5").ToString)
            Datetimeload(Me.tbxWDate6, Me.tbxTime6, drv("WDate6").ToString)
            Datetimeload(Me.tbxWDate7, Me.tbxTime7, drv("WDate7").ToString)
            Datetimeload(Me.tbxWDate8, Me.tbxTime8, drv("WDate8").ToString)
            Datetimeload(Me.tbxWDate9, Me.tbxTime9, drv("WDate9").ToString)
            Datetimeload(Me.tbxWDate10, Me.tbxTime10, drv("WDate10").ToString)

            'Additional Field on Work Details ENd Time 7/1/2021
            'Additional Changes in Work Details that can input manual Date and Time 8/10/2021

            Datetimeload(Me.tbxDate1End, Me.tbxTime1End, drv("WDDate1End").ToString)
            Datetimeload(Me.tbxDate2End, Me.tbxTime2End, drv("WDDate2End").ToString)
            Datetimeload(Me.tbxDate3End, Me.tbxTime3End, drv("WDDate3End").ToString)
            Datetimeload(Me.tbxDate4End, Me.tbxTime4End, drv("WDDate4End").ToString)
            Datetimeload(Me.tbxDate5End, Me.tbxTime5End, drv("WDDate5End").ToString)
            Datetimeload(Me.tbxDate6End, Me.tbxTime6End, drv("WDDate6End").ToString)
            Datetimeload(Me.tbxDate7End, Me.tbxTime7End, drv("WDDate7End").ToString)
            Datetimeload(Me.tbxDate8End, Me.tbxTime8End, drv("WDDate8End").ToString)
            Datetimeload(Me.tbxDate9End, Me.tbxTime9End, drv("WDDate9End").ToString)
            Datetimeload(Me.tbxDate10End, Me.tbxTime10End, drv("WDDate10End").ToString)

            DateTimeEnable()
            UpdateRFVStatus()

            'For checking the Work Details ENd Time 6/30/2021
            'Me.tbx1DateEnd.Text = IIf(tbxWD1.Text <> "" And tbxDate1End.Text = "", "", "1")
            'Me.tbx2DateEnd.Text = IIf(tbxWD2.Text <> "" And tbxDate2End.Text = "", "", "1")
            'Me.tbx3DateEnd.Text = IIf(tbxWD3.Text <> "" And tbxDate3End.Text = "", "", "1")
            'Me.tbx4DateEnd.Text = IIf(tbxWD4.Text <> "" And tbxDate4End.Text = "", "", "1")
            'Me.tbx5DateEnd.Text = IIf(tbxWD5.Text <> "" And tbxDate5End.Text = "", "", "1")
            'Me.tbx6DateEnd.Text = IIf(tbxWD6.Text <> "" And tbxDate6End.Text = "", "", "1")
            'Me.tbx7DateEnd.Text = IIf(tbxWD7.Text <> "" And tbxDate7End.Text = "", "", "1")
            'Me.tbx8DateEnd.Text = IIf(tbxWD8.Text <> "" And tbxDate8End.Text = "", "", "1")
            'Me.tbx9DateEnd.Text = IIf(tbxWD9.Text <> "" And tbxDate9End.Text = "", "", "1")
            'Me.tbx10DateEnd.Text = IIf(tbxWD10.Text <> "" And tbxDate10End.Text = "", "", "1")


            'After checking the require then had to check the enabled button 7/1/2021
            'WorkDetailsButtonEnable()

            Me.tbxWAcc1.Text = drv("WAcc1").ToString
            Me.tbxWAcc2.Text = drv("WAcc2").ToString
            Me.tbxWAcc3.Text = drv("WAcc3").ToString
            Me.tbxWAcc4.Text = drv("WAcc4").ToString
            Me.tbxWAcc5.Text = drv("WAcc5").ToString
            Me.tbxWAcc6.Text = drv("WAcc6").ToString
            Me.tbxWAcc7.Text = drv("WAcc7").ToString
            Me.tbxWAcc8.Text = drv("WAcc8").ToString
            Me.tbxWAcc9.Text = drv("WAcc9").ToString
            Me.tbxWAcc10.Text = drv("WAcc10").ToString

            'EDS-CSP Update data rev 11/05/2021

            Me.ddlFPCheck.Text = drv("FPCheck").ToString
            Me.txtProbeRngBefore.Text = drv("ProbeRingBefore").ToString
            Me.txtProbeRngAfter.Text = drv("ProbeRingAfter").ToString
            Me.txtIronPlateBefore.Text = drv("IronPlateBefore").ToString
            Me.txtIronPlateAfter.Text = drv("IronPlateAfter").ToString
            Me.txtEDSDutNg.Text = drv("EDSTotalDutNG").ToString
            Me.txtEDSDutCount.Text = drv("EDSTotalDutCOUNT").ToString
            Me.txtStopAddX.Text = drv("StopAddAxisX").ToString
            Me.txtStopAddY.Text = drv("StopAddAxisY").ToString
            Me.txtStartAddX.Text = drv("StartAddAxisX").ToString
            Me.txtStartAddY.Text = drv("StartAddAxisY").ToString
            Me.txtOverDriveBefore.Text = drv("OverDriveBefore").ToString
            Me.txtOverDriveAFter.Text = drv("OverDriveAFter").ToString
            Me.tbxEDSCSP1quality.SelectedValue = drv("EDSCSP1quality").ToString
            Me.tbxEDSCS1Pprod.SelectedValue = drv("EDSCS1Pprod").ToString

            'Additional Data for the Work Details rev 11/09/2021

            If drv("WDSetupQty").ToString = "" Then
                Me.txtWDSetupQty.Text = "1"
            Else
                Me.txtWDSetupQty.Text = drv("WDSetupQty").ToString
            End If

            If drv("WDWIPQty").ToString = "" Then
                Me.txtWDWIPQty.Text = "1"
            Else
                Me.txtWDWIPQty.Text = drv("WDWIPQty").ToString
            End If

            If drv("WDBoxBoardQty").ToString = "" Then
                Me.txtWDBoxBoardQty.Text = "1"
            Else
                Me.txtWDBoxBoardQty.Text = drv("WDBoxBoardQty").ToString
            End If


            Me.txtSetupQTY.Text = Me.txtWDSetupQty.Text
            Me.txtWIPQTY.Text = Me.txtWDWIPQty.Text
            Me.txtBOXBOARDQTY.Text = Me.txtWDBoxBoardQty.Text

            'Change Parts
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

            'Quality Confirmation
            SetQualityCheckData(drv("QualityCheckData").ToString())
            SetQualityCheckData_QC(drv("QcJudgement").ToString())
            Me.tbxLotSlipvsOIS.Text = drv("LotSlipvsOIS").ToString
            Me.tbxLoadOIS.Text = drv("LoadOIS").ToString
            Me.tbxLoadTestFlow.Text = drv("LoadTestFlow").ToString
            Me.tbxFTADisk.Text = drv("FTADisk").ToString
            Me.tbxExternalAccessories.Text = drv("ExternalAccessories").ToString
            Me.tbxExternalAccessories_B.Text = drv("ExternalAccessories_B").ToString
            Me.tbxLastTestNoCheck.Text = drv("LastTestNoCheck").ToString
            Me.tbxDropICCheckAfterWork.Text = drv("DropICCheckAfterWork").ToString
            Me.tbxDropICCheckBy.Text = drv("DropICCheckBy").ToString
            Me.tbxBoxChangedfrom.Text = drv("BoxChangedfrom").ToString
            Me.tbxBoxChangedTo.Text = drv("BoxChangedTo").ToString
            Me.tbxTesterChangeFrom.Text = drv("TesterChangeFrom").ToString
            Me.tbxTesterChangeTo.Text = drv("TesterChangeTo").ToString
            Me.ddlQItemsNoIC.Text = drv("QItemsNoIC").ToString
            Me.ddlQItemsYN1.SelectedValue = drv("QItemsYN1").ToString
            Me.ddlQItemsYN2.SelectedValue = drv("QItemsYN2").ToString
            Me.ddlQItemsYN3.SelectedValue = drv("QItemsYN3").ToString
            Me.ddlQItemsYN4.SelectedValue = drv("QItemsYN4").ToString
            Me.ddlQItemsYN5.SelectedValue = drv("QItemsYN5").ToString
            Me.ddProbe.SelectedValue = drv("Probe").ToString
            Me.txtProbeCheckBy.Text = drv("ProbeGL").ToString
            Me.tbxQAction.Text = drv("QAction").ToString()

            'The last 2 additional value in the Quality Combo Box rev 10/15/2020
            Me.ddTEJudgment.SelectedValue = drv("d_TEJudgment").ToString
            If Me.ddTEJudgment.SelectedValue <> "0" Then
                tbxTEJudgment.Text = drv("CurrentTE").ToString
            End If


            Me.ddGLJudgment.SelectedValue = drv("d_GLJudgment").ToString
            If Me.ddGLJudgment.SelectedValue <> "0" Then
                tbxGLJudgment.Text = drv("GLConfirmOPReqBy").ToString
            End If

            'Change value from PMConfirmGLOPReqBy to CurrentTE  rev 10/19/2020
            Me.tbxCurrentPM.Text = drv("CurrentTE").ToString
            TEAccept = drv("CurrentTE").ToString 'Additional Current te option for the EnableTEpanels 1/18/2022


            If drv("BMCategoryID").ToString() <> "0" Then
                Me.ddlPMCategory.SelectedValue = drv("BMCategoryID").ToString()
            End If

            Me.tbxBMCase.Text = drv("BMCase").ToString
            Me.rdbPMAndon.SelectedValue = drv("PMAndon").ToString

            Me.ddlBMContentID.SelectedValue = drv("BMContentID").ToString
            'If drv("BMUnitID").ToString = "0" Then
            'Me.ddlBMUnitID.SelectedValue = drv("OPBMUnitID").ToString
            'Else
            Me.ddlBMUnitID.SelectedValue = drv("BMUnitID").ToString
            If drv("BMUnitID").ToString() <> "0" Then
                getBMCPoint_SummaryTab(drv("BMUnitID").ToString)
            End If

            'End If
            Me.ddlBMPointID.SelectedValue = drv("BMPointID").ToString
            Me.ddlBMWorkContentID.SelectedValue = drv("BMWorkContentID").ToString
            Me.ddlBMCauseID.SelectedValue = drv("BMCauseID").ToString
            Me.ddlPrevMeasureID.SelectedValue = drv("PrevMeasureID").ToString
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
            ddl4m.SelectedValue = drv("FourM").ToString
            ddlAccreditorI4MID.SelectedValue = drv("FourM").ToString

            If drv("EndBMBy").ToString = "" Then
                lblAccreditor.Text = drv("AccreditorReturnToPMBy").ToString
            Else
                lblAccreditor.Text = drv("EndBMBy").ToString
            End If

            'lblAccreditor.Text = drv("EndBMBy").ToString
            'tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlWhy4.SelectedValue, "BM4M")

            If drv("AccreditorRemarks").ToString <> "" Then
                tbxAccreditorRemarks.Text = drv("AccreditorRemarks").ToString



            Else
                tbxAccreditorRemarks.Text = drv("AccreditorRemarks_Max").ToString
            End If


            tbxAccBy.Text = drv("AccreCommentBy").ToString
            tbxAccDate.Text = drv("AccreCommentDate").ToString

            tbxAccreditorPMReply.Text = drv("AccreditorPMReply").ToString
            tbxTEBy.Text = drv("PMReturnToAccreditorBy").ToString
            tbxTEDate.Text = drv("PMReturnToAccreditorDate").ToString

            tbxSectRemarks.Text = drv("SectionRemarks").ToString
            tbxDeptManager.Text = drv("DeptManRemarks").ToString


            If tbxSectRemarks.Text <> "" Then
                tbxSectBy.Text = drv("SectCommentBy").ToString
                tbxSectDate.Text = drv("SectCommentDate").ToString
            End If

            If tbxDeptManager.Text <> "" Then
                tbxDeptBy.Text = drv("DeptCommentBy").ToString
                tbxDeptDate.Text = drv("DeptCommentDate").ToString
            End If







            'If drv("BMStatusID").ToString = "1" Then
            If drv("TEtoGLReturnBy").ToString <> "" Then
                lblReturntoPDRemarks.Text = drv("TEtoGLRemarks").ToString
                lblReturntoPDRemarks.Visible = True

                lblTEtoGLReturnBy.Text = drv("TEtoGLReturnBy").ToString
                lblTEtoGLReturnBy.Visible = True

                lblTEtoGLDate.Text = drv("TEtoGLReturnDate").ToString
                lblTEtoGLDate.Visible = True
            Else
                lblReturntoPDRemarks.Visible = False
                lblTEtoGLReturnBy.Visible = False
                lblTEtoGLDate.Visible = False
            End If
            ' End If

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
            LoadEvidenceMaking_After(drv("bmID").ToString)
            Me.LoadEvidenceData(drv("bmID").ToString)
            LoadEvidenceTeleko(drv("bmID").ToString)
            'If isOCAPExist(drv("BMCaseID").ToString) = True Then
            '    'OCAP
            '    LoadOCAP(drv("BMCaseID").ToString)
            '    Me.tpOcap.Visible = True

            '    SetOCAPData(drv("OCAPData").ToString)

            'Else
            '    Me.tpOcap.Visible = False
            'End If
            If drv("OCAPData").ToString() <> "" Or drv("OCAPData").ToString() <> Nothing Then
                SetOCAPData(drv("OCAPData").ToString, drv("BMStatusID").ToString())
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
                'Me.ddlAccBMContentID.SelectedValue = drv("AcredBMContentID").ToString
                'Me.tbxAccBMContentID.Text = Me.ddlBMContentID.SelectedItem.Text
                Me.ddlAccRequestItem.SelectedValue = drv("AcredBMCaseID").ToString
                Me.tbxAccRequestItem.Text = Me.ddBMCase.SelectedItem.Text
                Me.ddlACCBMUnitID.SelectedValue = drv("AcredBMMCUnitID").ToString
                If drv("AcredBMMCUnitID").ToString <> "0" Then
                    getBMCPoint_Accreditors("", drv("AcredBMMCUnitID").ToString)
                End If

                Me.tbxACCBMUnitID.Text = Me.ddlBMUnitID.SelectedItem.Text
                Me.ddlBMUnitSpciID.SelectedValue = drv("AcredBMMCUnitSpeciID").ToString
                Me.tbxBMUnitSpciID.Text = "N/A"
                Me.ddlBMACCPointID.SelectedValue = drv("AcredBMPointID").ToString
                Me.tbxBMACCPointID.Text = Me.ddlBMPointID.SelectedItem.Text
                Me.ddlBMACCWorkContentID.SelectedValue = drv("AcredBMWorkContentID").ToString
                Me.tbxBMACCWorkContentID.Text = Me.ddlBMWorkContentID.SelectedItem.Text
                Me.ddlBMACCCauseID.SelectedValue = drv("AcredBMCauseID").ToString
                Me.tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlBMACCCauseID.SelectedValue, "BM4M")
                Me.tbxBMACCCauseID.Text = ddlBMACCCauseID.SelectedItem.Text 'Me.tbxSummaryBMWhy.Text
                Me.ddlBMACCCauseSpeciID.SelectedValue = drv("AcredBMCauseSpeciID").ToString
                Me.tbxBMACCCauseSpeciID.Text = "N/A"
                Me.ddlACCPrevMeasureID.SelectedValue = drv("AcredPREVMeasureID").ToString
                Me.tbxACCPrevMeasureID.Text = Me.ddlPrevMeasureID.SelectedItem.Text
                Me.ddlAcredINSPN.SelectedValue = drv("AcredINSPN").ToString
                Me.ddlBMINSPN.SelectedValue = drv("BMINSPN").ToString
                'Me.tbxACCbmID.Text = "N/A"
                'Me.tbxAcredINSPN.Text = drv("BMINSPN").ToString
            Else
                'Me.ddlAccBMContentID.SelectedValue = drv("BMContentID").ToString
                Me.ddlACCBMUnitID.SelectedValue = drv("BMUnitID").ToString
                If drv("BMUnitID").ToString <> "0" Then
                    getBMCPoint_Accreditors("", drv("BMUnitID").ToString)
                End If

                Me.ddlBMACCPointID.SelectedValue = drv("BMPointID").ToString
                Me.ddlBMACCCauseID.SelectedValue = drv("Why4").ToString
                Me.tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlBMACCCauseID.SelectedValue, "BM4M")
                Me.tbxBMACCCauseID.Text = Me.tbxSummaryBMWhy.Text
                Me.ddlACCPrevMeasureID.SelectedValue = drv("PrevMeasureID").ToString
                Me.ddlAcceditorBMCategory.SelectedValue = drv("PMCategoryID")
                Me.ddlBMACCWorkContentID.SelectedValue = drv("BMWorkContentID").ToString
                Me.ddlAccRequestItem.SelectedValue = drv("BMCaseID").ToString
                Me.ddlAcredINSPN.SelectedValue = drv("AcredINSPN").ToString
                Me.ddlBMINSPN.SelectedValue = drv("BMINSPN").ToString

                Me.tbxAccreditorBMCategory.Text = Me.ddlPMCategory.SelectedItem.Text
                'Me.tbxAccBMContentID.Text = Me.ddlBMContentID.SelectedItem.Text
                Me.tbxAccRequestItem.Text = Me.ddBMCase.SelectedItem.Text
                Me.tbxBMACCCauseID.Text = ddlBMCauseID.SelectedItem.Text
                Me.ddlBMACCCauseID.SelectedValue = ddlBMCauseID.SelectedValue
                Me.tbxACCBMUnitID.Text = Me.ddlBMUnitID.SelectedItem.Text
                Me.tbxBMUnitSpciID.Text = "N/A"
                Me.tbxBMACCPointID.Text = Me.ddlBMPointID.SelectedValue
                Me.tbxBMACCWorkContentID.Text = Me.ddlBMWorkContentID.SelectedItem.Text
                Me.tbxBMACCCauseSpeciID.Text = "N/A"
                Me.tbxACCPrevMeasureID.Text = Me.ddlPrevMeasureID.SelectedItem.Text
                'Me.tbxACCbmID.Text = "N/A"
                'Me.tbxAcredINSPN.Text = drv("BMINSPN").ToString
            End If

            If tbxBoxChangedfrom.Text <> "" And tbxBoxChangedTo.Text <> "" Then
                txtQ13.Text = "1"
            Else
                txtQ13.Text = ""
            End If

            If tbxTesterChangeFrom.Text <> "" And tbxTesterChangeTo.Text <> "" Then
                txtQ14.Text = "1"
            Else
                txtQ14.Text = ""
            End If



            If tbxQProd1.Visible = True Then
                If tbxQProd1.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd2.Visible = True Then
                If tbxQProd2.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd3.Visible = True Then
                If tbxQProd3.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd4.Visible = True Then
                If tbxQProd4.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd5.Visible = True Then
                If tbxQProd5.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd7.Visible = True Then
                If tbxQProd7.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd8.Visible = True Then
                If tbxQProd8.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd9.Visible = True Then
                If tbxQProd9.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd10.Visible = True Then
                If tbxQProd10.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd11.Visible = True Then
                If tbxQProd11.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd12.Visible = True Then
                If tbxQProd12.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd13.Visible = True Then
                If tbxQProd13.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If ddGLJudgment.Visible = True Then
                If ddGLJudgment.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If ddlQc1.Visible = True Then
                If ddlQc1.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If ddlQJudgement1.SelectedValue <> "0" And ddlQJudgement2.SelectedValue <> "0" And ddlQJudgement3.SelectedValue <> "0" And ddlQJudgement4.SelectedValue <> "0" And ddlCPUtest.SelectedValue <> "0" And ddlQJudgement5.SelectedValue <> "0" And ddlQJudgement14.SelectedValue <> "0" And ddlQJudgement6.SelectedValue <> "0" And tbxEDSCSP1quality.SelectedValue <> "0" And ddlQJudgement7.SelectedValue <> "0" And ddlQJudgement8.SelectedValue <> "0" And ddlQJudgement9.SelectedValue <> "0" And ddlQJudgement10.SelectedValue <> "0" And ddlQJudgement11.SelectedValue <> "0" And ddlQJudgement12.SelectedValue <> "0" And ddTEJudgment.SelectedValue <> "0" And ddlQc2.SelectedValue <> "0" Then
                txtJudge.Text = "1"
            Else
                txtJudge.Text = "0"
            End If

            If Me.chkbin6.Checked <> False Or Me.chkbin7.Checked <> False Or Me.chkbin8.Checked <> False Or Me.chkbin9.Checked <> False Or
                   Me.chkbin10.Checked <> False Or Me.chkbin11.Checked <> False Or Me.chkbin12.Checked <> False Or Me.chkbin13.Checked <> False Or
                   Me.chkbin14.Checked <> False Or Me.chkbin15.Checked <> False Or Me.chkbin16.Checked <> False Or Me.chkbin17.Checked <> False Or
                   Me.chkbin18.Checked <> False Or Me.chkbin19.Checked <> False Or Me.chkbin29.Checked <> False Or Me.chkbin30.Checked <> False Or
                   Me.chkbin31.Checked <> False Or Me.chkbin32.Checked <> False Or tbxBinCat.Text <> "" Then

                Me.tbxreqBinCat.Text = "1"
            Else

                Me.tbxreqBinCat.Text = "0"

            End If


            'modify this code for checkbox 6/17/2021 
            'If tbxDUT1.text <> "" False Or tbxDUT2.Text <> "" Or tbxDUT3.Text <> "" Or tbxDUT4.Text <> "" Or tbxDUT5.Text <> "" Or tbxDUT6.Text <> "" Or tbxDUT7.Text <> "" Or tbxDUT8.Text <> "" Then

            If Me.txtReqProc.Text <> "EDS" Then
                If chkboxDUT1.Checked <> False Or chkboxDUT2.Checked <> False Or chkboxDUT3.Checked <> False Or chkboxDUT4.Checked <> False Or chkboxDUT5.Checked <> False Or chkboxDUT6.Checked <> False Or chkboxDUT7.Checked <> False Or chkboxDUT8.Checked <> False Or chkboxDUT9.Checked <> False Then
                    txtCT13.Text = "1"
                Else
                    txtCT13.Text = ""
                End If
            End If



            'Had to temporary remove the restriction and change to textbox restriction 6/18/2021
            'If tbxBoxNo1.Text <> "" Or tbxBoxNo2.Text <> "" Or tbxBoxNo3.Text <> "" Or tbxBoxNo4.Text <> "" Or tbxBoxNo5.Text <> "" Or tbxBoxNo6.Text <> "" Or tbxBoxNo7.Text <> "" Or tbxBoxNo8.Text <> "" Then
            '    txtCT14.Text = "1"
            'Else
            '    txtCT14.Text = ""
            'End If

            If tbxBoxChangedfrom.Text <> "" Or tbxBoxChangedTo.Text <> "" Then
                txtQ13.Text = "1"
            Else
                txtQ13.Text = ""
            End If

            If tbxTesterChangeFrom.Text <> "" Or tbxTesterChangeTo.Text <> "" Then
                txtQ14.Text = "1"
            Else
                txtQ14.Text = ""
            End If

            getEMInfo(lblbmID.Text)

            tbxIsHandlingBM.Text = getEMPOngoingBM()

            lblLastBMContinue.Text = drv("LastBMContinue").ToString
            lblLastBMStop.Text = drv("LastBMStop").ToString
            lblbmIDONHOLD.Text = getEMPOngoingBMID()
            lblTotalStopTime.Text = drv("TotalStopTime").ToString

            If drv("GLComment").ToString <> "" Then
                lblGLComm.Visible = True
                txtGLRemarks.Text = drv("GLComment").ToString
                txtGLRemarks.Visible = True
            Else
                lblGLComm.Visible = False
                txtGLRemarks.Visible = False
            End If

            tbxRequestTo.Text = drv("RequestTo").ToString
            tbxGLConf.Text = drv("GLConfi").ToString
            tbxRemarksGL.Text = drv("Remarks").ToString
            tbxChangePoint.Text = drv("ChangingPoint").ToString


            GetExcelFiles()

            Exit For
        Next

        'Destroy session
        'Session.RemoveAll()

    End Sub

    Private Function GetDate(WDDate As String) As String
        Dim LoC As Integer = 1

        Dim retDate As String
        Dim scount As Int32 = WDDate.Count

        For i = 0 To scount

            Dim ActualString As String = WDDate.Substring(i, LoC)
            If ActualString = " " Then
                retDate = WDDate.Substring(0, i)
                GoTo p
            End If
        Next
p:
        Return retDate
    End Function

    Private Function GetTime(WDTime As String) As String

        Dim LoC As Integer = 1

        Dim retTime As String
        Dim scount As Int32 = WDTime.Count

        For i = 0 To scount

            Dim ActualString As String = WDTime.Substring(i, LoC)
            If ActualString = " " Then
                Dim last = scount - i
                retTime = WDTime.Substring(i, last)
                GoTo p
            End If
        Next
p:
        Return retTime
    End Function


    Private Sub SetUntestedSample(Data As String)
        Dim arrData() As String = Data.Split("|")
        If (arrData.Length = 5) Then
            Dim arrWDataVal1() As String = arrData(0).Split(",")

            Me.tbxLotSampleNG1.Text = arrWDataVal1(0)
            Me.tbxLotSampleUntested1.Text = arrWDataVal1(1)
            Me.tbxLotSampleTTL1.Text = arrWDataVal1(2)

            Try
                Me.tbxLotSampleConfirmation1.Text = arrWDataVal1(3)
                Me.tbxNGU1.Text = arrWDataVal1(4)
            Catch ex As Exception

            End Try




            If tbxLotSampleTTL1.Text = "" Then
                tbxLotSampleNG1.Enabled = True
                tbxLotSampleUntested1.Enabled = True
            Else
                tbxLotSampleNG1.Enabled = False
                tbxLotSampleUntested1.Enabled = False
            End If

            Dim arrWDataVal2() As String = arrData(1).Split(",")
            Me.tbxLotSampleNG2.Text = arrWDataVal2(0)
            Me.tbxLotSampleUntested2.Text = arrWDataVal2(1)
            Me.tbxLotSampleTTL2.Text = arrWDataVal2(2)

            Try
                Me.tbxLotSampleConfirmation2.Text = arrWDataVal2(3)
                Me.tbxNGU2.Text = arrWDataVal2(4)
            Catch ex As Exception

            End Try


            If tbxLotSampleTTL2.Text = "" Then
                tbxLotSampleNG2.Enabled = True
                tbxLotSampleUntested2.Enabled = True
            Else
                tbxLotSampleNG2.Enabled = False
                tbxLotSampleUntested2.Enabled = False
            End If

            Dim arrWDataVal3() As String = arrData(2).Split(",")
            Me.tbxLotSampleNG3.Text = arrWDataVal3(0)
            Me.tbxLotSampleUntested3.Text = arrWDataVal3(1)
            Me.tbxLotSampleTTL3.Text = arrWDataVal3(2)

            Try
                Me.tbxLotSampleConfirmation3.Text = arrWDataVal3(3)
                Me.tbxNGU3.Text = arrWDataVal3(4)
            Catch ex As Exception

            End Try



            If tbxLotSampleTTL3.Text = "" Then
                tbxLotSampleNG3.Enabled = True
                tbxLotSampleUntested3.Enabled = True
            Else
                tbxLotSampleNG3.Enabled = False
                tbxLotSampleUntested3.Enabled = False
            End If

            Dim arrWDataVal4() As String = arrData(3).Split(",")
            Me.tbxLotSampleNG4.Text = arrWDataVal4(0)
            Me.tbxLotSampleUntested4.Text = arrWDataVal4(1)
            Me.tbxLotSampleTTL4.Text = arrWDataVal4(2)

            Try
                Me.tbxLotSampleConfirmation4.Text = arrWDataVal4(3)
                Me.tbxNGU4.Text = arrWDataVal4(4)
            Catch ex As Exception

            End Try



            If tbxLotSampleTTL4.Text = "" Then
                tbxLotSampleNG4.Enabled = True
                tbxLotSampleUntested4.Enabled = True
            Else
                tbxLotSampleNG4.Enabled = False
                tbxLotSampleUntested4.Enabled = False
            End If

            Dim arrWDataVal5() As String = arrData(4).Split(",")
            Me.tbxLotSampleNG5.Text = arrWDataVal5(0)
            Me.tbxLotSampleUntested5.Text = arrWDataVal5(1)
            Me.tbxLotSampleTTL5.Text = arrWDataVal5(2)

            Try

                Me.tbxLotSampleConfirmation5.Text = arrWDataVal5(3)
                Me.tbxNGU5.Text = arrWDataVal5(4)
            Catch ex As Exception

            End Try


            If tbxLotSampleTTL5.Text = "" Then
                tbxLotSampleNG5.Enabled = True
                tbxLotSampleUntested5.Enabled = True
            Else
                tbxLotSampleNG5.Enabled = False
                tbxLotSampleUntested5.Enabled = False
            End If

        End If
    End Sub

    Private Sub setDataHandlerCounter(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 5 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxA1.Text = arrCPDataVal1(0)
                Me.tbxB1.Text = arrCPDataVal1(1)
                Me.tbxC1.Text = arrCPDataVal1(2)
                Me.tbxD1.Text = arrCPDataVal1(3)
                Me.tbxE1.Text = arrCPDataVal1(4)
                Me.tbxV1.Text = arrCPDataVal1(5)


                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                'Me.tbxA2.Text = arrCPDataVal2(0)
                'Me.tbxB2.Text = arrCPDataVal2(1)
                'Me.tbxC2.Text = arrCPDataVal2(2)
                'Me.tbxD2.Text = arrCPDataVal2(3)
                Me.tbxE2.Text = arrCPDataVal2(4)
                'Me.tbxV2.Text = arrCPDataVal2(5)


                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                'Me.tbxA3.Text = arrCPDataVal3(0)
                'Me.tbxB3.Text = arrCPDataVal3(1)
                'Me.tbxC3.Text = arrCPDataVal3(2)
                'Me.tbxD3.Text = arrCPDataVal3(3)
                Me.tbxE3.Text = arrCPDataVal3(4)
                'Me.tbxV3.Text = arrCPDataVal3(5)


                Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                'Me.tbxA4.Text = arrCPDataVal4(0)
                'Me.tbxB4.Text = arrCPDataVal4(1)
                'Me.tbxC4.Text = arrCPDataVal4(2)
                'Me.tbxD4.Text = arrCPDataVal4(3)
                Me.tbxE4.Text = arrCPDataVal4(4)
                'Me.tbxV4.Text = arrCPDataVal4(5)


                Dim arrCPDataVal5() As String = arrCPData(4).Split(",")
                'Me.tbxA5.Text = arrCPDataVal5(0)
                'Me.tbxB5.Text = arrCPDataVal5(1)
                'Me.tbxC5.Text = arrCPDataVal5(2)
                'Me.tbxD5.Text = arrCPDataVal5(3)
                Me.tbxE5.Text = arrCPDataVal5(4)
                'Me.tbxV5.Text = arrCPDataVal5(5)

                ''Disabled this function and just enabled all of the item in the table. 2/8/2021
                'If tbxD1.Text <> "" And tbxD2.Text = "" And tbxD3.Text = "" And tbxD4.Text = "" And tbxD5.Text = "" Then

                '    tbxB2.ReadOnly = False
                '    tbxC2.ReadOnly = False
                '    tbxV2.ReadOnly = False

                '    tbxB2.BackColor = Color.White
                '    tbxC2.BackColor = Color.White
                '    tbxV2.BackColor = Color.White

                'ElseIf tbxD1.Text <> "" And tbxD2.Text <> "" And tbxD3.Text = "" And tbxD4.Text = "" And tbxD5.Text = "" Then
                '    tbxB3.ReadOnly = False
                '    tbxC3.ReadOnly = False
                '    tbxV3.ReadOnly = False

                '    tbxB3.BackColor = Color.White
                '    tbxC3.BackColor = Color.White
                '    tbxV3.BackColor = Color.White

                'ElseIf tbxD1.Text <> "" And tbxD2.Text <> "" And tbxD3.Text <> "" And tbxD4.Text = "" And tbxD5.Text = "" Then
                '    tbxB4.ReadOnly = False
                '    tbxC4.ReadOnly = False
                '    tbxV4.ReadOnly = False

                '    tbxB4.BackColor = Color.White
                '    tbxC4.BackColor = Color.White
                '    tbxV4.BackColor = Color.White

                'ElseIf tbxD1.Text <> "" And tbxD2.Text <> "" And tbxD3.Text = "" And tbxD4.Text <> "" And tbxD5.Text = "" Then
                '    tbxB5.ReadOnly = False
                '    tbxC5.ReadOnly = False
                '    tbxV5.ReadOnly = False

                '    tbxB5.BackColor = Color.White
                '    tbxC5.BackColor = Color.White
                '    tbxV5.BackColor = Color.White
                'ElseIf tbxD1.Text <> "" And tbxD2.Text <> "" And tbxD3.Text <> "" And tbxD4.Text <> "" And tbxD5.Text <> "" Then


                'Else

                '    tbxB1.ReadOnly = False
                '    tbxC1.ReadOnly = False
                '    tbxV1.ReadOnly = False

                '    tbxB1.BackColor = Color.White
                '    tbxC1.BackColor = Color.White
                '    tbxV1.BackColor = Color.White
                'End If


                Dim a As String = tbxE5.Text
                If tbxE1.Text <> "" And tbxE2.Text = "" Then
                    tbxCheckedBy2.Text = tbxE1.Text
                    tbxPass2.Text = tbxB1.Text
                    tbxFail2.Text = tbxC1.Text
                    tbxTTL2.Text = tbxD1.Text
                    tbxVisual2.Text = tbxV1.Text
                ElseIf tbxE2.Text <> "" And tbxE3.Text = "" Then
                    tbxCheckedBy2.Text = tbxE2.Text
                    tbxPass2.Text = tbxB2.Text
                    tbxFail2.Text = tbxC2.Text
                    tbxTTL2.Text = tbxD2.Text
                    tbxVisual2.Text = tbxV2.Text
                ElseIf tbxE3.Text <> "" And tbxE4.Text = "" Then
                    tbxCheckedBy2.Text = tbxE3.Text
                    tbxPass2.Text = tbxB3.Text
                    tbxFail2.Text = tbxC3.Text
                    tbxTTL2.Text = tbxD3.Text
                    tbxVisual2.Text = tbxV3.Text
                ElseIf tbxE4.Text <> "" And tbxE5.Text = "" Then
                    tbxCheckedBy2.Text = tbxE4.Text
                    tbxPass2.Text = tbxB4.Text
                    tbxFail2.Text = tbxC4.Text
                    tbxTTL2.Text = tbxD4.Text
                    tbxVisual2.Text = tbxV4.Text
                ElseIf tbxE5.Text <> "" Then
                    tbxCheckedBy2.Text = tbxE5.Text
                    tbxPass2.Text = tbxB5.Text
                    tbxFail2.Text = tbxC5.Text
                    tbxTTL2.Text = tbxD5.Text
                    tbxVisual2.Text = tbxV5.Text
                End If


                If Me.inRole = "GL" And Me.lblBMStatusID.Text = "4" Then
                    'Modify restriction for QTY Confirmed must detect other field 2/3/2021
                    pnlDetailsofPM.Enabled = True
                    If tbxE1.Text = "" Then
                        btnOKTE1.Enabled = True
                    End If

                    If tbxE2.Text = "" Then
                        btnOKTE2.Enabled = True
                    End If

                    If tbxE3.Text = "" Then
                        btnOKTE3.Enabled = True
                    End If

                    If tbxE4.Text = "" Then
                        btnOKTE4.Enabled = True
                    End If

                    If tbxE5.Text = "" Then
                        btnOKTE5.Enabled = True
                    End If
                End If

                If Me.inRole = "GL" And Me.lblBMStatusID.Text = "4" Then
                    'Added new features in this table that will add PDconfirmation in the table 4/18/2022
                    pnlDetailsofPM.Enabled = True
                    If tbxNGU1.Text = "" And tbxLotSampleTTL1.Text <> "" Then
                        btnConOK1.Enabled = True
                    End If
                    If tbxNGU2.Text = "" And tbxLotSampleTTL2.Text <> "" Then
                        btnConOK2.Enabled = True
                    End If
                    If tbxNGU3.Text = "" And tbxLotSampleTTL3.Text <> "" Then
                        btnConOK3.Enabled = True
                    End If
                    If tbxNGU4.Text = "" And tbxLotSampleTTL4.Text <> "" Then
                        btnConOK4.Enabled = True
                    End If
                    If tbxNGU5.Text = "" And tbxLotSampleTTL5.Text <> "" Then
                        btnConOK5.Enabled = True
                    End If
                End If


                'If Me.inRole = "GL" And Me.lblBMStatusID.Text = "4" Then
                '    'Additional restriction for QTY Confirmed 12/2/2020
                '    pnlDetailsofPM.Enabled = True
                '    If tbxE1.Text = "" Then
                '        btnOKTE1.Enabled = True
                '    ElseIf tbxE2.Text = "" Then
                '        btnOKTE2.Enabled = True
                '    ElseIf tbxE3.Text = "" Then
                '        btnOKTE3.Enabled = True
                '    ElseIf tbxE4.Text = "" Then
                '        btnOKTE4.Enabled = True
                '    End If
                'End If






            End If
        End If

        If Me.inRole = "TE" And lblBMStatusID.Text = "3" Or Me.inRole = "TE" And lblBMStatusID.Text = "12" Then

            'Replace the one who is retricting the item and just enabled all of the items to remove the autopostback refresh. 2/8/2021
            tbxA1.Text = inAccountNo

            tbxB1.ReadOnly = False
            tbxC1.ReadOnly = False
            tbxV1.ReadOnly = False

            tbxB1.BackColor = Color.White
            tbxC1.BackColor = Color.White
            tbxV1.BackColor = Color.White

            tbxB2.ReadOnly = False
            tbxC2.ReadOnly = False
            tbxV2.ReadOnly = False
            tbxB2.BackColor = Color.White
            tbxC2.BackColor = Color.White
            tbxV2.BackColor = Color.White

            tbxB3.ReadOnly = False
            tbxC3.ReadOnly = False
            tbxV3.ReadOnly = False
            tbxB3.BackColor = Color.White
            tbxC3.BackColor = Color.White
            tbxV3.BackColor = Color.White

            tbxB4.ReadOnly = False
            tbxC4.ReadOnly = False
            tbxV4.ReadOnly = False
            tbxB4.BackColor = Color.White
            tbxC4.BackColor = Color.White
            tbxV4.BackColor = Color.White

            tbxB5.ReadOnly = False
            tbxC5.ReadOnly = False
            tbxV5.ReadOnly = False
            tbxB5.BackColor = Color.White
            tbxC5.BackColor = Color.White
            tbxV5.BackColor = Color.White

        Else
        End If

    End Sub

    Private Sub setBoxNo(Data As String)
        Dim value As String
        Dim arrWDataVal1() As String = Data.Split(",")
        'Had to modify to cater old version and new version of the data 6/18/2021
        If (arrWDataVal1.Length = 8) Then

            value = IIf(arrWDataVal1(0) <> "", arrWDataVal1(0), "")
            value += IIf(arrWDataVal1(1) <> "", "," + arrWDataVal1(1), ",")
            value += IIf(arrWDataVal1(2) <> "", "," + arrWDataVal1(2), ",")
            value += IIf(arrWDataVal1(3) <> "", "," + arrWDataVal1(3), ",")
            value += IIf(arrWDataVal1(4) <> "", "," + arrWDataVal1(4), ",")
            value += IIf(arrWDataVal1(5) <> "", "," + arrWDataVal1(5), ",")
            value += IIf(arrWDataVal1(6) <> "", "," + arrWDataVal1(6), ",")
            value += IIf(arrWDataVal1(7) <> "", "," + arrWDataVal1(7), ",")

            Me.tbxBoardBox.Text = value

            'Me.tbxBoxNo1.Text = arrWDataVal1(0)
            'Me.tbxBoxNo2.Text = arrWDataVal1(1)
            'Me.tbxBoxNo3.Text = arrWDataVal1(2)
            'Me.tbxBoxNo4.Text = arrWDataVal1(3)
            'Me.tbxBoxNo5.Text = arrWDataVal1(4)
            'Me.tbxBoxNo6.Text = arrWDataVal1(5)
            'Me.tbxBoxNo7.Text = arrWDataVal1(6)
            'Me.tbxBoxNo8.Text = arrWDataVal1(7)
        Else
            Me.tbxBoardBox.Text = Data
        End If
    End Sub

    Private Sub setBinCat(Data As String)

        Dim arrData() As String = Data.Split("|")
        If (arrData.Length > 0) Then
            Dim arrWDataVal1() As String = arrData(0).Split(",")
            Dim count As String = arrWDataVal1.Count
            If count = 18 Then
                Me.chkbin6.Checked = IIf(arrWDataVal1(0) <> "", True, False)
                Me.chkbin7.Checked = IIf(arrWDataVal1(1) <> "", True, False)
                Me.chkbin8.Checked = IIf(arrWDataVal1(2) <> "", True, False)
                Me.chkbin9.Checked = IIf(arrWDataVal1(3) <> "", True, False)
                Me.chkbin10.Checked = IIf(arrWDataVal1(4) <> "", True, False)
                Me.chkbin11.Checked = IIf(arrWDataVal1(5) <> "", True, False)
                Me.chkbin12.Checked = IIf(arrWDataVal1(6) <> "", True, False)
                Me.chkbin13.Checked = IIf(arrWDataVal1(7) <> "", True, False)
                Me.chkbin14.Checked = IIf(arrWDataVal1(8) <> "", True, False)
                Me.chkbin15.Checked = IIf(arrWDataVal1(9) <> "", True, False)
                Me.chkbin16.Checked = IIf(arrWDataVal1(10) <> "", True, False)
                Me.chkbin17.Checked = IIf(arrWDataVal1(11) <> "", True, False)
                Me.chkbin18.Checked = IIf(arrWDataVal1(12) <> "", True, False)
                Me.chkbin19.Checked = IIf(arrWDataVal1(13) <> "", True, False)
                Me.chkbin29.Checked = IIf(arrWDataVal1(14) <> "", True, False)
                Me.chkbin30.Checked = IIf(arrWDataVal1(15) <> "", True, False)
                Me.chkbin31.Checked = IIf(arrWDataVal1(16) <> "", True, False)
                Me.chkbin32.Checked = IIf(arrWDataVal1(17) <> "", True, False)
            ElseIf count = 17
                Me.chkbin6.Checked = IIf(arrWDataVal1(0) <> "", True, False)
                Me.chkbin7.Checked = IIf(arrWDataVal1(1) <> "", True, False)
                Me.chkbin8.Checked = IIf(arrWDataVal1(2) <> "", True, False)
                Me.chkbin9.Checked = IIf(arrWDataVal1(3) <> "", True, False)
                Me.chkbin10.Checked = IIf(arrWDataVal1(4) <> "", True, False)
                Me.chkbin11.Checked = IIf(arrWDataVal1(5) <> "", True, False)
                Me.chkbin12.Checked = IIf(arrWDataVal1(6) <> "", True, False)
                Me.chkbin13.Checked = IIf(arrWDataVal1(7) <> "", True, False)
                Me.chkbin14.Checked = IIf(arrWDataVal1(8) <> "", True, False)
                Me.chkbin15.Checked = IIf(arrWDataVal1(9) <> "", True, False)
                Me.chkbin16.Checked = IIf(arrWDataVal1(10) <> "", True, False)
                Me.chkbin17.Checked = IIf(arrWDataVal1(11) <> "", True, False)
                Me.chkbin18.Checked = IIf(arrWDataVal1(12) <> "", True, False)
                Me.chkbin19.Checked = IIf(arrWDataVal1(13) <> "", True, False)
                Me.chkbin29.Checked = IIf(arrWDataVal1(14) <> "", True, False)
                Me.chkbin30.Checked = IIf(arrWDataVal1(15) <> "", True, False)
                Me.chkbin31.Checked = IIf(arrWDataVal1(16) <> "", True, False)
            Else
                Me.tbxBinCat.Text = Data
            End If

        End If


    End Sub



    Private Sub setDUT(Data As String)
        Dim arrData() As String = Data.Split("|")
        If (arrData.Length > 0) Then
            Dim arrWDataVal1() As String = arrData(0).Split(",")
            Dim count As String = arrWDataVal1.Count
            'Update this code for Ifelse then get value 6/17/2021
            If count = 8 Then
                Me.chkboxDUT1.Checked = IIf(arrWDataVal1(0) <> "", True, False)
                Me.chkboxDUT2.Checked = IIf(arrWDataVal1(1) <> "", True, False)
                Me.chkboxDUT3.Checked = IIf(arrWDataVal1(2) <> "", True, False)
                Me.chkboxDUT4.Checked = IIf(arrWDataVal1(3) <> "", True, False)
                Me.chkboxDUT5.Checked = IIf(arrWDataVal1(4) <> "", True, False)
                Me.chkboxDUT6.Checked = IIf(arrWDataVal1(5) <> "", True, False)
                Me.chkboxDUT7.Checked = IIf(arrWDataVal1(6) <> "", True, False)
                Me.chkboxDUT8.Checked = IIf(arrWDataVal1(7) <> "", True, False)
            Else
                Me.chkboxDUT1.Checked = IIf(arrWDataVal1(0) <> "", True, False)
                Me.chkboxDUT2.Checked = IIf(arrWDataVal1(1) <> "", True, False)
                Me.chkboxDUT3.Checked = IIf(arrWDataVal1(2) <> "", True, False)
                Me.chkboxDUT4.Checked = IIf(arrWDataVal1(3) <> "", True, False)
                Me.chkboxDUT5.Checked = IIf(arrWDataVal1(4) <> "", True, False)
                Me.chkboxDUT6.Checked = IIf(arrWDataVal1(5) <> "", True, False)
                Me.chkboxDUT7.Checked = IIf(arrWDataVal1(6) <> "", True, False)
                Me.chkboxDUT8.Checked = IIf(arrWDataVal1(7) <> "", True, False)
                Me.chkboxDUT9.Checked = IIf(arrWDataVal1(8) <> "", True, False)
            End If

            'temporary remove due to changes made in the DUT box 6/17/2021
            'Me.tbxDUT1.Text = arrWDataVal1(0) 
            'Me.tbxDUT1.Text = arrWDataVal1(0)
            'Me.tbxDUT2.Text = arrWDataVal1(1)
            'Me.tbxDUT3.Text = arrWDataVal1(2)
            'Me.tbxDUT4.Text = arrWDataVal1(3)
            'Me.tbxDUT5.Text = arrWDataVal1(4)
            'Me.tbxDUT6.Text = arrWDataVal1(5)
            'Me.tbxDUT7.Text = arrWDataVal1(6)
            'Me.tbxDUT8.Text = arrWDataVal1(7)

        End If
    End Sub

    Private Sub SetWiringDataData(WData As String)
        If WData <> "" Then
            If WData <> "" Then
                Dim arrWData() As String = WData.Split("|")
                If arrWData.Length = 4 Then
                    Dim arrWDataVal1() As String = arrWData(0).Split(",")
                    Me.tbxCheckedBy1.Text = arrWDataVal1(0)
                    Me.tbxPass1.Text = arrWDataVal1(1)
                    Me.tbxFail1.Text = arrWDataVal1(2)
                    Me.tbxTTL1.Text = arrWDataVal1(3)
                    Me.tbxVisual1.Text = arrWDataVal1(4)
                    Me.tbxTESign.Text = arrWDataVal1(5)

                    Dim arrWDataVal2() As String = arrWData(1).Split(",")
                    Me.tbxPDSign1.Text = arrWDataVal2(5)

                    Dim arrWDataVal3() As String = arrWData(2).Split(",")
                    Me.tbxCheckedBy2.Text = arrWDataVal3(0)
                    Me.tbxPass2.Text = arrWDataVal3(1)
                    Me.tbxFail2.Text = arrWDataVal3(2)
                    Me.tbxTTL2.Text = arrWDataVal3(3)
                    Me.tbxVisual2.Text = arrWDataVal3(4)
                    Me.tbxPDSign2.Text = arrWDataVal3(5)

                    Dim arrWDataVal4() As String = arrWData(3).Split(",")
                End If
            End If
        End If
    End Sub

End Class
