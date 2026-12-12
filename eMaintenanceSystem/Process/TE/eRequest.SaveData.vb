
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE
    Private Sub PMUpdateEMTCSC()
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPMUpdateEMTCSC", oConn) 'spFLPMSaveBMData for Actual and Test_spFLPMSaveBMData for Debugging

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("bmID", lblbmID.Text)
                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm1", rblBMEvidence_TCConfirm1.SelectedValue)
                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm2", rblBMEvidence_TCConfirm2.SelectedValue)
                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm3", rblBMEvidence_TCConfirm3.SelectedValue)
                oCmd.Parameters.AddWithValue("Process", inProc)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using
    End Sub

    Private Sub PMSaveBMData()
        'Additional features that will separate the affected data field as per Role 6/30/2021
        If (lblBMStatusID.Text = "0" And (Me.inRole = "OP" Or Me.inRole = "GL")) Or (Me.inRole = "GL" And lblBMStatusID.Text = "1") Then

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spTEGLPMSaveBMData", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure

                    'Temporary [Details of Request]**********************
                    oCmd.Parameters.AddWithValue("TesterNo", Me.tbxTesterNo.Text)
                    oCmd.Parameters.AddWithValue("CellLine", Me.tbxCellLine.Text)
                    oCmd.Parameters.AddWithValue("MCNo", ddlMCNo.SelectedItem.Text)
                    oCmd.Parameters.AddWithValue("PMCategoryID", ddlOPClassification.SelectedValue)
                    oCmd.Parameters.AddWithValue("MCStatus", ddlMCStatus.SelectedValue)
                    oCmd.Parameters.AddWithValue("MCType", tbxTesterType.Text)
                    oCmd.Parameters.AddWithValue("OSProgram", Me.tbxOSTester.Text)
                    oCmd.Parameters.AddWithValue("FTProgram", Me.tbxFTProgram.Text)
                    oCmd.Parameters.AddWithValue("LOTNo", tbxLOTNo.Text)
                    oCmd.Parameters.AddWithValue("DeviceName", tbxDeviceName.Text)
                    oCmd.Parameters.AddWithValue("PkgName", tbxPKGName.Text)
                    'no shipping date included in the update
                    oCmd.Parameters.AddWithValue("TestNoNG", Me.tbxTestNoNG.Text)
                    oCmd.Parameters.AddWithValue("LotNG", Me.tbxLotNG.Text)
                    oCmd.Parameters.AddWithValue("KeepSample", Me.tbxKeepSample.Text)
                    oCmd.Parameters.AddWithValue("BinCat", GetBinCat())
                    oCmd.Parameters.AddWithValue("OPRemarks", Me.ddlOPRemarks.SelectedValue)
                    oCmd.Parameters.AddWithValue("Designation", Me.ddlDesignation.SelectedValue)
                    oCmd.Parameters.AddWithValue("Setup", Me.ddlSetup.SelectedValue)
                    oCmd.Parameters.AddWithValue("OPOthers", Me.tbxOPOthers.Text)
                    oCmd.Parameters.AddWithValue("OPPosition", Me.ddlOPPosition.SelectedValue)
                    oCmd.Parameters.AddWithValue("TestFlow", Me.ddlTestFlow.SelectedValue)
                    oCmd.Parameters.AddWithValue("DUT", GetDUT())
                    oCmd.Parameters.AddWithValue("BoxNo", Me.tbxBoardBox.Text)
                    oCmd.Parameters.AddWithValue("SubDUT", Me.tbxSubDUT.Text)
                    oCmd.Parameters.AddWithValue("Freq", Me.tbxFreq.Text)
                    oCmd.Parameters.AddWithValue("AQI", rdbAQI.SelectedValue)
                    oCmd.Parameters.AddWithValue("Andon", rdbAndon.SelectedValue)
                    oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())
                    oCmd.Parameters.AddWithValue("OPBMUnitID", DDLOPBMUnitID.SelectedValue)
                    oCmd.Parameters.AddWithValue("RequestItem", ddlRequestItem.SelectedItem.Text)
                    'Had to include because all of the data must be access by both TE and GL
                    oCmd.Parameters.AddWithValue("ItemTotalQTYData", Me.GetItemTotalQTYData())
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                    'Had to add this function if ever the process will be EDS CSP or Normal Process 11/04/2021
                    If inProc = "EDS" Then

                        oCmd.Parameters.AddWithValue("DORWaferNo", Me.tbxWafer.Text)
                        oCmd.Parameters.AddWithValue("FPCheck", Me.ddlFPCheck.Text)
                        oCmd.Parameters.AddWithValue("ProbeRingBefore", Me.txtProbeRngBefore.Text)
                        oCmd.Parameters.AddWithValue("ProbeRingAfter", Me.txtProbeRngAfter.Text)
                        oCmd.Parameters.AddWithValue("IronPlateBefore", Me.txtIronPlateBefore.Text)
                        oCmd.Parameters.AddWithValue("IronPlateAfter", Me.txtIronPlateAfter.Text)
                        oCmd.Parameters.AddWithValue("EDSTotalDutNG", Me.txtEDSDutNg.Text)
                        oCmd.Parameters.AddWithValue("EDSTotalDutCOUNT", Me.txtEDSDutCount.Text)
                        oCmd.Parameters.AddWithValue("StopAddAxisX", Me.txtStopAddX.Text)
                        oCmd.Parameters.AddWithValue("StopAddAxisY", Me.txtStopAddY.Text)
                        oCmd.Parameters.AddWithValue("StartAddAxisX", Me.txtStartAddX.Text)
                        oCmd.Parameters.AddWithValue("StartAddAxisY", Me.txtStartAddY.Text)

                    Else

                        oCmd.Parameters.AddWithValue("DORWaferNo", "N/A")
                        oCmd.Parameters.AddWithValue("FPCheck", "N/A")
                        oCmd.Parameters.AddWithValue("ProbeRingBefore", "N/A")
                        oCmd.Parameters.AddWithValue("ProbeRingAfter", "N/A")
                        oCmd.Parameters.AddWithValue("IronPlateBefore", "N/A")
                        oCmd.Parameters.AddWithValue("IronPlateAfter", "N/A")
                        oCmd.Parameters.AddWithValue("EDSTotalDutNG", "N/A")
                        oCmd.Parameters.AddWithValue("EDSTotalDutCOUNT", "N/A")
                        oCmd.Parameters.AddWithValue("StopAddAxisX", "N/A")
                        oCmd.Parameters.AddWithValue("StopAddAxisY", "N/A")
                        oCmd.Parameters.AddWithValue("StartAddAxisX", "N/A")
                        oCmd.Parameters.AddWithValue("StartAddAxisY", "N/A")

                    End If

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using

        Else

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spTEPMSaveBMData_Ver8", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure

                    ''Temporary [Details of Request]**********************
                    'oCmd.Parameters.AddWithValue("TesterNo", Me.tbxTesterNo.Text)
                    'oCmd.Parameters.AddWithValue("CellLine", Me.tbxCellLine.Text)
                    'oCmd.Parameters.AddWithValue("MCNo", ddlMCNo.SelectedItem.Text)
                    'oCmd.Parameters.AddWithValue("PMCategoryID", ddlOPClassification.SelectedValue)
                    'oCmd.Parameters.AddWithValue("MCStatus", ddlMCStatus.SelectedValue)
                    'oCmd.Parameters.AddWithValue("MCType", tbxTesterType.Text)
                    'oCmd.Parameters.AddWithValue("OSProgram", Me.tbxOSTester.Text)
                    'oCmd.Parameters.AddWithValue("FTProgram", Me.tbxFTProgram.Text)
                    'oCmd.Parameters.AddWithValue("LOTNo", tbxLOTNo.Text)
                    'oCmd.Parameters.AddWithValue("DeviceName", tbxDeviceName.Text)
                    'oCmd.Parameters.AddWithValue("PkgName", tbxPKGName.Text)
                    ''no shipping date included in the update
                    'oCmd.Parameters.AddWithValue("TestNoNG", Me.tbxTestNoNG.Text)
                    'oCmd.Parameters.AddWithValue("LotNG", Me.tbxLotNG.Text)
                    'oCmd.Parameters.AddWithValue("KeepSample", Me.tbxKeepSample.Text)
                    'oCmd.Parameters.AddWithValue("BinCat", GetBinCat())
                    'oCmd.Parameters.AddWithValue("OPRemarks", Me.ddlOPRemarks.SelectedValue)
                    'oCmd.Parameters.AddWithValue("Designation", Me.ddlDesignation.SelectedValue)
                    'oCmd.Parameters.AddWithValue("Setup", Me.ddlSetup.SelectedValue)
                    'oCmd.Parameters.AddWithValue("OPOthers", Me.tbxOPOthers.Text)
                    'oCmd.Parameters.AddWithValue("OPPosition", Me.ddlOPPosition.SelectedValue)
                    'oCmd.Parameters.AddWithValue("TestFlow", Me.ddlTestFlow.SelectedValue)
                    'oCmd.Parameters.AddWithValue("DUT", GetDUT())
                    'oCmd.Parameters.AddWithValue("BoxNo", Me.tbxBoardBox.Text)
                    'oCmd.Parameters.AddWithValue("SubDUT", Me.tbxSubDUT.Text)
                    'oCmd.Parameters.AddWithValue("Freq", Me.tbxFreq.Text)
                    'oCmd.Parameters.AddWithValue("AQI", rdbAQI.SelectedValue)
                    'oCmd.Parameters.AddWithValue("Andon", rdbAndon.SelectedValue)
                    'oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())
                    'oCmd.Parameters.AddWithValue("OPBMUnitID", DDLOPBMUnitID.SelectedValue)
                    'oCmd.Parameters.AddWithValue("RequestItem", ddlRequestItem.SelectedItem.Text)
                    '*******************************

                    'Temporary remove this function due to changes made in the BoxNo testboards 6/21/2021
                    'oCmd.Parameters.AddWithValue("BinCat", Me.tbxBinCat.Text)

                    'Temporary remove this function due to changes made in the BoxNo testboards 6/18/2021
                    'oCmd.Parameters.AddWithValue("BoxNo", Me.tbxBoxNo1.Text & "," & tbxBoxNo2.Text & "," & tbxBoxNo3.Text & "," & tbxBoxNo4.Text & "," & tbxBoxNo5.Text & "," & tbxBoxNo6.Text & "," & tbxBoxNo7.Text & "," & tbxBoxNo8.Text)


                    oCmd.Parameters.AddWithValue("t_GLJudgment", Me.tbxGLJudgment.Text)
                    oCmd.Parameters.AddWithValue("t_TEJudgment", Me.tbxTEJudgment.Text)
                    oCmd.Parameters.AddWithValue("d_GLJudgment", Me.ddGLJudgment.SelectedValue)
                    oCmd.Parameters.AddWithValue("d_TEJudgment", Me.ddTEJudgment.SelectedValue)

                    oCmd.Parameters.AddWithValue("ItemTotalQTYData", Me.GetItemTotalQTYData())

                    oCmd.Parameters.AddWithValue("ExternalAccessoriesData", Me.GetExternalAccessoriesData())
                    oCmd.Parameters.AddWithValue("GLAndon", rdbGLAndon.SelectedValue)
                    oCmd.Parameters.AddWithValue("GLAndon2", rdbGLAndon2.SelectedValue)

                    'Details of PM
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                    oCmd.Parameters.AddWithValue("Why1", Me.tbxWhy1.Text)
                    oCmd.Parameters.AddWithValue("Why2", Me.tbxWhy2.Text)
                    oCmd.Parameters.AddWithValue("Why3", Me.tbxWhy3.Text)
                    oCmd.Parameters.AddWithValue("Why4", Me.ddlWhy4.Text)
                    oCmd.Parameters.AddWithValue("Why5", Me.tbxWhy5.Text)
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

                    'Work Details

                    oCmd.Parameters.AddWithValue("DataHandlerCounter", GetDataHandlerCounter())
                    oCmd.Parameters.AddWithValue("UntestedSample", GetUntestedSample())

                    oCmd.Parameters.AddWithValue("WD1", Me.tbxWD1.Text)
                    oCmd.Parameters.AddWithValue("WD2", Me.tbxWD2.Text)
                    oCmd.Parameters.AddWithValue("WD3", Me.tbxWD3.Text)
                    oCmd.Parameters.AddWithValue("WD4", Me.tbxWD4.Text)
                    oCmd.Parameters.AddWithValue("WD5", Me.tbxWD5.Text)
                    oCmd.Parameters.AddWithValue("WD6", Me.tbxWD6.Text)
                    oCmd.Parameters.AddWithValue("WD7", Me.tbxWD7.Text)
                    oCmd.Parameters.AddWithValue("WD8", Me.tbxWD8.Text)
                    oCmd.Parameters.AddWithValue("WD9", Me.tbxWD9.Text)
                    oCmd.Parameters.AddWithValue("WD10", Me.tbxWD10.Text)

                    oCmd.Parameters.AddWithValue("WAcc1", Me.tbxWAcc1.Text)
                    oCmd.Parameters.AddWithValue("WAcc2", Me.tbxWAcc2.Text)
                    oCmd.Parameters.AddWithValue("WAcc3", Me.tbxWAcc3.Text)
                    oCmd.Parameters.AddWithValue("WAcc4", Me.tbxWAcc4.Text)
                    oCmd.Parameters.AddWithValue("WAcc5", Me.tbxWAcc5.Text)
                    oCmd.Parameters.AddWithValue("WAcc6", Me.tbxWAcc6.Text)
                    oCmd.Parameters.AddWithValue("WAcc7", Me.tbxWAcc7.Text)
                    oCmd.Parameters.AddWithValue("WAcc8", Me.tbxWAcc8.Text)
                    oCmd.Parameters.AddWithValue("WAcc9", Me.tbxWAcc9.Text)
                    oCmd.Parameters.AddWithValue("WAcc10", Me.tbxWAcc10.Text)

                    'Work Details Start Date/Time Saving rev 10/12/2021===========================================================
                    Dim StDateTime1 As String
                    StDateTime1 = CheckDatetimeSave(Me.tbxWDate1, Me.tbxTime1, Me.tbxWD1.Text)
                    oCmd.Parameters.AddWithValue("WDate1", If(String.IsNullOrWhiteSpace(StDateTime1), DBNull.Value, StDateTime1))

                    Dim StDateTime2 As String
                    StDateTime2 = CheckDatetimeSave(Me.tbxWDate2, Me.tbxTime2, Me.tbxWD2.Text)
                    oCmd.Parameters.AddWithValue("WDate2", If(String.IsNullOrWhiteSpace(StDateTime2), DBNull.Value, StDateTime2))

                    Dim StDateTime3 As String
                    StDateTime3 = CheckDatetimeSave(Me.tbxWDate3, Me.tbxTime3, Me.tbxWD3.Text)
                    oCmd.Parameters.AddWithValue("WDate3", If(String.IsNullOrWhiteSpace(StDateTime3), DBNull.Value, StDateTime3))

                    Dim StDateTime4 As String
                    StDateTime4 = CheckDatetimeSave(Me.tbxWDate4, Me.tbxTime4, Me.tbxWD4.Text)
                    oCmd.Parameters.AddWithValue("WDate4", If(String.IsNullOrWhiteSpace(StDateTime4), DBNull.Value, StDateTime4))

                    Dim StDateTime5 As String
                    StDateTime5 = CheckDatetimeSave(Me.tbxWDate5, Me.tbxTime5, Me.tbxWD5.Text)
                    oCmd.Parameters.AddWithValue("WDate5", If(String.IsNullOrWhiteSpace(StDateTime5), DBNull.Value, StDateTime5))

                    Dim StDateTime6 As String
                    StDateTime6 = CheckDatetimeSave(Me.tbxWDate6, Me.tbxTime6, Me.tbxWD6.Text)
                    oCmd.Parameters.AddWithValue("WDate6", If(String.IsNullOrWhiteSpace(StDateTime6), DBNull.Value, StDateTime6))

                    Dim StDateTime7 As String
                    StDateTime7 = CheckDatetimeSave(Me.tbxWDate7, Me.tbxTime7, Me.tbxWD7.Text)
                    oCmd.Parameters.AddWithValue("WDate7", If(String.IsNullOrWhiteSpace(StDateTime7), DBNull.Value, StDateTime7))

                    Dim StDateTime8 As String
                    StDateTime8 = CheckDatetimeSave(Me.tbxWDate8, Me.tbxTime8, Me.tbxWD8.Text)
                    oCmd.Parameters.AddWithValue("WDate8", If(String.IsNullOrWhiteSpace(StDateTime8), DBNull.Value, StDateTime8))

                    Dim StDateTime9 As String
                    StDateTime9 = CheckDatetimeSave(Me.tbxWDate9, Me.tbxTime9, Me.tbxWD9.Text)
                    oCmd.Parameters.AddWithValue("WDate9", If(String.IsNullOrWhiteSpace(StDateTime9), DBNull.Value, StDateTime9))

                    Dim StDateTime10 As String
                    StDateTime10 = CheckDatetimeSave(Me.tbxWDate10, Me.tbxTime10, Me.tbxWD10.Text)
                    oCmd.Parameters.AddWithValue("WDate10", If(String.IsNullOrWhiteSpace(StDateTime10), DBNull.Value, StDateTime10))

                    'oCmd.Parameters.AddWithValue("WDate2", If(Me.tbxWD2.Text = "", DBNull.Value, Me.tbxWDate2.Text))
                    'oCmd.Parameters.AddWithValue("WDate3", If(Me.tbxWD3.Text = "", DBNull.Value, Me.tbxWDate3.Text))
                    'oCmd.Parameters.AddWithValue("WDate4", If(Me.tbxWD4.Text = "", DBNull.Value, Me.tbxWDate4.Text))
                    'oCmd.Parameters.AddWithValue("WDate5", If(Me.tbxWD5.Text = "", DBNull.Value, Me.tbxWDate5.Text))
                    'oCmd.Parameters.AddWithValue("WDate6", If(Me.tbxWD6.Text = "", DBNull.Value, Me.tbxWDate6.Text))
                    'oCmd.Parameters.AddWithValue("WDate7", If(Me.tbxWD7.Text = "", DBNull.Value, Me.tbxWDate7.Text))
                    'oCmd.Parameters.AddWithValue("WDate8", If(Me.tbxWD8.Text = "", DBNull.Value, Me.tbxWDate8.Text))
                    'oCmd.Parameters.AddWithValue("WDate9", If(Me.tbxWD9.Text = "", DBNull.Value, Me.tbxWDate9.Text))
                    'oCmd.Parameters.AddWithValue("WDate10", If(Me.tbxWD10.Text = "", DBNull.Value, Me.tbxWDate10.Text))
                    '=============================================================================================================

                    Dim EndDateTime1 As String
                    EndDateTime1 = CheckDatetimeSave(Me.tbxDate1End, tbxTime1End, Me.tbxWD1.Text)
                    oCmd.Parameters.AddWithValue("WDDate1End", If(String.IsNullOrWhiteSpace(EndDateTime1), DBNull.Value, EndDateTime1))

                    Dim EndDateTime2 As String
                    EndDateTime2 = CheckDatetimeSave(Me.tbxDate2End, tbxTime2End, Me.tbxWD2.Text)
                    oCmd.Parameters.AddWithValue("WDDate2End", If(String.IsNullOrWhiteSpace(EndDateTime2), DBNull.Value, EndDateTime2))

                    Dim EndDateTime3 As String
                    EndDateTime3 = CheckDatetimeSave(Me.tbxDate3End, tbxTime3End, Me.tbxWD3.Text)
                    oCmd.Parameters.AddWithValue("WDDate3End", If(String.IsNullOrWhiteSpace(EndDateTime3), DBNull.Value, EndDateTime3))

                    Dim EndDateTime4 As String
                    EndDateTime4 = CheckDatetimeSave(Me.tbxDate4End, tbxTime4End, Me.tbxWD4.Text)
                    oCmd.Parameters.AddWithValue("WDDate4End", If(String.IsNullOrWhiteSpace(EndDateTime4), DBNull.Value, EndDateTime4))

                    Dim EndDateTime5 As String
                    EndDateTime5 = CheckDatetimeSave(Me.tbxDate5End, tbxTime5End, Me.tbxWD5.Text)
                    oCmd.Parameters.AddWithValue("WDDate5End", If(String.IsNullOrWhiteSpace(EndDateTime5), DBNull.Value, EndDateTime5))

                    Dim EndDateTime6 As String
                    EndDateTime6 = CheckDatetimeSave(Me.tbxDate6End, tbxTime6End, Me.tbxWD6.Text)
                    oCmd.Parameters.AddWithValue("WDDate6End", If(String.IsNullOrWhiteSpace(EndDateTime6), DBNull.Value, EndDateTime6))

                    Dim EndDateTime7 As String
                    EndDateTime7 = CheckDatetimeSave(Me.tbxDate7End, tbxTime7End, Me.tbxWD7.Text)
                    oCmd.Parameters.AddWithValue("WDDate7End", If(String.IsNullOrWhiteSpace(EndDateTime7), DBNull.Value, EndDateTime7))

                    Dim EndDateTime8 As String
                    EndDateTime8 = CheckDatetimeSave(Me.tbxDate8End, tbxTime8End, Me.tbxWD8.Text)
                    oCmd.Parameters.AddWithValue("WDDate8End", If(String.IsNullOrWhiteSpace(EndDateTime8), DBNull.Value, EndDateTime8))

                    Dim EndDateTime9 As String
                    EndDateTime9 = CheckDatetimeSave(Me.tbxDate9End, tbxTime9End, Me.tbxWD9.Text)
                    oCmd.Parameters.AddWithValue("WDDate9End", If(String.IsNullOrWhiteSpace(EndDateTime9), DBNull.Value, EndDateTime9))

                    Dim EndDateTime10 As String
                    EndDateTime10 = CheckDatetimeSave(Me.tbxDate10End, tbxTime10End, Me.tbxWD10.Text)
                    oCmd.Parameters.AddWithValue("WDDate10End", If(String.IsNullOrWhiteSpace(EndDateTime10), DBNull.Value, EndDateTime10))

                    'oCmd.Parameters.AddWithValue("WDDate2End", If(Me.tbxDate2End.Text = "", DBNull.Value, Me.tbxDate2End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate3End", If(Me.tbxDate3End.Text = "", DBNull.Value, Me.tbxDate3End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate4End", If(Me.tbxDate4End.Text = "", DBNull.Value, Me.tbxDate4End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate5End", If(Me.tbxDate5End.Text = "", DBNull.Value, Me.tbxDate5End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate6End", If(Me.tbxDate6End.Text = "", DBNull.Value, Me.tbxDate6End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate7End", If(Me.tbxDate7End.Text = "", DBNull.Value, Me.tbxDate7End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate8End", If(Me.tbxDate8End.Text = "", DBNull.Value, Me.tbxDate8End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate9End", If(Me.tbxDate9End.Text = "", DBNull.Value, Me.tbxDate9End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate10End", If(Me.tbxDate10End.Text = "", DBNull.Value, Me.tbxDate10End.Text))
                    '=============================================================================================================

                    'Had to add this due to button update for the WorkDetails. 7/1/2021
                    WorkDetailsButtonEnable()

                    'Checking the socket pd if it has status have datetime. 7/2/2021
                    If lblSocketPDOnHold_Date.Text = "" And lblSocketPDOnHold_Release.Text = "" And Me.lblBMStatusID.Text = "4" Then
                        oCmd.Parameters.AddWithValue("SKCTPDOnHoldDate", DateTime.Now.ToString())
                        oCmd.Parameters.AddWithValue("SKCTPDReleaseDate", DateTime.Now.ToString())
                        oCmd.Parameters.AddWithValue("TotalSKCTPDtime", 0)
                    Else
                        oCmd.Parameters.AddWithValue("SKCTPDOnHoldDate", IIf(lblSocketPDOnHold_Date.Text = "", DBNull.Value, lblSocketPDOnHold_Date.Text))
                        oCmd.Parameters.AddWithValue("SKCTPDReleaseDate", IIf(lblSocketPDOnHold_Release.Text = "", DBNull.Value, lblSocketPDOnHold_Release.Text))
                        oCmd.Parameters.AddWithValue("TotalSKCTPDtime", IIf(lblTotalSocketPDtime.Text = "", 0, lblTotalSocketPDtime.Text))
                    End If
                    '=====================================================================================================================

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

                    If True Then

                    End If

                    'Summary
                    Dim strPMCategory As String = Me.ddlOPClassification.SelectedValue
                    If ddlPMCategory.SelectedValue <> ddlOPClassification.SelectedValue Then
                        strPMCategory = Me.ddlPMCategory.SelectedValue
                    End If

                    oCmd.Parameters.AddWithValue("BMContentID", Me.ddlBMContentID.SelectedValue)
                    oCmd.Parameters.AddWithValue("BMUnitID", Me.ddlBMUnitID.SelectedValue)
                    oCmd.Parameters.AddWithValue("BMPointID", Me.ddlBMPointID.SelectedValue)
                    oCmd.Parameters.AddWithValue("BMWorkContentID", Me.ddlBMWorkContentID.SelectedValue)
                    oCmd.Parameters.AddWithValue("BMCauseID", Me.ddlBMCauseID.SelectedValue)
                    oCmd.Parameters.AddWithValue("PrevMeasureID", Me.ddlPrevMeasureID.SelectedValue)
                    oCmd.Parameters.AddWithValue("PMRemarks", Me.ddlPMRemarks.Text)
                    Dim a As String = ddBMCase.SelectedValue
                    oCmd.Parameters.AddWithValue("BMCaseID", ddBMCase.SelectedValue)
                    oCmd.Parameters.AddWithValue("PMAndon", Me.rdbPMAndon.SelectedValue)

                    'Machine History

                    If (isTSCExist(ddlRequestItem.SelectedValue)) Then
                        oCmd.Parameters.AddWithValue("TSCData", GetTSCData())
                    Else
                        oCmd.Parameters.AddWithValue("TSCData", "")
                    End If

                    'If (isOCAPExist(ddlRequestItem.SelectedValue)) Then
                    '    oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())
                    'Else
                    '    oCmd.Parameters.AddWithValue("OCAPData", "")
                    'End If

                    Dim strBMCategory As String = Me.ddlPMCategory.SelectedValue
                    If Me.ddlAcceditorBMCategory.SelectedValue <> Me.ddlPMCategory.SelectedValue Then
                        strPMCategory = Me.ddlAcceditorBMCategory.SelectedValue
                        strBMCategory = Me.ddlAcceditorBMCategory.SelectedValue
                    End If

                    Dim strFourM As String = Me.ddl4m.SelectedValue
                    If Me.ddl4m.SelectedValue <> Me.ddlAccreditorI4MID.SelectedValue And (Me.ddl4m.SelectedIndex <> 0 And Me.ddlAccreditorI4MID.SelectedIndex <> 0) Then
                        strFourM = Me.ddlAccreditorI4MID.SelectedValue
                    End If

                    oCmd.Parameters.AddWithValue("FourM", strFourM)

                    'oCmd.Parameters.AddWithValue("PMCategoryID", strPMCategory)

                    oCmd.Parameters.AddWithValue("BMCategoryID", strBMCategory)

                    oCmd.Parameters.AddWithValue("AcredPMCategoryID", Me.ddlAcceditorBMCategory.SelectedValue)

                    oCmd.Parameters.AddWithValue("AcredBMContentID", "")
                    oCmd.Parameters.AddWithValue("AcredBMCaseID", Me.ddlAccRequestItem.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMMCUnitID", Me.ddlACCBMUnitID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMMCUnitSpeciID", Me.ddlBMUnitSpciID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMPointID", Me.ddlBMACCPointID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMWorkContentID", Me.ddlBMACCWorkContentID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMCauseID", Me.ddlBMACCCauseID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMCauseSpeciID", Me.ddlBMACCCauseSpeciID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredPREVMeasureID", Me.ddlACCPrevMeasureID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredbmID", "0")
                    oCmd.Parameters.AddWithValue("AcredINSPN", Me.ddlAcredINSPN.SelectedValue)
                    oCmd.Parameters.AddWithValue("BMINSPN", Me.ddlBMINSPN.SelectedValue)

                    oCmd.Parameters.AddWithValue("AccreditorI4MID", Me.ddlAccreditorI4MID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AccreditorRemarks", Me.tbxAccreditorRemarks.Text)

                    oCmd.Parameters.AddWithValue("AccreCommentBy", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("AccreCommentDate", DateTime.Now)


                    oCmd.Parameters.AddWithValue("SectionRemarks", Me.tbxSectRemarks.Text)
                    oCmd.Parameters.AddWithValue("DeptManRemarks", Me.tbxDeptManager.Text)

                    oCmd.Parameters.AddWithValue("AccreditorPMReply", Me.tbxAccreditorPMReply.Text)

                    'TE
                    oCmd.Parameters.AddWithValue("TEReceived", Me.tbxTEReceived.Text)
                    oCmd.Parameters.AddWithValue("DropICCheck", Me.tbxDropICCheck.Text)
                    oCmd.Parameters.AddWithValue("DropICTreatedBy", Me.tbxDropICTreatedBy.Text)
                    oCmd.Parameters.AddWithValue("ReqTestNoNG", Me.tbxReqTestNoNG.Text)
                    oCmd.Parameters.AddWithValue("CheckItemData", Me.GetCheckItemData())
                    oCmd.Parameters.AddWithValue("AdjustedRecordData", Me.GetAdjustedRecordData())
                    oCmd.Parameters.AddWithValue("LotSampleNG", Me.tbxLotSampleNG1.Text)
                    oCmd.Parameters.AddWithValue("LotSampleUntested", Me.tbxLotSampleUntested1.Text)
                    oCmd.Parameters.AddWithValue("LotSampleTTL", Me.tbxLotSampleUntested1.Text)
                    oCmd.Parameters.AddWithValue("LotSampleConfirmation", Me.tbxLotSampleConfirmation1.Text)
                    oCmd.Parameters.AddWithValue("FourMData", Me.Get4MData())
                    oCmd.Parameters.AddWithValue("PMUnknown", Me.tbxPMUnknown.Text)
                    oCmd.Parameters.AddWithValue("QualityCheckData", Me.GetQualityCheckData())
                    oCmd.Parameters.AddWithValue("QcJudgement", Me.GetQualityCheckData_QC())
                    oCmd.Parameters.AddWithValue("LotSlipvsOIS", Me.tbxLotSlipvsOIS.Text)
                    oCmd.Parameters.AddWithValue("LoadOIS", Me.tbxLoadOIS.Text)
                    oCmd.Parameters.AddWithValue("LoadTestFlow", Me.tbxLoadTestFlow.Text)
                    oCmd.Parameters.AddWithValue("FTADisk", Me.tbxFTADisk.Text)
                    oCmd.Parameters.AddWithValue("ExternalAccessories", Me.tbxExternalAccessories.Text)
                    oCmd.Parameters.AddWithValue("ExternalAccessories_B", Me.tbxExternalAccessories_B.Text)
                    oCmd.Parameters.AddWithValue("LastTestNoCheck", Me.tbxLastTestNoCheck.Text)
                    oCmd.Parameters.AddWithValue("DropICCheckAfterWork", Me.tbxDropICCheckAfterWork.Text)
                    oCmd.Parameters.AddWithValue("DropICCheckBy", Me.tbxDropICCheckBy.Text)
                    oCmd.Parameters.AddWithValue("BoxChangedfrom", Me.tbxBoxChangedfrom.Text)
                    oCmd.Parameters.AddWithValue("BoxChangedTo", Me.tbxBoxChangedTo.Text)
                    oCmd.Parameters.AddWithValue("TesterChangeFrom", Me.tbxTesterChangeFrom.Text)
                    oCmd.Parameters.AddWithValue("TesterChangeTo", Me.tbxTesterChangeTo.Text)
                    oCmd.Parameters.AddWithValue("QItemsYN1", Me.ddlQItemsYN1.Text)
                    oCmd.Parameters.AddWithValue("QItemsYN2", Me.ddlQItemsYN2.Text)
                    oCmd.Parameters.AddWithValue("QItemsYN3", Me.ddlQItemsYN3.Text)
                    oCmd.Parameters.AddWithValue("QItemsYN4", Me.ddlQItemsYN4.Text)
                    oCmd.Parameters.AddWithValue("QItemsNoIC", Me.ddlQItemsNoIC.Text)
                    oCmd.Parameters.AddWithValue("QAction", Me.tbxQAction.Text)
                    oCmd.Parameters.AddWithValue("QItemsYN5", Me.ddlQItemsYN5.Text)
                    oCmd.Parameters.AddWithValue("Probe", Me.ddProbe.Text)
                    oCmd.Parameters.AddWithValue("ProbeGL", Me.txtProbeCheckBy.Text)
                    oCmd.Parameters.AddWithValue("MittomonaiClaim", Me.ddlMittomonaiClaim.SelectedValue)

                    oCmd.Parameters.AddWithValue("StopAddressX", Me.tbxStoAdX.Text)
                    oCmd.Parameters.AddWithValue("StopAddressY", Me.tbxStoAdY.Text)
                    oCmd.Parameters.AddWithValue("TEX", Me.tbxTEX.Text)
                    oCmd.Parameters.AddWithValue("TEY", Me.tbxTEY.Text)
                    oCmd.Parameters.AddWithValue("PDGLX", Me.tbxPDGLX.Text)
                    oCmd.Parameters.AddWithValue("PDGLY", Me.tbxPDGLY.Text)
                    oCmd.Parameters.AddWithValue("WaferMapAnswer", Me.tbxWaferMapA.Text)
                    oCmd.Parameters.AddWithValue("WaferMapNOD", Me.tbxWaferMapNOD.Text)

                    'EDS-CSP Save button request save filter
                    If Me.txtReqProc.Text = "EDS" Then

                        oCmd.Parameters.AddWithValue("OverDriveBefore", Me.txtOverDriveBefore.Text)
                        oCmd.Parameters.AddWithValue("OverDriveAFter", Me.txtOverDriveAFter.Text)
                        oCmd.Parameters.AddWithValue("EDSCSP1quality", Me.tbxEDSCSP1quality.SelectedValue)
                        oCmd.Parameters.AddWithValue("EDSCS1Pprod", Me.tbxEDSCS1Pprod.SelectedValue)

                    Else

                        oCmd.Parameters.AddWithValue("OverDriveBefore", "N/A")
                        oCmd.Parameters.AddWithValue("OverDriveAFter", "N/A")
                        oCmd.Parameters.AddWithValue("EDSCSP1quality", "N/A")
                        oCmd.Parameters.AddWithValue("EDSCS1Pprod", "N/A")

                    End If

                    oCmd.Parameters.AddWithValue("WDSetupQty", Me.txtWDSetupQty.Text)
                    oCmd.Parameters.AddWithValue("WDWIPQty", Me.txtWDWIPQty.Text)
                    oCmd.Parameters.AddWithValue("WDBoxBoardQty", Me.txtWDBoxBoardQty.Text)

                    oCmd.Parameters.AddWithValue("GLStamp", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("RequestTo", Me.tbxRequestTo.Text)
                    oCmd.Parameters.AddWithValue("GLConfi", Me.tbxGLConf.Text)

                    If Me.tbxGLConf.Text <> "" Then
                        oCmd.Parameters.AddWithValue("GLConfi_Date", DateTime.Now)
                    Else
                        oCmd.Parameters.AddWithValue("GLConfi_Date", "")
                    End If


                    oCmd.Parameters.AddWithValue("Remarks", Me.tbxRemarksGL.Text)
                    oCmd.Parameters.AddWithValue("ChangingPoint", Me.tbxChangePoint.Text)


                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()


                End Using
            End Using

        End If

        'this will update evidence Troubleshooting Checksheet Confirmation
        'Me.PMUpdateEMTCSC()

    End Sub

    Private Function GetExternalAccessoriesData() As Object
        Dim strData As String = ""
        strData += Me.tbxExternalAccessories0.Text & "," & Me.tbxExternalAccessories_B0.Text
        strData += "|" & Me.tbxExternalAccessories1.Text & "," & Me.tbxExternalAccessories_B1.Text
        strData += "|" & Me.tbxExternalAccessories2.Text & "," & Me.tbxExternalAccessories_B2.Text
        strData += "|" & Me.tbxExternalAccessories3.Text & "," & Me.tbxExternalAccessories_B3.Text
        Return strData
    End Function

    Private Function GetUntestedSample() As String
        'Update this item in the adjustment made in the table. 4/18/2022
        Dim strData As String = ""
        strData += Me.tbxLotSampleNG1.Text & "," & Me.tbxLotSampleUntested1.Text & "," & Me.tbxLotSampleTTL1.Text & "," & Me.tbxLotSampleConfirmation1.Text & "," & Me.tbxNGU1.Text
        strData += "|" & Me.tbxLotSampleNG2.Text & "," & Me.tbxLotSampleUntested2.Text & "," & Me.tbxLotSampleTTL2.Text & "," & Me.tbxLotSampleConfirmation2.Text & "," & Me.tbxNGU2.Text
        strData += "|" & Me.tbxLotSampleNG3.Text & "," & Me.tbxLotSampleUntested3.Text & "," & Me.tbxLotSampleTTL3.Text & "," & Me.tbxLotSampleConfirmation3.Text & "," & Me.tbxNGU3.Text
        strData += "|" & Me.tbxLotSampleNG4.Text & "," & Me.tbxLotSampleUntested4.Text & "," & Me.tbxLotSampleTTL4.Text & "," & Me.tbxLotSampleConfirmation4.Text & "," & Me.tbxNGU4.Text
        strData += "|" & Me.tbxLotSampleNG5.Text & "," & Me.tbxLotSampleUntested5.Text & "," & Me.tbxLotSampleTTL5.Text & "," & Me.tbxLotSampleConfirmation5.Text & "," & Me.tbxNGU5.Text
        Return strData
    End Function

    Private Function GetDataHandlerCounter() As String
        Dim strData As String = ""
        strData += Me.tbxA1.Text & "," & Me.tbxB1.Text & "," & Me.tbxC1.Text & "," & Me.tbxD1.Text & "," & Me.tbxE1.Text & "," & Me.tbxV1.Text
        strData += "|" & Me.tbxA2.Text & "," & Me.tbxB2.Text & "," & Me.tbxC2.Text & "," & Me.tbxD2.Text & "," & Me.tbxE2.Text & "," & Me.tbxV2.Text
        strData += "|" & Me.tbxA3.Text & "," & Me.tbxB3.Text & "," & Me.tbxC3.Text & "," & Me.tbxD3.Text & "," & Me.tbxE3.Text & "," & Me.tbxV3.Text
        strData += "|" & Me.tbxA4.Text & "," & Me.tbxB4.Text & "," & Me.tbxC4.Text & "," & Me.tbxD4.Text & "," & Me.tbxE4.Text & "," & Me.tbxV4.Text
        strData += "|" & Me.tbxA5.Text & "," & Me.tbxB5.Text & "," & Me.tbxC5.Text & "," & Me.tbxD5.Text & "," & Me.tbxE5.Text & "," & Me.tbxV5.Text
        Return strData
    End Function

    Private Function GetConCheckData() As String
        Dim strData As String = ""
        'strData += Me.ddlConChecker1.SelectedValue & "," & Me.ddlConChecker2.SelectedValue & "," & Me.ddlConChecker3.SelectedValue & "," & Me.ddlConChecker4.SelectedValue

        Return strData
    End Function

End Class
