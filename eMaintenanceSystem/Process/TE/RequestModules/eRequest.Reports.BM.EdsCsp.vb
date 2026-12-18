
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Private Sub WriteEdsCspBMReport(wb As ExcelFile, ws As ExcelWorksheet, manualFields As ExcelWorksheet, DR As SqlDataReader, updatedTemplate As Boolean, isPdf As Boolean)

            Do While DR.Read

                If getVRNumber(1) = "" Or getVRNumber(1) = DBNull.Value.ToString Then
                    ws.Cells("K39").Value = "VR(1)"
                Else
                    ws.Cells("K39").Value = "VR(" & getVRNumber(1) & ")"
                End If

                If getVRNumber(2) = "" Or getVRNumber(2) = DBNull.Value.ToString Then
                    ws.Cells("K40").Value = "VR(2)"
                Else
                    ws.Cells("K40").Value = "VR(" & getVRNumber(2) & ")"
                End If

                If getVRNumber(3) = "" Or getVRNumber(3) = DBNull.Value.ToString Then
                    ws.Cells("K41").Value = "VR(3)"
                Else
                    ws.Cells("K41").Value = "VR(" & getVRNumber(3) & ")"
                End If

                'nath 2022
                If DR("AQI").ToString = "" Then
                    ws.Cells("AD2").Value = "NO"
                Else
                    ws.Cells("AD2").Value = DR("AQI").ToString
                End If
                If DR("Andon").ToString = "" Then
                    ws.Cells("AJ2").Value = "NO"
                Else
                    ws.Cells("AJ2").Value = DR("Andon").ToString
                End If

                If DR("GLAndon").ToString = "" Then
                    ws.Cells("AP2").Value = "NO"
                Else
                    ws.Cells("AP2").Value = DR("GLAndon").ToString
                End If
                ws.Cells("AV2").Value = DR("GLAndon2").ToString
                'nath 2022
                ws.Cells("AE4").Value = DR("GLConfirmOPReqBy").ToString

                Try
                    If DR("Priority").ToString = "QUALITY BM" Then

                        ws.Cells("AM35").Value = DR("GLConfi").ToString
                        ws.Cells("AZ33").Value = DR("GLConfi").ToString
                        ws.Cells("AZ32").Value = DR("RequestTo").ToString
                        ws.Cells("AW34").Value = DR("Remarks").ToString
                        ws.Cells("AT37").Value = DR("ChangingPoint").ToString
                        ws.Cells("AM33").Value = Format(CDate(DR("GLConfi_Date").ToString), "yy.MM.dd").ToString()
                    End If
                Catch ex As Exception

                End Try

                'Redo the structure of the conditional statement to its thru value in the Combo box 7-27-2020
                If DR("PMCategoryID").ToString = "1" Then 'Before BM
                    ws.Cells("G10").Value = "1. BM"
                ElseIf DR("PMCategoryID").ToString = "2" Then 'Before PM
                    ws.Cells("G10").Value = "2. PM"
                ElseIf DR("PMCategoryID").ToString = "3" Then 'Before CM
                    ws.Cells("G10").Value = "3. CM"
                ElseIf DR("PMCategoryID").ToString = "4" Then ' Before Set-up/TC
                    ws.Cells("G10").Value = "4. SET-UP"
                ElseIf DR("PMCategoryID").ToString = "5" Then 'Before Pre-Process
                    ws.Cells("G10").Value = "5. Pre-Process"
                ElseIf DR("PMCategoryID").ToString = "6" Or DR("PMCategoryID").ToString = "7" Then  'Others Others
                    ws.Cells("G10").Value = "6. Others"
                End If

                '"✔"

                If DR("Setup").ToString = "Newly Set-up" Then
                    ws.Cells("S13").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/one.png"), "S13", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Lot Change only" Then
                    ws.Cells("S14").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/two.png"), "S14", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Device changed only" Then
                    ws.Cells("AA13").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/three.png"), "AA13", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Others" Then
                    ws.Cells("AA14").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/four.png"), "AA14", 14, 14, LengthUnit.Pixel)
                End If '

                'Temporary remove due to wrong print out of the 4M circle 6-29-2020

                '4M BM Print out Circle Selection update 6-29-2020

                'Updated due for the Lot selection of the  BMPrint 7/27/2020
                If DR("OPPosition").ToString = "Start of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Check.png"), "Y16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Square.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Square.png"), "AI16", 14, 14, LengthUnit.Pixel)
                ElseIf DR("OPPosition").ToString = "Middle of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Square.png"), "Y16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Check.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Square.png"), "AI16", 14, 14, LengthUnit.Pixel)
                ElseIf DR("OPPosition").ToString = "End of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Square.png"), "Y16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Square.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Check.png"), "AI16", 14, 14, LengthUnit.Pixel)
                End If

                ws.Cells("G17").Value = DR("OPRemarks").ToString

                ws.Cells("I22").Value = DR("Designation").ToString

                If DR("MCStatus").ToString = "On-Stop" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Check.png"), "AK17", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Square.png"), "AK22", 14, 14, LengthUnit.Pixel)
                ElseIf DR("MCStatus").ToString = "Operational" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Square.png"), "AK17", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/Check.png"), "AK22", 14, 14, LengthUnit.Pixel)
                End If

                If DR("TestFlow").ToString = "OS" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/OS.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A1" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/A1.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A2" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/A2.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A3" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/A3.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A4" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/A4.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A8" Then
                    ws.Pictures.Add(Server.MapPath("~/Assets/Images/A8.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                End If

                ws.Cells("BC17").Value = DR("ShipmentDate").ToString()

                If getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "MEKA" Then
                    ws.Cells("G11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "QUALITY" Then
                    ws.Cells("N11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "PERIODIC INSPECTION" Then
                    ws.Cells("G12").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "CORRECTIVE MAINTENANCE" Then

                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "FEEDBACK INVESTIGATION" Then

                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "SETUP" Then

                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "PM DETECTION" Then
                    ws.Cells("N12").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "OP DETECTION" Then
                    ws.Cells("AA11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "OTHERS" Then
                    ws.Cells("U11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "PRE/POST-PROCESS FEEDBACK INVESTIGATION" Then
                    ws.Cells("U12").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If

                'Update the WorkDetails printout and include the DateTime Start/Ended requested 7/1/2021
                'Update the WorkDetails printout to extend the row space. 6/2/2021
                'Update the WorkDetails printout added time by Rey 2022

                ws.Cells("K13").Value = DR("TestNoNG").ToString
                ws.Cells("K14").Value = DR("LotNG").ToString
                ws.Cells("K15").Value = DR("KeepSample").ToString
                ws.Cells("K16").Value = RemoveEmptyReportListItems(DR("BinCat").ToString)

                ws.Cells("BD12").Value = DR("TesterNo").ToString
                ws.Cells("AW12").Value = DR("MCNo").ToString
                ws.Cells("AQ12").Value = DR("CellLine").ToString
                ws.Cells("AS16").Value = DR("DeviceName").ToString
                ws.Cells("Z20").Value = DR("PKGName").ToString
                ws.Cells("AS18").Value = DR("LOTNo").ToString

                ws.Cells("AA18").Value = RemoveEmptyReportListItems(DR("DUT").ToString)
                ws.Cells("V19").Value = RemoveEmptyReportListItems(DR("BoxNo").ToString)
                ws.Cells("AG19").Value = DR("SubDUT").ToString
                ws.Cells("Z21").Value = DR("Freq").ToString

                ws.Cells("R24").Value = DR("ProbeRingBefore").ToString
                ws.Cells("AE24").Value = DR("ProbeRingAfter").ToString
                ws.Cells("R25").Value = DR("IronPlateBefore").ToString
                ws.Cells("AE25").Value = DR("IronPlateAfter").ToString
                ws.Cells("Y4").Value = DR("RequestedBy").ToString 'OP ID No.

                ws.Cells("AE78").Value = DR("GLConfirmOPReqBy").ToString 'GL ID No.
                ws.Cells("AQ88").Value = DR("AccreditorPMReply").ToString

                ws.Cells("AT92").Value = DR("SectionRemarks").ToString
                If DR("AccreditorRemarks").ToString <> "" Then

                    If DR("AccreditorRemarks").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("Z88").Value = DR("AccreditorRemarks").ToString
                Else

                    If DR("AccreditorRemarks_Max").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("Z88").Value = DR("AccreditorRemarks_Max").ToString
                End If

                ws.Cells("AI78").Value = tbxTEJudgment.Text 'TE ID No. rev 12/4/2020

                'Additional Function in the report due to adjustment with the TEReport rev 05/04/2022
                'Modified 03-15-2023
                Dim TEjudgement As String = DR("d_TEJudgment").ToString
                If TEjudgement <> "" Then
                    ws.Cells("AF79").Value = TEjudgement
                Else
                    ws.Cells("AF79").Value = "N/A"
                End If

                If (DR("PMConfirmGLOPReqBy").ToString = DR("RepairedByEnd").ToString) Then
                    ws.Cells("AK4").Value = DR("PMConfirmGLOPReqBy").ToString()  'PM ID No.
                Else
                    ws.Cells("AK4").Value = RemoveEmptyReportListItems(DR("PMConfirmGLOPReqBy").ToString() & ", " & DR("RepairedByEnd").ToString())
                End If

                'Temporary remove due to adjustment with the TEReport rev 05/04/2022

                ws.Cells("AQ4").Value = DR("GLRepairConfirmationBy").ToString 'GL ID No.
                ws.Cells("BC4").Value = DR("SectCommentBy").ToString 'PM ID No.
                ws.Cells("AW4").Value = DR("EndBMBy").ToString 'PM ID No.

                ws.Cells("AB55").Value = DR("MittomonaiClaim").ToString

                If DR("MCStatus").ToString = "" Then
                ElseIf DR("MCStatus").ToString = "Stop" Then
                    ws.Cells("AQ16").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("MCStatus").ToString = "Running" Then
                    ws.Cells("AZ16").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If

                Dim arrDT As String() = DR("OccurrenceDate").ToString().Split(" ").ToArray()

                ws.Cells("AS24").Value = DR("EndOfRepair").ToString 'Time Ended

                ws.Cells("AS20").Value = DR("OccurrenceDate").ToString()
                ws.Cells("AS22").Value = DR("StartOfRepair").ToString 'Time Ended

                ws.Cells("AO38").Value = DR("Why1")
                ws.Cells("AO41").Value = DR("Why2")
                ws.Cells("AO44").Value = DR("Why3")
                ws.Cells("AO47").Value = DR("Why5")
                ws.Cells("AM77").Value = DR("PMUnknown")

                'Temporary Disable this items for the changes in the TEReport 05/02/2022

                'Temporary Added this function for the changes in the TEReport 05/02/2022

                '        'Additional code if ever the value here is incomplete 01/08/2021

                Dim _4Data As String = DR("FourMData").ToString
                If _4Data <> "" Then
                    Dim arrWData() As String = _4Data.Split("|")

                    'Added new conditional code for simulation 7/27/2020
                    If ddl4m.SelectedValue = 1 Then 'For Man
                        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                        ws.Cells("AQ60").Value = arrWDataVal1(0).ToString
                        ws.Cells("AY60").Value = arrWDataVal1(1).ToString
                    ElseIf ddl4m.SelectedValue = 2 Then 'For Machine
                        Dim arrWDataVal2() As String = arrWData(0).Split(",")
                        ws.Cells("AQ62").Value = arrWDataVal2(0).ToString
                        ws.Cells("AY62").Value = arrWDataVal2(1).ToString
                    ElseIf ddl4m.SelectedValue = 3 Then 'For Materials / Parts
                        Dim arrWDataVal3() As String = arrWData(0).Split(",")
                        ws.Cells("AQ64").Value = arrWDataVal3(0).ToString
                        ws.Cells("AY64").Value = arrWDataVal3(1).ToString
                    ElseIf ddl4m.SelectedValue = 3 Then 'For Method
                        Dim arrWDataVal4() As String = arrWData(0).Split(",")
                        ws.Cells("AQ66").Value = arrWDataVal4(0).ToString
                        ws.Cells("AY66").Value = arrWDataVal4(1).ToString
                    End If

                    ' for checking of the 4M which is the Cause and Prevention 7/27/2020

                End If

                Dim _ADData As String = DR("AdjustedRecordData").ToString
                If _ADData <> "" Then
                    Dim arrWData() As String = _ADData.Split("|")
                    If arrWData.Length = 3 Then
                        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                        ws.Cells("U39").Value = arrWDataVal1(0).ToString
                        ws.Cells("AA39").Value = arrWDataVal1(1).ToString
                        ws.Cells("AG39").Value = arrWDataVal1(2).ToString

                        Dim arrWDataVal2() As String = arrWData(1).Split(",")
                        ws.Cells("U40").Value = arrWDataVal2(0).ToString
                        ws.Cells("AA40").Value = arrWDataVal2(1).ToString
                        ws.Cells("AG40").Value = arrWDataVal2(2).ToString

                        Dim arrWDataVal3() As String = arrWData(2).Split(",")
                        ws.Cells("U41").Value = arrWDataVal3(0).ToString
                        ws.Cells("AA41").Value = arrWDataVal3(1).ToString
                        ws.Cells("AG41").Value = arrWDataVal3(2).ToString
                    End If
                End If

                'Temporary Disabled this item due to changes in the TEReport 5/02/2022

                ws.Cells("D25").Value = DR("ReqTestNoNG").ToString()

                'nath 2022
                ws.Cells("AS53").Value = DR("StopAddressX").ToString()
                ws.Cells("BA53").Value = DR("StopAddressY").ToString()
                ws.Cells("AS54").Value = DR("TEX").ToString()
                ws.Cells("BA54").Value = DR("TEY").ToString()
                ws.Cells("AS55").Value = DR("PDGLX").ToString()
                ws.Cells("BA55").Value = DR("PDGLY").ToString()
                ws.Cells("AR74").Value = DR("WaferMapAnswer").ToString()
                ws.Cells("BC74").Value = DR("WaferMapNOD").ToString()
                ws.Cells("K23").Value = DR("SocketBoard").ToString()
                'nath 2022

                'Details of T.E
                ws.Cells("D52").Value = DR("QAction").ToString() 'tbxQAction.Text

                ws.Cells("O29").Value = tbxCI_A19.Text
                ws.Cells("O30").Value = tbxCI_A3.Text
                ws.Cells("O31").Value = tbxCI_B4.Text
                ws.Cells("O32").Value = tbxCI_A5.Text
                ws.Cells("O33").Value = tbxCI_A6.Text
                ws.Cells("O34").Value = tbxCI_A7.Text

                ws.Cells("S27").Value = tbxCI_B1.Text
                ws.Cells("S28").Value = tbxCI_B2.Text

                ws.Cells("T29").Value = tbxCI_B19.Text
                ws.Cells("T30").Value = tbxCI_B3.Text
                ws.Cells("T31").Value = tbxCI_A4.Text
                ws.Cells("T32").Value = tbxCI_B5.Text
                ws.Cells("T33").Value = tbxCI_B6.Text
                ws.Cells("T34").Value = tbxCI_B7.Text

                ws.Cells("Y27").Value = tbxCI_C1.Text
                ws.Cells("Y28").Value = tbxCI_C2.Text
                ws.Cells("Y29").Value = tbxCI_C3.Text
                ws.Cells("Y30").Value = tbxCI_C4.Text
                ws.Cells("Y31").Value = tbxCI_C5.Text
                ws.Cells("Y32").Value = tbxCI_C6.Text
                ws.Cells("Y33").Value = tbxCI_C7.Text
                ws.Cells("Y35").Value = tbxCI_C8.Text

                ws.Cells("AH27").Value = tbxCI_D1.Text
                ws.Cells("AH28").Value = tbxCI_D2.Text
                ws.Cells("AH29").Value = tbxCI_D19.Text
                ws.Cells("AH30").Value = tbxCI_D3.Text
                ws.Cells("AH31").Value = tbxCI_D4.Text
                ws.Cells("AH32").Value = tbxCI_D5.Text
                ws.Cells("AH33").Value = tbxCI_D6.Text
                ws.Cells("AH34").Value = tbxCI_D7.Text
                ws.Cells("AH35").Value = tbxCI_D8.Text

                If DR("AccreditorRemarks").ToString <> "" Then

                    If DR("AccreditorRemarks").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("AT92").Value = DR("AccreditorRemarks").ToString
                Else

                    If DR("AccreditorRemarks_Max").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("AT92").Value = DR("AccreditorRemarks_Max").ToString
                End If

                ws.Cells("AB83").Value = DR("ChangePartsName1").ToString
                ws.Cells("AQ83").Value = DR("ChangePartsType1").ToString
                ws.Cells("BE83").Value = DR("ChangePartsQty1").ToString

                ws.Cells("AB84").Value = DR("ChangePartsName2").ToString
                ws.Cells("AQ84").Value = DR("ChangePartsType2").ToString
                ws.Cells("BE84").Value = DR("ChangePartsQty2").ToString

                ws.Cells("AB85").Value = DR("ChangePartsName3").ToString
                ws.Cells("AQ85").Value = DR("ChangePartsType3").ToString
                ws.Cells("BE85").Value = DR("ChangePartsQty3").ToString

                ws.Cells("AB86").Value = DR("ChangePartsName4").ToString
                ws.Cells("AQ86").Value = DR("ChangePartsType4").ToString
                ws.Cells("BE86").Value = DR("ChangePartsQty4").ToString

                'Temporary change the formula it should be the time when the GL Approves the request to TE Accept the request plus when it is on hold 2/5/2021

                Dim TStopTime As String = DR("TotalStopTime").ToString
                If TStopTime = "" Then
                    TStopTime = "0"
                End If
                ws.Cells("AS26").Value = DR("WaitingTime1").ToString
                ws.Cells("AS28").Value = DR("RepairTime1").ToString
                'Had to update the formula for the repair time and remove the time for the SOCKETPD ON HOLD BM requested 6-28-2021
                'Had to modify the rtTotal so that we could filter the old that doesn't SOCKETPD DATE 7-5-2021
                'Rey 2022

                Dim DCStartOfRepair As String = DR("StartOfRepair").ToString
                Dim DCEndOfRepair As String = DR("EndOfRepair").ToString
                Dim DCSKCTPDOnHoldDate As String = DR("SKCTPDOnHoldDate").ToString
                Dim DCSKCTPDReleaseDate As String = DR("SKCTPDReleaseDate").ToString

                'Rey 2022
                Try

                    ws.Cells("AQ30").Value = Decimal.Parse(DR("WaitingTime1").ToString) + Decimal.Parse(DR("RepairTime1").ToString)
                    ws.Cells("BB30").Value = DR("MonitoringTime1").ToString
                Catch ex As Exception

                End Try

                '==================================================================================================================

                ws.Cells("A92").Value = DR("RepairedByEnd").ToString
                ws.Cells("F92").Value = ddlOPClassification.SelectedItem.Text
                ws.Cells("K92").Value = Me.getProcCodes(DR("BMContentID").ToString, "TEContent", "BMContentID", "BMContent")
                ws.Cells("P92").Value = Me.getProcCodes(DR("BMCaseID").ToString, "TECase", "BMCaseID", "BMCase")
                ws.Cells("U92").Value = Me.getProcCodes(DR("BMUnitID").ToString, "BMTEUnit", "BMTEUnitID", "BMTEUnit")
                ws.Cells("Z92").Value = Me.getProcCodes(DR("BMPointID").ToString, "TEPoint", "BMPointID", "BMPoint")
                ws.Cells("AE92").Value = Me.getProcCodes(DR("BMWorkContentID").ToString, "TEWorkContent", "BMWorkContentID", "BMWorkContent")
                ws.Cells("AJ92").Value = Me.getProcCodes(DR("BMCauseID").ToString, "TECause ", "BMCauseID", "BMCause")
                ws.Cells("AO92").Value = Me.getProcCodes(DR("PrevMeasureID").ToString, "TEPREVMeasure", "PREVMeasureID", "PREVMeasure")

                ws.Cells("AL65").Value = DR("AcredINSPN").ToString

                'Treatment

                'Add On Data on WorkDetails rev 11/11/2021
                ws.Cells("AF81").Value = DR("WDSetupQty").ToString
                ws.Cells("AR81").Value = DR("WDWIPQty").ToString
                ws.Cells("BD81").Value = DR("WDBoxBoardQty").ToString

                'Add On Data on EDS-CSP Data rev 11/11/2021
                If Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP" Then
                    ws.Cells("K25").Value = DR("ProbeRingBefore").ToString
                    ws.Cells("R25").Value = DR("ProbeRingAfter").ToString
                    ws.Cells("Y25").Value = DR("IronPlateBefore").ToString
                    ws.Cells("AF25").Value = DR("IronPlateAfter").ToString
                    ws.Cells("AC15").Value = DR("EDSTotalDutNG").ToString
                    ws.Cells("AI15").Value = DR("EDSTotalDutCOUNT").ToString
                Else
                End If

                Dim _QCData_QC As String = DR("QcJudgement").ToString
                'The revised EDS template has no memory-device judgment row.
                'Keep the saved QcJudgement data intact; do not print orphan PD/TE values.
                If Not updatedTemplate AndAlso _QCData_QC <> "" Then
                    Dim arrQCData() As String = _QCData_QC.Split("|")

                    Dim arrQCDataVal6() As String = arrQCData(0).Split(",")
                    If (arrQCDataVal6(1) = "Pass" Or arrQCDataVal6(1) = "Yes") And arrQCDataVal6(1) <> "" And arrQCDataVal6(1) <> "0" Then
                        ws.Cells("AE72").Value = "Yes"
                    Else
                        ws.Cells("AE72").Value = "N/A"
                    End If
                    If (arrQCDataVal6(0) = "Pass" Or arrQCDataVal6(0) = "Yes") And arrQCDataVal6(0) <> "" And arrQCDataVal6(0) <> "0" Then
                        ws.Cells("AC72").Value = "Yes"
                    Else
                        ws.Cells("AC72").Value = "N/A"
                    End If
                End If
                Dim _QCData As String = DR("QualityCheckData").ToString
                If _QCData <> "" Then
                    Dim arrQCData() As String = _QCData.Split("|")
                    'Change Length from 14 to 15 an update for the changes made in the TEReport rev 5/02/2022
                    If arrQCData.Length = 14 Or arrQCData.Length = 15 Or arrQCData.Length = 16 Then

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                        If (arrQCDataVal1(1) = "Pass" Or arrQCDataVal1(1) = "Yes") And arrQCDataVal1(1) <> "" And arrQCDataVal1(1) <> "0" Then
                            ws.Cells("AE60").Value = "Yes"
                        Else
                            ws.Cells("AE60").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                        If (arrQCDataVal2(1) = "Pass" Or arrQCDataVal2(1) = "Yes") And arrQCDataVal2(1) <> "" And arrQCDataVal2(1) <> "0" Then
                            ws.Cells("AE61").Value = "Yes"
                        Else
                            ws.Cells("AE61").Value = "N/A"
                        End If
                        If (arrQCDataVal2(0) = "Pass" Or arrQCDataVal2(0) = "Yes") And arrQCDataVal2(0) <> "" And arrQCDataVal2(0) <> "0" Then
                            ws.Cells("AC61").Value = "Yes"
                        Else
                            ws.Cells("AC61").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                        If (arrQCDataVal3(1) = "Pass" Or arrQCDataVal3(1) = "Yes") And arrQCDataVal3(1) <> "" And arrQCDataVal3(1) <> "0" Then
                            ws.Cells("AE62").Value = "Yes"
                        Else
                            ws.Cells("AE62").Value = "N/A"
                        End If
                        If (arrQCDataVal3(0) = "Pass" Or arrQCDataVal3(0) = "Yes") And arrQCDataVal3(0) <> "" And arrQCDataVal3(0) <> "0" Then
                            ws.Cells("AC62").Value = "Yes"
                        Else
                            ws.Cells("AC62").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                        If (arrQCDataVal4(1) = "Pass" Or arrQCDataVal4(1) = "Yes") And arrQCDataVal4(1) <> "" And arrQCDataVal4(1) <> "0" Then
                            ws.Cells("AE63").Value = "Yes"
                        Else
                            ws.Cells("AE63").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                        If (arrQCDataVal5(1) = "Pass" Or arrQCDataVal5(1) = "Yes") And arrQCDataVal5(1) <> "" And arrQCDataVal5(1) <> "0" Then
                            ws.Cells("AE74").Value = "Yes"
                        Else
                            ws.Cells("AE74").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                        If (arrQCDataVal7(1) = "Pass" Or arrQCDataVal7(1) = "Yes") And arrQCDataVal7(1) <> "" And arrQCDataVal7(1) <> "0" Then
                            ws.Cells("AE65").Value = "Yes"
                        Else
                            ws.Cells("AE65").Value = "N/A"
                        End If
                        If (arrQCDataVal7(0) = "Pass" Or arrQCDataVal7(0) = "Yes") And arrQCDataVal7(0) <> "" And arrQCDataVal7(0) <> "0" Then
                            ws.Cells("AC65").Value = "Yes"
                        Else
                            ws.Cells("AC65").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal9() As String = arrQCData(8).Split(",")
                        If (arrQCDataVal9(1) = "Pass" Or arrQCDataVal9(1) = "Yes") And arrQCDataVal9(1) <> "" And arrQCDataVal9(1) <> "0" Then
                            ws.Cells("AE66").Value = "Yes"
                        Else
                            ws.Cells("AE66").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal10() As String = arrQCData(9).Split(",")
                        If (arrQCDataVal10(1) = "Pass" Or arrQCDataVal10(1) = "Yes") And arrQCDataVal10(1) <> "" And arrQCDataVal10(1) <> "0" Then
                            ws.Cells("AE67").Value = "Yes"
                        Else
                            ws.Cells("AE67").Value = "N/A"
                        End If
                        If (arrQCDataVal10(0) = "Pass" Or arrQCDataVal10(0) = "Yes") And arrQCDataVal10(0) <> "" And arrQCDataVal10(0) <> "0" Then
                            ws.Cells("AC67").Value = "Yes"
                        Else
                            ws.Cells("AC67").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal11() As String = arrQCData(10).Split(",")
                        If (arrQCDataVal11(1) = "Pass" Or arrQCDataVal11(1) = "Yes") And arrQCDataVal11(1) <> "" And arrQCDataVal11(1) <> "0" Then
                            ws.Cells("AE68").Value = "Yes"
                        Else
                            ws.Cells("AE68").Value = "N/A"
                        End If
                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal12() As String = arrQCData(11).Split(",")
                        If (arrQCDataVal12(1) = "Pass" Or arrQCDataVal12(1) = "Yes") And arrQCDataVal12(1) <> "" And arrQCDataVal12(1) <> "0" Then
                            ws.Cells("AE69").Value = "Yes"
                        Else
                            ws.Cells("AE69").Value = "N/A"
                        End If
                        If (arrQCDataVal12(0) = "Pass" Or arrQCDataVal12(0) = "Yes") And arrQCDataVal12(0) <> "" And arrQCDataVal12(0) <> "0" Then
                            ws.Cells("AC69").Value = "Yes"
                        Else
                            ws.Cells("AC69").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal14() As String = arrQCData(12).Split(",")
                        If (arrQCDataVal14(1) = "Pass" Or arrQCDataVal14(1) = "Yes") And arrQCDataVal14(1) <> "" And arrQCDataVal14(1) <> "0" Then
                            ws.Cells("AE70").Value = "Yes"
                        Else
                            ws.Cells("AE70").Value = "N/A"
                        End If
                        If (arrQCDataVal14(0) = "Pass" Or arrQCDataVal14(0) = "Yes") And arrQCDataVal14(0) <> "" And arrQCDataVal14(0) <> "0" Then
                            ws.Cells("AC70").Value = "Yes"
                        Else
                            ws.Cells("AC70").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        Dim arrQCDataVal15() As String = arrQCData(15).Split(",")
                        If (arrQCDataVal15(1) = "Pass" Or arrQCDataVal15(1) = "Yes") And arrQCDataVal15(1) <> "" And arrQCDataVal15(1) <> "0" Then
                            ws.Cells("AE71").Value = "Yes"
                        Else
                            ws.Cells("AE71").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        Dim arrQCDataVal16() As String = arrQCData(15).Split(",")
                        If (arrQCDataVal16(1) = "Pass" Or arrQCDataVal16(1) = "Yes") And arrQCDataVal16(1) <> "" And arrQCDataVal16(1) <> "0" Then
                            ws.Cells("AE74").Value = "Yes"
                        Else
                            ws.Cells("AE74").Value = "N/A"
                        End If

                        If (arrQCDataVal16(0) <> "") Or (arrQCDataVal16(0) <> "0") Then
                            manualFields.Cells(If(updatedTemplate, "B11", "M75")).Value = arrQCDataVal16(0).ToString
                        End If

                    Else

                        '''''''''''''''''''''Is this occurred in ALL DUT or channel during low

                        ''''''''''''''''''''Confirm device name, lot slip vs. OIS?

                        '''''''''''''''''''''Confirm program name load vs. OIS?

                        '''''''''''''''''''''''A-Disk Used? / System Version Check

                        '''''''''''''''''''''Need to conduct repeat accuracy check in burned chip mode n=10pcsx10times

                        ''''''''''''''''''''''Lot Monitoring (Bunrui/ mix check) 10 pcs. Min

                        '''''''''''''''''''''External Accessories Connected/Power On address set

                        '''''''''''''''''''''''Last test no.check ( Test no.

                        ''''''''''''''''''''''TELEKO check with evidence(m/c print-out or picture).

                        ''''''''''''''''''''''Tester Boards History Up-dated? (if boards was changed)

                        '''''''''''''''''''''''Tester Network Connection?  (is it properly connect?)

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                        If (arrQCDataVal1(1) = "Pass" Or arrQCDataVal1(1) = "Yes") And arrQCDataVal1(1) <> "" And arrQCDataVal1(1) <> "0" Then
                            ws.Cells("AE60").Value = "Yes"
                        Else
                            ws.Cells("AE60").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                        If (arrQCDataVal2(1) = "Pass" Or arrQCDataVal2(1) = "Yes") And arrQCDataVal2(1) <> "" And arrQCDataVal2(1) <> "0" Then
                            ws.Cells("AE61").Value = "Yes"
                        Else
                            ws.Cells("AE61").Value = "N/A"
                        End If
                        If (arrQCDataVal2(0) = "Pass" Or arrQCDataVal2(0) = "Yes") And arrQCDataVal2(0) <> "" And arrQCDataVal2(0) <> "0" Then
                            ws.Cells("AC61").Value = "Yes"
                        Else
                            ws.Cells("AC61").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                        If (arrQCDataVal3(1) = "Pass" Or arrQCDataVal3(1) = "Yes") And arrQCDataVal3(1) <> "" And arrQCDataVal3(1) <> "0" Then
                            ws.Cells("AE62").Value = "Yes"
                        Else
                            ws.Cells("AE62").Value = "N/A"
                        End If
                        If (arrQCDataVal3(0) = "Pass" Or arrQCDataVal3(0) = "Yes") And arrQCDataVal3(0) <> "" And arrQCDataVal3(0) <> "0" Then
                            ws.Cells("AC62").Value = "Yes"
                        Else
                            ws.Cells("AC62").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                        If (arrQCDataVal4(1) = "Pass" Or arrQCDataVal4(1) = "Yes") And arrQCDataVal4(1) <> "" And arrQCDataVal4(1) <> "0" Then
                            ws.Cells("AE63").Value = "Yes"
                        Else
                            ws.Cells("AE63").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                        If (arrQCDataVal5(1) = "Pass" Or arrQCDataVal5(1) = "Yes") And arrQCDataVal5(1) <> "" And arrQCDataVal5(1) <> "0" Then
                            ws.Cells("AE74").Value = "Yes"
                        Else
                            ws.Cells("AE74").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                        If (arrQCDataVal7(1) = "Pass" Or arrQCDataVal7(1) = "Yes") And arrQCDataVal7(1) <> "" And arrQCDataVal7(1) <> "0" Then
                            ws.Cells("AE65").Value = "Yes"
                        Else
                            ws.Cells("AE65").Value = "N/A"
                        End If
                        If (arrQCDataVal7(0) = "Pass" Or arrQCDataVal7(0) = "Yes") And arrQCDataVal7(0) <> "" And arrQCDataVal7(0) <> "0" Then
                            ws.Cells("AC65").Value = "Yes"
                        Else
                            ws.Cells("AC65").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal9() As String = arrQCData(8).Split(",")
                        If (arrQCDataVal9(1) = "Pass" Or arrQCDataVal9(1) = "Yes") And arrQCDataVal9(1) <> "" And arrQCDataVal9(1) <> "0" Then
                            ws.Cells("AE66").Value = "Yes"
                        Else
                            ws.Cells("AE66").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal10() As String = arrQCData(9).Split(",")
                        If (arrQCDataVal10(1) = "Pass" Or arrQCDataVal10(1) = "Yes") And arrQCDataVal10(1) <> "" And arrQCDataVal10(1) <> "0" Then
                            ws.Cells("AE67").Value = "Yes"
                        Else
                            ws.Cells("AE67").Value = "N/A"
                        End If
                        If (arrQCDataVal10(0) = "Pass" Or arrQCDataVal10(0) = "Yes") And arrQCDataVal10(0) <> "" And arrQCDataVal10(0) <> "0" Then
                            ws.Cells("AC67").Value = "Yes"
                        Else
                            ws.Cells("AC67").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal11() As String = arrQCData(10).Split(",")
                        If (arrQCDataVal11(1) = "Pass" Or arrQCDataVal11(1) = "Yes") And arrQCDataVal11(1) <> "" And arrQCDataVal11(1) <> "0" Then
                            ws.Cells("AE68").Value = "Yes"
                        Else
                            ws.Cells("AE68").Value = "N/A"
                        End If
                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal12() As String = arrQCData(11).Split(",")
                        If (arrQCDataVal12(1) = "Pass" Or arrQCDataVal12(1) = "Yes") And arrQCDataVal12(1) <> "" And arrQCDataVal12(1) <> "0" Then
                            ws.Cells("AE69").Value = "Yes"
                        Else
                            ws.Cells("AE69").Value = "N/A"
                        End If
                        If (arrQCDataVal12(0) = "Pass" Or arrQCDataVal12(0) = "Yes") And arrQCDataVal12(0) <> "" And arrQCDataVal12(0) <> "0" Then
                            ws.Cells("AC69").Value = "Yes"
                        Else
                            ws.Cells("AC69").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal14() As String = arrQCData(12).Split(",")
                        If (arrQCDataVal14(1) = "Pass" Or arrQCDataVal14(1) = "Yes") And arrQCDataVal14(1) <> "" And arrQCDataVal14(1) <> "0" Then
                            ws.Cells("AE70").Value = "Yes"
                        Else
                            ws.Cells("AE70").Value = "N/A"
                        End If
                        If (arrQCDataVal14(0) = "Pass" Or arrQCDataVal14(0) = "Yes") And arrQCDataVal14(0) <> "" And arrQCDataVal14(0) <> "0" Then
                            ws.Cells("AC70").Value = "Yes"
                        Else
                            ws.Cells("AC70").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        Dim arrQCDataVal15() As String = arrQCData(13).Split(",")
                        If (arrQCDataVal15(1) = "Pass" Or arrQCDataVal15(1) = "Yes") And arrQCDataVal15(1) <> "" And arrQCDataVal15(1) <> "0" Then
                            ws.Cells("AE71").Value = "Yes"
                        Else
                            ws.Cells("AE71").Value = "N/A"
                        End If

                    End If
                End If
                manualFields.Cells(If(updatedTemplate, "B12", "M76")).Value = DR("OverDriveBefore").ToString
                manualFields.Cells(If(updatedTemplate, "B13", "V76")).Value = DR("OverDriveAFter").ToString

                manualFields.Cells(If(updatedTemplate, "B4", "N61")).Value = DR("LotSlipvsOIS").ToString
                manualFields.Cells(If(updatedTemplate, "B5", "N62")).Value = DR("LoadOIS").ToString
                manualFields.Cells(If(updatedTemplate, "B6", "Y62")).Value = DR("LoadTestFlow").ToString
                manualFields.Cells(If(updatedTemplate, "B7", "O63")).Value = DR("FTADisk").ToString
                '    ' ws.Cells("T65").Value = DR("ExternalAccessories").ToString
                '    ' ws.Cells("AA65").Value = DR("ExternalAccessories_B").ToString

                If ((tbxExternalAccessories_B.Text.Contains("N/A")) Or (tbxExternalAccessories_B.Text = "")) And (tbxExternalAccessories.Text <> "") Then
                    manualFields.Cells(If(updatedTemplate, "B8", "S65")).Value = ""
                    manualFields.Cells(If(updatedTemplate, "B8", "S65")).Value = DR("ExternalAccessories").ToString
                Else
                    manualFields.Cells(If(updatedTemplate, "B9", "X65")).Value = ""
                    manualFields.Cells(If(updatedTemplate, "B9", "X65")).Value = DR("ExternalAccessories_B").ToString
                End If

                manualFields.Cells(If(updatedTemplate, "B10", "L66")).Value = DR("LastTestNoCheck").ToString

                manualFields.Cells(If(updatedTemplate, "B14", "K78")).Value = DR("BoxChangedfrom").ToString
                manualFields.Cells(If(updatedTemplate, "B15", "S78")).Value = DR("BoxChangedTo").ToString

                manualFields.Cells(If(updatedTemplate, "B16", "L79")).Value = DR("TesterChangeFrom").ToString
                manualFields.Cells(If(updatedTemplate, "B17", "U79")).Value = DR("TesterChangeTo").ToString

                manualFields.Cells(If(updatedTemplate, "B18", "P84")).Value = DR("QItemsNoIC").ToString

                If DR("QItemsYN1").ToString = "Yes" Then
                    ws.Cells("V81").Value = DR("QItemsYN1").ToString
                Else
                    ws.Cells("V81").Value = "N/A"
                End If

                If DR("QItemsYN2").ToString = "Yes" Then
                    ws.Cells("V82").Value = DR("QItemsYN2").ToString
                Else
                    ws.Cells("V82").Value = "N/A"
                End If

                If DR("QItemsYN3").ToString = "Yes" Then
                    ws.Cells("V83").Value = DR("QItemsYN3").ToString
                Else
                    ws.Cells("V83").Value = "N/A"
                End If

                If DR("QItemsYN4").ToString = "Yes" Then
                    ws.Cells("V84").Value = DR("QItemsYN4").ToString
                Else
                    ws.Cells("V84").Value = "N/A"
                End If

                If DR("QItemsYN5").ToString = "Yes" Then
                    ws.Cells("V85").Value = DR("QItemsYN5").ToString
                Else
                    ws.Cells("V85").Value = "N/A"
                End If
                
                'Use the saved Pin/Probe request and checker, not the exporting user's account.
                If updatedTemplate AndAlso Me.txtReqProc.Text = "EDS" Then
                    Dim probeRequest As String = DR("Probe").ToString()
                    Dim probeChecker As String = DR("ProbeGL").ToString()
                    ws.Cells("C86").Value = "Pin/Probe mark check request: Checked by: " & probeChecker
                    ws.Cells("C86").Style.ShrinkToFit = True
                    ws.Cells("V86").Value = If(probeRequest = "0", String.Empty, probeRequest)
                End If

                If updatedTemplate Then
                    'Do not center individual cells inside the revised merged checklist label.
                    ws.Cells("C60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Left
                End If

                If Not updatedTemplate Then ws.Cells("H60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("H61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("H62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                If Not updatedTemplate Then ws.Cells("K60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("K61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("K62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                If Not updatedTemplate Then ws.Cells("N60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("N61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("N62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                If Not updatedTemplate Then ws.Cells("Q60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("Q61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("Q62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                If Not updatedTemplate Then ws.Cells("T60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("T61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("T62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                If Not updatedTemplate Then ws.Cells("W60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("W61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("W62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                If Not updatedTemplate Then ws.Cells("Y60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("Y61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("Y62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                If Not updatedTemplate Then ws.Cells("AB60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("AB61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                If Not updatedTemplate Then ws.Cells("AB62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                '    'If DR("AcredBMPointID").ToString <> DR("BMPointID").ToString Then
                '    '    ws.Cells(72, 16).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '    '    ws.Cells("AE69").Value = Me.getProcCodes(DR("AcredBMPointID").ToString, "BMPoint", "BMPointID", "BMPoint")
                '    'End If

                '    'If DR("AcredPREVMeasureID").ToString <> DR("PrevMeasureID").ToString Then
                '    '    ws.Cells(72, 25).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '    '    ws.Cells("Y74").Value = Me.getProcCodes(DR("AcredPREVMeasureID").ToString, "PREVMeasure", "PREVMeasureID", "PREVMeasure")
                '    'End If

                'Total Waiting Time/Stop Time

                ws = If(updatedTemplate, wb.Worksheets("Work Details"), wb.Worksheets(1))
                If updatedTemplate Then
                    'Match the other visible EDS BM pages: one portrait A4 Work Details page.
                    ws.PrintOptions.PaperType = PaperType.A4
                    ws.PrintOptions.Portrait = True
                    ws.PrintOptions.FitToPage = True
                    ws.PrintOptions.FitWorksheetWidthToPages = 1
                    ws.PrintOptions.FitWorksheetHeightToPages = 1
                End If
                Try

                    ws.Cells("B2").Value = tbxWD1.Text
                    ws.Cells("Q3").Value = tbxWDate1.Text & " " & tbxTime1.Text 'P3 & P7
                    ws.Cells("Q7").Value = tbxDate1End.Text & " " & tbxTime1End.Text
                    ws.Cells("P2").Value = tbxWAcc1.Text

                    ws.Cells("B11").Value = tbxWD2.Text
                    ws.Cells("Q12").Value = tbxWDate2.Text & " " & tbxTime2.Text 'P12 & P16
                    ws.Cells("Q16").Value = tbxDate2End.Text & " " & tbxTime2End.Text
                    ws.Cells("P11").Value = tbxWAcc2.Text

                    ws.Cells("B20").Value = tbxWD3.Text
                    ws.Cells("Q21").Value = tbxWDate3.Text & " " & tbxTime3.Text 'P21 & P25
                    ws.Cells("Q25").Value = tbxDate3End.Text & " " & tbxTime3End.Text
                    ws.Cells("P20").Value = tbxWAcc3.Text

                    ws.Cells("B29").Value = tbxWD4.Text
                    ws.Cells("Q30").Value = tbxWDate4.Text & " " & tbxTime4.Text 'P30 & P34
                    ws.Cells("Q34").Value = tbxDate4End.Text & " " & tbxTime4End.Text
                    ws.Cells("P29").Value = tbxWAcc4.Text

                    ws.Cells("B38").Value = tbxWD5.Text
                    ws.Cells("Q39").Value = tbxWDate5.Text & " " & tbxTime5.Text 'P39 & P43
                    ws.Cells("Q43").Value = tbxDate5End.Text & " " & tbxTime5End.Text
                    ws.Cells("P38").Value = tbxWAcc5.Text

                    ws.Cells("B47").Value = tbxWD6.Text
                    ws.Cells("Q48").Value = tbxWDate6.Text & " " & tbxTime6.Text 'P48 & P52
                    ws.Cells("Q52").Value = tbxDate6End.Text & " " & tbxTime6End.Text
                    ws.Cells("P47").Value = tbxWAcc6.Text

                    ws.Cells("B56").Value = tbxWD7.Text
                    ws.Cells("Q57").Value = tbxWDate7.Text & " " & tbxTime7.Text 'P57 & P61
                    ws.Cells("Q61").Value = tbxDate7End.Text & " " & tbxTime7End.Text
                    ws.Cells("P56").Value = tbxWAcc7.Text

                    ws.Cells("B65").Value = tbxWD8.Text
                    ws.Cells("Q66").Value = tbxWDate8.Text & " " & tbxTime8.Text 'P66 & P70
                    ws.Cells("Q70").Value = tbxDate8End.Text & " " & tbxTime8End.Text
                    ws.Cells("P65").Value = tbxWAcc8.Text

                    ws.Cells("B74").Value = tbxWD9.Text
                    ws.Cells("Q75").Value = tbxWDate9.Text & " " & tbxTime9.Text 'P75 & P79
                    ws.Cells("Q79").Value = tbxDate9End.Text & " " & tbxTime9End.Text
                    ws.Cells("P74").Value = tbxWAcc9.Text

                    ws.Cells("B83").Value = tbxWD10.Text
                    ws.Cells("Q84").Value = tbxWDate10.Text & " " & tbxTime10.Text 'P84 & P88
                    ws.Cells("Q88").Value = tbxDate10End.Text & " " & tbxTime10End.Text
                    ws.Cells("P83").Value = tbxWAcc10.Text
                Catch ex As Exception

                End Try
                ws = wb.Worksheets(3)
                'The revised EDS/FT templates have a title row above the column headers.
                Try

                    ws.Cells(If(updatedTemplate, "A3", "A2")).Value = DR("ExternalAccessories").ToString
                    ws.Cells(If(updatedTemplate, "B3", "B2")).Value = DR("ExternalAccessories_B").ToString

                    Dim arrCPData1() As String = DR("ExternalAccessoriesData").ToString.Split("|")
                    If arrCPData1.Length <> 0 Then

                        Dim arrCPDataVal2() As String = arrCPData1(0).Split(",")
                        If arrCPDataVal2.Length <> 0 Then
                            ws.Cells(If(updatedTemplate, "A4", "A3")).Value = arrCPDataVal2(0)
                            ws.Cells(If(updatedTemplate, "B4", "B3")).Value = arrCPDataVal2(1)
                        End If

                        Dim arrCPDataVal3() As String = arrCPData1(1).Split(",")
                        If arrCPDataVal3.Length <> 0 Then
                            ws.Cells(If(updatedTemplate, "A5", "A4")).Value = arrCPDataVal3(0)
                            ws.Cells(If(updatedTemplate, "B5", "B4")).Value = arrCPDataVal3(1)
                        End If

                        Dim arrCPDataVal4() As String = arrCPData1(2).Split(",")
                        If arrCPDataVal4.Length <> 0 Then
                            ws.Cells(If(updatedTemplate, "A6", "A5")).Value = arrCPDataVal4(0)
                            ws.Cells(If(updatedTemplate, "B6", "B5")).Value = arrCPDataVal4(1)
                        End If

                        Dim arrCPDataVa5() As String = arrCPData1(3).Split(",")
                        If arrCPDataVal4.Length <> 0 Then
                            ws.Cells(If(updatedTemplate, "A7", "A6")).Value = arrCPDataVa5(0)
                            ws.Cells(If(updatedTemplate, "B7", "B6")).Value = arrCPDataVa5(1)
                        End If

                    End If

                    Dim arr() As String = DR("QualityCheckData").ToString.Split("|")
                    If arr.Length <> 0 Then
                        Dim arrCPDataVal7() As String = arr(6).Split(",")
                        ws.Cells(If(updatedTemplate, "C3", "C2")).Value = arrCPDataVal7(0)
                        ws.Cells(If(updatedTemplate, "D3", "D2")).Value = arrCPDataVal7(1)
                    End If

                Catch ex As Exception

                End Try

                ConfigureBMAccessoriesPrint(ws, updatedTemplate)

                Dim response As HttpResponse = Me.Response
                If isPdf = True Then
                    wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".pdf", New GemBox.Spreadsheet.PdfSaveOptions() With {.SelectionType = SelectionType.EntireFile})
                Else
                    wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".xlsx")
                End If
            Loop

    End Sub
End Class
