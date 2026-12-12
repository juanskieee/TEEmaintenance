
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE
    Private Sub BMPrint(bmID As String, isPdf As Boolean)
        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")

        ' Dim targetTemplate As String = "TETemplate.xlsx"
        Dim targetTemplate As String = String.Empty

        If Me.txtReqProc.Text = "EDS" Then
            targetTemplate = "EDS-CSPTemplate.xlsx"
        Else
            targetTemplate = "TETemplate.xlsx"
        End If

        Dim wb As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/" & targetTemplate))
        Dim ws As ExcelWorksheet = wb.Worksheets(0)


        Dim TemplatePath As String = Server.MapPath("~/Images/Pictures/")
        Dim Filename As String = ""

        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT top 1 * FROM ViewTEData_Test Where bmID ='" & lblbmID.Text & "'"
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Dim pathToResources As String = TemplatePath

        'nath 2022
        If Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP" Then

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
                'ws.Cells("AD2").Value = DR("AQI").ToString
                ''ws.Cells("AJ2").Value = DR("PMAndon").ToString
                'ws.Cells("AJ2").Value = DR("Andon").ToString
                'ws.Cells("AP2").Value = DR("GLAndon2").ToString
                'ws.Cells("AJ4").Value = DR("GLConfirmOPReqBy").ToString


                'ws.Cells("AG7").Value = DR("OccurrenceDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AM7").Value = DR("GLConfirmOPReqDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AR7").Value = DR("PMConfirmGLOPReqDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AW7").Value = DR("GLRepairConfirmation").ToString.Split(" ").ToArray().First
                'ws.Cells("BD7").Value = DR("EndBM").ToString.Split(" ").ToArray().First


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
                    ' ws.Cells("G10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "2" Then 'Before PM
                    ws.Cells("G10").Value = "2. PM"
                    ' ws.Cells("L10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "3" Then 'Before CM
                    ws.Cells("G10").Value = "3. CM"
                    ' ws.Cells("Q10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "4" Then ' Before Set-up/TC
                    ws.Cells("G10").Value = "4. SET-UP"
                    'ws.Cells("V10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "5" Then 'Before Pre-Process
                    ws.Cells("G10").Value = "5. Pre-Process"
                    ' ws.Cells("AA10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "6" Or DR("PMCategoryID").ToString = "7" Then  'Others Others
                    ws.Cells("G10").Value = "6. Others"
                    ' ws.Cells("AF10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If

                '"✔"

                If DR("Setup").ToString = "Newly Set-up" Then
                    ws.Cells("S13").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/one.png"), "S13", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Lot Change only" Then
                    ws.Cells("S14").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/two.png"), "S14", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Device changed only" Then
                    ws.Cells("AA13").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/three.png"), "AA13", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Others" Then
                    ws.Cells("AA14").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/four.png"), "AA14", 14, 14, LengthUnit.Pixel)
                End If '

                'Temporary remove due to wrong print out of the 4M circle 6-29-2020
                'If txt4M_PM.Text = "Machine" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/MC.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'ElseIf txt4M_PM.Text = "MAN" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Man.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'Else
                '    ws.Pictures.Add(Server.MapPath("~/images/Others.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'End If

                '4M BM Print out Circle Selection update 6-29-2020
                'If ddl4m.SelectedValue = "1" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Man.png"), "AP37", 2.17, 0.19, LengthUnit.Inch)
                'ElseIf ddl4m.SelectedValue = "2" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/MC.png"), "AP37", 2.17, 0.19, LengthUnit.Inch)
                'Else
                '    ws.Pictures.Add(Server.MapPath("~/images/Others.png"), "AP37", 2.17, 0.19, LengthUnit.Inch)
                'End If



                'Updated due for the Lot selection of the  BMPrint 7/27/2020
                If DR("OPPosition").ToString = "Start of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "Y16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AI16", 14, 14, LengthUnit.Pixel)
                ElseIf DR("OPPosition").ToString = "Middle of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "Y16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AI16", 14, 14, LengthUnit.Pixel)
                ElseIf DR("OPPosition").ToString = "End of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "Y16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AI16", 14, 14, LengthUnit.Pixel)
                End If


                'If DR("OPRemarks").ToString = "Stable NG" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G19", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("OPRemarks").ToString = "Unstable Testing" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G19", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("OPRemarks").ToString = "Re-occurrence" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G19", 14, 14, LengthUnit.Pixel)
                'End If

                ws.Cells("G17").Value = DR("OPRemarks").ToString

                'If DR("Designation").ToString = "Urgent" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/one.png"), "I22", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("Designation").ToString = "Delay" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/two.png"), "N22", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("Designation").ToString = "Normal" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/three.png"), "S22", 14, 14, LengthUnit.Pixel)
                'End If

                ws.Cells("I22").Value = DR("Designation").ToString

                If DR("MCStatus").ToString = "On-Stop" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AK17", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AK22", 14, 14, LengthUnit.Pixel)
                ElseIf DR("MCStatus").ToString = "Operational" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AK17", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AK22", 14, 14, LengthUnit.Pixel)
                End If

                If DR("TestFlow").ToString = "OS" Then
                    ws.Pictures.Add(Server.MapPath("~/images/OS.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A1" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A1.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A2" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A2.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A3" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A3.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A4" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A4.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A8" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A8.png"), "X17", 178.16, 19, LengthUnit.Pixel)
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
                ws.Cells("K16").Value = DR("BinCat").ToString

                ws.Cells("BD12").Value = DR("TesterNo").ToString
                ws.Cells("AW12").Value = DR("MCNo").ToString
                ws.Cells("AQ12").Value = DR("CellLine").ToString
                ws.Cells("AS16").Value = DR("DeviceName").ToString
                ws.Cells("Z20").Value = DR("PKGName").ToString
                ws.Cells("AS18").Value = DR("LOTNo").ToString

                ws.Cells("AA18").Value = DR("DUT").ToString
                ws.Cells("V19").Value = DR("BoxNo").ToString
                ws.Cells("AG19").Value = DR("SubDUT").ToString
                ws.Cells("Z21").Value = DR("Freq").ToString

                ws.Cells("R24").Value = DR("ProbeRingBefore").ToString
                ws.Cells("AE24").Value = DR("ProbeRingAfter").ToString
                ws.Cells("R25").Value = DR("IronPlateBefore").ToString
                ws.Cells("AE25").Value = DR("IronPlateAfter").ToString
                ws.Cells("Y4").Value = DR("RequestedBy").ToString 'OP ID No.
                'ws.Cells("AG4").Style.WrapText = True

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
                    ws.Cells("AK4").Value = DR("PMConfirmGLOPReqBy").ToString() & ", " & DR("RepairedByEnd").ToString()
                End If

                'Temporary remove due to adjustment with the TEReport rev 05/04/2022
                'ws.Cells("AI75").Value = tbxTEJudgment.Text 'CurrentTE ID No. rev 12/4/2020

                ws.Cells("AQ4").Value = DR("GLRepairConfirmationBy").ToString 'GL ID No.
                ws.Cells("BC4").Value = DR("SectCommentBy").ToString 'PM ID No.
                ws.Cells("AW4").Value = DR("EndBMBy").ToString 'PM ID No.
                'ws.Cells("BC62").Value = DR("EndBMBy").ToString 'PM ID No.


                ws.Cells("AB55").Value = DR("MittomonaiClaim").ToString

                'If ddlMittomonaiClaim.SelectedValue = "Yes" Then
                '    ws.Cells("AB55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf ddlMittomonaiClaim.SelectedValue = "No" Then
                '    ws.Cells("AD55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf ddlMittomonaiClaim.SelectedValue = "Not Applicable" Then
                '    ws.Cells("AF55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'End If

                If DR("MCStatus").ToString = "" Then
                ElseIf DR("MCStatus").ToString = "Stop" Then
                    'ws.Cells("AQ16").Style.Font.Weight = ExcelFont.BoldWeight
                    ws.Cells("AQ16").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("MCStatus").ToString = "Running" Then
                    'ws.Cells("AZ16").Style.Font.Weight = ExcelFont.BoldWeight
                    ws.Cells("AZ16").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If


                Dim arrDT As String() = DR("OccurrenceDate").ToString().Split(" ").ToArray()

                'ws.Cells("AS18").Value = arrDT(1) & " " & arrDT(2) 'Time Requested
                'ws.Cells("AS20").Value = DR("StartOfRepair").ToString 'TE Request Time
                '  ws.Cells("AS24").Value = DR("StartOfRepair").ToString 'Time Ended
                ws.Cells("AS24").Value = DR("EndOfRepair").ToString 'Time Ended

                'ws.Cells("K13").Value = DR("RequestItem").ToString
                ws.Cells("AS20").Value = DR("OccurrenceDate").ToString()
                ws.Cells("AS22").Value = DR("StartOfRepair").ToString 'Time Ended

                'ws.Cells("K15").Value = DR("RequestContent").ToString
                'ws.Cells("E23").Value = DR("ConditionAfterAdj").ToString & " " & DR("ConditionAfterAdjMin").ToString & "/" & DR("ConditionAfterAdjMax").ToString
                'ws.Cells("AC17").Value = DR("AQI").ToString

                ws.Cells("AO38").Value = DR("Why1")
                ws.Cells("AO41").Value = DR("Why2")
                ws.Cells("AO44").Value = DR("Why3")
                ws.Cells("AO47").Value = DR("Why5")
                'ws.Cells("E34").Value = DR("Why3")
                'ws.Cells("E37").Value = ddlWhy4.SelectedItem.Text
                'ws.Cells("AQ28").Value = DR("AccreditorRemarks").ToString
                ws.Cells("AM77").Value = DR("PMUnknown")


                'Temporary Disable this items for the changes in the TEReport 05/02/2022
                'ws.Cells("AS57").Value = DR("LotSampleNG").ToString()
                'ws.Cells("AW57").Value = DR("LotSampleUntested").ToString()
                'ws.Cells("BA57").Value = DR("LotSampleTTL").ToString()

                'Temporary Added this function for the changes in the TEReport 05/02/2022
                'Dim LotSampleNGUntested = DR("UntestedSample")
                'Dim arrData() As String = LotSampleNGUntested.Split("|")
                'If (arrData.Length = 5) Then
                '    Dim arrDataVal1() As String = arrData(0).Split(",")
                '    ws.Cells("AQ70").Value = arrDataVal1(0).ToString
                '    ws.Cells("AT70").Value = arrDataVal1(1).ToString
                '    ws.Cells("AX70").Value = arrDataVal1(2).ToString
                '    Try
                '        ws.Cells("BB70").Value = arrDataVal1(3).ToString
                '        ws.Cells("BE70").Value = arrDataVal1(4).ToString
                '    Catch ex As Exception

                '    End Try


                '    Dim arrDataVal2() As String = arrData(1).Split(",")
                '    ws.Cells("AQ71").Value = arrDataVal2(0).ToString
                '    ws.Cells("AT71").Value = arrDataVal2(1).ToString
                '    ws.Cells("AX71").Value = arrDataVal2(2).ToString
                '    Try
                '        ws.Cells("BB71").Value = arrDataVal2(3).ToString
                '        ws.Cells("BE71").Value = arrDataVal2(4).ToString
                '    Catch ex As Exception

                '    End Try


                '    Dim arrDataVal3() As String = arrData(2).Split(",")
                '    ws.Cells("AQ72").Value = arrDataVal2(0).ToString
                '    ws.Cells("AT72").Value = arrDataVal2(1).ToString
                '    ws.Cells("AX72").Value = arrDataVal2(2).ToString
                '    Try
                '        ws.Cells("BB72").Value = arrDataVal2(3).ToString
                '        ws.Cells("BE72").Value = arrDataVal2(4).ToString
                '    Catch ex As Exception

                '    End Try


                '    Dim arrDataVal4() As String = arrData(3).Split(",")
                '    ws.Cells("AQ73").Value = arrDataVal2(0).ToString
                '    ws.Cells("AT73").Value = arrDataVal2(1).ToString
                '    ws.Cells("AX73").Value = arrDataVal2(2).ToString
                '    Try
                '        ws.Cells("BB73").Value = arrDataVal2(3).ToString
                '        ws.Cells("BE73").Value = arrDataVal2(4).ToString
                '    Catch ex As Exception

                '    End Try


                '    Dim arrDataVal5() As String = arrData(4).Split(",")
                '    ws.Cells("AQ74").Value = arrDataVal2(0).ToString
                '    ws.Cells("AT74").Value = arrDataVal2(1).ToString
                '    ws.Cells("AX74").Value = arrDataVal2(2).ToString
                '    Try
                '        ws.Cells("BB74").Value = arrDataVal2(3).ToString
                '        ws.Cells("BE74").Value = arrDataVal2(4).ToString
                '    Catch ex As Exception

                '    End Try


                'End If

                'Dim _WData As String = DR("ItemTotalQTYData").ToString
                'If _WData <> "" Then
                '    Dim arrWData() As String = _WData.Split("|")
                '    If arrWData.Length = 2 Then
                '        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                '        ws.Cells("AP52").Value = arrWDataVal1(0).ToString
                '        ws.Cells("AS52").Value = arrWDataVal1(1).ToString
                '        ws.Cells("AV52").Value = arrWDataVal1(2).ToString
                '        ws.Cells("AY52").Value = arrWDataVal1(3).ToString
                '        ws.Cells("BB52").Value = arrWDataVal1(4).ToString

                '        Dim arrWDataVal2() As String = arrWData(1).Split(",")
                '        ws.Cells("AP54").Value = arrWDataVal2(0).ToString
                '        ws.Cells("AS54").Value = arrWDataVal2(1).ToString
                '        ws.Cells("AV54").Value = arrWDataVal2(2).ToString
                '        ws.Cells("AY54").Value = arrWDataVal2(3).ToString
                '        ws.Cells("BB54").Value = arrWDataVal2(4).ToString

                '        'Additional code if ever the value here is incomplete 01/08/2021
                '        If ws.Cells("AP54").Value = "" Then
                '            ws.Cells("AP54").Value = tbxCheckedBy2.Text
                '        End If

                '        If ws.Cells("AS54").Value = "" Then
                '            ws.Cells("AS54").Value = tbxPass2.Text
                '        End If

                '        If ws.Cells("AV54").Value = "" Then
                '            ws.Cells("AV54").Value = tbxFail2.Text
                '        End If

                '        If ws.Cells("AY54").Value = "" Then
                '            ws.Cells("AY54").Value = tbxTTL2.Text
                '        End If

                '        If ws.Cells("BB54").Value = "" Then
                '            ws.Cells("BB54").Value = tbxVisual2.Text
                '        End If

                '    End If
                'End If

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
                    'If arrWData.Length = 4 Then
                    '    Dim arrWDataVal1() As String = arrWData(0).Split(",")
                    '    ws.Cells("AQ62").Value = arrWDataVal1(0).ToString
                    '    ws.Cells("AY62").Value = arrWDataVal1(1).ToString

                    '    Dim arrWDataVal2() As String = arrWData(1).Split(",")
                    '    ws.Cells("AQ64").Value = arrWDataVal2(0).ToString
                    '    ws.Cells("AY64").Value = arrWDataVal2(1).ToString

                    '    Dim arrWDataVal3() As String = arrWData(2).Split(",")
                    '    ws.Cells("AQ66").Value = arrWDataVal3(0).ToString
                    '    ws.Cells("AY66").Value = arrWDataVal3(1).ToString

                    '    Dim arrWDataVal4() As String = arrWData(3).Split(",")
                    '    ws.Cells("AQ68").Value = arrWDataVal4(0).ToString
                    '    ws.Cells("AY68").Value = arrWDataVal4(1).ToString

                    'End If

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

                'ws.Cells("BE52").Value = DR("TESign").ToString()
                'ws.Cells("BE53").Value = DR("PDSign1").ToString()
                'ws.Cells("BE54").Value = DR("GLRepairConfirmationBy").ToString() '

                'Temporary Disabled this item due to changes in the TEReport 5/02/2022
                'ws.Cells("BD57").Value = DR("TESign").ToString()

                'ws.Cells("M23").Value = DR("DropICCheck").ToString()
                ws.Cells("D25").Value = DR("ReqTestNoNG").ToString()
                'ws.Cells("AB23").Value = DR("DropICTreatedBy").ToString()

                'nath 2022
                'ws.Cells("AS53").Value = DR("StopAddressX1").ToString()
                'ws.Cells("AX53").Value = DR("StopAddressX2").ToString()
                'ws.Cells("BA53").Value = DR("StopAddressY1").ToString()
                'ws.Cells("BF53").Value = DR("StopAddressY2").ToString()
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

                'ws.Cells("Y27").Value = tbxCI_C1.Text
                'ws.Cells("Y28").Value = tbxCI_C2.Text
                'ws.Cells("Y29").Value = tbxCI_C19.Text
                'ws.Cells("Y30").Value = tbxCI_C3.Text
                'ws.Cells("Y31").Value = tbxCI_C4.Text
                'ws.Cells("Y32").Value = tbxCI_C5.Text
                'ws.Cells("Y33").Value = tbxCI_C6.Text
                'ws.Cells("Y34").Value = tbxCI_C7.Text
                'ws.Cells("Y35").Value = tbxCI_C8.Text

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




                'ws.Cells("AZ25").Value = DR("AccreditorPMReply").ToString
                'ws.Cells("E50").Value = Me.getBMWhyInfo(DR("Why4"), "BM4M")
                'ws.Cells("BD65").Value = Me.getBMWhyInfo(DR("Why4"), "BM4M")

                ws.Cells("AB83").Value = DR("ChangePartsName1").ToString
                ws.Cells("AQ83").Value = DR("ChangePartsType1").ToString
                ws.Cells("BE83").Value = DR("ChangePartsQty1").ToString
                'ws.Cells("BC50").Value = If(DR("ChangePartsName1").ToString IsNot "", DR("ChangePartsNewReworked1").ToString, "")

                ws.Cells("AB84").Value = DR("ChangePartsName2").ToString
                ws.Cells("AQ84").Value = DR("ChangePartsType2").ToString
                ws.Cells("BE84").Value = DR("ChangePartsQty2").ToString
                'ws.Cells("BC51").Value = If(DR("ChangePartsName2").ToString IsNot "", DR("ChangePartsNewReworked2").ToString, "")

                ws.Cells("AB85").Value = DR("ChangePartsName3").ToString
                ws.Cells("AQ85").Value = DR("ChangePartsType3").ToString
                ws.Cells("BE85").Value = DR("ChangePartsQty3").ToString
                'ws.Cells("BC52").Value = If(DR("ChangePartsName3").ToString IsNot "", DR("ChangePartsNewReworked3").ToString, "")

                ws.Cells("AB86").Value = DR("ChangePartsName4").ToString
                ws.Cells("AQ86").Value = DR("ChangePartsType4").ToString
                ws.Cells("BE86").Value = DR("ChangePartsQty4").ToString
                'ws.Cells("BC53").Value = If(DR("ChangePartsName4").ToString IsNot "", DR("ChangePartsNewReworked4").ToString, "")

                'Temporary change the formula it should be the time when the GL Approves the request to TE Accept the request plus when it is on hold 2/5/2021
                'Dim wtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("OccurrenceDate").ToString), CDate(DR("PMConfirmGLOPReqDate").ToString)) 'convert it to min instead of hour
                'ws.Cells("AS26").Value = wtTotal.ToString 'WT
                'Dim rtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) 'convert it to min instead of hour
                'ws.Cells("AS28").Value = rtTotal.ToString 'RT


                'Dim wtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("GLConfirmOPReqDate").ToString), CDate(DR("PMConfirmGLOPReqDate").ToString)) 'convert it to min instead of hour
                Dim TStopTime As String = DR("TotalStopTime").ToString
                If TStopTime = "" Then
                    TStopTime = "0"
                End If
                'wtTotal = wtTotal + Decimal.Parse(TStopTime)
                '  ws.Cells("AS30").Value = wtTotal.ToString 'WT
                ws.Cells("AS26").Value = DR("WaitingTime1").ToString
                '  ws.Cells("").Value = DR("MonitoringTime1").ToString
                ws.Cells("AS28").Value = DR("RepairTime1").ToString
                'Had to update the formula for the repair time and remove the time for the SOCKETPD ON HOLD BM requested 6-28-2021
                'Had to modify the rtTotal so that we could filter the old that doesn't SOCKETPD DATE 7-5-2021 
                'Rey 2022

                Dim DCStartOfRepair As String = DR("StartOfRepair").ToString
                Dim DCEndOfRepair As String = DR("EndOfRepair").ToString
                Dim DCSKCTPDOnHoldDate As String = DR("SKCTPDOnHoldDate").ToString
                Dim DCSKCTPDReleaseDate As String = DR("SKCTPDReleaseDate").ToString

                'Rey 2022
                'Dim rtTotal As Decimal
                Try
                    'If lblTotalSocketPDtime.Text = "" Or (lblSocketPDOnHold_Date.Text = "" And lblSocketPDOnHold_Release.Text = "") Then
                    '    rtTotal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) - Decimal.Parse(TStopTime)
                    'Else
                    '    rtTotal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) - Decimal.Parse(DR("TotalSKCTPDtime").ToString) - Decimal.Parse(TStopTime) 'convert it to min instead of hour
                    'End If

                    'rtTotal = rtTotal - Decimal.Parse(TStopTime)
                    '  ws.Cells("AS32").Value = rtTotal.ToString 'RT

                    'Dim TST As Decimal = wtTotal + rtTotal
                    ' ws.Cells("AS34").Value = TST.ToString
                    ws.Cells("AQ30").Value = Decimal.Parse(DR("WaitingTime1").ToString) + Decimal.Parse(DR("RepairTime1").ToString)
                    ws.Cells("BB30").Value = DR("MonitoringTime1").ToString
                Catch ex As Exception

                End Try

                '==================================================================================================================

                'Dim rtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) 'convert it to min instead of hour


                'ws.Cells("G50").Value = DR("LotNoForInspection").ToString

                ws.Cells("A92").Value = DR("RepairedByEnd").ToString
                'ws.Cells("H65").Value = Me.getProcCodes(DR("BMCategoryID").ToString, "PMCategory", "PMCategoryID", "PMCategory")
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
                'ws_Action.Cells("B2").Value = DR("Treatment1").ToString
                'ws_Action.Cells("B6").Value = DR("Treatment2").ToString
                'ws_Action.Cells("B10").Value = DR("Treatment3").ToString
                'ws_Action.Cells("B14").Value = DR("Treatment4").ToString
                'ws_Action.Cells("B18").Value = DR("Treatment5").ToString
                'ws_Action.Cells("B22").Value = DR("Treatment6").ToString
                'ws_Action.Cells("B26").Value = DR("Treatment7").ToString
                'ws_Action.Cells("B30").Value = DR("Treatment8").ToString
                'ws_Action.Cells("B34").Value = DR("Treatment9").ToString
                'ws_Action.Cells("B38").Value = DR("Treatment10").ToString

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
                    'ws.Cells("K20").Value = DR("StopAddAxisX").ToString
                    'ws.Cells("O20").Value = DR("StopAddAxisY").ToString
                    'ws.Cells("K21").Value = DR("StartAddAxisX").ToString
                    'ws.Cells("O21").Value = DR("StartAddAxisY").ToString
                    'ws.Cells("M76").Value = DR("OverDriveBefore").ToString
                    'ws.Cells("V76").Value = DR("OverDriveAFter").ToString
                Else
                End If

                Dim _QCData_QC As String = DR("QcJudgement").ToString
                If _QCData_QC <> "" Then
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
                        'If (arrQCDataVal5(0) = "Pass" Or arrQCDataVal5(0) = "Yes") And arrQCDataVal5(0) <> "" And arrQCDataVal5(0) <> "0" Then
                        '    ws.Cells("AC74").Value = "Yes"
                        'Else
                        '    ws.Cells("AC74").Value = "N/A"
                        'End If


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
                            ws.Cells("M75").Value = arrQCDataVal16(0).ToString
                        End If



                    Else

                        '''''''''''''''''''''Is this occurred in ALL DUT or channel during low 
                        'Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                        'If (arrQCDataVal1(1) = "Pass" Or arrQCDataVal1(1) = "Yes") And arrQCDataVal1(1) <> "" And arrQCDataVal1(1) <> "0" Then
                        '    ws.Cells("AE60").Value = "Yes"
                        'Else
                        '    ws.Cells("AE60").Value = "N/A"
                        'End If


                        ''''''''''''''''''''Confirm device name, lot slip vs. OIS?
                        'Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                        'If (arrQCDataVal2(0) = "Pass" Or arrQCDataVal2(0) = "Yes") And arrQCDataVal2(0) <> "" And arrQCDataVal2(0) <> "0" Then
                        '    ws.Cells("AC61").Value = "Yes"
                        'Else
                        '    ws.Cells("AC61").Value = "N/A"
                        'End If
                        'If (arrQCDataVal2(1) = "Pass" Or arrQCDataVal2(1) = "Yes") And arrQCDataVal2(1) <> "" And arrQCDataVal2(1) <> "0" Then
                        '    ws.Cells("AE61").Value = "Yes"
                        'Else
                        '    ws.Cells("AE61").Value = "N/A"
                        'End If


                        '''''''''''''''''''''Confirm program name load vs. OIS? 
                        'Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                        ''If (arrQCDataVal3(0) = "Pass" Or arrQCDataVal3(0) = "Yes") And arrQCDataVal3(0) <> "" And arrQCDataVal3(0) <> "0" Then
                        ''    ws.Cells("AC62").Value = "Yes"
                        ''Else
                        ''    ws.Cells("AC62").Value = "N/A"
                        ''End If
                        'If (arrQCDataVal3(1) = "Pass" Or arrQCDataVal3(1) = "Yes") And arrQCDataVal3(1) <> "" And arrQCDataVal3(1) <> "0" Then
                        '    ws.Cells("AE62").Value = "Yes"
                        'Else
                        '    ws.Cells("AE62").Value = "N/A"
                        'End If


                        '''''''''''''''''''''''A-Disk Used? / System Version Check
                        'Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                        'If (arrQCDataVal4(1) = "Pass" Or arrQCDataVal4(1) = "Yes") And arrQCDataVal4(1) <> "" And arrQCDataVal4(1) <> "0" Then
                        '    ws.Cells("AE63").Value = "Yes"
                        'Else
                        '    ws.Cells("AE63").Value = "N/A"
                        'End If



                        '''''''''''''''''''''Need to conduct repeat accuracy check in burned chip mode n=10pcsx10times
                        'Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                        'If (arrQCDataVal5(0) = "Pass" Or arrQCDataVal5(0) = "Yes") And arrQCDataVal5(0) <> "" And arrQCDataVal5(0) <> "0" Then
                        '    ws.Cells("AC64").Value = "Yes"
                        'Else
                        '    ws.Cells("AC64").Value = "N/A"
                        'End If
                        'If (arrQCDataVal5(1) = "Pass" Or arrQCDataVal5(1) = "Yes") And arrQCDataVal5(1) <> "" And arrQCDataVal5(1) <> "0" Then
                        '    ws.Cells("AE64").Value = "Yes"
                        'Else
                        '    ws.Cells("AE64").Value = "N/A"
                        'End If


                        ''''''''''''''''''''''Lot Monitoring (Bunrui/ mix check) 10 pcs. Min
                        'Dim arrQCDataVal6() As String = arrQCData(5).Split(",")
                        'If (arrQCDataVal6(0) = "Pass" Or arrQCDataVal6(0) = "Yes") And arrQCDataVal6(0) <> "" And arrQCDataVal6(0) <> "0" Then
                        '    ws.Cells("AC73").Value = "Yes"
                        'Else
                        '    ws.Cells("AC73").Value = "N/A"
                        'End If
                        'If (arrQCDataVal6(1) = "Pass" Or arrQCDataVal6(1) = "Yes") And arrQCDataVal6(1) <> "" And arrQCDataVal6(1) <> "0" Then
                        '    ws.Cells("AE73").Value = "Yes"
                        'Else
                        '    ws.Cells("AE73").Value = "N/A"
                        'End If


                        '''''''''''''''''''''External Accessories Connected/Power On address set
                        'Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                        'If (arrQCDataVal7(0) = "Pass" Or arrQCDataVal7(0) = "Yes") And arrQCDataVal7(0) <> "" And arrQCDataVal7(0) <> "0" Then
                        '    ws.Cells("AC65").Value = "Yes"
                        'Else
                        '    ws.Cells("AC65").Value = "N/A"
                        'End If
                        'If (arrQCDataVal7(1) = "Pass" Or arrQCDataVal7(1) = "Yes") And arrQCDataVal7(1) <> "" And arrQCDataVal7(1) <> "0" Then
                        '    ws.Cells("AE65").Value = "Yes"
                        'Else
                        '    ws.Cells("AE65").Value = "N/A"
                        'End If

                        '''''''''''''''''''''''Last test no.check ( Test no. 
                        'Dim arrQCDataVal9() As String = arrQCData(8).Split(",")
                        'If (arrQCDataVal9(1) = "Pass" Or arrQCDataVal9(1) = "Yes") And arrQCDataVal9(1) <> "" And arrQCDataVal9(1) <> "0" Then
                        '    ws.Cells("AE66").Value = "Yes"
                        'Else
                        '    ws.Cells("AE66").Value = "N/A"
                        'End If


                        ''''''''''''''''''''''TELEKO check with evidence(m/c print-out or picture).
                        'Dim arrQCDataVal10() As String = arrQCData(9).Split(",")
                        'If (arrQCDataVal10(0) = "Pass" Or arrQCDataVal10(0) = "Yes") And arrQCDataVal10(0) <> "" And arrQCDataVal10(0) <> "0" Then
                        '    ws.Cells("AC67").Value = "Yes"
                        'Else
                        '    ws.Cells("AC67").Value = "N/A"
                        'End If
                        'If (arrQCDataVal10(1) = "Pass" Or arrQCDataVal10(1) = "Yes") And arrQCDataVal10(1) <> "" And arrQCDataVal10(1) <> "0" Then
                        '    ws.Cells("AE67").Value = "Yes"
                        'Else
                        '    ws.Cells("AE67").Value = "N/A"
                        'End If

                        ''''''''''''''''''''''Tester Boards History Up-dated? (if boards was changed)
                        'Dim arrQCDataVal11() As String = arrQCData(10).Split(",")
                        'If (arrQCDataVal11(1) = "Pass" Or arrQCDataVal11(1) = "Yes") And arrQCDataVal11(1) <> "" And arrQCDataVal11(1) <> "0" Then
                        '    ws.Cells("AE68").Value = "Yes"
                        'Else
                        '    ws.Cells("AE68").Value = "N/A"
                        'End If

                        '''''''''''''''''''''''Tester Network Connection?  (is it properly connect?)
                        'Dim arrQCDataVal12() As String = arrQCData(13).Split(",")
                        'If (arrQCDataVal12(1) = "Pass" Or arrQCDataVal12(1) = "Yes") And arrQCDataVal12(1) <> "" And arrQCDataVal12(1) <> "0" Then
                        '    ws.Cells("AE71").Value = "Yes"
                        'Else
                        '    ws.Cells("AE71").Value = "N/A"
                        'End If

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
                        'If (arrQCDataVal5(0) = "Pass" Or arrQCDataVal5(0) = "Yes") And arrQCDataVal5(0) <> "" And arrQCDataVal5(0) <> "0" Then
                        '    ws.Cells("AC74").Value = "Yes"
                        'Else
                        '    ws.Cells("AC74").Value = "N/A"
                        'End If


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
                ws.Cells("M76").Value = DR("OverDriveBefore").ToString
                ws.Cells("V76").Value = DR("OverDriveAFter").ToString



                ws.Cells("N61").Value = DR("LotSlipvsOIS").ToString
                ws.Cells("N62").Value = DR("LoadOIS").ToString
                ws.Cells("Y62").Value = DR("LoadTestFlow").ToString
                ws.Cells("O63").Value = DR("FTADisk").ToString
                'If ((tbxExternalAccessories_B.Text.Contains("N/A")) Or (tbxExternalAccessories_B.Text = "")) And (tbxExternalAccessories.Text <> "") Then
                '    ws.Cells("S65").Value = ""
                '    ws.Pictures.Add(Server.MapPath("~/images/A.png"), "S65", 12, 13.5, LengthUnit.Pixel)
                '    ' ws.Cells("T65").Value = DR("ExternalAccessories").ToString
                'Else
                '    ws.Cells("X65").Value = ""
                '    ws.Pictures.Add(Server.MapPath("~/images/B.png"), "X65", 12, 13.5, LengthUnit.Pixel)
                '    ' ws.Cells("AA65").Value = DR("ExternalAccessories_B").ToString
                'End If


                If ((tbxExternalAccessories_B.Text.Contains("N/A")) Or (tbxExternalAccessories_B.Text = "")) And (tbxExternalAccessories.Text <> "") Then
                    ws.Cells("S65").Value = ""
                    ' ws.Pictures.Add(Server.MapPath("~/images/A.png"), "Z64", 12, 13.5, LengthUnit.Pixel)
                    ws.Cells("S65").Value = DR("ExternalAccessories").ToString
                Else
                    ws.Cells("X65").Value = ""
                    'ws.Pictures.Add(Server.MapPath("~/images/B.png"), "AA64", 12, 13.5, LengthUnit.Pixel)
                    ws.Cells("X65").Value = DR("ExternalAccessories_B").ToString
                End If

                ws.Cells("L66").Value = DR("LastTestNoCheck").ToString


                ws.Cells("K78").Value = DR("BoxChangedfrom").ToString
                ws.Cells("S78").Value = DR("BoxChangedTo").ToString

                ws.Cells("L79").Value = DR("TesterChangeFrom").ToString
                ws.Cells("U79").Value = DR("TesterChangeTo").ToString

                ws.Cells("P84").Value = DR("QItemsNoIC").ToString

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

                'If getProbe() = "" Or getProbe() = DBNull.Value.ToString Then
                '    ws.Cells("V86").Value = "N/A"
                'Else
                '    ws.Cells("V86").Value = getProbe()
                'End If

                'If getProbeAccountNumber() = "" Or getProbeAccountNumber() = DBNull.Value.ToString() Then
                '    ws.Cells("P86").Value = ""
                'Else
                '    ws.Cells("P86").Value = getProbeAccountNumber()
                'End If

                ws.Cells("H60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("H61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("H62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("K60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("K61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("K62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("N60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("N61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("N62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("Q60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Q61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Q62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("T60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("T61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("T62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("W60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("W61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("W62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("Y60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Y61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Y62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("AB60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("AB61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("AB62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center


                'Dim _CPData As String = DR("CPData").ToString
                'If _CPData <> "" Then
                '    Dim arrCPData() As String = _CPData.Split("|")
                '    If arrCPData.Length = 3 Then
                '        Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                '        Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                '        Dim arrCPDataVal3() As String = arrCPData(2).Split(",")

                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal1(0))), "AQ54", 72, 24, LengthUnit.Pixel)
                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal1(1))), "AV54", 72, 24, LengthUnit.Pixel)

                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal2(0))), "AQ55", 72, 24, LengthUnit.Pixel)
                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal2(1))), "AV55", 72, 24, LengthUnit.Pixel)

                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal3(0))), "AQ56", 72, 24, LengthUnit.Pixel)
                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal3(1))), "AV56", 72, 24, LengthUnit.Pixel)

                '    End If
                'End If


                'If DR("BMStatusID") = "14" Then
                '    If DR("AcredPMCategoryID").ToString <> DR("PMCategoryID").ToString Then
                '        ws.Cells(72, 4).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("F91").Value = ddlAcceditorBMCategory.SelectedItem.Text 'Me.getProcCodes(DR("AcredPMCategoryID").ToString, "PMCategory", "PMCategoryID", "PMCategory")
                '    End If

                '    If DR("AcredBMContentID").ToString <> DR("BMContentID").ToString Then
                '        ws.Cells(72, 7).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("K91").Value = ddlAccBMContentID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMContentID").ToString, "BMContent", "BMContentID", "BMContent")
                '    End If

                '    If DR("AcredBMCaseID").ToString <> DR("BMCaseID").ToString Then
                '        ws.Cells(72, 10).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("P91").Value = ddlAccRequestItem.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMCaseID").ToString, "BMCase", "BMCaseID", "BMCase")
                '    End If

                '    If DR("AcredBMMCUnitID").ToString <> DR("BMUnitID").ToString Then
                '        ws.Cells(72, 13).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("U91").Value = ddlACCBMUnitID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMMCUnitID").ToString, "BMMCUnit", "BMMCUnitID", "BMMCUnit")
                '    End If

                '    'If DR("AcredBMPointID").ToString <> DR("BMPointID").ToString Then
                '    '    ws.Cells(72, 16).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '    '    ws.Cells("AE69").Value = Me.getProcCodes(DR("AcredBMPointID").ToString, "BMPoint", "BMPointID", "BMPoint")
                '    'End If

                '    If DR("AcredBMWorkContentID").ToString <> DR("BMWorkContentID").ToString Then
                '        ws.Cells(72, 19).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("AE91").Value = ddlBMACCWorkContentID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMWorkContentID").ToString, "BMWorkContent", "BMWorkContentID", "BMWorkContent")
                '    End If

                '    If DR("Why4").ToString <> DR("AcredBMCauseID").ToString Then
                '        ws.Cells(72, 22).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("AJ91").Value = ddlBMACCCauseID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMCauseID").ToString, "BMWhy", "BMWhyID", "BMWhy")
                '    End If

                '    'If DR("AcredPREVMeasureID").ToString <> DR("PrevMeasureID").ToString Then
                '    '    ws.Cells(72, 25).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '    '    ws.Cells("Y74").Value = Me.getProcCodes(DR("AcredPREVMeasureID").ToString, "PREVMeasure", "PREVMeasureID", "PREVMeasure")
                '    'End If
                'End If

                'Total Waiting Time/Stop Time
                'ws.Cells("AS30").Value = DR("TotalStopTime").ToString

                'ws.Cells("H69").Style.ShrinkToFit = True 'PM Category
                'ws.Cells("N69").Style.ShrinkToFit = True 'BM Content
                'ws.Cells("T69").Style.ShrinkToFit = True 'Case
                'ws.Cells("Z69").Style.ShrinkToFit = True 'Machine Unit
                'ws.Cells("AE69").Style.ShrinkToFit = True 'Position
                'ws.Cells("AJ69").Style.ShrinkToFit = True 'Work Content
                'ws.Cells("AO69").Style.ShrinkToFit = True 'BM Cause
                'ws.Cells("Y72").Style.ShrinkToFit = True 'Preventive Measure
                'ws_Action.Cells("A2").Value = "TEST"\\

                ws = wb.Worksheets(1)
                'Dim ws_Action As ExcelWorksheet = wb.Worksheets.Item(2)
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
                Try


                    ws.Cells("A2").Value = DR("ExternalAccessories").ToString
                    ws.Cells("B2").Value = DR("ExternalAccessories_B").ToString



                    Dim arrCPData1() As String = DR("ExternalAccessoriesData").ToString.Split("|")
                    If arrCPData1.Length <> 0 Then


                        Dim arrCPDataVal2() As String = arrCPData1(0).Split(",")
                        If arrCPDataVal2.Length <> 0 Then
                            ws.Cells("A3").Value = arrCPDataVal2(0)
                            ws.Cells("B3").Value = arrCPDataVal2(1)
                        End If

                        Dim arrCPDataVal3() As String = arrCPData1(1).Split(",")
                        If arrCPDataVal3.Length <> 0 Then
                            ws.Cells("A4").Value = arrCPDataVal3(0)
                            ws.Cells("B4").Value = arrCPDataVal3(1)
                        End If


                        Dim arrCPDataVal4() As String = arrCPData1(2).Split(",")
                        If arrCPDataVal4.Length <> 0 Then
                            ws.Cells("A5").Value = arrCPDataVal4(0)
                            ws.Cells("B5").Value = arrCPDataVal4(1)
                        End If

                        Dim arrCPDataVa5() As String = arrCPData1(3).Split(",")
                        If arrCPDataVal4.Length <> 0 Then
                            ws.Cells("A6").Value = arrCPDataVa5(0)
                            ws.Cells("B6").Value = arrCPDataVa5(1)
                        End If

                    End If




                    Dim arr() As String = DR("QualityCheckData").ToString.Split("|")
                    If arr.Length <> 0 Then
                        Dim arrCPDataVal7() As String = arr(6).Split(",")
                        ws.Cells("C2").Value = arrCPDataVal7(0)
                        ws.Cells("D2").Value = arrCPDataVal7(1)
                    End If

                Catch ex As Exception

                End Try




                ws.PrintOptions.BottomMargin = (0)
                ws.PrintOptions.LeftMargin = (0)
                ws.PrintOptions.TopMargin = (0)
                ws.PrintOptions.RightMargin = (0)
                ws.PrintOptions.FitToPage = False
                ws.PrintOptions.PaperType = PaperType.A4
                ws.PrintOptions.HorizontalCentered = True
                ws.PrintOptions.VerticalCentered = True
                ws.PrintOptions.Portrait = True



                Dim response As HttpResponse = Me.Response
                If isPdf = True Then
                    wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".pdf", New GemBox.Spreadsheet.PdfSaveOptions() With {.SelectionType = SelectionType.EntireFile})
                Else
                    wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".xlsx")
                End If
            Loop


        Else
            Do While DR.Read

                If getVRNumber(1) = "" Or getVRNumber(1) = DBNull.Value.ToString Then
                    ws.Cells("L38").Value = "VR( 1 )"
                Else
                    ws.Cells("L38").Value = "VR( " & getVRNumber(1) & " )"
                End If

                If getVRNumber(2) = "" Or getVRNumber(2) = DBNull.Value.ToString Then
                    ws.Cells("L39").Value = "VR( 2 )"
                Else
                    ws.Cells("L39").Value = "VR( " & getVRNumber(2) & " )"
                End If

                If getVRNumber(3) = "" Or getVRNumber(3) = DBNull.Value.ToString Then
                    ws.Cells("L40").Value = "VR( 3 )"
                Else
                    ws.Cells("L40").Value = "VR( " & getVRNumber(3) & " )"
                End If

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

                Try
                    If DR("Priority").ToString = "QUALITY BM" Then
                        ws.Cells("AM34").Value = DR("GLConfi").ToString
                        ws.Cells("AZ33").Value = DR("GLConfi").ToString
                        ws.Cells("AZ32").Value = DR("RequestTo").ToString
                        ws.Cells("AW34").Value = DR("Remarks").ToString
                        ws.Cells("AT36").Value = DR("ChangingPoint").ToString
                        ws.Cells("AM33").Value = Format(CDate(DR("GLConfi_Date").ToString), "yy.MM.dd").ToString()
                    End If
                Catch ex As Exception

                End Try



                'ws.Cells("AJ2").Value = DR("PMAndon").ToString

                ws.Cells("AQ87").Value = DR("AccreditorPMReply").ToString
                ws.Cells("AO91").Value = DR("SectionRemarks").ToString


                If DR("AccreditorRemarks").ToString <> "" Then


                    If DR("AccreditorRemarks").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("Z87").Value = DR("AccreditorRemarks").ToString
                Else

                    If DR("AccreditorRemarks_Max").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("Z87").Value = DR("AccreditorRemarks_Max").ToString
                End If

                ws.Cells("AE4").Value = DR("GLConfirmOPReqBy").ToString
                ws.Cells("AV2").Value = DR("GLAndon2").ToString

                'nath 2022
                'ws.Cells("AD2").Value = DR("AQI").ToString
                'ws.Cells("AJ2").Value = DR("Andon").ToString
                'ws.Cells("AP2").Value = DR("GLAndon").ToString
                'ws.Cells("AV2").Value = DR("GLAndon2").ToString
                'nath 2022
                ' ws.Cells("AJ4").Value = DR("GLConfirmOPReqBy").ToString
                'ws.Cells("AD2").Value = DR("AQI").ToString
                ''ws.Cells("AJ2").Value = DR("PMAndon").ToString
                'ws.Cells("AJ2").Value = DR("Andon").ToString
                'ws.Cells("AP2").Value = DR("GLAndon2").ToString
                'ws.Cells("AJ4").Value = DR("GLConfirmOPReqBy").ToString


                'ws.Cells("AG7").Value = DR("OccurrenceDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AM7").Value = DR("GLConfirmOPReqDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AR7").Value = DR("PMConfirmGLOPReqDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AW7").Value = DR("GLRepairConfirmation").ToString.Split(" ").ToArray().First
                'ws.Cells("BD7").Value = DR("EndBM").ToString.Split(" ").ToArray().First



                'Redo the structure of the conditional statement to its thru value in the Combo box 7-27-2020
                'If DR("PMCategoryID").ToString = "1" Then 'Before BM
                '    ws.Cells("G10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf DR("PMCategoryID").ToString = "2" Then 'Before PM
                '    ws.Cells("L10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf DR("PMCategoryID").ToString = "3" Then 'Before CM
                '    ws.Cells("Q10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf DR("PMCategoryID").ToString = "4" Then ' Before Set-up/TC
                '    ws.Cells("V10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf DR("PMCategoryID").ToString = "5" Then 'Before Pre-Process
                '    ws.Cells("AA10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf DR("PMCategoryID").ToString = "6" Or DR("PMCategoryID").ToString = "7" Then  'Others Others
                '    ws.Cells("AF10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'End If

                If DR("PMCategoryID").ToString = "1" Then 'Before BM
                    ws.Cells("G10").Value = "1. BM"
                    ' ws.Cells("G10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "2" Then 'Before PM
                    ws.Cells("G10").Value = "2. PM"
                    ' ws.Cells("L10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "3" Then 'Before CM
                    ws.Cells("G10").Value = "3. CM"
                    ' ws.Cells("Q10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "4" Then ' Before Set-up/TC
                    ws.Cells("G10").Value = "4. SET-UP"
                    'ws.Cells("V10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "5" Then 'Before Pre-Process
                    ws.Cells("G10").Value = "5. Pre-Process"
                    ' ws.Cells("AA10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "6" Or DR("PMCategoryID").ToString = "7" Then  'Others Others
                    ws.Cells("G10").Value = "6. Others"
                    ' ws.Cells("AF10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If

                '"✔"

                If DR("Setup").ToString = "Newly Set-up" Then
                    ws.Cells("S13").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/one.png"), "S13", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Lot Change only" Then
                    ws.Cells("S14").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/two.png"), "S14", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Device changed only" Then
                    ws.Cells("AA13").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/three.png"), "AA13", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Others" Then
                    ws.Cells("AA14").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/four.png"), "AA14", 14, 14, LengthUnit.Pixel)
                End If '

                'Temporary remove due to wrong print out of the 4M circle 6-29-2020
                'If txt4M_PM.Text = "Machine" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/MC.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'ElseIf txt4M_PM.Text = "MAN" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Man.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'Else
                '    ws.Pictures.Add(Server.MapPath("~/images/Others.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'End If

                '4M BM Print out Circle Selection update 6-29-2020
                'If ddl4m.SelectedValue = "1" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Man.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'ElseIf ddl4m.SelectedValue = "2" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/MC.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'Else
                '    ws.Pictures.Add(Server.MapPath("~/images/Others.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'End If



                'Updated due for the Lot selection of the  BMPrint 7/27/2020
                If DR("OPPosition").ToString = "Start of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "X16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AI16", 14, 14, LengthUnit.Pixel)
                ElseIf DR("OPPosition").ToString = "Middle of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "X16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AI16", 14, 14, LengthUnit.Pixel)
                ElseIf DR("OPPosition").ToString = "End of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "X16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AI16", 14, 14, LengthUnit.Pixel)
                End If

                'If DR("OPRemarks").ToString = "Stable NG" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G19", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("OPRemarks").ToString = "Unstable Testing" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G19", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("OPRemarks").ToString = "Re-occurrence" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G19", 14, 14, LengthUnit.Pixel)
                'End If

                ws.Cells("G17").Value = DR("OPRemarks").ToString

                'If DR("Designation").ToString = "Urgent" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/one.png"), "I22", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("Designation").ToString = "Delay" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/two.png"), "N22", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("Designation").ToString = "Normal" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/three.png"), "S22", 14, 14, LengthUnit.Pixel)
                'End If

                ws.Cells("I22").Value = DR("Designation").ToString

                If DR("MCStatus").ToString = "On-Stop" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AK17", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AK22", 14, 14, LengthUnit.Pixel)
                ElseIf DR("MCStatus").ToString = "Operational" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AK17", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AK22", 14, 14, LengthUnit.Pixel)
                End If

                If DR("TestFlow").ToString = "OS" Then
                    ws.Pictures.Add(Server.MapPath("~/images/OS.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A1" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A1.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A2" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A2.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A3" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A3.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A4" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A4.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A8" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A8.png"), "X17", 178.16, 19, LengthUnit.Pixel)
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
                'ws_WorDetails.Cells("B2").Value = DR("WD1").ToString
                'ws_WorDetails.Cells("P3").Value = DR("WDate1").ToString 'P3 & P7 Item1 Work Started
                'ws_WorDetails.Cells("P7").Value = DR("WDDate1End").ToString ' Item1 Work Ended


                'ws_WorDetails.Cells("B11").Value = DR("WD2").ToString
                'ws_WorDetails.Cells("P12").Value = DR("WDate2").ToString 'P12 & P16
                'ws_WorDetails.Cells("P16").Value = DR("WDDate2End").ToString

                'ws_WorDetails.Cells("B20").Value = DR("WD3").ToString
                'ws_WorDetails.Cells("P21").Value = DR("WDate3").ToString 'P21 & P25
                'ws_WorDetails.Cells("P25").Value = DR("WDDate3End").ToString

                'ws_WorDetails.Cells("B29").Value = DR("WD4").ToString
                'ws_WorDetails.Cells("P30").Value = DR("WDate4").ToString 'P30 & P34
                'ws_WorDetails.Cells("P34").Value = DR("WDDate4End").ToString

                'ws_WorDetails.Cells("B38").Value = DR("WD5").ToString
                'ws_WorDetails.Cells("P39").Value = DR("WDate5").ToString 'P39 & P43
                'ws_WorDetails.Cells("P43").Value = DR("WDDate5End").ToString

                'ws_WorDetails.Cells("B47").Value = DR("WD6").ToString
                'ws_WorDetails.Cells("P48").Value = DR("WDate6").ToString 'P48 & P52
                'ws_WorDetails.Cells("P52").Value = DR("WDDate6End").ToString

                'ws_WorDetails.Cells("B56").Value = DR("WD7").ToString
                'ws_WorDetails.Cells("P57").Value = DR("WDate7").ToString 'P57 & P61
                'ws_WorDetails.Cells("P61").Value = DR("WDDate7End").ToString

                'ws_WorDetails.Cells("B65").Value = DR("WD8").ToString
                'ws_WorDetails.Cells("P66").Value = DR("WDate8").ToString 'P66 & P70
                'ws_WorDetails.Cells("P70").Value = DR("WDDate8End").ToString

                'ws_WorDetails.Cells("B74").Value = DR("WD9").ToString
                'ws_WorDetails.Cells("P75").Value = DR("WDate9").ToString 'P75 & P79
                'ws_WorDetails.Cells("P79").Value = DR("WDDate9End").ToString

                'ws_WorDetails.Cells("B83").Value = DR("WD10").ToString
                'ws_WorDetails.Cells("P84").Value = DR("WDate10").ToString 'P84 & P88
                'ws_WorDetails.Cells("P88").Value = DR("WDDate10End").ToString



                ws.Cells("K13").Value = DR("TestNoNG").ToString
                ws.Cells("K14").Value = DR("LotNG").ToString
                ws.Cells("K15").Value = DR("KeepSample").ToString
                ws.Cells("K16").Value = DR("BinCat").ToString

                ws.Cells("BD12").Value = DR("TesterNo").ToString
                ws.Cells("AW12").Value = DR("MCNo").ToString
                ws.Cells("AQ12").Value = DR("CellLine").ToString
                ws.Cells("AS16").Value = DR("DeviceName").ToString
                ws.Cells("W20").Value = DR("PKGName").ToString
                ws.Cells("AS18").Value = DR("LOTNo").ToString

                ws.Cells("AA18").Value = DR("DUT").ToString
                ws.Cells("V19").Value = DR("BoxNo").ToString
                ws.Cells("AF19").Value = DR("SubDUT").ToString
                'ws.Cells("W21").Value = DR("Freq").ToString

                ws.Cells("Y4").Value = DR("RequestedBy").ToString 'OP ID No.
                'ws.Cells("AG4").Style.WrapText = True

                ws.Cells("AE77").Value = DR("GLConfirmOPReqBy").ToString 'GL ID No.
                ws.Cells("AI77").Value = tbxTEJudgment.Text 'TE ID No. rev 12/4/2020


                'Additional Function in the report due to adjustment with the TEReport rev 05/04/2022
                'Modified 03-15-2023
                Dim TEjudgement As String = DR("d_TEJudgment").ToString
                If TEjudgement <> "" Then
                    ws.Cells("AF78").Value = TEjudgement
                Else
                    ws.Cells("AF78").Value = "N/A"
                End If


                If (DR("PMConfirmGLOPReqBy").ToString = DR("RepairedByEnd").ToString) Then
                    ws.Cells("AK4").Value = DR("PMConfirmGLOPReqBy").ToString()  'PM ID No.
                Else
                    ws.Cells("AK4").Value = DR("PMConfirmGLOPReqBy").ToString() & ", " & DR("RepairedByEnd").ToString()
                End If

                'Temporary remove due to adjustment with the TEReport rev 05/04/2022
                'ws.Cells("AI75").Value = tbxTEJudgment.Text 'CurrentTE ID No. rev 12/4/2020

                ws.Cells("AQ4").Value = DR("GLRepairConfirmationBy").ToString 'GL ID No.
                ws.Cells("BC4").Value = DR("SectCommentBy").ToString 'PM ID No.
                ws.Cells("AW4").Value = DR("EndBMBy").ToString 'PM ID No.
                'ws.Cells("BC62").Value = DR("EndBMBy").ToString 'PM ID No.

                ws.Cells("AB55").Value = DR("MittomonaiClaim").ToString

                'If ddlMittomonaiClaim.SelectedValue = "Yes" Then
                '    ws.Cells("AB55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf ddlMittomonaiClaim.SelectedValue = "No" Then
                '    ws.Cells("AD55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf ddlMittomonaiClaim.SelectedValue = "Not Applicable" Then
                '    ws.Cells("AF55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'End If



                If DR("MCStatus").ToString = "" Then
                ElseIf DR("MCStatus").ToString = "Stop" Then
                    'ws.Cells("AQ16").Style.Font.Weight = ExcelFont.BoldWeight
                    ws.Cells("AQ16").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("MCStatus").ToString = "Running" Then
                    'ws.Cells("AZ16").Style.Font.Weight = ExcelFont.BoldWeight
                    ws.Cells("AZ16").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If


                Dim arrDT As String() = DR("OccurrenceDate").ToString().Split(" ").ToArray()

                'ws.Cells("AS18").Value = arrDT(1) & " " & arrDT(2) 'Time RequestedAS26
                'ws.Cells("AS20").Value = DR("StartOfRepair").ToString 'TE Request Time
                'ws.Cells("AS24").Value = DR("StartOfRepair").ToString 'Time Ended
                ws.Cells("AS24").Value = DR("EndOfRepair").ToString 'Time Ended
                'ws.Cells("K13").Value = DR("RequestItem").ToString
                ws.Cells("AS20").Value = DR("OccurrenceDate").ToString()
                ws.Cells("AS22").Value = DR("StartOfRepair").ToString 'Time Ended

                'ws.Cells("K15").Value = DR("RequestContent").ToString
                'ws.Cells("E23").Value = DR("ConditionAfterAdj").ToString & " " & DR("ConditionAfterAdjMin").ToString & "/" & DR("ConditionAfterAdjMax").ToString
                'ws.Cells("AC17").Value = DR("AQI").ToString

                ws.Cells("AO37").Value = DR("Why1")
                ws.Cells("AO40").Value = DR("Why2")
                ws.Cells("AO43").Value = DR("Why3")
                ws.Cells("AO46").Value = DR("Why5")
                'ws.Cells("E34").Value = DR("Why3")
                'ws.Cells("E37").Value = ddlWhy4.SelectedItem.Text
                'ws.Cells("AQ28").Value = DR("AccreditorRemarks").ToString
                ws.Cells("AM76").Value = DR("PMUnknown")


                'Temporary Disable this items for the changes in the TEReport 05/02/2022
                'ws.Cells("AS57").Value = DR("LotSampleNG").ToString()
                'ws.Cells("AW57").Value = DR("LotSampleUntested").ToString()
                'ws.Cells("BA57").Value = DR("LotSampleTTL").ToString()

                'Temporary Added this function for the changes in the TEReport 05/02/2022
                Dim LotSampleNGUntested = DR("UntestedSample")
                Dim arrData() As String = LotSampleNGUntested.Split("|")
                If (arrData.Length = 5) Then
                    Dim arrDataVal1() As String = arrData(0).Split(",")
                    ws.Cells("AQ70").Value = arrDataVal1(0).ToString
                    ws.Cells("AT70").Value = arrDataVal1(1).ToString
                    ws.Cells("AX70").Value = arrDataVal1(2).ToString
                    Try
                        ws.Cells("BB70").Value = arrDataVal1(3).ToString
                        ws.Cells("BE70").Value = arrDataVal1(4).ToString
                    Catch ex As Exception

                    End Try


                    Dim arrDataVal2() As String = arrData(1).Split(",")
                    ws.Cells("AQ71").Value = arrDataVal2(0).ToString
                    ws.Cells("AT71").Value = arrDataVal2(1).ToString
                    ws.Cells("AX71").Value = arrDataVal2(2).ToString
                    Try
                        ws.Cells("BB71").Value = arrDataVal2(3).ToString
                        ws.Cells("BE71").Value = arrDataVal2(4).ToString
                    Catch ex As Exception

                    End Try


                    Dim arrDataVal3() As String = arrData(2).Split(",")
                    ws.Cells("AQ72").Value = arrDataVal3(0).ToString
                    ws.Cells("AT72").Value = arrDataVal3(1).ToString
                    ws.Cells("AX72").Value = arrDataVal3(2).ToString
                    Try
                        ws.Cells("BB72").Value = arrDataVal3(3).ToString
                        ws.Cells("BE72").Value = arrDataVal3(4).ToString
                    Catch ex As Exception

                    End Try


                    Dim arrDataVal4() As String = arrData(3).Split(",")
                    ws.Cells("AQ73").Value = arrDataVal4(0).ToString
                    ws.Cells("AT73").Value = arrDataVal4(1).ToString
                    ws.Cells("AX73").Value = arrDataVal4(2).ToString
                    Try
                        ws.Cells("BB73").Value = arrDataVal4(3).ToString
                        ws.Cells("BE73").Value = arrDataVal4(4).ToString
                    Catch ex As Exception

                    End Try


                    Dim arrDataVal5() As String = arrData(4).Split(",")
                    ws.Cells("AQ74").Value = arrDataVal5(0).ToString
                    ws.Cells("AT74").Value = arrDataVal5(1).ToString
                    ws.Cells("AX74").Value = arrDataVal5(2).ToString
                    Try
                        ws.Cells("BB74").Value = arrDataVal5(3).ToString
                        ws.Cells("BE74").Value = arrDataVal5(4).ToString
                    Catch ex As Exception

                    End Try


                End If

                Dim _WData As String = DR("ItemTotalQTYData").ToString
                If _WData <> "" Then
                    Dim arrWData() As String = _WData.Split("|")
                    If arrWData.Length = 2 Then
                        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                        'ws.Cells("AP52").Value = arrWDataVal1(0).ToString
                        'ws.Cells("AS52").Value = arrWDataVal1(1).ToString
                        'ws.Cells("AV52").Value = arrWDataVal1(2).ToString
                        'ws.Cells("AY52").Value = arrWDataVal1(3).ToString
                        'ws.Cells("BB52").Value = arrWDataVal1(4).ToString

                        Dim arrWDataVal2() As String = arrWData(1).Split(",")
                        'ws.Cells("AP54").Value = arrWDataVal2(0).ToString
                        'ws.Cells("AS54").Value = arrWDataVal2(1).ToString
                        'ws.Cells("AV54").Value = arrWDataVal2(2).ToString
                        'ws.Cells("AY54").Value = arrWDataVal2(3).ToString
                        'ws.Cells("BB54").Value = arrWDataVal2(4).ToString

                        'Additional code if ever the value here is incomplete 01/08/2021
                        If ws.Cells("AP54").Value = "" Then
                            ws.Cells("AP54").Value = tbxCheckedBy2.Text
                        End If

                        If ws.Cells("AS54").Value = "" Then
                            ws.Cells("AS54").Value = tbxPass2.Text
                        End If

                        If ws.Cells("AV54").Value = "" Then
                            ws.Cells("AV54").Value = tbxFail2.Text
                        End If

                        If ws.Cells("AY54").Value = "" Then
                            ws.Cells("AY54").Value = tbxTTL2.Text
                        End If

                        If ws.Cells("BB54").Value = "" Then
                            ws.Cells("BB54").Value = tbxVisual2.Text
                        End If

                    End If
                End If

                Dim _4Data As String = DR("FourMData").ToString
                If _4Data <> "" Then
                    Dim arrWData() As String = _4Data.Split("|")

                    'Added new conditional code for simulation 7/27/2020
                    If ddl4m.SelectedValue = 1 Then 'For Man
                        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                        ws.Cells("AQ59").Value = arrWDataVal1(0).ToString
                        ws.Cells("AY59").Value = arrWDataVal1(1).ToString
                    ElseIf ddl4m.SelectedValue = 2 Then 'For Machine
                        Dim arrWDataVal2() As String = arrWData(0).Split(",")
                        ws.Cells("AQ61").Value = arrWDataVal2(0).ToString
                        ws.Cells("AY61").Value = arrWDataVal2(1).ToString
                    ElseIf ddl4m.SelectedValue = 3 Then 'For Materials / Parts
                        Dim arrWDataVal3() As String = arrWData(0).Split(",")
                        ws.Cells("AQ63").Value = arrWDataVal3(0).ToString
                        ws.Cells("AY63").Value = arrWDataVal3(1).ToString
                    ElseIf ddl4m.SelectedValue = 3 Then 'For Method
                        Dim arrWDataVal4() As String = arrWData(0).Split(",")
                        ws.Cells("AQ65").Value = arrWDataVal4(0).ToString
                        ws.Cells("AY65").Value = arrWDataVal4(1).ToString
                    End If

                    ' for checking of the 4M which is the Cause and Prevention 7/27/2020
                    'If arrWData.Length = 4 Then
                    '    Dim arrWDataVal1() As String = arrWData(0).Split(",")
                    '    ws.Cells("AQ62").Value = arrWDataVal1(0).ToString
                    '    ws.Cells("AY62").Value = arrWDataVal1(1).ToString

                    '    Dim arrWDataVal2() As String = arrWData(1).Split(",")
                    '    ws.Cells("AQ64").Value = arrWDataVal2(0).ToString
                    '    ws.Cells("AY64").Value = arrWDataVal2(1).ToString

                    '    Dim arrWDataVal3() As String = arrWData(2).Split(",")
                    '    ws.Cells("AQ66").Value = arrWDataVal3(0).ToString
                    '    ws.Cells("AY66").Value = arrWDataVal3(1).ToString

                    '    Dim arrWDataVal4() As String = arrWData(3).Split(",")
                    '    ws.Cells("AQ68").Value = arrWDataVal4(0).ToString
                    '    ws.Cells("AY68").Value = arrWDataVal4(1).ToString

                    'End If

                End If

                Dim _ADData As String = DR("AdjustedRecordData").ToString
                If _ADData <> "" Then
                    Dim arrWData() As String = _ADData.Split("|")
                    If arrWData.Length = 3 Then
                        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                        ws.Cells("U38").Value = arrWDataVal1(0).ToString
                        ws.Cells("AA38").Value = arrWDataVal1(1).ToString
                        ws.Cells("AG38").Value = arrWDataVal1(2).ToString

                        Dim arrWDataVal2() As String = arrWData(1).Split(",")
                        ws.Cells("U39").Value = arrWDataVal2(0).ToString
                        ws.Cells("AA39").Value = arrWDataVal2(1).ToString
                        ws.Cells("AG39").Value = arrWDataVal2(2).ToString

                        Dim arrWDataVal3() As String = arrWData(2).Split(",")
                        ws.Cells("U40").Value = arrWDataVal3(0).ToString
                        ws.Cells("AA40").Value = arrWDataVal3(1).ToString
                        ws.Cells("AG40").Value = arrWDataVal3(2).ToString
                    End If
                End If

                ws.Cells("BE52").Value = DR("TESign").ToString()
                ws.Cells("BE53").Value = DR("PDSign1").ToString()
                ws.Cells("BE54").Value = DR("GLRepairConfirmationBy").ToString() '

                'Temporary Disabled this item due to changes in the TEReport 5/02/2022
                'ws.Cells("BD57").Value = DR("TESign").ToString()

                ws.Cells("M23").Value = DR("DropICCheck").ToString()
                ws.Cells("D25").Value = DR("ReqTestNoNG").ToString()
                ws.Cells("AB23").Value = DR("DropICTreatedBy").ToString()

                'Details of T.E
                ws.Cells("D51").Value = DR("QAction").ToString() 'tbxQAction.Text

                ws.Cells("O29").Value = tbxCI_A3.Text
                ws.Cells("O30").Value = tbxCI_A4.Text
                ws.Cells("O31").Value = tbxCI_B5.Text
                ws.Cells("O32").Value = tbxCI_A6.Text
                ws.Cells("O33").Value = tbxCI_A7.Text

                ws.Cells("S27").Value = tbxCI_B1.Text
                ws.Cells("S28").Value = tbxCI_B2.Text

                ws.Cells("T29").Value = tbxCI_B3.Text
                ws.Cells("T30").Value = tbxCI_B4.Text
                ws.Cells("T31").Value = tbxCI_A5.Text
                ws.Cells("T32").Value = tbxCI_B6.Text
                ws.Cells("T33").Value = tbxCI_B7.Text

                ws.Cells("Y27").Value = tbxCI_C1.Text
                ws.Cells("Y28").Value = tbxCI_C2.Text
                ws.Cells("Y29").Value = tbxCI_C3.Text
                ws.Cells("Y30").Value = tbxCI_C4.Text
                ws.Cells("Y31").Value = tbxCI_C5.Text
                ws.Cells("Y32").Value = tbxCI_C6.Text
                ws.Cells("Y33").Value = tbxCI_C7.Text
                ws.Cells("Y34").Value = tbxCI_C8.Text


                ws.Cells("AH27").Value = tbxCI_D1.Text
                ws.Cells("AH28").Value = tbxCI_D2.Text
                ws.Cells("AH29").Value = tbxCI_D3.Text
                ws.Cells("AH30").Value = tbxCI_D4.Text
                ws.Cells("AH31").Value = tbxCI_D5.Text
                ws.Cells("AH32").Value = tbxCI_D6.Text
                ws.Cells("AH33").Value = tbxCI_D7.Text
                ws.Cells("AH34").Value = tbxCI_D8.Text


                If DR("AccreditorRemarks").ToString <> "" Then


                    If DR("AccreditorRemarks").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("AO91").Value = DR("AccreditorRemarks").ToString
                Else

                    If DR("AccreditorRemarks_Max").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("AO91").Value = DR("AccreditorRemarks_Max").ToString
                End If


                'If DR("AccreditorRemarks").ToString <> "" Then
                '    ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                'End If

                'ws.Cells("AT91").Value = DR("AccreditorRemarks").ToString
                'Adjusted: 02-07-2023
                ' ws.Cells("AO91").Value = DR("AccreditorRemarks").ToString
                'ws.Cells("AZ25").Value = DR("AccreditorPMReply").ToString
                'ws.Cells("E50").Value = Me.getBMWhyInfo(DR("Why4"), "BM4M")
                'ws.Cells("BD65").Value = Me.getBMWhyInfo(DR("Why4"), "BM4M")

                ws.Cells("AB82").Value = DR("ChangePartsName1").ToString
                ws.Cells("AQ82").Value = DR("ChangePartsType1").ToString
                ws.Cells("BE82").Value = DR("ChangePartsQty1").ToString
                'ws.Cells("BC50").Value = If(DR("ChangePartsName1").ToString IsNot "", DR("ChangePartsNewReworked1").ToString, "")

                ws.Cells("AB83").Value = DR("ChangePartsName2").ToString
                ws.Cells("AQ83").Value = DR("ChangePartsType2").ToString
                ws.Cells("BE83").Value = DR("ChangePartsQty2").ToString
                'ws.Cells("BC51").Value = If(DR("ChangePartsName2").ToString IsNot "", DR("ChangePartsNewReworked2").ToString, "")

                ws.Cells("AB84").Value = DR("ChangePartsName3").ToString
                ws.Cells("AQ84").Value = DR("ChangePartsType3").ToString
                ws.Cells("BE84").Value = DR("ChangePartsQty3").ToString
                'ws.Cells("BC52").Value = If(DR("ChangePartsName3").ToString IsNot "", DR("ChangePartsNewReworked3").ToString, "")

                ws.Cells("AB85").Value = DR("ChangePartsName4").ToString
                ws.Cells("AQ85").Value = DR("ChangePartsType4").ToString
                ws.Cells("BE85").Value = DR("ChangePartsQty4").ToString
                'ws.Cells("BC53").Value = If(DR("ChangePartsName4").ToString IsNot "", DR("ChangePartsNewReworked4").ToString, "")

                'Temporary change the formula it should be the time when the GL Approves the request to TE Accept the request plus when it is on hold 2/5/2021
                'Dim wtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("OccurrenceDate").ToString), CDate(DR("PMConfirmGLOPReqDate").ToString)) 'convert it to min instead of hour
                'ws.Cells("AS26").Value = wtTotal.ToString 'WT
                'Dim rtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) 'convert it to min instead of hour
                'ws.Cells("AS28").Value = rtTotal.ToString 'RT


                ' Dim wtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("GLConfirmOPReqDate").ToString), CDate(DR("PMConfirmGLOPReqDate").ToString)) 'convert it to min instead of hour
                Dim TStopTime As String = DR("TotalStopTime").ToString
                If TStopTime = "" Then
                    TStopTime = "0"
                End If
                ' wtTotal = wtTotal + Decimal.Parse(TStopTime)
                ' ws.Cells("AS30").Value = wtTotal.ToString 'WT
                ws.Cells("AS26").Value = DR("WaitingTime1").ToString
                'ws.Cells("AS28").Value = DR("MonitoringTime1").ToString
                ws.Cells("AS28").Value = DR("RepairTime1").ToString
                'Had to update the formula for the repair time and remove the time for the SOCKETPD ON HOLD BM requested 6-28-2021
                'Had to modify the rtTotal so that we could filter the old that doesn't SOCKETPD DATE 7-5-2021 
                'Rey 2022

                Dim DCStartOfRepair As String = DR("StartOfRepair").ToString
                Dim DCEndOfRepair As String = DR("EndOfRepair").ToString
                Dim DCSKCTPDOnHoldDate As String = DR("SKCTPDOnHoldDate").ToString
                Dim DCSKCTPDReleaseDate As String = DR("SKCTPDReleaseDate").ToString

                'Rey 2022
                'Dim rtTotal As Decimal
                'If lblTotalSocketPDtime.Text = "" Or (lblSocketPDOnHold_Date.Text = "" And lblSocketPDOnHold_Release.Text = "") Then
                '    rtTotal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) - Decimal.Parse(TStopTime)
                'Else
                '    rtTotal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) - DateDiff(DateInterval.Minute, CDate(DR("SKCTPDOnHoldDate").ToString), CDate(DR("SKCTPDReleaseDate").ToString)) - Decimal.Parse(TStopTime) 'convert it to min instead of hour
                'End If
                '==================================================================================================================

                'Dim rtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) 'convert it to min instead of hour
                ' rtTotal = rtTotal - Decimal.Parse(TStopTime)
                ' ws.Cells("AS32").Value = rtTotal.ToString 'RT

                'Dim TST As Decimal = wtTotal + rtTotal
                'ws.Cells("AS34").Value = TST.ToString
                ws.Cells("AQ30").Value = Decimal.Parse(DR("WaitingTime1").ToString) + Decimal.Parse(DR("RepairTime1").ToString)
                ws.Cells("BB30").Value = DR("MonitoringTime1").ToString
                'ws.Cells("G50").Value = DR("LotNoForInspection").ToString

                ws.Cells("A91").Value = DR("RepairedByEnd").ToString
                'ws.Cells("H65").Value = Me.getProcCodes(DR("BMCategoryID").ToString, "PMCategory", "PMCategoryID", "PMCategory")
                ws.Cells("F91").Value = ddlOPClassification.SelectedItem.Text

                'ws.Cells("K91").Value = Me.getProcCodes(DR("BMContentID").ToString, "TEContent", "BMContentID", "BMContent")
                'ws.Cells("P91").Value = Me.getProcCodes(DR("BMCaseID").ToString, "TECase", "BMCaseID", "BMCase")
                'ws.Cells("U91").Value = Me.getProcCodes(DR("BMUnitID").ToString, "BMTEUnit", "BMTEUnitID", "BMTEUnit")
                'ws.Cells("Z91").Value = Me.getProcCodes(DR("BMPointID").ToString, "TEPoint", "BMPointID", "BMPoint")
                'ws.Cells("AE91").Value = Me.getProcCodes(DR("BMWorkContentID").ToString, "TEWorkContent", "BMWorkContentID", "BMWorkContent")
                'ws.Cells("AJ91").Value = Me.getProcCodes(DR("BMCauseID").ToString, "TECause ", "BMCauseID", "BMCause")
                'ws.Cells("AO91").Value = Me.getProcCodes(DR("PrevMeasureID").ToString, "TEPREVMeasure", "PREVMeasureID", "PREVMeasure")
                'Modified: 02-07-2023
                'ws.Cells("K91").Value = Me.getProcCodes(DR("BMContentID").ToString, "TEContent", "BMContentID", "BMContent")
                ws.Cells("K91").Value = Me.getProcCodes(DR("BMCaseID").ToString, "TECase", "BMCaseID", "BMCase")
                ws.Cells("P91").Value = Me.getProcCodes(DR("BMUnitID").ToString, "BMTEUnit", "BMTEUnitID", "BMTEUnit")
                ws.Cells("U91").Value = Me.getProcCodes(DR("BMPointID").ToString, "TEPoint", "BMPointID", "BMPoint")
                ws.Cells("Z91").Value = Me.getProcCodes(DR("BMWorkContentID").ToString, "TEWorkContent", "BMWorkContentID", "BMWorkContent")
                ws.Cells("AE91").Value = Me.getProcCodes(DR("BMCauseID").ToString, "TECause ", "BMCauseID", "BMCause")
                ws.Cells("AJ91").Value = Me.getProcCodes(DR("PrevMeasureID").ToString, "TEPREVMeasure", "PREVMeasureID", "PREVMeasure")


                ws.Cells("AL65").Value = DR("AcredINSPN").ToString





                'Treatment
                '    ws_Action.Cells("A2").Value = DR("Treatment1").ToString
                'ws_Action.Cells("A3").Value = DR("Treatment2").ToString
                'ws_Action.Cells("A4").Value = DR("Treatment3").ToString
                'ws_Action.Cells("A5").Value = DR("Treatment4").ToString
                'ws_Action.Cells("A6").Value = DR("Treatment5").ToString

                'ws_Action.Cells("B22").Value = DR("Treatment6").ToString
                'ws_Action.Cells("B26").Value = DR("Treatment7").ToString
                'ws_Action.Cells("B30").Value = DR("Treatment8").ToString
                'ws_Action.Cells("B34").Value = DR("Treatment9").ToString
                'ws_Action.Cells("B38").Value = DR("Treatment10").ToString

                'Add On Data on WorkDetails rev 11/11/2021
                ws.Cells("AF80").Value = DR("WDSetupQty").ToString
                ws.Cells("AR80").Value = DR("WDWIPQty").ToString
                ws.Cells("BD80").Value = DR("WDBoxBoardQty").ToString

                'Add On Data on EDS-CSP Data rev 11/11/2021
                If Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP" Then
                    ws.Cells("I87").Value = DR("ProbeRingBefore").ToString
                    ws.Cells("T87").Value = DR("ProbeRingAfter").ToString
                    ws.Cells("I89").Value = DR("IronPlateBefore").ToString
                    ws.Cells("T89").Value = DR("IronPlateAfter").ToString
                    ws.Cells("Z84").Value = DR("EDSTotalDutNG").ToString
                    ws.Cells("AI84").Value = DR("EDSTotalDutCOUNT").ToString
                    ws.Cells("AA87").Value = DR("StopAddAxisX").ToString
                    ws.Cells("AJ87").Value = DR("StopAddAxisY").ToString
                    ws.Cells("AA89").Value = DR("StartAddAxisX").ToString
                    ws.Cells("AJ89").Value = DR("StartAddAxisY").ToString
                    ws.Cells("AT87").Value = DR("OverDriveBefore").ToString
                    ws.Cells("BC87").Value = DR("OverDriveAFter").ToString
                Else
                End If

                ''~~~~~~~~~~~~~~~~~~~~~~~~~~TE TEMPLATE        
                Dim _QCData_QC As String = DR("QcJudgement").ToString
                If _QCData_QC <> "" Then
                    Dim arrQCData() As String = _QCData_QC.Split("|")

                    Dim arrQCDataVal6() As String = arrQCData(0).Split(",")
                    If (arrQCDataVal6(1) = "Pass" Or arrQCDataVal6(1) = "Yes") And arrQCDataVal6(1) <> "" And arrQCDataVal6(1) <> "0" Then
                        ws.Cells("AE73").Value = "Yes"
                    Else
                        ws.Cells("AE73").Value = "N/A"
                    End If
                    If (arrQCDataVal6(0) = "Pass" Or arrQCDataVal6(0) = "Yes") And arrQCDataVal6(0) <> "" And arrQCDataVal6(0) <> "0" Then
                        ws.Cells("AC73").Value = "Yes"
                    Else
                        ws.Cells("AC73").Value = "N/A"
                    End If




                End If
                Dim _QCData As String = DR("QualityCheckData").ToString
                If _QCData <> "" Then
                    Dim arrQCData() As String = _QCData.Split("|")
                    'Change Length from 14 to 15 an update for the changes made in the TEReport rev 5/02/2022
                    If arrQCData.Length = 14 Or arrQCData.Length = 15 Then


                        Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                        If (arrQCDataVal1(1) = "Pass" Or arrQCDataVal1(1) = "Yes") And arrQCDataVal1(1) <> "" And arrQCDataVal1(1) <> "0" Then
                            ws.Cells("AE59").Value = "Yes"
                        Else
                            ws.Cells("AE59").Value = "N/A"
                        End If
                        'If (arrQCDataVal1(0) = "Pass" Or arrQCDataVal1(0) = "Yes") And arrQCDataVal1(0) <> "" And arrQCDataVal1(0) <> "0" Then
                        '    ws.Cells("AC59").Value = arrQCDataVal1(0).ToString
                        '    'Else
                        '    '    ws.Cells("AC59").Value = "N/A"
                        'End If

                        Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                        If (arrQCDataVal2(1) = "Pass" Or arrQCDataVal2(1) = "Yes") And arrQCDataVal2(1) <> "" And arrQCDataVal2(1) <> "0" Then
                            ws.Cells("AE60").Value = "Yes"
                        Else
                            ws.Cells("AE60").Value = "N/A"
                        End If
                        If (arrQCDataVal2(0) = "Pass" Or arrQCDataVal2(0) = "Yes") And arrQCDataVal2(0) <> "" And arrQCDataVal2(0) <> "0" Then
                            ws.Cells("AC60").Value = "Yes"
                        Else
                            ws.Cells("AC60").Value = "N/A"
                        End If

                        Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                        If (arrQCDataVal3(1) = "Pass" Or arrQCDataVal3(1) = "Yes") And arrQCDataVal3(1) <> "" And arrQCDataVal3(1) <> "0" Then
                            ws.Cells("AE61").Value = "Yes"
                        Else
                            ws.Cells("AE61").Value = "N/A"
                        End If
                        If (arrQCDataVal3(0) = "Pass" Or arrQCDataVal3(0) = "Yes") And arrQCDataVal3(0) <> "" And arrQCDataVal3(0) <> "0" Then
                            ws.Cells("AC61").Value = "Yes"
                        Else
                            ws.Cells("AC61").Value = "N/A"
                        End If

                        Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                        If (arrQCDataVal4(1) = "Pass" Or arrQCDataVal4(1) = "Yes") And arrQCDataVal4(1) <> "" And arrQCDataVal4(1) <> "0" Then
                            ws.Cells("AE62").Value = "Yes"
                        Else
                            ws.Cells("AE62").Value = "N/A"
                        End If
                        'If (arrQCDataVal4(0) = "Pass" Or arrQCDataVal4(0) = "Yes") And arrQCDataVal4(0) <> "" And arrQCDataVal4(0) <> "0" Then
                        '    ws.Cells("AC62").Value = arrQCDataVal4(1).ToString
                        '    'Else
                        '    '    ws.Cells("AC62").Value = "N/A"
                        'End If

                        Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                        If (arrQCDataVal5(1) = "Pass" Or arrQCDataVal5(1) = "Yes") And arrQCDataVal5(1) <> "" And arrQCDataVal5(1) <> "0" Then
                            ws.Cells("AE63").Value = "Yes"
                        Else
                            ws.Cells("AE63").Value = "N/A"
                        End If
                        If (arrQCDataVal5(0) = "Pass" Or arrQCDataVal5(0) = "Yes") And arrQCDataVal5(0) <> "" And arrQCDataVal5(0) <> "0" Then
                            ws.Cells("AC63").Value = arrQCDataVal5(0).ToString
                        Else
                            ws.Cells("AC63").Value = "N/A"
                        End If

                        Dim arrQCDataVal6() As String = arrQCData(5).Split(",")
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

                        Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                        If (arrQCDataVal7(1) = "Pass" Or arrQCDataVal7(1) = "Yes") And arrQCDataVal7(1) <> "" And arrQCDataVal7(1) <> "0" Then
                            ws.Cells("AE64").Value = "Yes"
                        Else
                            ws.Cells("AE64").Value = "N/A"
                        End If
                        If (arrQCDataVal7(0) = "Pass" Or arrQCDataVal7(0) = "Yes") And arrQCDataVal7(0) <> "" And arrQCDataVal7(0) <> "0" Then
                            ws.Cells("AC64").Value = "Yes"
                        Else
                            ws.Cells("AC64").Value = "N/A"
                        End If

                        Dim arrQCDataVal8() As String = arrQCData(7).Split(",")
                        If (arrQCDataVal8(1) = "Pass" Or arrQCDataVal8(1) = "Yes") And arrQCDataVal8(1) <> "" And arrQCDataVal8(1) <> "0" Then
                            ws.Cells("AE65").Value = "Yes"
                        Else
                            ws.Cells("AE65").Value = "N/A"
                        End If
                        'If (arrQCDataVal8(0) = "Pass" Or arrQCDataVal8(0) = "Yes") And arrQCDataVal8(0) <> "" And arrQCDataVal8(0) <> "0" Then
                        '    ws.Cells("AC65").Value = arrQCDataVal8(0).ToString
                        '    'Else
                        '    '    ws.Cells("AC66").Value = "N/A"
                        'End If

                        Dim arrQCDataVal9() As String = arrQCData(8).Split(",")
                        If (arrQCDataVal9(1) = "Pass" Or arrQCDataVal9(1) = "Yes") And arrQCDataVal9(1) <> "" And arrQCDataVal9(1) <> "0" Then
                            ws.Cells("AE66").Value = "Yes"
                        Else
                            ws.Cells("AE66").Value = "N/A"
                        End If
                        If (arrQCDataVal9(0) = "Pass" Or arrQCDataVal9(0) = "Yes") And arrQCDataVal9(0) <> "" And arrQCDataVal9(0) <> "0" Then
                            ws.Cells("AC66").Value = "Yes"
                        Else
                            ws.Cells("AC66").Value = "N/A"
                        End If

                        Dim arrQCDataVal10() As String = arrQCData(9).Split(",")
                        If (arrQCDataVal10(1) = "Pass" Or arrQCDataVal10(1) = "Yes") And arrQCDataVal10(1) <> "" And arrQCDataVal10(1) <> "0" Then
                            ws.Cells("AE67").Value = "Yes"
                        Else
                            ws.Cells("AE67").Value = "N/A"
                        End If
                        'If (arrQCDataVal10(0) = "Pass" Or arrQCDataVal10(0) = "Yes") And arrQCDataVal10(0) <> "" And arrQCDataVal10(0) <> "0" Then
                        '    ws.Cells("AC67").Value = arrQCDataVal10(0).ToString
                        '    'Else
                        '    '    ws.Cells("AC68").Value = "N/A"
                        'End If

                        Dim arrQCDataVal11() As String = arrQCData(10).Split(",")
                        If (arrQCDataVal11(1) = "Pass" Or arrQCDataVal11(1) = "Yes") And arrQCDataVal11(1) <> "" And arrQCDataVal11(1) <> "0" Then
                            ws.Cells("AE68").Value = "Yes"
                        Else
                            ws.Cells("AE68").Value = "N/A"
                        End If
                        If (arrQCDataVal11(0) = "Pass" Or arrQCDataVal11(0) = "Yes") And arrQCDataVal11(0) <> "" And arrQCDataVal11(0) <> "0" Then
                            ws.Cells("AC68").Value = "Yes"
                        Else
                            ws.Cells("AC68").Value = "N/A"
                        End If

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

                        Dim arrQCDataVal13() As String = arrQCData(12).Split(",")
                        If (arrQCDataVal13(1) = "Pass" Or arrQCDataVal13(1) = "Yes") And arrQCDataVal13(1) <> "" And arrQCDataVal13(1) <> "0" Then
                            ws.Cells("AE70").Value = "Yes"
                        Else
                            ws.Cells("AE70").Value = "N/A"
                        End If
                        'If (arrQCDataVal13(0) = "Pass" Or arrQCDataVal13(0) = "Yes") And arrQCDataVal13(0) <> "" And arrQCDataVal13(0) <> "0" Then
                        '    ws.Cells("AC70").Value = arrQCDataVal13(0).ToString
                        '    'Else
                        '    '    ws.Cells("AC71").Value = "N/A"
                        'End If

                        Dim arrQCDataVal14() As String = arrQCData(13).Split(",")
                        If (arrQCDataVal14(1) = "Pass" Or arrQCDataVal14(1) = "Yes") And arrQCDataVal14(1) <> "" And arrQCDataVal14(1) <> "0" Then
                            ws.Cells("AE74").Value = "Yes"
                        Else
                            ws.Cells("AE74").Value = "N/A"
                        End If
                        'If (arrQCDataVal14(0) = "Pass" Or arrQCDataVal14(0) = "Yes") And arrQCDataVal14(0) <> "" And arrQCDataVal14(0) <> "0" Then
                        '    ws.Cells("AC74").Value = arrQCDataVal14(0).ToString
                        'Else
                        '    ws.Cells("AC74").Value = "N/A"
                        'End If

                        If arrQCData.Length = 15 Then
                            'Additional Item update for the changes made in the TEReport rev 5/02/2022
                            Dim arrQCDataVal15() As String = arrQCData(14).Split(",")
                            'If arrQCDataVal15(1) = "Yes" Then
                            '    ws.Cells("AE73").Value = arrQCDataVal15(1)
                            '    ws.Cells("O74").Value = arrQCDataVal15(0)
                            'ElseIf arrQCDataVal15(1) = "No" Then
                            '    ws.Cells("AE73").Value = arrQCDataVal15(1)
                            '    ws.Cells("O74").Value = "No"
                            'Else
                            '    ws.Cells("AE73").Value = arrQCDataVal15(1)
                            '    ws.Cells("O74").Value = "NA"
                            'End If
                            If (arrQCDataVal15(1) = "Yes" Or arrQCDataVal15(1) = "Pass") And arrQCDataVal15(1) <> "" And arrQCDataVal15(1) <> "0" Then
                                ws.Cells("AE73").Value = "Yes"
                                ws.Cells("O74").Value = arrQCDataVal15(0)
                            Else
                                ws.Cells("AE73").Value = "N/A"
                                ws.Cells("O74").Value = ""
                            End If
                        Else
                            ws.Cells("AE73").Value = "N/A"
                            ws.Cells("O74").Value = ""
                        End If


                    Else

                        '''''''''Is this occurred in ALL DUT or channel during low 
                        Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                        'If (arrQCDataVal1(0) = "Pass" Or arrQCDataVal1(0) = "Yes") And arrQCDataVal1(0) <> "" And arrQCDataVal1(0) <> "0" Then
                        '    ws.Cells("AC59").Value = arrQCDataVal1(0).ToString
                        'End If

                        If (arrQCDataVal1(1) = "Pass" Or arrQCDataVal1(1) = "Yes") And arrQCDataVal1(1) <> "" And arrQCDataVal1(1) <> "0" Then
                            ws.Cells("AE59").Value = "Yes"
                        Else
                            ws.Cells("AE59").Value = "N/A"
                        End If


                        ''''''''''Confirm device name, lot slip vs. OIS?	
                        Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                        If (arrQCDataVal2(0) = "Pass" Or arrQCDataVal2(0) = "Yes") And arrQCDataVal2(0) <> "" And arrQCDataVal2(0) <> "0" Then
                            ws.Cells("AC60").Value = "Yes"
                        Else
                            ws.Cells("AC60").Value = "N/A"
                        End If
                        If (arrQCDataVal2(1) = "Pass" Or arrQCDataVal2(1) = "Yes") And arrQCDataVal2(1) <> "" And arrQCDataVal2(1) <> "0" Then
                            ws.Cells("AE60").Value = "Yes"
                        Else
                            ws.Cells("AE60").Value = "N/A"
                        End If


                        '''''''''''Confirm program name load vs. OIS? 
                        Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                        If (arrQCDataVal3(0) = "Pass" Or arrQCDataVal3(0) = "Yes") And arrQCDataVal3(0) <> "" And arrQCDataVal3(0) <> "0" Then
                            ws.Cells("AC61").Value = "Yes"
                        Else
                            ws.Cells("AC61").Value = "N/A"
                        End If
                        If (arrQCDataVal3(1) = "Pass" Or arrQCDataVal3(1) = "Yes") And arrQCDataVal3(1) <> "" And arrQCDataVal3(1) <> "0" Then
                            ws.Cells("AE61").Value = "Yes"
                        Else
                            ws.Cells("AE61").Value = "N/A"
                        End If


                        ''''''''''''A-Disk Used? / System Version Check 
                        Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                        'If (arrQCDataVal4(0) = "Pass" Or arrQCDataVal4(0) = "Yes") And arrQCDataVal4(0) <> "" And arrQCDataVal4(0) <> "0" Then
                        '    ws.Cells("AC62").Value = arrQCDataVal4(1).ToString
                        'End If
                        If (arrQCDataVal4(1) = "Pass" Or arrQCDataVal4(1) = "Yes") And arrQCDataVal4(1) <> "" And arrQCDataVal4(1) <> "0" Then
                            ws.Cells("AE62").Value = "Yes"
                        Else
                            ws.Cells("AE62").Value = "N/A"
                        End If

                        ''''''''''''''Need to conduct repeat accuracy check in 
                        Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                        If (arrQCDataVal5(0) = "Pass" Or arrQCDataVal5(0) = "Yes") And arrQCDataVal5(0) <> "" And arrQCDataVal5(0) <> "0" Then
                            ws.Cells("AC63").Value = arrQCDataVal5(0).ToString
                        Else
                            ws.Cells("AC63").Value = "N/A"
                        End If
                        If (arrQCDataVal5(1) = "Pass" Or arrQCDataVal5(1) = "Yes") And arrQCDataVal5(1) <> "" And arrQCDataVal5(1) <> "0" Then
                            ws.Cells("AE63").Value = "Yes"
                        Else
                            ws.Cells("AE63").Value = "N/A"
                        End If

                        ''''''''''''''''''''Lot Monitoring (Bunrui/ mix check) 10 pcs. Min
                        Dim arrQCDataVal6() As String = arrQCData(5).Split(",")
                        If (arrQCDataVal6(0) = "Pass" Or arrQCDataVal6(0) = "Yes") And arrQCDataVal6(0) <> "" And arrQCDataVal6(0) <> "0" Then
                            ws.Cells("AC72").Value = "Yes"
                        Else
                            ws.Cells("AC72").Value = "N/A"
                        End If
                        If (arrQCDataVal6(1) = "Pass" Or arrQCDataVal6(1) = "Yes") And arrQCDataVal6(1) <> "" And arrQCDataVal6(1) <> "0" Then
                            ws.Cells("AE72").Value = "Yes"
                        Else
                            ws.Cells("AE72").Value = "N/A"
                        End If

                        '''''''''''''''''''External Accessories Connected/Power    On 
                        Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                        If (arrQCDataVal7(0) = "Pass" Or arrQCDataVal7(0) = "Yes") And arrQCDataVal7(0) <> "" And arrQCDataVal7(0) <> "0" Then
                            ws.Cells("AC64").Value = "Yes"
                        Else
                            ws.Cells("AC64").Value = "N/A"
                        End If
                        If (arrQCDataVal7(1) = "Pass" Or arrQCDataVal7(1) = "Yes") And arrQCDataVal7(1) <> "" And arrQCDataVal7(1) <> "0" Then
                            ws.Cells("AE64").Value = "Yes"
                        Else
                            ws.Cells("AE64").Value = "N/A"
                        End If

                        ''''''''''''''''''Last test no.check ( Test no. 
                        Dim arrQCDataVal8() As String = arrQCData(8).Split(",")
                        If (arrQCDataVal8(1) = "Pass" Or arrQCDataVal8(1) = "Yes") And arrQCDataVal8(1) <> "" And arrQCDataVal8(1) <> "0" Then
                            ws.Cells("AE65").Value = "Yes"
                        Else
                            ws.Cells("AE65").Value = "N/A"
                        End If


                        '''''''''''''''''TELEKO check with evidence(m/c print-out or picture).
                        Dim arrQCDataVal9() As String = arrQCData(9).Split(",")
                        If (arrQCDataVal9(0) = "Pass" Or arrQCDataVal9(0) = "Yes") And arrQCDataVal9(0) <> "" And arrQCDataVal9(0) <> "0" Then
                            ws.Cells("AC66").Value = "Yes"
                        Else
                            ws.Cells("AC66").Value = "N/A"
                        End If
                        If (arrQCDataVal9(1) = "Pass" Or arrQCDataVal9(1) = "Yes") And arrQCDataVal9(1) <> "" And arrQCDataVal9(1) <> "0" Then
                            ws.Cells("AE66").Value = "Yes"
                        Else
                            ws.Cells("AE66").Value = "N/A"
                        End If

                        '''''''''''''''''''''Tester Boards History Up-dated? (if boards was changed)
                        Dim arrQCDataVal10() As String = arrQCData(10).Split(",")
                        If (arrQCDataVal10(1) = "Pass" Or arrQCDataVal10(1) = "Yes") And arrQCDataVal10(1) <> "" And arrQCDataVal10(1) <> "0" Then
                            ws.Cells("AE67").Value = "Yes"
                        Else
                            ws.Cells("AE67").Value = "N/A"
                        End If


                        '''''''''''''Andon to PD GL Conduct affected lots retrieval?
                        Dim arrQCDataVal11() As String = arrQCData(11).Split(",")
                        If (arrQCDataVal11(0) = "Pass" Or arrQCDataVal11(0) = "Yes") And arrQCDataVal11(0) <> "" And arrQCDataVal11(0) <> "0" Then
                            ws.Cells("AC68").Value = "Yes"
                        Else
                            ws.Cells("AC68").Value = "N/A"
                        End If
                        If (arrQCDataVal11(1) = "Pass" Or arrQCDataVal11(1) = "Yes") And arrQCDataVal11(1) <> "" And arrQCDataVal11(1) <> "0" Then
                            ws.Cells("AE68").Value = "Yes"
                        Else
                            ws.Cells("AE68").Value = "N/A"
                        End If


                        ''''''''''''5’S Check (Tester drawer, cover and screw are all complete and properly returned?)
                        Dim arrQCDataVal12() As String = arrQCData(12).Split(",")
                        If (arrQCDataVal12(0) = "Pass" Or arrQCDataVal12(0) = "Yes") And arrQCDataVal12(0) <> "" And arrQCDataVal12(0) <> "0" Then
                            ws.Cells("AC69").Value = "Yes"
                        Else
                            ws.Cells("AC69").Value = "N/A"
                        End If
                        If (arrQCDataVal12(1) = "Pass" Or arrQCDataVal12(1) = "Yes") And arrQCDataVal12(1) <> "" And arrQCDataVal12(1) <> "0" Then
                            ws.Cells("AE69").Value = "Yes"
                        Else
                            ws.Cells("AE69").Value = "N/A"
                        End If


                        '''''''''''''''Tester Network Connection?  (is it properly connect?)
                        Dim arrQCDataVal13() As String = arrQCData(13).Split(",")
                        If (arrQCDataVal13(1) = "Pass" Or arrQCDataVal13(1) = "Yes") And arrQCDataVal13(1) <> "" And arrQCDataVal13(1) <> "0" Then
                            ws.Cells("AE70").Value = "Yes"
                        Else
                            ws.Cells("AE70").Value = "N/A"
                        End If


                        '''''''''''''''If yes, What is the tester Serial Number (
                        Dim arrQCDataVal14() As String = arrQCData(15).Split(",")

                        If (arrQCDataVal14(1) = "Pass" Or arrQCDataVal14(1) = "Yes") And arrQCDataVal14(1) <> "" And arrQCDataVal14(1) <> "0" Then
                            ws.Cells("AE73").Value = "Yes"
                            ws.Cells("O74").Value = arrQCDataVal14(0).ToString
                        Else
                            ws.Cells("AE73").Value = "N/A"
                            ws.Cells("O74").Value = ""
                        End If

                    End If

                    ws.Cells("K72").Value = DR("DropICCheckAfterWork").ToString
                    ws.Cells("W72").Value = DR("DropICCheckBy").ToString
                End If

                ws.Cells("N60").Value = DR("LotSlipvsOIS").ToString
                ws.Cells("N61").Value = DR("LoadOIS").ToString
                ws.Cells("Y61").Value = DR("LoadTestFlow").ToString
                ws.Cells("O62").Value = DR("FTADisk").ToString
                If ((tbxExternalAccessories_B.Text.Contains("N/A")) Or (tbxExternalAccessories_B.Text = "")) And (tbxExternalAccessories.Text <> "") Then
                    ws.Cells("V64").Value = ""
                    ' ws.Pictures.Add(Server.MapPath("~/images/A.png"), "Z64", 12, 13.5, LengthUnit.Pixel)
                    ws.Cells("V64").Value = DR("ExternalAccessories").ToString
                Else
                    ws.Cells("Z64").Value = ""
                    'ws.Pictures.Add(Server.MapPath("~/images/B.png"), "AA64", 12, 13.5, LengthUnit.Pixel)
                    ws.Cells("Z64").Value = DR("ExternalAccessories_B").ToString
                End If

                ws.Cells("L65").Value = DR("LastTestNoCheck").ToString
                ws.Cells("K71").Value = DR("DropICCheckAfterWork").ToString
                ws.Cells("W71").Value = DR("DropICCheckBy").ToString

                ws.Cells("K77").Value = DR("BoxChangedfrom").ToString
                ws.Cells("S77").Value = DR("BoxChangedTo").ToString

                ws.Cells("L78").Value = DR("TesterChangeFrom").ToString
                ws.Cells("U78").Value = DR("TesterChangeTo").ToString

                ws.Cells("P83").Value = DR("QItemsNoIC").ToString

                If DR("QItemsYN1").ToString = "Yes" Then
                    ws.Cells("V80").Value = DR("QItemsYN1").ToString
                Else
                    ws.Cells("V80").Value = "N/A"
                End If

                If DR("QItemsYN2").ToString = "Yes" Then
                    ws.Cells("V81").Value = DR("QItemsYN2").ToString
                Else
                    ws.Cells("V81").Value = "N/A"
                End If

                If DR("QItemsYN3").ToString = "Yes" Then
                    ws.Cells("V82").Value = DR("QItemsYN3").ToString
                Else
                    ws.Cells("V82").Value = "N/A"
                End If

                If DR("QItemsYN4").ToString = "Yes" Then
                    ws.Cells("V83").Value = DR("QItemsYN4").ToString
                Else
                    ws.Cells("V83").Value = "N/A"
                End If

                If DR("QItemsYN5").ToString = "Yes" Then
                    ws.Cells("V84").Value = DR("QItemsYN5").ToString
                Else
                    ws.Cells("V84").Value = "N/A"
                End If

                'If getProbe() = "" Or getProbe() = DBNull.Value.ToString Then
                '    ws.Cells("V85").Value = "N/A"
                'Else
                '    ws.Cells("V85").Value = getProbe()
                'End If

                'If getProbeAccountNumber() = "" Or getProbeAccountNumber() = DBNull.Value.ToString() Then
                '    ws.Cells("P85").Value = ""
                'Else
                '    ws.Cells("P85").Value = getProbeAccountNumber()
                'End If

                ws.Cells("H60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("H61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("H62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("K60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("K61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("K62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("N60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("N61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("N62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("Q60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Q61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Q62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("T60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("T61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("T62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("W60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("W61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("W62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("Y60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Y61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Y62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("AB60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("AB61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("AB62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center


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


                If DR("BMStatusID") = "14" Then
                    If DR("AcredPMCategoryID").ToString <> DR("PMCategoryID").ToString Then
                        ws.Cells(72, 4).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                        ws.Cells("F91").Value = ddlAcceditorBMCategory.SelectedItem.Text 'Me.getProcCodes(DR("AcredPMCategoryID").ToString, "PMCategory", "PMCategoryID", "PMCategory")
                    End If

                    'Removed: 02-07-2023
                    'If DR("AcredBMContentID").ToString <> DR("BMContentID").ToString Then
                    '    ws.Cells(72, 7).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    '    ws.Cells("K91").Value = ddlAccBMContentID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMContentID").ToString, "BMContent", "BMContentID", "BMContent")
                    'End If

                    If DR("AcredBMCaseID").ToString <> DR("BMCaseID").ToString Then
                        ws.Cells(72, 10).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                        ws.Cells("K91").Value = ddlAccRequestItem.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMCaseID").ToString, "BMCase", "BMCaseID", "BMCase")
                    End If

                    If DR("AcredBMMCUnitID").ToString <> DR("BMUnitID").ToString Then
                        ws.Cells(72, 13).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                        ws.Cells("P91").Value = ddlACCBMUnitID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMMCUnitID").ToString, "BMMCUnit", "BMMCUnitID", "BMMCUnit")
                    End If

                    'If DR("AcredBMPointID").ToString <> DR("BMPointID").ToString Then
                    '    ws.Cells(72, 16).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    '    ws.Cells("AE69").Value = Me.getProcCodes(DR("AcredBMPointID").ToString, "BMPoint", "BMPointID", "BMPoint")
                    'End If

                    If DR("AcredBMWorkContentID").ToString <> DR("BMWorkContentID").ToString Then
                        ws.Cells(72, 19).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                        ws.Cells("Z91").Value = ddlBMACCWorkContentID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMWorkContentID").ToString, "BMWorkContent", "BMWorkContentID", "BMWorkContent")
                    End If

                    If DR("Why4").ToString <> DR("AcredBMCauseID").ToString Then
                        ws.Cells(72, 22).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                        ws.Cells("AE91").Value = ddlBMACCCauseID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMCauseID").ToString, "BMWhy", "BMWhyID", "BMWhy")
                    End If

                    'If DR("AcredPREVMeasureID").ToString <> DR("PrevMeasureID").ToString Then
                    '    ws.Cells(72, 25).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    '    ws.Cells("Y74").Value = Me.getProcCodes(DR("AcredPREVMeasureID").ToString, "PREVMeasure", "PREVMeasureID", "PREVMeasure")
                    'End If
                End If


                ws = wb.Worksheets(1)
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


                Try


                    ws.Cells("A2").Value = DR("ExternalAccessories").ToString
                    ws.Cells("B2").Value = DR("ExternalAccessories_B").ToString



                    Dim arrCPData1() As String = DR("ExternalAccessoriesData").ToString.Split("|")
                    If arrCPData1.Length <> 0 Then


                        Dim arrCPDataVal2() As String = arrCPData1(0).Split(",")
                        If arrCPDataVal2.Length <> 0 Then
                            ws.Cells("A3").Value = arrCPDataVal2(0)
                            ws.Cells("B3").Value = arrCPDataVal2(1)
                        End If

                        Dim arrCPDataVal3() As String = arrCPData1(1).Split(",")
                        If arrCPDataVal3.Length <> 0 Then
                            ws.Cells("A4").Value = arrCPDataVal3(0)
                            ws.Cells("B4").Value = arrCPDataVal3(1)
                        End If


                        Dim arrCPDataVal4() As String = arrCPData1(2).Split(",")
                        If arrCPDataVal4.Length <> 0 Then
                            ws.Cells("A5").Value = arrCPDataVal4(0)
                            ws.Cells("B5").Value = arrCPDataVal4(1)
                        End If

                        Dim arrCPDataVa5() As String = arrCPData1(3).Split(",")
                        If arrCPDataVal4.Length <> 0 Then
                            ws.Cells("A6").Value = arrCPDataVa5(0)
                            ws.Cells("B6").Value = arrCPDataVa5(1)
                        End If
                    End If



                    Dim arr() As String = DR("QualityCheckData").ToString.Split("|")
                    If arr.Length <> 0 Then
                        Dim arrCPDataVal7() As String = arr(6).Split(",")
                        ws.Cells("C2").Value = arrCPDataVal7(0)
                        ws.Cells("D2").Value = arrCPDataVal7(1)
                    End If
                Catch ex As Exception

                End Try



                'ws.Cells("AT91").Value = tbxAccreditorRemarks.Text
                'Adjusted: 02-07-2023
                'ws.Cells("AO91").Value = tbxAccreditorRemarks.Text

                'Total Waiting Time/Stop Time
                'ws.Cells("AS30").Value = DR("TotalStopTime").ToString

                'ws.Cells("H69").Style.ShrinkToFit = True 'PM Category
                'ws.Cells("N69").Style.ShrinkToFit = True 'BM Content
                'ws.Cells("T69").Style.ShrinkToFit = True 'Case
                'ws.Cells("Z69").Style.ShrinkToFit = True 'Machine Unit
                'ws.Cells("AE69").Style.ShrinkToFit = True 'Position
                'ws.Cells("AJ69").Style.ShrinkToFit = True 'Work Content
                'ws.Cells("AO69").Style.ShrinkToFit = True 'BM Cause
                'ws.Cells("Y72").Style.ShrinkToFit = True 'Preventive Measure


                ws.PrintOptions.BottomMargin = (0)
                ws.PrintOptions.LeftMargin = (0)
                ws.PrintOptions.TopMargin = (0)
                ws.PrintOptions.RightMargin = (0)
                ws.PrintOptions.FitToPage = False
                ws.PrintOptions.PaperType = PaperType.A4
                ws.PrintOptions.HorizontalCentered = True
                ws.PrintOptions.VerticalCentered = True
                ws.PrintOptions.Portrait = True



                Dim response As HttpResponse = Me.Response
                If isPdf = True Then
                    wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".pdf", New GemBox.Spreadsheet.PdfSaveOptions() With {.SelectionType = SelectionType.EntireFile})
                Else
                    wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".xlsx")
                End If

            Loop

        End If
        'nath 2022

        oConn.Close()


    End Sub
    Private Function getProcCodes(procCodeID As String, tableName As String, procCodeIDCrit As String, retValue As String) As String
        Dim oConn As New SqlConnection
        Dim pCodes As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT " & retValue & " FROM " & tableName & " Where " & procCodeIDCrit & "=" & procCodeID & ""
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
                Return "~/images/PBox2.png"
            Case "Failed"
                Return "~/images/FBox2.png"
            Case Else
                Return "~/images/PFNBox2.png"
        End Select
    End Function

    Private Function RetABCImg(valABC As String) As String
        Select Case valABC.Trim
            Case "A"
                Return "~/images/ABox.png"
            Case "B"
                Return "~/images/BBox.png"
            Case "C"
                Return "~/images/CBox.png"
            Case Else
                Return "~/images/NBox.png"
        End Select
    End Function

    Private Function RetABCImg2(valABC As String) As String
        Select Case valABC.Trim
            Case "A"
                Return "~/images/ABox2_.png"
            Case "C"
                Return "~/images/CBox2_.png"
            Case Else
                Return "~/images/AC2_.png"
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

End Class
