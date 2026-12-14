
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE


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

    Private Function GetBinCat() As String
        Dim strData As String = ""

        If Me.tbxBinCat.Text <> "" Then

            strData = Me.tbxBinCat.Text

        Else

            strData = IIf(chkbin6.Checked = True, "6", "")
            strData += IIf(chkbin7.Checked = True, ",7", ",")
            strData += IIf(chkbin8.Checked = True, ",8", ",")
            strData += IIf(chkbin9.Checked = True, ",9", ",")
            strData += IIf(chkbin10.Checked = True, ",10", ",")
            strData += IIf(chkbin11.Checked = True, ",11", ",")
            strData += IIf(chkbin12.Checked = True, ",12", ",")
            strData += IIf(chkbin13.Checked = True, ",13", ",")
            strData += IIf(chkbin14.Checked = True, ",14", ",")
            strData += IIf(chkbin15.Checked = True, ",15", ",")
            strData += IIf(chkbin16.Checked = True, ",16", ",")
            strData += IIf(chkbin17.Checked = True, ",17", ",")
            strData += IIf(chkbin18.Checked = True, ",18", ",")
            strData += IIf(chkbin19.Checked = True, ",19", ",")
            strData += IIf(chkbin29.Checked = True, ",29", ",")
            strData += IIf(chkbin30.Checked = True, ",30", ",")
            strData += IIf(chkbin31.Checked = True, ",31", ",")
            strData += IIf(chkbin32.Checked = True, ",N/A", ",")
        End If

        Return strData

    End Function
    Private Function GetDUT() As String
        Dim strData As String = ""
        'Temporary remove due to changes made in he DUT box 6/17/2021
        'strData += Me.tbxDUT1.Text & "," & Me.tbxDUT2.Text & "," & Me.tbxDUT3.Text & "," & Me.tbxDUT4.Text & "," & Me.tbxDUT5.Text & "," & Me.tbxDUT6.Text & "," & Me.tbxDUT7.Text & "," & Me.tbxDUT8.Text

        'need to modify this code capable of catering check box value 6/18/2021
        strData = IIf(chkboxDUT1.Checked = True, "A/1", "")
        strData += IIf(chkboxDUT2.Checked = True, ",B/2", ",")
        strData += IIf(chkboxDUT3.Checked = True, ",C/3", ",")
        strData += IIf(chkboxDUT4.Checked = True, ",D/4", ",")
        strData += IIf(chkboxDUT5.Checked = True, ",E/5", ",")
        strData += IIf(chkboxDUT6.Checked = True, ",F/6", ",")
        strData += IIf(chkboxDUT7.Checked = True, ",G/7", ",")
        strData += IIf(chkboxDUT8.Checked = True, ",H/8", ",")
        strData += IIf(chkboxDUT9.Checked = True, ",Others", ",")

        Return strData

    End Function

    Private Function GetItemTotalQTYData() As String
        Dim strData As String = ""
        strData += Me.tbxCheckedBy1.Text & "," & Me.tbxPass1.Text & "," & Me.tbxFail1.Text & "," & Me.tbxTTL1.Text & "," & Me.tbxVisual1.Text
        strData += "|" & Me.tbxCheckedBy2.Text & "," & Me.tbxPass2.Text & "," & Me.tbxFail2.Text & "," & Me.tbxTTL2.Text & "," & Me.tbxVisual2.Text
        Return strData
    End Function

    Private Function Get4MData() As String
        Dim strData As String = ""
        strData += Me.tbx4MCause1.Text & "," & Me.tbx4MPrev1.Text
        Return strData
    End Function

    Private Function GetCheckItemData() As String
        Dim strData As String = ""
        strData += "" & "," & Me.tbxCI_B1.Text & "," & Me.tbxCI_C1.Text & "," & Me.tbxCI_D1.Text
        strData += "|" & "" & "," & Me.tbxCI_B2.Text & "," & Me.tbxCI_C2.Text & "," & Me.tbxCI_D2.Text
        strData += "|" & Me.tbxCI_A3.Text & "," & Me.tbxCI_B3.Text & "," & Me.tbxCI_C3.Text & "," & Me.tbxCI_D3.Text
        strData += "|" & Me.tbxCI_A4.Text & "," & Me.tbxCI_B4.Text & "," & Me.tbxCI_C4.Text & "," & Me.tbxCI_D4.Text
        strData += "|" & Me.tbxCI_A5.Text & "," & Me.tbxCI_B5.Text & "," & Me.tbxCI_C5.Text & "," & Me.tbxCI_D5.Text
        strData += "|" & Me.tbxCI_A6.Text & "," & Me.tbxCI_B6.Text & "," & Me.tbxCI_C6.Text & "," & Me.tbxCI_D6.Text
        strData += "|" & Me.tbxCI_A7.Text & "," & Me.tbxCI_B7.Text & "," & Me.tbxCI_C7.Text & "," & Me.tbxCI_D7.Text
        strData += "|" & "" & "," & "" & "," & Me.tbxCI_C8.Text & "," & Me.tbxCI_D8.Text

        Return strData
    End Function

    Private Function GetAdjustedRecordData() As String
        Dim dt As DataTable = Nothing

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        oCmd = New SqlCommand("INSERT INTO [dbo].[VRNumber] (bmID, VRNumber1, VRNumber2, VRNumber3) VALUES (@bmID, @VR1, @VR2, @VR3)", oConn)
        oCmd.Parameters.AddWithValue("@bmID", lblbmID.Text)
        oCmd.Parameters.AddWithValue("@VR1", VR_Number1.Text)
        oCmd.Parameters.AddWithValue("@VR2", VR_Number2.Text)
        oCmd.Parameters.AddWithValue("@VR3", VR_Number3.Text)
        oCmd.ExecuteNonQuery()


        oConn.Close()

        Dim strData As String = ""
        strData += Me.tbxSpecs1.Text & "," & Me.tbxARBefore1.Text & "," & Me.tbxARAfter1.Text
        strData += "|" & Me.tbxSpecs2.Text & "," & Me.tbxARBefore2.Text & "," & Me.tbxARAfter2.Text
        strData += "|" & Me.tbxSpecs3.Text & "," & Me.tbxARBefore3.Text & "," & Me.tbxARAfter3.Text
        Return strData
    End Function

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
    Private Sub SetItemTotalQTYData(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 2 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxCheckedBy1.Text = arrCPDataVal1(0)
                Me.tbxPass1.Text = arrCPDataVal1(1)
                Me.tbxFail1.Text = arrCPDataVal1(2)
                Me.tbxTTL1.Text = arrCPDataVal1(3)
                Me.tbxVisual1.Text = arrCPDataVal1(4)

                'Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                'Me.tbxCheckedBy2.Text = arrCPDataVal2(0)
                'Me.tbxPass2.Text = arrCPDataVal2(1)
                'Me.tbxFail2.Text = arrCPDataVal2(2)
                'Me.tbxTTL2.Text = arrCPDataVal2(3)
                'Me.tbxVisual2.Text = arrCPDataVal2(4)

            End If
        End If
    End Sub '

    Private Sub SetExternalAccessoriesData(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 4 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxExternalAccessories0.Text = arrCPDataVal1(0)
                Me.tbxExternalAccessories_B0.Text = arrCPDataVal1(1)

                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                Me.tbxExternalAccessories1.Text = arrCPDataVal2(0)
                Me.tbxExternalAccessories_B1.Text = arrCPDataVal2(1)

                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                Me.tbxExternalAccessories2.Text = arrCPDataVal3(0)
                Me.tbxExternalAccessories_B2.Text = arrCPDataVal3(1)

                Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                Me.tbxExternalAccessories3.Text = arrCPDataVal4(0)
                Me.tbxExternalAccessories_B3.Text = arrCPDataVal4(1)
            End If
        End If
    End Sub '

    Private Sub SetAdjustedRecordData(_CPData As String)
        Try
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()

            oCmd = New SqlCommand("SELECT VRNumber1, VRNumber2, VRNumber3 FROM [eMaintenanceSystemDB].[dbo].[VRNumber] WHERE bmID='" & lblbmID.Text & "'", oConn)
            Dim reader = oCmd.ExecuteReader()

            Do While reader.Read
                VR_Number1.Text = reader("VRNumber1").ToString
                VR_Number2.Text = reader("VRNumber2").ToString
                VR_Number3.Text = reader("VRNumber3").ToString
            Loop

            oConn.Close()
        Catch ex As Exception
            VR_Number1.Text = "1"
            VR_Number2.Text = "2"
            VR_Number3.Text = "3"
        End Try


        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 3 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxSpecs1.Text = arrCPDataVal1(0)
                Me.tbxARBefore1.Text = arrCPDataVal1(1)
                Me.tbxARAfter1.Text = arrCPDataVal1(2)

                If tbxSpecs1.Text <> "" And tbxARBefore1.Text <> "" And tbxARAfter1.Text <> "" Then
                    txtCT9.Text = "1"
                Else
                    txtCT9.Text = "2"
                End If


                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                Me.tbxSpecs2.Text = arrCPDataVal2(0)
                Me.tbxARBefore2.Text = arrCPDataVal2(1)
                Me.tbxARAfter2.Text = arrCPDataVal2(2)

                If tbxSpecs2.Text <> "" And tbxARBefore2.Text <> "" And tbxARAfter2.Text <> "" Then
                    txtCT10.Text = "1"
                Else
                    txtCT10.Text = "2"
                End If

                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                Me.tbxSpecs3.Text = arrCPDataVal3(0)
                Me.tbxARBefore3.Text = arrCPDataVal3(1)
                Me.tbxARAfter3.Text = arrCPDataVal3(2)

                If tbxSpecs3.Text <> "" And tbxARBefore3.Text <> "" And tbxARAfter3.Text <> "" Then
                    txtCT11.Text = "1"
                Else
                    txtCT11.Text = "2"
                End If

            End If
        End If
    End Sub '

    Private Sub Set4MData(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 1 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbx4MCause1.Text = arrCPDataVal1(0)
                Me.tbx4MPrev1.Text = arrCPDataVal1(1)

            End If
        End If
    End Sub

    Private Sub SetCheckItemData(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 8 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxCI_B1.Text = arrCPDataVal1(1)
                Me.tbxCI_C1.Text = arrCPDataVal1(2)
                Me.tbxCI_D1.Text = arrCPDataVal1(3)

                If tbxCI_B1.Text <> "" And tbxCI_C1.Text <> "" Then
                    txtCT1.Text = "1"
                Else
                    txtCT1.Text = ""
                End If

                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                Me.tbxCI_B2.Text = arrCPDataVal2(1)
                Me.tbxCI_C2.Text = arrCPDataVal2(2)
                Me.tbxCI_D2.Text = arrCPDataVal2(3)

                If tbxCI_B2.Text <> "" And tbxCI_C2.Text <> "" Then
                    txtCT2.Text = "1"
                Else
                    txtCT2.Text = ""
                End If

                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                Me.tbxCI_A3.Text = arrCPDataVal3(0)
                Me.tbxCI_B3.Text = arrCPDataVal3(1)
                Me.tbxCI_C3.Text = arrCPDataVal3(2)
                Me.tbxCI_D3.Text = arrCPDataVal3(3)

                If tbxCI_B3.Text <> "" And tbxCI_C3.Text <> "" Then
                    txtCT3.Text = "1"
                Else
                    txtCT3.Text = ""
                End If

                Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                Me.tbxCI_A4.Text = arrCPDataVal4(0)
                Me.tbxCI_B4.Text = arrCPDataVal4(1)
                Me.tbxCI_C4.Text = arrCPDataVal4(2)
                Me.tbxCI_D4.Text = arrCPDataVal4(3)

                If tbxCI_A4.Text <> "" And tbxCI_B4.Text <> "" And tbxCI_C4.Text <> "" Then
                    txtCT4.Text = "1"
                Else
                    txtCT4.Text = ""
                End If

                Dim arrCPDataVal5() As String = arrCPData(4).Split(",")
                Me.tbxCI_A5.Text = arrCPDataVal5(0)
                Me.tbxCI_B5.Text = arrCPDataVal5(1)
                Me.tbxCI_C5.Text = arrCPDataVal5(2)
                Me.tbxCI_D5.Text = arrCPDataVal5(3)

                If tbxCI_A5.Text <> "" And tbxCI_B5.Text <> "" And tbxCI_C5.Text <> "" Then
                    txtCT5.Text = "1"
                Else
                    txtCT5.Text = ""
                End If

                Dim arrCPDataVal6() As String = arrCPData(5).Split(",")
                Me.tbxCI_A6.Text = arrCPDataVal6(0)
                Me.tbxCI_B6.Text = arrCPDataVal6(1)
                Me.tbxCI_C6.Text = arrCPDataVal6(2)
                Me.tbxCI_D6.Text = arrCPDataVal6(3)

                If tbxCI_A6.Text <> "" And tbxCI_B6.Text <> "" And tbxCI_C6.Text <> "" Then
                    txtCT6.Text = "1"
                Else
                    txtCT6.Text = ""
                End If

                Dim arrCPDataVal7() As String = arrCPData(6).Split(",")
                Me.tbxCI_A7.Text = arrCPDataVal7(0)
                Me.tbxCI_B7.Text = arrCPDataVal7(1)
                Me.tbxCI_C7.Text = arrCPDataVal7(2)
                Me.tbxCI_D7.Text = arrCPDataVal7(3)

                'Temporarily remove checking the field should only look for "tbxCI_C7.Text" 6-24-2020
                'If tbxCI_A7.Text <> "" And tbxCI_B7.Text <> "" And tbxCI_C7.Text <> "" Then
                '    txtCT7.Text = "1"
                'Else
                '    txtCT7.Text = ""
                'End If

                'For test evalcode 6-24-2020 
                If tbxCI_A7.Text <> "" And tbxCI_B7.Text <> "" Or tbxCI_C7.Text <> "" Then
                    txtCT7.Text = "1"
                Else
                    txtCT7.Text = ""
                End If

                Dim arrCPDataVal8() As String = arrCPData(7).Split(",")
                Me.tbxCI_C8.Text = arrCPDataVal8(2)
                Me.tbxCI_D8.Text = arrCPDataVal8(3)

                If tbxCI_C8.Text <> "" Then
                    txtCT8.Text = "1"
                Else
                    txtCT8.Text = ""
                End If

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
End Class
