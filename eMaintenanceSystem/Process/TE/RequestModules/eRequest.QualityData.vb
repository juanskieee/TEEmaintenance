
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE
    Private Function GetQualityCheckData_QC() As String
        Dim strData As String = ""
        strData += Me.ddlQc1.SelectedValue & "," & Me.ddlQc2.SelectedValue

        Return strData
    End Function

    Private Function GetQualityCheckData() As String
        Dim strData As String = ""
        'strData += Me.tbxQProd1.Text & "," & Me.ddlQJudgement1.SelectedValue
        'strData += "|" & Me.tbxQProd2.SelectedValue & "," & Me.ddlQJudgement2.SelectedValue
        'strData += "|" & Me.tbxQProd3.SelectedValue & "," & Me.ddlQJudgement3.SelectedValue
        'strData += "|" & Me.tbxQProd4.SelectedValue & "," & Me.ddlQJudgement4.SelectedValue
        'strData += "|" & Me.tbxQProd5.SelectedValue & "," & Me.ddlQJudgement5.SelectedValue
        'strData += "|" & Me.tbxQProd6.SelectedValue & "," & Me.ddlQJudgement6.SelectedValue
        'strData += "|" & Me.tbxQProd7.SelectedValue & "," & Me.ddlQJudgement7.SelectedValue
        'strData += "|" & Me.tbxQProd8.SelectedValue & "," & Me.ddlQJudgement8.SelectedValue
        'strData += "|" & Me.tbxQProd9.SelectedValue & "," & Me.ddlQJudgement9.SelectedValue
        'strData += "|" & Me.tbxQProd10.SelectedValue & "," & Me.ddlQJudgement10.SelectedValue
        'strData += "|" & Me.tbxQProd11.SelectedValue & "," & Me.ddlQJudgement11.SelectedValue
        'strData += "|" & Me.tbxQProd12.SelectedValue & "," & Me.ddlQJudgement12.SelectedValue
        'strData += "|" & Me.tbxQProd13.SelectedValue & "," & Me.ddlQJudgement13.SelectedValue
        'strData += "|" & Me.tbxQProd14.Text & "," & Me.ddlQJudgement14.SelectedValue
        'strData += "|" & Me.tbxTestSN.Text & "," & Me.ddlCPUtest.SelectedValue
        strData += Me.tbxQProd1.Text & "," & Me.ddlQJudgement1.SelectedValue
        strData += "|" & Me.tbxQProd2.SelectedValue & "," & Me.ddlQJudgement2.SelectedValue
        strData += "|" & Me.tbxQProd3.SelectedValue & "," & Me.ddlQJudgement3.SelectedValue
        strData += "|" & Me.tbxQProd4.SelectedValue & "," & Me.ddlQJudgement4.SelectedValue
        strData += "|" & Me.tbxQProd5.SelectedValue & "," & Me.ddlQJudgement5.SelectedValue
        strData += "|" & Me.tbxQProd6.SelectedValue & "," & Me.ddlQJudgement14.SelectedValue
        strData += "|" & Me.tbxQProd7.SelectedValue & "," & Me.ddlQJudgement6.SelectedValue
        strData += "|" & Me.tbxEDSCS1Pprod.SelectedValue & "," & Me.tbxEDSCSP1quality.SelectedValue
        strData += "|" & Me.tbxQProd8.SelectedValue & "," & Me.ddlQJudgement7.SelectedValue
        strData += "|" & Me.tbxQProd9.SelectedValue & "," & Me.ddlQJudgement8.SelectedValue
        strData += "|" & Me.tbxQProd10.SelectedValue & "," & Me.ddlQJudgement9.SelectedValue
        strData += "|" & Me.tbxQProd11.SelectedValue & "," & Me.ddlQJudgement10.SelectedValue
        strData += "|" & Me.tbxQProd12.SelectedValue & "," & Me.ddlQJudgement11.SelectedValue
        strData += "|" & Me.tbxQProd13.SelectedValue & "," & Me.ddlQJudgement12.SelectedValue
        strData += "|" & Me.tbxQProd14.Text & "," & Me.ddlQJudgement13.SelectedValue
        strData += "|" & Me.tbxTestSN.Text & "," & Me.ddlCPUtest.SelectedValue

        Return strData
    End Function
    Private Sub SetQualityCheckData_QC(_CPDataQC As String)
        If _CPDataQC <> "" Then
            Dim arrCPData() As String = _CPDataQC.Split("|")
            Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
            Me.ddlQc1.SelectedValue = arrCPDataVal1(0)
            Me.ddlQc2.SelectedValue = arrCPDataVal1(1)
        Else
            If Me.ddlQc1.SelectedValue = "0" Then
                Me.ddlQc1.SelectedValue = "Select"
            End If
            If Me.ddlQc2.SelectedValue = "0" Then
                Me.ddlQc2.SelectedValue = "Select"
            End If
        End If
    End Sub
    Private Sub SetQualityCheckData(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 15 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxQProd1.SelectedValue = arrCPDataVal1(0)
                Me.ddlQJudgement1.SelectedValue = arrCPDataVal1(1)

                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                Me.tbxQProd2.SelectedValue = arrCPDataVal2(0)
                Me.ddlQJudgement2.SelectedValue = arrCPDataVal2(1)

                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                Me.tbxQProd3.SelectedValue = arrCPDataVal3(0)
                Me.ddlQJudgement3.SelectedValue = arrCPDataVal3(1)

                Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                Me.tbxQProd4.SelectedValue = arrCPDataVal4(0)
                Me.ddlQJudgement4.SelectedValue = arrCPDataVal4(1)

                Dim arrCPDataVal5() As String = arrCPData(4).Split(",")
                Me.tbxQProd5.SelectedValue = arrCPDataVal5(0)
                Me.ddlQJudgement5.SelectedValue = arrCPDataVal5(1)

                Dim arrCPDataVal6() As String = arrCPData(5).Split(",")
                Me.tbxQProd6.SelectedValue = arrCPDataVal6(0)
                Me.ddlQJudgement6.SelectedValue = arrCPDataVal6(1)

                Dim arrCPDataVal7() As String = arrCPData(6).Split(",")
                Me.tbxQProd7.SelectedValue = arrCPDataVal7(0)
                Me.ddlQJudgement7.SelectedValue = arrCPDataVal7(1)

                Dim arrCPDataVal8() As String = arrCPData(7).Split(",")
                Me.tbxQProd8.SelectedValue = arrCPDataVal8(0)
                Me.ddlQJudgement8.SelectedValue = arrCPDataVal8(1)

                Dim arrCPDataVal9() As String = arrCPData(8).Split(",")
                Me.tbxQProd9.SelectedValue = arrCPDataVal9(0)
                Me.ddlQJudgement9.SelectedValue = arrCPDataVal9(1)

                Dim arrCPDataVal10() As String = arrCPData(9).Split(",")
                Me.tbxQProd10.SelectedValue = arrCPDataVal10(0)
                Me.ddlQJudgement10.SelectedValue = arrCPDataVal10(1)

                Dim arrCPDataVal11() As String = arrCPData(10).Split(",")
                Me.tbxQProd11.SelectedValue = arrCPDataVal11(0)
                Me.ddlQJudgement11.SelectedValue = arrCPDataVal11(1)

                Dim arrCPDataVal12() As String = arrCPData(11).Split(",")
                Me.tbxQProd12.SelectedValue = arrCPDataVal12(0)
                Me.ddlQJudgement12.SelectedValue = arrCPDataVal12(1)

                Dim arrCPDataVal13() As String = arrCPData(12).Split(",")
                Me.tbxQProd13.SelectedValue = arrCPDataVal13(0)
                Me.ddlQJudgement13.SelectedValue = arrCPDataVal13(1)

                Dim arrCPDataVal14() As String = arrCPData(13).Split(",")
                Me.tbxQProd14.Text = arrCPDataVal14(0)
                Me.ddlQJudgement14.SelectedValue = arrCPDataVal14(1)

                Dim arrCPDataVal15() As String = arrCPData(14).Split(",")
                Me.tbxTestSN.Text = arrCPDataVal15(0)
                Me.ddlCPUtest.SelectedValue = arrCPDataVal15(1)




                'Add drop down filter for the GL Confirmation update 01/08/2021
                If Me.tbxQProd1.SelectedValue = "0" Then
                    Me.tbxQProd1.SelectedValue = "Select"
                End If

                If Me.tbxQProd4.SelectedValue = "0" Then
                    Me.tbxQProd4.SelectedValue = "Select"
                End If

                If Me.tbxQProd8.SelectedValue = "0" Then
                    Me.tbxQProd8.SelectedValue = "Select"
                End If

                If Me.tbxQProd10.SelectedValue = "0" Then
                    Me.tbxQProd10.SelectedValue = "Select"
                End If

                If Me.tbxQProd13.SelectedValue = "0" Then
                    Me.tbxQProd13.SelectedValue = "Select"
                End If
                '==============================================================
            Else
                'Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                'Me.tbxQProd1.SelectedValue = arrCPDataVal1(0)
                'Me.ddlQJudgement1.SelectedValue = arrCPDataVal1(1)

                'Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                'Me.tbxQProd2.SelectedValue = arrCPDataVal2(0)
                'Me.ddlQJudgement2.SelectedValue = arrCPDataVal2(1)

                'Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                'Me.tbxQProd3.SelectedValue = arrCPDataVal3(0)
                'Me.ddlQJudgement3.SelectedValue = arrCPDataVal3(1)

                'Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                'Me.tbxQProd4.SelectedValue = arrCPDataVal4(0)
                'Me.ddlQJudgement4.SelectedValue = arrCPDataVal4(1)

                'Dim arrCPDataVal5() As String = arrCPData(4).Split(",")
                'Me.tbxQProd5.SelectedValue = arrCPDataVal5(0)
                'Me.ddlQJudgement5.SelectedValue = arrCPDataVal5(1)

                'Dim arrCPDataVal6() As String = arrCPData(5).Split(",")
                'Me.tbxQProd6.SelectedValue = arrCPDataVal6(0)
                'Me.ddlQJudgement6.SelectedValue = arrCPDataVal6(1)

                'Dim arrCPDataVal7() As String = arrCPData(6).Split(",")
                'Me.tbxQProd7.SelectedValue = arrCPDataVal7(0)
                'Me.ddlQJudgement7.SelectedValue = arrCPDataVal7(1)

                'Dim arrCPDataVal8() As String = arrCPData(7).Split(",")
                'Me.tbxQProd8.SelectedValue = arrCPDataVal8(0)
                'Me.ddlQJudgement8.SelectedValue = arrCPDataVal8(1)

                'Dim arrCPDataVal9() As String = arrCPData(8).Split(",")
                'Me.tbxQProd9.SelectedValue = arrCPDataVal9(0)
                'Me.ddlQJudgement9.SelectedValue = arrCPDataVal9(1)

                'Dim arrCPDataVal10() As String = arrCPData(9).Split(",")
                'Me.tbxQProd10.SelectedValue = arrCPDataVal10(0)
                'Me.ddlQJudgement10.SelectedValue = arrCPDataVal10(1)

                'Dim arrCPDataVal11() As String = arrCPData(10).Split(",")
                'Me.tbxQProd11.SelectedValue = arrCPDataVal11(0)
                'Me.ddlQJudgement11.SelectedValue = arrCPDataVal11(1)

                'Dim arrCPDataVal12() As String = arrCPData(11).Split(",")
                'Me.tbxQProd12.SelectedValue = arrCPDataVal12(0)
                'Me.ddlQJudgement12.SelectedValue = arrCPDataVal12(1)

                'Dim arrCPDataVal13() As String = arrCPData(12).Split(",")
                'Me.tbxQProd13.SelectedValue = arrCPDataVal13(0)
                'Me.ddlQJudgement13.SelectedValue = arrCPDataVal13(1)

                'Dim arrCPDataVal14() As String = arrCPData(13).Split(",")
                'Me.tbxQProd14.Text = arrCPDataVal14(0)
                'Me.ddlQJudgement14.SelectedValue = arrCPDataVal14(1)


                'Me.ddlCPUtest.SelectedValue = "N/A"
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxQProd1.SelectedValue = arrCPDataVal1(0)
                Me.ddlQJudgement1.SelectedValue = arrCPDataVal1(1)

                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                Me.tbxQProd2.SelectedValue = arrCPDataVal2(0)
                Me.ddlQJudgement2.SelectedValue = arrCPDataVal2(1)

                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                Me.tbxQProd3.SelectedValue = arrCPDataVal3(0)
                Me.ddlQJudgement3.SelectedValue = arrCPDataVal3(1)

                Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                Me.tbxQProd4.SelectedValue = arrCPDataVal4(0)
                Me.ddlQJudgement4.SelectedValue = arrCPDataVal4(1)

                Dim arrCPDataVal5() As String = arrCPData(4).Split(",")
                Me.tbxQProd5.SelectedValue = arrCPDataVal5(0)
                Me.ddlQJudgement5.SelectedValue = arrCPDataVal5(1)

                Dim arrCPDataVal6() As String = arrCPData(5).Split(",")
                Me.tbxQProd6.SelectedValue = arrCPDataVal6(0)
                Me.ddlQJudgement14.SelectedValue = arrCPDataVal6(1)

                Dim arrCPDataVal7() As String = arrCPData(6).Split(",")
                Me.tbxQProd7.SelectedValue = arrCPDataVal7(0)
                Me.ddlQJudgement6.SelectedValue = arrCPDataVal7(1)


                Dim arrCPDataVal16() As String = arrCPData(7).Split(",")
                Me.tbxEDSCS1Pprod.SelectedValue = arrCPDataVal16(0)
                Me.tbxEDSCSP1quality.SelectedValue = arrCPDataVal16(1)



                Dim arrCPDataVal8() As String = arrCPData(8).Split(",")
                Me.tbxQProd8.SelectedValue = arrCPDataVal8(0)
                Me.ddlQJudgement7.SelectedValue = arrCPDataVal8(1)

                Dim arrCPDataVal9() As String = arrCPData(9).Split(",")
                Me.tbxQProd9.SelectedValue = arrCPDataVal9(0)
                Me.ddlQJudgement8.SelectedValue = arrCPDataVal9(1)

                Dim arrCPDataVal10() As String = arrCPData(10).Split(",")
                Me.tbxQProd10.SelectedValue = arrCPDataVal10(0)
                Me.ddlQJudgement9.SelectedValue = arrCPDataVal10(1)

                Dim arrCPDataVal11() As String = arrCPData(11).Split(",")
                Me.tbxQProd11.SelectedValue = arrCPDataVal11(0)
                Me.ddlQJudgement10.SelectedValue = arrCPDataVal11(1)

                Dim arrCPDataVal12() As String = arrCPData(12).Split(",")
                Me.tbxQProd12.SelectedValue = arrCPDataVal12(0)
                Me.ddlQJudgement11.SelectedValue = arrCPDataVal12(1)

                Dim arrCPDataVal13() As String = arrCPData(13).Split(",")
                Me.tbxQProd13.SelectedValue = arrCPDataVal13(0)
                Me.ddlQJudgement12.SelectedValue = arrCPDataVal13(1)

                Dim arrCPDataVal14() As String = arrCPData(14).Split(",")
                Me.tbxQProd14.Text = arrCPDataVal14(0)
                Me.ddlQJudgement13.SelectedValue = arrCPDataVal14(1)

                Dim arrCPDataVal15() As String = arrCPData(15).Split(",")
                Me.tbxTestSN.Text = arrCPDataVal15(0)
                Me.ddlCPUtest.SelectedValue = arrCPDataVal15(1)
            End If
        Else
            'Add drop down filter for the GL Confirmation update 01/08/2021
            If Me.tbxQProd1.SelectedValue = "0" Then
                Me.tbxQProd1.SelectedValue = "Select"
            End If

            If Me.tbxQProd4.SelectedValue = "0" Then
                Me.tbxQProd4.SelectedValue = "Select"
            End If

            If Me.tbxQProd8.SelectedValue = "0" Then
                Me.tbxQProd8.SelectedValue = "Select"
            End If

            If Me.tbxQProd10.SelectedValue = "0" Then
                Me.tbxQProd10.SelectedValue = "Select"
            End If

            If Me.tbxQProd13.SelectedValue = "0" Then
                Me.tbxQProd13.SelectedValue = "Select"
            End If
            '==============================================================
        End If
    End Sub

    Protected Sub rblInspResults2_SelectedIndexChanged(sender As Object, e As EventArgs)
        'rblInspResults.SelectedValue = rblInspResults2.SelectedValue
    End Sub

    Protected Sub tbxQProd5_SelectedIndexChanged(sender As Object, e As EventArgs) Handles tbxQProd5.SelectedIndexChanged

    End Sub

    Protected Sub ddTEJudgment_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddTEJudgment.SelectedIndexChanged
        tbxTEJudgment.Text = inAccountNo
    End Sub

    Protected Sub ddGLJudgment_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddGLJudgment.SelectedIndexChanged
        tbxGLJudgment.Text = inAccountNo
    End Sub

    Protected Sub ddProbe_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddProbe.SelectedIndexChanged
        txtProbeCheckBy.Text = inAccountNo
    End Sub

    Protected Sub tbxQProd2_SelectedIndexChanged(sender As Object, e As EventArgs) Handles tbxQProd2.SelectedIndexChanged, tbxQProd3.SelectedIndexChanged, tbxQProd5.SelectedIndexChanged, tbxQProd7.SelectedIndexChanged, tbxQProd6.SelectedIndexChanged, tbxQProd9.SelectedIndexChanged, tbxQProd11.SelectedIndexChanged, tbxQProd12.SelectedIndexChanged
        ddGLJudgment.Attributes.Add("AutoPostback", "true")
    End Sub
    Protected Sub CheckBox2_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox2.CheckedChanged
        If CheckBox2.Checked = True Then
            VR_Number2.Text = "NA"
            tbxSpecs2.Text = "NA"
            tbxARBefore2.Text = "NA"
            tbxARAfter2.Text = "NA"
            txtCT10.Text = "1"
        Else
            VR_Number2.Text = ""
            tbxSpecs2.Text = ""
            tbxARBefore2.Text = ""
            tbxARAfter2.Text = ""
            txtCT10.Text = ""
        End If
    End Sub

    Protected Sub CheckBox3_CheckedChanged(sender As Object, e As EventArgs) Handles CheckBox3.CheckedChanged
        If CheckBox3.Checked = True Then
            VR_Number3.Text = "NA"
            tbxSpecs3.Text = "NA"
            tbxARBefore3.Text = "NA"
            tbxARAfter3.Text = "NA"
            txtCT11.Text = "1"
        Else
            VR_Number3.Text = ""
            tbxSpecs3.Text = ""
            tbxARBefore3.Text = ""
            tbxARAfter3.Text = ""
            txtCT11.Text = ""
        End If
    End Sub
End Class
