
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


    ' QualityEvidence

    'Quality-check evidence uses its own category so ordinary evidence counts and slots are unchanged.
    Private Const QualityEvidenceCategory As String = "QUALITY CHECK"
    Private Const QualityEvidenceFolder As String = "/Upload/Evidence/TE/"

    Private Sub ShowQualityEvidenceMessage(message As String)
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "QualityEvidence", "alert(" & System.Web.HttpUtility.JavaScriptStringEncode(message, True) & ");", True)
    End Sub

    Protected Sub QualityEvidence_PreRender(sender As Object, e As EventArgs) Handles Me.PreRender
        'Match the existing remarks permission on both evidence forms.
        tbxBMEvidence_Title.Enabled = pnlEvidenceMaking.Enabled AndAlso tbxBMEvidence_Desc.Enabled
        tbxBMEvidence_Title_After.Enabled = pnlEvidenceMaking_After.Enabled AndAlso tbxBMEvidence_Desc_After.Enabled
    End Sub

    Private Function IsQualityPair(item As String) As Boolean
        Return item = "BOX change" OrElse item = "TESTER change" OrElse item = "Overdrive"
    End Function

    Private Function IsQualityNotApplicable(item As String) As Boolean
        Return item = "BOX change - N/A" OrElse item = "TESTER change - N/A"
    End Function

    Private Function QualityPictureExists(path As String) As Boolean
        If Not path.StartsWith("~" & QualityEvidenceFolder, StringComparison.OrdinalIgnoreCase) Then Return False
        Dim filename As String = path.Substring(("~" & QualityEvidenceFolder).Length)
        Dim imageId As Guid
        If Not filename.EndsWith(".jpg", StringComparison.OrdinalIgnoreCase) OrElse Not Guid.TryParse(filename.Substring(0, filename.Length - 4), imageId) Then Return False
        Return File.Exists("//172.26.220.161/TEeMaintenanceSystem" & QualityEvidenceFolder & filename)
    End Function

    Private Function ValidQualityPicture(upload As FileUpload) As Boolean
        If Not upload.HasFile Then Return False
        Dim stream As Stream = upload.PostedFile.InputStream
        If Not stream.CanSeek Then Return False
        Try
            stream.Position = 0
            Using picture As System.Drawing.Image = System.Drawing.Image.FromStream(stream, True, True)
                Return picture.RawFormat.Guid = System.Drawing.Imaging.ImageFormat.Jpeg.Guid OrElse picture.RawFormat.Guid = System.Drawing.Imaging.ImageFormat.Png.Guid
            End Using
        Catch
            Return False
        Finally
            stream.Position = 0
        End Try
    End Function

    Private Function ValidateQualityEvidenceInput(item As String, remarks As String, condition As String, notApplicable As Boolean, upload As FileUpload, Optional existingPath As String = "") As Boolean
        Dim singleItems As String() = {"Device name", "Program / test flow", "A-Disk / system version", "CPU / tester serial", "External equipment settings", "Last test number", "No IC check"}
        Dim validItem As Boolean = IsQualityPair(item) OrElse (condition = "AFTER" AndAlso (Array.IndexOf(singleItems, item) >= 0 OrElse IsQualityNotApplicable(item)))
        If Not validItem OrElse (item = "Overdrive" AndAlso txtReqProc.Text <> "EDS") Then
            ShowQualityEvidenceMessage("Select a valid Quality Check item for this BEFORE or AFTER tab.")
            Return False
        End If
        If String.IsNullOrWhiteSpace(remarks) OrElse remarks.Length > 100 Then
            ShowQualityEvidenceMessage("Enter Quality Check remarks or N/A reason (1 to 100 characters).")
            Return False
        End If
        If IsQualityNotApplicable(item) Then
            If condition <> "AFTER" OrElse Not notApplicable OrElse upload.HasFile OrElse QualityPictureExists(existingPath) Then
                ShowQualityEvidenceMessage("An unchanged BOX or TESTER requires its - N/A item, the N/A checkbox, a reason and no picture.")
                Return False
            End If
        ElseIf notApplicable AndAlso condition = "AFTER" AndAlso
            ((item = "External equipment settings" AndAlso ddlQJudgement6.SelectedValue = "N/A") OrElse
             (item = "Last test number" AndAlso ddlQJudgement7.SelectedValue = "N/A") OrElse
             (item = "No IC check" AndAlso ddlQItemsYN4.SelectedValue = "N/A")) Then
            If upload.HasFile OrElse QualityPictureExists(existingPath) Then
                ShowQualityEvidenceMessage("N/A requires a reason and no picture.")
                Return False
            End If
        ElseIf notApplicable OrElse (upload.HasFile AndAlso Not ValidQualityPicture(upload)) OrElse (Not upload.HasFile AndAlso Not QualityPictureExists(existingPath)) Then
            ShowQualityEvidenceMessage("This Quality Check item requires an actual JPEG or PNG picture. N/A is not picture evidence.")
            Return False
        End If
        Return True
    End Function

    ' Quality Check rows are independent of the legacy TELEKO / defect metadata.
    Private Function SaveQualityEvidence(condition As String, item As String, remarks As String, notApplicable As Boolean, upload As FileUpload) As Boolean
        Dim bmId As Integer
        If Not Integer.TryParse(lblbmID.Text, bmId) OrElse bmId <= 0 Then
            ShowQualityEvidenceMessage("Cannot save evidence without a valid BM.")
            Return False
        End If
        If Not ValidateQualityEvidenceInput(item, remarks, condition, notApplicable, upload) Then Return False

        Dim imagePath As String = ""
        Try
            If Not notApplicable Then
                Dim filename As String = Guid.NewGuid().ToString() & ".jpg"
                upload.PostedFile.SaveAs("//172.26.220.161/TEeMaintenanceSystem" & QualityEvidenceFolder & filename)
                imagePath = "~" & QualityEvidenceFolder & filename
            End If
            Using connection As New SqlConnection(connStr)
                Using command As New SqlCommand("INSERT INTO TEBMEvidenceMaking (bmID, BMEvidence_Title, BMEvidence_Desc, BMEvidence_Category, BMEvidence_ImgFile, BMEvidence_DateTime, BMEvidence_UploadedBy, Process, CN, Condition) VALUES (@bmID, @title, @remarks, @category, @image, @uploaded, @account, 'TE', '0', @condition)", connection)
                    command.Parameters.Add("@bmID", SqlDbType.Int).Value = bmId
                    command.Parameters.Add("@title", SqlDbType.VarChar, 50).Value = item
                    command.Parameters.Add("@remarks", SqlDbType.VarChar, 100).Value = remarks
                    command.Parameters.Add("@category", SqlDbType.VarChar, 50).Value = QualityEvidenceCategory
                    command.Parameters.Add("@image", SqlDbType.VarChar, 100).Value = imagePath
                    command.Parameters.Add("@uploaded", SqlDbType.DateTime).Value = DateTime.Now
                    command.Parameters.Add("@account", SqlDbType.VarChar, 20).Value = inAccountNo
                    command.Parameters.Add("@condition", SqlDbType.VarChar, 10).Value = condition
                    connection.Open()
                    If command.ExecuteNonQuery() <> 1 Then Throw New InvalidOperationException("Evidence insert did not return one row.")
                End Using
            End Using
        Catch ex As Exception
            ShowQualityEvidenceMessage("Quality Check evidence could not be saved. Check the evidence list before retrying, or contact support.")
            Return False
        End Try
        Return True
    End Function

    Private Sub ResetQualityEvidenceForm(condition As String, result As String)
        If condition = "BEFORE" Then
            tbxBMEvidence_Title.Text = ""
            tbxBMEvidence_Desc.Text = ""
            tbxBMEvidence_Category.SelectedIndex = 0
            ddlECondition.SelectedIndex = 0
            ddlCN.SelectedIndex = 0
            hfBMEvidenceID.Value = ""
            hfBMEvidence_ImgFile.Value = ""
            hfBMEvidence_UploadedBy.Value = ""
            chbE_NA.Checked = False
            btnUpdateEMaking.Enabled = False
            lblUploadResult.Text = result
            frmConfirmation.Visible = True
            LoadEvidenceMaking(lblbmID.Text)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "CloseEvidenceBefore", "closeEvidenceModal(false);", True)
        Else
            tbxBMEvidence_Title_After.Text = ""
            tbxBMEvidence_Desc_After.Text = ""
            tbxBMEvidence_Category_After.SelectedIndex = 0
            ddlECondition_After.SelectedIndex = 0
            ddlCN_after.SelectedIndex = 0
            hfBMEvidenceID_After.Value = ""
            hfBMEvidence_ImgFile_After.Value = ""
            hfBMEvidence_UploadedBy_After.Value = ""
            chbE_NA_After.Checked = False
            btnUpdateEMaking_After.Enabled = False
            lblUploadResult_After.Text = result
            frmConfirmation_After.Visible = True
            LoadEvidenceMaking_After(lblbmID.Text)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "CloseEvidenceAfter", "closeEvidenceModal(true);", True)
        End If
    End Sub

    'Handle edits of the new category separately: keep the current BM and condition fixed.
    'Legacy update procedures and their existing behavior are left alone.
    Private Function HandleQualityEvidenceUpdate(condition As String, category As String, item As String, remarks As String, notApplicable As Boolean, upload As FileUpload, evidenceIdText As String, canEdit As Boolean) As Boolean
        Dim bmId As Integer
        Dim evidenceId As Integer
        If Not Integer.TryParse(lblbmID.Text, bmId) OrElse Not Integer.TryParse(evidenceIdText, evidenceId) Then
            ShowQualityEvidenceMessage("Select an evidence row before updating.")
            Return True
        End If
        Try
            Using connection As New SqlConnection(connStr)
                connection.Open()
                Dim oldCategory As String
                Dim oldPath As String
                Using command As New SqlCommand("SELECT BMEvidence_Category, BMEvidence_ImgFile FROM TEBMEvidenceMaking WHERE bmID=@bmID AND BMEvidenceID=@id AND Condition=@condition", connection)
                    command.Parameters.AddWithValue("@bmID", bmId)
                    command.Parameters.AddWithValue("@id", evidenceId)
                    command.Parameters.AddWithValue("@condition", condition)
                    Using reader As SqlDataReader = command.ExecuteReader()
                        If Not reader.Read() Then
                            ShowQualityEvidenceMessage("The selected evidence no longer belongs to this BM and condition.")
                            Return True
                        End If
                        oldCategory = reader("BMEvidence_Category").ToString()
                        oldPath = reader("BMEvidence_ImgFile").ToString()
                    End Using
                End Using
                If oldCategory <> QualityEvidenceCategory AndAlso category <> QualityEvidenceCategory Then Return False
                If Not canEdit OrElse oldCategory <> QualityEvidenceCategory OrElse category <> QualityEvidenceCategory Then
                    ShowQualityEvidenceMessage("Quality Check evidence cannot be converted to or from another category. Upload a separate item.")
                    Return True
                End If
                If Not ValidateQualityEvidenceInput(item, remarks, condition, notApplicable, upload, oldPath) Then Return True
                Dim imagePath As String = If(notApplicable, "", oldPath)
                If upload.HasFile Then
                    Dim filename As String = Guid.NewGuid().ToString() & ".jpg"
                    upload.PostedFile.SaveAs("//172.26.220.161/TEeMaintenanceSystem" & QualityEvidenceFolder & filename)
                    imagePath = "~" & QualityEvidenceFolder & filename
                End If
                Using command As New SqlCommand("UPDATE TEBMEvidenceMaking SET BMEvidence_Title=@title, BMEvidence_Desc=@remarks, BMEvidence_ImgFile=@image, BMEvidence_DateTime=@updated, BMEvidence_UploadedBy=@account WHERE bmID=@bmID AND BMEvidenceID=@id AND Condition=@condition AND BMEvidence_Category=@category", connection)
                    command.Parameters.AddWithValue("@title", item)
                    command.Parameters.AddWithValue("@remarks", remarks)
                    command.Parameters.AddWithValue("@image", imagePath)
                    command.Parameters.AddWithValue("@updated", DateTime.Now)
                    command.Parameters.AddWithValue("@account", inAccountNo)
                    command.Parameters.AddWithValue("@bmID", bmId)
                    command.Parameters.AddWithValue("@id", evidenceId)
                    command.Parameters.AddWithValue("@condition", condition)
                    command.Parameters.AddWithValue("@category", QualityEvidenceCategory)
                    If command.ExecuteNonQuery() <> 1 Then
                        ShowQualityEvidenceMessage("The selected evidence was not updated. Reload and try again.")
                        Return True
                    End If
                End Using
            End Using
        Catch ex As Exception
            ShowQualityEvidenceMessage("Evidence could not be updated. Check the evidence list before retrying, or contact support.")
            Return True
        End Try
        ResetQualityEvidenceForm(condition, "Quality Check evidence updated.")
        Return True
    End Function

    Private Function LegacyChangeValue(value As String) As Boolean
        Dim text As String = value.Trim()
        Return text.Replace("-", "").Trim() <> "" AndAlso Not String.Equals(text, "N/A", StringComparison.OrdinalIgnoreCase) AndAlso Not String.Equals(text, "NA", StringComparison.OrdinalIgnoreCase)
    End Function

    Private Function ValidateQualityCheckPictures() As Boolean
        'Only enforce when the existing workflow permits both quality and AFTER evidence entry.
        If Not tpQualityConfirmation.Visible OrElse Not pnlQualityConfirmation.Enabled OrElse Not tpEvidenceMakingAfter.Visible OrElse Not pnlEvidenceMaking_After.Enabled Then Return True
        Dim bmId As Integer
        If Not Integer.TryParse(lblbmID.Text, bmId) OrElse bmId <= 0 Then
            ShowQualityEvidenceMessage("Cannot verify Quality Check pictures without a valid BM.")
            Return False
        End If
        If Not Directory.Exists("//172.26.220.161/TEeMaintenanceSystem" & QualityEvidenceFolder) Then
            ShowQualityEvidenceMessage("Evidence storage is unavailable. Please retry before END REPAIR.")
            Return False
        End If
        Dim pictures As New System.Collections.Generic.HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim notApplicable As New System.Collections.Generic.HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Try
            Using connection As New SqlConnection(connStr)
                Using command As New SqlCommand("SELECT BMEvidence_Title, Condition, BMEvidence_ImgFile, BMEvidence_Desc FROM TEBMEvidenceMaking WHERE bmID=@bmID AND BMEvidence_Category=@category", connection)
                    command.Parameters.AddWithValue("@bmID", bmId)
                    command.Parameters.AddWithValue("@category", QualityEvidenceCategory)
                    connection.Open()
                    Using reader As SqlDataReader = command.ExecuteReader()
                        While reader.Read()
                            Dim title As String = reader("BMEvidence_Title").ToString().Trim()
                            Dim condition As String = reader("Condition").ToString().Trim()
                            Dim imagePath As String = reader("BMEvidence_ImgFile").ToString()
                            If QualityPictureExists(imagePath) AndAlso Not IsQualityNotApplicable(title) Then
                                pictures.Add(condition & "|" & title)
                            ElseIf condition = "AFTER" AndAlso IsQualityNotApplicable(title) AndAlso Not String.IsNullOrWhiteSpace(reader("BMEvidence_Desc").ToString()) AndAlso Not QualityPictureExists(imagePath) Then
                                notApplicable.Add(title)
                            End If
                        End While
                    End Using
                End Using
            End Using
        Catch
            ShowQualityEvidenceMessage("Could not verify Quality Check evidence. Check the evidence database and storage access, then retry.")
            Return False
        End Try
        Dim missing As New System.Collections.Generic.List(Of String)
        If ddlQJudgement2.SelectedValue <> "N/A" AndAlso Not pictures.Contains("AFTER|Device name") Then missing.Add("Device name (AFTER)")
        If ddlQJudgement3.SelectedValue <> "N/A" AndAlso Not pictures.Contains("AFTER|Program / test flow") Then missing.Add("Program / test flow (AFTER)")
        If ddlQJudgement4.SelectedValue <> "N/A" AndAlso Not pictures.Contains("AFTER|A-Disk / system version") Then missing.Add("A-Disk / system version (AFTER)")
        If ddlCPUtest.SelectedValue = "Yes" AndAlso Not pictures.Contains("AFTER|CPU / tester serial") Then missing.Add("CPU / tester serial (AFTER)")
        If ddlQJudgement6.SelectedValue <> "N/A" AndAlso Not pictures.Contains("AFTER|External equipment settings") Then missing.Add("External equipment settings (AFTER)")
        If ddlQJudgement7.SelectedValue <> "N/A" AndAlso Not pictures.Contains("AFTER|Last test number") Then missing.Add("Last test number (AFTER)")
        If ddlQItemsYN4.SelectedValue <> "N/A" AndAlso Not pictures.Contains("AFTER|No IC check") Then missing.Add("No IC check (AFTER)")
        For Each item As String In New String() {"BOX change", "TESTER change"}
            Dim changed As Boolean = pictures.Contains("BEFORE|" & item) OrElse pictures.Contains("AFTER|" & item)
            If item = "BOX change" Then
                changed = changed OrElse LegacyChangeValue(tbxBoxChangedfrom.Text) OrElse LegacyChangeValue(tbxBoxChangedTo.Text)
            Else
                changed = changed OrElse LegacyChangeValue(tbxTesterChangeFrom.Text) OrElse LegacyChangeValue(tbxTesterChangeTo.Text)
            End If
            If changed AndAlso notApplicable.Contains(item & " - N/A") Then
                missing.Add(item & " (remove conflicting N/A evidence for a changed item)")
            End If
            If changed OrElse Not notApplicable.Contains(item & " - N/A") Then
                If Not pictures.Contains("BEFORE|" & item) Then missing.Add(item & " (BEFORE, or N/A if unchanged)")
                If Not pictures.Contains("AFTER|" & item) Then missing.Add(item & " (AFTER, or N/A if unchanged)")
            End If
        Next
        If txtReqProc.Text = "EDS" AndAlso tbxEDSCSP1quality.SelectedValue <> "N/A" Then
            If Not pictures.Contains("BEFORE|Overdrive") Then missing.Add("Overdrive (BEFORE)")
            If Not pictures.Contains("AFTER|Overdrive") Then missing.Add("Overdrive (AFTER)")
        End If
        If missing.Count = 0 Then Return True
        ShowQualityEvidenceMessage("Missing Quality Check picture evidence:" & vbCrLf & String.Join(vbCrLf, missing))
        Return False
    End Function
End Class
