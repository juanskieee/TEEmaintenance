
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    ' Quotation slides 17-18, in item-number order. Existing categories preserve the report mappings.
    ' Columns: displayed item, legacy category, stored title (within varchar(50)).
    Private Shared ReadOnly EvidenceItems As String(,) = {
    {"PROBLEM POINTS / NG CONDITION / QUALITY CONDITION", "PHENOMENON", "PROBLEM POINTS / NG / QUALITY CONDITION"},
    {"DANGER TAG EVIDENCE", "OTHER EVIDENCE", "DANGER TAG EVIDENCE"},
    {"(FT) MACHINE COUNTER / (EDS) WAFER MAP", "MACHINE COUNTER AND VISUAL BIN", "MACHINE COUNTER / WAFER MAP"},
    {"PROGRAM LOADED (INCLUDE TESTER VERSION SERIAL)", "PROGRAM LOADED", "PROGRAM LOADED / TESTER VERSION SERIAL"},
    {"TESTBOX / TESTBOARD NAME AND NUMBER", "TEST BOARD", "TESTBOX / TESTBOARD NAME AND NUMBER"},
    {"(FT) FTOIS / (EDS) BASE ON E-LOT SLIP", "OTHER EVIDENCE", "FTOIS / E-LOT SLIP"},
    {"(FT) LOT SLIP / (EDS) BASE ON E-LOT SLIP", "OTHER EVIDENCE", "LOT SLIP / E-LOT SLIP"},
    {"COLOR CODING MATCHING AND LABEL MATCHING TESTBOX / TESTBOARD CN / BRIDGE CABLE COLOR CODING", "TEST BOARD", "TESTBOX / TESTBOARD CN / BRIDGE CABLE"},
    {"COLOR CODING MATCHING AND LABEL MATCHING TESTER CABLE COLOR CODING", "TEST CABLE", "TESTER CABLE COLOR / LABEL MATCHING"},
    {"COLOR CODING MATCHING AND LABEL MATCHING TESTER BOARDS (ICT2000, ICT8000, ICT90XX PINELE)", "TEST BOARD", "TESTER BOARDS COLOR / LABEL MATCHING"},
    {"EXTERNAL POWER SUPPLY AND CURRENT SETTING VALUE", "OTHER EVIDENCE", "External equipment settings"},
    {"WHEN TE MEMBER USE GOLDEN SAMPLE", "OTHER EVIDENCE", "GOLDEN SAMPLE"},
    {"TE VISUAL BIN WITH CHIGIRI (FOR FL, FT, MEMS)", "MACHINE COUNTER AND VISUAL BIN", "TE VISUAL BIN WITH CHIGIRI"},
    {"LAST TEST NUMBER CHECK EVIDENCE", "QUALITY CHECK", "Last test number"},
    {"NO IC CHECK EVIDENCE", "QUALITY CHECK", "No IC check"},
    {"TESTER BOARDS HISTORY (IF TESTER BOARD WAS CHANGE)", "OTHER EVIDENCE", "TESTER BOARDS HISTORY"},
    {"MANUAL TELEKO CHECK", "TELEKO EVIDENCE", "MANUAL TELEKO CHECK"},
    {"OTHER EVIDENCE - PLEASE SPECIFY", "OTHER EVIDENCE", ""},
    {"UPLOADING OF FILES (EXCEL, PDF, TEXT, WORD, ETC.)", "", ""},
    {"ADDITIONAL QUALITY CHECK EVIDENCE", "QUALITY CHECK", ""}
    }


    Private Shared ReadOnly LegacyEvidenceCategories As String() = {
        "PHENOMENON", "MACHINE COUNTER AND VISUAL BIN", "PROGRAM LOADED",
        "TEST BOARD", "TEST CABLE", "TELEKO EVIDENCE", "OTHER EVIDENCE"
    }

    Private Function EvidenceItemVisible(item As Integer, condition As String) As Boolean
        If condition = "BEFORE" Then Return item < 13 OrElse item > 17
        Return condition = "AFTER" AndAlso item <> 2
    End Function

    Private Function EvidenceItemAvailable(item As Integer, condition As String) As Boolean
        If item < 1 OrElse item > EvidenceItems.GetLength(0) Then Return False
        If item = 19 Then Return AttachmentTableReady()
        Return EvidenceItemVisible(item, condition) AndAlso Not (condition = "AFTER" AndAlso item = 13 AndAlso txtReqProc.Text = "EDS")
    End Function

    Private Function EvidenceCategory(item As Integer, condition As String) As String
        ' The AFTER power supply photo also fulfills the corresponding existing Quality Check item.
        If item = 11 AndAlso condition = "AFTER" Then Return QualityEvidenceCategory
        Return EvidenceItems(item - 1, 1)
    End Function

    Private Function EvidenceHeading(item As Integer, condition As String) As String
        If item = 19 AndAlso Not AttachmentTableReady() Then Return EvidenceItems(item - 1, 0) & " (DATABASE SETUP PENDING)"
        If condition = "AFTER" AndAlso item = 13 AndAlso txtReqProc.Text = "EDS" Then Return EvidenceItems(item - 1, 0) & " - N/A for EDS"
        Return EvidenceItems(item - 1, 0)
    End Function

    Private Function CheckBeforeEvidence() As Boolean
        Dim complete As Boolean = CountEvidenceCategories(lblbmID.Text, "BEFORE", True) = 4
        lblEvidenc_AfterRef.Text = If(complete, "1", "0")
        Return complete
    End Function

    Private Function CountEvidenceCategories(bmID As String, condition As String, firstFourOnly As Boolean) As Integer
        Dim sql As String = "SELECT COUNT(DISTINCT BMEvidence_Category) FROM TEBMEvidenceMaking WHERE bmID=@bmID AND Condition=@condition AND BMEvidence_Category IN ('PHENOMENON','MACHINE COUNTER AND VISUAL BIN','PROGRAM LOADED','TEST BOARD'"
        If Not firstFourOnly Then
            sql &= ",'TEST CABLE','OTHER EVIDENCE'"
            ' Slide 18 places manual TELEKO only on the AFTER side.
            If condition = "AFTER" Then sql &= ",'TELEKO EVIDENCE'"
        End If
        sql &= ")"
        Using connection As New SqlConnection(connStr)
            Using command As New SqlCommand(sql, connection)
                command.Parameters.Add("@bmID", SqlDbType.Int).Value = Integer.Parse(bmID)
                command.Parameters.Add("@condition", SqlDbType.VarChar, 10).Value = condition
                connection.Open()
                Return Convert.ToInt32(command.ExecuteScalar())
            End Using
        End Using
    End Function

    Private Sub LoadEvidenceData(bmID As String)
        Using oConn As New SqlConnection(connStr)

            'Debug mode the original code is "inProc" in the procvar 6-24-2020
            Dim procvar As String = "TE"

            Using oCmd As New SqlCommand("SELECT * FROM TEBMEvidenceMaking WHERE bmID=@bmID AND (BMEvidence_Category IS NULL OR BMEvidence_Category <> @category) ORDER BY BMEvidenceID", oConn)
                oCmd.Parameters.AddWithValue("@bmID", bmID)
                oCmd.Parameters.AddWithValue("@category", QualityEvidenceCategory)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    setEvidenceData(myReader("TelekoCheckingData").ToString())
                    tbxIdeas.Text = myReader("Ideas").ToString()
                    tbxRemarks.Text = myReader("Remarks").ToString()
                    rdbDUT.SelectedValue = myReader("DUT").ToString()
                    tbxWaferNo.Text = myReader("WaferNo").ToString()

                    'need to hide Request Content Image 7-27-2020
                    If (myReader("RequestContent").ToString() <> "") Then
                        imgERequestContent.ImageUrl = myReader("RequestContent").ToString()
                    End If

                End While
                oConn.Close()
            End Using
        End Using
    End Sub

    Private Sub setEvidenceData(data As String)
        'Here is the table that will set the DUT# and Sample IC 6-24-2020
        If data <> "" Then
            Dim arrCPData() As String = data.Split("|")
            If arrCPData.Length = 5 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.txtDUTE_1.Text = arrCPDataVal1(0)
                Me.txtSampleIC1.SelectedValue = arrCPDataVal1(1)
                Me.tbxResult1.SelectedValue = arrCPDataVal1(2)
                Me.tbxJudment1.SelectedValue = arrCPDataVal1(3)

                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                Me.txtDUTE_2.Text = arrCPDataVal2(0)
                Me.txtSampleIC2.SelectedValue = arrCPDataVal2(1)
                Me.tbxResult2.SelectedValue = arrCPDataVal2(2)
                Me.tbxJudment2.SelectedValue = arrCPDataVal2(3)

                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                Me.txtDUTE_3.Text = arrCPDataVal3(0)
                Me.txtSampleIC3.SelectedValue = arrCPDataVal3(1)
                Me.tbxResult3.SelectedValue = arrCPDataVal3(2)
                Me.tbxJudment3.SelectedValue = arrCPDataVal3(3)

                Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                Me.txtDUTE_4.Text = arrCPDataVal4(0)
                Me.txtSampleIC4.SelectedValue = arrCPDataVal4(1)
                Me.tbxResult4.SelectedValue = arrCPDataVal4(2)
                Me.tbxJudment4.SelectedValue = arrCPDataVal4(3)

                Dim arrCPDataVal5() As String = arrCPData(4).Split(",")
                Me.txtDUTE_5.Text = arrCPDataVal5(0)
                Me.txtSampleIC5.SelectedValue = arrCPDataVal5(1)
                Me.tbxResult5.SelectedValue = arrCPDataVal5(2)
                Me.tbxJudment5.SelectedValue = arrCPDataVal5(3)
            End If
        End If
    End Sub

    Private Sub LoadEvidenceMaking(bmID As String)
        LoadEvidenceTable(bmID, "BEFORE", GridView2)
        BMEvidence_RCount.Text = If(CountEvidenceCategories(bmID, "BEFORE", False) = 6, "1", "0")
    End Sub

    Private Sub LoadEvidenceMaking_After(bmID As String)
        LoadEvidenceTable(bmID, "AFTER", GridView6)
        BMEvidence_RCount_After.Text = If(CountEvidenceCategories(bmID, "AFTER", False) = 7, "1", "0")
    End Sub

    ' The headings are display rows only. The database continues to store actual evidence rows.
    Private Sub LoadEvidenceTable(bmID As String, condition As String, grid As GridView)
        Dim saved As New DataTable()
        Using connection As New SqlConnection(connStr)
            Using command As New SqlCommand("SELECT BMEvidenceID, BMEvidence_Category, BMEvidence_Title, BMEvidence_Desc, BMEvidence_DateTime, BMEvidence_UploadedBy, BMEvidence_ImgFile, CN FROM gridTEBMEvidenceMaking WHERE bmID=@bmID AND Condition=@condition ORDER BY BMEvidenceID", connection)
                command.Parameters.Add("@bmID", SqlDbType.Int).Value = Integer.Parse(bmID)
                command.Parameters.Add("@condition", SqlDbType.VarChar, 10).Value = condition
                Using adapter As New SqlDataAdapter(command)
                    adapter.Fill(saved)
                End Using
            End Using
        End Using

        Dim display As New DataTable()
        display.Columns.Add("BMEvidenceID", GetType(Integer))
        For Each column As String In {"Slot", "Number", "Item", "Remarks", "CN", "Uploaded", "Uploader", "Image"}
            display.Columns.Add(column, GetType(String))
        Next
        display.Columns.Add("IsHeading", GetType(Boolean))
        display.Columns.Add("CanEdit", GetType(Boolean))
        display.Columns.Add("IsPlaceholder", GetType(Boolean))
        display.Columns.Add("AttachmentID", GetType(Integer)).DefaultValue = 0
        For item As Integer = 1 To EvidenceItems.GetLength(0)
            If Not EvidenceItemVisible(item, condition) Then Continue For
            Dim allowed As Boolean = EvidenceItemAvailable(item, condition)
            display.Rows.Add(-item, item.ToString(), If(item <= 19, item.ToString(), ""), EvidenceHeading(item, condition),
                             "", "", "", "", "", True, allowed, False, 0)
            If item = 19 Then
                Dim rowCountBeforeAttachments As Integer = display.Rows.Count
                AppendAttachmentRows(display, bmID, condition)
                If display.Rows.Count = rowCountBeforeAttachments Then AppendEmptyEvidenceRow(display, item)
                Continue For
            End If
            Dim evidenceCount As Integer = 0
            For Each row As DataRow In saved.Rows
                If EvidenceSlot(row("BMEvidence_Category").ToString(), row("BMEvidence_Title").ToString(), condition) = item Then
                    AppendEvidenceDisplayRow(display, row, item, allowed)
                    evidenceCount += 1
                End If
            Next
            If evidenceCount = 0 Then AppendEmptyEvidenceRow(display, item)
        Next
        ' Unmapped historical categories are still visible, without inventing an editing route.
        For Each row As DataRow In saved.Rows
            If EvidenceSlot(row("BMEvidence_Category").ToString(), row("BMEvidence_Title").ToString(), condition) = 0 Then
                AppendEvidenceDisplayRow(display, row, 0, False)
            End If
        Next
        grid.PageIndex = Math.Min(grid.PageIndex, Math.Max(0, (display.Rows.Count - 1) \ grid.PageSize))
        grid.DataSource = display
        grid.DataBind()
    End Sub

    Private Sub AppendEmptyEvidenceRow(display As DataTable, item As Integer)
        display.Rows.Add(0, item.ToString(), "", "", "", "", "", "", "", False, False, True, 0)
    End Sub

    Private Function EvidenceSlot(category As String, title As String, condition As String) As Integer
        ' New titles identify the exact numbered item. Existing ambiguous rows use their legacy category.
        For item As Integer = 1 To 17
            If category = EvidenceCategory(item, condition) AndAlso String.Equals(title, EvidenceItems(item - 1, 2), StringComparison.OrdinalIgnoreCase) Then Return item
        Next
        Select Case category
            Case "PHENOMENON" : Return 1
            Case "MACHINE COUNTER AND VISUAL BIN" : Return 3
            Case "PROGRAM LOADED" : Return 4
            Case "TEST BOARD" : Return 5
            Case "TEST CABLE" : Return 9
            Case "TELEKO EVIDENCE" : Return 17
            Case "OTHER EVIDENCE" : Return 18
            Case QualityEvidenceCategory : Return 20
        End Select
        Return 0
    End Function

    Protected Function SelectedEvidenceLabel(condition As String, category As String, title As String) As String
        Dim item As Integer = EvidenceSlot(category, title, condition)
        If item = 0 Then Return "SELECT"
        Return If(item <= 19, item.ToString() & ". ", "") & EvidenceHeading(item, condition)
    End Function

    Private Sub AppendEvidenceDisplayRow(display As DataTable, row As DataRow, item As Integer, canEdit As Boolean)
        Dim title As String = row("BMEvidence_Title").ToString()
        If String.IsNullOrWhiteSpace(title) Then title = row("BMEvidence_Category").ToString()
        Dim cn As String = row("CN").ToString()
        If cn = "0" OrElse row("BMEvidence_Category").ToString() <> "TEST BOARD" Then cn = ""
        display.Rows.Add(row("BMEvidenceID"), item.ToString(), "", title, row("BMEvidence_Desc").ToString(), cn,
                         row("BMEvidence_DateTime").ToString(), row("BMEvidence_UploadedBy").ToString(),
                         row("BMEvidence_ImgFile").ToString(), False, canEdit, False, 0)
    End Sub

    Private Function MayEditEvidence(condition As String) As Boolean
        Dim before As Boolean = condition = "BEFORE"
        Dim panel As Panel = If(before, pnlEvidenceMaking, pnlEvidenceMaking_After)
        Dim category As DropDownList = If(before, tbxBMEvidence_Category, tbxBMEvidence_Category_After)
        If Not panel.Enabled OrElse Not panel.Visible OrElse Not category.Enabled Then Return False
        ' Approval panels may be enabled to VIEW images; closed BMs and manager approval roles cannot edit evidence.
        If lblBMStatusID.Text = "14" OrElse inRole = "TEI" OrElse inRole = "TES" OrElse inRole = "TED" Then Return False
        ' The existing TE assignment is CurrentTE (also used by TEAccept).
        If inRole = "TE" AndAlso (lblBMStatusID.Text = "3" OrElse lblBMStatusID.Text = "12") AndAlso tbxCurrentPM.Text <> inAccountNo Then Return False
        Return True
    End Function

    Private Sub StartEvidenceEntry(condition As String, slot As String)
        Dim item As Integer
        If Not Integer.TryParse(slot, item) OrElse Not MayEditEvidence(condition) OrElse Not EvidenceItemAvailable(item, condition) Then Exit Sub
        If item = 19 Then
            OpenAttachmentEditor(condition)
            Exit Sub
        End If
        Dim before As Boolean = condition = "BEFORE"
        Dim category As DropDownList = If(before, tbxBMEvidence_Category, tbxBMEvidence_Category_After)
        category.SelectedValue = EvidenceCategory(item, condition)
        Dim title As TextBox = If(before, tbxBMEvidence_Title, tbxBMEvidence_Title_After)
        Dim remarks As TextBox = If(before, tbxBMEvidence_Desc, tbxBMEvidence_Desc_After)
        Dim side As DropDownList = If(before, ddlECondition, ddlECondition_After)
        Dim cn As DropDownList = If(before, ddlCN, ddlCN_after)
        Dim id As HiddenField = If(before, hfBMEvidenceID, hfBMEvidenceID_After)
        Dim path As HiddenField = If(before, hfBMEvidence_ImgFile, hfBMEvidence_ImgFile_After)
        Dim uploader As HiddenField = If(before, hfBMEvidence_UploadedBy, hfBMEvidence_UploadedBy_After)
        Dim na As CheckBox = If(before, chbE_NA, chbE_NA_After)
        title.Text = EvidenceItems(item - 1, 2)
        remarks.Text = ""
        side.SelectedValue = condition
        cn.SelectedIndex = 0
        id.Value = ""
        path.Value = ""
        uploader.Value = ""
        na.Checked = False
        FocusEvidenceEditor(condition)
    End Sub

    Private Sub FocusEvidenceEditor(condition As String)
        Dim field As TextBox = If(condition = "BEFORE", tbxBMEvidence_Title, tbxBMEvidence_Title_After)
        Dim script As String = "showEvidenceModal(" & If(condition = "AFTER", "true", "false") & ");" &
                              "setTimeout(function(){ var field = document.getElementById('" & field.ClientID & "'); if (field) field.focus(); }, 300);"
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "EvidenceEditor" & condition, script, True)
    End Sub

    Protected Sub EvidenceTable_PreRender(sender As Object, e As EventArgs) Handles Me.PreRender
        ConfigureEvidenceEditor("BEFORE", GridView2, tbxBMEvidence_Category, tbxBMEvidence_Title, tbxBMEvidence_Desc, ddlCN, ddlECondition, oFile, chbE_NA, hfBMEvidenceID, btnUpload, btnUpdateEMaking)
        ConfigureEvidenceEditor("AFTER", GridView6, tbxBMEvidence_Category_After, tbxBMEvidence_Title_After, tbxBMEvidence_Desc_After, ddlCN_after, ddlECondition_After, oFile_After, chbE_NA_After, hfBMEvidenceID_After, btnUpload_After, btnUpdateEMaking_After)
    End Sub

    Protected Sub EvidenceGrid_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles GridView2.RowDataBound, GridView6.RowDataBound
        If e.Row.RowType <> DataControlRowType.DataRow Then Return
        Dim rowView As System.Data.DataRowView = TryCast(e.Row.DataItem, System.Data.DataRowView)
        If rowView Is Nothing OrElse Not Convert.ToBoolean(rowView("IsPlaceholder")) Then Return

        e.Row.CssClass = "evidence-empty-state"
        e.Row.Cells(0).ColumnSpan = e.Row.Cells.Count
        For index As Integer = 1 To e.Row.Cells.Count - 1
            e.Row.Cells(index).Visible = False
        Next
    End Sub

    Private Sub ConfigureEvidenceEditor(condition As String, grid As GridView, category As DropDownList, title As TextBox, remarks As TextBox, cn As DropDownList, side As DropDownList, upload As FileUpload, na As CheckBox, id As HiddenField, add As Button, update As Button)
        Dim allowed As Boolean = MayEditEvidence(condition)
        Dim active As Boolean = allowed AndAlso category.SelectedValue <> "0"
        Dim editing As Boolean = id.Value <> ""
        category.Style("display") = "none"
        side.Style("display") = "none"
        title.Enabled = active
        Dim item As Integer = EvidenceSlot(category.SelectedValue, title.Text, condition)
        ' Fixed titles identify their numbered row on reopen; OTHER and supplemental QC remain editable.
        title.ReadOnly = item >= 1 AndAlso item <= 17 AndAlso String.Equals(title.Text, EvidenceItems(item - 1, 2), StringComparison.OrdinalIgnoreCase)
        remarks.Enabled = active
        cn.Enabled = active AndAlso category.SelectedValue = "TEST BOARD"
        upload.Enabled = active
        upload.Attributes("accept") = "image/jpeg,image/png"
        upload.Attributes("onchange") = "autoUploadEvidence(" & If(condition = "AFTER", "true", "false") & ");"
        upload.Attributes("onclick") = "if (!evidenceCameraPick) this.removeAttribute('capture');"
        If condition = "BEFORE" Then
            tr_CN.Visible = active AndAlso category.SelectedValue = "TEST BOARD"
        Else
            tr2.Visible = active AndAlso category.SelectedValue = "TEST BOARD"
        End If
        na.Enabled = active
        add.Enabled = active AndAlso Not editing
        update.Enabled = active AndAlso editing
        For Each row As GridViewRow In grid.Rows
            If Convert.ToInt32(grid.DataKeys(row.RowIndex).Value) < 0 Then row.CssClass = "evidence-heading"
            Dim addLink As LinkButton = TryCast(row.FindControl("AddEvidence"), LinkButton)
            Dim editLink As LinkButton = TryCast(row.FindControl("LinkButton2"), LinkButton)
            Dim deleteLink As LinkButton = TryCast(row.FindControl("LinkButton1"), LinkButton)
            If addLink IsNot Nothing Then addLink.Enabled = allowed
            If editLink IsNot Nothing Then editLink.Enabled = allowed
            If deleteLink IsNot Nothing Then deleteLink.Enabled = allowed AndAlso lblBMStatusID.Text = "3"
            Dim attachmentDelete As LinkButton = TryCast(row.FindControl("DeleteAttachment"), LinkButton)
            If attachmentDelete IsNot Nothing Then attachmentDelete.Enabled = allowed AndAlso lblBMStatusID.Text = "3"
        Next
    End Sub

    Private Function ValidateLegacyEvidenceInput(category As String, title As String, remarks As String, notApplicable As Boolean, upload As FileUpload, Optional existingPath As String = "") As Boolean
        If Array.IndexOf(LegacyEvidenceCategories, category) < 0 Then
            ShowQualityEvidenceMessage("Select an evidence item using ADD or EDIT.")
            Return False
        End If
        If title.Trim().Length > 50 OrElse (category = "OTHER EVIDENCE" AndAlso String.IsNullOrWhiteSpace(title)) Then
            ShowQualityEvidenceMessage("Specify OTHER evidence (maximum 50 characters).")
            Return False
        End If
        If remarks.Trim().Length > 100 OrElse ((category <> "TELEKO EVIDENCE" OrElse notApplicable) AndAlso String.IsNullOrWhiteSpace(remarks)) Then
            ShowQualityEvidenceMessage("Enter evidence remarks or an N/A reason (maximum 100 characters).")
            Return False
        End If
        If (notApplicable AndAlso upload.HasFile) OrElse (Not notApplicable AndAlso Not upload.HasFile AndAlso String.IsNullOrWhiteSpace(existingPath)) OrElse (upload.HasFile AndAlso Not ValidQualityPicture(upload)) Then
            ShowQualityEvidenceMessage("Choose a JPEG/PNG picture or mark the item N/A, not both.")
            Return False
        End If
        Return True
    End Function

    Private Function UpdateLegacyEvidence(condition As String, category As String, title As String, remarks As String, notApplicable As Boolean, upload As FileUpload, evidenceIdText As String, cn As String) As Boolean
        Dim bmID As Integer
        Dim evidenceID As Integer
        If Not Integer.TryParse(lblbmID.Text, bmID) OrElse Not Integer.TryParse(evidenceIdText, evidenceID) OrElse evidenceID <= 0 Then Return False
        Try
            Using connection As New SqlConnection(connStr)
                connection.Open()
                Dim oldPath As String
                Dim oldUploader As String
                Using command As New SqlCommand("SELECT BMEvidence_ImgFile, BMEvidence_UploadedBy FROM TEBMEvidenceMaking WHERE bmID=@bmID AND BMEvidenceID=@id AND Condition=@condition AND BMEvidence_Category=@category", connection)
                    command.Parameters.AddWithValue("@bmID", bmID)
                    command.Parameters.AddWithValue("@id", evidenceID)
                    command.Parameters.AddWithValue("@condition", condition)
                    command.Parameters.AddWithValue("@category", category)
                    Using reader As SqlDataReader = command.ExecuteReader()
                        If Not reader.Read() Then
                            ShowQualityEvidenceMessage("The selected evidence no longer belongs to this BM, condition and category.")
                            Return False
                        End If
                        oldPath = reader("BMEvidence_ImgFile").ToString()
                        oldUploader = reader("BMEvidence_UploadedBy").ToString()
                    End Using
                End Using
                If Not ValidateLegacyEvidenceInput(category, title, remarks, notApplicable, upload, oldPath) Then Return False

                Dim imagePath As String = If(notApplicable, "", oldPath)
                If upload.HasFile Then
                    Dim filename As String = Guid.NewGuid().ToString() & ".jpg"
                    upload.PostedFile.SaveAs("//172.26.220.161/TEeMaintenanceSystem" & QualityEvidenceFolder & filename)
                    imagePath = "~" & QualityEvidenceFolder & filename
                End If
                ' Never reassign a historical row's category/condition or touch BM-wide metadata.
                Dim changedImage As Boolean = upload.HasFile OrElse notApplicable
                Using command As New SqlCommand("UPDATE TEBMEvidenceMaking SET BMEvidence_Title=@title, BMEvidence_Desc=@remarks, BMEvidence_ImgFile=@image, BMEvidence_DateTime=@updated, BMEvidence_UploadedBy=@account, CN=CASE WHEN BMEvidence_Category='TEST BOARD' THEN @cn ELSE CN END, TelekoEvidence=CASE WHEN BMEvidence_Category='TELEKO EVIDENCE' AND @changedImage=1 THEN @image ELSE TelekoEvidence END WHERE bmID=@bmID AND BMEvidenceID=@id AND Condition=@condition AND BMEvidence_Category=@category", connection)
                    command.Parameters.AddWithValue("@title", title.Trim())
                    command.Parameters.AddWithValue("@remarks", remarks.Trim())
                    command.Parameters.AddWithValue("@image", imagePath)
                    command.Parameters.AddWithValue("@updated", DateTime.Now)
                    command.Parameters.AddWithValue("@account", If(changedImage, inAccountNo, oldUploader))
                    command.Parameters.AddWithValue("@cn", If(category = "TEST BOARD", cn, "0"))
                    command.Parameters.AddWithValue("@changedImage", changedImage)
                    command.Parameters.AddWithValue("@bmID", bmID)
                    command.Parameters.AddWithValue("@id", evidenceID)
                    command.Parameters.AddWithValue("@condition", condition)
                    command.Parameters.AddWithValue("@category", category)
                    If command.ExecuteNonQuery() <> 1 Then
                        ShowQualityEvidenceMessage("The selected evidence was not updated. Reload the BM and try again.")
                        Return False
                    End If
                End Using
            End Using
        Catch ex As Exception
            ShowQualityEvidenceMessage("Evidence could not be updated. Check the evidence list before retrying, or contact support.")
            Return False
        End Try
        Return True
    End Function

    Protected Sub btnUpdateEMaking_Click(sender As Object, e As EventArgs) Handles btnUpdateEMaking.Click
        If Not MayEditEvidence("BEFORE") OrElse Not btnUpdateEMaking.Enabled OrElse Not btnUpdateEMaking.Visible Then Exit Sub
        If HandleQualityEvidenceUpdate("BEFORE", tbxBMEvidence_Category.SelectedValue, tbxBMEvidence_Title.Text.Trim(), tbxBMEvidence_Desc.Text.Trim(), chbE_NA.Checked, oFile, hfBMEvidenceID.Value, True) Then Exit Sub
        If UpdateLegacyEvidence("BEFORE", tbxBMEvidence_Category.SelectedValue, tbxBMEvidence_Title.Text, tbxBMEvidence_Desc.Text, chbE_NA.Checked, oFile, hfBMEvidenceID.Value, ddlCN.SelectedValue) Then
            ResetQualityEvidenceForm("BEFORE", "Evidence updated.")
            LoadEvidenceTeleko(lblbmID.Text)
        End If
    End Sub

    Protected Sub btnUpdateEMaking_After_Click(sender As Object, e As EventArgs) Handles btnUpdateEMaking_After.Click
        If Not MayEditEvidence("AFTER") OrElse Not btnUpdateEMaking_After.Enabled OrElse Not btnUpdateEMaking_After.Visible Then Exit Sub
        If HandleQualityEvidenceUpdate("AFTER", tbxBMEvidence_Category_After.SelectedValue, tbxBMEvidence_Title_After.Text.Trim(), tbxBMEvidence_Desc_After.Text.Trim(), chbE_NA_After.Checked, oFile_After, hfBMEvidenceID_After.Value, True) Then Exit Sub
        If UpdateLegacyEvidence("AFTER", tbxBMEvidence_Category_After.SelectedValue, tbxBMEvidence_Title_After.Text, tbxBMEvidence_Desc_After.Text, chbE_NA_After.Checked, oFile_After, hfBMEvidenceID_After.Value, ddlCN_after.SelectedValue) Then
            ResetQualityEvidenceForm("AFTER", "Evidence updated.")
            LoadEvidenceTeleko(lblbmID.Text)
        End If
    End Sub

    Protected Sub btnUpload_Click(sender As Object, e As EventArgs) Handles btnUpload.Click
        If Not MayEditEvidence("BEFORE") OrElse Not btnUpload.Enabled OrElse Not btnUpload.Visible Then Exit Sub
        If tbxBMEvidence_Category.SelectedValue = QualityEvidenceCategory Then
            If Not pnlEvidenceMaking.Enabled OrElse Not pnlEvidenceMaking.Visible OrElse Not btnUpload.Enabled OrElse Not btnUpload.Visible Then Exit Sub
            If SaveQualityEvidence("BEFORE", tbxBMEvidence_Title.Text.Trim(), tbxBMEvidence_Desc.Text.Trim(), chbE_NA.Checked, oFile) Then
                ResetQualityEvidenceForm("BEFORE", "Quality Check evidence uploaded.")
            End If
            Exit Sub
        End If
        If Not ValidateLegacyEvidenceInput(tbxBMEvidence_Category.SelectedValue, tbxBMEvidence_Title.Text, tbxBMEvidence_Desc.Text, chbE_NA.Checked, oFile) Then Exit Sub
        Dim strFileName As String
        Dim strFilePath As String
        Dim strFolder As String
        Dim strFileServer As String ' for migration of path folder 02232021

        strFileServer = "//172.26.220.161/TEeMaintenanceSystem" ' for migration of path folder 02232021

        'Upload button in Evidence Making rev 10/21/2020

        strFolder = "/Upload/Evidence/TE/"

        'Get the name of the file that is posted.
        strFileName = Guid.NewGuid().ToString()  'Path.GetFileName(strFileName)

        'Create the directory if it does not exist.
        If (Not Directory.Exists(strFolder)) Then
        End If

        If Not chbE_NA.Checked Then
            If oFile.HasFile = False Then
                Exit Sub
            End If
        End If

        '===== REMOTE SERVER VERSION rev 03/23/2022=====================================================================
        '=Save the uploaded file to the server=.
        strFilePath = strFolder & strFileName & ".jpg"

        If File.Exists(strFileServer & strFilePath) Then
            lblUploadResult.Text = strFileName & " already exists on the server!"
        Else
            If Not chbE_NA.Checked Then
                oFile.PostedFile.SaveAs(strFileServer & strFilePath)
                lblUploadResult.Text = strFileName & " has been successfully uploaded."
            End If
        End If
        '==============================================================================================================

        '===== LOCAL VERSION rev 03/23/2022=====================================================================
        '=Save the uploaded file to the server=.

        '=======================================================================================================

        'Display the result of the upload.
        frmConfirmation.Visible = True

        Dim imagePath As String = If(chbE_NA.Checked, "", "~" & strFilePath)
        If tbxBMEvidence_Category.SelectedValue = "TELEKO EVIDENCE" Then

            Using connection As New SqlConnection(connStr)
                Using command As New SqlCommand("INSERT INTO TEBMEvidenceMaking (bmID, TelekoEvidence, BMEvidence_Category, Condition, BMEvidence_ImgFile, BMEvidence_Title, BMEvidence_Desc, BMEvidence_DateTime, BMEvidence_UploadedBy) VALUES (@bmID,@image,'TELEKO EVIDENCE',@condition,@image,@title,@remarks,@uploaded,@account)", connection)
                    command.Parameters.AddWithValue("@bmID", Integer.Parse(lblbmID.Text))
                    command.Parameters.AddWithValue("@image", imagePath)
                    command.Parameters.AddWithValue("@condition", "BEFORE")
                    command.Parameters.AddWithValue("@title", tbxBMEvidence_Title.Text.Trim())
                    command.Parameters.AddWithValue("@remarks", tbxBMEvidence_Desc.Text.Trim())
                    command.Parameters.AddWithValue("@uploaded", DateTime.Now)
                    command.Parameters.AddWithValue("@account", inAccountNo)
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
        Else
            If tbxBMEvidence_Category.SelectedValue = "REQUEST CONTENT" Then
                Using oConn As New SqlConnection(connStr)
                    oConn.Open()
                    Using oCmd As New SqlCommand("Update TEBMEvidenceMaking set RequestContent = '" + "~" + strFilePath + "' where bmID = '" + lblbmID.Text + "'", oConn)

                        oCmd.ExecuteNonQuery()

                    End Using
                    oConn.Close()
                End Using
            Else
                Dim eCon As String = "BEFORE"
                Dim eCN As String = ddlCN.SelectedValue

                If tbxBMEvidence_Category.SelectedValue = "TEST BOARD" Then
                    If ddlCN.SelectedValue = "0" Then
                        eCN = "CN1"
                    End If
                End If

                If ddlECondition.SelectedValue = "0" Then
                    eCon = "BEFORE"
                End If

                '    End IftbxPKGName

                Using oConn As New SqlConnection(Me.connStr)
                    Using oCmd As New SqlCommand("spTESaveEvidence_Ver1", oConn)

                        oCmd.CommandType = CommandType.StoredProcedure

                        oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                        oCmd.Parameters.AddWithValue("BMEvidence_Title", tbxBMEvidence_Title.Text)
                        oCmd.Parameters.AddWithValue("BMEvidence_Desc", tbxBMEvidence_Desc.Text)
                        oCmd.Parameters.AddWithValue("BMEvidence_Category", tbxBMEvidence_Category.SelectedValue)
                        oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", imagePath)
                        oCmd.Parameters.AddWithValue("BMEvidence_DateTime", DateTime.Now)
                        oCmd.Parameters.AddWithValue("BMEvidence_UploadedBy", Me.inAccountNo)
                        oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm1", "")
                        oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm2", "")
                        oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm3", "")
                        oCmd.Parameters.AddWithValue("TelekoCheckingData", getTelekoCheckingData())
                        oCmd.Parameters.AddWithValue("Ideas", tbxIdeas.Text)
                        oCmd.Parameters.AddWithValue("Condition", eCon)
                        oCmd.Parameters.AddWithValue("CN", eCN)
                        oCmd.Parameters.AddWithValue("Process", "TE")
                        oCmd.Parameters.AddWithValue("Remarks", tbxRemarks.Text)
                        oCmd.Parameters.AddWithValue("WaferNo", tbxWaferNo.Text)
                        oCmd.Parameters.AddWithValue("DUT", rdbDUT.SelectedValue)
                        oCmd.Parameters.AddWithValue("QualityDefect", ddlQualityDefect.SelectedValue)
                        oConn.Open()

                        oCmd.ExecuteNonQuery()

                        oConn.Close()

                    End Using
                End Using
            End If
        End If

        lblUploadResult.Text = If(chbE_NA.Checked, "N/A evidence saved.", "Evidence uploaded.")
        tbxBMEvidence_Title.Text = ""
        tbxBMEvidence_Desc.Text = ""
        tbxBMEvidence_Category.SelectedIndex = 0
        hfBMEvidenceID.Value = ""
        hfBMEvidence_ImgFile.Value = ""
        hfBMEvidence_UploadedBy.Value = ""
        ddlQualityDefect.SelectedIndex = 0
        oFile.Attributes.Clear()
        chbE_NA.Checked = False
        ddlCN.SelectedIndex = 0

        Me.LoadEvidenceMaking(Me.lblbmID.Text)
        Me.LoadEvidenceMaking_After(Me.lblbmID.Text)
        Me.LoadEvidenceData(Me.lblbmID.Text)
        Me.LoadEvidenceTeleko(Me.lblbmID.Text)
        ddlECondition.SelectedIndex = 0
        setPanelAccess(inRole)
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "CloseEvidenceBeforeUpload", "closeEvidenceModal(false);", True)

    End Sub
    Protected Sub btnUpload_After_Click(sender As Object, e As EventArgs) Handles btnUpload_After.Click
        If Not MayEditEvidence("AFTER") OrElse Not btnUpload_After.Enabled OrElse Not btnUpload_After.Visible Then Exit Sub
        If tbxBMEvidence_Category_After.SelectedValue = QualityEvidenceCategory Then
            If Not pnlEvidenceMaking_After.Enabled OrElse Not pnlEvidenceMaking_After.Visible OrElse Not btnUpload_After.Enabled OrElse Not btnUpload_After.Visible Then Exit Sub
            If SaveQualityEvidence("AFTER", tbxBMEvidence_Title_After.Text.Trim(), tbxBMEvidence_Desc_After.Text.Trim(), chbE_NA_After.Checked, oFile_After) Then
                ResetQualityEvidenceForm("AFTER", "Quality Check evidence uploaded.")
            End If
            Exit Sub
        End If
        If Not ValidateLegacyEvidenceInput(tbxBMEvidence_Category_After.SelectedValue, tbxBMEvidence_Title_After.Text, tbxBMEvidence_Desc_After.Text, chbE_NA_After.Checked, oFile_After) Then Exit Sub
        Dim strFileName As String
        Dim strFilePath As String
        Dim strFolder As String
        Dim strFileServer As String ' for migration of path folder 02232021

        strFileServer = "//172.26.220.161/TEeMaintenanceSystem" ' for migration of path folder 02232021

        'Upload button in Evidence Making rev 10/21/2020

        strFolder = "/Upload/Evidence/TE/"

        'Get the name of the file that is posted.
        strFileName = Guid.NewGuid().ToString()  'Path.GetFileName(strFileName)

        'Create the directory if it does not exist.
        If (Not Directory.Exists(strFolder)) Then
        End If

        If Not chbE_NA_After.Checked Then
            If oFile_After.HasFile = False Then
                Exit Sub
            End If
        End If

        '===== REMOTE SERVER VERSION rev 03/23/2022=====================================================================
        '=Save the uploaded file to the server=.
        strFilePath = strFolder & strFileName & ".jpg"

        If File.Exists(strFileServer & strFilePath) Then
            lblUploadResult_After.Text = strFileName & " already exists on the server!"
        Else
            If Not chbE_NA_After.Checked Then
                oFile_After.PostedFile.SaveAs(strFileServer & strFilePath)
                lblUploadResult_After.Text = strFileName & " has been successfully uploaded."
            End If
        End If

        frmConfirmation_After.Visible = True

        Dim imagePath As String = If(chbE_NA_After.Checked, "", "~" & strFilePath)
        If tbxBMEvidence_Category_After.SelectedValue = "TELEKO EVIDENCE" Then

            Using connection As New SqlConnection(connStr)
                Using command As New SqlCommand("INSERT INTO TEBMEvidenceMaking (bmID, TelekoEvidence, BMEvidence_Category, Condition, BMEvidence_ImgFile, BMEvidence_Title, BMEvidence_Desc, BMEvidence_DateTime, BMEvidence_UploadedBy) VALUES (@bmID,@image,'TELEKO EVIDENCE',@condition,@image,@title,@remarks,@uploaded,@account)", connection)
                    command.Parameters.AddWithValue("@bmID", Integer.Parse(lblbmID.Text))
                    command.Parameters.AddWithValue("@image", imagePath)
                    command.Parameters.AddWithValue("@condition", "AFTER")
                    command.Parameters.AddWithValue("@title", tbxBMEvidence_Title_After.Text.Trim())
                    command.Parameters.AddWithValue("@remarks", tbxBMEvidence_Desc_After.Text.Trim())
                    command.Parameters.AddWithValue("@uploaded", DateTime.Now)
                    command.Parameters.AddWithValue("@account", inAccountNo)
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
        Else
            If tbxBMEvidence_Category_After.SelectedValue = "REQUEST CONTENT" Then
                Using oConn As New SqlConnection(connStr)
                    oConn.Open()
                    Using oCmd As New SqlCommand("Update TEBMEvidenceMaking set RequestContent = '" + "~" + strFilePath + "' where bmID = '" + lblbmID.Text + "'", oConn)

                        oCmd.ExecuteNonQuery()

                    End Using
                    oConn.Close()
                End Using
            Else
                Dim eCon As String = "AFTER"
                Dim eCN As String = ddlCN_after.SelectedValue

                If tbxBMEvidence_Category_After.SelectedValue = "TEST BOARD" Then
                    If ddlCN_after.SelectedValue = "0" Then
                        eCN = "CN1"
                    End If
                End If

                If ddlECondition_After.SelectedValue = "0" Then
                    eCon = "AFTER"
                End If

                Using oConn As New SqlConnection(Me.connStr)
                    Using oCmd As New SqlCommand("spTESaveEvidence", oConn)

                        oCmd.CommandType = CommandType.StoredProcedure

                        oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                        oCmd.Parameters.AddWithValue("BMEvidence_Title", tbxBMEvidence_Title_After.Text)
                        oCmd.Parameters.AddWithValue("BMEvidence_Desc", tbxBMEvidence_Desc_After.Text)
                        oCmd.Parameters.AddWithValue("BMEvidence_Category", tbxBMEvidence_Category_After.SelectedValue)
                        oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", imagePath)
                        oCmd.Parameters.AddWithValue("BMEvidence_DateTime", DateTime.Now)
                        oCmd.Parameters.AddWithValue("BMEvidence_UploadedBy", Me.inAccountNo)
                        oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm1", "")
                        oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm2", "")
                        oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm3", "")
                        oCmd.Parameters.AddWithValue("TelekoCheckingData", getTelekoCheckingData())
                        oCmd.Parameters.AddWithValue("Ideas", tbxIdeas.Text)
                        oCmd.Parameters.AddWithValue("Condition", eCon)
                        oCmd.Parameters.AddWithValue("CN", eCN)
                        oCmd.Parameters.AddWithValue("Process", "TE")
                        oCmd.Parameters.AddWithValue("Remarks", tbxRemarks.Text)
                        oCmd.Parameters.AddWithValue("WaferNo", tbxWaferNo.Text)
                        oCmd.Parameters.AddWithValue("DUT", rdbDUT.SelectedValue)
                        oConn.Open()

                        oCmd.ExecuteNonQuery()

                        oConn.Close()

                    End Using
                End Using
            End If
        End If

        lblUploadResult_After.Text = If(chbE_NA_After.Checked, "N/A evidence saved.", "Evidence uploaded.")
        tbxBMEvidence_Title_After.Text = ""
        tbxBMEvidence_Desc_After.Text = ""
        tbxBMEvidence_Category_After.SelectedIndex = 0
        hfBMEvidenceID_After.Value = ""
        hfBMEvidence_ImgFile_After.Value = ""
        hfBMEvidence_UploadedBy_After.Value = ""
        oFile_After.Attributes.Clear()
        chbE_NA_After.Checked = False
        ddlCN_after.SelectedIndex = 0

        Me.LoadEvidenceMaking(Me.lblbmID.Text)
        Me.LoadEvidenceMaking_After(Me.lblbmID.Text)
        Me.LoadEvidenceData(Me.lblbmID.Text)
        Me.LoadEvidenceTeleko(Me.lblbmID.Text)
        ddlECondition_After.SelectedIndex = 0
        setPanelAccess(inRole)
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "CloseEvidenceAfterUpload", "closeEvidenceModal(true);", True)

    End Sub

    Private Sub LoadEvidenceTeleko(text As String)
        Using oConn As New SqlConnection(connStr)

            '===== ONLINE SERVER rev 03/23/2022 ===================================================================================
            Using oCmd As New SqlCommand("SELECT TOP 4 * FROM gridTEBMEvidenceMaking where bmID = '" + text + "' and BMEvidence_Category='TELEKO EVIDENCE' and TelekoEvidence <> '' and TelekoEvidence is not null ", oConn)
                '===== LOCAL SERVER rev 03/23/2022 ====================================================================================

                oConn.Open()
                Dim sda As SqlDataAdapter = New SqlDataAdapter(oCmd)
                Dim dt As DataTable = New DataTable
                sda.Fill(dt)
                GridView5.DataSource = dt
                GridView5.DataBind()
                oConn.Close()
            End Using
        End Using
    End Sub

    Private Function getTelekoCheckingData() As Object
        Dim strData As String = ""
        strData += Me.txtDUTE_1.Text & "," & Me.txtSampleIC1.Text & "," & Me.tbxResult1.SelectedValue & "," & Me.tbxJudment1.SelectedValue
        strData += "|" & Me.txtDUTE_2.Text & "," & Me.txtSampleIC2.Text & "," & Me.tbxResult2.SelectedValue & "," & Me.tbxJudment2.SelectedValue
        strData += "|" & Me.txtDUTE_3.Text & "," & Me.txtSampleIC3.Text & "," & Me.tbxResult3.SelectedValue & "," & Me.tbxJudment3.SelectedValue
        strData += "|" & Me.txtDUTE_4.Text & "," & Me.txtSampleIC4.Text & "," & Me.tbxResult4.SelectedValue & "," & Me.tbxJudment4.SelectedValue
        strData += "|" & Me.txtDUTE_5.Text & "," & Me.txtSampleIC5.Text & "," & Me.tbxResult5.SelectedValue & "," & Me.tbxJudment5.SelectedValue
        Return strData
    End Function

    Protected Sub PendingRecordsGridview2_RowDeleting(sender As Object, e As GridViewDeleteEventArgs) Handles GridView2.RowDeleting

        'Make IfElse statment for filtering the delete image for status=3 only rev 10/22/2020
        e.Cancel = True
        If Not MayEditEvidence("BEFORE") Then Exit Sub
        If (lblBMStatusID.Text = "3") Then
            Dim BMEvidenceID As Integer = Convert.ToInt32(GridView2.DataKeys(e.RowIndex).Values(0))
            If BMEvidenceID <= 0 Then Exit Sub
            Using oConn As New SqlConnection(Me.connStr)
                Dim strSQL As String = "DELETE FROM TEBMEvidenceMaking WHERE BMEvidenceID=@id AND bmID=@bmID AND Condition='BEFORE'"
                Using oCmd As New SqlCommand(strSQL, oConn)

                    oCmd.Parameters.AddWithValue("@id", BMEvidenceID)
                    oCmd.Parameters.AddWithValue("@bmID", lblbmID.Text)

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using

                Me.LoadEvidenceMaking(Me.lblbmID.Text)
                LoadEvidenceTeleko(lblbmID.Text)
                btnUpdateEMaking.Enabled = False
            End Using
        End If

        'Additional change for the Evidence making 7/7/2021
        tbxBMEvidence_Title.Text = ""
        tbxBMEvidence_Desc.Text = ""
        tbxBMEvidence_Category.SelectedIndex = 0
        hfBMEvidenceID.Value = ""
        hfBMEvidence_ImgFile.Value = ""
        hfBMEvidence_UploadedBy.Value = ""
        ddlECondition.SelectedIndex = 0
        ddlCN.SelectedIndex = 0
        oFile.Attributes.Clear()
        chbE_NA.Checked = False
        lblUploadResult.Text = ""
        If inRole = "TE" AndAlso lblBMStatusID.Text = "3" Then setPanelAccess(inRole)

    End Sub

    Protected Sub PendingRecordsGridview6_RowDeleting(sender As Object, e As GridViewDeleteEventArgs) Handles GridView6.RowDeleting

        'Make IfElse statment for filtering the delete image for status=3 only rev 10/22/2020
        e.Cancel = True
        If Not MayEditEvidence("AFTER") Then Exit Sub
        If (lblBMStatusID.Text = "3") Then
            Dim BMEvidenceID As Integer = Convert.ToInt32(GridView6.DataKeys(e.RowIndex).Values(0))
            If BMEvidenceID <= 0 Then Exit Sub
            Using oConn As New SqlConnection(Me.connStr)
                Dim strSQL As String = "DELETE FROM TEBMEvidenceMaking WHERE BMEvidenceID=@id AND bmID=@bmID AND Condition='AFTER'"
                Using oCmd As New SqlCommand(strSQL, oConn)

                    oCmd.Parameters.AddWithValue("@id", BMEvidenceID)
                    oCmd.Parameters.AddWithValue("@bmID", lblbmID.Text)

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using

                Me.LoadEvidenceMaking_After(Me.lblbmID.Text)
                LoadEvidenceTeleko(lblbmID.Text)
                btnUpdateEMaking_After.Enabled = False
            End Using
        End If

        'Additional change for the Evidence making 7/7/2021
        tbxBMEvidence_Title_After.Text = ""
        tbxBMEvidence_Desc_After.Text = ""
        tbxBMEvidence_Category_After.SelectedIndex = 0
        hfBMEvidenceID_After.Value = ""
        hfBMEvidence_ImgFile_After.Value = ""
        hfBMEvidence_UploadedBy_After.Value = ""
        ddlECondition_After.SelectedIndex = 0
        ddlCN_after.SelectedIndex = 0
        oFile_After.Attributes.Clear()
        chbE_NA_After.Checked = False
        lblUploadResult_After.Text = ""

    End Sub

    Protected Sub GridView2_PageIndexChanging(sender As Object, e As GridViewPageEventArgs) Handles GridView2.PageIndexChanging
        GridView2.PageIndex = e.NewPageIndex
        LoadEvidenceMaking(lblbmID.Text)
    End Sub

    Protected Sub GridView2_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView2.RowCommand

        If e.CommandName = "AddEvidence" Then
            StartEvidenceEntry("BEFORE", e.CommandArgument.ToString())
        ElseIf e.CommandName = "DownloadAttachment" Then
            DownloadEvidenceAttachment("BEFORE", e.CommandArgument.ToString())
        ElseIf e.CommandName = "DeleteAttachment" Then
            DeleteEvidenceAttachment("BEFORE", e.CommandArgument.ToString())
        ElseIf e.CommandName = "EditEvidence" Then
            If Not MayEditEvidence("BEFORE") Then Exit Sub

            Dim BMEvidenceID As Integer
            If Not Integer.TryParse(e.CommandArgument.ToString(), BMEvidenceID) OrElse BMEvidenceID <= 0 Then Exit Sub
            Dim SqlDataSource1 As New SqlDataSource()

            SqlDataSource1.ID = "SqlDataSource1"
            SqlDataSource1.ConnectionString = Me.connStr
            SqlDataSource1.SelectCommand = "SELECT * FROM viewTEEMaking WHERE BMEvidenceID=@id AND bmID=@bmID AND Condition='BEFORE'"
            SqlDataSource1.SelectParameters.Add("id", BMEvidenceID.ToString())
            SqlDataSource1.SelectParameters.Add("bmID", lblbmID.Text)

            Dim dv As DataView = DirectCast(SqlDataSource1.Select(DataSourceSelectArguments.Empty), DataView)
            If dv.Count = 0 Then Exit Sub
            For Each drv As DataRowView In dv
                'DETAILS OF REQUEST
                tbxBMEvidence_Title.Text = drv("BMEvidence_Title").ToString
                chbE_NA.Checked = If(drv("BMEvidence_Category").ToString() = QualityEvidenceCategory, IsQualityNotApplicable(tbxBMEvidence_Title.Text) OrElse String.IsNullOrWhiteSpace(drv("BMEvidence_ImgFile").ToString()), String.IsNullOrWhiteSpace(drv("BMEvidence_ImgFile").ToString()))
                tbxBMEvidence_Desc.Text = drv("BMEvidence_Desc").ToString
                If tbxBMEvidence_Category.Items.FindByValue(drv("BMEvidence_Category").ToString()) Is Nothing Then Exit Sub
                tbxBMEvidence_Category.SelectedValue = drv("BMEvidence_Category").ToString
                hfBMEvidence_ImgFile.Value = drv("BMEvidence_ImgFile").ToString
                hfBMEvidence_UploadedBy.Value = drv("BMEvidence_UploadedBy").ToString
                hfBMEvidenceID.Value = BMEvidenceID.ToString

                ddlCN.SelectedIndex = 0
                If tbxBMEvidence_Category.SelectedValue = "TEST BOARD" Then
                    If ddlCN.Items.FindByValue(drv("CN").ToString()) IsNot Nothing Then ddlCN.SelectedValue = drv("CN").ToString()
                Else
                End If

                ddlECondition.SelectedValue = drv("Condition").ToString
            Next

            FocusEvidenceEditor("BEFORE")
        End If

    End Sub

    Protected Sub GridView6_PageIndexChanging(sender As Object, e As GridViewPageEventArgs) Handles GridView6.PageIndexChanging
        GridView6.PageIndex = e.NewPageIndex
        LoadEvidenceMaking_After(lblbmID.Text)
    End Sub

    Protected Sub GridView6_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView6.RowCommand

        If e.CommandName = "AddEvidence" Then
            StartEvidenceEntry("AFTER", e.CommandArgument.ToString())
        ElseIf e.CommandName = "DownloadAttachment" Then
            DownloadEvidenceAttachment("AFTER", e.CommandArgument.ToString())
        ElseIf e.CommandName = "DeleteAttachment" Then
            DeleteEvidenceAttachment("AFTER", e.CommandArgument.ToString())
        ElseIf e.CommandName = "EditEvidence" Then
            If Not MayEditEvidence("AFTER") Then Exit Sub

            Dim BMEvidenceID As Integer
            If Not Integer.TryParse(e.CommandArgument.ToString(), BMEvidenceID) OrElse BMEvidenceID <= 0 Then Exit Sub
            Dim SqlDataSource1 As New SqlDataSource()

            SqlDataSource1.ID = "SqlDataSource1"
            SqlDataSource1.ConnectionString = Me.connStr
            SqlDataSource1.SelectCommand = "SELECT * FROM viewTEEMaking WHERE BMEvidenceID=@id AND bmID=@bmID AND Condition='AFTER'"
            SqlDataSource1.SelectParameters.Add("id", BMEvidenceID.ToString())
            SqlDataSource1.SelectParameters.Add("bmID", lblbmID.Text)

            Dim dv As DataView = DirectCast(SqlDataSource1.Select(DataSourceSelectArguments.Empty), DataView)
            If dv.Count = 0 Then Exit Sub
            For Each drv As DataRowView In dv
                'DETAILS OF REQUEST
                tbxBMEvidence_Title_After.Text = drv("BMEvidence_Title").ToString
                chbE_NA_After.Checked = If(drv("BMEvidence_Category").ToString() = QualityEvidenceCategory, IsQualityNotApplicable(tbxBMEvidence_Title_After.Text) OrElse String.IsNullOrWhiteSpace(drv("BMEvidence_ImgFile").ToString()), String.IsNullOrWhiteSpace(drv("BMEvidence_ImgFile").ToString()))
                tbxBMEvidence_Desc_After.Text = drv("BMEvidence_Desc").ToString
                If tbxBMEvidence_Category_After.Items.FindByValue(drv("BMEvidence_Category").ToString()) Is Nothing Then Exit Sub
                tbxBMEvidence_Category_After.SelectedValue = drv("BMEvidence_Category").ToString
                hfBMEvidence_ImgFile_After.Value = drv("BMEvidence_ImgFile").ToString
                hfBMEvidence_UploadedBy_After.Value = drv("BMEvidence_UploadedBy").ToString
                hfBMEvidenceID_After.Value = BMEvidenceID.ToString

                ddlCN_after.SelectedIndex = 0
                If tbxBMEvidence_Category_After.SelectedValue = "TEST BOARD" Then
                    If ddlCN_after.Items.FindByValue(drv("CN").ToString()) IsNot Nothing Then ddlCN_after.SelectedValue = drv("CN").ToString()
                Else
                End If

                ddlECondition_After.SelectedValue = drv("Condition").ToString
            Next

            FocusEvidenceEditor("AFTER")
        End If

    End Sub

    Private Function CategoryHasNoRemarks() As Boolean
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT * FROM TEBMEvidenceMaking WHERE BMEvidence_Category = '" + tbxBMEvidence_Category.Text + "' and Condition = '" + ddlECondition.Text + "' and bmID = '" + lblbmID.Text + "'", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                If myReader.HasRows Then
                    oConn.Close()
                    Return True
                Else
                    oConn.Close()
                    Return False
                End If
            End Using
        End Using
    End Function

    Protected Sub ddlCN_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlCN.SelectedIndexChanged
        If CN_CategoryHasNoRemarks() Then

        Else

        End If
    End Sub

    Private Function CN_CategoryHasNoRemarks() As Boolean
        Return True
    End Function

    Protected Sub ddlECondition_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlECondition.SelectedIndexChanged

        '    'had to add this elseif for "TELEKO EVIDENCE" with condition w/out remarks rev 10/27/2020
    End Sub

    Protected Sub GridView5_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView5.RowCommand

        If e.CommandName = "_Delete" AndAlso lblBMStatusID.Text = "3" AndAlso MayEditEvidence("BEFORE") Then
            Using oConn As New SqlConnection(connStr)
                oConn.Open()
                Using oCmd As New SqlCommand("DELETE FROM TEBMEvidenceMaking WHERE BMEvidenceID=@id AND bmID=@bmID AND BMEvidence_Category='TELEKO EVIDENCE' AND (Condition='BEFORE' OR (@afterAllowed=1 AND Condition='AFTER'))", oConn)
                    Dim id As Integer
                    If Not Integer.TryParse(e.CommandArgument.ToString(), id) OrElse id <= 0 Then Exit Sub
                    oCmd.Parameters.AddWithValue("@id", id)
                    oCmd.Parameters.AddWithValue("@bmID", lblbmID.Text)
                    oCmd.Parameters.AddWithValue("@afterAllowed", MayEditEvidence("AFTER"))

                    oCmd.ExecuteNonQuery()

                End Using
                oConn.Close()
            End Using
        End If
        LoadEvidenceTeleko(lblbmID.Text)
        Me.LoadEvidenceMaking(Me.lblbmID.Text)
        Me.LoadEvidenceMaking_After(Me.lblbmID.Text)
    End Sub

    Private Sub btnUploadEvidence_Click(sender As Object, e As EventArgs) Handles btnUploadEvidence.Click

    End Sub

    Protected Sub UploadButton_Click(sender As Object, e As EventArgs) Handles UploadButton.Click
        'Jovie Oct 7 2024 - Upload evidence to server folder
        Dim strFolder As String = "~/TEUpload/Evidence/TE/"
        Dim strServerFolder As String = Server.MapPath(strFolder)
        Dim fileUpload As FileUpload = CType(Me.drawingphenomenon, FileUpload)

        If fileUpload.HasFile Then
            Try
                Dim randomNumber = Guid.NewGuid().ToString()
                Dim fileType = Path.GetExtension(fileUpload.PostedFile.FileName)
                'Use random number and filetype as name, remove original filename to reduce length
                Dim fileName As String = randomNumber & fileType

                If Not Directory.Exists(strServerFolder) Then
                    Directory.CreateDirectory(strServerFolder)
                End If

                fileUpload.SaveAs(Path.Combine(strServerFolder, fileName))

                'cant use Server.MapPath strFileServer), will throw error : localfile not allowed
                phenomenonImage.ImageUrl = strFolder & fileName
            Catch ex As Exception
                Dim MyScript As String = "alert('An error occurred, you may not have access to the server path of upload.');"
                ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "Upload Error", MyScript, True)
            End Try
        End If
        frmConfirmation.Visible = True

    End Sub
End Class
