Imports System.Data.SqlClient
Imports System.IO

Partial Public Class eRequest_TE

    Private Const AttachmentMaxBytes As Integer = 10 * 1024 * 1024
    Private Const AttachmentFolder As String = "//172.26.220.161/TEeMaintenanceSystem/Upload/TEAttachments/"
    Private attachmentTableExists As Boolean?

    ' Keep the existing photo workflow usable until the separate attachment table is deployed.
    Private Function AttachmentTableReady() As Boolean
        If Not attachmentTableExists.HasValue Then
            Using connection As New SqlConnection(connStr)
                Using command As New SqlCommand("SELECT CASE WHEN COL_LENGTH(N'dbo.TEBMAttachment', N'StoredFileName') IS NOT NULL AND COL_LENGTH(N'dbo.TEBMAttachment', N'FileBytes') IS NOT NULL THEN 1 ELSE 0 END", connection)
                    connection.Open()
                    attachmentTableExists = Convert.ToInt32(command.ExecuteScalar()) = 1
                End Using
            End Using
        End If
        Return attachmentTableExists.Value
    End Function

    Private Function IsSelectedAttachmentBM(bmID As String) As Boolean
        Dim selectedId As Integer
        Dim requestedId As Integer
        Return Request.IsAuthenticated AndAlso Not String.IsNullOrWhiteSpace(inAccountNo) AndAlso
            Integer.TryParse(Convert.ToString(Session("_recID")), selectedId) AndAlso
            Integer.TryParse(bmID, requestedId) AndAlso requestedId > 0 AndAlso requestedId = selectedId
    End Function

    Private Function MayViewAttachment(condition As String) As Boolean
        If Not IsSelectedAttachmentBM(lblbmID.Text) Then Return False
        If condition = "BEFORE" Then Return pnlEvidenceMaking.Visible
        Return condition = "AFTER" AndAlso pnlEvidenceMaking_After.Visible
    End Function

    Private Function MayEditAttachment(condition As String) As Boolean
        Return MayViewAttachment(condition) AndAlso MayEditEvidence(condition) AndAlso AttachmentTableReady()
    End Function

    Private Sub AppendAttachmentRows(display As DataTable, bmID As String, condition As String)
        If Not IsSelectedAttachmentBM(bmID) OrElse Not AttachmentTableReady() Then Exit Sub
        Using connection As New SqlConnection(connStr)
            Using command As New SqlCommand("SELECT AttachmentID, FileName, Remarks, UploadedAt, UploadedBy FROM dbo.TEBMAttachment WHERE bmID=@bmID AND Condition=@condition ORDER BY AttachmentID", connection)
                command.Parameters.Add("@bmID", SqlDbType.Int).Value = Integer.Parse(bmID)
                command.Parameters.Add("@condition", SqlDbType.VarChar, 10).Value = condition
                connection.Open()
                Using reader As SqlDataReader = command.ExecuteReader()
                    While reader.Read()
                        ' A file is not a photo and must never use its evidence ID, editor or delete command.
                        display.Rows.Add(0, "19", "", reader("FileName").ToString(), reader("Remarks").ToString(), "",
                                         reader("UploadedAt").ToString(), reader("UploadedBy").ToString(), "", False, True, False,
                                         Convert.ToInt32(reader("AttachmentID")))
                    End While
                End Using
            End Using
        End Using
    End Sub

    Private Sub OpenAttachmentEditor(condition As String)
        If Not MayEditAttachment(condition) Then Exit Sub
        ViewState("AttachmentCondition") = condition
        lblAttachmentTitle.Text = "(" & condition & ") Upload File"
        txtAttachmentRemarks.Text = ""
        ShowAttachmentEditor("")
    End Sub

    Private Sub ShowAttachmentEditor(message As String)
        lblAttachmentResult.Text = message
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "AttachmentEditor", "$('#evidenceAttachmentModal').modal('show');", True)
    End Sub

    Private Function ValidAttachmentExtension(extension As String) As Boolean
        Select Case extension
            Case ".pdf", ".xlsx", ".xls", ".docx", ".doc", ".pptx", ".ppt", ".txt", ".csv"
                Return True
        End Select
        Return False
    End Function

    ' Use only generated GUID filenames with an allowed extension; never accept a posted path.
    Private Function AttachmentFilePath(storedName As String) As String
        Dim fileID As Guid
        If storedName.Length <= 32 OrElse Not Guid.TryParseExact(storedName.Substring(0, 32), "N", fileID) OrElse
            Not ValidAttachmentExtension(storedName.Substring(32)) Then Return Nothing
        Return Path.Combine(AttachmentFolder, storedName)
    End Function

    Private Function DeleteStoredAttachment(storedName As String) As Boolean
        Dim filePath As String = AttachmentFilePath(storedName)
        If filePath Is Nothing Then Return False
        Try
            File.Delete(filePath)
            Return True
        Catch ex As IOException
            Return False
        Catch ex As UnauthorizedAccessException
            Return False
        End Try
    End Function

    ' Files are never executed or served by a public upload URL. Reject obvious renamed files.
    Private Function ValidAttachmentContents(extension As String, data As Byte()) As Boolean
        If data.Length = 0 OrElse data.Length > AttachmentMaxBytes Then Return False
        Select Case extension
            Case ".pdf"
                Return data.Length >= 5 AndAlso System.Text.Encoding.ASCII.GetString(data, 0, 5) = "%PDF-"
            Case ".xlsx", ".docx", ".pptx"
                Return data.Length >= 4 AndAlso data(0) = &H50 AndAlso data(1) = &H4B AndAlso data(2) = &H3 AndAlso data(3) = &H4
            Case ".xls", ".doc", ".ppt"
                Return data.Length >= 8 AndAlso data(0) = &HD0 AndAlso data(1) = &HCF AndAlso data(2) = &H11 AndAlso data(3) = &HE0 AndAlso
                    data(4) = &HA1 AndAlso data(5) = &HB1 AndAlso data(6) = &H1A AndAlso data(7) = &HE1
            Case ".txt", ".csv"
                Return True
        End Select
        Return False
    End Function

    Protected Sub btnSaveAttachment_Click(sender As Object, e As EventArgs) Handles btnSaveAttachment.Click
        Dim condition As String = Convert.ToString(ViewState("AttachmentCondition"))
        Dim status As Integer
        If Not MayEditAttachment(condition) OrElse Not Integer.TryParse(lblBMStatusID.Text, status) Then Exit Sub

        Dim remarks As String = txtAttachmentRemarks.Text.Trim()
        If remarks.Length > 100 OrElse Not fileEvidenceAttachment.HasFile OrElse
            fileEvidenceAttachment.PostedFile.ContentLength > AttachmentMaxBytes Then
            ShowAttachmentEditor("Choose a file up to 10 MB and enter up to 100 characters of remarks.")
            Exit Sub
        End If

        Dim fileName As String
        Try
            fileName = Path.GetFileName(fileEvidenceAttachment.FileName)
        Catch ex As ArgumentException
            ShowAttachmentEditor("Choose a file with a valid filename.")
            Exit Sub
        End Try
        If String.IsNullOrWhiteSpace(fileName) OrElse fileName.Length > 255 OrElse fileName.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 Then
            ShowAttachmentEditor("Enter a valid filename up to 255 characters.")
            Exit Sub
        End If
        Dim extension As String = Path.GetExtension(fileName).ToLowerInvariant()
        If Not ValidAttachmentExtension(extension) Then
            ShowAttachmentEditor("This file type is not permitted.")
            Exit Sub
        End If
        Dim data As Byte() = fileEvidenceAttachment.FileBytes
        If Not ValidAttachmentContents(extension, data) Then
            ShowAttachmentEditor("The file is empty, exceeds 10 MB or does not match its extension.")
            Exit Sub
        End If

        Dim storedName As String = Guid.NewGuid().ToString("N") & extension
        Dim filePath As String = AttachmentFilePath(storedName)
        Dim createdFile As Boolean = False
        Try
            Directory.CreateDirectory(AttachmentFolder)
            Using output As New FileStream(filePath, FileMode.CreateNew, FileAccess.Write, FileShare.None)
                createdFile = True
                output.Write(data, 0, data.Length)
            End Using
        Catch ex As Exception When TypeOf ex Is IOException OrElse TypeOf ex Is UnauthorizedAccessException
            Dim cleanupFailed As Boolean = createdFile AndAlso Not DeleteStoredAttachment(storedName)
            ShowAttachmentEditor("Could not save the file. Check access to the Upload attachment folder, then retry." &
                                 If(cleanupFailed, " An unused file remains for administrator cleanup.", ""))
            Exit Sub
        End Try

        Try
            Using connection As New SqlConnection(connStr)
                Using command As New SqlCommand("INSERT INTO dbo.TEBMAttachment (bmID, Condition, FileName, Remarks, UploadedBy, StoredFileName, FileBytes) OUTPUT INSERTED.AttachmentID " &
                    "SELECT b.bmID, @condition, @name, @remarks, @account, @storedName, @size FROM dbo.TEBMMaintenance b " &
                    "WHERE b.bmID=@bmID AND b.BMStatusID=@status AND b.BMStatusID<>14 AND (@isTE=0 OR b.CurrentTE=@account)", connection)
                    command.Parameters.Add("@bmID", SqlDbType.Int).Value = Integer.Parse(lblbmID.Text)
                    command.Parameters.Add("@condition", SqlDbType.VarChar, 10).Value = condition
                    command.Parameters.Add("@name", SqlDbType.NVarChar, 255).Value = fileName
                    command.Parameters.Add("@remarks", SqlDbType.NVarChar, 100).Value = remarks
                    command.Parameters.Add("@account", SqlDbType.VarChar, 20).Value = inAccountNo
                    command.Parameters.Add("@storedName", SqlDbType.VarChar, 50).Value = storedName
                    command.Parameters.Add("@size", SqlDbType.Int).Value = data.Length
                    command.Parameters.Add("@status", SqlDbType.Int).Value = status
                    command.Parameters.Add("@isTE", SqlDbType.Bit).Value = inRole = "TE"
                    connection.Open()
                    If command.ExecuteScalar() Is Nothing Then
                        Dim removed As Boolean = DeleteStoredAttachment(storedName)
                        ShowAttachmentEditor("The BM status or assignment has changed. Reopen the request and try again." &
                                             If(removed, "", " An unused file remains for administrator cleanup."))
                        Exit Sub
                    End If
                End Using
            End Using
        Catch ex As SqlException
            ' A connection failure can occur after SQL commits; keep the file rather than break a committed record.
            ShowAttachmentEditor("Could not confirm the attachment record. Reopen the BM before retrying; an unused file may remain.")
            Exit Sub
        End Try

        ViewState.Remove("AttachmentCondition")
        txtAttachmentRemarks.Text = ""
        lblAttachmentResult.Text = ""
        ReloadAttachmentGrid(condition)
    End Sub

    Private Sub ReloadAttachmentGrid(condition As String)
        If condition = "BEFORE" Then
            LoadEvidenceMaking(lblbmID.Text)
        Else
            LoadEvidenceMaking_After(lblbmID.Text)
        End If
    End Sub

    Private Sub DownloadEvidenceAttachment(condition As String, argument As String)
        Dim attachmentID As Integer
        If Not MayViewAttachment(condition) OrElse Not AttachmentTableReady() OrElse
            Not Integer.TryParse(argument, attachmentID) OrElse attachmentID <= 0 Then Exit Sub

        Dim fileName As String
        Dim storedName As String
        Dim fileBytes As Integer
        Using connection As New SqlConnection(connStr)
            Using command As New SqlCommand("SELECT FileName, StoredFileName, FileBytes FROM dbo.TEBMAttachment WHERE AttachmentID=@id AND bmID=@bmID AND Condition=@condition", connection)
                command.Parameters.Add("@id", SqlDbType.Int).Value = attachmentID
                command.Parameters.Add("@bmID", SqlDbType.Int).Value = Integer.Parse(lblbmID.Text)
                command.Parameters.Add("@condition", SqlDbType.VarChar, 10).Value = condition
                connection.Open()
                Using reader As SqlDataReader = command.ExecuteReader()
                    If Not reader.Read() Then Exit Sub
                    fileName = reader("FileName").ToString()
                    storedName = reader("StoredFileName").ToString()
                    fileBytes = Convert.ToInt32(reader("FileBytes"))
                End Using
            End Using
        End Using
        Dim extension As String = Path.GetExtension(fileName).ToLowerInvariant()
        Dim filePath As String = AttachmentFilePath(storedName)
        If Not ValidAttachmentExtension(extension) OrElse filePath Is Nothing OrElse
            Not storedName.EndsWith(extension, StringComparison.OrdinalIgnoreCase) OrElse fileBytes < 1 OrElse fileBytes > AttachmentMaxBytes Then Exit Sub

        Dim data As Byte()
        Try
            Using input As New FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read)
                If input.Length <> fileBytes Then
                    ShowQualityEvidenceMessage("The attachment size does not match the saved record.")
                    Exit Sub
                End If
                Using reader As New BinaryReader(input)
                    data = reader.ReadBytes(fileBytes)
                End Using
            End Using
        Catch ex As Exception When TypeOf ex Is IOException OrElse TypeOf ex Is UnauthorizedAccessException
            ShowQualityEvidenceMessage("The attachment file is unavailable. Check the Upload attachment folder.")
            Exit Sub
        End Try
        If data.Length <> fileBytes Then Exit Sub

        Response.Clear()
        Response.ContentType = "application/octet-stream"
        Response.Cache.SetCacheability(HttpCacheability.NoCache)
        Response.Cache.SetNoStore()
        Response.AddHeader("X-Content-Type-Options", "nosniff")
        Response.AddHeader("Content-Disposition", "attachment; filename=""attachment-" & attachmentID.ToString() & extension &
                           """; filename*=UTF-8''" & Uri.EscapeDataString(fileName).Replace("'", "%27"))
        Response.BinaryWrite(data)
        Response.Flush()
        Response.SuppressContent = True
        Context.ApplicationInstance.CompleteRequest()
    End Sub

    Private Sub DeleteEvidenceAttachment(condition As String, argument As String)
        Dim attachmentID As Integer
        If Not MayEditAttachment(condition) OrElse lblBMStatusID.Text <> "3" OrElse
            Not Integer.TryParse(argument, attachmentID) OrElse attachmentID <= 0 Then Exit Sub
        Dim deletedFile As String
        Using connection As New SqlConnection(connStr)
            Using command As New SqlCommand("DELETE a OUTPUT DELETED.StoredFileName FROM dbo.TEBMAttachment a INNER JOIN dbo.TEBMMaintenance b ON b.bmID=a.bmID " &
                "WHERE a.AttachmentID=@id AND a.bmID=@bmID AND a.Condition=@condition AND b.BMStatusID=3 AND (@isTE=0 OR b.CurrentTE=@account)", connection)
                command.Parameters.Add("@id", SqlDbType.Int).Value = attachmentID
                command.Parameters.Add("@bmID", SqlDbType.Int).Value = Integer.Parse(lblbmID.Text)
                command.Parameters.Add("@condition", SqlDbType.VarChar, 10).Value = condition
                command.Parameters.Add("@isTE", SqlDbType.Bit).Value = inRole = "TE"
                command.Parameters.Add("@account", SqlDbType.VarChar, 20).Value = inAccountNo
                connection.Open()
                deletedFile = Convert.ToString(command.ExecuteScalar())
            End Using
        End Using
        If deletedFile <> "" AndAlso Not DeleteStoredAttachment(deletedFile) Then
            ShowQualityEvidenceMessage("The attachment record was deleted, but its file could not be removed. Contact the administrator.")
        End If
        ReloadAttachmentGrid(condition)
    End Sub
End Class
