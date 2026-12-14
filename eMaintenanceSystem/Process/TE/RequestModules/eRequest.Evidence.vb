
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Private Function CheckBeforeEvidence() As Boolean
        Dim _ComUpload As Integer = 0
        Dim oConn As New SqlConnection(connStr)
        Dim oCmd1 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'PHENOMENON' AND Condition = 'BEFORE'", oConn)
        Dim oCmd2 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'MACHINE COUNTER AND VISUAL BIN' AND Condition = 'BEFORE'", oConn)
        Dim oCmd3 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'PROGRAM LOADED' AND Condition = 'BEFORE'", oConn)
        Dim oCmd4 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'TEST BOARD' AND Condition = 'BEFORE'", oConn)
        oConn.Open()
        _ComUpload += oCmd1.ExecuteScalar()
        _ComUpload += oCmd2.ExecuteScalar()
        _ComUpload += oCmd3.ExecuteScalar()
        _ComUpload += oCmd4.ExecuteScalar()
        oConn.Close()

        If (_ComUpload >= 4) Then
            lblEvidenc_AfterRef.Text = "1"
            Return True
        Else
            lblEvidenc_AfterRef.Text = "0"
            Return False
        End If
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

        '===== ONLINE SERVER rev 03/23/2022 ===================================================================================

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT * FROM gridTEBMEvidenceMaking WHERE bmID='" + bmID + "' AND Condition='BEFORE' ORDER BY BMEvidenceID", oConn)
                oConn.Open()
                Dim sda As SqlDataAdapter = New SqlDataAdapter(oCmd)
                Dim dt As DataTable = New DataTable
                sda.Fill(dt)
                GridView2.DataSource = dt
                GridView2.DataBind()
                oConn.Close()
            End Using
        End Using
        '=====================================================================================================================


        '===== LOCAL SERVER rev 03/23/2022 ===================================================================================
        'Dim SqlDataSource1_EvidenceMaking As New SqlDataSource()

        'SqlDataSource1_EvidenceMaking.ID = "SqlDataSource1_EvidenceMaking"
        ''Me.Page.Controls.Add(SqlDataSource1_EvidenceMaking)
        'SqlDataSource1_EvidenceMaking.ConnectionString = Me.connStr

        ''Added additional condition to separate the BEFORE and AFTER Evidence Making 9-3-2021
        'SqlDataSource1_EvidenceMaking.SelectCommand = "SELECT * FROM TEBMEvidenceMaking WHERE bmID='" + bmID + "' AND Condition='BEFORE' ORDER BY BMEvidenceID"


        'GridView2.DataSource = SqlDataSource1_EvidenceMaking
        'GridView2.DataBind()
        '====================================================================================================================

        If getTOp6EMaking(bmID) >= 7 Then
            BMEvidence_RCount.Text = "1"
        Else
            BMEvidence_RCount.Text = "0"
        End If

    End Sub
    Private Sub LoadEvidenceMaking_After(bmID As String)

        '===== ONLINE SERVER rev 03/23/2022 ===================================================================================

        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT * FROM gridTEBMEvidenceMaking WHERE bmID='" + bmID + "' AND Condition='AFTER' ORDER BY BMEvidenceID", oConn)
                oConn.Open()
                Dim sda As SqlDataAdapter = New SqlDataAdapter(oCmd)
                Dim dt As DataTable = New DataTable
                sda.Fill(dt)
                GridView6.DataSource = dt
                GridView6.DataBind()
                oConn.Close()
            End Using
        End Using


        If getTOp6EMaking_After(bmID) >= 7 Then
            BMEvidence_RCount_After.Text = "1"
        Else
            BMEvidence_RCount_After.Text = "0"
        End If

    End Sub

    'Private Sub LoadEvidenceMakingAfter(bmID As String)
    '    Dim SqlDataSource1_EvidenceMaking As New SqlDataSource()

    '    SqlDataSource1_EvidenceMaking.ID = "SqlDataSource1_EvidenceMaking"
    '    'Me.Page.Controls.Add(SqlDataSource1_EvidenceMaking)
    '    SqlDataSource1_EvidenceMaking.ConnectionString = Me.connStr

    '    '===== ONLINE SERVER rev 03/23/2022 ===================================================================================
    '    ''Added additional condition to separate the BEFORE and AFTER Evidence Making 9-3-2021
    '    SqlDataSource1_EvidenceMaking.SelectCommand = "SELECT * FROM gridTEBMEvidenceMaking WHERE bmID='" + bmID + "' AND Condition='AFTER' ORDER BY BMEvidenceID"
    '    '======================================================================================================================

    '    '===== LOCAL SERVER rev 03/23/2022 ====================================================================================
    '    'Added additional condition to separate the BEFORE and AFTER Evidence Making 9-3-2021
    '    'SqlDataSource1_EvidenceMaking.SelectCommand = "SELECT * FROM TEBMEvidenceMaking WHERE bmID='" + bmID + "' AND Condition='AFTER' ORDER BY BMEvidenceID"
    '    '======================================================================================================================

    '    GridView6.DataSource = SqlDataSource1_EvidenceMaking
    '    GridView6.DataBind()

    'End Sub

    Private Function getTOp6EMaking(bmID_ As String) As Integer
        Dim totRec As Integer = 0

        Dim oConn As New SqlConnection(connStr)
        Dim oBCmd1 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'PHENOMENON' AND Condition = 'BEFORE'", oConn)
        Dim oBCmd2 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'MACHINE COUNTER AND VISUAL BIN' AND Condition = 'BEFORE'", oConn)
        Dim oBCmd3 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'PROGRAM LOADED' AND Condition = 'BEFORE'", oConn)
        Dim oBCmd4 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'TEST BOARD' AND Condition = 'BEFORE'", oConn)
        Dim oBCmd5 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'TEST CABLE' AND Condition = 'BEFORE'", oConn)
        Dim oBCmd6 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'TELEKO EVIDENCE' AND Condition = 'BEFORE'", oConn)
        Dim oBCmd7 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'OTHER EVIDENCE' AND Condition = 'BEFORE'", oConn)


        oConn.Open()
        totRec += oBCmd1.ExecuteScalar()
        totRec += oBCmd2.ExecuteScalar()
        totRec += oBCmd3.ExecuteScalar()
        totRec += oBCmd4.ExecuteScalar()
        totRec += oBCmd5.ExecuteScalar()
        totRec += oBCmd6.ExecuteScalar()
        totRec += oBCmd7.ExecuteScalar()


        oConn.Close()

        Return totRec

    End Function
    Private Function getTOp6EMaking_After(bmID_ As String) As Integer
        Dim totRec As Integer = 0

        Dim oConn As New SqlConnection(connStr)


        Dim _oACmd1 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'PHENOMENON' AND Condition = 'AFTER'", oConn)
        Dim _oACmd2 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'MACHINE COUNTER AND VISUAL BIN' AND Condition = 'AFTER'", oConn)
        Dim _oACmd3 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'PROGRAM LOADED' AND Condition = 'AFTER'", oConn)
        Dim _oACmd4 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'TEST BOARD' AND Condition = 'AFTER'", oConn)
        Dim _oACmd5 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'TEST CABLE' AND Condition = 'AFTER'", oConn)
        Dim _oACmd6 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'TELEKO EVIDENCE' AND Condition = 'AFTER'", oConn)
        Dim _oACmd7 As New SqlCommand("SELECT count(bmID) FROM TEBMEvidenceMaking WHERE bmID = '" + lblbmID.Text + "' AND BMEvidence_Category = 'OTHER EVIDENCE' AND Condition = 'AFTER'", oConn)
        oConn.Open()


        totRec += _oACmd1.ExecuteScalar()
        totRec += _oACmd2.ExecuteScalar()
        totRec += _oACmd3.ExecuteScalar()
        totRec += _oACmd4.ExecuteScalar()
        totRec += _oACmd5.ExecuteScalar()
        totRec += _oACmd6.ExecuteScalar()
        totRec += _oACmd7.ExecuteScalar()
        oConn.Close()

        Return totRec

    End Function
    Protected Sub btnUpdateEMaking_Click(sender As Object, e As EventArgs) Handles btnUpdateEMaking.Click
        If HandleQualityEvidenceUpdate("BEFORE", tbxBMEvidence_Category.SelectedValue, tbxBMEvidence_Title.Text.Trim(), tbxBMEvidence_Desc.Text.Trim(), chbE_NA.Checked, oFile, hfBMEvidenceID.Value, pnlEvidenceMaking.Enabled AndAlso btnUpdateEMaking.Enabled AndAlso btnUpdateEMaking.Visible) Then Exit Sub
        Dim strFileName As String
        Dim strFilePath As String = ""
        Dim strFolder As String
        Dim strFileServer As String ' for migration of path folder 02232021

        strFileServer = "//172.26.220.161/TEeMaintenanceSystem" ' for migration of path folder 02232021

        strFolder = "/Upload/Evidence/TE/"

        'Get the name of the file that is posted.
        strFileName = oFile.PostedFile.FileName
        strFileName = Guid.NewGuid().ToString()  'Path.GetFileName(strFileName)

        'Create the directory if it does not exist.
        If (Not Directory.Exists(strFolder)) Then
            'Directory.CreateDirectory(strFolder)
        End If

        '===== REMOTE SERVER VERSION rev 03/23/2022=====================================================================
        If oFile.HasFile = True Then
            'Save the uploaded file to the server.
            strFilePath = strFolder & strFileName & ".jpg"

            If File.Exists(strFileServer & strFilePath) Then
                lblUploadResult.Text = strFileName & " already exists on the server!"
            Else
                oFile.PostedFile.SaveAs(strFileServer & strFilePath)
                lblUploadResult.Text = strFileName & " has been successfully uploaded."
            End If
        End If
        '==============================================================================================================


        '===== LOCAL VERSION rev 03/23/2022=====================================================================
        'If oFile.HasFile = True Then
        '    'Save the uploaded file to the server.
        '    strFilePath = strFolder & strFileName & ".jpg"

        '    If File.Exists(Server.MapPath(strFilePath)) Then
        '        lblUploadResult.Text = strFileName & " already exists on the server!"
        '    Else
        '        oFile.PostedFile.SaveAs(Server.MapPath(strFilePath))
        '        lblUploadResult.Text = strFileName & " has been successfully uploaded."
        '    End If
        'End If
        '======================================================================================================

        'Display the result of the upload.
        frmConfirmation.Visible = True


        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEUpdateEvidence_Ver2", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("BMEvidenceID", Me.hfBMEvidenceID.Value)
                oCmd.Parameters.AddWithValue("BMEvidence_Title", tbxBMEvidence_Title.Text)
                oCmd.Parameters.AddWithValue("BMEvidence_Desc", tbxBMEvidence_Desc.Text)
                oCmd.Parameters.AddWithValue("BMEvidence_Category", tbxBMEvidence_Category.SelectedValue)
                oCmd.Parameters.AddWithValue("BMEvidence_DateTime", DateTime.Now)
                oCmd.Parameters.AddWithValue("CN", ddlCN.SelectedValue())
                oCmd.Parameters.AddWithValue("Condition", ddlECondition.SelectedValue())
                oCmd.Parameters.AddWithValue("QualityDefect", ddlQualityDefect.SelectedValue())
                If oFile.HasFile = True Then
                    oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", "~" + strFilePath)
                    oCmd.Parameters.AddWithValue("BMEvidence_UploadedBy", Me.inAccountNo)
                Else
                    oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", hfBMEvidence_ImgFile.Value)
                    oCmd.Parameters.AddWithValue("BMEvidence_UploadedBy", hfBMEvidence_UploadedBy.Value)
                End If

                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm1", rblBMEvidence_TCConfirm1.SelectedValue)
                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm2", rblBMEvidence_TCConfirm2.SelectedValue)
                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm3", rblBMEvidence_TCConfirm3.SelectedValue)

                oCmd.Parameters.AddWithValue("Process", inProc)
                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        tbxBMEvidence_Title.Text = ""
        tbxBMEvidence_Desc.Text = ""
        tbxBMEvidence_Category.SelectedIndex = 0
        oFile.Attributes.Clear()

        hfBMEvidence_UploadedBy.Value = ""
        hfBMEvidence_ImgFile.Value = ""
        hfBMEvidenceID.Value = ""

        btnUpdateEMaking.Enabled = False
        btnUpload.Enabled = True

        Me.LoadEvidenceMaking(Me.lblbmID.Text)
        Me.LoadEvidenceMaking_After(Me.lblbmID.Text)
        Me.LoadEvidenceData(Me.lblbmID.Text)
    End Sub
    Protected Sub btnUpdateEMaking_After_Click(sender As Object, e As EventArgs) Handles btnUpdateEMaking_After.Click
        If HandleQualityEvidenceUpdate("AFTER", tbxBMEvidence_Category_After.SelectedValue, tbxBMEvidence_Title_After.Text.Trim(), tbxBMEvidence_Desc_After.Text.Trim(), chbE_NA_After.Checked, oFile_After, hfBMEvidenceID_After.Value, pnlEvidenceMaking_After.Enabled AndAlso btnUpdateEMaking_After.Enabled AndAlso btnUpdateEMaking_After.Visible) Then Exit Sub
        Dim strFileName As String
        Dim strFilePath As String = ""
        Dim strFolder As String
        Dim strFileServer As String ' for migration of path folder 02232021

        strFileServer = "//172.26.220.161/TEeMaintenanceSystem" ' for migration of path folder 02232021

        strFolder = "/Upload/Evidence/TE/"

        'Get the name of the file that is posted.
        strFileName = oFile_After.PostedFile.FileName
        strFileName = Guid.NewGuid().ToString()  'Path.GetFileName(strFileName)

        'Create the directory if it does not exist.
        If (Not Directory.Exists(strFolder)) Then
            'Directory.CreateDirectory(strFolder)
        End If


        If oFile_After.HasFile = True Then
            'Save the uploaded file to the server.
            strFilePath = strFolder & strFileName & ".jpg"

            If File.Exists(strFileServer & strFilePath) Then
                lblUploadResult_After.Text = strFileName & " already exists on the server!"
            Else
                oFile_After.PostedFile.SaveAs(strFileServer & strFilePath)
                lblUploadResult_After.Text = strFileName & " has been successfully uploaded."
            End If
        End If

        frmConfirmation_After.Visible = True


        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEUpdateEvidence", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("BMEvidenceID", Me.hfBMEvidenceID_After.Value)
                oCmd.Parameters.AddWithValue("BMEvidence_Title", tbxBMEvidence_Title_After.Text)
                oCmd.Parameters.AddWithValue("BMEvidence_Desc", tbxBMEvidence_Desc_After.Text)
                oCmd.Parameters.AddWithValue("BMEvidence_Category", tbxBMEvidence_Category_After.SelectedValue)
                oCmd.Parameters.AddWithValue("BMEvidence_DateTime", DateTime.Now)
                oCmd.Parameters.AddWithValue("CN", ddlCN_after.SelectedValue())
                oCmd.Parameters.AddWithValue("Condition", ddlECondition_After.SelectedValue())

                If oFile_After.HasFile = True Then
                    oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", "~" + strFilePath)
                    oCmd.Parameters.AddWithValue("BMEvidence_UploadedBy", Me.inAccountNo)
                Else
                    oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", hfBMEvidence_ImgFile_After.Value)
                    oCmd.Parameters.AddWithValue("BMEvidence_UploadedBy", hfBMEvidence_UploadedBy_After.Value)
                End If

                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm1", rblBMEvidence_TCConfirm1.SelectedValue)
                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm2", rblBMEvidence_TCConfirm2.SelectedValue)
                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm3", rblBMEvidence_TCConfirm3.SelectedValue)

                oCmd.Parameters.AddWithValue("Process", inProc)
                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        tbxBMEvidence_Title_After.Text = ""
        tbxBMEvidence_Desc_After.Text = ""
        tbxBMEvidence_Category_After.SelectedIndex = 0
        oFile_After.Attributes.Clear()

        hfBMEvidence_UploadedBy_After.Value = ""
        hfBMEvidence_ImgFile_After.Value = ""
        hfBMEvidenceID_After.Value = ""

        btnUpdateEMaking_After.Enabled = False
        btnUpload_After.Enabled = True

        Me.LoadEvidenceMaking(Me.lblbmID.Text)
        Me.LoadEvidenceMaking_After(Me.lblbmID.Text)
        Me.LoadEvidenceData(Me.lblbmID.Text)
    End Sub

    Protected Sub btnUpload_Click(sender As Object, e As EventArgs) Handles btnUpload.Click
        If tbxBMEvidence_Category.SelectedValue = QualityEvidenceCategory Then
            If Not pnlEvidenceMaking.Enabled OrElse Not pnlEvidenceMaking.Visible OrElse Not btnUpload.Enabled OrElse Not btnUpload.Visible Then Exit Sub
            If SaveQualityEvidence("BEFORE", tbxBMEvidence_Title.Text.Trim(), tbxBMEvidence_Desc.Text.Trim(), chbE_NA.Checked, oFile) Then
                ResetQualityEvidenceForm("BEFORE", "Quality Check evidence uploaded.")
            End If
            Exit Sub
        End If
        Dim strFileName As String
        Dim strFilePath As String
        Dim strFolder As String
        Dim strFileServer As String ' for migration of path folder 02232021

        strFileServer = "//172.26.220.161/TEeMaintenanceSystem" ' for migration of path folder 02232021

        'Upload button in Evidence Making rev 10/21/2020

        strFolder = "/Upload/Evidence/TE/"

        'Get the name of the file that is posted.
        strFileName = oFile.PostedFile.FileName
        strFileName = Guid.NewGuid().ToString()  'Path.GetFileName(strFileName)

        'Create the directory if it does not exist.
        If (Not Directory.Exists(strFolder)) Then
            'Directory.CreateDirectory(strFolder)
        End If

        If Not chbE_NA.Checked Then
            If oFile.HasFile = False Then
                Exit Sub
            End If
        End If

        '===== REMOTE SERVER VERSION rev 03/23/2022=====================================================================
        '=Save the uploaded file to the server=.
        strFilePath = strFolder & strFileName & ".jpg"

        'If File.Exists(Server.MapPath(strFilePath)) Then ' for migration of path folder 02232021
        If File.Exists(strFileServer & strFilePath) Then
            lblUploadResult.Text = strFileName & " already exists on the server!"
        Else
            If Not chbE_NA.Checked Then
                'oFile.PostedFile.SaveAs(Server.MapPath(strFilePath)) ' for migration of path folder 02232021
                oFile.PostedFile.SaveAs(strFileServer & strFilePath)
                lblUploadResult.Text = strFileName & " has been successfully uploaded."
            End If
        End If
        '==============================================================================================================

        '===== LOCAL VERSION rev 03/23/2022=====================================================================       
        '=Save the uploaded file to the server=.
        'strFilePath = strFolder & strFileName & ".jpg"

        'If File.Exists(Server.MapPath(strFilePath)) Then
        '    lblUploadResult.Text = strFileName & " already exists on the server!"
        'Else
        '    If Not chbE_NA.Checked Then
        '        oFile.PostedFile.SaveAs(Server.MapPath(strFilePath))
        '        lblUploadResult.Text = strFileName & " has been successfully uploaded."
        '    End If
        'End If
        '=======================================================================================================


        'Display the result of the upload.
        frmConfirmation.Visible = True

        If tbxBMEvidence_Category.SelectedValue = "TELEKO EVIDENCE" Then

            Dim TeleCon As String = ddlECondition.SelectedValue

            'for simulation Before and After Data additional for Teleko Evidence rev 10/22/2020
            If ddlECondition.SelectedValue = "0" Then
                TeleCon = "BEFORE"
            End If
            'If Not CheckBeforeEvidence() Then
            '    If ddlECondition.SelectedValue = "0" Then
            '        TeleCon = "BEFORE"
            '    End If
            'End If
            Using oConn As New SqlConnection(connStr)
                oConn.Open()
                Using oCmd As New SqlCommand("Insert into TEBMEvidenceMaking (bmID, TelekoEvidence, BMEvidence_Category, Condition, BMEvidence_ImgFile) values ('" + lblbmID.Text + "', '" + "~" + strFilePath + "', 'TELEKO EVIDENCE', '" + TeleCon + "', '" + "~" + strFilePath + "' )", oConn)

                    oCmd.ExecuteNonQuery()

                End Using
                oConn.Close()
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
                Dim eCon As String = ddlECondition.SelectedValue
                Dim eCN As String = ddlCN.SelectedValue

                If tbxBMEvidence_Category.SelectedValue = "TEST BOARD" Then
                    If ddlCN.SelectedValue = "0" Then
                        eCN = "CN1"
                    End If
                End If

                If ddlECondition.SelectedValue = "0" Then
                    eCon = "BEFORE"
                End If



                'If Not CheckBeforeEvidence() Then
                '    If tbxBMEvidence_Category.SelectedValue = "TEST BOARD" Then
                '        If ddlCN.SelectedValue = "0" Then
                '            eCN = "CN1"
                '        End If
                '    End If
                '    If ddlECondition.SelectedValue = "0" Then
                '        eCon = "BEFORE"
                '    End IftbxPKGName
                'End If

                Using oConn As New SqlConnection(Me.connStr)
                    Using oCmd As New SqlCommand("spTESaveEvidence_Ver1", oConn)

                        oCmd.CommandType = CommandType.StoredProcedure

                        oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                        oCmd.Parameters.AddWithValue("BMEvidence_Title", tbxBMEvidence_Title.Text)
                        oCmd.Parameters.AddWithValue("BMEvidence_Desc", tbxBMEvidence_Desc.Text)
                        oCmd.Parameters.AddWithValue("BMEvidence_Category", tbxBMEvidence_Category.SelectedValue)
                        oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", "~" + strFilePath)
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



        tbxBMEvidence_Title.Text = ""
        tbxBMEvidence_Desc.Text = ""
        tbxBMEvidence_Category.SelectedIndex = 0
        ddlQualityDefect.SelectedIndex = 0
        oFile.Attributes.Clear()
        chbE_NA.Checked = False
        ddlCN.SelectedIndex = 0

        Me.LoadEvidenceMaking(Me.lblbmID.Text)
        Me.LoadEvidenceMaking_After(Me.lblbmID.Text)
        Me.LoadEvidenceData(Me.lblbmID.Text)
        Me.LoadEvidenceTeleko(Me.lblbmID.Text)
        ddlECondition.SelectedIndex = 0
        enabledPanelsTE()

    End Sub
    Protected Sub btnUpload_After_Click(sender As Object, e As EventArgs) Handles btnUpload_After.Click
        If tbxBMEvidence_Category_After.SelectedValue = QualityEvidenceCategory Then
            If Not pnlEvidenceMaking_After.Enabled OrElse Not pnlEvidenceMaking_After.Visible OrElse Not btnUpload_After.Enabled OrElse Not btnUpload_After.Visible Then Exit Sub
            If SaveQualityEvidence("AFTER", tbxBMEvidence_Title_After.Text.Trim(), tbxBMEvidence_Desc_After.Text.Trim(), chbE_NA_After.Checked, oFile_After) Then
                ResetQualityEvidenceForm("AFTER", "Quality Check evidence uploaded.")
            End If
            Exit Sub
        End If
        Dim strFileName As String
        Dim strFilePath As String
        Dim strFolder As String
        Dim strFileServer As String ' for migration of path folder 02232021

        strFileServer = "//172.26.220.161/TEeMaintenanceSystem" ' for migration of path folder 02232021

        'Upload button in Evidence Making rev 10/21/2020

        strFolder = "/Upload/Evidence/TE/"

        'Get the name of the file that is posted.
        strFileName = oFile_After.PostedFile.FileName
        strFileName = Guid.NewGuid().ToString()  'Path.GetFileName(strFileName)

        'Create the directory if it does not exist.
        If (Not Directory.Exists(strFolder)) Then
            'Directory.CreateDirectory(strFolder)
        End If

        If Not chbE_NA_After.Checked Then
            If oFile_After.HasFile = False Then
                Exit Sub
            End If
        End If

        '===== REMOTE SERVER VERSION rev 03/23/2022=====================================================================
        '=Save the uploaded file to the server=.
        strFilePath = strFolder & strFileName & ".jpg"

        'If File.Exists(Server.MapPath(strFilePath)) Then ' for migration of path folder 02232021
        If File.Exists(strFileServer & strFilePath) Then
            lblUploadResult_After.Text = strFileName & " already exists on the server!"
        Else
            If Not chbE_NA_After.Checked Then
                'oFile.PostedFile.SaveAs(Server.MapPath(strFilePath)) ' for migration of path folder 02232021
                oFile_After.PostedFile.SaveAs(strFileServer & strFilePath)
                lblUploadResult_After.Text = strFileName & " has been successfully uploaded."
            End If
        End If

        frmConfirmation_After.Visible = True

        If tbxBMEvidence_Category_After.SelectedValue = "TELEKO EVIDENCE" Then

            Dim TeleCon As String = ddlECondition_After.SelectedValue

            'for simulation Before and After Data additional for Teleko Evidence rev 10/22/2020
            If ddlECondition_After.SelectedValue = "0" Then
                TeleCon = "BEFORE"
            End If
            'If Not CheckBeforeEvidence() Then
            '    If ddlECondition.SelectedValue = "0" Then
            '        TeleCon = "BEFORE"
            '    End If
            'End If
            Using oConn As New SqlConnection(connStr)
                oConn.Open()
                Using oCmd As New SqlCommand("Insert into TEBMEvidenceMaking (bmID, TelekoEvidence, BMEvidence_Category, Condition, BMEvidence_ImgFile) values ('" + lblbmID.Text + "', '" + "~" + strFilePath + "', 'TELEKO EVIDENCE', '" + TeleCon + "', '" + "~" + strFilePath + "' )", oConn)

                    oCmd.ExecuteNonQuery()

                End Using
                oConn.Close()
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
                Dim eCon As String = ddlECondition_After.SelectedValue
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
                        oCmd.Parameters.AddWithValue("BMEvidence_ImgFile", "~" + strFilePath)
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



        tbxBMEvidence_Title_After.Text = ""
        tbxBMEvidence_Desc_After.Text = ""
        tbxBMEvidence_Category_After.SelectedIndex = 0
        oFile_After.Attributes.Clear()
        chbE_NA_After.Checked = False
        ddlCN_after.SelectedIndex = 0

        Me.LoadEvidenceMaking(Me.lblbmID.Text)
        Me.LoadEvidenceMaking_After(Me.lblbmID.Text)
        Me.LoadEvidenceData(Me.lblbmID.Text)
        Me.LoadEvidenceTeleko(Me.lblbmID.Text)
        ddlECondition_After.SelectedIndex = 0
        enabledPanelsTE()

    End Sub

    Private Sub LoadEvidenceTeleko(text As String)
        Using oConn As New SqlConnection(connStr)

            '===== ONLINE SERVER rev 03/23/2022 ===================================================================================
            Using oCmd As New SqlCommand("SELECT TOP 4 * FROM gridTEBMEvidenceMaking where bmID = '" + text + "' and BMEvidence_Category='TELEKO EVIDENCE' and TelekoEvidence <> '' and TelekoEvidence is not null ", oConn)
                '===== LOCAL SERVER rev 03/23/2022 ====================================================================================
                'Using oCmd As New SqlCommand("SELECT TOP 4 * FROM TEBMEvidenceMaking where bmID = '" + text + "' and BMEvidence_Category='TELEKO EVIDENCE' and TelekoEvidence <> '' and TelekoEvidence is not null ", oConn)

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
        If Not pnlEvidenceMaking.Enabled OrElse Not pnlEvidenceMaking.Visible Then Exit Sub
        If (lblBMStatusID.Text = "3") Then
            Dim BMEvidenceID As Integer = Convert.ToInt32(GridView2.DataKeys(e.RowIndex).Values(0))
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
                'Response.Redirect(Request.RawUrl)
                btnUpdateEMaking.Enabled = False
            End Using
        End If

        'Additional change for the Evidence making 7/7/2021
        tbxBMEvidence_Title.Text = ""
        tbxBMEvidence_Desc.Text = ""
        tbxBMEvidence_Category.SelectedIndex = 0
        ddlECondition.SelectedIndex = 0
        ddlCN.SelectedIndex = 0
        oFile.Attributes.Clear()
        chbE_NA.Checked = False
        lblUploadResult.Text = ""


    End Sub

    Protected Sub PendingRecordsGridview6_RowDeleting(sender As Object, e As GridViewDeleteEventArgs) Handles GridView6.RowDeleting

        'Make IfElse statment for filtering the delete image for status=3 only rev 10/22/2020
        e.Cancel = True
        If Not pnlEvidenceMaking_After.Enabled OrElse Not pnlEvidenceMaking_After.Visible Then Exit Sub
        If (lblBMStatusID.Text = "3") Then
            Dim BMEvidenceID As Integer = Convert.ToInt32(GridView6.DataKeys(e.RowIndex).Values(0))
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
                ' LoadEvidenceTeleko(lblbmID.Text)
                'Response.Redirect(Request.RawUrl)
                btnUpdateEMaking_After.Enabled = False
            End Using
        End If

        'Additional change for the Evidence making 7/7/2021
        tbxBMEvidence_Title_After.Text = ""
        tbxBMEvidence_Desc_After.Text = ""
        tbxBMEvidence_Category_After.SelectedIndex = 0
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

        If (e.CommandName = "ZoomImage") Then
            mdlImageEM.ImageUrl = e.CommandArgument.ToString()
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "Pop", "ShowFull();", True)

            'check on error on deleting teleko image in the gridview2 lower table rev 10/23/2020
        ElseIf e.CommandName = "Select" Then
            If Not pnlEvidenceMaking.Enabled OrElse Not pnlEvidenceMaking.Visible Then Exit Sub

            Dim ass As String = e.CommandArgument.ToString
            Dim BMEvidenceID As Integer = Convert.ToInt32(e.CommandArgument)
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
                chbE_NA.Checked = drv("BMEvidence_Category").ToString = QualityEvidenceCategory AndAlso IsQualityNotApplicable(tbxBMEvidence_Title.Text)
                tbxBMEvidence_Desc.Text = drv("BMEvidence_Desc").ToString
                tbxBMEvidence_Category.SelectedValue = drv("BMEvidence_Category").ToString
                hfBMEvidence_ImgFile.Value = drv("BMEvidence_ImgFile").ToString
                hfBMEvidence_UploadedBy.Value = drv("BMEvidence_UploadedBy").ToString
                hfBMEvidenceID.Value = BMEvidenceID.ToString

                If tbxBMEvidence_Category.SelectedValue <> "TELEKO EVIDENCE" Then
                    ddlCN.SelectedValue = drv("CN").ToString
                Else
                End If

                ddlECondition.SelectedValue = drv("Condition").ToString
                'rblBMEvidence_TCConfirm1.SelectedValue = drv("BMEvidence_TCConfirm1").ToString
                'rblBMEvidence_TCConfirm2.SelectedValue = drv("BMEvidence_TCConfirm2").ToString
                'rblBMEvidence_TCConfirm3.SelectedValue = drv("BMEvidence_TCConfirm3").ToString
            Next

            btnUpdateEMaking.Enabled = True
            'btnUpload.Enabled = False
        End If


    End Sub

    Protected Sub GridView6_PageIndexChanging(sender As Object, e As GridViewPageEventArgs) Handles GridView6.PageIndexChanging
        GridView6.PageIndex = e.NewPageIndex
        LoadEvidenceMaking_After(lblbmID.Text)
    End Sub

    Protected Sub GridView6_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView6.RowCommand

        If (e.CommandName = "ZoomImage") Then
            mdlImageEM.ImageUrl = e.CommandArgument.ToString()
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "Pop", "ShowFull();", True)

            'check on error on deleting teleko image in the gridview2 lower table rev 10/23/2020
        ElseIf e.CommandName = "Select" Then
            If Not pnlEvidenceMaking_After.Enabled OrElse Not pnlEvidenceMaking_After.Visible Then Exit Sub

            Dim ass As String = e.CommandArgument.ToString
            Dim BMEvidenceID As Integer = Convert.ToInt32(e.CommandArgument)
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
                chbE_NA_After.Checked = drv("BMEvidence_Category").ToString = QualityEvidenceCategory AndAlso IsQualityNotApplicable(tbxBMEvidence_Title_After.Text)
                tbxBMEvidence_Desc_After.Text = drv("BMEvidence_Desc").ToString
                tbxBMEvidence_Category_After.SelectedValue = drv("BMEvidence_Category").ToString
                hfBMEvidence_ImgFile_After.Value = drv("BMEvidence_ImgFile").ToString
                hfBMEvidence_UploadedBy_After.Value = drv("BMEvidence_UploadedBy").ToString
                hfBMEvidenceID_After.Value = BMEvidenceID.ToString

                If tbxBMEvidence_Category_After.SelectedValue <> "TELEKO EVIDENCE" Then
                    ddlCN_after.SelectedValue = drv("CN").ToString
                Else
                End If

                ddlECondition_After.SelectedValue = drv("Condition").ToString
                'rblBMEvidence_TCConfirm1.SelectedValue = drv("BMEvidence_TCConfirm1").ToString
                'rblBMEvidence_TCConfirm2.SelectedValue = drv("BMEvidence_TCConfirm2").ToString
                'rblBMEvidence_TCConfirm3.SelectedValue = drv("BMEvidence_TCConfirm3").ToString
            Next

            btnUpdateEMaking_After.Enabled = True
            'btnUpload.Enabled = False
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

        'If (tbxBMEvidence_Category.Text = "PHENOMENON") Then
        '    tr_Rem.Style("display") = "contents"
        '    tbxBMEvidence_Desc.Visible = True

        '    tr_CN.Style("display") = "none"
        '    ddlCN.Visible = False

        'ElseIf (tbxBMEvidence_Category.Text = "MACHINE COUNTER AND VISUAL BIN") Then
        '    tr_Rem.Style("display") = "contents"
        '    tbxBMEvidence_Desc.Visible = True

        '    tr_CN.Style("display") = "none"
        '    ddlCN.Visible = False

        'ElseIf (tbxBMEvidence_Category.Text = "PROGRAM LOADED") Then
        '    tr_Rem.Style("display") = "contents"
        '    tbxBMEvidence_Desc.Visible = True

        '    tr_CN.Style("display") = "none"
        '    ddlCN.Visible = False

        'ElseIf (tbxBMEvidence_Category.Text = "TEST BOARD") Then
        '    tr_Rem.Style("display") = "contents"
        '    tbxBMEvidence_Desc.Visible = True

        '    tr_CN.Style("display") = "contents"
        '    ddlCN.Visible = True

        'ElseIf (tbxBMEvidence_Category.Text = "TEST CABLE") Then
        '    tr_Rem.Style("display") = "contents"
        '    tbxBMEvidence_Desc.Visible = True

        '    tr_CN.Style("display") = "none"
        '    ddlCN.Visible = False

        'ElseIf (tbxBMEvidence_Category.Text = "TELEKO EVIDENCE") Then
        '    tr_Rem.Style("display") = "contents"
        '    tbxBMEvidence_Desc.Visible = True

        '    tr_CN.Style("display") = "none"
        '    ddlCN.Visible = False

        'ElseIf (tbxBMEvidence_Category.Text = "OTHER EVIDENCE") Then
        '    tr_Rem.Style("display") = "contents"
        '    tbxBMEvidence_Desc.Visible = True

        '    tr_CN.Style("display") = "none"
        '    ddlCN.Visible = False

        'End If

        'If CategoryHasNoRemarks() Then
        '    If tbxBMEvidence_Category.Text <> "OTHER EVIDENCE" Then
        '        tbxBMEvidence_Desc.Visible = False
        '        tr_Rem.Style("display") = "none"
        '        tbxBMEvidence_Desc.Text = ""
        '    Else
        '        tbxBMEvidence_Desc.Visible = True
        '        tr_Rem.Style("display") = "contents"
        '        tbxBMEvidence_Desc.Text = ""
        '    End If
        '    'had to add this elseif for "TELEKO EVIDENCE" with condition w/out remarks rev 10/27/2020
        'ElseIf tbxBMEvidence_Category.Text = "TELEKO EVIDENCE" Then
        '    tbxBMEvidence_Desc.Visible = False
        '    tr_Rem.Style("display") = "none"
        '    tbxBMEvidence_Desc.Text = ""
        'Else
        '    tbxBMEvidence_Desc.Visible = True
        '    tr_Rem.Style("display") = "contents"
        'End If
    End Sub

    Protected Sub GridView5_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView5.RowCommand


        'added zoomimage function in the TELEKO evidence rev 10/21/2020
        If e.CommandName = "ZoomImage" Then
            mdlImageEM.ImageUrl = e.CommandArgument.ToString()
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "Pop", "ShowFull();", True)
        ElseIf e.CommandName = "_Delete" And lblBMStatusID.Text = "3" Then
            Using oConn As New SqlConnection(connStr)
                oConn.Open()
                Using oCmd As New SqlCommand("Delete from TEBMEvidenceMaking WHERE BMEvidenceID = '" + e.CommandArgument.ToString() + "'", oConn)

                    oCmd.ExecuteNonQuery()

                End Using
                oConn.Close()
            End Using
        End If
        LoadEvidenceTeleko(lblbmID.Text)
        Me.LoadEvidenceMaking(Me.lblbmID.Text)
    End Sub

    Private Sub btnUploadEvidence_Click(sender As Object, e As EventArgs) Handles btnUploadEvidence.Click

    End Sub

    Protected Sub tbxBMEvidence_Category_SelectedIndexChanged(sender As Object, e As EventArgs)
        'tbxBMEvidence combo box selected items rev 10/21/2020
        'If CheckBeforeEvidence() Then 'disable so that it can access the remarks even in after rev 10/21/2020
        If tbxBMEvidence_Category.SelectedValue = "REQUEST CONTENT" Then
            'tr_Rem.Style("display") = "none"
            'tbxBMEvidence_Desc.Visible = False

            'tr_Con.Style("display") = "none"
            'ddlECondition.Visible = True

            'tr_CN.Style("display") = "none"
            'ddlCN.Visible = True

            Me.ddlECondition.Enabled = True
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = True
            oFile.Enabled = True
            btnUpload.Enabled = True
            btnUpdateEMaking.Enabled = True

        ElseIf tbxBMEvidence_Category.SelectedValue = "TEST BOARD" Then

            'tr_Rem.Style("display") = "contents"
            'tbxBMEvidence_Desc.Visible = True

            'tr_Con.Style("display") = "contents"
            'ddlECondition.Visible = True

            'tr_CN.Style("display") = "contents"
            'ddlCN.Visible = True
            Me.ddlECondition.Enabled = True
            Me.ddlCN.Enabled = True
            Me.tbxBMEvidence_Desc.Enabled = True
            oFile.Enabled = True
            btnUpload.Enabled = True
            btnUpdateEMaking.Enabled = True


        ElseIf tbxBMEvidence_Category.SelectedValue = "TELEKO EVIDENCE" Then
            'tr_Rem.Style("display") = "none"
            'tbxBMEvidence_Desc.Visible = False

            ''add condition for the before and after remarks rev 10/21/2020
            'tr_Con.Style("display") = "contents"
            'ddlECondition.Visible = True

            'tr_CN.Style("display") = "none"
            'ddlCN.Visible = True

            Me.ddlECondition.Enabled = True
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False
            oFile.Enabled = True
            btnUpload.Enabled = True
            btnUpdateEMaking.Enabled = True

        ElseIf tbxBMEvidence_Category.SelectedValue = "0" Then
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False
            oFile.Enabled = False
            btnUpload.Enabled = False
            btnUpdateEMaking.Enabled = True
        Else

            If tbxBMEvidence_Category.SelectedValue = "BEFORE QUALITY CONDITION" Then
                Me.ddlECondition.Enabled = False
                Me.ddlECondition.SelectedValue = "BEFORE"
                Me.ddlQualityDefect.Enabled = True
                Me.tbxBMEvidence_Desc.Enabled = True
                oFile.Enabled = True
                btnUpload.Enabled = True
                btnUpdateEMaking.Enabled = True
                Me.ddlCN.Enabled = False
            ElseIf tbxBMEvidence_Category.SelectedValue = "AFTER QUALITY CONDITION" Then
                Me.ddlECondition.Enabled = False
                Me.ddlECondition.SelectedValue = "AFTER"
                Me.ddlQualityDefect.Enabled = True
                Me.tbxBMEvidence_Desc.Enabled = True
                oFile.Enabled = True
                btnUpload.Enabled = True
                btnUpdateEMaking.Enabled = True
                Me.ddlCN.Enabled = False
            ElseIf tbxBMEvidence_Category.SelectedValue = "IDEAL QUALITY CONDITION" Then
                Me.ddlECondition.Enabled = False
                Me.ddlECondition.SelectedValue = "AFTER"
                Me.ddlQualityDefect.Enabled = True
                Me.tbxBMEvidence_Desc.Enabled = True
                oFile.Enabled = True
                btnUpload.Enabled = True
                btnUpdateEMaking.Enabled = True
                Me.ddlCN.Enabled = False
            Else
                Me.ddlQualityDefect.Enabled = False
                Me.ddlECondition.Enabled = True
                Me.ddlECondition.SelectedValue = "0"
                Me.ddlCN.Enabled = False
                Me.tbxBMEvidence_Desc.Enabled = True
                oFile.Enabled = True
                btnUpload.Enabled = True
                btnUpdateEMaking.Enabled = True
            End If


        End If


    End Sub
    Protected Sub tbxBMEvidence_Category_After_SelectedIndexChanged(sender As Object, e As EventArgs)
        'tbxBMEvidence combo box selected items rev 10/21/2020
        'If CheckBeforeEvidence() Then 'disable so that it can access the remarks even in after rev 10/21/2020
        If tbxBMEvidence_Category_After.SelectedValue = "REQUEST CONTENT" Then
            'tr_Rem.Style("display") = "none"
            'tbxBMEvidence_Desc.Visible = False

            'tr_Con.Style("display") = "none"
            'ddlECondition.Visible = True

            'tr_CN.Style("display") = "none"
            'ddlCN.Visible = True

            Me.ddlECondition_After.Enabled = True
            Me.ddlCN_after.Enabled = False
            Me.tbxBMEvidence_Desc_After.Enabled = True
            oFile_After.Enabled = True
            btnUpload_After.Enabled = True
            btnUpdateEMaking_After.Enabled = True

        ElseIf tbxBMEvidence_Category_After.SelectedValue = "TEST BOARD" Then

            'tr_Rem.Style("display") = "contents"
            'tbxBMEvidence_Desc.Visible = True

            'tr_Con.Style("display") = "contents"
            'ddlECondition.Visible = True

            'tr_CN.Style("display") = "contents"
            'ddlCN.Visible = True
            Me.ddlECondition_After.Enabled = True
            Me.ddlCN_after.Enabled = True
            Me.tbxBMEvidence_Desc_After.Enabled = True
            oFile_After.Enabled = True
            btnUpload_After.Enabled = True
            btnUpdateEMaking_After.Enabled = True


        ElseIf tbxBMEvidence_Category_After.SelectedValue = "TELEKO EVIDENCE" Then
            'tr_Rem.Style("display") = "none"
            'tbxBMEvidence_Desc.Visible = False

            ''add condition for the before and after remarks rev 10/21/2020
            'tr_Con.Style("display") = "contents"
            'ddlECondition.Visible = True

            'tr_CN.Style("display") = "none"
            'ddlCN.Visible = True

            Me.ddlECondition_After.Enabled = True
            Me.ddlCN_after.Enabled = False
            Me.tbxBMEvidence_Desc_After.Enabled = False
            oFile_After.Enabled = True
            btnUpload_After.Enabled = True
            btnUpdateEMaking_After.Enabled = True

        ElseIf tbxBMEvidence_Category_After.SelectedValue = "0" Then
            Me.ddlECondition_After.Enabled = False
            Me.ddlCN_after.Enabled = False
            Me.tbxBMEvidence_Desc_After.Enabled = False
            oFile_After.Enabled = False
            btnUpload_After.Enabled = False
            btnUpdateEMaking_After.Enabled = True
        Else
            If tbxBMEvidence_Category.SelectedValue = "BEFORE QUALITY CONDITION" Then
                Me.ddlECondition_After.Enabled = False
                Me.ddlECondition_After.SelectedValue = "BEFORE"

                Me.tbxBMEvidence_Desc_After.Enabled = True
                oFile_After.Enabled = True
                btnUpload_After.Enabled = True
                btnUpdateEMaking_After.Enabled = True
                Me.ddlCN_after.Enabled = False
            ElseIf tbxBMEvidence_Category.SelectedValue = "AFTER QUALITY CONDITION" Then
                Me.ddlECondition_After.Enabled = False
                Me.ddlECondition_After.SelectedValue = "AFTER"

                Me.tbxBMEvidence_Desc_After.Enabled = True
                oFile_After.Enabled = True
                btnUpload_After.Enabled = True
                btnUpdateEMaking_After.Enabled = True
                Me.ddlCN_after.Enabled = False
            ElseIf tbxBMEvidence_Category.SelectedValue = "IDEAL QUALITY CONDITION" Then
                Me.ddlECondition_After.Enabled = False
                Me.ddlECondition_After.SelectedValue = "AFTER"

                Me.tbxBMEvidence_Desc_After.Enabled = True
                oFile_After.Enabled = True
                btnUpload_After.Enabled = True
                btnUpdateEMaking_After.Enabled = True
                Me.ddlCN_after.Enabled = False
            Else

                Me.ddlECondition_After.Enabled = True
                Me.ddlECondition_After.SelectedValue = "0"
                Me.ddlCN_after.Enabled = False
                Me.tbxBMEvidence_Desc_After.Enabled = True
                oFile_After.Enabled = True
                btnUpload_After.Enabled = True
                btnUpdateEMaking_After.Enabled = True


            End If


        End If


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
