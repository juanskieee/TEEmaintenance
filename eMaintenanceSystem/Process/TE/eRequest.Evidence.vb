
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE
    Private Sub LoadEvidenceData(bmID As String)
        Using oConn As New SqlConnection(connStr)

            'Debug mode the original code is "inProc" in the procvar 6-24-2020
            Dim procvar As String = "TE"

            Using oCmd As New SqlCommand("SELECT * FROM TEBMEvidenceMaking WHERE bmID='" + bmID + "'  ORDER BY BMEvidenceID", oConn)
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

    Private Sub LoadTSC(BMCaseID As String)
        Dim SqlDataSource1_TSC As New SqlDataSource()

        SqlDataSource1_TSC.ID = "SqlDataSource1_TSC"
        Me.Page.Controls.Add(SqlDataSource1_TSC)
        SqlDataSource1_TSC.ConnectionString = Me.connStr


        SqlDataSource1_TSC.SelectCommand = "SELECT * FROM gridTSC WHERE BMCaseID=" & BMCaseID & " AND Process = 'TE' ORDER BY BMTscID"


        GridView3.DataSource = SqlDataSource1_TSC
        GridView3.DataBind()

    End Sub

    Private Sub LoadOCAP()
        Dim SqlDataSource1_OCAP As New SqlDataSource()

        SqlDataSource1_OCAP.ID = "SqlDataSource1_OCAP"
        Me.Page.Controls.Add(SqlDataSource1_OCAP)
        SqlDataSource1_OCAP.ConnectionString = Me.connStr


        SqlDataSource1_OCAP.SelectCommand = "SELECT * FROM gridBMOCAP where Process = 'TE' ORDER BY BMOCAPID"


        GridView4.DataSource = SqlDataSource1_OCAP
        GridView4.DataBind()

    End Sub

    Protected Sub GridView1_SelectedIndexChanged(sender As Object, e As EventArgs) Handles GridView1.SelectedIndexChanged

    End Sub
    Private Function getVRNumber(rank As Integer) As String
        Dim Result As String = ""
        Dim Column As String = "VRNumber"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT VRNumber1, VRNumber2, VRNumber3 FROM [eMaintenanceSystemDB].[dbo].[VRNumber] WHERE bmID='" & lblbmID.Text & "'"
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = DC.ExecuteReader

        Do While DR.Read
            Result = DR(Column & rank).ToString
        Loop

        oConn.Close()
        Return Result
    End Function
    Protected Sub btnUpdateEMaking_Click(sender As Object, e As EventArgs) Handles btnUpdateEMaking.Click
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

                If oFile.HasFile = True Then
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
                    eCon = "BEFORE"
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


End Class
