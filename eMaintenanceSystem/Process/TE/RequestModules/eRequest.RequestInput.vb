
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Protected Sub tbxLOTNo_TextChanged(sender As Object, e As EventArgs) Handles tbxLOTNo.TextChanged


    End Sub



    Protected Sub rbnUseDummyFrames_SelectedIndexChanged(sender As Object, e As EventArgs)
        'Remove 5/28/2019 
        'If rbnUseDummyFrames.SelectedValue = "Yes" Then
        '    tbxDummyIn.Enabled = True
        '    rbnDummyInUOM.Enabled = True
        '    tbxDummyOut.Enabled = True
        '    rbnDummyOutUOM.Enabled = True
        'ElseIf rbnUseDummyFrames.SelectedValue = "No" Then
        '    tbxDummyIn.Enabled = False
        '    rbnDummyInUOM.Enabled = False
        '    tbxDummyOut.Enabled = False
        '    rbnDummyOutUOM.Enabled = False
        '    tbxDummyOut.Text = ""
        'End If
    End Sub

    Protected Sub ddlMCNo_SelectedIndexChanged1(sender As Object, e As EventArgs) Handles ddlMCNo.SelectedIndexChanged

        If checkOnBMMac(ddlMCNo.SelectedValue) = True Then

            Me.FailureText.Text = "Machine " & ddlMCNo.SelectedValue & " already have an Ongoing BM Request..."

            Dim MyScript As String = "alert('Machine " & ddlMCNo.Text & "already have an Ongoing BM Request....');"
            ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "BM REQUEST", MyScript, True)

            ddlMCNo.SelectedValue = 0

            Exit Sub
        Else
            Me.FailureText.Text = ""
        End If

        'Me.inProc = getProc(ddlMCNo.SelectedValue)

        'Using oConn As New SqlConnection(connStr)
        '    Using oCmd As New SqlCommand("SELECT a.MCType, a.BMTemplate FROM MCType a inner join MCList b on a.MCTypeID = b.MCTypeID where b.MCNo='" + Me.ddlMCNo.Text + "' AND b.MCLocation='" & Me.inLoc & "' and b.ProcessID = '3'", oConn)
        '        oCmd.CommandType = CommandType.Text
        '        oConn.Open()

        '        Dim myReader As SqlDataReader = oCmd.ExecuteReader()
        '        While myReader.Read
        '            If myReader.HasRows = True Then
        '                tbxMCType.Text = myReader("MCType").ToString()
        '                'hfBMTemplate.Value = myReader("BMTemplate").ToString
        '                Me.LoadBMList(Me.ddlMCNo.Text)
        '            End If
        '        End While


        '        oConn.Close()
        '    End Using
        'End Using

        'Using oConn As New SqlConnection(connStr)
        '    Using oCmd As New SqlCommand("SELECT a.BMMCUnit, a.BMMCUnitID FROM BMMCUnit a inner join MCType b on(a.MCTypeID=b.MCTypeID) WHERE b.MCType='" & Me.tbxTesterType.Text & "' and b.ProcessID = '3'", oConn)
        '        oCmd.CommandType = CommandType.Text
        '        oConn.Open()
        '        DDLOPBMUnitID.DataSource = oCmd.ExecuteReader()
        '        DDLOPBMUnitID.DataTextField = "BMMCUnit"
        '        DDLOPBMUnitID.DataValueField = "BMMCUnitID"
        '        DDLOPBMUnitID.DataBind()
        '        'Change from BMUNIT to DEFECTIVE UNIT
        '        '
        '        '
        '        '
        '        oConn.Close()
        '    End Using
        'End Using
        'DDLOPBMUnitID.Items.Insert(0, New ListItem("Select", "0"))


        'Using oConn As New SqlConnection(connStr)
        '    Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [BMCase] a INNER JOIN [MCType] b on(a.MCTypeID=b.MCTypeID) WHERE b.MCType='" & Me.tbxTesterType.Text & "' and b.ProcessID = '3' ORDER BY a.BMCase", oConn)
        '        oCmd.CommandType = CommandType.Text
        '        oConn.Open()
        '        ddlRequestItem.DataSource = oCmd.ExecuteReader()
        '        ddlRequestItem.DataTextField = "BMCase"
        '        ddlRequestItem.DataValueField = "BMCaseID"
        '        ddlRequestItem.DataBind()
        '        oConn.Close()
        '    End Using
        'End Using
        'ddlRequestItem.Items.Insert(0, New ListItem("Select", "0"))

        'Using oConn As New SqlConnection(connStr)
        '    Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [BMCase] a INNER JOIN [MCType] b on(a.MCTypeID=b.MCTypeID) WHERE b.MCType='" & Me.tbxTesterType.Text & "' and b.ProcessID = '3' ORDER BY a.BMCase ", oConn)
        '        oCmd.CommandType = CommandType.Text
        '        oConn.Open()
        '        ddlAccRequestItem.DataSource = oCmd.ExecuteReader()
        '        ddlAccRequestItem.DataTextField = "BMCase"
        '        ddlAccRequestItem.DataValueField = "BMCaseID"
        '        ddlAccRequestItem.DataBind()
        '        oConn.Close()
        '    End Using
        'End Using
        'ddlAccRequestItem.Items.Insert(0, New ListItem("Select", "0"))

        'If hfBMTemplate.Value = "EDS / ATC Process (PM)" Then
        '    tbxKanagataNo.Enabled = True
        'End If

    End Sub

    Protected Sub DDLOPBMUnitID_SelectedIndexChanged(sender As Object, e As EventArgs)
        'If isOCAPExist(DDLOPBMUnitID.SelectedValue) = True Then
        '    'OCAP
        '    LoadOCAP(DDLOPBMUnitID.SelectedValue.ToString)
        '    Me.tpOcap.Visible = True

        'Else
        '    Me.tpOcap.Visible = False
        'End If
    End Sub


    Protected Sub ddlBMACCCauseID_SelectedIndexChanged(sender As Object, e As EventArgs)
        tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlBMACCCauseID.SelectedValue, "BM4M")
    End Sub

    Protected Sub ddlRequestItem_SelectedIndexChanged(sender As Object, e As EventArgs)
        'If isOCAPExist(ddlRequestItem.SelectedValue) = True Then
        '    'OCAP
        '    LoadOCAP(ddlRequestItem.SelectedValue.ToString)
        '    Me.tpOcap.Visible = True

        'Else
        '    Me.tpOcap.Visible = False
        'End If
    End Sub
    Protected Sub ddlWhy4_SelectedIndexChanged(sender As Object, e As EventArgs)
        tbxSummaryBMWhy.Text = ddlWhy4.SelectedItem.Text
        txt4M_PM.Text = Me.getBMWhyInfo(ddlWhy4.SelectedValue, "BM4M")
    End Sub

    Protected Sub btnOKTE1_Click(sender As Object, e As EventArgs) Handles btnOKTE1.Click
        tbxE1.Text = inAccountNo
    End Sub

    Protected Sub btnOKTE2_Click(sender As Object, e As EventArgs) Handles btnOKTE2.Click
        tbxE2.Text = inAccountNo
    End Sub

    Protected Sub btnOKTE3_Click(sender As Object, e As EventArgs) Handles btnOKTE3.Click
        tbxE3.Text = inAccountNo
    End Sub

    Protected Sub btnOKTE4_Click(sender As Object, e As EventArgs) Handles btnOKTE4.Click
        tbxE4.Text = inAccountNo
    End Sub

    Protected Sub ddlBMUnitID_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlBMUnitID.SelectedIndexChanged
        getBMCPoint_SummaryTab(ddlBMUnitID.SelectedValue)
    End Sub

    Protected Sub ddlACCBMUnitID_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlACCBMUnitID.SelectedIndexChanged
        getBMCPoint_Accreditors("", ddlACCBMUnitID.SelectedValue)
    End Sub

    Protected Sub tbxFTProgram_TextChanged(sender As Object, e As EventArgs) Handles tbxFTProgram.TextChanged
        Dim var As String
        Dim StrArry() As String

        If Me.IsPostBack Then
            var = tbxFTProgram.Text
            StrArry = var.Split(",")
            If StrArry.Length > 7 Then
                tbxFTProgram.Text = StrArry(7)
            End If

        End If
    End Sub

    Protected Sub btnOKTE5_Click(sender As Object, e As EventArgs) Handles btnOKTE5.Click
        tbxE5.Text = inAccountNo
    End Sub


    Protected Sub btnConOK1_Click(sender As Object, e As EventArgs) Handles btnConOK1.Click
        tbxNGU1.Text = inAccountNo
    End Sub

    Protected Sub btnConOK2_Click(sender As Object, e As EventArgs) Handles btnConOK2.Click
        tbxNGU2.Text = inAccountNo
    End Sub

    Protected Sub btnConOK3_Click(sender As Object, e As EventArgs) Handles btnConOK3.Click
        tbxNGU3.Text = inAccountNo
    End Sub

    Protected Sub btnConOK4_Click(sender As Object, e As EventArgs) Handles btnConOK4.Click
        tbxNGU4.Text = inAccountNo
    End Sub

    Protected Sub btnConOK5_Click(sender As Object, e As EventArgs) Handles btnConOK5.Click
        tbxNGU5.Text = inAccountNo
    End Sub

    Protected Sub ddl4m_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddl4m.SelectedIndexChanged
        If Me.IsPostBack Then
            If ddl4m.SelectedValue = 1 Then
                ddCauseOptions.Items.Clear()
                'ddCauseOptions.Items.Insert(0, "OP")
                'ddCauseOptions.Items.Insert(1, "TE")
                'ddCauseOptions.Items.Insert(2, "OTHER")
                ddCauseOptions.Items.Add("OP")
                ddCauseOptions.Items.Add("TE")
                ddCauseOptions.Items.Add("OTHER")
                tbx4MCause1.Text = ddCauseOptions.SelectedValue

            ElseIf ddl4m.SelectedValue = 2 Then
                'ddCauseOptions.Items.Insert(0, "TESTER")
                'ddCauseOptions.Items.Insert(1, "BOX")
                'ddCauseOptions.Items.Insert(2, "OTHER")
                ddCauseOptions.Items.Clear()
                ddCauseOptions.Items.Add("TESTER")
                ddCauseOptions.Items.Add("BOX")
                ddCauseOptions.Items.Add("OTHER")
                tbx4MCause1.Text = ddCauseOptions.SelectedValue

            ElseIf ddl4m.SelectedValue = 3 Then
                ddCauseOptions.Items.Clear()
                ddCauseOptions.Items.Add("FORCE")
                ddCauseOptions.Items.Add("NATURAL")
                ddCauseOptions.Items.Add("ELECTRICAL")
                tbx4MCause1.Text = ddCauseOptions.SelectedValue
                'ddCauseOptions.Items.Insert(0, "FORCE")
                'ddCauseOptions.Items.Insert(1, "NATURAL")
                'ddCauseOptions.Items.Insert(2, "ELECTRICAL")

            ElseIf ddl4m.SelectedValue = 4 Then
                ddCauseOptions.Items.Clear()
                'ddCauseOptions.Items.Insert(0, "STANDARD")
                'ddCauseOptions.Items.Insert(1, "PREVENTION")
                'ddCauseOptions.Items.Insert(2, "OTHER")


                ddCauseOptions.Items.Add("STANDARD")
                ddCauseOptions.Items.Add("PREVENTION")
                ddCauseOptions.Items.Add("OTHER")
                tbx4MCause1.Text = ddCauseOptions.SelectedValue
            Else
                ddCauseOptions.Items.Clear()
            End If
        End If
    End Sub

    Protected Sub ddCauseOptions_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddCauseOptions.SelectedIndexChanged
        If Me.IsPostBack Then
            tbx4MCause1.Text = ddCauseOptions.SelectedValue
        End If
    End Sub

    Protected Sub ddPrevOptions_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddPrevOptions.SelectedIndexChanged

        If Me.IsPostBack Then
            tbx4MPrev1.Text = ddPrevOptions.SelectedValue

        End If
    End Sub

    Protected Sub ddlBMContentID_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlBMContentID.SelectedIndexChanged
        '   getBMCPoint_SummaryTab(ddlBMContentID.SelectedValue)
    End Sub
End Class
