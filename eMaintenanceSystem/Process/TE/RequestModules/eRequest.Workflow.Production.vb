
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Protected Sub btnGLConf_Click(sender As Object, e As EventArgs) Handles btnGLConf.Click

        Dim _ID As Integer = 0
        Dim _occDate As DateTime

        'Page.Validate()
        Me.FailureText.Text = ""
        'If Page.IsValid = True Then

        'Had to change this restriction capable of screening checkbox atleast 1 need to update 6/17/2021
        'Additional function that will screen out all blank space in the tbxDUT box 01/08/2021 
        'If String.IsNullOrWhiteSpace(Me.tbxDUT1.Text) And String.IsNullOrWhiteSpace(Me.tbxDUT2.Text) And String.IsNullOrWhiteSpace(Me.tbxDUT3.Text) And
        '   String.IsNullOrWhiteSpace(Me.tbxDUT4.Text) And String.IsNullOrWhiteSpace(Me.tbxDUT5.Text) And String.IsNullOrWhiteSpace(Me.tbxDUT6.Text) And
        '   String.IsNullOrWhiteSpace(Me.tbxDUT7.Text) And String.IsNullOrWhiteSpace(Me.tbxDUT8.Text) Then

        '    Dim message As String = "[DOR] - No DUT CH data"
        '    Dim Script = "<script type='text/javascript'> alert('" + message + "');</script>"
        '    ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)
        '    Exit Sub
        'End If

        If txtReqProc.Text <> "EDS" Then
            If Me.chkboxDUT1.Checked <> False Or Me.chkboxDUT2.Checked <> False Or Me.chkboxDUT3.Checked <> False Or Me.chkboxDUT4.Checked <> False Or
            Me.chkboxDUT5.Checked <> False Or Me.chkboxDUT6.Checked <> False Or Me.chkboxDUT7.Checked <> False Or Me.chkboxDUT8.Checked <> False Or
            Me.chkboxDUT9.Checked <> False Then
            Else
                Dim message As String = "[DOR] - No DUT CH data selected"
                Dim Script = "<script type='text/javascript'> alert('" + message + "');</script>"
                ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)
                Exit Sub
            End If
        End If



        'Had to remove this restriction and cater old version and new version of the data 6/18/2021
        'Additional function that will screen out all blank space in the tbxBoxNo box 01/08/2021 
        'If String.IsNullOrWhiteSpace(Me.tbxBoxNo1.Text) And String.IsNullOrWhiteSpace(Me.tbxBoxNo2.Text) And String.IsNullOrWhiteSpace(Me.tbxBoxNo3.Text) And
        '   String.IsNullOrWhiteSpace(Me.tbxBoxNo4.Text) And String.IsNullOrWhiteSpace(Me.tbxBoxNo5.Text) And String.IsNullOrWhiteSpace(Me.tbxBoxNo6.Text) And
        '   String.IsNullOrWhiteSpace(Me.tbxBoxNo7.Text) And String.IsNullOrWhiteSpace(Me.tbxBoxNo8.Text) Then

        '    Dim message As String = "[DOR] - No Box No Data"
        '    Dim Script = "<script type='text/javascript'> alert('" + message + "');</script>"
        '    ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)
        '    Exit Sub
        'End If

        If String.IsNullOrWhiteSpace(Me.tbxBoardBox.Text) Then
            Dim message As String = "[DOR] - No Box No Data"
            Dim Script = "<script type='text/javascript'> alert('" + message + "');</script>"
            ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)
            Exit Sub
        End If

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEPMRequest", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("PMCategoryID", ddlOPClassification.SelectedValue)
                oCmd.Parameters.AddWithValue("MCNo", ddlMCNo.SelectedItem.Text)
                oCmd.Parameters.AddWithValue("MCStatus", ddlMCStatus.SelectedValue)
                oCmd.Parameters.AddWithValue("MCType", tbxTesterType.Text)
                oCmd.Parameters.AddWithValue("OPBMUnitID", DDLOPBMUnitID.SelectedValue)
                oCmd.Parameters.AddWithValue("LOTNo", tbxLOTNo.Text)
                oCmd.Parameters.AddWithValue("DeviceName", tbxDeviceName.Text)
                oCmd.Parameters.AddWithValue("PkgName", tbxPKGName.Text)
                oCmd.Parameters.AddWithValue("RequestItem", ddlRequestItem.SelectedItem.Text)

                _occDate = DateTime.Now
                oCmd.Parameters.AddWithValue("OccurrenceDate", _occDate)
                oCmd.Parameters.AddWithValue("AQI", rdbAQI.SelectedValue)
                oCmd.Parameters.AddWithValue("Andon", rdbAndon.SelectedValue)
                oCmd.Parameters.AddWithValue("GLAndon", rdbGLAndon.SelectedValue)
                oCmd.Parameters.AddWithValue("GLAndon2", rdbGLAndon2.SelectedValue)
                oCmd.Parameters.AddWithValue("TimeOfRequest", DateTime.Now)
                oCmd.Parameters.AddWithValue("RequestedBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("BMStatusID", "1")
                oCmd.Parameters.AddWithValue("BMCaseID", ddBMCase.SelectedValue)

                oCmd.Parameters.AddWithValue("BMCategoryID", ddlRequestItem.SelectedValue)
                oCmd.Parameters.AddWithValue("BMContentID", ddlRequestItem.SelectedValue)
                oCmd.Parameters.AddWithValue("BMUnitID", ddlRequestItem.SelectedValue)
                oCmd.Parameters.AddWithValue("BMPointID", ddlRequestItem.SelectedValue)
                oCmd.Parameters.AddWithValue("BMWorkContentID", ddlRequestItem.SelectedValue)
                oCmd.Parameters.AddWithValue("BMCauseID", ddlRequestItem.SelectedValue)
                oCmd.Parameters.AddWithValue("PrevMeasureID", ddlRequestItem.SelectedValue)

                'If (isOCAPExist(ddlRequestItem.SelectedValue)) Then
                '    oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())
                'Else
                '    oCmd.Parameters.AddWithValue("OCAPData", "")
                'End If

                oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())

                oCmd.Parameters.AddWithValue("Process", Me.inProc)
                oCmd.Parameters.AddWithValue("Location", Me.inLoc)

                oCmd.Parameters.AddWithValue("TesterNo", Me.tbxTesterNo.Text)
                oCmd.Parameters.AddWithValue("CellLine", Me.tbxCellLine.Text)
                oCmd.Parameters.AddWithValue("TestNoNG", Me.tbxTestNoNG.Text)
                oCmd.Parameters.AddWithValue("LotNG", Me.tbxLotNG.Text)
                oCmd.Parameters.AddWithValue("KeepSample", Me.tbxKeepSample.Text)
                oCmd.Parameters.AddWithValue("OPRemarks", Me.ddlOPRemarks.SelectedValue)
                oCmd.Parameters.AddWithValue("Designation", Me.ddlDesignation.SelectedValue)
                oCmd.Parameters.AddWithValue("Setup", Me.ddlSetup.SelectedValue)
                oCmd.Parameters.AddWithValue("OPOthers", Me.tbxOPOthers.Text)
                oCmd.Parameters.AddWithValue("OPPosition", Me.ddlOPPosition.SelectedValue)
                oCmd.Parameters.AddWithValue("TestFlow", Me.ddlTestFlow.SelectedValue)
                oCmd.Parameters.AddWithValue("DUT", GetDUT())
                oCmd.Parameters.AddWithValue("BinCat", GetBinCat())

                'Temporary remove this function due to changes made in the BoxNo testboards 6/18/2021
                'oCmd.Parameters.AddWithValue("BinCat", Me.tbxBinCat.Text)

                'Temporary remove this function due to changes made in the BoxNo testboards 6/18/2021
                'oCmd.Parameters.AddWithValue("BoxNo", Me.tbxBoxNo1.Text & "," & tbxBoxNo2.Text & "," & tbxBoxNo3.Text & "," & tbxBoxNo4.Text & "," & tbxBoxNo5.Text & "," & tbxBoxNo6.Text & "," & tbxBoxNo7.Text & "," & tbxBoxNo8.Text)
                oCmd.Parameters.AddWithValue("BoxNo", Me.tbxBoardBox.Text)

                oCmd.Parameters.AddWithValue("SubDUT", Me.tbxSubDUT.Text)
                oCmd.Parameters.AddWithValue("Freq", Me.tbxFreq.Text)
                oCmd.Parameters.AddWithValue("ItemTotalQTYData", Me.GetItemTotalQTYData())
                oCmd.Parameters.AddWithValue("ShipmentDate", tbxShipmentDate.Text)

                'Include this code because this part is saving the data from OSProgram and FTProgram 6-18-2020
                oCmd.Parameters.AddWithValue("OSProgram", Me.tbxOSTester.Text)
                oCmd.Parameters.AddWithValue("FTProgram", Me.tbxFTProgram.Text)

                'Had to add this function if ever the process will be EDS CSP or Normal Process 11/04/2021
                If inProc = "EDS" Then

                    oCmd.Parameters.AddWithValue("DORWaferNo", Me.tbxWafer.Text)
                    oCmd.Parameters.AddWithValue("FPCheck", Me.ddlFPCheck.Text)
                    oCmd.Parameters.AddWithValue("ProbeRingBefore", Me.txtProbeRngBefore.Text)
                    oCmd.Parameters.AddWithValue("ProbeRingAfter", Me.txtProbeRngAfter.Text)
                    oCmd.Parameters.AddWithValue("IronPlateBefore", Me.txtIronPlateBefore.Text)
                    oCmd.Parameters.AddWithValue("IronPlateAfter", Me.txtIronPlateAfter.Text)
                    oCmd.Parameters.AddWithValue("EDSTotalDutNG", Me.txtEDSDutNg.Text)
                    oCmd.Parameters.AddWithValue("EDSTotalDutCOUNT", Me.txtEDSDutCount.Text)
                    oCmd.Parameters.AddWithValue("StopAddAxisX", Me.txtStopAddX.Text)
                    oCmd.Parameters.AddWithValue("StopAddAxisY", Me.txtStopAddY.Text)
                    oCmd.Parameters.AddWithValue("StartAddAxisX", Me.txtStartAddX.Text)
                    oCmd.Parameters.AddWithValue("StartAddAxisY", Me.txtStartAddY.Text)

                Else

                    oCmd.Parameters.AddWithValue("DORWaferNo", "N/A")
                    oCmd.Parameters.AddWithValue("FPCheck", "N/A")
                    oCmd.Parameters.AddWithValue("ProbeRingBefore", "N/A")
                    oCmd.Parameters.AddWithValue("ProbeRingAfter", "N/A")
                    oCmd.Parameters.AddWithValue("IronPlateBefore", "N/A")
                    oCmd.Parameters.AddWithValue("IronPlateAfter", "N/A")
                    oCmd.Parameters.AddWithValue("EDSTotalDutNG", "N/A")
                    oCmd.Parameters.AddWithValue("EDSTotalDutCOUNT", "N/A")
                    oCmd.Parameters.AddWithValue("StopAddAxisX", "N/A")
                    oCmd.Parameters.AddWithValue("StopAddAxisY", "N/A")
                    oCmd.Parameters.AddWithValue("StartAddAxisX", "N/A")
                    oCmd.Parameters.AddWithValue("StartAddAxisY", "N/A")

                End If

                oConn.Open()

                Dim reader As SqlDataReader = oCmd.ExecuteReader()
                reader.Read()

                _ID = Convert.ToInt32(reader("ID"))

                oConn.Close()

                Me.PMSaveBMData()

                Select Case _ID
                    Case -1
                        Me.FailureText.Text = "This Machine already have an Ongoing BM Request..."

                        Dim MyScript As String = "alert('This Machine already have an Ongoing BM Request....');"
                        ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "BM REQUEST", MyScript, True)

                        Exit Select
                    Case 0
                        'PES-Migs For Viewer


                        'MsgBox("You have successfully submitted a BM Request.", vbOKOnly, "BM Request")
                        'use as auto logout after creating a request
                        If inRole = "OP" Then
                            Session.Abandon() 'this will abandon all created session

                            'Dim Page As String = "~/Account/Login.aspx"
                            'Dim myStringVariable As String = "You have successfully submitted BM Request!"
                            'ClientScript.RegisterStartupScript(Me.GetType(), "BM Request", "alert('" & myStringVariable & "'); Response.Redirect('Login.aspx' );", True)

                            Dim MyScript As String = "alert('You have successfully submitted BM Request. Please Login Again!');window.top.location='../../Account/Login.aspx';"
                            ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "BM REQUEST", MyScript, True)
                            Exit Select

                        ElseIf inRole = "GL" Then

                            Dim MyScript As String = "alert('You have successfully submitted BM Request.');window.top.location='../../TEDashboard.aspx';"
                            ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "BM REQUEST", MyScript, True)

                            'Response.Redirect("~/TEDashBoard.aspx")
                            Exit Select
                        End If

                End Select
            End Using
        End Using
        'Else
        '    Me.FailureText.Text = "Some Fields are missing."

        'End If

    End Sub

    Protected Sub btnGLConfirmPMDone_Click(sender As Object, e As EventArgs) Handles btnGLConfirmPMDone.Click
        Dim message As String
        Dim Script As String
        Dim MachineQRCode As String = Me.txtGLtoTEIQRValid.Text

        If Me.txtReqProc.Text = "EDS" Then
            'will put new filter on checking the machine tester scan comparison
        Else
            ''ADD restriction on the Details of T.E due to Total Quantity is not confirmed by the GL 12/2/2020
            If tbxE1.Text = "" Then
                message = "[Details of T.E] - Total Quantity GL Confirmed is Empty "
                Script = "<script type='text/javascript'> alert('" + message + "');</script>"
                ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)
                GoTo skip
            End If
        End If

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEGLConfirmPMRepairDone", oConn)
                'Button for GL Confirmation telling that the Request repair is Done NOTE: Add "GLAndon" and "GLAndon2" in the Stored Proc rev 10/15/2020
                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "11")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("GLRepairConfirmation", Now)
                oCmd.Parameters.AddWithValue("GLRepairConfirmationBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("GLAndon", Me.rdbGLAndon.SelectedValue)
                oCmd.Parameters.AddWithValue("GLAndon2", Me.rdbGLAndon2.SelectedValue)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        PMSaveBMData()

        'PES-Migs For Viewer
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBOPConfirm(_bmReference)
        'PES-Migs For Viewer
        Response.Redirect("~/TEDashBoard.aspx")

skip:

    End Sub

    Protected Sub btnGLReturntoPM_Click(sender As Object, e As EventArgs) Handles btnGLReturntoPM.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEUpdateBMStatus", oConn)
                oCmd.CommandType = CommandType.StoredProcedure
                oCmd.Parameters.AddWithValue("BMStatusID", "5")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                'Button for Return to TE level GL Confirming that the BM is Done rev 10/19/2020
                oCmd.Parameters.AddWithValue("CurrentTE", "")
                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

                Response.Redirect("~/TEDashBoard.aspx")

            End Using
        End Using
    End Sub

    Protected Sub cbtnGLApproveOPReq_Click(sender As Object, e As EventArgs) Handles cbtnGLApproveOPReq.Click
        'GL Remarks OCAP Filter had to check and make a back end checking of the OCAP Filter
        Dim var As String
        Dim message As String
        Dim script As String

        var = GetOCAPData()
        Dim strArray As String() = var.Split(",")

        Dim position As String = userData_Position.Text


        If String.IsNullOrWhiteSpace(strArray(0)) Or String.IsNullOrWhiteSpace(strArray(1)) Or String.IsNullOrWhiteSpace(strArray(2)) Or String.IsNullOrWhiteSpace(strArray(3)) Or
           String.IsNullOrWhiteSpace(strArray(4)) Or String.IsNullOrWhiteSpace(strArray(5)) Or String.IsNullOrWhiteSpace(strArray(6)) Then

            'Additional function 7-7-2020 due front end can't filter the GL Remarks had to manually check OCAP Filter
            message = " [OCAP] - OCAP GL Remarks are Empty"
            script = "<script type='text/javascript'> alert('" + message + "');</script>"
            ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", script)
        Else

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spTEGLConfirmOPReq", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure

                    oCmd.Parameters.AddWithValue("BMStatusID", "2")
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                    oCmd.Parameters.AddWithValue("GLConfirmOPReq", "VALID")
                    oCmd.Parameters.AddWithValue("GLConfirmOPReqReason", "")
                    oCmd.Parameters.AddWithValue("GLConfirmOPReqBy", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("GLConfirmOPReqDate", DateTime.Now)
                    oCmd.Parameters.AddWithValue("WDSetupQty", Me.txtWDSetupQty.Text)
                    oCmd.Parameters.AddWithValue("WDWIPQty", Me.txtWDWIPQty.Text)
                    oCmd.Parameters.AddWithValue("WDBoxBoardQty", Me.txtWDBoxBoardQty.Text)
                    oCmd.Parameters.AddWithValue("GLAndon", Me.rdbGLAndon.SelectedValue)
                    oCmd.Parameters.AddWithValue("GLAndon2", Me.rdbGLAndon2.SelectedValue)
                    oCmd.Parameters.AddWithValue("PDSign1", Me.inAccountNo)
                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using

            Me.PMSaveBMData() 'Save All Data to PM DB

            'PES-Migs For Viewer
            'Dim _bmReference As String = ""
            '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
            'WBGLApproval(Me.inAccountNo, DateTime.Now, "GOOD", "", _bmReference)
            'PES-Migs For Viewer

            Response.Redirect("~/TEDashBoard.aspx")

        End If


        'Temporary remove the direct code due to code doesn't filter the front end GL Remarks DATE: 7-7-2020
        'Using oConn As New SqlConnection(Me.connStr)
        '    Using oCmd As New SqlCommand("spTEGLConfirmOPReq", oConn)

        '        oCmd.CommandType = CommandType.StoredProcedure

        '        oCmd.Parameters.AddWithValue("BMStatusID", "2")
        '        oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
        '        oCmd.Parameters.AddWithValue("GLConfirmOPReq", "VALID")
        '        oCmd.Parameters.AddWithValue("GLConfirmOPReqReason", "")
        '        oCmd.Parameters.AddWithValue("GLConfirmOPReqBy", Me.inAccountNo)
        '        oCmd.Parameters.AddWithValue("GLConfirmOPReqDate", DateTime.Now)
        '        oCmd.Parameters.AddWithValue("GLAndon", Me.rdbGLAndon.SelectedValue)
        '        oCmd.Parameters.AddWithValue("GLAndon2", Me.rdbGLAndon2.SelectedValue)
        '        oCmd.Parameters.AddWithValue("PDSign1", Me.inAccountNo)

        '        oConn.Open()

        '        oCmd.ExecuteNonQuery()

        '        oConn.Close()

        '    End Using
        'End Using

        'Me.PMSaveBMData() 'Save All Data to PM DB

        ''PES-Migs For Viewer
        ''Dim _bmReference As String = ""
        ''_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        ''WBGLApproval(Me.inAccountNo, DateTime.Now, "GOOD", "", _bmReference)
        ''PES-Migs For Viewer

        'Response.Redirect("~/TEDashBoard.aspx")

    End Sub

    Protected Sub btnGLInvalidOPReqOK_Click(sender As Object, e As EventArgs) Handles btnGLInvalidOPReqOK.Click


        If String.IsNullOrWhiteSpace(tbxGLInvalidReason.Text) Then
            Dim message As String = "The Field for Reason is Empty"
            Dim Script = "<script type='text/javascript'> alert('" + message + "');</script>"
            ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)
            Exit Sub
        End If

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEGLConfirmOPReq", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "30")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("GLConfirmOPReq", "INVALID REQUEST")
                oCmd.Parameters.AddWithValue("GLConfirmOPReqReason", Me.tbxGLInvalidReason.Text)
                oCmd.Parameters.AddWithValue("GLConfirmOPReqBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("GLConfirmOPReqDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("GLAndon", Me.rdbGLAndon.SelectedValue)
                oCmd.Parameters.AddWithValue("GLAndon2", Me.rdbGLAndon2.SelectedValue)
                oCmd.Parameters.AddWithValue("WDSetupQty", Me.txtWDSetupQty.Text)
                oCmd.Parameters.AddWithValue("WDWIPQty", Me.txtWDWIPQty.Text)
                oCmd.Parameters.AddWithValue("WDBoxBoardQty", Me.txtWDBoxBoardQty.Text)
                'additional codes missing in the last update 6-22-2020
                oCmd.Parameters.AddWithValue("PDSign1", Me.inAccountNo)





                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        'PES-Migs For Viewer
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBInvalid(_bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/TEDashBoard.aspx")
    End Sub

    Protected Sub cbtnPMApproveGLOPReq_Invalid_Click(sender As Object, e As EventArgs) Handles cbtnPMApproveGLOPReq_Invalid.Click

    End Sub

    Protected Sub rblisValidRequest_SelectedIndexChanged(sender As Object, e As EventArgs) Handles rblisValidRequest.SelectedIndexChanged
        If Me.rblisValidRequest.SelectedValue = "Invalid" Then
            Me.tbxPEConfirmPMTurnoverReason.Enabled = True
            Me.mpePEApprovePMTurnover.Show()
        Else
            Me.tbxPEConfirmPMTurnoverReason.Enabled = False
            Me.tbxPEConfirmPMTurnoverReason.Text = ""
            Me.mpePEApprovePMTurnover.Show()
        End If
    End Sub

    Protected Sub cbtnGLResolvedOPReq_Click(sender As Object, e As EventArgs) Handles cbtnGLResolvedOPReq.Click

    End Sub

    Protected Sub btnConfGLResolved_Click(sender As Object, e As EventArgs) Handles btnConfGLResolved.Click

        If String.IsNullOrWhiteSpace(tbxGLComment.Text) Then
            Dim message As String = "GL Comment Field is Empty"
            Dim Script = "<script type='text/javascript'> alert('" + message + "');</script>"
            ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)
            Exit Sub
        End If

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEGLResolvedOPReq", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "15")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("GLResolvedOPReq", "RESOLVED")
                oCmd.Parameters.AddWithValue("GLResolvedOPReqBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("GLResolvedOPReqDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("PDSign1", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("GLComment", Me.tbxGLComment.Text)
                'Note include OCAPData remarks in the GL Ocap Closed rev 10/20/2020
                oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using

        'PES-Migs For Viewer
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBInvalid(_bmReference)
        'PES-Migs For Viewer
        Response.Redirect("~/TEDashBoard.aspx")
    End Sub

    Protected Sub cbtnReturnToPDGL_Click(sender As Object, e As EventArgs) Handles btnProTEtoGL.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEtoGLReturn", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "1")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("TEtoGLReturnBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("TEtoGLReturnDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("TEtoGLRemarks", Me.tbxTEtoGL.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using

        'PES-Migs For Viewer
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBInvalid(_bmReference)
        'PES-Migs For Viewer
        Response.Redirect("~/TEDashBoard.aspx")
    End Sub
End Class
