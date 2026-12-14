
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Protected Sub btnPMEndRepair_Click(sender As Object, e As EventArgs) Handles btnPMEndRepair.Click
        If Not ValidateQualityCheckPictures() Then Exit Sub

        'Add error trapping so that it could save if ever encountered Error 1/28/2021
        Try
            PMSaveBMData() 'Save BM Informations
        Catch ex As Exception

            Dim message As String = "[ERROR IN SAVING] - Please kindy check data for Invalid value. "
            Dim Script As String = "<script type='text/javascript'> alert('" + message + "');</script>"
            ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)
            Exit Sub
        End Try

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEPMEndBMRepair", oConn)
                ' For cBM Repair done for TE Return BM from GL rev 10/19/2020
                oCmd.CommandType = CommandType.StoredProcedure
                oCmd.Parameters.AddWithValue("BMStatusID", "4")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("EndOfRepair", DateTime.Now)
                oCmd.Parameters.AddWithValue("RepairedByEnd", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("TESign", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("CurrentTE", Me.inAccountNo)
                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using


        'PES-Migs For Viewer
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBOPConfirm(_bmReference)
        'PES-Migs For Viewer


        Response.Redirect("~/TEDashBoard.aspx")

    End Sub

    Protected Sub btnConfirmStartPM_Invalid_Click(sender As Object, e As EventArgs) Handles btnConfirmStartPM_Invalid.Click

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEPMConfirmGLOPReq", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "30")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("PMConfirmGLOPReq", "INVALID")
                oCmd.Parameters.AddWithValue("PMConfirmGLOPReason", Me.tbPMInvalidReason.Text)
                oCmd.Parameters.AddWithValue("PMConfirmGLOPReqBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("PMConfirmGLOPReqDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("StartOfRepair", DateTime.Now)
                oCmd.Parameters.AddWithValue("RepairedByStart", "")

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

    Protected Sub cbtnPMApproveGLOPReq_Click(sender As Object, e As EventArgs) Handles cbtnPMApproveGLOPReq.Click
        If Me.tbxIsHandlingBM.Text = "0" Then
            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spTEPMConfirmGLOPReq", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure

                    oCmd.Parameters.AddWithValue("BMStatusID", "3")
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                    oCmd.Parameters.AddWithValue("PMCategoryID", ddlOPClassification.SelectedValue)
                    oCmd.Parameters.AddWithValue("PMConfirmGLOPReq", "VALID")
                    oCmd.Parameters.AddWithValue("PMConfirmGLOPReason", "")
                    oCmd.Parameters.AddWithValue("PMConfirmGLOPReqBy", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("PMConfirmGLOPReqDate", DateTime.Now)
                    oCmd.Parameters.AddWithValue("StartOfRepair", DateTime.Now)
                    oCmd.Parameters.AddWithValue("RepairedByStart", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("CurrentTE", Me.inAccountNo)

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using
        Else
            insertBMStopLogs(Me.lblbmIDONHOLD.Text, inProc, inLoc, inAccountNo, DateTime.Now, "ON-HOLD")

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("UPDATE TEBMMaintenance SET CurrentPM='" & inAccountNo & "', LastBMStop='" & DateTime.Now & "' WHERE bmID=" & Me.lblbmIDONHOLD.Text, oConn)

                    oCmd.CommandType = CommandType.Text

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spTEUpdateBMStatus", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure
                    'remove inAccountNo when request is entering On Hold Status 2/5/2021
                    oCmd.Parameters.AddWithValue("BMStatusID", "21")
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmIDONHOLD.Text)
                    oCmd.Parameters.AddWithValue("CurrentTE", "")
                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using
        End If


        'PES-Migs For Viewer
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBPMApproval(Me.inAccountNo, DateTime.Now, _bmReference)
        'PES-Migs For Viewer


        'add lblBMStatusID to 3 due to Panel for EvidenceMaking is not enabling rev 10/15/2020
        TEAccept = Me.inAccountNo
        lblBMStatusID.Text = "3"
        Me.enabledPanelsTE()
        'Response.Redirect("~/TEDashBoard.aspx")
    End Sub

    Protected Sub btnPMTurnovertoPE_Click(sender As Object, e As EventArgs) Handles btnPMTurnovertoPE.Click
        If tbxWhy1.Text = "" Or tbxWhy2.Text = "" Or tbxTreatment1.Text = "" Or tbxTreatment2.Text = "" Then
            Dim myscript As String = "alert('You must atleast filled up two Why and two Treatment, Please try again...');"
            ScriptManager.RegisterClientScriptBlock(Page, Page.GetType(), "BM REQUEST", myscript, True)
            Exit Sub
        End If
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEPMTurnovertoPE", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "6")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("PMTurnOvertoPEBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("PMTurnOvertoPEDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("Turnover", "PE")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        PMSaveBMData()
        'PES-Migs For Viewer
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBRequestToPE(Me.inAccountNo, DateTime.Now, _bmReference)
        'PES-Migs For Viewer

        Response.Redirect("~/TEDashBoard.aspx")
    End Sub

    Protected Sub btnContinue_Click(sender As Object, e As EventArgs) Handles btnContinue.Click

        If Me.lblBMStatusID.Text = "22" Then
            If Me.tbxCurrentPM.Text = inAccountNo Then
                Using oConn As New SqlConnection(Me.connStr)
                    Using oCmd As New SqlCommand("spTESocketPDBMStatus", oConn)

                        oCmd.CommandType = CommandType.StoredProcedure
                        oCmd.Parameters.AddWithValue("BMStatusID", "3")
                        oCmd.Parameters.AddWithValue("CurrentTE", Me.inAccountNo)
                        oCmd.Parameters.AddWithValue("SKCTPDOnHoldDate", lblSocketPDOnHold_Date.Text)
                        oCmd.Parameters.AddWithValue("SKCTPDReleaseDate", DateTime.Now)

                        Dim totalscktpdtime As Single = DateDiff(DateInterval.Minute, CDate(lblSocketPDOnHold_Date.Text), DateTime.Now)
                        oCmd.Parameters.AddWithValue("TotalSKCTPDtime", totalscktpdtime)

                        oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                        oConn.Open()

                        oCmd.ExecuteNonQuery()

                        oConn.Close()

                    End Using
                End Using

                insertBMStopLogs(Me.lblbmID.Text, inProc, inLoc, inAccountNo, DateTime.Now, "CONTINUE")
                Response.Redirect("~/TEDashBoard.aspx")
            Else

                Dim message As String = "[CURRENT TE] - You are not currently in-charge of this BM"
                Dim Script = "<script type='text/javascript'> alert('" + message + "');</script>"
                ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)
                Exit Sub
            End If

        Else

            Dim TotalStopTime As String = 0
            Dim LastBMStop As DateTime = Convert.ToDateTime(lblLastBMStop.Text)

            If Me.tbxIsHandlingBM.Text = "0" Then

                Using oConn As New SqlConnection(Me.connStr)
                    Using oCmd As New SqlCommand("spTEUpdateBMStatus", oConn)
                        'for checking due to BM is HOld it updates also the TE Incharge rev 10/19/2020
                        oCmd.CommandType = CommandType.StoredProcedure
                        oCmd.Parameters.AddWithValue("BMStatusID", "3")
                        oCmd.Parameters.AddWithValue("CurrentTE", inAccountNo)
                        oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                        oConn.Open()

                        oCmd.ExecuteNonQuery()

                        oConn.Close()

                    End Using
                End Using

                Dim TotalStopTime_ As String = lblTotalStopTime.Text
                If TotalStopTime_ = "" Then TotalStopTime_ = "0"
                TotalStopTime = (DateDiff(DateInterval.Minute, LastBMStop, DateTime.Now) + Convert.ToInt32(TotalStopTime_)).ToString()

                insertBMStopLogs(Me.lblbmID.Text, inProc, inLoc, inAccountNo, DateTime.Now, "CONTINUE")

                Using oConn As New SqlConnection(Me.connStr)
                    Using oCmd As New SqlCommand("UPDATE TEBMMaintenance SET CurrentPM='" & inAccountNo & "', LastBMContinue='" & DateTime.Now & "',TotalStopTime=" & TotalStopTime & " WHERE bmID=" & Me.lblbmID.Text, oConn)

                        oCmd.CommandType = CommandType.Text

                        oConn.Open()

                        oCmd.ExecuteNonQuery()

                        oConn.Close()

                        'Response.Redirect("~/TEDashBoard.aspx")

                    End Using
                End Using
                Response.Redirect("~/Process/TE/eRequest?recID=" & lblbmID.Text)

                'Me.enabledPanelsTE()
            Else

                'remove inAccountNo just to set the pending account to ON-HOLD 2/5/2021
                insertBMStopLogs(Me.lblbmIDONHOLD.Text, inProc, inLoc, inAccountNo, DateTime.Now, "ON-HOLD")
                Using oConn As New SqlConnection(Me.connStr)
                    Using oCmd As New SqlCommand("UPDATE TEBMMaintenance SET CurrentPM='" & inAccountNo & "', LastBMStop='" & DateTime.Now & "' WHERE bmID=" & Me.lblbmIDONHOLD.Text, oConn)

                        oCmd.CommandType = CommandType.Text

                        oConn.Open()

                        oCmd.ExecuteNonQuery()

                        oConn.Close()

                    End Using
                End Using

                Using oConn As New SqlConnection(Me.connStr)
                    Using oCmd As New SqlCommand("spTEUpdateBMStatus", oConn)

                        oCmd.CommandType = CommandType.StoredProcedure

                        oCmd.Parameters.AddWithValue("BMStatusID", "21")
                        oCmd.Parameters.AddWithValue("bmID", Me.lblbmIDONHOLD.Text)
                        oCmd.Parameters.AddWithValue("CurrentTE", "")
                        oConn.Open()

                        oCmd.ExecuteNonQuery()

                        oConn.Close()

                    End Using
                End Using

                Response.Redirect("~/TEDashBoard.aspx")
            End If

        End If

    End Sub

    Protected Sub btnOnHold_Click(sender As Object, e As EventArgs) Handles btnOnHold.Click
        'Had to put checking of Time in work details 11/02/2021
        If WorkDetailsCheck() Then

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spTEUpdateBMStatus", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure
                    oCmd.Parameters.AddWithValue("BMStatusID", "21")
                    oCmd.Parameters.AddWithValue("CurrentTE", "")
                    'for checking due to BM is HOld it updates also the TE Incharge rev 10/19/2020
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using

            insertBMStopLogs(Me.lblbmID.Text, inProc, inLoc, inAccountNo, DateTime.Now, "ON-HOLD")

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("UPDATE TEBMMaintenance SET CurrentPM='" & inAccountNo & "', LastBMStop='" & DateTime.Now & "' WHERE bmID=" & Me.lblbmID.Text, oConn)

                    oCmd.CommandType = CommandType.Text

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                    Response.Redirect("~/TEDashBoard.aspx")

                End Using
            End Using
        Else

            Dim Script = "<script type='text/javascript'> alert('" + AlertMsg + "');</script>"
            ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)

        End If

    End Sub

    Private Sub insertBMStopLogs(bmID_ As String, Process_ As String, Location_ As String, BMStopTimeLogsBy_ As String, BMStopTimeLogsDate_ As DateTime, BMStopTimeLogsStatus_ As String)
        Dim sqlInsert As String = "INSERT INTO BMStopTimeLogs(bmID, Process, Location,BMStopTimeLogsBy,BMStopTimeLogsDate, BMStopTimeLogsStatus) VALUES(" & bmID_ & ",'" & Process_ & "','" & Location_ & "','" & BMStopTimeLogsBy_ & "','" & BMStopTimeLogsDate_ & "','" & BMStopTimeLogsStatus_ & "') "
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand(sqlInsert, oConn)

                oCmd.CommandType = CommandType.Text

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using
    End Sub

    Private Sub btnEndRepair_Click(sender As Object, e As EventArgs) Handles btnEndRepair.Click

    End Sub

    Protected Sub btnTEretSktPDGL_Click(sender As Object, e As EventArgs) Handles btnTEretSktPDGL.Click

        If WorkDetailsCheck() Then

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spTESocketPDBMStatus", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure
                    oCmd.Parameters.AddWithValue("BMStatusID", "22")
                    oCmd.Parameters.AddWithValue("CurrentTE", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("SKCTPDOnHoldDate", DateTime.Now)
                    oCmd.Parameters.AddWithValue("SKCTPDReleaseDate", lblSocketPDOnHold_Release.Text)
                    oCmd.Parameters.AddWithValue("TotalSKCTPDtime", 0)
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using

            insertBMStopLogs(Me.lblbmID.Text, inProc, inLoc, inAccountNo, DateTime.Now, "FOR SOCKET REPLACEMENT PD ON-HOLD")
            Response.Redirect("~/TEDashBoard.aspx")
        Else

            Dim Script = "<script type='text/javascript'> alert('" + AlertMsg + "');</script>"
            ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)

        End If

    End Sub


    'Protected Sub clockin1_Click(sender As Object, e As EventArgs) Handles clockin1.Click
    '    tbxDate1End.Text = DateTime.Now.ToString("yyyy-M-d H:m:s")
    '    Me.tbx1DateEnd.Text = "1"
    '    Me.clockin1.Enabled = False

    '    WorkDetailsButtonEnable()

    'End Sub

    'Protected Sub clockin2_Click(sender As Object, e As EventArgs) Handles clockin2.Click
    '    tbxDate2End.Text = DateTime.Now.ToString("yyyy-M-d H:m:s")
    '    Me.tbx2DateEnd.Text = "1"
    '    Me.clockin2.Enabled = False

    '    WorkDetailsButtonEnable()

    'End Sub

    'Protected Sub clockin3_Click(sender As Object, e As EventArgs) Handles clockin3.Click
    '    tbxDate3End.Text = DateTime.Now.ToString("yyyy-M-d H:m:s")
    '    Me.tbx3DateEnd.Text = "1"
    '    Me.clockin3.Enabled = False

    '    WorkDetailsButtonEnable()

    'End Sub

    'Protected Sub clockin4_Click(sender As Object, e As EventArgs) Handles clockin4.Click
    '    tbxDate4End.Text = DateTime.Now.ToString("yyyy-M-d H:m:s")
    '    Me.tbx4DateEnd.Text = "1"
    '    Me.clockin4.Enabled = False

    '    WorkDetailsButtonEnable()
    'End Sub

    'Protected Sub clockin5_Click(sender As Object, e As EventArgs) Handles clockin5.Click
    '    tbxDate5End.Text = DateTime.Now.ToString("yyyy-M-d H:m:s")
    '    Me.tbx5DateEnd.Text = "1"
    '    Me.clockin5.Enabled = False

    '    WorkDetailsButtonEnable()
    'End Sub

    'Protected Sub clockin6_Click(sender As Object, e As EventArgs) Handles clockin6.Click
    '    tbxDate6End.Text = DateTime.Now.ToString("yyyy-M-d H:m:s")
    '    Me.tbx6DateEnd.Text = "1"
    '    Me.clockin6.Enabled = False

    '    WorkDetailsButtonEnable()
    'End Sub

    'Protected Sub clockin7_Click(sender As Object, e As EventArgs) Handles clockin7.Click
    '    tbxDate7End.Text = DateTime.Now.ToString("yyyy-M-d H:m:s")
    '    Me.tbx7DateEnd.Text = "1"
    '    Me.clockin7.Enabled = False

    '    WorkDetailsButtonEnable()
    'End Sub

    'Protected Sub clockin8_Click(sender As Object, e As EventArgs) Handles clockin8.Click
    '    tbxDate8End.Text = DateTime.Now.ToString("yyyy-M-d H:m:s")
    '    Me.tbx8DateEnd.Text = "1"
    '    Me.clockin8.Enabled = False

    '    WorkDetailsButtonEnable()
    'End Sub

    'Protected Sub clockin9_Click(sender As Object, e As EventArgs) Handles clockin9.Click
    '    tbxDate9End.Text = DateTime.Now.ToString("yyyy-M-d H:m:s")
    '    Me.tbx9DateEnd.Text = "1"
    '    Me.clockin9.Enabled = False

    '    WorkDetailsButtonEnable()
    'End Sub

    'Protected Sub clockin10_Click(sender As Object, e As EventArgs) Handles clockin10.Click
    '    tbxDate10End.Text = DateTime.Now.ToString("yyyy-M-d H:m:s")
    '    Me.tbx10DateEnd.Text = "1"
    '    Me.clockin10.Enabled = False

    '    WorkDetailsButtonEnable()
    'End Sub
    Private Sub SetSocketPDvalue()
        Using oConn As New SqlConnection(Me.connStr)
            Using cmd As New SqlCommand("UPDATE [eMaintenanceSystemDB].[dbo].[TEBMMaintenance] SET TotalSKCTPDtime=@TotalSKCTPDtime WHERE bmID='" & lblbmID.Text & "'", oConn)
                cmd.Parameters.Add("@TotalSKCTPDtime", SqlDbType.VarChar).Value = "0"
                oConn.Open()
                cmd.ExecuteNonQuery()
                oConn.Close()
            End Using
        End Using
    End Sub

    Private Sub UpdateRFVStatus()

        Me.tbx1DateStart.Text = rfvenable(Me.tbxWDate1, Me.tbxWD1.Text)
        Me.tbx2DateStart.Text = rfvenable(Me.tbxWDate2, Me.tbxWD2.Text)
        Me.tbx3DateStart.Text = rfvenable(Me.tbxWDate3, Me.tbxWD3.Text)
        Me.tbx4DateStart.Text = rfvenable(Me.tbxWDate4, Me.tbxWD4.Text)
        Me.tbx5DateStart.Text = rfvenable(Me.tbxWDate5, Me.tbxWD5.Text)
        Me.tbx6DateStart.Text = rfvenable(Me.tbxWDate6, Me.tbxWD6.Text)
        Me.tbx7DateStart.Text = rfvenable(Me.tbxWDate7, Me.tbxWD7.Text)
        Me.tbx8DateStart.Text = rfvenable(Me.tbxWDate8, Me.tbxWD8.Text)
        Me.tbx9DateStart.Text = rfvenable(Me.tbxWDate9, Me.tbxWD9.Text)
        Me.tbx10DateStart.Text = rfvenable(Me.tbxWDate10, Me.tbxWD10.Text)

        Me.tbx1TimeStart.Text = rfvenable(Me.tbxTime1, Me.tbxWD1.Text)
        Me.tbx2TimeStart.Text = rfvenable(Me.tbxTime2, Me.tbxWD2.Text)
        Me.tbx3TimeStart.Text = rfvenable(Me.tbxTime3, Me.tbxWD3.Text)
        Me.tbx4TimeStart.Text = rfvenable(Me.tbxTime4, Me.tbxWD4.Text)
        Me.tbx5TimeStart.Text = rfvenable(Me.tbxTime5, Me.tbxWD5.Text)
        Me.tbx6TimeStart.Text = rfvenable(Me.tbxTime6, Me.tbxWD6.Text)
        Me.tbx7TimeStart.Text = rfvenable(Me.tbxTime7, Me.tbxWD7.Text)
        Me.tbx8TimeStart.Text = rfvenable(Me.tbxTime8, Me.tbxWD8.Text)
        Me.tbx9TimeStart.Text = rfvenable(Me.tbxTime9, Me.tbxWD9.Text)
        Me.tbx10TimeStart.Text = rfvenable(Me.tbxTime10, Me.tbxWD10.Text)

        Me.tbx1DateEnd.Text = rfvenable(Me.tbxDate1End, Me.tbxWD1.Text)
        Me.tbx2DateEnd.Text = rfvenable(Me.tbxDate2End, Me.tbxWD2.Text)
        Me.tbx3DateEnd.Text = rfvenable(Me.tbxDate3End, Me.tbxWD3.Text)
        Me.tbx4DateEnd.Text = rfvenable(Me.tbxDate4End, Me.tbxWD4.Text)
        Me.tbx5DateEnd.Text = rfvenable(Me.tbxDate5End, Me.tbxWD5.Text)
        Me.tbx6DateEnd.Text = rfvenable(Me.tbxDate6End, Me.tbxWD6.Text)
        Me.tbx7DateEnd.Text = rfvenable(Me.tbxDate7End, Me.tbxWD7.Text)
        Me.tbx8DateEnd.Text = rfvenable(Me.tbxDate8End, Me.tbxWD8.Text)
        Me.tbx9DateEnd.Text = rfvenable(Me.tbxDate9End, Me.tbxWD9.Text)
        Me.tbx10DateEnd.Text = rfvenable(Me.tbxDate10End, Me.tbxWD10.Text)

        Me.tbx1TimeEnd.Text = rfvenable(Me.tbxTime1End, Me.tbxWD1.Text)
        Me.tbx2TimeEnd.Text = rfvenable(Me.tbxTime2End, Me.tbxWD2.Text)
        Me.tbx3TimeEnd.Text = rfvenable(Me.tbxTime3End, Me.tbxWD3.Text)
        Me.tbx4TimeEnd.Text = rfvenable(Me.tbxTime4End, Me.tbxWD4.Text)
        Me.tbx5TimeEnd.Text = rfvenable(Me.tbxTime5End, Me.tbxWD5.Text)
        Me.tbx6TimeEnd.Text = rfvenable(Me.tbxTime6End, Me.tbxWD6.Text)
        Me.tbx7TimeEnd.Text = rfvenable(Me.tbxTime7End, Me.tbxWD7.Text)
        Me.tbx8TimeEnd.Text = rfvenable(Me.tbxTime8End, Me.tbxWD8.Text)
        Me.tbx9TimeEnd.Text = rfvenable(Me.tbxTime9End, Me.tbxWD9.Text)
        Me.tbx10TimeEnd.Text = rfvenable(Me.tbxTime10End, Me.tbxWD10.Text)

        'Me.tbx1DateStart.Text = IIf(tbxWDate1.Text <> "", "1", "")
        'Me.tbx2DateStart.Text = IIf(tbxWDate2.Text <> "", "1", "")
        'Me.tbx3DateStart.Text = IIf(tbxWDate3.Text <> "", "1", "")
        'Me.tbx4DateStart.Text = IIf(tbxWDate4.Text <> "", "1", "")
        'Me.tbx5DateStart.Text = IIf(tbxWDate5.Text <> "", "1", "")
        'Me.tbx6DateStart.Text = IIf(tbxWDate1.Text <> "", "1", "")
        'Me.tbx7DateStart.Text = IIf(tbxWDate2.Text <> "", "1", "")
        'Me.tbx8DateStart.Text = IIf(tbxWDate3.Text <> "", "1", "")
        'Me.tbx9DateStart.Text = IIf(tbxWDate4.Text <> "", "1", "")
        'Me.tbx10DateStart.Text = IIf(tbxWDate5.Text <> "", "1", "")

        'Me.tbx1TimeStart.Text = IIf(tbxTime1.Text <> "", "1", "")
        'Me.tbx2TimeStart.Text = IIf(tbxTime2.Text <> "", "1", "")
        'Me.tbx3TimeStart.Text = IIf(tbxTime3.Text <> "", "1", "")
        'Me.tbx4TimeStart.Text = IIf(tbxTime4.Text <> "", "1", "")
        'Me.tbx5TimeStart.Text = IIf(tbxTime5.Text <> "", "1", "")
        'Me.tbx6TimeStart.Text = IIf(tbxTime6.Text <> "", "1", "")
        'Me.tbx7TimeStart.Text = IIf(tbxTime7.Text <> "", "1", "")
        'Me.tbx8TimeStart.Text = IIf(tbxTime8.Text <> "", "1", "")
        'Me.tbx9TimeStart.Text = IIf(tbxTime9.Text <> "", "1", "")
        'Me.tbx10TimeStart.Text = IIf(tbxTime10.Text <> "", "1", "")

        'Me.tbx1DateEnd.Text = IIf(tbxDate1End.Text <> "", "1", "")
        'Me.tbx2DateEnd.Text = IIf(tbxDate1End.Text <> "", "1", "")
        'Me.tbx3DateEnd.Text = IIf(tbxDate1End.Text <> "", "1", "")
        'Me.tbx4DateEnd.Text = IIf(tbxDate1End.Text <> "", "1", "")
        'Me.tbx5DateEnd.Text = IIf(tbxDate1End.Text <> "", "1", "")
        'Me.tbx6DateEnd.Text = IIf(tbxDate1End.Text <> "", "1", "")
        'Me.tbx7DateEnd.Text = IIf(tbxDate1End.Text <> "", "1", "")
        'Me.tbx8DateEnd.Text = IIf(tbxDate1End.Text <> "", "1", "")
        'Me.tbx9DateEnd.Text = IIf(tbxDate1End.Text <> "", "1", "")
        'Me.tbx10DateEnd.Text = IIf(tbxDate1End.Text <> "", "1", "")

        'Me.tbx1TimeEnd.Text = IIf(tbxTime1End.Text <> "", "1", "")
        'Me.tbx2TimeEnd.Text = IIf(tbxTime1End.Text <> "", "1", "")
        'Me.tbx3TimeEnd.Text = IIf(tbxTime1End.Text <> "", "1", "")
        'Me.tbx4TimeEnd.Text = IIf(tbxTime1End.Text <> "", "1", "")
        'Me.tbx5TimeEnd.Text = IIf(tbxTime1End.Text <> "", "1", "")
        'Me.tbx6TimeEnd.Text = IIf(tbxTime1End.Text <> "", "1", "")
        'Me.tbx7TimeEnd.Text = IIf(tbxTime1End.Text <> "", "1", "")
        'Me.tbx8TimeEnd.Text = IIf(tbxTime1End.Text <> "", "1", "")
        'Me.tbx9TimeEnd.Text = IIf(tbxTime1End.Text <> "", "1", "")
        'Me.tbx10TimeEnd.Text = IIf(tbxTime1End.Text <> "", "1", "")

    End Sub
End Class
