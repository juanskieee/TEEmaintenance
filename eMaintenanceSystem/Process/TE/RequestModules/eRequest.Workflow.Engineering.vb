
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Protected Sub btnPMIConfirmedDone_Click(sender As Object, e As EventArgs) Handles btnPMIConfirmedDone.Click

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
            Using oCmd As New SqlCommand("spTEAccreditorConfirmFinalBMRepair", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "14")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("EndBM", DateTime.Now)
                oCmd.Parameters.AddWithValue("EndBMBy", Me.inAccountNo)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using

            'Temporary remove this item due to error trapping needed while saving. 1/28/2021

            Response.Redirect("~/TEDashBoard.aspx")

        End Using
    End Sub

    Protected Sub btnPEConfirmPMTurnover_Click(sender As Object, e As EventArgs) Handles btnPEConfirmPMTurnover.Click
        Dim cReason As String
        Dim cStatus As String

        If Me.rblisValidRequest.SelectedValue = "Invalid" Then
            cReason = Me.tbxPEConfirmPMTurnoverReason.Text
            cStatus = "30"
        Else
            cReason = ""
            cStatus = "7"
        End If

        If lblBMStatusID.Text <> "7" Or (lblBMStatusID.Text = "7" And Me.rblisValidRequest.SelectedValue = "Invalid") Then
            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spTEPEConfirmPMTurnoverReq", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure

                    oCmd.Parameters.AddWithValue("BMStatusID", cStatus)
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                    oCmd.Parameters.AddWithValue("PEConfirmPMTurnoverReq", Me.rblisValidRequest.SelectedValue)
                    oCmd.Parameters.AddWithValue("PEConfirmPMTurnoverReason", cReason)
                    oCmd.Parameters.AddWithValue("PEConfirmPMTurnoverBy", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("PEConfirmPMTurnoverDate", DateTime.Now)

                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using
            PMSaveBMData()
            'PES-Migs For Viewer
            Dim _bmReference As String = ""
            _bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text

            'PES-Migs For Viewer

            Response.Redirect("~/TEDashBoard.aspx")
        End If

    End Sub

    Protected Sub btnPETurnoverToPM_Click(sender As Object, e As EventArgs) Handles btnPETurnoverToPM.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEPETurnovertoPM", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "10")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("PETurnOverPMBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("PETurnOverPMDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("Turnover", "PM")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using
        PMSaveBMData()
        'PES-Migs For Viewer
        'PES-Migs For Viewer

        Response.Redirect("~/TEDashBoard.aspx")
    End Sub

    Protected Sub btnPEEndRepair_Click(sender As Object, e As EventArgs) Handles btnPEEndRepair.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEPEEndBMRepair", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "19") 'oCmd.Parameters.AddWithValue("BMStatusID", "8")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("EndOfRepair", DateTime.Now)
                oCmd.Parameters.AddWithValue("RepairedByEnd", Me.inAccountNo)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        Me.PMSaveBMData()

        'PES-Migs For Viewer
        'PES-Migs For Viewer

        Response.Redirect("~/TEDashBoard.aspx")

    End Sub

    Protected Sub btnPMConfirmPEDone_Click(sender As Object, e As EventArgs) Handles btnPMConfirmPEDone.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEUpdateBMStatus", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "4")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

                Response.Redirect("~/TEDashBoard.aspx")

            End Using
        End Using
    End Sub

    Protected Sub btnPMReturnToPE_Click(sender As Object, e As EventArgs) Handles btnPMReturnToPE.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEUpdateBMStatus", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "9")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

                Response.Redirect("~/TEDashBoard.aspx")

            End Using
        End Using
    End Sub

    Protected Sub btnAccRetPM_Click(sender As Object, e As EventArgs) Handles btnAccRetPM.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEAccreditorReturntoPM", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "12")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("AccreditorRetunToPMDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("AccreditorReturnToPMBy", Me.inAccountNo)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using

            PMSaveBMData() 'Save BM Data

            Response.Redirect("~/TEDashBoard.aspx")
        End Using
    End Sub
    Protected Sub btnSMICheck_Click(sender As Object, e As EventArgs) Handles btnSMICheck.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spSMICheck", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "32")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                oCmd.Parameters.AddWithValue("@AccreditorRemarks_Max", Me.tbxAccreditorRemarks.Text)
                oCmd.Parameters.AddWithValue("@AccreCommentBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("@AccreCommentDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("@AcredINSPN", Me.ddlAcredINSPN.SelectedValue)
                oConn.Open()
                oCmd.ExecuteNonQuery()
                oConn.Close()
            End Using
            Response.Redirect("~/TEDashBoard.aspx")
        End Using
    End Sub
    Protected Sub btnSMIConfirm_Click(sender As Object, e As EventArgs) Handles btnSMIConfirm.Click
        If inRole <> "TES" OrElse lblBMStatusID.Text <> "32" Then Return

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spSMIConfirm", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "14")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("@SectionRemarks", Me.tbxSectRemarks.Text)
                oCmd.Parameters.AddWithValue("@SectCommentBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("@SectCommentDate", DateTime.Now)

                oConn.Open()
                oCmd.ExecuteNonQuery()
                oConn.Close()
            End Using
            Response.Redirect("~/TEDashBoard.aspx")
        End Using
    End Sub
    Protected Sub btnDMIConfirm_Click(sender As Object, e As EventArgs) Handles btnDMIConfirm.Click
        If inRole <> "TED" OrElse lblBMStatusID.Text <> "14" Then Return

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spDMIConfirm", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("@DeptManRemarks", Me.tbxDeptManager.Text)
                oCmd.Parameters.AddWithValue("@DeptCommentBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("@DeptCommentDate", DateTime.Now)

                oConn.Open()
                oCmd.ExecuteNonQuery()
                oConn.Close()
            End Using
            Response.Redirect("~/TEDashBoard.aspx")
        End Using
    End Sub
    Protected Sub btnSMIReturnToTE_Click(sender As Object, e As EventArgs) Handles btnSMIReturnToTE.Click
        If inRole <> "TES" OrElse lblBMStatusID.Text <> "32" Then Return

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spSMIConfirm", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "11")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("@SectionRemarks", Me.tbxSectRemarks.Text)
                oCmd.Parameters.AddWithValue("@SectCommentBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("@SectCommentDate", DateTime.Now)

                oConn.Open()
                oCmd.ExecuteNonQuery()
                oConn.Close()
            End Using
            Response.Redirect("~/TEDashBoard.aspx")
        End Using
    End Sub
    Protected Sub btnPMRetAcc_Click(sender As Object, e As EventArgs) Handles btnPMRetAcc.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEPMReturntoAccreditor_Ver2", oConn)
                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "13")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("PMReturnToAccreditorDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("PMReturnToAccreditorBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("GLAndon", Me.rdbGLAndon.SelectedValue)
                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using

            PMSaveBMData() 'Save BM Data

            Response.Redirect("~/TEDashBoard.aspx")

        End Using
    End Sub

    Protected Sub btnPETurnovertoCellcon_Click(sender As Object, e As EventArgs)
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEPETurnovertoPESCelcon", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "7")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("TurnoverPM", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("TimeTurnover", DateTime.Now)
                oCmd.Parameters.AddWithValue("Turnover", "CC")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        PMSaveBMData()

        'PES-Migs For Viewer
        'PES-Migs For Viewer

        Response.Redirect("~/TEDashBoard.aspx")
    End Sub

    Protected Sub btnPETurnovertoNinshiki_Click(sender As Object, e As EventArgs)
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEPETurnovertoPESCelcon", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "7")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("TurnoverPM", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("TimeTurnover", DateTime.Now)
                oCmd.Parameters.AddWithValue("Turnover", "VIS")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        PMSaveBMData()

        'PES-Migs For Viewer
        ''PES-Migs For Viewer

        Response.Redirect("~/TEDashBoard.aspx")
    End Sub

    Protected Sub btnPESTurnovertoEE_Click(sender As Object, e As EventArgs)
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEPETurnovertoPESCelcon", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "7")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("TurnoverPM", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("TimeTurnover", DateTime.Now)
                oCmd.Parameters.AddWithValue("Turnover", "EE")

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

            End Using
        End Using

        PMSaveBMData()

        'PES-Migs For Viewer
        'PES-Migs For Viewer

        Response.Redirect("~/TEDashBoard.aspx")

    End Sub

    Protected Sub btnConfirmPERepairDone_Click(sender As Object, e As EventArgs) Handles btnConfirmPERepairDone.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTEUpdateBMStatus", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "8")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()

                Response.Redirect("~/TEDashBoard.aspx")

            End Using
        End Using
    End Sub

    Protected Sub btnChangeCurrentPE_Click(sender As Object, e As EventArgs)
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("UPDATE TEBMMaintenance SET CurrentPM='" & inAccountNo & "' WHERE bmID=" & Me.lblbmID.Text, oConn)

                oCmd.CommandType = CommandType.Text

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using
    End Sub

    Protected Sub btnSaveComment_Click(sender As Object, e As EventArgs) Handles btnSaveComment.Click
        If inRole <> "TES" OrElse lblBMStatusID.Text <> "14" Then Return

        Dim bmID As Integer
        If Not Integer.TryParse(lblbmID.Text, bmID) OrElse bmID <= 0 Then Return

        ' Do not rerun AOPEN confirmation or overwrite the other manager's audit fields.
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("UPDATE dbo.TEBMMaintenance SET SectionRemarks = @SectionRemarks, SectCommentBy = @SectCommentBy, SectCommentDate = @SectCommentDate WHERE bmID = @bmID AND BMStatusID = 14", oConn)
                oCmd.Parameters.Add("@bmID", SqlDbType.Int).Value = bmID
                oCmd.Parameters.AddWithValue("@SectionRemarks", tbxSectRemarks.Text)
                oCmd.Parameters.AddWithValue("@SectCommentBy", inAccountNo)
                oCmd.Parameters.AddWithValue("@SectCommentDate", DateTime.Now)

                oConn.Open()
                oCmd.ExecuteNonQuery()
            End Using
        End Using

        Response.Redirect("~/TEDashBoard.aspx")
    End Sub
End Class
