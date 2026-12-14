
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE


    Private Sub EDSnCSP_FrmAdjustment()
        'ADD additional method for the EDS/CSP Form Setup 11/03/2021
        Select Case (UCase(inRole))
            Case "OP"
                If inProc = "EDS" Then
                    Me.forEDSCSPSetup()
                Else
                    Me.forNormalProcess()
                End If
                Exit Select
            Case "GL"
                If inProc = "EDS" Then
                    Me.forEDSCSPSetup()
                Else
                    Me.forNormalProcess()
                End If
                Exit Select
            Case "TE"
                If Me.txtReqProc.Text = "EDS" Then
                    Me.forEDSCSPSetup()
                Else
                    Me.forNormalProcess()
                End If
                Exit Select
            Case "TEI", "TES", "TED"
                If Me.txtReqProc.Text = "EDS" Then
                    Me.forEDSCSPSetup()
                Else
                    Me.forNormalProcess()
                End If
                Exit Select
        End Select

    End Sub

    Private Sub forNormalProcess()

        '[DETAILS OF REQUEST] rev 11/04/2021
        Me.lblFTProgram.Text = "FT PROGRAM:"
        Me.lblTestNoNg.Text = "TEST NO. NG/ OTHERS:"
        Me.lblSubDutNo.Text = "SUB-DUT NO. NG:"

        Me.lblFpCheck.Visible = False
        Me.ddlFPCheck.Visible = False
        Me.lblProbeRing.Visible = False
        Me.lblProbeRngBefore.Visible = False
        Me.lblProbeRngAfter.Visible = False
        Me.txtProbeRngBefore.Visible = False
        Me.txtProbeRngAfter.Visible = False
        Me.lblIronPlate.Visible = False
        Me.lblIronPlateBefore.Visible = False
        Me.lblIronPlateAfter.Visible = False
        Me.txtIronPlateBefore.Visible = False
        Me.txtIronPlateAfter.Visible = False
        Me.lblEDSTotal.Visible = False
        Me.lblDutNg.Visible = False
        Me.lblDutCount.Visible = False
        Me.txtEDSDutNg.Visible = False
        Me.txtEDSDutCount.Visible = False
        Me.lblStopAdd.Visible = False
        Me.lblStopAddX.Visible = False
        Me.lblStopAddY.Visible = False
        Me.txtStopAddX.Visible = False
        Me.txtStopAddY.Visible = False
        Me.lblStartAdd.Visible = False
        Me.lblStartAddX.Visible = False
        Me.lblStartAddY.Visible = False
        Me.txtStartAddX.Visible = False
        Me.txtStartAddY.Visible = False
        Me.lblTotalQuantity.Visible = True
        Me.tblTotalQty.Visible = True
        Me.lblKSampleData.Visible = True
        Me.tbxKeepSample.Visible = True

        If inProc = "EDS" Or inProc = "MEMS" Or inProc = "FL" Or inProc = "FT" Or inProc = "TE" Then
            'Control the datagrid view inside components disabled the visibility the OCAP Remarks when in the first request.
            Dim i As Integer
            For Each gvr As GridViewRow In GridView4.Rows

                CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Visible = True
                'nath 2022
                CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Visible = True
                CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Visible = False
                i += 1
            Next
        Else
            'Control the datagrid view inside components disabled the visibility the OCAP Remarks when in the first request.
            Dim i As Integer
            For Each gvr As GridViewRow In GridView4.Rows

                CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Visible = True
                'nath 2022
                CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Visible = False
                CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Visible = True
                i += 1
            Next
        End If

        'Added: 02-07-2023
        Me.Image2.Visible = False
        Me.tbxWaferMapA.Visible = False
        Me.tbxWaferMapNOD.Visible = False
        Me.lblAnswer.Visible = False
        Me.lblNumberOfDut.Visible = False

        Me.Tabletest1.Style("display") = "none"
        Me.Tabletest2.Style("display") = "none"
        Me.Tabletest3.Style("display") = "none"
        Me.Tabletest4.Style("display") = "none"

        Me.Tabletest5.Style("display") = "none"
        Me.Tabletest6.Style("display") = "none"

        '[DETAILS OF TE] rev 11/04/2021
        Me.lblKeepSample.Text = "GOLDEN SAMPLE"
        Me.lblFinalData.Text = "FINAL DATA: GOLDEN SAMPLE"
        Me.lblLotGood.Text = "LOT (UNTESTED or NG) SAMPLE"
        Me.lblDropIC.Visible = True
        Me.tbxDropICCheck.Visible = True
        Me.lblDropICpcs.Visible = True
        Me.lblDropICifyes.Visible = True
        Me.tbxDropICTreatedBy.Visible = True
        Me.tblDataHandlerCount.Visible = True
        Me.tblTESample.Visible = True

        '[Quality] rev 11/08/2021
        Me.lblFTADisk.Text = "Confirm A-Disk Used (ICT1800)? / System Version Check and with evidence?"
        Me.Quality1EDSCSP.Style("display") = "content"
        Me.Quality2EDSCSP.Style("display") = "content"
        Me.Quality3EDSCSP.Style("display") = "content"
        Me.tbxEDSCS1Pprod.SelectedValue = "N/A"
        Me.tbxEDSCSP1quality.SelectedValue = "N/A"
        Me.OverdriveCheck_Other.Style("display") = "none"
        Me.OverdriveCheck.Style("display") = "none"
        Me.tbxTestSN.Enabled = False


    End Sub


    Private Sub forEDSCSPSetup()

        '[DETAILS OF REQUEST] rev 11/04/2021
        Me.lblFTProgram.Text = "EDS PROGRAM:"
        Me.lblTestNoNg.Text = "TEST NO. NG/SEQ. NO. NG/ OTHERS:"
        Me.lblSubDutNo.Text = "KIBAN NO. NG/PROBE CARD NO.:"

        Me.lblFpCheck.Visible = True
        Me.ddlFPCheck.Visible = True
        Me.lblProbeRing.Visible = True
        Me.lblProbeRngBefore.Visible = True
        Me.lblProbeRngAfter.Visible = True
        Me.txtProbeRngBefore.Visible = True
        Me.txtProbeRngAfter.Visible = True
        Me.lblIronPlate.Visible = True
        Me.lblIronPlateBefore.Visible = True
        Me.lblIronPlateAfter.Visible = True
        Me.txtIronPlateBefore.Visible = True
        Me.txtIronPlateAfter.Visible = True
        'Me.lblEDSTotal.Visible = True
        'Me.lblDutNg.Visible = True
        'Me.lblDutCount.Visible = True
        'Me.txtEDSDutNg.Visible = True
        'Me.txtEDSDutCount.Visible = True
        Me.lblStopAdd.Visible = True
        Me.lblStopAddX.Visible = True
        Me.lblStopAddY.Visible = True
        Me.txtStopAddX.Visible = True
        Me.txtStopAddY.Visible = True
        Me.lblStartAdd.Visible = True
        Me.lblStartAddX.Visible = True
        Me.lblStartAddY.Visible = True
        Me.txtStartAddX.Visible = True
        Me.txtStartAddY.Visible = True
        Me.lblTotalQuantity.Visible = False
        Me.tblTotalQty.Visible = False
        Me.lblKSampleData.Visible = False
        Me.tbxKeepSample.Text = "N/A"
        Me.tbxKeepSample.Visible = False


        'Label17.Visible = False
        'Label18.Visible = False
        'Label19.Visible = False
        'Label20.Visible = False
        'Label21.Visible = False
        'Label22.Visible = False
        'Label23.Visible = False
        'Label24.Visible = False
        'Label40.Visible = False
        'Label41.Visible = False

        'chkboxDUT1.Visible = False
        'chkboxDUT2.Visible = False
        'chkboxDUT3.Visible = False
        'chkboxDUT4.Visible = False
        'chkboxDUT5.Visible = False
        'chkboxDUT6.Visible = False
        'chkboxDUT7.Visible = False
        'chkboxDUT8.Visible = False
        'chkboxDUT9.Visible = False
        'OCAP
        If inProc = "EDS" Or inProc = "MEMS" Or inProc = "FL" Or inProc = "FT" Or inProc = "TE" Then
            'Control the datagrid view inside components disabled the visibility the OCAP Remarks when in the first request.
            Dim i As Integer
            For Each gvr As GridViewRow In GridView4.Rows

                CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Visible = True
                'nath 2022
                CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Visible = True
                CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Visible = False
                i += 1
            Next
        Else
            'Control the datagrid view inside components disabled the visibility the OCAP Remarks when in the first request.
            Dim i As Integer
            For Each gvr As GridViewRow In GridView4.Rows

                CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Visible = True
                'nath 2022
                CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Visible = False
                CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Visible = True
                i += 1
            Next
        End If



        '[DETAILS OF TE] rev 11/04/2021
        Me.lblKeepSample.Text = "METECERA/KEEP WAFER/KEEP SAMPLE"
        Me.lblFinalData.Text = "FINAL DATA:KEEP WAFER/KEEP SAMPLE"
        Me.lblLotGood.Text = "WAFER NG SAMPLE/ LOT GOOD (from untested) SAMPLE"
        Me.lblDropIC.Visible = False
        Me.tbxDropICCheck.Visible = False
        Me.lblDropICpcs.Visible = False
        Me.lblDropICifyes.Visible = False
        Me.tbxDropICTreatedBy.Visible = False
        Me.tblDataHandlerCount.Visible = False
        Me.tblTESample.Visible = False

        '[Quality] rev 11/08/2021
        Me.lblFTADisk.Text = "Confirm A-Disk Used (ICT1800)? / System Version Check and with evidence?"
        '  Me.tbxQProd5.SelectedValue = "N/A"
        ' Me.ddlQJudgement5.SelectedValue = "Yes"
        'Me.tbxQProd6.SelectedValue = "N/A"
        ' Me.ddlQJudgement6.SelectedValue = "Yes"
        ' Me.tbxQProd12.SelectedValue = "N/A"
        'Me.ddlQJudgement11.SelectedValue = "Yes"
        Me.Quality1EDSCSP.Style("display") = "none"
        Me.Quality2EDSCSP.Style("display") = "none"
        Me.Quality3EDSCSP.Style("display") = "none"
        Me.OverdriveCheck.Style("display") = "content"
        Me.tbxTestSN.Enabled = False
        Me.OverdriveCheck_Other.Style("display") = "none"
        'lblWaferNo.Visible = False
        'rfvWaferNo.Enabled = False
        'rfvWaferNo.Visible = False
        'txtWaferNo.Visible = False


    End Sub

    Private Sub DataHandlerField()
        If tbxA1.Text <> "" Then

        ElseIf tbxA1.Text <> "" Then

        ElseIf tbxA1.Text <> "" Then

        ElseIf tbxA1.Text <> "" Then

        End If
    End Sub

    Private Sub setBMRecProcLoc(_bmID As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr As String = "SELECT Process as inProc, Location as inLoc FROM ViewTEData_Test WHERE bmID=" & _bmID

        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)

        Do While emDR.Read

            'Must override the Process and Location in case PE or EE will log
            Me.inProc = emDR("inProc").ToString
            Me.inLoc = emDR("inLoc").ToString
        Loop
        emDR.Close()
    End Sub
End Class
