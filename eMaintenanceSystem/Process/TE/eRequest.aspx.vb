
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Public Class eRequest_TE
    Inherits System.Web.UI.Page

    'Sir Migz updated Source Code 2/8/2021 Based Copy

    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString
    Dim oConn As SqlConnection
    Dim oCmd As SqlCommand
    Dim inRole As String = String.Empty
    Dim inProc As String = String.Empty
    Dim AlertMsg As String = String.Empty
    Dim inProcID As String = String.Empty
    Dim inLoc As String = String.Empty
    Dim TEAccept As String = String.Empty
    Protected inAccountNo As String = String.Empty
    Dim _recID As Integer = 0
    Dim _skillLevel As String = String.Empty


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Page.MaintainScrollPositionOnPostBack = True
        If Me.Page.User.Identity.IsAuthenticated = False Then Response.Redirect("~/Account/Login.aspx")

        If Me.Page.User.Identity.IsAuthenticated Then
            Dim _ID As FormsIdentity = User.Identity
            Dim _Ticket As FormsAuthenticationTicket = _ID.Ticket
            Dim joUserData As JObject = JObject.Parse(_Ticket.UserData)

            Me.inRole = joUserData("Position")
            Me.inLoc = joUserData("Location")
            Me.inProc = joUserData("Process")
            Me.inAccountNo = joUserData("AccountNo")
            Me._recID = Session("_recID")

            Me._skillLevel = Session("_skillLevel")

            userData_Position.Text = Me.inRole
            userData_Process.Text = Me.inProc
            userData_Location.Text = Me.inLoc

            hfLocation.Value = Me.inLoc

            Dim mp As MasterPage = Page.Master
            Dim f As Object = mp.FindControl("frm").FindControl("lv1").Controls(0)
            If (HttpContext.Current.Request.Url.AbsolutePath.Contains("TE")) Then
                CType(f.FindControl("imgBtnSwitch"), ImageButton).ImageUrl = "~/images/TE.png"
            Else
                CType(f.FindControl("imgBtnSwitch"), ImageButton).ImageUrl = "~/images/PM.png"
            End If

        End If

        Me.initButtons()

        If userData_Position.Text = "EE" Or userData_Position.Text = "PE" Or userData_Position.Text = "PM" Or userData_Position.Text = "TEI" Or userData_Position.Text = "PEI" Or userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Or userData_Position.Text = "TE" Or userData_Position.Text = "GL" Or userData_Position.Text = "TES" Or userData_Position.Text = "TED" Then
            Me.getMcList(Me.inProc, Me.inLoc, True)
        Else
            Me.getMcList(Me.inProc, Me.inLoc, False)
        End If

        'If userData_Position.Text = "EE" Or userData_Position.Text = "PE" Or userData_Position.Text = "PM" Or userData_Position.Text = "TEI" Or userData_Position.Text = "PEI" Or userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Or userData_Position.Text = "TE" Or userData_Position.Text = "GL" Then
        '    Me.getTEList(Me.inProc, Me.inLoc, True)
        'Else
        '    Me.getTEList(Me.inProc, Me.inLoc, False)
        'End If

        If Not Me.IsPostBack Then
            Dim MachineType As String = ""
            If Me._recID > 0 Then
                MachineType = Me.getMacType(Me._recID)
                If Me.inRole = "PE" Or Me.inRole = "CC" Or Me.inRole = "VIS" Then
                    setBMRecProcLoc(Me._recID.ToString)
                End If
            End If

            'load all combo box data from db

            Me.getPMCategory()
            Me.getPMWhy()
            Me.getAccreditorPMCategory()
            Me.getPMCategory_SummaryTab()
            'Me.getSubProcess()
            Me.getRequestItem(Me.inProc, MachineType)
            Me.getAccRequestItem(Me.inProc, tbxTesterType.Text)
            Me.getBMContent_SummaryTab(Me.inProc)
            Me.getBMContent_Accreditors(Me.inProc)

            Me.getBMCUnit_OP(Me.inProc, MachineType)
            Me.getBMCUnit_Accreditors(Me.inProc, MachineType)
            Me.getBMCUnitSpecific_SummaryTab(Me.inProc)
            Me.getBMCUnit_SummaryTab(Me.inProc, MachineType)

            'Me.getBMCPoint_Accreditors(Me.inProc, MachineType)
            Me.getBMWorkContent_SummaryTab(Me.inProc)
            Me.getBMWorkContent_Accreditors(Me.inProc)
            Me.getBMCause_SummaryTab(Me.inProc)
            Me.getBMCause_Accreditors(Me.inProc)
            Me.getBMCauseSpecific_Accreditors(Me.inProc)
            Me.getPrevMeasure_SummaryTab(Me.inProc)
            Me.getPrevMeasure_Accreditors(Me.inProc)
            'Me.get4M_Accreditors()
            'Me.getBMCPoint_SummaryTab(Me.inProc, MachineType)
            Me.getBMCase_SummaryTab(Me.inProc, MachineType)
            Me.LoadOCAP()
            If Me._recID > 0 Then
                'This would be the part that it would load all of the data request to
                'the page 6-18-2020
                Me.getFormData(Me._recID)
                'Session.Remove("_recID")
            Else
                txtReqProc.Text = userData_Process.Text

            End If
            Me.DataHandlerField()
            Me.getRequestItem(Me.inProc, tbxTesterType.Text)
            Me.getAccRequestItem(Me.inProc, tbxTesterType.Text)
            'Me.getBMCPoint_SummaryTab(Me.inProc, tbxTesterType.Text)

            'Me.getPMCategory_SummaryTab()

            'Activate panels on Evidence Image rev 10/21/2020
            Me.setPanelAccess(Me.inRole)
        Else
            Me.getBMCUnit_OP(Me.inProc, tbxTesterType.Text)
        End If

        Me.enabledOtherPanels()

        'ADD additional method for the EDS/CSP Form Setup 11/03/2021
        EDSnCSP_FrmAdjustment()
        disableComboBox()
    End Sub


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

    Private Sub getBMCase_SummaryTab(vProc As String, MCType As String)
        If Not Me.IsPostBack Then

            Using oConn As New SqlConnection(connStr)
                Dim strSQL As String
                If userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then
                    strSQL = " "
                Else
                    strSQL = " WHERE a.Process='" & vProc & "' AND b.TEType='" & MCType & "' "
                End If
                Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [TECase] a INNER JOIN [TEType] b on(a.TETypeID=b.TETypeID)  " & strSQL & " ORDER BY a.BMCase", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlRequestItem.DataSource = oCmd.ExecuteReader()
                    ddlRequestItem.DataTextField = "BMCase"
                    ddlRequestItem.DataValueField = "BMCaseID"
                    Try
                        ddlRequestItem.DataBind()


                    Catch ex As Exception
                        ddlRequestItem.Items.Insert(0, New ListItem("BMCase", "BMCaseID"))
                    End Try
                    oConn.Close()
                End Using
            End Using
            ddlRequestItem.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getTEList(inProc As String, vLoc As String, isEE As Boolean)
        Dim strcCrit = " AND b.ProcessName='" & inProc & "' AND a.Location='" & vLoc & "'"
        If isEE Then
            strcCrit = " "
        End If

        'If Not Me.IsPostBack Then
        '    Using oConn As New SqlConnection(connStr)
        '        Using oCmd As New SqlCommand("select a.TENo,b.ProcessName from TESTERList a inner join Process AS b on(a.ProcessID=b.ProcessID) WHERE isActive=1 " & strcCrit & " order by a.TENo ", oConn)
        '            oCmd.CommandType = CommandType.Text
        '            oConn.Open()
        '            ddlTesterNo.DataSource = oCmd.ExecuteReader()
        '            ddlTesterNo.DataTextField = "TENo"
        '            ddlTesterNo.DataValueField = "TENo"
        '            ddlTesterNo.DataBind()
        '            oConn.Close()
        '        End Using
        '    End Using
        '    ddlTesterNo.Items.Insert(0, New ListItem("Select", "0"))

        'End If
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

    Private Function getBMTemplate(mcTYpe As String) As String
        Dim retData As String = ""
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT BMTemplate FROM MCType where MCType='" + mcTYpe + "'", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        retData = myReader("BMTemplate").ToString
                    End If
                End While


                oConn.Close()
            End Using
        End Using
        Return retData
    End Function

    Private Sub setPanelAccess(inRole As String)

        'This is where the Tab enables per role
        Select Case (UCase(inRole))
            Case "OP"
                Me.enabledPanelsOP()
                Exit Select
            Case "GL"
                Me.enabledPanelsGL()
                Exit Select
            Case "TE"
                Me.enabledPanelsTE()
                Exit Select
            Case "TEI", "TED", "TES"
                Me.enabledPanelsPMIncharge()
                Exit Select
            Case "PE"
                Me.enabledPanelsPE()
                Exit Select
            Case "PEI"
                Me.enabledPanelsPEIncharge()
                Exit Select
            Case "EE"
                Me.enabledPanelsPE()
                Exit Select
            Case "CC"
                Me.enabledPanelsCC()
                Exit Select
            Case "VIS"
                Me.enabledPanelsVIS()
                Exit Select
        End Select
        'If UCase(inRole) <> "OP" And UCase(inRole) <> "GL" Then
        '    Dim desc As String = ""
        '    lblSkill.Visible = True
        '    If Me._skillLevel = "2" Then
        '        desc = "Junior - Can conduct BM repair but need confirmation of Senior Level."
        '        Me.btnPMEndRepair.Visible = False
        '        Me.btnPEEndRepair.Visible = False
        '        lblSkill.ForeColor = Drawing.Color.Orange
        '    ElseIf Me._skillLevel = "3" Then
        '        desc = "Senior - Can conduct BM repair."
        '        lblSkill.ForeColor = Drawing.Color.LimeGreen
        '    ElseIf Me._skillLevel = "4" Then
        '        desc = "Specialist - Can conduct BM repair and can teach to other PM."
        '        lblSkill.ForeColor = Drawing.Color.Green
        '    Else
        '        If Me._skillLevel = "1" Then
        '            desc = "Beginner - Cannot conduct BM repair."
        '        Else9
        '            desc = "No License - Cannot conduct BM repair."
        '        End If

        '        lblSkill.ForeColor = Drawing.Color.Red
        '        ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
        '        Me.cbtnPMApproveGLOPReq.Visible = False
        '        Me.cbtnPMApproveGLOPReq_Invalid.Visible = False
        '        Me.btnPMTurnovertoPE.Visible = False
        '        Me.btnPMSaveData.Visible = False
        '        Me.btnPMEndRepair.Visible = False
        '        Me.btnOnHold.Visible = False
        '        Me.btnConfirmPERepairDone.Visible = False
        '        Me.btnContinue.Visible = False
        '        Me.cbtnPEApprovePMTurnover.Visible = False
        '        Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
        '        Me.btnPETurnovertoCellcon.Visible = False
        '        Me.btnPETurnovertoNinshiki.Visible = False
        '        Me.btnPESaveData.Visible = False
        '        Me.btnPEEndRepair.Visible = False
        '        Me.btnPESTurnovertoEE.Visible = False
        '        Me.btnChangeCurrentPE.Visible = False
        '    End If
        '    lblSkill.Text = "Skill Level: " & desc
        'Else
        '    lblSkill.Visible = False
        'End If
    End Sub

    Private Sub enabledPanelsVIS()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")

        ElseIf Me.lblBMStatusID.Text = "7" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(True, True, True, True, True, True, True, True, False, True, False, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.btnPESaveData.Visible = False
            Me.btnPEEndRepair.Visible = False
            Me.btnPESTurnovertoEE.Visible = False
            Me.btnChangeCurrentPE.Visible = False


        Else

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)


            Me.btnPrintPDF.Visible = True
            Me.btnPrintEMPDF.Visible = True
            btnPrintEMExcel.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.pnlQualityConfirmation.Enabled = False
        End If

        Me.pnlQualityConfirmation.Enabled = False
    End Sub

    Private Sub enabledPanelsCC()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")

        ElseIf Me.lblBMStatusID.Text = "7" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(True, True, True, True, True, True, True, True, False, True, False, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            If Me.lblTurnover.Text = "CC" Or Me.lblTurnover.Text = "VIS" Then
                Me.btnPESaveData.Visible = False
                Me.btnPEEndRepair.Visible = False
                Me.btnPESTurnovertoEE.Visible = False
                Me.btnChangeCurrentPE.Visible = False
            End If


        Else
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)


            Me.btnPrintPDF.Visible = True
            Me.btnPrintEMPDF.Visible = True
            btnPrintEMExcel.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.pnlQualityConfirmation.Enabled = False
        End If

        Me.pnlQualityConfirmation.Enabled = False
    End Sub

    Private Sub initButtons()
        'Me.cbtnGLApproveOPReq.Visible = False
        'Me.cbtnPMApproveGLOPReq.Visible = False
        'Me.cbtnPMApproveGLOPReq_Invalid.Visible = False
        'Me.ModalPanel_cbtnGLApproveOPReq_Invalid.Visible = False
        'Me.cbtnPEApprovePMTurnover.Visible = False
        'Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
        'Me.cbtnPMConfirmPEDone.Visible = False
        'Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
    End Sub

    Private Sub VisibleSystemTab(DetailsOfRequest As Boolean, DetailsofPM As Boolean, TreatmentCountermeasure As Boolean, ReplacedParts As Boolean, QualityConfirmation As Boolean, Summary As Boolean, EvidenceMaking As Boolean, Ocap As Boolean, TSC As Boolean, MachineMaintenanceHistory As Boolean, Accreditors As Boolean, Analysis As Boolean)
        tpDetailsOfRequest.Visible = DetailsOfRequest
        tpDetailsofPM.Visible = DetailsofPM
        tpTreatmentCountermeasure.Visible = TreatmentCountermeasure
        tpReplacedParts.Visible = ReplacedParts
        tpQualityConfirmation.Visible = QualityConfirmation
        tpSummary.Visible = Summary
        tpEvidenceMaking.Visible = EvidenceMaking
        tpOcap.Visible = Ocap
        tpTSC.Visible = TSC
        tpMachineMaintenanceHistory.Visible = MachineMaintenanceHistory
        tpAnalysis.Visible = Analysis
        tpAccreditors.Visible = Accreditors
    End Sub

    Private Sub EnabledSystemTabPanel(DetailOfReq As Boolean, DetailsofPM As Boolean, TreatmentCMeasure As Boolean, ReplacedParts As Boolean, QualityConfirmation As Boolean, Summary As Boolean, EvidenceMaking As Boolean, OCap As Boolean, TSC As Boolean, MMHistory As Boolean, Accreditors As Boolean, Analysis As Boolean)
        pnlQualityConfirmation.Enabled = DetailOfReq
        pnlDetailsofPM.Enabled = DetailsofPM
        pnlTreatmentCMeasure.Enabled = TreatmentCMeasure
        pnlReplacedParts.Enabled = ReplacedParts
        pnlQualityConfirmation.Enabled = QualityConfirmation
        pnlSummary.Enabled = Summary
        pnlEvidenceMaking.Enabled = EvidenceMaking
        pnlOCap.Enabled = OCap
        pnlTSC.Enabled = TSC
        pnlDetailOfReq.Enabled = MMHistory
        pnlAccreditors.Enabled = Accreditors
        pnlAnalysis.Enabled = Analysis
    End Sub


    Private Sub enabledPanelsOP()

        If Me.lblBMStatusID.Text = "0" Then
            'Command Button Enabled
            btnGLConf.Visible = True

            'Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, False, False, False, True, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            'Control the datagrid view inside components disabled the OCAP Remarks when in the first request. 2/2/2021
            Dim i As Integer
            For Each gvr As GridViewRow In GridView4.Rows

                CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = True
                CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Enabled = False
                CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Enabled = False
                i += 1
            Next


            'Enabled/Disabled Fields
            'Enable appropriate fields for OP
            tbxCheckedBy2.Enabled = False
            tbxPass2.Enabled = False
            tbxFail2.Enabled = False
            tbxTTL2.Enabled = False
            tbxVisual2.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = False

            Me.txtWDSetupQty.Enabled = False
            Me.txtWDWIPQty.Enabled = False
            Me.txtWDBoxBoardQty.Enabled = False

            Me.tbxBinCat.Enabled = False

            'Additional code for disabling this textbox rev 4/13/2022
            Me.tbxVisual1.Enabled = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False


            tbxCheckedBy1.Text = inAccountNo
        Else
            btnGLConf.Visible = False

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, False, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False

            Me.txtWDSetupQty.Enabled = False
            Me.txtWDWIPQty.Enabled = False
            Me.txtWDBoxBoardQty.Enabled = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

        End If


    End Sub

    Private Sub enabledPanelsGL()
        If Me.lblBMStatusID.Text = "0" Then
            'Command Button Enabled
            btnGLConf.Visible = True

            'Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, False, False, False, True, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Dim i As Integer
            For Each gvr As GridViewRow In GridView4.Rows

                CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = True
                'nath 2022
                CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Enabled = True
                CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Enabled = True
                i += 1
            Next

            'Enabled/Disabled Fields
            'Enable appropriate fields for OP

            rdbAQI.Enabled = True
            rdbAndon.Enabled = True
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

            tbxCheckedBy1.Text = inAccountNo

        ElseIf Me.lblBMStatusID.Text = "1" Then

            Dim i As Integer
            For Each gvr As GridViewRow In GridView4.Rows

                CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = False
                'nath 2022
                CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Enabled = True
                CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Enabled = True
                i += 1
            Next

            'Command Button Enabled
            btnGLInvalidOPReq.Visible = True
            cbtnGLResolvedOPReq.Visible = True

            'Add function on this when the request returned by TE to GL then proceed button will be not visible. 1/18/2022
            If lblTEtoGLReturnBy.Text <> "" And lblTEtoGLDate.Text <> "" Then
                cbtnGLApproveOPReq.Visible = False
            Else
                cbtnGLApproveOPReq.Visible = True
            End If

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, False, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(True, False, False, False, False, False, False, True, False, False, False, False)

            'Enabled/Disabled Fields

            rdbGLAndon.Enabled = True

            ddlMCNo.Enabled = True
            ddlOPClassification.Enabled = True
            ddlMCStatus.Enabled = True
            tbxTesterType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxLOTNo.Enabled = False
            tbxDeviceName.Enabled = False
            tbxPKGName.Enabled = False
            tbxAcceptQRCode.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            tbxGLConfirmOPReq.Enabled = False

            Me.tbxBinCat.Enabled = False

            rdbAQI.Enabled = False
            rdbAndon.Enabled = True
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = False

            tbxCheckedBy2.Enabled = False
            tbxPass2.Enabled = False
            tbxFail2.Enabled = False
            tbxTTL2.Enabled = False
            tbxVisual2.Enabled = False

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLResolved.Visible = True
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

            'Additional code for disabling this textbox rev 4/13/2022
            Me.tbxVisual1.Enabled = False

            ddProbe.Enabled = True
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "4" Or Me.lblBMStatusID.Text = "8" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(True, True, False, False, True, False, False, True, False, True, False, False)
            tpEvidenceMakingAfter.Visible = True

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            'Enabled/Disabled Fields

            ddlMCNo.Enabled = False
            ddlOPClassification.Enabled = False
            ddlMCStatus.Enabled = False
            tbxTesterType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxLOTNo.Enabled = False
            tbxDeviceName.Enabled = False
            tbxPKGName.Enabled = False
            tbxAcceptQRCode.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            tbxGLConfirmOPReq.Enabled = False
            rdbAQI.Enabled = False

            'check disable rdbGLAndon and enable rdbGLAndon2 rev 10/15/2020
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = True
            tbxTesterNo.Enabled = False
            tbxCellLine.Enabled = False
            ddlMCNo.Enabled = False
            ddlOPClassification.Enabled = False
            ddlMCStatus.Enabled = False
            tbxTesterType.Enabled = False
            tbxOSTester.Enabled = False
            tbxFTProgram.Enabled = False
            tbxLOTNo.Enabled = False
            tbxDeviceName.Enabled = False
            tbxPKGName.Enabled = False
            tbxShipmentDate.Enabled = False
            tbxTestNoNG.Enabled = False
            tbxLotNG.Enabled = False
            tbxKeepSample.Enabled = False
            tbxBinCat.Enabled = False

            ddlOPRemarks.Enabled = False
            ddlDesignation.Enabled = False
            ddlSetup.Enabled = False
            ddlOPPosition.Enabled = False
            ddlTestFlow.Enabled = False

            Me.chkboxDUT1.Enabled = False
            Me.chkboxDUT2.Enabled = False
            Me.chkboxDUT3.Enabled = False
            Me.chkboxDUT4.Enabled = False
            Me.chkboxDUT5.Enabled = False
            Me.chkboxDUT6.Enabled = False
            Me.chkboxDUT7.Enabled = False
            Me.chkboxDUT8.Enabled = False
            Me.chkboxDUT9.Enabled = False

            Me.chkbin6.Enabled = False
            Me.chkbin7.Enabled = False
            Me.chkbin8.Enabled = False
            Me.chkbin9.Enabled = False
            Me.chkbin10.Enabled = False
            Me.chkbin11.Enabled = False
            Me.chkbin12.Enabled = False
            Me.chkbin13.Enabled = False
            Me.chkbin14.Enabled = False
            Me.chkbin15.Enabled = False
            Me.chkbin16.Enabled = False
            Me.chkbin17.Enabled = False
            Me.chkbin18.Enabled = False
            Me.chkbin19.Enabled = False
            Me.chkbin29.Enabled = False
            Me.chkbin30.Enabled = False
            Me.chkbin31.Enabled = False
            Me.chkbin32.Enabled = False

            tbxBoardBox.Enabled = False
            tbxSubDUT.Enabled = False
            tbxFreq.Enabled = False

            Me.txtProbeRngBefore.Enabled = False
            Me.txtProbeRngAfter.Enabled = False
            Me.txtIronPlateBefore.Enabled = False
            Me.txtIronPlateAfter.Enabled = False
            Me.txtEDSDutNg.Enabled = False
            Me.txtEDSDutCount.Enabled = False
            Me.txtStopAddX.Enabled = False
            Me.txtStopAddY.Enabled = False
            Me.txtStartAddX.Enabled = True
            Me.txtStartAddY.Enabled = True

            tbxLotSampleConfirmation1.Enabled = True

            ddlMittomonaiClaim.Enabled = False
            tbxLotSlipvsOIS.Enabled = False
            tbxLoadOIS.Enabled = False
            tbxLoadTestFlow.Enabled = False
            tbxFTADisk.Enabled = False
            tbxExternalAccessories.Enabled = False
            tbxLastTestNoCheck.Enabled = False
            tbxDropICCheckAfterWork.Enabled = False
            tbxDropICCheckBy.Enabled = False
            tbxBoxChangedfrom.Enabled = False
            tbxBoxChangedTo.Enabled = False
            tbxTesterChangeFrom.Enabled = False
            tbxTesterChangeTo.Enabled = False
            ddlQItemsYN1.Enabled = False
            ddlQItemsYN2.Enabled = False
            ddlQItemsYN3.Enabled = False
            ddlQItemsYN4.Enabled = False
            ddlQItemsYN5.Enabled = False
            ddProbe.Enabled = True
            ddlQItemsNoIC.Enabled = False

            ddlQJudgement1.Enabled = False
            ddlQJudgement2.Enabled = False
            ddlQJudgement3.Enabled = False
            ddlQJudgement4.Enabled = False
            ddlQJudgement5.Enabled = False
            ddlQJudgement6.Enabled = False
            ddlQJudgement7.Enabled = False
            ddlQJudgement8.Enabled = False
            ddlQJudgement9.Enabled = False
            ddlQJudgement10.Enabled = False
            ddlQJudgement11.Enabled = False
            ddlQJudgement12.Enabled = False
            ddlQJudgement13.Enabled = False
            ddTEJudgment.Enabled = False
            ddlQc2.Enabled = False

            'Added new drop down list box item for the new revision rev 4/18/2022
            ddlCPUtest.Enabled = False

            tbxStoAdY.Enabled = False
            tbxStoAdX.Enabled = False
            tbxTEX.Enabled = False
            tbxTEY.Enabled = False
            tbxPDGLX.Enabled = True
            tbxPDGLY.Enabled = True



            tbxWaferMapA.Enabled = False
            tbxWaferMapNOD.Enabled = False



            Me.tbxEDSCS1Pprod.Enabled = True
            Me.tbxEDSCSP1quality.Enabled = False

            tbxQProd1.Enabled = True
            tbxQProd2.Enabled = True
            tbxQProd3.Enabled = True
            tbxQProd4.Enabled = True
            tbxQProd5.Enabled = True
            tbxQProd6.Enabled = True
            tbxQProd7.Enabled = True
            tbxQProd8.Enabled = True
            tbxQProd9.Enabled = True
            tbxQProd10.Enabled = True
            tbxQProd11.Enabled = True
            tbxQProd12.Enabled = True
            tbxQProd14.Enabled = True
            tbxQProd13.Enabled = True
            ddlQc1.Enabled = True
            ddGLJudgment.Enabled = True

            tbxE1.Enabled = False
            tbxE2.Enabled = False
            tbxE3.Enabled = False
            tbxE4.Enabled = False
            tbxE5.Enabled = False

            tbxNGU1.Enabled = False
            tbxNGU2.Enabled = False
            tbxNGU3.Enabled = False
            tbxNGU4.Enabled = False
            tbxNGU5.Enabled = False


            Me.btnGLConfirmPMDone.Visible = True

            'Include Button Return to TE for the TERepair Done Status July-03-2020
            'Remove Button Return to TE for TERpair Done Status as per sir Jayson V. June, 9 2021
            Me.btnGLReturntoPM.Visible = False

            'Disabled as per sir Arman GL must request those documents from PM
            'Me.btnGLReturntoPM.Visible = True
            'Me.btnPrintPDF.Visible = True
            'Me.btnPrintEMPDF.Visible = True
            'Me.btnPrintEMExcel.Visible = True

            tbxCheckedBy1.Enabled = False
            tbxPass1.Enabled = False
            tbxFail1.Enabled = False
            tbxTTL1.Enabled = False
            tbxVisual1.Enabled = False

            tbxCheckedBy2.Enabled = False
            tbxPass2.Enabled = False
            tbxFail2.Enabled = False
            tbxTTL2.Enabled = False
            tbxVisual2.Enabled = False

            Me.tbxGLJudgment.Enabled = False
            Me.tbxTEJudgment.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = True

            Me.tbxCI_A3.Enabled = False
            Me.tbxCI_A4.Enabled = False
            Me.tbxCI_A5.Enabled = False
            Me.tbxCI_A6.Enabled = False
            Me.tbxCI_A7.Enabled = False

            Me.tbxCI_B1.Enabled = False
            Me.tbxCI_B2.Enabled = False
            Me.tbxCI_B3.Enabled = False
            Me.tbxCI_B4.Enabled = False
            Me.tbxCI_B5.Enabled = False
            Me.tbxCI_B6.Enabled = False

            Me.tbxCI_C1.Enabled = False
            Me.tbxCI_C2.Enabled = False
            Me.tbxCI_C3.Enabled = False
            Me.tbxCI_C4.Enabled = False
            Me.tbxCI_C5.Enabled = False
            Me.tbxCI_C6.Enabled = False
            Me.tbxCI_C7.Enabled = False
            Me.tbxCI_C8.Enabled = False

            Me.tbxSpecs1.Enabled = False
            Me.tbxSpecs2.Enabled = False
            Me.tbxSpecs3.Enabled = False

            Me.tbxARBefore1.Enabled = False
            Me.tbxARBefore2.Enabled = False
            Me.tbxARBefore3.Enabled = False

            Me.tbxARAfter1.Enabled = False
            Me.tbxARAfter2.Enabled = False
            Me.tbxARAfter3.Enabled = False

            Me.tbxDropICCheck.Enabled = False
            Me.tbxReqTestNoNG.Enabled = False

            VR_Number1.Enabled = False
            VR_Number2.Enabled = False
            VR_Number3.Enabled = False

            CheckBox2.Enabled = False
            CheckBox3.Enabled = False
            tbxQProd1.Visible = True
            tbxQProd4.Visible = True
            tbxQProd8.Visible = True




            If lblPriority.Text = "QUALITY BM" Then
                tbxRequestTo.Visible = True
                tbxGLConf.Visible = True
                tbxRemarksGL.Visible = True
                tbxChangePoint.Visible = True

                tbxRequestTo.Enabled = False
                tbxGLConf.Enabled = True
                tbxRemarksGL.Enabled = True
                tbxChangePoint.Enabled = False
            Else
                tbxRequestTo.Visible = True
                tbxGLConf.Visible = True
                tbxRemarksGL.Visible = True
                tbxChangePoint.Visible = True

                tbxRequestTo.Enabled = False
                tbxGLConf.Enabled = False
                tbxRemarksGL.Enabled = False
                tbxChangePoint.Enabled = False
            End If

        Else
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)
            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            'btnPrintEMPDF.Visible = True
            'btnPrintEMExcel.Visible = True

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False
        End If

    End Sub

    Private Sub enabledPanelsPM()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPMApproveGLOPReq.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True


        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False, True)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Enabled/Disabled Fields



            Me.btnPMTurnovertoPE.Visible = False
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True
            Me.btnOnHold.Visible = True

        ElseIf Me.lblBMStatusID.Text = "4" Then
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Me.btnGLReturntoPM.Visible = True
            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True
        ElseIf Me.lblBMStatusID.Text = "5" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False, True)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Enabled/Disabled Fields


            Me.btnPMTurnovertoPE.Visible = False
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True

            'ElseIf Me.lblBMStatusID.Text = "8" Then
            '    Me.cbtnPMConfirmPEDone.Visible = True
            '    Me.ModalPanel_cbtnPMConfirmPEDone.Visible = True
        ElseIf Me.lblBMStatusID.Text = "10" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "11" Then
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Me.btnGLReturntoPM.Visible = True
            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True


        ElseIf Me.lblBMStatusID.Text = "12" Then
            Me.btnPMRetAcc.Visible = True

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.ddlAccreditorI4MID.Enabled = False
            Me.tbxAccreditorRemarks.Enabled = False
            Me.tbxSectRemarks.Enabled = False
            Me.tbxDeptManager.Enabled = False
            Me.tbxAccreditorPMReply.Enabled = True

            Me.ddlAcceditorBMCategory.Enabled = False
            'Me.ddlAccBMContentID.Enabled = False
            Me.ddlAccRequestItem.Enabled = False
            Me.ddlACCBMUnitID.Enabled = False
            Me.ddlBMUnitSpciID.Enabled = False
            Me.ddlBMACCPointID.Enabled = False
            Me.ddlBMACCWorkContentID.Enabled = False
            Me.ddlBMACCCauseID.Enabled = False
            Me.ddlBMACCCauseSpeciID.Enabled = False
            Me.ddlACCPrevMeasureID.Enabled = False
            Me.ddlAcredINSPN.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "4" Or Me.lblBMStatusID.Text = "8" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Enabled/Disabled Fields


            ddlMCNo.Enabled = False
            ddlOPClassification.Enabled = False
            ddlMCStatus.Enabled = False
            tbxTesterType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxLOTNo.Enabled = False
            tbxDeviceName.Enabled = False
            tbxPKGName.Enabled = False
            tbxAcceptQRCode.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            tbxGLConfirmOPReq.Enabled = False
            rdbAQI.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = True
            rdbGLAndon2.Enabled = True


            Me.btnGLConfirmPMDone.Visible = False

            'Disabled as per sir Arman GL must request those documents from PM
            'Me.btnGLReturntoPM.Visible = True
            'Me.btnPrintPDF.Visible = True
            'Me.btnPrintEMPDF.Visible = True
            'Me.btnPrintEMExcel.Visible = True


            btnConfirmPERepairDone.Visible = False
        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Enabled/Disabled Fields



            'Me.btnPMTurnovertoPE.visible = False
            'Me.btnPMSaveData.Visible = True
            'Me.btnPMEndRepair.Visible = True

            'Me.isNotQuality2.Enabled = True

            btnConfirmPERepairDone.Visible = False

        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            btnContinue.Visible = True

        Else
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True
        End If

    End Sub
    Private Sub disableComboBox()

        Dim arr() As DropDownList = {tbxQProd1, tbxQProd2, tbxQProd3, tbxQProd4, tbxQProd5, tbxQProd6, tbxQProd7, tbxQProd8, tbxQProd9, tbxQProd10, tbxQProd11, tbxQProd12, tbxEDSCS1Pprod, ddlQJudgement1, ddlQJudgement2, ddlQJudgement3, ddlQJudgement4, ddlQJudgement5, ddlQJudgement6, ddlQJudgement7, ddlQJudgement8, ddlQJudgement9, ddlQJudgement10, ddlQJudgement11, ddlQJudgement12, ddlQJudgement14, tbxEDSCSP1quality, ddOverdrive, ddTEJudgment, ddlMittomonaiClaim, ddGLJudgment, ddlQc1, ddlQc2}

        For i = 0 To arr.Count - 1

            For Each item As ListItem In arr(i).Items
                If item.Value = "0" Then
                    item.Attributes.Add("disabled", "disabled")
                End If
                If item.Value = "No" Then
                    item.Attributes.Add("disabled", "disabled")
                End If
                If item.Value = "Fail" Then
                    item.Attributes.Add("disabled", "disabled")
                End If
                If item.Value = "Pass" Then
                    item.Attributes.Add("disabled", "disabled")
                End If
            Next

        Next

    End Sub

    Private Sub enabledPanelsTE()

        If ddlOPClassification.SelectedValue = 7 Then
            tbPMCheckSheet.Visible = True
        End If

        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPMApproveGLOPReq.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, False, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(True, False, False, False, False, False, True, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False

            ModalPanel_TEtoGL.Visible = True


            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.cbtnReturnToPDGL.Visible = True


            'Enable [DOR] panel for TE but only Classification Data only 6-3-2021 ======

            Me.tbxTesterNo.Enabled = False
            Me.tbxCellLine.Enabled = False
            Me.ddlMCNo.Enabled = False
            Me.ddlOPClassification.Enabled = True
            Me.ddlMCStatus.Enabled = False
            Me.tbxTesterType.Enabled = False
            Me.tbxOSTester.Enabled = False
            Me.tbxFTProgram.Enabled = False

            Me.tbxLOTNo.Enabled = False
            Me.tbxDeviceName.Enabled = False
            Me.tbxPKGName.Enabled = False
            Me.tbxShipmentDate.Enabled = False
            Me.tbxAcceptQRCode.Enabled = False
            Me.btnNoQR.Enabled = False

            Me.rdbAQI.Enabled = False
            Me.rdbAndon.Enabled = False
            Me.rdbGLAndon2.Enabled = False

            Me.tbxDateOfOccurrence.Enabled = False
            Me.tbxGLConfirmOPReq.Enabled = False
            Me.tbxTestNoNG.Enabled = False
            Me.tbxLotNG.Enabled = False
            Me.tbxKeepSample.Enabled = False
            Me.ddlOPRemarks.Enabled = False
            Me.ddlDesignation.Enabled = False
            Me.ddlSetup.Enabled = False
            Me.tbxOPOthers.Enabled = False
            Me.ddlOPPosition.Enabled = False
            Me.ddlTestFlow.Enabled = False

            Me.chkboxDUT1.Enabled = False
            Me.chkboxDUT2.Enabled = False
            Me.chkboxDUT3.Enabled = False
            Me.chkboxDUT4.Enabled = False
            Me.chkboxDUT5.Enabled = False
            Me.chkboxDUT6.Enabled = False
            Me.chkboxDUT7.Enabled = False
            Me.chkboxDUT8.Enabled = False
            Me.chkboxDUT9.Enabled = False

            Me.chkbin6.Enabled = False
            Me.chkbin7.Enabled = False
            Me.chkbin8.Enabled = False
            Me.chkbin9.Enabled = False
            Me.chkbin10.Enabled = False
            Me.chkbin11.Enabled = False
            Me.chkbin12.Enabled = False
            Me.chkbin13.Enabled = False
            Me.chkbin14.Enabled = False
            Me.chkbin15.Enabled = False
            Me.chkbin16.Enabled = False
            Me.chkbin17.Enabled = False
            Me.chkbin18.Enabled = False
            Me.chkbin19.Enabled = False
            Me.chkbin29.Enabled = False
            Me.chkbin30.Enabled = False
            Me.chkbin31.Enabled = False
            Me.chkbin32.Enabled = False
            Me.tbxBinCat.Enabled = False

            'Me.tbxDUT1.Enabled = False
            'Me.tbxDUT2.Enabled = False
            'Me.tbxDUT3.Enabled = False
            'Me.tbxDUT4.Enabled = False
            'Me.tbxDUT5.Enabled = False
            'Me.tbxDUT6.Enabled = False
            'Me.tbxDUT7.Enabled = False
            'Me.tbxDUT8.Enabled = False

            tbxBoardBox.Enabled = False

            'Me.tbxBoxNo1.Enabled = False
            'Me.tbxBoxNo2.Enabled = False
            'Me.tbxBoxNo3.Enabled = False
            'Me.tbxBoxNo4.Enabled = False
            'Me.tbxBoxNo5.Enabled = False
            'Me.tbxBoxNo6.Enabled = False
            'Me.tbxBoxNo7.Enabled = False
            'Me.tbxBoxNo8.Enabled = False

            Me.tbxSubDUT.Enabled = False
            Me.tbxFreq.Enabled = False
            Me.btnTEretSktPDGL.Visible = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.tbxCheckedBy1.Enabled = False
            Me.tbxPass1.Enabled = False
            Me.tbxFail1.Enabled = False
            Me.tbxTTL1.Enabled = False
            Me.tbxVisual1.Enabled = False
            Me.tbxTESign.Enabled = False
            Me.tbxPDSign1.Enabled = False

            Me.tbxCheckedBy2.Enabled = False
            Me.tbxPass2.Enabled = False
            Me.tbxFail2.Enabled = False
            Me.tbxTTL2.Enabled = False
            Me.tbxVisual2.Enabled = False
            Me.tbxPDSign2.Enabled = False
            '=========================================================================

        ElseIf Me.lblBMStatusID.Text = "3" Then

            If (CheckBeforeEvidence()) Then
                ' ddlECondition_After.Items.FindByValue("AFTER").Enabled = True
                'Visble/Enabled/Disabled System Tab
                VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
                tpEvidenceMakingAfter.Visible = True

                ModalPanel_cbtnPEApprovePMTurnover.Visible = False
                ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
                ModalPanel_cbtnPMConfirmPEDone.Visible = False
                ModalPanel_GLInvalidOPReeq.Visible = False
                ModalPanel_GLResolved.Visible = False
                ModalPanel_TEtoGL.Visible = False

                ModalPanel_TEtoGL.Visible = False
                Me.cbtnReturnToPDGL.Visible = False

                'Enabled/Disabled Fields
                Me.btnPMTurnovertoPE.Visible = False
                Me.btnPMEndRepair.Visible = False 'Disable this button due to it alwasy accidentally click rev 12/28/2021

                'Additional function button visible and enabled only to the TE Assigned and to other TE 2/8/2021
                If tbxCurrentPM.Text = inAccountNo Then
                    EnabledSystemTabPanel(True, True, True, True, True, True, True, False, True, True, False, True)
                    pnlEvidenceMaking_After.Enabled = True
                    Me.btnOnHold.Visible = True
                    Me.btnPMSaveData.Visible = True
                    Me.btnUpload.Enabled = True
                    Me.btnPMEndRepair.Visible = True

                    'lblSocketPDOnHold_Date ON HOLD where set to 1 time only 6/30/2021
                    If Me.lblSocketPDOnHold_Date.Text = "" And Me.lblSocketPDOnHold_Release.Text = "" Then

                        Me.btnTEretSktPDGL.Visible = True
                    Else
                        Me.btnTEretSktPDGL.Visible = False

                    End If

                Else
                    'EnabledSystemTabPanel(True, True, True, True, True, True, True, False, True, True, False, True)
                    VisibleSystemTab(True, True, True, False, False, False, True, True, If(tpTSC.Visible = False, False, False), False, False, False)
                    tpEvidenceMakingAfter.Visible = False
                    EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, False, False, False)
                    pnlEvidenceMaking_After.Enabled = False
                    Me.btnPMSaveData.Visible = False
                    Me.btnOnHold.Visible = False
                    Me.btnUpload.Enabled = False
                    Me.btnPMEndRepair.Visible = False
                    'Me.btnOnHold.Visible = True
                    'Me.btnPMSaveData.Visible = True
                    'Me.btnUpload.Enabled = True
                    'Me.btnPMEndRepair.Visible = True
                    'Me.btnTEretSktPDGL.Visible = False
                End If



                If lblPriority.Text = "QUALITY BM" Then
                    tbxRequestTo.Visible = True
                    tbxGLConf.Visible = True
                    tbxRemarksGL.Visible = True
                    tbxChangePoint.Visible = True

                    tbxRequestTo.Enabled = True
                    tbxGLConf.Enabled = False
                    tbxRemarksGL.Enabled = False
                    tbxChangePoint.Enabled = True
                Else
                    tbxRequestTo.Visible = True
                    tbxGLConf.Visible = True
                    tbxRemarksGL.Visible = True
                    tbxChangePoint.Visible = True

                    tbxRequestTo.Enabled = False
                    tbxGLConf.Enabled = False
                    tbxRemarksGL.Enabled = False
                    tbxChangePoint.Enabled = False
                End If




                cbtnPMApproveGLOPReq.Visible = False

                Tb1.Enabled = False
                tbxTestNoNG.Enabled = False
                tbxCellLine.Enabled = False
                tbxLotNG.Enabled = False
                tbxKeepSample.Enabled = False
                ddlOPRemarks.Enabled = True
                ddlDesignation.Enabled = False
                ddlSetup.Enabled = False
                ddlOPPosition.Enabled = False
                ddlTestFlow.Enabled = False

                tbxBinCat.Enabled = False

                tbxStoAdY.Enabled = True
                tbxStoAdX.Enabled = True
                tbxTEX.Enabled = True
                tbxTEY.Enabled = True
                tbxPDGLX.Enabled = False
                tbxPDGLY.Enabled = False

                tbxE1.Enabled = False
                tbxE2.Enabled = False
                tbxE3.Enabled = False
                tbxE4.Enabled = False
                tbxE5.Enabled = False

                tbxNGU1.Enabled = False
                tbxNGU2.Enabled = False
                tbxNGU3.Enabled = False
                tbxNGU4.Enabled = False
                tbxNGU5.Enabled = False

                chkbin6.Enabled = False
                chkbin7.Enabled = False
                chkbin8.Enabled = False
                chkbin9.Enabled = False
                chkbin10.Enabled = False
                chkbin11.Enabled = False
                chkbin12.Enabled = False
                chkbin13.Enabled = False
                chkbin14.Enabled = False
                chkbin15.Enabled = False
                chkbin16.Enabled = False
                chkbin17.Enabled = False
                chkbin18.Enabled = False
                chkbin19.Enabled = False
                chkbin29.Enabled = False
                chkbin30.Enabled = False
                chkbin31.Enabled = False
                Me.chkbin32.Enabled = False
                chkboxDUT1.Enabled = False
                chkboxDUT2.Enabled = False
                chkboxDUT3.Enabled = False
                chkboxDUT4.Enabled = False
                chkboxDUT5.Enabled = False
                chkboxDUT6.Enabled = False
                chkboxDUT7.Enabled = False
                chkboxDUT8.Enabled = False
                chkboxDUT9.Enabled = False

                'tbxDUT1.Enabled = False
                'tbxDUT2.Enabled = False
                'tbxDUT3.Enabled = False
                'tbxDUT4.Enabled = False
                'tbxDUT5.Enabled = False
                'tbxDUT6.Enabled = False
                'tbxDUT7.Enabled = False
                'tbxDUT8.Enabled = False

                tbxBoardBox.Enabled = False

                'tbxBoxNo1.Enabled = False
                'tbxBoxNo2.Enabled = False
                'tbxBoxNo3.Enabled = False
                'tbxBoxNo4.Enabled = False
                'tbxBoxNo5.Enabled = False
                'tbxBoxNo6.Enabled = False
                'tbxBoxNo7.Enabled = False
                'tbxBoxNo8.Enabled = False

                tbxSubDUT.Enabled = False
                tbxFreq.Enabled = False

                tbxCheckedBy1.Enabled = False
                tbxPass1.Enabled = False
                tbxFail1.Enabled = False
                tbxTTL1.Enabled = False
                tbxVisual1.Enabled = False

                tbxCheckedBy2.Enabled = False
                tbxPass2.Enabled = False
                tbxFail2.Enabled = False
                tbxTTL2.Enabled = False
                tbxVisual2.Enabled = False

                rdbAQI.Enabled = False
                rdbAndon.Enabled = False
                rdbGLAndon.Enabled = True
                rdbGLAndon2.Enabled = False

                'EDS-CSP Update data rev 11/05/2021
                If Me.txtReqProc.Text = "EDS" Then

                    'EDS-CSP Update data rev 11/05/2021

                    Me.ddlFPCheck.Enabled = False
                    Me.txtProbeRngBefore.Enabled = False
                    Me.txtProbeRngAfter.Enabled = False
                    Me.txtIronPlateBefore.Enabled = False
                    Me.txtIronPlateAfter.Enabled = False
                    Me.txtEDSDutNg.Enabled = False
                    Me.txtEDSDutCount.Enabled = False
                    Me.txtStopAddX.Enabled = False
                    Me.txtStopAddY.Enabled = False
                    Me.txtStartAddX.Enabled = False
                    Me.txtStartAddY.Enabled = False

                    tbxWafer.Enabled = False

                Else

                End If

                tbxQProd1.Enabled = False
                tbxQProd2.Enabled = False
                tbxQProd3.Enabled = False
                tbxQProd4.Enabled = False
                tbxQProd5.Enabled = False
                tbxQProd6.Enabled = False
                tbxQProd7.Enabled = False
                tbxQProd8.Enabled = False
                tbxQProd9.Enabled = False
                tbxQProd10.Enabled = False
                tbxQProd11.Enabled = False
                tbxQProd12.Enabled = False
                tbxQProd13.Enabled = False
                ddGLJudgment.Enabled = False

                Me.tbxEDSCS1Pprod.Enabled = False
                Me.tbxEDSCSP1quality.Enabled = True

                Me.tbxGLJudgment.Enabled = False
                Me.tbxTEJudgment.Enabled = False

                'Additional function modification for Evidence making process 7/7/2021
                Me.btnUpload.Enabled = False
                Me.btnUpdateEMaking.Enabled = False
                Me.oFile.Enabled = False
                Me.tbxBMEvidence_Category.Enabled = True
                Me.ddlECondition.Enabled = False
                Me.ddlCN.Enabled = False
                Me.tbxBMEvidence_Desc.Enabled = False

                Me.tbxBMEvidence_Category_After.Enabled = True
                Me.ddlECondition_After.Enabled = False
                Me.ddlCN_after.Enabled = False
                Me.tbxBMEvidence_Desc_After.Enabled = False
                Me.btnUpload_After.Enabled = False

                Me.txtSetupQTY.Enabled = False
                Me.txtWIPQTY.Enabled = False
                Me.txtBOXBOARDQTY.Enabled = False

                Me.lblGLTesterQRScan.Visible = False
                Me.txtGLtoTEIQRValid.Visible = False
                Me.lblPleasescanQR.Visible = False
                Me.txtGLtoTEIQRValid.Enabled = False

                'For further testing how to lock request so that other can't access the request 8-20-2020

            Else
                'Visble/Enabled/Disabled System Tab
                'ddlECondition.Items.FindByValue("AFTER").Enabled = True ' false
                VisibleSystemTab(True, False, False, False, False, False, True, True, False, False, False, False)
                EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, False, False, False)

                cbtnPMApproveGLOPReq.Visible = False

                ModalPanel_cbtnPEApprovePMTurnover.Visible = False
                ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
                ModalPanel_cbtnPMConfirmPEDone.Visible = False
                ModalPanel_GLInvalidOPReeq.Visible = False
                ModalPanel_GLResolved.Visible = False

                ModalPanel_TEtoGL.Visible = False
                Me.cbtnReturnToPDGL.Visible = False

                'Enabled/Disabled Fields

                Me.btnPMTurnovertoPE.Visible = False
                Me.btnPMSaveData.Visible = True
                Me.btnPMEndRepair.Visible = False

                'Additional function button visible and enabled only to the TE Assigned and to other TE 2/8/2021
                If tbxCurrentPM.Text = inAccountNo Then
                    Me.btnOnHold.Visible = True
                    Me.btnPMSaveData.Visible = True
                    Me.btnUpload.Enabled = True
                    Me.btnPMEndRepair.Visible = False 'Disable this button due to it alwasy accidentally click rev 12/28/2021

                    'lblSocketPDOnHold_Date ON HOLD where set to 1 time only 6/30/2021
                    If Me.lblSocketPDOnHold_Date.Text = "" And Me.lblSocketPDOnHold_Release.Text = "" Then

                        Me.btnTEretSktPDGL.Visible = True
                    Else
                        Me.btnTEretSktPDGL.Visible = False

                    End If

                Else
                    If TEAccept = Me.inAccountNo Then
                        Me.btnPMSaveData.Visible = True
                        Me.btnOnHold.Visible = True
                        Me.btnUpload.Enabled = True
                        Me.btnPMEndRepair.Visible = False
                        Me.btnTEretSktPDGL.Visible = True
                    Else

                        Me.btnPMSaveData.Visible = False
                        Me.btnOnHold.Visible = False
                        Me.btnUpload.Enabled = False
                        Me.btnPMEndRepair.Visible = False
                        Me.btnTEretSktPDGL.Visible = False
                    End If
                End If

                'EDS-CSP Update data rev 11/05/2021
                If Me.txtReqProc.Text = "EDS" Then

                    'EDS-CSP Update data rev 11/05/2021

                    Me.ddlFPCheck.Enabled = False
                    Me.txtProbeRngBefore.Enabled = False
                    Me.txtProbeRngAfter.Enabled = False
                    Me.txtIronPlateBefore.Enabled = False
                    Me.txtIronPlateAfter.Enabled = False
                    Me.txtEDSDutNg.Enabled = False
                    Me.txtEDSDutCount.Enabled = False
                    Me.txtStopAddX.Enabled = False
                    Me.txtStopAddY.Enabled = False
                    Me.txtStartAddX.Enabled = False
                    Me.txtStartAddY.Enabled = False

                Else
                End If

                'Additional function modification for Evidence making process 7/7/2021
                'tr_Rem.Style("display") = "none"
                'tbxBMEvidence_Desc.Visible = False

                'tr_Con.Style("display") = "none"
                'ddlECondition.Visible = False

                'tr_CN.Style("display") = "none"
                'ddlCN.Visible = False

                tr_Rem.Style("display") = "content"
                tbxBMEvidence_Desc.Visible = True

                tr_Con.Style("display") = "content"
                ddlECondition.Visible = True

                tr_CN.Style("display") = "content"
                ddlCN.Visible = True

                Me.txtSetupQTY.Enabled = False
                Me.txtWIPQTY.Enabled = False
                Me.txtBOXBOARDQTY.Enabled = False

                Me.btnUpload.Enabled = False
                Me.btnUpdateEMaking.Enabled = False
                Me.oFile.Enabled = False
                Me.tbxBMEvidence_Category.Enabled = True
                Me.ddlECondition.Enabled = False
                Me.ddlCN.Enabled = False
                Me.tbxBMEvidence_Desc.Enabled = False

                Me.lblGLTesterQRScan.Visible = False
                Me.txtGLtoTEIQRValid.Visible = False
                Me.lblPleasescanQR.Visible = False
                Me.txtGLtoTEIQRValid.Enabled = False

            End If


        ElseIf Me.lblBMStatusID.Text = "4" Then
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)
            tpEvidenceMakingAfter.Visible = True
            pnlEvidenceMaking_After.Enabled = True
            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            'Me.btnGLReturntoPM.Visible = True
            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "5" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False, True)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            'Enabled/Disabled Fields


            Me.btnPMTurnovertoPE.Visible = False
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True

            'For further testing how to lock request so that other can't access the request 8-20-2020

            'ElseIf Me.lblBMStatusID.Text = "8" Then
            '    Me.cbtnPMConfirmPEDone.Visible = True
            '    Me.ModalPanel_cbtnPMConfirmPEDone.Visible = True

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "10" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True
            Me.btnTEretSktPDGL.Visible = False

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "11" Then
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            'Me.btnGLReturntoPM.Visible = True
            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False
            Me.btnTEretSktPDGL.Visible = False

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False


        ElseIf Me.lblBMStatusID.Text = "12" Then

            If Me.inAccountNo = tbxCurrentPM.Text Then
                Me.btnPMRetAcc.Visible = True
                Me.tbxAccreditorPMReply.Enabled = True
                EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, False, True, True)
            Else
                Me.tbxAccreditorPMReply.Enabled = False
                Me.btnPMRetAcc.Visible = False
                EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            End If
            tpEvidenceMakingAfter.Visible = True
            pnlEvidenceMaking_After.Enabled = True
            'temporary remove the currentTE only capable in returning the BM request to the Accreditor rev 12/4/2020
            'Me.btnPMRetAcc.Visible = True

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False

            Me.ddlAccreditorI4MID.Enabled = False
            Me.tbxAccreditorRemarks.Enabled = False
            Me.tbxSectRemarks.Enabled = False
            Me.tbxDeptManager.Enabled = False


            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.ddlAcceditorBMCategory.Enabled = False
            'Me.ddlAccBMContentID.Enabled = True
            Me.ddlAccRequestItem.Enabled = False
            Me.ddlACCBMUnitID.Enabled = False
            Me.ddlBMUnitSpciID.Enabled = False
            Me.ddlBMACCPointID.Enabled = False
            Me.ddlBMACCWorkContentID.Enabled = False
            Me.ddlBMACCCauseID.Enabled = False
            Me.ddlBMACCCauseSpeciID.Enabled = False
            Me.ddlACCPrevMeasureID.Enabled = False
            Me.ddlAcredINSPN.Enabled = False

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

            'Additional disabling function for button rev 10/22/2020
            'Me.btnUpload.Enabled = False
            'Me.btnUpdateEMaking.Enabled = False
            'Me.oFile.Enabled = False
            'Me.tbxBMEvidence_Category.Enabled = False
            'Me.ddlECondition.Enabled = False
            'Me.ddlCN.Enabled = False
            'Me.tbxBMEvidence_Desc.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False


        ElseIf Me.lblBMStatusID.Text = "4" Or Me.lblBMStatusID.Text = "8" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False

            'Enabled/Disabled Fields

            ddlMCNo.Enabled = False
            ddlOPClassification.Enabled = False
            ddlMCStatus.Enabled = False
            tbxTesterType.Enabled = False
            DDLOPBMUnitID.Enabled = False
            ddlRequestItem.Enabled = False
            tbxLOTNo.Enabled = False
            tbxDeviceName.Enabled = False
            tbxPKGName.Enabled = False
            tbxAcceptQRCode.Enabled = False
            tbxDateOfOccurrence.Enabled = False
            tbxGLConfirmOPReq.Enabled = False
            rdbAQI.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = True
            rdbGLAndon2.Enabled = True

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If


            Me.btnGLConfirmPMDone.Visible = False

            'Disabled as per sir Arman GL must request those documents from PM
            'Me.btnGLReturntoPM.Visible = True
            'Me.btnPrintPDF.Visible = True
            'Me.btnPrintEMPDF.Visible = True
            'Me.btnPrintEMExcel.Visible = True

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            btnConfirmPERepairDone.Visible = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            'Enabled/Disabled Fields

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            'Me.btnPMTurnovertoPE.visible = False
            'Me.btnPMSaveData.Visible = True
            'Me.btnPMEndRepair.Visible = True

            'Me.isNotQuality2.Enabled = True

            btnConfirmPERepairDone.Visible = False

            Me.lblGLTesterQRScan.Visible = False
            Me.txtGLtoTEIQRValid.Visible = False
            Me.lblPleasescanQR.Visible = False
            Me.txtGLtoTEIQRValid.Enabled = False

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "15" Then
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)


            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Me.btnPrintPDF.Visible = False
            Me.btnPrintExcel.Visible = False
            Me.btnPrintEMPDF.Visible = False
            Me.btnPrintEMExcel.Visible = False

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False
            Me.btnTEretSktPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False


        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            'Had to set WorkDetails for the OnHold BM for TE
            VisibleSystemTab(True, True, True, False, False, False, True, False, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False
            btnContinue.Visible = True

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        ElseIf Me.lblBMStatusID.Text = "22" Then
            'Visble/Enabled/Disabled System Tab
            'Had to set WorkDetails for the OnHold BM for TE
            VisibleSystemTab(True, True, True, False, False, False, True, False, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            Me.btnTEretSktPDGL.Visible = False
            btnContinue.Visible = True

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        Else
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False
            Me.btnTEretSktPDGL.Visible = False

            'EDS-CSP Update data rev 11/05/2021
            If Me.txtReqProc.Text = "EDS" Then

                'EDS-CSP Update data rev 11/05/2021

                Me.ddlFPCheck.Enabled = False
                Me.txtProbeRngBefore.Enabled = False
                Me.txtProbeRngAfter.Enabled = False
                Me.txtIronPlateBefore.Enabled = False
                Me.txtIronPlateAfter.Enabled = False
                Me.txtEDSDutNg.Enabled = False
                Me.txtEDSDutCount.Enabled = False
                Me.txtStopAddX.Enabled = False
                Me.txtStopAddY.Enabled = False
                Me.txtStartAddX.Enabled = False
                Me.txtStartAddY.Enabled = False

            Else
            End If

            Me.txtSetupQTY.Enabled = False
            Me.txtWIPQTY.Enabled = False
            Me.txtBOXBOARDQTY.Enabled = False

            Me.lblGLTesterQRScan.Visible = True
            Me.txtGLtoTEIQRValid.Visible = True
            Me.lblPleasescanQR.Visible = True
            Me.txtGLtoTEIQRValid.Enabled = False

        End If

    End Sub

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

    Private Sub enabledPanelsPMIncharge()
        TabContainer1.ActiveTabIndex = 13
        If Me.lblBMStatusID.Text = "0" Then
            Me.btnPMIConfirmedDone.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, True, False, False, False, False)

            'Temporary change this function due to adjustment made by the EndUser rev 5/4/2022
            'EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False, True)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False
            'Enabled/Disabled Fields


            Me.btnPMTurnovertoPE.Visible = False
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = False
            Me.btnOnHold.Visible = False

            'Temporary add this change function due to adjustment made by the EndUser rev 5/4/2022
            'If (Me.inAccountNo = "4017" And Me.inRole = "TEI") Or (Me.inAccountNo = "2739" And Me.inRole = "TEI") Or
            '   (Me.inAccountNo = "8184" And Me.inRole = "TEI") Or (Me.inAccountNo = "8318" And Me.inRole = "TEI") Then
            '    Me.txtWDSetupQty.Enabled = True
            '    Me.txtWDWIPQty.Enabled = True
            '    Me.txtWDBoxBoardQty.Enabled = True
            '    Me.GridView4.Enabled = False
            'Else
            Me.txtWDSetupQty.Enabled = False
            Me.txtWDWIPQty.Enabled = False
            Me.txtWDBoxBoardQty.Enabled = False
            Me.GridView4.Enabled = False

            ' End If

            'Temporary Disable this function due to adjustment made by the EndUser rev 5/4/2022
            'Me.btnPMTurnovertoPE.Visible = False
            'Me.btnPMSaveData.Visible = True
            'Me.btnPMEndRepair.Visible = True
            'Me.btnOnHold.Visible = True

        ElseIf Me.lblBMStatusID.Text = "11" Or Me.lblBMStatusID.Text = "32" Then

            If Me.lblBMStatusID.Text = "32" Then

                If Me.inRole = "TES" Then
                    EnabledSystemTabPanel(True, False, False, False, False, False, True, False, False, True, True, False)
                    Me.btnPMIConfirmedDone.Visible = False
                    Me.btnSMICheck.Visible = False
                    Me.btnSMIConfirm.Visible = True
                    Me.btnSMIReturnToTE.Visible = True
                    Me.btnDMIConfirm.Visible = False

                    Me.tbxAccreditorRemarks.Enabled = False
                    Me.tbxSectRemarks.Enabled = True
                    Me.tbxDeptManager.Enabled = False
                    tbxAccreditorPMReply.Enabled = False

                Else
                    EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)
                End If
            Else
                If Me.inRole = "TEI" Then
                    EnabledSystemTabPanel(True, False, False, False, False, False, True, False, False, True, True, False)
                    Me.btnSMICheck.Visible = True
                    Me.btnPMIConfirmedDone.Visible = True
                    Me.btnSMIConfirm.Visible = False
                    Me.btnSMIReturnToTE.Visible = False
                    Me.btnDMIConfirm.Visible = False

                    Me.tbxAccreditorRemarks.Enabled = True
                    Me.tbxSectRemarks.Enabled = False
                    Me.tbxDeptManager.Enabled = False
                    tbxAccreditorPMReply.Enabled = False
                Else
                    EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)
                End If

            End If

            Me.btnAccRetPM.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)

            tpEvidenceMakingAfter.Visible = True
            pnlEvidenceMaking_After.Enabled = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False
            Me.cbtnReturnToPDGL.Visible = False

            Tb1.Enabled = False
            Tb2.Enabled = False

            rdbAQI.Enabled = False
            rdbAndon.Enabled = False
            rdbGLAndon.Enabled = False
            rdbGLAndon2.Enabled = False

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True



        ElseIf Me.lblBMStatusID.Text = "12" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "13" Then
            Me.btnPMIConfirmedDone.Visible = True
            Me.btnSMICheck.Visible = True
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), False, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, True, True, False, False, True, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        ElseIf Me.lblBMStatusID.Text = "14" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)


            If Me.userData_Position.Text = "TE" Or Me.userData_Position.Text = "TEI" Or Me.userData_Position.Text = "TES" Then
                EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)
            ElseIf Me.userData_Position.Text = "TED"
                EnabledSystemTabPanel(True, False, False, False, False, False, True, False, False, True, True, False)
                Me.tbxDeptManager.Enabled = True
                Me.btnDMIConfirm.Visible = True
            Else

                tbxAccreditorRemarks.Enabled = False
                Me.btnSaveComment.Visible = True
                EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, True, False)
                ddlAccreditorI4MID.Enabled = False
                tbxAccreditorPMReply.Enabled = False
                Me.ddlAcceditorBMCategory.Enabled = False
                Me.ddlAccRequestItem.Enabled = False
                Me.ddlACCBMUnitID.Enabled = False
                Me.ddlBMUnitSpciID.Enabled = False
                Me.ddlBMACCPointID.Enabled = False
                Me.ddlBMACCWorkContentID.Enabled = False
                Me.ddlBMACCCauseID.Enabled = False
                Me.ddlBMACCCauseSpeciID.Enabled = False
                Me.ddlACCPrevMeasureID.Enabled = False
                Me.ddlAcredINSPN.Enabled = False

                If Me.userData_Position.Text = "TED" Then
                    tbxSectRemarks.Enabled = False
                    tbxDeptManager.Enabled = True

                ElseIf Me.userData_Position.Text = "TES" Then

                    tbxSectRemarks.Enabled = True
                    tbxDeptManager.Enabled = False
                Else
                    EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)
                End If
            End If

            tpEvidenceMakingAfter.Visible = True
            pnlEvidenceMaking_After.Enabled = True

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            'Additional disabling function for button rev 10/22/2020
            Me.btnUpload.Enabled = False
            Me.btnUpdateEMaking.Enabled = False
            Me.oFile.Enabled = False
            Me.tbxBMEvidence_Category.Enabled = False
            Me.ddlECondition.Enabled = False
            Me.ddlCN.Enabled = False
            Me.tbxBMEvidence_Desc.Enabled = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True


        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, True, False, False, True, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            btnContinue.Visible = True

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        Else

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.btnPMIConfirmedDone.Visible = False
            ModalPanel_GLResolved.Visible = False
            ModalPanel_TEtoGL.Visible = False

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            Me.btnPrintEMExcel.Visible = True

        End If

        'Temporary Disable this function due to adjustment made by the EndUser rev 5/4/2022

        'Me.btnPrintPDF.Visible = True
        'Me.btnPrintExcel.Visible = True
        'Me.btnPrintEMPDF.Visible = True
        'Me.btnPrintEMExcel.Visible = True

        'Me.pnlDetailOfReq.Enabled = False
    End Sub

    Private Sub enabledPanelsPEIncharge()

        If Me.lblBMStatusID.Text = "0" Then
            Me.btnPMIConfirmedDone.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "2" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = True
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPMApproveGLOPReq.Visible = True
            Me.cbtnPMApproveGLOPReq_Invalid.Visible = True


        ElseIf Me.lblBMStatusID.Text = "3" Then

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, False, True, True, False, True)

            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            'Enabled/Disabled Fields


            Me.btnPMTurnovertoPE.Visible = False
            Me.btnPMSaveData.Visible = True
            Me.btnPMEndRepair.Visible = True


        ElseIf Me.lblBMStatusID.Text = "11" Then
            Me.btnPMIConfirmedDone.Visible = True
            Me.btnSMICheck.Visible = True
            Me.btnAccRetPM.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "12" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "13" Then
            Me.btnPMIConfirmedDone.Visible = True

            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), False, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, True, False, False, False, True, True, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

        ElseIf Me.lblBMStatusID.Text = "14" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

        Else

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, True, False, False)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.btnPMIConfirmedDone.Visible = False

        End If

        Me.btnPrintPDF.Visible = True
        Me.btnPrintExcel.Visible = True
        Me.btnPrintEMPDF.Visible = True
        Me.btnPrintEMExcel.Visible = True
        Me.pnlQualityConfirmation.Enabled = False
    End Sub

    Private Sub enabledPanelsPE()
        If Me.lblBMStatusID.Text = "0" Then
            Me.cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Response.Redirect("~/TEDashBoard.aspx")
        ElseIf Me.lblBMStatusID.Text = "6" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, True, False, True, False, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = True

        ElseIf Me.lblBMStatusID.Text = "7" Then
            'Visble/ Enabled / Disabled System Tab
            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, False, True)
            EnabledSystemTabPanel(False, True, True, True, True, True, True, True, False, True, False, True)

            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False

            Me.cbtnPEApprovePMTurnover.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = True
            If Me.lblTurnover.Text = "EE" Or Me.lblTurnover.Text = "PE" Then
                Me.btnPESaveData.Visible = False
                Me.btnPEEndRepair.Visible = False
            End If

            Me.btnPETurnovertoCellcon.Visible = False
            Me.btnPETurnovertoNinshiki.Visible = False
            Me.btnChangeCurrentPE.Visible = False



        ElseIf Me.lblBMStatusID.Text = "9" Then
            Me.cbtnPEApprovePMTurnover.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = True

        ElseIf Me.lblBMStatusID.Text = "21" Then
            'Visble/Enabled/Disabled System Tab
            VisibleSystemTab(True, False, False, False, True, False, False, True, False, False, False, False)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, False, False)

            'Disabled/Enabled Modal Panels
            ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            ModalPanel_cbtnPMConfirmPEDone.Visible = False
            ModalPanel_GLInvalidOPReeq.Visible = False

            btnContinue.Visible = True


        Else

            VisibleSystemTab(True, True, True, True, True, True, True, True, If(tpTSC.Visible = True, True, False), True, True, True)
            EnabledSystemTabPanel(False, False, False, False, False, False, False, False, False, False, True, False)

            Me.btnPrintPDF.Visible = True
            Me.btnPrintExcel.Visible = True
            Me.btnPrintEMPDF.Visible = True
            btnPrintEMExcel.Visible = True
            Me.ModalPanel_cbtnPEApprovePMTurnover.Visible = False
            Me.ModalPanel_cbtnPMApproveGLOPReq_Invalid.Visible = False
            Me.ModalPanel_cbtnPMConfirmPEDone.Visible = False
            Me.ModalPanel_GLInvalidOPReeq.Visible = False
            Me.pnlQualityConfirmation.Enabled = False

            Me.btnPMIConfirmedDone.Visible = True
            Me.btnSMICheck.Visible = True
            Me.btnAccRetPM.Visible = True
        End If

        Me.pnlQualityConfirmation.Enabled = False

    End Sub

    Private Sub enabledOtherPanels()
        'Me.TabPanel7.Visible = False 'to hide tab TIME DETAILS
    End Sub

    Private Sub getMcList(vProc As String, vLoc As String, isEE As Boolean)
        Dim strcCrit = " AND b.ProcessName='" & vProc & "' AND a.MCLocation='" & vLoc & "'"
        If isEE Then
            strcCrit = " "
        End If
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("select a.MCNo,b.ProcessName from MCList a inner join Process AS b on(a.ProcessID=b.ProcessID) WHERE isActive=1 " & strcCrit & " order by a.MCNo ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlMCNo.DataSource = oCmd.ExecuteReader()
                    ddlMCNo.DataTextField = "MCNO"
                    ddlMCNo.DataValueField = "MCNO"
                    ddlMCNo.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlMCNo.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getPMCategory()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT PMCategoryID, PMCategory FROM PMCategory", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlOPClassification.DataSource = oCmd.ExecuteReader()
                    ddlOPClassification.DataTextField = "PMCategory"
                    ddlOPClassification.DataValueField = "PMCategoryID"
                    ddlOPClassification.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlOPClassification.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getPMWhy()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMWhyID, BMWhy FROM BMWhy where Process = '" & inProc & "'", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlWhy4.DataSource = oCmd.ExecuteReader()
                    ddlWhy4.DataTextField = "BMWhy"
                    ddlWhy4.DataValueField = "BMWhyID"
                    ddlWhy4.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlWhy4.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub



    Private Function getProcName(ProcID As String) As String
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr As String = "SELECT ProcessName FROM Process WHERE ProcessID=" & ProcID

        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)
        Dim procName As String = ""

        Do While emDR.Read

            procName = emDR("ProcessName").ToString

        Loop
        emDR.Close()
        Return procName
    End Function

    Private Function getMacType(bmID As String) As String
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim mSQLStr As String = "SELECT MCType FROM ViewTEData_Test WHERE bmID=" & bmID

        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)
        Dim MachineType As String = ""

        Do While emDR.Read

            MachineType = emDR("MCType").ToString

        Loop
        emDR.Close()
        Return MachineType
    End Function

    Private Function getBMWhyInfo(BMWhyID As String, retField As String) As String
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr As String = "SELECT " & retField & " FROM BMWhy WHERE BMWhyID=" & BMWhyID

        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)
        Dim retData As String = ""

        Do While emDR.Read

            retData = emDR(retField).ToString

        Loop
        emDR.Close()
        Return retData
    End Function

    Private Sub getEMInfo(bmID As String)
        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr As String = "SELECT *  FROM viewTEEMaking WHERE bmID=" & bmID

        Dim emDC As New SqlCommand(mSQLStr, oConn)
        Dim emDR As SqlDataReader = (emDC.ExecuteReader)
        Dim retData As String = ""

        Do While emDR.Read

            'rblBMEvidence_TCConfirm1.SelectedValue = emDR("BMEvidence_TCConfirm1").ToString
            'rblBMEvidence_TCConfirm2.SelectedValue = emDR("BMEvidence_TCConfirm2").ToString
            'rblBMEvidence_TCConfirm3.SelectedValue = emDR("BMEvidence_TCConfirm3").ToString

        Loop
        emDR.Close()

    End Sub

    Private Sub getAccreditorPMCategory()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT PMCategoryID, PMCategory FROM PMCategory", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlAcceditorBMCategory.DataSource = oCmd.ExecuteReader()
                    ddlAcceditorBMCategory.DataTextField = "PMCategory"
                    ddlAcceditorBMCategory.DataValueField = "PMCategoryID"
                    ddlAcceditorBMCategory.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlAcceditorBMCategory.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getPMCategory_SummaryTab()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT PMCategoryID, PMCategory FROM PMCategory", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlPMCategory.DataSource = oCmd.ExecuteReader()
                    ddlPMCategory.DataTextField = "PMCategory"
                    ddlPMCategory.DataValueField = "PMCategoryID"
                    ddlPMCategory.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlPMCategory.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMContent_SummaryTab(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMContentID, BMContent FROM TEContent ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMContentID.DataSource = oCmd.ExecuteReader()
                    ddlBMContentID.DataTextField = "BMContent"
                    ddlBMContentID.DataValueField = "BMContentID"
                    ddlBMContentID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMContentID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMContent_Accreditors(proc As String)
        'If Not Me.IsPostBack Then
        '    Using oConn As New SqlConnection(connStr)
        '        Using oCmd As New SqlCommand("SELECT BMContentID, BMContent FROM TEContent ", oConn)
        '            oCmd.CommandType = CommandType.Text
        '            oConn.Open()
        '            ddlAccBMContentID.DataSource = oCmd.ExecuteReader()
        '            ddlAccBMContentID.DataTextField = "BMContent"
        '            ddlAccBMContentID.DataValueField = "BMContentID"
        '            ddlAccBMContentID.DataBind()
        '            oConn.Close()
        '        End Using
        '    End Using
        '    ddlAccBMContentID.Items.Insert(0, New ListItem("Select", "0"))
        'End If
    End Sub

    Private Sub getBMCUnit_SummaryTab(vProc As String, MCType As String)
        If Not Me.IsPostBack Then
            Dim critMCType As String = ""

            If MCType = "" Then
                critMCType = ""
            Else
                critMCType = " AND b.TEType='" & MCType & "' "
            End If

            Dim strSQL As String
            If userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then
                strSQL = " "
            Else
                strSQL = "AND a.Process='" & vProc & "'"
            End If



            Using oConn As New SqlConnection(connStr)
                'Using oCmd As New SqlCommand("SELECT a.BMTEUnit, a.BMTEUnitID FROM BMTEUnit a inner join TEType b on(a.TETypeID=b.TETypeID) WHERE a.BMTEUnitID > 0 " & strSQL & critMCType, oConn)
                Using oCmd As New SqlCommand("SELECT a.BMTEUnit, a.BMTEUnitID FROM BMTEUnit a", oConn)
                    'Using oCmd As New SqlCommand("SELECT a.BMTEUnit, a.BMTEUnitID FROM BMTEUnit a WHERE a.TETYpe = '" & tbxTesterType.Text & "' ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMUnitID.DataSource = oCmd.ExecuteReader()
                    ddlBMUnitID.DataTextField = "BMTEUnit"
                    ddlBMUnitID.DataValueField = "BMTEUnitID"
                    ddlBMUnitID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMUnitID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCUnit_Accreditors(vProc As String, MCType As String)
        If Not Me.IsPostBack Then
            Dim critMCType As String = ""

            If MCType = "" Then
                critMCType = ""
            Else
                critMCType = "  WHERE b.TEType = '" & MCType & "' "
            End If

            Using oConn As New SqlConnection(connStr)
                'Using oCmd As New SqlCommand("SELECT a.BMTEUnit, a.BMTEUnitID FROM BMTEUnit a inner join TEType b on(a.TETypeID=b.TETypeID) WHERE a.Process='" & vProc & "' " & critMCType, oConn)
                Using oCmd As New SqlCommand("SELECT a.BMTEUnit, a.BMTEUnitID FROM BMTEUnit a", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlACCBMUnitID.DataSource = oCmd.ExecuteReader()
                    ddlACCBMUnitID.DataTextField = "BMTEUnit"
                    ddlACCBMUnitID.DataValueField = "BMTEUnitID"
                    ddlACCBMUnitID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlACCBMUnitID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCUnit_OP(vProc As String, MCType As String)
        If Not Me.IsPostBack Then
            Dim critMCType As String = ""

            If MCType = "" Then
                critMCType = ""
            Else
                critMCType = " AND b.TEType='" & MCType & "' "
            End If

            Dim strSQL As String
            If userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then
                strSQL = " "
            Else
                strSQL = " AND a.Process='" & vProc & "'"
            End If


            Using oConn As New SqlConnection(connStr)
                'Using oCmd As New SqlCommand("SELECT a.BMTEUnit, a.BMTEUnitID FROM BMTEUnit a inner join TEType b on(a.TETypeID=b.TETypeID) WHERE a.BMTEUnitID > 0  " & strSQL & critMCType, oConn)
                Using oCmd As New SqlCommand("SELECT a.BMTEUnit, a.BMTEUnitID FROM BMTEUnit a", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    DDLOPBMUnitID.DataSource = oCmd.ExecuteReader()
                    DDLOPBMUnitID.DataTextField = "BMTEUnit"
                    DDLOPBMUnitID.DataValueField = "BMTEUnitID"
                    DDLOPBMUnitID.DataBind()
                    oConn.Close()
                End Using
            End Using
            DDLOPBMUnitID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCUnitSpecific_SummaryTab(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMMCUnitSpeciID, BMMCUnitSpeci FROM BMMCUnitSpecific", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMUnitSpciID.DataSource = oCmd.ExecuteReader()
                    ddlBMUnitSpciID.DataTextField = "BMMCSpeciUnit"
                    ddlBMUnitSpciID.DataValueField = "BMMCSpeciUnitID"
                    ddlBMUnitSpciID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMUnitSpciID.Items.Insert(0, New ListItem("Select", "0"))
        End If

    End Sub

    Private Sub getBMCPoint_SummaryTab(type As String)
        Using oConn As New SqlConnection(connStr)
            'Using oCmd As New SqlCommand("SELECT BMPointID, BMPoint FROM TEPoint WHERE Process='" & vProc & "' and TEType = '" & type & "' ", oConn)
            Dim nType As String
            Dim nTypeDesc As String = ""
            Dim arrType() As String = {"1", "2", "8"}
            If Not arrType.Contains(type) Then
                nType = 0
            Else
                nType = type
            End If

            If (nType = "1") Then
                If CheckTesterTypeExistOnBMPoint(tbxTesterType.Text) Then
                    nTypeDesc = " AND TEType = '" & tbxTesterType.Text & "'"
                Else
                    nTypeDesc = " AND TEType = 'OTHERS'"
                End If
            Else
                nTypeDesc = ""
            End If

            'This is the code where combo box is adding item from the database. 6-18-2020
            Using oCmd As New SqlCommand("SELECT BMPointID, BMPoint FROM TEPoint WHERE BMTEUnitID = '" & nType & "'" & nTypeDesc, oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                ddlBMPointID.DataSource = oCmd.ExecuteReader()
                ddlBMPointID.DataTextField = "BMPoint"
                ddlBMPointID.DataValueField = "BMPointID"
                ddlBMPointID.DataBind()
                oConn.Close()
            End Using
        End Using
        ddlBMPointID.Items.Insert(0, New ListItem("Select", "0"))
    End Sub

    Private Function CheckTesterTypeExistOnBMPoint(Type As String) As Boolean
        Dim oConn As New SqlConnection(connStr)
        Dim oCmd As New SqlCommand("SELECT * FROM TEPoint WHERE TEType='" & Type & "'", oConn)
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
    End Function

    Private Sub getBMCPoint_Accreditors(vProc As String, mcType As String)

        Dim nType As String
        Dim nTypeDesc As String = ""
        Dim arrType() As String = {"1", "2", "8"}
        If Not arrType.Contains(mcType) Then
            nType = 0
        Else
            nType = mcType
        End If

        If (nType = "1") Then
            If CheckTesterTypeExistOnBMPoint(tbxTesterType.Text) Then
                nTypeDesc = " AND TEType = '" & tbxTesterType.Text & "'"
            Else
                nTypeDesc = " AND TEType = 'OTHERS'"
            End If
        Else
            nTypeDesc = ""
        End If

        Using oConn As New SqlConnection(connStr)
            'Using oCmd As New SqlCommand("SELECT BMPointID, BMPoint FROM TEPoint WHERE Process='" & vProc & "' ", oConn)
            Using oCmd As New SqlCommand("SELECT BMPointID, BMPoint FROM TEPoint where BMTEUnitID = '" & nType & "'" & nTypeDesc, oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                ddlBMACCPointID.DataSource = oCmd.ExecuteReader()
                ddlBMACCPointID.DataTextField = "BMPoint"
                ddlBMACCPointID.DataValueField = "BMPointID"
                ddlBMACCPointID.DataBind()
                oConn.Close()
            End Using
        End Using
        ddlBMACCPointID.Items.Insert(0, New ListItem("Select", "0"))
    End Sub

    Private Sub getBMWorkContent_SummaryTab(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                'Using oCmd As New SqlCommand("SELECT BMWorkContentID, BMWorkContent FROM TEWorkContent WHERE Process='" & vProc & "' ", oConn)
                Using oCmd As New SqlCommand("SELECT BMWorkContentID, BMWorkContent FROM TEWorkContent", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMWorkContentID.DataSource = oCmd.ExecuteReader()
                    ddlBMWorkContentID.DataTextField = "BMWorkContent"
                    ddlBMWorkContentID.DataValueField = "BMWorkContentID"
                    ddlBMWorkContentID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMWorkContentID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMWorkContent_Accreditors(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                'Using oCmd As New SqlCommand("SELECT BMWorkContentID, BMWorkContent FROM TEWorkContent WHERE Process='" & vProc & "' ", oConn)
                Using oCmd As New SqlCommand("SELECT BMWorkContentID, BMWorkContent FROM TEWorkContent", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMACCWorkContentID.DataSource = oCmd.ExecuteReader()
                    ddlBMACCWorkContentID.DataTextField = "BMWorkContent"
                    ddlBMACCWorkContentID.DataValueField = "BMWorkContentID"
                    ddlBMACCWorkContentID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMACCWorkContentID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCause_SummaryTab(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                'Using oCmd As New SqlCommand("SELECT BMCauseID, BMCause FROM TECause WHERE Process='" & vProc & "' ", oConn)
                Using oCmd As New SqlCommand("SELECT BMCauseID, BMCause FROM TECause ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMCauseID.DataSource = oCmd.ExecuteReader()
                    ddlBMCauseID.DataTextField = "BMCause"
                    ddlBMCauseID.DataValueField = "BMCauseID"
                    ddlBMCauseID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMCauseID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getBMCause_Accreditors(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                'Using oCmd As New SqlCommand("SELECT BMCauseID, BMCause FROM TECause WHERE Process='" & vProc & "' ", oConn)
                Using oCmd As New SqlCommand("SELECT BMCauseID, BMCause FROM TECause ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMACCCauseID.DataSource = oCmd.ExecuteReader()
                    ddlBMACCCauseID.DataTextField = "BMCause"
                    ddlBMACCCauseID.DataValueField = "BMCauseID"
                    ddlBMACCCauseID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMACCCauseID.Items.Insert(0, New ListItem("Select", "0"))
        End If
        'If Not Me.IsPostBack Then
        '    Using oConn As New SqlConnection(connStr)
        '        Using oCmd As New SqlCommand("SELECT BMWhyID, BMWhy FROM BMWhy ", oConn)
        '            oCmd.CommandType = CommandType.Text
        '            oConn.Open()
        '            ddlBMACCCauseID.DataSource = oCmd.ExecuteReader()
        '            ddlBMACCCauseID.DataTextField = "BMWhy"
        '            ddlBMACCCauseID.DataValueField = "BMWhyID"
        '            ddlBMACCCauseID.DataBind()
        '            oConn.Close()
        '        End Using
        '    End Using
        '    ddlBMACCCauseID.Items.Insert(0, New ListItem("Select", "0"))
        'End If
    End Sub

    Private Sub getBMCauseSpecific_Accreditors(proc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT BMCauseSpeciID, BMCauseSpeci FROM BMCauseSpecific", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlBMACCCauseSpeciID.DataSource = oCmd.ExecuteReader()
                    ddlBMACCCauseSpeciID.DataTextField = "BMCauseSpeci"
                    ddlBMACCCauseSpeciID.DataValueField = "BMCauseSpeciID"
                    ddlBMACCCauseSpeciID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlBMACCCauseSpeciID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getPrevMeasure_SummaryTab(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                'Using oCmd As New SqlCommand("SELECT PREVMeasureID, PREVMeasure FROM TEPREVMeasure WHERE Process='" & vProc & "' ", oConn)
                Using oCmd As New SqlCommand("SELECT PREVMeasureID, PREVMeasure FROM TEPREVMeasure ", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlPrevMeasureID.DataSource = oCmd.ExecuteReader()
                    ddlPrevMeasureID.DataTextField = "PREVMeasure"
                    ddlPrevMeasureID.DataValueField = "PREVMeasureID"
                    ddlPrevMeasureID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlPrevMeasureID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    Private Sub getPrevMeasure_Accreditors(vProc As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                'Using oCmd As New SqlCommand("SELECT PREVMeasureID, PREVMeasure FROM TEPREVMeasure WHERE Process='" & vProc & "' ", oConn)
                Using oCmd As New SqlCommand("SELECT PREVMeasureID, PREVMeasure FROM TEPREVMeasure", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlACCPrevMeasureID.DataSource = oCmd.ExecuteReader()
                    ddlACCPrevMeasureID.DataTextField = "PREVMeasure"
                    ddlACCPrevMeasureID.DataValueField = "PREVMeasureID"
                    ddlACCPrevMeasureID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlACCPrevMeasureID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    'Private Sub get4M_SummaryTab()
    '    If Not Me.IsPostBack Then
    '        Using oConn As New SqlConnection(connStr)
    '            Using oCmd As New SqlCommand("SELECT I4MID, I4M FROM I4M", oConn)
    '                oCmd.CommandType = CommandType.Text
    '                oConn.Open()
    '                ddlI4MID.DataSource = oCmd.ExecuteReader()
    '                ddlI4MID.DataTextField = "I4M"
    '                ddlI4MID.DataValueField = "I4MID"
    '                ddlI4MID.DataBind()
    '                oConn.Close()
    '            End Using
    '        End Using
    '        ddlI4MID.Items.Insert(0, New ListItem("Select", "0"))
    '    End If
    'End Sub

    Private Sub get4M_Accreditors()
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Using oCmd As New SqlCommand("SELECT I4MID, CONCAT(I4MType,'->',I4M) AS I4M FROM I4M", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddlAccreditorI4MID.DataSource = oCmd.ExecuteReader()
                    ddlAccreditorI4MID.DataTextField = "I4M"
                    ddlAccreditorI4MID.DataValueField = "I4MID"
                    ddlAccreditorI4MID.DataBind()
                    oConn.Close()
                End Using
            End Using
            ddlAccreditorI4MID.Items.Insert(0, New ListItem("Select", "0"))
        End If
    End Sub

    'Private Sub getSubProcess()
    '    If Not Me.IsPostBack Then
    '        Using oConn As New SqlConnection(connStr)
    '            Using oCmd As New SqlCommand("SELECT SubProcessID,SubProcess FROM SubProcess", oConn)
    '                oCmd.CommandType = CommandType.Text
    '                oConn.Open()
    '                ddlSubProcess.DataSource = oCmd.ExecuteReader()
    '                ddlSubProcess.DataTextField = "SubProcess"
    '                ddlSubProcess.DataValueField = "SubProcessID"
    '                ddlSubProcess.DataBind()
    '                oConn.Close()
    '            End Using
    '        End Using
    '        ddlSubProcess.Items.Insert(0, New ListItem("Select", "0"))
    '    End If
    'End Sub

    Private Sub getRequestItem(vProc As String, MCType As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)
                Dim strSQL As String
                If userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then
                    strSQL = " "
                Else
                    strSQL = " WHERE b.TEType='" & MCType & "' "
                End If
                'Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [TECase] a INNER JOIN [TEType] b on(a.TETypeID=b.TETypeID)  " & strSQL & " ORDER BY a.BMCase", oConn)
                Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [TECase] a", oConn)
                    oCmd.CommandType = CommandType.Text
                    oConn.Open()
                    ddBMCase.DataSource = oCmd.ExecuteReader()
                    ddBMCase.DataTextField = "BMCase"
                    ddBMCase.DataValueField = "BMCaseID"

                    'Temporary remove BMCase due to it cause error in the DDL rev1/28/2021
                    Try
                        ddBMCase.DataBind()
                    Catch ex As Exception
                        'ddBMCase.Items.Insert(0, New ListItem("BMCase", "BMCaseID"))
                    End Try

                    oConn.Close()
                End Using
                ddBMCase.Items.Insert(0, New ListItem("Select", "0"))
            End Using
        End If
    End Sub

    Private Sub getAccRequestItem(vProc As String, MCType As String)
        If Not Me.IsPostBack Then
            Using oConn As New SqlConnection(connStr)

                Dim strSQL As String
                If userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then
                    strSQL = " "
                Else
                    'strSQL = " WHERE b.TEType='" & MCType & "' "
                End If

                If (MCType <> "") Then
                    'Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [TECase] a INNER JOIN [TEType] b on(a.TETypeID=b.TETypeID)  " & strSQL & " ", oConn)
                    Using oCmd As New SqlCommand("SELECT BMCaseID, BMCase FROM [TECase]", oConn)
                        oCmd.CommandType = CommandType.Text
                        oConn.Open()
                        ddlAccRequestItem.DataSource = oCmd.ExecuteReader()
                        ddlAccRequestItem.DataTextField = "BMCase"
                        ddlAccRequestItem.DataValueField = "BMCaseID"
                        Try
                            ddlAccRequestItem.DataBind()
                        Catch ex As Exception
                            ddlAccRequestItem.Items.Insert(0, New ListItem("BMCase", "BMCaseID"))
                        End Try

                        oConn.Close()
                    End Using
                    ddlAccRequestItem.Items.Insert(0, New ListItem("Select", "0"))
                End If
            End Using

        End If
    End Sub

    Private Sub getFormData(recID As Integer)

        Dim SqlDataSource1 As New SqlDataSource()
        SqlDataSource1.ID = "SqlDataSource1"
        Me.Page.Controls.Add(SqlDataSource1)
        SqlDataSource1.ConnectionString = Me.connStr

        SqlDataSource1.SelectCommand = "SELECT * FROM ViewTEData_Test WHERE bmID=" & recID.ToString()

        Dim dv As DataView = DirectCast(SqlDataSource1.Select(DataSourceSelectArguments.Empty), DataView)
        For Each drv As DataRowView In dv
            'DETAILS OF REQUEST

            ddlOPClassification.SelectedValue = drv("PMCategoryID").ToString
            ddlMCNo.SelectedValue = drv("MCNo").ToString
            ddlMCStatus.SelectedValue = drv("MCStatus").ToString

            If ddlMCStatus.SelectedValue = "On-Stop" Then
                tbxQProd6.Visible = False

                ddlQJudgement14.Enabled = False
                ddlQJudgement14.BackColor = Color.LightGray
                ddlQJudgement14.SelectedIndex = 0


            Else
                tbxQProd6.Visible = True
                ddlQJudgement14.Enabled = True
                ddlQJudgement14.BackColor = Color.White
            End If

            lblPriority.Text = drv("Priority").ToString
            Dim sd As Date = drv("ShipmentDate").ToString
            tbxShipmentDate.Text = sd.ToString("yyyy-MM-dd")
            tbxTesterType.Text = drv("MCType").ToString
            DDLOPBMUnitID.SelectedValue = drv("OPBMUnitID").ToString
            ddBMCase.SelectedValue = drv("BMCaseID").ToString
            tbxLOTNo.Text = drv("LOTNo").ToString
            tbxPKGName.Text = drv("PkgName").ToString
            tbxDeviceName.Text = drv("DeviceName").ToString
            tbxDateOfOccurrence.Text = drv("OccurrenceDate").ToString
            tbxGLConfirmOPReq.Text = drv("GLConfirmOPReqDate").ToString
            rdbAQI.SelectedValue = drv("AQI").ToString
            rdbAndon.SelectedValue = drv("Andon").ToString
            rdbGLAndon.SelectedValue = drv("GLAndon").ToString
            rdbGLAndon2.SelectedValue = drv("GLAndon2").ToString
            lblBMStatusID.Text = drv("BMStatusID").ToString
            lblbmID.Text = drv("bmID").ToString
            ddlPMCategory.SelectedValue = drv("BMCategoryID").ToString
            lblTurnover.Text = drv("Turnover").ToString

            'add in formload the OSProgram and FTProgram 6-18-2020
            tbxOSTester.Text = drv("OSProgram").ToString
            tbxFTProgram.Text = drv("FTProgram").ToString

            'add this data for EDS-CSP Filtering request process rev 11/05/2021
            Me.txtReqProc.Text = drv("Process").ToString

            tbxCellLine.Text = drv("CellLine").ToString
            tbxTesterNo.Text = drv("TesterNo").ToString
            tbxTestNoNG.Text = drv("TestNoNG").ToString
            tbxLotNG.Text = drv("LotNG").ToString
            tbxKeepSample.Text = drv("KeepSample").ToString
            ddlOPRemarks.SelectedValue = drv("OPRemarks").ToString
            ddlDesignation.SelectedValue = drv("Designation").ToString
            ddlSetup.SelectedValue = drv("Setup").ToString
            tbxOPOthers.Text = drv("OPOthers").ToString
            ddlOPPosition.SelectedValue = drv("OPPosition").ToString
            ddlTestFlow.SelectedValue = drv("TestFlow").ToString

            setDUT(drv("DUT").ToString)
            setBoxNo(drv("BoxNo").ToString)
            setBinCat(drv("BinCat").ToString)
            'Temporary remove due to adjustment made in the BinCat 6/21/2021
            'tbxBinCat.Text = drv("BinCat").ToString

            tbxSubDUT.Text = drv("SubDUT").ToString
            tbxFreq.Text = drv("Freq").ToString
            tbxPDSign2.Text = drv("GLRepairConfirmationBy").ToString

            'Details on the one who are GL Approved request 8-19-2020
            tbxPDSign1.Text = drv("PDSign1").ToString

            'Details on CWC were the one assign in accepting the request 7-28-2020
            tbxTESign.Text = drv("RepairedByStart").ToString


            'Checking of the SOCKETPD ON Hold request 6-29-2021
            lblSocketPDOnHold_Date.Text = drv("SKCTPDOnHoldDate").ToString()
            lblSocketPDOnHold_Release.Text = drv("SKCTPDReleaseDate").ToString()

            'This will handle old record that don't have SocketPDtime value but they need to open the BM history request so 
            'this could trigger and let the value save to it's record. 7-5-2021
            lblTotalSocketPDtime.Text = drv("TotalSKCTPDtime").ToString()
            If lblBMStatusID.Text = "14" And lblTotalSocketPDtime.Text = "" Then
                SetSocketPDvalue()
            End If
            '==============================================================================================================

            SetItemTotalQTYData(drv("ItemTotalQTYData").ToString())
            SetExternalAccessoriesData(drv("ExternalAccessoriesData").ToString())

            'DETAILS OF PM
            Me.tbxWhy1.Text = drv("Why1").ToString
            Me.tbxWhy2.Text = drv("Why2").ToString
            Me.tbxWhy3.Text = drv("Why3").ToString

            If String.IsNullOrWhiteSpace(drv("Why5").ToString) Then
                Me.tbxWhy5.Text = ""
            Else
                Me.tbxWhy5.Text = drv("Why5").ToString
            End If


            Me.ddlWhy4.SelectedValue = drv("Why4").ToString
            txt4M_PM.Text = Me.getBMWhyInfo(ddlWhy4.SelectedValue, "BM4M")
            tbxSummaryBMWhy.Text = ddlWhy4.SelectedItem.Text

            ddlMittomonaiClaim.SelectedValue = drv("MittomonaiClaim").ToString
            Me.tbxTEReceived.Text = drv("PMConfirmGLOPReqDate").ToString
            Me.tbxDropICCheck.Text = drv("DropICCheck").ToString
            Me.tbxDropICTreatedBy.Text = drv("DropICTreatedBy").ToString
            Me.tbxReqTestNoNG.Text = drv("ReqTestNoNG").ToString
            Me.tbxLotSampleNG1.Text = drv("LotSampleNG").ToString
            Me.tbxLotSampleUntested1.Text = drv("LotSampleUntested").ToString
            Me.tbxLotSampleUntested1.Text = drv("LotSampleTTL").ToString

            Me.tbxStoAdX.Text = drv("StopAddressX").ToString
            Me.tbxStoAdY.Text = drv("StopAddressY").ToString
            Me.tbxTEX.Text = drv("TEX").ToString
            Me.tbxTEY.Text = drv("TEY").ToString
            Me.tbxPDGLX.Text = drv("PDGLX").ToString
            Me.tbxPDGLY.Text = drv("PDGLY").ToString

            tbxWafer.Text = drv("DORWaferNo").ToString

            Me.tbxWaferMapA.Text = drv("WaferMapAnswer").ToString
            Me.tbxWaferMapNOD.Text = drv("WaferMapNOD").ToString

            If tbxLotSampleUntested1.Text <> "" Then
                txtCT12.Text = "1"
            Else
                txtCT12.Text = ""
            End If

            'Temporary Disable this due to changes made to the Details of Request 4/18/2022
            'Me.tbxLotSampleConfirmation1.Text = drv("TESign").ToString
            'Me.tbxLotSampleConfirmation2.Text = drv("TESign").ToString
            'Me.tbxLotSampleConfirmation3.Text = drv("TESign").ToString
            'Me.tbxLotSampleConfirmation4.Text = drv("TESign").ToString
            'Me.tbxLotSampleConfirmation5.Text = drv("TESign").ToString

            SetUntestedSample(drv("UntestedSample").ToString())

            Me.tbxPMUnknown.Text = drv("PMUnknown").ToString
            SetCheckItemData(drv("CheckItemData").ToString())
            SetAdjustedRecordData(drv("AdjustedRecordData").ToString())
            Set4MData(drv("FourMData").ToString())

            Me.ddl4m.SelectedValue = drv("FourM").ToString

            If drv("FourM").ToString = "1" Then

                'ddCauseOptions.Items.Insert(0, "OP")
                'ddCauseOptions.Items.Insert(1, "TE")
                'ddCauseOptions.Items.Insert(2, "OTHER")
                ddCauseOptions.Items.Add("OP")
                ddCauseOptions.Items.Add("TE")
                ddCauseOptions.Items.Add("OTHER")


            ElseIf drv("FourM").ToString = "2" Then
                'ddCauseOptions.Items.Insert(0, "TESTER")
                'ddCauseOptions.Items.Insert(1, "BOX")
                'ddCauseOptions.Items.Insert(2, "OTHER")

                ddCauseOptions.Items.Add("TESTER")
                ddCauseOptions.Items.Add("BOX")
                ddCauseOptions.Items.Add("OTHER")


            ElseIf drv("FourM").ToString = "3" Then
                ddCauseOptions.Items.Add("FORCE")
                ddCauseOptions.Items.Add("NATURAL")
                ddCauseOptions.Items.Add("ELECTRICAL")

                'ddCauseOptions.Items.Insert(0, "FORCE")
                'ddCauseOptions.Items.Insert(1, "NATURAL")
                'ddCauseOptions.Items.Insert(2, "ELECTRICAL")

            ElseIf drv("FourM").ToString = "4" Then

                'ddCauseOptions.Items.Insert(0, "STANDARD")
                'ddCauseOptions.Items.Insert(1, "PREVENTION")
                'ddCauseOptions.Items.Insert(2, "OTHER")


                ddCauseOptions.Items.Add("STANDARD")
                ddCauseOptions.Items.Add("PREVENTION")
                ddCauseOptions.Items.Add("OTHER")

            End If

            ddCauseOptions.SelectedValue = tbx4MCause1.Text
            ddPrevOptions.SelectedValue = tbx4MPrev1.Text

            'Treatment and Countermeasure
            Me.tbxTreatment1.Text = drv("Treatment1").ToString
            If Me.tbxTreatment1.Text = "" Then
                Me.tbxTreatment1.Enabled = True
            Else
                Me.tbxTreatment1.Enabled = False
            End If
            Me.tbxTreatment2.Text = drv("Treatment2").ToString
            If Me.tbxTreatment2.Text = "" Then
                Me.tbxTreatment2.Enabled = True
            Else
                Me.tbxTreatment2.Enabled = False
            End If
            Me.tbxTreatment3.Text = drv("Treatment3").ToString
            If Me.tbxTreatment3.Text = "" Then
                Me.tbxTreatment3.Enabled = True
            Else
                Me.tbxTreatment3.Enabled = False
            End If
            Me.tbxTreatment4.Text = drv("Treatment4").ToString
            If Me.tbxTreatment4.Text = "" Then
                Me.tbxTreatment4.Enabled = True
            Else
                Me.tbxTreatment4.Enabled = False
            End If
            Me.tbxTreatment5.Text = drv("Treatment5").ToString
            If Me.tbxTreatment5.Text = "" Then
                Me.tbxTreatment5.Enabled = True
            Else
                Me.tbxTreatment5.Enabled = False
            End If
            Me.tbxTreatment6.Text = drv("Treatment6").ToString
            If Me.tbxTreatment6.Text = "" Then
                Me.tbxTreatment6.Enabled = True
            Else
                Me.tbxTreatment6.Enabled = False
            End If
            Me.tbxTreatment7.Text = drv("Treatment7").ToString
            If Me.tbxTreatment7.Text = "" Then
                Me.tbxTreatment7.Enabled = True
            Else
                Me.tbxTreatment7.Enabled = False
            End If
            Me.tbxTreatment8.Text = drv("Treatment8").ToString
            If Me.tbxTreatment8.Text = "" Then
                Me.tbxTreatment8.Enabled = True
            Else
                Me.tbxTreatment8.Enabled = False
            End If
            Me.tbxTreatment9.Text = drv("Treatment9").ToString
            If Me.tbxTreatment9.Text = "" Then
                Me.tbxTreatment9.Enabled = True
            Else
                Me.tbxTreatment9.Enabled = False
            End If
            Me.tbxTreatment10.Text = drv("Treatment10").ToString
            If Me.tbxTreatment10.Text = "" Then
                Me.tbxTreatment10.Enabled = True
            Else
                Me.tbxTreatment10.Enabled = False
            End If

            'Work Details
            tbxE4.Text = drv("TESign").ToString
            setDataHandlerCounter(drv("DataHandlerCounter").ToString)

            Me.tbxWD1.Text = drv("WD1").ToString
            Me.tbxWD2.Text = drv("WD2").ToString
            Me.tbxWD3.Text = drv("WD3").ToString
            Me.tbxWD4.Text = drv("WD4").ToString
            Me.tbxWD5.Text = drv("WD5").ToString
            Me.tbxWD6.Text = drv("WD6").ToString
            Me.tbxWD7.Text = drv("WD7").ToString
            Me.tbxWD8.Text = drv("WD8").ToString
            Me.tbxWD9.Text = drv("WD9").ToString
            Me.tbxWD10.Text = drv("WD10").ToString

            'Additional Field on Work Details Time Start 7/1/2021
            'Additional Changes in Work Details that can input manual Date and Time 8/10/2021
            Datetimeload(Me.tbxWDate1, Me.tbxTime1, drv("WDate1").ToString)
            Datetimeload(Me.tbxWDate2, Me.tbxTime2, drv("WDate2").ToString)
            Datetimeload(Me.tbxWDate3, Me.tbxTime3, drv("WDate3").ToString)
            Datetimeload(Me.tbxWDate4, Me.tbxTime4, drv("WDate4").ToString)
            Datetimeload(Me.tbxWDate5, Me.tbxTime5, drv("WDate5").ToString)
            Datetimeload(Me.tbxWDate6, Me.tbxTime6, drv("WDate6").ToString)
            Datetimeload(Me.tbxWDate7, Me.tbxTime7, drv("WDate7").ToString)
            Datetimeload(Me.tbxWDate8, Me.tbxTime8, drv("WDate8").ToString)
            Datetimeload(Me.tbxWDate9, Me.tbxTime9, drv("WDate9").ToString)
            Datetimeload(Me.tbxWDate10, Me.tbxTime10, drv("WDate10").ToString)

            'Additional Field on Work Details ENd Time 7/1/2021
            'Additional Changes in Work Details that can input manual Date and Time 8/10/2021

            Datetimeload(Me.tbxDate1End, Me.tbxTime1End, drv("WDDate1End").ToString)
            Datetimeload(Me.tbxDate2End, Me.tbxTime2End, drv("WDDate2End").ToString)
            Datetimeload(Me.tbxDate3End, Me.tbxTime3End, drv("WDDate3End").ToString)
            Datetimeload(Me.tbxDate4End, Me.tbxTime4End, drv("WDDate4End").ToString)
            Datetimeload(Me.tbxDate5End, Me.tbxTime5End, drv("WDDate5End").ToString)
            Datetimeload(Me.tbxDate6End, Me.tbxTime6End, drv("WDDate6End").ToString)
            Datetimeload(Me.tbxDate7End, Me.tbxTime7End, drv("WDDate7End").ToString)
            Datetimeload(Me.tbxDate8End, Me.tbxTime8End, drv("WDDate8End").ToString)
            Datetimeload(Me.tbxDate9End, Me.tbxTime9End, drv("WDDate9End").ToString)
            Datetimeload(Me.tbxDate10End, Me.tbxTime10End, drv("WDDate10End").ToString)

            DateTimeEnable()
            UpdateRFVStatus()

            'For checking the Work Details ENd Time 6/30/2021
            'Me.tbx1DateEnd.Text = IIf(tbxWD1.Text <> "" And tbxDate1End.Text = "", "", "1")
            'Me.tbx2DateEnd.Text = IIf(tbxWD2.Text <> "" And tbxDate2End.Text = "", "", "1")
            'Me.tbx3DateEnd.Text = IIf(tbxWD3.Text <> "" And tbxDate3End.Text = "", "", "1")
            'Me.tbx4DateEnd.Text = IIf(tbxWD4.Text <> "" And tbxDate4End.Text = "", "", "1")
            'Me.tbx5DateEnd.Text = IIf(tbxWD5.Text <> "" And tbxDate5End.Text = "", "", "1")
            'Me.tbx6DateEnd.Text = IIf(tbxWD6.Text <> "" And tbxDate6End.Text = "", "", "1")
            'Me.tbx7DateEnd.Text = IIf(tbxWD7.Text <> "" And tbxDate7End.Text = "", "", "1")
            'Me.tbx8DateEnd.Text = IIf(tbxWD8.Text <> "" And tbxDate8End.Text = "", "", "1")
            'Me.tbx9DateEnd.Text = IIf(tbxWD9.Text <> "" And tbxDate9End.Text = "", "", "1")
            'Me.tbx10DateEnd.Text = IIf(tbxWD10.Text <> "" And tbxDate10End.Text = "", "", "1")


            'After checking the require then had to check the enabled button 7/1/2021
            'WorkDetailsButtonEnable()

            Me.tbxWAcc1.Text = drv("WAcc1").ToString
            Me.tbxWAcc2.Text = drv("WAcc2").ToString
            Me.tbxWAcc3.Text = drv("WAcc3").ToString
            Me.tbxWAcc4.Text = drv("WAcc4").ToString
            Me.tbxWAcc5.Text = drv("WAcc5").ToString
            Me.tbxWAcc6.Text = drv("WAcc6").ToString
            Me.tbxWAcc7.Text = drv("WAcc7").ToString
            Me.tbxWAcc8.Text = drv("WAcc8").ToString
            Me.tbxWAcc9.Text = drv("WAcc9").ToString
            Me.tbxWAcc10.Text = drv("WAcc10").ToString

            'EDS-CSP Update data rev 11/05/2021

            Me.ddlFPCheck.Text = drv("FPCheck").ToString
            Me.txtProbeRngBefore.Text = drv("ProbeRingBefore").ToString
            Me.txtProbeRngAfter.Text = drv("ProbeRingAfter").ToString
            Me.txtIronPlateBefore.Text = drv("IronPlateBefore").ToString
            Me.txtIronPlateAfter.Text = drv("IronPlateAfter").ToString
            Me.txtEDSDutNg.Text = drv("EDSTotalDutNG").ToString
            Me.txtEDSDutCount.Text = drv("EDSTotalDutCOUNT").ToString
            Me.txtStopAddX.Text = drv("StopAddAxisX").ToString
            Me.txtStopAddY.Text = drv("StopAddAxisY").ToString
            Me.txtStartAddX.Text = drv("StartAddAxisX").ToString
            Me.txtStartAddY.Text = drv("StartAddAxisY").ToString
            Me.txtOverDriveBefore.Text = drv("OverDriveBefore").ToString
            Me.txtOverDriveAFter.Text = drv("OverDriveAFter").ToString
            Me.tbxEDSCSP1quality.SelectedValue = drv("EDSCSP1quality").ToString
            Me.tbxEDSCS1Pprod.SelectedValue = drv("EDSCS1Pprod").ToString

            'Additional Data for the Work Details rev 11/09/2021

            If drv("WDSetupQty").ToString = "" Then
                Me.txtWDSetupQty.Text = "1"
            Else
                Me.txtWDSetupQty.Text = drv("WDSetupQty").ToString
            End If

            If drv("WDWIPQty").ToString = "" Then
                Me.txtWDWIPQty.Text = "1"
            Else
                Me.txtWDWIPQty.Text = drv("WDWIPQty").ToString
            End If

            If drv("WDBoxBoardQty").ToString = "" Then
                Me.txtWDBoxBoardQty.Text = "1"
            Else
                Me.txtWDBoxBoardQty.Text = drv("WDBoxBoardQty").ToString
            End If


            Me.txtSetupQTY.Text = Me.txtWDSetupQty.Text
            Me.txtWIPQTY.Text = Me.txtWDWIPQty.Text
            Me.txtBOXBOARDQTY.Text = Me.txtWDBoxBoardQty.Text

            'Change Parts
            Me.tbxChangePartsName1.Text = drv("ChangePartsName1").ToString
            Me.tbxChangePartsName2.Text = drv("ChangePartsName2").ToString
            Me.tbxChangePartsName3.Text = drv("ChangePartsName3").ToString
            Me.tbxChangePartsName4.Text = drv("ChangePartsName4").ToString
            Me.tbxChangePartsName5.Text = drv("ChangePartsName5").ToString
            Me.tbxChangePartsType1.Text = drv("ChangePartsType1").ToString
            Me.tbxChangePartsType2.Text = drv("ChangePartsType2").ToString
            Me.tbxChangePartsType3.Text = drv("ChangePartsType3").ToString
            Me.tbxChangePartsType4.Text = drv("ChangePartsType4").ToString
            Me.tbxChangePartsType5.Text = drv("ChangePartsType5").ToString

            Me.tbxChangePartsQty1.Text = drv("ChangePartsQty1").ToString
            Me.tbxChangePartsQty2.Text = drv("ChangePartsQty2").ToString
            Me.tbxChangePartsQty3.Text = drv("ChangePartsQty3").ToString
            Me.tbxChangePartsQty4.Text = drv("ChangePartsQty4").ToString
            Me.tbxChangePartsQty5.Text = drv("ChangePartsQty5").ToString

            Me.rblChangePartsNewReworked1.SelectedValue = If(drv("ChangePartsName1").ToString IsNot "", drv("ChangePartsNewReworked1").ToString, "0")
            Me.rblChangePartsNewReworked2.SelectedValue = If(drv("ChangePartsName2").ToString IsNot "", drv("ChangePartsNewReworked2").ToString, "0")
            Me.rblChangePartsNewReworked3.SelectedValue = If(drv("ChangePartsName3").ToString IsNot "", drv("ChangePartsNewReworked3").ToString, "0")
            Me.rblChangePartsNewReworked4.SelectedValue = If(drv("ChangePartsName4").ToString IsNot "", drv("ChangePartsNewReworked4").ToString, "0")
            Me.rblChangePartsNewReworked5.SelectedValue = If(drv("ChangePartsName5").ToString IsNot "", drv("ChangePartsNewReworked5").ToString, "0")

            Me.rblChangePartsInsNewReworked1.SelectedValue = If(drv("ChangePartsName1").ToString IsNot "", drv("ChangePartsInsNewReworked1").ToString, "0")
            Me.rblChangePartsInsNewReworked2.SelectedValue = If(drv("ChangePartsName2").ToString IsNot "", drv("ChangePartsInsNewReworked2").ToString, "0")
            Me.rblChangePartsInsNewReworked3.SelectedValue = If(drv("ChangePartsName3").ToString IsNot "", drv("ChangePartsInsNewReworked3").ToString, "0")
            Me.rblChangePartsInsNewReworked4.SelectedValue = If(drv("ChangePartsName4").ToString IsNot "", drv("ChangePartsInsNewReworked4").ToString, "0")
            Me.rblChangePartsInsNewReworked5.SelectedValue = If(drv("ChangePartsName5").ToString IsNot "", drv("ChangePartsInsNewReworked5").ToString, "0")

            Me.tbxChangePartsDate1.Text = If(drv("ChangePartsDate1").ToString = "", String.Empty, CDate(drv("ChangePartsDate1").ToString).ToShortDateString)
            Me.tbxChangePartsDate2.Text = If(drv("ChangePartsDate2").ToString = "", String.Empty, CDate(drv("ChangePartsDate2").ToString).ToShortDateString)
            Me.tbxChangePartsDate3.Text = If(drv("ChangePartsDate3").ToString = "", String.Empty, CDate(drv("ChangePartsDate3").ToString).ToShortDateString)
            Me.tbxChangePartsDate4.Text = If(drv("ChangePartsDate4").ToString = "", String.Empty, CDate(drv("ChangePartsDate4").ToString).ToShortDateString)
            Me.tbxChangePartsDate5.Text = If(drv("ChangePartsDate5").ToString = "", String.Empty, CDate(drv("ChangePartsDate5").ToString).ToShortDateString)

            Me.tbxChangePartsMonths1.Text = drv("ChangePartsMonthDay1").ToString
            Me.tbxChangePartsMonths2.Text = drv("ChangePartsMonthDay2").ToString
            Me.tbxChangePartsMonths3.Text = drv("ChangePartsMonthDay3").ToString
            Me.tbxChangePartsMonths4.Text = drv("ChangePartsMonthDay4").ToString
            Me.tbxChangePartsMonths5.Text = drv("ChangePartsMonthDay5").ToString

            'Quality Confirmation
            SetQualityCheckData(drv("QualityCheckData").ToString())
            SetQualityCheckData_QC(drv("QcJudgement").ToString())
            Me.tbxLotSlipvsOIS.Text = drv("LotSlipvsOIS").ToString
            Me.tbxLoadOIS.Text = drv("LoadOIS").ToString
            Me.tbxLoadTestFlow.Text = drv("LoadTestFlow").ToString
            Me.tbxFTADisk.Text = drv("FTADisk").ToString
            Me.tbxExternalAccessories.Text = drv("ExternalAccessories").ToString
            Me.tbxExternalAccessories_B.Text = drv("ExternalAccessories_B").ToString
            Me.tbxLastTestNoCheck.Text = drv("LastTestNoCheck").ToString
            Me.tbxDropICCheckAfterWork.Text = drv("DropICCheckAfterWork").ToString
            Me.tbxDropICCheckBy.Text = drv("DropICCheckBy").ToString
            Me.tbxBoxChangedfrom.Text = drv("BoxChangedfrom").ToString
            Me.tbxBoxChangedTo.Text = drv("BoxChangedTo").ToString
            Me.tbxTesterChangeFrom.Text = drv("TesterChangeFrom").ToString
            Me.tbxTesterChangeTo.Text = drv("TesterChangeTo").ToString
            Me.ddlQItemsNoIC.Text = drv("QItemsNoIC").ToString
            Me.ddlQItemsYN1.SelectedValue = drv("QItemsYN1").ToString
            Me.ddlQItemsYN2.SelectedValue = drv("QItemsYN2").ToString
            Me.ddlQItemsYN3.SelectedValue = drv("QItemsYN3").ToString
            Me.ddlQItemsYN4.SelectedValue = drv("QItemsYN4").ToString
            Me.ddlQItemsYN5.SelectedValue = drv("QItemsYN5").ToString
            Me.ddProbe.SelectedValue = drv("Probe").ToString
            Me.txtProbeCheckBy.Text = drv("ProbeGL").ToString
            Me.tbxQAction.Text = drv("QAction").ToString()

            'The last 2 additional value in the Quality Combo Box rev 10/15/2020
            Me.ddTEJudgment.SelectedValue = drv("d_TEJudgment").ToString
            If Me.ddTEJudgment.SelectedValue <> "0" Then
                tbxTEJudgment.Text = drv("CurrentTE").ToString
            End If


            Me.ddGLJudgment.SelectedValue = drv("d_GLJudgment").ToString
            If Me.ddGLJudgment.SelectedValue <> "0" Then
                tbxGLJudgment.Text = drv("GLConfirmOPReqBy").ToString
            End If

            'Change value from PMConfirmGLOPReqBy to CurrentTE  rev 10/19/2020
            Me.tbxCurrentPM.Text = drv("CurrentTE").ToString
            TEAccept = drv("CurrentTE").ToString 'Additional Current te option for the EnableTEpanels 1/18/2022


            If drv("BMCategoryID").ToString() <> "0" Then
                Me.ddlPMCategory.SelectedValue = drv("BMCategoryID").ToString()
            End If

            Me.tbxBMCase.Text = drv("BMCase").ToString
            Me.rdbPMAndon.SelectedValue = drv("PMAndon").ToString

            Me.ddlBMContentID.SelectedValue = drv("BMContentID").ToString
            'If drv("BMUnitID").ToString = "0" Then
            'Me.ddlBMUnitID.SelectedValue = drv("OPBMUnitID").ToString
            'Else
            Me.ddlBMUnitID.SelectedValue = drv("BMUnitID").ToString
            If drv("BMUnitID").ToString() <> "0" Then
                getBMCPoint_SummaryTab(drv("BMUnitID").ToString)
            End If

            'End If
            Me.ddlBMPointID.SelectedValue = drv("BMPointID").ToString
            Me.ddlBMWorkContentID.SelectedValue = drv("BMWorkContentID").ToString
            Me.ddlBMCauseID.SelectedValue = drv("BMCauseID").ToString
            Me.ddlPrevMeasureID.SelectedValue = drv("PrevMeasureID").ToString
            Me.ddlPMRemarks.SelectedValue = drv("PMRemarks").ToString

            'Machine history
            LoadBMList(drv("MCNo").ToString)

            'Accreditor
            lblLOTNo.Text = drv("LOTNO").ToString
            lblDeviceName.Text = drv("DeviceName").ToString
            lblPkgName.Text = drv("PkgName").ToString
            lblMCNo.Text = drv("MCNo").ToString
            lblOccurrenceDate.Text = drv("OccurrenceDate").ToString
            lblRequestedBy.Text = drv("RequestedBy").ToString
            lblMCLocation.Text = drv("MCLocation").ToString
            lblMCType.Text = drv("MCType").ToString
            ddl4m.SelectedValue = drv("FourM").ToString
            ddlAccreditorI4MID.SelectedValue = drv("FourM").ToString

            If drv("EndBMBy").ToString = "" Then
                lblAccreditor.Text = drv("AccreditorReturnToPMBy").ToString
            Else
                lblAccreditor.Text = drv("EndBMBy").ToString
            End If

            'lblAccreditor.Text = drv("EndBMBy").ToString
            'tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlWhy4.SelectedValue, "BM4M")

            If drv("AccreditorRemarks").ToString <> "" Then
                tbxAccreditorRemarks.Text = drv("AccreditorRemarks").ToString



            Else
                tbxAccreditorRemarks.Text = drv("AccreditorRemarks_Max").ToString
            End If


            tbxAccBy.Text = drv("AccreCommentBy").ToString
            tbxAccDate.Text = drv("AccreCommentDate").ToString

            tbxAccreditorPMReply.Text = drv("AccreditorPMReply").ToString
            tbxTEBy.Text = drv("PMReturnToAccreditorBy").ToString
            tbxTEDate.Text = drv("PMReturnToAccreditorDate").ToString

            tbxSectRemarks.Text = drv("SectionRemarks").ToString
            tbxDeptManager.Text = drv("DeptManRemarks").ToString


            If tbxSectRemarks.Text <> "" Then
                tbxSectBy.Text = drv("SectCommentBy").ToString
                tbxSectDate.Text = drv("SectCommentDate").ToString
            End If

            If tbxDeptManager.Text <> "" Then
                tbxDeptBy.Text = drv("DeptCommentBy").ToString
                tbxDeptDate.Text = drv("DeptCommentDate").ToString
            End If







            'If drv("BMStatusID").ToString = "1" Then
            If drv("TEtoGLReturnBy").ToString <> "" Then
                lblReturntoPDRemarks.Text = drv("TEtoGLRemarks").ToString
                lblReturntoPDRemarks.Visible = True

                lblTEtoGLReturnBy.Text = drv("TEtoGLReturnBy").ToString
                lblTEtoGLReturnBy.Visible = True

                lblTEtoGLDate.Text = drv("TEtoGLReturnDate").ToString
                lblTEtoGLDate.Visible = True
            Else
                lblReturntoPDRemarks.Visible = False
                lblTEtoGLReturnBy.Visible = False
                lblTEtoGLDate.Visible = False
            End If
            ' End If

            If drv("BMStatusID").ToString = "30" Then
                If drv("GLConfirmOPReqReason").ToString <> "" Then
                    lblInvalidRemarks.Text = drv("GLConfirmOPReqReason").ToString
                    lblInvalidValidatedBy.Text = drv("GLConfirmOPReqBy").ToString
                    lblInvalidDate.Text = drv("GLConfirmOPReqDate").ToString
                End If
                If drv("PMConfirmGLOPReason").ToString <> "" Then
                    lblInvalidRemarks.Text = drv("PMConfirmGLOPReason").ToString
                    lblInvalidValidatedBy.Text = drv("PMConfirmGLOPReqBy").ToString
                    lblInvalidDate.Text = drv("PMConfirmGLOPReqDate").ToString
                End If

            End If
            'Evidence Making
            LoadEvidenceMaking(drv("bmID").ToString)
            LoadEvidenceMaking_After(drv("bmID").ToString)
            Me.LoadEvidenceData(drv("bmID").ToString)
            LoadEvidenceTeleko(drv("bmID").ToString)
            'If isOCAPExist(drv("BMCaseID").ToString) = True Then
            '    'OCAP
            '    LoadOCAP(drv("BMCaseID").ToString)
            '    Me.tpOcap.Visible = True

            '    SetOCAPData(drv("OCAPData").ToString)

            'Else
            '    Me.tpOcap.Visible = False
            'End If
            If drv("OCAPData").ToString() <> "" Or drv("OCAPData").ToString() <> Nothing Then
                SetOCAPData(drv("OCAPData").ToString, drv("BMStatusID").ToString())
            End If


            If isTSCExist(drv("BMCaseID").ToString) = True Then
                LoadTSC(drv("BMCaseID").ToString)
                tpTSC.Visible = True

                If Not drv("TSCData").ToString() = "" Then
                    SetTSCData(drv("TSCData").ToString)
                End If
            Else
                tpTSC.Visible = False
            End If

            If drv("BMStatusID").ToString = "14" Then
                Me.ddlAcceditorBMCategory.SelectedValue = drv("AcredPMCategoryID").ToString
                Me.tbxAccreditorBMCategory.Text = Me.ddlPMCategory.SelectedItem.Text
                'Me.ddlAccBMContentID.SelectedValue = drv("AcredBMContentID").ToString
                'Me.tbxAccBMContentID.Text = Me.ddlBMContentID.SelectedItem.Text
                Me.ddlAccRequestItem.SelectedValue = drv("AcredBMCaseID").ToString
                Me.tbxAccRequestItem.Text = Me.ddBMCase.SelectedItem.Text
                Me.ddlACCBMUnitID.SelectedValue = drv("AcredBMMCUnitID").ToString
                If drv("AcredBMMCUnitID").ToString <> "0" Then
                    getBMCPoint_Accreditors("", drv("AcredBMMCUnitID").ToString)
                End If

                Me.tbxACCBMUnitID.Text = Me.ddlBMUnitID.SelectedItem.Text
                Me.ddlBMUnitSpciID.SelectedValue = drv("AcredBMMCUnitSpeciID").ToString
                Me.tbxBMUnitSpciID.Text = "N/A"
                Me.ddlBMACCPointID.SelectedValue = drv("AcredBMPointID").ToString
                Me.tbxBMACCPointID.Text = Me.ddlBMPointID.SelectedItem.Text
                Me.ddlBMACCWorkContentID.SelectedValue = drv("AcredBMWorkContentID").ToString
                Me.tbxBMACCWorkContentID.Text = Me.ddlBMWorkContentID.SelectedItem.Text
                Me.ddlBMACCCauseID.SelectedValue = drv("AcredBMCauseID").ToString
                Me.tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlBMACCCauseID.SelectedValue, "BM4M")
                Me.tbxBMACCCauseID.Text = ddlBMACCCauseID.SelectedItem.Text 'Me.tbxSummaryBMWhy.Text
                Me.ddlBMACCCauseSpeciID.SelectedValue = drv("AcredBMCauseSpeciID").ToString
                Me.tbxBMACCCauseSpeciID.Text = "N/A"
                Me.ddlACCPrevMeasureID.SelectedValue = drv("AcredPREVMeasureID").ToString
                Me.tbxACCPrevMeasureID.Text = Me.ddlPrevMeasureID.SelectedItem.Text
                Me.ddlAcredINSPN.SelectedValue = drv("AcredINSPN").ToString
                Me.ddlBMINSPN.SelectedValue = drv("BMINSPN").ToString
                'Me.tbxACCbmID.Text = "N/A"
                'Me.tbxAcredINSPN.Text = drv("BMINSPN").ToString
            Else
                'Me.ddlAccBMContentID.SelectedValue = drv("BMContentID").ToString
                Me.ddlACCBMUnitID.SelectedValue = drv("BMUnitID").ToString
                If drv("BMUnitID").ToString <> "0" Then
                    getBMCPoint_Accreditors("", drv("BMUnitID").ToString)
                End If

                Me.ddlBMACCPointID.SelectedValue = drv("BMPointID").ToString
                Me.ddlBMACCCauseID.SelectedValue = drv("Why4").ToString
                Me.tbxAccreditorI4MID.Text = Me.getBMWhyInfo(ddlBMACCCauseID.SelectedValue, "BM4M")
                Me.tbxBMACCCauseID.Text = Me.tbxSummaryBMWhy.Text
                Me.ddlACCPrevMeasureID.SelectedValue = drv("PrevMeasureID").ToString
                Me.ddlAcceditorBMCategory.SelectedValue = drv("PMCategoryID")
                Me.ddlBMACCWorkContentID.SelectedValue = drv("BMWorkContentID").ToString
                Me.ddlAccRequestItem.SelectedValue = drv("BMCaseID").ToString
                Me.ddlAcredINSPN.SelectedValue = drv("AcredINSPN").ToString
                Me.ddlBMINSPN.SelectedValue = drv("BMINSPN").ToString

                Me.tbxAccreditorBMCategory.Text = Me.ddlPMCategory.SelectedItem.Text
                'Me.tbxAccBMContentID.Text = Me.ddlBMContentID.SelectedItem.Text
                Me.tbxAccRequestItem.Text = Me.ddBMCase.SelectedItem.Text
                Me.tbxBMACCCauseID.Text = ddlBMCauseID.SelectedItem.Text
                Me.ddlBMACCCauseID.SelectedValue = ddlBMCauseID.SelectedValue
                Me.tbxACCBMUnitID.Text = Me.ddlBMUnitID.SelectedItem.Text
                Me.tbxBMUnitSpciID.Text = "N/A"
                Me.tbxBMACCPointID.Text = Me.ddlBMPointID.SelectedValue
                Me.tbxBMACCWorkContentID.Text = Me.ddlBMWorkContentID.SelectedItem.Text
                Me.tbxBMACCCauseSpeciID.Text = "N/A"
                Me.tbxACCPrevMeasureID.Text = Me.ddlPrevMeasureID.SelectedItem.Text
                'Me.tbxACCbmID.Text = "N/A"
                'Me.tbxAcredINSPN.Text = drv("BMINSPN").ToString
            End If

            If tbxBoxChangedfrom.Text <> "" And tbxBoxChangedTo.Text <> "" Then
                txtQ13.Text = "1"
            Else
                txtQ13.Text = ""
            End If

            If tbxTesterChangeFrom.Text <> "" And tbxTesterChangeTo.Text <> "" Then
                txtQ14.Text = "1"
            Else
                txtQ14.Text = ""
            End If



            If tbxQProd1.Visible = True Then
                If tbxQProd1.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd2.Visible = True Then
                If tbxQProd2.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd3.Visible = True Then
                If tbxQProd3.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd4.Visible = True Then
                If tbxQProd4.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd5.Visible = True Then
                If tbxQProd5.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd7.Visible = True Then
                If tbxQProd7.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd8.Visible = True Then
                If tbxQProd8.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd9.Visible = True Then
                If tbxQProd9.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd10.Visible = True Then
                If tbxQProd10.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd11.Visible = True Then
                If tbxQProd11.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd12.Visible = True Then
                If tbxQProd12.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If tbxQProd13.Visible = True Then
                If tbxQProd13.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If ddGLJudgment.Visible = True Then
                If ddGLJudgment.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If ddlQc1.Visible = True Then
                If ddlQc1.SelectedValue <> "0" Then
                    txtProd.Text = "1"
                Else
                    txtProd.Text = "0"
                End If
            Else
                txtProd.Text = "1"
            End If

            If ddlQJudgement1.SelectedValue <> "0" And ddlQJudgement2.SelectedValue <> "0" And ddlQJudgement3.SelectedValue <> "0" And ddlQJudgement4.SelectedValue <> "0" And ddlCPUtest.SelectedValue <> "0" And ddlQJudgement5.SelectedValue <> "0" And ddlQJudgement14.SelectedValue <> "0" And ddlQJudgement6.SelectedValue <> "0" And tbxEDSCSP1quality.SelectedValue <> "0" And ddlQJudgement7.SelectedValue <> "0" And ddlQJudgement8.SelectedValue <> "0" And ddlQJudgement9.SelectedValue <> "0" And ddlQJudgement10.SelectedValue <> "0" And ddlQJudgement11.SelectedValue <> "0" And ddlQJudgement12.SelectedValue <> "0" And ddTEJudgment.SelectedValue <> "0" And ddlQc2.SelectedValue <> "0" Then
                txtJudge.Text = "1"
            Else
                txtJudge.Text = "0"
            End If

            If Me.chkbin6.Checked <> False Or Me.chkbin7.Checked <> False Or Me.chkbin8.Checked <> False Or Me.chkbin9.Checked <> False Or
                   Me.chkbin10.Checked <> False Or Me.chkbin11.Checked <> False Or Me.chkbin12.Checked <> False Or Me.chkbin13.Checked <> False Or
                   Me.chkbin14.Checked <> False Or Me.chkbin15.Checked <> False Or Me.chkbin16.Checked <> False Or Me.chkbin17.Checked <> False Or
                   Me.chkbin18.Checked <> False Or Me.chkbin19.Checked <> False Or Me.chkbin29.Checked <> False Or Me.chkbin30.Checked <> False Or
                   Me.chkbin31.Checked <> False Or Me.chkbin32.Checked <> False Or tbxBinCat.Text <> "" Then

                Me.tbxreqBinCat.Text = "1"
            Else

                Me.tbxreqBinCat.Text = "0"

            End If


            'modify this code for checkbox 6/17/2021 
            'If tbxDUT1.text <> "" False Or tbxDUT2.Text <> "" Or tbxDUT3.Text <> "" Or tbxDUT4.Text <> "" Or tbxDUT5.Text <> "" Or tbxDUT6.Text <> "" Or tbxDUT7.Text <> "" Or tbxDUT8.Text <> "" Then

            If Me.txtReqProc.Text <> "EDS" Then
                If chkboxDUT1.Checked <> False Or chkboxDUT2.Checked <> False Or chkboxDUT3.Checked <> False Or chkboxDUT4.Checked <> False Or chkboxDUT5.Checked <> False Or chkboxDUT6.Checked <> False Or chkboxDUT7.Checked <> False Or chkboxDUT8.Checked <> False Or chkboxDUT9.Checked <> False Then
                    txtCT13.Text = "1"
                Else
                    txtCT13.Text = ""
                End If
            End If



            'Had to temporary remove the restriction and change to textbox restriction 6/18/2021
            'If tbxBoxNo1.Text <> "" Or tbxBoxNo2.Text <> "" Or tbxBoxNo3.Text <> "" Or tbxBoxNo4.Text <> "" Or tbxBoxNo5.Text <> "" Or tbxBoxNo6.Text <> "" Or tbxBoxNo7.Text <> "" Or tbxBoxNo8.Text <> "" Then
            '    txtCT14.Text = "1"
            'Else
            '    txtCT14.Text = ""
            'End If

            If tbxBoxChangedfrom.Text <> "" Or tbxBoxChangedTo.Text <> "" Then
                txtQ13.Text = "1"
            Else
                txtQ13.Text = ""
            End If

            If tbxTesterChangeFrom.Text <> "" Or tbxTesterChangeTo.Text <> "" Then
                txtQ14.Text = "1"
            Else
                txtQ14.Text = ""
            End If

            getEMInfo(lblbmID.Text)

            tbxIsHandlingBM.Text = getEMPOngoingBM()

            lblLastBMContinue.Text = drv("LastBMContinue").ToString
            lblLastBMStop.Text = drv("LastBMStop").ToString
            lblbmIDONHOLD.Text = getEMPOngoingBMID()
            lblTotalStopTime.Text = drv("TotalStopTime").ToString

            If drv("GLComment").ToString <> "" Then
                lblGLComm.Visible = True
                txtGLRemarks.Text = drv("GLComment").ToString
                txtGLRemarks.Visible = True
            Else
                lblGLComm.Visible = False
                txtGLRemarks.Visible = False
            End If

            tbxRequestTo.Text = drv("RequestTo").ToString
            tbxGLConf.Text = drv("GLConfi").ToString
            tbxRemarksGL.Text = drv("Remarks").ToString
            tbxChangePoint.Text = drv("ChangingPoint").ToString


            GetExcelFiles()

            Exit For
        Next

        'Destroy session
        'Session.RemoveAll()

    End Sub

    Private Function GetDate(WDDate As String) As String
        Dim LoC As Integer = 1

        Dim retDate As String
        Dim scount As Int32 = WDDate.Count

        For i = 0 To scount

            Dim ActualString As String = WDDate.Substring(i, LoC)
            If ActualString = " " Then
                retDate = WDDate.Substring(0, i)
                GoTo p
            End If
        Next
p:
        Return retDate
    End Function

    Private Function GetTime(WDTime As String) As String

        Dim LoC As Integer = 1

        Dim retTime As String
        Dim scount As Int32 = WDTime.Count

        For i = 0 To scount

            Dim ActualString As String = WDTime.Substring(i, LoC)
            If ActualString = " " Then
                Dim last = scount - i
                retTime = WDTime.Substring(i, last)
                GoTo p
            End If
        Next
p:
        Return retTime
    End Function


    Private Sub SetUntestedSample(Data As String)
        Dim arrData() As String = Data.Split("|")
        If (arrData.Length = 5) Then
            Dim arrWDataVal1() As String = arrData(0).Split(",")

            Me.tbxLotSampleNG1.Text = arrWDataVal1(0)
            Me.tbxLotSampleUntested1.Text = arrWDataVal1(1)
            Me.tbxLotSampleTTL1.Text = arrWDataVal1(2)

            Try
                Me.tbxLotSampleConfirmation1.Text = arrWDataVal1(3)
                Me.tbxNGU1.Text = arrWDataVal1(4)
            Catch ex As Exception

            End Try




            If tbxLotSampleTTL1.Text = "" Then
                tbxLotSampleNG1.Enabled = True
                tbxLotSampleUntested1.Enabled = True
            Else
                tbxLotSampleNG1.Enabled = False
                tbxLotSampleUntested1.Enabled = False
            End If

            Dim arrWDataVal2() As String = arrData(1).Split(",")
            Me.tbxLotSampleNG2.Text = arrWDataVal2(0)
            Me.tbxLotSampleUntested2.Text = arrWDataVal2(1)
            Me.tbxLotSampleTTL2.Text = arrWDataVal2(2)

            Try
                Me.tbxLotSampleConfirmation2.Text = arrWDataVal2(3)
                Me.tbxNGU2.Text = arrWDataVal2(4)
            Catch ex As Exception

            End Try


            If tbxLotSampleTTL2.Text = "" Then
                tbxLotSampleNG2.Enabled = True
                tbxLotSampleUntested2.Enabled = True
            Else
                tbxLotSampleNG2.Enabled = False
                tbxLotSampleUntested2.Enabled = False
            End If

            Dim arrWDataVal3() As String = arrData(2).Split(",")
            Me.tbxLotSampleNG3.Text = arrWDataVal3(0)
            Me.tbxLotSampleUntested3.Text = arrWDataVal3(1)
            Me.tbxLotSampleTTL3.Text = arrWDataVal3(2)

            Try
                Me.tbxLotSampleConfirmation3.Text = arrWDataVal3(3)
                Me.tbxNGU3.Text = arrWDataVal3(4)
            Catch ex As Exception

            End Try



            If tbxLotSampleTTL3.Text = "" Then
                tbxLotSampleNG3.Enabled = True
                tbxLotSampleUntested3.Enabled = True
            Else
                tbxLotSampleNG3.Enabled = False
                tbxLotSampleUntested3.Enabled = False
            End If

            Dim arrWDataVal4() As String = arrData(3).Split(",")
            Me.tbxLotSampleNG4.Text = arrWDataVal4(0)
            Me.tbxLotSampleUntested4.Text = arrWDataVal4(1)
            Me.tbxLotSampleTTL4.Text = arrWDataVal4(2)

            Try
                Me.tbxLotSampleConfirmation4.Text = arrWDataVal4(3)
                Me.tbxNGU4.Text = arrWDataVal4(4)
            Catch ex As Exception

            End Try



            If tbxLotSampleTTL4.Text = "" Then
                tbxLotSampleNG4.Enabled = True
                tbxLotSampleUntested4.Enabled = True
            Else
                tbxLotSampleNG4.Enabled = False
                tbxLotSampleUntested4.Enabled = False
            End If

            Dim arrWDataVal5() As String = arrData(4).Split(",")
            Me.tbxLotSampleNG5.Text = arrWDataVal5(0)
            Me.tbxLotSampleUntested5.Text = arrWDataVal5(1)
            Me.tbxLotSampleTTL5.Text = arrWDataVal5(2)

            Try

                Me.tbxLotSampleConfirmation5.Text = arrWDataVal5(3)
                Me.tbxNGU5.Text = arrWDataVal5(4)
            Catch ex As Exception

            End Try


            If tbxLotSampleTTL5.Text = "" Then
                tbxLotSampleNG5.Enabled = True
                tbxLotSampleUntested5.Enabled = True
            Else
                tbxLotSampleNG5.Enabled = False
                tbxLotSampleUntested5.Enabled = False
            End If

        End If
    End Sub

    Private Sub setDataHandlerCounter(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 5 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxA1.Text = arrCPDataVal1(0)
                Me.tbxB1.Text = arrCPDataVal1(1)
                Me.tbxC1.Text = arrCPDataVal1(2)
                Me.tbxD1.Text = arrCPDataVal1(3)
                Me.tbxE1.Text = arrCPDataVal1(4)
                Me.tbxV1.Text = arrCPDataVal1(5)


                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                'Me.tbxA2.Text = arrCPDataVal2(0)
                'Me.tbxB2.Text = arrCPDataVal2(1)
                'Me.tbxC2.Text = arrCPDataVal2(2)
                'Me.tbxD2.Text = arrCPDataVal2(3)
                Me.tbxE2.Text = arrCPDataVal2(4)
                'Me.tbxV2.Text = arrCPDataVal2(5)


                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                'Me.tbxA3.Text = arrCPDataVal3(0)
                'Me.tbxB3.Text = arrCPDataVal3(1)
                'Me.tbxC3.Text = arrCPDataVal3(2)
                'Me.tbxD3.Text = arrCPDataVal3(3)
                Me.tbxE3.Text = arrCPDataVal3(4)
                'Me.tbxV3.Text = arrCPDataVal3(5)


                Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                'Me.tbxA4.Text = arrCPDataVal4(0)
                'Me.tbxB4.Text = arrCPDataVal4(1)
                'Me.tbxC4.Text = arrCPDataVal4(2)
                'Me.tbxD4.Text = arrCPDataVal4(3)
                Me.tbxE4.Text = arrCPDataVal4(4)
                'Me.tbxV4.Text = arrCPDataVal4(5)


                Dim arrCPDataVal5() As String = arrCPData(4).Split(",")
                'Me.tbxA5.Text = arrCPDataVal5(0)
                'Me.tbxB5.Text = arrCPDataVal5(1)
                'Me.tbxC5.Text = arrCPDataVal5(2)
                'Me.tbxD5.Text = arrCPDataVal5(3)
                Me.tbxE5.Text = arrCPDataVal5(4)
                'Me.tbxV5.Text = arrCPDataVal5(5)

                ''Disabled this function and just enabled all of the item in the table. 2/8/2021
                'If tbxD1.Text <> "" And tbxD2.Text = "" And tbxD3.Text = "" And tbxD4.Text = "" And tbxD5.Text = "" Then

                '    tbxB2.ReadOnly = False
                '    tbxC2.ReadOnly = False
                '    tbxV2.ReadOnly = False

                '    tbxB2.BackColor = Color.White
                '    tbxC2.BackColor = Color.White
                '    tbxV2.BackColor = Color.White

                'ElseIf tbxD1.Text <> "" And tbxD2.Text <> "" And tbxD3.Text = "" And tbxD4.Text = "" And tbxD5.Text = "" Then
                '    tbxB3.ReadOnly = False
                '    tbxC3.ReadOnly = False
                '    tbxV3.ReadOnly = False

                '    tbxB3.BackColor = Color.White
                '    tbxC3.BackColor = Color.White
                '    tbxV3.BackColor = Color.White

                'ElseIf tbxD1.Text <> "" And tbxD2.Text <> "" And tbxD3.Text <> "" And tbxD4.Text = "" And tbxD5.Text = "" Then
                '    tbxB4.ReadOnly = False
                '    tbxC4.ReadOnly = False
                '    tbxV4.ReadOnly = False

                '    tbxB4.BackColor = Color.White
                '    tbxC4.BackColor = Color.White
                '    tbxV4.BackColor = Color.White

                'ElseIf tbxD1.Text <> "" And tbxD2.Text <> "" And tbxD3.Text = "" And tbxD4.Text <> "" And tbxD5.Text = "" Then
                '    tbxB5.ReadOnly = False
                '    tbxC5.ReadOnly = False
                '    tbxV5.ReadOnly = False

                '    tbxB5.BackColor = Color.White
                '    tbxC5.BackColor = Color.White
                '    tbxV5.BackColor = Color.White
                'ElseIf tbxD1.Text <> "" And tbxD2.Text <> "" And tbxD3.Text <> "" And tbxD4.Text <> "" And tbxD5.Text <> "" Then


                'Else

                '    tbxB1.ReadOnly = False
                '    tbxC1.ReadOnly = False
                '    tbxV1.ReadOnly = False

                '    tbxB1.BackColor = Color.White
                '    tbxC1.BackColor = Color.White
                '    tbxV1.BackColor = Color.White
                'End If


                Dim a As String = tbxE5.Text
                If tbxE1.Text <> "" And tbxE2.Text = "" Then
                    tbxCheckedBy2.Text = tbxE1.Text
                    tbxPass2.Text = tbxB1.Text
                    tbxFail2.Text = tbxC1.Text
                    tbxTTL2.Text = tbxD1.Text
                    tbxVisual2.Text = tbxV1.Text
                ElseIf tbxE2.Text <> "" And tbxE3.Text = "" Then
                    tbxCheckedBy2.Text = tbxE2.Text
                    tbxPass2.Text = tbxB2.Text
                    tbxFail2.Text = tbxC2.Text
                    tbxTTL2.Text = tbxD2.Text
                    tbxVisual2.Text = tbxV2.Text
                ElseIf tbxE3.Text <> "" And tbxE4.Text = "" Then
                    tbxCheckedBy2.Text = tbxE3.Text
                    tbxPass2.Text = tbxB3.Text
                    tbxFail2.Text = tbxC3.Text
                    tbxTTL2.Text = tbxD3.Text
                    tbxVisual2.Text = tbxV3.Text
                ElseIf tbxE4.Text <> "" And tbxE5.Text = "" Then
                    tbxCheckedBy2.Text = tbxE4.Text
                    tbxPass2.Text = tbxB4.Text
                    tbxFail2.Text = tbxC4.Text
                    tbxTTL2.Text = tbxD4.Text
                    tbxVisual2.Text = tbxV4.Text
                ElseIf tbxE5.Text <> "" Then
                    tbxCheckedBy2.Text = tbxE5.Text
                    tbxPass2.Text = tbxB5.Text
                    tbxFail2.Text = tbxC5.Text
                    tbxTTL2.Text = tbxD5.Text
                    tbxVisual2.Text = tbxV5.Text
                End If


                If Me.inRole = "GL" And Me.lblBMStatusID.Text = "4" Then
                    'Modify restriction for QTY Confirmed must detect other field 2/3/2021
                    pnlDetailsofPM.Enabled = True
                    If tbxE1.Text = "" Then
                        btnOKTE1.Enabled = True
                    End If

                    If tbxE2.Text = "" Then
                        btnOKTE2.Enabled = True
                    End If

                    If tbxE3.Text = "" Then
                        btnOKTE3.Enabled = True
                    End If

                    If tbxE4.Text = "" Then
                        btnOKTE4.Enabled = True
                    End If

                    If tbxE5.Text = "" Then
                        btnOKTE5.Enabled = True
                    End If
                End If

                If Me.inRole = "GL" And Me.lblBMStatusID.Text = "4" Then
                    'Added new features in this table that will add PDconfirmation in the table 4/18/2022
                    pnlDetailsofPM.Enabled = True
                    If tbxNGU1.Text = "" And tbxLotSampleTTL1.Text <> "" Then
                        btnConOK1.Enabled = True
                    End If
                    If tbxNGU2.Text = "" And tbxLotSampleTTL2.Text <> "" Then
                        btnConOK2.Enabled = True
                    End If
                    If tbxNGU3.Text = "" And tbxLotSampleTTL3.Text <> "" Then
                        btnConOK3.Enabled = True
                    End If
                    If tbxNGU4.Text = "" And tbxLotSampleTTL4.Text <> "" Then
                        btnConOK4.Enabled = True
                    End If
                    If tbxNGU5.Text = "" And tbxLotSampleTTL5.Text <> "" Then
                        btnConOK5.Enabled = True
                    End If
                End If


                'If Me.inRole = "GL" And Me.lblBMStatusID.Text = "4" Then
                '    'Additional restriction for QTY Confirmed 12/2/2020
                '    pnlDetailsofPM.Enabled = True
                '    If tbxE1.Text = "" Then
                '        btnOKTE1.Enabled = True
                '    ElseIf tbxE2.Text = "" Then
                '        btnOKTE2.Enabled = True
                '    ElseIf tbxE3.Text = "" Then
                '        btnOKTE3.Enabled = True
                '    ElseIf tbxE4.Text = "" Then
                '        btnOKTE4.Enabled = True
                '    End If
                'End If






            End If
        End If

        If Me.inRole = "TE" And lblBMStatusID.Text = "3" Or Me.inRole = "TE" And lblBMStatusID.Text = "12" Then

            'Replace the one who is retricting the item and just enabled all of the items to remove the autopostback refresh. 2/8/2021
            tbxA1.Text = inAccountNo

            tbxB1.ReadOnly = False
            tbxC1.ReadOnly = False
            tbxV1.ReadOnly = False

            tbxB1.BackColor = Color.White
            tbxC1.BackColor = Color.White
            tbxV1.BackColor = Color.White

            tbxB2.ReadOnly = False
            tbxC2.ReadOnly = False
            tbxV2.ReadOnly = False
            tbxB2.BackColor = Color.White
            tbxC2.BackColor = Color.White
            tbxV2.BackColor = Color.White

            tbxB3.ReadOnly = False
            tbxC3.ReadOnly = False
            tbxV3.ReadOnly = False
            tbxB3.BackColor = Color.White
            tbxC3.BackColor = Color.White
            tbxV3.BackColor = Color.White

            tbxB4.ReadOnly = False
            tbxC4.ReadOnly = False
            tbxV4.ReadOnly = False
            tbxB4.BackColor = Color.White
            tbxC4.BackColor = Color.White
            tbxV4.BackColor = Color.White

            tbxB5.ReadOnly = False
            tbxC5.ReadOnly = False
            tbxV5.ReadOnly = False
            tbxB5.BackColor = Color.White
            tbxC5.BackColor = Color.White
            tbxV5.BackColor = Color.White

        Else
        End If

    End Sub

    Private Sub setBoxNo(Data As String)
        Dim value As String
        Dim arrWDataVal1() As String = Data.Split(",")
        'Had to modify to cater old version and new version of the data 6/18/2021
        If (arrWDataVal1.Length = 8) Then

            value = IIf(arrWDataVal1(0) <> "", arrWDataVal1(0), "")
            value += IIf(arrWDataVal1(1) <> "", "," + arrWDataVal1(1), ",")
            value += IIf(arrWDataVal1(2) <> "", "," + arrWDataVal1(2), ",")
            value += IIf(arrWDataVal1(3) <> "", "," + arrWDataVal1(3), ",")
            value += IIf(arrWDataVal1(4) <> "", "," + arrWDataVal1(4), ",")
            value += IIf(arrWDataVal1(5) <> "", "," + arrWDataVal1(5), ",")
            value += IIf(arrWDataVal1(6) <> "", "," + arrWDataVal1(6), ",")
            value += IIf(arrWDataVal1(7) <> "", "," + arrWDataVal1(7), ",")

            Me.tbxBoardBox.Text = value

            'Me.tbxBoxNo1.Text = arrWDataVal1(0)
            'Me.tbxBoxNo2.Text = arrWDataVal1(1)
            'Me.tbxBoxNo3.Text = arrWDataVal1(2)
            'Me.tbxBoxNo4.Text = arrWDataVal1(3)
            'Me.tbxBoxNo5.Text = arrWDataVal1(4)
            'Me.tbxBoxNo6.Text = arrWDataVal1(5)
            'Me.tbxBoxNo7.Text = arrWDataVal1(6)
            'Me.tbxBoxNo8.Text = arrWDataVal1(7)
        Else
            Me.tbxBoardBox.Text = Data
        End If
    End Sub

    Private Sub setBinCat(Data As String)

        Dim arrData() As String = Data.Split("|")
        If (arrData.Length > 0) Then
            Dim arrWDataVal1() As String = arrData(0).Split(",")
            Dim count As String = arrWDataVal1.Count
            If count = 18 Then
                Me.chkbin6.Checked = IIf(arrWDataVal1(0) <> "", True, False)
                Me.chkbin7.Checked = IIf(arrWDataVal1(1) <> "", True, False)
                Me.chkbin8.Checked = IIf(arrWDataVal1(2) <> "", True, False)
                Me.chkbin9.Checked = IIf(arrWDataVal1(3) <> "", True, False)
                Me.chkbin10.Checked = IIf(arrWDataVal1(4) <> "", True, False)
                Me.chkbin11.Checked = IIf(arrWDataVal1(5) <> "", True, False)
                Me.chkbin12.Checked = IIf(arrWDataVal1(6) <> "", True, False)
                Me.chkbin13.Checked = IIf(arrWDataVal1(7) <> "", True, False)
                Me.chkbin14.Checked = IIf(arrWDataVal1(8) <> "", True, False)
                Me.chkbin15.Checked = IIf(arrWDataVal1(9) <> "", True, False)
                Me.chkbin16.Checked = IIf(arrWDataVal1(10) <> "", True, False)
                Me.chkbin17.Checked = IIf(arrWDataVal1(11) <> "", True, False)
                Me.chkbin18.Checked = IIf(arrWDataVal1(12) <> "", True, False)
                Me.chkbin19.Checked = IIf(arrWDataVal1(13) <> "", True, False)
                Me.chkbin29.Checked = IIf(arrWDataVal1(14) <> "", True, False)
                Me.chkbin30.Checked = IIf(arrWDataVal1(15) <> "", True, False)
                Me.chkbin31.Checked = IIf(arrWDataVal1(16) <> "", True, False)
                Me.chkbin32.Checked = IIf(arrWDataVal1(17) <> "", True, False)
            ElseIf count = 17
                Me.chkbin6.Checked = IIf(arrWDataVal1(0) <> "", True, False)
                Me.chkbin7.Checked = IIf(arrWDataVal1(1) <> "", True, False)
                Me.chkbin8.Checked = IIf(arrWDataVal1(2) <> "", True, False)
                Me.chkbin9.Checked = IIf(arrWDataVal1(3) <> "", True, False)
                Me.chkbin10.Checked = IIf(arrWDataVal1(4) <> "", True, False)
                Me.chkbin11.Checked = IIf(arrWDataVal1(5) <> "", True, False)
                Me.chkbin12.Checked = IIf(arrWDataVal1(6) <> "", True, False)
                Me.chkbin13.Checked = IIf(arrWDataVal1(7) <> "", True, False)
                Me.chkbin14.Checked = IIf(arrWDataVal1(8) <> "", True, False)
                Me.chkbin15.Checked = IIf(arrWDataVal1(9) <> "", True, False)
                Me.chkbin16.Checked = IIf(arrWDataVal1(10) <> "", True, False)
                Me.chkbin17.Checked = IIf(arrWDataVal1(11) <> "", True, False)
                Me.chkbin18.Checked = IIf(arrWDataVal1(12) <> "", True, False)
                Me.chkbin19.Checked = IIf(arrWDataVal1(13) <> "", True, False)
                Me.chkbin29.Checked = IIf(arrWDataVal1(14) <> "", True, False)
                Me.chkbin30.Checked = IIf(arrWDataVal1(15) <> "", True, False)
                Me.chkbin31.Checked = IIf(arrWDataVal1(16) <> "", True, False)
            Else
                Me.tbxBinCat.Text = Data
            End If

        End If


    End Sub



    Private Sub setDUT(Data As String)
        Dim arrData() As String = Data.Split("|")
        If (arrData.Length > 0) Then
            Dim arrWDataVal1() As String = arrData(0).Split(",")
            Dim count As String = arrWDataVal1.Count
            'Update this code for Ifelse then get value 6/17/2021
            If count = 8 Then
                Me.chkboxDUT1.Checked = IIf(arrWDataVal1(0) <> "", True, False)
                Me.chkboxDUT2.Checked = IIf(arrWDataVal1(1) <> "", True, False)
                Me.chkboxDUT3.Checked = IIf(arrWDataVal1(2) <> "", True, False)
                Me.chkboxDUT4.Checked = IIf(arrWDataVal1(3) <> "", True, False)
                Me.chkboxDUT5.Checked = IIf(arrWDataVal1(4) <> "", True, False)
                Me.chkboxDUT6.Checked = IIf(arrWDataVal1(5) <> "", True, False)
                Me.chkboxDUT7.Checked = IIf(arrWDataVal1(6) <> "", True, False)
                Me.chkboxDUT8.Checked = IIf(arrWDataVal1(7) <> "", True, False)
            Else
                Me.chkboxDUT1.Checked = IIf(arrWDataVal1(0) <> "", True, False)
                Me.chkboxDUT2.Checked = IIf(arrWDataVal1(1) <> "", True, False)
                Me.chkboxDUT3.Checked = IIf(arrWDataVal1(2) <> "", True, False)
                Me.chkboxDUT4.Checked = IIf(arrWDataVal1(3) <> "", True, False)
                Me.chkboxDUT5.Checked = IIf(arrWDataVal1(4) <> "", True, False)
                Me.chkboxDUT6.Checked = IIf(arrWDataVal1(5) <> "", True, False)
                Me.chkboxDUT7.Checked = IIf(arrWDataVal1(6) <> "", True, False)
                Me.chkboxDUT8.Checked = IIf(arrWDataVal1(7) <> "", True, False)
                Me.chkboxDUT9.Checked = IIf(arrWDataVal1(8) <> "", True, False)
            End If

            'temporary remove due to changes made in the DUT box 6/17/2021
            'Me.tbxDUT1.Text = arrWDataVal1(0) 
            'Me.tbxDUT1.Text = arrWDataVal1(0)
            'Me.tbxDUT2.Text = arrWDataVal1(1)
            'Me.tbxDUT3.Text = arrWDataVal1(2)
            'Me.tbxDUT4.Text = arrWDataVal1(3)
            'Me.tbxDUT5.Text = arrWDataVal1(4)
            'Me.tbxDUT6.Text = arrWDataVal1(5)
            'Me.tbxDUT7.Text = arrWDataVal1(6)
            'Me.tbxDUT8.Text = arrWDataVal1(7)

        End If
    End Sub

    Private Sub SetWiringDataData(WData As String)
        If WData <> "" Then
            If WData <> "" Then
                Dim arrWData() As String = WData.Split("|")
                If arrWData.Length = 4 Then
                    Dim arrWDataVal1() As String = arrWData(0).Split(",")
                    Me.tbxCheckedBy1.Text = arrWDataVal1(0)
                    Me.tbxPass1.Text = arrWDataVal1(1)
                    Me.tbxFail1.Text = arrWDataVal1(2)
                    Me.tbxTTL1.Text = arrWDataVal1(3)
                    Me.tbxVisual1.Text = arrWDataVal1(4)
                    Me.tbxTESign.Text = arrWDataVal1(5)

                    Dim arrWDataVal2() As String = arrWData(1).Split(",")
                    Me.tbxPDSign1.Text = arrWDataVal2(5)

                    Dim arrWDataVal3() As String = arrWData(2).Split(",")
                    Me.tbxCheckedBy2.Text = arrWDataVal3(0)
                    Me.tbxPass2.Text = arrWDataVal3(1)
                    Me.tbxFail2.Text = arrWDataVal3(2)
                    Me.tbxTTL2.Text = arrWDataVal3(3)
                    Me.tbxVisual2.Text = arrWDataVal3(4)
                    Me.tbxPDSign2.Text = arrWDataVal3(5)

                    Dim arrWDataVal4() As String = arrWData(3).Split(",")
                End If
            End If
        End If
    End Sub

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

    Private Function GetBinCat() As String
        Dim strData As String = ""

        If Me.tbxBinCat.Text <> "" Then

            strData = Me.tbxBinCat.Text

        Else

            strData = IIf(chkbin6.Checked = True, "6", "")
            strData += IIf(chkbin7.Checked = True, ",7", ",")
            strData += IIf(chkbin8.Checked = True, ",8", ",")
            strData += IIf(chkbin9.Checked = True, ",9", ",")
            strData += IIf(chkbin10.Checked = True, ",10", ",")
            strData += IIf(chkbin11.Checked = True, ",11", ",")
            strData += IIf(chkbin12.Checked = True, ",12", ",")
            strData += IIf(chkbin13.Checked = True, ",13", ",")
            strData += IIf(chkbin14.Checked = True, ",14", ",")
            strData += IIf(chkbin15.Checked = True, ",15", ",")
            strData += IIf(chkbin16.Checked = True, ",16", ",")
            strData += IIf(chkbin17.Checked = True, ",17", ",")
            strData += IIf(chkbin18.Checked = True, ",18", ",")
            strData += IIf(chkbin19.Checked = True, ",19", ",")
            strData += IIf(chkbin29.Checked = True, ",29", ",")
            strData += IIf(chkbin30.Checked = True, ",30", ",")
            strData += IIf(chkbin31.Checked = True, ",31", ",")
            strData += IIf(chkbin32.Checked = True, ",N/A", ",")
        End If

        Return strData

    End Function
    Private Function GetDUT() As String
        Dim strData As String = ""
        'Temporary remove due to changes made in he DUT box 6/17/2021
        'strData += Me.tbxDUT1.Text & "," & Me.tbxDUT2.Text & "," & Me.tbxDUT3.Text & "," & Me.tbxDUT4.Text & "," & Me.tbxDUT5.Text & "," & Me.tbxDUT6.Text & "," & Me.tbxDUT7.Text & "," & Me.tbxDUT8.Text

        'need to modify this code capable of catering check box value 6/18/2021
        strData = IIf(chkboxDUT1.Checked = True, "A/1", "")
        strData += IIf(chkboxDUT2.Checked = True, ",B/2", ",")
        strData += IIf(chkboxDUT3.Checked = True, ",C/3", ",")
        strData += IIf(chkboxDUT4.Checked = True, ",D/4", ",")
        strData += IIf(chkboxDUT5.Checked = True, ",E/5", ",")
        strData += IIf(chkboxDUT6.Checked = True, ",F/6", ",")
        strData += IIf(chkboxDUT7.Checked = True, ",G/7", ",")
        strData += IIf(chkboxDUT8.Checked = True, ",H/8", ",")
        strData += IIf(chkboxDUT9.Checked = True, ",Others", ",")

        Return strData

    End Function

    Private Function GetItemTotalQTYData() As String
        Dim strData As String = ""
        strData += Me.tbxCheckedBy1.Text & "," & Me.tbxPass1.Text & "," & Me.tbxFail1.Text & "," & Me.tbxTTL1.Text & "," & Me.tbxVisual1.Text
        strData += "|" & Me.tbxCheckedBy2.Text & "," & Me.tbxPass2.Text & "," & Me.tbxFail2.Text & "," & Me.tbxTTL2.Text & "," & Me.tbxVisual2.Text
        Return strData
    End Function
    Private Function GetQualityCheckData_QC() As String
        Dim strData As String = ""
        strData += Me.ddlQc1.SelectedValue & "," & Me.ddlQc2.SelectedValue

        Return strData
    End Function

    Private Function GetQualityCheckData() As String
        Dim strData As String = ""
        'strData += Me.tbxQProd1.Text & "," & Me.ddlQJudgement1.SelectedValue
        'strData += "|" & Me.tbxQProd2.SelectedValue & "," & Me.ddlQJudgement2.SelectedValue
        'strData += "|" & Me.tbxQProd3.SelectedValue & "," & Me.ddlQJudgement3.SelectedValue
        'strData += "|" & Me.tbxQProd4.SelectedValue & "," & Me.ddlQJudgement4.SelectedValue
        'strData += "|" & Me.tbxQProd5.SelectedValue & "," & Me.ddlQJudgement5.SelectedValue
        'strData += "|" & Me.tbxQProd6.SelectedValue & "," & Me.ddlQJudgement6.SelectedValue
        'strData += "|" & Me.tbxQProd7.SelectedValue & "," & Me.ddlQJudgement7.SelectedValue
        'strData += "|" & Me.tbxQProd8.SelectedValue & "," & Me.ddlQJudgement8.SelectedValue
        'strData += "|" & Me.tbxQProd9.SelectedValue & "," & Me.ddlQJudgement9.SelectedValue
        'strData += "|" & Me.tbxQProd10.SelectedValue & "," & Me.ddlQJudgement10.SelectedValue
        'strData += "|" & Me.tbxQProd11.SelectedValue & "," & Me.ddlQJudgement11.SelectedValue
        'strData += "|" & Me.tbxQProd12.SelectedValue & "," & Me.ddlQJudgement12.SelectedValue
        'strData += "|" & Me.tbxQProd13.SelectedValue & "," & Me.ddlQJudgement13.SelectedValue
        'strData += "|" & Me.tbxQProd14.Text & "," & Me.ddlQJudgement14.SelectedValue
        'strData += "|" & Me.tbxTestSN.Text & "," & Me.ddlCPUtest.SelectedValue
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

    Private Function Get4MData() As String
        Dim strData As String = ""
        strData += Me.tbx4MCause1.Text & "," & Me.tbx4MPrev1.Text
        Return strData
    End Function

    Private Function GetCheckItemData() As String
        Dim strData As String = ""
        strData += "" & "," & Me.tbxCI_B1.Text & "," & Me.tbxCI_C1.Text & "," & Me.tbxCI_D1.Text
        strData += "|" & "" & "," & Me.tbxCI_B2.Text & "," & Me.tbxCI_C2.Text & "," & Me.tbxCI_D2.Text
        strData += "|" & Me.tbxCI_A3.Text & "," & Me.tbxCI_B3.Text & "," & Me.tbxCI_C3.Text & "," & Me.tbxCI_D3.Text
        strData += "|" & Me.tbxCI_A4.Text & "," & Me.tbxCI_B4.Text & "," & Me.tbxCI_C4.Text & "," & Me.tbxCI_D4.Text
        strData += "|" & Me.tbxCI_A5.Text & "," & Me.tbxCI_B5.Text & "," & Me.tbxCI_C5.Text & "," & Me.tbxCI_D5.Text
        strData += "|" & Me.tbxCI_A6.Text & "," & Me.tbxCI_B6.Text & "," & Me.tbxCI_C6.Text & "," & Me.tbxCI_D6.Text
        strData += "|" & Me.tbxCI_A7.Text & "," & Me.tbxCI_B7.Text & "," & Me.tbxCI_C7.Text & "," & Me.tbxCI_D7.Text
        strData += "|" & "" & "," & "" & "," & Me.tbxCI_C8.Text & "," & Me.tbxCI_D8.Text

        Return strData
    End Function

    Private Function GetAdjustedRecordData() As String
        Dim dt As DataTable = Nothing

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        oCmd = New SqlCommand("INSERT INTO [dbo].[VRNumber] (bmID, VRNumber1, VRNumber2, VRNumber3) VALUES (@bmID, @VR1, @VR2, @VR3)", oConn)
        oCmd.Parameters.AddWithValue("@bmID", lblbmID.Text)
        oCmd.Parameters.AddWithValue("@VR1", VR_Number1.Text)
        oCmd.Parameters.AddWithValue("@VR2", VR_Number2.Text)
        oCmd.Parameters.AddWithValue("@VR3", VR_Number3.Text)
        oCmd.ExecuteNonQuery()


        oConn.Close()

        Dim strData As String = ""
        strData += Me.tbxSpecs1.Text & "," & Me.tbxARBefore1.Text & "," & Me.tbxARAfter1.Text
        strData += "|" & Me.tbxSpecs2.Text & "," & Me.tbxARBefore2.Text & "," & Me.tbxARAfter2.Text
        strData += "|" & Me.tbxSpecs3.Text & "," & Me.tbxARBefore3.Text & "," & Me.tbxARAfter3.Text
        Return strData
    End Function

    Private Sub PMUpdateEMTCSC()
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spPMUpdateEMTCSC", oConn) 'spFLPMSaveBMData for Actual and Test_spFLPMSaveBMData for Debugging

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("bmID", lblbmID.Text)
                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm1", rblBMEvidence_TCConfirm1.SelectedValue)
                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm2", rblBMEvidence_TCConfirm2.SelectedValue)
                'oCmd.Parameters.AddWithValue("BMEvidence_TCConfirm3", rblBMEvidence_TCConfirm3.SelectedValue)
                oCmd.Parameters.AddWithValue("Process", inProc)

                oConn.Open()

                oCmd.ExecuteNonQuery()

                oConn.Close()
            End Using
        End Using
    End Sub

    Private Sub PMSaveBMData()
        'Additional features that will separate the affected data field as per Role 6/30/2021
        If (lblBMStatusID.Text = "0" And (Me.inRole = "OP" Or Me.inRole = "GL")) Or (Me.inRole = "GL" And lblBMStatusID.Text = "1") Then

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spTEGLPMSaveBMData", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure

                    'Temporary [Details of Request]**********************
                    oCmd.Parameters.AddWithValue("TesterNo", Me.tbxTesterNo.Text)
                    oCmd.Parameters.AddWithValue("CellLine", Me.tbxCellLine.Text)
                    oCmd.Parameters.AddWithValue("MCNo", ddlMCNo.SelectedItem.Text)
                    oCmd.Parameters.AddWithValue("PMCategoryID", ddlOPClassification.SelectedValue)
                    oCmd.Parameters.AddWithValue("MCStatus", ddlMCStatus.SelectedValue)
                    oCmd.Parameters.AddWithValue("MCType", tbxTesterType.Text)
                    oCmd.Parameters.AddWithValue("OSProgram", Me.tbxOSTester.Text)
                    oCmd.Parameters.AddWithValue("FTProgram", Me.tbxFTProgram.Text)
                    oCmd.Parameters.AddWithValue("LOTNo", tbxLOTNo.Text)
                    oCmd.Parameters.AddWithValue("DeviceName", tbxDeviceName.Text)
                    oCmd.Parameters.AddWithValue("PkgName", tbxPKGName.Text)
                    'no shipping date included in the update
                    oCmd.Parameters.AddWithValue("TestNoNG", Me.tbxTestNoNG.Text)
                    oCmd.Parameters.AddWithValue("LotNG", Me.tbxLotNG.Text)
                    oCmd.Parameters.AddWithValue("KeepSample", Me.tbxKeepSample.Text)
                    oCmd.Parameters.AddWithValue("BinCat", GetBinCat())
                    oCmd.Parameters.AddWithValue("OPRemarks", Me.ddlOPRemarks.SelectedValue)
                    oCmd.Parameters.AddWithValue("Designation", Me.ddlDesignation.SelectedValue)
                    oCmd.Parameters.AddWithValue("Setup", Me.ddlSetup.SelectedValue)
                    oCmd.Parameters.AddWithValue("OPOthers", Me.tbxOPOthers.Text)
                    oCmd.Parameters.AddWithValue("OPPosition", Me.ddlOPPosition.SelectedValue)
                    oCmd.Parameters.AddWithValue("TestFlow", Me.ddlTestFlow.SelectedValue)
                    oCmd.Parameters.AddWithValue("DUT", GetDUT())
                    oCmd.Parameters.AddWithValue("BoxNo", Me.tbxBoardBox.Text)
                    oCmd.Parameters.AddWithValue("SubDUT", Me.tbxSubDUT.Text)
                    oCmd.Parameters.AddWithValue("Freq", Me.tbxFreq.Text)
                    oCmd.Parameters.AddWithValue("AQI", rdbAQI.SelectedValue)
                    oCmd.Parameters.AddWithValue("Andon", rdbAndon.SelectedValue)
                    oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())
                    oCmd.Parameters.AddWithValue("OPBMUnitID", DDLOPBMUnitID.SelectedValue)
                    oCmd.Parameters.AddWithValue("RequestItem", ddlRequestItem.SelectedItem.Text)
                    'Had to include because all of the data must be access by both TE and GL
                    oCmd.Parameters.AddWithValue("ItemTotalQTYData", Me.GetItemTotalQTYData())
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)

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

                    oCmd.ExecuteNonQuery()

                    oConn.Close()

                End Using
            End Using

        Else

            Using oConn As New SqlConnection(Me.connStr)
                Using oCmd As New SqlCommand("spTEPMSaveBMData_Ver8", oConn)

                    oCmd.CommandType = CommandType.StoredProcedure

                    ''Temporary [Details of Request]**********************
                    'oCmd.Parameters.AddWithValue("TesterNo", Me.tbxTesterNo.Text)
                    'oCmd.Parameters.AddWithValue("CellLine", Me.tbxCellLine.Text)
                    'oCmd.Parameters.AddWithValue("MCNo", ddlMCNo.SelectedItem.Text)
                    'oCmd.Parameters.AddWithValue("PMCategoryID", ddlOPClassification.SelectedValue)
                    'oCmd.Parameters.AddWithValue("MCStatus", ddlMCStatus.SelectedValue)
                    'oCmd.Parameters.AddWithValue("MCType", tbxTesterType.Text)
                    'oCmd.Parameters.AddWithValue("OSProgram", Me.tbxOSTester.Text)
                    'oCmd.Parameters.AddWithValue("FTProgram", Me.tbxFTProgram.Text)
                    'oCmd.Parameters.AddWithValue("LOTNo", tbxLOTNo.Text)
                    'oCmd.Parameters.AddWithValue("DeviceName", tbxDeviceName.Text)
                    'oCmd.Parameters.AddWithValue("PkgName", tbxPKGName.Text)
                    ''no shipping date included in the update
                    'oCmd.Parameters.AddWithValue("TestNoNG", Me.tbxTestNoNG.Text)
                    'oCmd.Parameters.AddWithValue("LotNG", Me.tbxLotNG.Text)
                    'oCmd.Parameters.AddWithValue("KeepSample", Me.tbxKeepSample.Text)
                    'oCmd.Parameters.AddWithValue("BinCat", GetBinCat())
                    'oCmd.Parameters.AddWithValue("OPRemarks", Me.ddlOPRemarks.SelectedValue)
                    'oCmd.Parameters.AddWithValue("Designation", Me.ddlDesignation.SelectedValue)
                    'oCmd.Parameters.AddWithValue("Setup", Me.ddlSetup.SelectedValue)
                    'oCmd.Parameters.AddWithValue("OPOthers", Me.tbxOPOthers.Text)
                    'oCmd.Parameters.AddWithValue("OPPosition", Me.ddlOPPosition.SelectedValue)
                    'oCmd.Parameters.AddWithValue("TestFlow", Me.ddlTestFlow.SelectedValue)
                    'oCmd.Parameters.AddWithValue("DUT", GetDUT())
                    'oCmd.Parameters.AddWithValue("BoxNo", Me.tbxBoardBox.Text)
                    'oCmd.Parameters.AddWithValue("SubDUT", Me.tbxSubDUT.Text)
                    'oCmd.Parameters.AddWithValue("Freq", Me.tbxFreq.Text)
                    'oCmd.Parameters.AddWithValue("AQI", rdbAQI.SelectedValue)
                    'oCmd.Parameters.AddWithValue("Andon", rdbAndon.SelectedValue)
                    'oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())
                    'oCmd.Parameters.AddWithValue("OPBMUnitID", DDLOPBMUnitID.SelectedValue)
                    'oCmd.Parameters.AddWithValue("RequestItem", ddlRequestItem.SelectedItem.Text)
                    '*******************************

                    'Temporary remove this function due to changes made in the BoxNo testboards 6/21/2021
                    'oCmd.Parameters.AddWithValue("BinCat", Me.tbxBinCat.Text)

                    'Temporary remove this function due to changes made in the BoxNo testboards 6/18/2021
                    'oCmd.Parameters.AddWithValue("BoxNo", Me.tbxBoxNo1.Text & "," & tbxBoxNo2.Text & "," & tbxBoxNo3.Text & "," & tbxBoxNo4.Text & "," & tbxBoxNo5.Text & "," & tbxBoxNo6.Text & "," & tbxBoxNo7.Text & "," & tbxBoxNo8.Text)


                    oCmd.Parameters.AddWithValue("t_GLJudgment", Me.tbxGLJudgment.Text)
                    oCmd.Parameters.AddWithValue("t_TEJudgment", Me.tbxTEJudgment.Text)
                    oCmd.Parameters.AddWithValue("d_GLJudgment", Me.ddGLJudgment.SelectedValue)
                    oCmd.Parameters.AddWithValue("d_TEJudgment", Me.ddTEJudgment.SelectedValue)

                    oCmd.Parameters.AddWithValue("ItemTotalQTYData", Me.GetItemTotalQTYData())

                    oCmd.Parameters.AddWithValue("ExternalAccessoriesData", Me.GetExternalAccessoriesData())
                    oCmd.Parameters.AddWithValue("GLAndon", rdbGLAndon.SelectedValue)
                    oCmd.Parameters.AddWithValue("GLAndon2", rdbGLAndon2.SelectedValue)

                    'Details of PM
                    oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                    oCmd.Parameters.AddWithValue("Why1", Me.tbxWhy1.Text)
                    oCmd.Parameters.AddWithValue("Why2", Me.tbxWhy2.Text)
                    oCmd.Parameters.AddWithValue("Why3", Me.tbxWhy3.Text)
                    oCmd.Parameters.AddWithValue("Why4", Me.ddlWhy4.Text)
                    oCmd.Parameters.AddWithValue("Why5", Me.tbxWhy5.Text)
                    'Treatment and Countermeasure
                    oCmd.Parameters.AddWithValue("Treatment1", Me.tbxTreatment1.Text)
                    oCmd.Parameters.AddWithValue("Treatment2", Me.tbxTreatment2.Text)
                    oCmd.Parameters.AddWithValue("Treatment3", Me.tbxTreatment3.Text)
                    oCmd.Parameters.AddWithValue("Treatment4", Me.tbxTreatment4.Text)
                    oCmd.Parameters.AddWithValue("Treatment5", Me.tbxTreatment5.Text)
                    oCmd.Parameters.AddWithValue("Treatment6", Me.tbxTreatment6.Text)
                    oCmd.Parameters.AddWithValue("Treatment7", Me.tbxTreatment7.Text)
                    oCmd.Parameters.AddWithValue("Treatment8", Me.tbxTreatment8.Text)
                    oCmd.Parameters.AddWithValue("Treatment9", Me.tbxTreatment9.Text)
                    oCmd.Parameters.AddWithValue("Treatment10", Me.tbxTreatment10.Text)

                    'Work Details

                    oCmd.Parameters.AddWithValue("DataHandlerCounter", GetDataHandlerCounter())
                    oCmd.Parameters.AddWithValue("UntestedSample", GetUntestedSample())

                    oCmd.Parameters.AddWithValue("WD1", Me.tbxWD1.Text)
                    oCmd.Parameters.AddWithValue("WD2", Me.tbxWD2.Text)
                    oCmd.Parameters.AddWithValue("WD3", Me.tbxWD3.Text)
                    oCmd.Parameters.AddWithValue("WD4", Me.tbxWD4.Text)
                    oCmd.Parameters.AddWithValue("WD5", Me.tbxWD5.Text)
                    oCmd.Parameters.AddWithValue("WD6", Me.tbxWD6.Text)
                    oCmd.Parameters.AddWithValue("WD7", Me.tbxWD7.Text)
                    oCmd.Parameters.AddWithValue("WD8", Me.tbxWD8.Text)
                    oCmd.Parameters.AddWithValue("WD9", Me.tbxWD9.Text)
                    oCmd.Parameters.AddWithValue("WD10", Me.tbxWD10.Text)

                    oCmd.Parameters.AddWithValue("WAcc1", Me.tbxWAcc1.Text)
                    oCmd.Parameters.AddWithValue("WAcc2", Me.tbxWAcc2.Text)
                    oCmd.Parameters.AddWithValue("WAcc3", Me.tbxWAcc3.Text)
                    oCmd.Parameters.AddWithValue("WAcc4", Me.tbxWAcc4.Text)
                    oCmd.Parameters.AddWithValue("WAcc5", Me.tbxWAcc5.Text)
                    oCmd.Parameters.AddWithValue("WAcc6", Me.tbxWAcc6.Text)
                    oCmd.Parameters.AddWithValue("WAcc7", Me.tbxWAcc7.Text)
                    oCmd.Parameters.AddWithValue("WAcc8", Me.tbxWAcc8.Text)
                    oCmd.Parameters.AddWithValue("WAcc9", Me.tbxWAcc9.Text)
                    oCmd.Parameters.AddWithValue("WAcc10", Me.tbxWAcc10.Text)

                    'Work Details Start Date/Time Saving rev 10/12/2021===========================================================
                    Dim StDateTime1 As String
                    StDateTime1 = CheckDatetimeSave(Me.tbxWDate1, Me.tbxTime1, Me.tbxWD1.Text)
                    oCmd.Parameters.AddWithValue("WDate1", If(String.IsNullOrWhiteSpace(StDateTime1), DBNull.Value, StDateTime1))

                    Dim StDateTime2 As String
                    StDateTime2 = CheckDatetimeSave(Me.tbxWDate2, Me.tbxTime2, Me.tbxWD2.Text)
                    oCmd.Parameters.AddWithValue("WDate2", If(String.IsNullOrWhiteSpace(StDateTime2), DBNull.Value, StDateTime2))

                    Dim StDateTime3 As String
                    StDateTime3 = CheckDatetimeSave(Me.tbxWDate3, Me.tbxTime3, Me.tbxWD3.Text)
                    oCmd.Parameters.AddWithValue("WDate3", If(String.IsNullOrWhiteSpace(StDateTime3), DBNull.Value, StDateTime3))

                    Dim StDateTime4 As String
                    StDateTime4 = CheckDatetimeSave(Me.tbxWDate4, Me.tbxTime4, Me.tbxWD4.Text)
                    oCmd.Parameters.AddWithValue("WDate4", If(String.IsNullOrWhiteSpace(StDateTime4), DBNull.Value, StDateTime4))

                    Dim StDateTime5 As String
                    StDateTime5 = CheckDatetimeSave(Me.tbxWDate5, Me.tbxTime5, Me.tbxWD5.Text)
                    oCmd.Parameters.AddWithValue("WDate5", If(String.IsNullOrWhiteSpace(StDateTime5), DBNull.Value, StDateTime5))

                    Dim StDateTime6 As String
                    StDateTime6 = CheckDatetimeSave(Me.tbxWDate6, Me.tbxTime6, Me.tbxWD6.Text)
                    oCmd.Parameters.AddWithValue("WDate6", If(String.IsNullOrWhiteSpace(StDateTime6), DBNull.Value, StDateTime6))

                    Dim StDateTime7 As String
                    StDateTime7 = CheckDatetimeSave(Me.tbxWDate7, Me.tbxTime7, Me.tbxWD7.Text)
                    oCmd.Parameters.AddWithValue("WDate7", If(String.IsNullOrWhiteSpace(StDateTime7), DBNull.Value, StDateTime7))

                    Dim StDateTime8 As String
                    StDateTime8 = CheckDatetimeSave(Me.tbxWDate8, Me.tbxTime8, Me.tbxWD8.Text)
                    oCmd.Parameters.AddWithValue("WDate8", If(String.IsNullOrWhiteSpace(StDateTime8), DBNull.Value, StDateTime8))

                    Dim StDateTime9 As String
                    StDateTime9 = CheckDatetimeSave(Me.tbxWDate9, Me.tbxTime9, Me.tbxWD9.Text)
                    oCmd.Parameters.AddWithValue("WDate9", If(String.IsNullOrWhiteSpace(StDateTime9), DBNull.Value, StDateTime9))

                    Dim StDateTime10 As String
                    StDateTime10 = CheckDatetimeSave(Me.tbxWDate10, Me.tbxTime10, Me.tbxWD10.Text)
                    oCmd.Parameters.AddWithValue("WDate10", If(String.IsNullOrWhiteSpace(StDateTime10), DBNull.Value, StDateTime10))

                    'oCmd.Parameters.AddWithValue("WDate2", If(Me.tbxWD2.Text = "", DBNull.Value, Me.tbxWDate2.Text))
                    'oCmd.Parameters.AddWithValue("WDate3", If(Me.tbxWD3.Text = "", DBNull.Value, Me.tbxWDate3.Text))
                    'oCmd.Parameters.AddWithValue("WDate4", If(Me.tbxWD4.Text = "", DBNull.Value, Me.tbxWDate4.Text))
                    'oCmd.Parameters.AddWithValue("WDate5", If(Me.tbxWD5.Text = "", DBNull.Value, Me.tbxWDate5.Text))
                    'oCmd.Parameters.AddWithValue("WDate6", If(Me.tbxWD6.Text = "", DBNull.Value, Me.tbxWDate6.Text))
                    'oCmd.Parameters.AddWithValue("WDate7", If(Me.tbxWD7.Text = "", DBNull.Value, Me.tbxWDate7.Text))
                    'oCmd.Parameters.AddWithValue("WDate8", If(Me.tbxWD8.Text = "", DBNull.Value, Me.tbxWDate8.Text))
                    'oCmd.Parameters.AddWithValue("WDate9", If(Me.tbxWD9.Text = "", DBNull.Value, Me.tbxWDate9.Text))
                    'oCmd.Parameters.AddWithValue("WDate10", If(Me.tbxWD10.Text = "", DBNull.Value, Me.tbxWDate10.Text))
                    '=============================================================================================================

                    Dim EndDateTime1 As String
                    EndDateTime1 = CheckDatetimeSave(Me.tbxDate1End, tbxTime1End, Me.tbxWD1.Text)
                    oCmd.Parameters.AddWithValue("WDDate1End", If(String.IsNullOrWhiteSpace(EndDateTime1), DBNull.Value, EndDateTime1))

                    Dim EndDateTime2 As String
                    EndDateTime2 = CheckDatetimeSave(Me.tbxDate2End, tbxTime2End, Me.tbxWD2.Text)
                    oCmd.Parameters.AddWithValue("WDDate2End", If(String.IsNullOrWhiteSpace(EndDateTime2), DBNull.Value, EndDateTime2))

                    Dim EndDateTime3 As String
                    EndDateTime3 = CheckDatetimeSave(Me.tbxDate3End, tbxTime3End, Me.tbxWD3.Text)
                    oCmd.Parameters.AddWithValue("WDDate3End", If(String.IsNullOrWhiteSpace(EndDateTime3), DBNull.Value, EndDateTime3))

                    Dim EndDateTime4 As String
                    EndDateTime4 = CheckDatetimeSave(Me.tbxDate4End, tbxTime4End, Me.tbxWD4.Text)
                    oCmd.Parameters.AddWithValue("WDDate4End", If(String.IsNullOrWhiteSpace(EndDateTime4), DBNull.Value, EndDateTime4))

                    Dim EndDateTime5 As String
                    EndDateTime5 = CheckDatetimeSave(Me.tbxDate5End, tbxTime5End, Me.tbxWD5.Text)
                    oCmd.Parameters.AddWithValue("WDDate5End", If(String.IsNullOrWhiteSpace(EndDateTime5), DBNull.Value, EndDateTime5))

                    Dim EndDateTime6 As String
                    EndDateTime6 = CheckDatetimeSave(Me.tbxDate6End, tbxTime6End, Me.tbxWD6.Text)
                    oCmd.Parameters.AddWithValue("WDDate6End", If(String.IsNullOrWhiteSpace(EndDateTime6), DBNull.Value, EndDateTime6))

                    Dim EndDateTime7 As String
                    EndDateTime7 = CheckDatetimeSave(Me.tbxDate7End, tbxTime7End, Me.tbxWD7.Text)
                    oCmd.Parameters.AddWithValue("WDDate7End", If(String.IsNullOrWhiteSpace(EndDateTime7), DBNull.Value, EndDateTime7))

                    Dim EndDateTime8 As String
                    EndDateTime8 = CheckDatetimeSave(Me.tbxDate8End, tbxTime8End, Me.tbxWD8.Text)
                    oCmd.Parameters.AddWithValue("WDDate8End", If(String.IsNullOrWhiteSpace(EndDateTime8), DBNull.Value, EndDateTime8))

                    Dim EndDateTime9 As String
                    EndDateTime9 = CheckDatetimeSave(Me.tbxDate9End, tbxTime9End, Me.tbxWD9.Text)
                    oCmd.Parameters.AddWithValue("WDDate9End", If(String.IsNullOrWhiteSpace(EndDateTime9), DBNull.Value, EndDateTime9))

                    Dim EndDateTime10 As String
                    EndDateTime10 = CheckDatetimeSave(Me.tbxDate10End, tbxTime10End, Me.tbxWD10.Text)
                    oCmd.Parameters.AddWithValue("WDDate10End", If(String.IsNullOrWhiteSpace(EndDateTime10), DBNull.Value, EndDateTime10))

                    'oCmd.Parameters.AddWithValue("WDDate2End", If(Me.tbxDate2End.Text = "", DBNull.Value, Me.tbxDate2End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate3End", If(Me.tbxDate3End.Text = "", DBNull.Value, Me.tbxDate3End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate4End", If(Me.tbxDate4End.Text = "", DBNull.Value, Me.tbxDate4End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate5End", If(Me.tbxDate5End.Text = "", DBNull.Value, Me.tbxDate5End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate6End", If(Me.tbxDate6End.Text = "", DBNull.Value, Me.tbxDate6End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate7End", If(Me.tbxDate7End.Text = "", DBNull.Value, Me.tbxDate7End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate8End", If(Me.tbxDate8End.Text = "", DBNull.Value, Me.tbxDate8End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate9End", If(Me.tbxDate9End.Text = "", DBNull.Value, Me.tbxDate9End.Text))
                    'oCmd.Parameters.AddWithValue("WDDate10End", If(Me.tbxDate10End.Text = "", DBNull.Value, Me.tbxDate10End.Text))
                    '=============================================================================================================

                    'Had to add this due to button update for the WorkDetails. 7/1/2021
                    WorkDetailsButtonEnable()

                    'Checking the socket pd if it has status have datetime. 7/2/2021
                    If lblSocketPDOnHold_Date.Text = "" And lblSocketPDOnHold_Release.Text = "" And Me.lblBMStatusID.Text = "4" Then
                        oCmd.Parameters.AddWithValue("SKCTPDOnHoldDate", DateTime.Now.ToString())
                        oCmd.Parameters.AddWithValue("SKCTPDReleaseDate", DateTime.Now.ToString())
                        oCmd.Parameters.AddWithValue("TotalSKCTPDtime", 0)
                    Else
                        oCmd.Parameters.AddWithValue("SKCTPDOnHoldDate", IIf(lblSocketPDOnHold_Date.Text = "", DBNull.Value, lblSocketPDOnHold_Date.Text))
                        oCmd.Parameters.AddWithValue("SKCTPDReleaseDate", IIf(lblSocketPDOnHold_Release.Text = "", DBNull.Value, lblSocketPDOnHold_Release.Text))
                        oCmd.Parameters.AddWithValue("TotalSKCTPDtime", IIf(lblTotalSocketPDtime.Text = "", 0, lblTotalSocketPDtime.Text))
                    End If
                    '=====================================================================================================================

                    oCmd.Parameters.AddWithValue("ChangePartsName1", Me.tbxChangePartsName1.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsName2", Me.tbxChangePartsName2.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsName3", Me.tbxChangePartsName3.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsName4", Me.tbxChangePartsName4.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsName5", Me.tbxChangePartsName5.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsType1", Me.tbxChangePartsType1.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsType2", Me.tbxChangePartsType2.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsType3", Me.tbxChangePartsType3.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsType4", Me.tbxChangePartsType4.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsType5", Me.tbxChangePartsType5.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsQty1", Me.tbxChangePartsQty1.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsQty2", Me.tbxChangePartsQty2.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsQty3", Me.tbxChangePartsQty3.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsQty4", Me.tbxChangePartsQty4.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsQty5", Me.tbxChangePartsQty5.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsNewReworked1", Me.rblChangePartsNewReworked1.SelectedValue)
                    oCmd.Parameters.AddWithValue("ChangePartsNewReworked2", Me.rblChangePartsNewReworked2.SelectedValue)
                    oCmd.Parameters.AddWithValue("ChangePartsNewReworked3", Me.rblChangePartsNewReworked3.SelectedValue)
                    oCmd.Parameters.AddWithValue("ChangePartsNewReworked4", Me.rblChangePartsNewReworked4.SelectedValue)
                    oCmd.Parameters.AddWithValue("ChangePartsNewReworked5", Me.rblChangePartsNewReworked5.SelectedValue)
                    oCmd.Parameters.AddWithValue("ChangePartsInsNewReworked1", Me.rblChangePartsInsNewReworked1.SelectedValue)
                    oCmd.Parameters.AddWithValue("ChangePartsInsNewReworked2", Me.rblChangePartsInsNewReworked2.SelectedValue)
                    oCmd.Parameters.AddWithValue("ChangePartsInsNewReworked3", Me.rblChangePartsInsNewReworked3.SelectedValue)
                    oCmd.Parameters.AddWithValue("ChangePartsInsNewReworked4", Me.rblChangePartsInsNewReworked4.SelectedValue)
                    oCmd.Parameters.AddWithValue("ChangePartsInsNewReworked5", Me.rblChangePartsInsNewReworked5.SelectedValue)
                    oCmd.Parameters.AddWithValue("ChangePartsDate1", If(Me.tbxChangePartsDate1.Text = "", DBNull.Value, Me.tbxChangePartsDate1.Text))
                    oCmd.Parameters.AddWithValue("ChangePartsDate2", If(Me.tbxChangePartsDate2.Text = "", DBNull.Value, Me.tbxChangePartsDate2.Text))
                    oCmd.Parameters.AddWithValue("ChangePartsDate3", If(Me.tbxChangePartsDate3.Text = "", DBNull.Value, Me.tbxChangePartsDate3.Text))
                    oCmd.Parameters.AddWithValue("ChangePartsDate4", If(Me.tbxChangePartsDate4.Text = "", DBNull.Value, Me.tbxChangePartsDate4.Text))
                    oCmd.Parameters.AddWithValue("ChangePartsDate5", If(Me.tbxChangePartsDate5.Text = "", DBNull.Value, Me.tbxChangePartsDate5.Text))
                    oCmd.Parameters.AddWithValue("ChangePartsMonthDay1", Me.tbxChangePartsMonths1.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsMonthDay2", Me.tbxChangePartsMonths2.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsMonthDay3", Me.tbxChangePartsMonths3.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsMonthDay4", Me.tbxChangePartsMonths4.Text)
                    oCmd.Parameters.AddWithValue("ChangePartsMonthDay5", Me.tbxChangePartsMonths5.Text)

                    If True Then

                    End If

                    'Summary
                    Dim strPMCategory As String = Me.ddlOPClassification.SelectedValue
                    If ddlPMCategory.SelectedValue <> ddlOPClassification.SelectedValue Then
                        strPMCategory = Me.ddlPMCategory.SelectedValue
                    End If

                    oCmd.Parameters.AddWithValue("BMContentID", Me.ddlBMContentID.SelectedValue)
                    oCmd.Parameters.AddWithValue("BMUnitID", Me.ddlBMUnitID.SelectedValue)
                    oCmd.Parameters.AddWithValue("BMPointID", Me.ddlBMPointID.SelectedValue)
                    oCmd.Parameters.AddWithValue("BMWorkContentID", Me.ddlBMWorkContentID.SelectedValue)
                    oCmd.Parameters.AddWithValue("BMCauseID", Me.ddlBMCauseID.SelectedValue)
                    oCmd.Parameters.AddWithValue("PrevMeasureID", Me.ddlPrevMeasureID.SelectedValue)
                    oCmd.Parameters.AddWithValue("PMRemarks", Me.ddlPMRemarks.Text)
                    Dim a As String = ddBMCase.SelectedValue
                    oCmd.Parameters.AddWithValue("BMCaseID", ddBMCase.SelectedValue)
                    oCmd.Parameters.AddWithValue("PMAndon", Me.rdbPMAndon.SelectedValue)

                    'Machine History

                    If (isTSCExist(ddlRequestItem.SelectedValue)) Then
                        oCmd.Parameters.AddWithValue("TSCData", GetTSCData())
                    Else
                        oCmd.Parameters.AddWithValue("TSCData", "")
                    End If

                    'If (isOCAPExist(ddlRequestItem.SelectedValue)) Then
                    '    oCmd.Parameters.AddWithValue("OCAPData", GetOCAPData())
                    'Else
                    '    oCmd.Parameters.AddWithValue("OCAPData", "")
                    'End If

                    Dim strBMCategory As String = Me.ddlPMCategory.SelectedValue
                    If Me.ddlAcceditorBMCategory.SelectedValue <> Me.ddlPMCategory.SelectedValue Then
                        strPMCategory = Me.ddlAcceditorBMCategory.SelectedValue
                        strBMCategory = Me.ddlAcceditorBMCategory.SelectedValue
                    End If

                    Dim strFourM As String = Me.ddl4m.SelectedValue
                    If Me.ddl4m.SelectedValue <> Me.ddlAccreditorI4MID.SelectedValue And (Me.ddl4m.SelectedIndex <> 0 And Me.ddlAccreditorI4MID.SelectedIndex <> 0) Then
                        strFourM = Me.ddlAccreditorI4MID.SelectedValue
                    End If

                    oCmd.Parameters.AddWithValue("FourM", strFourM)

                    'oCmd.Parameters.AddWithValue("PMCategoryID", strPMCategory)

                    oCmd.Parameters.AddWithValue("BMCategoryID", strBMCategory)

                    oCmd.Parameters.AddWithValue("AcredPMCategoryID", Me.ddlAcceditorBMCategory.SelectedValue)

                    oCmd.Parameters.AddWithValue("AcredBMContentID", "")
                    oCmd.Parameters.AddWithValue("AcredBMCaseID", Me.ddlAccRequestItem.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMMCUnitID", Me.ddlACCBMUnitID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMMCUnitSpeciID", Me.ddlBMUnitSpciID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMPointID", Me.ddlBMACCPointID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMWorkContentID", Me.ddlBMACCWorkContentID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMCauseID", Me.ddlBMACCCauseID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredBMCauseSpeciID", Me.ddlBMACCCauseSpeciID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredPREVMeasureID", Me.ddlACCPrevMeasureID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AcredbmID", "0")
                    oCmd.Parameters.AddWithValue("AcredINSPN", Me.ddlAcredINSPN.SelectedValue)
                    oCmd.Parameters.AddWithValue("BMINSPN", Me.ddlBMINSPN.SelectedValue)

                    oCmd.Parameters.AddWithValue("AccreditorI4MID", Me.ddlAccreditorI4MID.SelectedValue)
                    oCmd.Parameters.AddWithValue("AccreditorRemarks", Me.tbxAccreditorRemarks.Text)

                    oCmd.Parameters.AddWithValue("AccreCommentBy", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("AccreCommentDate", DateTime.Now)


                    oCmd.Parameters.AddWithValue("SectionRemarks", Me.tbxSectRemarks.Text)
                    oCmd.Parameters.AddWithValue("DeptManRemarks", Me.tbxDeptManager.Text)

                    oCmd.Parameters.AddWithValue("AccreditorPMReply", Me.tbxAccreditorPMReply.Text)

                    'TE
                    oCmd.Parameters.AddWithValue("TEReceived", Me.tbxTEReceived.Text)
                    oCmd.Parameters.AddWithValue("DropICCheck", Me.tbxDropICCheck.Text)
                    oCmd.Parameters.AddWithValue("DropICTreatedBy", Me.tbxDropICTreatedBy.Text)
                    oCmd.Parameters.AddWithValue("ReqTestNoNG", Me.tbxReqTestNoNG.Text)
                    oCmd.Parameters.AddWithValue("CheckItemData", Me.GetCheckItemData())
                    oCmd.Parameters.AddWithValue("AdjustedRecordData", Me.GetAdjustedRecordData())
                    oCmd.Parameters.AddWithValue("LotSampleNG", Me.tbxLotSampleNG1.Text)
                    oCmd.Parameters.AddWithValue("LotSampleUntested", Me.tbxLotSampleUntested1.Text)
                    oCmd.Parameters.AddWithValue("LotSampleTTL", Me.tbxLotSampleUntested1.Text)
                    oCmd.Parameters.AddWithValue("LotSampleConfirmation", Me.tbxLotSampleConfirmation1.Text)
                    oCmd.Parameters.AddWithValue("FourMData", Me.Get4MData())
                    oCmd.Parameters.AddWithValue("PMUnknown", Me.tbxPMUnknown.Text)
                    oCmd.Parameters.AddWithValue("QualityCheckData", Me.GetQualityCheckData())
                    oCmd.Parameters.AddWithValue("QcJudgement", Me.GetQualityCheckData_QC())
                    oCmd.Parameters.AddWithValue("LotSlipvsOIS", Me.tbxLotSlipvsOIS.Text)
                    oCmd.Parameters.AddWithValue("LoadOIS", Me.tbxLoadOIS.Text)
                    oCmd.Parameters.AddWithValue("LoadTestFlow", Me.tbxLoadTestFlow.Text)
                    oCmd.Parameters.AddWithValue("FTADisk", Me.tbxFTADisk.Text)
                    oCmd.Parameters.AddWithValue("ExternalAccessories", Me.tbxExternalAccessories.Text)
                    oCmd.Parameters.AddWithValue("ExternalAccessories_B", Me.tbxExternalAccessories_B.Text)
                    oCmd.Parameters.AddWithValue("LastTestNoCheck", Me.tbxLastTestNoCheck.Text)
                    oCmd.Parameters.AddWithValue("DropICCheckAfterWork", Me.tbxDropICCheckAfterWork.Text)
                    oCmd.Parameters.AddWithValue("DropICCheckBy", Me.tbxDropICCheckBy.Text)
                    oCmd.Parameters.AddWithValue("BoxChangedfrom", Me.tbxBoxChangedfrom.Text)
                    oCmd.Parameters.AddWithValue("BoxChangedTo", Me.tbxBoxChangedTo.Text)
                    oCmd.Parameters.AddWithValue("TesterChangeFrom", Me.tbxTesterChangeFrom.Text)
                    oCmd.Parameters.AddWithValue("TesterChangeTo", Me.tbxTesterChangeTo.Text)
                    oCmd.Parameters.AddWithValue("QItemsYN1", Me.ddlQItemsYN1.Text)
                    oCmd.Parameters.AddWithValue("QItemsYN2", Me.ddlQItemsYN2.Text)
                    oCmd.Parameters.AddWithValue("QItemsYN3", Me.ddlQItemsYN3.Text)
                    oCmd.Parameters.AddWithValue("QItemsYN4", Me.ddlQItemsYN4.Text)
                    oCmd.Parameters.AddWithValue("QItemsNoIC", Me.ddlQItemsNoIC.Text)
                    oCmd.Parameters.AddWithValue("QAction", Me.tbxQAction.Text)
                    oCmd.Parameters.AddWithValue("QItemsYN5", Me.ddlQItemsYN5.Text)
                    oCmd.Parameters.AddWithValue("Probe", Me.ddProbe.Text)
                    oCmd.Parameters.AddWithValue("ProbeGL", Me.txtProbeCheckBy.Text)
                    oCmd.Parameters.AddWithValue("MittomonaiClaim", Me.ddlMittomonaiClaim.SelectedValue)

                    oCmd.Parameters.AddWithValue("StopAddressX", Me.tbxStoAdX.Text)
                    oCmd.Parameters.AddWithValue("StopAddressY", Me.tbxStoAdY.Text)
                    oCmd.Parameters.AddWithValue("TEX", Me.tbxTEX.Text)
                    oCmd.Parameters.AddWithValue("TEY", Me.tbxTEY.Text)
                    oCmd.Parameters.AddWithValue("PDGLX", Me.tbxPDGLX.Text)
                    oCmd.Parameters.AddWithValue("PDGLY", Me.tbxPDGLY.Text)
                    oCmd.Parameters.AddWithValue("WaferMapAnswer", Me.tbxWaferMapA.Text)
                    oCmd.Parameters.AddWithValue("WaferMapNOD", Me.tbxWaferMapNOD.Text)

                    'EDS-CSP Save button request save filter
                    If Me.txtReqProc.Text = "EDS" Then

                        oCmd.Parameters.AddWithValue("OverDriveBefore", Me.txtOverDriveBefore.Text)
                        oCmd.Parameters.AddWithValue("OverDriveAFter", Me.txtOverDriveAFter.Text)
                        oCmd.Parameters.AddWithValue("EDSCSP1quality", Me.tbxEDSCSP1quality.SelectedValue)
                        oCmd.Parameters.AddWithValue("EDSCS1Pprod", Me.tbxEDSCS1Pprod.SelectedValue)

                    Else

                        oCmd.Parameters.AddWithValue("OverDriveBefore", "N/A")
                        oCmd.Parameters.AddWithValue("OverDriveAFter", "N/A")
                        oCmd.Parameters.AddWithValue("EDSCSP1quality", "N/A")
                        oCmd.Parameters.AddWithValue("EDSCS1Pprod", "N/A")

                    End If

                    oCmd.Parameters.AddWithValue("WDSetupQty", Me.txtWDSetupQty.Text)
                    oCmd.Parameters.AddWithValue("WDWIPQty", Me.txtWDWIPQty.Text)
                    oCmd.Parameters.AddWithValue("WDBoxBoardQty", Me.txtWDBoxBoardQty.Text)

                    oCmd.Parameters.AddWithValue("GLStamp", Me.inAccountNo)
                    oCmd.Parameters.AddWithValue("RequestTo", Me.tbxRequestTo.Text)
                    oCmd.Parameters.AddWithValue("GLConfi", Me.tbxGLConf.Text)

                    If Me.tbxGLConf.Text <> "" Then
                        oCmd.Parameters.AddWithValue("GLConfi_Date", DateTime.Now)
                    Else
                        oCmd.Parameters.AddWithValue("GLConfi_Date", "")
                    End If


                    oCmd.Parameters.AddWithValue("Remarks", Me.tbxRemarksGL.Text)
                    oCmd.Parameters.AddWithValue("ChangingPoint", Me.tbxChangePoint.Text)


                    oConn.Open()

                    oCmd.ExecuteNonQuery()

                    oConn.Close()


                End Using
            End Using

        End If

        'this will update evidence Troubleshooting Checksheet Confirmation
        'Me.PMUpdateEMTCSC()

    End Sub

    Private Function GetExternalAccessoriesData() As Object
        Dim strData As String = ""
        strData += Me.tbxExternalAccessories0.Text & "," & Me.tbxExternalAccessories_B0.Text
        strData += "|" & Me.tbxExternalAccessories1.Text & "," & Me.tbxExternalAccessories_B1.Text
        strData += "|" & Me.tbxExternalAccessories2.Text & "," & Me.tbxExternalAccessories_B2.Text
        strData += "|" & Me.tbxExternalAccessories3.Text & "," & Me.tbxExternalAccessories_B3.Text
        Return strData
    End Function

    Private Function GetUntestedSample() As String
        'Update this item in the adjustment made in the table. 4/18/2022
        Dim strData As String = ""
        strData += Me.tbxLotSampleNG1.Text & "," & Me.tbxLotSampleUntested1.Text & "," & Me.tbxLotSampleTTL1.Text & "," & Me.tbxLotSampleConfirmation1.Text & "," & Me.tbxNGU1.Text
        strData += "|" & Me.tbxLotSampleNG2.Text & "," & Me.tbxLotSampleUntested2.Text & "," & Me.tbxLotSampleTTL2.Text & "," & Me.tbxLotSampleConfirmation2.Text & "," & Me.tbxNGU2.Text
        strData += "|" & Me.tbxLotSampleNG3.Text & "," & Me.tbxLotSampleUntested3.Text & "," & Me.tbxLotSampleTTL3.Text & "," & Me.tbxLotSampleConfirmation3.Text & "," & Me.tbxNGU3.Text
        strData += "|" & Me.tbxLotSampleNG4.Text & "," & Me.tbxLotSampleUntested4.Text & "," & Me.tbxLotSampleTTL4.Text & "," & Me.tbxLotSampleConfirmation4.Text & "," & Me.tbxNGU4.Text
        strData += "|" & Me.tbxLotSampleNG5.Text & "," & Me.tbxLotSampleUntested5.Text & "," & Me.tbxLotSampleTTL5.Text & "," & Me.tbxLotSampleConfirmation5.Text & "," & Me.tbxNGU5.Text
        Return strData
    End Function

    Private Function GetDataHandlerCounter() As String
        Dim strData As String = ""
        strData += Me.tbxA1.Text & "," & Me.tbxB1.Text & "," & Me.tbxC1.Text & "," & Me.tbxD1.Text & "," & Me.tbxE1.Text & "," & Me.tbxV1.Text
        strData += "|" & Me.tbxA2.Text & "," & Me.tbxB2.Text & "," & Me.tbxC2.Text & "," & Me.tbxD2.Text & "," & Me.tbxE2.Text & "," & Me.tbxV2.Text
        strData += "|" & Me.tbxA3.Text & "," & Me.tbxB3.Text & "," & Me.tbxC3.Text & "," & Me.tbxD3.Text & "," & Me.tbxE3.Text & "," & Me.tbxV3.Text
        strData += "|" & Me.tbxA4.Text & "," & Me.tbxB4.Text & "," & Me.tbxC4.Text & "," & Me.tbxD4.Text & "," & Me.tbxE4.Text & "," & Me.tbxV4.Text
        strData += "|" & Me.tbxA5.Text & "," & Me.tbxB5.Text & "," & Me.tbxC5.Text & "," & Me.tbxD5.Text & "," & Me.tbxE5.Text & "," & Me.tbxV5.Text
        Return strData
    End Function

    Private Function GetConCheckData() As String
        Dim strData As String = ""
        'strData += Me.ddlConChecker1.SelectedValue & "," & Me.ddlConChecker2.SelectedValue & "," & Me.ddlConChecker3.SelectedValue & "," & Me.ddlConChecker4.SelectedValue

        Return strData
    End Function

    Protected Sub btnPMSaveData_Click(sender As Object, e As EventArgs) Handles btnPMSaveData.Click

        'Add error trapping so that it could save if ever encountered Error 1/28/2021
        Try
            PMSaveBMData() 'Save BM Informations
        Catch ex As Exception
            Dim message As String = "[ERROR IN SAVING] - Please kindy check data for Invalid value. "
            Dim Script As String = "<script type='text/javascript'> alert('" + message + "');</script>"
            ClientScript.RegisterClientScriptBlock(Me.GetType(), "AlertBox", Script)
            Exit Sub
        End Try
        'Response.Redirect("~/TEDashBoard.aspx")

    End Sub

    Protected Sub btnPESaveData_Click(sender As Object, e As EventArgs) Handles btnPESaveData.Click
        Me.PMSaveBMData()
        'Response.Redirect("~/TEDashBoard.aspx")
    End Sub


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
            'PMSaveBMData() 'Save BM Data 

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

            'If Me.rblisValidRequest.SelectedValue = "Invalid" Then
            '    WBInvalid(_bmReference)
            'Else
            '    WBOngoingPE(Me.inAccountNo, DateTime.Now, _bmReference)
            'End If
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
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBPEDone(Me.inAccountNo, DateTime.Now, _bmReference)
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
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBPEDone(Me.inAccountNo, DateTime.Now, _bmReference)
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

    Protected Sub tbxLOTNo_TextChanged(sender As Object, e As EventArgs) Handles tbxLOTNo.TextChanged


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

    Private Function GetMaintenanceHistory(machineNo As String) As DataTable
        Dim history As New DataTable()
        If String.IsNullOrWhiteSpace(machineNo) Then Return history

        Using connection As New SqlConnection(connStr)
            Using command As New SqlCommand("SELECT bmID, PMCategory, TesterNo, DeviceName, LOTNo, BoxNo, RequestedBy, TimeOfRequest, RepairedByEnd, ReqTestNoNG, QAction, BMCase, BMTEUnit, BMPoint, BMWorkContent, BMCause, PREVMeasure FROM dbo.gridTEMachineHistory_ver2 WHERE MCNo = @MCNo ORDER BY TimeOfRequest DESC, bmID DESC", connection)
                command.Parameters.Add("@MCNo", SqlDbType.VarChar, 20).Value = machineNo
                Using adapter As New SqlDataAdapter(command)
                    adapter.Fill(history)
                End Using
            End Using
        End Using
        Return history
    End Function

    Private Sub LoadBMList(machineNo As String, Optional pageIndex As Integer = 0)
        ViewState("MaintenanceHistoryMachine") = machineNo
        Dim history As DataTable = GetMaintenanceHistory(machineNo)
        Dim lastPageIndex As Integer = Math.Max(0, (history.Rows.Count - 1) \ GridView1.PageSize)
        GridView1.PageIndex = Math.Max(0, Math.Min(pageIndex, lastPageIndex))
        GridView1.DataSource = history
        GridView1.DataBind()
    End Sub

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


    ' Reuse the existing checklist space, leaving the adjacent judgments untouched.
    ' Capture values before clearing the old input ranges; the PDF and Excel share this layout.
    Private Sub ApplyBMChecklistLayout(workbook As ExcelFile, process As String, bmId As String)
        If process <> "EDS" AndAlso process <> "FT" Then Return

        Dim sheet As ExcelWorksheet = workbook.Worksheets(0)
        Dim historical As New System.Collections.Generic.List(Of System.Collections.Generic.KeyValuePair(Of String, String))
        Dim eds As Boolean = process = "EDS"
        Dim fields As String(,) = If(eds,
            New String(,) {{"N61", "Device confirmation"}, {"N62", "Program confirmation"}, {"Y62", "Test flow"}, {"O63", "A-Disk / system version"}, {"S65", "External equipment A"}, {"X65", "External equipment B"}, {"L66", "Last test number"}, {"M75", "Tester CPU serial number"}, {"M76", "Overdrive before"}, {"V76", "Overdrive after"}, {"K78", "Box changed from"}, {"S78", "Box changed to"}, {"L79", "Tester changed from"}, {"U79", "Tester changed to"}, {"P84", "No IC test number NG"}},
            New String(,) {{"N60", "Device confirmation"}, {"N61", "Program confirmation"}, {"Y61", "Test flow"}, {"O62", "A-Disk / system version"}, {"V64", "External equipment A"}, {"Z64", "External equipment B"}, {"L65", "Last test number"}, {"O74", "Tester CPU serial number"}, {"K77", "Box changed from"}, {"S77", "Box changed to"}, {"L78", "Tester changed from"}, {"U78", "Tester changed to"}, {"P83", "No IC test number NG"}})

        For i As Integer = 0 To fields.GetLength(0) - 1
            Dim value As String = Convert.ToString(sheet.Cells(fields(i, 0)).Value)
            If Not String.IsNullOrWhiteSpace(value) Then
                historical.Add(New System.Collections.Generic.KeyValuePair(Of String, String)(fields(i, 1), value))
            End If
        Next

        If eds Then
            ReplaceBMChecklistRow(sheet, "C61:AB61", "Confirm device: E-lotslip vs. wafer display (picture evidence)", "N61:AA61")
            ReplaceBMChecklistRow(sheet, "C62:AB62", "Confirm program: E-lotslip vs. tester flow (A?) (picture evidence)", "N62:T62", "Y62:AB62")
            ReplaceBMChecklistRow(sheet, "C63:AB63", "A-Disk / system version check (picture evidence)", "O63:T63")
            ReplaceBMChecklistRow(sheet, "C65:AB65", "External equipment address / settings (picture evidence)", "C65:P65", "S65:V65", "X65:AB65")
            ReplaceBMChecklistRow(sheet, "C66:AB66", "Last test number check (picture evidence)", "L66:Q66")
            ReplaceBMChecklistRow(sheet, "C74:AB74", "Conduct tester CPU change / repair / virus scan?")
            ReplaceBMChecklistRow(sheet, "C75:AB75", "If yes, with picture evidence", "M75:U75")
            ReplaceBMChecklistRow(sheet, "C76:AB76", "Overdrive check (before and after picture evidence)", "M76:Q76", "V76:Z76")
            ReplaceBMChecklistRow(sheet, "C78:AB78", "If BOX was changed, with before and after picture evidence", "K78:O78", "P78:Q78", "S78:W78", "X78:Y78")
            ReplaceBMChecklistRow(sheet, "C79:AB79", "If TESTER was changed, with before and after picture evidence", "L79:P79", "Q79:S79", "U79:Y79", "Z79:AA79")
            ReplaceBMChecklistRow(sheet, "C84:U84", "No IC check FAIL? (1x), with picture evidence")
        Else
            ReplaceBMChecklistRow(sheet, "C60:AB60", "Confirm device name: lot slip vs. OIS (picture evidence)", "N60:T60")
            ReplaceBMChecklistRow(sheet, "C61:AB61", "Confirm program / test flow (A?) vs. OIS (picture evidence)", "N61:T61", "Y61:AB61")
            ReplaceBMChecklistRow(sheet, "C62:AB62", "A-Disk / system version check (picture evidence)", "O62:T62")
            ReplaceBMChecklistRow(sheet, "C64:AB64", "External equipment address / settings (picture evidence)", "V64:X64", "Z64:AB64")
            ReplaceBMChecklistRow(sheet, "C65:AB65", "Last test number check (picture evidence)", "L65:Q65")
            ReplaceBMChecklistRow(sheet, "C73:AB73", "Conduct tester CPU change / repair / virus scan?")
            ReplaceBMChecklistRow(sheet, "C74:AB74", "If yes, with picture evidence", "O74:Z74")
            ReplaceBMChecklistRow(sheet, "C77:AB77", "If BOX was changed, with before and after picture evidence", "K77:Q77", "S77:Y77")
            ReplaceBMChecklistRow(sheet, "C78:AB78", "If TESTER was changed, with before and after picture evidence", "L78:S78", "U78:AA78")
            ReplaceBMChecklistRow(sheet, "C83:U83", "No IC check FAIL? (1x), with picture evidence", "P83:R83")
        End If

        ' Preserve previously exported values separately rather than leaving obsolete fill-out fields.
        If historical.Count = 0 Then Return
        Dim archive As ExcelWorksheet = workbook.Worksheets.Add("Historical Check Values")
        archive.Columns(0).Width = 32 * 256
        archive.Columns(1).Width = 65 * 256
        archive.Cells("A1").Value = "HISTORICAL CHECK VALUES"
        archive.Cells("A1").Style.Font.Weight = ExcelFont.BoldWeight
        archive.Cells("A2").Value = "BM ID: " & bmId
        archive.Cells("A3").Value = "Previous manual field"
        archive.Cells("B3").Value = "Previously exported value"
        archive.Cells("A3").Style.Font.Weight = ExcelFont.BoldWeight
        archive.Cells("B3").Style.Font.Weight = ExcelFont.BoldWeight
        For i As Integer = 0 To historical.Count - 1
            archive.Cells(i + 3, 0).Value = historical(i).Key
            archive.Cells(i + 3, 1).Value = historical(i).Value
            archive.Cells(i + 3, 1).Style.WrapText = True
            archive.Rows(i + 3).Height = 1200
        Next
        archive.PrintOptions.PaperType = PaperType.A4
        archive.PrintOptions.Portrait = True
        archive.PrintOptions.FitToPage = True
        archive.PrintOptions.FitWorksheetWidthToPages = 1
        archive.PrintOptions.FitWorksheetHeightToPages = 0
        archive.PrintOptions.HorizontalCentered = True
    End Sub

    Private Sub ReplaceBMChecklistRow(sheet As ExcelWorksheet, address As String, label As String, ParamArray legacyMerges() As String)
        For Each oldAddress As String In legacyMerges
            sheet.Cells.GetSubrange(oldAddress).Merged = False
        Next

        Dim target As CellRange = sheet.Cells.GetSubrange(address)
        Dim labelCell As ExcelCell = sheet.Cells(address.Split(":"c)(0))
        ' Apply the original label formatting across the former input area so old lines disappear.
        target.Style = labelCell.Style
        target.Value = Nothing
        target.Style.Borders.SetBorders(MultipleBorders.InsideVertical, SpreadsheetColor.FromName(ColorName.Black), LineStyle.None)
        target.Merged = True
        target.Value = label
        target.Style.HorizontalAlignment = HorizontalAlignmentStyle.Left
        target.Style.WrapText = False
        target.Style.ShrinkToFit = True
    End Sub

    Private Sub BMPrint(bmID As String, isPdf As Boolean)
        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")

        ' Dim targetTemplate As String = "TETemplate.xlsx"
        Dim targetTemplate As String = String.Empty

        If Me.txtReqProc.Text = "EDS" Then
            targetTemplate = "EDS-CSPTemplate.xlsx"
        Else
            targetTemplate = "TETemplate.xlsx"
        End If

        Dim wb As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/" & targetTemplate))
        Dim ws As ExcelWorksheet = wb.Worksheets(0)

        Dim TemplatePath As String = Server.MapPath("~/Images/Pictures/")
        Dim Filename As String = ""

        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT top 1 * FROM ViewTEData_Test Where bmID ='" & lblbmID.Text & "'"
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Dim pathToResources As String = TemplatePath

        'nath 2022
        If Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP" Then

            Do While DR.Read

                If getVRNumber(1) = "" Or getVRNumber(1) = DBNull.Value.ToString Then
                    ws.Cells("K39").Value = "VR(1)"
                Else
                    ws.Cells("K39").Value = "VR(" & getVRNumber(1) & ")"
                End If

                If getVRNumber(2) = "" Or getVRNumber(2) = DBNull.Value.ToString Then
                    ws.Cells("K40").Value = "VR(2)"
                Else
                    ws.Cells("K40").Value = "VR(" & getVRNumber(2) & ")"
                End If

                If getVRNumber(3) = "" Or getVRNumber(3) = DBNull.Value.ToString Then
                    ws.Cells("K41").Value = "VR(3)"
                Else
                    ws.Cells("K41").Value = "VR(" & getVRNumber(3) & ")"
                End If

                'nath 2022
                If DR("AQI").ToString = "" Then
                    ws.Cells("AD2").Value = "NO"
                Else
                    ws.Cells("AD2").Value = DR("AQI").ToString
                End If
                If DR("Andon").ToString = "" Then
                    ws.Cells("AJ2").Value = "NO"
                Else
                    ws.Cells("AJ2").Value = DR("Andon").ToString
                End If

                If DR("GLAndon").ToString = "" Then
                    ws.Cells("AP2").Value = "NO"
                Else
                    ws.Cells("AP2").Value = DR("GLAndon").ToString
                End If
                ws.Cells("AV2").Value = DR("GLAndon2").ToString
                'nath 2022
                ws.Cells("AE4").Value = DR("GLConfirmOPReqBy").ToString
                'ws.Cells("AD2").Value = DR("AQI").ToString
                ''ws.Cells("AJ2").Value = DR("PMAndon").ToString
                'ws.Cells("AJ2").Value = DR("Andon").ToString
                'ws.Cells("AP2").Value = DR("GLAndon2").ToString
                'ws.Cells("AJ4").Value = DR("GLConfirmOPReqBy").ToString


                'ws.Cells("AG7").Value = DR("OccurrenceDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AM7").Value = DR("GLConfirmOPReqDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AR7").Value = DR("PMConfirmGLOPReqDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AW7").Value = DR("GLRepairConfirmation").ToString.Split(" ").ToArray().First
                'ws.Cells("BD7").Value = DR("EndBM").ToString.Split(" ").ToArray().First


                Try
                    If DR("Priority").ToString = "QUALITY BM" Then

                        ws.Cells("AM35").Value = DR("GLConfi").ToString
                        ws.Cells("AZ33").Value = DR("GLConfi").ToString
                        ws.Cells("AZ32").Value = DR("RequestTo").ToString
                        ws.Cells("AW34").Value = DR("Remarks").ToString
                        ws.Cells("AT37").Value = DR("ChangingPoint").ToString
                        ws.Cells("AM33").Value = Format(CDate(DR("GLConfi_Date").ToString), "yy.MM.dd").ToString()
                    End If
                Catch ex As Exception

                End Try



                'Redo the structure of the conditional statement to its thru value in the Combo box 7-27-2020
                If DR("PMCategoryID").ToString = "1" Then 'Before BM
                    ws.Cells("G10").Value = "1. BM"
                    ' ws.Cells("G10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "2" Then 'Before PM
                    ws.Cells("G10").Value = "2. PM"
                    ' ws.Cells("L10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "3" Then 'Before CM
                    ws.Cells("G10").Value = "3. CM"
                    ' ws.Cells("Q10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "4" Then ' Before Set-up/TC
                    ws.Cells("G10").Value = "4. SET-UP"
                    'ws.Cells("V10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "5" Then 'Before Pre-Process
                    ws.Cells("G10").Value = "5. Pre-Process"
                    ' ws.Cells("AA10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "6" Or DR("PMCategoryID").ToString = "7" Then  'Others Others
                    ws.Cells("G10").Value = "6. Others"
                    ' ws.Cells("AF10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If

                '"✔"

                If DR("Setup").ToString = "Newly Set-up" Then
                    ws.Cells("S13").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/one.png"), "S13", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Lot Change only" Then
                    ws.Cells("S14").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/two.png"), "S14", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Device changed only" Then
                    ws.Cells("AA13").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/three.png"), "AA13", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Others" Then
                    ws.Cells("AA14").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/four.png"), "AA14", 14, 14, LengthUnit.Pixel)
                End If '

                'Temporary remove due to wrong print out of the 4M circle 6-29-2020
                'If txt4M_PM.Text = "Machine" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/MC.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'ElseIf txt4M_PM.Text = "MAN" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Man.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'Else
                '    ws.Pictures.Add(Server.MapPath("~/images/Others.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'End If

                '4M BM Print out Circle Selection update 6-29-2020
                'If ddl4m.SelectedValue = "1" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Man.png"), "AP37", 2.17, 0.19, LengthUnit.Inch)
                'ElseIf ddl4m.SelectedValue = "2" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/MC.png"), "AP37", 2.17, 0.19, LengthUnit.Inch)
                'Else
                '    ws.Pictures.Add(Server.MapPath("~/images/Others.png"), "AP37", 2.17, 0.19, LengthUnit.Inch)
                'End If



                'Updated due for the Lot selection of the  BMPrint 7/27/2020
                If DR("OPPosition").ToString = "Start of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "Y16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AI16", 14, 14, LengthUnit.Pixel)
                ElseIf DR("OPPosition").ToString = "Middle of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "Y16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AI16", 14, 14, LengthUnit.Pixel)
                ElseIf DR("OPPosition").ToString = "End of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "Y16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AI16", 14, 14, LengthUnit.Pixel)
                End If


                'If DR("OPRemarks").ToString = "Stable NG" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G19", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("OPRemarks").ToString = "Unstable Testing" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G19", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("OPRemarks").ToString = "Re-occurrence" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G19", 14, 14, LengthUnit.Pixel)
                'End If

                ws.Cells("G17").Value = DR("OPRemarks").ToString

                'If DR("Designation").ToString = "Urgent" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/one.png"), "I22", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("Designation").ToString = "Delay" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/two.png"), "N22", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("Designation").ToString = "Normal" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/three.png"), "S22", 14, 14, LengthUnit.Pixel)
                'End If

                ws.Cells("I22").Value = DR("Designation").ToString

                If DR("MCStatus").ToString = "On-Stop" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AK17", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AK22", 14, 14, LengthUnit.Pixel)
                ElseIf DR("MCStatus").ToString = "Operational" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AK17", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AK22", 14, 14, LengthUnit.Pixel)
                End If

                If DR("TestFlow").ToString = "OS" Then
                    ws.Pictures.Add(Server.MapPath("~/images/OS.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A1" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A1.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A2" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A2.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A3" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A3.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A4" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A4.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A8" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A8.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                End If

                ws.Cells("BC17").Value = DR("ShipmentDate").ToString()


                If getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "MEKA" Then
                    ws.Cells("G11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "QUALITY" Then
                    ws.Cells("N11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "PERIODIC INSPECTION" Then
                    ws.Cells("G12").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "CORRECTIVE MAINTENANCE" Then

                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "FEEDBACK INVESTIGATION" Then

                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "SETUP" Then

                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "PM DETECTION" Then
                    ws.Cells("N12").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "OP DETECTION" Then
                    ws.Cells("AA11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "OTHERS" Then
                    ws.Cells("U11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "PRE/POST-PROCESS FEEDBACK INVESTIGATION" Then
                    ws.Cells("U12").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If

                'Update the WorkDetails printout and include the DateTime Start/Ended requested 7/1/2021
                'Update the WorkDetails printout to extend the row space. 6/2/2021
                'Update the WorkDetails printout added time by Rey 2022


                ws.Cells("K13").Value = DR("TestNoNG").ToString
                ws.Cells("K14").Value = DR("LotNG").ToString
                ws.Cells("K15").Value = DR("KeepSample").ToString
                ws.Cells("K16").Value = DR("BinCat").ToString

                ws.Cells("BD12").Value = DR("TesterNo").ToString
                ws.Cells("AW12").Value = DR("MCNo").ToString
                ws.Cells("AQ12").Value = DR("CellLine").ToString
                ws.Cells("AS16").Value = DR("DeviceName").ToString
                ws.Cells("Z20").Value = DR("PKGName").ToString
                ws.Cells("AS18").Value = DR("LOTNo").ToString

                ws.Cells("AA18").Value = DR("DUT").ToString
                ws.Cells("V19").Value = DR("BoxNo").ToString
                ws.Cells("AG19").Value = DR("SubDUT").ToString
                ws.Cells("Z21").Value = DR("Freq").ToString

                ws.Cells("R24").Value = DR("ProbeRingBefore").ToString
                ws.Cells("AE24").Value = DR("ProbeRingAfter").ToString
                ws.Cells("R25").Value = DR("IronPlateBefore").ToString
                ws.Cells("AE25").Value = DR("IronPlateAfter").ToString
                ws.Cells("Y4").Value = DR("RequestedBy").ToString 'OP ID No.
                'ws.Cells("AG4").Style.WrapText = True

                ws.Cells("AE78").Value = DR("GLConfirmOPReqBy").ToString 'GL ID No.
                ws.Cells("AQ88").Value = DR("AccreditorPMReply").ToString

                ws.Cells("AT92").Value = DR("SectionRemarks").ToString
                If DR("AccreditorRemarks").ToString <> "" Then


                    If DR("AccreditorRemarks").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("Z88").Value = DR("AccreditorRemarks").ToString
                Else

                    If DR("AccreditorRemarks_Max").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("Z88").Value = DR("AccreditorRemarks_Max").ToString
                End If


                ws.Cells("AI78").Value = tbxTEJudgment.Text 'TE ID No. rev 12/4/2020


                'Additional Function in the report due to adjustment with the TEReport rev 05/04/2022
                'Modified 03-15-2023
                Dim TEjudgement As String = DR("d_TEJudgment").ToString
                If TEjudgement <> "" Then
                    ws.Cells("AF79").Value = TEjudgement
                Else
                    ws.Cells("AF79").Value = "N/A"
                End If


                If (DR("PMConfirmGLOPReqBy").ToString = DR("RepairedByEnd").ToString) Then
                    ws.Cells("AK4").Value = DR("PMConfirmGLOPReqBy").ToString()  'PM ID No.
                Else
                    ws.Cells("AK4").Value = DR("PMConfirmGLOPReqBy").ToString() & ", " & DR("RepairedByEnd").ToString()
                End If

                'Temporary remove due to adjustment with the TEReport rev 05/04/2022
                'ws.Cells("AI75").Value = tbxTEJudgment.Text 'CurrentTE ID No. rev 12/4/2020

                ws.Cells("AQ4").Value = DR("GLRepairConfirmationBy").ToString 'GL ID No.
                ws.Cells("BC4").Value = DR("SectCommentBy").ToString 'PM ID No.
                ws.Cells("AW4").Value = DR("EndBMBy").ToString 'PM ID No.
                'ws.Cells("BC62").Value = DR("EndBMBy").ToString 'PM ID No.


                ws.Cells("AB55").Value = DR("MittomonaiClaim").ToString

                'If ddlMittomonaiClaim.SelectedValue = "Yes" Then
                '    ws.Cells("AB55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf ddlMittomonaiClaim.SelectedValue = "No" Then
                '    ws.Cells("AD55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf ddlMittomonaiClaim.SelectedValue = "Not Applicable" Then
                '    ws.Cells("AF55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'End If

                If DR("MCStatus").ToString = "" Then
                ElseIf DR("MCStatus").ToString = "Stop" Then
                    'ws.Cells("AQ16").Style.Font.Weight = ExcelFont.BoldWeight
                    ws.Cells("AQ16").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("MCStatus").ToString = "Running" Then
                    'ws.Cells("AZ16").Style.Font.Weight = ExcelFont.BoldWeight
                    ws.Cells("AZ16").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If


                Dim arrDT As String() = DR("OccurrenceDate").ToString().Split(" ").ToArray()

                'ws.Cells("AS18").Value = arrDT(1) & " " & arrDT(2) 'Time Requested
                'ws.Cells("AS20").Value = DR("StartOfRepair").ToString 'TE Request Time
                '  ws.Cells("AS24").Value = DR("StartOfRepair").ToString 'Time Ended
                ws.Cells("AS24").Value = DR("EndOfRepair").ToString 'Time Ended

                'ws.Cells("K13").Value = DR("RequestItem").ToString
                ws.Cells("AS20").Value = DR("OccurrenceDate").ToString()
                ws.Cells("AS22").Value = DR("StartOfRepair").ToString 'Time Ended

                'ws.Cells("K15").Value = DR("RequestContent").ToString
                'ws.Cells("E23").Value = DR("ConditionAfterAdj").ToString & " " & DR("ConditionAfterAdjMin").ToString & "/" & DR("ConditionAfterAdjMax").ToString
                'ws.Cells("AC17").Value = DR("AQI").ToString

                ws.Cells("AO38").Value = DR("Why1")
                ws.Cells("AO41").Value = DR("Why2")
                ws.Cells("AO44").Value = DR("Why3")
                ws.Cells("AO47").Value = DR("Why5")
                'ws.Cells("E34").Value = DR("Why3")
                'ws.Cells("E37").Value = ddlWhy4.SelectedItem.Text
                'ws.Cells("AQ28").Value = DR("AccreditorRemarks").ToString
                ws.Cells("AM77").Value = DR("PMUnknown")


                'Temporary Disable this items for the changes in the TEReport 05/02/2022
                'ws.Cells("AS57").Value = DR("LotSampleNG").ToString()
                'ws.Cells("AW57").Value = DR("LotSampleUntested").ToString()
                'ws.Cells("BA57").Value = DR("LotSampleTTL").ToString()

                'Temporary Added this function for the changes in the TEReport 05/02/2022
                'Dim LotSampleNGUntested = DR("UntestedSample")
                'Dim arrData() As String = LotSampleNGUntested.Split("|")
                'If (arrData.Length = 5) Then
                '    Dim arrDataVal1() As String = arrData(0).Split(",")
                '    ws.Cells("AQ70").Value = arrDataVal1(0).ToString
                '    ws.Cells("AT70").Value = arrDataVal1(1).ToString
                '    ws.Cells("AX70").Value = arrDataVal1(2).ToString
                '    Try
                '        ws.Cells("BB70").Value = arrDataVal1(3).ToString
                '        ws.Cells("BE70").Value = arrDataVal1(4).ToString
                '    Catch ex As Exception

                '    End Try


                '    Dim arrDataVal2() As String = arrData(1).Split(",")
                '    ws.Cells("AQ71").Value = arrDataVal2(0).ToString
                '    ws.Cells("AT71").Value = arrDataVal2(1).ToString
                '    ws.Cells("AX71").Value = arrDataVal2(2).ToString
                '    Try
                '        ws.Cells("BB71").Value = arrDataVal2(3).ToString
                '        ws.Cells("BE71").Value = arrDataVal2(4).ToString
                '    Catch ex As Exception

                '    End Try


                '    Dim arrDataVal3() As String = arrData(2).Split(",")
                '    ws.Cells("AQ72").Value = arrDataVal2(0).ToString
                '    ws.Cells("AT72").Value = arrDataVal2(1).ToString
                '    ws.Cells("AX72").Value = arrDataVal2(2).ToString
                '    Try
                '        ws.Cells("BB72").Value = arrDataVal2(3).ToString
                '        ws.Cells("BE72").Value = arrDataVal2(4).ToString
                '    Catch ex As Exception

                '    End Try


                '    Dim arrDataVal4() As String = arrData(3).Split(",")
                '    ws.Cells("AQ73").Value = arrDataVal2(0).ToString
                '    ws.Cells("AT73").Value = arrDataVal2(1).ToString
                '    ws.Cells("AX73").Value = arrDataVal2(2).ToString
                '    Try
                '        ws.Cells("BB73").Value = arrDataVal2(3).ToString
                '        ws.Cells("BE73").Value = arrDataVal2(4).ToString
                '    Catch ex As Exception

                '    End Try


                '    Dim arrDataVal5() As String = arrData(4).Split(",")
                '    ws.Cells("AQ74").Value = arrDataVal2(0).ToString
                '    ws.Cells("AT74").Value = arrDataVal2(1).ToString
                '    ws.Cells("AX74").Value = arrDataVal2(2).ToString
                '    Try
                '        ws.Cells("BB74").Value = arrDataVal2(3).ToString
                '        ws.Cells("BE74").Value = arrDataVal2(4).ToString
                '    Catch ex As Exception

                '    End Try


                'End If

                'Dim _WData As String = DR("ItemTotalQTYData").ToString
                'If _WData <> "" Then
                '    Dim arrWData() As String = _WData.Split("|")
                '    If arrWData.Length = 2 Then
                '        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                '        ws.Cells("AP52").Value = arrWDataVal1(0).ToString
                '        ws.Cells("AS52").Value = arrWDataVal1(1).ToString
                '        ws.Cells("AV52").Value = arrWDataVal1(2).ToString
                '        ws.Cells("AY52").Value = arrWDataVal1(3).ToString
                '        ws.Cells("BB52").Value = arrWDataVal1(4).ToString

                '        Dim arrWDataVal2() As String = arrWData(1).Split(",")
                '        ws.Cells("AP54").Value = arrWDataVal2(0).ToString
                '        ws.Cells("AS54").Value = arrWDataVal2(1).ToString
                '        ws.Cells("AV54").Value = arrWDataVal2(2).ToString
                '        ws.Cells("AY54").Value = arrWDataVal2(3).ToString
                '        ws.Cells("BB54").Value = arrWDataVal2(4).ToString

                '        'Additional code if ever the value here is incomplete 01/08/2021
                '        If ws.Cells("AP54").Value = "" Then
                '            ws.Cells("AP54").Value = tbxCheckedBy2.Text
                '        End If

                '        If ws.Cells("AS54").Value = "" Then
                '            ws.Cells("AS54").Value = tbxPass2.Text
                '        End If

                '        If ws.Cells("AV54").Value = "" Then
                '            ws.Cells("AV54").Value = tbxFail2.Text
                '        End If

                '        If ws.Cells("AY54").Value = "" Then
                '            ws.Cells("AY54").Value = tbxTTL2.Text
                '        End If

                '        If ws.Cells("BB54").Value = "" Then
                '            ws.Cells("BB54").Value = tbxVisual2.Text
                '        End If

                '    End If
                'End If

                Dim _4Data As String = DR("FourMData").ToString
                If _4Data <> "" Then
                    Dim arrWData() As String = _4Data.Split("|")

                    'Added new conditional code for simulation 7/27/2020
                    If ddl4m.SelectedValue = 1 Then 'For Man
                        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                        ws.Cells("AQ60").Value = arrWDataVal1(0).ToString
                        ws.Cells("AY60").Value = arrWDataVal1(1).ToString
                    ElseIf ddl4m.SelectedValue = 2 Then 'For Machine
                        Dim arrWDataVal2() As String = arrWData(0).Split(",")
                        ws.Cells("AQ62").Value = arrWDataVal2(0).ToString
                        ws.Cells("AY62").Value = arrWDataVal2(1).ToString
                    ElseIf ddl4m.SelectedValue = 3 Then 'For Materials / Parts
                        Dim arrWDataVal3() As String = arrWData(0).Split(",")
                        ws.Cells("AQ64").Value = arrWDataVal3(0).ToString
                        ws.Cells("AY64").Value = arrWDataVal3(1).ToString
                    ElseIf ddl4m.SelectedValue = 3 Then 'For Method
                        Dim arrWDataVal4() As String = arrWData(0).Split(",")
                        ws.Cells("AQ66").Value = arrWDataVal4(0).ToString
                        ws.Cells("AY66").Value = arrWDataVal4(1).ToString
                    End If

                    ' for checking of the 4M which is the Cause and Prevention 7/27/2020
                    'If arrWData.Length = 4 Then
                    '    Dim arrWDataVal1() As String = arrWData(0).Split(",")
                    '    ws.Cells("AQ62").Value = arrWDataVal1(0).ToString
                    '    ws.Cells("AY62").Value = arrWDataVal1(1).ToString

                    '    Dim arrWDataVal2() As String = arrWData(1).Split(",")
                    '    ws.Cells("AQ64").Value = arrWDataVal2(0).ToString
                    '    ws.Cells("AY64").Value = arrWDataVal2(1).ToString

                    '    Dim arrWDataVal3() As String = arrWData(2).Split(",")
                    '    ws.Cells("AQ66").Value = arrWDataVal3(0).ToString
                    '    ws.Cells("AY66").Value = arrWDataVal3(1).ToString

                    '    Dim arrWDataVal4() As String = arrWData(3).Split(",")
                    '    ws.Cells("AQ68").Value = arrWDataVal4(0).ToString
                    '    ws.Cells("AY68").Value = arrWDataVal4(1).ToString

                    'End If

                End If

                Dim _ADData As String = DR("AdjustedRecordData").ToString
                If _ADData <> "" Then
                    Dim arrWData() As String = _ADData.Split("|")
                    If arrWData.Length = 3 Then
                        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                        ws.Cells("U39").Value = arrWDataVal1(0).ToString
                        ws.Cells("AA39").Value = arrWDataVal1(1).ToString
                        ws.Cells("AG39").Value = arrWDataVal1(2).ToString

                        Dim arrWDataVal2() As String = arrWData(1).Split(",")
                        ws.Cells("U40").Value = arrWDataVal2(0).ToString
                        ws.Cells("AA40").Value = arrWDataVal2(1).ToString
                        ws.Cells("AG40").Value = arrWDataVal2(2).ToString

                        Dim arrWDataVal3() As String = arrWData(2).Split(",")
                        ws.Cells("U41").Value = arrWDataVal3(0).ToString
                        ws.Cells("AA41").Value = arrWDataVal3(1).ToString
                        ws.Cells("AG41").Value = arrWDataVal3(2).ToString
                    End If
                End If

                'ws.Cells("BE52").Value = DR("TESign").ToString()
                'ws.Cells("BE53").Value = DR("PDSign1").ToString()
                'ws.Cells("BE54").Value = DR("GLRepairConfirmationBy").ToString() '

                'Temporary Disabled this item due to changes in the TEReport 5/02/2022
                'ws.Cells("BD57").Value = DR("TESign").ToString()

                'ws.Cells("M23").Value = DR("DropICCheck").ToString()
                ws.Cells("D25").Value = DR("ReqTestNoNG").ToString()
                'ws.Cells("AB23").Value = DR("DropICTreatedBy").ToString()

                'nath 2022
                'ws.Cells("AS53").Value = DR("StopAddressX1").ToString()
                'ws.Cells("AX53").Value = DR("StopAddressX2").ToString()
                'ws.Cells("BA53").Value = DR("StopAddressY1").ToString()
                'ws.Cells("BF53").Value = DR("StopAddressY2").ToString()
                ws.Cells("AS53").Value = DR("StopAddressX").ToString()
                ws.Cells("BA53").Value = DR("StopAddressY").ToString()
                ws.Cells("AS54").Value = DR("TEX").ToString()
                ws.Cells("BA54").Value = DR("TEY").ToString()
                ws.Cells("AS55").Value = DR("PDGLX").ToString()
                ws.Cells("BA55").Value = DR("PDGLY").ToString()
                ws.Cells("AR74").Value = DR("WaferMapAnswer").ToString()
                ws.Cells("BC74").Value = DR("WaferMapNOD").ToString()
                ws.Cells("K23").Value = DR("SocketBoard").ToString()
                'nath 2022

                'Details of T.E
                ws.Cells("D52").Value = DR("QAction").ToString() 'tbxQAction.Text

                ws.Cells("O29").Value = tbxCI_A19.Text
                ws.Cells("O30").Value = tbxCI_A3.Text
                ws.Cells("O31").Value = tbxCI_B4.Text
                ws.Cells("O32").Value = tbxCI_A5.Text
                ws.Cells("O33").Value = tbxCI_A6.Text
                ws.Cells("O34").Value = tbxCI_A7.Text

                ws.Cells("S27").Value = tbxCI_B1.Text
                ws.Cells("S28").Value = tbxCI_B2.Text

                ws.Cells("T29").Value = tbxCI_B19.Text
                ws.Cells("T30").Value = tbxCI_B3.Text
                ws.Cells("T31").Value = tbxCI_A4.Text
                ws.Cells("T32").Value = tbxCI_B5.Text
                ws.Cells("T33").Value = tbxCI_B6.Text
                ws.Cells("T34").Value = tbxCI_B7.Text

                'ws.Cells("Y27").Value = tbxCI_C1.Text
                'ws.Cells("Y28").Value = tbxCI_C2.Text
                'ws.Cells("Y29").Value = tbxCI_C19.Text
                'ws.Cells("Y30").Value = tbxCI_C3.Text
                'ws.Cells("Y31").Value = tbxCI_C4.Text
                'ws.Cells("Y32").Value = tbxCI_C5.Text
                'ws.Cells("Y33").Value = tbxCI_C6.Text
                'ws.Cells("Y34").Value = tbxCI_C7.Text
                'ws.Cells("Y35").Value = tbxCI_C8.Text

                ws.Cells("Y27").Value = tbxCI_C1.Text
                ws.Cells("Y28").Value = tbxCI_C2.Text
                ws.Cells("Y29").Value = tbxCI_C3.Text
                ws.Cells("Y30").Value = tbxCI_C4.Text
                ws.Cells("Y31").Value = tbxCI_C5.Text
                ws.Cells("Y32").Value = tbxCI_C6.Text
                ws.Cells("Y33").Value = tbxCI_C7.Text
                ws.Cells("Y35").Value = tbxCI_C8.Text

                ws.Cells("AH27").Value = tbxCI_D1.Text
                ws.Cells("AH28").Value = tbxCI_D2.Text
                ws.Cells("AH29").Value = tbxCI_D19.Text
                ws.Cells("AH30").Value = tbxCI_D3.Text
                ws.Cells("AH31").Value = tbxCI_D4.Text
                ws.Cells("AH32").Value = tbxCI_D5.Text
                ws.Cells("AH33").Value = tbxCI_D6.Text
                ws.Cells("AH34").Value = tbxCI_D7.Text
                ws.Cells("AH35").Value = tbxCI_D8.Text

                If DR("AccreditorRemarks").ToString <> "" Then


                    If DR("AccreditorRemarks").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("AT92").Value = DR("AccreditorRemarks").ToString
                Else

                    If DR("AccreditorRemarks_Max").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("AT92").Value = DR("AccreditorRemarks_Max").ToString
                End If




                'ws.Cells("AZ25").Value = DR("AccreditorPMReply").ToString
                'ws.Cells("E50").Value = Me.getBMWhyInfo(DR("Why4"), "BM4M")
                'ws.Cells("BD65").Value = Me.getBMWhyInfo(DR("Why4"), "BM4M")

                ws.Cells("AB83").Value = DR("ChangePartsName1").ToString
                ws.Cells("AQ83").Value = DR("ChangePartsType1").ToString
                ws.Cells("BE83").Value = DR("ChangePartsQty1").ToString
                'ws.Cells("BC50").Value = If(DR("ChangePartsName1").ToString IsNot "", DR("ChangePartsNewReworked1").ToString, "")

                ws.Cells("AB84").Value = DR("ChangePartsName2").ToString
                ws.Cells("AQ84").Value = DR("ChangePartsType2").ToString
                ws.Cells("BE84").Value = DR("ChangePartsQty2").ToString
                'ws.Cells("BC51").Value = If(DR("ChangePartsName2").ToString IsNot "", DR("ChangePartsNewReworked2").ToString, "")

                ws.Cells("AB85").Value = DR("ChangePartsName3").ToString
                ws.Cells("AQ85").Value = DR("ChangePartsType3").ToString
                ws.Cells("BE85").Value = DR("ChangePartsQty3").ToString
                'ws.Cells("BC52").Value = If(DR("ChangePartsName3").ToString IsNot "", DR("ChangePartsNewReworked3").ToString, "")

                ws.Cells("AB86").Value = DR("ChangePartsName4").ToString
                ws.Cells("AQ86").Value = DR("ChangePartsType4").ToString
                ws.Cells("BE86").Value = DR("ChangePartsQty4").ToString
                'ws.Cells("BC53").Value = If(DR("ChangePartsName4").ToString IsNot "", DR("ChangePartsNewReworked4").ToString, "")

                'Temporary change the formula it should be the time when the GL Approves the request to TE Accept the request plus when it is on hold 2/5/2021
                'Dim wtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("OccurrenceDate").ToString), CDate(DR("PMConfirmGLOPReqDate").ToString)) 'convert it to min instead of hour
                'ws.Cells("AS26").Value = wtTotal.ToString 'WT
                'Dim rtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) 'convert it to min instead of hour
                'ws.Cells("AS28").Value = rtTotal.ToString 'RT


                'Dim wtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("GLConfirmOPReqDate").ToString), CDate(DR("PMConfirmGLOPReqDate").ToString)) 'convert it to min instead of hour
                Dim TStopTime As String = DR("TotalStopTime").ToString
                If TStopTime = "" Then
                    TStopTime = "0"
                End If
                'wtTotal = wtTotal + Decimal.Parse(TStopTime)
                '  ws.Cells("AS30").Value = wtTotal.ToString 'WT
                ws.Cells("AS26").Value = DR("WaitingTime1").ToString
                '  ws.Cells("").Value = DR("MonitoringTime1").ToString
                ws.Cells("AS28").Value = DR("RepairTime1").ToString
                'Had to update the formula for the repair time and remove the time for the SOCKETPD ON HOLD BM requested 6-28-2021
                'Had to modify the rtTotal so that we could filter the old that doesn't SOCKETPD DATE 7-5-2021 
                'Rey 2022

                Dim DCStartOfRepair As String = DR("StartOfRepair").ToString
                Dim DCEndOfRepair As String = DR("EndOfRepair").ToString
                Dim DCSKCTPDOnHoldDate As String = DR("SKCTPDOnHoldDate").ToString
                Dim DCSKCTPDReleaseDate As String = DR("SKCTPDReleaseDate").ToString

                'Rey 2022
                'Dim rtTotal As Decimal
                Try
                    'If lblTotalSocketPDtime.Text = "" Or (lblSocketPDOnHold_Date.Text = "" And lblSocketPDOnHold_Release.Text = "") Then
                    '    rtTotal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) - Decimal.Parse(TStopTime)
                    'Else
                    '    rtTotal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) - Decimal.Parse(DR("TotalSKCTPDtime").ToString) - Decimal.Parse(TStopTime) 'convert it to min instead of hour
                    'End If

                    'rtTotal = rtTotal - Decimal.Parse(TStopTime)
                    '  ws.Cells("AS32").Value = rtTotal.ToString 'RT

                    'Dim TST As Decimal = wtTotal + rtTotal
                    ' ws.Cells("AS34").Value = TST.ToString
                    ws.Cells("AQ30").Value = Decimal.Parse(DR("WaitingTime1").ToString) + Decimal.Parse(DR("RepairTime1").ToString)
                    ws.Cells("BB30").Value = DR("MonitoringTime1").ToString
                Catch ex As Exception

                End Try

                '==================================================================================================================

                'Dim rtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) 'convert it to min instead of hour


                'ws.Cells("G50").Value = DR("LotNoForInspection").ToString

                ws.Cells("A92").Value = DR("RepairedByEnd").ToString
                'ws.Cells("H65").Value = Me.getProcCodes(DR("BMCategoryID").ToString, "PMCategory", "PMCategoryID", "PMCategory")
                ws.Cells("F92").Value = ddlOPClassification.SelectedItem.Text
                ws.Cells("K92").Value = Me.getProcCodes(DR("BMContentID").ToString, "TEContent", "BMContentID", "BMContent")
                ws.Cells("P92").Value = Me.getProcCodes(DR("BMCaseID").ToString, "TECase", "BMCaseID", "BMCase")
                ws.Cells("U92").Value = Me.getProcCodes(DR("BMUnitID").ToString, "BMTEUnit", "BMTEUnitID", "BMTEUnit")
                ws.Cells("Z92").Value = Me.getProcCodes(DR("BMPointID").ToString, "TEPoint", "BMPointID", "BMPoint")
                ws.Cells("AE92").Value = Me.getProcCodes(DR("BMWorkContentID").ToString, "TEWorkContent", "BMWorkContentID", "BMWorkContent")
                ws.Cells("AJ92").Value = Me.getProcCodes(DR("BMCauseID").ToString, "TECause ", "BMCauseID", "BMCause")
                ws.Cells("AO92").Value = Me.getProcCodes(DR("PrevMeasureID").ToString, "TEPREVMeasure", "PREVMeasureID", "PREVMeasure")




                ws.Cells("AL65").Value = DR("AcredINSPN").ToString




                'Treatment
                'ws_Action.Cells("B2").Value = DR("Treatment1").ToString
                'ws_Action.Cells("B6").Value = DR("Treatment2").ToString
                'ws_Action.Cells("B10").Value = DR("Treatment3").ToString
                'ws_Action.Cells("B14").Value = DR("Treatment4").ToString
                'ws_Action.Cells("B18").Value = DR("Treatment5").ToString
                'ws_Action.Cells("B22").Value = DR("Treatment6").ToString
                'ws_Action.Cells("B26").Value = DR("Treatment7").ToString
                'ws_Action.Cells("B30").Value = DR("Treatment8").ToString
                'ws_Action.Cells("B34").Value = DR("Treatment9").ToString
                'ws_Action.Cells("B38").Value = DR("Treatment10").ToString

                'Add On Data on WorkDetails rev 11/11/2021
                ws.Cells("AF81").Value = DR("WDSetupQty").ToString
                ws.Cells("AR81").Value = DR("WDWIPQty").ToString
                ws.Cells("BD81").Value = DR("WDBoxBoardQty").ToString

                'Add On Data on EDS-CSP Data rev 11/11/2021
                If Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP" Then
                    ws.Cells("K25").Value = DR("ProbeRingBefore").ToString
                    ws.Cells("R25").Value = DR("ProbeRingAfter").ToString
                    ws.Cells("Y25").Value = DR("IronPlateBefore").ToString
                    ws.Cells("AF25").Value = DR("IronPlateAfter").ToString
                    ws.Cells("AC15").Value = DR("EDSTotalDutNG").ToString
                    ws.Cells("AI15").Value = DR("EDSTotalDutCOUNT").ToString
                    'ws.Cells("K20").Value = DR("StopAddAxisX").ToString
                    'ws.Cells("O20").Value = DR("StopAddAxisY").ToString
                    'ws.Cells("K21").Value = DR("StartAddAxisX").ToString
                    'ws.Cells("O21").Value = DR("StartAddAxisY").ToString
                    'ws.Cells("M76").Value = DR("OverDriveBefore").ToString
                    'ws.Cells("V76").Value = DR("OverDriveAFter").ToString
                Else
                End If

                Dim _QCData_QC As String = DR("QcJudgement").ToString
                If _QCData_QC <> "" Then
                    Dim arrQCData() As String = _QCData_QC.Split("|")

                    Dim arrQCDataVal6() As String = arrQCData(0).Split(",")
                    If (arrQCDataVal6(1) = "Pass" Or arrQCDataVal6(1) = "Yes") And arrQCDataVal6(1) <> "" And arrQCDataVal6(1) <> "0" Then
                        ws.Cells("AE72").Value = "Yes"
                    Else
                        ws.Cells("AE72").Value = "N/A"
                    End If
                    If (arrQCDataVal6(0) = "Pass" Or arrQCDataVal6(0) = "Yes") And arrQCDataVal6(0) <> "" And arrQCDataVal6(0) <> "0" Then
                        ws.Cells("AC72").Value = "Yes"
                    Else
                        ws.Cells("AC72").Value = "N/A"
                    End If
                End If
                Dim _QCData As String = DR("QualityCheckData").ToString
                If _QCData <> "" Then
                    Dim arrQCData() As String = _QCData.Split("|")
                    'Change Length from 14 to 15 an update for the changes made in the TEReport rev 5/02/2022
                    If arrQCData.Length = 14 Or arrQCData.Length = 15 Or arrQCData.Length = 16 Then

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                        If (arrQCDataVal1(1) = "Pass" Or arrQCDataVal1(1) = "Yes") And arrQCDataVal1(1) <> "" And arrQCDataVal1(1) <> "0" Then
                            ws.Cells("AE60").Value = "Yes"
                        Else
                            ws.Cells("AE60").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------


                        Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                        If (arrQCDataVal2(1) = "Pass" Or arrQCDataVal2(1) = "Yes") And arrQCDataVal2(1) <> "" And arrQCDataVal2(1) <> "0" Then
                            ws.Cells("AE61").Value = "Yes"
                        Else
                            ws.Cells("AE61").Value = "N/A"
                        End If
                        If (arrQCDataVal2(0) = "Pass" Or arrQCDataVal2(0) = "Yes") And arrQCDataVal2(0) <> "" And arrQCDataVal2(0) <> "0" Then
                            ws.Cells("AC61").Value = "Yes"
                        Else
                            ws.Cells("AC61").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------



                        Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                        If (arrQCDataVal3(1) = "Pass" Or arrQCDataVal3(1) = "Yes") And arrQCDataVal3(1) <> "" And arrQCDataVal3(1) <> "0" Then
                            ws.Cells("AE62").Value = "Yes"
                        Else
                            ws.Cells("AE62").Value = "N/A"
                        End If
                        If (arrQCDataVal3(0) = "Pass" Or arrQCDataVal3(0) = "Yes") And arrQCDataVal3(0) <> "" And arrQCDataVal3(0) <> "0" Then
                            ws.Cells("AC62").Value = "Yes"
                        Else
                            ws.Cells("AC62").Value = "N/A"
                        End If


                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------


                        Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                        If (arrQCDataVal4(1) = "Pass" Or arrQCDataVal4(1) = "Yes") And arrQCDataVal4(1) <> "" And arrQCDataVal4(1) <> "0" Then
                            ws.Cells("AE63").Value = "Yes"
                        Else
                            ws.Cells("AE63").Value = "N/A"
                        End If



                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------


                        Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                        If (arrQCDataVal5(1) = "Pass" Or arrQCDataVal5(1) = "Yes") And arrQCDataVal5(1) <> "" And arrQCDataVal5(1) <> "0" Then
                            ws.Cells("AE74").Value = "Yes"
                        Else
                            ws.Cells("AE74").Value = "N/A"
                        End If
                        'If (arrQCDataVal5(0) = "Pass" Or arrQCDataVal5(0) = "Yes") And arrQCDataVal5(0) <> "" And arrQCDataVal5(0) <> "0" Then
                        '    ws.Cells("AC74").Value = "Yes"
                        'Else
                        '    ws.Cells("AC74").Value = "N/A"
                        'End If


                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                        If (arrQCDataVal7(1) = "Pass" Or arrQCDataVal7(1) = "Yes") And arrQCDataVal7(1) <> "" And arrQCDataVal7(1) <> "0" Then
                            ws.Cells("AE65").Value = "Yes"
                        Else
                            ws.Cells("AE65").Value = "N/A"
                        End If
                        If (arrQCDataVal7(0) = "Pass" Or arrQCDataVal7(0) = "Yes") And arrQCDataVal7(0) <> "" And arrQCDataVal7(0) <> "0" Then
                            ws.Cells("AC65").Value = "Yes"
                        Else
                            ws.Cells("AC65").Value = "N/A"
                        End If


                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------


                        Dim arrQCDataVal9() As String = arrQCData(8).Split(",")
                        If (arrQCDataVal9(1) = "Pass" Or arrQCDataVal9(1) = "Yes") And arrQCDataVal9(1) <> "" And arrQCDataVal9(1) <> "0" Then
                            ws.Cells("AE66").Value = "Yes"
                        Else
                            ws.Cells("AE66").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------


                        Dim arrQCDataVal10() As String = arrQCData(9).Split(",")
                        If (arrQCDataVal10(1) = "Pass" Or arrQCDataVal10(1) = "Yes") And arrQCDataVal10(1) <> "" And arrQCDataVal10(1) <> "0" Then
                            ws.Cells("AE67").Value = "Yes"
                        Else
                            ws.Cells("AE67").Value = "N/A"
                        End If
                        If (arrQCDataVal10(0) = "Pass" Or arrQCDataVal10(0) = "Yes") And arrQCDataVal10(0) <> "" And arrQCDataVal10(0) <> "0" Then
                            ws.Cells("AC67").Value = "Yes"
                        Else
                            ws.Cells("AC67").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal11() As String = arrQCData(10).Split(",")
                        If (arrQCDataVal11(1) = "Pass" Or arrQCDataVal11(1) = "Yes") And arrQCDataVal11(1) <> "" And arrQCDataVal11(1) <> "0" Then
                            ws.Cells("AE68").Value = "Yes"
                        Else
                            ws.Cells("AE68").Value = "N/A"
                        End If
                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal12() As String = arrQCData(11).Split(",")
                        If (arrQCDataVal12(1) = "Pass" Or arrQCDataVal12(1) = "Yes") And arrQCDataVal12(1) <> "" And arrQCDataVal12(1) <> "0" Then
                            ws.Cells("AE69").Value = "Yes"
                        Else
                            ws.Cells("AE69").Value = "N/A"
                        End If
                        If (arrQCDataVal12(0) = "Pass" Or arrQCDataVal12(0) = "Yes") And arrQCDataVal12(0) <> "" And arrQCDataVal12(0) <> "0" Then
                            ws.Cells("AC69").Value = "Yes"
                        Else
                            ws.Cells("AC69").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal14() As String = arrQCData(12).Split(",")
                        If (arrQCDataVal14(1) = "Pass" Or arrQCDataVal14(1) = "Yes") And arrQCDataVal14(1) <> "" And arrQCDataVal14(1) <> "0" Then
                            ws.Cells("AE70").Value = "Yes"
                        Else
                            ws.Cells("AE70").Value = "N/A"
                        End If
                        If (arrQCDataVal14(0) = "Pass" Or arrQCDataVal14(0) = "Yes") And arrQCDataVal14(0) <> "" And arrQCDataVal14(0) <> "0" Then
                            ws.Cells("AC70").Value = "Yes"
                        Else
                            ws.Cells("AC70").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        Dim arrQCDataVal15() As String = arrQCData(15).Split(",")
                        If (arrQCDataVal15(1) = "Pass" Or arrQCDataVal15(1) = "Yes") And arrQCDataVal15(1) <> "" And arrQCDataVal15(1) <> "0" Then
                            ws.Cells("AE71").Value = "Yes"
                        Else
                            ws.Cells("AE71").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        Dim arrQCDataVal16() As String = arrQCData(15).Split(",")
                        If (arrQCDataVal16(1) = "Pass" Or arrQCDataVal16(1) = "Yes") And arrQCDataVal16(1) <> "" And arrQCDataVal16(1) <> "0" Then
                            ws.Cells("AE74").Value = "Yes"
                        Else
                            ws.Cells("AE74").Value = "N/A"
                        End If

                        If (arrQCDataVal16(0) <> "") Or (arrQCDataVal16(0) <> "0") Then
                            ws.Cells("M75").Value = arrQCDataVal16(0).ToString
                        End If



                    Else

                        '''''''''''''''''''''Is this occurred in ALL DUT or channel during low 
                        'Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                        'If (arrQCDataVal1(1) = "Pass" Or arrQCDataVal1(1) = "Yes") And arrQCDataVal1(1) <> "" And arrQCDataVal1(1) <> "0" Then
                        '    ws.Cells("AE60").Value = "Yes"
                        'Else
                        '    ws.Cells("AE60").Value = "N/A"
                        'End If


                        ''''''''''''''''''''Confirm device name, lot slip vs. OIS?
                        'Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                        'If (arrQCDataVal2(0) = "Pass" Or arrQCDataVal2(0) = "Yes") And arrQCDataVal2(0) <> "" And arrQCDataVal2(0) <> "0" Then
                        '    ws.Cells("AC61").Value = "Yes"
                        'Else
                        '    ws.Cells("AC61").Value = "N/A"
                        'End If
                        'If (arrQCDataVal2(1) = "Pass" Or arrQCDataVal2(1) = "Yes") And arrQCDataVal2(1) <> "" And arrQCDataVal2(1) <> "0" Then
                        '    ws.Cells("AE61").Value = "Yes"
                        'Else
                        '    ws.Cells("AE61").Value = "N/A"
                        'End If


                        '''''''''''''''''''''Confirm program name load vs. OIS? 
                        'Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                        ''If (arrQCDataVal3(0) = "Pass" Or arrQCDataVal3(0) = "Yes") And arrQCDataVal3(0) <> "" And arrQCDataVal3(0) <> "0" Then
                        ''    ws.Cells("AC62").Value = "Yes"
                        ''Else
                        ''    ws.Cells("AC62").Value = "N/A"
                        ''End If
                        'If (arrQCDataVal3(1) = "Pass" Or arrQCDataVal3(1) = "Yes") And arrQCDataVal3(1) <> "" And arrQCDataVal3(1) <> "0" Then
                        '    ws.Cells("AE62").Value = "Yes"
                        'Else
                        '    ws.Cells("AE62").Value = "N/A"
                        'End If


                        '''''''''''''''''''''''A-Disk Used? / System Version Check
                        'Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                        'If (arrQCDataVal4(1) = "Pass" Or arrQCDataVal4(1) = "Yes") And arrQCDataVal4(1) <> "" And arrQCDataVal4(1) <> "0" Then
                        '    ws.Cells("AE63").Value = "Yes"
                        'Else
                        '    ws.Cells("AE63").Value = "N/A"
                        'End If



                        '''''''''''''''''''''Need to conduct repeat accuracy check in burned chip mode n=10pcsx10times
                        'Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                        'If (arrQCDataVal5(0) = "Pass" Or arrQCDataVal5(0) = "Yes") And arrQCDataVal5(0) <> "" And arrQCDataVal5(0) <> "0" Then
                        '    ws.Cells("AC64").Value = "Yes"
                        'Else
                        '    ws.Cells("AC64").Value = "N/A"
                        'End If
                        'If (arrQCDataVal5(1) = "Pass" Or arrQCDataVal5(1) = "Yes") And arrQCDataVal5(1) <> "" And arrQCDataVal5(1) <> "0" Then
                        '    ws.Cells("AE64").Value = "Yes"
                        'Else
                        '    ws.Cells("AE64").Value = "N/A"
                        'End If


                        ''''''''''''''''''''''Lot Monitoring (Bunrui/ mix check) 10 pcs. Min
                        'Dim arrQCDataVal6() As String = arrQCData(5).Split(",")
                        'If (arrQCDataVal6(0) = "Pass" Or arrQCDataVal6(0) = "Yes") And arrQCDataVal6(0) <> "" And arrQCDataVal6(0) <> "0" Then
                        '    ws.Cells("AC73").Value = "Yes"
                        'Else
                        '    ws.Cells("AC73").Value = "N/A"
                        'End If
                        'If (arrQCDataVal6(1) = "Pass" Or arrQCDataVal6(1) = "Yes") And arrQCDataVal6(1) <> "" And arrQCDataVal6(1) <> "0" Then
                        '    ws.Cells("AE73").Value = "Yes"
                        'Else
                        '    ws.Cells("AE73").Value = "N/A"
                        'End If


                        '''''''''''''''''''''External Accessories Connected/Power On address set
                        'Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                        'If (arrQCDataVal7(0) = "Pass" Or arrQCDataVal7(0) = "Yes") And arrQCDataVal7(0) <> "" And arrQCDataVal7(0) <> "0" Then
                        '    ws.Cells("AC65").Value = "Yes"
                        'Else
                        '    ws.Cells("AC65").Value = "N/A"
                        'End If
                        'If (arrQCDataVal7(1) = "Pass" Or arrQCDataVal7(1) = "Yes") And arrQCDataVal7(1) <> "" And arrQCDataVal7(1) <> "0" Then
                        '    ws.Cells("AE65").Value = "Yes"
                        'Else
                        '    ws.Cells("AE65").Value = "N/A"
                        'End If

                        '''''''''''''''''''''''Last test no.check ( Test no. 
                        'Dim arrQCDataVal9() As String = arrQCData(8).Split(",")
                        'If (arrQCDataVal9(1) = "Pass" Or arrQCDataVal9(1) = "Yes") And arrQCDataVal9(1) <> "" And arrQCDataVal9(1) <> "0" Then
                        '    ws.Cells("AE66").Value = "Yes"
                        'Else
                        '    ws.Cells("AE66").Value = "N/A"
                        'End If


                        ''''''''''''''''''''''TELEKO check with evidence(m/c print-out or picture).
                        'Dim arrQCDataVal10() As String = arrQCData(9).Split(",")
                        'If (arrQCDataVal10(0) = "Pass" Or arrQCDataVal10(0) = "Yes") And arrQCDataVal10(0) <> "" And arrQCDataVal10(0) <> "0" Then
                        '    ws.Cells("AC67").Value = "Yes"
                        'Else
                        '    ws.Cells("AC67").Value = "N/A"
                        'End If
                        'If (arrQCDataVal10(1) = "Pass" Or arrQCDataVal10(1) = "Yes") And arrQCDataVal10(1) <> "" And arrQCDataVal10(1) <> "0" Then
                        '    ws.Cells("AE67").Value = "Yes"
                        'Else
                        '    ws.Cells("AE67").Value = "N/A"
                        'End If

                        ''''''''''''''''''''''Tester Boards History Up-dated? (if boards was changed)
                        'Dim arrQCDataVal11() As String = arrQCData(10).Split(",")
                        'If (arrQCDataVal11(1) = "Pass" Or arrQCDataVal11(1) = "Yes") And arrQCDataVal11(1) <> "" And arrQCDataVal11(1) <> "0" Then
                        '    ws.Cells("AE68").Value = "Yes"
                        'Else
                        '    ws.Cells("AE68").Value = "N/A"
                        'End If

                        '''''''''''''''''''''''Tester Network Connection?  (is it properly connect?)
                        'Dim arrQCDataVal12() As String = arrQCData(13).Split(",")
                        'If (arrQCDataVal12(1) = "Pass" Or arrQCDataVal12(1) = "Yes") And arrQCDataVal12(1) <> "" And arrQCDataVal12(1) <> "0" Then
                        '    ws.Cells("AE71").Value = "Yes"
                        'Else
                        '    ws.Cells("AE71").Value = "N/A"
                        'End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                        If (arrQCDataVal1(1) = "Pass" Or arrQCDataVal1(1) = "Yes") And arrQCDataVal1(1) <> "" And arrQCDataVal1(1) <> "0" Then
                            ws.Cells("AE60").Value = "Yes"
                        Else
                            ws.Cells("AE60").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------


                        Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                        If (arrQCDataVal2(1) = "Pass" Or arrQCDataVal2(1) = "Yes") And arrQCDataVal2(1) <> "" And arrQCDataVal2(1) <> "0" Then
                            ws.Cells("AE61").Value = "Yes"
                        Else
                            ws.Cells("AE61").Value = "N/A"
                        End If
                        If (arrQCDataVal2(0) = "Pass" Or arrQCDataVal2(0) = "Yes") And arrQCDataVal2(0) <> "" And arrQCDataVal2(0) <> "0" Then
                            ws.Cells("AC61").Value = "Yes"
                        Else
                            ws.Cells("AC61").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------



                        Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                        If (arrQCDataVal3(1) = "Pass" Or arrQCDataVal3(1) = "Yes") And arrQCDataVal3(1) <> "" And arrQCDataVal3(1) <> "0" Then
                            ws.Cells("AE62").Value = "Yes"
                        Else
                            ws.Cells("AE62").Value = "N/A"
                        End If
                        If (arrQCDataVal3(0) = "Pass" Or arrQCDataVal3(0) = "Yes") And arrQCDataVal3(0) <> "" And arrQCDataVal3(0) <> "0" Then
                            ws.Cells("AC62").Value = "Yes"
                        Else
                            ws.Cells("AC62").Value = "N/A"
                        End If


                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------


                        Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                        If (arrQCDataVal4(1) = "Pass" Or arrQCDataVal4(1) = "Yes") And arrQCDataVal4(1) <> "" And arrQCDataVal4(1) <> "0" Then
                            ws.Cells("AE63").Value = "Yes"
                        Else
                            ws.Cells("AE63").Value = "N/A"
                        End If



                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------


                        Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                        If (arrQCDataVal5(1) = "Pass" Or arrQCDataVal5(1) = "Yes") And arrQCDataVal5(1) <> "" And arrQCDataVal5(1) <> "0" Then
                            ws.Cells("AE74").Value = "Yes"
                        Else
                            ws.Cells("AE74").Value = "N/A"
                        End If
                        'If (arrQCDataVal5(0) = "Pass" Or arrQCDataVal5(0) = "Yes") And arrQCDataVal5(0) <> "" And arrQCDataVal5(0) <> "0" Then
                        '    ws.Cells("AC74").Value = "Yes"
                        'Else
                        '    ws.Cells("AC74").Value = "N/A"
                        'End If


                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                        If (arrQCDataVal7(1) = "Pass" Or arrQCDataVal7(1) = "Yes") And arrQCDataVal7(1) <> "" And arrQCDataVal7(1) <> "0" Then
                            ws.Cells("AE65").Value = "Yes"
                        Else
                            ws.Cells("AE65").Value = "N/A"
                        End If
                        If (arrQCDataVal7(0) = "Pass" Or arrQCDataVal7(0) = "Yes") And arrQCDataVal7(0) <> "" And arrQCDataVal7(0) <> "0" Then
                            ws.Cells("AC65").Value = "Yes"
                        Else
                            ws.Cells("AC65").Value = "N/A"
                        End If


                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------


                        Dim arrQCDataVal9() As String = arrQCData(8).Split(",")
                        If (arrQCDataVal9(1) = "Pass" Or arrQCDataVal9(1) = "Yes") And arrQCDataVal9(1) <> "" And arrQCDataVal9(1) <> "0" Then
                            ws.Cells("AE66").Value = "Yes"
                        Else
                            ws.Cells("AE66").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------


                        Dim arrQCDataVal10() As String = arrQCData(9).Split(",")
                        If (arrQCDataVal10(1) = "Pass" Or arrQCDataVal10(1) = "Yes") And arrQCDataVal10(1) <> "" And arrQCDataVal10(1) <> "0" Then
                            ws.Cells("AE67").Value = "Yes"
                        Else
                            ws.Cells("AE67").Value = "N/A"
                        End If
                        If (arrQCDataVal10(0) = "Pass" Or arrQCDataVal10(0) = "Yes") And arrQCDataVal10(0) <> "" And arrQCDataVal10(0) <> "0" Then
                            ws.Cells("AC67").Value = "Yes"
                        Else
                            ws.Cells("AC67").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal11() As String = arrQCData(10).Split(",")
                        If (arrQCDataVal11(1) = "Pass" Or arrQCDataVal11(1) = "Yes") And arrQCDataVal11(1) <> "" And arrQCDataVal11(1) <> "0" Then
                            ws.Cells("AE68").Value = "Yes"
                        Else
                            ws.Cells("AE68").Value = "N/A"
                        End If
                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal12() As String = arrQCData(11).Split(",")
                        If (arrQCDataVal12(1) = "Pass" Or arrQCDataVal12(1) = "Yes") And arrQCDataVal12(1) <> "" And arrQCDataVal12(1) <> "0" Then
                            ws.Cells("AE69").Value = "Yes"
                        Else
                            ws.Cells("AE69").Value = "N/A"
                        End If
                        If (arrQCDataVal12(0) = "Pass" Or arrQCDataVal12(0) = "Yes") And arrQCDataVal12(0) <> "" And arrQCDataVal12(0) <> "0" Then
                            ws.Cells("AC69").Value = "Yes"
                        Else
                            ws.Cells("AC69").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------

                        Dim arrQCDataVal14() As String = arrQCData(12).Split(",")
                        If (arrQCDataVal14(1) = "Pass" Or arrQCDataVal14(1) = "Yes") And arrQCDataVal14(1) <> "" And arrQCDataVal14(1) <> "0" Then
                            ws.Cells("AE70").Value = "Yes"
                        Else
                            ws.Cells("AE70").Value = "N/A"
                        End If
                        If (arrQCDataVal14(0) = "Pass" Or arrQCDataVal14(0) = "Yes") And arrQCDataVal14(0) <> "" And arrQCDataVal14(0) <> "0" Then
                            ws.Cells("AC70").Value = "Yes"
                        Else
                            ws.Cells("AC70").Value = "N/A"
                        End If

                        '------------------------------------------------------------------------------------------------------------------------------------------------------------------
                        Dim arrQCDataVal15() As String = arrQCData(13).Split(",")
                        If (arrQCDataVal15(1) = "Pass" Or arrQCDataVal15(1) = "Yes") And arrQCDataVal15(1) <> "" And arrQCDataVal15(1) <> "0" Then
                            ws.Cells("AE71").Value = "Yes"
                        Else
                            ws.Cells("AE71").Value = "N/A"
                        End If



                    End If
                End If
                ws.Cells("M76").Value = DR("OverDriveBefore").ToString
                ws.Cells("V76").Value = DR("OverDriveAFter").ToString



                ws.Cells("N61").Value = DR("LotSlipvsOIS").ToString
                ws.Cells("N62").Value = DR("LoadOIS").ToString
                ws.Cells("Y62").Value = DR("LoadTestFlow").ToString
                ws.Cells("O63").Value = DR("FTADisk").ToString
                'If ((tbxExternalAccessories_B.Text.Contains("N/A")) Or (tbxExternalAccessories_B.Text = "")) And (tbxExternalAccessories.Text <> "") Then
                '    ws.Cells("S65").Value = ""
                '    ws.Pictures.Add(Server.MapPath("~/images/A.png"), "S65", 12, 13.5, LengthUnit.Pixel)
                '    ' ws.Cells("T65").Value = DR("ExternalAccessories").ToString
                'Else
                '    ws.Cells("X65").Value = ""
                '    ws.Pictures.Add(Server.MapPath("~/images/B.png"), "X65", 12, 13.5, LengthUnit.Pixel)
                '    ' ws.Cells("AA65").Value = DR("ExternalAccessories_B").ToString
                'End If


                If ((tbxExternalAccessories_B.Text.Contains("N/A")) Or (tbxExternalAccessories_B.Text = "")) And (tbxExternalAccessories.Text <> "") Then
                    ws.Cells("S65").Value = ""
                    ' ws.Pictures.Add(Server.MapPath("~/images/A.png"), "Z64", 12, 13.5, LengthUnit.Pixel)
                    ws.Cells("S65").Value = DR("ExternalAccessories").ToString
                Else
                    ws.Cells("X65").Value = ""
                    'ws.Pictures.Add(Server.MapPath("~/images/B.png"), "AA64", 12, 13.5, LengthUnit.Pixel)
                    ws.Cells("X65").Value = DR("ExternalAccessories_B").ToString
                End If

                ws.Cells("L66").Value = DR("LastTestNoCheck").ToString


                ws.Cells("K78").Value = DR("BoxChangedfrom").ToString
                ws.Cells("S78").Value = DR("BoxChangedTo").ToString

                ws.Cells("L79").Value = DR("TesterChangeFrom").ToString
                ws.Cells("U79").Value = DR("TesterChangeTo").ToString

                ws.Cells("P84").Value = DR("QItemsNoIC").ToString

                If DR("QItemsYN1").ToString = "Yes" Then
                    ws.Cells("V81").Value = DR("QItemsYN1").ToString
                Else
                    ws.Cells("V81").Value = "N/A"
                End If

                If DR("QItemsYN2").ToString = "Yes" Then
                    ws.Cells("V82").Value = DR("QItemsYN2").ToString
                Else
                    ws.Cells("V82").Value = "N/A"
                End If

                If DR("QItemsYN3").ToString = "Yes" Then
                    ws.Cells("V83").Value = DR("QItemsYN3").ToString
                Else
                    ws.Cells("V83").Value = "N/A"
                End If

                If DR("QItemsYN4").ToString = "Yes" Then
                    ws.Cells("V84").Value = DR("QItemsYN4").ToString
                Else
                    ws.Cells("V84").Value = "N/A"
                End If

                If DR("QItemsYN5").ToString = "Yes" Then
                    ws.Cells("V85").Value = DR("QItemsYN5").ToString
                Else
                    ws.Cells("V85").Value = "N/A"
                End If

                'If getProbe() = "" Or getProbe() = DBNull.Value.ToString Then
                '    ws.Cells("V86").Value = "N/A"
                'Else
                '    ws.Cells("V86").Value = getProbe()
                'End If

                'If getProbeAccountNumber() = "" Or getProbeAccountNumber() = DBNull.Value.ToString() Then
                '    ws.Cells("P86").Value = ""
                'Else
                '    ws.Cells("P86").Value = getProbeAccountNumber()
                'End If

                ws.Cells("H60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("H61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("H62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("K60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("K61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("K62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("N60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("N61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("N62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("Q60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Q61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Q62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("T60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("T61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("T62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("W60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("W61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("W62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("Y60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Y61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Y62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("AB60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("AB61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("AB62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center


                'Dim _CPData As String = DR("CPData").ToString
                'If _CPData <> "" Then
                '    Dim arrCPData() As String = _CPData.Split("|")
                '    If arrCPData.Length = 3 Then
                '        Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                '        Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                '        Dim arrCPDataVal3() As String = arrCPData(2).Split(",")

                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal1(0))), "AQ54", 72, 24, LengthUnit.Pixel)
                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal1(1))), "AV54", 72, 24, LengthUnit.Pixel)

                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal2(0))), "AQ55", 72, 24, LengthUnit.Pixel)
                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal2(1))), "AV55", 72, 24, LengthUnit.Pixel)

                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal3(0))), "AQ56", 72, 24, LengthUnit.Pixel)
                '        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal3(1))), "AV56", 72, 24, LengthUnit.Pixel)

                '    End If
                'End If


                'If DR("BMStatusID") = "14" Then
                '    If DR("AcredPMCategoryID").ToString <> DR("PMCategoryID").ToString Then
                '        ws.Cells(72, 4).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("F91").Value = ddlAcceditorBMCategory.SelectedItem.Text 'Me.getProcCodes(DR("AcredPMCategoryID").ToString, "PMCategory", "PMCategoryID", "PMCategory")
                '    End If

                '    If DR("AcredBMContentID").ToString <> DR("BMContentID").ToString Then
                '        ws.Cells(72, 7).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("K91").Value = ddlAccBMContentID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMContentID").ToString, "BMContent", "BMContentID", "BMContent")
                '    End If

                '    If DR("AcredBMCaseID").ToString <> DR("BMCaseID").ToString Then
                '        ws.Cells(72, 10).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("P91").Value = ddlAccRequestItem.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMCaseID").ToString, "BMCase", "BMCaseID", "BMCase")
                '    End If

                '    If DR("AcredBMMCUnitID").ToString <> DR("BMUnitID").ToString Then
                '        ws.Cells(72, 13).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("U91").Value = ddlACCBMUnitID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMMCUnitID").ToString, "BMMCUnit", "BMMCUnitID", "BMMCUnit")
                '    End If

                '    'If DR("AcredBMPointID").ToString <> DR("BMPointID").ToString Then
                '    '    ws.Cells(72, 16).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '    '    ws.Cells("AE69").Value = Me.getProcCodes(DR("AcredBMPointID").ToString, "BMPoint", "BMPointID", "BMPoint")
                '    'End If

                '    If DR("AcredBMWorkContentID").ToString <> DR("BMWorkContentID").ToString Then
                '        ws.Cells(72, 19).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("AE91").Value = ddlBMACCWorkContentID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMWorkContentID").ToString, "BMWorkContent", "BMWorkContentID", "BMWorkContent")
                '    End If

                '    If DR("Why4").ToString <> DR("AcredBMCauseID").ToString Then
                '        ws.Cells(72, 22).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '        ws.Cells("AJ91").Value = ddlBMACCCauseID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMCauseID").ToString, "BMWhy", "BMWhyID", "BMWhy")
                '    End If

                '    'If DR("AcredPREVMeasureID").ToString <> DR("PrevMeasureID").ToString Then
                '    '    ws.Cells(72, 25).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                '    '    ws.Cells("Y74").Value = Me.getProcCodes(DR("AcredPREVMeasureID").ToString, "PREVMeasure", "PREVMeasureID", "PREVMeasure")
                '    'End If
                'End If

                'Total Waiting Time/Stop Time
                'ws.Cells("AS30").Value = DR("TotalStopTime").ToString

                'ws.Cells("H69").Style.ShrinkToFit = True 'PM Category
                'ws.Cells("N69").Style.ShrinkToFit = True 'BM Content
                'ws.Cells("T69").Style.ShrinkToFit = True 'Case
                'ws.Cells("Z69").Style.ShrinkToFit = True 'Machine Unit
                'ws.Cells("AE69").Style.ShrinkToFit = True 'Position
                'ws.Cells("AJ69").Style.ShrinkToFit = True 'Work Content
                'ws.Cells("AO69").Style.ShrinkToFit = True 'BM Cause
                'ws.Cells("Y72").Style.ShrinkToFit = True 'Preventive Measure
                'ws_Action.Cells("A2").Value = "TEST"\\

                ApplyBMChecklistLayout(wb, Me.txtReqProc.Text, bmID)
                ws = wb.Worksheets(1)
                'Dim ws_Action As ExcelWorksheet = wb.Worksheets.Item(2)
                Try


                    ws.Cells("B2").Value = tbxWD1.Text
                    ws.Cells("Q3").Value = tbxWDate1.Text & " " & tbxTime1.Text 'P3 & P7
                    ws.Cells("Q7").Value = tbxDate1End.Text & " " & tbxTime1End.Text
                    ws.Cells("P2").Value = tbxWAcc1.Text

                    ws.Cells("B11").Value = tbxWD2.Text
                    ws.Cells("Q12").Value = tbxWDate2.Text & " " & tbxTime2.Text 'P12 & P16
                    ws.Cells("Q16").Value = tbxDate2End.Text & " " & tbxTime2End.Text
                    ws.Cells("P11").Value = tbxWAcc2.Text

                    ws.Cells("B20").Value = tbxWD3.Text
                    ws.Cells("Q21").Value = tbxWDate3.Text & " " & tbxTime3.Text 'P21 & P25
                    ws.Cells("Q25").Value = tbxDate3End.Text & " " & tbxTime3End.Text
                    ws.Cells("P20").Value = tbxWAcc3.Text

                    ws.Cells("B29").Value = tbxWD4.Text
                    ws.Cells("Q30").Value = tbxWDate4.Text & " " & tbxTime4.Text 'P30 & P34
                    ws.Cells("Q34").Value = tbxDate4End.Text & " " & tbxTime4End.Text
                    ws.Cells("P29").Value = tbxWAcc4.Text

                    ws.Cells("B38").Value = tbxWD5.Text
                    ws.Cells("Q39").Value = tbxWDate5.Text & " " & tbxTime5.Text 'P39 & P43
                    ws.Cells("Q43").Value = tbxDate5End.Text & " " & tbxTime5End.Text
                    ws.Cells("P38").Value = tbxWAcc5.Text

                    ws.Cells("B47").Value = tbxWD6.Text
                    ws.Cells("Q48").Value = tbxWDate6.Text & " " & tbxTime6.Text 'P48 & P52
                    ws.Cells("Q52").Value = tbxDate6End.Text & " " & tbxTime6End.Text
                    ws.Cells("P47").Value = tbxWAcc6.Text

                    ws.Cells("B56").Value = tbxWD7.Text
                    ws.Cells("Q57").Value = tbxWDate7.Text & " " & tbxTime7.Text 'P57 & P61
                    ws.Cells("Q61").Value = tbxDate7End.Text & " " & tbxTime7End.Text
                    ws.Cells("P56").Value = tbxWAcc7.Text

                    ws.Cells("B65").Value = tbxWD8.Text
                    ws.Cells("Q66").Value = tbxWDate8.Text & " " & tbxTime8.Text 'P66 & P70
                    ws.Cells("Q70").Value = tbxDate8End.Text & " " & tbxTime8End.Text
                    ws.Cells("P65").Value = tbxWAcc8.Text

                    ws.Cells("B74").Value = tbxWD9.Text
                    ws.Cells("Q75").Value = tbxWDate9.Text & " " & tbxTime9.Text 'P75 & P79
                    ws.Cells("Q79").Value = tbxDate9End.Text & " " & tbxTime9End.Text
                    ws.Cells("P74").Value = tbxWAcc9.Text

                    ws.Cells("B83").Value = tbxWD10.Text
                    ws.Cells("Q84").Value = tbxWDate10.Text & " " & tbxTime10.Text 'P84 & P88
                    ws.Cells("Q88").Value = tbxDate10End.Text & " " & tbxTime10End.Text
                    ws.Cells("P83").Value = tbxWAcc10.Text
                Catch ex As Exception

                End Try
                ws = wb.Worksheets(3)
                Try


                    ws.Cells("A2").Value = DR("ExternalAccessories").ToString
                    ws.Cells("B2").Value = DR("ExternalAccessories_B").ToString



                    Dim arrCPData1() As String = DR("ExternalAccessoriesData").ToString.Split("|")
                    If arrCPData1.Length <> 0 Then


                        Dim arrCPDataVal2() As String = arrCPData1(0).Split(",")
                        If arrCPDataVal2.Length <> 0 Then
                            ws.Cells("A3").Value = arrCPDataVal2(0)
                            ws.Cells("B3").Value = arrCPDataVal2(1)
                        End If

                        Dim arrCPDataVal3() As String = arrCPData1(1).Split(",")
                        If arrCPDataVal3.Length <> 0 Then
                            ws.Cells("A4").Value = arrCPDataVal3(0)
                            ws.Cells("B4").Value = arrCPDataVal3(1)
                        End If


                        Dim arrCPDataVal4() As String = arrCPData1(2).Split(",")
                        If arrCPDataVal4.Length <> 0 Then
                            ws.Cells("A5").Value = arrCPDataVal4(0)
                            ws.Cells("B5").Value = arrCPDataVal4(1)
                        End If

                        Dim arrCPDataVa5() As String = arrCPData1(3).Split(",")
                        If arrCPDataVal4.Length <> 0 Then
                            ws.Cells("A6").Value = arrCPDataVa5(0)
                            ws.Cells("B6").Value = arrCPDataVa5(1)
                        End If

                    End If




                    Dim arr() As String = DR("QualityCheckData").ToString.Split("|")
                    If arr.Length <> 0 Then
                        Dim arrCPDataVal7() As String = arr(6).Split(",")
                        ws.Cells("C2").Value = arrCPDataVal7(0)
                        ws.Cells("D2").Value = arrCPDataVal7(1)
                    End If

                Catch ex As Exception

                End Try




                ws.PrintOptions.BottomMargin = (0)
                ws.PrintOptions.LeftMargin = (0)
                ws.PrintOptions.TopMargin = (0)
                ws.PrintOptions.RightMargin = (0)
                ws.PrintOptions.FitToPage = False
                ws.PrintOptions.PaperType = PaperType.A4
                ws.PrintOptions.HorizontalCentered = True
                ws.PrintOptions.VerticalCentered = True
                ws.PrintOptions.Portrait = True



                Dim response As HttpResponse = Me.Response
                If isPdf = True Then
                    wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".pdf", New GemBox.Spreadsheet.PdfSaveOptions() With {.SelectionType = SelectionType.EntireFile})
                Else
                    wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".xlsx")
                End If
            Loop


        Else
            Do While DR.Read

                If getVRNumber(1) = "" Or getVRNumber(1) = DBNull.Value.ToString Then
                    ws.Cells("L38").Value = "VR( 1 )"
                Else
                    ws.Cells("L38").Value = "VR( " & getVRNumber(1) & " )"
                End If

                If getVRNumber(2) = "" Or getVRNumber(2) = DBNull.Value.ToString Then
                    ws.Cells("L39").Value = "VR( 2 )"
                Else
                    ws.Cells("L39").Value = "VR( " & getVRNumber(2) & " )"
                End If

                If getVRNumber(3) = "" Or getVRNumber(3) = DBNull.Value.ToString Then
                    ws.Cells("L40").Value = "VR( 3 )"
                Else
                    ws.Cells("L40").Value = "VR( " & getVRNumber(3) & " )"
                End If

                If DR("AQI").ToString = "" Then
                    ws.Cells("AD2").Value = "NO"
                Else
                    ws.Cells("AD2").Value = DR("AQI").ToString
                End If

                If DR("Andon").ToString = "" Then
                    ws.Cells("AJ2").Value = "NO"
                Else
                    ws.Cells("AJ2").Value = DR("Andon").ToString
                End If

                If DR("GLAndon").ToString = "" Then
                    ws.Cells("AP2").Value = "NO"
                Else
                    ws.Cells("AP2").Value = DR("GLAndon").ToString
                End If

                Try
                    If DR("Priority").ToString = "QUALITY BM" Then
                        ws.Cells("AM34").Value = DR("GLConfi").ToString
                        ws.Cells("AZ33").Value = DR("GLConfi").ToString
                        ws.Cells("AZ32").Value = DR("RequestTo").ToString
                        ws.Cells("AW34").Value = DR("Remarks").ToString
                        ws.Cells("AT36").Value = DR("ChangingPoint").ToString
                        ws.Cells("AM33").Value = Format(CDate(DR("GLConfi_Date").ToString), "yy.MM.dd").ToString()
                    End If
                Catch ex As Exception

                End Try



                'ws.Cells("AJ2").Value = DR("PMAndon").ToString

                ws.Cells("AQ87").Value = DR("AccreditorPMReply").ToString
                ws.Cells("AO91").Value = DR("SectionRemarks").ToString


                If DR("AccreditorRemarks").ToString <> "" Then


                    If DR("AccreditorRemarks").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("Z87").Value = DR("AccreditorRemarks").ToString
                Else

                    If DR("AccreditorRemarks_Max").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("Z87").Value = DR("AccreditorRemarks_Max").ToString
                End If

                ws.Cells("AE4").Value = DR("GLConfirmOPReqBy").ToString
                ws.Cells("AV2").Value = DR("GLAndon2").ToString

                'nath 2022
                'ws.Cells("AD2").Value = DR("AQI").ToString
                'ws.Cells("AJ2").Value = DR("Andon").ToString
                'ws.Cells("AP2").Value = DR("GLAndon").ToString
                'ws.Cells("AV2").Value = DR("GLAndon2").ToString
                'nath 2022
                ' ws.Cells("AJ4").Value = DR("GLConfirmOPReqBy").ToString
                'ws.Cells("AD2").Value = DR("AQI").ToString
                ''ws.Cells("AJ2").Value = DR("PMAndon").ToString
                'ws.Cells("AJ2").Value = DR("Andon").ToString
                'ws.Cells("AP2").Value = DR("GLAndon2").ToString
                'ws.Cells("AJ4").Value = DR("GLConfirmOPReqBy").ToString


                'ws.Cells("AG7").Value = DR("OccurrenceDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AM7").Value = DR("GLConfirmOPReqDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AR7").Value = DR("PMConfirmGLOPReqDate").ToString.Split(" ").ToArray().First
                'ws.Cells("AW7").Value = DR("GLRepairConfirmation").ToString.Split(" ").ToArray().First
                'ws.Cells("BD7").Value = DR("EndBM").ToString.Split(" ").ToArray().First



                'Redo the structure of the conditional statement to its thru value in the Combo box 7-27-2020
                'If DR("PMCategoryID").ToString = "1" Then 'Before BM
                '    ws.Cells("G10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf DR("PMCategoryID").ToString = "2" Then 'Before PM
                '    ws.Cells("L10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf DR("PMCategoryID").ToString = "3" Then 'Before CM
                '    ws.Cells("Q10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf DR("PMCategoryID").ToString = "4" Then ' Before Set-up/TC
                '    ws.Cells("V10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf DR("PMCategoryID").ToString = "5" Then 'Before Pre-Process
                '    ws.Cells("AA10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf DR("PMCategoryID").ToString = "6" Or DR("PMCategoryID").ToString = "7" Then  'Others Others
                '    ws.Cells("AF10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'End If

                If DR("PMCategoryID").ToString = "1" Then 'Before BM
                    ws.Cells("G10").Value = "1. BM"
                    ' ws.Cells("G10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "2" Then 'Before PM
                    ws.Cells("G10").Value = "2. PM"
                    ' ws.Cells("L10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "3" Then 'Before CM
                    ws.Cells("G10").Value = "3. CM"
                    ' ws.Cells("Q10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "4" Then ' Before Set-up/TC
                    ws.Cells("G10").Value = "4. SET-UP"
                    'ws.Cells("V10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "5" Then 'Before Pre-Process
                    ws.Cells("G10").Value = "5. Pre-Process"
                    ' ws.Cells("AA10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("PMCategoryID").ToString = "6" Or DR("PMCategoryID").ToString = "7" Then  'Others Others
                    ws.Cells("G10").Value = "6. Others"
                    ' ws.Cells("AF10").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If

                '"✔"

                If DR("Setup").ToString = "Newly Set-up" Then
                    ws.Cells("S13").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/one.png"), "S13", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Lot Change only" Then
                    ws.Cells("S14").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/two.png"), "S14", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Device changed only" Then
                    ws.Cells("AA13").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/three.png"), "AA13", 14, 14, LengthUnit.Pixel)
                ElseIf DR("Setup").ToString = "Others" Then
                    ws.Cells("AA14").Value = ""
                    ws.Pictures.Add(Server.MapPath("~/images/four.png"), "AA14", 14, 14, LengthUnit.Pixel)
                End If '

                'Temporary remove due to wrong print out of the 4M circle 6-29-2020
                'If txt4M_PM.Text = "Machine" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/MC.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'ElseIf txt4M_PM.Text = "MAN" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Man.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'Else
                '    ws.Pictures.Add(Server.MapPath("~/images/Others.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'End If

                '4M BM Print out Circle Selection update 6-29-2020
                'If ddl4m.SelectedValue = "1" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Man.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'ElseIf ddl4m.SelectedValue = "2" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/MC.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'Else
                '    ws.Pictures.Add(Server.MapPath("~/images/Others.png"), "AP36", 2.17, 0.19, LengthUnit.Inch)
                'End If



                'Updated due for the Lot selection of the  BMPrint 7/27/2020
                If DR("OPPosition").ToString = "Start of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "X16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AI16", 14, 14, LengthUnit.Pixel)
                ElseIf DR("OPPosition").ToString = "Middle of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "X16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AI16", 14, 14, LengthUnit.Pixel)
                ElseIf DR("OPPosition").ToString = "End of Lot" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "X16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AD16", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AI16", 14, 14, LengthUnit.Pixel)
                End If

                'If DR("OPRemarks").ToString = "Stable NG" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G19", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("OPRemarks").ToString = "Unstable Testing" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G19", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("OPRemarks").ToString = "Re-occurrence" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G17", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "G18", 14, 14, LengthUnit.Pixel)
                '    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "G19", 14, 14, LengthUnit.Pixel)
                'End If

                ws.Cells("G17").Value = DR("OPRemarks").ToString

                'If DR("Designation").ToString = "Urgent" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/one.png"), "I22", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("Designation").ToString = "Delay" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/two.png"), "N22", 14, 14, LengthUnit.Pixel)
                'ElseIf DR("Designation").ToString = "Normal" Then
                '    ws.Pictures.Add(Server.MapPath("~/images/three.png"), "S22", 14, 14, LengthUnit.Pixel)
                'End If

                ws.Cells("I22").Value = DR("Designation").ToString

                If DR("MCStatus").ToString = "On-Stop" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AK17", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AK22", 14, 14, LengthUnit.Pixel)
                ElseIf DR("MCStatus").ToString = "Operational" Then
                    ws.Pictures.Add(Server.MapPath("~/images/Square.png"), "AK17", 14, 14, LengthUnit.Pixel)
                    ws.Pictures.Add(Server.MapPath("~/images/Check.png"), "AK22", 14, 14, LengthUnit.Pixel)
                End If

                If DR("TestFlow").ToString = "OS" Then
                    ws.Pictures.Add(Server.MapPath("~/images/OS.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A1" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A1.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A2" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A2.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A3" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A3.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A4" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A4.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                ElseIf DR("TestFlow").ToString = "A8" Then
                    ws.Pictures.Add(Server.MapPath("~/images/A8.png"), "X17", 178.16, 19, LengthUnit.Pixel)
                End If

                ws.Cells("BC17").Value = DR("ShipmentDate").ToString()


                If getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "MEKA" Then
                    ws.Cells("G11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "QUALITY" Then
                    ws.Cells("N11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "PERIODIC INSPECTION" Then
                    ws.Cells("G12").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "CORRECTIVE MAINTENANCE" Then

                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "FEEDBACK INVESTIGATION" Then

                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "SETUP" Then

                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "PM DETECTION" Then
                    ws.Cells("N12").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "OP DETECTION" Then
                    ws.Cells("AA11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "OTHERS" Then
                    ws.Cells("U11").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf getProcCodes(DR("BMContentID").ToString, "BMContent", "BMContentID", "BMContent") = "PRE/POST-PROCESS FEEDBACK INVESTIGATION" Then
                    ws.Cells("U12").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If

                'Update the WorkDetails printout and include the DateTime Start/Ended requested 7/1/2021
                'Update the WorkDetails printout to extend the row space. 6/2/2021
                'Update the WorkDetails printout added time by Rey 2022
                'ws_WorDetails.Cells("B2").Value = DR("WD1").ToString
                'ws_WorDetails.Cells("P3").Value = DR("WDate1").ToString 'P3 & P7 Item1 Work Started
                'ws_WorDetails.Cells("P7").Value = DR("WDDate1End").ToString ' Item1 Work Ended


                'ws_WorDetails.Cells("B11").Value = DR("WD2").ToString
                'ws_WorDetails.Cells("P12").Value = DR("WDate2").ToString 'P12 & P16
                'ws_WorDetails.Cells("P16").Value = DR("WDDate2End").ToString

                'ws_WorDetails.Cells("B20").Value = DR("WD3").ToString
                'ws_WorDetails.Cells("P21").Value = DR("WDate3").ToString 'P21 & P25
                'ws_WorDetails.Cells("P25").Value = DR("WDDate3End").ToString

                'ws_WorDetails.Cells("B29").Value = DR("WD4").ToString
                'ws_WorDetails.Cells("P30").Value = DR("WDate4").ToString 'P30 & P34
                'ws_WorDetails.Cells("P34").Value = DR("WDDate4End").ToString

                'ws_WorDetails.Cells("B38").Value = DR("WD5").ToString
                'ws_WorDetails.Cells("P39").Value = DR("WDate5").ToString 'P39 & P43
                'ws_WorDetails.Cells("P43").Value = DR("WDDate5End").ToString

                'ws_WorDetails.Cells("B47").Value = DR("WD6").ToString
                'ws_WorDetails.Cells("P48").Value = DR("WDate6").ToString 'P48 & P52
                'ws_WorDetails.Cells("P52").Value = DR("WDDate6End").ToString

                'ws_WorDetails.Cells("B56").Value = DR("WD7").ToString
                'ws_WorDetails.Cells("P57").Value = DR("WDate7").ToString 'P57 & P61
                'ws_WorDetails.Cells("P61").Value = DR("WDDate7End").ToString

                'ws_WorDetails.Cells("B65").Value = DR("WD8").ToString
                'ws_WorDetails.Cells("P66").Value = DR("WDate8").ToString 'P66 & P70
                'ws_WorDetails.Cells("P70").Value = DR("WDDate8End").ToString

                'ws_WorDetails.Cells("B74").Value = DR("WD9").ToString
                'ws_WorDetails.Cells("P75").Value = DR("WDate9").ToString 'P75 & P79
                'ws_WorDetails.Cells("P79").Value = DR("WDDate9End").ToString

                'ws_WorDetails.Cells("B83").Value = DR("WD10").ToString
                'ws_WorDetails.Cells("P84").Value = DR("WDate10").ToString 'P84 & P88
                'ws_WorDetails.Cells("P88").Value = DR("WDDate10End").ToString



                ws.Cells("K13").Value = DR("TestNoNG").ToString
                ws.Cells("K14").Value = DR("LotNG").ToString
                ws.Cells("K15").Value = DR("KeepSample").ToString
                ws.Cells("K16").Value = DR("BinCat").ToString

                ws.Cells("BD12").Value = DR("TesterNo").ToString
                ws.Cells("AW12").Value = DR("MCNo").ToString
                ws.Cells("AQ12").Value = DR("CellLine").ToString
                ws.Cells("AS16").Value = DR("DeviceName").ToString
                ws.Cells("W20").Value = DR("PKGName").ToString
                ws.Cells("AS18").Value = DR("LOTNo").ToString

                ws.Cells("AA18").Value = DR("DUT").ToString
                ws.Cells("V19").Value = DR("BoxNo").ToString
                ws.Cells("AF19").Value = DR("SubDUT").ToString
                'ws.Cells("W21").Value = DR("Freq").ToString

                ws.Cells("Y4").Value = DR("RequestedBy").ToString 'OP ID No.
                'ws.Cells("AG4").Style.WrapText = True

                ws.Cells("AE77").Value = DR("GLConfirmOPReqBy").ToString 'GL ID No.
                ws.Cells("AI77").Value = tbxTEJudgment.Text 'TE ID No. rev 12/4/2020


                'Additional Function in the report due to adjustment with the TEReport rev 05/04/2022
                'Modified 03-15-2023
                Dim TEjudgement As String = DR("d_TEJudgment").ToString
                If TEjudgement <> "" Then
                    ws.Cells("AF78").Value = TEjudgement
                Else
                    ws.Cells("AF78").Value = "N/A"
                End If


                If (DR("PMConfirmGLOPReqBy").ToString = DR("RepairedByEnd").ToString) Then
                    ws.Cells("AK4").Value = DR("PMConfirmGLOPReqBy").ToString()  'PM ID No.
                Else
                    ws.Cells("AK4").Value = DR("PMConfirmGLOPReqBy").ToString() & ", " & DR("RepairedByEnd").ToString()
                End If

                'Temporary remove due to adjustment with the TEReport rev 05/04/2022
                'ws.Cells("AI75").Value = tbxTEJudgment.Text 'CurrentTE ID No. rev 12/4/2020

                ws.Cells("AQ4").Value = DR("GLRepairConfirmationBy").ToString 'GL ID No.
                ws.Cells("BC4").Value = DR("SectCommentBy").ToString 'PM ID No.
                ws.Cells("AW4").Value = DR("EndBMBy").ToString 'PM ID No.
                'ws.Cells("BC62").Value = DR("EndBMBy").ToString 'PM ID No.

                ws.Cells("AB55").Value = DR("MittomonaiClaim").ToString

                'If ddlMittomonaiClaim.SelectedValue = "Yes" Then
                '    ws.Cells("AB55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf ddlMittomonaiClaim.SelectedValue = "No" Then
                '    ws.Cells("AD55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'ElseIf ddlMittomonaiClaim.SelectedValue = "Not Applicable" Then
                '    ws.Cells("AF55").Style.Font.UnderlineStyle = UnderlineStyle.Single
                'End If



                If DR("MCStatus").ToString = "" Then
                ElseIf DR("MCStatus").ToString = "Stop" Then
                    'ws.Cells("AQ16").Style.Font.Weight = ExcelFont.BoldWeight
                    ws.Cells("AQ16").Style.Font.UnderlineStyle = UnderlineStyle.Single
                ElseIf DR("MCStatus").ToString = "Running" Then
                    'ws.Cells("AZ16").Style.Font.Weight = ExcelFont.BoldWeight
                    ws.Cells("AZ16").Style.Font.UnderlineStyle = UnderlineStyle.Single
                End If


                Dim arrDT As String() = DR("OccurrenceDate").ToString().Split(" ").ToArray()

                'ws.Cells("AS18").Value = arrDT(1) & " " & arrDT(2) 'Time RequestedAS26
                'ws.Cells("AS20").Value = DR("StartOfRepair").ToString 'TE Request Time
                'ws.Cells("AS24").Value = DR("StartOfRepair").ToString 'Time Ended
                ws.Cells("AS24").Value = DR("EndOfRepair").ToString 'Time Ended
                'ws.Cells("K13").Value = DR("RequestItem").ToString
                ws.Cells("AS20").Value = DR("OccurrenceDate").ToString()
                ws.Cells("AS22").Value = DR("StartOfRepair").ToString 'Time Ended

                'ws.Cells("K15").Value = DR("RequestContent").ToString
                'ws.Cells("E23").Value = DR("ConditionAfterAdj").ToString & " " & DR("ConditionAfterAdjMin").ToString & "/" & DR("ConditionAfterAdjMax").ToString
                'ws.Cells("AC17").Value = DR("AQI").ToString

                ws.Cells("AO37").Value = DR("Why1")
                ws.Cells("AO40").Value = DR("Why2")
                ws.Cells("AO43").Value = DR("Why3")
                ws.Cells("AO46").Value = DR("Why5")
                'ws.Cells("E34").Value = DR("Why3")
                'ws.Cells("E37").Value = ddlWhy4.SelectedItem.Text
                'ws.Cells("AQ28").Value = DR("AccreditorRemarks").ToString
                ws.Cells("AM76").Value = DR("PMUnknown")


                'Temporary Disable this items for the changes in the TEReport 05/02/2022
                'ws.Cells("AS57").Value = DR("LotSampleNG").ToString()
                'ws.Cells("AW57").Value = DR("LotSampleUntested").ToString()
                'ws.Cells("BA57").Value = DR("LotSampleTTL").ToString()

                'Temporary Added this function for the changes in the TEReport 05/02/2022
                Dim LotSampleNGUntested = DR("UntestedSample")
                Dim arrData() As String = LotSampleNGUntested.Split("|")
                If (arrData.Length = 5) Then
                    Dim arrDataVal1() As String = arrData(0).Split(",")
                    ws.Cells("AQ70").Value = arrDataVal1(0).ToString
                    ws.Cells("AT70").Value = arrDataVal1(1).ToString
                    ws.Cells("AX70").Value = arrDataVal1(2).ToString
                    Try
                        ws.Cells("BB70").Value = arrDataVal1(3).ToString
                        ws.Cells("BE70").Value = arrDataVal1(4).ToString
                    Catch ex As Exception

                    End Try


                    Dim arrDataVal2() As String = arrData(1).Split(",")
                    ws.Cells("AQ71").Value = arrDataVal2(0).ToString
                    ws.Cells("AT71").Value = arrDataVal2(1).ToString
                    ws.Cells("AX71").Value = arrDataVal2(2).ToString
                    Try
                        ws.Cells("BB71").Value = arrDataVal2(3).ToString
                        ws.Cells("BE71").Value = arrDataVal2(4).ToString
                    Catch ex As Exception

                    End Try


                    Dim arrDataVal3() As String = arrData(2).Split(",")
                    ws.Cells("AQ72").Value = arrDataVal3(0).ToString
                    ws.Cells("AT72").Value = arrDataVal3(1).ToString
                    ws.Cells("AX72").Value = arrDataVal3(2).ToString
                    Try
                        ws.Cells("BB72").Value = arrDataVal3(3).ToString
                        ws.Cells("BE72").Value = arrDataVal3(4).ToString
                    Catch ex As Exception

                    End Try


                    Dim arrDataVal4() As String = arrData(3).Split(",")
                    ws.Cells("AQ73").Value = arrDataVal4(0).ToString
                    ws.Cells("AT73").Value = arrDataVal4(1).ToString
                    ws.Cells("AX73").Value = arrDataVal4(2).ToString
                    Try
                        ws.Cells("BB73").Value = arrDataVal4(3).ToString
                        ws.Cells("BE73").Value = arrDataVal4(4).ToString
                    Catch ex As Exception

                    End Try


                    Dim arrDataVal5() As String = arrData(4).Split(",")
                    ws.Cells("AQ74").Value = arrDataVal5(0).ToString
                    ws.Cells("AT74").Value = arrDataVal5(1).ToString
                    ws.Cells("AX74").Value = arrDataVal5(2).ToString
                    Try
                        ws.Cells("BB74").Value = arrDataVal5(3).ToString
                        ws.Cells("BE74").Value = arrDataVal5(4).ToString
                    Catch ex As Exception

                    End Try


                End If

                Dim _WData As String = DR("ItemTotalQTYData").ToString
                If _WData <> "" Then
                    Dim arrWData() As String = _WData.Split("|")
                    If arrWData.Length = 2 Then
                        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                        'ws.Cells("AP52").Value = arrWDataVal1(0).ToString
                        'ws.Cells("AS52").Value = arrWDataVal1(1).ToString
                        'ws.Cells("AV52").Value = arrWDataVal1(2).ToString
                        'ws.Cells("AY52").Value = arrWDataVal1(3).ToString
                        'ws.Cells("BB52").Value = arrWDataVal1(4).ToString

                        Dim arrWDataVal2() As String = arrWData(1).Split(",")
                        'ws.Cells("AP54").Value = arrWDataVal2(0).ToString
                        'ws.Cells("AS54").Value = arrWDataVal2(1).ToString
                        'ws.Cells("AV54").Value = arrWDataVal2(2).ToString
                        'ws.Cells("AY54").Value = arrWDataVal2(3).ToString
                        'ws.Cells("BB54").Value = arrWDataVal2(4).ToString

                        'Additional code if ever the value here is incomplete 01/08/2021
                        If ws.Cells("AP54").Value = "" Then
                            ws.Cells("AP54").Value = tbxCheckedBy2.Text
                        End If

                        If ws.Cells("AS54").Value = "" Then
                            ws.Cells("AS54").Value = tbxPass2.Text
                        End If

                        If ws.Cells("AV54").Value = "" Then
                            ws.Cells("AV54").Value = tbxFail2.Text
                        End If

                        If ws.Cells("AY54").Value = "" Then
                            ws.Cells("AY54").Value = tbxTTL2.Text
                        End If

                        If ws.Cells("BB54").Value = "" Then
                            ws.Cells("BB54").Value = tbxVisual2.Text
                        End If

                    End If
                End If

                Dim _4Data As String = DR("FourMData").ToString
                If _4Data <> "" Then
                    Dim arrWData() As String = _4Data.Split("|")

                    'Added new conditional code for simulation 7/27/2020
                    If ddl4m.SelectedValue = 1 Then 'For Man
                        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                        ws.Cells("AQ59").Value = arrWDataVal1(0).ToString
                        ws.Cells("AY59").Value = arrWDataVal1(1).ToString
                    ElseIf ddl4m.SelectedValue = 2 Then 'For Machine
                        Dim arrWDataVal2() As String = arrWData(0).Split(",")
                        ws.Cells("AQ61").Value = arrWDataVal2(0).ToString
                        ws.Cells("AY61").Value = arrWDataVal2(1).ToString
                    ElseIf ddl4m.SelectedValue = 3 Then 'For Materials / Parts
                        Dim arrWDataVal3() As String = arrWData(0).Split(",")
                        ws.Cells("AQ63").Value = arrWDataVal3(0).ToString
                        ws.Cells("AY63").Value = arrWDataVal3(1).ToString
                    ElseIf ddl4m.SelectedValue = 3 Then 'For Method
                        Dim arrWDataVal4() As String = arrWData(0).Split(",")
                        ws.Cells("AQ65").Value = arrWDataVal4(0).ToString
                        ws.Cells("AY65").Value = arrWDataVal4(1).ToString
                    End If

                    ' for checking of the 4M which is the Cause and Prevention 7/27/2020
                    'If arrWData.Length = 4 Then
                    '    Dim arrWDataVal1() As String = arrWData(0).Split(",")
                    '    ws.Cells("AQ62").Value = arrWDataVal1(0).ToString
                    '    ws.Cells("AY62").Value = arrWDataVal1(1).ToString

                    '    Dim arrWDataVal2() As String = arrWData(1).Split(",")
                    '    ws.Cells("AQ64").Value = arrWDataVal2(0).ToString
                    '    ws.Cells("AY64").Value = arrWDataVal2(1).ToString

                    '    Dim arrWDataVal3() As String = arrWData(2).Split(",")
                    '    ws.Cells("AQ66").Value = arrWDataVal3(0).ToString
                    '    ws.Cells("AY66").Value = arrWDataVal3(1).ToString

                    '    Dim arrWDataVal4() As String = arrWData(3).Split(",")
                    '    ws.Cells("AQ68").Value = arrWDataVal4(0).ToString
                    '    ws.Cells("AY68").Value = arrWDataVal4(1).ToString

                    'End If

                End If

                Dim _ADData As String = DR("AdjustedRecordData").ToString
                If _ADData <> "" Then
                    Dim arrWData() As String = _ADData.Split("|")
                    If arrWData.Length = 3 Then
                        Dim arrWDataVal1() As String = arrWData(0).Split(",")
                        ws.Cells("U38").Value = arrWDataVal1(0).ToString
                        ws.Cells("AA38").Value = arrWDataVal1(1).ToString
                        ws.Cells("AG38").Value = arrWDataVal1(2).ToString

                        Dim arrWDataVal2() As String = arrWData(1).Split(",")
                        ws.Cells("U39").Value = arrWDataVal2(0).ToString
                        ws.Cells("AA39").Value = arrWDataVal2(1).ToString
                        ws.Cells("AG39").Value = arrWDataVal2(2).ToString

                        Dim arrWDataVal3() As String = arrWData(2).Split(",")
                        ws.Cells("U40").Value = arrWDataVal3(0).ToString
                        ws.Cells("AA40").Value = arrWDataVal3(1).ToString
                        ws.Cells("AG40").Value = arrWDataVal3(2).ToString
                    End If
                End If

                ws.Cells("BE52").Value = DR("TESign").ToString()
                ws.Cells("BE53").Value = DR("PDSign1").ToString()
                ws.Cells("BE54").Value = DR("GLRepairConfirmationBy").ToString() '

                'Temporary Disabled this item due to changes in the TEReport 5/02/2022
                'ws.Cells("BD57").Value = DR("TESign").ToString()

                ws.Cells("M23").Value = DR("DropICCheck").ToString()
                ws.Cells("D25").Value = DR("ReqTestNoNG").ToString()
                ws.Cells("AB23").Value = DR("DropICTreatedBy").ToString()

                'Details of T.E
                ws.Cells("D51").Value = DR("QAction").ToString() 'tbxQAction.Text

                ws.Cells("O29").Value = tbxCI_A3.Text
                ws.Cells("O30").Value = tbxCI_A4.Text
                ws.Cells("O31").Value = tbxCI_B5.Text
                ws.Cells("O32").Value = tbxCI_A6.Text
                ws.Cells("O33").Value = tbxCI_A7.Text

                ws.Cells("S27").Value = tbxCI_B1.Text
                ws.Cells("S28").Value = tbxCI_B2.Text

                ws.Cells("T29").Value = tbxCI_B3.Text
                ws.Cells("T30").Value = tbxCI_B4.Text
                ws.Cells("T31").Value = tbxCI_A5.Text
                ws.Cells("T32").Value = tbxCI_B6.Text
                ws.Cells("T33").Value = tbxCI_B7.Text

                ws.Cells("Y27").Value = tbxCI_C1.Text
                ws.Cells("Y28").Value = tbxCI_C2.Text
                ws.Cells("Y29").Value = tbxCI_C3.Text
                ws.Cells("Y30").Value = tbxCI_C4.Text
                ws.Cells("Y31").Value = tbxCI_C5.Text
                ws.Cells("Y32").Value = tbxCI_C6.Text
                ws.Cells("Y33").Value = tbxCI_C7.Text
                ws.Cells("Y34").Value = tbxCI_C8.Text


                ws.Cells("AH27").Value = tbxCI_D1.Text
                ws.Cells("AH28").Value = tbxCI_D2.Text
                ws.Cells("AH29").Value = tbxCI_D3.Text
                ws.Cells("AH30").Value = tbxCI_D4.Text
                ws.Cells("AH31").Value = tbxCI_D5.Text
                ws.Cells("AH32").Value = tbxCI_D6.Text
                ws.Cells("AH33").Value = tbxCI_D7.Text
                ws.Cells("AH34").Value = tbxCI_D8.Text


                If DR("AccreditorRemarks").ToString <> "" Then


                    If DR("AccreditorRemarks").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("AO91").Value = DR("AccreditorRemarks").ToString
                Else

                    If DR("AccreditorRemarks_Max").ToString <> "" Then
                        ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    End If
                    ws.Cells("AO91").Value = DR("AccreditorRemarks_Max").ToString
                End If


                'If DR("AccreditorRemarks").ToString <> "" Then
                '    ws.Cells(91, 93).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                'End If

                'ws.Cells("AT91").Value = DR("AccreditorRemarks").ToString
                'Adjusted: 02-07-2023
                ' ws.Cells("AO91").Value = DR("AccreditorRemarks").ToString
                'ws.Cells("AZ25").Value = DR("AccreditorPMReply").ToString
                'ws.Cells("E50").Value = Me.getBMWhyInfo(DR("Why4"), "BM4M")
                'ws.Cells("BD65").Value = Me.getBMWhyInfo(DR("Why4"), "BM4M")

                ws.Cells("AB82").Value = DR("ChangePartsName1").ToString
                ws.Cells("AQ82").Value = DR("ChangePartsType1").ToString
                ws.Cells("BE82").Value = DR("ChangePartsQty1").ToString
                'ws.Cells("BC50").Value = If(DR("ChangePartsName1").ToString IsNot "", DR("ChangePartsNewReworked1").ToString, "")

                ws.Cells("AB83").Value = DR("ChangePartsName2").ToString
                ws.Cells("AQ83").Value = DR("ChangePartsType2").ToString
                ws.Cells("BE83").Value = DR("ChangePartsQty2").ToString
                'ws.Cells("BC51").Value = If(DR("ChangePartsName2").ToString IsNot "", DR("ChangePartsNewReworked2").ToString, "")

                ws.Cells("AB84").Value = DR("ChangePartsName3").ToString
                ws.Cells("AQ84").Value = DR("ChangePartsType3").ToString
                ws.Cells("BE84").Value = DR("ChangePartsQty3").ToString
                'ws.Cells("BC52").Value = If(DR("ChangePartsName3").ToString IsNot "", DR("ChangePartsNewReworked3").ToString, "")

                ws.Cells("AB85").Value = DR("ChangePartsName4").ToString
                ws.Cells("AQ85").Value = DR("ChangePartsType4").ToString
                ws.Cells("BE85").Value = DR("ChangePartsQty4").ToString
                'ws.Cells("BC53").Value = If(DR("ChangePartsName4").ToString IsNot "", DR("ChangePartsNewReworked4").ToString, "")

                'Temporary change the formula it should be the time when the GL Approves the request to TE Accept the request plus when it is on hold 2/5/2021
                'Dim wtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("OccurrenceDate").ToString), CDate(DR("PMConfirmGLOPReqDate").ToString)) 'convert it to min instead of hour
                'ws.Cells("AS26").Value = wtTotal.ToString 'WT
                'Dim rtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) 'convert it to min instead of hour
                'ws.Cells("AS28").Value = rtTotal.ToString 'RT


                ' Dim wtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("GLConfirmOPReqDate").ToString), CDate(DR("PMConfirmGLOPReqDate").ToString)) 'convert it to min instead of hour
                Dim TStopTime As String = DR("TotalStopTime").ToString
                If TStopTime = "" Then
                    TStopTime = "0"
                End If
                ' wtTotal = wtTotal + Decimal.Parse(TStopTime)
                ' ws.Cells("AS30").Value = wtTotal.ToString 'WT
                ws.Cells("AS26").Value = DR("WaitingTime1").ToString
                'ws.Cells("AS28").Value = DR("MonitoringTime1").ToString
                ws.Cells("AS28").Value = DR("RepairTime1").ToString
                'Had to update the formula for the repair time and remove the time for the SOCKETPD ON HOLD BM requested 6-28-2021
                'Had to modify the rtTotal so that we could filter the old that doesn't SOCKETPD DATE 7-5-2021 
                'Rey 2022

                Dim DCStartOfRepair As String = DR("StartOfRepair").ToString
                Dim DCEndOfRepair As String = DR("EndOfRepair").ToString
                Dim DCSKCTPDOnHoldDate As String = DR("SKCTPDOnHoldDate").ToString
                Dim DCSKCTPDReleaseDate As String = DR("SKCTPDReleaseDate").ToString

                'Rey 2022
                'Dim rtTotal As Decimal
                'If lblTotalSocketPDtime.Text = "" Or (lblSocketPDOnHold_Date.Text = "" And lblSocketPDOnHold_Release.Text = "") Then
                '    rtTotal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) - Decimal.Parse(TStopTime)
                'Else
                '    rtTotal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) - DateDiff(DateInterval.Minute, CDate(DR("SKCTPDOnHoldDate").ToString), CDate(DR("SKCTPDReleaseDate").ToString)) - Decimal.Parse(TStopTime) 'convert it to min instead of hour
                'End If
                '==================================================================================================================

                'Dim rtTotal As Decimal = DateDiff(DateInterval.Minute, CDate(DR("StartOfRepair").ToString), CDate(DR("EndOfRepair").ToString)) 'convert it to min instead of hour
                ' rtTotal = rtTotal - Decimal.Parse(TStopTime)
                ' ws.Cells("AS32").Value = rtTotal.ToString 'RT

                'Dim TST As Decimal = wtTotal + rtTotal
                'ws.Cells("AS34").Value = TST.ToString
                ws.Cells("AQ30").Value = Decimal.Parse(DR("WaitingTime1").ToString) + Decimal.Parse(DR("RepairTime1").ToString)
                ws.Cells("BB30").Value = DR("MonitoringTime1").ToString
                'ws.Cells("G50").Value = DR("LotNoForInspection").ToString

                ws.Cells("A91").Value = DR("RepairedByEnd").ToString
                'ws.Cells("H65").Value = Me.getProcCodes(DR("BMCategoryID").ToString, "PMCategory", "PMCategoryID", "PMCategory")
                ws.Cells("F91").Value = ddlOPClassification.SelectedItem.Text

                'ws.Cells("K91").Value = Me.getProcCodes(DR("BMContentID").ToString, "TEContent", "BMContentID", "BMContent")
                'ws.Cells("P91").Value = Me.getProcCodes(DR("BMCaseID").ToString, "TECase", "BMCaseID", "BMCase")
                'ws.Cells("U91").Value = Me.getProcCodes(DR("BMUnitID").ToString, "BMTEUnit", "BMTEUnitID", "BMTEUnit")
                'ws.Cells("Z91").Value = Me.getProcCodes(DR("BMPointID").ToString, "TEPoint", "BMPointID", "BMPoint")
                'ws.Cells("AE91").Value = Me.getProcCodes(DR("BMWorkContentID").ToString, "TEWorkContent", "BMWorkContentID", "BMWorkContent")
                'ws.Cells("AJ91").Value = Me.getProcCodes(DR("BMCauseID").ToString, "TECause ", "BMCauseID", "BMCause")
                'ws.Cells("AO91").Value = Me.getProcCodes(DR("PrevMeasureID").ToString, "TEPREVMeasure", "PREVMeasureID", "PREVMeasure")
                'Modified: 02-07-2023
                'ws.Cells("K91").Value = Me.getProcCodes(DR("BMContentID").ToString, "TEContent", "BMContentID", "BMContent")
                ws.Cells("K91").Value = Me.getProcCodes(DR("BMCaseID").ToString, "TECase", "BMCaseID", "BMCase")
                ws.Cells("P91").Value = Me.getProcCodes(DR("BMUnitID").ToString, "BMTEUnit", "BMTEUnitID", "BMTEUnit")
                ws.Cells("U91").Value = Me.getProcCodes(DR("BMPointID").ToString, "TEPoint", "BMPointID", "BMPoint")
                ws.Cells("Z91").Value = Me.getProcCodes(DR("BMWorkContentID").ToString, "TEWorkContent", "BMWorkContentID", "BMWorkContent")
                ws.Cells("AE91").Value = Me.getProcCodes(DR("BMCauseID").ToString, "TECause ", "BMCauseID", "BMCause")
                ws.Cells("AJ91").Value = Me.getProcCodes(DR("PrevMeasureID").ToString, "TEPREVMeasure", "PREVMeasureID", "PREVMeasure")


                ws.Cells("AL65").Value = DR("AcredINSPN").ToString





                'Treatment
                '    ws_Action.Cells("A2").Value = DR("Treatment1").ToString
                'ws_Action.Cells("A3").Value = DR("Treatment2").ToString
                'ws_Action.Cells("A4").Value = DR("Treatment3").ToString
                'ws_Action.Cells("A5").Value = DR("Treatment4").ToString
                'ws_Action.Cells("A6").Value = DR("Treatment5").ToString

                'ws_Action.Cells("B22").Value = DR("Treatment6").ToString
                'ws_Action.Cells("B26").Value = DR("Treatment7").ToString
                'ws_Action.Cells("B30").Value = DR("Treatment8").ToString
                'ws_Action.Cells("B34").Value = DR("Treatment9").ToString
                'ws_Action.Cells("B38").Value = DR("Treatment10").ToString

                'Add On Data on WorkDetails rev 11/11/2021
                ws.Cells("AF80").Value = DR("WDSetupQty").ToString
                ws.Cells("AR80").Value = DR("WDWIPQty").ToString
                ws.Cells("BD80").Value = DR("WDBoxBoardQty").ToString

                'Add On Data on EDS-CSP Data rev 11/11/2021
                If Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP" Then
                    ws.Cells("I87").Value = DR("ProbeRingBefore").ToString
                    ws.Cells("T87").Value = DR("ProbeRingAfter").ToString
                    ws.Cells("I89").Value = DR("IronPlateBefore").ToString
                    ws.Cells("T89").Value = DR("IronPlateAfter").ToString
                    ws.Cells("Z84").Value = DR("EDSTotalDutNG").ToString
                    ws.Cells("AI84").Value = DR("EDSTotalDutCOUNT").ToString
                    ws.Cells("AA87").Value = DR("StopAddAxisX").ToString
                    ws.Cells("AJ87").Value = DR("StopAddAxisY").ToString
                    ws.Cells("AA89").Value = DR("StartAddAxisX").ToString
                    ws.Cells("AJ89").Value = DR("StartAddAxisY").ToString
                    ws.Cells("AT87").Value = DR("OverDriveBefore").ToString
                    ws.Cells("BC87").Value = DR("OverDriveAFter").ToString
                Else
                End If

                ''~~~~~~~~~~~~~~~~~~~~~~~~~~TE TEMPLATE        
                Dim _QCData_QC As String = DR("QcJudgement").ToString
                If _QCData_QC <> "" Then
                    Dim arrQCData() As String = _QCData_QC.Split("|")

                    Dim arrQCDataVal6() As String = arrQCData(0).Split(",")
                    If (arrQCDataVal6(1) = "Pass" Or arrQCDataVal6(1) = "Yes") And arrQCDataVal6(1) <> "" And arrQCDataVal6(1) <> "0" Then
                        ws.Cells("AE73").Value = "Yes"
                    Else
                        ws.Cells("AE73").Value = "N/A"
                    End If
                    If (arrQCDataVal6(0) = "Pass" Or arrQCDataVal6(0) = "Yes") And arrQCDataVal6(0) <> "" And arrQCDataVal6(0) <> "0" Then
                        ws.Cells("AC73").Value = "Yes"
                    Else
                        ws.Cells("AC73").Value = "N/A"
                    End If




                End If
                Dim _QCData As String = DR("QualityCheckData").ToString
                If _QCData <> "" Then
                    Dim arrQCData() As String = _QCData.Split("|")
                    'Change Length from 14 to 15 an update for the changes made in the TEReport rev 5/02/2022
                    If arrQCData.Length = 14 Or arrQCData.Length = 15 Then


                        Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                        If (arrQCDataVal1(1) = "Pass" Or arrQCDataVal1(1) = "Yes") And arrQCDataVal1(1) <> "" And arrQCDataVal1(1) <> "0" Then
                            ws.Cells("AE59").Value = "Yes"
                        Else
                            ws.Cells("AE59").Value = "N/A"
                        End If
                        'If (arrQCDataVal1(0) = "Pass" Or arrQCDataVal1(0) = "Yes") And arrQCDataVal1(0) <> "" And arrQCDataVal1(0) <> "0" Then
                        '    ws.Cells("AC59").Value = arrQCDataVal1(0).ToString
                        '    'Else
                        '    '    ws.Cells("AC59").Value = "N/A"
                        'End If

                        Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                        If (arrQCDataVal2(1) = "Pass" Or arrQCDataVal2(1) = "Yes") And arrQCDataVal2(1) <> "" And arrQCDataVal2(1) <> "0" Then
                            ws.Cells("AE60").Value = "Yes"
                        Else
                            ws.Cells("AE60").Value = "N/A"
                        End If
                        If (arrQCDataVal2(0) = "Pass" Or arrQCDataVal2(0) = "Yes") And arrQCDataVal2(0) <> "" And arrQCDataVal2(0) <> "0" Then
                            ws.Cells("AC60").Value = "Yes"
                        Else
                            ws.Cells("AC60").Value = "N/A"
                        End If

                        Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                        If (arrQCDataVal3(1) = "Pass" Or arrQCDataVal3(1) = "Yes") And arrQCDataVal3(1) <> "" And arrQCDataVal3(1) <> "0" Then
                            ws.Cells("AE61").Value = "Yes"
                        Else
                            ws.Cells("AE61").Value = "N/A"
                        End If
                        If (arrQCDataVal3(0) = "Pass" Or arrQCDataVal3(0) = "Yes") And arrQCDataVal3(0) <> "" And arrQCDataVal3(0) <> "0" Then
                            ws.Cells("AC61").Value = "Yes"
                        Else
                            ws.Cells("AC61").Value = "N/A"
                        End If

                        Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                        If (arrQCDataVal4(1) = "Pass" Or arrQCDataVal4(1) = "Yes") And arrQCDataVal4(1) <> "" And arrQCDataVal4(1) <> "0" Then
                            ws.Cells("AE62").Value = "Yes"
                        Else
                            ws.Cells("AE62").Value = "N/A"
                        End If
                        'If (arrQCDataVal4(0) = "Pass" Or arrQCDataVal4(0) = "Yes") And arrQCDataVal4(0) <> "" And arrQCDataVal4(0) <> "0" Then
                        '    ws.Cells("AC62").Value = arrQCDataVal4(1).ToString
                        '    'Else
                        '    '    ws.Cells("AC62").Value = "N/A"
                        'End If

                        Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                        If (arrQCDataVal5(1) = "Pass" Or arrQCDataVal5(1) = "Yes") And arrQCDataVal5(1) <> "" And arrQCDataVal5(1) <> "0" Then
                            ws.Cells("AE63").Value = "Yes"
                        Else
                            ws.Cells("AE63").Value = "N/A"
                        End If
                        If (arrQCDataVal5(0) = "Pass" Or arrQCDataVal5(0) = "Yes") And arrQCDataVal5(0) <> "" And arrQCDataVal5(0) <> "0" Then
                            ws.Cells("AC63").Value = arrQCDataVal5(0).ToString
                        Else
                            ws.Cells("AC63").Value = "N/A"
                        End If

                        Dim arrQCDataVal6() As String = arrQCData(5).Split(",")
                        If (arrQCDataVal6(1) = "Pass" Or arrQCDataVal6(1) = "Yes") And arrQCDataVal6(1) <> "" And arrQCDataVal6(1) <> "0" Then
                            ws.Cells("AE72").Value = "Yes"
                        Else
                            ws.Cells("AE72").Value = "N/A"
                        End If
                        If (arrQCDataVal6(0) = "Pass" Or arrQCDataVal6(0) = "Yes") And arrQCDataVal6(0) <> "" And arrQCDataVal6(0) <> "0" Then
                            ws.Cells("AC72").Value = "Yes"
                        Else
                            ws.Cells("AC72").Value = "N/A"
                        End If

                        Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                        If (arrQCDataVal7(1) = "Pass" Or arrQCDataVal7(1) = "Yes") And arrQCDataVal7(1) <> "" And arrQCDataVal7(1) <> "0" Then
                            ws.Cells("AE64").Value = "Yes"
                        Else
                            ws.Cells("AE64").Value = "N/A"
                        End If
                        If (arrQCDataVal7(0) = "Pass" Or arrQCDataVal7(0) = "Yes") And arrQCDataVal7(0) <> "" And arrQCDataVal7(0) <> "0" Then
                            ws.Cells("AC64").Value = "Yes"
                        Else
                            ws.Cells("AC64").Value = "N/A"
                        End If

                        Dim arrQCDataVal8() As String = arrQCData(7).Split(",")
                        If (arrQCDataVal8(1) = "Pass" Or arrQCDataVal8(1) = "Yes") And arrQCDataVal8(1) <> "" And arrQCDataVal8(1) <> "0" Then
                            ws.Cells("AE65").Value = "Yes"
                        Else
                            ws.Cells("AE65").Value = "N/A"
                        End If
                        'If (arrQCDataVal8(0) = "Pass" Or arrQCDataVal8(0) = "Yes") And arrQCDataVal8(0) <> "" And arrQCDataVal8(0) <> "0" Then
                        '    ws.Cells("AC65").Value = arrQCDataVal8(0).ToString
                        '    'Else
                        '    '    ws.Cells("AC66").Value = "N/A"
                        'End If

                        Dim arrQCDataVal9() As String = arrQCData(8).Split(",")
                        If (arrQCDataVal9(1) = "Pass" Or arrQCDataVal9(1) = "Yes") And arrQCDataVal9(1) <> "" And arrQCDataVal9(1) <> "0" Then
                            ws.Cells("AE66").Value = "Yes"
                        Else
                            ws.Cells("AE66").Value = "N/A"
                        End If
                        If (arrQCDataVal9(0) = "Pass" Or arrQCDataVal9(0) = "Yes") And arrQCDataVal9(0) <> "" And arrQCDataVal9(0) <> "0" Then
                            ws.Cells("AC66").Value = "Yes"
                        Else
                            ws.Cells("AC66").Value = "N/A"
                        End If

                        Dim arrQCDataVal10() As String = arrQCData(9).Split(",")
                        If (arrQCDataVal10(1) = "Pass" Or arrQCDataVal10(1) = "Yes") And arrQCDataVal10(1) <> "" And arrQCDataVal10(1) <> "0" Then
                            ws.Cells("AE67").Value = "Yes"
                        Else
                            ws.Cells("AE67").Value = "N/A"
                        End If
                        'If (arrQCDataVal10(0) = "Pass" Or arrQCDataVal10(0) = "Yes") And arrQCDataVal10(0) <> "" And arrQCDataVal10(0) <> "0" Then
                        '    ws.Cells("AC67").Value = arrQCDataVal10(0).ToString
                        '    'Else
                        '    '    ws.Cells("AC68").Value = "N/A"
                        'End If

                        Dim arrQCDataVal11() As String = arrQCData(10).Split(",")
                        If (arrQCDataVal11(1) = "Pass" Or arrQCDataVal11(1) = "Yes") And arrQCDataVal11(1) <> "" And arrQCDataVal11(1) <> "0" Then
                            ws.Cells("AE68").Value = "Yes"
                        Else
                            ws.Cells("AE68").Value = "N/A"
                        End If
                        If (arrQCDataVal11(0) = "Pass" Or arrQCDataVal11(0) = "Yes") And arrQCDataVal11(0) <> "" And arrQCDataVal11(0) <> "0" Then
                            ws.Cells("AC68").Value = "Yes"
                        Else
                            ws.Cells("AC68").Value = "N/A"
                        End If

                        Dim arrQCDataVal12() As String = arrQCData(11).Split(",")
                        If (arrQCDataVal12(1) = "Pass" Or arrQCDataVal12(1) = "Yes") And arrQCDataVal12(1) <> "" And arrQCDataVal12(1) <> "0" Then
                            ws.Cells("AE69").Value = "Yes"
                        Else
                            ws.Cells("AE69").Value = "N/A"
                        End If
                        If (arrQCDataVal12(0) = "Pass" Or arrQCDataVal12(0) = "Yes") And arrQCDataVal12(0) <> "" And arrQCDataVal12(0) <> "0" Then
                            ws.Cells("AC69").Value = "Yes"
                        Else
                            ws.Cells("AC69").Value = "N/A"
                        End If

                        Dim arrQCDataVal13() As String = arrQCData(12).Split(",")
                        If (arrQCDataVal13(1) = "Pass" Or arrQCDataVal13(1) = "Yes") And arrQCDataVal13(1) <> "" And arrQCDataVal13(1) <> "0" Then
                            ws.Cells("AE70").Value = "Yes"
                        Else
                            ws.Cells("AE70").Value = "N/A"
                        End If
                        'If (arrQCDataVal13(0) = "Pass" Or arrQCDataVal13(0) = "Yes") And arrQCDataVal13(0) <> "" And arrQCDataVal13(0) <> "0" Then
                        '    ws.Cells("AC70").Value = arrQCDataVal13(0).ToString
                        '    'Else
                        '    '    ws.Cells("AC71").Value = "N/A"
                        'End If

                        Dim arrQCDataVal14() As String = arrQCData(13).Split(",")
                        If (arrQCDataVal14(1) = "Pass" Or arrQCDataVal14(1) = "Yes") And arrQCDataVal14(1) <> "" And arrQCDataVal14(1) <> "0" Then
                            ws.Cells("AE74").Value = "Yes"
                        Else
                            ws.Cells("AE74").Value = "N/A"
                        End If
                        'If (arrQCDataVal14(0) = "Pass" Or arrQCDataVal14(0) = "Yes") And arrQCDataVal14(0) <> "" And arrQCDataVal14(0) <> "0" Then
                        '    ws.Cells("AC74").Value = arrQCDataVal14(0).ToString
                        'Else
                        '    ws.Cells("AC74").Value = "N/A"
                        'End If

                        If arrQCData.Length = 15 Then
                            'Additional Item update for the changes made in the TEReport rev 5/02/2022
                            Dim arrQCDataVal15() As String = arrQCData(14).Split(",")
                            'If arrQCDataVal15(1) = "Yes" Then
                            '    ws.Cells("AE73").Value = arrQCDataVal15(1)
                            '    ws.Cells("O74").Value = arrQCDataVal15(0)
                            'ElseIf arrQCDataVal15(1) = "No" Then
                            '    ws.Cells("AE73").Value = arrQCDataVal15(1)
                            '    ws.Cells("O74").Value = "No"
                            'Else
                            '    ws.Cells("AE73").Value = arrQCDataVal15(1)
                            '    ws.Cells("O74").Value = "NA"
                            'End If
                            If (arrQCDataVal15(1) = "Yes" Or arrQCDataVal15(1) = "Pass") And arrQCDataVal15(1) <> "" And arrQCDataVal15(1) <> "0" Then
                                ws.Cells("AE73").Value = "Yes"
                                ws.Cells("O74").Value = arrQCDataVal15(0)
                            Else
                                ws.Cells("AE73").Value = "N/A"
                                ws.Cells("O74").Value = ""
                            End If
                        Else
                            ws.Cells("AE73").Value = "N/A"
                            ws.Cells("O74").Value = ""
                        End If


                    Else

                        '''''''''Is this occurred in ALL DUT or channel during low 
                        Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                        'If (arrQCDataVal1(0) = "Pass" Or arrQCDataVal1(0) = "Yes") And arrQCDataVal1(0) <> "" And arrQCDataVal1(0) <> "0" Then
                        '    ws.Cells("AC59").Value = arrQCDataVal1(0).ToString
                        'End If

                        If (arrQCDataVal1(1) = "Pass" Or arrQCDataVal1(1) = "Yes") And arrQCDataVal1(1) <> "" And arrQCDataVal1(1) <> "0" Then
                            ws.Cells("AE59").Value = "Yes"
                        Else
                            ws.Cells("AE59").Value = "N/A"
                        End If


                        ''''''''''Confirm device name, lot slip vs. OIS?	
                        Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                        If (arrQCDataVal2(0) = "Pass" Or arrQCDataVal2(0) = "Yes") And arrQCDataVal2(0) <> "" And arrQCDataVal2(0) <> "0" Then
                            ws.Cells("AC60").Value = "Yes"
                        Else
                            ws.Cells("AC60").Value = "N/A"
                        End If
                        If (arrQCDataVal2(1) = "Pass" Or arrQCDataVal2(1) = "Yes") And arrQCDataVal2(1) <> "" And arrQCDataVal2(1) <> "0" Then
                            ws.Cells("AE60").Value = "Yes"
                        Else
                            ws.Cells("AE60").Value = "N/A"
                        End If


                        '''''''''''Confirm program name load vs. OIS? 
                        Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                        If (arrQCDataVal3(0) = "Pass" Or arrQCDataVal3(0) = "Yes") And arrQCDataVal3(0) <> "" And arrQCDataVal3(0) <> "0" Then
                            ws.Cells("AC61").Value = "Yes"
                        Else
                            ws.Cells("AC61").Value = "N/A"
                        End If
                        If (arrQCDataVal3(1) = "Pass" Or arrQCDataVal3(1) = "Yes") And arrQCDataVal3(1) <> "" And arrQCDataVal3(1) <> "0" Then
                            ws.Cells("AE61").Value = "Yes"
                        Else
                            ws.Cells("AE61").Value = "N/A"
                        End If


                        ''''''''''''A-Disk Used? / System Version Check 
                        Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                        'If (arrQCDataVal4(0) = "Pass" Or arrQCDataVal4(0) = "Yes") And arrQCDataVal4(0) <> "" And arrQCDataVal4(0) <> "0" Then
                        '    ws.Cells("AC62").Value = arrQCDataVal4(1).ToString
                        'End If
                        If (arrQCDataVal4(1) = "Pass" Or arrQCDataVal4(1) = "Yes") And arrQCDataVal4(1) <> "" And arrQCDataVal4(1) <> "0" Then
                            ws.Cells("AE62").Value = "Yes"
                        Else
                            ws.Cells("AE62").Value = "N/A"
                        End If

                        ''''''''''''''Need to conduct repeat accuracy check in 
                        Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                        If (arrQCDataVal5(0) = "Pass" Or arrQCDataVal5(0) = "Yes") And arrQCDataVal5(0) <> "" And arrQCDataVal5(0) <> "0" Then
                            ws.Cells("AC63").Value = arrQCDataVal5(0).ToString
                        Else
                            ws.Cells("AC63").Value = "N/A"
                        End If
                        If (arrQCDataVal5(1) = "Pass" Or arrQCDataVal5(1) = "Yes") And arrQCDataVal5(1) <> "" And arrQCDataVal5(1) <> "0" Then
                            ws.Cells("AE63").Value = "Yes"
                        Else
                            ws.Cells("AE63").Value = "N/A"
                        End If

                        ''''''''''''''''''''Lot Monitoring (Bunrui/ mix check) 10 pcs. Min
                        Dim arrQCDataVal6() As String = arrQCData(5).Split(",")
                        If (arrQCDataVal6(0) = "Pass" Or arrQCDataVal6(0) = "Yes") And arrQCDataVal6(0) <> "" And arrQCDataVal6(0) <> "0" Then
                            ws.Cells("AC72").Value = "Yes"
                        Else
                            ws.Cells("AC72").Value = "N/A"
                        End If
                        If (arrQCDataVal6(1) = "Pass" Or arrQCDataVal6(1) = "Yes") And arrQCDataVal6(1) <> "" And arrQCDataVal6(1) <> "0" Then
                            ws.Cells("AE72").Value = "Yes"
                        Else
                            ws.Cells("AE72").Value = "N/A"
                        End If

                        '''''''''''''''''''External Accessories Connected/Power    On 
                        Dim arrQCDataVal7() As String = arrQCData(6).Split(",")
                        If (arrQCDataVal7(0) = "Pass" Or arrQCDataVal7(0) = "Yes") And arrQCDataVal7(0) <> "" And arrQCDataVal7(0) <> "0" Then
                            ws.Cells("AC64").Value = "Yes"
                        Else
                            ws.Cells("AC64").Value = "N/A"
                        End If
                        If (arrQCDataVal7(1) = "Pass" Or arrQCDataVal7(1) = "Yes") And arrQCDataVal7(1) <> "" And arrQCDataVal7(1) <> "0" Then
                            ws.Cells("AE64").Value = "Yes"
                        Else
                            ws.Cells("AE64").Value = "N/A"
                        End If

                        ''''''''''''''''''Last test no.check ( Test no. 
                        Dim arrQCDataVal8() As String = arrQCData(8).Split(",")
                        If (arrQCDataVal8(1) = "Pass" Or arrQCDataVal8(1) = "Yes") And arrQCDataVal8(1) <> "" And arrQCDataVal8(1) <> "0" Then
                            ws.Cells("AE65").Value = "Yes"
                        Else
                            ws.Cells("AE65").Value = "N/A"
                        End If


                        '''''''''''''''''TELEKO check with evidence(m/c print-out or picture).
                        Dim arrQCDataVal9() As String = arrQCData(9).Split(",")
                        If (arrQCDataVal9(0) = "Pass" Or arrQCDataVal9(0) = "Yes") And arrQCDataVal9(0) <> "" And arrQCDataVal9(0) <> "0" Then
                            ws.Cells("AC66").Value = "Yes"
                        Else
                            ws.Cells("AC66").Value = "N/A"
                        End If
                        If (arrQCDataVal9(1) = "Pass" Or arrQCDataVal9(1) = "Yes") And arrQCDataVal9(1) <> "" And arrQCDataVal9(1) <> "0" Then
                            ws.Cells("AE66").Value = "Yes"
                        Else
                            ws.Cells("AE66").Value = "N/A"
                        End If

                        '''''''''''''''''''''Tester Boards History Up-dated? (if boards was changed)
                        Dim arrQCDataVal10() As String = arrQCData(10).Split(",")
                        If (arrQCDataVal10(1) = "Pass" Or arrQCDataVal10(1) = "Yes") And arrQCDataVal10(1) <> "" And arrQCDataVal10(1) <> "0" Then
                            ws.Cells("AE67").Value = "Yes"
                        Else
                            ws.Cells("AE67").Value = "N/A"
                        End If


                        '''''''''''''Andon to PD GL Conduct affected lots retrieval?
                        Dim arrQCDataVal11() As String = arrQCData(11).Split(",")
                        If (arrQCDataVal11(0) = "Pass" Or arrQCDataVal11(0) = "Yes") And arrQCDataVal11(0) <> "" And arrQCDataVal11(0) <> "0" Then
                            ws.Cells("AC68").Value = "Yes"
                        Else
                            ws.Cells("AC68").Value = "N/A"
                        End If
                        If (arrQCDataVal11(1) = "Pass" Or arrQCDataVal11(1) = "Yes") And arrQCDataVal11(1) <> "" And arrQCDataVal11(1) <> "0" Then
                            ws.Cells("AE68").Value = "Yes"
                        Else
                            ws.Cells("AE68").Value = "N/A"
                        End If


                        ''''''''''''5’S Check (Tester drawer, cover and screw are all complete and properly returned?)
                        Dim arrQCDataVal12() As String = arrQCData(12).Split(",")
                        If (arrQCDataVal12(0) = "Pass" Or arrQCDataVal12(0) = "Yes") And arrQCDataVal12(0) <> "" And arrQCDataVal12(0) <> "0" Then
                            ws.Cells("AC69").Value = "Yes"
                        Else
                            ws.Cells("AC69").Value = "N/A"
                        End If
                        If (arrQCDataVal12(1) = "Pass" Or arrQCDataVal12(1) = "Yes") And arrQCDataVal12(1) <> "" And arrQCDataVal12(1) <> "0" Then
                            ws.Cells("AE69").Value = "Yes"
                        Else
                            ws.Cells("AE69").Value = "N/A"
                        End If


                        '''''''''''''''Tester Network Connection?  (is it properly connect?)
                        Dim arrQCDataVal13() As String = arrQCData(13).Split(",")
                        If (arrQCDataVal13(1) = "Pass" Or arrQCDataVal13(1) = "Yes") And arrQCDataVal13(1) <> "" And arrQCDataVal13(1) <> "0" Then
                            ws.Cells("AE70").Value = "Yes"
                        Else
                            ws.Cells("AE70").Value = "N/A"
                        End If


                        '''''''''''''''If yes, What is the tester Serial Number (
                        Dim arrQCDataVal14() As String = arrQCData(15).Split(",")

                        If (arrQCDataVal14(1) = "Pass" Or arrQCDataVal14(1) = "Yes") And arrQCDataVal14(1) <> "" And arrQCDataVal14(1) <> "0" Then
                            ws.Cells("AE73").Value = "Yes"
                            ws.Cells("O74").Value = arrQCDataVal14(0).ToString
                        Else
                            ws.Cells("AE73").Value = "N/A"
                            ws.Cells("O74").Value = ""
                        End If

                    End If

                    ws.Cells("K72").Value = DR("DropICCheckAfterWork").ToString
                    ws.Cells("W72").Value = DR("DropICCheckBy").ToString
                End If

                ws.Cells("N60").Value = DR("LotSlipvsOIS").ToString
                ws.Cells("N61").Value = DR("LoadOIS").ToString
                ws.Cells("Y61").Value = DR("LoadTestFlow").ToString
                ws.Cells("O62").Value = DR("FTADisk").ToString
                If ((tbxExternalAccessories_B.Text.Contains("N/A")) Or (tbxExternalAccessories_B.Text = "")) And (tbxExternalAccessories.Text <> "") Then
                    ws.Cells("V64").Value = ""
                    ' ws.Pictures.Add(Server.MapPath("~/images/A.png"), "Z64", 12, 13.5, LengthUnit.Pixel)
                    ws.Cells("V64").Value = DR("ExternalAccessories").ToString
                Else
                    ws.Cells("Z64").Value = ""
                    'ws.Pictures.Add(Server.MapPath("~/images/B.png"), "AA64", 12, 13.5, LengthUnit.Pixel)
                    ws.Cells("Z64").Value = DR("ExternalAccessories_B").ToString
                End If

                ws.Cells("L65").Value = DR("LastTestNoCheck").ToString
                ws.Cells("K71").Value = DR("DropICCheckAfterWork").ToString
                ws.Cells("W71").Value = DR("DropICCheckBy").ToString

                ws.Cells("K77").Value = DR("BoxChangedfrom").ToString
                ws.Cells("S77").Value = DR("BoxChangedTo").ToString

                ws.Cells("L78").Value = DR("TesterChangeFrom").ToString
                ws.Cells("U78").Value = DR("TesterChangeTo").ToString

                ws.Cells("P83").Value = DR("QItemsNoIC").ToString

                If DR("QItemsYN1").ToString = "Yes" Then
                    ws.Cells("V80").Value = DR("QItemsYN1").ToString
                Else
                    ws.Cells("V80").Value = "N/A"
                End If

                If DR("QItemsYN2").ToString = "Yes" Then
                    ws.Cells("V81").Value = DR("QItemsYN2").ToString
                Else
                    ws.Cells("V81").Value = "N/A"
                End If

                If DR("QItemsYN3").ToString = "Yes" Then
                    ws.Cells("V82").Value = DR("QItemsYN3").ToString
                Else
                    ws.Cells("V82").Value = "N/A"
                End If

                If DR("QItemsYN4").ToString = "Yes" Then
                    ws.Cells("V83").Value = DR("QItemsYN4").ToString
                Else
                    ws.Cells("V83").Value = "N/A"
                End If

                If DR("QItemsYN5").ToString = "Yes" Then
                    ws.Cells("V84").Value = DR("QItemsYN5").ToString
                Else
                    ws.Cells("V84").Value = "N/A"
                End If

                'If getProbe() = "" Or getProbe() = DBNull.Value.ToString Then
                '    ws.Cells("V85").Value = "N/A"
                'Else
                '    ws.Cells("V85").Value = getProbe()
                'End If

                'If getProbeAccountNumber() = "" Or getProbeAccountNumber() = DBNull.Value.ToString() Then
                '    ws.Cells("P85").Value = ""
                'Else
                '    ws.Cells("P85").Value = getProbeAccountNumber()
                'End If

                ws.Cells("H60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("H61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("H62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("K60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("K61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("K62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("N60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("N61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("N62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("Q60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Q61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Q62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("T60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("T61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("T62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("W60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("W61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("W62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("Y60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Y61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("Y62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center

                ws.Cells("AB60").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("AB61").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center
                ws.Cells("AB62").Style.HorizontalAlignment = HorizontalAlignmentStyle.Center


                Dim _CPData As String = DR("CPData").ToString
                If _CPData <> "" Then
                    Dim arrCPData() As String = _CPData.Split("|")
                    If arrCPData.Length = 3 Then
                        Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                        Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                        Dim arrCPDataVal3() As String = arrCPData(2).Split(",")

                        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal1(0))), "AQ54", 72, 24, LengthUnit.Pixel)
                        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal1(1))), "AV54", 72, 24, LengthUnit.Pixel)

                        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal2(0))), "AQ55", 72, 24, LengthUnit.Pixel)
                        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal2(1))), "AV55", 72, 24, LengthUnit.Pixel)

                        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal3(0))), "AQ56", 72, 24, LengthUnit.Pixel)
                        ws.Pictures.Add(Server.MapPath(Me.RetABCImg(arrCPDataVal3(1))), "AV56", 72, 24, LengthUnit.Pixel)

                    End If
                End If


                If DR("BMStatusID") = "14" Then
                    If DR("AcredPMCategoryID").ToString <> DR("PMCategoryID").ToString Then
                        ws.Cells(72, 4).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                        ws.Cells("F91").Value = ddlAcceditorBMCategory.SelectedItem.Text 'Me.getProcCodes(DR("AcredPMCategoryID").ToString, "PMCategory", "PMCategoryID", "PMCategory")
                    End If

                    'Removed: 02-07-2023
                    'If DR("AcredBMContentID").ToString <> DR("BMContentID").ToString Then
                    '    ws.Cells(72, 7).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    '    ws.Cells("K91").Value = ddlAccBMContentID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMContentID").ToString, "BMContent", "BMContentID", "BMContent")
                    'End If

                    If DR("AcredBMCaseID").ToString <> DR("BMCaseID").ToString Then
                        ws.Cells(72, 10).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                        ws.Cells("K91").Value = ddlAccRequestItem.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMCaseID").ToString, "BMCase", "BMCaseID", "BMCase")
                    End If

                    If DR("AcredBMMCUnitID").ToString <> DR("BMUnitID").ToString Then
                        ws.Cells(72, 13).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                        ws.Cells("P91").Value = ddlACCBMUnitID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMMCUnitID").ToString, "BMMCUnit", "BMMCUnitID", "BMMCUnit")
                    End If

                    'If DR("AcredBMPointID").ToString <> DR("BMPointID").ToString Then
                    '    ws.Cells(72, 16).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    '    ws.Cells("AE69").Value = Me.getProcCodes(DR("AcredBMPointID").ToString, "BMPoint", "BMPointID", "BMPoint")
                    'End If

                    If DR("AcredBMWorkContentID").ToString <> DR("BMWorkContentID").ToString Then
                        ws.Cells(72, 19).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                        ws.Cells("Z91").Value = ddlBMACCWorkContentID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMWorkContentID").ToString, "BMWorkContent", "BMWorkContentID", "BMWorkContent")
                    End If

                    If DR("Why4").ToString <> DR("AcredBMCauseID").ToString Then
                        ws.Cells(72, 22).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                        ws.Cells("AE91").Value = ddlBMACCCauseID.SelectedItem.Text 'Me.getProcCodes(DR("AcredBMCauseID").ToString, "BMWhy", "BMWhyID", "BMWhy")
                    End If

                    'If DR("AcredPREVMeasureID").ToString <> DR("PrevMeasureID").ToString Then
                    '    ws.Cells(72, 25).Style.Font.Color = SpreadsheetColor.FromName(ColorName.Red)
                    '    ws.Cells("Y74").Value = Me.getProcCodes(DR("AcredPREVMeasureID").ToString, "PREVMeasure", "PREVMeasureID", "PREVMeasure")
                    'End If
                End If


                ApplyBMChecklistLayout(wb, Me.txtReqProc.Text, bmID)
                ws = wb.Worksheets(1)
                Try


                    ws.Cells("B2").Value = tbxWD1.Text
                    ws.Cells("Q3").Value = tbxWDate1.Text & " " & tbxTime1.Text 'P3 & P7
                    ws.Cells("Q7").Value = tbxDate1End.Text & " " & tbxTime1End.Text
                    ws.Cells("P2").Value = tbxWAcc1.Text

                    ws.Cells("B11").Value = tbxWD2.Text
                    ws.Cells("Q12").Value = tbxWDate2.Text & " " & tbxTime2.Text 'P12 & P16
                    ws.Cells("Q16").Value = tbxDate2End.Text & " " & tbxTime2End.Text
                    ws.Cells("P11").Value = tbxWAcc2.Text

                    ws.Cells("B20").Value = tbxWD3.Text
                    ws.Cells("Q21").Value = tbxWDate3.Text & " " & tbxTime3.Text 'P21 & P25
                    ws.Cells("Q25").Value = tbxDate3End.Text & " " & tbxTime3End.Text
                    ws.Cells("P20").Value = tbxWAcc3.Text

                    ws.Cells("B29").Value = tbxWD4.Text
                    ws.Cells("Q30").Value = tbxWDate4.Text & " " & tbxTime4.Text 'P30 & P34
                    ws.Cells("Q34").Value = tbxDate4End.Text & " " & tbxTime4End.Text
                    ws.Cells("P29").Value = tbxWAcc4.Text

                    ws.Cells("B38").Value = tbxWD5.Text
                    ws.Cells("Q39").Value = tbxWDate5.Text & " " & tbxTime5.Text 'P39 & P43
                    ws.Cells("Q43").Value = tbxDate5End.Text & " " & tbxTime5End.Text
                    ws.Cells("P38").Value = tbxWAcc5.Text

                    ws.Cells("B47").Value = tbxWD6.Text
                    ws.Cells("Q48").Value = tbxWDate6.Text & " " & tbxTime6.Text 'P48 & P52
                    ws.Cells("Q52").Value = tbxDate6End.Text & " " & tbxTime6End.Text
                    ws.Cells("P47").Value = tbxWAcc6.Text

                    ws.Cells("B56").Value = tbxWD7.Text
                    ws.Cells("Q57").Value = tbxWDate7.Text & " " & tbxTime7.Text 'P57 & P61
                    ws.Cells("Q61").Value = tbxDate7End.Text & " " & tbxTime7End.Text
                    ws.Cells("P56").Value = tbxWAcc7.Text

                    ws.Cells("B65").Value = tbxWD8.Text
                    ws.Cells("Q66").Value = tbxWDate8.Text & " " & tbxTime8.Text 'P66 & P70
                    ws.Cells("Q70").Value = tbxDate8End.Text & " " & tbxTime8End.Text
                    ws.Cells("P65").Value = tbxWAcc8.Text

                    ws.Cells("B74").Value = tbxWD9.Text
                    ws.Cells("Q75").Value = tbxWDate9.Text & " " & tbxTime9.Text 'P75 & P79
                    ws.Cells("Q79").Value = tbxDate9End.Text & " " & tbxTime9End.Text
                    ws.Cells("P74").Value = tbxWAcc9.Text

                    ws.Cells("B83").Value = tbxWD10.Text
                    ws.Cells("Q84").Value = tbxWDate10.Text & " " & tbxTime10.Text 'P84 & P88
                    ws.Cells("Q88").Value = tbxDate10End.Text & " " & tbxTime10End.Text
                    ws.Cells("P83").Value = tbxWAcc10.Text
                Catch ex As Exception

                End Try

                ws = wb.Worksheets(3)


                Try


                    ws.Cells("A2").Value = DR("ExternalAccessories").ToString
                    ws.Cells("B2").Value = DR("ExternalAccessories_B").ToString



                    Dim arrCPData1() As String = DR("ExternalAccessoriesData").ToString.Split("|")
                    If arrCPData1.Length <> 0 Then


                        Dim arrCPDataVal2() As String = arrCPData1(0).Split(",")
                        If arrCPDataVal2.Length <> 0 Then
                            ws.Cells("A3").Value = arrCPDataVal2(0)
                            ws.Cells("B3").Value = arrCPDataVal2(1)
                        End If

                        Dim arrCPDataVal3() As String = arrCPData1(1).Split(",")
                        If arrCPDataVal3.Length <> 0 Then
                            ws.Cells("A4").Value = arrCPDataVal3(0)
                            ws.Cells("B4").Value = arrCPDataVal3(1)
                        End If


                        Dim arrCPDataVal4() As String = arrCPData1(2).Split(",")
                        If arrCPDataVal4.Length <> 0 Then
                            ws.Cells("A5").Value = arrCPDataVal4(0)
                            ws.Cells("B5").Value = arrCPDataVal4(1)
                        End If

                        Dim arrCPDataVa5() As String = arrCPData1(3).Split(",")
                        If arrCPDataVal4.Length <> 0 Then
                            ws.Cells("A6").Value = arrCPDataVa5(0)
                            ws.Cells("B6").Value = arrCPDataVa5(1)
                        End If
                    End If



                    Dim arr() As String = DR("QualityCheckData").ToString.Split("|")
                    If arr.Length <> 0 Then
                        Dim arrCPDataVal7() As String = arr(6).Split(",")
                        ws.Cells("C2").Value = arrCPDataVal7(0)
                        ws.Cells("D2").Value = arrCPDataVal7(1)
                    End If
                Catch ex As Exception

                End Try



                'ws.Cells("AT91").Value = tbxAccreditorRemarks.Text
                'Adjusted: 02-07-2023
                'ws.Cells("AO91").Value = tbxAccreditorRemarks.Text

                'Total Waiting Time/Stop Time
                'ws.Cells("AS30").Value = DR("TotalStopTime").ToString

                'ws.Cells("H69").Style.ShrinkToFit = True 'PM Category
                'ws.Cells("N69").Style.ShrinkToFit = True 'BM Content
                'ws.Cells("T69").Style.ShrinkToFit = True 'Case
                'ws.Cells("Z69").Style.ShrinkToFit = True 'Machine Unit
                'ws.Cells("AE69").Style.ShrinkToFit = True 'Position
                'ws.Cells("AJ69").Style.ShrinkToFit = True 'Work Content
                'ws.Cells("AO69").Style.ShrinkToFit = True 'BM Cause
                'ws.Cells("Y72").Style.ShrinkToFit = True 'Preventive Measure


                ws.PrintOptions.BottomMargin = (0)
                ws.PrintOptions.LeftMargin = (0)
                ws.PrintOptions.TopMargin = (0)
                ws.PrintOptions.RightMargin = (0)
                ws.PrintOptions.FitToPage = False
                ws.PrintOptions.PaperType = PaperType.A4
                ws.PrintOptions.HorizontalCentered = True
                ws.PrintOptions.VerticalCentered = True
                ws.PrintOptions.Portrait = True



                Dim response As HttpResponse = Me.Response
                If isPdf = True Then
                    wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".pdf", New GemBox.Spreadsheet.PdfSaveOptions() With {.SelectionType = SelectionType.EntireFile})
                Else
                    wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".xlsx")
                End If

            Loop

        End If
        'nath 2022

        oConn.Close()


    End Sub
    Private Function getProcCodes(procCodeID As String, tableName As String, procCodeIDCrit As String, retValue As String) As String
        Dim oConn As New SqlConnection
        Dim pCodes As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT " & retValue & " FROM " & tableName & " Where " & procCodeIDCrit & "=" & procCodeID & ""
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            pCodes = DR(retValue).ToString
        Loop
        oConn.Close()

        Return pCodes

    End Function

    Private Function RetPFImg(valPF As String) As String
        Select Case valPF.Trim
            Case "Passed"
                Return "~/images/PBox2.png"
            Case "Failed"
                Return "~/images/FBox2.png"
            Case Else
                Return "~/images/PFNBox2.png"
        End Select
    End Function

    Private Function RetABCImg(valABC As String) As String
        Select Case valABC.Trim
            Case "A"
                Return "~/images/ABox.png"
            Case "B"
                Return "~/images/BBox.png"
            Case "C"
                Return "~/images/CBox.png"
            Case Else
                Return "~/images/NBox.png"
        End Select
    End Function

    Private Function RetABCImg2(valABC As String) As String
        Select Case valABC.Trim
            Case "A"
                Return "~/images/ABox2_.png"
            Case "C"
                Return "~/images/CBox2_.png"
            Case Else
                Return "~/images/AC2_.png"
        End Select
    End Function

    Private Function RetABCVal(valABC As String, origABC As String, wsCells As String) As String
        Select Case origABC.Trim
            Case "A"
                If valABC = origABC Then
                    Return "Ⓐ"
                Else
                    Return origABC
                End If
            Case "B"
                If valABC = origABC Then
                    Return "Ⓑ"
                Else
                    Return origABC
                End If
            Case "C"
                If valABC = origABC Then
                    Return "Ⓒ"
                Else
                    Return origABC
                End If
            Case Else
                Return origABC
        End Select
    End Function

    Protected Sub btnPrintPDF_Click(sender As Object, e As EventArgs) Handles btnPrintPDF.Click
        BMPrint(Me.lblbmID.Text, True)
    End Sub

    Private Function isOCAPExist(BMCaseID As String)
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT COUNT(*) As rCount FROM gridBMOCAP WHERE BMCaseID='" & BMCaseID & "' AND Process = 'TE'", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        If myReader("rCount").ToString() = "0" Then
                            Return False
                        Else
                            Return True
                        End If
                    End If
                End While

                Return False

                oConn.Close()
            End Using
        End Using

    End Function

    Private Function isTSCExist(BMCaseID As String)
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("Select COUNT(*) As rCount FROM gridTSC WHERE BMCaseID='" & BMCaseID & "' AND Process = 'TE'", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        If myReader("rCount").ToString() = "0" Then
                            Return False
                        Else
                            Return True
                        End If
                    End If
                End While

                Return False

                oConn.Close()
            End Using
        End Using

    End Function

    Private Function GetOCAPData() As String
        Dim txtValue As String = ""
        Dim ddlValue As String = ""
        Dim ocapData As String = ""

        For Each gvr As GridViewRow In GridView4.Rows

            If (Me.inProc = "EDS" Or Me.inProc = "MEMS" Or Me.inProc = "FL" Or Me.inProc = "FT") Then
                txtValue += CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).SelectedValue & ","
            Else
                txtValue += CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Text & ","
            End If
            ddlValue += CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue & ","


        Next

        ocapData = txtValue & "|" & ddlValue

        Return ocapData
    End Function

    Private Function GetOCAPDATAAbnormal() As String
        Dim txtValue As String = ""
        Dim ddlValue As String = ""
        Dim ocapDataAB As String = ""
        Dim ictr As Integer

        For Each gvr As GridViewRow In GridView4.Rows
            ictr = gvr.RowIndex
            'nath 2022
            If (Me.inProc = "EDS" Or Me.inProc = "MEMS" Or Me.inProc = "FL" Or Me.inProc = "FT") Then
                txtValue = CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).SelectedValue
            Else
                txtValue = CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Text
            End If
            If CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue = "ABNORMAL" Then
                ocapDataAB += GridView4.Rows(ictr).Cells(0).Text & " - ABNORMAL (" & txtValue & ") , "
            End If

        Next

        Return ocapDataAB
    End Function

    Private Sub SetOCAPData(_OCAPData As String, _BMStatID As String)
        Dim arrOCAPData() As String = _OCAPData.ToString().Split("|")

        If arrOCAPData.Length = 2 Then
            Dim arrRemarks() As String = arrOCAPData(0).Split(",")
            Dim arrResult() As String = arrOCAPData(1).Split(",")

            Dim i = 0
            For Each gvr As GridViewRow In GridView4.Rows
                If i < arrResult.Length Then
                    'CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Text = arrRemarks(i)
                    'CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue = arrResult(i)

                    ''Had to enabled OCAP judgement when in GL Level so that they have rights to change the declared data by the OP. 01/20/2021
                    'If _BMStatID = "1" And Me.inRole = "GL" Then
                    '    CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = True
                    'Else
                    '    CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = False
                    'End If
                    CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).SelectedValue = arrRemarks(i)
                    CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Text = arrRemarks(i)
                    CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue = arrResult(i)

                End If
                i += 1
            Next
        End If
    End Sub
    Private Sub SetItemTotalQTYData(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 2 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxCheckedBy1.Text = arrCPDataVal1(0)
                Me.tbxPass1.Text = arrCPDataVal1(1)
                Me.tbxFail1.Text = arrCPDataVal1(2)
                Me.tbxTTL1.Text = arrCPDataVal1(3)
                Me.tbxVisual1.Text = arrCPDataVal1(4)

                'Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                'Me.tbxCheckedBy2.Text = arrCPDataVal2(0)
                'Me.tbxPass2.Text = arrCPDataVal2(1)
                'Me.tbxFail2.Text = arrCPDataVal2(2)
                'Me.tbxTTL2.Text = arrCPDataVal2(3)
                'Me.tbxVisual2.Text = arrCPDataVal2(4)

            End If
        End If
    End Sub '

    Private Sub SetExternalAccessoriesData(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 4 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxExternalAccessories0.Text = arrCPDataVal1(0)
                Me.tbxExternalAccessories_B0.Text = arrCPDataVal1(1)

                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                Me.tbxExternalAccessories1.Text = arrCPDataVal2(0)
                Me.tbxExternalAccessories_B1.Text = arrCPDataVal2(1)

                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                Me.tbxExternalAccessories2.Text = arrCPDataVal3(0)
                Me.tbxExternalAccessories_B2.Text = arrCPDataVal3(1)

                Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                Me.tbxExternalAccessories3.Text = arrCPDataVal4(0)
                Me.tbxExternalAccessories_B3.Text = arrCPDataVal4(1)
            End If
        End If
    End Sub '

    Private Sub SetAdjustedRecordData(_CPData As String)
        Try
            oConn = New SqlConnection(Me.connStr)
            oConn.Open()

            oCmd = New SqlCommand("SELECT VRNumber1, VRNumber2, VRNumber3 FROM [eMaintenanceSystemDB].[dbo].[VRNumber] WHERE bmID='" & lblbmID.Text & "'", oConn)
            Dim reader = oCmd.ExecuteReader()

            Do While reader.Read
                VR_Number1.Text = reader("VRNumber1").ToString
                VR_Number2.Text = reader("VRNumber2").ToString
                VR_Number3.Text = reader("VRNumber3").ToString
            Loop

            oConn.Close()
        Catch ex As Exception
            VR_Number1.Text = "1"
            VR_Number2.Text = "2"
            VR_Number3.Text = "3"
        End Try


        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 3 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxSpecs1.Text = arrCPDataVal1(0)
                Me.tbxARBefore1.Text = arrCPDataVal1(1)
                Me.tbxARAfter1.Text = arrCPDataVal1(2)

                If tbxSpecs1.Text <> "" And tbxARBefore1.Text <> "" And tbxARAfter1.Text <> "" Then
                    txtCT9.Text = "1"
                Else
                    txtCT9.Text = "2"
                End If


                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                Me.tbxSpecs2.Text = arrCPDataVal2(0)
                Me.tbxARBefore2.Text = arrCPDataVal2(1)
                Me.tbxARAfter2.Text = arrCPDataVal2(2)

                If tbxSpecs2.Text <> "" And tbxARBefore2.Text <> "" And tbxARAfter2.Text <> "" Then
                    txtCT10.Text = "1"
                Else
                    txtCT10.Text = "2"
                End If

                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                Me.tbxSpecs3.Text = arrCPDataVal3(0)
                Me.tbxARBefore3.Text = arrCPDataVal3(1)
                Me.tbxARAfter3.Text = arrCPDataVal3(2)

                If tbxSpecs3.Text <> "" And tbxARBefore3.Text <> "" And tbxARAfter3.Text <> "" Then
                    txtCT11.Text = "1"
                Else
                    txtCT11.Text = "2"
                End If

            End If
        End If
    End Sub '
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
                'Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                'Me.tbxQProd1.SelectedValue = arrCPDataVal1(0)
                'Me.ddlQJudgement1.SelectedValue = arrCPDataVal1(1)

                'Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                'Me.tbxQProd2.SelectedValue = arrCPDataVal2(0)
                'Me.ddlQJudgement2.SelectedValue = arrCPDataVal2(1)

                'Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                'Me.tbxQProd3.SelectedValue = arrCPDataVal3(0)
                'Me.ddlQJudgement3.SelectedValue = arrCPDataVal3(1)

                'Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                'Me.tbxQProd4.SelectedValue = arrCPDataVal4(0)
                'Me.ddlQJudgement4.SelectedValue = arrCPDataVal4(1)

                'Dim arrCPDataVal5() As String = arrCPData(4).Split(",")
                'Me.tbxQProd5.SelectedValue = arrCPDataVal5(0)
                'Me.ddlQJudgement5.SelectedValue = arrCPDataVal5(1)

                'Dim arrCPDataVal6() As String = arrCPData(5).Split(",")
                'Me.tbxQProd6.SelectedValue = arrCPDataVal6(0)
                'Me.ddlQJudgement6.SelectedValue = arrCPDataVal6(1)

                'Dim arrCPDataVal7() As String = arrCPData(6).Split(",")
                'Me.tbxQProd7.SelectedValue = arrCPDataVal7(0)
                'Me.ddlQJudgement7.SelectedValue = arrCPDataVal7(1)

                'Dim arrCPDataVal8() As String = arrCPData(7).Split(",")
                'Me.tbxQProd8.SelectedValue = arrCPDataVal8(0)
                'Me.ddlQJudgement8.SelectedValue = arrCPDataVal8(1)

                'Dim arrCPDataVal9() As String = arrCPData(8).Split(",")
                'Me.tbxQProd9.SelectedValue = arrCPDataVal9(0)
                'Me.ddlQJudgement9.SelectedValue = arrCPDataVal9(1)

                'Dim arrCPDataVal10() As String = arrCPData(9).Split(",")
                'Me.tbxQProd10.SelectedValue = arrCPDataVal10(0)
                'Me.ddlQJudgement10.SelectedValue = arrCPDataVal10(1)

                'Dim arrCPDataVal11() As String = arrCPData(10).Split(",")
                'Me.tbxQProd11.SelectedValue = arrCPDataVal11(0)
                'Me.ddlQJudgement11.SelectedValue = arrCPDataVal11(1)

                'Dim arrCPDataVal12() As String = arrCPData(11).Split(",")
                'Me.tbxQProd12.SelectedValue = arrCPDataVal12(0)
                'Me.ddlQJudgement12.SelectedValue = arrCPDataVal12(1)

                'Dim arrCPDataVal13() As String = arrCPData(12).Split(",")
                'Me.tbxQProd13.SelectedValue = arrCPDataVal13(0)
                'Me.ddlQJudgement13.SelectedValue = arrCPDataVal13(1)

                'Dim arrCPDataVal14() As String = arrCPData(13).Split(",")
                'Me.tbxQProd14.Text = arrCPDataVal14(0)
                'Me.ddlQJudgement14.SelectedValue = arrCPDataVal14(1)


                'Me.ddlCPUtest.SelectedValue = "N/A"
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

    Private Sub Set4MData(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 1 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbx4MCause1.Text = arrCPDataVal1(0)
                Me.tbx4MPrev1.Text = arrCPDataVal1(1)

            End If
        End If
    End Sub

    Private Sub SetCheckItemData(_CPData As String)
        If _CPData <> "" Then
            Dim arrCPData() As String = _CPData.Split("|")
            If arrCPData.Length = 8 Then
                Dim arrCPDataVal1() As String = arrCPData(0).Split(",")
                Me.tbxCI_B1.Text = arrCPDataVal1(1)
                Me.tbxCI_C1.Text = arrCPDataVal1(2)
                Me.tbxCI_D1.Text = arrCPDataVal1(3)

                If tbxCI_B1.Text <> "" And tbxCI_C1.Text <> "" Then
                    txtCT1.Text = "1"
                Else
                    txtCT1.Text = ""
                End If

                Dim arrCPDataVal2() As String = arrCPData(1).Split(",")
                Me.tbxCI_B2.Text = arrCPDataVal2(1)
                Me.tbxCI_C2.Text = arrCPDataVal2(2)
                Me.tbxCI_D2.Text = arrCPDataVal2(3)

                If tbxCI_B2.Text <> "" And tbxCI_C2.Text <> "" Then
                    txtCT2.Text = "1"
                Else
                    txtCT2.Text = ""
                End If

                Dim arrCPDataVal3() As String = arrCPData(2).Split(",")
                Me.tbxCI_A3.Text = arrCPDataVal3(0)
                Me.tbxCI_B3.Text = arrCPDataVal3(1)
                Me.tbxCI_C3.Text = arrCPDataVal3(2)
                Me.tbxCI_D3.Text = arrCPDataVal3(3)

                If tbxCI_B3.Text <> "" And tbxCI_C3.Text <> "" Then
                    txtCT3.Text = "1"
                Else
                    txtCT3.Text = ""
                End If

                Dim arrCPDataVal4() As String = arrCPData(3).Split(",")
                Me.tbxCI_A4.Text = arrCPDataVal4(0)
                Me.tbxCI_B4.Text = arrCPDataVal4(1)
                Me.tbxCI_C4.Text = arrCPDataVal4(2)
                Me.tbxCI_D4.Text = arrCPDataVal4(3)

                If tbxCI_A4.Text <> "" And tbxCI_B4.Text <> "" And tbxCI_C4.Text <> "" Then
                    txtCT4.Text = "1"
                Else
                    txtCT4.Text = ""
                End If

                Dim arrCPDataVal5() As String = arrCPData(4).Split(",")
                Me.tbxCI_A5.Text = arrCPDataVal5(0)
                Me.tbxCI_B5.Text = arrCPDataVal5(1)
                Me.tbxCI_C5.Text = arrCPDataVal5(2)
                Me.tbxCI_D5.Text = arrCPDataVal5(3)

                If tbxCI_A5.Text <> "" And tbxCI_B5.Text <> "" And tbxCI_C5.Text <> "" Then
                    txtCT5.Text = "1"
                Else
                    txtCT5.Text = ""
                End If

                Dim arrCPDataVal6() As String = arrCPData(5).Split(",")
                Me.tbxCI_A6.Text = arrCPDataVal6(0)
                Me.tbxCI_B6.Text = arrCPDataVal6(1)
                Me.tbxCI_C6.Text = arrCPDataVal6(2)
                Me.tbxCI_D6.Text = arrCPDataVal6(3)

                If tbxCI_A6.Text <> "" And tbxCI_B6.Text <> "" And tbxCI_C6.Text <> "" Then
                    txtCT6.Text = "1"
                Else
                    txtCT6.Text = ""
                End If

                Dim arrCPDataVal7() As String = arrCPData(6).Split(",")
                Me.tbxCI_A7.Text = arrCPDataVal7(0)
                Me.tbxCI_B7.Text = arrCPDataVal7(1)
                Me.tbxCI_C7.Text = arrCPDataVal7(2)
                Me.tbxCI_D7.Text = arrCPDataVal7(3)

                'Temporarily remove checking the field should only look for "tbxCI_C7.Text" 6-24-2020
                'If tbxCI_A7.Text <> "" And tbxCI_B7.Text <> "" And tbxCI_C7.Text <> "" Then
                '    txtCT7.Text = "1"
                'Else
                '    txtCT7.Text = ""
                'End If

                'For test evalcode 6-24-2020 
                If tbxCI_A7.Text <> "" And tbxCI_B7.Text <> "" Or tbxCI_C7.Text <> "" Then
                    txtCT7.Text = "1"
                Else
                    txtCT7.Text = ""
                End If

                Dim arrCPDataVal8() As String = arrCPData(7).Split(",")
                Me.tbxCI_C8.Text = arrCPDataVal8(2)
                Me.tbxCI_D8.Text = arrCPDataVal8(3)

                If tbxCI_C8.Text <> "" Then
                    txtCT8.Text = "1"
                Else
                    txtCT8.Text = ""
                End If

            End If
        End If
    End Sub

    Private Function GetCPData() As String
        Dim strData As String = ""
        'strData += Me.ddlCPDataUsed1.SelectedValue & "," & Me.ddlCPDataReplaced1.SelectedValue
        'strData += "|" & Me.ddlCPDataUsed2.SelectedValue & "," & Me.ddlCPDataReplaced2.SelectedValue
        'strData += "|" & Me.ddlCPDataUsed3.SelectedValue & "," & Me.ddlCPDataReplaced3.SelectedValue

        Return strData
    End Function



    Private Function GetTSCData() As String
        Dim ddlValue As String = ""
        Dim ddlValue2 As String = ""
        Dim ddlValue3 As String = ""
        Dim ddlValue4 As String = ""
        Dim ddlValue5 As String = ""
        Dim tscData As String = ""

        For Each gvr As GridViewRow In GridView3.Rows

            ddlValue += CType(gvr.FindControl("rblTSCResult"), RadioButtonList).SelectedValue & ","
            ddlValue2 += CType(gvr.FindControl("tbxTSCRemarks"), TextBox).Text & ","
            ddlValue3 += CType(gvr.FindControl("tbxTSCActualValue"), TextBox).Text & ","
            ddlValue4 += CType(gvr.FindControl("tbxTSCAction"), TextBox).Text & ","
            ddlValue5 += CType(gvr.FindControl("tbxTSCAfterTreatment"), TextBox).Text & ","
        Next
        tscData = ddlValue & "|" & ddlValue2 & "|" & ddlValue3 & "|" & ddlValue4 & "|" & ddlValue5

        Return tscData
    End Function

    Private Sub SetTSCData(_TSCData As String)
        Dim arrTSCData() As String = _TSCData.ToString().Split("|")
        If (arrTSCData.Length = 5) Then
            Dim arrResult() As String = arrTSCData(0).Split(",")
            Dim arrRemarks() As String = arrTSCData(1).Split(",")
            Dim arrActualValue() As String = arrTSCData(2).Split(",")
            Dim arrAction() As String = arrTSCData(3).Split(",")
            Dim arrAfterTreatment() As String = arrTSCData(4).Split(",")

            Dim i = 0
            For Each gvr As GridViewRow In GridView3.Rows
                If i < arrResult.Length Then
                    CType(gvr.FindControl("rblTSCResult"), RadioButtonList).SelectedValue = arrResult(i)
                    CType(gvr.FindControl("tbxTSCRemarks"), TextBox).Text = arrRemarks(i)
                    CType(gvr.FindControl("tbxTSCActualValue"), TextBox).Text = arrActualValue(i)
                    CType(gvr.FindControl("tbxTSCAction"), TextBox).Text = arrAction(i)
                    CType(gvr.FindControl("tbxTSCAfterTreatment"), TextBox).Text = arrAfterTreatment(i)
                End If

                i += 1
            Next
        End If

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

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spSMIConfirm", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "14")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("@SectionRemarks", Me.tbxAccreditorRemarks.Text)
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

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spDMIConfirm", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("@DeptManRemarks", Me.tbxAccreditorRemarks.Text)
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

        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spSMIConfirm", oConn)

                oCmd.CommandType = CommandType.StoredProcedure

                oCmd.Parameters.AddWithValue("BMStatusID", "11")
                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("@SectionRemarks", Me.tbxAccreditorRemarks.Text)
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

    Public Overrides Sub VerifyRenderingInServerForm(control As Control)
        ' Confirms that an HtmlForm control is rendered for the specified ASP.NET
        '           server control at run time.     

    End Sub


    Private Function MaintenanceHistoryCsvValue(value As Object) As String
        Dim cellText As String
        If TypeOf value Is DateTime Then
            cellText = DirectCast(value, DateTime).ToString("yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture)
        Else
            cellText = Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture)
        End If

        Dim quote As String = ChrW(34).ToString()
        Return quote & cellText.Replace(quote, quote & quote) & quote
    End Function

    Protected Sub btnExportMHExcel_Click(sender As Object, e As EventArgs) Handles btnExportMHExcel.Click
        If GridView1.Rows.Count = 0 Then Return

        Dim machineNo As String = Convert.ToString(ViewState("MaintenanceHistoryMachine"))
        Dim history As DataTable = GetMaintenanceHistory(machineNo)
        If history.Rows.Count = 0 Then Return

        Dim csv As New System.Text.StringBuilder()
        Dim headers As New System.Collections.Generic.List(Of String)()
        For Each field As BoundField In GridView1.Columns
            headers.Add(MaintenanceHistoryCsvValue(field.HeaderText))
        Next
        csv.AppendLine(String.Join(",", headers))

        For Each row As DataRow In history.Rows
            Dim values As New System.Collections.Generic.List(Of String)()
            For Each field As BoundField In GridView1.Columns
                values.Add(MaintenanceHistoryCsvValue(row(field.DataField)))
            Next
            csv.AppendLine(String.Join(",", values))
        Next

        Response.Clear()
        Response.Buffer = True
        Response.ContentEncoding = System.Text.Encoding.UTF8
        Response.ContentType = "text/csv"
        Response.AddHeader("content-disposition", "attachment;filename=" & machineNo & "_History.csv")
        ' Include the UTF-8 signature so Excel detects non-ASCII text correctly.
        Response.BinaryWrite(System.Text.Encoding.UTF8.GetPreamble())
        Response.Output.Write(csv.ToString())
        Response.End()
    End Sub


    Protected Sub tbxAcceptQRCode_TextChanged(sender As Object, e As EventArgs) Handles tbxAcceptQRCode.TextChanged
        Dim lotInfoQRCode As String
        If Me.IsPostBack Then
            lotInfoQRCode = tbxAcceptQRCode.Text
            If lotInfoQRCode.Length > 1 Then
                Me.tbxLOTNo.Text = lotInfoQRCode.Substring(30, 10).Trim.ToUpper
                Me.tbxDeviceName.Text = lotInfoQRCode.Substring(166, 20).Trim.ToUpper 'Me.tbxDeviceName.Text = lotInfoQRCode.Substring(232, 20).Trim.ToUpper 
                If Me.tbxDeviceName.Text = "" Then Me.tbxDeviceName.Text = lotInfoQRCode.Substring(232, 20).Trim.ToUpper
                Me.tbxPKGName.Text = lotInfoQRCode.Substring(0, 10).Trim.ToUpper
                Me.tbxAcceptQRCode.Text = ""
            End If

            If tbxDeviceName.Text <> "" Then
                If checkSpecialDev(tbxDeviceName.Text) = True Then
                    iSpecialDevice.Visible = True
                End If
            End If

            'lotInfoQRCode = System.Text.RegularExpressions.Regex.Split(tbxAcceptQRCode.Text, "\s+")
            'If lotInfoQRCode.Length > 1 Then
            '    Me.tbxLOTNo.Text = lotInfoQRCode(1).Trim().Substring(0, 10).ToUpper
            '    Me.tbxDeviceName.Text = lotInfoQRCode(11).Trim().ToUpper
            '    Me.tbxPKGName.Text = lotInfoQRCode(10).Trim().ToUpper
            '    Me.tbxAcceptQRCode.Text = ""
            'End If
        End If
    End Sub

    Private Function checkSpecialDev(mySpecialDevName As String) As Boolean
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT COUNT(*) AS rCount FROM BMSpecialDevice WHERE SpecialDevName='" & mySpecialDevName & "' ", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        If myReader("rCount").ToString() = "0" Then
                            Return False
                        Else
                            Return True
                        End If
                    End If
                End While

                Return False

                oConn.Close()
            End Using
        End Using
    End Function

    Private Function ComputeDateReplaced(pDate As String) As String
        If Me.IsPostBack Then
            If tbxChangePartsDate1.Text IsNot "" Then
                Dim mInterval As Long = DateDiff(DateInterval.Month, CDate(pDate), Date.Now)
                If mInterval < 1 Then
                    Dim dInterval As Long = DateDiff(DateInterval.Day, CDate(pDate), Date.Now)
                    Return dInterval.ToString & " DAY(s)"
                Else
                    Return mInterval.ToString & " MONTH(s)"
                End If
            Else
                Return ""
            End If
        End If
        Return ""
    End Function

    Protected Sub tbxChangePartsDate1_TextChanged(sender As Object, e As EventArgs) Handles tbxChangePartsDate1.TextChanged
        Me.tbxChangePartsMonths1.Text = ComputeDateReplaced(Me.tbxChangePartsDate1.Text)
    End Sub

    Protected Sub tbxChangePartsDate2_TextChanged(sender As Object, e As EventArgs) Handles tbxChangePartsDate2.TextChanged
        Me.tbxChangePartsMonths2.Text = ComputeDateReplaced(Me.tbxChangePartsDate2.Text)
    End Sub

    Protected Sub tbxChangePartsDate3_TextChanged(sender As Object, e As EventArgs) Handles tbxChangePartsDate3.TextChanged
        Me.tbxChangePartsMonths3.Text = ComputeDateReplaced(Me.tbxChangePartsDate3.Text)
    End Sub

    Protected Sub tbxChangePartsDate4_TextChanged(sender As Object, e As EventArgs) Handles tbxChangePartsDate4.TextChanged
        Me.tbxChangePartsMonths4.Text = ComputeDateReplaced(Me.tbxChangePartsDate4.Text)
    End Sub

    Protected Sub tbxChangePartsDate5_TextChanged(sender As Object, e As EventArgs) Handles tbxChangePartsDate5.TextChanged
        Me.tbxChangePartsMonths5.Text = ComputeDateReplaced(Me.tbxChangePartsDate5.Text)
    End Sub

    Protected Sub ddlOCAPResult_SelectedIndexChanged(sender As Object, e As EventArgs)

        Dim _ddlOCAPResult As DropDownList = (CType(sender, DropDownList))
        Dim isHitTreated As Boolean = False

        If Me.IsPostBack Then
            For Each gvr As GridViewRow In GridView4.Rows

                If CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue = "TREATED" Then
                    isHitTreated = True
                ElseIf CType(gvr.FindControl("ddlOCAPResult"), DropDownList).SelectedValue = "0" Then
                    If isHitTreated Then
                        CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = False
                        CType(gvr.FindControl("rfvOCAPResult"), RequiredFieldValidator).Enabled = False
                        CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Enabled = False
                        CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Enabled = False
                    Else
                        CType(gvr.FindControl("ddlOCAPResult"), DropDownList).Enabled = True
                        CType(gvr.FindControl("rfvOCAPResult"), RequiredFieldValidator).Enabled = True
                        CType(gvr.FindControl("tbxOCAPRemarks"), TextBox).Enabled = True
                        CType(gvr.FindControl("ddlOCAPRemarks"), DropDownList).Enabled = True

                    End If
                End If

            Next
        End If

    End Sub

    Protected Sub cbtnGLResolvedOPReq_Click(sender As Object, e As EventArgs) Handles cbtnGLResolvedOPReq.Click

    End Sub

    Protected Sub btnEMPrintPDF_Click(sender As Object, e As EventArgs) Handles btnEMPrintPDF.Click
        Me.EMakingPrint(Me.lblbmID.Text, True)
    End Sub


    'The legacy CWC template has a fixed number of category image slots.
    'Keep those pages intact and append a separate sheet only when Quality Check evidence exists.
    Private Sub AppendQualityEvidenceReport(workbook As ExcelFile, connection As SqlConnection, bmId As String)
        Using command As New SqlCommand("SELECT BMEvidence_Title, Condition, BMEvidence_Desc, BMEvidence_ImgFile FROM TEBMEvidenceMaking WHERE bmID=@bmID AND BMEvidence_Category=@category ORDER BY CASE WHEN Condition='BEFORE' THEN 0 ELSE 1 END, BMEvidenceID", connection)
            command.Parameters.AddWithValue("@bmID", bmId)
            command.Parameters.AddWithValue("@category", QualityEvidenceCategory)
            Using reader As SqlDataReader = command.ExecuteReader()
                If Not reader.HasRows Then Exit Sub
                Dim sheet As ExcelWorksheet = workbook.Worksheets.Add("Quality Check Evidence")
                sheet.Columns(0).Width = 12 * 256
                sheet.Columns(1).Width = 29 * 256
                sheet.Columns(2).Width = 33 * 256
                sheet.Columns(3).Width = 37 * 256
                sheet.Cells("A1").Value = "QUALITY CHECK EVIDENCE"
                sheet.Cells("A2").Value = "BM ID: " & bmId
                sheet.Cells("A3").Value = "CONDITION"
                sheet.Cells("B3").Value = "CHECK ITEM"
                sheet.Cells("C3").Value = "REMARKS"
                sheet.Cells("D3").Value = "PICTURE"
                For column As Integer = 0 To 3
                    sheet.Cells(2, column).Style.Font.Weight = ExcelFont.BoldWeight
                Next

                Dim row As Integer = 3
                While reader.Read()
                    Dim title As String = reader("BMEvidence_Title").ToString()
                    Dim path As String = reader("BMEvidence_ImgFile").ToString()
                    sheet.Cells(row, 0).Value = reader("Condition").ToString()
                    sheet.Cells(row, 1).Value = title
                    sheet.Cells(row, 2).Value = reader("BMEvidence_Desc").ToString()
                    sheet.Cells(row, 1).Style.WrapText = True
                    sheet.Cells(row, 2).Style.WrapText = True
                    sheet.Rows(row).Height = 3300
                    If IsQualityNotApplicable(title) Then
                        If String.IsNullOrWhiteSpace(reader("BMEvidence_Desc").ToString()) OrElse QualityPictureExists(path) Then
                            sheet.Cells(row, 3).Value = "Invalid N/A evidence"
                        Else
                            sheet.Cells(row, 3).Value = "N/A (reason recorded)"
                        End If
                    ElseIf QualityPictureExists(path) Then
                        Dim fullPath As String = "//172.26.220.161/TEeMaintenanceSystem" & path.Substring(1)
                        Try
                            Dim width As Double
                            Dim height As Double
                            Using picture As System.Drawing.Image = System.Drawing.Image.FromFile(fullPath)
                                Dim scale As Double = Math.Min(235.0 / picture.Width, 205.0 / picture.Height)
                                width = picture.Width * scale
                                height = picture.Height * scale
                            End Using
                            sheet.Pictures.Add(fullPath, "D" & (row + 1).ToString(), width, height, LengthUnit.Pixel)
                        Catch
                            sheet.Cells(row, 3).Value = "Picture could not be loaded"
                        End Try
                    Else
                        sheet.Cells(row, 3).Value = "Picture unavailable"
                    End If
                    row += 1
                End While
                sheet.PrintOptions.PaperType = PaperType.A4
                sheet.PrintOptions.Portrait = False
                sheet.PrintOptions.FitToPage = True
                sheet.PrintOptions.FitWorksheetWidthToPages = 1
                sheet.PrintOptions.FitWorksheetHeightToPages = 0
                sheet.PrintOptions.HorizontalCentered = True
            End Using
        End Using
    End Sub

    Private Sub EMakingPrint(bmID As String, isPdf As Boolean)
        SpreadsheetInfo.SetLicense("FREE-LIMITED-KEY")
        Dim wb As ExcelFile = ExcelFile.Load(Server.MapPath("~/Templates/CWC.xlsx"))
        Dim ws As ExcelWorksheet = wb.Worksheets(0)
        Dim ws_2 As ExcelWorksheet = wb.Worksheets(1)
        Dim ws_3 As ExcelWorksheet = wb.Worksheets(2)
        Dim noImage As String = "~/images/noimage.png"
        Dim Filename As String = ""
        Dim strFolder As String = "//172.26.220.161/TEeMaintenanceSystem"
        Dim oConn As New SqlConnection
        Dim ooConn As New SqlConnection
        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        Dim mSQLStr1_A As String = "SELECT TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'PHENOMENON' AND bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr2_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'MACHINE COUNTER AND VISUAL BIN' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr3_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'PROGRAM LOADED' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr4_A As String = "Select TOP 20 * From TEBMEvidenceMaking Where BMEvidence_Category = 'TEST BOARD' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr5_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'TEST CABLE' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr6_A As String = "Select TOP 6 * From TEBMEvidenceMaking Where BMEvidence_Category = 'OTHER EVIDENCE' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr7_A As String = "SELECT TOP 4 * FROM TEBMEvidenceMaking where bmID = " & bmID & " and BMEvidence_Category='TELEKO EVIDENCE' and TelekoEvidence <> '' AND TelekoEvidence is not null"
        Dim mSQLStr8_A As String = "Select TOP 1 * From TEBMEvidenceMaking Where BMEvidence_Category = 'BEFORE QUALITY CONDITION' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr9_A As String = "Select TOP 1 * From TEBMEvidenceMaking Where BMEvidence_Category = 'AFTER QUALITY CONDITION' and bmID=" & bmID & "  ORDER BY BMEvidenceID "
        Dim mSQLStr10_A As String = "Select TOP 1 * From TEBMEvidenceMaking Where BMEvidence_Category = 'IDEAL QUALITY CONDITION' and bmID=" & bmID & "  ORDER BY BMEvidenceID "

        Dim mSQLStr_Data As String = "Select Distinct TelekoCheckingData, TelekoEvidence, Ideas, Remarks, WaferNo,QualityDefect From TEBMEvidenceMaking Where bmID=" & bmID & " AND (BMEvidence_Category IS NULL OR BMEvidence_Category <> 'QUALITY CHECK') GROUP BY TelekoCheckingData, TelekoEvidence, Ideas, Remarks, WaferNo,QualityDefect"
        Dim mSQLStr_Cat_Remarks As String = "select Distinct BMEvidence_Category, Condition, BMEvidence_Desc from TEBMEvidenceMaking where bmID = " & bmID & "  and BMEvidence_Category <> 'TELEKO EVIDENCE' AND BMEvidence_Desc <> ''"
        Dim emCatR As New SqlCommand(mSQLStr_Cat_Remarks, oConn)
        Dim emDRCat As SqlDataReader = (emCatR.ExecuteReader)

        Do While emDRCat.Read
            If emDRCat("BMEvidence_Category").ToString = "PHENOMENON" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H20").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "PHENOMENON" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P20").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "MACHINE COUNTER AND VISUAL BIN" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H31").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "MACHINE COUNTER AND VISUAL BIN" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P31").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "PROGRAM LOADED" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H36").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "PROGRAM LOADED" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P36").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "TEST BOARD" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H45").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "TEST BOARD" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P45").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "TEST CABLE" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H54").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "TEST CABLE" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P54").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "OTHER EVIDENCE" And emDRCat("Condition").ToString = "BEFORE" Then
                ws.Cells("H62").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "OTHER EVIDENCE" And emDRCat("Condition").ToString = "AFTER" Then
                ws.Cells("P62").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "BEFORE QUALITY CONDITION" And emDRCat("Condition").ToString = "BEFORE" Then
                ws_3.Cells("E7").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "AFTER QUALITY CONDITION" And emDRCat("Condition").ToString = "AFTER" Then
                ws_3.Cells("J7").Value = emDRCat("BMEvidence_Desc").ToString
            ElseIf emDRCat("BMEvidence_Category").ToString = "IDEAL QUALITY CONDITION" And emDRCat("Condition").ToString = "AFTER" Then
                ws_3.Cells("O7").Value = emDRCat("BMEvidence_Desc").ToString
            End If
        Loop
        emDRCat.Close()
        ws.Cells("N12").Value = GetTEAssign(bmID)
        Try

            Dim emDC1_QD As New SqlCommand(mSQLStr8_A, oConn)
            Dim emDR1_QD As SqlDataReader = (emDC1_QD.ExecuteReader)
            Dim imagesDat1_A_QD(5) As String
            imagesDat1_A_QD(0) = ""
            Do While emDR1_QD.Read
                imagesDat1_A_QD(0) = emDR1_QD("BMEvidence_ImgFile").ToString
            Loop
            emDR1_QD.Close()
            ws_3.Pictures.Add(If(File.Exists(strFolder & imagesDat1_A_QD(0).ToString().Replace("~", "")), strFolder & imagesDat1_A_QD(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "F3", 2.1, 1.7, LengthUnit.Inch)


            Dim emDC2_QD As New SqlCommand(mSQLStr9_A, oConn)
            Dim emDR2_QD As SqlDataReader = (emDC2_QD.ExecuteReader)
            Dim imagesDat2_A_QD(5) As String
            imagesDat2_A_QD(0) = ""
            Do While emDR2_QD.Read
                imagesDat2_A_QD(0) = emDR2_QD("BMEvidence_ImgFile").ToString
            Loop
            emDR2_QD.Close()
            ws_3.Pictures.Add(If(File.Exists(strFolder & imagesDat2_A_QD(0).ToString().Replace("~", "")), strFolder & imagesDat2_A_QD(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "K3", 2.1, 1.7, LengthUnit.Inch)


            Dim emDC3_QD As New SqlCommand(mSQLStr10_A, oConn)
            Dim emDR3_QD As SqlDataReader = (emDC3_QD.ExecuteReader)
            Dim imagesDat3_A_QD(5) As String
            imagesDat3_A_QD(0) = ""
            Do While emDR3_QD.Read
                imagesDat3_A_QD(0) = emDR3_QD("BMEvidence_ImgFile").ToString
            Loop
            emDR3_QD.Close()
            ws_3.Pictures.Add(If(File.Exists(strFolder & imagesDat3_A_QD(0).ToString().Replace("~", "")), strFolder & imagesDat3_A_QD(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "P3", 2.1, 1.7, LengthUnit.Inch)


        Catch ex As Exception

        End Try
        Dim emDC1 As New SqlCommand(mSQLStr1_A, oConn)
        Dim emDR1 As SqlDataReader = (emDC1.ExecuteReader)
        Dim imagesDat1_A(5) As String
        Dim imagesDat1_B(5) As String

        imagesDat1_A(0) = ""
        imagesDat1_A(1) = ""
        imagesDat1_A(2) = ""
        imagesDat1_A(3) = ""

        imagesDat1_B(0) = ""
        imagesDat1_B(1) = ""
        imagesDat1_B(2) = ""
        imagesDat1_B(3) = ""

        Dim iCnt1A As Integer = 0
        Dim iCnt1B As Integer = 0
        Do While emDR1.Read

            If (emDR1("Condition").ToString) = "BEFORE" Then
                imagesDat1_A(iCnt1A) = emDR1("BMEvidence_ImgFile").ToString
                iCnt1A += 1
            Else
                imagesDat1_B(iCnt1B) = emDR1("BMEvidence_ImgFile").ToString
                iCnt1B += 1
            End If

        Loop
        emDR1.Close()

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_A(0).ToString().Replace("~", "")), strFolder & imagesDat1_A(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "B20", 1.3, 1.61, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_A(1).ToString().Replace("~", "")), strFolder & imagesDat1_A(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "D20", 1.46, 1.61, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_A(2).ToString().Replace("~", "")), strFolder & imagesDat1_A(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "F20", 1.52, 1.61, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_B(0).ToString().Replace("~", "")), strFolder & imagesDat1_B(0).Replace("~", ""), Server.MapPath(noImage)), "J20", 1.3, 1.61, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_B(1).ToString().Replace("~", "")), strFolder & imagesDat1_B(1).Replace("~", ""), Server.MapPath(noImage)), "L20", 1.46, 1.61, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat1_B(2).ToString().Replace("~", "")), strFolder & imagesDat1_B(2).Replace("~", ""), Server.MapPath(noImage)), "N20", 1.52, 1.61, LengthUnit.Inch)

        Dim emDC2 As New SqlCommand(mSQLStr2_A, oConn)
        Dim emDR2 As SqlDataReader = (emDC2.ExecuteReader)
        Dim imagesDat2_A(5) As String
        Dim imagesDat2_B(5) As String

        imagesDat2_A(0) = ""
        imagesDat2_A(1) = ""
        imagesDat2_A(2) = ""
        imagesDat2_A(3) = ""

        imagesDat2_B(0) = ""
        imagesDat2_B(1) = ""
        imagesDat2_B(2) = ""
        imagesDat2_B(3) = ""

        Dim iCnt2A As Integer = 0
        Dim iCnt2B As Integer = 0
        Do While emDR2.Read

            If (emDR2("Condition").ToString) = "BEFORE" Then
                imagesDat2_A(iCnt2A) = emDR2("BMEvidence_ImgFile").ToString
                iCnt2A += 1
            Else
                imagesDat2_B(iCnt2B) = emDR2("BMEvidence_ImgFile").ToString
                iCnt2B += 1
            End If

        Loop
        emDR2.Close()

        'ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesDat2_A(0))), Server.MapPath(imagesDat2_A(0)), Server.MapPath(noImage)), "B31", 1.29, 1.44, LengthUnit.Inch)
        'ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesDat2_A(1))), Server.MapPath(imagesDat2_A(1)), Server.MapPath(noImage)), "D31", 1.44, 1.44, LengthUnit.Inch)
        'ws.Pictures.Add(If(File.Exists(Server.MapPath(imagesDat2_A(2))), Server.MapPath(imagesDat2_A(2)), Server.MapPath(noImage)), "F31", 1.48, 1.44, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_A(0).ToString().Replace("~", "")), strFolder & imagesDat2_A(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "B31", 1.29, 1.44, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_A(1).ToString().Replace("~", "")), strFolder & imagesDat2_A(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "D31", 1.44, 1.44, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_A(2).ToString().Replace("~", "")), strFolder & imagesDat2_A(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "F31", 1.48, 1.44, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_B(0).ToString().Replace("~", "")), strFolder & imagesDat2_B(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "J31", 1.27, 1.44, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_B(1).ToString().Replace("~", "")), strFolder & imagesDat2_B(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "L31", 1.48, 1.44, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat2_B(2).ToString().Replace("~", "")), strFolder & imagesDat2_B(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "N31", 1.52, 1.44, LengthUnit.Inch)

        Dim emDC3 As New SqlCommand(mSQLStr3_A, oConn)
        Dim emDR3 As SqlDataReader = (emDC3.ExecuteReader)
        Dim imagesDat3_A(5) As String
        Dim imagesDat3_B(5) As String

        imagesDat3_A(0) = ""
        imagesDat3_A(1) = ""
        imagesDat3_A(2) = ""
        imagesDat3_A(3) = ""

        imagesDat3_B(0) = ""
        imagesDat3_B(1) = ""
        imagesDat3_B(2) = ""
        imagesDat3_B(3) = ""


        Dim iCnt3A As Integer = 0
        Dim iCnt3B As Integer = 0
        Do While emDR3.Read
            If (emDR3("Condition").ToString) = "BEFORE" Then
                imagesDat3_A(iCnt3A) = emDR3("BMEvidence_ImgFile").ToString
                iCnt3A += 1
            Else
                imagesDat3_B(iCnt3B) = emDR3("BMEvidence_ImgFile").ToString
                iCnt3B += 1
            End If
        Loop
        emDR3.Close()

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_A(0).ToString().Replace("~", "")), strFolder & imagesDat3_A(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "B36", 1.27, 1.66, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_A(1).ToString().Replace("~", "")), strFolder & imagesDat3_A(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "D36", 1.46, 1.66, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_A(2).ToString().Replace("~", "")), strFolder & imagesDat3_A(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "F36", 1.46, 1.66, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_B(0).ToString().Replace("~", "")), strFolder & imagesDat3_B(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "J36", 1.26, 1.66, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_B(1).ToString().Replace("~", "")), strFolder & imagesDat3_B(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "L36", 1.46, 1.66, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat3_B(2).ToString().Replace("~", "")), strFolder & imagesDat3_B(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "N36", 1.52, 1.66, LengthUnit.Inch)

        Dim emDC4 As New SqlCommand(mSQLStr4_A, oConn)
        Dim emDR4 As SqlDataReader = (emDC4.ExecuteReader)

        Do While emDR4.Read
            'remarksData(iCnt) = emDR("BMEvidence_Desc").ToString
            If (emDR4("Condition").ToString) = "BEFORE" Then
                If (emDR4("CN").ToString) = "CN1" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "B45", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "B45", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN2" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "D45", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "D45", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN3" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "B49", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "B49", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN4" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "D49", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "D49", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN5" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "A3", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "A3", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN6" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "C3", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "C3", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN7" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "A7", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "A7", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN8" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "C7", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "C7", 1.26, 0.88, LengthUnit.Inch)
                Else
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "F45", 1.46, 1.66, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "F45", 1.46, 1.66, LengthUnit.Inch)
                End If
                'ws.Cells("H45").Value = emDR4("BMEvidence_Desc").ToString
            Else
                If (emDR4("CN").ToString) = "CN1" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "J45", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "J45", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN2" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "L45", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "L45", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN3" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "J49", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "J49", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN4" Then
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "L49", 1.27, 0.8, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "L49", 1.27, 0.8, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN5" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "G3", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "G3", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN6" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "I3", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "I3", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN7" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "G7", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "G7", 1.26, 0.88, LengthUnit.Inch)
                ElseIf (emDR4("CN").ToString) = "CN8" Then
                    'ws_2.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "I7", 1.26, 0.88, LengthUnit.Inch)
                    ws_2.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "I7", 1.26, 0.88, LengthUnit.Inch)
                Else
                    'ws.Pictures.Add(If(File.Exists(Server.MapPath(emDR4("BMEvidence_ImgFile").ToString)), Server.MapPath(emDR4("BMEvidence_ImgFile").ToString), Server.MapPath(noImage)), "N45", 1.46, 1.66, LengthUnit.Inch)
                    ws.Pictures.Add(If(File.Exists(strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", "")), strFolder & emDR4("BMEvidence_ImgFile").ToString().Replace("~", ""), Server.MapPath(noImage)), "N45", 1.46, 1.66, LengthUnit.Inch)
                End If
                'ws.Cells("P45").Value = emDR4("BMEvidence_Desc").ToString
            End If
        Loop
        emDR4.Close()


        Dim emDC5 As New SqlCommand(mSQLStr5_A, oConn)
        Dim emDR5 As SqlDataReader = (emDC5.ExecuteReader)
        Dim imagesDat5_A(5) As String
        Dim imagesDat5_B(5) As String

        imagesDat5_A(0) = ""
        imagesDat5_A(1) = ""
        imagesDat5_A(2) = ""
        imagesDat5_A(3) = ""

        imagesDat5_B(0) = ""
        imagesDat5_B(1) = ""
        imagesDat5_B(2) = ""
        imagesDat5_B(3) = ""

        Dim iCnt5A As Integer = 0
        Dim iCnt5B As Integer = 0
        Do While emDR5.Read
            If (emDR5("Condition").ToString) = "BEFORE" Then
                imagesDat5_A(iCnt5A) = emDR5("BMEvidence_ImgFile").ToString
                iCnt5A += 1
            Else
                imagesDat5_B(iCnt5B) = emDR5("BMEvidence_ImgFile").ToString
                iCnt5B += 1
            End If

        Loop
        emDR5.Close()

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_A(0).ToString().Replace("~", "")), strFolder & imagesDat5_A(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "B54", 1.27, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_A(1).ToString().Replace("~", "")), strFolder & imagesDat5_A(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "D54", 1.46, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_A(2).ToString().Replace("~", "")), strFolder & imagesDat5_A(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "F54", 1.46, 1.42, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_B(0).ToString().Replace("~", "")), strFolder & imagesDat5_B(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "J54", 1.27, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_B(1).ToString().Replace("~", "")), strFolder & imagesDat5_B(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "L54", 1.46, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat5_B(2).ToString().Replace("~", "")), strFolder & imagesDat5_B(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "N54", 1.53, 1.42, LengthUnit.Inch)

        Dim emDC6 As New SqlCommand(mSQLStr6_A, oConn)
        Dim emDR6 As SqlDataReader = (emDC6.ExecuteReader)
        Dim imagesDat6_A(10) As String
        Dim imagesDat6_B(10) As String

        imagesDat6_A(0) = ""
        imagesDat6_A(1) = ""
        imagesDat6_A(2) = ""
        imagesDat6_A(3) = ""

        imagesDat6_B(0) = ""
        imagesDat6_B(1) = ""
        imagesDat6_B(2) = ""
        imagesDat6_B(3) = ""

        Dim iCnt6A As Integer = 0
        Dim iCnt6B As Integer = 0
        Do While emDR6.Read
            If (emDR6("Condition").ToString) = "BEFORE" Then
                imagesDat6_A(iCnt6A) = emDR6("BMEvidence_ImgFile").ToString
                iCnt6A += 1
            Else
                imagesDat6_B(iCnt6B) = emDR6("BMEvidence_ImgFile").ToString
                iCnt6B += 1
            End If

        Loop
        emDR6.Close()


        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_A(0).ToString().Replace("~", "")), strFolder & imagesDat6_A(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "B62", 1.27, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_A(1).ToString().Replace("~", "")), strFolder & imagesDat6_A(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "D62", 1.46, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_A(2).ToString().Replace("~", "")), strFolder & imagesDat6_A(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "F62", 1.46, 1.42, LengthUnit.Inch)

        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_B(0).ToString().Replace("~", "")), strFolder & imagesDat6_B(0).ToString().Replace("~", ""), Server.MapPath(noImage)), "J62", 1.26, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_B(1).ToString().Replace("~", "")), strFolder & imagesDat6_B(1).ToString().Replace("~", ""), Server.MapPath(noImage)), "L62", 1.46, 1.42, LengthUnit.Inch)
        ws.Pictures.Add(If(File.Exists(strFolder & imagesDat6_B(2).ToString().Replace("~", "")), strFolder & imagesDat6_B(2).ToString().Replace("~", ""), Server.MapPath(noImage)), "N62", 1.52, 1.42, LengthUnit.Inch)

        Dim tsc1 As String = ""
        Dim tsc2 As String = ""
        Dim tsc3 As String = ""

        Dim arrTeleko() As String = {"H", "J", "M", "O"} '
        Dim intTeleko As Int32 = 0

        Dim emDC_DataTeleko As New SqlCommand(mSQLStr7_A, oConn)
        Dim emDR_DataTeleko As SqlDataReader = (emDC_DataTeleko.ExecuteReader)


        Do While emDR_DataTeleko.Read
            ws.Pictures.Add(If(File.Exists(strFolder & emDR_DataTeleko("TelekoEvidence").ToString().Replace("~", "")), strFolder & emDR_DataTeleko("TelekoEvidence").ToString().Replace("~", ""), Server.MapPath(noImage)), arrTeleko(intTeleko) + "70", 1.54, 1.4, LengthUnit.Inch)
            intTeleko += 1
        Loop
        emDR_DataTeleko.Close()

        Dim emDC_Data As New SqlCommand(mSQLStr_Data, oConn)
        Dim emDR_Data As SqlDataReader = (emDC_Data.ExecuteReader)


        Do While emDR_Data.Read
            ws.Cells("B78").Value = emDR_Data("Ideas").ToString

            ws.Cells("M7").Value = emDR_Data("WaferNo").ToString




            Dim UProdLot As String = emDR_Data("TelekoCheckingData").ToString
            If UProdLot <> "" Then
                Dim arrQCData() As String = UProdLot.Split("|")
                If arrQCData.Length = 5 Then
                    Dim arrQCDataVal1() As String = arrQCData(0).Split(",")
                    ws.Cells("B72").Value = arrQCDataVal1(0)
                    ws.Cells("C72").Value = arrQCDataVal1(1)
                    ws.Cells("E72").Value = arrQCDataVal1(2)
                    ws.Cells("G72").Value = arrQCDataVal1(3)

                    Dim arrQCDataVal2() As String = arrQCData(1).Split(",")
                    ws.Cells("B73").Value = arrQCDataVal2(0)
                    ws.Cells("C73").Value = arrQCDataVal2(1)
                    ws.Cells("E73").Value = arrQCDataVal2(2)
                    ws.Cells("G73").Value = arrQCDataVal2(3)

                    Dim arrQCDataVal3() As String = arrQCData(2).Split(",")
                    ws.Cells("B74").Value = arrQCDataVal3(0)
                    ws.Cells("C74").Value = arrQCDataVal3(1)
                    ws.Cells("E74").Value = arrQCDataVal3(2)
                    ws.Cells("G74").Value = arrQCDataVal3(3)

                    Dim arrQCDataVal4() As String = arrQCData(3).Split(",")
                    ws.Cells("B75").Value = arrQCDataVal4(0)
                    ws.Cells("C75").Value = arrQCDataVal4(1)
                    ws.Cells("E75").Value = arrQCDataVal4(2)
                    ws.Cells("G75").Value = arrQCDataVal4(3)

                    Dim arrQCDataVal5() As String = arrQCData(4).Split(",")
                    ws.Cells("B76").Value = arrQCDataVal5(0)
                    ws.Cells("C76").Value = arrQCDataVal5(1)
                    ws.Cells("E76").Value = arrQCDataVal5(2)
                    ws.Cells("G76").Value = arrQCDataVal5(3)

                End If
            End If
        Loop
        emDR_Data.Close()

        AppendQualityEvidenceReport(wb, oConn, bmID)

        Dim Sql As String = "SELECT * FROM ViewTEData_Test Where bmID ='" & bmID & "'"
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)


        Do While DR.Read
            ws.Cells("M4").Value = DR("MCNo").ToString 'Mc no
            ws.Cells("P4").Value = DR("TesterNo").ToString 'Mc no
            ws.Cells("M6").Value = DR("DeviceName").ToString 'Device Name
            ws.Cells("M8").Value = DR("LOTNo").ToString 'Lot No
            ws.Cells("B5").Value = tbxTestNoNG.Text
            ' Match the BM report's total machine stop time (waiting + repair).
            ' Do not treat unavailable historical values as zero or fail the export.
            Dim waitingMinutes As Decimal
            Dim repairMinutes As Decimal
            If Decimal.TryParse(DR("WaitingTime1").ToString, waitingMinutes) AndAlso
               Decimal.TryParse(DR("RepairTime1").ToString, repairMinutes) Then
                ws.Cells("Q10").Value = (waitingMinutes + repairMinutes).ToString() & " Mins."
            Else
                ws.Cells("Q10").Value = "N/A"
            End If
            ws.Cells("M14").Value = DR("OPRemarks").ToString

            If (DR("StartOfRepair").ToString <> "") Then
                Dim dts As DateTime = Convert.ToDateTime(DR("StartOfRepair").ToString)
                ws.Cells("M10").Value = dts.ToString("MM-dd-yyyy") 'Start Date
                ws.Cells("M11").Value = dts.ToString("HH:mm:ss -tt") 'Start Time
            End If


            If (DR("EndOfRepair").ToString <> "") Then
                Dim dte As DateTime = Convert.ToDateTime(DR("EndOfRepair").ToString)
                ws.Cells("O10").Value = dte.ToString("MM-dd-yyyy") 'End Date
                ws.Cells("O11").Value = dte.ToString("HH:mm:ss -tt") 'End Time
            End If

            ws.PrintOptions.BottomMargin = (0)
            ws.PrintOptions.LeftMargin = 0
            ws.PrintOptions.TopMargin = 0
            ws.PrintOptions.RightMargin = (0)
            ws.PrintOptions.FitToPage = True
            ws.PrintOptions.PaperType = PaperType.A4
            ws.PrintOptions.HorizontalCentered = True
            ws.PrintOptions.VerticalCentered = True
            ws.PrintOptions.Portrait = True

            ws_2.PrintOptions.BottomMargin = (0)
            ws_2.PrintOptions.LeftMargin = 0
            ws_2.PrintOptions.TopMargin = 0
            ws_2.PrintOptions.RightMargin = (0)
            ws_2.PrintOptions.FitToPage = True
            ws_2.PrintOptions.PaperType = PaperType.A4
            ws_2.PrintOptions.HorizontalCentered = True
            ws_2.PrintOptions.VerticalCentered = True
            ws_2.PrintOptions.Portrait = True


            Dim response As HttpResponse = Me.Response
            Dim ExcelSaveOptions = New XlsxSaveOptions()
            ExcelSaveOptions.ImageDpi = 220
            Dim PDFSaveOptions = New GemBox.Spreadsheet.PdfSaveOptions()
            PDFSaveOptions.ImageDpi = 220
            PDFSaveOptions.SelectionType = SelectionType.EntireFile

            If isPdf = True Then
                wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".pdf", PDFSaveOptions)
            Else
                wb.Save(response, DR("MCNo") + "-" + DR("MCType") + ".xlsx", ExcelSaveOptions)
            End If
        Loop
        oConn.Close()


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

    Protected Sub btnPrintEMPDF_Click(sender As Object, e As EventArgs) Handles btnPrintEMPDF.Click
        Me.EMakingPrint(Me.lblbmID.Text, True)
    End Sub

    Private Function checkOnBMMac(mcNo As String) As Boolean
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT COUNT(bmID) AS onBM FROM TEBMMaintenance  where (BMStatusID in ('1','2','3','4','5','6','7','8','9','10')) AND MCNo='" + Me.ddlMCNo.Text + "' AND Process='" & Me.inProc & "' AND Location='" & Me.inLoc & "' ", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        If myReader("onBM").ToString = "0" Then
                            Return False
                        Else
                            Return True
                        End If
                    End If
                End While

                Return False
                oConn.Close()
            End Using
        End Using
    End Function

    Private Function GetTEAssign(bmID As String) As String '8-11-2020 Additional Function

        Try
            'Additional Code for the TE Assign Repair 8-11-2020
            '===============================================================================
            Dim ooConn = New SqlConnection(Me.connStr)
            ooConn.Open()
            Dim SQLScript As String = "SELECT * FROM ViewTEData_Test Where bmID ='" & bmID & "'"
            Dim DISI As New SqlCommand(SQLScript, ooConn)
            Dim DIAR = (DISI.ExecuteReader)
            Do While DIAR.Read

                If (DIAR("PMConfirmGLOPReqBy").ToString = DIAR("RepairedByEnd").ToString) Then
                    Return DIAR("PMConfirmGLOPReqBy").ToString()  'PM ID No.
                Else
                    Return DIAR("PMConfirmGLOPReqBy").ToString() & ", " & DIAR("RepairedByEnd").ToString()
                End If
            Loop
            ooConn.Close()
            '===============================================================================
        Catch e As Exception
        End Try

        Return Nothing


    End Function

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

    Private Function getProc(selectedValue As String) As String
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT ProcessID From TESTERList WHERE TENo = '" & tbxTesterNo.Text & "'", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()
                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    inProcID = myReader("ProcessID").ToString()
                End While
                oConn.Close()
            End Using
        End Using
        Return getProcName(inProcID)
    End Function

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

    Protected Sub rblInspResults2_SelectedIndexChanged(sender As Object, e As EventArgs)
        'rblInspResults.SelectedValue = rblInspResults2.SelectedValue
    End Sub

    Protected Sub btnEMPrintExcell_Click(sender As Object, e As EventArgs) Handles btnEMPrintExcell.Click
        Me.EMakingPrint(Me.lblbmID.Text, False)
    End Sub

    Protected Sub btnPrintEMExcel_Click(sender As Object, e As EventArgs) Handles btnPrintEMExcel.Click
        Me.EMakingPrint(Me.lblbmID.Text, False)
    End Sub

    Protected Sub btnPrintExcel_Click(sender As Object, e As EventArgs) Handles btnPrintExcel.Click
        BMPrint(Me.lblbmID.Text, False)
    End Sub



    Protected Sub btnNoQR_Click(sender As Object, e As EventArgs) Handles btnNoQR.Click
        If tbxLOTNo.ReadOnly Then
            tbxLOTNo.ReadOnly = False
            tbxPKGName.ReadOnly = False
            tbxDeviceName.ReadOnly = False
            tbxLOTNo.BackColor = System.Drawing.ColorTranslator.FromHtml("#99FF66")
            tbxPKGName.BackColor = System.Drawing.ColorTranslator.FromHtml("#99FF66")
            tbxDeviceName.BackColor = System.Drawing.ColorTranslator.FromHtml("#99FF66")
        Else
            tbxLOTNo.ReadOnly = True
            tbxPKGName.ReadOnly = True
            tbxDeviceName.ReadOnly = True

            tbxLOTNo.BackColor = System.Drawing.ColorTranslator.FromHtml("#ffffff")
            tbxPKGName.BackColor = System.Drawing.ColorTranslator.FromHtml("#ffffff")
            tbxDeviceName.BackColor = System.Drawing.ColorTranslator.FromHtml("#ffffff")

            tbxLOTNo.Text = ""
            tbxPKGName.Text = ""
            tbxDeviceName.Text = ""
        End If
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
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBTurnover("Selcon", _bmReference)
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
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBTurnover("Ninshiki", _bmReference)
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
        'Dim _bmReference As String = ""
        '_bmReference = "TE" & Format(CDate(tbxDateOfOccurrence.Text), "yyyyMMddHHmmss").ToString & ddlMCNo.SelectedItem.Text & tbxLOTNo.Text
        'WBTurnover("EE", _bmReference)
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

    Private Function getEMPOngoingBM() As String
        Dim oConn As New SqlConnection
        Dim myCount As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT COUNT(bmID) myCount FROM TEBMMaintenance WHERE BMStatusID IN (3) AND CurrentPM='" & Me.inAccountNo & "' "
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            myCount = DR("myCount").ToString
        Loop
        oConn.Close()

        Return myCount

    End Function

    Private Function getEMPOngoingBMID() As String
        Dim oConn As New SqlConnection
        Dim mybmID As String = "0"

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()
        Dim Sql As String = "SELECT bmID FROM TEBMMaintenance WHERE BMStatusID IN (3) AND CurrentPM='" & Me.inAccountNo & "' "
        Dim DC As New SqlCommand(Sql, oConn)
        Dim DR = (DC.ExecuteReader)

        Do While DR.Read
            mybmID = DR("bmID").ToString
        Loop
        oConn.Close()

        Return mybmID

    End Function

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

    Private Function WorkDetailsCheck() As Boolean
        'Added this method for checking for the all of item in the work detials.rev 11/02/2021
        AlertMsg = ""

        If tbxWD1.Text <> "" Then
            If String.IsNullOrWhiteSpace(tbxWDate1.Text) And String.IsNullOrWhiteSpace(tbxTime1.Text) Or String.IsNullOrWhiteSpace(tbxDate1End.Text) And String.IsNullOrWhiteSpace(tbxTime1End.Text) Then
                AlertMsg = "[Work Details] In Complete Details, Please kindly check No. 1 Item"
                Return False
                Exit Function
            Else
            End If
        Else
        End If

        If tbxWD2.Text <> "" Then
            If String.IsNullOrWhiteSpace(tbxWDate2.Text) And String.IsNullOrWhiteSpace(tbxTime2.Text) Or String.IsNullOrWhiteSpace(tbxDate2End.Text) And String.IsNullOrWhiteSpace(tbxTime2End.Text) Then
                AlertMsg = "[Work Details] In Complete Details, Please kindly check No. 2 Item"
                Return False
                Exit Function
            Else
            End If
        Else
        End If

        If tbxWD3.Text <> "" Then
            If String.IsNullOrWhiteSpace(tbxWDate3.Text) And String.IsNullOrWhiteSpace(tbxTime3.Text) Or String.IsNullOrWhiteSpace(tbxDate3End.Text) And String.IsNullOrWhiteSpace(tbxTime3End.Text) Then
                AlertMsg = "[Work Details] In Complete Details, Please kindly check No. 3 Item"
                Return False
                Exit Function
            Else
            End If
        Else
        End If

        If tbxWD4.Text <> "" Then
            If String.IsNullOrWhiteSpace(tbxWDate4.Text) Or String.IsNullOrWhiteSpace(tbxTime4.Text) Or String.IsNullOrWhiteSpace(tbxDate4End.Text) Or String.IsNullOrWhiteSpace(tbxTime4End.Text) Then
                AlertMsg = "[Work Details] In Complete Details, Please kindly check No. 4 Item"
                Return False
                Exit Function
            Else
            End If
        Else
        End If

        If tbxWD5.Text <> "" Then
            If String.IsNullOrWhiteSpace(tbxWDate5.Text) Or String.IsNullOrWhiteSpace(tbxTime5.Text) Or String.IsNullOrWhiteSpace(tbxDate5End.Text) Or String.IsNullOrWhiteSpace(tbxTime5End.Text) Then
                AlertMsg = "[Work Details] In Complete Details, Please kindly check No. 5 Item"
                Return False
                Exit Function
            Else
            End If
        Else
        End If

        If tbxWD6.Text <> "" Then
            If String.IsNullOrWhiteSpace(tbxWDate6.Text) Or String.IsNullOrWhiteSpace(tbxTime6.Text) Or String.IsNullOrWhiteSpace(tbxDate6End.Text) Or String.IsNullOrWhiteSpace(tbxTime6End.Text) Then
                AlertMsg = "[Work Details] In Complete Details, Please kindly check No. 6 Item"
                Return False
                Exit Function
            Else
            End If
        Else
        End If

        If tbxWD7.Text <> "" Then
            If String.IsNullOrWhiteSpace(tbxWDate7.Text) Or String.IsNullOrWhiteSpace(tbxTime7.Text) Or String.IsNullOrWhiteSpace(tbxDate7End.Text) Or String.IsNullOrWhiteSpace(tbxTime7End.Text) Then
                AlertMsg = "[Work Details] In Complete Details, Please kindly check No. 7 Item"
                Return False
                Exit Function
            Else
            End If
        Else
        End If

        If tbxWD8.Text <> "" Then
            If String.IsNullOrWhiteSpace(tbxWDate8.Text) Or String.IsNullOrWhiteSpace(tbxTime8.Text) Or String.IsNullOrWhiteSpace(tbxDate8End.Text) Or String.IsNullOrWhiteSpace(tbxTime8End.Text) Then
                AlertMsg = "[Work Details] In Complete Details, Please kindly check No. 8 Item"
                Return False
                Exit Function
            Else
            End If
        Else
        End If

        If tbxWD9.Text <> "" Then
            If String.IsNullOrWhiteSpace(tbxWDate9.Text) Or String.IsNullOrWhiteSpace(tbxTime9.Text) Or String.IsNullOrWhiteSpace(tbxDate9End.Text) Or String.IsNullOrWhiteSpace(tbxTime9End.Text) Then
                AlertMsg = "[Work Details] In Complete Details, Please kindly check No. 9 Item"
                Return False
                Exit Function
            Else
            End If
        Else
        End If

        If tbxWD10.Text <> "" Then
            If String.IsNullOrWhiteSpace(tbxWDate10.Text) Or String.IsNullOrWhiteSpace(tbxTime10.Text) Or String.IsNullOrWhiteSpace(tbxDate10End.Text) Or String.IsNullOrWhiteSpace(tbxTime10End.Text) Then
                AlertMsg = "[Work Details] In Complete Details, Please kindly check No. 10 Item"
                Return False
                Exit Function
            Else
            End If
        Else
        End If

        Return True

    End Function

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

    Protected Sub GridView1_PageIndexChanging(sender As Object, e As GridViewPageEventArgs) Handles GridView1.PageIndexChanging
        Me.LoadBMList(Convert.ToString(ViewState("MaintenanceHistoryMachine")), e.NewPageIndex)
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
    Protected Sub ddlWhy4_SelectedIndexChanged(sender As Object, e As EventArgs)
        tbxSummaryBMWhy.Text = ddlWhy4.SelectedItem.Text
        txt4M_PM.Text = Me.getBMWhyInfo(ddlWhy4.SelectedValue, "BM4M")
    End Sub


    Private Function checkOnBMTester(selectedValue As String) As Boolean
        Using oConn As New SqlConnection(connStr)
            Using oCmd As New SqlCommand("SELECT COUNT(bmID) AS onBM FROM TEBMMaintenance  where (BMStatusID in ('1','2','3','4','5','6','7','8','9','10')) AND TesterNo='" + Me.tbxTesterNo.Text + "' AND Process='" & Me.inProc & "' AND Location='" & Me.inLoc & "' ", oConn)
                oCmd.CommandType = CommandType.Text
                oConn.Open()

                Dim myReader As SqlDataReader = oCmd.ExecuteReader()
                While myReader.Read
                    If myReader.HasRows = True Then
                        If myReader("onBM").ToString = "0" Then
                            Return False
                        Else
                            Return True
                        End If
                    End If
                End While

                Return False
                oConn.Close()
            End Using
        End Using
    End Function

    Protected Sub tbxTesterNo_TextChanged(sender As Object, e As EventArgs) Handles tbxTesterNo.TextChanged
        Dim lotInfoQRCode As String = tbxTesterNo.Text
        If Me.IsPostBack Then
            If lotInfoQRCode.Length > 1 Then
                tbxTesterNo.Text = DecodeTesterNo(lotInfoQRCode)

                'BM UNIT
                'Using oConn As New SqlConnection(connStr)
                '    Using oCmd As New SqlCommand("SELECT a.BMTEUnit, a.BMTEUnitID FROM BMTEUnit a WHERE a.TETYpe = '" & tbxTesterType.Text & "' ", oConn)
                '        oCmd.CommandType = CommandType.Text
                '        oConn.Open()
                '        ddlBMUnitID.DataSource = oCmd.ExecuteReader()
                '        ddlBMUnitID.DataTextField = "BMTEUnit"
                '        ddlBMUnitID.DataValueField = "BMTEUnitID"
                '        ddlBMUnitID.DataBind()
                '        oConn.Close()
                '    End Using
                'End Using
                'ddlBMUnitID.Items.Insert(0, New ListItem("Select", "0"))

                'BM Point
                'Using oConn As New SqlConnection(connStr)
                '    Using oCmd As New SqlCommand("SELECT BMPointID, BMPoint FROM TEPoint WHERE Process='" & inProc & "' and TEType = '" & tbxTesterType.Text & "' ", oConn)
                '        oCmd.CommandType = CommandType.Text
                '        oConn.Open()
                '        ddlBMPointID.DataSource = oCmd.ExecuteReader()
                '        ddlBMPointID.DataTextField = "BMPoint"
                '        ddlBMPointID.DataValueField = "BMPointID"
                '        ddlBMPointID.DataBind()
                '        oConn.Close()
                '    End Using
                'End Using
                'ddlBMPointID.Items.Insert(0, New ListItem("Select", "0"))

                'Work Content
                'Using oConn As New SqlConnection(connStr)
                '    Using oCmd As New SqlCommand("SELECT BMWorkContentID, BMWorkContent FROM BMWorkContent WHERE Process='" & vProc & "' ", oConn)
                '        oCmd.CommandType = CommandType.Text
                '        oConn.Open()
                '        ddlBMWorkContentID.DataSource = oCmd.ExecuteReader()
                '        ddlBMWorkContentID.DataTextField = "BMWorkContent"
                '        ddlBMWorkContentID.DataValueField = "BMWorkContentID"
                '        ddlBMWorkContentID.DataBind()
                '        oConn.Close()
                '    End Using
                'End Using
                'ddlBMWorkContentID.Items.Insert(0, New ListItem("Select", "0"))

                'Prevention
                'Using oConn As New SqlConnection(connStr)
                '    Using oCmd As New SqlCommand("SELECT PREVMeasureID, PREVMeasure FROM PREVMeasure WHERE Process='" & inProc & "' ", oConn)
                '        oCmd.CommandType = CommandType.Text
                '        oConn.Open()
                '        ddlPrevMeasureID.DataSource = oCmd.ExecuteReader()
                '        ddlPrevMeasureID.DataTextField = "PREVMeasure"
                '        ddlPrevMeasureID.DataValueField = "PREVMeasureID"
                '        ddlPrevMeasureID.DataBind()
                '        oConn.Close()
                '    End Using
                'End Using
                'ddlPrevMeasureID.Items.Insert(0, New ListItem("Select", "0"))

            End If
        End If
    End Sub

    Function DecodeTesterNo(ByVal tqr As String) As String

        Try

            Dim no() As String
            Dim cleanee As String = Nothing
            Dim FTtesteno As String = Nothing

            no = tqr.ToUpper.Split(",")


            If no.Count = 1 Then

                If (no(0).ToUpper.Contains("OS")) Then
                    cleanee = no(0).ToUpper
                    FTtesteno = ""
                    tbxTesterNo.Text = FTtesteno & cleanee
                    tbxTesterType.Text = "OS9500"
                    'deleteans()
                End If
            Else
                If (no(1).ToUpper.Contains("HS") And no(1).ToUpper.Contains("TX")) Then
                    cleanee = no(1).ToUpper.Substring(2, no(1).Length - 2).Replace("TX", "")
                    FTtesteno = "ICT2011-"
                    tbxTesterNo.Text = FTtesteno & cleanee
                    tbxTesterType.Text = "ICT2011"
                    'deleteans()
                End If
                If (no(1).ToUpper.Contains("H") And no(1).ToUpper.Contains("TX") And no(1).ToUpper.Contains("HS") = False) Then
                    cleanee = no(1).ToUpper.Substring(1, no(1).Length - 1).Replace("TX", "")
                    FTtesteno = "ICT20HV-"
                    tbxTesterType.Text = "ICT20HV"
                    tbxTesterNo.Text = FTtesteno & cleanee
                    'deleteans()
                End If
                If (no(1).ToUpper.Contains("TX") And no(1).ToUpper.Contains("H") = False And no(1).ToUpper.ToUpper.Contains("HS") = False) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TX", "")
                    FTtesteno = "ICT20-"
                    tbxTesterType.Text = "ICT2000"
                    tbxTesterNo.Text = FTtesteno & cleanee
                    'deleteans()
                End If

                If (no(1).ToUpper.Contains("TW")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TW", "")
                    FTtesteno = "ICT80-"
                    tbxTesterType.Text = "ICT8000"
                    tbxTesterNo.Text = FTtesteno & cleanee
                    'deleteans()
                End If
                If (no(1).ToUpper.Contains("TN")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TN", "")
                    FTtesteno = "ICT18-"
                    tbxTesterType.Text = "ICT1800"
                    tbxTesterNo.Text = FTtesteno & cleanee
                    'deleteans()
                End If

                'Sample Barcode for OS
                'RNEZ-2T-0192, OSD147
                'RNEZ-2T-0032, OSD395

                If (no(1).ToUpper.Contains("OS")) Then
                    cleanee = no(1).ToUpper
                    FTtesteno = ""
                    tbxTesterNo.Text = FTtesteno & cleanee
                    tbxTesterType.Text = "OS9500"
                    'deleteans()
                End If

                ' * O L D  T E S T E R * '
                If (no(1).ToUpper.Contains("TK")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TK", "")
                    FTtesteno = "ICT17-"
                    tbxTesterType.Text = "ICT1700"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TZ")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TZ", "")
                    FTtesteno = "ICT71-"
                    tbxTesterType.Text = "ICT7100"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TS")) Then

                    If (no(1).ToUpper.Contains("SX")) Then
                        cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TSX", "")
                        FTtesteno = "RSX5000-"
                        tbxTesterType.Text = "RSX5000"
                        tbxTesterNo.Text = FTtesteno & cleanee
                        'deleteans()
                    Else

                        cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TS", "")
                        FTtesteno = "ICT9081-"
                        tbxTesterType.Text = "ICT9081"
                    End If


                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TR")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TR", "")
                    FTtesteno = "ICT9081-"
                    tbxTesterType.Text = "ICT9081"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("R") And no(1).ToUpper.Contains("TR")) Then
                    cleanee = no(1).ToUpper.Substring(1, no(1).Length - 1).Replace("TR", "")
                    FTtesteno = "ICT9081-"
                    tbxTesterType.Text = "ICT9081"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TI")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TI", "")
                    FTtesteno = "ICT2100-"
                    tbxTesterType.Text = "ICT2100"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TC")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TC", "")
                    FTtesteno = "ICT16-"
                    tbxTesterType.Text = "ICT1600"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TL")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TL", "")
                    FTtesteno = "ICT2103-"
                    tbxTesterType.Text = "ICT2103"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("RT")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("RT", "")
                    FTtesteno = "RTH23-"
                    tbxTesterType.Text = "RTH2300"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TA")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TA", "")
                    FTtesteno = "UIC5040-"
                    tbxTesterType.Text = "UIC5040"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TB")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TB", "")
                    FTtesteno = "UIC5030-"
                    tbxTesterType.Text = "UIC5030"
                    'oldTesterEnable()
                End If

                'Old Tester QR Code - 02/12/2021 -Migs
                If (no(1).ToUpper.Contains("TF")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TF", "")
                    FTtesteno = "A360/A300-"
                    tbxTesterType.Text = "A360/A300"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("NA")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("NA", "")
                    FTtesteno = "NVT2600-"
                    tbxTesterType.Text = "NVT2600"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TG")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TG", "")
                    FTtesteno = "T3347B-"
                    tbxTesterType.Text = "T3347B"
                    'oldTesterEnable()
                End If
                'Old Tester QR Code - 02/12/2021 -Migs

                'Diamond X tester - 09/13/2021 - Migs
                If (no(1).ToUpper.Contains("TDX")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TDX", "")
                    FTtesteno = "DMDX-"
                    tbxTesterType.Text = "DMDX"
                    'oldTesterEnable()
                End If
                'Diamond X tester - 09/13/2021 - Migs

                'MEMS TESTER
                If no(1).ToUpper.Contains("6.3") Then
                    tbxTesterNo.Text = "SPEA 6.3"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.3"
                End If
                If no(1).ToUpper.Contains("6.4") Then
                    tbxTesterNo.Text = "SPEA 6.4"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.4"
                End If
                If no(1).ToUpper.Contains("6.6") Then
                    tbxTesterNo.Text = "SPEA 6.6"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.6"
                End If
                If no(1).ToUpper.Contains("6.7") Then
                    tbxTesterNo.Text = "SPEA 6.7"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.7"

                End If
                If no(1).ToUpper.Contains("6.8") Then
                    tbxTesterNo.Text = "SPEA 6.8"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.8"
                End If
                If no(1).ToUpper.Contains("6.9") Then
                    tbxTesterNo.Text = "SPEA 6.9"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.9"
                End If
                If no(1).ToUpper.Contains("6.10") Then
                    tbxTesterNo.Text = "SPEA 6.10"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.10"
                End If
                If no(1).ToUpper.Contains("6.11") Then
                    tbxTesterNo.Text = "SPEA 6.11"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.11"
                End If
                If no(1).ToUpper.Contains("6.12") Then
                    tbxTesterNo.Text = "SPEA 6.12"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.12"
                End If
                If no(1).ToUpper.Contains("6.13") Then
                    tbxTesterNo.Text = "SPEA 6.13"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.13"
                End If
                If no(1).ToUpper.Contains("6.14") Then
                    tbxTesterNo.Text = "SPEA 6.14"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.14"
                End If
                If no(1).ToUpper.Contains("6.15") Then
                    tbxTesterNo.Text = "SPEA 6.15"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.15"
                End If
                If no(1).ToUpper.Contains("6.17") Then
                    tbxTesterNo.Text = "SPEA 6.17"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.17"
                End If
                If no(1).ToUpper.Contains("6.18") Then
                    tbxTesterNo.Text = "SPEA 6.18"
                    tbxTesterType.Text = "SPEA C600MX"
                    FTtesteno = "SPEA"
                    cleanee = "6.18"
                End If
                If no(1).ToUpper.Contains("10.1") Then
                    tbxTesterNo.Text = "SPEA 10.1"
                    tbxTesterType.Text = "SPEA DOT100"
                    FTtesteno = "SPEA"
                    cleanee = "10.1"
                End If
                If no(1).ToUpper.Contains("10.2") Then
                    tbxTesterNo.Text = "SPEA 10.2"
                    tbxTesterType.Text = "SPEA DOT100"
                    FTtesteno = "SPEA"
                    cleanee = "10.2"
                End If
                If no(1).ToUpper.Contains("10.3") Then
                    tbxTesterNo.Text = "SPEA 10.3"
                    tbxTesterType.Text = "SPEA DOT100"
                    FTtesteno = "SPEA"
                    cleanee = "10.3"
                End If


                If no(1).ToUpper.Contains("8.1") Then
                    tbxTesterNo.Text = "NX 8.1"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "8.1"
                End If
                If no(1).ToUpper.Contains("8.3") Then
                    tbxTesterNo.Text = "NX 8.3"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "8.3"
                End If
                If no(1).ToUpper.Contains("8.4") Then
                    tbxTesterNo.Text = "NX 8.4"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "8.4"
                End If
                If no(1).ToUpper.Contains("8.6") Then
                    tbxTesterNo.Text = "NX 8.6"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "8.6"
                End If
                If no(1).ToUpper.Contains("8.7") Then
                    tbxTesterNo.Text = "NX 8.7"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "8.7"
                End If
                If no(1).ToUpper.Contains("8.8") Then
                    tbxTesterNo.Text = "NX 8.8"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "8.8"
                End If
                If no(1).ToUpper.Contains("8.9") Then
                    tbxTesterNo.Text = "NX 8.9"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "8.9"
                End If
                If no(1).ToUpper.Contains("8.10") Then
                    tbxTesterNo.Text = "NX 8.10"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "8.10"
                End If
                If no(1).ToUpper.Contains("9.1") Then
                    tbxTesterNo.Text = "NX 9.1"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "9.1"
                End If
                If no(1).ToUpper.Contains("9.2") Then
                    tbxTesterNo.Text = "NX 9.2"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "9.2"
                End If
                If no(1).ToUpper.Contains("9.3") Then
                    tbxTesterNo.Text = "NX 9.3"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "9.3"
                End If
                If no(1).ToUpper.Contains("13.2") Then
                    tbxTesterNo.Text = "NX 13.2"
                    tbxTesterType.Text = "NI PXI 1065"
                    FTtesteno = "NX"
                    cleanee = "13.2"
                End If
                If no(1).ToUpper.Contains("1.7") Then
                    tbxTesterNo.Text = "1.7"
                    tbxTesterType.Text = "1 SERIES AUDIT"
                    FTtesteno = "1"
                    cleanee = ".7"
                End If
                If no(1).ToUpper.Contains("1.8") Then
                    tbxTesterNo.Text = "1.8"
                    tbxTesterType.Text = "1 SERIES AUDIT"
                    FTtesteno = "1"
                    cleanee = ".8"
                End If

            End If

            Return FTtesteno & cleanee.Trim

        Catch ex As Exception
            tbxTesterType.Text = ""
            Return ""
        End Try
    End Function

    Protected Sub btnOKTE1_Click(sender As Object, e As EventArgs) Handles btnOKTE1.Click
        tbxE1.Text = inAccountNo
    End Sub

    Protected Sub btnOKTE2_Click(sender As Object, e As EventArgs) Handles btnOKTE2.Click
        tbxE2.Text = inAccountNo
    End Sub

    Protected Sub btnOKTE3_Click(sender As Object, e As EventArgs) Handles btnOKTE3.Click
        tbxE3.Text = inAccountNo
    End Sub

    Protected Sub btnPreview_Click(sender As Object, e As EventArgs) Handles btnPreview.Click
        'ComponentInfo.SetLicense("FREE-LIMITED-KEY")
        'Using document As PdfDocument = PdfDocument.Load(Server.MapPath("~/Templates/Invoice-10365 (1).pdf"))
        '    Dim printName As String = Nothing
        '    document.Print(printName)
        'End Using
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

    Private Sub btnEndRepair_Click(sender As Object, e As EventArgs) Handles btnEndRepair.Click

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

    Private Sub btnSave_Click(sender As Object, e As EventArgs) Handles btnSave.Click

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

    Protected Sub btnOKTE5_Click(sender As Object, e As EventArgs) Handles btnOKTE5.Click
        tbxE5.Text = inAccountNo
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

    Private Sub WorkDetailsButtonEnable()
        'clockin1.Enabled = IIf(tbx1DateEnd.Text = "" And tbxDate1End.Text = "", True, False)
        'clockin2.Enabled = IIf(tbx2DateEnd.Text = "" And tbxDate2End.Text = "", True, False)
        'clockin3.Enabled = IIf(tbx3DateEnd.Text = "" And tbxDate3End.Text = "", True, False)
        'clockin4.Enabled = IIf(tbx4DateEnd.Text = "" And tbxDate4End.Text = "", True, False)
        'clockin5.Enabled = IIf(tbx5DateEnd.Text = "" And tbxDate5End.Text = "", True, False)
        'clockin6.Enabled = IIf(tbx6DateEnd.Text = "" And tbxDate6End.Text = "", True, False)
        'clockin7.Enabled = IIf(tbx7DateEnd.Text = "" And tbxDate7End.Text = "", True, False)
        'clockin8.Enabled = IIf(tbx8DateEnd.Text = "" And tbxDate8End.Text = "", True, False)
        'clockin9.Enabled = IIf(tbx9DateEnd.Text = "" And tbxDate9End.Text = "", True, False)
        'clockin10.Enabled = IIf(tbx10DateEnd.Text = "" And tbxDate10End.Text = "", True, False)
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


    Private Function CheckDatetimeSave(ByRef DateText As TextBox, ByRef TimeText As TextBox, tbxWD As String) As String

        Dim StDateTime1 As String
        If tbxWD = "" Then
            StDateTime1 = ""
            DateText.Text = ""
            TimeText.Text = ""
            DateText.Enabled = False
            TimeText.Enabled = False
        Else
            StDateTime1 = DateText.Text + " " + TimeText.Text
            DateText.Enabled = True
            TimeText.Enabled = True
        End If

        Return StDateTime1

    End Function


    Private Function rfvenable(ByRef DateText As TextBox, tbxWD As String) As String

        Dim retval As String
        If tbxWD <> "" Then
            If DateText.Text <> "" Then
                retval = "1"
            Else
                retval = ""
            End If
        Else
            retval = "1"
        End If

        Return retval

    End Function


    Private Sub Datetimeload(ByRef DateText As TextBox, ByRef TimeText As TextBox, WDate1 As String)

        If WDate1 <> "" Then
            Dim Startdt1 As Date = GetDate(WDate1)
            Dim Starttm1 As DateTime = GetTime(WDate1)

            If Startdt1.ToString() <> "1/1/1900 12:00:00 AM" Then
                DateText.Text = Startdt1.ToString("yyyy-MM-dd")
            Else
                DateText.Text = ""
            End If

            'If Starttm1.ToString() <> "1/1/0001 12:00:00 AM" Then
            TimeText.Text = Starttm1.ToString("HH:mm")
            'Else
            'TimeText.Text = ""
            'End If

        Else
        End If

    End Sub

    Private Sub DateTimeEnable()

        If Me.tbxWD1.Text = "" Then
            Me.tbxWDate1.Enabled = False
            Me.tbxTime1.Enabled = False
            Me.tbxDate1End.Enabled = False
            Me.tbxTime1End.Enabled = False
        Else
            Me.tbxWDate1.Enabled = True
            Me.tbxTime1.Enabled = True
            Me.tbxDate1End.Enabled = True
            Me.tbxTime1End.Enabled = True
        End If

        If Me.tbxWD2.Text = "" Then
            Me.tbxWDate2.Enabled = False
            Me.tbxTime2.Enabled = False
            Me.tbxDate2End.Enabled = False
            Me.tbxTime2End.Enabled = False
        Else
            Me.tbxWDate2.Enabled = True
            Me.tbxTime2.Enabled = True
            Me.tbxDate2End.Enabled = True
            Me.tbxTime2End.Enabled = True
        End If

        If Me.tbxWD3.Text = "" Then
            Me.tbxWDate3.Enabled = False
            Me.tbxTime3.Enabled = False
            Me.tbxDate3End.Enabled = False
            Me.tbxTime3End.Enabled = False
        Else
            Me.tbxWDate3.Enabled = True
            Me.tbxTime3.Enabled = True
            Me.tbxDate3End.Enabled = True
            Me.tbxTime3End.Enabled = True
        End If

        If Me.tbxWD4.Text = "" Then
            Me.tbxWDate4.Enabled = False
            Me.tbxTime4.Enabled = False
            Me.tbxDate4End.Enabled = False
            Me.tbxTime4End.Enabled = False
        Else
            Me.tbxWDate4.Enabled = True
            Me.tbxTime4.Enabled = True
            Me.tbxDate4End.Enabled = True
            Me.tbxTime4End.Enabled = True
        End If

        If Me.tbxWD5.Text = "" Then
            Me.tbxWDate5.Enabled = False
            Me.tbxTime5.Enabled = False
            Me.tbxDate5End.Enabled = False
            Me.tbxTime5End.Enabled = False
        Else
            Me.tbxWDate5.Enabled = True
            Me.tbxTime5.Enabled = True
            Me.tbxDate5End.Enabled = True
            Me.tbxTime5End.Enabled = True
        End If

        If Me.tbxWD6.Text = "" Then
            Me.tbxWDate6.Enabled = False
            Me.tbxTime6.Enabled = False
            Me.tbxDate6End.Enabled = False
            Me.tbxTime6End.Enabled = False
        Else
            Me.tbxWDate6.Enabled = True
            Me.tbxTime6.Enabled = True
            Me.tbxDate6End.Enabled = True
            Me.tbxTime6End.Enabled = True
        End If

        If Me.tbxWD7.Text = "" Then
            Me.tbxWDate7.Enabled = False
            Me.tbxTime7.Enabled = False
            Me.tbxDate7End.Enabled = False
            Me.tbxTime7End.Enabled = False
        Else
            Me.tbxWDate7.Enabled = True
            Me.tbxTime7.Enabled = True
            Me.tbxDate7End.Enabled = True
            Me.tbxTime7End.Enabled = True
        End If

        If Me.tbxWD8.Text = "" Then
            Me.tbxWDate8.Enabled = False
            Me.tbxTime8.Enabled = False
            Me.tbxDate8End.Enabled = False
            Me.tbxTime8End.Enabled = False
        Else
            Me.tbxWDate8.Enabled = True
            Me.tbxTime8.Enabled = True
            Me.tbxDate8End.Enabled = True
            Me.tbxTime8End.Enabled = True
        End If

        If Me.tbxWD9.Text = "" Then
            Me.tbxWDate9.Enabled = False
            Me.tbxTime9.Enabled = False
            Me.tbxDate9End.Enabled = False
            Me.tbxTime9End.Enabled = False
        Else
            Me.tbxWDate9.Enabled = True
            Me.tbxTime9.Enabled = True
            Me.tbxDate9End.Enabled = True
            Me.tbxTime9End.Enabled = True
        End If

        If Me.tbxWD10.Text = "" Then
            Me.tbxWDate10.Enabled = False
            Me.tbxTime10.Enabled = False
            Me.tbxDate10End.Enabled = False
            Me.tbxTime10End.Enabled = False
        Else
            Me.tbxWDate10.Enabled = True
            Me.tbxTime10.Enabled = True
            Me.tbxDate10End.Enabled = True
            Me.tbxTime10End.Enabled = True
        End If

    End Sub

    Protected Sub tbxWDate1_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate1.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime1_TextChanged(sender As Object, e As EventArgs) Handles tbxTime1.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxDate1End_TextChanged(sender As Object, e As EventArgs) Handles tbxDate1End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime1End_TextChanged(sender As Object, e As EventArgs) Handles tbxTime1End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxWDate2_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate2.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime2_TextChanged(sender As Object, e As EventArgs) Handles tbxTime2.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxDate2End_TextChanged(sender As Object, e As EventArgs) Handles tbxDate2End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime2End_TextChanged(sender As Object, e As EventArgs) Handles tbxTime2End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxWDate3_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate3.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime3_TextChanged(sender As Object, e As EventArgs) Handles tbxTime3.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxDate3End_TextChanged(sender As Object, e As EventArgs) Handles tbxDate3End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime3End_TextChanged(sender As Object, e As EventArgs) Handles tbxTime3End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxWDate4_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate4.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime4_TextChanged(sender As Object, e As EventArgs) Handles tbxTime4.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxDate4End_TextChanged(sender As Object, e As EventArgs) Handles tbxDate4End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime4End_TextChanged(sender As Object, e As EventArgs) Handles tbxTime4End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxWDate5_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate5.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime5_TextChanged(sender As Object, e As EventArgs) Handles tbxTime5.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxDate5End_TextChanged(sender As Object, e As EventArgs) Handles tbxDate5End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime5End_TextChanged(sender As Object, e As EventArgs) Handles tbxTime5End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxWDate6_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate6.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime6_TextChanged(sender As Object, e As EventArgs) Handles tbxTime6.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxDate6End_TextChanged(sender As Object, e As EventArgs) Handles tbxDate6End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime6End_TextChanged(sender As Object, e As EventArgs) Handles tbxTime6End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxWDate7_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate7.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime7_TextChanged(sender As Object, e As EventArgs) Handles tbxTime7.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxDate7End_TextChanged(sender As Object, e As EventArgs) Handles tbxDate7End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime7End_TextChanged(sender As Object, e As EventArgs) Handles tbxTime7End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxWDate8_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate8.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime8_TextChanged(sender As Object, e As EventArgs) Handles tbxTime8.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxDate8End_TextChanged(sender As Object, e As EventArgs) Handles tbxDate8End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime8End_TextChanged(sender As Object, e As EventArgs) Handles tbxTime8End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxWDate9_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate9.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime9_TextChanged(sender As Object, e As EventArgs) Handles tbxTime9.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxDate9End_TextChanged(sender As Object, e As EventArgs) Handles tbxDate9End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime9End_TextChanged(sender As Object, e As EventArgs) Handles tbxTime9End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxWDate10_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate10.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime10_TextChanged(sender As Object, e As EventArgs) Handles tbxTime10.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxDate10End_TextChanged(sender As Object, e As EventArgs) Handles tbxDate10End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Protected Sub tbxTime10End_TextChanged(sender As Object, e As EventArgs) Handles tbxTime10End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    Function ScanTesterMC(ByVal tqr As String) As String

        Try

            Dim no() As String
            Dim cleanee As String = Nothing
            Dim FTtesteno As String = Nothing

            no = tqr.ToUpper.Split(",")

            If no.Count = 1 Then


                If (no(0).ToUpper.Contains("OS")) Then
                    cleanee = no(0).ToUpper
                    FTtesteno = ""
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                    'deleteans()
                End If
            Else

                If (no(1).ToUpper.Contains("HS") And no(1).ToUpper.Contains("TX")) Then
                    cleanee = no(1).ToUpper.Substring(2, no(1).Length - 2).Replace("TX", "")
                    FTtesteno = "ICT2011-"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                    'deleteans()
                End If
                If (no(1).ToUpper.Contains("H") And no(1).ToUpper.Contains("TX") And no(1).ToUpper.Contains("HS") = False) Then
                    cleanee = no(1).ToUpper.Substring(1, no(1).Length - 1).Replace("TX", "")
                    FTtesteno = "ICT20HV-"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                    'deleteans()
                End If
                If (no(1).ToUpper.Contains("TX") And no(1).ToUpper.Contains("H") = False And no(1).ToUpper.ToUpper.Contains("HS") = False) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TX", "")
                    FTtesteno = "ICT20-"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                    'deleteans()
                End If
                'If (no(1).ToUpper.Contains("TSX")) Then
                '    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TSX", "")
                '    FTtesteno = "RSX5000-"
                '    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                '    'deleteans()
                'End If

                If (no(1).ToUpper.Contains("TS")) Then

                    If (no(1).ToUpper.Contains("SX")) Then
                        cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TSX", "")
                        FTtesteno = "RSX5000-"
                        txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                        'deleteans()
                    Else
                        cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TS", "")
                        FTtesteno = "ICT9081-"
                        txtGLtoTEIQRValid.Text = "ICT9081"
                    End If


                    'oldTesterEnable()
                End If


                If (no(1).ToUpper.Contains("TW")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TW", "")
                    FTtesteno = "ICT80-"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                    'deleteans()
                End If
                If (no(1).ToUpper.Contains("TN")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TN", "")
                    FTtesteno = "ICT18-"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                    'deleteans()
                End If

                'Sample Barcode for OS
                'RNEZ-2T-0192, OSD147
                'RNEZ-2T-0032, OSD395

                If (no(1).ToUpper.Contains("OS")) Then
                    cleanee = no(1).ToUpper
                    FTtesteno = ""
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                    'deleteans()
                End If

                ' * O L D  T E S T E R * '
                If (no(1).ToUpper.Contains("TK")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TK", "")
                    FTtesteno = "ICT17-"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TZ")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TZ", "")
                    FTtesteno = "ICT71-"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TR")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TR", "")
                    FTtesteno = "ICT9081-"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("R") And no(1).ToUpper.Contains("TR")) Then
                    cleanee = no(1).ToUpper.Substring(1, no(1).Length - 1).Replace("TR", "")
                    FTtesteno = "ICT9081-"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TI")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TI", "")
                    FTtesteno = "ICT2100-"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TC")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TC", "")
                    FTtesteno = "ICT16-"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TL")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TL", "")
                    FTtesteno = "ICT2103-"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("RT")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("RT", "")
                    FTtesteno = "RTH23-"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TA")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TA", "")
                    FTtesteno = "UIC5040-"
                    'oldTesterEnable()
                End If
                If (no(1).ToUpper.Contains("TB")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TB", "")
                    FTtesteno = "UIC5030-"
                    'oldTesterEnable()
                End If
                'Diamond X tester - 09/13/2021 - Migs
                If (no(1).ToUpper.Contains("TDX")) Then
                    cleanee = no(1).ToUpper.Substring(0, no(1).Length).Replace("TDX", "")
                    FTtesteno = "DMDX-"
                End If
                'Diamond X tester - 09/13/2021 - Migs

                '''''''''''''''''''''''''''''''''''''---------------------------------------------------------
                If no(1).ToUpper.Contains("6.3") Then

                    FTtesteno = "SPEA " & " "
                    cleanee = "6.3"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.4") Then

                    FTtesteno = "SPEA"
                    cleanee = "6.4"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.6") Then

                    FTtesteno = "SPEA"
                    cleanee = "6.6"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.7") Then

                    FTtesteno = "SPEA"
                    cleanee = "6.7"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.8") Then

                    FTtesteno = "SPEA"
                    cleanee = "6.8"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.9") Then

                    FTtesteno = "SPEA"
                    cleanee = "6.9"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.10") Then

                    FTtesteno = "SPEA"
                    cleanee = "6.10"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.11") Then

                    FTtesteno = "SPEA" & " "
                    cleanee = "6.11"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.12") Then

                    FTtesteno = "SPEA" & " "
                    cleanee = "6.12"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.13") Then

                    FTtesteno = "SPEA" & " "
                    cleanee = "6.13"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.14") Then

                    FTtesteno = "SPEA" & " "
                    cleanee = "6.14"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.15") Then

                    FTtesteno = "SPEA" & " "
                    cleanee = "6.15"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.17") Then
                    FTtesteno = "SPEA" & " "
                    cleanee = "6.17"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("6.18") Then

                    FTtesteno = "SPEA" & " "
                    cleanee = "6.18"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("10.1") Then

                    FTtesteno = "SPEA" & " "
                    cleanee = "10.1"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("10.2") Then

                    FTtesteno = "SPEA" & " "
                    cleanee = "10.2"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("10.3") Then

                    FTtesteno = "SPEA" & " "
                    cleanee = "10.3"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If


                If no(1).ToUpper.Contains("8.1") Then

                    FTtesteno = "NX" & " "
                    cleanee = "8.1"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("8.3") Then

                    FTtesteno = "NX" & " "
                    cleanee = "8.3"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("8.4") Then

                    FTtesteno = "NX" & " "
                    cleanee = "8.4"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("8.6") Then

                    FTtesteno = "NX" & " "
                    cleanee = "8.6"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("8.7") Then

                    FTtesteno = "NX" & " "
                    cleanee = "8.7"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("8.8") Then

                    FTtesteno = "NX" & " "
                    cleanee = "8.8"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("8.9") Then

                    FTtesteno = "NX" & " "
                    cleanee = "8.9"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("8.10") Then

                    FTtesteno = "NX" & " "
                    cleanee = "8.10"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("9.1") Then

                    FTtesteno = "NX" & " "
                    cleanee = "9.1"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("9.2") Then

                    FTtesteno = "NX" & " "
                    cleanee = "9.2"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("9.3") Then

                    FTtesteno = "NX" & " "
                    cleanee = "9.3"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("13.2") Then

                    FTtesteno = "NX" & " "
                    cleanee = "13.2"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("1.7") Then

                    FTtesteno = "1" & " "
                    cleanee = ".7"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If
                If no(1).ToUpper.Contains("1.8") Then

                    FTtesteno = "1" & " "
                    cleanee = ".8"
                    txtGLtoTEIQRValid.Text = FTtesteno & cleanee
                End If




            End If



            Return FTtesteno & cleanee.Trim

        Catch ex As Exception
            Return ""
        End Try
    End Function

    Protected Sub txtGLtoTEIQRValid_TextChanged(sender As Object, e As EventArgs) Handles txtGLtoTEIQRValid.TextChanged

        Dim MachineQRCode As String = Me.txtGLtoTEIQRValid.Text

        If Me.IsPostBack Then

            If MachineQRCode.Length > 1 Then
                txtGLtoTEIQRValid.Text = ScanTesterMC(MachineQRCode)
            End If

        End If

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

    Protected Sub tbxQProd2_SelectedIndexChanged(sender As Object, e As EventArgs) Handles tbxQProd2.SelectedIndexChanged, tbxQProd3.SelectedIndexChanged, tbxQProd5.SelectedIndexChanged, tbxQProd7.SelectedIndexChanged, tbxQProd6.SelectedIndexChanged, tbxQProd9.SelectedIndexChanged, tbxQProd11.SelectedIndexChanged, tbxQProd12.SelectedIndexChanged
        ddGLJudgment.Attributes.Add("AutoPostback", "true")
    End Sub
    Dim PDFFileName As String
    Private Sub GetExcelFiles()
        Dim dt As New DataTable

        dt.Columns.Add("ID")
        dt.Columns.Add("Path")
        dt.Columns.Add("FileName")

        Dim FIles() As String
        FIles = Directory.GetFiles(Server.MapPath("~/Templates/PMCheckSheet/"), "*.xlsx")

        For i = 0 To FIles.Count - 1
            Dim GetFileName = New IO.FileInfo(FIles(i))
            dt.Rows.Add(i, GetFileName.ToString, Path.GetFileName(FIles(i)).ToString)
        Next

        GridView7.DataSource = dt
        GridView7.DataBind()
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


    Protected Sub GridView7_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView7.RowCommand

        Dim rowIndex() As String
        If e.CommandName = "ViewSheet" Then
            rowIndex = e.CommandArgument.ToString.Split("|")

            Response.Clear()
            Response.Buffer = True
            Response.AddHeader("Content-Disposition", "attachment; filename=" + rowIndex(1))
            Response.ContentType = "application/ms-excel"
            Response.WriteFile(rowIndex(0))
            Response.End()

        End If
    End Sub


    Protected Sub btnSaveComment_Click(sender As Object, e As EventArgs) Handles btnSaveComment.Click
        Using oConn As New SqlConnection(Me.connStr)
            Using oCmd As New SqlCommand("spTESaveComment", oConn)
                oCmd.CommandType = CommandType.StoredProcedure


                oCmd.Parameters.AddWithValue("bmID", Me.lblbmID.Text)
                oCmd.Parameters.AddWithValue("SectionRemarks", tbxSectRemarks.Text)
                oCmd.Parameters.AddWithValue("SectionCommentDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("SectionCommentBy", Me.inAccountNo)
                oCmd.Parameters.AddWithValue("DeptManRemarks", tbxDeptManager.Text)
                oCmd.Parameters.AddWithValue("DeptCommentDate", DateTime.Now)
                oCmd.Parameters.AddWithValue("DeptCommentBy", Me.inAccountNo)

                oConn.Open()
                oCmd.ExecuteNonQuery()
                oConn.Close()

            End Using

            Response.Redirect("~/TEDashBoard.aspx")

        End Using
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