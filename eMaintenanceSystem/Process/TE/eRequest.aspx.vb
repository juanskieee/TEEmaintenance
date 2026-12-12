
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE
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
        Me.lblFTADisk.Text = "A-Disk Used? / System Version Check"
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
        Me.lblFTADisk.Text = "A-Disk Used? / System Version Check"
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

    Protected Sub btnPMEndRepair_Click(sender As Object, e As EventArgs) Handles btnPMEndRepair.Click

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

    Private Sub LoadBMList(TENo As String)
        Dim SqlDataSource1_BMList As New SqlDataSource()
        Dim _BMStatusID As String = "1"

        SqlDataSource1_BMList.ID = "SqlDataSource1_BMList"
        Me.Page.Controls.Add(SqlDataSource1_BMList)
        SqlDataSource1_BMList.ConnectionString = Me.connStr


        SqlDataSource1_BMList.SelectCommand = "SELECT * FROM gridTEMachineHistory_Ver2 WHERE Mcno='" + TENo + "'  ORDER BY TimeofRequest DESC"


        GridView1.DataSource = SqlDataSource1_BMList
        GridView1.DataBind()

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
        If (lblBMStatusID.Text = "3") Then
            Dim BMEvidenceID As Integer = Convert.ToInt32(GridView2.DataKeys(e.RowIndex).Values(0))
            Using oConn As New SqlConnection(Me.connStr)
                Dim strSQL As String = "DELETE FROM TEBMEvidenceMaking WHERE BMEvidenceID='" & BMEvidenceID & "' AND Condition='BEFORE'"
                Using oCmd As New SqlCommand(strSQL, oConn)

                    'oCmd.Parameters.AddWithValue("@BMEvidenceID", BMEvidenceID)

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
        If (lblBMStatusID.Text = "3") Then
            Dim BMEvidenceID As Integer = Convert.ToInt32(GridView6.DataKeys(e.RowIndex).Values(0))
            Using oConn As New SqlConnection(Me.connStr)
                Dim strSQL As String = "DELETE FROM TEBMEvidenceMaking WHERE BMEvidenceID='" & BMEvidenceID & "' AND Condition='AFTER' "
                Using oCmd As New SqlCommand(strSQL, oConn)

                    'oCmd.Parameters.AddWithValue("@BMEvidenceID", BMEvidenceID)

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

    Protected Sub GridView2_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView2.RowCommand

        If (e.CommandName = "ZoomImage") Then
            mdlImageEM.ImageUrl = e.CommandArgument.ToString()
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "Pop", "ShowFull();", True)

            'check on error on deleting teleko image in the gridview2 lower table rev 10/23/2020
        Else

            Dim ass As String = e.CommandArgument.ToString
            Dim BMEvidenceID As Integer = Convert.ToInt32(e.CommandArgument)
            Dim SqlDataSource1 As New SqlDataSource()

            SqlDataSource1.ID = "SqlDataSource1"
            SqlDataSource1.ConnectionString = Me.connStr
            SqlDataSource1.SelectCommand = "SELECT * FROM viewTEEMaking WHERE BMEvidenceID='" & BMEvidenceID.ToString() & "' AND Condition='BEFORE'"

            Dim dv As DataView = DirectCast(SqlDataSource1.Select(DataSourceSelectArguments.Empty), DataView)
            For Each drv As DataRowView In dv
                'DETAILS OF REQUEST
                tbxBMEvidence_Title.Text = drv("BMEvidence_Title").ToString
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

    Protected Sub GridView6_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView6.RowCommand

        If (e.CommandName = "ZoomImage") Then
            mdlImageEM.ImageUrl = e.CommandArgument.ToString()
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "Pop", "ShowFull();", True)

            'check on error on deleting teleko image in the gridview2 lower table rev 10/23/2020
        Else

            Dim ass As String = e.CommandArgument.ToString
            Dim BMEvidenceID As Integer = Convert.ToInt32(e.CommandArgument)
            Dim SqlDataSource1 As New SqlDataSource()

            SqlDataSource1.ID = "SqlDataSource1"
            SqlDataSource1.ConnectionString = Me.connStr
            SqlDataSource1.SelectCommand = "SELECT * FROM viewTEEMaking WHERE BMEvidenceID='" & BMEvidenceID.ToString() & "' AND Condition='AFTER'"

            Dim dv As DataView = DirectCast(SqlDataSource1.Select(DataSourceSelectArguments.Empty), DataView)
            For Each drv As DataRowView In dv
                'DETAILS OF REQUEST
                tbxBMEvidence_Title_After.Text = drv("BMEvidence_Title").ToString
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


    Protected Sub btnExportMHExcel_Click(sender As Object, e As EventArgs) Handles btnExportMHExcel.Click
        If GridView1.Rows.Count > 0 Then
            Try
                'GridView1.Columns(0).Visible = False
                'Response.ClearContent()
                'Response.Buffer = True
                'Response.AddHeader("content-disposition", String.Format("attachment; filename={0}", "MachineHistory.xls"))
                'Response.ContentEncoding = Encoding.UTF8
                'Response.ContentType = "application/ms-excel"
                'Dim sw As New StringWriter()
                'Dim htw As New HtmlTextWriter(sw)
                'GridView1.RenderControl(htw)
                'Response.Write(sw.ToString())
                'Response.[End]()
                Dim dt = New DataTable()
                Using oConn As New SqlConnection(connStr)
                    Using oCmd As New SqlCommand("SELECT * FROM gridTEMachineHistory_ver2 WHERE MCNo='" + ddlMCNo.SelectedItem.Text + "'  ORDER BY TimeofRequest DESC", oConn)
                        Using sda As New SqlDataAdapter()
                            sda.SelectCommand = oCmd
                            sda.Fill(dt)
                        End Using
                    End Using
                    oConn.Close()
                End Using
                '

                Dim csv As String = String.Empty
                Dim notIncludedCOl As Integer = 4
                Dim iCtr As Integer = 0
                For Each column As DataColumn In dt.Columns
                    'Add the Header row for CSV file.
                    If iCtr < (dt.Columns.Count - notIncludedCOl) Then
                        csv += column.ColumnName + ","c
                    End If

                    iCtr += 1
                Next

                'Add new line.
                csv += vbCr & vbLf

                For Each row As DataRow In dt.Rows
                    Dim aCtr As Integer = 0
                    For Each column As DataColumn In dt.Columns
                        'Add the Data rows.
                        If aCtr < (dt.Columns.Count - notIncludedCOl) Then
                            csv += row(column.ColumnName).ToString().Replace(",", ";").Replace(Environment.NewLine, " ") + ","c
                        End If
                        aCtr += 1
                    Next

                    'Add new line.
                    csv += vbCr & vbLf

                Next

                'Download the CSV file.
                Response.Clear()
                Response.Buffer = True
                Response.AddHeader("content-disposition", "attachment;filename=" & ddlMCNo.SelectedItem.Text & "_History.csv")
                Response.Charset = ""
                Response.ContentType = "application/text"
                Response.Output.Write(csv)
                Response.Flush()
                Response.End()

            Catch ex As Exception
            Finally
                GridView1.Columns(0).Visible = True
            End Try
        End If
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
        GridView1.PageIndex = e.NewPageIndex
        Me.LoadBMList(Me.tbxTesterNo.Text)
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

    Protected Sub ddlCPUtest_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlCPUtest.SelectedIndexChanged
        If Me.ddlCPUtest.SelectedIndex = 3 Then
            Me.tbxTestSN.Enabled = False
            Me.tbxTestSN.Text = ""
        ElseIf Me.ddlCPUtest.SelectedIndex = 2 Then
            Me.tbxTestSN.Enabled = True
            Me.tbxTestSN.Text = ""
        ElseIf Me.ddlCPUtest.SelectedIndex = 1 Then
            Me.tbxTestSN.Enabled = False
            Me.tbxTestSN.Text = ""
        Else
            Me.tbxTestSN.Enabled = False
        End If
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