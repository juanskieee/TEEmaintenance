
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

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
End Class
