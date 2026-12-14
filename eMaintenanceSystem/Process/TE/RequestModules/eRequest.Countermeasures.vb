
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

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
End Class
