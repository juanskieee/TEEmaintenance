
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE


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
End Class
