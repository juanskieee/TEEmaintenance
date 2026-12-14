
Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq
Imports eMaintenanceViewer.ViewerData
Imports GemBox.Pdf
Imports System.Drawing

Partial Public Class eRequest_TE

    Private Function GetDate(WDDate As String) As String
        If String.IsNullOrEmpty(WDDate) Then
            Return String.Empty
        End If

        Dim separatorIndex As Integer = WDDate.IndexOf(" "c)
        If separatorIndex < 0 Then
            Return WDDate
        End If

        Return WDDate.Substring(0, separatorIndex)
    End Function

    Private Function GetTime(WDTime As String) As String
        If String.IsNullOrEmpty(WDTime) Then
            Return String.Empty
        End If

        Dim separatorIndex As Integer = WDTime.IndexOf(" "c)
        If separatorIndex < 0 Then
            Return String.Empty
        End If

        Return WDTime.Substring(separatorIndex)
    End Function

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
            Dim Startdt1 As DateTime
            Dim Starttm1 As DateTime

            If DateTime.TryParse(GetDate(WDate1), Startdt1) AndAlso Startdt1 <> New DateTime(1900, 1, 1) Then
                DateText.Text = Startdt1.ToString("yyyy-MM-dd")
            Else
                DateText.Text = ""
            End If

            If DateTime.TryParse(GetTime(WDate1), Starttm1) Then
                TimeText.Text = Starttm1.ToString("HH:mm")
            Else
                TimeText.Text = ""
            End If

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
End Class
