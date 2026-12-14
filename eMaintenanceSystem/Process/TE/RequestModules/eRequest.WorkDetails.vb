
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

    Protected Sub WorkDateTime_TextChanged(sender As Object, e As EventArgs) Handles tbxWDate1.TextChanged, tbxTime1.TextChanged, tbxDate1End.TextChanged, tbxTime1End.TextChanged,
        tbxWDate2.TextChanged, tbxTime2.TextChanged, tbxDate2End.TextChanged, tbxTime2End.TextChanged,
        tbxWDate3.TextChanged, tbxTime3.TextChanged, tbxDate3End.TextChanged, tbxTime3End.TextChanged,
        tbxWDate4.TextChanged, tbxTime4.TextChanged, tbxDate4End.TextChanged, tbxTime4End.TextChanged,
        tbxWDate5.TextChanged, tbxTime5.TextChanged, tbxDate5End.TextChanged, tbxTime5End.TextChanged,
        tbxWDate6.TextChanged, tbxTime6.TextChanged, tbxDate6End.TextChanged, tbxTime6End.TextChanged,
        tbxWDate7.TextChanged, tbxTime7.TextChanged, tbxDate7End.TextChanged, tbxTime7End.TextChanged,
        tbxWDate8.TextChanged, tbxTime8.TextChanged, tbxDate8End.TextChanged, tbxTime8End.TextChanged,
        tbxWDate9.TextChanged, tbxTime9.TextChanged, tbxDate9End.TextChanged, tbxTime9End.TextChanged,
        tbxWDate10.TextChanged, tbxTime10.TextChanged, tbxDate10End.TextChanged, tbxTime10End.TextChanged
        UpdateRFVStatus()
        DateTimeEnable()
    End Sub

    ' ReplacedParts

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
End Class
