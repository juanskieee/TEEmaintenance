Imports System.Data.SqlClient
Imports System.IO
Imports GemBox.Spreadsheet
Imports Newtonsoft.Json.Linq

Public Class configTargetActionLine
    Inherits System.Web.UI.Page
    Dim connStr = ConfigurationManager.ConnectionStrings("connStr_Default").ConnectionString
    Dim oConn As SqlConnection
    Dim oCmd As SqlCommand

    Dim inRole As String = String.Empty
    Dim inProc As String = String.Empty
    Dim inLoc As String = String.Empty
    Dim inAccountNo As String = String.Empty

    Public arrReportType() As String
    Public arrFiscalYear() As String

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Me.Page.User.Identity.IsAuthenticated = False Then Response.Redirect("~/Process/Account/Login.aspx")

        If Me.Page.User.Identity.IsAuthenticated Then
            Dim _ID As FormsIdentity = User.Identity
            Dim _Ticket As FormsAuthenticationTicket = _ID.Ticket
            Dim joUserData As JObject = JObject.Parse(_Ticket.UserData)

            Me.inRole = joUserData("Position")
            Me.inProc = joUserData("Process")
            Me.inLoc = joUserData("Location")
            Me.inAccountNo = joUserData("AccountNo")

            'userData_Position.Text = Me.inRole
            'userData_Process.Text = Me.inProc
            'userData_Location.Text = Me.inLoc
        End If


        If Not IsPostBack Then Me.LoadSettings()


    End Sub

    Private Sub LoadSettings()
        Dim arrTA() As String = {"Target", "Action"}
        arrReportType = {"MTTR", "WT", "LBM", "RBM", "QBM", "CP", "QTYBM", "AKAPEN", "4M"}
        arrFiscalYear = {"2017", "2018", "2019", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}

        Dim oConn As New SqlConnection

        oConn = New SqlConnection(Me.connStr)
        oConn.Open()

        For Each RType As String In arrReportType
            For Each TA As String In arrTA
                Dim LSNane As String = TA
                If TA = "Action" Then
                    LSNane = "Action Line"
                End If

                Dim sqlStr As String = "SELECT LSValue1 FROM LookupSettings WHERE LSName='" & LSNane.ToUpper & "' AND LSType='REPORTS' AND LSProcess='" & inProc & "' AND LSLocation='GENERAL' AND LSOption2='" & RType & "'"

                Dim _DC As New SqlCommand(sqlStr, oConn)
                Dim _DR As SqlDataReader = (_DC.ExecuteReader)

                Dim ctr As Integer = 0
                Do While _DR.Read
                    Dim myTBox As TextBox = CType(pnlInfo.FindControl(TA & RType & ctr), TextBox)
                    myTBox.Text = _DR("LSValue1").ToString

                    ctr += 1
                Loop
                _DR.Close()
            Next
        Next

        oConn.Close()

    End Sub

    Protected Sub GridView2_RowEditing(sender As Object, e As GridViewEditEventArgs)

    End Sub

    Protected Sub btnSaveData_Click(sender As Object, e As EventArgs)
        Dim arrTA() As String = {"Target", "Action"}
        arrReportType = {"MTTR", "WT", "LBM", "RBM", "QBM", "CP", "QTYBM", "AKAPEN", "4M"}
        arrFiscalYear = {"2017", "2018", "2019", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC", "JAN", "FEB", "MAR"}

        For Each rType As String In arrReportType
            Dim ctr As Integer = 0
            For Each FYear As String In arrFiscalYear
                For Each TA As String In arrTA
                    Dim LSNane As String = TA
                    If TA = "Action" Then
                        LSNane = "Action Line"
                    End If

                    Dim myTBox As TextBox = CType(pnlInfo.FindControl(TA & rType & ctr), TextBox)

                    Dim sqlUpdate As String = "UPDATE LookupSettings SET LSValue1='" & myTBox.Text & "' WHERE LSName='" & LSNane.ToUpper & "' AND LSType='REPORTS' AND LSProcess='" & inProc & "' AND LSLocation='GENERAL' AND LSOption1='" & FYear & "' AND LSOption2='" & rType & "'"
                    Using oConn As New SqlConnection(Me.connStr)
                        Using oCmd As New SqlCommand(sqlUpdate, oConn) 'spFLPMSaveBMData for Actual and Test_spFLPMSaveBMData for Debugging
                            oCmd.CommandType = CommandType.Text
                            oConn.Open()

                            oCmd.ExecuteNonQuery()

                            oConn.Close()
                        End Using
                    End Using
                Next
                ctr += 1
            Next
        Next

        ''Dim myTBox As TextBox = CType(pnlInfo.FindControl("TargetMTTR"), TextBox)
        ''myTBox.Text = ""
        'Dim ctr As Integer = 0
        'For Each ctrl As Control In pnlInfo.Controls

        '    If TypeOf ctrl Is TextBox Then
        '        Dim TBox_ As TextBox = CType(ctrl, TextBox)
        '        If TBox_.ID = "TargetMTTR" Then
        '            Dim uid As String = TBox_.UniqueID
        '            TBox_.Text = ctr.ToString
        '            ctr += 1
        '        End If
        '    End If

        'Next

    End Sub
End Class