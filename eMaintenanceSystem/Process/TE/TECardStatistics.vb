Imports System.Data
Imports System.Data.SqlClient

Friend Module TECardStatistics
    Friend Const SupportedProcesses As String = "('FL','FT','TP','EDS','MEMS')"

    ' One source for the six dashboard card conditions and Home shortcuts.
    Friend Function CardCondition(cardIndex As Integer, Optional accountScoped As Boolean = True) As String
        Select Case cardIndex
            Case 0
                Return "BMStatusID = 1 AND TEtoGLReturnBy IS NULL AND TEtoGLReturnDate IS NULL"
            Case 1
                Return "BMStatusID = 1 AND TEtoGLReturnBy IS NOT NULL AND TEtoGLReturnDate IS NOT NULL"
            Case 2
                Return "BMStatusID IN (2,3,21,22)"
            Case 3
                Return "BMStatusID = 4"
            Case 4
                Return "BMStatusID = 12" & If(accountScoped, " AND CurrentTE = @AccountNo", "") & " AND Process IN " & SupportedProcesses
            Case 5
                Return "BMStatusID = 13" & If(accountScoped, " AND AccreditorReturnToPMBy = @AccountNo", "") & " AND Process IN " & SupportedProcesses
            Case Else
                Throw New ArgumentOutOfRangeException(NameOf(cardIndex))
        End Select
    End Function

    Friend Function ReadCounts(connStr As String, selectedProcess As String, selectedLocation As String,
                               allProcesses As Boolean, allLocations As Boolean, accountNo As String,
                               Optional accountScoped As Boolean = True) As String()
        Dim scope As String = "((@AllProcesses = 1 AND Process IN " & SupportedProcesses & ") OR (@AllProcesses = 0 AND Process = @Process)) AND " &
                              "((@AllLocations = 1 AND Location LIKE '%%') OR (@AllLocations = 0 AND Location = @Location))"
        Dim expressions As New List(Of String)
        For i As Integer = 0 To 5
            expressions.Add("COUNT(CASE WHEN " & CardCondition(i, accountScoped) & If(i < 4, " AND " & scope, "") & " THEN 1 END)")
        Next
        Dim query As String = "SELECT " & String.Join(", ", expressions) &
            " FROM dbo.TEBMMaintenance WHERE BMStatusID IN (1,2,3,4,12,13,21,22)"

        Dim counts As String() = {"N/A", "N/A", "N/A", "N/A", "N/A", "N/A"}
        Try
            Using conn As New SqlConnection(connStr)
                Using cmd As New SqlCommand(query, conn)
                    cmd.Parameters.AddWithValue("@Process", selectedProcess)
                    cmd.Parameters.AddWithValue("@Location", selectedLocation)
                    cmd.Parameters.Add("@AllProcesses", SqlDbType.Bit).Value = allProcesses
                    cmd.Parameters.Add("@AllLocations", SqlDbType.Bit).Value = allLocations
                    If accountScoped Then cmd.Parameters.AddWithValue("@AccountNo", accountNo)
                    conn.Open()
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            For i As Integer = 0 To counts.Length - 1
                                counts(i) = reader.GetInt32(i).ToString()
                            Next
                        End If
                    End Using
                End Using
            End Using
        Catch ex As SqlException
            System.Diagnostics.Trace.TraceError("TE dashboard indicator query failed (SQL error {0}).", ex.Number)
            Return New String() {"N/A", "N/A", "N/A", "N/A", "N/A", "N/A"}
        End Try
        Return counts
    End Function
End Module
