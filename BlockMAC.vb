Public Class BlockMAC
    Private Shared gtGuestServiceinst As BlockMAC
    Sub New()

    End Sub
    Public Shared Function getInstance() As BlockMAC
        If gtGuestServiceinst Is Nothing Then gtGuestServiceinst = New BlockMAC
        Return gtGuestServiceinst
    End Function
    Public Function BlockCount(ByVal MACaddr As String) As Integer
        Dim SQL_query As String
        Dim RefResultSet As Odbc.OdbcDataReader
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        SQL_query = "SELECT COUNT(*) AS BlockCount FROM LoginFails WHERE  FailMAC = '" & MACaddr & "' AND FailType = '1' " & _
                       " AND FailTime >= Dateadd('n', -(SELECT Variable_Value FROM config WHERE Variable_Name = 'BlockCountIntreval'), (SELECT MAX(FailTime) FROM LoginFails WHERE FailMAC = '" & MACaddr & "')) " & _
                        " AND FailTime > (SELECT iif(MAX(BlockReleasedTime) IS NULL , '01/01/01 00:00', MAX(BlockReleasedTime)) FROM BLOCK WHERE BlockedStatus = 0 AND BlockedMAC = '" & MACaddr & "')"

        RefResultSet = objDbase.querySelect(SQL_query)

        If RefResultSet.Read() Then
            Return RefResultSet("BlockCount")
        End If

        RefResultSet.Close()
    End Function

    Public Function BlockMAC(ByVal MACaddr As String, ByVal BlockkCount As Integer) As Boolean

        Dim objSysConfig As New CSysConfig
        Dim vConfgBlockCount As Integer
        Dim SQL_query As String
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        vConfgBlockCount = objSysConfig.GetConfig("BlockCount")

        If CInt(BlockkCount) >= CInt(vConfgBlockCount) Then
            SQL_query = "INSERT INTO Block (BlockedMAC, BlockedTime, BlockCount, BlockedStatus) VALUES ('" & MACaddr & "','" & Now & "', " & BlockkCount & ", 1)"

            objDbase.insertUpdateDelete(SQL_query)
            BlockMAC = True

        Else
            BlockMAC = False
        End If

    End Function

    Public Function IsBlocked(ByVal MACaddr As String) As Boolean

        Dim SQL_query As String
        Dim blockcount As Integer

        Dim RefResultSet As Odbc.OdbcDataReader
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        SQL_query = "SELECT COUNT(*) AS Blocked FROM Block WHERE  BlockedMAC = '" & MACaddr & "' AND BlockedStatus = 1"

        RefResultSet = objDbase.querySelect(SQL_query)

        If RefResultSet.Read() Then

            blockcount = RefResultSet("Blocked")
            If blockcount = 0 Then
                IsBlocked = False
            Else
                IsBlocked = True
            End If

        End If
        RefResultSet.Close()

    End Function

    Public Function IsMACBlocked(ByVal MACaddr As String) As Boolean

        Dim SQL_query As String
        Dim blockcount As Integer

        Dim RefResultSet As Odbc.OdbcDataReader
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        SQL_query = "SELECT COUNT(*) AS Blocked FROM BlockMAC WHERE  BlockMAC = '" & MACaddr & "' AND IsBlocked = 1"

        RefResultSet = objDbase.querySelect(SQL_query)

        If RefResultSet.Read() Then

            blockcount = RefResultSet("Blocked")
            If blockcount = 0 Then
                IsMACBlocked = False
            Else
                IsMACBlocked = True
            End If

        End If
        RefResultSet.Close()

    End Function

    Public Function BlockedOn(ByVal MACaddr As String) As String

        Dim SQL_query As String

        Dim RefResultSet As Odbc.OdbcDataReader
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        SQL_query = "SELECT MAX(BlockedTime) AS BlockedOn FROM Block WHERE BlockedStatus = 1 AND BlockedMAC = '" & MACaddr & "'"

        RefResultSet = objDbase.querySelect(SQL_query)

        If RefResultSet.Read() Then
            If Not IsDBNull(RefResultSet("BlockedOn")) Then
                Return RefResultSet("BlockedOn")
            Else
                Return "N/A"
            End If
           
        End If

        RefResultSet.Close()

    End Function

    Public Sub UnBlockMAC(ByVal BlockId As String)
        Dim ReleasedTime As DateTime = Now
        Dim objSysConfig As New CSysConfig
        Dim SQL_query As String
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        SQL_query = "Update Block Set BlockedStatus = 0, BlockReleasedTime ='" & ReleasedTime & "' WHERE BlockedStatus = 1 AND BlockID = " & BlockId

        objDbase.insertUpdateDelete(SQL_query)


    End Sub
End Class


