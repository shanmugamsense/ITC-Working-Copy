Public Class CSysConfig

    Dim SysConfig As New Hashtable

    Sub New()
        LoadConfig()
    End Sub

    Public Function LoadConfig()
        Dim SQL_query As String

        Dim RefResultSet As Odbc.OdbcDataReader

        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "Select Variable_Name, Variable_Value from Config"
        RefResultSet = objDbase.querySelect(SQL_query)
        While (RefResultSet.Read)
            SysConfig.Add(RefResultSet("Variable_Name"), RefResultSet("Variable_Value"))
        End While
        RefResultSet.Close()
    End Function

    Public Function GetConfig(ByVal SrvVar As String) As String
        If SysConfig.Count = 0 Then LoadConfig()

        Return SysConfig(SrvVar)
    End Function
End Class


