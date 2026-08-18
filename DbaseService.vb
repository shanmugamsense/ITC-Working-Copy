Public Class DbaseService

    Private Shared gtDbaseSreviceInst As DbaseService

    Private Sub New()
        'nothing
    End Sub

    Public Shared Function getInstance() As DbaseService
        If gtDbaseSreviceInst Is Nothing Then gtDbaseSreviceInst = New DbaseService
        Return gtDbaseSreviceInst
    End Function

    'Returns the resultset of the Query passed as an argument
    'Argument should be only a Select Query
    'Select Query should not have Aggregate Functions
    Public Function querySelect(ByVal str As String) As Odbc.OdbcDataReader
        Dim RefCon As Odbc.OdbcConnection
        Dim ObjCmd As New Odbc.OdbcCommand

        Try
            RefCon = GetConnection()

            ObjCmd.CommandText = str
            ObjCmd.Connection = RefCon
            querySelect = ObjCmd.ExecuteReader(CommandBehavior.CloseConnection)

        Catch ex As Exception

            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If

            Throw ex
        End Try
    End Function
    'Returns the no of rows affected by the Query passed as an argument
    'Argument should be only a Select Query
    'Select Query should not have Aggregate Functions
    Public Function insertUpdateDelete(ByVal str As String, Optional ByVal msg As String = "None") As Integer
        Dim RefCon As Odbc.OdbcConnection
        Dim ObjCmd As New Odbc.OdbcCommand

        Try
            RefCon = GetConnection()

            ObjCmd.CommandText = str
            ObjCmd.Connection = RefCon
            insertUpdateDelete = ObjCmd.ExecuteNonQuery

        Catch ex As Exception
            Throw ex

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try
    End Function


    'Returns the no of rows affected by the Query passed as an argument
    'Argument should be only a Select Query
    'Select Query should not have Aggregate Functions
    Public Function insertUpdateDelete_Identity(ByVal str As String, Optional ByVal msg As String = "None") As Integer
        Dim RefCon As Odbc.OdbcConnection
        Dim ObjCmd As New Odbc.OdbcCommand

        Try
            RefCon = GetConnection()

            ObjCmd.CommandText = str
            ObjCmd.Connection = RefCon
            insertUpdateDelete_Identity = ObjCmd.ExecuteNonQuery

            ObjCmd.CommandText = "select last_insert_id();"
            Return ObjCmd.ExecuteScalar

        Catch ex As Exception
            Throw ex

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try
    End Function


    'Returns the result of the Aggregate function in the Query
    'Argument should be only a Select Query with Aggregate Function
    Public Function scalarquery(ByVal str As String) As Object
        Dim RefCon As Odbc.OdbcConnection
        Dim ObjCmd As New Odbc.OdbcCommand

        Try
            RefCon = GetConnection()
            ObjCmd.CommandText = str
            ObjCmd.Connection = RefCon

            If IsDBNull(ObjCmd.ExecuteScalar) = False Then
                Dim result As Object = ObjCmd.ExecuteScalar
                Return result
            End If

        Catch ex As Exception
            Throw ex

        Finally

            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If

        End Try

    End Function
    'Returns the dataset for the input query to fill the data in DataGrid
    Public Function DsWithoutUpdate(ByVal str As String) As DataSet
        Dim RefCon As Odbc.OdbcConnection
        Dim ObjDAdapter As Odbc.OdbcDataAdapter
        Dim ObjDs As New DataSet

        Try
            RefCon = GetConnection()
            ObjDAdapter = New Odbc.OdbcDataAdapter(str, RefCon)
            ObjDAdapter.Fill(ObjDs)

            Return ObjDs
        Catch ex As Exception

            Throw ex

        Finally

            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If

        End Try
    End Function
    'Establish a Database Connection by ODBC COnnection
    'Data Connection string get from Webconfig file
    Private Function GetConnection() As Odbc.OdbcConnection
        Dim connectionString As String
        Dim DBConn As New Odbc.OdbcConnection

        Try
            connectionString = ConfigurationSettings.AppSettings("Databaseconnection")
            DBConn.ConnectionString = connectionString
            DBConn.Open()
            Return DBConn

        Catch ex As Exception
            Throw ex

        End Try
    End Function

    Public Function SP_UpdateDataVoume(ByVal Total As Long, ByVal Send As Long, ByVal received As Long, ByVal NdxTotal As Long, ByVal NdxSend As Long, ByVal NdxReceived As Long, ByVal MAC As String, ByVal Loginid As Integer, ByVal TempLoginid As Integer, ByVal PerdayTrans As Integer, ByVal CurDate As String) As String


        Dim RefCon As Odbc.OdbcConnection = Nothing
        Dim sqlcmd As Odbc.OdbcCommand = Nothing
        Dim tmpDS As String

        Try

            sqlcmd = New Odbc.OdbcCommand("{call UpdateDataVolume (?,?,?,?,?,?,?,?,?,?,?)}")
            RefCon = GetConnection()
            sqlcmd.Connection = RefCon
            sqlcmd.CommandType = CommandType.StoredProcedure

            sqlcmd.Parameters.Add("@TotalVol", Odbc.OdbcType.VarChar, 20).Value = Total
            sqlcmd.Parameters.Add("@Send", Odbc.OdbcType.VarChar, 20).Value = Send
            sqlcmd.Parameters.Add("@Received", Odbc.OdbcType.VarChar, 20).Value = received
            sqlcmd.Parameters.Add("@NdxTotalVol", Odbc.OdbcType.VarChar, 20).Value = NdxTotal
            sqlcmd.Parameters.Add("@NdxSend", Odbc.OdbcType.VarChar, 20).Value = NdxSend
            sqlcmd.Parameters.Add("@NdxReceived", Odbc.OdbcType.VarChar, 20).Value = NdxReceived
            sqlcmd.Parameters.Add("@Mac", Odbc.OdbcType.VarChar, 20).Value = MAC
            sqlcmd.Parameters.Add("@Vloginid", Odbc.OdbcType.VarChar, 20).Value = Loginid
            sqlcmd.Parameters.Add("@TVloginid", Odbc.OdbcType.VarChar, 20).Value = TempLoginid
            sqlcmd.Parameters.Add("@PerdayTrans", Odbc.OdbcType.VarChar, 20).Value = PerdayTrans
            sqlcmd.Parameters.Add("@CurDate", Odbc.OdbcType.VarChar, 20).Value = CurDate

            tmpDS = sqlcmd.ExecuteScalar()

            RefCon.Close()
            Return tmpDS


        Catch ex As Exception
            Dim objLog As LoggerService
            objLog = LoggerService.gtInstance

            objLog.writeExceptionLogFile("Error-SP", ex)

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try

    End Function

    Public Function SP_CreateCCPayOrder(ByVal UserMAC As String, _
                                       ByVal UserMobNo As String, _
                                       ByVal PayPlanId As Integer, _
                                       ByVal PlanAmount As Double, _
                                       ByVal Currency As String) As String

        Dim RefCon As Odbc.OdbcConnection = Nothing
        Dim sqlcmd As Odbc.OdbcCommand = Nothing
        Dim tmpDS As String

        Try

            sqlcmd = New Odbc.OdbcCommand("{call CreateCCPayOrder (?,?,?,?,?)}")
            RefCon = GetConnection()
            sqlcmd.Connection = RefCon
            sqlcmd.CommandType = CommandType.StoredProcedure

            sqlcmd.Parameters.Add("@UserMAC", Odbc.OdbcType.NVarChar, 20).Value = UserMAC
            sqlcmd.Parameters.Add("@UserMobileNo", Odbc.OdbcType.NVarChar, 15).Value = UserMobNo
            sqlcmd.Parameters.Add("@PayPlanId", Odbc.OdbcType.Int, 10).Value = PayPlanId
            sqlcmd.Parameters.Add("@PlanAmount", Odbc.OdbcType.Numeric, 6, 2).Value = PlanAmount
            sqlcmd.Parameters.Add("@Currency", Odbc.OdbcType.NVarChar, 3).Value = Currency



            tmpDS = sqlcmd.ExecuteScalar()

            RefCon.Close()
            Return tmpDS


        Catch ex As Exception
            Throw ex

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try
    End Function


    Public Function SP_CreateCCPayOrder(ByVal UserMAC As String, _
                                       ByVal UserMobNo As String, _
                                       ByVal PayPlanId As Integer, _
                                       ByVal PlanAmount As Double, _
                                       ByVal Currency As String, _
                                       ByVal GatewayId As String) As String

        Dim RefCon As Odbc.OdbcConnection = Nothing
        Dim sqlcmd As Odbc.OdbcCommand = Nothing
        Dim tmpDS As String

        Try

            sqlcmd = New Odbc.OdbcCommand("{call CreateCCPayOrder (?,?,?,?,?,?)}")
            RefCon = GetConnection()
            sqlcmd.Connection = RefCon
            sqlcmd.CommandType = CommandType.StoredProcedure

            sqlcmd.Parameters.Add("@UserMAC", Odbc.OdbcType.NVarChar, 20).Value = UserMAC
            sqlcmd.Parameters.Add("@UserMobileNo", Odbc.OdbcType.NVarChar, 15).Value = UserMobNo
            sqlcmd.Parameters.Add("@PayPlanId", Odbc.OdbcType.Int, 10).Value = PayPlanId
            sqlcmd.Parameters.Add("@PlanAmount", Odbc.OdbcType.Numeric, 6, 2).Value = PlanAmount
            sqlcmd.Parameters.Add("@Currency", Odbc.OdbcType.NVarChar, 3).Value = Currency
            sqlcmd.Parameters.Add("@GatewayID", Odbc.OdbcType.NVarChar, 20).Value = GatewayId


            tmpDS = sqlcmd.ExecuteScalar()

            RefCon.Close()
            Return tmpDS


        Catch ex As Exception
            Throw ex

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try
    End Function

    'Close the database connection
    Private Sub closeconnection(ByRef conn As Odbc.OdbcConnection)
        If conn.State = ConnectionState.Open Then
            conn.Close()
        End If
    End Sub

    Public Function getPMS_Type() As String

        Dim pmstype As String
        Try
            'connectionString = "Dsn=TAJ;Uid=;Pwd="
            pmstype = ConfigurationSettings.AppSettings("PMS_Type")
            ' connectionString = ConfigurationSettings.AppSettings("Databaseconnection")
            Return pmstype
        Catch ex As Exception
            'Dim eror As String
            'eror = ex.ToString & connectionString
            'HttpContext.Current.Response.Redirect("Tajdberror.aspx?Eror=" & eror)
            Throw ex

            Exit Function
        End Try
    End Function

    Public Function insertUpdateDeleteUnique_Identity(ByVal str As String, Optional ByVal msg As String = "None") As Integer
        Dim RefCon As Odbc.OdbcConnection
        Dim ObjCmd As New Odbc.OdbcCommand

        Try
            RefCon = GetConnection()

            ObjCmd.CommandText = str
            ObjCmd.Connection = RefCon
            insertUpdateDeleteUnique_Identity = ObjCmd.ExecuteNonQuery

            ObjCmd.CommandText = "select SCOPE_IDENTITY();"
            Return ObjCmd.ExecuteScalar

        Catch ex As Exception
            Throw ex

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try
    End Function
End Class
