Imports System.Data.Odbc
Imports System.IO

Imports PMSPkgV1_0
Public Class clsdata
    Public con As Odbc.OdbcConnection
    Dim objPlan As New CPlan
    'Returns a Config variable value for a config variable name
    Public Function GetConfigVal(ByVal Variable As String) As String
        Try
            Dim resultset As Odbc.OdbcDataReader
            Dim SQL_query As String
            SQL_query = "SELECT Variable_Value " &
                        "From Config " &
                        "WHERE (Variable_Name = '" & Variable & "' )"
            resultset = querySelect(SQL_query)
            If resultset.Read() Then
                GetConfigVal = resultset("Variable_Value")
            Else
                GetConfigVal = 0
            End If
            SQL_query = ""
            resultset.Close()
            resultset = Nothing
        Catch ex As Exception
            GetConfigVal = 0
            Throw ex
            'Exit Function
        End Try
    End Function
    'Returns a Config variable Description for a config variable name
    Public Function GetConfigDesc(ByVal Variable As String) As String
        Try
            Dim resultset As Odbc.OdbcDataReader
            Dim SQL_query As String
            SQL_query = "SELECT Variable_Desc " &
                        "From Config " &
                        "WHERE (Variable_Name = '" & Variable & "' )"
            resultset = querySelect(SQL_query)
            If resultset.Read() Then
                GetConfigDesc = resultset("Variable_Desc")
            Else
                GetConfigDesc = 0
            End If
            SQL_query = ""
            resultset.Close()
            resultset = Nothing
        Catch ex As Exception
            GetConfigDesc = 0
            Throw ex
            'Exit Function
        End Try
    End Function
    'Returns the resultset of the Query passed as an argument
    'Argument should be only a Select Query
    'Select Query should not have Aggregate Functions
    Public Function querySelect(ByVal str As String) As Odbc.OdbcDataReader
        Try
            con = getConnection()
            Dim cmd As New Odbc.OdbcCommand
            cmd.CommandText = str
            cmd.Connection = con
            querySelect = cmd.ExecuteReader(CommandBehavior.CloseConnection)
        Catch ex As Exception
            'If con.State = ConnectionState.Open Then
            '    con.Close()
            'End If
            'Throw ex

            'START  alter the code for connection close
            If Not con Is Nothing Then
                If con.State = ConnectionState.Open Then con.Close()
            End If
            Throw ex

            'END  alter the code for connection 

            ' Exit Function
            'Finally
            '    If con.State = ConnectionState.Open Then
            '        con.Close()
            '    End If
        End Try
    End Function
    'Returns the no of rows affected by the Query passed as an argument
    'Argument should be only a Select Query
    'Select Query should not have Aggregate Functions
    Public Function insertUpdateDelete(ByVal str As String, Optional ByVal msg As String = "None") As Integer
        con = getConnection()
        'Try
        Dim cmd As New Odbc.OdbcCommand
        cmd.CommandText = str
        cmd.Connection = con
        insertUpdateDelete = cmd.ExecuteNonQuery
        If con.State = ConnectionState.Open Then
            con.Close()
        End If
        If msg <> "None" Then
        End If
        'Catch ex As Exception
        '    If con.State = ConnectionState.Open Then
        '        con.Close()
        '    End If
        '    Exit Function
        'End Try
    End Function
    Public Function insertUpdateDelete1(ByVal str As String, Optional ByVal msg As String = "None") As Integer
        con = getConnection_TekRadius()
        'Try
        Dim cmd As New Odbc.OdbcCommand
        cmd.CommandText = str
        cmd.Connection = con
        insertUpdateDelete1 = cmd.ExecuteNonQuery
        If con.State = ConnectionState.Open Then
            con.Close()
        End If
        If msg <> "None" Then
        End If
        'Catch ex As Exception
        '    If con.State = ConnectionState.Open Then
        '        con.Close()
        '    End If
        '    Exit Function
        'End Try
    End Function

    Public Function SP_CreateCoupon_AlphaNumeric(ByVal NoOfCoupons As Integer, ByVal CreatedDate As String, ByVal Planid As Integer, ByVal CreatedBy As String) As String


        Dim RefCon As Odbc.OdbcConnection = Nothing
        Dim sqlcmd As Odbc.OdbcCommand = Nothing
        Dim tmpDS As String

        Try

            sqlcmd = New Odbc.OdbcCommand("{call P_CreateCouponAlphaNumeric (?,?,?,?)}")
            RefCon = getConnection()
            sqlcmd.Connection = RefCon
            sqlcmd.CommandType = CommandType.StoredProcedure

            sqlcmd.Parameters.Add("@CouponCount", Odbc.OdbcType.VarChar, 20).Value = NoOfCoupons
            sqlcmd.Parameters.Add("@CouponCreatedTime", Odbc.OdbcType.VarChar, 20).Value = CreatedDate
            sqlcmd.Parameters.Add("@CouponPlanid", Odbc.OdbcType.VarChar, 20).Value = Planid
            sqlcmd.Parameters.Add("@CouponCreatedBy", Odbc.OdbcType.VarChar, 20).Value = CreatedBy


            tmpDS = sqlcmd.ExecuteScalar()

            RefCon.Close()
            Return tmpDS


        Catch ex As Exception
            Dim objLog As PMSPkgV1_0.LoggerService
            objLog = PMSPkgV1_0.LoggerService.gtInstance

            objLog.writeExceptionLogFile("Error-SP", ex)

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try

    End Function
    Public Function SP_CreateCoupon_DiffAlphaNumeric(ByVal NoOfCoupons As Integer, ByVal CreatedDate As String, ByVal Planid As Integer, ByVal CreatedBy As String) As String


        Dim RefCon As Odbc.OdbcConnection = Nothing
        Dim sqlcmd As Odbc.OdbcCommand = Nothing
        Dim tmpDS As String

        Try

            sqlcmd = New Odbc.OdbcCommand("{call P_CreateCouponDiffAlphaNumeric (?,?,?,?)}")
            RefCon = getConnection()
            sqlcmd.Connection = RefCon
            sqlcmd.CommandType = CommandType.StoredProcedure

            sqlcmd.Parameters.Add("@CouponCount", Odbc.OdbcType.VarChar, 20).Value = NoOfCoupons
            sqlcmd.Parameters.Add("@CouponCreatedTime", Odbc.OdbcType.VarChar, 20).Value = CreatedDate
            sqlcmd.Parameters.Add("@CouponPlanid", Odbc.OdbcType.VarChar, 20).Value = Planid
            sqlcmd.Parameters.Add("@CouponCreatedBy", Odbc.OdbcType.VarChar, 20).Value = CreatedBy


            tmpDS = sqlcmd.ExecuteScalar()

            RefCon.Close()
            Return tmpDS


        Catch ex As Exception
            Dim objLog As PMSPkgV1_0.LoggerService
            objLog = PMSPkgV1_0.LoggerService.gtInstance

            objLog.writeExceptionLogFile("Error-SP", ex)

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try

    End Function



    Public Function SP_CreateCoupon_Alphabet(ByVal NoOfCoupons As Integer, ByVal CreatedDate As String, ByVal Planid As Integer, ByVal CreatedBy As String) As String


        Dim RefCon As Odbc.OdbcConnection = Nothing
        Dim sqlcmd As Odbc.OdbcCommand = Nothing
        Dim tmpDS As String

        Try

            sqlcmd = New Odbc.OdbcCommand("{call P_CreateCoupon_Alphabet (?,?,?,?)}")
            RefCon = getConnection()
            sqlcmd.Connection = RefCon
            sqlcmd.CommandType = CommandType.StoredProcedure

            sqlcmd.Parameters.Add("@CouponCount", Odbc.OdbcType.VarChar, 20).Value = NoOfCoupons
            sqlcmd.Parameters.Add("@CouponCreatedTime", Odbc.OdbcType.VarChar, 20).Value = CreatedDate
            sqlcmd.Parameters.Add("@CouponPlanid", Odbc.OdbcType.VarChar, 20).Value = Planid
            sqlcmd.Parameters.Add("@CouponCreatedBy", Odbc.OdbcType.VarChar, 20).Value = CreatedBy


            tmpDS = sqlcmd.ExecuteScalar()

            RefCon.Close()
            Return tmpDS


        Catch ex As Exception
            Dim objLog As PMSPkgV1_0.LoggerService
            objLog = PMSPkgV1_0.LoggerService.gtInstance

            objLog.writeExceptionLogFile("Error-SP", ex)

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try

    End Function
    Public Function SP_CreateCoupon_DiffAlphabet(ByVal NoOfCoupons As Integer, ByVal CreatedDate As String, ByVal Planid As Integer, ByVal CreatedBy As String) As String


        Dim RefCon As Odbc.OdbcConnection = Nothing
        Dim sqlcmd As Odbc.OdbcCommand = Nothing
        Dim tmpDS As String

        Try

            sqlcmd = New Odbc.OdbcCommand("{call P_CreateCoupon_DiffAlphabet (?,?,?,?)}")
            RefCon = getConnection()
            sqlcmd.Connection = RefCon
            sqlcmd.CommandType = CommandType.StoredProcedure

            sqlcmd.Parameters.Add("@CouponCount", Odbc.OdbcType.VarChar, 20).Value = NoOfCoupons
            sqlcmd.Parameters.Add("@CouponCreatedTime", Odbc.OdbcType.VarChar, 20).Value = CreatedDate
            sqlcmd.Parameters.Add("@CouponPlanid", Odbc.OdbcType.VarChar, 20).Value = Planid
            sqlcmd.Parameters.Add("@CouponCreatedBy", Odbc.OdbcType.VarChar, 20).Value = CreatedBy


            tmpDS = sqlcmd.ExecuteScalar()

            RefCon.Close()
            Return tmpDS


        Catch ex As Exception
            Dim objLog As PMSPkgV1_0.LoggerService
            objLog = PMSPkgV1_0.LoggerService.gtInstance

            objLog.writeExceptionLogFile("Error-SP", ex)

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try

    End Function


    Public Function SP_CreateCoupon_Numeric(ByVal NoOfCoupons As Integer, ByVal CreatedDate As String, ByVal Planid As Integer, ByVal CreatedBy As String) As String


        Dim RefCon As Odbc.OdbcConnection = Nothing
        Dim sqlcmd As Odbc.OdbcCommand = Nothing
        Dim tmpDS As String

        Try

            sqlcmd = New Odbc.OdbcCommand("{call P_CreateCoupon_Numbers (?,?,?,?)}")
            RefCon = getConnection()
            sqlcmd.Connection = RefCon
            sqlcmd.CommandType = CommandType.StoredProcedure

            sqlcmd.Parameters.Add("@CouponCount", Odbc.OdbcType.VarChar, 10).Value = NoOfCoupons
            sqlcmd.Parameters.Add("@CouponCreatedTime", Odbc.OdbcType.VarChar, 20).Value = CreatedDate
            sqlcmd.Parameters.Add("@CouponPlanid", Odbc.OdbcType.VarChar, 10).Value = Planid
            sqlcmd.Parameters.Add("@CouponCreatedBy", Odbc.OdbcType.VarChar, 20).Value = CreatedBy


            tmpDS = sqlcmd.ExecuteScalar()

            RefCon.Close()
            Return tmpDS


        Catch ex As Exception
            Dim objLog As PMSPkgV1_0.LoggerService
            objLog = PMSPkgV1_0.LoggerService.gtInstance

            objLog.writeExceptionLogFile("Error-SP", ex)

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try

    End Function
    Public Function SP_CreateCoupon_DiffNumeric(ByVal NoOfCoupons As Integer, ByVal CreatedDate As String, ByVal Planid As Integer, ByVal CreatedBy As String) As String


        Dim RefCon As Odbc.OdbcConnection = Nothing
        Dim sqlcmd As Odbc.OdbcCommand = Nothing
        Dim tmpDS As String

        Try

            sqlcmd = New Odbc.OdbcCommand("{call P_CreateCoupon_DiffNumbers (?,?,?,?)}")
            RefCon = getConnection()
            sqlcmd.Connection = RefCon
            sqlcmd.CommandType = CommandType.StoredProcedure

            sqlcmd.Parameters.Add("@CouponCount", Odbc.OdbcType.VarChar, 10).Value = NoOfCoupons
            sqlcmd.Parameters.Add("@CouponCreatedTime", Odbc.OdbcType.VarChar, 20).Value = CreatedDate
            sqlcmd.Parameters.Add("@CouponPlanid", Odbc.OdbcType.VarChar, 10).Value = Planid
            sqlcmd.Parameters.Add("@CouponCreatedBy", Odbc.OdbcType.VarChar, 20).Value = CreatedBy


            tmpDS = sqlcmd.ExecuteScalar()

            RefCon.Close()
            Return tmpDS


        Catch ex As Exception
            Dim objLog As PMSPkgV1_0.LoggerService
            objLog = PMSPkgV1_0.LoggerService.gtInstance

            objLog.writeExceptionLogFile("Error-SP", ex)

        Finally
            If Not RefCon Is Nothing Then
                If RefCon.State = ConnectionState.Open Then RefCon.Close()
            End If
        End Try

    End Function

    'Returns the result of the Aggregate function in the Query
    'Argument should be only a Select Query with Aggregate Function
    Public Function scalarquery(ByVal str As String) As Integer
        Try
            con = getConnection()
            Dim cmdselect As New Odbc.OdbcCommand(str, con)
            If IsDBNull(cmdselect.ExecuteScalar) = False Then
                scalarquery = cmdselect.ExecuteScalar
            End If
            con.Close()
        Catch ex As Exception
            'If con.State = ConnectionState.Open Then
            '    con.Close()
            'End If
            'Throw ex
            'START  alter the code for connection close
            If Not con Is Nothing Then
                If con.State = ConnectionState.Open Then con.Close()
            End If

            Throw ex
            'END  alter the code for connection close

            'Exit Function
        End Try
    End Function
    'Returns the dataset for the input query to fill the data in DataGrid
    Public Function Dswithautoupdate(ByVal str As String) As DataSet
        Try
            con = getConnection()
            Dim da = New Odbc.OdbcDataAdapter(str, con)
            Dim db As New Odbc.OdbcCommandBuilder(da)
            Dim ds As New DataSet
            da.Fill(ds)
            con.Close()
            Return ds
        Catch ex As Exception
            'If con.State = ConnectionState.Open Then
            '    con.Close()
            'End If
            'Throw ex

            'START  alter the code for connection close
            If Not con Is Nothing Then
                If con.State = ConnectionState.Open Then con.Close()
            End If

            Throw ex
            'END  alter the code for connection close

            'Exit Function
        End Try
    End Function
    'Establish a Database Connection by ODBC COnnection
    'location=E:database/dbv1
    'Data Source Name:kempenski
    'Database Name: PMSDBV1

    Public Function scalarquery_TekRadius(ByVal str As String) As Integer
        Try
            con = getConnection_TekRadius()
            Dim cmdselect As New Odbc.OdbcCommand(str, con)
            If IsDBNull(cmdselect.ExecuteScalar) = False Then
                scalarquery_TekRadius = cmdselect.ExecuteScalar
            End If
            con.Close()
        Catch ex As Exception

            If Not con Is Nothing Then
                If con.State = ConnectionState.Open Then con.Close()
            End If

            Throw ex
        End Try



    End Function
    Public Function Dswithautoupdate_TekRadius1(ByVal str As String) As DataSet
        Try
            con = getConnection_TekRadius1()
            Dim da = New Odbc.OdbcDataAdapter(str, con)
            Dim db As New Odbc.OdbcCommandBuilder(da)
            Dim ds As New DataSet
            da.Fill(ds)
            con.Close()
            Return ds
        Catch ex As Exception
            'If con.State = ConnectionState.Open Then
            '    con.Close()
            'End If
            'Throw ex

            'START  alter the code for connection close
            If Not con Is Nothing Then
                If con.State = ConnectionState.Open Then con.Close()
            End If

            Throw ex
            'END  alter the code for connection close

            'Exit Function
        End Try
    End Function


    Public Function Dswithautoupdate_TekRadius(ByVal str As String) As DataSet
        Try
            con = getConnection_TekRadius()
            Dim da = New Odbc.OdbcDataAdapter(str, con)
            Dim db As New Odbc.OdbcCommandBuilder(da)
            Dim ds As New DataSet
            da.Fill(ds)
            con.Close()
            Return ds
        Catch ex As Exception
            'If con.State = ConnectionState.Open Then
            '    con.Close()
            'End If
            'Throw ex

            'START  alter the code for connection close
            If Not con Is Nothing Then
                If con.State = ConnectionState.Open Then con.Close()
            End If

            Throw ex
            'END  alter the code for connection close

            'Exit Function
        End Try
    End Function


    Public Function getConnection() As Odbc.OdbcConnection
        Dim connectionString As String

        Try
            connectionString = ConfigurationManager.AppSettings("Databaseconnection")

            Dim dbconn As New Odbc.OdbcConnection
            dbconn.ConnectionString = connectionString
            dbconn.Open()
            Return dbconn
        Catch ex As Exception
            'Dim eror As String
            'eror = ex.ToString & connectionString
            'HttpContext.Current.Response.Redirect("Tajdberror.aspx?Eror=" & eror)
            Throw ex

            Exit Function
        End Try
    End Function


    Public Function getConnection_TekRadius() As Odbc.OdbcConnection
        Dim connectionString As String

        Try
            connectionString = ConfigurationManager.AppSettings("SQLConnectionTekRadius")

            Dim dbconn As New Odbc.OdbcConnection
            dbconn.ConnectionString = connectionString
            dbconn.Open()
            Return dbconn
        Catch ex As Exception
            'Dim eror As String
            'eror = ex.ToString & connectionString
            'HttpContext.Current.Response.Redirect("Tajdberror.aspx?Eror=" & eror)
            Throw ex

            Exit Function
        End Try
    End Function


    Public Function getConnection_TekRadius1() As Odbc.OdbcConnection
        Dim connectionString As String

        Try
            connectionString = ConfigurationManager.AppSettings("SQLConnectionTekRadius1")

            Dim dbconn As New Odbc.OdbcConnection
            dbconn.ConnectionString = connectionString
            dbconn.Open()
            Return dbconn
        Catch ex As Exception
            'Dim eror As String
            'eror = ex.ToString & connectionString
            'HttpContext.Current.Response.Redirect("Tajdberror.aspx?Eror=" & eror)
            Throw ex

            Exit Function
        End Try
    End Function

    'Close the database connection
    Public Sub closeconnection(ByVal conn As Odbc.OdbcConnection)
        If conn.State = ConnectionState.Open Then
            conn.Close()
        End If
    End Sub
    'Returns the clocktimes to the format "HH:MM:SS"  from seconds
    Public Function CnvSec2HMS(ByVal Clockticks As String)
        Dim HH, MM, SS, Rticks
        HH = CInt(((Clockticks / 3600) * 10 - 4.9) / 10)
        Rticks = Clockticks - (HH * 3600)
        MM = CInt(((Rticks / 60) * 10 - 4.9) / 10)
        SS = Clockticks - (MM * 60 + HH * 3600)
        CnvSec2HMS = HH & "Hrs: " & MM & "Min: " & SS & "Sec"
    End Function
    'Returns the clocktimes to the format "HH:MM:SS". from seconds (0 values will not be shown)  
    Public Function CnvSec2HMS_1(ByVal Clockticks As String)
        Dim DD, HH, MM, SS, Rticks, final_format As String
        final_format = ""

        Dim iSpan As TimeSpan = TimeSpan.FromSeconds(Clockticks)
        DD = iSpan.Days.ToString
        HH = iSpan.Hours.ToString
        MM = iSpan.Minutes.ToString
        SS = iSpan.Seconds.ToString

        If DD <> "0" Then
            final_format = DD & " Days : "
        End If
        If HH <> "0" Then
            final_format = final_format & HH & " Hrs : "
        End If
        If MM <> "0" Then
            final_format = final_format & MM & " Min : "
        End If
        If SS <> "0" Then
            final_format = final_format & SS & " Sec : "
        End If

        If final_format.Trim.Length > 0 Then
            final_format = final_format.Trim
            final_format = final_format.Remove(final_format.Length - 1)
        End If

        CnvSec2HMS_1 = final_format

    End Function

    'Returns the date format in the type "YYMMDD" 
    'Replace 0 in the space character
    Public Function fndateformat(ByVal da As Date) As String
        Dim m As String
        Dim y As String
        Dim d As String
        m = da.Month.ToString
        y = da.Year.ToString
        d = da.Day.ToString
        If m.Length <= 1 Then m = "0" & m
        If y.Length <= 1 Then y = "0" & y
        If d.Length <= 1 Then d = "0" & d
        y = Mid(y, 3, 2)
        Return y & m & d
    End Function
    'Return the Elapse time in "HH:MM:SS" format
    Public Function Elapsetime(ByVal StTime As String) As String
        Dim Clockticks, HH, MM, SS, Rticks As Integer
        Clockticks = DateDiff("s", CDate(StTime), Now())
        HH = CInt(((Clockticks / 3600) * 10 - 4.9) / 10)
        Rticks = Clockticks - (HH * 3600)
        MM = CInt(((Rticks / 60) * 10 - 4.9) / 10)
        SS = Clockticks - (MM * 60 + HH * 3600)
        Elapsetime = HH & ":" & MM & ":" & SS
    End Function
    'Returns the dataset for the details of plan
    Public Function FetchPlanData(ByVal Sql_query As String) As DataSet
        Dim gridtable As DataTable
        gridtable = New DataTable("Plan")
        'creating a table named Plan
        Dim gridrow As DataRow
        'declaring the rows for the table
        Try
            'create a Column Named PlanType of Type String
            Dim PlanType As DataColumn = New DataColumn("PlanType")
            PlanType.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(PlanType)
            'create a Column Named Duration of Type String
            Dim Duration As DataColumn = New DataColumn("Duration")
            Duration.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Duration)
            'create a Column Named Amount of Type String
            Dim Amount As DataColumn = New DataColumn("Amount")
            Amount.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Amount)
            'create a Column Named Validity of Type String
            Dim Validity As DataColumn = New DataColumn("Validity")
            Validity.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Validity)
            'create a Column Named Plan of Type String
            Dim Plan As DataColumn = New DataColumn("Plan")
            Plan.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Plan)
            'create a Column Named Active of Type String
            Dim Active As DataColumn = New DataColumn("Active")
            Active.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Active)
            Dim resultset As Odbc.OdbcDataReader
            resultset = querySelect(Sql_query)
            While resultset.Read
                gridrow = gridtable.NewRow()
                gridrow.Item("PlanType") = resultset("PlanType")
                gridrow.Item("Duration") = CnvSec2HMS(resultset("DurationSeconds"))
                gridrow.Item("Amount") = resultset("Amount")
                gridrow.Item("Validity") = CnvSec2HMS(resultset("Validity"))
                gridrow.Item("Plan") = IScoupon(resultset("IsCouponPlan"))
                gridrow.Item("Active") = resultset("isActive")
                gridtable.Rows.Add(gridrow)
            End While
            resultset.Close()
            resultset = Nothing
            Dim ds As New DataSet
            ds = New DataSet
            ds.Tables.Add(gridtable)
            Return ds
        Catch ex As Exception
            Throw ex
            ' Exit Function
        End Try
    End Function
    'Returns a time in the format of "HH Hrs: Mm Min: SS Sec"
    Public Function CnvSec2HMS(ByVal Clockticks) As String
        Dim HH, MM, SS, Rticks
        HH = CInt(((Clockticks / 3600) * 10 - 4.9) / 10)
        Rticks = Clockticks - (HH * 3600)
        MM = CInt(((Rticks / 60) * 10 - 4.9) / 10)
        SS = Clockticks - (MM * 60 + HH * 3600)
        CnvSec2HMS = HH & "Hrs: " & MM & "Min: " & SS & "Sec"
    End Function
    'Returns the clocktimes to the format "HH"  from seconds
    Public Function CnvSec2H(ByVal Clockticks As String)
        Dim HH, Rticks
        HH = CInt(((Clockticks / 3600) * 10 - 4.9) / 10)
        Rticks = Clockticks - (HH * 3600)
        'MM = CInt(((Rticks / 60) * 10 - 4.9) / 10)
        'SS = Clockticks - (MM * 60 + HH * 3600)
        If HH = 1 Then
            CnvSec2H = HH & "&nbsp;Hour"
        Else
            CnvSec2H = HH & "&nbsp;Hours"
        End If
    End Function
    'Covert to Seconds
    Public Function Cov2Sec(ByVal val As Long, ByVal TType As String) As String
        If (TType = "Sec") Then
            'Sec calculation
            Cov2Sec = CStr(val)
        ElseIf (TType = "Min") Then
            'Minutes
            Cov2Sec = CStr(val * 60)
        ElseIf (TType = "Hrs") Then
            'Hours 
            Cov2Sec = CStr(val * 60 * 60)
        ElseIf (TType = "Day") Then
            'Days 
            Cov2Sec = CStr(val * 24 * 60 * 60)
        End If
    End Function
    'Return the Plantype whether it is Coupon / PMS
    Public Function IScoupon(ByVal plantype As String) As String
        If plantype Then
            IScoupon = "Coupon"
        Else
            IScoupon = "PMS"
        End If
    End Function
    'Returns the Dataset having the details of coupon created to fill the datagrid
    Public Function GetCouponsCreated(ByVal Uname As String, ByVal Pwd As String, ByVal Timeduration As String, ByVal Amt As String, ByVal Crtime As String, ByVal Crtdby As String) As DataSet
        Dim gridtable As DataTable
        'creating a table named Coupon
        gridtable = New DataTable("Coupon")
        'declaring the rows for the table
        Dim gridrow As DataRow
        Try
            'create a Column Named Username of Type String
            Dim Username As DataColumn = New DataColumn("Username")
            Username.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Username)
            'create a Column Named Password of Type String
            Dim Password As DataColumn = New DataColumn("Password")
            Password.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Password)
            'create a Column Named Accesstime of Type String
            Dim Accesstime As DataColumn = New DataColumn("Accesstime")
            Accesstime.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Accesstime)
            'create a Column Named Amount of Type String
            Dim Amount As DataColumn = New DataColumn("Amount")
            Amount.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Amount)
            'create a Column Named Createdtime of Type String
            Dim Createdtime As DataColumn = New DataColumn("Createdtime")
            Createdtime.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Createdtime)
            'create a Column Named Createdby of Type String
            Dim Createdby As DataColumn = New DataColumn("Createdby")
            Createdby.DataType = System.Type.GetType("System.String")
            gridtable.Columns.Add(Createdby)
            gridrow = gridtable.NewRow()
            gridrow.Item("Username") = Uname
            gridrow.Item("Password") = Pwd
            gridrow.Item("Accesstime") = Timeduration
            gridrow.Item("Amount") = Amt
            gridrow.Item("Createdtime") = Crtime
            gridrow.Item("Createdby") = Crtdby
            gridtable.Rows.Add(gridrow)
            Dim ds As New DataSet
            ds = New DataSet
            ds.Tables.Add(gridtable)
            Return ds
        Catch ex As Exception
            Throw ex
            ' Exit Function
        End Try
    End Function
    Public Function getAllPlans(ByVal reqPlanType As String, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String = ""
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = False"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "select * from Plans where PlanType = " & reqPlanType & " " & QueryPart2 & " Order By PlanDuration "
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

End Class
