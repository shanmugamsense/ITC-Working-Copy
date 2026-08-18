Imports System.Data.Odbc
Imports Oracle.DataAccess.Client
Imports DataBaseV3
Imports System.Configuration

Public Class AdsHimsV300
    Implements IPMSService

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin


        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim ObjPlan As New CPlan
        Dim objMail As MailService


        Dim ElinaAutoUsername, guestId As String

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        '----------------------- START Blocked Room -----------------------------------
        Dim objSysConfig As New CSysConfig
        Dim EnableRNBlock As String = Trim(objSysConfig.GetConfig("EnableRoomBlock"))

        If EnableRNBlock.ToUpper = "YES" Then
            Dim ObjBlockRoom As BlockRoom
            ObjBlockRoom = BlockRoom.getInstance

            If ObjBlockRoom.IsBlocked(userContext.roomNo) Then
                Return "ROOM BLOCKED"
            End If
        End If
        '----------------------- END Blocked Room -------------------------------------


        '----------------------- START Blocked Room -----------------------------------

        Dim EnableMACBlock As String = Trim(objSysConfig.GetConfig("EnableMACBlock"))

        If EnableRNBlock.ToUpper = "YES" Then
            Dim ObjBlockRoom As BlockRoom
            ObjBlockRoom = BlockRoom.getInstance

            If ObjBlockRoom.IsBlocked(userContext.machineId) Then
                Return "ROOM BLOCKED"
            End If
        End If
        '----------------------- END Blocked Room -------------------------------------

        '===================== START COMPLEMENTARY FREE ROOM ACCESS OR NOT =================================
        Dim EnableFreeAccess As String = objSysConfig.GetConfig("FreeRoomAccess")

        Dim ObjElog1 As LoggerService
        ObjElog1 = LoggerService.gtInstance


        If UCase(EnableFreeAccess) = "TRUE" Then ' Check the FreeAccess Enable or Not in hotel

            Dim RNFreeAccess As New RoomFreeAccess.FreeAccess

            If RNFreeAccess.IsAvailFreeAccess(userContext.roomNo, userContext.item("mobno"), userContext.guestName) Then   'FreeAccess available for the RoomNo.

                userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

            ElseIf userContext.item("charge") = "YES" Then
                userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

            Else
                Return "PLAN SELECTION"
            End If

        End If
        '===================== END COMPLEMENTARY FREE ROOM ACCESS OR NOT =================================

        Dim AuthStatus As Boolean = False
        If userContext.item("charge") <> "YES" Then
            AuthStatus = doAuth(userContext)
        Else
            AuthStatus = True ' During the time of planselection, No need to auth, Because authendicated guest only enter PlanSelection Page
        End If

        If AuthStatus Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            If ObjPlan.getPlaninfo(userContext.selectedPlanId) = False Then
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)
                Return "PlanId not available"
            End If


            objGuest = GuestService.getInstance
            guestId = objGuest.NewGuest(userContext)
            userContext.item("grcid") = guestId

            '---------------- START insert userid and password to "radcheck" and "usergroup" table ---- "MYSQL Table"
            ObjElog1 = LoggerService.gtInstance

            ObjElog.write2LogFile(userContext.roomNo, Now() & " -- New Login Process ---------" & vbCrLf _
                              & "-----------------------  Plan Id: " & userContext.selectedPlanId & vbCrLf)


            ObjPlan.getPlaninfo(userContext.selectedPlanId)
            Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")

            Dim accessTime As String
            If userContext.selectedPlanId = LSGPlanId Then
                Dim NoofDays As Integer = userContext.item("noofdays")
                accessTime = NoofDays * 86400
            Else
                accessTime = ObjPlan.planTime
            End If

            '---------------- START Create elina userid and password  ----
            objLogInOut = LogInOutService.getInstance
            ElinaAutoUsername = objLogInOut.ElinaGetUsername()

            userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
            userContext.item("elinapwd") = userContext.roomNo.Trim

            Dim i As Integer
            'For i = 0 To 100
            '    If IsAvilRadcheck(userContext.item("elinaid"), userContext.roomNo) = False Then

            '        userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
            '    Else

            '        mysql_insertintoradcheck(userContext.item("elinaid"), userContext.item("elinapwd"), userContext.roomNo)
            '        mysql_UpdateRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
            '        Exit For
            '    End If
            'Next

            Dim IsEnableBandwidth As String = Trim(objSysConfig.GetConfig("IsEnableBandwidth"))


            For i = 0 To 100
                If IsAvilRadcheck(userContext.item("elinaid")) = False Then

                    userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                Else

                    InsertUserRT(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)
                    InsertRadReply(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)

                    If UCase(IsEnableBandwidth) = "YES" Then
                        mysql_insertusergroup(userContext.item("elinaid"), "group1", userContext.roomNo)
                    End If

                    Exit For

                End If
            Next

            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))

            '---------------- END Create elina userid and password  ----
            Return "Success"
        Else
            Dim tmsg As String = "INVALID CREDENTIAL"
            'objLogInOut = LogInOutService.getInstance
            'objLogInOut.loginfail(userContext, tmsg)

            userContext.item("pmsrcode") = "6"
            userContext.item("pmsrmessage") = "Invalid AdmissionNo / LastName"

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.HLF)

            Return tmsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin


        Dim ObjElog1 As LoggerService
        ObjElog1 = LoggerService.gtInstance
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " ---- Re-Login Process --------- ")

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED
        Dim objGuest As GuestService

        Dim objSysConfig As New CSysConfig
        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))

        If InetAftChkOut.ToUpper = "NO" Then
            Dim AuthStatus As Boolean
            AuthStatus = doAuth(userContext) '-- Authentication with RoomNo. and LastName

            If AuthStatus = False Then
                Return "CHECKOUT"
            End If

        End If
        ' --------------------END If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        If userContext.item("loginbycookie") = False Then

            '--------- START get Planid from plans table ---------------
            Dim objPlan2 As New CPlan
            Dim MaxDevLimit As String
            objPlan2.getPlaninfo(userContext.item("planid"), "", "")
            MaxDevLimit = objPlan2.TotalConCurrentDev
            '--------- END get Planid from plans table -----------------

            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxDevLimit = "" Then MaxDevLimit = "0"

                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                    userContext.item("devreachmsg") = "MAXDEVREACHED"
                    Return "MAXDEVREACHED"
                Else
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                End If
            End If

        End If



        'Dim accessTime As Long
        'Dim objPlan As New CPlan

        'userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        'If userContext.item("accessgrant") Is Nothing Then
        '    objPlan.getPlaninfo(userContext.selectedPlanId)
        '    accessTime = objPlan.planTime
        'Else
        '    If userContext.item("accessgrant") Then
        '        accessTime = userContext.item("remainingtime")
        '    Else
        '        accessTime = userContext.item("remainingtime")
        '    End If
        'End If


        'ObjElog1 = LoggerService.gtInstance
        'ObjElog1.write2LogFile(userContext.roomNo, Now() & " ---- RemainingTime:" & accessTime)


        ''---------------- START Get UserId and password for re-login  ----
        'Dim usertype As Integer = 0
        'Dim ElinaAutoUsername As String = ""
        'ElinaAutoUsername = objLogInOut.ElinaGetUsername()
        'userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
        'userContext.item("elinapwd") = userContext.roomNo.Trim

        'Dim i As Integer
        'For i = 0 To 100
        '    If IsAvilRadcheck(userContext.item("elinaid"), userContext.roomNo) = False Then

        '        userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
        '    Else

        '        mysql_insertintoradcheck(userContext.item("elinaid"), userContext.item("elinapwd"), userContext.roomNo)
        '        mysql_UpdateRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
        '        Exit For
        '    End If
        'Next

        'objGuest = GuestService.getInstance
        'objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), usertype)

        ''---------------- END Get UserId and password for re-login  ----

        'Return "Success"

        Dim accessTime As Long
        Dim objPlan As New CPlan

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        If userContext.item("accessgrant") Is Nothing Then
            objPlan.getPlaninfo(userContext.selectedPlanId)
            accessTime = objPlan.planTime
        Else
            If userContext.item("accessgrant") Then
                accessTime = userContext.item("remainingtime")
            Else
                accessTime = userContext.item("remainingtime")
            End If
        End If


        ObjElog1 = LoggerService.gtInstance
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- RemainingTime:" & accessTime)


        '---------------- START Get UserId and password for re-login  ----
        objGuest = GuestService.getInstance
        objGuest.GetElinaUsrIdAndPwd(userContext)

        UpdateUserRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
        '--------- Update RadReply table
        UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
        '---------------- END Get UserId and password for re-login  ----

        Return "Success"

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Private Function IsAvilRadcheck(ByVal username As String, ByVal RoomNo As String) As Boolean

        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")
        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384


            Dim CommandText As String
            CommandText = "Select Count(*) as IsUsrExist from radacct where username = '" & username & "' "
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsExistElinaUser = myCommand.ExecuteScalar()
            myConnection.Close()
            If IsExistElinaUser = 0 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Throw ex

        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try

    End Function

    '-------------------- Inserting enpaq database radcheck table
    Private Sub mysql_insertintoradcheck(ByVal user_name As String, ByVal password As String, ByVal RoomNo As String)
        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")

        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384


            Dim CommandText As String
            CommandText = "INSERT INTO radcheck (username,attribute,op,value ) VALUES ('" & user_name & "','User-Password',':=','" & password & "');"
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.ExecuteNonQuery()

            ObjElog.write2LogFile(RoomNo, "----------------------- UserName: " & user_name & "----password: " & password & "---Inserted in radcheck table " & vbCrLf)
            'myCommand.CommandText = CommandText


            'If IsExistElinaUser <= 0 Then
            '    CommandText = "INSERT INTO radcheck (username,attribute,op,value ) VALUES ('" & user_name & "','User-Password',':=','" & password & "');"
            '    myCommand.CommandText = CommandText
            '    myCommand.ExecuteNonQuery()

            '    ObjElog.write2LogFile(RoomNo, "-------------------- RADCHECK Table Started ------------------" & vbCrLf _
            '                       & "-------------------- radcheck UserName: " & user_name & vbCrLf _
            '                        & "-------------------- radcheck password: " & password & vbCrLf)
            'Else


            'End If
            myConnection.Close()
        Catch ex As Exception
            Throw ex

        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub

    '-------------------- Inserting enpaq database user group table
    Private Sub mysql_insertusergroup(ByVal user_name As String, ByVal bmplanname As String, ByVal RoomNo As String)
        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")
        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try


            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "Select Count(*) as IsUserExist from usergroup where username = '" & user_name & "'"
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsExistElinaUser = myCommand.ExecuteScalar()
            If IsExistElinaUser > 0 Then
                CommandText = "Update usergroup set groupname = '" & bmplanname & "' where username = '" & user_name & "'"
                myCommand.CommandText = CommandText
                myCommand.ExecuteNonQuery()

                ObjElog.write2LogFile(RoomNo, "------------------ USERGROUP Table Started ------------------" & vbCrLf _
                                 & "-------------------- Updated usergroup UserName: " & user_name & vbCrLf _
                                  & "-------------------- Updated usergroup PlanName: " & bmplanname & vbCrLf)
            Else
                CommandText = "INSERT INTO usergroup VALUES ('" & user_name & "','" & bmplanname & "',1);"
                myCommand.CommandText = CommandText
                myCommand.ExecuteNonQuery()

                ObjElog.write2LogFile(RoomNo, "-------------------- USERGROUP Table Started ------------------" & vbCrLf _
                                  & "-------------------- Inserted usergroup UserName: " & user_name & vbCrLf _
                                   & "-------------------- Inserted usergroup PlanName: " & bmplanname & vbCrLf)
            End If
            myConnection.Close()
        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub

    '-------------------- Inserting enpaq database user group table
    Private Sub mysql_UpdateRT(ByVal user_name As String, ByVal RT As Long, ByVal RoomNo As String)
        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try


            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "insert into radcheck (username,attribute, op, value) values ('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            ObjElog.write2LogFile(RoomNo, "----------------------- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Inserted in radcheck table " & vbCrLf)

            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.CommandText = CommandText
            myCommand.ExecuteNonQuery()
            myConnection.Close()
        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth

        Dim serverIP, Port, Username, password, TableName, ServiceName As String
        Dim Result As String
        Dim sql As String = ""
        Dim Output As String
        Dim conn As OracleConnection

        Try


            serverIP = ConfigurationManager.AppSettings("OracleServerIP")
            Port = ConfigurationManager.AppSettings("OracleServerPort")
            Username = ConfigurationManager.AppSettings("OracleDBUsername")
            password = ConfigurationManager.AppSettings("OracleDBPassword")
            TableName = ConfigurationManager.AppSettings("OracleDBTable")
            ServiceName = ConfigurationManager.AppSettings("ServiceName")


            'Dim oradb As String = "Data Source=(DESCRIPTION = (ADDRESS = (PROTOCOL = TCP)(HOST = 192.168.2.56)(PORT = 1521)) (CONNECT_DATA = (SERVER = DEDICATED) (SERVICE_NAME = XE))); User Id=kannan; Password=Kkannan123456;"
            'Dim oradb As String = "Data Source=(DESCRIPTION = (ADDRESS = (PROTOCOL = TCP)(HOST = " & serverIP & ")(PORT = " & Port & ")) (CONNECT_DATA = (SERVER = DEDICATED) (SERVICE_NAME = tests))); User Id = " & Username & "; Password = " & password & ";"
            Dim oradb As String = "Data Source=(DESCRIPTION = (ADDRESS = (PROTOCOL = TCP)(HOST = " & serverIP & ")(PORT = " & Port & ")) (CONNECT_DATA = (SERVER = DEDICATED) (SERVICE_NAME = " & ServiceName & "))); User Id = " & Username & "; Password = " & password & ";"


            conn = New OracleConnection(oradb)
            conn.Open()

            sql = "SELECT LASTNAME FROM " & TableName & " WHERE MOBILENO = '" & userContext.item("mobno") & "' AND ADMISSION_NO = '" & userContext.roomNo & "' AND (STATUS IS NULL OR STATUS = 'M')"


            Dim cmd As New OracleCommand(sql, conn)
            cmd.CommandType = CommandType.Text
            Dim dA As OracleDataAdapter = New OracleDataAdapter(sql, conn)

            cmd.CommandType = CommandType.Text
            Dim ds As New DataSet()
            dA.Fill(ds)

            If ds.Tables(0).Rows.Count() > 0 Then
                Output = ds.Tables(0).Rows(0).Item("Lastname")
                userContext.item("guestname") = Output
                If CheckPartialName(Output, userContext) Then
                    Result = "SUCCESS"
                Else
                    Result = "FAILURE"
                End If

            Else
                Result = "FAILURE"
            End If


            conn.Close()
            conn.Dispose()

            Dim objElog1 As LoggerService
            objElog1 = LoggerService.gtInstance
            objElog1.write2LogFile(userContext.roomNo, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                    & "--------------------  Admission No.: " & userContext.roomNo & vbCrLf _
                                    & "--------------------  Patient Name: " & userContext.guestName & vbCrLf _
                                    & "--------------------  Mobile No.: " & userContext.item("mobno") & vbCrLf _
                                    & "--------------------  Auth. Status: " & Result & vbCrLf _
                                    & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)

            If Result.ToUpper = "SUCCESS" Then
                Return True
            Else
                Return False
            End If

        Catch e As OracleException

            Dim errorMessage As String = "ErrorCode: " & e.ErrorCode & vbCrLf & _
                                         "Message: " & e.Message & vbCrLf & _
                                         "Source: " & e.Source & vbCrLf & _
                                         "Number: " & e.Number


            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance

            ObjElog.write2LogFile("AuthFailure", errorMessage)

            If Not conn Is Nothing Then
                If conn.State = ConnectionState.Open Then
                    conn.Close()
                    conn.Dispose()
                End If

            End If


        Catch ex As Exception
            Dim errInfo As String
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance


            errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  AAA-Exception" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & vbCrLf
            'check the InnerException
            While Not IsNothing(ex.InnerException)
                errInfo = errInfo & "-----The following InnerException reported: " + ex.InnerException.ToString() & vbCrLf
                ex = ex.InnerException
            End While
            ObjElog.write2LogFile("AuthFailure", errInfo)
            Return False

            If Not conn Is Nothing Then
                If conn.State = ConnectionState.Open Then
                    conn.Close()
                    conn.Dispose()
                End If

            End If

        End Try

    End Function

    Private Function CheckPartialName(ByVal PMSOutput As String, ByRef userCntxt As UserContext) As Boolean

        Dim GuestInput As String = userCntxt.password

        If PMSOutput = "" Or GuestInput = "" Then Return False

        GuestInput = UCase(GuestInput)
        PMSOutput = UCase(PMSOutput)


        If PMSOutput = GuestInput Then
            userCntxt.item("guestname") = PMSOutput
            Return True
        Else
            PMSOutput = " " & PMSOutput & " "

            If PMSOutput.Contains(" " & GuestInput & " ") Then
                Return True
            Else
                Return False
            End If

        End If
    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet
        Dim SQL_query, OldMAC As String
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, GrCId, BillId, PlanId, Rtime As Long
        Dim AccessGranted As Boolean
        Dim Guestname As String
        Dim Ds As DataSet

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

        Ctime = Now


        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        '-------------------- START If Device limit reached, Forece to Call NEW login ---------
        If UCase(userContext.item("devreachmsg")) = "MAXDEVREACHED" Then

            If objLogInOut.MACBasedRT_PatialName(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                userContext.item("accessgrant") = Nothing
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

                Return 0

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call Re-Login " & vbCrLf)
            End If
        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------


        If userContext.item("loginbycookie") = True Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.PATIENT & ") AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') AND ( Guest.GuestName like '" & Guestname & "' OR Guest.GuestName like '% " & Guestname & "'" & _
                     "OR Guest.GuestName like '% " & Guestname & " %' OR Guest.GuestName like '% " & Guestname & "%' OR Guest.GuestName like '" & Guestname & " %') " & _
                    "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestRegCode = '" & userContext.item("mobno") & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        ElseIf objLogInOut.MACBasedRT_PatialName(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.PATIENT & ") AND (LogDetails.LoginMAC = '" & userContext.machineId & "') AND ( Guest.GuestName like '" & Guestname & "' OR Guest.GuestName like '% " & Guestname & "'" & _
                     "OR Guest.GuestName like '% " & Guestname & " %' OR Guest.GuestName like '% " & Guestname & "%' OR Guest.GuestName like '" & Guestname & " %') " & _
                    "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestRegCode = '" & userContext.item("mobno") & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        Else

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                       "WHERE ((Bill.BillType = " & PMSBill.PATIENT & ") AND ( Guest.GuestName like '" & Guestname & "' OR Guest.GuestName like '% " & Guestname & "'" & _
                                         "OR Guest.GuestName like '% " & Guestname & " %' OR Guest.GuestName like '% " & Guestname & "%' OR Guest.GuestName like '" & Guestname & " %') " & _
                                                 "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestRegCode = '" & userContext.item("mobno") & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
        End If

        Ds = objDbase.DsWithoutUpdate(SQL_query)

        If Ds.Tables(0).Rows.Count > 0 Then
            GrCId = Ds.Tables(0).Rows(0).Item("GuestId")

            If Not IsDBNull(Ds.Tables(0).Rows(0).Item("LogoutTime")) Then
                Otime = Ds.Tables(0).Rows(0).Item("LogoutTime")
            Else
                Otime = #1/1/1970#
            End If

            Itime = Ds.Tables(0).Rows(0).Item("LoginTime")
            Etime = Ds.Tables(0).Rows(0).Item("LoginExpTime")
            Accesstime = Ds.Tables(0).Rows(0).Item("LoginPlanTime")
            BillId = Ds.Tables(0).Rows(0).Item("LoginBillId")
            PlanId = Ds.Tables(0).Rows(0).Item("BillPlanId")
            AccessGranted = Ds.Tables(0).Rows(0).Item("LoginAccessGranted")
            OldMAC = Ds.Tables(0).Rows(0).Item("LoginMAC")


            If AccessGranted Then
                Dim commonFun As PMSCommonFun
                commonFun = PMSCommonFun.getInstance
                Rtime = commonFun.remainingTime(Ctime, Itime, Otime, Etime, Accesstime)
            Else
                Rtime = Accesstime
            End If

            If Rtime > 0 Then
                With userContext
                    .item("lastlogintime") = Itime
                    .item("expirytime") = Etime
                    .item("remainingtime") = Rtime
                    .item("billid") = BillId
                    .item("grcid") = GrCId
                    .item("accessgrant") = AccessGranted
                    .item("oldmac") = OldMAC
                    .item("planid") = PlanId
                End With
            End If

            Return Rtime
        Else
            Return 0
        End If

    End Function

    Public Function logOut(ByRef userContext As UserContext) As String Implements IPMSService.logOut
        Return Nothing
    End Function

    Public Function upGrade(ByRef userContext As UserContext) As String Implements IPMSService.upGrade
        Return Nothing
    End Function


    ''' <summary>
    ''' Check UserId availability in freeradius "Radcheck" table
    ''' </summary>
    ''' <param name="username"></param>
    ''' <returns></returns>
    ''' <remarks></remarks>
    Private Function IsAvilRadcheck(ByVal username As String) As Boolean

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384


            Dim CommandText As String
            CommandText = "Select Count(*) as IsUsrExist from radcheck where username = '" & username & "' "
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsExistElinaUser = myCommand.ExecuteScalar()
            myConnection.Close()
            If IsExistElinaUser = 0 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Throw ex

        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try

    End Function

    ''' <summary>
    ''' Insert Remaining time to freeradius - "radcheck" table
    ''' </summary>
    ''' <param name="user_name">UserId</param>
    ''' <param name="password">Password</param>
    ''' <param name="RT">AccessTime</param>
    ''' <param name="LogId">Log file Id</param>
    ''' <remarks>Used in NEW-Login only</remarks>
    Private Sub InsertUserRT(ByVal user_name As String, ByVal password As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            'CommandText = "insert into radcheck (username,attribute, op, value) values ('" & user_name & "','User-Password',':=','" & password & "'), " & _
            '                                    "('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            CommandText = "insert into radcheck (username,attribute, op, value) values ('" & user_name & "','User-Password',':=','" & password & "');"

            ' ObjElog.write2LogFile(Logid, "-------------------- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Inserted in radcheck table " & vbCrLf)
            ObjElog.write2LogFile(Logid, "-------------------- UserName: " & user_name & "---- Password: " & password & "----- Inserted in radcheck table " & vbCrLf)

            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.CommandText = CommandText
            myCommand.ExecuteNonQuery()
            myConnection.Close()

        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub

    ''' <summary>
    ''' Insert the RemainingTime to RadReplt Table
    ''' </summary>
    ''' <param name="user_name"></param>
    ''' <param name="password"></param>
    ''' <param name="RT"></param>
    ''' <param name="Logid"></param>
    ''' <remarks></remarks>
    Private Sub InsertRadReply(ByVal user_name As String, ByVal password As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()

            CommandText = "insert into radreply (username,attribute, op, value) values ('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            ObjElog.write2LogFile(Logid, "-------------------- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Inserted in radreply table " & vbCrLf)

            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.CommandText = CommandText
            myCommand.ExecuteNonQuery()
            myConnection.Close()

        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub

    ''' <summary>
    ''' Update Remaining time to freeradius - "radcheck" table 
    ''' </summary>
    ''' <param name="user_name">UserId</param>
    ''' <param name="RT">AccessTime</param>
    ''' <param name="Logid">Log file id</param>
    ''' <remarks>Userd in Re-Login only</remarks>
    Private Sub UpdateUserRT(ByVal user_name As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "update radcheck set value = '" & RT & "' where username = '" & user_name & "' and attribute = 'Session-Timeout'"

            ObjElog.write2LogFile(Logid, "-------------------- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Updated in radcheck table " & vbCrLf)

            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.CommandText = CommandText
            myCommand.ExecuteNonQuery()
            myConnection.Close()

        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try

    End Sub


    ''' <summary>
    ''' Update the RemainingTime in radreply table
    ''' </summary>
    ''' <param name="user_name"></param>
    ''' <param name="RT"></param>
    ''' <param name="Logid"></param>
    ''' <remarks></remarks>
    Private Sub UpdateRadReplyRT(ByVal user_name As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "update radreply set value = '" & RT & "' where username = '" & user_name & "' and attribute = 'Session-Timeout'"

            ObjElog.write2LogFile(Logid, "-------------------- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Updated in radreply table " & vbCrLf)

            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.CommandText = CommandText
            myCommand.ExecuteNonQuery()
            myConnection.Close()

        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try

    End Sub


    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class



