Imports System.Data.Odbc

Public Class ElinaFidelioPMSV200
    Implements IPMSService


    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        'Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim ObjPlan As New CPlan
        Dim objMail As MailService

        Dim usertype As Integer
        Dim ElinaAutoUsername As String

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        '----------------------- START Blocked Room -----------------------------------
        Dim objSysConfig As New CSysConfig
        Dim EnableRNBlock As String = Trim(objSysConfig.GetConfig("EnableRoomBlock"))

        If UCase(EnableRNBlock) = "YES" Then
            Dim ObjBlockRoom As BlockRoom
            ObjBlockRoom = BlockRoom.getInstance

            If ObjBlockRoom.IsBlocked(userContext.roomNo) Then
                Return "ROOM BLOCKED"
            End If
        End If
        '----------------------- END Blocked Room -------------------------------------


        If DoAuthentication(userContext) Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            '---------------- START insert userid and password to "radcheck" and "usergroup" table ---- "MYSQL Table"

            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance
            'ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- New Login Process --------- ")

            ObjElog.write2LogFile(userContext.roomNo, Now() & " --------- New Login Process ---------" & vbCrLf _
                              & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)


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
            For i = 0 To 100
                If IsAvilRadcheck(userContext.item("elinaid"), userContext.roomNo) = False Then

                    userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                Else

                    mysql_insertintoradcheck(userContext.item("elinaid"), userContext.item("elinapwd"), userContext.roomNo)
                    mysql_UpdateRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
                    Exit For
                End If
            Next

            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), usertype)


            ObjElog.write2LogFile(userContext.roomNo, "================== Elina Ended ==================" & vbCrLf & vbCrLf)

            '---------------- END Create elina userid and password  ----
            Return "Success"
        Else
            Dim tmsg As String = "Invalid Roomno or LastName"
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, tmsg)

            Dim ObjSysConfig1 As New CSysConfig
            Dim mailserviceenable As String = ObjSysConfig1.GetConfig("MailServiceEnable")

            If UCase(mailserviceenable) = "YES" Then
                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RREGLF)
            End If

            Return tmsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin


        Dim ObjElog1 As LoggerService
        ObjElog1 = LoggerService.gtInstance
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- Re-Login Process --------- ")

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED
        Dim objGuest As GuestService

        Dim objSysConfig As New CSysConfig
        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))

        If UCase(InetAftChkOut) = "NO" Then
            Dim AuthStatus As Boolean
            AuthStatus = DoAuthentication(userContext) '-- Authentication with RoomNo. and LastName

            If AuthStatus = False Then
                Return "Invalid Roomno and Lastname , please call reception for Roomno and lastname"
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
                    Return "MAXDEVREACHED"
                Else
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                End If
            End If

        End If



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
        Dim usertype As Integer = 0
        Dim ElinaAutoUsername As String = ""
        ElinaAutoUsername = objLogInOut.ElinaGetUsername()
        userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
        userContext.item("elinapwd") = userContext.roomNo.Trim

        Dim i As Integer
        For i = 0 To 100
            If IsAvilRadcheck(userContext.item("elinaid"), userContext.roomNo) = False Then

                userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
            Else

                mysql_insertintoradcheck(userContext.item("elinaid"), userContext.item("elinapwd"), userContext.roomNo)
                mysql_UpdateRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
                Exit For
            End If
        Next

        objGuest = GuestService.getInstance
        objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), usertype)

        '---------------- END Get UserId and password for re-login  ----

        Return "Success"
    End Function

    Private Function DoAuthentication(ByRef userCntxt As UserContext) As Boolean

        Dim sqlQuery, Guestname As String
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader
        Dim Result As String = ""
        Dim objElog As LoggerService

        objDbase = DbaseService.getInstance
        Guestname = Replace(userCntxt.guestName, "'", "''") '---- Only for database operation

        sqlQuery = "Select guestid,GuestName from guest where (GuestRoomNo = '" & userCntxt.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A'"

        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then

            userCntxt.item("grcid") = RefResultset("GuestId")
            userCntxt.item("guestName") = RefResultset("GuestName")
            Result = "SUCCESS"
        Else
            Result = "FAILURE"
        End If

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userCntxt.roomNo, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                & "--------------------  Room Number: " & userCntxt.roomNo & vbCrLf _
                                & "--------------------  Last Name: " & userCntxt.guestName & vbCrLf _
                                & "--------------------  Auth. Status: " & Result & vbCrLf _
                                & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)
        If UCase(Result) = "SUCCESS" Then
            Return True
        Else
            Return False
        End If

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew

    End Function

    Private Function IsAvilRadcheck(ByVal username As String, ByVal RoomNo As String) As Boolean

        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")
        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            ' Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
            '& "SERVER=" & databaseip & ";" _
            '& "DATABASE=radius;" _
            '& "UID=radius;" _
            '& "PWD=mysqlsecret;" _
            '& "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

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


    '---------------- Start Elina Gateway -------------------------
    '-------------------- Inserting enpaq database radcheck table
    Private Sub mysql_insertintoradcheck(ByVal user_name As String, ByVal password As String, ByVal RoomNo As String)
        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")

        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            ' Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
            '& "SERVER=" & databaseip & ";" _
            '& "DATABASE=radius;" _
            '& "UID=radius;" _
            '& "PWD=mysqlsecret;" _
            '& "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384


            Dim CommandText As String
            CommandText = "INSERT INTO radcheck (username,attribute,op,value ) VALUES ('" & user_name & "','User-Password',':=','" & password & "');"
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.ExecuteNonQuery()

            ObjElog.write2LogFile(RoomNo, "-------------------- UserName: " & user_name & "----password: " & password & "---Inserted in radcheck table " & vbCrLf)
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
            ' Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
            '& "SERVER=" & databaseip & ";" _
            '& "DATABASE=radius;" _
            '& "UID=radius;" _
            '& "PWD=mysqlsecret;" _
            '& "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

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
            ' Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" _
            '& "SERVER=" & databaseip & ";" _
            '& "DATABASE=radius;" _
            '& "UID=radius;" _
            '& "PWD=mysqlsecret;" _
            '& "OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "insert into radcheck (username,attribute, op, value) values ('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            ObjElog.write2LogFile(RoomNo, "-------------------- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Inserted in radcheck table " & vbCrLf)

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

    '---------------------------  End Elina Gateway

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Return Nothing
    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet
        Return Nothing
    End Function

    Public Function logOut(ByRef userContext As UserContext) As String Implements IPMSService.logOut
        Return Nothing
    End Function

    Public Function upGrade(ByRef userContext As UserContext) As String Implements IPMSService.upGrade
        Return Nothing
    End Function

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class



