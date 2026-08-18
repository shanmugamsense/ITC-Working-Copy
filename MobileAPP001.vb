Imports System.Data.Odbc
Imports System.Configuration


Public Class MobileAPP001
    Implements IPMSService


    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim ObjPlan As New CPlan

        Dim ObjSysConfig As New CSysConfig

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Dim ElinaAutoUsername As String

        If doAuth(userContext) Then


            If userContext.selectedPlanId <= 0 Then
                ObjElog.write2LogFile(userContext.userId, Now() & " --------- Planid is Missing ---------" & vbCrLf)
                Return "PlanId is Missing"
            End If


            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " --------- New Login Process ---------" & vbCrLf _
                                  & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)



            ObjPlan.getPlaninfo(userContext.selectedPlanId)

            Dim accessTime As String
            accessTime = ObjPlan.planTime

            '---------------- START Create userid and password for freeradius  ----
            objLogInOut = LogInOutService.getInstance
            ElinaAutoUsername = objLogInOut.ElinaGetUsername()

            Dim T_Uid As String = userContext.roomNo
            If T_Uid.Contains("+") Then
                T_Uid = T_Uid.Replace("+", "")
            Else
                T_Uid = userContext.roomNo
            End If

            userContext.item("elinaid") = T_Uid & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff") & "M"
            userContext.item("elinapwd") = T_Uid.Trim

            '----------- START Upper Case ---------------
            userContext.item("elinaid") = UCase(userContext.item("elinaid"))
            userContext.item("elinapwd") = UCase(userContext.item("elinapwd"))
            '----------- END Upper Case ---------------

            Dim IsEnableBandwidth As String = Trim(ObjSysConfig.GetConfig("IsEnableBandwidth"))
            Dim IsBelAirAP As String = Trim(ObjSysConfig.GetConfig("IsBelAirAP"))

            Dim BandwidthUpDwn As String = ConfigurationManager.AppSettings("BandwidthUpDwn")

            If BandwidthUpDwn = "" Or BandwidthUpDwn = Nothing Then
                BandwidthUpDwn = "group1"
            End If


            Dim i As Integer
            For i = 0 To 100
                If IsAvilRadcheck(userContext.item("elinaid")) = False Then

                    userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")

                Else
                    InsertUserRT(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)

                    '--------- Insert RadReply table
                    InsertRadReply(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)


                    If UCase(IsEnableBandwidth) = "YES" Then
                        mysql_insertusergroup(userContext.item("elinaid"), BandwidthUpDwn, userContext.roomNo)
                    End If

                    Exit For

                End If
            Next

            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))

            '---------------- END Create userid and password for freeradius  ----

            Return "Success"
        Else
            'coupon not available write the code to diaply error msg 
            Dim tmsg As String

            If userContext.item("errormsg") = "Coupon Not Active" Then
                tmsg = "Coupon Not Active"
            Else
                tmsg = "Invalid User Id / Password.Try again."
            End If

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.CLF)


            Return tmsg

        End If
    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin



        Dim ObjElog1 As LoggerService
        ObjElog1 = LoggerService.gtInstance
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- Re-Login Process --------- ")


        userContext.item("serviceaccess") = SERVICETYPE.CHARGED
        Dim objGuest As GuestService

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

                    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                        ObjElog.write2LogFile(userContext.password, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                    End If

                    Return "MAXDEVREACHED"
                Else

                    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                        ObjElog.write2LogFile(userContext.password, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    End If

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

    Private Sub InsertRadReply_BelAir(ByVal user_name As String, ByVal password As String, ByVal RT As Long, ByVal Logid As String)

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

    Private Sub mysql_insertusergroup(ByVal user_name As String, ByVal bmplanname As String, ByVal RoomNo As String)
        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try


            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "Select Count(*) as IsUserExist from radusergroup where username = '" & user_name & "'"
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsExistElinaUser = myCommand.ExecuteScalar()
            If IsExistElinaUser > 0 Then
                CommandText = "Update radusergroup set groupname = '" & bmplanname & "' where username = '" & user_name & "'"
                myCommand.CommandText = CommandText
                myCommand.ExecuteNonQuery()

                ObjElog.write2LogFile(RoomNo, "------------------ USERGROUP Table Started ------------------" & vbCrLf _
                                 & "-------------------- Updated usergroup UserName: " & user_name & vbCrLf _
                                  & "-------------------- Updated usergroup PlanName: " & bmplanname & vbCrLf)
            Else
                CommandText = "INSERT INTO radusergroup VALUES ('" & user_name & "','" & bmplanname & "',1);"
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

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth


        Dim sqlQuery, Guestname As String
        Dim Result As String

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        Guestname = Replace(userContext.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "Select guestid from guest where GuestCFA0 = '" & userContext.roomNo & "' and GuestCFA1 = '" & Guestname & "' and GuestUserType = 2 AND GuestStatus = 'A'"

        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then

            userContext.item("grcid") = RefResultset("GuestId")
            ' userContext.item("guestName") = RefResultset("GuestName")
            'Return True
            Result = "SUCCESS"
        Else
            'Return False
            Result = "FAILURE"
        End If

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userContext.roomNo, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                & "--------------------  Mobile Number: " & userContext.roomNo & vbCrLf _
                                & "--------------------  OTP: " & Guestname & vbCrLf _
                                & "--------------------  Auth. Status: " & Result & vbCrLf _
                                & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)
        If UCase(Result) = "SUCCESS" Then
            Return True
        Else
            Return False
        End If




    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet


        Dim SQL_query, OldMAC As String
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, GrCId, BillId, PlanId, Rtime As Long
        Dim AccessGranted As Boolean
        Dim Ds As DataSet

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Ctime = Now

        SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                              "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestCFA1 = '" & userContext.guestName & "') " & _
                                      "AND (Guest.GuestCFA0 = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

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

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class