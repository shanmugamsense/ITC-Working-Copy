Imports System.Data.Odbc
Imports System.Configuration
Imports TekRadiusV1


Public Class IDSPMSWithMiFiV1
    Implements IPMSService

    Const PMSName As String = "ADC"
    Const PMSVersion As String = "1.2"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin


        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""

        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim ObjPlan As New CPlan

        Dim objElog As LoggerService
        Dim ObjSysConfig As New CSysConfig
        Dim guestId As String


        '----------------------- START Blocked Room -------------------------------------
        Dim EnableRNBlock As String = Trim(ObjSysConfig.GetConfig("EnableRoomBlock"))

        If UCase(EnableRNBlock) = "YES" Then
            Dim ObjBlockRoom As BlockRoom
            ObjBlockRoom = BlockRoom.getInstance

            If ObjBlockRoom.IsBlocked(userContext.roomNo) Then
                Return "ROOM BLOCKED"
            End If
        End If
        '----------------------- END Blocked Room ------------------------------------------

        Dim AuthStatus As Boolean = doAuth(userContext)


        '----------------------- START FREE ROOM ACCESS  -------------------------------------
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)
        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE
        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
        End If
        '----------------------- END FREE ROOM ACCESS  -------------------------------------

        If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"


        If AuthStatus Then

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " --- New Login Process ---------" & vbCrLf _
                              & "-----------------------  Plan: " & userContext.selectedPlanId & vbCrLf)


            '---------------- START Create userid and password for freeradius  ----
            Dim ElinaAutoUsername As String = ""
            objLogInOut = LogInOutService.getInstance
            ElinaAutoUsername = objLogInOut.ElinaGetUsername()


            Dim T_Uid As String = userContext.roomNo
            If T_Uid.Contains("+") Then
                T_Uid = T_Uid.Replace("+", "")
            Else
                T_Uid = userContext.roomNo
            End If

            userContext.item("elinaid") = T_Uid & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
            userContext.item("elinapwd") = T_Uid.Trim


            '----------- START Upper Case ---------------
            userContext.item("elinaid") = UCase(userContext.item("elinaid"))
            userContext.item("elinapwd") = UCase(userContext.item("elinapwd"))
            '----------- END Upper Case ---------------

            '---------------- END Create userid and password for freeradius  ----

            ObjPlan.getPlaninfo(userContext.selectedPlanId)

            Dim accessTime As String
            accessTime = ObjPlan.planTime


            Dim IsEnableBandwidth As String = Trim(ObjSysConfig.GetConfig("IsEnableBandwidth"))
            Dim IsBelAirAP As String = Trim(ObjSysConfig.GetConfig("IsBelAirAP"))

            Dim BandwidthUpDwn As String = ConfigurationManager.AppSettings("BandwidthUpDwn")

            If BandwidthUpDwn = "" Or BandwidthUpDwn = Nothing Then
                BandwidthUpDwn = "group1"
            End If

            Dim RadiusType As String = ConfigurationManager.AppSettings("RadiusType")

            If UCase(RadiusType) = "TEKRADIUS" Then

                Dim occurence As Integer

                Dim planValidity As Long
                Dim Bandwidth As Integer

                Dim obj_tekRadius As TekRadius
                obj_tekRadius = TekRadius.getInstance

                ''userName = userContext.userId & "_" & userContext.item("guestName") & "_" & Now.ToString("ddMMHHmmss")
                'userName = userContext.userId & "_" & Now.ToString("ddMMHHmmss")
                'userpassword = userContext.password 'Coupon password

                Dim TotalUsers As String = ObjSysConfig.GetConfig("TotalConcurUsers")

                occurence = obj_tekRadius.Check_user(userContext.item("elinaid"))


                planValidity = ObjPlan.planValidity
                Bandwidth = ObjPlan.planBWDN

                If occurence < 1 Then

                    If UCase(IsEnableBandwidth) = "YES" Then
                        obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, planValidity, TotalUsers, Bandwidth)
                    Else
                        obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, planValidity, TotalUsers)
                    End If


                    objElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                                & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                                                & "-------------------- Bandwidth      : " & Bandwidth & vbCrLf _
                                                & "-------------------- Successfully inserted" & vbCrLf)
                Else

                    objElog.write2LogFile(userContext.userId, Now() & " -- Radius Already Existing" & vbCrLf _
                                                & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf)
                End If
                ''''''''''Here I have to conform user name success fully inserted or not
            Else

                Dim i As Integer
                For i = 0 To 100

                    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                        objElog.write2LogFile(userContext.password, Now() & " --- IsAvilRadcheck ---------" & vbCrLf)
                    Else
                        objElog.write2LogFile(userContext.userId, Now() & " --- IsAvilRadcheck ---------" & vbCrLf)
                    End If


                    If IsAvilRadcheck(userContext.item("elinaid")) = False Then

                        userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")

                    Else
                        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                            InsertUserRT(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.password)

                            InsertRadReply(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.password)

                            If UCase(IsEnableBandwidth) = "YES" Then
                                mysql_insertusergroup(userContext.item("elinaid"), BandwidthUpDwn, userContext.password)
                            End If

                        Else
                            InsertUserRT(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)

                            '--------- Insert RadReply table
                            InsertRadReply(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)


                            If UCase(IsEnableBandwidth) = "YES" Then
                                mysql_insertusergroup(userContext.item("elinaid"), BandwidthUpDwn, userContext.roomNo)
                            End If

                        End If

                        Exit For

                    End If
                Next
            End If



            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))

            Return "SUCCESS"

        Else
            'Guest infomation not present in database 
            Dim tmsg As String
            tmsg = "INVALID CREDENTIAL"

            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, tmsg)

            Dim objMail As MailService
            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.RREGLF)

            Return tmsg
        End If


    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim objElog As LoggerService

        Dim objSysConfig As New CSysConfig
        Dim ObjElog1 As LoggerService

        ObjElog1 = LoggerService.gtInstance
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --- Re-Login Process --------- ")


        userContext.item("serviceaccess") = SERVICETYPE.CHARGED
        Dim objGuest As GuestService

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        '--------- START get Planid from plans table ---------------
        Dim objPlan2 As New CPlan
        Dim MaxDevLimit, MaxMACLimit As String
        objPlan2.getPlaninfo(userContext.item("planid"), "", "")
        MaxDevLimit = objPlan2.TotalConCurrentDev
        MaxMACLimit = MaxDevLimit
        '--------- END get Planid from plans table -----------------

        If userContext.pmsVersion = "8.1.2" Then  '------- Device Limitation 
            If userContext.item("loginbycookie") = False Then

                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    objElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                        objElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                        userContext.item("devreachmsg") = "MAXDEVREACHED"

                        Return "MAXDEVREACHED"
                    Else
                        objElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)

                    End If
                End If

            End If
        ElseIf userContext.pmsVersion = "8.1.3" Then '------- MAC Limitation

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"

                objElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                    objElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                    userContext.item("devreachmsg") = "MAXMACREACHED"

                    Return "MAXMACREACHED"
                Else
                    objElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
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
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --- RemainingTime:" & accessTime)


        '---------------- START Get UserId and password for re-login  ----
        objGuest = GuestService.getInstance
        objGuest.GetElinaUsrIdAndPwd(userContext)



        Dim RadiusType As String = ConfigurationManager.AppSettings("RadiusType")

        If UCase(RadiusType) = "TEKRADIUS" Then

            Dim obj_tekRadius As TekRadius
            obj_tekRadius = TekRadius.getInstance
            Dim temp_username As String = userContext.item("elinaid")
            obj_tekRadius.UpdateUser(temp_username, accessTime)


            ObjElog1.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                        & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                        & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                                        & "-------------------- Radius RemainingTime  : " & accessTime & vbCrLf _
                                        & "-------------------- Successfully Updated" & vbCrLf)
        Else
            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password

                '--------- Update RadReply table
                UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.password)
            Else
                '--------- Update RadReply table
                UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
            End If
            '---------------- END Get UserId and password for re-login  ----
        End If



        Return "SUCCESS"


    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Dim sqlQuery As String
        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "Select guestid, GuestName from guest where GuestRoomNo = '" & userContext.roomNo & "' and GuestRegCode = '" & userContext.regCode & "' and GuestStatus = 'A'"

        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then

            userContext.item("grcid") = RefResultset("GuestId")
            userContext.item("guestName") = RefResultset("GuestName")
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
        Dim Guestname As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance
        Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

        Ctime = Now

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        '-------------------- START If Device limit reached, Forece to Call NEW login ---------
        If UCase(userContext.item("devreachmsg")) = "MAXDEVREACHED" Then

            If objLogInOut.MACBasedRT_RN_RegCode(userContext.roomNo, userContext.regCode, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                userContext.item("accessgrant") = Nothing
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

                Return 0

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call Re-Login " & vbCrLf)
            End If
        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------

        objDbase = DbaseService.getInstance


        If userContext.item("loginbycookie") = True Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                         "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (GuestRegCode = '" & userContext.regCode & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                         "AND LogDetails.LoginExpTime > GETDATE()) ORDER BY  LogDetails.LoginId DESC"

        ElseIf objLogInOut.MACBasedRT_RN_RegCode(userContext.roomNo, userContext.regCode, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                       "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (GuestRegCode = '" & userContext.regCode & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
                       "AND LogDetails.LoginExpTime > GETDATE()) ORDER BY  LogDetails.LoginId DESC"

        Else

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                    "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (GuestRegCode = '" & userContext.regCode & "') " & _
                    "AND LogDetails.LoginExpTime > GETDATE()) ORDER BY  LogDetails.LoginId DESC"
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

        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            Dim ConnectionString As String

            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = DBConnection
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If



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
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String

            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = DBConnection
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            'CommandText = "insert into radcheck (username,attribute, op, value) values ('" & user_name & "','User-Password',':=','" & password & "'), " & _
            '                                    "('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            CommandText = "insert into radcheck (username,attribute, op, value) values ('" & user_name & "','User-Password',':=','" & password & "');"

            ObjElog.write2LogFile(Logid, Now() & "-- UserName: " & user_name & "---- Password: " & password & "----- Inserted in radcheck table " & vbCrLf)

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
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try
            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = DBConnection
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()

            CommandText = "insert into radreply (username,attribute, op, value) values ('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            ObjElog.write2LogFile(Logid, Now() & "-- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Inserted in radreply table " & vbCrLf)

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
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try


            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = DBConnection
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If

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

                ObjElog.write2LogFile(RoomNo, Now() & "-- USERGROUP Table Started ------------------" & vbCrLf _
                                 & "-------------------- Updated usergroup UserName: " & user_name & vbCrLf _
                                  & "-------------------- Updated usergroup PlanName: " & bmplanname & vbCrLf)
            Else
                CommandText = "INSERT INTO radusergroup VALUES ('" & user_name & "','" & bmplanname & "',1);"
                myCommand.CommandText = CommandText
                myCommand.ExecuteNonQuery()

                ObjElog.write2LogFile(RoomNo, Now() & "-- USERGROUP Table Started ------------------" & vbCrLf _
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

    Private Sub UpdateRadReplyRT(ByVal user_name As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = DBConnection
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If


            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "update radreply set value = '" & RT & "' where username = '" & user_name & "' and attribute = 'Session-Timeout'"

            ObjElog.write2LogFile(Logid, Now() & "-- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Updated in radreply table " & vbCrLf)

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