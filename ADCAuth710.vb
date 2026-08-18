Imports System.Data.Odbc
Imports System.Configuration


Public Class ADCAuth710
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


        If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

        If userContext.item("usertype") = EUSERTYPE.COUPON Then
            objGuest = GuestService.getInstance
            If userContext.item("couponcount") <= 0 Or Not objGuest.isValidCoupon_MySql_Coupon(userContext) Then
                'objMail = MailService.getInstance
                'objMail.SendAdminMail(userContext, ErrTypes.CExp)
                Return "COUPON EXPIRED"

            End If
        End If

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userContext.roomNo, Now() & " --- New Login Process ---------" & vbCrLf _
                          & "-----------------------  Plan: " & userContext.selectedPlanId & vbCrLf)


        '----------------------- START Blocked For Pay Plans-------------------------------------
        Dim EnableRNBlock As String = Trim(ObjSysConfig.GetConfig("EnableRoomBlock"))

        If UCase(userContext.item("loginfrom")) <> "FREE" Then 'FREE means --Complimentary login.No Need to check the block
            If UCase(EnableRNBlock) = "YES" Then

                Dim Planid As String = ObjSysConfig.GetConfig("PaymentGwProPlanid")

                If Trim(Planid) = Trim(userContext.selectedPlanId) Then
                    Dim ObjBlockRoom As BlockRoom
                    ObjBlockRoom = BlockRoom.getInstance

                    If ObjBlockRoom.IsBlocked_PaymentGwt_MySql(userContext.roomNo, userContext.item("usertype")) Then
                        Return "BLOCKED"
                    End If
                End If

            End If
        End If

        '----------------------- END Blocked  For Pay Plans -------------------------------------

        '----------------------- START Blocked For FREE Plans-------------------------------------
        Dim EnableRNBlockFree As String = Trim(ObjSysConfig.GetConfig("EnableRoomBlockForFree"))
        If UCase(EnableRNBlockFree) = "YES" Then

            Dim FreePlanid As String = ObjSysConfig.GetConfig("DftFreePlanId")

            If Trim(FreePlanid) = Trim(userContext.selectedPlanId) Then
                Dim ObjBlockRoom As BlockRoom
                ObjBlockRoom = BlockRoom.getInstance

                If ObjBlockRoom.IsBlocked_Free_MySql(userContext.roomNo, userContext.item("usertype"), FreePlanid) Then
                    Return "FREE BLOCKED"
                End If
            End If

        End If

        '----------------------- END Blocked  For FREE Plans -------------------------------------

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


        If userContext.item("usertype") <> EUSERTYPE.COUPON Then
            objGuest = GuestService.getInstance
            guestId = objGuest.NewGuest_MySql(userContext)
            userContext.item("grcid") = guestId
        End If

        If userContext.item("grcid") = Nothing Or userContext.item("grcid") = "" Then

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " --- GuestId EMPTY ---------" & vbCrLf)
            Return "FAILURE"
        Else

            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd_PaymentGWT_MySql(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"), userContext.machineId, userContext.item("vlanid"), userContext.item("nasid"))

            Return "SUCCESS"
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

        If userContext.item("loginbycookie") = False Then

            '--------- START get Planid from plans table ---------------
            Dim objPlan2 As New CPlan
            Dim MaxDevLimit As String
            objPlan2.getPlaninfo(userContext.item("planid"), "", "")
            MaxDevLimit = objPlan2.TotalConCurrentDev
            '--------- END get Planid from plans table -----------------

            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxDevLimit = "" Then MaxDevLimit = "0"

                objElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                    objElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)

                    Return "MAXDEVREACHED"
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


        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
            ' UpdateUserRT(userContext.item("elinaid"), accessTime, userContext.password)

            '--------- Update RadReply table
            UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.password)
        Else
            ' UpdateUserRT(userContext.item("elinaid"), accessTime, userContext.roomNo)

            '--------- Update RadReply table
            UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
        End If

        '---------------- END Get UserId and password for re-login  ----

        Return "SUCCESS"


    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth

        Dim sqlQuery As String
        Dim objDbase As DbaseService
        Dim DS As DataSet
        Dim usrId As String = "", usrPwd As String = "", PassengerName As String = "", seatno As String = ""
        Dim paxid As String = ""
        Dim CouponStatus As Boolean = False

        objDbase = DbaseService.getInstance
        sqlQuery = "Select * from Coupons where CouponUserId = '" & userContext.userId & "' And CouponPassword = '" & userContext.password & "' order by couponid desc"

        DS = objDbase.DsWithoutUpdate(sqlQuery)

        If DS.Tables(0).Rows.Count > 0 Then
            usrId = DS.Tables(0).Rows(0).Item("CouponUserId")
            usrPwd = DS.Tables(0).Rows(0).Item("CouponPassword")

            If Not String.IsNullOrEmpty(usrId) And Not String.IsNullOrEmpty(usrPwd) Then
                If usrId.ToUpper() = userContext.userId.ToUpper() And usrPwd.ToUpper() = userContext.password.ToUpper() Then

                    If userContext.item("loginfrom") <> "planselection" Then
                        userContext.selectedPlanId = DS.Tables(0).Rows(0).Item("CouponPlanid")
                    End If

                    userContext.item("grcid") = DS.Tables(0).Rows(0).Item("CouponId")
                    userContext.item("couponcount") = DS.Tables(0).Rows(0).Item("CouponCount")
                    userContext.item("coupontype") = DS.Tables(0).Rows(0).Item("CouponType")
                    Return True

                Else
                    Return False

                End If
            Else
                Return False
            End If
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

        Dim objBill As BillService


        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance
        Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation


        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        '-------------------- START If Device limit reached, Forece to Call NEW login ---------
        If UCase(userContext.item("loginfrom")) = "PAYRESPONSE" Or UCase(userContext.item("loginfrom")) = "PLANSELECTION" Then

            userContext.item("accessgrant") = Nothing
            ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

            Return 0

        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------

        Ctime = Now
        Dim T_CurDate As String = ""
        T_CurDate = Format(Ctime, "yyyy-MM-dd HH:mm:ss")


        objDbase = DbaseService.getInstance

        If userContext.item("usertype") = EUSERTYPE.COUPON Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                  "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                         "AND (CouponUserId = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginId DESC"

        Else
            If userContext.item("loginbycookie") = True Then
                SQL_query = "SELECT * FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId " & _
                                 " WHERE ((LogDetails.LoginType = " & PMSBill.PAYMENTGWT & ") AND (Guest.GuestCFA1 = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                                        " AND (Guest.GuestCFA0 = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId" & _
                                    " WHERE ((LogDetails.LoginType = " & PMSBill.PAYMENTGWT & ") AND (Guest.GuestCFA1 = '" & Guestname & "') " & _
                                              " AND (Guest.GuestCFA0 = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
            End If
        End If




        Ds = objDbase.DsWithoutUpdate(SQL_query)

        If Ds.Tables(0).Rows.Count > 0 Then

            If userContext.item("usertype") = EUSERTYPE.COUPON Then
                GrCId = Ds.Tables(0).Rows(0).Item("CouponId")
            Else
                GrCId = Ds.Tables(0).Rows(0).Item("GuestId")
            End If


            If Not IsDBNull(Ds.Tables(0).Rows(0).Item("LogoutTime")) Then
                Otime = Ds.Tables(0).Rows(0).Item("LogoutTime")
            Else
                Otime = #1/1/1970#
            End If

            Itime = Ds.Tables(0).Rows(0).Item("LoginTime")
            Etime = Ds.Tables(0).Rows(0).Item("LoginExpTime")
            Accesstime = Ds.Tables(0).Rows(0).Item("LoginPlanTime")
            BillId = Ds.Tables(0).Rows(0).Item("LoginBillId")

            '------------ START Get PlanID ----------------
            objBill = BillService.getInstance
            PlanId = objBill.FetchPlanid(BillId)

            ' PlanId = Ds.Tables(0).Rows(0).Item("BillPlanId")
            '------------ END Get PlanID ----------------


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