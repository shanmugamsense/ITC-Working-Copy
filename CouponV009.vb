Imports System.Data.Odbc
Imports System.Configuration


Public Class CouponV009
    Implements IPMSService

    Const PMSName As String = "ADC"
    Const PMSVersion As String = "1.1"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""
        Dim billId, loginId As String

        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim ObjPlan As New CPlan
        Dim objBill As BillService

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults
        Dim objElog As LoggerService
        Dim ObjSysConfig As New CSysConfig


        If doAuth(userContext) Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            If userContext.item("usertype") = EUSERTYPE.COUPON Then
                objGuest = GuestService.getInstance
                If userContext.item("couponcount") <= 0 Or Not objGuest.isValidCoupon(userContext) Then
                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.CExp)
                    Return "COUPON EXPIRED"

                End If
            End If


            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password

                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.password, Now() & " --------- New Login Process ---------" & vbCrLf _
                                  & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)
            Else
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " --------- New Login Process ---------" & vbCrLf _
                                  & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)
            End If



            ObjPlan.getPlaninfo_ADC(userContext.selectedPlanId)

            Dim accessTime, TotalBwLimit As String
            accessTime = ObjPlan.planTime
            TotalBwLimit = ObjPlan.PlanMaxUsage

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

            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                userContext.item("elinaid") = userContext.password & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                userContext.item("elinapwd") = T_Uid.Trim
            Else
                userContext.item("elinaid") = T_Uid & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                userContext.item("elinapwd") = T_Uid.Trim
            End If



            '----------- START Upper Case ---------------
            userContext.item("elinaid") = UCase(userContext.item("elinaid"))
            userContext.item("elinapwd") = UCase(userContext.item("elinapwd"))
            '----------- END Upper Case ---------------

            Dim IsEnableBandwidth As String = Trim(ObjSysConfig.GetConfig("IsEnableBandwidth"))
            Dim BandwidthUpDwn As String = ""


            Dim i As Integer
            For i = 0 To 100

                If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                    objElog.write2LogFile(userContext.password, Now() & " --- IsAvilRadcheck ---------" & vbCrLf)
                Else
                    objElog.write2LogFile(userContext.userId, Now() & " --- IsAvilRadcheck ---------" & vbCrLf)
                End If



                If IsAvilRadcheck(userContext.item("elinaid")) = False Then

                    userContext.item("elinaid") = userContext.roomNo & "_" & userContext.guestName & "_" & Now.ToString("ddMMyyyyHHmmssfff")

                Else

                    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                        InsertUserRT(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.password)
                    Else
                        InsertUserRT(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)
                    End If


                    '--------- Insert RadReply table

                    If TotalBwLimit > 0 Then
                        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                            InsertRadReply_BwLimit(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.password, TotalBwLimit)
                        Else
                            InsertRadReply_BwLimit(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo, TotalBwLimit)
                        End If

                    Else
                        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                            InsertRadReply(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.password)
                        Else
                            InsertRadReply(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)
                        End If

                    End If


                    If UCase(IsEnableBandwidth) = "YES" Then

                        Dim T_PlanId As String = "0"
                        If userContext.item("accessgrant") Is Nothing Then
                            T_PlanId = userContext.selectedPlanId
                        Else
                            T_PlanId = userContext.item("planid")
                        End If

                        ObjPlan.getPlaninfo(T_PlanId, "", "")

                        BandwidthUpDwn = ObjPlan.planBWUP

                        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                            mysql_insertusergroup(userContext.item("elinaid"), BandwidthUpDwn, userContext.password)
                        Else
                            mysql_insertusergroup(userContext.item("elinaid"), BandwidthUpDwn, userContext.roomNo)
                        End If

                    End If

                    Exit For

                End If
            Next

            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))

            '---------------- END Create userid and password for freeradius  ----

            If userContext.item("elinaid") = "" Or userContext.item("sessionid") = "" Or userContext.machineId = "" Then
                objElog = LoggerService.gtInstance

                If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                    objElog.write2LogFile(userContext.password, Now() & " --- New Login Check_radpostauth EMPTY" & vbCrLf)
                Else
                    objElog.write2LogFile(userContext.roomNo, Now() & " --- New Login Check_radpostauth EMPTY" & vbCrLf)
                End If

                Return "FAILURE"
            End If

            '--------------------- START Gateway Process ----------------------------
            iGatewayFact = GatewayServiceFactory.getInstance
            iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
            iGatewayResult = iGateway.add(userContext)
            '--------------------- END Gateway Process ----------------------------

            If UCase(iGatewayResult.gtStatus) = "OK" Then


                objElog = LoggerService.gtInstance
                If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                    objElog.write2LogFile(userContext.password, Now() & " -- Gateway Status: SUCCESS" & vbCrLf)
                Else
                    objElog.write2LogFile(userContext.roomNo, Now() & " -- Gateway Status: SUCCESS" & vbCrLf)
                End If


                If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"


                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                If billId = "-1" Then
                    Return "Failure"
                End If

                objGuest = GuestService.getInstance
                objGuest.deleteACoupon(userContext.item("grcid"))

                userContext.item("logintime") = Now

                objLogInOut = LogInOutService.getInstance
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLBPandANS)

                Return "SUCCESS"
            Else
                objElog = LoggerService.gtInstance
                If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                    objElog.write2LogFile(userContext.password, Now() & " -- Gateway Status: FAILURE -- GtErrorStatus: " & iGatewayResult.gtStatus & " GtMessage: " & iGatewayResult.gtErrorMsg & vbCrLf)
                Else
                    objElog.write2LogFile(userContext.roomNo, Now() & " -- Gateway Status: FAILURE -- GtErrorStatus: " & iGatewayResult.gtStatus & " GtMessage: " & iGatewayResult.gtErrorMsg & vbCrLf)
                End If


                Return "Status: " & iGatewayResult.gtStatus & " Message: " & iGatewayResult.gtErrorMsg


            End If

        Else
            Dim tmsg As String = "INVALID CREDENTIAL"

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.ndxRLF)

            Return tmsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim objMail As MailService
        Dim loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults
        Dim objElog As LoggerService

        Dim objSysConfig As New CSysConfig
        Dim ObjElog1 As LoggerService
        ObjElog1 = LoggerService.gtInstance

        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
            ObjElog1.write2LogFile(userContext.password, Now() & " --------- Re-Login Process --------- ")
        Else
            ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- Re-Login Process --------- ")
        End If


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

                    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                        objElog.write2LogFile(userContext.password, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                    Else
                        objElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                    End If

                    Return "MAXDEVREACHED"
                Else

                    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                        objElog.write2LogFile(userContext.password, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    Else
                        objElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    End If

                End If
            End If

        End If

        Dim accessTime, PlanMaxUsage As Long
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

        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
            ObjElog1.write2LogFile(userContext.password, Now() & " --------- RemainingTime:" & accessTime)
        Else
            ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- RemainingTime:" & accessTime)
        End If

        '---------------- START Get UserId and password for re-login  ----
        objGuest = GuestService.getInstance
        objGuest.GetElinaUsrIdAndPwd(userContext)


        '--------- Update RadReply table



        If userContext.item("remaingusage") <> "0" Then
            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                UpdateRadReplyRT_BwLimit(userContext.item("elinaid"), userContext.item("remaingusage"), userContext.password)
            Else
                UpdateRadReplyRT_BwLimit(userContext.item("elinaid"), userContext.item("remaingusage"), userContext.roomNo)
            End If

        Else
            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.password)
            Else
                UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
            End If

        End If

        '---------------- END Get UserId and password for re-login  ----


        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)

        If userContext.item("elinaid") = "" Or userContext.item("sessionid") = "" Or userContext.machineId = "" Then
            objElog = LoggerService.gtInstance
            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                objElog.write2LogFile(userContext.password, Now() & " --- ReLogin Check_radpostauth EMPTY" & vbCrLf)
            Else
                objElog.write2LogFile(userContext.roomNo, Now() & " --- ReLogin Check_radpostauth EMPTY" & vbCrLf)
            End If

            Return "FAILURE"
        End If

        iGatewayResult = iGateway.add(userContext)

        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))

        If UCase(iGatewayResult.gtStatus) = "OK" Then

            objElog = LoggerService.gtInstance
            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                objElog.write2LogFile(userContext.password, Now() & " -- ReLogin Gateway Status: SUCCESS" & vbCrLf)
            Else
                objElog.write2LogFile(userContext.roomNo, Now() & " -- ReLogin Gateway Status: SUCCESS" & vbCrLf)
            End If


            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.loginWithDevLimit(userContext, 1)

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
            Else
                '------- START MAC change option is enable or disable --------
                If UCase(MacChangeOpt) = "NO" Then
                    objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
                Else
                    '-- To delete old mac from nomadix , if the user logs in new laptop
                    iGateway.delete(userContext)

                    objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgS)
                End If
                '------- END MAC change option is enable or disable --------

            End If

            Return "SUCCESS"


        Else
            'ObjElog = LoggerService.gtInstance
            'ObjElog.write2LogFile(userContext.roomNo, Now() & " -- ReLogin PostAuth Status: FAILURE" & vbCrLf)

            'Return "FAILURE"

            objElog = LoggerService.gtInstance
            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                objElog.write2LogFile(userContext.password, Now() & " -- ReLogin  Gateway Status: FAILURE -- GtErrorStatus: " & iGatewayResult.gtStatus & " GtMessage: " & iGatewayResult.gtErrorMsg & vbCrLf)
            Else
                objElog.write2LogFile(userContext.roomNo, Now() & " -- ReLogin  Gateway Status: FAILURE -- GtErrorStatus: " & iGatewayResult.gtStatus & " GtMessage: " & iGatewayResult.gtErrorMsg & vbCrLf)
            End If


            Return "Status: " & iGatewayResult.gtStatus & " Message: " & iGatewayResult.gtErrorMsg

        End If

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

        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            Dim ConnectionString As String

            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = "Provider=MSDASQL;DRIVER={MySQL ODBC 5.2 ANSI Driver};" & DBConnection & ";OPTION=3"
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
                ConnectionString = "DRIVER={MySQL ODBC 5.3 UNICODE Driver};" & DBConnection & ";OPTION=3"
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
                ConnectionString = "DRIVER={MySQL ODBC 5.3 UNICODE Driver};" & DBConnection & ";OPTION=3"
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

    Private Sub InsertRadReply_BwLimit(ByVal user_name As String, ByVal password As String, ByVal RT As Long, ByVal Logid As String, ByVal TotalBwLimit As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try
            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = "DRIVER={MySQL ODBC 5.3 UNICODE Driver};" & DBConnection & ";OPTION=3"
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()

            CommandText = "insert into radreply (username,attribute, op, value) values ('" & user_name & "','Session-Timeout',':=','" & RT & "'), " & _
                                                                                      "('" & user_name & "','ChilliSpot-Max-Total-Octets',':=','" & TotalBwLimit & "');"

            ' CommandText = "insert into radreply (username,attribute, op, value) values ('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            ObjElog.write2LogFile(Logid, Now() & "-- UserName: " & user_name & "---- RemainingTime: " & RT & "----- TotalBWLimit: " & TotalBwLimit & " --- Inserted in radreply table " & vbCrLf)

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
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = "DRIVER={MySQL ODBC 5.3 ANSI Driver};" & DBConnection & ";OPTION=3"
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

    Private Sub UpdateRadReplyRT_BwLimit(ByVal user_name As String, ByVal TotalBWLimit As String, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = "DRIVER={MySQL ODBC 5.3 ANSI Driver};" & DBConnection & ";OPTION=3"
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If


            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "update radreply set value = '" & TotalBWLimit & "' where username = '" & user_name & "' and attribute = 'ChilliSpot-Max-Total-Octets'"

            ObjElog.write2LogFile(Logid, Now() & "-- UserName: " & user_name & "---- TotalBWLimit: " & TotalBWLimit & "----- Updated in radreply table " & vbCrLf)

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

    Private Function FetchTotalUsage(ByVal username As String, ByVal logid As String) As Long

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")

        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim TotalBwUsage As Long
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            Dim ConnectionString As String

            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = "Provider=MSDASQL;DRIVER={MySQL ODBC 5.2 ANSI Driver};" & DBConnection & ";OPTION=3"
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If

            Dim CommandText As String
            CommandText = "select (sum(acctinputoctets) + sum(acctoutputoctets)) as totusage  from radacct where username = '" & username & "' "
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            If Not IsDBNull(myCommand.ExecuteScalar()) Then
                TotalBwUsage = myCommand.ExecuteScalar()
            Else
                TotalBwUsage = 0
            End If

            ObjElog.write2LogFile(logid, Now() & "-- Total Bandwidth Usage: " & TotalBwUsage & vbCrLf)

            myConnection.Close()

            Return TotalBwUsage

        Catch ex As Exception
            Throw ex

        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try

    End Function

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
                ConnectionString = "DRIVER={MySQL ODBC 5.3 ANSI Driver};" & DBConnection & ";OPTION=3"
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

    Private Function Check_radpostauth(ByVal username As String, ByVal Sessionid As String, ByVal MAC As String) As Boolean

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")

        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim IsSuccess As Integer
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            Dim ConnectionString As String

            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = "Provider=MSDASQL;DRIVER={MySQL ODBC 5.2 ANSI Driver};" & DBConnection & ";OPTION=3"
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If



            Dim CommandText As String
            CommandText = "Select Count(*) as IsSuccess from radpostauth where username = '" & username & "' and reply='Access-Accept' and AcctSessionid = '" & Sessionid & "' And CallingStationId = '" & MAC & "'"
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsSuccess = myCommand.ExecuteScalar()
            myConnection.Close()
            If IsSuccess = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Throw ex

        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try

    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth

        Dim sqlQuery As String
        Dim objDbase As DbaseService
        Dim DS As DataSet
        Dim usrId As String = "", usrPwd As String = "", PassengerName As String = "", seatno As String = ""
        Dim paxid As String = ""
        Dim CouponStatus As Boolean = False

        objDbase = DbaseService.getInstance


        If userContext.item("logunorpwd") = "pwd" Then
            sqlQuery = "Select * from Coupons where CouponPassword = '" & userContext.password & "' order by couponid desc"
        Else
            sqlQuery = "Select * from Coupons where CouponUserId = '" & userContext.userId & "' And CouponPassword = '" & userContext.password & "' order by couponid desc"
        End If

        DS = objDbase.DsWithoutUpdate(sqlQuery)

        If DS.Tables(0).Rows.Count > 0 Then
            usrId = DS.Tables(0).Rows(0).Item("CouponUserId")
            usrPwd = DS.Tables(0).Rows(0).Item("CouponPassword")

            If userContext.item("logunorpwd") = "pwd" Then
                UpdateMobileNo(userContext.userId, userContext.password) ' Here save the guest entered mobile number.

                If Not String.IsNullOrEmpty(usrPwd) Then
                    If usrPwd.ToUpper() = userContext.password.ToUpper() Then
                        userContext.selectedPlanId = DS.Tables(0).Rows(0).Item("CouponPlanid")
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

                If Not String.IsNullOrEmpty(usrId) And Not String.IsNullOrEmpty(usrPwd) Then
                    If usrId.ToUpper() = userContext.userId.ToUpper() And usrPwd.ToUpper() = userContext.password.ToUpper() Then
                        userContext.selectedPlanId = DS.Tables(0).Rows(0).Item("CouponPlanid")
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
        ' Dim Guestname As String
        Dim Ds As DataSet
        Dim Guestname As String = ""

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Ctime = Now

        If userContext.item("logunorpwd") = "pwd" Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                        "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        ElseIf userContext.item("logunorpwd") = "seatno" Then '----------- Login from Lounge (SeatNo, SurName)

            Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                                               "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                                       "AND (Guest.GuestRoomNo = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"

        Else
            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                        "AND (CouponUserId = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        End If



        Ds = objDbase.DsWithoutUpdate(SQL_query)

        If Ds.Tables(0).Rows.Count > 0 Then


            If userContext.item("usertype") = EUSERTYPE.ROOM Then
                GrCId = Ds.Tables(0).Rows(0).Item("GuestId")
            Else
                GrCId = Ds.Tables(0).Rows(0).Item("CouponId")
                userContext.item("coupontype") = Ds.Tables(0).Rows(0).Item("CouponType")
                userContext.item("couponcount") = Ds.Tables(0).Rows(0).Item("CouponCount")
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
                    .item("remaingusage") = "0"
                End With


                '--------- START get PlanMaxUsage from plans table ---------------
                Dim PlanMaxUsage, TotUsedBW, RemainUsage As Long

                Dim objPlan2 As New CPlan
                objPlan2.getPlaninfo_ADC(PlanId)
                PlanMaxUsage = objPlan2.PlanMaxUsage
                '--------- END get PlanMaxUsage from plans table -----------------

                '---------------- START Get UserId and password for re-login  ----
                If PlanMaxUsage > 0 Then
                    Dim objGuest As GuestService
                    objGuest = GuestService.getInstance
                    objGuest.GetElinaUsrIdAndPwd(userContext)

                    TotUsedBW = FetchTotalUsage(userContext.item("elinaid"), userContext.roomNo)
                    RemainUsage = PlanMaxUsage - TotUsedBW
                    If RemainUsage <= 0 Then
                        userContext.item("remaingusage") = "0"

                        Dim ObjElog As LoggerService
                        ObjElog = LoggerService.gtInstance
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Maximum Usage limit reached. -- Allowed: " & (PlanMaxUsage / 1000 / 1000) & " MB --- Used: " & (TotUsedBW / 1000 / 1000) & " MB" & vbCrLf)

                        Return 0
                    Else
                        userContext.item("remaingusage") = RemainUsage
                    End If
                End If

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

    Private Sub UpdateMobileNo(ByVal MobileNo As String, ByVal Pwd As String)
        Dim sql_query As String
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Try
            objDbase = DbaseService.getInstance
            sql_query = "update Coupons set CouponUserId = '" & MobileNo & "' Where CouponPassword='" & Pwd & "' and couponcount = 1"
            objDbase.insertUpdateDelete(sql_query)
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateMobileNo", ex)

            logger.write2LogFile("EX-UpdateMobileNo", sql_query)

            Exit Sub
        End Try

    End Sub

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class