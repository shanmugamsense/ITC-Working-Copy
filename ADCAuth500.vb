Imports System.Data.Odbc
Imports System.Configuration


Public Class ADCAuth500
    Implements IPMSService


    Const PMSName As String = "ADC"
    Const PMSVersion As String = "1.1"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""
        Dim guestId As String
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

        '----------------------- START FREE ROOM ACCESS  -------------------------------------
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)
        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE
        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
        End If
        '----------------------- END FREE ROOM ACCESS  -------------------------------------

        If userContext.item("charge") <> "YES" Then
            doAuth(userContext)
        End If

        '------- Authendication Posting ErrorCode and Error Message -------
        pmsRCode = userContext.item("errorcode")
        pmsRMessage = userContext.item("errormsg")
        '------- Authendication Posting ErrorCode and Error Message -------

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userContext.roomNo, Now() & " -- Auth Return Code:" & pmsRCode & " --- Auth Return Msg:" & pmsRMessage)


        If pmsRCode = "-1" Or pmsRCode = "15" Or UCase(pmsRMessage) = "BILL LOCKED" Then
            userContext.item("errorcode") = "15"
            pmsRCode = "15"
        End If


        If pmsRCode = "0" Or pmsRCode = "15" Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            '----------- For populate the ElinaUser Table 
            If pmsRCode = "0" Or pmsRCode = "15" Then
                objGuest = GuestService.getInstance
                guestId = objGuest.NewGuest(userContext)
                userContext.item("grcid") = guestId
            End If


            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance

            objElog.write2LogFile(userContext.roomNo, Now() & " --------- New Login Process ---------" & vbCrLf _
                              & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)


            ObjPlan.getPlaninfo(userContext.selectedPlanId)

            Dim accessTime As String
            accessTime = ObjPlan.planTime

            '---------------- START Create userid and password for freeradius  ----
            'objLogInOut = LogInOutService.getInstance
            'ElinaAutoUsername = objLogInOut.ElinaGetUsername()


            userContext.item("elinaid") = userContext.roomNo & "_" & userContext.guestName & "_" & Now.ToString("ddMMyyyyHHmmssfff")
            userContext.item("elinapwd") = userContext.roomNo.Trim

            userContext.item("elinaid") = Trim(Replace(userContext.item("elinaid"), " ", "_"))
            userContext.item("elinapwd") = Trim(Replace(userContext.item("elinapwd"), " ", "_"))

            '----------- START Upper Case ---------------
            userContext.item("elinaid") = UCase(userContext.item("elinaid"))
            userContext.item("elinapwd") = UCase(userContext.item("elinapwd"))
            '----------- END Upper Case ---------------

            Dim IsEnableBandwidth As String = Trim(ObjSysConfig.GetConfig("IsEnableBandwidth"))
            Dim BandwidthUpDwn As String = ""


            Dim i As Integer
            For i = 0 To 100

                objElog.write2LogFile(userContext.userId, Now() & " --- IsAvilRadcheck ---------" & vbCrLf)

                If IsAvilRadcheck(userContext.item("elinaid")) = False Then

                    userContext.item("elinaid") = userContext.roomNo & "_" & userContext.guestName & "_" & Now.ToString("ddMMyyyyHHmmssfff")

                Else

                    InsertUserRT(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)

                    '--------- Insert RadReply table
                    InsertRadReply(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)

                    If UCase(IsEnableBandwidth) = "YES" Then

                        Dim T_PlanId As String = "0"
                        Dim FreePlanId As String = ObjSysConfig.GetConfig("FreePlanId")
                        If userContext.item("accessgrant") Is Nothing Then
                            T_PlanId = userContext.selectedPlanId
                        Else
                            T_PlanId = userContext.item("planid")
                        End If

                        If (T_PlanId = FreePlanId) Then
                            ObjPlan.getPlaninfo(FreePlanId, "", "")
                        Else
                            ObjPlan.getPlaninfo(T_PlanId, "", "")
                        End If

                        BandwidthUpDwn = ObjPlan.planBWUP

                        mysql_insertusergroup(userContext.item("elinaid"), BandwidthUpDwn, userContext.roomNo)
                    End If

                    Exit For

                End If
            Next

            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))

            '---------------- END Create userid and password for freeradius  ----

            If userContext.item("elinaid") = "" Or userContext.machineId = "" Then
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " --- New Credential Missed Uid:" & userContext.item("elinaid") & "-- MAC:" & userContext.machineId & vbCrLf)
                Return "FAILURE"
            End If

            '--------------------- START Gateway Process ----------------------------
            iGatewayFact = GatewayServiceFactory.getInstance
            iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
            iGatewayResult = iGateway.add(userContext)
            '--------------------- END Gateway Process ----------------------------

            If UCase(iGatewayResult.gtStatus) = "OK" Then


                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " -- Gateway Status: SUCCESS" & vbCrLf)

                If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

                BillToPMS(userContext)

                '------- Bill Posting ErrorCode and Error Message -------
                If pmsRCode = "-1" And UCase(pmsRMessage) = "/POSTING REFUSED" Then
                    pmsRCode = "15"
                    userContext.item("errorcode") = "15"
                    pmsRMessage = pmsRMessage
                End If
                '------- Bill Posting ErrorCode and Error Message -------
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " -- Bill Return Code:" & pmsRCode & " -- Bill Return Msg:" & pmsRMessage)

                If pmsRCode = "-1" Or pmsRCode = "15" Or UCase(pmsRMessage) = "BILL LOCKED" Then
                    userContext.item("errorcode") = "15"
                    pmsRCode = "15"
                End If

                objGuest = GuestService.getInstance
                guestId = objGuest.NewGuest(userContext)
                userContext.item("grcid") = guestId

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                userContext.item("logintime") = Now

                objLogInOut = LogInOutService.getInstance
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLBPandANS)

                Return "SUCCESS"
            Else
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " -- Gateway Status: FAILURE -- GtErrorStatus: " & iGatewayResult.gtStatus & " GtMessage: " & iGatewayResult.gtErrorMsg & vbCrLf)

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

        Dim loginId As String

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objMail As MailService
        Dim objSysConfig As New CSysConfig
        Dim ObjElog As LoggerService

        ObjElog = LoggerService.gtInstance
        ObjElog.write2LogFile(userContext.roomNo, Now() & " --------- Re-Login Process --------- ")


        userContext.item("serviceaccess") = SERVICETYPE.CHARGED
        Dim objGuest As GuestService

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance
        Dim objPlan As New CPlan

        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))

        If userContext.item("loginbycookie") = False Then

            If userContext.item("upgrade") = "" Or userContext.item("upgrade") = Nothing Then

                '--------- START get Planid from plans table ---------------

                Dim MaxDevLimit As String
                objPlan.getPlaninfo(userContext.item("planid"), "", "")
                MaxDevLimit = objPlan.TotalConCurrentDev
                '--------- END get Planid from plans table -----------------

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"


                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then


                        If UCase(objSysConfig.GetConfig("FreePlanId")) = UCase(userContext.item("planid")) Then
                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** FREE Plan Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                            userContext.item("devreachmsg") = "MAXDEVREACHED"
                            Return "FREE OVER"

                        ElseIf UCase(objSysConfig.GetConfig("PremiumFreePlanId")) = UCase(userContext.item("planid")) Then
                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** PREMIUM Plan Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                            userContext.item("devreachmsg") = "MAXDEVREACHED"
                            Return "PREMIUM FREE OVER"

                        Else
                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                            userContext.item("devreachmsg") = "MAXDEVREACHED"
                            Return "MAXDEVREACHED"
                        End If



                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    End If
                End If
            Else
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
            End If

        End If



        Dim accessTime As Long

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


        ObjElog = LoggerService.gtInstance
        ObjElog.write2LogFile(userContext.roomNo, Now() & " --------- RemainingTime:" & accessTime)

        If userContext.item("loginbycookie") = True Then

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If

        '---------------- START Get UserId and password for re-login  ----
        objGuest = GuestService.getInstance
        objGuest.GetElinaUsrIdAndPwd(userContext)


        '--------- Update RadReply table
        UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.roomNo)

        '---------------- END Get UserId and password for re-login  ----


        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        If userContext.item("tempupgrade") = "upgrade" Then
            iGatewayResult = iGateway.update(userContext)
        Else
            If userContext.item("elinaid") = "" Or userContext.machineId = "" Then
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.roomNo, Now() & " --- ReLogin Credential Missed Uid:" & userContext.item("elinaid") & "-- MAC:" & userContext.machineId & vbCrLf)
                Return "FAILURE"
            End If

            iGatewayResult = iGateway.add(userContext)
        End If




        If UCase(iGatewayResult.gtStatus) = "OK" Then

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " -- ReLogin Gateway Status: SUCCESS" & vbCrLf)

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

            'ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
            '    userContext.item("logintime") = Now

            '    objLogInOut = LogInOutService.getInstance
            '    loginId = objLogInOut.loginWithDevLimit(userContext, 0)

            '    objMail = MailService.getInstance

            '    If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
            '        objMail.SendAdminMail(userContext, ErrTypes.RReLF)
            '    Else
            '        objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgF)
            '    End If


            '    Return "FAILURE"
        Else
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " -- ReLogin  Gateway Status: FAILURE -- GtErrorStatus: " & iGatewayResult.gtStatus & " GtMessage: " & iGatewayResult.gtErrorMsg & vbCrLf)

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

    Private Sub BillToPMS(ByRef userCntxt As UserContext)

        Dim objSysConfig As New CSysConfig
        Dim FrOLname As String = Trim(objSysConfig.GetConfig("FrOLNameLen"))
        Dim IsEnableReleaseMode As String = Trim(objSysConfig.GetConfig("IsEnableReleaseMode"))

        Dim Pms_Lastname As String
        Dim roomno As String
        If FrOLname <= 0 Then
            FrOLname = 15
        End If
        Pms_Lastname = Mid(userCntxt.guestName, 1, FrOLname)
        roomno = userCntxt.roomNo

        Dim ServiceTax, LuxuryTax, PlanAmount As Double
        Dim PAmt, PAmtWithTax, PAmtStax, PAmtLTax As String

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        '------- START Get record number ---------------
        Dim Recordno As Integer
        Recordno = objLogInOut.GenTransId(roomno, Pms_Lastname)

        If Recordno = -1 Then

            userCntxt.item("errorcode") = "-1"
            userCntxt.item("errormsg") = "TransactionId Is Empty"
            Exit Sub
        End If
        '------- END Get record number ---------------

        Dim GuestPosition As String = userCntxt.item("guestposition")
        If GuestPosition = "-1" Then
            userCntxt.item("errorcode") = "7"
            userCntxt.item("errormsg") = "GUEST POSITION IS EMPTY"

            Exit Sub
        End If

        Dim ObjPlan As New CPlan

        Dim ObjLog As LoggerService
        ObjLog = LoggerService.gtInstance

        If ObjPlan.getPlaninfo(userCntxt.selectedPlanId) Then

            Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")

            If userCntxt.selectedPlanId = LSGPlanId.ToString Then
                PlanAmount = userCntxt.item("billamount")
            Else
                PlanAmount = ObjPlan.planAmount
            End If


            ServiceTax = CDbl(objSysConfig.GetConfig("ServiceTax"))
            LuxuryTax = CDbl(objSysConfig.GetConfig("LuxuaryTax"))


            PAmt = FormatAmount(PlanAmount)
            PAmtStax = FormatAmount(CalTax(PlanAmount, ServiceTax))
            PAmtLTax = FormatAmount(CalTax(PlanAmount, LuxuryTax))
            PAmtWithTax = FormatAmount(CDbl(PAmtLTax) + CDbl(PAmtStax) + PlanAmount)


            ObjLog.write2LogFile(roomno, "======================== Bill Posting Started ================" & vbCrLf & vbCrLf _
               & Now() & " -- Request for Bill Post" & vbCrLf _
               & "----------------------  Room Number: " & roomno & vbCrLf _
               & "----------------------  Guest Name: " & Pms_Lastname & vbCrLf _
               & "----------------------  Plan Amount: " & PAmt & vbCrLf _
               & "----------------------  Service Tax: " & PAmtStax & vbCrLf _
               & "----------------------  Luxury Tax: " & LuxuryTax & vbCrLf _
               & "----------------------  PAmtWithTax: " & PAmtWithTax & vbCrLf _
               & "----------------------  Recordno: " & Recordno & vbCrLf)


            If UCase(IsEnableReleaseMode) = "NO" Then
                ObjLog.write2LogFile(roomno, "--- IsEnableReleaseMode: NO" & vbCrLf)

                userCntxt.item("errorcode") = "0"
                userCntxt.item("errormsg") = "Success"

            Else
                Dim PostingRes() As String = {"-1", "-1"}
                Dim PMSV2 As New FidelioSMSV2Result.FidelioSMSV2Result
                PostingRes = PMSV2.BillToPMS(Pms_Lastname, roomno, GuestPosition, PAmtWithTax, CStr(FormatNumber(PAmt, 2, , , TriState.False)), PAmtStax, PAmtLTax, Recordno)

                userCntxt.item("errorcode") = PostingRes(0)
                userCntxt.item("errormsg") = PostingRes(1)
            End If

            ObjLog.write2LogFile(roomno, "======================== Bill Posting Finished ================" & vbCrLf & vbCrLf)

        Else
            ObjLog.write2LogFile(roomno, "------------------Error in get plan amount-----------------" & vbCrLf & vbCrLf)
            userCntxt.item("errorcode") = "-1"
            userCntxt.item("errormsg") = "Error In Get Plan Amount"
            Exit Sub
        End If


    End Sub

    Function CalTax(ByVal PAmount As Double, ByVal TaxinPercentage As Double) As Double
        Return (PAmount * TaxinPercentage / 100)
    End Function

    Function FormatAmount(ByVal Amount As Double) As String
        Return CStr(FormatNumber(Amount, 2, , , TriState.False))
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth

        Dim Lastname As String
        Dim objSysConfig As New CSysConfig
        Dim FrOLname As String = Trim(objSysConfig.GetConfig("FrOLNameLen"))
        Dim IsEnableReleaseMode As String = Trim(objSysConfig.GetConfig("IsEnableReleaseMode"))

        If FrOLname <= 0 Then
            FrOLname = 16
        End If

        Lastname = Mid(userContext.guestName, 1, FrOLname)

        Try

            Dim AuthRes() As String = {"-1", "-1", "-1"}
            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, "======================== Authentication Started ==============" & vbCrLf & vbCrLf _
            & Now() & " -- Room Number: " & userContext.roomNo & vbCrLf _
            & "------------------------ Guest Name: " & Lastname & vbCrLf _
            & "------------------------ MAC: " & userContext.machineId & vbCrLf)


            If UCase(IsEnableReleaseMode) = "NO" Then

                objElog.write2LogFile(userContext.roomNo, "--- IsEnableReleaseMode: NO" & vbCrLf)

                userContext.item("errorcode") = "15"
                userContext.item("errormsg") = "Success"
                userContext.item("guestposition") = "1"
            Else

                Dim PMSV2 As New FidelioSMSV2Result.FidelioSMSV2Result
                AuthRes = PMSV2.Authentication(userContext.roomNo, Lastname, "123")

                userContext.item("errorcode") = AuthRes(0)
                userContext.item("errormsg") = AuthRes(1)
                userContext.item("guestposition") = AuthRes(2)
            End If



            objElog.write2LogFile(userContext.roomNo, "---------------------- Sharer Position: " & userContext.item("guestposition") & vbCrLf _
                                & "======================== END Authentication ==================" & vbCrLf)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Excep-DoAuth", ex)

        End Try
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

            If objLogInOut.MACBasedRT(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                userContext.item("accessgrant") = Nothing
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)
                Return 0

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call Re-Login " & vbCrLf)
            End If

        ElseIf UCase(userContext.item("devreachmsg")) = "EXTRADEVICE" Then

            If objLogInOut.MACBasedRT(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                'Now get the earlier login Remaining time.
                userContext.item("accessgrant") = "1"

                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)
                Return 0
            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Avoid New Login " & vbCrLf)
            End If
        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------

        objDbase = DbaseService.getInstance


        If userContext.item("upgrade") = Nothing Then 'Upgrade time no need to check the MAC based re-login

            If userContext.item("loginbycookie") = True Then
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                        "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf objLogInOut.MACBasedRT(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
                          "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                             "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                     "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
            End If
        Else

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                          "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                  "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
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
        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""
        Dim guestId As String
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

        '----------------------- START FREE ROOM ACCESS  -------------------------------------
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)
        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE
        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
        End If
        '----------------------- END FREE ROOM ACCESS  -------------------------------------

        If userContext.item("charge") <> "YES" Then
            doAuth(userContext)
        End If

        '------- Authendication Posting ErrorCode and Error Message -------
        pmsRCode = userContext.item("errorcode")
        pmsRMessage = userContext.item("errormsg")
        '------- Authendication Posting ErrorCode and Error Message -------

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userContext.roomNo, Now() & " -- Auth Return Code:" & pmsRCode & " --- Auth Return Msg:" & pmsRMessage)


        If pmsRCode = "-1" Or pmsRCode = "15" Or UCase(pmsRMessage) = "BILL LOCKED" Then
            userContext.item("errorcode") = "15"
            pmsRCode = "15"
        End If


        If pmsRCode = "0" Or pmsRCode = "15" Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            '----------- For populate the ElinaUser Table 
            If pmsRCode = "0" Or pmsRCode = "15" Then
                objGuest = GuestService.getInstance
                guestId = objGuest.NewGuest(userContext)
                userContext.item("grcid") = guestId
            End If


            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance

            objElog.write2LogFile(userContext.roomNo, Now() & " --------- Upgrade Login Process ---------" & vbCrLf _
                              & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)


            Dim IsEnableBandwidth As String = Trim(ObjSysConfig.GetConfig("IsEnableBandwidth"))
            Dim BandwidthUpDwn As String = ""


            objGuest = GuestService.getInstance
            objGuest.GetElinaUsrIdAndPwd(userContext)

            If UCase(IsEnableBandwidth) = "YES" Then

                Dim T_PlanId As String = "0"
                Dim FreePlanId As String = ObjSysConfig.GetConfig("FreePlanId")
                If userContext.item("accessgrant") Is Nothing Then
                    T_PlanId = userContext.selectedPlanId
                Else
                    T_PlanId = userContext.item("planid")
                End If

                If (T_PlanId = FreePlanId) Then
                    ObjPlan.getPlaninfo(FreePlanId, "", "")
                Else
                    ObjPlan.getPlaninfo(T_PlanId, "", "")
                End If

                BandwidthUpDwn = ObjPlan.planBWUP

                mysql_insertusergroup(userContext.item("elinaid"), BandwidthUpDwn, userContext.roomNo)
            End If


            '---------------- END Create userid and password for freeradius  ----

            '--------------------- START Gateway Process ----------------------------
            iGatewayFact = GatewayServiceFactory.getInstance
            iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
            iGatewayResult = iGateway.update(userContext)
            '--------------------- END Gateway Process ----------------------------

            If UCase(iGatewayResult.gtStatus) = "OK" Then


                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " -- Gateway Status: SUCCESS" & vbCrLf)


                BillToPMS(userContext)

                '------- Bill Posting ErrorCode and Error Message -------
                If pmsRCode = "-1" And UCase(pmsRMessage) = "/POSTING REFUSED" Then
                    pmsRCode = "15"
                    userContext.item("errorcode") = "15"
                    pmsRMessage = pmsRMessage
                End If
                '------- Bill Posting ErrorCode and Error Message -------
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " -- Bill Return Code:" & pmsRCode & " -- Bill Return Msg:" & pmsRMessage)

                If pmsRCode = "-1" Or pmsRCode = "15" Or UCase(pmsRMessage) = "BILL LOCKED" Then
                    userContext.item("errorcode") = "15"
                    pmsRCode = "15"
                End If

                objGuest = GuestService.getInstance
                guestId = objGuest.NewGuest(userContext)
                userContext.item("grcid") = guestId

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                userContext.item("logintime") = Now

                objLogInOut = LogInOutService.getInstance
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLBPandANS)

                Return "SUCCESS"

            ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                userContext.item("logintime") = Now

                objLogInOut = LogInOutService.getInstance
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)

                objMail = MailService.getInstance

                If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                    objMail.SendAdminMail(userContext, ErrTypes.RReLF)
                Else
                    objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgF)
                End If


                Return "FAILURE"

            Else
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " -- Gateway Status: FAILURE" & vbCrLf)

                Return "FAILURE"

            End If

        Else
            Dim tmsg As String = "INVALID CREDENTIAL"

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.ndxRLF)

            Return tmsg

        End If

    End Function


    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class