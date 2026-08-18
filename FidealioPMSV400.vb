Public Class FidelioPMSServiceV40
    Implements IPMSService

    Const PMSName As String = "FIDELIO"
    Const PMSVersion As String = "2.1"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""
        Dim guestId As String
        Dim billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objGuest As GuestService
        Dim objBill As BillService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim objElog As LoggerService

        '----------------------- START Blocked Room -------------------------------------
        Dim objSysConfig As New CSysConfig
        Dim EnableRNBlock As String = Trim(objSysConfig.GetConfig("EnableRoomBlock"))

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

        ' If userContext.item("charge") <> "YES" Then  '----------- Because we should raise the inquiry query before bill post
        doAuth(userContext)
        ' End If

        '------- Authendication Posting ErrorCode and Error Message -------
        pmsRCode = userContext.item("errorcode")
        pmsRMessage = userContext.item("errormsg")
        '------- Authendication Posting ErrorCode and Error Message -------
        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userContext.roomNo, Now() & " -- Auth Return Code:" & pmsRCode & " --- Auth Return Msg:" & pmsRMessage)


        If pmsRCode = 0 Then
            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"
            BillToPMS(userContext, pmsRMessage, pmsRCode)

            '------- Bill Posting ErrorCode and Error Message -------
            If pmsRCode = "-1" And UCase(pmsRMessage) = "/POSTING REFUSED" Then
                pmsRCode = "15"
                userContext.item("errorcode") = "15"
                pmsRMessage = pmsRMessage
            End If
            '------- Bill Posting ErrorCode and Error Message -------
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " -- Bill Return Code:" & pmsRCode & " -- Bill Return Msg:" & pmsRMessage)

        ElseIf pmsRCode = "-1" Or pmsRCode = "15" Or UCase(pmsRMessage) = "BILL LOCKED" Then
            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"
        End If

        '------- Bill Posting ErrorCode and Error Message -------
        pmsRCode = userContext.item("errorcode")
        pmsRMessage = userContext.item("errormsg")
        '------- Bill Posting ErrorCode and Error Message -------

        If pmsRCode = "-1" Or pmsRCode = "15" Or UCase(pmsRMessage) = "BILL LOCKED" Then
            userContext.item("errorcode") = "15"
            pmsRCode = "15"
        End If

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userContext.roomNo, Now() & " -- Final Return Code:" & pmsRCode & " -- Return Msg:" & pmsRMessage)

        '------- For send the mail -------
        userContext.item("pmsrcode") = pmsRCode
        userContext.item("pmsrmessage") = pmsRMessage
        '------- For send the mail  -------

        Select Case pmsRCode

            Case "0"


                Dim objPlan As New CPlan
                If objPlan.getPlaninfo(userContext.selectedPlanId) = False Then
                    objElog = LoggerService.gtInstance
                    objElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)
                    Return "Sorry for the inconvenience please call our Cyber Support"
                End If

                objGuest = GuestService.getInstance
                guestId = objGuest.NewGuest(userContext)
                userContext.item("grcid") = guestId

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                iGatewayFact = GatewayServiceFactory.getInstance
                iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
                iGatewayResult = iGateway.add(userContext)

                If UCase(iGatewayResult.gtStatus) = "OK" Then

                    userContext.item("logintime") = Now

                    'objLogInOut = LogInOutService.getInstance
                    'loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                    objLogInOut = LogInOutService.getInstance
                    If userContext.pmsVersion = "4" Then
                        loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                    ElseIf userContext.pmsVersion = "4.1" Then
                        loginId = objLogInOut.loginWithMACLimit(userContext, 1)

                    Else
                        loginId = objLogInOut.login(userContext, 1)
                    End If


                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLBPandANS)

                    Return "Success"
                Else

                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance
                    If userContext.pmsVersion = "4" Then
                        loginId = objLogInOut.loginWithDevLimit(userContext, 0)

                    ElseIf userContext.pmsVersion = "4.1" Then
                        loginId = objLogInOut.loginWithMACLimit(userContext, 0)

                    Else
                        loginId = objLogInOut.login(userContext, 1)
                    End If

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLFbutBP)

                    objElog = LoggerService.gtInstance
                    objElog.write2LogFile(userContext.roomNo, Now() & "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                End If

            Case "15"


                Dim objPlan As New CPlan
                If objPlan.getPlaninfo(userContext.selectedPlanId) = False Then
                    objElog = LoggerService.gtInstance
                    objElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)
                    Return "Sorry for the inconvenience please call our Cyber Support"
                End If

                'Time out
                Dim NightAudit As String
                NightAudit = objSysConfig.GetConfig("NightAudit")

                If UCase(NightAudit) = "YES" Then

                    iGatewayFact = GatewayServiceFactory.getInstance
                    iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
                    iGatewayResult = iGateway.add(userContext)

                    If UCase(iGatewayResult.gtStatus) = "OK" Then
                        userContext.item("logintime") = Now

                        objGuest = GuestService.getInstance
                        guestId = objGuest.NewGuest(userContext)
                        userContext.item("grcid") = guestId

                        objBill = BillService.getInstance
                        billId = objBill.RaiseBill(userContext)
                        userContext.item("billid") = billId

                        objLogInOut = LogInOutService.getInstance
                        If userContext.pmsVersion = "4" Then
                            loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                        ElseIf userContext.pmsVersion = "4.1" Then
                            loginId = objLogInOut.loginWithMACLimit(userContext, 1)

                        Else
                            loginId = objLogInOut.login(userContext, 1)
                        End If

                        objMail = MailService.getInstance
                        objMail.SendAdminMail(userContext, ErrTypes.NaLANSBF)

                        Return "Success"

                    ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then

                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userContext.roomNo, Now() & "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

                        Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                    ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                        userContext.item("logintime") = Now

                        objLogInOut = LogInOutService.getInstance
                        objLogInOut.loginfail(userContext, "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

                        'objMail = MailService.getInstance
                        'objMail.SendAdminMail(userContext, ErrTypes)

                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userContext.roomNo, Now() & "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

                        Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                    Else

                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userContext.roomNo, Now() & "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

                        Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                    End If
                Else

                    objElog = LoggerService.gtInstance
                    objElog.write2LogFile(userContext.roomNo, Now() & "Night Audit Not Enabled in Config Table")

                    Return "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                End If

            Case Else
                'authentication was  fail.
                'Dim tmsg As String = "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage

                Dim tmsg As String

                If userContext.item("pmsrmessage") <> "" Or userContext.item("pmsrmessage") <> Nothing Then
                    If Trim(userContext.item("pmsrmessage")) = "Unable to validate post response block" Then
                        tmsg = userContext.item("pmsrmessage")
                    Else
                        tmsg = "INVALID CREDENTIAL"
                    End If
                Else
                    tmsg = "INVALID CREDENTIAL"
                End If



                objLogInOut = LogInOutService.getInstance
                objLogInOut.loginfail(userContext, "Invalid Roomno or Lastname")

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLF)

                Return tmsg

        End Select

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin
        Dim loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim ObjElog As LoggerService

        Dim objSysConfig As New CSysConfig
        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))

        Dim pmsRCode, pmsRMessage As String
        If UCase(InetAftChkOut) = "NO" Then

            doAuth(userContext)

            pmsRCode = userContext.item("errorcode")
            pmsRMessage = userContext.item("errormsg")


            If pmsRCode = "6" Then
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.roomNo, Now() & " ----- Guest Checkout")

                Return "CHECKOUT"
            End If

        End If
        ' --------------------END If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))

        '--------- START get Planid from plans table ---------------
        Dim MaxDevLimit As String
        Dim MaxMACLimit As String

        Dim objPlan As New CPlan
        objPlan.getPlaninfo(userContext.item("planid"), "", "")
        MaxDevLimit = objPlan.TotalConCurrentDev
        MaxMACLimit = MaxDevLimit
        '--------- END get Planid from plans table -----------------

        If userContext.pmsVersion = "4" Then  '------- Device Limitation 

            If userContext.item("loginbycookie") = False Then

                If userContext.item("upgrade") = "" Or userContext.item("upgrade") = Nothing Then

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                        If MaxDevLimit = "" Then MaxDevLimit = "0"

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

            End If

        End If

        If userContext.item("loginbycookie") = True Then

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If

        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)


        If UCase(iGatewayResult.gtStatus) = "OK" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            If userContext.pmsVersion = "4" Then
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "4.1" Then
                loginId = objLogInOut.loginWithMACLimit(userContext, 1)

            Else
                loginId = objLogInOut.login(userContext, 1)
            End If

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

            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            If userContext.pmsVersion = "4" Then
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)

            ElseIf userContext.pmsVersion = "4.1" Then
                loginId = objLogInOut.loginWithMACLimit(userContext, 0)

            Else
                loginId = objLogInOut.login(userContext, 1)
            End If

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.RReLF)
            Else
                objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgF)
            End If


            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        Else

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        End If

    End Function


    Public Function logOut(ByRef userContext As UserContext) As String Implements IPMSService.logOut
        Return Nothing
    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function upGrade(ByRef userContext As UserContext) As String Implements IPMSService.upGrade
        Return Nothing
    End Function



    ''' <summary>
    ''' Find the Remaining Time for redirect to New-Login or Re-Login
    ''' </summary>
    ''' <param name="userContext"></param>
    ''' <returns></returns>
    ''' <remarks></remarks>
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

            If objLogInOut.MACBasedRT(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                userContext.item("accessgrant") = Nothing
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

                Return 0

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call Re-Login " & vbCrLf)
            End If
        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------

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


        '--------- START DataReader Used Earlier ---------
        'RefResultset = objDbase.querySelect(SQL_query)
        'If RefResultset.HasRows Then

        '    GrCId = RefResultset("GuestId")

        '    If Not IsDBNull(RefResultset("LogoutTime")) Then
        '        Otime = RefResultset("LogoutTime")
        '    Else
        '        Otime = #1/1/1970#
        '    End If

        '    Itime = RefResultset("LoginTime")
        '    Etime = RefResultset("LoginExpTime")
        '    Accesstime = RefResultset("LoginPlanTime")
        '    BillId = RefResultset("LoginBillId")
        '    PlanId = RefResultset("BillPlanId")
        '    AccessGranted = RefResultset("LoginAccessGranted")
        '    OldMAC = RefResultset("LoginMAC")


        '    If AccessGranted Then
        '        Dim commonFun As PMSCommonFun
        '        commonFun = PMSCommonFun.getInstance
        '        Rtime = commonFun.remainingTime(Ctime, Itime, Otime, Etime, Accesstime)
        '    Else
        '        Rtime = Accesstime
        '    End If

        '    If Rtime > 0 Then
        '        With userContext
        '            .item("lastlogintime") = Itime
        '            .item("expirytime") = Etime
        '            .item("remainingtime") = Rtime
        '            .item("billid") = BillId
        '            .item("grcid") = GrCId
        '            .item("accessgrant") = AccessGranted
        '            .item("oldmac") = OldMAC
        '            .item("planid") = PlanId
        '        End With
        '    End If

        '    Return Rtime
        'Else
        '    Return 0
        'End If
        '--------- END DataReader Used Earlier ---------
    End Function


    ''' <summary>
    ''' Authentication the Guest Name
    ''' </summary>
    ''' <param name="userContext"></param>
    ''' <returns>TRUE = Valid Guest</returns>
    ''' <remarks>FALSE= Invalid Guest</remarks>
    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth

        Dim Lastname As String
        Dim objSysConfig As New CSysConfig
        Dim FrOLname As String = Trim(objSysConfig.GetConfig("FrOLNameLen"))
        Dim IsEnableReleaseMode As String = Trim(objSysConfig.GetConfig("IsEnableReleaseMode"))

        If FrOLname <= "0" Then
            FrOLname = "16"
        End If

        Lastname = Mid(userContext.guestName, 1, FrOLname)

        Try

            Dim AuthRes() As String = {"-1", "-1", "-1"}
            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, "======================== START Authentication ==================" & vbCrLf & vbCrLf _
            & Now() & " -- Room Number: " & userContext.roomNo & vbCrLf _
            & "---------------------- MAC: " & userContext.machineId & vbCrLf _
            & "---------------------- Guest Name: " & Lastname)


            If UCase(IsEnableReleaseMode) = "NO" Then
                objElog.write2LogFile(userContext.roomNo, "--- IsEnableReleaseMode: NO" & vbCrLf)

                userContext.item("errorcode") = "0"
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


    Private Sub BillToPMS(ByRef userCntxt As UserContext, ByRef RetMsg As String, ByRef RetCode As String)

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

        Dim ObjLog As LoggerService
        ObjLog = LoggerService.gtInstance

        '------- START Get record number ---------------
        Dim Recordno As Integer
        Recordno = objLogInOut.GenTransId(roomno, Pms_Lastname)

        If Recordno = -1 Then

            userCntxt.item("errorcode") = "7"
            userCntxt.item("errormsg") = "TransactionId Is Empty"
            RetCode = "7"
            RetMsg = "TransactionId Is Empty"
            ObjLog.write2LogFile(roomno, "----------------- TransactionId Is Empty -----------------" & vbCrLf)
            Exit Sub
        End If
        '------- END Get record number ---------------

        Dim GuestPosition As String = userCntxt.item("guestposition")

        If GuestPosition = "-1" Or GuestPosition = Nothing Then

            userCntxt.item("errorcode") = "7"
            userCntxt.item("errormsg") = "GUEST POSITION IS EMPTY"
            RetCode = "7"
            RetMsg = "GUEST POSITION IS EMPTY"
            ObjLog.write2LogFile(roomno, "----------------- GUEST POSITION IS EMPTY -----------------" & vbCrLf)
            Exit Sub
        End If

        Dim ObjPlan As New CPlan



        If ObjPlan.getPlaninfo(userCntxt.selectedPlanId) Then

            '------------------  START Longstay bill post -------------
            Dim LSGPlanId As String = objSysConfig.GetConfig("LongStayPlanId")
            Dim ExtraDevPlanId As String = objSysConfig.GetConfig("LongStayPlanId")

            If userCntxt.selectedPlanId = LSGPlanId Then

                Dim Days As Integer = 0
                Dim amt As Integer = 0
                Dim Rate As Double = 0.0
                Days = userCntxt.item("noofdays")


                If Days >= 7 And Days < 15 Then

                    amt = objSysConfig.GetConfig("Amount<7days")
                    Rate = FormatNumber(Days * amt / 7, 2, , , TriState.False)

                ElseIf Days >= 15 And Days < 30 Then

                    amt = objSysConfig.GetConfig("Amount<30days")
                    Rate = FormatNumber(Days * amt / 15, 2, , , TriState.False)

                ElseIf Days >= 30 Then

                    amt = objSysConfig.GetConfig("Amount>30days")
                    Rate = FormatNumber(Days * amt / 30, 2, , , TriState.False)

                End If

                PlanAmount = Rate

                ServiceTax = CDbl(objSysConfig.GetConfig("ServiceTax"))
                LuxuryTax = CDbl(objSysConfig.GetConfig("LuxuaryTax"))

                PAmt = FormatAmount(PlanAmount)
                PAmtStax = FormatAmount(CalTax(PlanAmount, ServiceTax))
                PAmtLTax = FormatAmount(CalTax(PlanAmount, LuxuryTax))
                PAmtWithTax = FormatAmount(CDbl(PAmtLTax) + CDbl(PAmtStax) + PlanAmount)
                '------------------  END Longstay bill post -------------
            Else
                PlanAmount = ObjPlan.planAmount

                ServiceTax = CDbl(objSysConfig.GetConfig("ServiceTax"))
                LuxuryTax = CDbl(objSysConfig.GetConfig("LuxuaryTax"))

                PAmt = FormatAmount(PlanAmount)
                PAmtStax = FormatAmount(CalTax(PlanAmount, ServiceTax))
                PAmtLTax = FormatAmount(CalTax(PlanAmount, LuxuryTax))
                PAmtWithTax = FormatAmount(CDbl(PAmtLTax) + CDbl(PAmtStax) + PlanAmount)
            End If




            ObjLog.write2LogFile(roomno, "================== Bill Posting Started ==================" & vbCrLf & vbCrLf _
               & Now() & " -- Request for Bill Post" & vbCrLf _
               & "----------------------  Room Number: " & roomno & vbCrLf _
               & "----------------------  Guest Name: " & Pms_Lastname & vbCrLf _
               & "----------------------  Plan Amount: " & PAmt & vbCrLf _
               & "----------------------  Service Tax: " & PAmtStax & vbCrLf _
               & "----------------------  Luxury Tax: " & PAmtLTax & vbCrLf _
               & "----------------------  PAmtWithTax: " & PAmtWithTax & vbCrLf _
               & "----------------------  Guest Position: " & GuestPosition & vbCrLf _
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

            ObjLog.write2LogFile(roomno, "================== Bill Posting Finished ==================" & vbCrLf & vbCrLf)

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

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class

