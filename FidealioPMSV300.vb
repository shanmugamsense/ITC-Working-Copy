Public Class FidelioPMSServiceV30
    Implements IPMSService

    Const PMSName As String = "FIDELIO"
    Const PMSVersion As String = "2.3.9"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin
        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""
        Dim pmsRPos As String = ""
        Dim guestId, billId, loginId As String
        Dim NightAudit As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objSysConfig As New CSysConfig

        Dim objMail As MailService

        Dim IsEnableReleaseMode As String = Trim(objSysConfig.GetConfig("IsEnableReleaseMode"))

        '----------------------- START Blocked Room -----------------------------------
        Dim EnableRNBlock As String = Trim(objSysConfig.GetConfig("EnableRoomBlock"))

        If UCase(EnableRNBlock) = "YES" Then
            Dim ObjBlockRoom As BlockRoom
            ObjBlockRoom = BlockRoom.getInstance

            If ObjBlockRoom.IsBlocked(userContext.roomNo) Then
                Return "ROOM BLOCKED"
            End If
        End If
        '----------------------- END Blocked Room -------------------------------------

        '----------------------- FREE ROOM ACCESS START '-----------------------
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)

        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE

        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        End If
        '----------------------- FREE ROOM ACCESS END '-----------------------


        If userContext.item("charge") = "NO" Then

            DoAuthentication(userContext, pmsRMessage, pmsRCode, pmsRPos)

            '------------ START Here get the GuestId for fill the "SecureUsername" table ------------
            If pmsRCode = "0" Or pmsRCode = "15" Then
                objGuest = GuestService.getInstance
                guestId = objGuest.NewGuest(userContext)
                userContext.item("grcid") = guestId
                userContext.item("guestposition") = pmsRPos
                userContext.item("pmsrcode") = pmsRCode
                userContext.item("pmsrmessage") = pmsRMessage

                If userContext.item("serviceaccess") <> SERVICETYPE.FREE Then
                    Return "PLAN SELECTION"
                Else

                    If pmsRCode = "0" Then
                        BillToPMS(userContext, pmsRMessage, pmsRCode)
                    End If

                End If

            End If
            '------------ END Here get the GuestId for fill the "SecureUsername" table   ------------

        ElseIf userContext.item("charge") = "YES" Then

            DoAuthentication(userContext, pmsRMessage, pmsRCode, pmsRPos)

            If pmsRCode = "0" Then
                BillToPMS(userContext, pmsRMessage, pmsRCode)
            End If

        End If


        userContext.item("pmsrcode") = pmsRCode
        userContext.item("pmsrmessage") = pmsRMessage

        Select Case pmsRCode
            Case "-1"
                Return pmsRMessage

            Case "0"

                If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

                Dim IsEnableSecurePwd As String = Trim(objSysConfig.GetConfig("IsEnableSecurePwd"))

                If userContext.pmsVersion = "3.1" And IsEnableSecurePwd <> "YES" Then
                    objGuest = GuestService.getInstance
                    guestId = objGuest.NewGuest(userContext)
                    userContext.item("grcid") = guestId
                End If


                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                iGatewayFact = GatewayServiceFactory.getInstance
                iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
                iGatewayResult = iGateway.add(userContext)

                If UCase(iGatewayResult.gtStatus) = "OK" Then

                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance
                    If userContext.pmsVersion = "3.1" Then
                        loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                    ElseIf userContext.pmsVersion = "3.2" Then
                        loginId = objLogInOut.loginWithMACLimit(userContext, 1)

                    Else
                        loginId = objLogInOut.login(userContext, 1)
                    End If

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLBPandANS)

                    Return "Success"

                ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then

                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance
                    If userContext.pmsVersion = "3.1" Then
                        loginId = objLogInOut.loginWithDevLimit(userContext, 0)

                    ElseIf userContext.pmsVersion = "3.2" Then
                        loginId = objLogInOut.loginWithMACLimit(userContext, 0)

                    Else
                        loginId = objLogInOut.login(userContext, 0)
                    End If

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLFbutBP)

                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance

                    If userContext.pmsVersion = "3.1" Then
                        loginId = objLogInOut.loginWithDevLimit(userContext, 0)

                    ElseIf userContext.pmsVersion = "3.2" Then
                        loginId = objLogInOut.loginWithMACLimit(userContext, 0)
                    Else
                        loginId = objLogInOut.login(userContext, 0)
                    End If

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLFbutBP)

                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                Else
                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                End If

            Case "15"

                'Time out
                NightAudit = objSysConfig.GetConfig("NightAudit")

                If UCase(NightAudit) = "YES" Then

                    iGatewayFact = GatewayServiceFactory.getInstance
                    iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
                    iGatewayResult = iGateway.add(userContext)

                    If UCase(iGatewayResult.gtStatus) = "OK" Then
                        userContext.item("logintime") = Now

                        objLogInOut = LogInOutService.getInstance
                        objLogInOut.LoginAudit(userContext)

                        objMail = MailService.getInstance
                        objMail.SendAdminMail(userContext, ErrTypes.NaLANSBF)

                        Return "Success"

                    ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                        Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                    ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                        userContext.item("logintime") = Now

                        objLogInOut = LogInOutService.getInstance
                        objLogInOut.loginfail(userContext, "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

                        'objMail = MailService.getInstance
                        'objMail.SendAdminMail(userContext, ErrTypes)

                        Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                    Else
                        Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                    End If
                Else
                    Return "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                End If

            Case Else
                'authentication was  fail.
                Dim tmsg As String = "Invalid Roomno and Lastname , please call reception for Roomno and lastname"
                objLogInOut = LogInOutService.getInstance
                objLogInOut.loginfail(userContext, tmsg)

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

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        Dim objSysConfig As New CSysConfig
        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))


        '--------- START get Planid from plans table ---------------
        Dim objPlan As New CPlan
        Dim MaxDevLimit As String
        Dim MaxMACLimit As String
        objPlan.getPlaninfo(userContext.item("planid"), "", "")
        MaxDevLimit = objPlan.TotalConCurrentDev
        MaxMACLimit = MaxDevLimit
        '--------- END get Planid from plans table -----------------

        If userContext.pmsVersion = "3.1" Then '------- Device Limitation

            If userContext.item("loginbycookie") = False Then

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                        Return "MAXDEVREACHED"
                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    End If
                End If
            End If


        ElseIf userContext.pmsVersion = "3.2" Then '------- MAC Limitation

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"

                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                    Return "MAXMACREACHED"
                Else
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                End If
            End If
        End If

        If userContext.item("loginbycookie") = True Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If

        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            If userContext.pmsVersion = "3.1" Then
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "3.2" Then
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
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            If userContext.pmsVersion = "3.1" Then
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)

            ElseIf userContext.pmsVersion = "3.2" Then
                loginId = objLogInOut.loginWithMACLimit(userContext, 0)

            Else
                loginId = objLogInOut.login(userContext, 0)
            End If

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.RReLF)
            Else
                objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgF)
            End If


            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        Else
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        End If

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Return Nothing

        'Dim Lastname As String
        'Dim objSysConfig As New CSysConfig
        'Dim FrOLname As String = Trim(objSysConfig.GetConfig("FrOLNameLen"))
        'Dim IsEnableReleaseMode As String = Trim(objSysConfig.GetConfig("IsEnableReleaseMode"))


        'If FrOLname <= 0 Then
        '    FrOLname = 16
        'End If

        'Lastname = Mid(userContext.guestName, 1, FrOLname)

        'Try

        '    Dim AuthRes() As String = {"-1", "-1", "-1"}
        '    Dim objElog As LoggerService
        '    objElog = LoggerService.gtInstance
        '    objElog.write2LogFile(userContext.roomNo, "======================== Authentication Started ==============" & vbCrLf & vbCrLf _
        '    & Now() & " -- Room Number: " & userContext.roomNo & vbCrLf _
        '    & "------------------------ Guest Name: " & Lastname & vbCrLf _
        '    & "------------------------ MAC: " & userContext.machineId & vbCrLf)


        '    If UCase(IsEnableReleaseMode) = "NO" Then
        '        userContext.item("errorcode") = "0"
        '        userContext.item("errormsg") = "Success"
        '        userContext.item("guestposition") = "1"
        '    Else
        '        Dim PMSV2 As New FidelioSMSV2Result.FidelioSMSV2Result
        '        AuthRes = PMSV2.Authentication(userContext.roomNo, Lastname, "123")

        '        userContext.item("errorcode") = AuthRes(0)
        '        userContext.item("errormsg") = AuthRes(1)
        '        userContext.item("guestposition") = AuthRes(2)
        '    End If

        '    objElog.write2LogFile(userContext.roomNo, "---------------------- Sharer Position: " & userContext.item("guestposition") & vbCrLf _
        '                        & "======================== END Authentication ==================" & vbCrLf)

        'Catch ex As Exception
        '    Dim ObjElog As LoggerService
        '    ObjElog = LoggerService.gtInstance
        '    ObjElog.writeExceptionLogFile("Excep-DoAuth", ex)

        'End Try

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

        '--------------------- START Is Create Own Password for secure login ----------------
        Dim objSysConfig As New CSysConfig
        Dim IsEnableSecurePwd As String = Trim(objSysConfig.GetConfig("IsEnableSecurePwd"))

        If UCase(IsEnableSecurePwd) = "YES" Then

            'Dim Sec_Guestname As String

            'Guestname = UCase(Guestname)
            'Dim commonFun As PMSCommonFun
            'commonFun = PMSCommonFun.getInstance
            'Sec_Guestname = commonFun.EncrptQueryString_StringURL(Guestname)

            If userContext.item("loginbycookie") = True Then
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                        "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            Else

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') " & _
                          "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
            End If

            '--------------------- END Is Create Own Password for secure login ----------------

        Else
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

    Private Sub DoAuthentication(ByRef userCntxt As UserContext, ByRef RetMsg As String, ByRef RetCode As String, ByRef Retposition As String)

        Try

            Dim Lastname As String
            Dim objSysConfig As New CSysConfig
            Dim IsEnableReleaseMode As String = Trim(objSysConfig.GetConfig("IsEnableReleaseMode"))
            Dim FrOLname As String = Trim(objSysConfig.GetConfig("FrOLNameLen"))

            If FrOLname <= "0" Then
                FrOLname = "16"
            End If


            Dim RoomNo, GuestName As String
            RoomNo = userCntxt.roomNo
            GuestName = UCase(Mid(userCntxt.guestName, 1, FrOLname))

            Dim AuthRes() As String = {"-1", "-1", "-1"}
            Dim objLog As LoggerService
            objLog = LoggerService.gtInstance
            objLog.write2LogFile(RoomNo, "======================== Authentication Started ==================" & vbCrLf & vbCrLf _
            & Now() & " -- Room Number: " & userCntxt.roomNo & vbCrLf _
            & "------------------------ Guest Name: " & GuestName & vbCrLf)


            If UCase(IsEnableReleaseMode) = "NO" Then
                RetCode = "0"
                RetMsg = "SUCCESS"
                Retposition = "1"
            Else
                Dim PMSV2 As New FidelioSMSV2Result.FidelioSMSV2Result
                AuthRes = PMSV2.Authentication(RoomNo, GuestName, "123")

                RetCode = AuthRes(0)
                RetMsg = AuthRes(1)
                Retposition = AuthRes(2)
            End If

            objLog.write2LogFile(RoomNo, Now() & " -- Guest Position: " & Retposition & vbCrLf _
                                 & "======================== Authentication Finished ==================" & vbCrLf)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Excep-DoAuth", ex)

        End Try

    End Sub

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
        Dim PAmt, PAmtWithTax, PAmtStax, PAmtLTax, GuestName As String

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        '------- START Get record number ---------------
        Dim Recordno As Integer
        Recordno = objLogInOut.GenTransId(roomno, Pms_Lastname)

        If Recordno = -1 Then
            RetCode = "-1"
            RetMsg = "RECORD NO EMPTY"
            Exit Sub
        End If
        '------- END Get record number ---------------

        Dim GuestPosition As String = userCntxt.item("guestposition")

        If GuestPosition = "-1" Then
            RetCode = "-1"
            RetMsg = "GUEST POSITION IS EMPTY"
            Exit Sub
        End If

        Dim ObjElog As LoggerService
        Dim ObjPlan As New CPlan

        Dim ObjLog As LoggerService
        ObjLog = LoggerService.gtInstance


        If ObjPlan.getPlaninfo(userCntxt.selectedPlanId) Then
            PlanAmount = ObjPlan.planAmount

            ServiceTax = CDbl(objSysConfig.GetConfig("ServiceTax"))
            LuxuryTax = CDbl(objSysConfig.GetConfig("LuxuaryTax"))


            PAmt = FormatAmount(PlanAmount)
            PAmtStax = FormatAmount(CalTax(PlanAmount, ServiceTax))
            PAmtLTax = FormatAmount(CalTax(PlanAmount, LuxuryTax))
            PAmtWithTax = FormatAmount(CDbl(PAmtLTax) + CDbl(PAmtStax) + PlanAmount)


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
                RetCode = "0"
                RetMsg = "SUCCESS"
            Else

                Dim PostingRes() As String = {"-1", "-1"}
                Dim PMSV2 As New FidelioSMSV2Result.FidelioSMSV2Result
                PostingRes = PMSV2.BillToPMS(Pms_Lastname, roomno, GuestPosition, PAmtWithTax, CStr(FormatNumber(PAmt, 2, , , TriState.False)), PAmtStax, PAmtLTax, Recordno)

                RetCode = PostingRes(0)
                RetMsg = PostingRes(1)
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

