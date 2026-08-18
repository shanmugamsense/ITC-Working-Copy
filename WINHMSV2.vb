Public Class WINHMSV2
    Implements IPMSService


    Const PMSName As String = "WINHMS"
    Const PMSVersion As String = "2.0.0"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults


        Dim objBill As BillService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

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

        '----------------------- FREE ROOM ACCESS START -------------------------------
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)

        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE

        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        End If
        '----------------------- FREE ROOM ACCESS END ----------------------------------


        Dim PMS_Result As String = ""

        If userContext.item("grcid") = Nothing Then
            PMS_Result = DoAuthentication(userContext)
        Else
            PMS_Result = "SUCCESS"
        End If


        If UCase(PMS_Result) = "SUCCESS" Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"


            Dim objPlan As New CPlan
            If objPlan.getPlaninfo(userContext.selectedPlanId) = False Then
                Dim objElog As LoggerService
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)

                Return "Sorry for the inconvenience please call our Cyber Support"
            End If

            iGatewayFact = GatewayServiceFactory.getInstance
            iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
            iGatewayResult = iGateway.add(userContext)

            If UCase(iGatewayResult.gtStatus) = "OK" Then

                userContext.item("logintime") = Now

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                objLogInOut = LogInOutService.getInstance

                If userContext.pmsVersion = "2.1.1" Then  '------- Device Limitation
                    loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                ElseIf userContext.pmsVersion = "2.1.2" Then
                    loginId = objLogInOut.loginWithMACLimit(userContext, 1) '------- MAC Limitation

                Else
                    loginId = objLogInOut.login(userContext, 1)
                End If

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.ndxRLBPandANS)

                Return "Success"

            ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

            Else
                Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

            End If
        Else


            'Guest infomation not present in database 
            Dim tmsg As String
            tmsg = "INVALID CREDENTIAL"

            '---------- ALL Failure are handled in mifilogin page ---------------
            'objLogInOut = LogInOutService.getInstance
            'objLogInOut.loginfail(userContext, "Invalid Roomno and Lastname")

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.RREGLF)

            Return tmsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim loginId As String

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim objSysConfig As New CSysConfig

        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))

        If InetAftChkOut.ToUpper = "NO" Then
            Dim AuthStatus As Boolean
            AuthStatus = doAuth(userContext) '-- Authentication with RoomNo. and LastName

            If AuthStatus = False Then
                Return "Checkout"
            End If

        End If
        ' --------------------END If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))


        '--------- START get Planid from plans table ---------------
        Dim objPlan As New CPlan
        Dim MaxDevLimit As String
        Dim MaxMACLimit As String
        objPlan.getPlaninfo(userContext.item("planid"), "", "")
        MaxDevLimit = objPlan.TotalConCurrentDev
        MaxMACLimit = MaxDevLimit
        '--------- END get Planid from plans table -----------------

        If userContext.pmsVersion = "2.1.1" Then  '------- Device Limitation

            If userContext.item("loginbycookie") = False Then

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                        userContext.item("devreachmsg") = "MAXDEVREACHED"
                        Return "MAXDEVREACHED"
                    Else

                        If userContext.item("loginfrom") = "mifi" Then
                            Return "ADDITIONALDEV"
                        End If
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)

                    End If
                End If
            End If


        ElseIf userContext.pmsVersion = "2.1.2" Then '------- MAC Limitation

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"

                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                    userContext.item("devreachmsg") = "MAXMACREACHED"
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
            If userContext.pmsVersion = "2.1.1" Then   '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "2.1.2" Then
                loginId = objLogInOut.loginWithMACLimit(userContext, 1) '------- MAC Limitation
            Else
                loginId = objLogInOut.login(userContext, 1)
            End If

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLANS)
            Else

                '------- START MAC change option is enable or disable --------
                If MacChangeOpt.ToUpper = "NO" Then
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
            If userContext.pmsVersion = "2.1.1" Then   '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)

            ElseIf userContext.pmsVersion = "2.1.2" Then
                loginId = objLogInOut.loginWithMACLimit(userContext, 0) '------- MAC Limitation
            Else
                loginId = objLogInOut.login(userContext, 0)
            End If

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLF)
            Else
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLMACchgF)
            End If


            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        Else
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        End If

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Private Function DoAuthentication(ByRef userCntxt As UserContext) As String

        Dim errInfo As String = ""
        Dim objElog As LoggerService
        objElog = LoggerService.gtInstance
        Dim objSysConfig As New CSysConfig
        Dim IsEnableReleaseMode As String = Trim(objSysConfig.GetConfig("IsEnableReleaseMode"))

        Try

            objElog.write2LogFile(userCntxt.roomNo, Now() & " ==== Authentication  ==================" & vbCrLf _
                                    & "--------------------  Room Number: " & userCntxt.roomNo & vbCrLf _
                                    & "--------------------  Last Name: " & userCntxt.regCode & vbCrLf _
                                    & "--------------------  Sessionid: " & userCntxt.item("websessionid") & vbCrLf)


            If UCase(IsEnableReleaseMode) = "NO" Then

                objElog.write2LogFile(userCntxt.roomNo, "-------------------- IsEnableReleaseMode: YES" & vbCrLf)

                Dim TestGuestId As String = System.Configuration.ConfigurationManager.AppSettings("TestGuestId")
                userCntxt.item("grcid") = TestGuestId

                Return "SUCCESS"

            Else

                Dim t As New Web2WinInterface.Web2WinAppInterface(userCntxt.roomNo, userCntxt.item("websessionid"))
                Dim authdata As String = t.GetRoomInfo()

                If UCase(authdata) = "" Then
                    objElog.write2LogFile(userCntxt.roomNo, Now() & "-------------------- PMS_Message: PMS_TIMEDOUT" & vbCrLf)

                    Return "PMS_TIMEDOUT"

                ElseIf UCase(t.clientlastname) = "" Or UCase(t.clientlastname) = "NOT VALID ROOM" Then

                    objElog.write2LogFile(userCntxt.roomNo, Now() & "-------------------- PMS_Message: INVALID ROOM NUMBER" & vbCrLf)
                    Return "INVALID ROOM NUMBER"

                Else
                    If t.clientregcode = userCntxt.regCode Then
                        Dim gs As GuestService
                        gs = GuestService.getInstance
                        Dim tmpctx As New UserCredential
                        tmpctx.usrId = userCntxt.roomNo
                        tmpctx.passwd = t.clientlastname
                        tmpctx.addtionalPasswd = t.clientregcode
                        userCntxt.item("grcid") = gs.NewGuestRegcode(tmpctx)

                        objElog.write2LogFile(userCntxt.roomNo, Now() & "-------------------- PMS_Message: SUCCESS" & vbCrLf)
                        Return "SUCCESS"

                    Else

                        objElog.write2LogFile(userCntxt.roomNo, Now() & "-------------------- PMS_Message: INVALID ROOM / REGCODE" & vbCrLf)
                        Return "INVALID ROOM / REGCODE"

                    End If
                End If

            End If


        Catch ex As Exception
            errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  Exception" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & "" & vbCrLf
            'check the InnerException
            While Not IsNothing(ex.InnerException)
                errInfo = errInfo & "-----The following InnerException reported: " + ex.InnerException.ToString() & vbCrLf
                ex = ex.InnerException
            End While
            objElog.write2LogFile("Do-Auth-Exception", errInfo)
            Return "FAILURE"
        End Try

    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Return Nothing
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
        If UCase(userContext.item("devreachmsg")) = "MAXDEVREACHED" Or UCase(userContext.item("devreachmsg")) = "MAXMACREACHED" Then

            If objLogInOut.MACBasedRT_RN_RegCode(userContext.roomNo, userContext.regCode, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                userContext.item("accessgrant") = Nothing
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

                Return 0

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call Re-Login " & vbCrLf)
            End If
        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------

        'SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
        '                              "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (GuestRegCode = '" & userContext.regCode & "') " & _
        '                                  " AND LogDetails.LoginExpTime > '" & Ctime & "') ORDER BY  LogDetails.LoginId DESC"


        If userContext.item("loginbycookie") = True Then
            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
            "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (GuestRegCode = '" & userContext.regCode & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                    " AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        ElseIf objLogInOut.MACBasedRT_RN_RegCode(userContext.roomNo, userContext.regCode, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
              "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (GuestRegCode = '" & userContext.regCode & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
                      "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
        Else

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                         "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (GuestRegCode = '" & userContext.regCode & "') " & _
                                                 "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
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

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class
