Public Class FidelioPMSServiceV239
    Implements IPMSService

    Const PMSName As String = "FIDELIO"
    Const PMSVersion As String = "2.3.9"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin
        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""
        Dim guestId, billId, loginId As String
        Dim NightAudit As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults


        Dim objDoAuth As New CRealAuthWithWebService

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objSysConfig As New CSysConfig
        Dim objMail As MailService
        Dim objElog As LoggerService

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

        '=====================FREE ROOM ACCESS START=================================
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)

        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE

        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        End If
        '=====================FREE ROOM ACCESS END===================================

        If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

        objDoAuth.DoAuthentication(userContext, pmsRMessage, pmsRCode)


        userContext.item("pmsrcode") = pmsRCode
        userContext.item("pmsrmessage") = pmsRMessage

        Select Case pmsRCode
            Case "-1"
                Return pmsRMessage

            Case "0"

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

                    objLogInOut = LogInOutService.getInstance
                    If userContext.pmsVersion = "2.3.9.1" Then
                        loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                    ElseIf userContext.pmsVersion = "2.3.9.3" Then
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
                    If userContext.pmsVersion = "2.3.9.1" Then
                        loginId = objLogInOut.loginWithDevLimit(userContext, 0)

                    ElseIf userContext.pmsVersion = "2.3.9.3" Then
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

                    If userContext.pmsVersion = "2.3.9.1" Then
                        loginId = objLogInOut.loginWithDevLimit(userContext, 0)

                    ElseIf userContext.pmsVersion = "2.3.9.3" Then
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



                Dim objPlan As New CPlan
                If objPlan.getPlaninfo(userContext.selectedPlanId) = False Then
                    objElog = LoggerService.gtInstance
                    objElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)
                    Return "Sorry for the inconvenience please call our Cyber Support"
                End If

                'Time out
                '  Dim NightAudit As String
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
                        If userContext.pmsVersion = "2.3.9.1" Then
                            loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                        ElseIf userContext.pmsVersion = "2.3.9.3" Then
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
                '  Dim tmsg As String = "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                Dim tmsg As String = "INVALID CREDENTIAL"
                objLogInOut = LogInOutService.getInstance
                objLogInOut.loginfail(userContext, tmsg)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLF)

                Return tmsg

                ' Return "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
        End Select

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim loginId As String

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim objSysConfig As New CSysConfig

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

        If userContext.pmsVersion = "2.3.9.1" Then  '------- Device Limitation

            If userContext.item("loginbycookie") = False Then

                If userContext.item("upgrade") = "" Or userContext.item("upgrade") = Nothing Then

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
            End If

        ElseIf userContext.pmsVersion = "2.3.9.3" Then '------- MAC Limitation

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
            If userContext.pmsVersion = "2.3.9.1" Then
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "2.3.9.3" Then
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
            If userContext.pmsVersion = "2.3.9.1" Then
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)

            ElseIf userContext.pmsVersion = "2.3.9.3" Then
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
            objElog.write2LogFile(userContext.roomNo, "======================== START Authentication ==================" & vbCrLf & vbCrLf _
            & Now() & " -- Room Number: " & userContext.roomNo & vbCrLf _
            & "---------------------- MAC: " & userContext.machineId & vbCrLf _
            & "---------------------- Guest Name: " & Lastname)


            If UCase(IsEnableReleaseMode) = "NO" Then

                objElog.write2LogFile(userContext.roomNo, "--- IsEnableReleaseMode as NO" & vbCrLf)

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

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet
        Return Nothing
    End Function

    Public Function logOut(ByRef userContext As UserContext) As String Implements IPMSService.logOut
        Return Nothing
    End Function

    Public Function upGrade(ByRef userContext As UserContext) As String Implements IPMSService.upGrade
        Return Nothing
    End Function

    Function CalTax(ByVal PAmount As Double, ByVal TaxinPercentage As Double) As Double
        Return (PAmount * TaxinPercentage / 100)
    End Function

    Function FormatAmount(ByVal Amount As Double) As String
        Return CStr(FormatNumber(Amount, 2, , , TriState.False))
    End Function

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class

Friend Class CRealAuthWithWebService
    Inherits System.Web.UI.Page

    Sub DoAuthentication(ByRef userCntxt As UserContext, ByRef RetMsg As String, ByRef RetCode As String)

        Dim ServiceTax, LuxuryTax, PlanAmount As Double
        Dim PAmt, PAmtWithTax, PAmtStax, PAmtLTax, RoomNo, GuestName As String
        Dim Recordno As Integer = userCntxt.item("recordno")


        Dim ObjSysconfig As New CSysConfig
        Dim ObjElog As LoggerService
        Dim ObjPlan As New CPlan

        ObjElog = LoggerService.gtInstance

        Dim IsEnableSepAmtToPMS As String = ObjSysconfig.GetConfig("IsSeperateAmtToPMS")

        If UCase(IsEnableSepAmtToPMS) = "YES" Then 'Original amount not post to PMS, Nor post to seperate amt to PMS
            PlanAmount = ObjPlan.GetSeparateAmountToPMS(userCntxt.selectedPlanId)
            PAmt = FormatAmount(PlanAmount)
            PAmtStax = "0.00"
            PAmtLTax = "0.00"
            PAmtWithTax = PAmt
        Else
            ObjPlan.getPlaninfo(userCntxt.selectedPlanId)
            PlanAmount = ObjPlan.planAmount

            ServiceTax = CDbl(ObjSysconfig.GetConfig("ServiceTax"))
            LuxuryTax = CDbl(ObjSysconfig.GetConfig("LuxuaryTax"))

            PAmt = FormatAmount(PlanAmount)
            PAmtStax = FormatAmount(CalTax(PlanAmount, ServiceTax))
            PAmtLTax = FormatAmount(CalTax(PlanAmount, LuxuryTax))
            PAmtWithTax = FormatAmount(CDbl(PAmtLTax) + CDbl(PAmtStax) + PlanAmount)
        End If


        Dim FrOLname As String = Trim(ObjSysconfig.GetConfig("FrOLNameLen"))
        If FrOLname <= "0" Then
            FrOLname = "16"
        End If

        RoomNo = userCntxt.roomNo
        GuestName = UCase(Mid(userCntxt.guestName, 1, FrOLname))

        Try

            '---------------- START Fidelio-SMS WebService On 23-Dec-2010  ------------------------
            ObjElog.write2LogFile(RoomNo, "================== Bill Posting Started ==================" & vbCrLf & vbCrLf _
                                & Now() & "--Request for Bill Post" & vbCrLf _
                                & "--------------------  Room Number: " & RoomNo & vbCrLf _
                                & "--------------------  Guest Name: " & GuestName & vbCrLf _
                                & "--------------------  Plan Amount: " & PAmt & vbCrLf _
                                & "--------------------  Service Tax: " & PAmtStax & vbCrLf _
                                & "--------------------  Luxury Tax: " & PAmtLTax & vbCrLf _
                                & "--------------------  PAmtWithTax: " & PAmtWithTax & vbCrLf _
                                & "--------------------  Recordno: " & Recordno & vbCrLf)

            Dim IsEnableReleaseMode As String = Trim(ObjSysconfig.GetConfig("IsEnableReleaseMode"))

            If UCase(IsEnableReleaseMode) = "NO" Then
                RetCode = "0"
                RetMsg = "Success"

                ObjElog.write2LogFile(RoomNo, "--- IsEnableReleaseMode as NO" & vbCrLf)

            Else
                Dim PostingRes() As String = {"-1", "-1"}

                Dim PMSV2 As New FidelioSMSV2Result.FidelioSMSV2Result
                PostingRes = PMSV2.validateUser(GuestName, RoomNo, PAmtWithTax, PAmt, PAmtStax, PAmtLTax, Recordno)
                RetCode = PostingRes(0)
                RetMsg = PostingRes(1)
            End If


            ObjElog.write2LogFile(RoomNo, "================== Bill Posting Finished ==================" & vbCrLf & vbCrLf)
            '---------------- END Fidelio-SMS WebService On 23-Dec-2010  ------------------------
        Catch ex As Exception
            ObjElog.writeExceptionLogFile(RoomNo, ex)
            RetCode = "-1"
            RetMsg = "MsensePMS 2.3.9 Configuration Error"
        End Try

    End Sub

    Function CalTax(ByVal PAmount As Double, ByVal TaxinPercentage As Double) As Double
        Return (PAmount * TaxinPercentage / 100)
    End Function

    Function FormatAmount(ByVal Amount As Double) As String
        Return CStr(FormatNumber(Amount, 2, , , TriState.False))
    End Function
End Class

