Public Class FidelioPMSServiceV2395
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

        Dim objDoAuth As New CRealAuthWithWebServiceV5

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objSysConfig As New CSysConfig

        Dim objMail As MailService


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
        If userContext.item("charge") = "NO" Then

            Dim chkFreeAccess As New FreeAccess(userContext.roomNo)

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance

            If chkFreeAccess.isFreeRoom() Then

                ObjElog.write2LogFile(userContext.roomNo, Now() & " --  Free Room")
                Return "FREE"

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " --  Charge Room")
                Return "CHARGE"

            End If
        End If

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        '=====================FREE ROOM ACCESS END===================================

        If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

        Call objDoAuth.DoAuthentication(userContext, pmsRMessage, pmsRCode)

        'Testing Purpose added.
        'pmsRCode = "0"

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
                Dim tmsg As String = "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                objLogInOut = LogInOutService.getInstance
                objLogInOut.loginfail(userContext, tmsg)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLF)

                Return "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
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
        Dim MaxDevLimit As String = Trim(objSysConfig.GetConfig("MaximumDeviceLimt"))
        Dim MaxMACLimit As String = Trim(objSysConfig.GetConfig("RoomMaxMACLimit"))
        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))

        If userContext.pmsVersion = "2.3.9.1" Then
            If MaxDevLimit = "" Then MaxDevLimit = "0"
            objLogInOut = LogInOutService.getInstance
            If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then Return "MAXDEVREACHED"

        ElseIf userContext.pmsVersion = "2.3.9.3" Then

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"
                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then Return "MAXMACREACHED"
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

Friend Class CRealAuthWithWebServiceV5
    Inherits System.Web.UI.Page

    Sub DoAuthentication(ByRef userCntxt As UserContext, ByRef RetMsg As String, ByRef RetCode As String)


        Dim ServiceTax, LuxuryTax, PlanAmount As Double
        Dim PAmt, PAmtWithTax, PAmtStax, PAmtLTax, RoomNo, GuestName As String
        Dim Recordno As Integer = userCntxt.item("recordno")


        Dim ObjSysconfig As New CSysConfig
        Dim ObjElog As LoggerService
        Dim ObjPlan As New CPlan

        ObjElog = LoggerService.gtInstance

        ObjPlan.getPlaninfo(userCntxt.selectedPlanId)
        PlanAmount = ObjPlan.planAmount

        ServiceTax = CDbl(ObjSysconfig.GetConfig("ServiceTax"))
        LuxuryTax = CDbl(ObjSysconfig.GetConfig("LuxuaryTax"))

        PAmt = FormatAmount(PlanAmount)
        PAmtStax = FormatAmount(CalTax(PlanAmount, ServiceTax))
        PAmtLTax = FormatAmount(CalTax(PlanAmount, LuxuryTax))
        PAmtWithTax = FormatAmount(CDbl(PAmtLTax) + CDbl(PAmtStax) + PlanAmount)

        RoomNo = userCntxt.roomNo
        GuestName = UCase(Mid(userCntxt.guestName, 1, 16))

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
            Dim PostingRes() As String = {"-1", "-1"}

            Dim PMSV2 As New FidelioSMSV2Result.FidelioSMSV2Result
            PostingRes = PMSV2.validateUser(GuestName, RoomNo, PAmtWithTax, PAmt, PAmtStax, PAmtLTax, Recordno)
            RetCode = PostingRes(0)
            RetMsg = PostingRes(1)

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

