'This PMS for No authendication(without PMS)

Public Class FidelioPMSServiceV232B
    Implements IPMSService

    Const PMSName As String = "FIDELIO"
    Const PMSVersion As String = "2.3.2B"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin
        Dim pmsRCode, pmsRMessage As String
        Dim guestId, billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults



        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService

        Dim objMail As MailService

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

        'Testing Purpose added.
        pmsRCode = "0"
        pmsRMessage = "Success"  'This is V232B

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
                    loginId = objLogInOut.login(userContext, 1)

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLBPandANS)

                    Return "Success"

                ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then

                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance
                    loginId = objLogInOut.login(userContext, 0)

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLFbutBP)
                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance
                    loginId = objLogInOut.login(userContext, 0)

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLFbutBP)

                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                Else
                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                End If


            Case Else
                'authentication was  fail.
                Dim tmsg As String = "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                objLogInOut = LogInOutService.getInstance
                objLogInOut.loginfail(userContext, tmsg)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLF)

                Return "INVALID CREDENTIAL"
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

        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.login(userContext, 1)

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
            Else
                '-- To delete old mac from nomadix , If the user login in new laptop
                iGateway.delete(userContext)

                objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgS)
            End If

            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.login(userContext, 0)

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



