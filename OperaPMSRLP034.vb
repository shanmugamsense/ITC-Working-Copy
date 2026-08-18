Public Class OPERAPMSRLPN034
    Implements IPMSService

    Const PMSName As String = "OPERAPMSRL"
    Const PMSVersion As String = "031"
    Const PMSVersion1 As String = "000"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin
        Dim pmsRCode, pmsRMessage As String
        Dim guestId, billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objDoAuth As New CRealAuth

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


        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" And UCase(iGatewayResult.gtErrorMsg) = "SUCCESS" Then
            userContext.item("logintime") = Now
            objGuest = GuestService.getInstance
            guestId = objGuest.NewGuestRegcode(userContext)
            userContext.item("grcid") = guestId

            objBill = BillService.getInstance
            billId = objBill.RaiseBill(userContext)
            userContext.item("billid") = billId

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.login(userContext, 1)

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.ndxRLBPandANS)

            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "OK" And UCase(iGatewayResult.gtErrorMsg) = "INVALID_USER" Then
            'authentication was  failed.
            Dim tmsg As String = iGatewayResult.gtErrorMsg
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, tmsg)
            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.ndxRLF)

            'Return tmsg
            Dim helpdeskext As String
            Dim objSysConfig As New CSysConfig
            helpdeskext = objSysConfig.GetConfig("HlpDskExt")

            Return "Dear Guest, Invalid Roomnumber / Lastname, Please click back button and try with correct Room number/ Lastname"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            ' Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg
            Dim helpdeskext As String
            Dim objSysConfig As New CSysConfig
            helpdeskext = objSysConfig.GetConfig("HlpDskExt")

            Return "Dear Guest, Sorry for the inconvenience please call our Cyber Support at Ext." & helpdeskext

        ElseIf UCase(iGatewayResult.gtErrorMsg) = "VALID_USER" Then
            Return "Success"

        Else
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin
        Dim accessGrant As Boolean
        Dim loginId As String

        Dim ObjElog As LoggerService

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

        Dim AlertMsg As String
        Dim objSysConfig As New CSysConfig
        AlertMsg = objSysConfig.GetConfig("AlertMsg")

        '---------------- START Only device mac allow for one room -------------
        If UCase(userContext.machineId) <> UCase(userContext.item("oldmac")) Then
            ObjElog = LoggerService.gtInstance

            If userContext.item("loginbycookie") = False Then
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Device limit is reached")
                Return AlertMsg
            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Found Cookie")

            End If

        End If
        '---------------- END Only one device allow for one room -------------

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion1)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.login(userContext, 1)

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLANS)
            Else
                '-- To delete old mac from nomadix , If the user login in new laptop
                iGateway.delete(userContext)
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLMACchgS)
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



