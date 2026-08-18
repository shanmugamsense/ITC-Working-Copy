Public Class OperaPMSPN0292
    Implements IPMSService

    Const PMSName As String = "OperaPMS"
    Const PMSVersion As String = "029.2"
    Const PMSVersion1 As String = "000"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim guestId, billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService


        Dim objMail As MailService

        '===================== START COMPLEMENTARY FREE ROOM ACCESS OR NOT =================================
        Dim objSysConfig As New CSysConfig
        Dim EnableFreeAccess As String = objSysConfig.GetConfig("FreeRoomAccess")
        Dim FreeRNPlan As Long = objSysConfig.GetConfig("FreeRoomPlanId")

        If UCase(EnableFreeAccess) = "TRUE" Then ' Check the FreeAccess Enable or Not in hotel
            Dim RNFreeAccess As New RoomFreeAccess.FreeAccess
            Dim Temp_guestName As String = Replace(Mid(userContext.guestName, 1, 15), "'", "''")

            If RNFreeAccess.IsAvailFreeAccess(userContext.roomNo, userContext.regCode, Temp_guestName) Then   'FreeAccess available for the RoomNo.

                userContext.selectedPlanId = FreeRNPlan
                userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

            ElseIf userContext.item("charge") = "YES" Then
                userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

            Else
                Return "PLAN SELECTION"
            End If

        Else
            Dim chkFreeAccess As New FreeAccess(userContext.roomNo)

            If chkFreeAccess.isFreeRoom() Then
                userContext.selectedPlanId = chkFreeAccess.freePlanId
                userContext.item("serviceaccess") = SERVICETYPE.FREE

            Else
                userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

            End If
        End If

        '===================== END COMPLEMENTARY FREE ROOM ACCESS OR NOT =================================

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

            Return tmsg

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtErrorMsg) = "VALID_USER" Then
            Return "Success"

        Else
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        End If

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



