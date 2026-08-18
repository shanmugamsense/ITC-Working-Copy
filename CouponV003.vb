Public Class CouponsV003
    Implements IPMSService

    Const PMSName As String = "COUPONS"
    Const PMSVersion As String = "003"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService

        Dim objMail As MailService

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE



        If DoAuthentication(userContext) Then

            If userContext.item("usertype") = EUSERTYPE.COUPON Then
                objGuest = GuestService.getInstance
                If userContext.item("couponcount") <= 0 Or Not objGuest.isValidCoupon(userContext) Then
                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.CExp)
                    Return "COUPON EXPIRED"

                End If
            End If

            iGatewayFact = GatewayServiceFactory.getInstance
            iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
            iGatewayResult = iGateway.add(userContext)

            If UCase(iGatewayResult.gtStatus) = "OK" Then

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                objGuest = GuestService.getInstance
                objGuest.deleteACoupon(userContext.item("grcid"))

                userContext.item("logintime") = Now

                objLogInOut = LogInOutService.getInstance
                loginId = objLogInOut.login(userContext, 1)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.CLANS)

                Return "Success"

            ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

            Else
                Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

            End If
        Else
            'coupon not available write the code to diaply error msg 
            Dim tmsg As String = "Invalid User Id / Password.Try again."
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, tmsg)

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.CLF)

            Return tmsg

        End If
    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim loginId As String
        Dim isNewMAC As Boolean

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim objGuest As GuestService

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
            isNewMAC = isNewMachineId(userContext)

            If userContext.item("couponcount") <= 0 And isNewMAC Then Return "COUPON MAXIMUM USERS LIMIT REACHED"

        End If

        '-------- START One coupon for one MAC, otherwise show the message -------------

        If UCase(userContext.machineId) <> UCase(userContext.item("oldmac")) Then
            Return "COUPON ALREADY USED"
        End If

        '-------- END One coupon for one MAC, otherwise show the message -------------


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
            loginId = objLogInOut.login(userContext, 1)

            If isNewMAC Then
                objGuest = GuestService.getInstance
                objGuest.deleteACoupon(userContext.item("grcid"))
            End If

            objMail = MailService.getInstance



            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.CReLANS)
            Else
                '' -- To delete old mac from nomadix , If the user login in new laptop
                'iGateway.delete(userContext)

                'objMail.SendAdminMail(userContext, ErrTypes.CReLMACchgS)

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
                objMail.SendAdminMail(userContext, ErrTypes.CReLF)
            Else
                objMail.SendAdminMail(userContext, ErrTypes.CReLMACchgF)
            End If

            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        Else
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        End If

    End Function

    Private Function DoAuthentication(ByRef userCntxt As UserContext) As Boolean
        Dim sqlQuery As String

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "Select * from Coupons where CouponUserId = '" & userCntxt.userId & "' And CouponPassword = '" & userCntxt.password & "'"
        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then
            userCntxt.selectedPlanId = RefResultset("CouponPlanid")
            userCntxt.item("grcid") = RefResultset("CouponId")
            userCntxt.item("couponcount") = RefResultset("CouponCount")
            userCntxt.item("coupontype") = RefResultset("CouponType")
            Return True
        Else
            Return False
        End If
    End Function

    Private Function isNewMachineId(ByRef userCntxt As UserContext) As Boolean
        Dim sqlQuery As String
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader


        objDbase = DbaseService.getInstance

        sqlQuery = "Select count(*) as CntMAC from LogDetails Where LoginBillId = " & userCntxt.item("billid") & " And LoginMAC = '" & userCntxt.machineId & "'"
        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.Read Then

            If RefResultset("CntMAC") > 0 Then
                Return False
            Else
                Return True

            End If
        Else
            Return True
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