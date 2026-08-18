Public Class CouponsV001
    Implements IPMSService

    Const PMSName As String = "COUPONS"
    Const PMSVersion As String = "001"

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


                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                objGuest = GuestService.getInstance
                objGuest.deleteACoupon(userContext.item("grcid"))

                userContext.item("logintime") = Now

                objLogInOut = LogInOutService.getInstance

                If UCase(userContext.pmsVersion) = UCase("1.1") Then
                    loginId = objLogInOut.loginWithMACLimit(userContext, 1)
                Else
                    loginId = objLogInOut.login(userContext, 1)
                End If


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

        Dim objSysConfig As New CSysConfig
        Dim MaxMACLimit As String = Trim(objSysConfig.GetConfig("CouponMaxMACLimit"))
        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))

        'If userContext.pmsVersion = "1.1" Then

        '    objLogInOut = LogInOutService.getInstance

        '    If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
        '        If MaxMACLimit = "" Then MaxMACLimit = "0"
        '        objLogInOut = LogInOutService.getInstance
        '        If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then Return "MAXMACREACHED"
        '    End If

        'End If

        If userContext.pmsVersion = "1.1" Then    '------- MAC Limitation

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"
                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then Return "MAXMACREACHED"
            End If

        ElseIf userContext.pmsVersion = "2.2" Then '------- Device Limitation

            '--------- START get Planid from plans table ---------------
            Dim objPlan As New CPlan
            Dim MaxDevLmt As String
            objPlan.getPlaninfo(userContext.item("planid"), "", "")
            MaxDevLmt = objPlan.TotalConCurrentDev
            '--------- END get Planid from plans table -----------------

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxDevLmt = "" Then MaxDevLmt = "0"

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLmt) Then Return "MAXDEVREACHED"
            End If

        End If


        If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Or userContext.item("coupontype") = ECOUPONTYPE.BULK Then
            isNewMAC = isNewMachineId(userContext)

            If userContext.item("couponcount") <= 0 And isNewMAC Then Return "COUPON MAXIMUM USERS LIMIT REACHED"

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
            If UCase(userContext.pmsVersion) = UCase("1.1") Then
                loginId = objLogInOut.loginWithMACLimit(userContext, 1)
            Else
                loginId = objLogInOut.login(userContext, 1)

            End If


            If isNewMAC Then
                objGuest = GuestService.getInstance
                objGuest.deleteACoupon(userContext.item("grcid"))
            End If

            objMail = MailService.getInstance


            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.CReLANS)
            Else
                '-- To delete old mac from nomadix , If the user login in new laptop
                If userContext.item("coupontype") = ECOUPONTYPE.NORMAL Then
                    If UCase(MacChangeOpt) = "NO" Then
                        objMail.SendAdminMail(userContext, ErrTypes.CLANS)
                    Else
                        iGateway.delete(userContext)
                        objMail.SendAdminMail(userContext, ErrTypes.CReLMACchgS)
                    End If

                Else
                    objMail.SendAdminMail(userContext, ErrTypes.CLANS)
                End If

            End If


            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            If userContext.pmsVersion = "1.1" Then
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)
            Else
                loginId = objLogInOut.login(userContext, 0)
            End If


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