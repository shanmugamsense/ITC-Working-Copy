Public Class CouponsV002
    Implements IPMSService


    Const PMSName As String = "COUPONS"
    Const PMSVersion As String = "002"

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

        Dim objSysConfig As New CSysConfig
        Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))


        If doAuth(userContext) Then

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

                userContext.item("logintime") = Now

                If UCase(IsMultiLan) = "YES" Then
                    Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")
                    userContext.item("logintime") = T_Date
                End If

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                objGuest = GuestService.getInstance
                objGuest.deleteACoupon(userContext.item("grcid"))

                'userContext.item("logintime") = Now

                'If UCase(IsMultiLan) = "YES" Then
                '    Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")
                '    userContext.item("logintime") = T_Date
                'End If

                objLogInOut = LogInOutService.getInstance

                If userContext.pmsVersion = "2.1" Then     '------- MAC Limitation
                    loginId = objLogInOut.loginWithMACLimit(userContext, 1)

                ElseIf userContext.pmsVersion = "2.2" Then '------- Device Limitation
                    loginId = objLogInOut.loginWithDevLimit(userContext, 1)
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
        Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

        '----------------------------- START IF Normal coupons, Check the device limitation -------------

        If userContext.item("coupontype") = ECOUPONTYPE.NORMAL Then

            '--------- START get Planid from plans table ---------------
            Dim objPlan As New CPlan
            Dim MaxDevLimit As String
            Dim MaxMACLimit As String
            objPlan.getPlaninfo(userContext.item("planid"), "", "")
            MaxDevLimit = objPlan.TotalConCurrentDev
            MaxMACLimit = MaxDevLimit
            '--------- END get Planid from plans table -----------------

            If userContext.pmsVersion = "2.2" Then  '------- Device Limitation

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


            ElseIf userContext.pmsVersion = "2.1" Then '------- MAC Limitation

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

        End If
        '----------------------------- END IF Normal coupons, Check the device limitation -------------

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

            If UCase(IsMultiLan) = "YES" Then
                Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")
                userContext.item("logintime") = T_Date
            End If


            objLogInOut = LogInOutService.getInstance

            If userContext.pmsVersion = "2.1" Then     '------- MAC Limitation
                loginId = objLogInOut.loginWithMACLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "2.2" Then '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)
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
                Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOptionInCoupon"))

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

            If userContext.pmsVersion = "2.1" Then     '------- MAC Limitation
                loginId = objLogInOut.loginWithMACLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "2.2" Then '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)
            Else
                loginId = objLogInOut.login(userContext, 1)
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
        Dim sqlQuery As String
        Dim Result As String = ""

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim DS As DataSet

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        Dim IsEnableVlanAuth As String = Trim(objSysconfig.GetConfig("IsEnableVlanAuth"))

        If userContext.item("logunorpwd") = "pwd" Then

            If UCase(IsEnableVlanAuth) = "YES" Then

                If userContext.item("vlanid") = "" Or userContext.item("vlanid") = Nothing Then
                    userContext.item("vlanid") = "NA"
                End If

                sqlQuery = "Select * from Coupons where CouponPassword = '" & userContext.password & "' and CouponNasId ='" & userContext.item("vlanid") & "' order by couponid desc"
            Else
                sqlQuery = "Select * from Coupons where CouponPassword = '" & userContext.password & "' order by couponid desc"
            End If
        Else
            sqlQuery = "Select * from Coupons where CouponUserId = '" & userContext.userId & "' And CouponPassword = '" & userContext.password & "' order by couponid desc"
        End If

        DS = objDbase.DsWithoutUpdate(sqlQuery)

        If DS.Tables(0).Rows.Count > 0 Then

            userContext.selectedPlanId = DS.Tables(0).Rows(0).Item("CouponPlanid")
            userContext.item("grcid") = DS.Tables(0).Rows(0).Item("CouponId")
            userContext.item("couponcount") = DS.Tables(0).Rows(0).Item("CouponCount")
            userContext.item("coupontype") = DS.Tables(0).Rows(0).Item("CouponType")
            Result = "SUCCESS"
        Else
            Result = "FAILURE"
        End If


        Dim EnableRNAndLN As String = Trim(objSysconfig.GetConfig("EnableRNAndLNInCoupons"))

        If UCase(EnableRNAndLN) = "YES" Then
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.userId, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                    & "--------------------  User id  : " & userContext.userId & vbCrLf _
                                    & "--------------------  Password : " & userContext.password & vbCrLf _
                                    & "--------------------  RoomNo   : " & userContext.item("temproomno") & vbCrLf _
                                    & "--------------------  LastName : " & userContext.item("templastname") & vbCrLf _
                                    & "--------------------  Auth. Status: " & Result & vbCrLf _
                                    & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)

            If Result = "SUCCESS" Then
                AddRNAndLNFromCoupons(userContext.item("grcid"), userContext.item("temproomno"), userContext.item("templastname"))
            End If

        ElseIf UCase(IsEnableVlanAuth) = "YES" And userContext.item("logunorpwd") = "pwd" Then

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.userId, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                    & "--------------------  User id  : " & userContext.userId & vbCrLf _
                                    & "--------------------  Password : " & userContext.password & vbCrLf _
                                    & "--------------------  VLanId   : " & userContext.item("vlanid") & vbCrLf _
                                    & "--------------------  Auth. Status: " & Result & vbCrLf _
                                    & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)

        Else

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.userId, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                    & "--------------------  User id  : " & userContext.userId & vbCrLf _
                                    & "--------------------  Password : " & userContext.password & vbCrLf _
                                    & "--------------------  Auth. Status: " & Result & vbCrLf _
                                    & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)
        End If


        If UCase(Result) = "SUCCESS" Then
            Return True
        Else
            Return False
        End If

    End Function

    Private Sub AddRNAndLNFromCoupons(ByVal id As String, ByVal RN As String, ByVal LN As String)
        Dim sql_query As String = ""
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        If RN = "" Or RN = Nothing Then
            RN = "NA"
        End If

        If LN = "" Or LN = Nothing Then
            LN = "NA"
        End If

        Try

            objDbase = DbaseService.getInstance
            sql_query = "UPDATE Coupons SET CouponRoomNo = '" & RN & "', CouponLastName ='" & LN & "' WHERE CouponId = '" & id & "'"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-AddRNAndLNFromCoupons", ex)

            logger.write2LogFile("EX-AddRNAndLNFromCoupons", sql_query)

            Exit Sub
        End Try

    End Sub

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet

        Dim OldMAC As String
        Dim SQL_query As String = ""
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, GrCId, BillId, PlanId, Rtime As Long
        Dim AccessGranted As Boolean
        ' Dim Guestname As String
        Dim Ds As DataSet

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Ctime = Now

        Dim objSysconfig As New CSysConfig
        Dim IsEnableVlanAuth As String = Trim(objSysconfig.GetConfig("IsEnableVlanAuth"))

        If UCase(IsEnableVlanAuth) = "YES" Then

            If userContext.item("loginbycookie") = True Then

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                           "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') AND (CouponNasId ='" & userContext.item("vlanid") & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                                   "AND (CouponUserId = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > GETDATE())) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                           "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') AND (CouponNasId ='" & userContext.item("vlanid") & "') " & _
                                   "AND (CouponUserId = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > GETDATE())) ORDER BY  LogDetails.LoginId DESC"
            End If

        Else
            If userContext.item("loginbycookie") = True Then

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                           "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                                   "AND (CouponUserId = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > GETDATE())) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                           "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                                   "AND (CouponUserId = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > GETDATE())) ORDER BY  LogDetails.LoginId DESC"
            End If

        End If

        Ds = objDbase.DsWithoutUpdate(SQL_query)

        If Ds.Tables(0).Rows.Count > 0 Then

            GrCId = Ds.Tables(0).Rows(0).Item("CouponId")
            userContext.item("coupontype") = Ds.Tables(0).Rows(0).Item("CouponType")
            userContext.item("couponcount") = Ds.Tables(0).Rows(0).Item("CouponCount")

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