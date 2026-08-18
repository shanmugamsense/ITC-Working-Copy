Imports System.Data.Odbc
Imports System.Configuration


Public Class ADCAuth700
    Implements IPMSService


    Const PMSName As String = "ADC"
    Const PMSVersion As String = "1.2"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""
        Dim billId As String

        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        ' Dim objMail As MailService
        Dim ObjPlan As New CPlan
        Dim objBill As BillService

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults
        Dim objElog As LoggerService
        Dim ObjSysConfig As New CSysConfig
        Dim guestId As String
        Dim currentime As String

        If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

        If userContext.item("usertype") = EUSERTYPE.COUPON Then
            objGuest = GuestService.getInstance
            If userContext.item("couponcount") <= 0 Or Not objGuest.isValidCoupon_MySql(userContext) Then
                'objMail = MailService.getInstance
                'objMail.SendAdminMail(userContext, ErrTypes.CExp)
                Return "COUPON EXPIRED"

            End If
        End If

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userContext.roomNo, Now() & " --- New Login Process ---------" & vbCrLf _
                          & "-----------------------  Plan: " & userContext.selectedPlanId & vbCrLf)


        '----------------------- START Blocked  -------------------------------------
        Dim EnableRNBlock As String = Trim(ObjSysConfig.GetConfig("EnableRoomBlock"))

        If UCase(userContext.item("loginfrom")) <> "FREE" Then 'FREE means --Complimentary login.No Need to check the block
            If UCase(EnableRNBlock) = "YES" Then

                Dim Planid As String = ObjSysConfig.GetConfig("PaymentGwProPlanid")

                If Trim(Planid) = Trim(userContext.selectedPlanId) Then
                    Dim ObjBlockRoom As BlockRoom
                    ObjBlockRoom = BlockRoom.getInstance

                    If ObjBlockRoom.IsBlocked_PaymentGwt_MySql(userContext.roomNo, userContext.item("usertype")) Then
                        Return "BLOCKED"
                    End If
                End If

            End If
        End If

        '----------------------- END Blocked  -------------------------------------

        '----------------------- START Blocked For FREE Plans-------------------------------------
        Dim EnableRNBlockFree As String = Trim(ObjSysConfig.GetConfig("EnableRoomBlockForFree"))
        If UCase(EnableRNBlockFree) = "YES" Then

            Dim FreePlanid As String = ObjSysConfig.GetConfig("DftFreePlanId")

            If Trim(FreePlanid) = Trim(userContext.selectedPlanId) Then
                Dim ObjBlockRoom As BlockRoom
                ObjBlockRoom = BlockRoom.getInstance

                If ObjBlockRoom.IsBlocked_Free_MySql(userContext.roomNo, userContext.item("usertype"), FreePlanid) Then
                    Return "FREE BLOCKED"
                End If
            End If

        End If

        '----------------------- END Blocked  For FREE Plans -------------------------------------

        '---------------- START Create userid and password for freeradius  ----
        Dim ElinaAutoUsername As String = ""
        objLogInOut = LogInOutService.getInstance
        ElinaAutoUsername = objLogInOut.ElinaGetUsername()


        Dim T_Uid As String = userContext.roomNo
        If T_Uid.Contains("+") Then
            T_Uid = T_Uid.Replace("+", "")
        Else
            T_Uid = userContext.roomNo
        End If

        userContext.item("elinaid") = T_Uid & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
        userContext.item("elinapwd") = T_Uid.Trim


        '----------- START Upper Case ---------------
        userContext.item("elinaid") = UCase(userContext.item("elinaid"))
        userContext.item("elinapwd") = UCase(userContext.item("elinapwd"))
        '----------- END Upper Case ---------------


        '---------------- END Create userid and password for freeradius  ----

        If userContext.item("elinaid") = "" Or userContext.machineId = "" Then
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " --- New Login elinaid and MAC EMPTY" & vbCrLf)
            Return "FAILURE"
        End If

        '--------------------- START Gateway Process ----------------------------
        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)
        '--------------------- END Gateway Process ----------------------------

        If UCase(iGatewayResult.gtStatus) = "OK" Then


            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " -- Gateway Status: SUCCESS" & vbCrLf)

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            objGuest = GuestService.getInstance
            guestId = objGuest.NewGuest_MySql(userContext)
            userContext.item("grcid") = guestId

            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd_PaymentGWT_MySql(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"), userContext.machineId, userContext.item("vlanid"), userContext.item("nasid"))


            currentime = Format(Now, "yyyy-MM-dd HH:mm:ss")
            userContext.item("logintime") = currentime

            objBill = BillService.getInstance
            billId = objBill.RaiseBill_MySql(userContext)
            userContext.item("billid") = billId

            If billId = "-1" Or billId = "0" Then
                Return "Failure"
            End If

            objGuest = GuestService.getInstance
            objGuest.deleteACoupon_UidAndPwd_MySql(userContext.roomNo, userContext.guestName)

            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginWithDevLimit_MySql(userContext, 1)

            'objMail = MailService.getInstance
            'objMail.SendAdminMail(userContext, ErrTypes.RLBPandANS)

            Return "SUCCESS"
        Else
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " -- Gateway Status: FAILURE -- GtErrorStatus: " & iGatewayResult.gtStatus & " GtMessage: " & iGatewayResult.gtErrorMsg & vbCrLf)

            Return "Status: " & iGatewayResult.gtStatus & " Message: " & iGatewayResult.gtErrorMsg

        End If


    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim objMail As MailService
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults
        Dim objElog As LoggerService

        Dim objSysConfig As New CSysConfig
        Dim ObjElog1 As LoggerService

        ObjElog1 = LoggerService.gtInstance
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --- Re-Login Process --------- ")


        userContext.item("serviceaccess") = SERVICETYPE.CHARGED
        Dim objGuest As GuestService

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        If userContext.item("loginbycookie") = False Then

            '--------- START get Planid from plans table ---------------
            Dim objPlan2 As New CPlan
            Dim MaxDevLimit As String
            objPlan2.getPlaninfo(userContext.item("planid"), "", "")
            MaxDevLimit = objPlan2.TotalConCurrentDev
            '--------- END get Planid from plans table -----------------

            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxDevLimit = "" Then MaxDevLimit = "0"

                objElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                    objElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)

                    Return "MAXDEVREACHED"
                Else
                    objElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)

                End If
            End If

        End If

        Dim accessTime As Long
        Dim objPlan As New CPlan

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        If userContext.item("accessgrant") Is Nothing Then
            objPlan.getPlaninfo(userContext.selectedPlanId)
            accessTime = objPlan.planTime
        Else
            If userContext.item("accessgrant") Then
                accessTime = userContext.item("remainingtime")
            Else
                accessTime = userContext.item("remainingtime")
            End If
        End If


        ObjElog1 = LoggerService.gtInstance
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --- RemainingTime:" & accessTime)


        '---------------- START Get UserId and password for re-login  ----
        objGuest = GuestService.getInstance
        objGuest.GetElinaUsrIdAndPwd(userContext)



        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)

        If userContext.item("elinaid") = "" Or userContext.machineId = "" Then
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " --- ReLogin elinaid and MAC EMPTY" & vbCrLf)
            Return "FAILURE"
        End If

        iGatewayResult = iGateway.add(userContext)

        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))

        If UCase(iGatewayResult.gtStatus) = "OK" Then

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " -- ReLogin Gateway Status: SUCCESS" & vbCrLf)

            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginWithDevLimit_MySql(userContext, 1)

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                '    objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
            Else
                '------- START MAC change option is enable or disable --------
                'If UCase(MacChangeOpt) = "NO" Then
                '    objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
                'Else
                '    '-- To delete old mac from nomadix , if the user logs in new laptop
                '    iGateway.delete(userContext)

                '    objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgS)
                'End If
                '------- END MAC change option is enable or disable --------

            End If

            Return "SUCCESS"

        Else
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " -- ReLogin  Gateway Status: FAILURE -- GtErrorStatus: " & iGatewayResult.gtStatus & " GtMessage: " & iGatewayResult.gtErrorMsg & vbCrLf)

            Return "Status: " & iGatewayResult.gtStatus & " Message: " & iGatewayResult.gtErrorMsg

        End If

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth

        Dim sqlQuery As String
        Dim objDbase As DbaseService
        Dim DS As DataSet
        Dim usrId As String = "", usrPwd As String = "", PassengerName As String = "", seatno As String = ""
        Dim paxid As String = ""
        Dim CouponStatus As Boolean = False

        objDbase = DbaseService.getInstance
        sqlQuery = "Select * from Coupons where CouponUserId = '" & userContext.userId & "' And CouponPassword = '" & userContext.password & "' order by couponid desc"

        DS = objDbase.DsWithoutUpdate(sqlQuery)

        If DS.Tables(0).Rows.Count > 0 Then
            usrId = DS.Tables(0).Rows(0).Item("CouponUserId")
            usrPwd = DS.Tables(0).Rows(0).Item("CouponPassword")

            If Not String.IsNullOrEmpty(usrId) And Not String.IsNullOrEmpty(usrPwd) Then
                If usrId.ToUpper() = userContext.userId.ToUpper() And usrPwd.ToUpper() = userContext.password.ToUpper() Then

                    If userContext.item("loginfrom") <> "planselection" Then
                        userContext.selectedPlanId = DS.Tables(0).Rows(0).Item("CouponPlanid")
                    End If

                    userContext.item("grcid") = DS.Tables(0).Rows(0).Item("CouponId")
                    userContext.item("couponcount") = DS.Tables(0).Rows(0).Item("CouponCount")
                    userContext.item("coupontype") = DS.Tables(0).Rows(0).Item("CouponType")
                    Return True

                Else
                    Return False

                End If
            Else
                Return False
            End If
        Else
            Return False
        End If


    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet

        Dim SQL_query, OldMAC As String
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, GrCId, BillId, PlanId, Rtime As Long
        Dim AccessGranted As Boolean
        Dim Guestname As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService

        Dim objBill As BillService


        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance
        Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation


        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        '-------------------- START If Device limit reached, Forece to Call NEW login ---------
        If UCase(userContext.item("loginfrom")) = "PAYRESPONSE" Or UCase(userContext.item("loginfrom")) = "PLANSELECTION" Then

            userContext.item("accessgrant") = Nothing
            ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

            Return 0

        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------

        Ctime = Now
        Dim T_CurDate As String = ""
        T_CurDate = Format(Ctime, "yyyy-MM-dd HH:mm:ss")


        objDbase = DbaseService.getInstance

        If userContext.item("loginbycookie") = True Then
            SQL_query = "SELECT * FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId " & _
                             " WHERE ((LogDetails.LoginType = " & PMSBill.PAYMENTGWT & ") AND (Guest.GuestCFA1 = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                                    " AND (Guest.GuestCFA0 = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginId DESC"
        Else

            SQL_query = "SELECT * FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId" & _
                                " WHERE ((LogDetails.LoginType = " & PMSBill.PAYMENTGWT & ") AND (Guest.GuestCFA1 = '" & Guestname & "') " & _
                                          " AND (Guest.GuestCFA0 = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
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

            '------------ START Get PlanID ----------------
            objBill = BillService.getInstance
            PlanId = objBill.FetchPlanid(BillId)

            ' PlanId = Ds.Tables(0).Rows(0).Item("BillPlanId")
            '------------ END Get PlanID ----------------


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