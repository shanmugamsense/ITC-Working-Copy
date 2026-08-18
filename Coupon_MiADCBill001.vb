Public Class Coupon_MiADCBill001
    Implements IPMSService


    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin


        Dim guestId, billId, loginId As String
        Dim objDbase As DbaseService
        Dim sql_query As String

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService

        Dim ObjSysConfig As New CSysConfig
        Dim objMail As MailService

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        objBill = BillService.getInstance
        billId = objBill.RaiseBill(userContext)
        If billId = "-1" Then
            Return "Failure"
        End If
        userContext.item("billid") = billId

        objGuest = GuestService.getInstance
        objGuest.deleteACoupon(userContext.item("grcid"))

        userContext.item("logintime") = Now

        objLogInOut = LogInOutService.getInstance
        If UCase(userContext.pmsVersion) = UCase("9.5.2") Then
            loginId = objLogInOut.loginWithDevLimit(userContext, 1)
        Else
            loginId = objLogInOut.login(userContext, 1)
        End If

        'objMail = MailService.getInstance
        'objMail.SendAdminMail(userContext, ErrTypes.HLANS)

       


        Return "Success"


    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Dim accessGrant As Boolean
        Dim loginId As String

        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim objGuest As GuestService

        Dim objDbase As DbaseService
        Dim sql_query As String

        Dim ObjSysConfig As New CSysConfig

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        userContext.item("logintime") = Now

        objLogInOut = LogInOutService.getInstance


        '---------------------- START BULK Coupon ---------------------------------------
        If objLogInOut.IsBulkCoupon(userContext.userId) Then

            ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Bulk Access Code " & vbCrLf)

            '' If New MAC with avail RT, it happen New-Login instead of new login for every user get full access time [Not happen re-login]
            '-------------------- START If Device limit reached, Forece to Call NEW login ---------
            If objLogInOut.MACBasedRT_AccessCode(userContext.userId, userContext.machineId) = False Then
                objGuest = GuestService.getInstance
                objGuest.deleteACoupon(userContext.item("grcid"))

                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Bulk Coupon Count -1" & vbCrLf)

            End If
        End If
        '---------------------- END BULK Coupon ---------------------------------------

        If UCase(userContext.pmsVersion) = UCase("9.5.2") Then
            loginId = objLogInOut.loginWithDevLimit(userContext, 1)
        Else
            loginId = objLogInOut.login(userContext, 1)
        End If


        'objMail = MailService.getInstance
        'objMail.SendAdminMail(userContext, ErrTypes.HCReLANS)


        Return "Success"

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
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

        Ctime = Now


        If userContext.item("logunorpwd") = "pwd" Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                   "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                           "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        ElseIf userContext.item("logunorpwd") = "seatno" Then '----------- Login from Lounge (SeatNo, SurName)

            Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                                               "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                                       "AND (Guest.GuestRoomNo = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"

        Else

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                   "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                           "AND (CouponUserId = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        End If



        Ds = objDbase.DsWithoutUpdate(SQL_query)

        If Ds.Tables(0).Rows.Count > 0 Then

            If userContext.item("usertype") = EUSERTYPE.ROOM Then
                GrCId = Ds.Tables(0).Rows(0).Item("GuestId")
            Else
                GrCId = Ds.Tables(0).Rows(0).Item("CouponId")
                userContext.item("coupontype") = Ds.Tables(0).Rows(0).Item("CouponType")
                userContext.item("couponcount") = Ds.Tables(0).Rows(0).Item("CouponCount")
            End If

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