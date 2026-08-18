Imports System.Data.Odbc
Imports System.Configuration


Public Class ADCBill720
    Implements IPMSService


    Const PMSName As String = "ADC"
    Const PMSVersion As String = "1.2"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin
        Dim billId As String
        Dim currentime As String

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService

        Dim ObjSysConfig As New CSysConfig

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        objBill = BillService.getInstance
        billId = objBill.RaiseBill_MySql(userContext)


        Dim IsDisableExpiryDays As String = Trim(ObjSysConfig.GetConfig("IsDisableExpiryDays"))

        If UCase(IsDisableExpiryDays) = "YES" Then

            objGuest = GuestService.getInstance
            objGuest.UpdateMobileRegcode_MySql(userContext.roomNo, userContext.guestName, userContext.item("usertype"))
        End If

        If billId = "-1" Then
            Return "Failure"
        End If
        userContext.item("billid") = billId

        objGuest = GuestService.getInstance
        objGuest.deleteACoupon_UidAndPwd_MySql(userContext.roomNo, userContext.guestName)


        currentime = Format(Now, "yyyy-MM-dd HH:mm:ss")
        userContext.item("logintime") = currentime

        objLogInOut = LogInOutService.getInstance
        objLogInOut.loginWithDevLimit_MySql(userContext, 1)


        Return "Success"


    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim objLogInOut As LogInOutService
        Dim ObjSysConfig As New CSysConfig

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        userContext.item("logintime") = Now

        objLogInOut = LogInOutService.getInstance
        objLogInOut.loginWithDevLimit_MySql(userContext, 1)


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

        If userContext.item("usertype") = EUSERTYPE.COUPON Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
           "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                  "AND (CouponUserId = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginId DESC"


        Else

            If userContext.item("loginbycookie") = True Then
                SQL_query = "SELECT * FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId " & _
                                 " WHERE ((LogDetails.LoginType = " & PMSBill.PAYMENTGWT & ") AND (Guest.GuestCFA1 = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                                        " AND (Guest.GuestCFA0 = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId" & _
                                    " WHERE ((LogDetails.LoginType = " & PMSBill.PAYMENTGWT & ") AND (Guest.GuestCFA1 = '" & Guestname & "') " & _
                                              " AND (Guest.GuestCFA0 = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
            End If
        End If


        Ds = objDbase.DsWithoutUpdate(SQL_query)

        If Ds.Tables(0).Rows.Count > 0 Then

            If userContext.item("usertype") = EUSERTYPE.COUPON Then
                GrCId = Ds.Tables(0).Rows(0).Item("CouponId")
            Else
                GrCId = Ds.Tables(0).Rows(0).Item("GuestId")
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