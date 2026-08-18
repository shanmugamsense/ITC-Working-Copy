Imports System.Data.Odbc
Imports TekRadiusV1
Imports PMSPkgV1_0
Imports System.Net
Imports System.IO
Imports System.Text

Public Class FourIPNETCouponBillV002
    Implements IPMSService

    Dim Tresponse As HttpWebResponse

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin


        Dim billId, loginId As String
        Dim objGuest As GuestService
        Dim objBill As BillService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

        Dim ObjSysConfig As New CSysConfig

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        userContext.item("logintime") = Now


        objBill = BillService.getInstance
        billId = objBill.RaiseBill(userContext)
        userContext.item("billid") = billId

        objGuest = GuestService.getInstance
        objGuest.deleteACoupon(userContext.item("grcid"))


        objLogInOut = LogInOutService.getInstance
        If userContext.pmsVersion = "7.2" Then   '------- Device Limitation
            loginId = objLogInOut.loginWithDevLimit(userContext, 1)

        ElseIf userContext.pmsVersion = "7.3" Then
            loginId = objLogInOut.loginWithMACLimit(userContext, 1) '------- MAC Limitation
        Else
            loginId = objLogInOut.login(userContext, 1)
        End If

        Dim billtype As Integer = 0
        If userContext.item("usertype") = EUSERTYPE.ROOM Then
            billtype = userContext.item("billtype")
        ElseIf userContext.item("usertype") = EUSERTYPE.BC Then
            billtype = PMSBill.BC
        Else
            billtype = PMSBill.COUPON
        End If

        '----------------- START Maintain Radius User names at local database ----------------
        objGuest = GuestService.getInstance
        objGuest.RadiusUserAdd(userContext.item("grcid"), userContext.item("Tekradiusuname"), userContext.item("TekradiusPassword"), billtype)
        '----------------- END Maintain Radius User names at local database ------------------


        objMail = MailService.getInstance
        objMail.SendAdminMail(userContext, ErrTypes.CLANS)


        Return "Success"

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim isNewMAC As Boolean
        Dim objMail As MailService
        Dim loginId As String
        Dim objPlan As New CPlan
        Dim ObjElog As LoggerService
        Dim objLogInOut As LogInOutService
        Dim objGuest As GuestService
        userContext.item("serviceaccess") = SERVICETYPE.CHARGED


        ObjElog = LoggerService.gtInstance
        ObjElog.write2LogFile(userContext.userId, Now() & " ==== START Re-login Bill Process ==================" & vbCrLf)


        If userContext.item("usermac") <> "" Or userContext.item("usermac") <> Nothing Then

            '--------- START get Planid from plans table ---------------

            Dim DeviceRecMsg As String = ""
            Dim MaxDevLimit As String
            Dim MaxMACLimit As String
            objPlan.getPlaninfo(userContext.item("planid"), "", "")
            MaxDevLimit = objPlan.TotalConCurrentDev
            MaxMACLimit = MaxDevLimit
            '--------- END get Planid from plans table -----------------

            If userContext.pmsVersion = "7.2" Then '------- Device Limitation

                If userContext.item("loginbycookie") = False Then

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.item("usermac")) Then
                        If MaxDevLimit = "" Then MaxDevLimit = "0"


                        ObjElog = LoggerService.gtInstance

                        objLogInOut = LogInOutService.getInstance
                        If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.item("usermac") & vbCrLf)

                            ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Re-login Process ====================" & vbCrLf)

                            logOut(userContext)
                            Return "MAXDEVREACHED"

                        Else
                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.item("usermac") & vbCrLf)
                        End If
                    End If
                End If


            ElseIf userContext.pmsVersion = "7.3" Then '------- MAC Limitation

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.item("usermac")) Then
                    If MaxMACLimit = "" Then MaxMACLimit = "0"

                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.item("usermac") & vbCrLf)

                        ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Re-login Process ====================" & vbCrLf)

                        logOut(userContext)
                        Return "MAXMACREACHED"

                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.item("usermac") & vbCrLf)
                    End If
                End If
            End If
        Else
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " -- MAC Address not get from gateway" & vbCrLf)
        End If


        If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Or userContext.item("coupontype") = ECOUPONTYPE.BULK Then
            isNewMAC = isNewMachineId(userContext)

            If userContext.item("couponcount") <= 0 And isNewMAC Then Return "COUPON MAXIMUM USERS LIMIT REACHED"

        End If


        If userContext.item("loginbycookie") = True Then

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If


        userContext.item("logintime") = Now

        objLogInOut = LogInOutService.getInstance
        If userContext.pmsVersion = "7.2" Then   '------- Device Limitation
            loginId = objLogInOut.loginWithDevLimit(userContext, 1)

        ElseIf userContext.pmsVersion = "7.3" Then
            loginId = objLogInOut.loginWithMACLimit(userContext, 1) '------- MAC Limitation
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
            Dim objSysConfig As New CSysConfig
            Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOptionInCoupon"))

            '-- To delete old mac from nomadix , If the user login in new laptop
            If userContext.item("coupontype") = ECOUPONTYPE.NORMAL Then
                If UCase(MacChangeOpt) = "NO" Then
                    objMail.SendAdminMail(userContext, ErrTypes.CReLANS)
                Else
                    logOut_OldMAC(userContext)
                    objMail.SendAdminMail(userContext, ErrTypes.CReLMACchgS)
                End If

            Else
                objMail.SendAdminMail(userContext, ErrTypes.CLANS)
            End If

        End If

        ObjElog = LoggerService.gtInstance
        ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Re-login Bill Process ==================" & vbCrLf)

        Return "Success"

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

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Return Nothing
    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet
        Dim SQL_query, OldMAC, OldClientIp As String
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

        SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                   "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                           "AND (CouponUserId = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"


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
            OldClientIp = Ds.Tables(0).Rows(0).Item("loginclientip")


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
                    .item("oldclientip") = OldClientIp
                End With
            End If

            Return Rtime
        Else
            Return 0
        End If
    End Function

    Public Function logOut_OldMAC(ByRef userContext As UserContext) As String


        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        If userContext.item("oldclientip") <> "" Or userContext.item("oldclientip") <> Nothing Or userContext.item("oldmac") <> "" Or userContext.item("oldmac") <> Nothing Then

            'Get the cookie values
            Dim CResult As String = FetchCookies(userContext.roomNo)

            If CResult = "SUCCESS" Then

                'Raise the Logout command with cookie values
                Dim KickoutResult As String = KickOut(userContext.roomNo, userContext.item("oldclientip"), userContext.item("oldmac")) ' MAC Address should as "23:32:df:sd:SD::45"

                If KickoutResult = "SUCCESS" Then

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Final Result: SUCCESS" & vbCrLf)
                    Return KickoutResult
                Else

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Final Result: FAILURE" & vbCrLf)
                    Return KickoutResult
                End If

            Else
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.roomNo, Now() & "-- Final Result: Invalid Gateway Userid / Password " & vbCrLf)
                Return "FAILURE"
            End If
        Else
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & "-- Final Result: LoginMAC and IPAddress missing" & vbCrLf)
            Return "FAILURE"
        End If

    End Function

    Public Function logOut(ByRef userContext As UserContext) As String Implements IPMSService.logOut
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        If userContext.item("clientip") <> "" Or userContext.item("clientip") <> Nothing Then

            'Get the cookie values
            Dim CResult As String = FetchCookies(userContext.roomNo)

            If CResult = "SUCCESS" Then

                'Raise the Logout command with cookie values
                Dim KickoutResult As String = KickOut(userContext.roomNo, userContext.item("clientip"), userContext.item("usermac")) ' MAC Address should as "23:32:df:sd:SD::45"

                If KickoutResult = "SUCCESS" Then

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " ----- SUCCESS" & vbCrLf)
                    Return KickoutResult
                Else

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " ----- FAILURE" & vbCrLf)
                    Return KickoutResult
                End If

            Else
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.roomNo, Now() & "----- Invalid Gateway Userid / Password " & vbCrLf)
                Return "FAILURE"
            End If
        Else
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & "----- LoginMAC and IPAddress missing" & vbCrLf)
            Return "FAILURE"
        End If

    End Function

    Private Function FetchCookies(ByVal userid As String) As String

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance
        Dim objSysConfig As New CSysConfig

        Try
            Dim commonFun As PMSCommonFun
            commonFun = PMSCommonFun.getInstance


            Dim GatewayIP As String = objSysConfig.GetConfig("NomadixIP")

            Dim UName As String = objSysConfig.GetConfig("GatewayUsrName")
            UName = commonFun.DecrptString(UName)

            Dim Pwd As String = objSysConfig.GetConfig("GatewayPassword")
            Pwd = commonFun.DecrptString(Pwd)




            Dim Checkurl As String = "http://" & GatewayIP & "/check.shtml?" _
                                     & "adm_name=" & UName _
                                     & "&adm_pwd=" & Pwd

            ObjElog.write2LogFile(userid, "-------------------- CheckUrl: " & Checkurl)


            Dim request As HttpWebRequest = HttpWebRequest.Create(Checkurl)
            request.CookieContainer = New CookieContainer()
            request.AllowAutoRedirect = False

            Tresponse = CType(request.GetResponse(), HttpWebResponse)


            '------ Check the credential
            Dim ResLocation As String = Tresponse.Headers("Location")

            If ResLocation.Contains("login.shtml") Then
                ObjElog.write2LogFile(userid, "-------------------- Auth Result: FAILURE")
                Return "FAILURE"
            Else
                ObjElog.write2LogFile(userid, "-------------------- Auth Result: SUCCESS")
                Return "SUCCESS"
            End If

        Catch ex As Exception
            ObjElog.writeExceptionLogFile("Error_FetchCookies", ex)
            Return "FAILURE"
        End Try

    End Function

    Private Function KickOut(ByVal userid As String, ByVal IP As String, ByVal MAC As String) As String

        Dim objSysConfig As New CSysConfig
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Dim GWResp As HttpWebResponse
        Try

            Dim GatewayIP As String = objSysConfig.GetConfig("NomadixIP")


            Dim cook As Cookie = Nothing
            Dim ObjCookieCon As New CookieContainer
            For Each cook In Tresponse.Cookies

                ObjCookieCon.Add(New Uri("http://" & GatewayIP), cook)

            Next cook

            Tresponse.Close()

            Dim KickOutUrl As String = "http://" & GatewayIP & "/status/kickout_user.shtml?" _
                                      & "ip=" & IP _
                                      & "&mac=" & MAC


            ObjElog.write2LogFile(userid, "-------------------- KickOutUrl: " & KickOutUrl)

            Dim requestKick As HttpWebRequest = HttpWebRequest.Create(KickOutUrl)
            requestKick.CookieContainer = ObjCookieCon


            requestKick.Method = "GET"
            requestKick.AllowAutoRedirect = True

            Dim enc As Encoding = System.Text.Encoding.GetEncoding(1252)
            GWResp = CType(requestKick.GetResponse(), HttpWebResponse)

            Dim gwRespReader As StreamReader = New StreamReader(GWResp.GetResponseStream, enc)
            Dim gwReqStatus As HttpStatusCode = GWResp.StatusCode()


            ObjElog.write2LogFile(userid, "-------------------- 4IPNet HttpResponse: " & gwReqStatus.ToString())

            If gwReqStatus = HttpStatusCode.OK Then

                ObjElog.write2LogFile(userid, "-------------------- SUCCESS")
                GWResp.Close()
                Return "SUCCESS"

            Else
                ObjElog.write2LogFile(userid, "-------------------- FAILURE")
                GWResp.Close()
                Return "FAILURE"
            End If

        Catch ex As Exception
            ObjElog.writeExceptionLogFile("Error_KickOut", ex)
            GWResp.Close()
            Return "FAILURE"
        End Try


    End Function

    Public Function upGrade(ByRef userContext As UserContext) As String Implements IPMSService.upGrade
        Return Nothing
    End Function

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class



