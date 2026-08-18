Imports System.Data.Odbc
Imports System.Configuration


Public Class CouponV092
    Implements IPMSService

    Const PMSName As String = "ADC"
    Const PMSVersion As String = "1.2"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""
        Dim billId, loginId As String
        Dim currentime As String = ""

        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim ObjPlan As New CPlan
        Dim objBill As BillService

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults
        Dim objElog As LoggerService
        Dim ObjSysConfig As New CSysConfig


        If doAuth(userContext) Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            If userContext.item("usertype") = EUSERTYPE.COUPON Then
                objGuest = GuestService.getInstance
                If userContext.item("couponcount") <= 0 Or Not objGuest.isValidCoupon_MySql_Coupon(userContext) Then
                    'objMail = MailService.getInstance
                    'objMail.SendAdminMail(userContext, ErrTypes.CExp)
                    Return "COUPON EXPIRED"

                End If
            End If

            objElog = LoggerService.gtInstance
            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password

                objElog.write2LogFile(userContext.password, Now() & " --------- New Login Process ---------" & vbCrLf _
                                  & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)
            Else
                objElog.write2LogFile(userContext.roomNo, Now() & " --------- New Login Process ---------" & vbCrLf _
                                  & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)
            End If


            '---------------- START Create userid and password for freeradius  ----
            Dim ElinaAutoUsername As String = ""
            objLogInOut = LogInOutService.getInstance
            ElinaAutoUsername = objLogInOut.ElinaGetUsername()


            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                userContext.item("elinaid") = userContext.password & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                userContext.item("elinapwd") = userContext.password.Trim

                'userContext.item("elinapwd") = UCase(userContext.item("elinaid"))

            ElseIf userContext.item("logunorpwd") = "seatno" Then ' Log write userid or password
                userContext.item("elinaid") = userContext.userId & "_" & userContext.password & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                userContext.item("elinapwd") = userContext.password.Trim

                userContext.item("elinaid") = Trim(Replace(userContext.item("elinaid"), " ", "_"))
                userContext.item("elinapwd") = Trim(Replace(userContext.item("elinapwd"), " ", "_"))

                Dim FrOLname As String = Trim(ObjSysConfig.GetConfig("FrOLNameLen"))

                If FrOLname <= "0" Then
                    FrOLname = "10"

                End If
                userContext.item("elinapwd") = Mid(userContext.item("elinapwd"), 1, FrOLname)

            Else
                Dim T_Uid As String = userContext.roomNo
                If T_Uid.Contains("+") Then
                    T_Uid = T_Uid.Replace("+", "")
                Else
                    T_Uid = userContext.roomNo
                End If
                'userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                'userContext.item("elinapwd") = userContext.roomNo.Trim

                userContext.item("elinaid") = userContext.item("grcid") & "_" & T_Uid & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                userContext.item("elinapwd") = T_Uid.Trim

            End If


            '----------- START Upper Case ---------------
            userContext.item("elinaid") = UCase(userContext.item("elinaid"))
            userContext.item("elinapwd") = UCase(userContext.item("elinapwd"))
            '----------- END Upper Case ---------------


            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd_MySql(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))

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

                currentime = Format(Now, "yyyy-MM-dd HH:mm:ss")
                userContext.item("logintime") = currentime


                objBill = BillService.getInstance
                billId = objBill.RaiseBill_MySql(userContext)
                userContext.item("billid") = billId

                If billId = "-1" Then
                    Return "Failure"
                End If

                objGuest = GuestService.getInstance
                objGuest.deleteACoupon(userContext.item("grcid"))

                objLogInOut = LogInOutService.getInstance
                loginId = objLogInOut.loginWithDevLimit_MySql(userContext, 1)

                'objMail = MailService.getInstance
                'objMail.SendAdminMail(userContext, ErrTypes.RLBPandANS)

                Return "SUCCESS"
            Else
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " -- Gateway Status: FAILURE" & vbCrLf)

                Return "FAILURE"

            End If

        Else
            Dim tmsg As String = "INVALID CREDENTIAL"

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.ndxRLF)

            Return tmsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin


        Dim objSysConfig As New CSysConfig
        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))
        If UCase(InetAftChkOut) = "NO" Then

            If userContext.item("logunorpwd") = "seatno" Then '---Auth SeatNo and Surname
                If doAuth(userContext) = False Then

                    'Dim ObjElog As LoggerService

                    'ObjElog = LoggerService.gtInstance
                    'ObjElog.write2LogFile(userContext.roomNo, Now() & " ----- Departure Time Reached")

                    Return "Departure Time Reached"
                End If
            End If

        End If
        ' --------------------END If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----

        Dim objMail As MailService
        Dim loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults
        Dim objElog As LoggerService

        Dim ObjElog1 As LoggerService
        ObjElog1 = LoggerService.gtInstance

        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
            ObjElog1.write2LogFile(userContext.password, Now() & " --- Re-Login Process --------- ")
        Else
            ObjElog1.write2LogFile(userContext.roomNo, Now() & " --- Re-Login Process --------- ")
        End If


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

                    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                        objElog.write2LogFile(userContext.password, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                    Else
                        objElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                    End If

                    Return "MAXDEVREACHED"
                Else

                    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                        objElog.write2LogFile(userContext.password, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    Else
                        objElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    End If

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

        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
            ObjElog1.write2LogFile(userContext.password, Now() & " --- RemainingTime:" & accessTime)
        Else
            ObjElog1.write2LogFile(userContext.roomNo, Now() & " --- RemainingTime:" & accessTime)
        End If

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
            loginId = objLogInOut.loginWithDevLimit(userContext, 1)

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                '  objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
            Else
                '------- START MAC change option is enable or disable --------
                If UCase(MacChangeOpt) = "NO" Then
                    '  objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
                Else
                    '-- To delete old mac from nomadix , if the user logs in new laptop
                    'iGateway.delete(userContext)

                    'objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgS)
                End If
                '------- END MAC change option is enable or disable --------

            End If

            Return "SUCCESS"

            'ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
            '    userContext.item("logintime") = Now

            '    objLogInOut = LogInOutService.getInstance
            '    loginId = objLogInOut.loginWithDevLimit(userContext, 0)

            '    objMail = MailService.getInstance

            '    If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
            '        objMail.SendAdminMail(userContext, ErrTypes.RReLF)
            '    Else
            '        objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgF)
            '    End If


            '    Return "FAILURE"
        Else
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " -- ReLogin PostAuth Status: FAILURE" & vbCrLf)

            Return "FAILURE"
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
        Dim DepTime As DateTime

        objDbase = DbaseService.getInstance

        '----------- START Auth SeatNo and SurName for Lounge page --------------------------
        If userContext.item("logunorpwd") = "seatno" Then
            Dim Guestname As String = ""
            Guestname = Replace(userContext.password, "'", "''") '---- Only for database operation

            sqlQuery = "SELECT top 1 seatno, passengername, flightdeptime, paxid FROM PaxInfo WHERE seatno = '" & userContext.userId & "' and passengername like '" & Guestname & "/%' and  flightdeptime >= getdate() order by paxid desc"

            DS = objDbase.DsWithoutUpdate(sqlQuery)

            If DS.Tables(0).Rows.Count > 0 Then
                seatno = DS.Tables(0).Rows(0).Item("seatno")
                PassengerName = DS.Tables(0).Rows(0).Item("passengername")
                DepTime = DS.Tables(0).Rows(0).Item("flightdeptime")
                paxid = DS.Tables(0).Rows(0).Item("paxid")
                userContext.item("paxid") = paxid
            Else
                Return False
            End If

            If Not String.IsNullOrEmpty(seatno) And Not String.IsNullOrEmpty(PassengerName) And Not String.IsNullOrEmpty(DepTime) Then

                Dim Arr_Name As String()
                Dim SurName As String = ""
                Arr_Name = PassengerName.Split("/")
                SurName = Arr_Name(0)

                Dim objElog As LoggerService
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.userId, Now() & " -- DB SeatNo:" & seatno & " -- SurName:" & SurName & " -- DepTime:" & DepTime & vbCrLf)

                If SurName <> "" Or SurName <> Nothing Then
                    If seatno.ToUpper() = userContext.userId.ToUpper() And SurName.ToUpper() = userContext.password.ToUpper And DepTime >= Now() Then

                        '-------------- START Populate the Guest table -------------- Why added here, Need to populate the ElinaUser Table
                        Dim guestId As String
                        Dim objGuest As GuestService
                        objGuest = GuestService.getInstance
                        guestId = objGuest.NewGuest(userContext)
                        userContext.item("grcid") = guestId

                        '-------------- END Populate the Guest table -------------- 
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
            '----------- END Auth SeatNo and SurName for Lounge page --------------------------
        Else

            If userContext.item("logunorpwd") = "pwd" Then
                sqlQuery = "Select * from Coupons where CouponPassword = '" & userContext.password & "' order by couponid desc"

            Else
                sqlQuery = "Select * from Coupons where CouponUserId = '" & userContext.userId & "' And CouponPassword = '" & userContext.password & "' order by couponid desc"
            End If

            DS = objDbase.DsWithoutUpdate(sqlQuery)

            If DS.Tables(0).Rows.Count > 0 Then
                usrId = DS.Tables(0).Rows(0).Item("CouponUserId")
                usrPwd = DS.Tables(0).Rows(0).Item("CouponPassword")


                If userContext.item("logunorpwd") = "pwd" Then
                    If Not String.IsNullOrEmpty(usrId) And Not String.IsNullOrEmpty(usrPwd) Then
                        If usrPwd.ToUpper() = userContext.password.ToUpper() Then
                            userContext.selectedPlanId = DS.Tables(0).Rows(0).Item("CouponPlanid")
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

                    If Not String.IsNullOrEmpty(usrId) And Not String.IsNullOrEmpty(usrPwd) Then
                        If usrId.ToUpper() = userContext.userId.ToUpper() And usrPwd.ToUpper() = userContext.password.ToUpper() Then
                            userContext.selectedPlanId = DS.Tables(0).Rows(0).Item("CouponPlanid")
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
                End If
            Else
                Return False
            End If

        End If


    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet

        Dim SQL_query, OldMAC As String
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, GrCId, BillId, PlanId, Rtime As Long
        Dim AccessGranted As Boolean
        Dim Ds As DataSet
        Dim Guestname As String = ""

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Ctime = Now

        Dim T_CurDate As String = ""
        T_CurDate = Format(Ctime, "yyyy-MM-dd HH:mm:ss")



        If userContext.item("logunorpwd") = "pwd" Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                        "AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginId DESC"

        ElseIf userContext.item("logunorpwd") = "seatno" Then '----------- Login from Lounge (SeatNo, SurName)

            Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                                               "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                                       "AND (Guest.GuestRoomNo = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"

        Else
            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                        "AND (CouponUserId = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > '" & T_CurDate & "')) ORDER BY  LogDetails.LoginId DESC"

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