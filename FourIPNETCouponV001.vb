Imports System.Data.Odbc
Imports TekRadiusV1

Public Class FourIPNETCouponV001
    Implements IPMSService


    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim ObjPlan As New CPlan
        Dim objMail As MailService
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Dim ObjSysConfig As New CSysConfig
        Dim TotalUsers As String = ObjSysConfig.GetConfig("TotalConcurUsers")

        ObjElog = LoggerService.gtInstance

        ObjElog.write2LogFile(userContext.userId, Now() & " ==== START Newlogin Process ==================" & vbCrLf)


        Try

            If DoAuthentication(userContext) Then

                If userContext.item("usertype") = EUSERTYPE.COUPON Then
                    objGuest = GuestService.getInstance
                    If userContext.item("couponcount") <= 0 Or Not objGuest.isValidCoupon(userContext) Then
                        objMail = MailService.getInstance
                        objMail.SendAdminMail(userContext, ErrTypes.CExp)

                        ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Newlogin Process ====================" & vbCrLf)
                        Return "COUPON EXPIRED"

                    End If
                End If

                '''-- START insert userid and password to users table ---- "MSSQL Table"
                '''-- Which belongs to TekRadius
                Dim userName, userpassword As String
                Dim occurence As Integer
                Dim obj_tekRadius As TekRadius
                Dim planValidity, accessTime As Long
                Dim Bandwidth As Integer
                ''--Instance creation for Tekradius database service
                obj_tekRadius = obj_tekRadius.getInstance
                ''-- End Instance creation for Tekradius database service

                'userName = userContext.userId & "_" & userContext.item("guestName") & "_" & Now.ToString("ddMMHHmmss")
                userName = userContext.userId & "_" & Now.ToString("ddMMHHmmss")
                userpassword = userContext.password 'Coupon password

                occurence = obj_tekRadius.Check_user(userName)

                ObjPlan.getPlaninfo(userContext.selectedPlanId)

                accessTime = ObjPlan.planTime
                planValidity = ObjPlan.planValidity
                Bandwidth = ObjPlan.planBWDN

                If occurence < 1 Then

                    Dim IsEnableBandwidth As String = Trim(ObjSysConfig.GetConfig("IsEnableBandwidth"))

                    If UCase(IsEnableBandwidth) = "YES" Then
                        obj_tekRadius.adduser(userName, userpassword, accessTime, planValidity, TotalUsers, Bandwidth)
                    Else
                        obj_tekRadius.adduser(userName, userpassword, accessTime, planValidity, TotalUsers)
                    End If

                    obj_tekRadius.adduser(userName, userpassword, accessTime, planValidity, TotalUsers)
                    userContext.item("Tekradiusuname") = userName ''userName
                    userContext.item("TekradiusPassword") = userpassword ''Password
                    ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                                & "-------------------- Radius Username: " & userName & vbCrLf _
                                                & "-------------------- Radius Password: " & userpassword & vbCrLf _
                                                & "-------------------- Successfully inserted" & vbCrLf)
                Else
                    userContext.item("Tekradiusuname") = userName ''userName
                    userContext.item("TekradiusPassword") = userpassword ''Password
                    ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius Already Existing" & vbCrLf _
                                                & "-------------------- Radius Username: " & userName & vbCrLf _
                                                & "-------------------- Radius Password: " & userpassword & vbCrLf)
                End If
                ''''''''''Here I have to conform user name success fully inserted or not
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Newlogin Process ====================" & vbCrLf)

                Return "Success"
                '''''''''''''''''''''''''''''''''''''End HSG200
            Else

                Dim tmsg As String = "Invalid Userid or Password"

                objLogInOut = LogInOutService.getInstance
                objLogInOut.loginfail(userContext, tmsg)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RREGLF)

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Newlogin Process ====================" & vbCrLf)

                Return tmsg

            End If
        Catch ex As Exception
            ObjElog.writeExceptionLogFile("AAA", ex)
            Return "Dear Guest!There is some technical problem,Kindly report to admin!"
        End Try

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim objGuest As GuestService
        Dim accessTime As Long
        Dim objPlan As New CPlan
        Dim ObjElog As LoggerService
        Dim objLogInOut As LogInOutService
        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        ObjElog = LoggerService.gtInstance
        ObjElog.write2LogFile(userContext.userId, Now() & " ==== START Re-login Process ==================" & vbCrLf)


        If userContext.item("usermac") <> "" Or userContext.item("usermac") <> Nothing Then

            '--------- START get Planid from plans table ---------------

            Dim DeviceRecMsg As String = ""
            Dim MaxDevLimit As String
            Dim MaxMACLimit As String
            objPlan.getPlaninfo(userContext.item("planid"), "", "")
            MaxDevLimit = objPlan.TotalConCurrentDev
            MaxMACLimit = MaxDevLimit
            '--------- END get Planid from plans table -----------------

            If userContext.pmsVersion = "7.1.1" Then '------- Device Limitation

                If userContext.item("loginbycookie") = False Then

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.item("usermac")) Then
                        If MaxDevLimit = "" Then MaxDevLimit = "0"


                        ObjElog = LoggerService.gtInstance

                        objLogInOut = LogInOutService.getInstance
                        If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.item("usermac") & vbCrLf)

                            ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Re-login Process ====================" & vbCrLf)

                            Return "MAXDEVREACHED"

                        Else
                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.item("usermac") & vbCrLf)
                        End If
                    End If
                End If


            ElseIf userContext.pmsVersion = "7.1.2" Then '------- MAC Limitation

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.item("usermac")) Then
                    If MaxMACLimit = "" Then MaxMACLimit = "0"

                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.item("usermac") & vbCrLf)

                        ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Re-login Process ====================" & vbCrLf)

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

        If userContext.item("loginbycookie") = True Then

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If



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


        '---------------- START Get UserId and password for re-login  ----
        objGuest = GuestService.getInstance
        objGuest.GetRadiusUsrIdAndPwd(userContext)
        '---------------- END Get UserId and password for re-login  ----

        ObjElog = LoggerService.gtInstance

        Dim obj_tekRadius As TekRadius
        obj_tekRadius = TekRadius.getInstance
        Dim temp_username As String = userContext.item("Tekradiusuname")
        obj_tekRadius.UpdateUser(temp_username, accessTime)


        ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                    & "-------------------- Radius Username: " & userContext.item("Tekradiusuname") & vbCrLf _
                                    & "-------------------- Radius Password: " & userContext.item("TekradiusPassword") & vbCrLf _
                                    & "-------------------- Radius RemainingTime  : " & accessTime & vbCrLf _
                                    & "-------------------- Successfully Updated" & vbCrLf)

        ObjElog.write2LogFile(userContext.userId, Now() & " ==== END Re-login Process ====================" & vbCrLf)

        Return "Success"

    End Function

    Private Function DoAuthentication(ByRef userCntxt As UserContext) As Boolean
        Dim PlanAmount As Double
        Dim PAmt As String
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



