Imports PMSPkgV1_0

Public Class CCookies

    Dim _grcId As String
    Dim _userType As EUSERTYPE
    Dim _expiryTime As DateTime
    Dim _serviceaccess As SERVICETYPE
    Dim _freeaccess As String
    Dim _roomno As String
    Dim _mac As String
    Dim _RadiusUsrName As String
    Dim _RadiusrPwd As String
    Dim _Plan As String
    Dim _dob As String
    Dim _isapiauth As String


    'Set/Create a Client side Cookie
    Public Function SetCookie(ByRef userContext As UserContext, ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim objPlan As New CPlan
        Dim loginTime, loginExpiryTime As DateTime
        Dim planValidity As Long
        Dim objSysConfig As New CSysConfig

        Dim PMSVersion As String = objSysConfig.GetConfig("PMSVersion")
        Dim PMSName As String = objSysConfig.GetConfig("PMSName")

        If userContext.item("serviceaccess") = SERVICETYPE.FREE Then
            loginExpiryTime = DateAdd(DateInterval.Month, 6, Now())

        ElseIf PMSVersion = "2.3.8" Then

            loginTime = userContext.item("logintime")
            loginExpiryTime = DateAdd(DateInterval.Month, 1, loginTime)

        Else
            loginTime = userContext.item("logintime")

            If userContext.item("accessgrant") Is Nothing Then

                If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(userContext.selectedPlanId)

                End If

                planValidity = objPlan.planValidity

                '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                    loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                End If
                '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

            Else
                If userContext.item("accessgrant") Then

                    loginExpiryTime = userContext.item("expirytime")

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    Dim TempExptime As Long = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And TempExptime >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = userContext.item("expirytime")
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                Else
                    planValidity = DateDiff(DateInterval.Second, userContext.item("lastlogintime"), userContext.item("expirytime"))

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                End If
            End If
        End If

        ClientCookie.Values.Add("grcid", userContext.item("grcid"))
        ClientCookie.Values.Add("ut", userContext.item("usertype"))
        ClientCookie.Values.Add("expdate", loginExpiryTime)
        ClientCookie.Values.Add("serviceaccess", userContext.item("serviceaccess"))
        ClientCookie.Values.Add("freeaccess", userContext.item("freeaccess"))
        ClientCookie.Values.Add("mac", userContext.machineId)
        ClientCookie.Expires = loginExpiryTime
        response.Cookies.Add(ClientCookie)
        Return True
    End Function

    Public Function SetCookieWithMAC(ByRef userContext As UserContext, ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim objPlan As New CPlan
        Dim loginTime, loginExpiryTime As DateTime
        Dim planValidity As Long
        Dim objSysConfig As New CSysConfig

        Dim PMSVersion As String = objSysConfig.GetConfig("PMSVersion")
        Dim PMSName As String = objSysConfig.GetConfig("PMSName")

        If userContext.item("serviceaccess") = SERVICETYPE.FREE Then
            loginExpiryTime = DateAdd(DateInterval.Month, 6, Now())

        ElseIf PMSVersion = "2.3.8" Then

            loginTime = userContext.item("logintime")
            loginExpiryTime = DateAdd(DateInterval.Month, 1, loginTime)

        Else
            loginTime = userContext.item("logintime")

            If userContext.item("accessgrant") Is Nothing Then

                If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(userContext.selectedPlanId)

                End If

                planValidity = objPlan.planValidity

                '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                    loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                End If
                '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

            Else
                If userContext.item("accessgrant") Then

                    loginExpiryTime = userContext.item("expirytime")

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    Dim TempExptime As Long = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And TempExptime >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = userContext.item("expirytime")
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                Else
                    planValidity = DateDiff(DateInterval.Second, userContext.item("lastlogintime"), userContext.item("expirytime"))

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                End If
            End If
        End If

        ClientCookie.Values.Add("grcid", userContext.item("grcid"))
        ClientCookie.Values.Add("ut", userContext.item("usertype"))
        ClientCookie.Values.Add("expdate", loginExpiryTime)
        ClientCookie.Values.Add("serviceaccess", userContext.item("serviceaccess"))
        ClientCookie.Values.Add("freeaccess", userContext.item("freeaccess"))
        ClientCookie.Values.Add("mac", userContext.item("usermac"))
        ClientCookie.Expires = loginExpiryTime
        response.Cookies.Add(ClientCookie)
        Return True
    End Function

    Public Function SetCookieWithUpgrade(ByRef userContext As UserContext, ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientidupgrade")

        Dim ExpDate As DateTime
        ExpDate = Now.AddHours(1)

        ClientCookie.Values.Add("grcid", userContext.item("grcid"))
        ClientCookie.Values.Add("ut", userContext.item("usertype"))
        ClientCookie.Values.Add("tekuname", userContext.item("Tekradiusuname"))
        ClientCookie.Values.Add("tekpwd", userContext.item("TekradiusPassword"))
        ClientCookie.Values.Add("plan", userContext.selectedPlanId)
        ClientCookie.Values.Add("expdate", ExpDate)
        response.Cookies.Add(ClientCookie)
        Return True
    End Function

    Public Function SetCookieWithSerialize(ByRef UsrCred As Hashtable, ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim objPlan As New CPlan
        Dim loginTime, loginExpiryTime As DateTime
        Dim planValidity As Long
        Dim objSysConfig As New CSysConfig

        Dim accessTime As String
        Dim PMSVersion As String = objSysConfig.GetConfig("PMSVersion")
        Dim PMSName As String = objSysConfig.GetConfig("PMSName")

        Dim CouponVersion As String = objSysConfig.GetConfig("CouponVersion")

        If UsrCred.Item("serviceaccess") = SERVICETYPE.FREE Then
            loginExpiryTime = DateAdd(DateInterval.Month, 6, Now())

        ElseIf PMSVersion = "2.3.8" Then

            loginTime = UsrCred.Item("logintime")
            loginExpiryTime = DateAdd(DateInterval.Month, 1, loginTime)

        Else
            loginTime = UsrCred.Item("logintime")

            If UsrCred.Item("accessgrant") Is Nothing Then

                If UsrCred.Item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"), ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"))

                End If


                If UsrCred.Item("usertype") = EUSERTYPE.ROOM And UCase(PMSName) = "FIAS" And (PMSVersion = "9.1.1") Then

                    loginTime = Now

                    Dim NoofDays As String = UsrCred.Item("noofdays")
                    Dim T_NoofDays As Integer

                    If NoofDays = "" Or NoofDays = Nothing Then
                        T_NoofDays = 1
                    Else
                        T_NoofDays = CInt(NoofDays)
                    End If

                    accessTime = T_NoofDays * 86400
                    planValidity = accessTime
                ElseIf UsrCred.Item("usertype") = EUSERTYPE.COUPON And CouponVersion = "9.4.1" Then

                    loginTime = Now
                    planValidity = objPlan.planValidity
                Else
                    planValidity = objPlan.planValidity
                End If
               

                '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                    loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                End If
                '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

            Else
                If UsrCred.Item("accessgrant") Then

                    loginExpiryTime = UsrCred.Item("expirytime")

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    Dim TempExptime As Long = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And TempExptime >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = UsrCred.Item("expirytime")
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                Else
                    planValidity = DateDiff(DateInterval.Second, UsrCred.Item("lastlogintime"), UsrCred.Item("expirytime"))

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                End If
            End If
        End If

        ClientCookie.Values.Add("grcid", UsrCred.Item("grcid"))
        ClientCookie.Values.Add("ut", UsrCred.Item("usertype"))
        ClientCookie.Values.Add("expdate", loginExpiryTime)
        ClientCookie.Values.Add("serviceaccess", UsrCred.Item("serviceaccess"))
        ClientCookie.Values.Add("freeaccess", UsrCred.Item("freeaccess"))
        ClientCookie.Values.Add("mac", UsrCred.Item("machineId"))
        ClientCookie.Expires = loginExpiryTime
        response.Cookies.Add(ClientCookie)
        Return True
    End Function

    Public Function SetCookieWithSerializeAPIAuth(ByRef UsrCred As Hashtable, ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim objPlan As New CPlan
        Dim loginTime, loginExpiryTime As DateTime
        Dim planValidity As Long
        Dim objSysConfig As New CSysConfig

        Dim PMSVersion As String = objSysConfig.GetConfig("PMSVersion")
        Dim PMSName As String = objSysConfig.GetConfig("PMSName")

        If UsrCred.Item("serviceaccess") = SERVICETYPE.FREE Then
            loginExpiryTime = DateAdd(DateInterval.Month, 6, Now())

        ElseIf PMSVersion = "2.3.8" Then

            loginTime = UsrCred.Item("logintime")
            loginExpiryTime = DateAdd(DateInterval.Month, 1, loginTime)

        Else
            loginTime = UsrCred.Item("logintime")

            If UsrCred.Item("accessgrant") Is Nothing Then

                If UsrCred.Item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"), ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"))

                End If

                planValidity = objPlan.planValidity

                '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                    loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                End If
                '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

            Else
                If UsrCred.Item("accessgrant") Then

                    loginExpiryTime = UsrCred.Item("expirytime")

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    Dim TempExptime As Long = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And TempExptime >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = UsrCred.Item("expirytime")
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                Else
                    planValidity = DateDiff(DateInterval.Second, UsrCred.Item("lastlogintime"), UsrCred.Item("expirytime"))

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                End If
            End If
        End If

        ClientCookie.Values.Add("grcid", UsrCred.Item("grcid"))
        ClientCookie.Values.Add("ut", UsrCred.Item("usertype"))
        ClientCookie.Values.Add("expdate", loginExpiryTime)
        ClientCookie.Values.Add("serviceaccess", UsrCred.Item("serviceaccess"))
        ClientCookie.Values.Add("freeaccess", UsrCred.Item("freeaccess"))
        ClientCookie.Values.Add("mac", UsrCred.Item("machineId"))
        ClientCookie.Values.Add("isasrapiauth", UsrCred.Item("isasrapiauth"))
        ClientCookie.Expires = loginExpiryTime
        response.Cookies.Add(ClientCookie)
        Return True
    End Function

    Public Function SetCookieWithSerializeDOB(ByRef UsrCred As Hashtable, ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim objPlan As New CPlan
        Dim loginTime, loginExpiryTime As DateTime
        Dim planValidity As Long
        Dim objSysConfig As New CSysConfig

        Dim PMSVersion As String = objSysConfig.GetConfig("PMSVersion")
        Dim PMSName As String = objSysConfig.GetConfig("PMSName")

        If UsrCred.Item("serviceaccess") = SERVICETYPE.FREE Then
            loginExpiryTime = DateAdd(DateInterval.Month, 6, Now())

        ElseIf PMSVersion = "2.3.8" Then

            loginTime = UsrCred.Item("logintime")
            loginExpiryTime = DateAdd(DateInterval.Month, 1, loginTime)

        Else
            loginTime = UsrCred.Item("logintime")

            If UsrCred.Item("accessgrant") Is Nothing Then

                If UsrCred.Item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"), ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"))

                End If

                planValidity = objPlan.planValidity

                '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                    loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                End If
                '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

            Else
                If UsrCred.Item("accessgrant") Then

                    loginExpiryTime = UsrCred.Item("expirytime")

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    Dim TempExptime As Long = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And TempExptime >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = UsrCred.Item("expirytime")
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                Else
                    planValidity = DateDiff(DateInterval.Second, UsrCred.Item("lastlogintime"), UsrCred.Item("expirytime"))

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                End If
            End If
        End If

        ClientCookie.Values.Add("grcid", UsrCred.Item("grcid"))
        ClientCookie.Values.Add("ut", UsrCred.Item("usertype"))
        ClientCookie.Values.Add("expdate", loginExpiryTime)
        ClientCookie.Values.Add("serviceaccess", UsrCred.Item("serviceaccess"))
        ClientCookie.Values.Add("freeaccess", UsrCred.Item("freeaccess"))
        ClientCookie.Values.Add("mac", UsrCred.Item("machineId"))
        ClientCookie.Values.Add("dob", UsrCred.Item("dob"))
        ClientCookie.Expires = loginExpiryTime
        response.Cookies.Add(ClientCookie)
        Return True
    End Function

    Public Function SetCookieWithSerialize_Lang(ByRef UsrCred As Hashtable, ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim objPlan As New CPlan
        Dim loginTime, loginExpiryTime As DateTime
        Dim planValidity As Long
        Dim objSysConfig As New CSysConfig

        Dim PMSVersion As String = objSysConfig.GetConfig("PMSVersion")
        Dim PMSName As String = objSysConfig.GetConfig("PMSName")

        If UsrCred.Item("serviceaccess") = SERVICETYPE.FREE Then
            loginExpiryTime = DateAdd(DateInterval.Month, 6, Now())

        ElseIf PMSVersion = "2.3.8" Then

            loginTime = UsrCred.Item("logintime")
            loginExpiryTime = DateAdd(DateInterval.Month, 1, loginTime)

        Else
            'loginTime = UsrCred.Item("logintime")
            loginTime = Now()

            If UsrCred.Item("accessgrant") Is Nothing Then

                If UsrCred.Item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"), ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"))

                End If

                planValidity = objPlan.planValidity

                '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                    loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                End If
                '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

            Else
                If UsrCred.Item("accessgrant") Then

                    loginExpiryTime = UsrCred.Item("expirytime")

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    Dim TempExptime As Long = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And TempExptime >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = UsrCred.Item("expirytime")
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                Else
                    planValidity = DateDiff(DateInterval.Second, UsrCred.Item("lastlogintime"), UsrCred.Item("expirytime"))

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                End If
            End If
        End If

        ClientCookie.Values.Add("grcid", UsrCred.Item("grcid"))
        ClientCookie.Values.Add("ut", UsrCred.Item("usertype"))
        ClientCookie.Values.Add("expdate", loginExpiryTime)
        ClientCookie.Values.Add("serviceaccess", UsrCred.Item("serviceaccess"))
        ClientCookie.Values.Add("freeaccess", UsrCred.Item("freeaccess"))
        ClientCookie.Values.Add("mac", UsrCred.Item("machineId"))
        ClientCookie.Expires = loginExpiryTime
        response.Cookies.Add(ClientCookie)
        Return True
    End Function

    Public Function SetCookieWithSerialize_Lang(ByRef UsrCred As UserContext, ByRef response As HttpResponse, ByVal temp As String) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim objPlan As New CPlan
        Dim loginTime, loginExpiryTime As DateTime
        Dim planValidity As Long
        Dim objSysConfig As New CSysConfig

        Dim PMSVersion As String = objSysConfig.GetConfig("PMSVersion")
        Dim PMSName As String = objSysConfig.GetConfig("PMSName")

        If UsrCred.Item("serviceaccess") = SERVICETYPE.FREE Then
            loginExpiryTime = DateAdd(DateInterval.Month, 6, Now())

        ElseIf PMSVersion = "2.3.8" Then

            loginTime = UsrCred.Item("logintime")
            loginExpiryTime = DateAdd(DateInterval.Month, 1, loginTime)

        Else
            'loginTime = UsrCred.Item("logintime")
            loginTime = Now()

            If UsrCred.Item("accessgrant") Is Nothing Then

                If UsrCred.Item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"), ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"))

                End If

                planValidity = objPlan.planValidity

                '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                    loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                End If
                '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

            Else
                If UsrCred.Item("accessgrant") Then

                    loginExpiryTime = UsrCred.Item("expirytime")

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    Dim TempExptime As Long = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And TempExptime >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = UsrCred.Item("expirytime")
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                Else
                    planValidity = DateDiff(DateInterval.Second, UsrCred.Item("lastlogintime"), UsrCred.Item("expirytime"))

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                End If
            End If
        End If

        ClientCookie.Values.Add("grcid", UsrCred.Item("grcid"))
        ClientCookie.Values.Add("ut", UsrCred.Item("usertype"))
        ClientCookie.Values.Add("expdate", loginExpiryTime)
        ClientCookie.Values.Add("serviceaccess", UsrCred.Item("serviceaccess"))
        ClientCookie.Values.Add("freeaccess", UsrCred.Item("freeaccess"))
        ClientCookie.Values.Add("mac", UsrCred.Item("machineId"))
        ClientCookie.Expires = loginExpiryTime
        response.Cookies.Add(ClientCookie)
        Return True
    End Function

    Public Function SetCookieWithSerializeWithRN(ByRef UsrCred As Hashtable, ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim objPlan As New CPlan
        Dim loginTime, loginExpiryTime As DateTime
        Dim planValidity As Long
        Dim objSysConfig As New CSysConfig


        Dim PMSVersion As String = objSysConfig.GetConfig("PMSVersion")
        Dim PMSName As String = objSysConfig.GetConfig("PMSName")

        If UsrCred.Item("serviceaccess") = SERVICETYPE.FREE Then
            loginExpiryTime = DateAdd(DateInterval.Month, 6, Now())

        ElseIf PMSVersion = "2.3.8" Then

            loginTime = UsrCred.Item("logintime")
            loginExpiryTime = DateAdd(DateInterval.Month, 1, loginTime)

        Else
            loginTime = UsrCred.Item("logintime")

            If UsrCred.Item("accessgrant") Is Nothing Then

                If UsrCred.Item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"), ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"))

                End If

                planValidity = objPlan.planValidity

                '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                    loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                End If
                '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

            Else
                If UsrCred.Item("accessgrant") Then

                    loginExpiryTime = UsrCred.Item("expirytime")

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    Dim TempExptime As Long = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And TempExptime >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = UsrCred.Item("expirytime")
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                Else
                    planValidity = DateDiff(DateInterval.Second, UsrCred.Item("lastlogintime"), UsrCred.Item("expirytime"))

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                End If
            End If
        End If

        ClientCookie.Values.Add("grcid", UsrCred.Item("grcid"))
        ClientCookie.Values.Add("ut", UsrCred.Item("usertype"))
        ClientCookie.Values.Add("expdate", loginExpiryTime)
        ClientCookie.Values.Add("serviceaccess", UsrCred.Item("serviceaccess"))
        ClientCookie.Values.Add("freeaccess", UsrCred.Item("freeaccess"))
        ClientCookie.Values.Add("roomno", UsrCred.Item("temproomno"))
        ClientCookie.Values.Add("mac", UsrCred.Item("machineId"))
        ClientCookie.Expires = loginExpiryTime
        response.Cookies.Add(ClientCookie)
        Return True
    End Function

    Public Function SetCookieWithSerializeWithRNAndLN(ByRef UsrCred As Hashtable, ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim objPlan As New CPlan
        Dim loginTime, loginExpiryTime As DateTime
        Dim planValidity As Long
        Dim objSysConfig As New CSysConfig


        Dim PMSVersion As String = objSysConfig.GetConfig("PMSVersion")
        Dim PMSName As String = objSysConfig.GetConfig("PMSName")

        If UsrCred.Item("serviceaccess") = SERVICETYPE.FREE Then
            loginExpiryTime = DateAdd(DateInterval.Month, 6, Now())

        ElseIf PMSVersion = "2.3.8" Then

            loginTime = UsrCred.Item("logintime")
            loginExpiryTime = DateAdd(DateInterval.Month, 1, loginTime)

        Else
            loginTime = UsrCred.Item("logintime")

            If UsrCred.Item("accessgrant") Is Nothing Then

                If UsrCred.Item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"), ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(UsrCred.Item("selectedPlanId"))

                End If

                planValidity = objPlan.planValidity

                '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                    loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                End If
                '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

            Else
                If UsrCred.Item("accessgrant") Then

                    loginExpiryTime = UsrCred.Item("expirytime")

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    Dim TempExptime As Long = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And TempExptime >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = UsrCred.Item("expirytime")
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                Else
                    planValidity = DateDiff(DateInterval.Second, UsrCred.Item("lastlogintime"), UsrCred.Item("expirytime"))

                    '----------- START Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------
                    If UCase(PMSName) = "OPERA" And PMSVersion = "33" And planValidity >= 86400 Then
                        loginExpiryTime = DateAdd(DateInterval.Hour, 24, loginTime)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If
                    '----------- END Set the cookies default 24 hours if select plan more then 24 hrs for "Home Page URL" in ndx --------

                End If
            End If
        End If

        ClientCookie.Values.Add("grcid", UsrCred.Item("grcid"))
        ClientCookie.Values.Add("ut", UsrCred.Item("usertype"))
        ClientCookie.Values.Add("expdate", loginExpiryTime)
        ClientCookie.Values.Add("serviceaccess", UsrCred.Item("serviceaccess"))
        ClientCookie.Values.Add("freeaccess", UsrCred.Item("freeaccess"))
        ClientCookie.Values.Add("roomno", UsrCred.Item("temproomno"))
        ClientCookie.Values.Add("mac", UsrCred.Item("machineId"))
        ClientCookie.Expires = loginExpiryTime
        response.Cookies.Add(ClientCookie)
        Return True
    End Function

    'Read / Get the values of a cookie
    Public Function ReadCookie(ByRef Request As HttpRequest) As Boolean

        Try
            If Not Request.Cookies("__clientid") Is Nothing Then
                _grcId = Request.Cookies("__clientid")("grcid")
                _userType = Request.Cookies("__clientid")("ut")
                _expiryTime = Request.Cookies("__clientid")("expdate")
                _serviceaccess = Request.Cookies("__clientid")("serviceaccess")
                _freeaccess = Request.Cookies("__clientid")("freeaccess")
                _mac = Request.Cookies("__clientid")("mac")

                If _grcId.Length = 0 Or _mac.Length = 0 Then
                    ReadCookie = False
                Else
                    ReadCookie = True
                End If

            Else
                ReadCookie = False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("ReadCookies-Ex", ex)
            ReadCookie = False
        End Try
    End Function

    'Read / Get the values of a cookie
    Public Function ReadCookieAPIAuth(ByRef Request As HttpRequest) As Boolean

        Try
            If Not Request.Cookies("__clientid") Is Nothing Then
                _grcId = Request.Cookies("__clientid")("grcid")
                _userType = Request.Cookies("__clientid")("ut")
                _expiryTime = Request.Cookies("__clientid")("expdate")
                _serviceaccess = Request.Cookies("__clientid")("serviceaccess")
                _freeaccess = Request.Cookies("__clientid")("freeaccess")
                _mac = Request.Cookies("__clientid")("mac")
                _isapiauth = Request.Cookies("__clientid")("isasrapiauth")

                If _grcId.Length = 0 Or _mac.Length = 0 Then
                    ReadCookieAPIAuth = False
                Else
                    ReadCookieAPIAuth = True
                End If

            Else
                ReadCookieAPIAuth = False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("ReadCookies-Ex", ex)
            ReadCookieAPIAuth = False
        End Try
    End Function

    Public Function ReadCookieUpgrade(ByRef Request As HttpRequest) As Boolean

        Try
            If Not Request.Cookies("__clientidupgrade") Is Nothing Then
                _grcId = Request.Cookies("__clientidupgrade")("grcid")
                _userType = Request.Cookies("__clientidupgrade")("ut")
                _expiryTime = Request.Cookies("__clientidupgrade")("expdate")
                _RadiusUsrName = Request.Cookies("__clientidupgrade")("tekuname")
                _RadiusrPwd = Request.Cookies("__clientidupgrade")("tekpwd")
                _Plan = Request.Cookies("__clientidupgrade")("plan")

                If _grcId.Length = 0 Or _RadiusUsrName.Length = 0 Or _RadiusrPwd.Length = 0 Or _Plan.Length = 0 Then
                    ReadCookieUpgrade = False
                Else
                    ReadCookieUpgrade = True
                End If
            Else
                ReadCookieUpgrade = False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("ReadCookiesUpgrade-Ex", ex)
            ReadCookieUpgrade = False
        End Try
    End Function

    Public Function ReadCookieWithoutFree(ByRef Request As HttpRequest) As Boolean

        Try
            If Not Request.Cookies("__clientid") Is Nothing Then
                _grcId = Request.Cookies("__clientid")("grcid")
                _userType = Request.Cookies("__clientid")("ut")
                _expiryTime = Request.Cookies("__clientid")("expdate")
                _serviceaccess = Request.Cookies("__clientid")("serviceaccess")
                _mac = Request.Cookies("__clientid")("mac")

                If _grcId.Length = 0 Or _mac.Length = 0 Then
                    ReadCookieWithoutFree = False
                Else
                    ReadCookieWithoutFree = True
                End If

            Else
                ReadCookieWithoutFree = False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("ReadCookies-Ex", ex)
            ReadCookieWithoutFree = False
        End Try
    End Function

    Public Function ReadCookieWithoutMAC(ByRef Request As HttpRequest) As Boolean

        Try
            If Not Request.Cookies("__clientid") Is Nothing Then
                _grcId = Request.Cookies("__clientid")("grcid")
                _userType = Request.Cookies("__clientid")("ut")
                _expiryTime = Request.Cookies("__clientid")("expdate")
                _serviceaccess = Request.Cookies("__clientid")("serviceaccess")

                If _grcId.Length = 0 Then
                    ReadCookieWithoutMAC = False
                Else
                    ReadCookieWithoutMAC = True
                End If

            Else
                ReadCookieWithoutMAC = False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("ReadCookies-Ex", ex)
            ReadCookieWithoutMAC = False
        End Try
    End Function

    'Read / Get the values of a cookie
    Public Function ReadCookieWithRN(ByRef Request As HttpRequest) As Boolean
        If Not Request.Cookies("__clientid") Is Nothing Then
            _grcId = Request.Cookies("__clientid")("grcid")
            _userType = Request.Cookies("__clientid")("ut")
            _expiryTime = Request.Cookies("__clientid")("expdate")
            _serviceaccess = Request.Cookies("__clientid")("serviceaccess")
            _freeaccess = Request.Cookies("__clientid")("freeaccess")
            _roomno = Request.Cookies("__clientid")("roomno")
            _mac = Request.Cookies("__clientid")("mac")
            ReadCookieWithRN = True
        Else
            ReadCookieWithRN = False
        End If
    End Function


    Public Function ReadCookieWithDOB(ByRef Request As HttpRequest) As Boolean

        Try
            If Not Request.Cookies("__clientid") Is Nothing Then
                _grcId = Request.Cookies("__clientid")("grcid")
                _userType = Request.Cookies("__clientid")("ut")
                _expiryTime = Request.Cookies("__clientid")("expdate")
                _serviceaccess = Request.Cookies("__clientid")("serviceaccess")
                _freeaccess = Request.Cookies("__clientid")("freeaccess")
                _mac = Request.Cookies("__clientid")("mac")
                _dob = Request.Cookies("__clientid")("dob")

                If _grcId.Length = 0 Or _mac.Length = 0 Then
                    ReadCookieWithDOB = False
                Else
                    ReadCookieWithDOB = True
                End If

            Else
                ReadCookieWithDOB = False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("ReadCookies-Ex", ex)
            ReadCookieWithDOB = False
        End Try
    End Function


    Public Function ReadCookie_planconfirm(ByRef Request As HttpRequest) As Boolean

        Try
            If Not Request.Cookies("__planconfirm") Is Nothing Then
                ReadCookie_planconfirm = True
            Else
                ReadCookie_planconfirm = False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("ReadCookies_ReadCookie_planconfirm-Ex", ex)
            ReadCookie_planconfirm = False
        End Try
    End Function

    Public Function ReadCookie_planconfirm1(ByRef Request As HttpRequest) As Boolean

        Try
            If Not Request.Cookies("__planconfirm1") Is Nothing Then
                ReadCookie_planconfirm1 = True
            Else
                ReadCookie_planconfirm1 = False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("ReadCookies_ReadCookie_planconfirm-Ex", ex)
            ReadCookie_planconfirm1 = False
        End Try
    End Function

    'Set/Create a Client side Cookie
    Public Function ResetCookie(ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim ExpDate As DateTime
        ExpDate = Now.AddYears(-1)
        ClientCookie.Values.Add("grcid", 0)
        ClientCookie.Values.Add("ut", 0)
        ClientCookie.Values.Add("expdate", ExpDate)
        ClientCookie.Values.Add("serviceaccess", SERVICETYPE.RESETCOOKIE)
        ClientCookie.Expires = ExpDate
        ClientCookie.Values.Add("freeaccess", 0)
        ClientCookie.Values.Add("mac", "00:00:00:00:00:00")
        response.Cookies.Add(ClientCookie)
        ResetCookie = True
    End Function

    'Set/Create a Client side Cookie
    Public Function ResetCookieUpgrade(ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientidupgrade")
        Dim ExpDate As DateTime
        ExpDate = Now.AddYears(-1)

        ClientCookie.Values.Add("grcid", 0)
        ClientCookie.Expires = ExpDate
        response.Cookies.Add(ClientCookie)
        ResetCookieUpgrade = True
    End Function

    'Set/Create a Client side Cookie
    Public Function ResetCookieWithRN(ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__clientid")
        Dim ExpDate As DateTime
        ExpDate = Now.AddYears(-1)
        ClientCookie.Values.Add("grcid", 0)
        ClientCookie.Values.Add("ut", 0)
        ClientCookie.Values.Add("expdate", ExpDate)
        ClientCookie.Values.Add("serviceaccess", SERVICETYPE.RESETCOOKIE)
        ClientCookie.Expires = ExpDate
        ClientCookie.Values.Add("freeaccess", 0)
        ClientCookie.Values.Add("roomno", 0)
        response.Cookies.Add(ClientCookie)
        ResetCookieWithRN = True
    End Function

    'Set/Create a Client side Cookie
    Public Function ResetCookiePlanConfirm(ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__planconfirm")
        Dim ExpDate As DateTime
        ExpDate = Now.AddYears(-1)

        ClientCookie.Expires = ExpDate
        response.Cookies.Add(ClientCookie)
        ResetCookiePlanConfirm = True
    End Function

    'Set/Create a Client side Cookie
    Public Function ResetCookiePlanConfirm1(ByRef response As HttpResponse) As Boolean
        Dim ClientCookie As HttpCookie = New HttpCookie("__planconfirm1")
        Dim ExpDate As DateTime
        ExpDate = Now.AddYears(-1)

        ClientCookie.Expires = ExpDate
        response.Cookies.Add(ClientCookie)
        ResetCookiePlanConfirm1 = True
    End Function

    ReadOnly Property grcId() As String
        Get
            Return _grcId
        End Get
    End Property

    ReadOnly Property userType() As EUSERTYPE
        Get
            Return _userType
        End Get
    End Property

    ReadOnly Property expiryTime() As DateTime
        Get
            Return _expiryTime
        End Get
    End Property

    ReadOnly Property serviceAccess() As SERVICETYPE
        Get
            Return _serviceaccess
        End Get
    End Property

    ReadOnly Property freeaccess() As String
        Get
            Return _freeaccess
        End Get
    End Property

    ReadOnly Property roomno() As String
        Get
            Return _roomno
        End Get
    End Property

    ReadOnly Property mac() As String
        Get
            Return _mac
        End Get
    End Property

    ReadOnly Property dob() As String
        Get
            Return _dob
        End Get
    End Property

    ReadOnly Property RadiusUserName() As String
        Get
            Return _RadiusUsrName
        End Get
    End Property

    ReadOnly Property RadiusPwd() As String
        Get
            Return _RadiusrPwd
        End Get
    End Property

    ReadOnly Property Plan() As String
        Get
            Return _Plan
        End Get
    End Property

    ReadOnly Property isapiauth() As String
        Get
            Return _isapiauth
        End Get
    End Property



End Class
