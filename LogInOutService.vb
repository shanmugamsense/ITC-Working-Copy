Imports System.Data.Odbc

Public Class LogInOutService
    Private Shared gtLogInOutServiceInst As LogInOutService

    Private Sub New()
        'Nothing
    End Sub

    Public Shared Function getInstance() As LogInOutService
        If gtLogInOutServiceInst Is Nothing Then gtLogInOutServiceInst = New LogInOutService
        Return gtLogInOutServiceInst
    End Function

    Public Function login(ByVal usercontext As UserContext, ByVal accessGrant As Integer) As Long

        Dim SQL_query As String
        Try


            Dim PmsName, PmsVersion As String

            Dim planValidity As Long
            Dim loginExpiryTime, loginTime As DateTime
            Dim billId, loginid, MACAddress, accessTime, ReqURL, LoginAccessType, userLoginType As String
            Dim vlansetup As String
            Dim objDBase As DbaseService
            Dim objPlan As New CPlan
            Dim RefResultset As Odbc.OdbcDataReader
            Dim CurrentAccesstime, TotalAccessTime As Double

            objDBase = DbaseService.getInstance

            billId = usercontext.item("billid")
            loginTime = usercontext.item("logintime")
            MACAddress = usercontext.machineId
            ReqURL = usercontext.requestedPage
            LoginAccessType = usercontext.item("accesstype")
            userLoginType = usercontext.item("logintype")

            If ReqURL <> "" Or ReqURL <> Nothing Then
                ReqURL = Mid(ReqURL, 1, 250)
            End If


            vlansetup = ConfigurationSettings.AppSettings("VLANSetup") 'This is get VLANSetup from web.config file
            PmsName = ConfigurationSettings.AppSettings("PMS_Type")
            PmsVersion = ConfigurationSettings.AppSettings("PMS_Version")

            If usercontext.item("accessgrant") Is Nothing Then

                If usercontext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(usercontext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

                Else
                    objPlan.getPlaninfo(usercontext.selectedPlanId)

                End If

                accessTime = objPlan.planTime
                planValidity = objPlan.planValidity
                loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)

                If UCase(PmsVersion) = "2.3.7" Then
                    If usercontext.item("perdayamount") = "0" Then
                        accessTime = usercontext.item("firstloginAccess")
                        loginExpiryTime = DateAdd(DateInterval.Second, Convert.ToDouble(usercontext.item("firstloginAccess")), loginTime)   'RENEW
                    End If
                End If
            Else
                If usercontext.item("accessgrant") Then
                    accessTime = usercontext.item("remainingtime")
                    loginExpiryTime = usercontext.item("expirytime")
                Else
                    accessTime = usercontext.item("remainingtime")
                    planValidity = DateDiff(DateInterval.Second, usercontext.item("lastlogintime"), usercontext.item("expirytime"))
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                End If

            End If

            If usercontext.item("logintype") = LOGINTYPE.RENEW Then

                If usercontext.item("maxamountreached") = 1 Then  ' Access 24 hours from first logintime

                    accessTime = usercontext.item("firstloginAccess")
                    loginExpiryTime = DateAdd(DateInterval.Second, Convert.ToDouble(usercontext.item("firstloginAccess")), loginTime)   'RENEW

                Else
                    objPlan.getPlaninfo(usercontext.selectedPlanId)
                    CurrentAccesstime = objPlan.planTime

                    accessTime = Convert.ToDouble(usercontext.item("remainingtime"))
                    TotalAccessTime = accessTime + CurrentAccesstime
                    loginExpiryTime = DateAdd(DateInterval.Second, TotalAccessTime, loginTime) 'RENEW
                    accessTime = TotalAccessTime  ' Total Accesstime
                End If

            End If

            objDBase = DbaseService.getInstance

            '-------------START Field Name "LoginAccessType"(Wired Or Wireless) Added IN "LogDetails" Table for CLS 3.0.0 ------------

            If UCase(PmsName) = "FIDELIO" And PmsVersion = "2.3.8" Then

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginAccessType, LoginType) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & "," & LoginAccessType & ", " & userLoginType & " ) "

            ElseIf UCase(PmsName) = "IDS" And PmsVersion = "5" Then

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginAccessType) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & "," & LoginAccessType & ") "

                '------------------- START For 4IPNET gateway ------------
            ElseIf (usercontext.pmsType = PMSNAMES.IDS And usercontext.pmsVersion = "7.6") Then

                MACAddress = usercontext.item("usermac")
                If MACAddress = "" Or MACAddress = Nothing Then
                    MACAddress = "NA"
                End If

                'MACAddress = MACAddress.Replace(":", "") ' Logout is not supported

                ReqURL = usercontext.item("visiturl")

                If ReqURL = "" Or ReqURL = Nothing Then
                    ReqURL = "NA"
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If


                Dim loginclientip As String = usercontext.item("clientip")
                If loginclientip = "" Or loginclientip = Nothing Then
                    loginclientip = "NA"
                End If


                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginVlanId, LoginClientIp, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", '" & VlanId & "', '" & loginclientip & "', " & LoginVia & ")"
                '------------------- END For 4IPNET gateway ------------

            ElseIf UCase(PmsName) = "IDS" And PmsVersion = "7" Then

                MACAddress = usercontext.item("usermac")
                MACAddress = MACAddress.Replace(":", "")
                ReqURL = usercontext.item("visiturl")

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginSessionId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", '" & usercontext.item("sessionid") & "')"
                '------------------- END For 4IPNET gateway ------------
            ElseIf usercontext.item("usertype") = EUSERTYPE.COUPON And PmsVersion = "7" Then

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginSessionId ) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & " , '" & usercontext.item("sessionid") & "')"


            ElseIf (usercontext.pmsType = PMSNAMES.IDS And usercontext.pmsVersion = "7.1") Then

                MACAddress = usercontext.item("usermac")
                If MACAddress = "" Or MACAddress = Nothing Then
                    MACAddress = "NA"
                End If

                'MACAddress = MACAddress.Replace(":", "") ' Logout is not supported

                ReqURL = usercontext.item("visiturl")

                If ReqURL = "" Or ReqURL = Nothing Then
                    ReqURL = "NA"
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If
                Dim DeviceCount As String = "0"
                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then

                    DeviceCount = usercontext.item("device")
                    If DeviceCount = "" Or DeviceCount = Nothing Then
                        DeviceCount = 1
                    Else
                        DeviceCount = DeviceCount
                    End If
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim loginclientip As String = usercontext.item("clientip")
                If loginclientip = "" Or loginclientip = Nothing Then
                    loginclientip = "NA"
                End If

                Dim upgrade As String = usercontext.item("upgrade")
                If upgrade = "" Or upgrade = Nothing Then
                    upgrade = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVlanId, LoginUpgrade, LoginClientIp, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", '" & VlanId & "', " & upgrade & ", '" & loginclientip & "', " & LoginVia & ")"

            ElseIf (usercontext.pmsType = PMSNAMES.UNKNOWN And usercontext.pmsVersion = "7.4") Then

                MACAddress = usercontext.item("usermac")
                If MACAddress = "" Or MACAddress = Nothing Then
                    MACAddress = "NA"
                End If

                'MACAddress = MACAddress.Replace(":", "") ' Logout is not supported

                ReqURL = usercontext.item("visiturl")

                If ReqURL = "" Or ReqURL = Nothing Then
                    ReqURL = "NA"
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If
                Dim DeviceCount As String = "0"
                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then

                    DeviceCount = usercontext.item("device")
                    If DeviceCount = "" Or DeviceCount = Nothing Then
                        DeviceCount = 1
                    Else
                        DeviceCount = DeviceCount
                    End If
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim loginclientip As String = usercontext.item("clientip")
                If loginclientip = "" Or loginclientip = Nothing Then
                    loginclientip = "NA"
                End If

                Dim upgrade As String = usercontext.item("upgrade")
                If upgrade = "" Or upgrade = Nothing Then
                    upgrade = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVlanId, LoginUpgrade, LoginClientIp, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", '" & VlanId & "', " & upgrade & ", '" & loginclientip & "', " & LoginVia & ")"
                '------------------- END For 4IPNET gateway ------------

            ElseIf ((usercontext.pmsType = PMSNAMES.UNKNOWN) And (usercontext.pmsVersion = "1" Or usercontext.pmsVersion = "2")) Then

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = "0"
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginDeviceType, LoginVia, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceType & ", " & LoginVia & " ," & VlanId & ") "

            ElseIf UCase(PmsName) = "OPERA" And PmsVersion = "33" Then  'Vlan key stored in tbl

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & "," & usercontext.item("vlanid") & ") "


            ElseIf (usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "4") Then  'Non-Taj With SQL Server(DB name as TajV529) 

                Dim DeviceCount As String = "0"
                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                If DeviceCount = "" Or DeviceCount = Nothing Then
                    DeviceCount = "0"
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                Dim LoginBy As String = "2"

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginBy, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , " & LoginBy & ", '" & VlanId & "') "


            Else

                Dim VlanId As String = "NA"
                'If VlanId = "" Or VlanId = Nothing Then
                '    VlanId = "0"
                'End If

                If usercontext.pmsVersion = "5" Or usercontext.pmsVersion = "6" Or usercontext.pmsVersion = "6.1" Then
                    VlanId = usercontext.item("vlanid")
                    If VlanId = "" Or VlanId = Nothing Then
                        VlanId = "0"
                    End If
                Else
                    VlanId = usercontext.vlanid
                    If VlanId = "" Or VlanId = Nothing Then
                        VlanId = "0"
                    End If
                End If

                Dim DeviceCount As String = "0"
                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then

                    DeviceCount = usercontext.item("device")
                    If DeviceCount = "" Or DeviceCount = Nothing Then
                        DeviceCount = 1
                    Else
                        DeviceCount = DeviceCount
                    End If
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = 0
                End If


                Dim UpgradeFrom As String = usercontext.item("upgrade")
                If UpgradeFrom = Nothing Then
                    UpgradeFrom = 0
                Else

                    If ReqURL = "" Or ReqURL = Nothing Then
                        ReqURL = "upgrademe.in"
                    End If

                    UpgradeFrom = usercontext.item("upgrade")
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVia, LoginDeviceType, LoginVlanId, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & LoginVia & ", " & DeviceType & ", '" & VlanId & "', " & UpgradeFrom & ") "

                '  SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", '" & VlanId & "') "
            End If

            '------------ENDS Field Name "LoginAccessType"(Wired Or Wireless) Added  IN "LogDetails" Table for CLS 3.0.0------------

            objDBase.insertUpdateDelete(SQL_query)

            SQL_query = "Select loginid from LogDetails Where (LoginBillId = " & billId & " And LoginPlanTime = '" & accessTime & "' And logintime = '" & loginTime & "' And LoginExpTime = '" & loginExpiryTime & "')"

            RefResultset = objDBase.querySelect(SQL_query)

            If RefResultset.HasRows = True Then
                loginid = RefResultset("loginid")
            End If

            RefResultset.Close()

            Return loginid


        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(usercontext.roomNo, "Failure Query:" & SQL_query)
            Throw ex
        End Try

    End Function

    Public Function loginWithDevLimit(ByVal usercontext As UserContext, ByVal accessGrant As Integer) As Long

        Dim SQL_query As String

        Try
            Dim loginTime_Str As String
            Dim planValidity As Long
            Dim loginExpiryTime, loginTime As DateTime
            Dim T_LoginExpTime As String
            Dim billId, loginid, MACAddress, accessTime, ReqURL As String
            Dim objDBase As DbaseService
            Dim objPlan As New CPlan
            Dim RefResultset As Odbc.OdbcDataReader

            objDBase = DbaseService.getInstance

            billId = usercontext.item("billid")

            MACAddress = usercontext.machineId
            ReqURL = usercontext.requestedPage

            Dim objSysConfig As New CSysConfig
            Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

            If UCase(IsMultiLan) = "YES" Then
                loginTime_Str = usercontext.item("logintime")
            Else
                loginTime = usercontext.item("logintime")
            End If

            If ReqURL <> "" Or ReqURL <> Nothing Then
                ReqURL = Mid(ReqURL, 1, 250)
                ReqURL = Replace(ReqURL, "'", "''")
            End If

            If usercontext.item("accessgrant") Is Nothing Then

                If usercontext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(usercontext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)
                Else
                    objPlan.getPlaninfo(usercontext.selectedPlanId)
                End If

                '-------------- START Give access based on CheckInTime and CheckOutTime ---------------
                Dim IsFindGuestNoOfStay As String = Trim(objSysConfig.GetConfig("IsFindGuestNoOfStay"))
                '-------------- END Give Access based on CheckInTime and CheckOutTime ---------------


                '-------------- START If LSG Plan Duration ---------------
                Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")

                If usercontext.selectedPlanId = LSGPlanId Then
                    Dim NoofDays As Integer = usercontext.item("noofdays")
                    accessTime = NoofDays * 86400
                    planValidity = accessTime
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)

                ElseIf UCase(IsFindGuestNoOfStay) = "YES" And usercontext.item("usertype") = EUSERTYPE.ROOM Then
                    ' ElseIf UCase(IsFindGuestNoOfStay) = "YES" And usercontext.item("guestcfa0") <> "" Then
                    'Dim NoofDays As String = usercontext.item("noofdays")
                    'Dim T_NoofDays As Integer

                    'If NoofDays = "" Or NoofDays = Nothing Then
                    '    T_NoofDays = 1
                    'Else
                    '    T_NoofDays = CInt(NoofDays)
                    'End If

                    'accessTime = T_NoofDays * 86400
                    'planValidity = accessTime

                    If usercontext.item("disablenoofstay") <> "YES" Then ' IF Enable "IsFindGuestNoOfStay" but another VLAN in same setup not provide this feature

                        Dim NoofDays As String = usercontext.item("noofdays")
                        Dim T_NoofDays As Integer

                        If NoofDays = "" Or NoofDays = Nothing Then
                            T_NoofDays = 1
                        Else
                            T_NoofDays = CInt(NoofDays)
                        End If

                        accessTime = T_NoofDays * 86400
                        planValidity = accessTime
                    Else
                        accessTime = objPlan.planTime
                        planValidity = objPlan.planValidity
                    End If



                    ' loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)

                    If UCase(IsMultiLan) = "YES" Then
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, Now)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If

                Else
                    accessTime = objPlan.planTime
                    planValidity = objPlan.planValidity

                    If UCase(IsMultiLan) = "YES" Then
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, Now)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If

                End If
                '-------------- END If LSG Plan Duration ---------------

            Else
                If usercontext.item("accessgrant") Then
                    accessTime = usercontext.item("remainingtime")
                    loginExpiryTime = usercontext.item("expirytime")
                Else
                    accessTime = usercontext.item("remainingtime")
                    planValidity = DateDiff(DateInterval.Second, usercontext.item("lastlogintime"), usercontext.item("expirytime"))

                    If UCase(IsMultiLan) = "YES" Then
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, Now)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If

                End If

            End If

            Dim DeviceCount As String = "0"

            objDBase = DbaseService.getInstance
            If usercontext.pmsType = PMSNAMES.FIAS And usercontext.pmsVersion = "3" Then
                Dim FromUpgrade As Integer

                If usercontext.item("upgrade") = Nothing Then
                    FromUpgrade = 0
                Else
                    FromUpgrade = usercontext.item("upgrade")
                End If

                If UCase(usercontext.item("charge")) = "UPGRADE" Then
                    If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                        DeviceCount = 1
                    Else
                        DeviceCount = FindLoginMACCount(MACAddress, billId)
                    End If
                Else
                    If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                        DeviceCount = usercontext.item("device")
                    Else
                        If usercontext.item("loginbycookie") = True Then
                            DeviceCount = 0
                        Else
                            DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                        End If
                    End If

                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If


                If UCase(IsMultiLan) = "YES" Then
                    T_LoginExpTime = loginExpiryTime.ToString("MM/dd/yyyy HH:mm:ss: fff")
                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginUpgrade, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime_Str & "','" & T_LoginExpTime & "', " & accessGrant & ", " & DeviceCount & ", " & FromUpgrade & ", " & LoginVia & ") "
                Else
                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginUpgrade, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & FromUpgrade & ", " & LoginVia & ") "
                End If

            ElseIf (usercontext.pmsType = PMSNAMES.AMADEUS And usercontext.pmsVersion = "2.1") Or (usercontext.pmsType = PMSNAMES.FIDELIO And usercontext.pmsVersion = "2.1") Then  'TAJ TIC Login page

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                Dim IsClassHotel As String = Trim(objSysConfig.GetConfig("IsClassHotel"))
                Dim LoginBy As String = "0"

                If IsClassHotel = "YES" Then
                    LoginBy = usercontext.item("loginby")
                Else
                    '----------- START find guest login by FN or LN --------------
                    LoginBy = FindLoginBy(usercontext.roomNo, usercontext.guestName)
                    '----------- START find guest login by FN or LN --------------
                End If


                If LoginBy = "" Or LoginBy = Nothing Then
                    LoginBy = "0"
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = usercontext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If

                Dim UpgradeFrom As String = usercontext.item("upgrade")
                If UpgradeFrom = Nothing Then
                    UpgradeFrom = 0
                Else
                    UpgradeFrom = usercontext.item("upgrade")
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginBy, LoginVlanId, LoginExtraDevOfday, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , " & LoginBy & ", " & VlanId & ", " & ExtraDevOfday & ", " & UpgradeFrom & ") "

            ElseIf ((usercontext.pmsType = PMSNAMES.FIDELIO And (usercontext.pmsVersion = "4" Or usercontext.pmsVersion = "5" Or usercontext.pmsVersion = "6")) Or (usercontext.pmsType = PMSNAMES.AMADEUS And (usercontext.pmsVersion = "3" Or usercontext.pmsVersion = "4.1.5" Or usercontext.pmsVersion = "4.1.6"))) Then '--------- Taj with SQL Server (Non-TIC)

                If usercontext.item("upgrade") = "" Or usercontext.item("upgrade") = Nothing Then

                    If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                        DeviceCount = usercontext.item("device")
                    Else
                        If usercontext.item("loginbycookie") = True Then
                            DeviceCount = 0
                        Else
                            DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                        End If

                    End If
                Else
                    '---Find device count from upgrade.
                    DeviceCount = FindDeviceCnt_Upgrade(MACAddress)
                End If


                Dim DeviceType As String = usercontext.item("devicetype")
                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                '----------- START find guest login by FN or LN --------------
                Dim LoginBy As String = FindLoginBy(usercontext.roomNo, usercontext.guestName)
                '----------- START find guest login by FN or LN --------------

                '----------- START Enable Post login watch service --------------

                Dim IsEnablePostWatch As String = Trim(objSysConfig.GetConfig("IsEnablePostLoginWatch"))
                If UCase(IsEnablePostWatch) = "YES" Then
                    Dim T_PlanId As String = "0"
                    Dim FreePlanId As String = objSysConfig.GetConfig("FreePlanId")
                    If usercontext.item("accessgrant") Is Nothing Then
                        T_PlanId = usercontext.selectedPlanId
                    Else
                        T_PlanId = usercontext.item("planid")
                    End If

                    If (T_PlanId = FreePlanId) Then
                        AddPostLoginWatch(MACAddress, loginTime, loginExpiryTime, usercontext.roomNo, usercontext.guestName)

                    Else '--------- If Pay plan
                        DeletePostLoginWatch(usercontext.roomNo, usercontext.guestName, MACAddress)
                    End If
                End If

                '----------- END Enable Post login watch service --------------

                If LoginBy = "" Or LoginBy = Nothing Then
                    LoginBy = "0"
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = usercontext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If

                Dim UpgradeFrom As String = usercontext.item("upgrade")
                If UpgradeFrom = Nothing Then
                    UpgradeFrom = 0
                Else
                    UpgradeFrom = usercontext.item("upgrade")
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginBy, LoginVlanId, LoginExtraDevOfday, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , " & LoginBy & ", " & VlanId & ", " & ExtraDevOfday & ", " & UpgradeFrom & ") "



            ElseIf ((usercontext.pmsType = PMSNAMES.FIDELIO And (usercontext.pmsVersion = "2.3.9.1")) Or (usercontext.pmsType = PMSNAMES.FIAS And usercontext.pmsVersion = "1.1")) Then 'PARK Hotels upgrade


                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If

                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If


                '----------- END Enable Post login watch service --------------

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = usercontext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If

                Dim UpgradeFrom As String = usercontext.item("upgrade")
                If UpgradeFrom = Nothing Then
                    UpgradeFrom = 0
                Else
                    UpgradeFrom = usercontext.item("upgrade")
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId, LoginExtraDevOfday, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , " & VlanId & ", " & ExtraDevOfday & ", " & UpgradeFrom & ") "


            ElseIf (usercontext.pmsType = PMSNAMES.ADS And (usercontext.pmsVersion = "5" Or usercontext.pmsVersion = "5.1")) Then '--------- Taj with SQL Server (ADC)

                If usercontext.item("upgrade") = "" Or usercontext.item("upgrade") = Nothing Then

                    If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                        DeviceCount = usercontext.item("device")
                    Else
                        If usercontext.item("loginbycookie") = True Then
                            DeviceCount = 0
                        Else
                            DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                        End If

                    End If
                Else
                    '---Find device count from upgrade.
                    DeviceCount = FindDeviceCnt_Upgrade(MACAddress)
                End If


                Dim DeviceType As String = usercontext.item("devicetype")
                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                '----------- START find guest login by FN or LN --------------
                Dim LoginBy As String = FindLoginBy(usercontext.roomNo, usercontext.guestName)
                '----------- START find guest login by FN or LN --------------

                '----------- START Enable Post login watch service --------------

                Dim IsEnablePostWatch As String = Trim(objSysConfig.GetConfig("IsEnablePostLoginWatch"))
                If UCase(IsEnablePostWatch) = "YES" Then
                    Dim T_PlanId As String = "0"
                    Dim FreePlanId As String = objSysConfig.GetConfig("FreePlanId")
                    If usercontext.item("accessgrant") Is Nothing Then
                        T_PlanId = usercontext.selectedPlanId
                    Else
                        T_PlanId = usercontext.item("planid")
                    End If

                    If (T_PlanId = FreePlanId) Then
                        AddPostLoginWatch(MACAddress, loginTime, loginExpiryTime, usercontext.roomNo, usercontext.guestName)

                    Else '--------- If Pay plan
                        DeletePostLoginWatch(usercontext.roomNo, usercontext.guestName, MACAddress)
                    End If
                End If

                '----------- END Enable Post login watch service --------------

                If LoginBy = "" Or LoginBy = Nothing Then
                    LoginBy = "0"
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = usercontext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If

                Dim UpgradeFrom As String = usercontext.item("upgrade")
                If UpgradeFrom = Nothing Then
                    UpgradeFrom = 0
                Else
                    UpgradeFrom = usercontext.item("upgrade")
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginBy, LoginVlanId, LoginExtraDevOfday, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , " & LoginBy & ", " & VlanId & ", " & ExtraDevOfday & ", " & UpgradeFrom & ") "


            ElseIf (usercontext.pmsType = PMSNAMES.FIAS And (usercontext.pmsVersion = "7" Or usercontext.pmsVersion = "7.1")) Then  'Taj With SQL Server (Non-TIC) 

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                '----------- START find guest login by FN or LN --------------
                Dim LoginBy As String = FindLoginBy(usercontext.roomNo, usercontext.guestName)
                '----------- START find guest login by FN or LN --------------

                If LoginBy = "" Or LoginBy = Nothing Then
                    LoginBy = "0"
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = usercontext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If

                Dim UpgradeFrom As String = usercontext.item("upgrade")
                If UpgradeFrom = Nothing Then
                    UpgradeFrom = 0
                Else
                    UpgradeFrom = usercontext.item("upgrade")
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginBy, LoginVlanId, LoginExtraDevOfday, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , " & LoginBy & ", " & VlanId & ", " & ExtraDevOfday & ", " & UpgradeFrom & ") "

                ''                
            ElseIf (usercontext.pmsType = PMSNAMES.UNKNOWN And (usercontext.pmsVersion = "5.1" Or usercontext.pmsVersion = "6.1")) Then  'Coupon with ADC

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , '" & VlanId & "') "

            ElseIf (usercontext.pmsType = PMSNAMES.UNKNOWN And (usercontext.pmsVersion = "9.4.1" Or usercontext.pmsVersion = "9.4.2" Or usercontext.pmsVersion = "9.5.1" Or usercontext.pmsVersion = "9.5.2")) Then  'Coupon with ADC

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , '" & VlanId & "') "

            ElseIf (usercontext.pmsType = PMSNAMES.FIAS And (usercontext.pmsVersion = "9.2.1" Or usercontext.pmsVersion = "9.2.2" Or usercontext.pmsVersion = "9.2.3")) Then  'FIAS with ADC 

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                '----------- START find guest login by FN or LN --------------
                Dim LoginBy As String = FindLoginBy(usercontext.roomNo, usercontext.guestName)
                '----------- START find guest login by FN or LN --------------

                If LoginBy = "" Or LoginBy = Nothing Then
                    LoginBy = "0"
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If



                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginBy, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , " & LoginBy & ", '" & VlanId & "') "


            ElseIf (usercontext.pmsType = PMSNAMES.AMADEUS) Or (usercontext.pmsType = PMSNAMES.ELINA) Or (usercontext.pmsType = PMSNAMES.ADS) Then

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = "0"
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")

                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                If (usercontext.pmsType = PMSNAMES.ELINA) Or (usercontext.pmsType = PMSNAMES.ADS) Then
                    MACAddress = MACAddress.Replace("-", "")
                End If

                Dim LoginBy As String
                If usercontext.pmsType = PMSNAMES.ADS Then
                    LoginBy = 2
                Else
                    '----------- START find guest login by FN or LN --------------
                    LoginBy = FindLoginBy(usercontext.roomNo, usercontext.guestName)
                    '----------- START find guest login by FN or LN --------------
                End If

                If ReqURL = "" Or ReqURL = Nothing Then
                    ReqURL = "NA"
                End If


                Dim VlanId As String = usercontext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = usercontext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginBy, LoginVlanId, LoginExtraDevOfday) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , " & LoginBy & ", '" & VlanId & "', " & ExtraDevOfday & ") "


            ElseIf usercontext.pmsType = PMSNAMES.IDS And usercontext.pmsVersion = "2.3.1" Then

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", '" & usercontext.item("upgrade") & "') "


            ElseIf ((usercontext.pmsType = PMSNAMES.IDS) And (usercontext.pmsVersion = "2.3" Or usercontext.pmsVersion = "2.2.2")) Or (usercontext.pmsType = PMSNAMES.UNKNOWN And usercontext.pmsVersion = "2.2") Then

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If


                Dim UpgradeFrom As String = usercontext.item("upgrade")
                If UpgradeFrom = Nothing Then
                    UpgradeFrom = 0
                Else
                    UpgradeFrom = usercontext.item("upgrade")
                End If


                If UCase(IsMultiLan) = "YES" Then
                    T_LoginExpTime = loginExpiryTime.ToString("MM/dd/yyyy HH:mm:ss: fff")
                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "', '" & loginTime_Str & "', '" & T_LoginExpTime & "', " & accessGrant & ", " & DeviceCount & ", " & UpgradeFrom & ") "
                Else
                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & UpgradeFrom & ") "
                End If


            ElseIf ((usercontext.pmsType = PMSNAMES.FIAS) And (usercontext.pmsVersion = "8" Or usercontext.pmsVersion = "8.1" Or usercontext.pmsVersion = "8.2")) Then

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))

                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")

                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If


                If UCase(IsMultiLan) = "YES" Then
                    T_LoginExpTime = loginExpiryTime.ToString("MM/dd/yyyy HH:mm:ss: fff")
                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "', '" & loginTime_Str & "', '" & T_LoginExpTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ")"
                Else
                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ")"
                End If

            ElseIf (usercontext.pmsType = PMSNAMES.UNKNOWN And (usercontext.pmsVersion = "7.1" Or usercontext.pmsVersion = "7")) Then


                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then

                    DeviceCount = usercontext.item("device")
                    If DeviceCount = "" Or DeviceCount = Nothing Then
                        DeviceCount = 1
                    Else
                        DeviceCount = DeviceCount
                    End If
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginSessionId, LoginMacCount, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", '" & usercontext.item("sessionid") & "', " & DeviceCount & ", '" & VlanId & "')"

            ElseIf (usercontext.pmsType = PMSNAMES.UNKNOWN And (usercontext.pmsVersion = "7.2" Or usercontext.pmsVersion = "7.3" Or usercontext.pmsVersion = "7.4" Or usercontext.pmsVersion = "7.1.3")) Then

                MACAddress = usercontext.item("usermac")
                If MACAddress = "" Or MACAddress = Nothing Then
                    MACAddress = "NA"
                End If

                'MACAddress = MACAddress.Replace(":", "") ' Logout is not supported

                ReqURL = usercontext.item("visiturl")

                If ReqURL = "" Or ReqURL = Nothing Then
                    ReqURL = "NA"
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then

                    DeviceCount = usercontext.item("device")
                    If DeviceCount = "" Or DeviceCount = Nothing Then
                        DeviceCount = 1
                    Else
                        DeviceCount = DeviceCount
                    End If
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim loginclientip As String = usercontext.item("clientip")
                If loginclientip = "" Or loginclientip = Nothing Then
                    loginclientip = "NA"
                End If

                Dim upgrade As String = usercontext.item("upgrade")
                If upgrade = "" Or upgrade = Nothing Then
                    upgrade = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVlanId, LoginUpgrade, LoginClientIp, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", '" & VlanId & "', " & upgrade & ", '" & loginclientip & "', " & LoginVia & ")"
                '------------------- END For 4IPNET gateway ------------

            ElseIf (usercontext.pmsType = PMSNAMES.UNKNOWN) Then ' Coupon login

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If


                Dim VlanId As String = "0"
                If usercontext.pmsVersion = "5.1" Or usercontext.pmsVersion = "5.1.1" Or usercontext.pmsVersion = "6" Or usercontext.pmsVersion = "6.1" Or usercontext.pmsVersion = "9" Or usercontext.pmsVersion = "9.1" Then
                    VlanId = usercontext.item("vlanid")
                    If VlanId = "" Or VlanId = Nothing Then
                        VlanId = "0"
                    End If


                Else
                    VlanId = usercontext.vlanid
                    If VlanId = "" Or VlanId = Nothing Then
                        VlanId = "0"
                    End If
                End If

                If ReqURL = "" Or ReqURL = Nothing Then
                    ReqURL = "NA"
                End If

                Dim IsSupport4IpNet As String = ConfigurationSettings.AppSettings("IsSupport4IpNet") 'This is get VLANSetup from web.config file

                If UCase(IsSupport4IpNet) = "YES" Then

                    MACAddress = usercontext.item("usermac")
                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", '" & VlanId & "')"

                ElseIf usercontext.pmsVersion = "5.1" Or usercontext.pmsVersion = "5.1.1" Or usercontext.pmsVersion = "6" Or usercontext.pmsVersion = "6.1" Or usercontext.pmsVersion = "9" Or usercontext.pmsVersion = "9.1" Then

                    Dim IsEnableMobOSOrVer As String = Trim(objSysConfig.GetConfig("IsEnableMobOSOrVer"))

                    If UCase(IsEnableMobOSOrVer) = "YES" Then

                        If usercontext.item("ua") = "" Or usercontext.item("ua") = Nothing Then
                            usercontext.item("ua") = "NA"
                        End If
                        If usercontext.item("mobos") = "" Or usercontext.item("mobos") = Nothing Then
                            usercontext.item("mobos") = "NA"
                        End If
                        If usercontext.item("mobver") = "" Or usercontext.item("mobver") = Nothing Then
                            usercontext.item("mobver") = "NA"
                        End If
                        If usercontext.item("easylogin") = "" Or usercontext.item("easylogin") = Nothing Then
                            usercontext.item("easylogin") = "0"
                        End If

                        SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId, LoginViaEasyLogin, LoginMobileOs, LoginMobileOsVer, LoginUserAgent) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", '" & VlanId & "', '" & usercontext.item("easylogin") & "', '" & usercontext.item("mobos") & "', '" & usercontext.item("mobver") & "', '" & usercontext.item("ua") & "')"

                    Else

                        If usercontext.item("easylogin") = "" Or usercontext.item("easylogin") = Nothing Then
                            usercontext.item("easylogin") = "0"
                        End If

                        SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId, LoginViaEasyLogin) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", '" & VlanId & "', '" & usercontext.item("easylogin") & "')"
                    End If


                Else
                    If usercontext.item("easylogin") = "" Or usercontext.item("easylogin") = Nothing Then
                        SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", '" & VlanId & "')"
                    Else
                        SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId, LoginViaEasyLogin) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", '" & VlanId & "', '" & usercontext.item("easylogin") & "')"
                    End If
                End If


            ElseIf (usercontext.pmsType = PMSNAMES.MOBILEAPP And usercontext.pmsVersion = "2") Then ' Mobile APP integration

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If


                Dim VlanId As String = "0"
                VlanId = usercontext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If
                'For TEMP Solution Added this Variable  by Raja afater get clerance from Kannan over phone 22-May-2015
                VlanId = "nas01"

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", '" & VlanId & "')"

            ElseIf (usercontext.pmsType = PMSNAMES.MOBILEAPP And usercontext.pmsVersion = "5") Then ' Mobile APP integration with XML

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If


                Dim VlanId As String = "0"
                VlanId = usercontext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", '" & VlanId & "')"

            ElseIf (usercontext.pmsType = PMSNAMES.IDS And (usercontext.pmsVersion = "7.4" Or usercontext.pmsVersion = "7.6" Or usercontext.pmsVersion = "7")) Then

                ' ElseIf (usercontext.pmsType = PMSNAMES.IDS And (usercontext.pmsVersion = "7" Or usercontext.pmsVersion = "7.1" Or usercontext.pmsVersion = "7.2" Or usercontext.pmsVersion = "7.3" Or usercontext.pmsVersion = "7.4")) Then

                MACAddress = usercontext.item("usermac")
                If MACAddress = "" Or MACAddress = Nothing Then
                    MACAddress = "NA"
                End If

                'MACAddress = MACAddress.Replace(":", "") ' Logout is not supported

                ReqURL = usercontext.item("visiturl")

                If ReqURL = "" Or ReqURL = Nothing Then
                    ReqURL = "NA"
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then

                    DeviceCount = usercontext.item("device")
                    If DeviceCount = "" Or DeviceCount = Nothing Then
                        DeviceCount = 1
                    Else
                        DeviceCount = DeviceCount
                    End If
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim loginclientip As String = usercontext.item("clientip")
                If loginclientip = "" Or loginclientip = Nothing Then
                    loginclientip = "NA"
                End If

                Dim upgrade As String = usercontext.item("upgrade")
                If upgrade = "" Or upgrade = Nothing Then
                    upgrade = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVlanId, LoginUpgrade, LoginClientIp, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", '" & VlanId & "', " & upgrade & ", '" & loginclientip & "', " & LoginVia & ")"
                '------------------- END For 4IPNET gateway ------------

            ElseIf (usercontext.pmsType = PMSNAMES.WINHMS And usercontext.pmsVersion = "2.1.1") Then

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then

                    DeviceCount = usercontext.item("device")
                    If DeviceCount = "" Or DeviceCount = Nothing Then
                        DeviceCount = 1
                    Else
                        DeviceCount = DeviceCount
                    End If
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = 0
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim ExtraDevOfday As String = usercontext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If


                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVia, LoginDeviceType, LoginVlanId, LoginExtraDevOfday) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & LoginVia & ", " & DeviceType & ", '" & VlanId & "', " & ExtraDevOfday & ") "

            ElseIf (usercontext.pmsType = PMSNAMES.FIAS) And ((usercontext.pmsVersion = "6") Or (usercontext.pmsVersion = "6.1") Or (usercontext.pmsVersion = "6.2")) Then 'Give access based on CheckIn and CheckOut Time
                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then

                    DeviceCount = usercontext.item("device")
                    If DeviceCount = "" Or DeviceCount = Nothing Then
                        DeviceCount = 1
                    Else
                        DeviceCount = DeviceCount
                    End If
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = 0
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim mobos As String = usercontext.item("mobos")
                If mobos = "" Or mobos = Nothing Then
                    mobos = "0"
                End If


                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVia, LoginDeviceType, LoginVlanId, LoginMobOS) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & LoginVia & ", " & DeviceType & ", '" & VlanId & "', '" & mobos & "') "
            Else

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then

                    DeviceCount = usercontext.item("device")
                    If DeviceCount = "" Or DeviceCount = Nothing Then
                        DeviceCount = 1
                    Else
                        DeviceCount = DeviceCount
                    End If
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = 0
                End If

                Dim VlanId As String = usercontext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim UpgradeFrom As String = usercontext.item("upgrade")
                If UpgradeFrom = Nothing Then
                    UpgradeFrom = 0
                Else

                    If ReqURL = "" Or ReqURL = Nothing Then
                        ReqURL = "upgrademe.in"
                    End If

                    UpgradeFrom = usercontext.item("upgrade")
                End If


                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVia, LoginDeviceType, LoginVlanId, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & LoginVia & ", " & DeviceType & ", '" & VlanId & "', " & UpgradeFrom & ") "
            End If

            objDBase.insertUpdateDelete(SQL_query)

            Dim IsMultiLan1 As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

            If UCase(IsMultiLan1) = "YES" Then
                SQL_query = "Select loginid from LogDetails Where (LoginBillId = " & billId & " And LoginPlanTime = '" & accessTime & "' And logintime ='" & loginTime_Str & "' And LoginExpTime ='" & T_LoginExpTime & "')"
            Else
                SQL_query = "Select loginid from LogDetails Where (LoginBillId = " & billId & " And LoginPlanTime = '" & accessTime & "' And logintime ='" & loginTime & "' And LoginExpTime ='" & loginExpiryTime & "')"
            End If

            RefResultset = objDBase.querySelect(SQL_query)

            If RefResultset.HasRows = True Then
                loginid = RefResultset("loginid")
            End If

            RefResultset.Close()

            Return loginid

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(usercontext.roomNo, "Failure Query:" & SQL_query)
            Throw ex
        End Try

    End Function

    Public Function loginWithDevLimit_MySql(ByVal usercontext As UserContext, ByVal accessGrant As Integer) As Long

        Dim SQL_query As String = ""

        Try
            Dim loginTime_Str As String
            Dim planValidity As Long
            Dim loginExpiryTime, loginTime As DateTime
            Dim T_LoginExpTime As String
            Dim billId, loginid, MACAddress, accessTime, ReqURL As String
            Dim objDBase As DbaseService
            Dim objPlan As New CPlan
            Dim grCId As String = ""
            Dim TLogintype As Integer = 0
            objDBase = DbaseService.getInstance
            Dim T_loginExpiryTime As String = ""

            billId = usercontext.item("billid")
            grCId = usercontext.item("grcid")

            If usercontext.item("usertype") = EUSERTYPE.ROOM Then
                TLogintype = usercontext.item("billtype")
            ElseIf usercontext.item("usertype") = EUSERTYPE.COUPON Then
                TLogintype = PMSBill.COUPON
            ElseIf usercontext.item("usertype") = EUSERTYPE.PAYMENTGWT Then
                TLogintype = PMSBill.PAYMENTGWT
            End If

            MACAddress = usercontext.machineId
            ReqURL = usercontext.requestedPage

            Dim objSysConfig As New CSysConfig
            loginTime = usercontext.item("logintime")

            Dim T_loginTime As String = ""
            T_loginTime = Format(loginTime, "yyyy-MM-dd HH:mm:ss")

            If ReqURL <> "" Or ReqURL <> Nothing Then
                ReqURL = Mid(ReqURL, 1, 250)

                ReqURL = Replace(ReqURL, "'", "''")
            End If

            If usercontext.item("accessgrant") Is Nothing Then

                If usercontext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(usercontext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)
                Else
                    objPlan.getPlaninfo(usercontext.selectedPlanId)
                End If

                accessTime = objPlan.planTime
                planValidity = objPlan.planValidity
                loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)

                T_loginExpiryTime = Format(loginExpiryTime, "yyyy-MM-dd HH:mm:ss")

            Else
                If usercontext.item("accessgrant") Then
                    accessTime = usercontext.item("remainingtime")
                    loginExpiryTime = usercontext.item("expirytime")

                    T_loginExpiryTime = Format(loginExpiryTime, "yyyy-MM-dd HH:mm:ss")
                Else
                    accessTime = usercontext.item("remainingtime")
                    planValidity = DateDiff(DateInterval.Second, usercontext.item("lastlogintime"), usercontext.item("expirytime"))
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)

                    T_loginExpiryTime = Format(loginExpiryTime, "yyyy-MM-dd HH:mm:ss")

                End If

            End If

            Dim DeviceCount As String = "0"

            objDBase = DbaseService.getInstance

            If usercontext.pmsType = PMSNAMES.ADS Then

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")

                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = "0"
                End If

                Dim LoginVia As String = 0
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If

                If MACAddress = "" Or MACAddress = Nothing Then
                    MACAddress = "NA"
                Else
                    MACAddress = MACAddress.Replace("-", "")
                End If


                Dim VlanId As String = usercontext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                If ReqURL = "" Or ReqURL = Nothing Then
                    ReqURL = "NA"
                End If

                'Dim LoginBy As String = "2"

                'Dim ExtraDevOfday As String = usercontext.item("extradevofday")
                'If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                '    ExtraDevOfday = "0"
                'End If

                If usercontext.item("ua") = "" Or usercontext.item("ua") = Nothing Then
                    usercontext.item("ua") = "NA"
                End If
                If usercontext.item("mobos") = "" Or usercontext.item("mobos") = Nothing Then
                    usercontext.item("mobos") = "NA"
                End If
                If usercontext.item("mobver") = "" Or usercontext.item("mobver") = Nothing Then
                    usercontext.item("mobver") = "NA"
                End If

                If usercontext.item("ua") <> "" Or usercontext.item("ua") <> Nothing Then
                    usercontext.item("ua") = Mid(usercontext.item("ua"), 1, 250)
                End If


                If usercontext.item("easylogin") = "" Or usercontext.item("easylogin") = Nothing Then
                    usercontext.item("easylogin") = "0"
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId, LoginGrcId, LoginType,  LoginViaEasyLogin, LoginMobileOs, LoginMobileOsVer, LoginUserAgent) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & T_loginTime & "','" & T_loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & " , '" & VlanId & "', " & grCId & ", " & TLogintype & ", '" & usercontext.item("easylogin") & "', '" & usercontext.item("mobos") & "', '" & usercontext.item("mobver") & "', '" & usercontext.item("ua") & "') "


            ElseIf usercontext.pmsType = PMSNAMES.MOBILEAPP Then ' Mobile APP integration

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If


                Dim VlanId As String = "0"
                VlanId = usercontext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If
                'For TEMP Solution Added this Variable  by Raja afater get clerance from Kannan over phone 22-May-2015
                ' VlanId = "nas01"

                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(usercontext.userId, Now() & " --- Vlanid :" & usercontext.item("vlanid") & vbCrLf)

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & T_loginTime & "','" & T_loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", '" & VlanId & "')"

            Else

                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))
                    End If
                End If

                Dim DeviceType As String = usercontext.item("devicetype")
                If DeviceType = "" Or DeviceType = Nothing Then
                    DeviceType = "0"
                End If

                Dim LoginVia As String = "0"
                If usercontext.item("loginbycookie") = True Then
                    LoginVia = 1
                End If


                Dim VlanId As String = "0"

                VlanId = usercontext.item("vlanid")
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If


                If ReqURL = "" Or ReqURL = Nothing Then
                    ReqURL = "NA"
                End If


                Dim IsEnableMobOSOrVer As String = Trim(objSysConfig.GetConfig("IsEnableMobOSOrVer"))

                If UCase(IsEnableMobOSOrVer) = "YES" Then

                    If usercontext.item("ua") = "" Or usercontext.item("ua") = Nothing Then
                        usercontext.item("ua") = "NA"
                    End If
                    If usercontext.item("mobos") = "" Or usercontext.item("mobos") = Nothing Then
                        usercontext.item("mobos") = "NA"
                    End If
                    If usercontext.item("mobver") = "" Or usercontext.item("mobver") = Nothing Then
                        usercontext.item("mobver") = "NA"
                    End If
                    If usercontext.item("easylogin") = "" Or usercontext.item("easylogin") = Nothing Then
                        usercontext.item("easylogin") = "0"
                    End If

                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId, LoginViaEasyLogin, LoginMobileOs, LoginMobileOsVer, LoginUserAgent, LoginGrcId, LoginType) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & T_loginTime & "','" & T_loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", '" & VlanId & "', '" & usercontext.item("easylogin") & "', '" & usercontext.item("mobos") & "', '" & usercontext.item("mobver") & "', '" & usercontext.item("ua") & "', " & grCId & ", " & TLogintype & ")"

                Else
                    If usercontext.item("easylogin") = "" Or usercontext.item("easylogin") = Nothing Then
                        usercontext.item("easylogin") = "0"
                    End If

                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginVlanId, LoginViaEasyLogin, LoginGrcId, LoginType) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & T_loginTime & "','" & T_loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", '" & VlanId & "', '" & usercontext.item("easylogin") & "', " & grCId & ", " & TLogintype & ")"
                End If
            End If

            objDBase.insertUpdateDelete(SQL_query)


        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(usercontext.roomNo, "Failure Query:" & SQL_query)
            ObjElog.write2LogFile("loginWithDevLimit_MySql", "Ex-Failure Query:" & SQL_query)
            Throw ex
        End Try

    End Function

    Public Function loginWithMACLimit(ByVal usercontext As UserContext, ByVal accessGrant As Integer) As Long


        Dim SQL_query As String
        Try

            Dim planValidity As Long
            Dim loginExpiryTime, loginTime As DateTime
            Dim billId, loginid, MACAddress, accessTime, ReqURL As String
            Dim objDBase As DbaseService
            Dim objPlan As New CPlan
            Dim RefResultset As Odbc.OdbcDataReader
            Dim loginTime_Str As String
            Dim T_LoginExpTime As String

            objDBase = DbaseService.getInstance

            billId = usercontext.item("billid")
            MACAddress = usercontext.machineId
            ReqURL = usercontext.requestedPage


            Dim objSysConfig As New CSysConfig
            Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

            If UCase(IsMultiLan) = "YES" Then
                loginTime_Str = usercontext.item("logintime")
            Else
                loginTime = usercontext.item("logintime")
            End If


            If ReqURL <> "" Or ReqURL <> Nothing Then
                ReqURL = Mid(ReqURL, 1, 250)
                ReqURL = Replace(ReqURL, "'", "''")
            End If

            If usercontext.item("accessgrant") Is Nothing Then

                'If usercontext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                '    objPlan.getPlaninfo(usercontext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)
                'Else
                '    objPlan.getPlaninfo(usercontext.selectedPlanId)
                'End If

                'accessTime = objPlan.planTime
                'planValidity = objPlan.planValidity
                'loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)

                If usercontext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    objPlan.getPlaninfo(usercontext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)
                Else
                    objPlan.getPlaninfo(usercontext.selectedPlanId)
                End If

                '-------------- START Give access based on CheckInTime and CheckOutTime ---------------
                Dim IsFindGuestNoOfStay As String = Trim(objSysConfig.GetConfig("IsFindGuestNoOfStay"))
                '-------------- END Give Access based on CheckInTime and CheckOutTime ---------------


                '-------------- START If LSG Plan Duration ---------------
                Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")

                If usercontext.selectedPlanId = LSGPlanId Then
                    Dim NoofDays As Integer = usercontext.item("noofdays")
                    accessTime = NoofDays * 86400
                    planValidity = accessTime
                    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)

                ElseIf UCase(IsFindGuestNoOfStay) = "YES" And usercontext.item("usertype") = EUSERTYPE.ROOM Then
                    ' ElseIf UCase(IsFindGuestNoOfStay) = "YES" And usercontext.item("guestcfa0") <> "" Then

                    If usercontext.item("disablenoofstay") = "YES" Then ' IF Enable "IsFindGuestNoOfStay" but another VLAN in same setup not provide this feature
                        accessTime = objPlan.planTime
                        planValidity = objPlan.planValidity


                        If UCase(IsMultiLan) = "YES" Then
                            loginExpiryTime = DateAdd(DateInterval.Second, planValidity, Now)
                        Else
                            loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                        End If
                    Else
                        Dim NoofDays As String = usercontext.item("noofdays")
                        Dim T_NoofDays As Integer

                        If NoofDays = "" Or NoofDays = Nothing Then
                            T_NoofDays = 1
                        Else
                            T_NoofDays = CInt(NoofDays)
                        End If

                        accessTime = T_NoofDays * 86400
                        planValidity = accessTime
                        If UCase(IsMultiLan) = "YES" Then
                            loginExpiryTime = DateAdd(DateInterval.Second, planValidity, Now)
                        Else
                            loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                        End If
                    End If

                Else
                    accessTime = objPlan.planTime
                    planValidity = objPlan.planValidity


                    If UCase(IsMultiLan) = "YES" Then
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, Now)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If

                End If
                '-------------- END If LSG Plan Duration ---------------

            Else
                'If usercontext.item("accessgrant") Then
                '    accessTime = usercontext.item("remainingtime")
                '    loginExpiryTime = usercontext.item("expirytime")
                'Else
                '    accessTime = usercontext.item("remainingtime")
                '    planValidity = DateDiff(DateInterval.Second, usercontext.item("lastlogintime"), usercontext.item("expirytime"))
                '    loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                'End If

                If usercontext.item("accessgrant") Then
                    accessTime = usercontext.item("remainingtime")
                    loginExpiryTime = usercontext.item("expirytime")
                Else
                    accessTime = usercontext.item("remainingtime")
                    planValidity = DateDiff(DateInterval.Second, usercontext.item("lastlogintime"), usercontext.item("expirytime"))

                    If UCase(IsMultiLan) = "YES" Then
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, Now)
                    Else
                        loginExpiryTime = DateAdd(DateInterval.Second, planValidity, loginTime)
                    End If

                End If

            End If

            Dim DeviceCount As String = "0"

            If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                DeviceCount = "1"
            Else
                DeviceCount = CalMACCount(billId, MACAddress)
            End If

            Dim DeviceType As String = usercontext.item("devicetype")

            If DeviceType = "" Or DeviceType = Nothing Then
                DeviceType = "0"
            End If

            Dim LoginVia As String = "0"
            If usercontext.item("loginbycookie") = True Then
                LoginVia = 1
            End If

            objDBase = DbaseService.getInstance

            '---------------- START Get Vlan id ----------
            Dim vlanid As String = usercontext.item("vlanid")
            If vlanid = "" Or vlanid = Nothing Then
                vlanid = "0"
            End If

            If vlanid = "0" Then
                vlanid = usercontext.vlanid
                If vlanid = "" Or vlanid = Nothing Then
                    vlanid = "0"
                End If
            End If
            '---------------- END Get Vlan id ----------


            If usercontext.pmsType = PMSNAMES.OPERA And usercontext.pmsVersion = "32.1" Then
                vlanid = usercontext.vlanid
                If vlanid = "" Or vlanid = Nothing Then
                    vlanid = "0"
                End If

            ElseIf usercontext.pmsType = PMSNAMES.UNKNOWN And usercontext.pmsVersion = "7.3" Then

                MACAddress = usercontext.item("usermac")
                MACAddress = MACAddress.Replace(":", "")
                ReqURL = usercontext.item("visiturl")

                If vlanid = "" Or vlanid = Nothing Then
                    vlanid = "0"
                End If

            ElseIf usercontext.pmsType = PMSNAMES.IDS And usercontext.pmsVersion = "7.3" Then

                MACAddress = usercontext.item("usermac")
                MACAddress = MACAddress.Replace(":", "")
                ReqURL = usercontext.item("visiturl")

                If vlanid = "" Or vlanid = Nothing Then
                    vlanid = "0"
                End If

            End If


            If usercontext.pmsType = PMSNAMES.IDS And usercontext.pmsVersion = "7.3" Then
                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginSessionId, LoginMacCount, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", '" & usercontext.item("sessionid") & "', " & DeviceCount & ", '" & vlanid & "')"

            ElseIf usercontext.pmsType = PMSNAMES.UNKNOWN And usercontext.pmsVersion = "7.3" Then
                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginSessionId, LoginMacCount, LoginVlanId) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", '" & usercontext.item("sessionid") & "', " & DeviceCount & ", '" & vlanid & "')"

            ElseIf usercontext.pmsType = PMSNAMES.WINHMS And usercontext.pmsVersion = "2.1.2" Then

                Dim VlanId1 As String = usercontext.vlanid
                If VlanId1 = "" Or VlanId1 = Nothing Then
                    VlanId1 = "0"
                End If

                Dim ExtraDevOfday As String = usercontext.item("extradevofday")
                If ExtraDevOfday = "" Or ExtraDevOfday = Nothing Then
                    ExtraDevOfday = "0"
                End If


                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVia, LoginDeviceType, LoginVlanId, LoginExtraDevOfday) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & LoginVia & ", " & DeviceType & ", '" & VlanId1 & "', " & ExtraDevOfday & ") "
            ElseIf usercontext.pmsType = PMSNAMES.IDS And usercontext.pmsVersion = "2.2.1" Then

                Dim UpgradeFrom As String = usercontext.item("upgrade")
                If UpgradeFrom = "" Or UpgradeFrom = Nothing Then
                    UpgradeFrom = "0"

                    ReqURL = "upgrademe.in"
                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVlanId, LoginVia, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "', '" & loginTime & "', '" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", '" & vlanid & "', " & LoginVia & ", " & UpgradeFrom & ")"


            ElseIf usercontext.pmsType = PMSNAMES.FIAS And usercontext.pmsVersion = "8.2" Then


                If usercontext.item("logintype") = LOGINTYPE.NEWLOGIN Then
                    DeviceCount = usercontext.item("device")
                Else
                    If usercontext.item("loginbycookie") = True Then
                        DeviceCount = 0
                    Else
                        DeviceCount = CalDevCount(billId, MACAddress, usercontext.item("device"))

                    End If
                End If


                If UCase(IsMultiLan) = "YES" Then
                    T_LoginExpTime = loginExpiryTime.ToString("MM/dd/yyyy HH:mm:ss: fff")
                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVlanId, LoginDeviceType, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "', '" & loginTime_Str & "', '" & T_LoginExpTime & "', " & accessGrant & ", " & DeviceCount & ", '" & vlanid & "', " & DeviceType & ", " & LoginVia & ")"
                Else
                    SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginVlanId, LoginDeviceType, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "','" & loginTime & "','" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", '" & vlanid & "', " & DeviceType & ", " & LoginVia & ")"
                End If


            ElseIf vlanid <> "0" Then
                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVlanId, LoginVia) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "', '" & loginTime & "', '" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", '" & vlanid & "', " & LoginVia & ")"


                Dim IsEnableUserTbl As String = Trim(objSysConfig.GetConfig("IsEnableUserTbl"))
                If UCase(IsEnableUserTbl) = "YES" Then
                    AddUserTbl(MACAddress, loginExpiryTime)
                End If

            Else

                Dim IsEnableUserTbl As String = Trim(objSysConfig.GetConfig("IsEnableUserTbl"))
                If UCase(IsEnableUserTbl) = "YES" Then
                    AddUserTbl(MACAddress, loginExpiryTime)
                End If

                Dim UpgradeFrom As String = usercontext.item("upgrade")
                If UpgradeFrom = "" Or UpgradeFrom = Nothing Then
                    UpgradeFrom = "0"

                    If ReqURL = "" Or ReqURL = Nothing Then
                        ReqURL = "upgrademe.in"
                    End If

                End If

                SQL_query = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginMacCount, LoginDeviceType, LoginVia, LoginUpgrade) VALUES (" & billId & ", '" & MACAddress & "', '" & ReqURL & "', '" & accessTime & "', '" & loginTime & "', '" & loginExpiryTime & "', " & accessGrant & ", " & DeviceCount & ", " & DeviceType & ", " & LoginVia & ", " & UpgradeFrom & ")"
            End If

            objDBase.insertUpdateDelete(SQL_query)
            Dim IsMultiLan1 As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

            If UCase(IsMultiLan1) = "YES" Then
                SQL_query = "Select loginid from LogDetails Where (LoginBillId = " & billId & " And LoginPlanTime = '" & accessTime & "' And logintime ='" & loginTime_Str & "' And LoginExpTime ='" & T_LoginExpTime & "')"
            Else
                SQL_query = "Select loginid from LogDetails Where (LoginBillId = " & billId & " And LoginPlanTime = '" & accessTime & "' And logintime ='" & loginTime & "' And LoginExpTime ='" & loginExpiryTime & "')"
            End If

            RefResultset = objDBase.querySelect(SQL_query)

            If RefResultset.HasRows = True Then
                loginid = RefResultset("loginid")
            End If

            RefResultset.Close()

            Return loginid


        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(usercontext.roomNo, "Failure Query:" & SQL_query)
            Throw ex
        End Try
    End Function

    Private Function CalDevCount(ByVal billid As String, ByVal mac As String, ByVal devicetype As String) As Integer

        Dim SQL_query As String = ""
        Try
            SQL_query = "select Count(*) as IsDevAvl from LogDetails where LoginBillId= " & billid & " and LoginMAC= '" & mac & "'"
            Dim objDBase As DbaseService = DbaseService.getInstance
            Dim tmpDevAvl As Integer = objDBase.scalarquery(SQL_query)

            If tmpDevAvl = 0 Then

                If devicetype = "0" Or devicetype = Nothing Then
                    Return 1
                Else
                    Return devicetype
                End If
            Else
                Return 0
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Ex-CalDevCount", "Failure Query:" & SQL_query)
        End Try

    End Function


    Private Function CalMACCount(ByVal billid As String, ByVal mac As String) As Integer

        Dim SQL_query As String = "select Count(*) as IsDevAvl from logdetails where LoginBillId= " & billid & " and LoginMAC= '" & mac & "'"
        Dim objDBase As DbaseService = DbaseService.getInstance
        Dim tmpDevAvl As Integer = objDBase.scalarquery(SQL_query)

        If tmpDevAvl = 0 Then
            Return 1
        Else
            Return 0
        End If
    End Function

    Public Function IsReachedMaxDev(ByVal billid As String, ByVal MaxDevice As Integer) As Boolean
        If MaxDevice <= 0 Then Return False

        Dim SQL_query As String = "select sum(LoginMacCount) as TotDev from LogDetails where LoginBillId= " & billid
        Dim objDBase As DbaseService = DbaseService.getInstance
        Dim tmpTotdev As Integer = objDBase.scalarquery(SQL_query)

        If tmpTotdev >= MaxDevice Then
            Return True
        Else
            Return False
        End If
    End Function

    Public Function FetchMACCount(ByVal billid As String) As Integer

        Dim SQL_query As String
        Try

            SQL_query = "select sum(LoginMacCount) as TotDev from logdetails where LoginBillId= " & billid
            Dim objDBase As DbaseService = DbaseService.getInstance
            Dim tmpTotdev As Integer = objDBase.scalarquery(SQL_query)

            Return tmpTotdev
        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Ex-FetchMACCount", "Failure Query:" & SQL_query)
            Throw ex
        End Try

    End Function

    Public Function CheckSharerCount(ByVal RN As String, ByVal LN As String) As Integer

        Dim sqlQuery As String = ""

        If RN = "" Or LN = "" Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("CheckSharerCount_Empty", "CheckSharerCount Empty")
            Return 1
        End If

        Try

            Dim objSysconfig As New CSysConfig
            Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))

            If AuthInGuestName.ToUpper = "BOTH" Then
                sqlQuery = "SELECT count(*) FROM guest WHERE (GuestRoomNo = '" & RN & "') AND (GuestName = '" & LN & "' OR GuestFirstName = '" & LN & "') AND GuestStatus = 'A'"

            ElseIf AuthInGuestName.ToUpper = "FN" Then
                sqlQuery = "SELECT count(*) FROM guest WHERE GuestRoomNo = '" & RN & "' AND GuestFirstName = '" & LN & "' and GuestStatus = 'A'"
            Else
                sqlQuery = "SELECT count(*) FROM guest WHERE GuestRoomNo = '" & RN & "' AND GuestName = '" & LN & "' and GuestStatus = 'A'"
            End If

            Dim objDBase As DbaseService = DbaseService.getInstance
            Dim ShareCnt As Integer = objDBase.scalarquery(sqlQuery)

            Return ShareCnt

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, "CheckSharerCount Query:" & sqlQuery)
            Throw ex
        End Try

    End Function

    'Public Function FetchMACCount(ByVal billid As String) As Integer

    '    Dim SQL_query As String = "select sum(LoginMacCount) as TotDev from logdetails where LoginBillId= " & billid
    '    Dim objDBase As DbaseService = DbaseService.getInstance
    '    Dim tmpTotdev As Integer = objDBase.scalarquery(SQL_query)

    '    Return tmpTotdev

    'End Function

    Public Function IsReachedMaxMAC(ByVal billid As String, ByVal MaxMAC As Integer) As Boolean
        If MaxMAC <= 0 Then Return False

        Dim SQL_query As String = "select sum(LoginMacCount) as TotDev from logdetails where LoginBillId= " & billid
        Dim objDBase As DbaseService = DbaseService.getInstance
        Dim tmpTotdev As Integer = objDBase.scalarquery(SQL_query)

        If tmpTotdev >= MaxMAC Then
            Return True
        Else
            Return False
        End If
    End Function

    Public Function IsReachedMaxMACMaximumBillId(ByVal RN As String, ByVal LN As String, ByVal MaxMAC As Integer) As Boolean
        If MaxMAC <= 0 Then Return False

        Dim SQL_query1 As String = "select max(billid) from bill where billgrcid = (select guestid from guest where guestroomno =' " & RN & "' and guestname= '" & LN & "')"
        Dim objDBase1 As DbaseService = DbaseService.getInstance
        Dim MaxBillId As Integer = objDBase1.scalarquery(SQL_query1)


        Dim SQL_query As String = "select sum(LoginMacCount) as TotDev from logdetails where LoginBillId= " & MaxBillId
        Dim objDBase As DbaseService = DbaseService.getInstance
        Dim tmpTotdev As Integer = objDBase.scalarquery(SQL_query)

        If tmpTotdev >= MaxMAC Then
            Return True
        Else
            Return False
        End If
    End Function

    Public Function FindAlreadyUsedMAC(ByVal billid As String, ByVal MAC As String) As Boolean


        Dim SQL_query As String = "select count(*) from LogDetails where LoginBillId= " & billid & " and LoginMAC = '" & MAC & "'"
        Dim objDBase As DbaseService = DbaseService.getInstance
        Dim tmpTotdev As Integer = objDBase.scalarquery(SQL_query)

        If tmpTotdev >= 1 Then
            Return False
        Else
            Return True
        End If
    End Function

    Public Function FetchFirstLoginMACForDel(ByVal billid As String) As String

        Dim SQL_query As String = ""

        Try

            SQL_query = "select loginmac from logdetails where loginid=(select MIN(loginid) from logdetails where loginbillid = " & billid & " and len(LoginMAC)<=12)"
            Dim objDBase As DbaseService = DbaseService.getInstance
            Dim MACAddr As String = objDBase.scalarquery(SQL_query)

            If MACAddr <> "" Or MACAddr <> Nothing Then
                Return MACAddr
            Else
                Return "NA"
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Ex-FetchFirstLoginMACForDel", "Query:" & SQL_query)
            Return "NA"
        End Try

    End Function

    Public Function IsUsedPerdayFreePlan(ByVal userContext As UserContext) As Boolean
        Dim FreeCnt As Integer = 0
        Dim Username, DBLastName, plan As String
        Dim SQL_query As String
        Dim Guestname As String
        Guestname = Replace(userContext.guestName, "'", "''") '---- Only for database operation


        Dim objSysConfig As New CSysConfig
        plan = Trim(objSysConfig.GetConfig("FreePlanId"))

        Dim objPlan As New CPlan
        Dim MaxDevLimit As String
        objPlan.getPlaninfo(plan, "", "")
        Dim seconds As Long = objPlan.planTime

        Dim objDBase As DbaseService = DbaseService.getInstance

        If userContext.item("grcid") = Nothing Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Guestid missed is IsUsedPerdayFreePlan" & vbCrLf)
            Return True
        End If


        SQL_query = "SELECT max(billtime)  from bill where BillPlanId ='" & plan & "' AND BillType = 0 AND BillGrCId = " & userContext.item("grcid")
        Dim STTime As Date = objDBase.scalarquery(SQL_query)

        If STTime = "#12:00:00 AM#" Then Return True '--- #12:00:00 AM# means DBNULL value
        Dim ExpiryTime As Date = DateAdd("s", seconds, STTime)

        SQL_query = "SELECT count(*) from bill where BillPlanId ='" & plan & "' AND BillType = 0 AND BillGrCId = " & userContext.item("grcid") & " AND GETDATE() < '" & ExpiryTime & "'"
        FreeCnt = objDBase.scalarquery(SQL_query)

        If FreeCnt = 0 Then
            Return True
        Else
            Return False
        End If

    End Function


    Public Sub Users(ByRef userContext As UserContext)

        Dim planValidity, Planduration As Long
        Dim loginExpiryTime, loginTime As DateTime
        Dim objPlan As New CPlan
        Dim SQL_query, MACAddress As String
        Dim objDBase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader
        Dim accessTime, CurrentAccesstime As Double
        Dim TotalAccessTime As Double

        loginTime = userContext.item("logintime")
        MACAddress = userContext.machineId
        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                objPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                objPlan.getPlaninfo(userContext.selectedPlanId)

            End If
            accessTime = objPlan.planTime
            planValidity = objPlan.planValidity
        Else
            accessTime = Convert.ToDouble(userContext.item("remainingtime"))
        End If


        If userContext.item("logintype") = LOGINTYPE.NEWLOGIN Then  ' new login

            loginExpiryTime = DateAdd(DateInterval.Second, accessTime, loginTime)

        ElseIf userContext.item("logintype") = LOGINTYPE.RENEW Then

            If userContext.item("maxamountreached") = 1 Then  ' Access 24 hours from from first logintime
                accessTime = userContext.item("firstloginAccess")
                loginExpiryTime = DateAdd(DateInterval.Second, Convert.ToDouble(userContext.item("firstloginAccess")), loginTime)   'RENEW
            Else
                objPlan.getPlaninfo(userContext.selectedPlanId)
                CurrentAccesstime = objPlan.planTime

                accessTime = Convert.ToDouble(userContext.item("remainingtime"))
                TotalAccessTime = accessTime + CurrentAccesstime
                loginExpiryTime = DateAdd(DateInterval.Second, TotalAccessTime, loginTime) 'Renew Login
            End If

        Else
            loginExpiryTime = DateAdd(DateInterval.Second, accessTime, loginTime) ' Relogin

        End If

        objDBase = DbaseService.getInstance
        SQL_query = "Select * from Users where (UsersMAC = '" & MACAddress & "')"
        RefResultset = objDBase.querySelect(SQL_query)

        If RefResultset.Read() Then
            SQL_query = "update Users set UsersLoginTime ='" & loginTime & "' ,  UsersExpiryTime = '" & loginExpiryTime & "' where UsersMAC = '" & MACAddress & "'"
            objDBase.insertUpdateDelete(SQL_query)
        Else
            SQL_query = "INSERT INTO Users (UsersMAC, UsersLoginTime, UsersExpiryTime) VALUES ('" & MACAddress & "','" & loginTime & "','" & loginExpiryTime & "') "
            objDBase.insertUpdateDelete(SQL_query)
        End If

        RefResultset.Close()


    End Sub

    Public Sub LoginAudit(ByRef userContext As UserContext)
        Dim SQL_query As String
        Dim ServiceTax, LuxuryTax, PlanAmount As Double
        Dim PAmt, PAmtWithTax, PAmtStax, PAmtLTax, Accesstime, Recordno As String

        Dim objDBase As DbaseService
        Dim ObjSysconfig As New CSysConfig
        Dim ObjPlan As New CPlan
        Dim RndNo As New Random
        Dim pmsversion As String

        pmsversion = ObjSysconfig.GetConfig("PMSVersion")

        objDBase = DbaseService.getInstance

        If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
            ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

        Else
            ObjPlan.getPlaninfo(userContext.selectedPlanId)

        End If

        PlanAmount = ObjPlan.planAmount
        Accesstime = ObjPlan.planTime

        Recordno = RndNo.Next(1, 999)

        ServiceTax = CDbl(ObjSysconfig.GetConfig("ServiceTax"))
        LuxuryTax = CDbl(ObjSysconfig.GetConfig("LuxuaryTax"))

        PAmt = FormatAmount(PlanAmount)
        PAmtStax = FormatAmount(CalTax(PlanAmount, ServiceTax))
        PAmtLTax = FormatAmount(CalTax(PlanAmount, LuxuryTax))
        PAmtWithTax = FormatAmount(CDbl(LuxuryTax) + CDbl(PAmtStax) + PlanAmount)


        'SQL_query = "INSERT INTO Audit(MAC,Lastname,RoomNo,accesstime,pms_total,pms_tax,LuxuryTax,AccessCost,IPtype,Recordno, plan, OS, user_type,Status,logintime) VALUES ('" & userContext.machineId & "','" & userContext.guestName & "','" & userContext.roomNo & "','" & Accesstime & "','" & PAmtWithTax & "','" & PAmtStax & "','" & PAmtLTax & "','" & PAmt & "','PRIVATE','" & Recordno & "','" & userContext.selectedPlanId & "','" & userContext.requestedPage & "','ROOM','Validate','" & Now() & "')"
        'Only changes in "validate" for novotel hyderabad
        SQL_query = "INSERT INTO Audit(MAC,Lastname,RoomNo,accesstime,pms_total,pms_tax,LuxuryTax,AccessCost,IPtype,Recordno, plan, OS, user_type,Status,logintime) VALUES ('" & userContext.machineId & "','" & userContext.guestName & "','" & userContext.roomNo & "','" & Accesstime & "','" & PAmtWithTax & "','" & PAmtStax & "','" & PAmtLTax & "','" & PAmt & "','PRIVATE','" & Recordno & "','" & userContext.selectedPlanId & "','" & userContext.requestedPage & "','ROOM','validate','" & Now() & "')"

        objDBase.insertUpdateDelete(SQL_query)

    End Sub

    Public Function logout(ByVal grcid As String, ByVal MAC As String)
        Dim SQL_query As String
        Dim Coupontype As Integer
        Dim loginid As Long
        Dim Otime = Now
        Dim objDBase As DbaseService
        Dim ObjElog As LoggerService
        Dim errInfo As String

        If grcid = "" Or grcid = Nothing Then
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Logout-Exception", "GuestId is missed")
            Exit Function
        End If


        Try

            objDBase = DbaseService.getInstance

            Dim Refresultset As Odbc.OdbcDataReader
            SQL_query = "Select * from LogDetails where LoginId = (Select MAX(LoginId) from LogDetails where LoginBillId = (SELECT max(BillId)  from bill  where BillGrCId = " & grcid & "))"
            Refresultset = objDBase.querySelect(SQL_query)
            If Refresultset.HasRows Then
                loginid = Refresultset("loginid")
                If IsDBNull(Refresultset("logouttime")) Then
                    Call UpdateOTime(Otime, loginid)
                    Return True
                Else
                    Return False
                End If
            End If
        Catch ex As Exception

            errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  Logout-Exception" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & " " & vbCrLf
            'check the InnerException
            While Not IsNothing(ex.InnerException)
                errInfo = errInfo & "-----The following InnerException reported: " & ex.InnerException.ToString() & vbCrLf
                ex = ex.InnerException
            End While
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Logout-Exception", errInfo &
                                     " -- Logout Query: " & SQL_query)
        End Try

    End Function

    ''' <summary>
    ''' Find Device upgrade or not for Room number and lastname
    ''' </summary>
    ''' <param name="GuestName">LastName</param>
    ''' <param name="Roomno">Room Number</param>
    ''' <returns>TRUE</returns>
    ''' <remarks>FALSE</remarks>
    Public Function IsAlreadyUpgrade_FIDELIO(ByVal GuestName As String, ByVal Roomno As String) As Boolean


        Dim DBLastName As String
        Dim ObjLog As LoggerService
        Dim SQL_query As String
        Dim objDBase As DbaseService
        Dim IsUsed As Integer
        Try

            If GuestName <> Nothing Then
                DBLastName = GuestName.Replace("'", "''")
            End If

            objDBase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM LogDetails WHERE LoginBillId = (SELECT max(BillId)  from bill where BillGrCId = (select GuestId from Guest where GuestRoomNo='" & Roomno & "' and GuestName='" & DBLastName & "')) AND (LoginUpgrade = 1 or LoginUpgrade = 2 or LoginUpgrade = 3)"
            IsUsed = objDBase.scalarquery(SQL_query)

            If IsUsed = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-IsAlreadyUpgrade", Now.ToString() & "-- IsAlreadyUpgrade Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-IsAlreadyUpgrade", ex)
            Exit Function
        End Try
    End Function

    Public Function IsAlreadyUpgrade(ByVal GuestName As String, ByVal Roomno As String) As Boolean


        Dim DBLastName As String
        Dim ObjLog As LoggerService
        Dim SQL_query As String
        Dim objDBase As DbaseService
        Dim IsUsed As Integer
        Try

            If GuestName <> Nothing Then
                DBLastName = GuestName.Replace("'", "''")
            End If

            objDBase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM LogDetails WHERE LoginBillId = (SELECT max(BillId)  from bill where BillGrCId = (select GuestId from Guest where GuestRoomNo='" & Roomno & "' and GuestName='" & DBLastName & "' and gueststatus='A')) AND (LoginUpgrade = 1 or LoginUpgrade = 2 or LoginUpgrade = 3)"
            IsUsed = objDBase.scalarquery(SQL_query)

            If IsUsed = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-IsAlreadyUpgrade", Now.ToString() & "-- IsAlreadyUpgrade Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-IsAlreadyUpgrade", ex)
            Exit Function
        End Try
    End Function

    Public Function IsAlreadyUpgradeOrNot(ByVal LN As String, ByVal RN As String, ByVal FreePlan As String) As Boolean


        Dim SQL_query As String = ""

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim RecordCnt As Integer = 0

            'SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (LogDetails.LoginUpgrade = 1 OR LogDetails.LoginUpgrade = 2) AND (Guest.GuestName = '" & LN & "' OR  Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() AND LogDetails.LoginTime > = (select max(billtime) from bill where billgrcid = (select max(guestid) from guest where (GuestName = '" & LN & "' OR  GuestFirstName = '" & LN & "') AND GuestRoomNo = '" & RN & "') and billplanid = " & FreePlan & " and Bill.BillType = 0)"
            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (LogDetails.LoginUpgrade = 1 OR LogDetails.LoginUpgrade = 2) AND (Guest.GuestName = '" & LN & "' OR  Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() AND LogDetails.LoginTime > = (select max(billtime) from bill where billgrcid = (select max(guestid) from guest where (GuestName = '" & LN & "' OR  GuestFirstName = '" & LN & "') AND GuestRoomNo = '" & RN & "') and billplanid = " & FreePlan & " and Bill.BillType = 0)"

            RecordCnt = objDbase.scalarquery(SQL_query)

            If RecordCnt = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-IsAlreadyUpgradeOrNot", Now.ToString() & "--  Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-IsAlreadyUpgradeOrNot", ex)
            Exit Function
        End Try

    End Function

    Public Function IsAlreadyUpgradeOrNot_RN_RegCode(ByVal RegCode As String, ByVal RN As String, ByVal FreePlan As String) As Boolean

        Dim SQL_query As String = ""

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim RecordCnt As Integer = 0

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (LogDetails.LoginUpgrade = 1 OR LogDetails.LoginUpgrade = 2) AND (Guest.GuestRegCode = '" & RegCode & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() AND LogDetails.LoginTime > = (select max(billtime) from bill where billgrcid = (select guestid from guest where GuestRegCode = '" & RegCode & "' AND GuestRoomNo = '" & RN & "') and billplanid = " & FreePlan & " and Bill.BillType = 0)"

            RecordCnt = objDbase.scalarquery(SQL_query)

            If RecordCnt = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-IsAlreadyUpgrade", Now.ToString() & "-- IsAlreadyUpgrade Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-IsAlreadyUpgrade", ex)
            Return True
        End Try

    End Function

    ''' <summary>
    '''  Find Device upgrade or not for Room number and Registration Code
    ''' </summary>
    ''' <param name="GuestName"></param>
    ''' <param name="Roomno"></param>
    ''' <returns></returns>
    ''' <remarks></remarks>
    Public Function IsAlreadyUpgrade_RN_Reg(ByVal RegCode As String, ByVal Roomno As String) As Boolean

        Dim ObjLog As LoggerService
        Dim SQL_query As String
        Dim objDBase As DbaseService
        Dim IsUsed As Integer
        Try


            objDBase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM LogDetails WHERE LoginBillId = (SELECT max(BillId)  from bill where BillGrCId = (select GuestId from Guest where GuestRoomNo='" & Roomno & "' and GuestRegCode='" & RegCode & "' and gueststatus='A')) AND (LoginUpgrade = 1 or LoginUpgrade = 2 or LoginUpgrade = 3)"
            IsUsed = objDBase.scalarquery(SQL_query)

            If IsUsed = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-IsAlreadyUpgrade", Now.ToString() & "-- IsAlreadyUpgrade Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-IsAlreadyUpgrade", ex)
            Exit Function
        End Try
    End Function

    ''' <summary>
    '''  Find Device upgrade or not for Room number and Last Name
    ''' </summary>
    ''' <param name="GuestName"></param>
    ''' <param name="Roomno"></param>
    ''' <returns></returns>
    ''' <remarks></remarks>
    Public Function IsAlreadyUpgrade_RN_LN(ByVal LN As String, ByVal Roomno As String) As Boolean

        Dim ObjLog As LoggerService
        Dim SQL_query As String
        Dim objDBase As DbaseService
        Dim IsUsed As Integer

        Try

            objDBase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM LogDetails WHERE LoginBillId = (SELECT max(BillId)  from bill where BillGrCId = (select GuestId from Guest where GuestRoomNo='" & Roomno & "' and GuestName='" & LN & "')) AND (LoginUpgrade = 1 or LoginUpgrade = 2 or LoginUpgrade = 3)"
            IsUsed = objDBase.scalarquery(SQL_query)

            If IsUsed = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-IsAlreadyUpgrade_RN_LN", Now.ToString() & "-- IsAlreadyUpgrade_RN_LN Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-IsAlreadyUpgrade_RN_LN", ex)
            Exit Function
        End Try
    End Function

    Public Function FetchSessionId(ByVal Billid As String) As String
        Dim SQL_query As String
        Dim SessionId As String

        Dim objDBase As DbaseService
        Dim ObjElog As LoggerService
        Dim errInfo As String

        Try

            objDBase = DbaseService.getInstance

            Dim Refresultset As Odbc.OdbcDataReader
            SQL_query = "Select LoginSessionId from LogDetails where LoginId = (select max(loginid) from logdetails where loginbillid=" & Billid & ")"
            Refresultset = objDBase.querySelect(SQL_query)

            If Refresultset.HasRows Then
                SessionId = Refresultset("LoginSessionId")
                Return SessionId
            End If

        Catch ex As Exception

            errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  FetchSessionId-Exception" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & " " & vbCrLf
            'check the InnerException
            While Not IsNothing(ex.InnerException)
                errInfo = errInfo & "-----The following InnerException reported: " & ex.InnerException.ToString() & vbCrLf
                ex = ex.InnerException
            End While
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("FetchSessionId-Exception", errInfo &
                                     " -- Logout Query: " & SQL_query)
        End Try

    End Function

    Public Function LogoutWithUpdateRTZero(ByVal grcid As String, ByVal MAC As String)
        Dim SQL_query As String
        Dim Coupontype As Integer
        Dim loginid As Long
        Dim Otime = Now
        Dim objDBase As DbaseService

        objDBase = DbaseService.getInstance


        Dim Refresultset As Odbc.OdbcDataReader
        SQL_query = "Select * from LogDetails where LoginId = (Select MAX(LoginId) from LogDetails where LoginBillId = (SELECT max(BillId)  from bill  where BillGrCId = " & grcid & "))"
        Refresultset = objDBase.querySelect(SQL_query)
        If Refresultset.HasRows Then
            loginid = Refresultset("loginid")
            If IsDBNull(Refresultset("logouttime")) Then
                Call UpdateOTimeWithRTZero(Otime, loginid)
                ' Return True
            Else
                ' Return False
            End If
        End If

    End Function

    Public Function IsLogOutSuccess(ByVal grcid As String) As Boolean
        Dim SQL_query As String
        Dim Coupontype As Integer
        Dim loginid As Long
        Dim Otime = Now
        Dim objDBase As DbaseService

        objDBase = DbaseService.getInstance


        Dim Refresultset As Odbc.OdbcDataReader
        SQL_query = "Select LogoutTime from LogDetails where LoginId = (Select MAX(LoginId) from LogDetails where LoginBillId = (SELECT max(BillId)  from bill  where BillGrCId = " & grcid & "))"
        Refresultset = objDBase.querySelect(SQL_query)
        If Refresultset.HasRows Then

            If IsDBNull(Refresultset("logouttime")) Then
                Return False
            Else
                Return True
            End If
        End If

    End Function

    Public Function Newlogout(ByVal MAC As String)
        Dim SQL_query As String
        Dim Coupontype As Integer
        Dim loginid As Long
        Dim Otime = Now
        Dim objDBase As DbaseService
        Dim SessionId As String

        objDBase = DbaseService.getInstance


        Dim Refresultset As Odbc.OdbcDataReader
        SQL_query = "select LoginId from logdetails where loginmac= '" & MAC & "' ORDER BY LoginId DESC"

        Refresultset = objDBase.querySelect(SQL_query)
        If Refresultset.HasRows Then
            loginid = Refresultset("loginid")
            Call UpdateOTime(Otime, loginid)  'Update the logout Time in logdetils table
        End If

    End Function

    Public Function DeviceLimitationLogin(ByVal loginbillid As String, ByVal MAC As String, ByVal FindDevice As String)
        Dim SQL_query As String
        Dim Coupontype As Integer
        Dim loginid As Long
        Dim objDBase As DbaseService
        Dim DbMac As String
        objDBase = DbaseService.getInstance


        Dim Refresultset As Odbc.OdbcDataReader
        SQL_query = "select LoginMAC from logdetails where LoginBillId= " & loginbillid & " ORDER BY LoginId DESC"

        Refresultset = objDBase.querySelect(SQL_query)
        If Refresultset.HasRows Then
            DbMac = Refresultset("LoginMAC")
            If UCase(MAC) = UCase(DbMac) Then
                'Call UpdateMACCount(Otime, FindDevice)  'Update MacCount 0 in logdetails
            End If

        End If

    End Function

    Public Function FetchElinaUserName(ByVal Guestid As String) As String

        Dim SQL_query As String

        Try
            Dim objDBase As DbaseService

            objDBase = DbaseService.getInstance
            SQL_query = "select elinausername from ElinaUser where elinaguestid='" & Guestid & "' order by elinaid desc"
            Dim Username As String = objDBase.scalarquery(SQL_query)
            If Username <> Nothing Or Username <> "" Then
                Return Username
            Else
                Return "NA"
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Ex-Guestid-logout", "Failure Query:" & SQL_query)
        End Try

    End Function

    Public Sub UpdateOTime(ByVal Otime As DateTime, ByVal loginid As Long)
        Dim SQL_query As String

        Try


            Dim objDBase As DbaseService

            objDBase = DbaseService.getInstance

            SQL_query = "update LogDetails set logouttime ='" & Otime & "' where loginid = " & loginid
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(loginid, "Failure Query:" & SQL_query)

        End Try

    End Sub

    Public Sub UpdateOTimeWithBillid(ByVal Otime As DateTime, ByVal loginid As Long)
        Dim SQL_query As String

        Try


            Dim objDBase As DbaseService

            objDBase = DbaseService.getInstance

            'SQL_query = "update LogDetails set logouttime = '" & Otime & "' where loginid = " & loginid
            SQL_query = "update LogDetails set logouttime = '" & Otime & "' where loginid =(select MAX(loginid) from LogDetails where loginbillid = " & loginid & ")"
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(loginid, "Failure Query:" & SQL_query)

        End Try

    End Sub


    Public Sub UpdateRTBillid(ByVal loginBillid As Long)
        Dim SQL_query As String

        Try


            Dim objDBase As DbaseService

            objDBase = DbaseService.getInstance

            SQL_query = "update LogDetails set LoginPlanTime = '0' where loginbillid = " & loginBillid
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Ex-UpdateRTBillid", "Failure Query:" & SQL_query)

        End Try

    End Sub

    Public Sub UpdateOTimeWithBillid_MySql(ByVal Otime As DateTime, ByVal loginid As Long)
        Dim SQL_query As String

        Try


            Dim T_Curdate As String = ""
            T_Curdate = Format(Otime, "yyyy-MM-dd HH:mm:ss")

            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            'SQL_query = "update LogDetails set logouttime = '" & Otime & "' where loginid =(select MAX(loginid) from LogDetails where loginbillid = " & loginid & ")"
            SQL_query = "update LogDetails set logouttime = '" & T_Curdate & "' where loginid = (select * from (select MAX(t.loginid) from LogDetails as t where loginbillid = " & loginid & ") as tt)"
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(loginid, "Failure Query:" & SQL_query)

        End Try

    End Sub

    Public Sub UpdateOTimeWithGuestId_MySql(ByVal GuestId As String)
        Dim SQL_query As String

        Try


            Dim T_Curdate As String = ""
            T_Curdate = Format(Now(), "yyyy-MM-dd HH:mm:ss")

            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            SQL_query = "update LogDetails set logouttime =  sysdate() where loginid = (select * from (select max(ll.loginid) from LogDetails as ll where loginbillid =(select * from (SELECT max(b.BillId)  from Bill as b where BillGrCId ='" & GuestId & "')as bb)) as lll)"
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(GuestId, "Failure Query:" & SQL_query)
            ObjElog.writeExceptionLogFile("Ex-UpdateOTimeWithGuestId_MySql", ex)
        End Try

    End Sub

    Public Sub UpdateMACAddress(ByVal MAC As String, ByVal loginid As String)
        Dim SQL_query As String = ""

        Try

            Dim T_Mac As String = MAC & "-DEL"
            Dim objDBase As DbaseService

            objDBase = DbaseService.getInstance

            SQL_query = "update LogDetails set LoginMAC ='" & T_Mac & "', LoginMACCount = 0  where loginid = " & loginid
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(loginid, "Ex-UpdateMACAddress:" & SQL_query)
        End Try

    End Sub

    Private Sub UpdateOTimeWithRTZero(ByVal Otime As DateTime, ByVal loginid As Long)
        Dim SQL_query As String

        Dim objDBase As DbaseService

        objDBase = DbaseService.getInstance

        SQL_query = "update LogDetails set LoginPlanTime = '0', logouttime ='" & Otime & "' where loginid = " & loginid
        objDBase.insertUpdateDelete(SQL_query)
    End Sub

    Public Function FindLogoutTimeCount(ByVal guestid As String) As Integer
        Dim SQL_query As String
        Dim objDBase As DbaseService

        objDBase = DbaseService.getInstance

        SQL_query = " select count(*) from logdetails where logouttime <> null and loginbillid =(select max(billid) from bill where billgrcid = " & guestid & " )"
        FindLogoutTimeCount = objDBase.scalarquery(SQL_query)

    End Function

    Public Sub loginfail(ByRef userContext As UserContext, ByVal msg As String)
        Dim SQL_query As String
        Dim PmsName, PMSVersion, VLANSetup As String
        Dim failaccestype As String

        Try

            If msg <> "" Or msg <> Nothing Then
                msg = Mid(msg, 1, 150)
                msg = Replace(msg, "'", "''")
            End If

            Dim objDBase As DbaseService
            Dim guestName As String
            guestName = Replace(Mid(userContext.guestName, 1, 15), "'", "''")

            objDBase = DbaseService.getInstance
            failaccestype = userContext.item("accesstype")

            '------------- START PMSName and Version get from web.config file ------------------
            'PmsName = ConfigurationSettings.AppSettings("PMS_Type") '
            'PMSVersion = ConfigurationSettings.AppSettings("PMS_Version")
            VLANSetup = ConfigurationSettings.AppSettings("VLANSetup")

            '------------- END PMSName and Version get from web.config file ------------------

            If userContext.pmsType = PMSNAMES.CLS Then
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailMAC, FailUserType, FailPlanId,FailRemarks,FailTime,FailType) VALUES ('" & userContext.roomNo & "', '" & Replace(userContext.guestName, "'", "''") & "', '" & userContext.machineId & "', 0, " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', '" & userContext.item("failtype") & "') "

            ElseIf userContext.pmsType = PMSNAMES.UNKNOWN And (userContext.pmsVersion = "7" Or userContext.pmsVersion = "7.1.1" Or userContext.pmsVersion = "7.1.2") Then

                Dim MACAddress As String = userContext.item("usermac")
                If MACAddress = "" Or MACAddress = Nothing Then
                    MACAddress = "NA"
                End If

                If userContext.selectedPlanId = "" Then
                    userContext.selectedPlanId = -1
                End If

                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanId) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & MACAddress & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', " & VlanId & ") "

            ElseIf userContext.pmsType = PMSNAMES.ELINA Then

                Dim MACAddress As String = userContext.machineId
                MACAddress = MACAddress.Replace("-", "")

                If userContext.selectedPlanId = "" Then
                    userContext.selectedPlanId = -1
                End If
                Dim VlanId As Integer = userContext.item("vlanid")
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanId) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & MACAddress & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', " & VlanId & ") "

            ElseIf userContext.pmsType = PMSNAMES.AMADEUS And userContext.pmsVersion = "1.1" Then

                Dim VlanId As Integer = userContext.item("vlanid")
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanId) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', " & VlanId & ") "

            ElseIf userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "7" Then
                Dim mac As String
                If userContext.machineId = "" Then
                    mac = "NA"
                Else
                    mac = userContext.machineId
                End If

                If userContext.selectedPlanId = "" Then
                    userContext.selectedPlanId = -1
                End If

                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & mac & "', " & userContext.item("usertype") & ", " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "') "


            ElseIf (userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "2.3") Or (userContext.pmsType = PMSNAMES.UNKNOWN And userContext.pmsVersion = "2.2") Then

                If userContext.selectedPlanId = "" Then userContext.selectedPlanId = -1

                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "', GETDATE(), " & VlanId & ") "

            ElseIf userContext.pmsType = PMSNAMES.IDS And userContext.pmsVersion = "4" Then
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & ", " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "') "

            ElseIf userContext.pmsType = PMSNAMES.IDS And UCase(VLANSetup) = "NO" Then
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & ", " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "') "

            ElseIf userContext.pmsType = PMSNAMES.IDS And UCase(VLANSetup) = "YES" Then
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailAccessType) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & ", " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', " & failaccestype & ") "

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.3.7" And userContext.item("usertype") = EUSERTYPE.ROOM Then
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailAccessType) VALUES ('" & userContext.roomNo & "', '" & userContext.item("guestname") & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', " & failaccestype & ") "

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.3.7" And userContext.item("usertype") = EUSERTYPE.COUPON Then
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailAccessType) VALUES ('" & userContext.roomNo & "', '" & userContext.guestName & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', " & failaccestype & ") "

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.3.8" And userContext.item("usertype") = EUSERTYPE.ROOM Then
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailAccessType) VALUES ('" & userContext.roomNo & "', '" & userContext.item("guestname") & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', " & failaccestype & ") "

            ElseIf userContext.pmsType = PMSNAMES.FIDELIO And userContext.pmsVersion = "2.3.8" And userContext.item("usertype") = EUSERTYPE.COUPON Then
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailAccessType) VALUES ('" & userContext.roomNo & "', '" & userContext.guestName & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', " & failaccestype & ") "

            ElseIf userContext.pmsType = PMSNAMES.OPERA And userContext.pmsVersion = "33" Then
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanId) VALUES ('" & userContext.roomNo & "', '" & userContext.guestName & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', " & userContext.item("vlanid") & ") "

            ElseIf UCase(VLANSetup) = "YES" Then
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailAccessType) VALUES ('" & userContext.roomNo & "', '" & userContext.guestName & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', " & failaccestype & ") "

            ElseIf userContext.pmsType = PMSNAMES.ADS And (userContext.pmsVersion = "1" Or userContext.pmsVersion = "2" Or userContext.pmsVersion = "3" Or userContext.pmsVersion = "4") Then

                Dim vlanid As String = "0"

                If userContext.selectedPlanId = "" Then userContext.selectedPlanId = -1



                Dim Arr() As String
                If userContext.item("nasid") <> Nothing Or userContext.item("nasid") <> "" Then
                    Arr = userContext.item("nasid").Split("-")
                    If Arr.Length = 2 Then
                        vlanid = Arr(1)
                    ElseIf Arr.Length = 1 Then
                        vlanid = Arr(0)
                    Else
                        vlanid = 0
                    End If
                End If


                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.item("mobno") & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', '" & vlanid & "') "

            ElseIf userContext.pmsType = PMSNAMES.UNKNOWN And (userContext.pmsVersion = "9" Or userContext.pmsVersion = "9.1") Then

                If userContext.selectedPlanId = "" Then userContext.selectedPlanId = -1

                Dim vlanid As String = "0"

                If userContext.item("vlanid") <> Nothing Or userContext.item("vlanid") <> "" Then
                    vlanid = userContext.item("vlanid")
                Else
                    vlanid = "0"
                End If

                If userContext.item("easylogin") = "" Or userContext.item("easylogin") = Nothing Then
                    SQL_query = "INSERT INTO LoginFails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', '" & vlanid & "') "
                Else
                    SQL_query = "INSERT INTO LoginFails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid, FailViaEasyLogin) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', '" & vlanid & "', '" & userContext.item("easylogin") & "') "
                End If
            ElseIf userContext.pmsType = PMSNAMES.UNKNOWN And (userContext.pmsVersion = "5.1" Or userContext.pmsVersion = "5.1.1" Or userContext.pmsVersion = "6.1") Then

                If userContext.selectedPlanId = "" Then userContext.selectedPlanId = -1

                Dim vlanid As String = "0"
                Dim Arr() As String
                If userContext.item("nasid") <> Nothing Or userContext.item("nasid") <> "" Then
                    Arr = userContext.item("nasid").Split("-")
                    If Arr.Length = 2 Then
                        vlanid = Arr(1)
                    ElseIf Arr.Length = 1 Then
                        vlanid = Arr(0)
                    ElseIf Arr.Length >= 3 Then
                        vlanid = userContext.item("nasid")
                    Else
                        vlanid = 0
                    End If

                End If

                Dim objSysConfig As New CSysConfig
                Dim IsEnableMobOSOrVer As String = Trim(objSysConfig.GetConfig("IsEnableMobOSOrVer"))

                If UCase(IsEnableMobOSOrVer) = "YES" Then
                    If userContext.item("ua") = "" Or userContext.item("ua") = Nothing Then
                        userContext.item("ua") = "NA"
                    End If
                    If userContext.item("mobos") = "" Or userContext.item("mobos") = Nothing Then
                        userContext.item("mobos") = "NA"
                    End If
                    If userContext.item("mobver") = "" Or userContext.item("mobver") = Nothing Then
                        userContext.item("mobver") = "NA"
                    End If


                    If userContext.item("easylogin") = "" Or userContext.item("easylogin") = Nothing Then
                        SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid, FailMobileOs, FailMobileOsVer, FailUserAgent) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', '" & vlanid & "', '" & userContext.item("mobos") & "', '" & userContext.item("mobver") & "', '" & userContext.item("ua") & "' ) "
                    Else
                        SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid, FailViaEasyLogin, FailMobileOs, FailMobileOsVer, FailUserAgent) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', '" & vlanid & "', '" & userContext.item("easylogin") & "', '" & userContext.item("mobos") & "', '" & userContext.item("mobver") & "', '" & userContext.item("ua") & "') "
                    End If
                Else
                    SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', '" & vlanid & "') "
                End If


            ElseIf userContext.pmsType = PMSNAMES.ADS And (userContext.pmsVersion = "6") Then

                Dim vlanid As String = "0"
                If userContext.item("vlanid") <> Nothing Or userContext.item("vlanid") <> "" Then
                    vlanid = userContext.item("vlanid")
                Else
                    vlanid = "0"
                End If

                If userContext.selectedPlanId = "" Then userContext.selectedPlanId = -1
                SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', '" & vlanid & "') "

            Else

                If userContext.selectedPlanId = "" Then userContext.selectedPlanId = -1

                Dim VlanId As String = userContext.vlanid
                If VlanId = "" Or VlanId = Nothing Then
                    VlanId = "0"
                End If

                Dim objSysConfig As New CSysConfig
                Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

                If UCase(IsMultiLan) = "YES" Then
                    Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")
                    userContext.item("logintime") = T_Date
                    SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & userContext.item("logintime") & "', '" & VlanId & "') "
                Else
                    SQL_query = "INSERT INTO Loginfails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & Now() & "', '" & VlanId & "') "
                End If


            End If

            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, "Failure Query:" & SQL_query)

        End Try

    End Sub

    Public Sub loginfail_MySql(ByRef userContext As UserContext, ByVal msg As String)
        Dim SQL_query As String
        Dim PmsName, PMSVersion, VLANSetup As String

        Try

            If msg <> "" Or msg <> Nothing Then
                msg = Mid(msg, 1, 150)
                msg = Replace(msg, "'", "''")
            End If

            Dim objDBase As DbaseService
            Dim guestName As String
            guestName = Replace(Mid(userContext.guestName, 1, 15), "'", "''")

            objDBase = DbaseService.getInstance

            Dim Curdate As DateTime = Now
            Dim T_Curdate As String = ""
            T_Curdate = Format(Curdate, "yyyy-MM-dd HH:mm:ss")


            Dim vlanid As String = "0"
            If userContext.pmsType = PMSNAMES.ADS And userContext.pmsVersion = "7" Then

                If userContext.item("vlanid") <> Nothing Or userContext.item("vlanid") <> "" Then
                    vlanid = userContext.item("vlanid")
                Else
                    vlanid = "0"
                End If
            Else
                vlanid = userContext.item("nasid")
            End If


            If userContext.item("ua") = "" Or userContext.item("ua") = Nothing Then
                userContext.item("ua") = "NA"
            End If
            If userContext.item("mobos") = "" Or userContext.item("mobos") = Nothing Then
                userContext.item("mobos") = "NA"
            End If
            If userContext.item("mobver") = "" Or userContext.item("mobver") = Nothing Then
                userContext.item("mobver") = "NA"
            End If


            If userContext.item("easylogin") = "" Or userContext.item("easylogin") = Nothing Then
                userContext.item("easylogin") = "0"
            End If

            If userContext.item("ua") <> "" Or userContext.item("ua") <> Nothing Then
                userContext.item("ua") = Mid(userContext.item("ua"), 1, 250)
            End If


            If userContext.selectedPlanId = "" Then userContext.selectedPlanId = -1
            SQL_query = "INSERT INTO LoginFails	(FailUserId, FailPassword, FailRegCode, FailMAC, FailUserType, FailPlanId, FailRemarks, FailTime, FailVlanid, FailViaEasyLogin, FailMobileOs, FailMobileOsVer, FailUserAgent) VALUES ('" & userContext.roomNo & "', '" & guestName & "', '" & userContext.regCode & "', '" & userContext.machineId & "', " & userContext.item("usertype") & " , " & userContext.selectedPlanId & ", '" & msg & "','" & T_Curdate & "', '" & vlanid & "', '" & userContext.item("easylogin") & "', '" & userContext.item("mobos") & "', '" & userContext.item("mobver") & "', '" & userContext.item("ua") & "') "

            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, "Failure Query:" & SQL_query)

        End Try

    End Sub

    Public Function GetLastPlanTime(ByVal Guestid As String, ByVal usertype As String) As Long
        Dim SQL_query As String
        Dim LoginPlanTime As Long
        Dim UsedTime As Long
        Dim RemainingTime As Long
        Dim LoginTime As Date
        Dim RefResultset As Odbc.OdbcDataReader
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "select LoginTime, LoginPlanTime from logdetails where loginbillid =(select max(billid) from bill where billgrcid = " & Guestid & "  and BillType = " & usertype & ") order by loginid desc"

        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            If Not IsDBNull(RefResultset("LoginTime")) Then
                LoginTime = RefResultset("LoginTime")
                LoginPlanTime = RefResultset("LoginPlanTime")

                UsedTime = DateDiff(DateInterval.Second, LoginTime, Now)
                RemainingTime = LoginPlanTime - UsedTime
            Else
                RemainingTime = 0
            End If
        End If
        Return RemainingTime
    End Function

    Public Function GetLastPlanTime_ADS(ByVal Guestid As String, ByVal MAC As String) As Long
        Dim SQL_query As String
        Dim LoginPlanTime As Long
        Dim UsedTime As Long
        Dim RemainingTime As Long
        Dim LoginTime As Date
        Dim RefResultset As Odbc.OdbcDataReader
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "select LoginTime, LoginPlanTime from logdetails where loginbillid =(select max(billid) from bill where billgrcid = " & Guestid & "  and BillMAC = '" & MAC & "') order by loginid asc"

        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            If Not IsDBNull(RefResultset("LoginTime")) Then
                LoginTime = RefResultset("LoginTime")
                LoginPlanTime = RefResultset("LoginPlanTime")

                UsedTime = DateDiff(DateInterval.Second, LoginTime, Now)
                RemainingTime = LoginPlanTime - UsedTime
            Else
                RemainingTime = 0
            End If
        End If
        Return RemainingTime
    End Function

    Public Function GetLastPlanTimeByMAC(ByVal MAC As String) As Long
        Dim SQL_query As String
        Dim LoginPlanTime As Long
        Dim UsedTime As Long
        Dim RemainingTime As Long
        Dim LoginTime As Date
        Dim RefResultset As Odbc.OdbcDataReader
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        SQL_query = "select LoginTime, LoginPlanTime from logdetails where loginmac='" & MAC & "' order by loginid desc"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            If Not IsDBNull(RefResultset("LoginTime")) Then
                LoginTime = RefResultset("LoginTime")
                LoginPlanTime = RefResultset("LoginPlanTime")

                UsedTime = DateDiff(DateInterval.Second, LoginTime, Now)
                RemainingTime = LoginPlanTime - UsedTime
            Else
                RemainingTime = 0
            End If
        End If
        Return RemainingTime
    End Function

    Public Function FindRamainingTime(ByVal Roomno As String, ByVal Regcode As String) As Long
        Dim SQL_query As String
        Dim LoginPlanTime As Long
        Dim UsedTime As Long
        Dim RemainingTime As Long
        Dim LoginTime, LogoutTime, Ctime, Etime As Date
        Dim I2CSec, CrO2Esec, RSec, UsageSec As Long
        Dim RefResultset As Odbc.OdbcDataReader
        Dim objDbase As DbaseService
        Ctime = Now
        objDbase = DbaseService.getInstance

        SQL_query = "select LoginTime, LoginPlanTime, LogoutTime, LoginExpTime from logdetails where loginbillid =(select max(billid) from bill where billgrcid =(select GuestId from Guest where GuestRoomNo = '" & Roomno & "' and GuestRegCode = '" & Regcode & "' and GuestStatus = 'A' order by GuestId desc)) order by loginid desc"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            If Not IsDBNull(RefResultset("LoginTime")) Then
                LoginTime = RefResultset("LoginTime")
                LoginPlanTime = RefResultset("LoginPlanTime")
                Etime = RefResultset("LoginExpTime")

                If Not IsDBNull(RefResultset("LogoutTime")) Then
                    LogoutTime = RefResultset("LogoutTime")
                Else
                    LogoutTime = #1/1/1970#
                End If

                If LogoutTime = #1/1/1970# Then
                    UsedTime = DateDiff(DateInterval.Second, LoginTime, Ctime)
                    RSec = LoginPlanTime - UsedTime
                Else
                    UsageSec = DateDiff(DateInterval.Second, LoginTime, LogoutTime)
                    CrO2Esec = DateDiff(DateInterval.Second, Ctime, Etime)
                    RSec = LoginPlanTime - UsageSec
                    If RSec > CrO2Esec Then RSec = CrO2Esec
                End If
                If RSec < 0 Then Return 0
                Return RSec
            Else
                RSec = 0
            End If
        End If
        Return RSec
    End Function

    Public Function ElinaGetLoginId(ByVal grcid As Long) As Long
        Dim loginid As String
        Dim SQL_query As String

        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader


        objDbase = DbaseService.getInstance

        SQL_query = "select loginid from logdetails where loginbillid =(select max(billid) from bill where billgrcid = " & grcid & ") order by loginid desc"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            loginid = RefResultset("loginid")
            RefResultset.Close()
            Return loginid
        Else
            RefResultset.Close()
            Return 0
        End If
    End Function

    Public Function IsBulkCoupon(ByVal AccessCode As String) As Boolean

        Dim SQL_query As String = ""

        Try

            Dim IsBulkCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "select * from coupons where CouponUserId = '" & AccessCode & "' and CouponType = 1"
            IsBulkCount = objDbase.scalarquery(SQL_query)

            If IsBulkCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-IsBulkCoupon", ex)
            Return False
        End Try

    End Function

    Public Function MACBasedRT_AccessCode(ByVal AccessCode As String, ByVal MAC As String) As Boolean

        Dim SQL_query As String = ""

        Try

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) WHERE (Bill.BillType = 1)  AND (Coupons.CouponUserId = '" & AccessCode & "') AND (LogDetails.LoginMAC = '" & MAC & "') and DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-MACBasedRT_AccessCode", ex)
            Return False
        End Try

    End Function

    Public Function MACBasedRT(ByVal RN As String, ByVal LN As String, ByVal MAC As String) As Boolean

        Dim SQL_query As String = ""

        Try

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0 OR Bill.BillType = 4 OR Bill.BillType = 30) AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (LogDetails.LoginMAC = '" & MAC & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-MACBasedRT", ex)
            Return False
        End Try

    End Function

    Public Function MACBasedRT_APIAuth(ByVal RN As String, ByVal LN As String, ByVal MAC As String) As Boolean

        Dim SQL_query As String = ""

        Try

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0 OR Bill.BillType = 4 OR Bill.BillType = 30) AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (LogDetails.LoginMAC = '" & MAC & "') AND (Guest.GuestCFA0 = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-MACBasedRT", ex)
            Return False
        End Try

    End Function

    Public Function MACBasedRT_FIAS(ByVal RN As String, ByVal LN As String, ByVal MAC As String) As Boolean

        Dim SQL_query As String = ""

        Try

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0 OR Bill.BillType = 4 OR Bill.BillType = 30) AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (LogDetails.LoginMAC = '" & MAC & "') AND (Guest.GuestRoomNo = '" & RN & "') AND (Guest.GuestStatus = 'A')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-MACBasedRT_FIAS", ex)
            Return False
        End Try

    End Function


    Public Function MACBasedRT_FIAS_DOB(ByVal RN As String, ByVal LN As String, ByVal MAC As String, ByVal DOB As String) As Boolean

        Dim SQL_query As String = ""

        Try

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (GuestCFA0 ='" & DOB & "') AND (LogDetails.LoginMAC = '" & MAC & "') AND (Guest.GuestRoomNo = '" & RN & "') AND (Guest.GuestStatus = 'A')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If
        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-MACBasedRT_FIAS_DOB", ex)
            Return False
        End Try

    End Function

    Public Function MACBasedRT_RN_RegCode(ByVal RN As String, ByVal Regcode As String, ByVal MAC As String) As Boolean

        Dim SQL_query As String = ""

        Try
            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Guest.GuestRegCode = '" & Regcode & "') AND (LogDetails.LoginMAC = '" & MAC & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If
        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-MACBasedRT_RN_RegCode", ex)
            Return False
        End Try

    End Function


    Public Function MACBasedRT_LN_RegCode(ByVal LN As String, ByVal Regcode As String, ByVal MAC As String) As Boolean

        Dim SQL_query As String = ""

        Try
            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Guest.GuestRegCode = '" & Regcode & "') AND (LogDetails.LoginMAC = '" & MAC & "') AND (Guest.GuestName = '" & LN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If
        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-MACBasedRT_LN_RegCode", ex)
            Return False
        End Try

    End Function

    Public Function MACBasedRT_PatialName(ByVal RN As String, ByVal LN As String, ByVal MAC As String) As Boolean

        Dim SQL_query As String
        Dim MACBasedRTCount As Integer
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = " & PMSBill.PATIENT & ") AND (Guest.GuestName like '" & LN & "' OR Guest.GuestName like '% " & LN & "' OR Guest.GuestName like '% " & LN & " %' OR Guest.GuestName like '% " & LN & "%' OR Guest.GuestName like '" & LN & " %') AND (LogDetails.LoginMAC = '" & MAC & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
        MACBasedRTCount = objDbase.scalarquery(SQL_query)

        If MACBasedRTCount = 0 Then
            Return False
        Else
            Return True
        End If

    End Function


    Public Function FindLoginMACCount(ByVal MAC As String, ByVal billid As String) As String

        Dim SQL_query, MACCount As String

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        SQL_query = "select LoginMacCount from logdetails where LoginBillId= " & billid & " and LoginMAC= '" & MAC & "'"
        MACCount = objDbase.scalarquery(SQL_query)
        If MACCount = Nothing Then
            Return "1"
        Else
            Return MACCount
        End If

    End Function

    Public Function FetchRTForGuest(ByVal GuestId As String) As Long

        Dim SQL_query As String
        Dim RT As Long

        If GuestId = "" Then Return 0

        Try
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            If GuestId <> "" Then
                SQL_query = "SELECT  max(loginplantime) FROM logdetails WHERE loginbillid = (SELECT MAX(billid) FROM bill WHERE billgrcid =" & GuestId & ")"
                RT = objDbase.scalarquery(SQL_query)
                Return RT
            Else
                Return 0
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-FetchRTForGuest", ex)
            Return 0
        End Try

    End Function

    Public Function IsFreeAccessOver(ByVal RN As String, ByVal LN As String, ByVal FreePlanId As String) As Boolean

        Dim SQL_query As String
        Dim MACBasedRTCount As Integer
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (BillPlanId = '" & FreePlanId & "') AND (Guest.GuestName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
        MACBasedRTCount = objDbase.scalarquery(SQL_query)

        If MACBasedRTCount = 0 Then
            Return True
        Else
            Return False
        End If

    End Function

    Public Function IsPCRRMember(ByVal RN As String, ByVal LN As String) As Boolean

        Dim SQL_query As String
        Dim RecCount As Integer

        Try
            Dim objDbase As DbaseService

            objDbase = DbaseService.getInstance
            Dim Guestname As String = Replace(LN, "'", "''")

            SQL_query = "SELECT COUNT(*) from GUEST WHERE guestroomno = '" & RN & "' AND guestname='" & Guestname & "' AND GuestCFA0 <> ''"
            RecCount = objDbase.scalarquery(SQL_query)

            If RecCount = 1 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Return False
        End Try

    End Function

    Public Function IsNonPCRRMember(ByVal RN As String, ByVal LN As String) As Boolean

        Dim SQL_query As String
        Dim RecCount As Integer

        Try
            Dim objDbase As DbaseService

            objDbase = DbaseService.getInstance
            Dim Guestname As String = Replace(LN, "'", "''")

            SQL_query = "SELECT COUNT(*) from GUEST WHERE guestroomno = '" & RN & "' AND guestname='" & Guestname & "' AND  GuestCFA1 <> ''"
            RecCount = objDbase.scalarquery(SQL_query)

            If RecCount = 1 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Return False
        End Try

    End Function

    Public Function AddDeviceDetails(ByVal GuestID As String, ByVal MACAddr As String, ByVal Log As String) As Boolean


        Dim SQL_query As String
        Try
            Dim RecCount As Integer = 0

            Dim objDBase As DbaseService

            objDBase = DbaseService.getInstance

            SQL_query = "SELECT COUNT(*) from devicedetails WHERE GuestId = '" & GuestID & "' AND MacAddress = '" & MACAddr & "' "
            RecCount = objDBase.scalarquery(SQL_query)

            If RecCount = 0 Then
                SQL_query = "insert into devicedetails (GuestId, MacAddress, CreatedOn) values ('" & GuestID & "', '" & MACAddr & "', GETDATE())"
                objDBase.insertUpdateDelete(SQL_query)
            End If


        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(Log, "AddDeviceDetails" & SQL_query)
        End Try

    End Function

    Public Function DeleteDeviceDetails(ByVal GuestID As String, ByVal MACAddr As String, ByVal Log As String) As Boolean


        Dim SQL_query As String
        Try

            Dim objDBase As DbaseService

            objDBase = DbaseService.getInstance

            SQL_query = "insert into devicedetails (GuestId, MacAddress, CreatedOn) values ('" & GuestID & "', '" & MACAddr & "', GETDATE())"
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(Log, "AddDeviceDetails" & SQL_query)
        End Try

    End Function
    Public Function ElinaGetUsername()
        Dim usercharacter, newusername As String
        Dim j As Integer
        For j = 1 To 3
            Randomize()
            usercharacter = Chr(Int((25 * Rnd())) + 97)
            newusername = newusername & usercharacter
        Next
        ElinaGetUsername = newusername
    End Function

    Public Function FindLoginBy(ByVal RN As String, ByVal LN As String) As Integer

        Dim ds As DataSet
        Dim objDBase As DbaseService
        Dim SQL_query As String
        Dim LoginBy As Integer = 0

        If LN <> Nothing Then
            LN = Replace(Mid(LN, 1, 15), "'", "''")  '---- Only for database operation
        End If

        Try


            objDBase = DbaseService.getInstance
            SQL_query = "select guestname, guestfirstname from guest where guestroomno='" & RN & "' and (guestname='" & LN & "' OR guestfirstname='" & LN & "')"

            ds = objDBase.DsWithoutUpdate(SQL_query)

            If ds.Tables(0).Rows.Count > 0 Then
                Dim LastName As String = ds.Tables(0).Rows(0).Item("guestname")
                Dim FirstName As String = ""

                If IsDBNull(ds.Tables(0).Rows(0).Item("guestfirstname")) Then
                    FirstName = ""
                Else
                    FirstName = ds.Tables(0).Rows(0).Item("guestfirstname")
                End If

                LN = Mid(LN, 1, 15)
                LastName = Mid(LastName, 1, 15)
                FirstName = Mid(FirstName, 1, 15)

                If UCase(LN) = UCase(FirstName) Then
                    Return 1
                ElseIf UCase(LN) = UCase(LastName) Then
                    Return 2
                Else
                    Return 0
                End If

            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, "FindLoginBy" & SQL_query)
            Throw ex
        End Try

    End Function

    Public Function WithoutCookiesGetCredential(ByRef userCntxt As UserContext, ByRef userCred As UserCredential, ByVal Mac As String) As UserContext

        Dim SQL_query, Roomno, lastname As String
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, UsedTime, RemainingTime, LoginPlanTime As Long
        Dim ds As DataSet
        Dim objDBase As DbaseService
        Dim NowDateTime As DateTime
        NowDateTime = Now
        Dim indx As Integer
        Dim type, getplanid As String


        objDBase = DbaseService.getInstance
        SQL_query = "select * from guest where guestid =(select BillGrcid from bill where billtype = 0 and billid =(select loginbillid from logdetails where loginid =(select MAX(LoginId) from logdetails where loginmac= '" & Mac & "' and LoginExpTime >'" & NowDateTime & "')))"

        ds = objDBase.DsWithoutUpdate(SQL_query)

        If ds.Tables(0).Rows.Count > 0 Then
            userCred.usrId = ds.Tables(0).Rows(0).Item("GuestRoomNo")
            userCred.passwd = ds.Tables(0).Rows(0).Item("GuestName")

            objDBase = DbaseService.getInstance

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " &
                           "WHERE (Guest.GuestRoomNo = '" & userCred.usrId & "' AND Guest.GuestName = '" & userCred.passwd & "' AND LogDetails.LoginExpTime >'" & Ctime & "') ORDER BY  LogDetails.LoginId DESC"

            ds = objDBase.DsWithoutUpdate(SQL_query)

            If ds.Tables(0).Rows.Count > 0 Then
                userCntxt.item("grcid") = ds.Tables(0).Rows(0).Item("GuestId")
                userCntxt.item("guestName") = ds.Tables(0).Rows(0).Item("GuestName")
                userCntxt.item("planid") = ds.Tables(0).Rows(0).Item("BillPlanId")
                userCntxt.item("logintime") = ds.Tables(0).Rows(0).Item("LoginTime")
                userCntxt.item("usertype") = ds.Tables(0).Rows(0).Item("BillType")

                '-------- START Find the Remaining time -----------
                Itime = ds.Tables(0).Rows(0).Item("LoginTime")
                Etime = ds.Tables(0).Rows(0).Item("LoginExpTime")
                Accesstime = ds.Tables(0).Rows(0).Item("LoginPlanTime")

                UsedTime = DateDiff(DateInterval.Second, Itime, Now)
                RemainingTime = Accesstime - UsedTime

                userCntxt.item("remainingtime") = RemainingTime
                '-------- END Find the Remaining time -----------
            Else
                userCntxt.item("remainingtime") = 0
            End If
        Else
            userCntxt.item("remainingtime") = 0
        End If

        Return userCntxt
    End Function
    Public Function CreateSecureUserName(ByVal GrcId As String, ByVal SecureUN As String, ByVal SecurePwd As String, ByVal FN As String) As Boolean

        Dim SQL_query As String
        Dim objDbase As DbaseService

        Dim EncryPwd, EnctyUN As String

        Try

            SecureUN = UCase(SecureUN)
            objDbase = DbaseService.getInstance

            SQL_query = "Select count(*) from GuestAddSecuity where SecureGuestId = " & GrcId & ""
            Dim RecCnt As Integer = objDbase.scalarquery(SQL_query)

            If RecCnt = 0 Then


                Dim commonFun As PMSCommonFun
                commonFun = PMSCommonFun.getInstance
                EnctyUN = commonFun.EncrptQueryString_StringURL(SecureUN)
                EncryPwd = commonFun.EncrptQueryString_StringURL(SecurePwd)

                SQL_query = "INSERT into GuestAddSecuity (SecureGuestId, SecureUserName, SecurePassword,  Securefirstname, SecureCreatedDate) Values (" & GrcId & " , '" & EnctyUN & "', '" & EncryPwd & "', '" & FN & "', '" & Now() & "')"
                objDbase.insertUpdateDelete(SQL_query)
            Else

                SQL_query = "UPDATE GuestAddSecuity SET SecureUserName ='" & EnctyUN & "', SecurePassword = '" & EncryPwd & "', Securefirstname = '" & FN & "', SecureCreatedDate = '" & Now() & "' WHERE SecureGuestId = " & GrcId & ""
                objDbase.insertUpdateDelete(SQL_query)
            End If

            Return True
        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-Secure", ex)
            Return False
        End Try

    End Function

    Public Function CreateSecurePassword(ByVal GrcId As String, ByVal PasswordNew As String) As Boolean

        Dim SQL_query As String
        Dim objDbase As DbaseService

        Dim EncryPwd As String

        Try

            PasswordNew = UCase(PasswordNew)

            objDbase = DbaseService.getInstance

            SQL_query = "Select count(*) from Passwordchange where PasswordGrcid = " & GrcId & " and passwordNew <> ''"
            Dim RecCnt As Integer = objDbase.scalarquery(SQL_query)

            If RecCnt = 0 Then

                SQL_query = "Select count(*) from Passwordchange where PasswordGrcid = " & GrcId & ""
                Dim T_RecCnt As Integer = objDbase.scalarquery(SQL_query)

                If T_RecCnt = 0 Then
                    Dim commonFun As PMSCommonFun
                    commonFun = PMSCommonFun.getInstance
                    EncryPwd = commonFun.EncrptQueryString_StringURL(PasswordNew)

                    SQL_query = "INSERT into Passwordchange (PasswordGrcid, PasswordNew, PasswordCreatedOn) Values (" & GrcId & " , '" & EncryPwd & "', '" & Now() & "')"
                    objDbase.insertUpdateDelete(SQL_query)

                    SQL_query = "UPDATE Guest SET GuestCFA0 = '" & EncryPwd & "' WHERE GuestId = " & GrcId & ""
                    objDbase.insertUpdateDelete(SQL_query)
                Else
                    Dim commonFun As PMSCommonFun
                    commonFun = PMSCommonFun.getInstance
                    EncryPwd = commonFun.EncrptQueryString_StringURL(PasswordNew)

                    SQL_query = "Update Passwordchange set PasswordNew='" & EncryPwd & "', PasswordCreatedOn = '" & Now() & "' where PasswordGrcid = " & GrcId & ""
                    objDbase.insertUpdateDelete(SQL_query)

                    SQL_query = "UPDATE Guest SET GuestCFA0 = '" & EncryPwd & "' WHERE GuestId = " & GrcId & ""
                    objDbase.insertUpdateDelete(SQL_query)
                End If



            Else
                Return False
                'SQL_query = "UPDATE GuestAddSecuity SET SecureUserName ='" & EnctyUN & "', SecurePassword = '" & EncryPwd & "', Securefirstname = '" & FN & "', SecureCreatedDate = '" & Now() & "' WHERE SecureGuestId = " & GrcId & ""
                'objDbase.insertUpdateDelete(SQL_query)
            End If

            Return True

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-CreateSecurePassword", ex)
            Return False
        End Try

    End Function

    Public Function CreateSecurePassword_RNLN(ByVal RN As String, ByVal LN As String, ByVal PasswordNew As String) As Boolean

        Dim SQL_query As String
        Dim objDbase As DbaseService

        Dim EncryPwd As String

        Try

            PasswordNew = UCase(PasswordNew)

            objDbase = DbaseService.getInstance

            LN = Replace(LN, "'", "''") '---- Only for database operation

            SQL_query = "SELECT max(guestid) from guest where (guestroomno = '" & RN & "') AND (GuestName = '" & LN & "' OR GuestFirstName = '" & LN & "')"
            Dim Grcid As Integer = objDbase.scalarquery(SQL_query)

            SQL_query = ""

            SQL_query = "Select count(*) from Passwordchange where PasswordGrcid = " & Grcid & " and passwordNew <> ''"
            Dim RecCnt As Integer = objDbase.scalarquery(SQL_query)

            If RecCnt = 0 Then

                SQL_query = ""
                SQL_query = "Select count(*) from Passwordchange where PasswordGrcid = " & Grcid & ""
                Dim T_RecCnt As Integer = objDbase.scalarquery(SQL_query)

                If T_RecCnt = 0 Then
                    Dim commonFun As PMSCommonFun
                    commonFun = PMSCommonFun.getInstance
                    EncryPwd = commonFun.EncrptQueryString_StringURL(PasswordNew)

                    SQL_query = "INSERT into Passwordchange (PasswordGrcid, PasswordNew, PasswordCreatedOn) Values (" & Grcid & " , '" & EncryPwd & "', '" & Now() & "')"
                    objDbase.insertUpdateDelete(SQL_query)

                Else
                    Dim commonFun As PMSCommonFun
                    commonFun = PMSCommonFun.getInstance
                    EncryPwd = commonFun.EncrptQueryString_StringURL(PasswordNew)

                    SQL_query = "Update Passwordchange set PasswordNew='" & EncryPwd & "', PasswordCreatedOn = '" & Now() & "' where PasswordGrcid = " & Grcid & ""
                    objDbase.insertUpdateDelete(SQL_query)

                End If

            Else
                Return False
            End If

            Return True

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-CreateSecurePassword", ex)
            Return False
        End Try

    End Function


    Public Function CreateSecurePassword_RN_RegCode(ByVal RN As String, ByVal Reg As String, ByVal PasswordNew As String) As Boolean

        Dim SQL_query As String
        Dim objDbase As DbaseService

        Dim EncryPwd As String

        Try

            PasswordNew = UCase(PasswordNew)

            objDbase = DbaseService.getInstance


            SQL_query = "SELECT max(guestid) from guest where (guestroomno = '" & RN & "') AND (GuestRegCode= '" & Reg & "')"
            Dim Grcid As Integer = objDbase.scalarquery(SQL_query)

            SQL_query = ""

            SQL_query = "Select count(*) from Passwordchange where PasswordGrcid = " & Grcid & " and passwordNew <> ''"
            Dim RecCnt As Integer = objDbase.scalarquery(SQL_query)

            If RecCnt = 0 Then

                SQL_query = ""
                SQL_query = "Select count(*) from Passwordchange where PasswordGrcid = " & Grcid & ""
                Dim T_RecCnt As Integer = objDbase.scalarquery(SQL_query)

                If T_RecCnt = 0 Then
                    Dim commonFun As PMSCommonFun
                    commonFun = PMSCommonFun.getInstance
                    EncryPwd = commonFun.EncrptQueryString_StringURL(PasswordNew)

                    SQL_query = "INSERT into Passwordchange (PasswordGrcid, PasswordNew, PasswordCreatedOn) Values (" & Grcid & " , '" & EncryPwd & "', '" & Now() & "')"
                    objDbase.insertUpdateDelete(SQL_query)

                Else
                    Dim commonFun As PMSCommonFun
                    commonFun = PMSCommonFun.getInstance
                    EncryPwd = commonFun.EncrptQueryString_StringURL(PasswordNew)

                    SQL_query = "Update Passwordchange set PasswordNew='" & EncryPwd & "', PasswordCreatedOn = '" & Now() & "' where PasswordGrcid = " & Grcid & ""
                    objDbase.insertUpdateDelete(SQL_query)

                End If

            Else
                Return False
            End If

            Return True

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-CreateSecurePassword", ex)
            Return False
        End Try

    End Function

    Public Function IsAvilSecurePassword(ByVal GrcId As String) As Boolean

        Dim SQL_query As String
        Dim objDbase As DbaseService

        Try
            objDbase = DbaseService.getInstance

            SQL_query = "Select count(*) from Passwordchange where PasswordGrcid = " & GrcId & " and passwordNew <> ''"
            Dim RecCnt As Integer = objDbase.scalarquery(SQL_query)

            If RecCnt = 0 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-CreateSecurePassword", ex)
            objlog.write2LogFile("Ex-CreateSecurePassword", "Query -- " & SQL_query)
            Return False
        End Try

    End Function

    Public Function IsRegisteredUser(ByVal RN As String, ByVal LN As String) As Boolean

        Dim SQL_query As String
        Dim GuestId As String
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim IsRegister As Integer

        Dim Sec_Guestname As String

        LN = UCase(LN)
        Dim commonFun As PMSCommonFun
        commonFun = PMSCommonFun.getInstance
        Sec_Guestname = commonFun.EncrptQueryString_StringURL(LN)

        Try
            SQL_query = "select count(*) from Passwordchange where passwordGrcId = (SELECT max(guestid) from guest where GuestCFA0 = '" & Sec_Guestname & "' AND GuestRoomNo = '" & RN & "') and passwordNew <> ''"
            IsRegister = objDbase.scalarquery(SQL_query)
            If IsRegister = 1 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-IsRegisteredUser", ex)
            Return False
        End Try

    End Function

    Public Function IsRegisteredUser_RNLN(ByVal RN As String, ByVal LN As String) As Boolean

        Dim SQL_query As String
        Dim GuestId As String
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim IsRegister As Integer


        Try
            SQL_query = "select count(*) from Passwordchange where passwordGrcId = (SELECT max(guestid) from guest where guestroomno = '" & RN & "' AND guestname = '" & LN & "') and passwordNew <> ''"
            IsRegister = objDbase.scalarquery(SQL_query)
            If IsRegister = 1 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-IsRegisteredUser_RNLN", ex)
            Return False
        End Try

    End Function

    Public Function IsRegisteredUser_RN_RegCode(ByVal RN As String, ByVal regcode As String) As Boolean

        Dim SQL_query As String
        Dim GuestId As String
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim IsRegister As Integer


        Try
            SQL_query = "select count(*) from Passwordchange where passwordGrcId = (SELECT max(guestid) from guest where guestroomno = '" & RN & "' AND guestRegCode = '" & regcode & "') and passwordNew <> ''"
            IsRegister = objDbase.scalarquery(SQL_query)
            If IsRegister = 1 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-IsRegisteredUser_RN_RegCode", ex)
            Return False
        End Try

    End Function

    Public Function CheckSecurePassword(ByVal GuestId As String, ByVal SecurePassword As String) As Boolean

        Dim SQL_query As String

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim IsRegister As Integer

        Dim Sec_Guestname As String

        SecurePassword = UCase(SecurePassword)
        Dim commonFun As PMSCommonFun
        commonFun = PMSCommonFun.getInstance
        Sec_Guestname = commonFun.EncrptQueryString_StringURL(SecurePassword)

        Try
            SQL_query = "select count(*) from Passwordchange where passwordGrcId = '" & GuestId & "' and passwordNew = '" & Sec_Guestname & "'"
            IsRegister = objDbase.scalarquery(SQL_query)
            If IsRegister = 1 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-CheckSecurePassword_RNLN", ex)
            Return False
        End Try

    End Function

    Public Function CheckSecurePassword_RNLN(ByVal RN As String, ByVal LN As String, ByVal SecurePassword As String) As Boolean

        Dim SQL_query As String

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim IsRegister As Integer

        Dim Sec_Guestname As String

        SecurePassword = UCase(SecurePassword)
        Dim commonFun As PMSCommonFun
        commonFun = PMSCommonFun.getInstance
        Sec_Guestname = commonFun.EncrptQueryString_StringURL(SecurePassword)

        Try
            SQL_query = "select count(*) from Passwordchange where passwordGrcId = (SELECT max(guestid) from guest where guestroomno = '" & RN & "' AND guestname = '" & LN & "') and passwordNew = '" & Sec_Guestname & "'"
            IsRegister = objDbase.scalarquery(SQL_query)
            If IsRegister = 1 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-CheckSecurePassword_RNLN", ex)
            Return False
        End Try

    End Function

    Public Function IsRegisteredUser_RNLN_FIAS(ByVal RN As String, ByVal LN As String) As Boolean

        Dim SQL_query As String
        Dim GuestId As String
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim IsRegister As Integer


        Try
            SQL_query = "select count(*) from Passwordchange where passwordGrcId = (SELECT max(guestid) from guest where (guestroomno = '" & RN & "') AND (GuestName = '" & LN & "' OR GuestFirstName = '" & LN & "') and gueststatus='A') and passwordNew <> ''"
            IsRegister = objDbase.scalarquery(SQL_query)
            If IsRegister = 1 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-IsRegisteredUser_RNLN_FIAS", ex)
            Return False
        End Try

    End Function

    Public Function FetchLNInGuest(ByVal RN As String, ByVal LN As String) As String

        Dim SQL_query As String
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim Ds As DataSet
        Dim Sec_Guestname As String

        LN = UCase(LN)
        Dim commonFun As PMSCommonFun
        commonFun = PMSCommonFun.getInstance
        Sec_Guestname = commonFun.EncrptQueryString_StringURL(LN)

        Try

            SQL_query = "SELECT Guestname from guest where GuestCFA0 = '" & Sec_Guestname & "' AND GuestRoomNo = '" & RN & "'"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then
                FetchLNInGuest = Ds.Tables(0).Rows(0).Item("Guestname")
            Else
                FetchLNInGuest = "NA"
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-FetchLNInGuest", ex)
            Return False
        End Try

    End Function

    Public Function IsAvilSecurePwd(ByVal GrcId As String) As Boolean
        Dim SQL_query As String
        Dim objDbase As DbaseService

        Try

            objDbase = DbaseService.getInstance

            SQL_query = "Select count(*) from GuestAddSecuity where SecureGuestId = " & GrcId & ""
            Dim RecCnt As Integer = objDbase.scalarquery(SQL_query)
            If RecCnt = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-Secure", ex)
            Return False
        End Try

    End Function

    Public Function FindDeviceCnt_Upgrade(ByVal MAC As String) As Integer
        Dim SQL_query As String
        Dim objDbase As DbaseService

        Try

            objDbase = DbaseService.getInstance

            SQL_query = "SELECT * FROM logdetails WHERE loginmac='" & MAC & "' AND loginmaccount = 1 AND loginbillid = (select max(loginbillid) from logdetails where loginmac='" & MAC & "')"

            Dim RecCnt As Integer = objDbase.scalarquery(SQL_query)
            If RecCnt = 0 Then
                Return 0
            Else
                Return 1
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-FindDeviceCnt_Upgrade", ex)
            Return False
        End Try

    End Function

    Public Function CheckSecurePassword(ByVal SecureUN As String, ByVal SecurePwd As String, ByVal SecureGrcId As String)
        Dim SQL_query As String
        Dim objDbase As DbaseService

        Try
            SecureUN = UCase(SecureUN)

            Dim EncryPwd, EnctyUN As String
            Dim commonFun As PMSCommonFun
            commonFun = PMSCommonFun.getInstance
            EnctyUN = commonFun.EncrptQueryString_StringURL(SecureUN)
            EncryPwd = commonFun.EncrptQueryString_StringURL(SecurePwd)

            objDbase = DbaseService.getInstance

            SQL_query = "SELECT COUNT(*) FROM GuestAddSecuity WHERE SecureGuestId=" & SecureGrcId & " AND secureusername='" & EnctyUN & "' AND securepassword='" & EncryPwd & "'"
            Dim RecCnt As Integer = objDbase.scalarquery(SQL_query)
            If RecCnt = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-Secure", ex)
            Return False
        End Try
    End Function

    'Public Function DisplayMACAddress(ByVal GrcID As String) As DataSet
    '    Dim ds As DataSet
    '    Dim SQL_query As String
    '    Dim objDbase As DbaseService

    '    Try

    '        objDbase = DbaseService.getInstance
    '        'SQL_query = "SELECT distinct(LoginMAC), LoginMAC FROM logdetails WHERE len(LoginMAC)<=12 AND loginbillid = (SELECT MAX(billid) FROM bill WHERE billgrcid=" & GrcID & ")"
    '        SQL_query = "SELECT LoginMAC, CASE(LoginDeviceType) WHEN 1 THEN 'Laptop' ELSE 'Handheld Device' END AS DeviceType, CONVERT(VARCHAR(24),max(logintime)) as LoginTime FROM logdetails WHERE len(LoginMAC)<=12 AND loginbillid = (SELECT MAX(billid) FROM bill WHERE billgrcid=" & GrcID & ") group by LoginMAC, LoginDeviceType"

    '        ds = objDbase.DsWithoutUpdate(SQL_query)
    '        Return ds

    '    Catch ex As Exception
    '        Dim objlog As LoggerService
    '        objlog = LoggerService.gtInstance
    '        objlog.writeExceptionLogFile("Ex-Secure", ex)
    '    End Try
    'End Function

    Public Function DisplayMACAddress(ByVal GrcID As String) As DataSet
        Dim ds As DataSet
        Dim SQL_query As String
        Dim objDbase As DbaseService

        Try

            objDbase = DbaseService.getInstance
            'SQL_query = "SELECT distinct(LoginMAC), LoginMAC FROM logdetails WHERE len(LoginMAC)<=12 AND loginbillid = (SELECT MAX(billid) FROM bill WHERE billgrcid=" & GrcID & ")"
            SQL_query = "SELECT LoginMAC ,LoginMobOS, CASE(LoginDeviceType) WHEN 1 THEN 'Laptop' ELSE 'Handheld Device' END AS DeviceType, CONVERT(VARCHAR(24),max(logintime)) as LoginTime FROM logdetails WHERE len(LoginMAC)<=12 AND loginbillid = (SELECT MAX(billid) FROM bill WHERE billgrcid=" & GrcID & ") group by LoginMAC, LoginDeviceType, LoginMobOS"

            ds = objDbase.DsWithoutUpdate(SQL_query)
            Return ds

        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-Secure", ex)
        End Try
    End Function

    Public Function UpdateDeleteStatus(ByVal MAC As String)
        Dim SQL_query As String
        Dim loginid As String
        Dim objDBase As DbaseService
        Dim ObjElog As LoggerService
        Dim errInfo As String
        Dim ds As DataSet

        Try

            objDBase = DbaseService.getInstance

            SQL_query = "select LoginId from logdetails where LoginMAC='" & MAC & "'"
            ds = objDBase.DsWithoutUpdate(SQL_query)
            'If Refresultset.HasRows Then
            '    loginid = Refresultset("loginid")
            '    If loginid <> "" Then
            '        UpdateMACAddress(MAC, loginid)
            '        Return True
            '    Else
            '        Return False
            '    End If
            'End If

            '--------------- Update all records for the particular MAC address
            Dim indx As Integer
            For indx = 0 To ds.Tables(0).Rows.Count - 1
                loginid = ds.Tables(0).Rows(indx).Item("loginid")
                If loginid <> "" Then
                    UpdateMACAddress(MAC, loginid)
                End If
            Next


        Catch ex As Exception

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Ex-UpdateDeleteStatus", Now.ToString() & "-- Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Ex-UpdateDeleteStatus", ex)
        End Try

    End Function


    Public Function WithoutCookiesGetCredential(ByVal Mac As String) As UserCredential

        Dim SQL_query As String
        Dim RefResultset As Odbc.OdbcDataReader
        Dim objDBase As DbaseService
        Dim usrcrd As UserCredential
        Dim Ctime As DateTime
        Ctime = Now

        objDBase = DbaseService.getInstance
        SQL_query = "select * from guest where guestid =(select BillGrcid from bill where billtype = 0 and billid =(select loginbillid from logdetails where loginid =(select MAX(LoginId) from logdetails where loginmac= '" & Mac & "' and LoginExpTime > '" & Ctime & "')))"

        RefResultset = objDBase.querySelect(SQL_query)

        If RefResultset.Read = True Then
            usrcrd.usrId = RefResultset("GuestRoomNo")
            usrcrd.passwd = RefResultset("GuestName")
            RefResultset.Close()
        Else
            RefResultset.Close()
            usrcrd.usrId = ""
            usrcrd.passwd = ""
        End If
        Return usrcrd

    End Function
    ''' <summary>
    ''' Check Elina Username password already added in ElinaUser
    ''' </summary>
    ''' <param name="UserId"></param>
    ''' <param name="Password"></param>
    ''' <returns>Not Avil as FALSE</returns>
    ''' <remarks>Avil as TRUE</remarks>
    Public Function IsExistElinaUser(ByVal UserId As String, ByVal Password As String) As Boolean
        Dim SQL_query As String = ""
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim RecordCnt As Integer = 0
        SQL_query = "Select count(*) as elinacount from ElinaUser where ElinaUserName= '" & UserId & "' and ElinaPassword = '" & Password & "'"
        RecordCnt = objDbase.scalarquery(SQL_query)

        If RecordCnt = 0 Then
            Return False
        Else
            Return True
        End If

    End Function

    Public Function GenTransId(ByVal TRoomNumber As String, ByVal TLastname As String) As Integer

        Dim ObjElog As LoggerService
        Dim SQL_query As String = ""
        Dim TTime As Date = Now()
        Dim TransId As String
        Dim Tid As Integer

        Dim DBLastname As String = TLastname.Trim()
        If DBLastname <> Nothing Then
            DBLastname = DBLastname.Replace("'", "''")
        End If

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Try
            SQL_query = "INSERT INTO Transactions (TRoomno,TLastname,TTime) VALUES ('" & TRoomNumber & "','" & DBLastname & "','" & TTime & "')"
            objDbase.insertUpdateDelete(SQL_query)

            SQL_query = "Select max(TId) from Transactions where TRoomno = '" & TRoomNumber & "' and TLastname ='" & DBLastname & "' and TTime = '" & TTime & "'"
            TransId = Convert.ToString(objDbase.scalarquery(SQL_query))
            If TransId.Length > 4 Then
                Tid = Convert.ToInt32(TransId.Substring(TransId.Length - 4, 4))
            Else
                Tid = Convert.ToInt32(TransId)
            End If
            Return Tid
        Catch ex As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("TransError", Now.ToString() & "-- Transactions Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("TransError", ex)
            Return -1
        End Try

    End Function

    Public Function AddFeedback(ByVal UserContxt As UserContext)

        Dim SQL_query As String
        Dim objDbase As DbaseService
        Dim DBLastname As String
        If UserContxt.guestName <> Nothing Then
            DBLastname = UserContxt.guestName.Replace("'", "''")
        End If
        Dim FBDate As Date = Now()
        Try
            objDbase = DbaseService.getInstance

            SQL_query = "Insert into Feedback(Mac, Username, Password, InetService, Vpn, Suggestion, FBDate) values('" & UserContxt.machineId & "','" & UserContxt.roomNo & "','" & DBLastname & "','" & UserContxt.item("inetservice") & "','" & UserContxt.item("vpn") & "','" & UserContxt.item("suggestion") & "','" & FBDate & "')"
            objDbase.insertUpdateDelete(SQL_query)
        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-Secure", ex)
        End Try

    End Function

    Public Function AddFeedback_Taj(ByVal UserContxt As UserContext)

        Dim SQL_query As String
        Dim objDbase As DbaseService
        Dim DBLastname As String

        Dim FBDate As Date = Now()
        Try
            objDbase = DbaseService.getInstance

            SQL_query = "Insert into Feedback(FBGuestId, FBMACAddress, FBInetService, FBVpn, FBSuggestion, FBCreatedDate) values('" & UserContxt.item("grcid") & "', '" & UserContxt.machineId & "','" & UserContxt.item("inetservice") & "','" & UserContxt.item("vpn") & "','" & UserContxt.item("suggestion") & "','" & FBDate & "')"
            objDbase.insertUpdateDelete(SQL_query)
        Catch ex As Exception
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.writeExceptionLogFile("Ex-Secure", ex)
        End Try

    End Function

    Public Function IsAvilFreePlan(ByVal LN As String, ByVal RN As String, ByVal FreePlan As String) As Boolean

        Dim SQL_query As String = ""
        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim RecordCnt As Integer = 0
            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND Bill.BillPlanId = " & FreePlan & " AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"

            RecordCnt = objDbase.scalarquery(SQL_query)

            If RecordCnt = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-IsAvilFreePlan", Now.ToString() & "-- Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-IsAvilFreePlan", ex)
            Exit Function
        End Try

    End Function

    Public Function IsAvilFreePlan_RegCode(ByVal RegCode As String, ByVal RN As String, ByVal FreePlan As String) As Boolean

        Dim SQL_query As String = ""
        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim RecordCnt As Integer = 0
            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND Bill.BillPlanId = " & FreePlan & " AND (Guest.GuestRegCode = '" & RegCode & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"

            RecordCnt = objDbase.scalarquery(SQL_query)

            If RecordCnt = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-IsAvilFreePlan", Now.ToString() & "-- Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-IsAvilFreePlan", ex)
            Exit Function
        End Try

    End Function

    Public Function AddDevAvilinPremiumPlan(ByVal LN As String, ByVal RN As String, ByVal FreePlan As String, ByVal PremiumPlanId As String) As Integer
        Dim SQL_query As String = ""

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim PremiumDevUsedCnt As Integer = 0
            Dim ExtraDevCnt As Integer = 0
            Dim PremiumTotCnt As Integer = 0
            ' SQL_query = "SELECT SUM(LoginMACCount) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
            'SQL_query = "Select (SELECT TotalConcurDevice from plans where planid = " & PremiumPlanId & ") - (SELECT SUM(LoginMACCount) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()) as extradev from plans"

            'SQL_query = "Select (SELECT TotalConcurDevice from plans where planid = " & PremiumPlanId & ") -  (SELECT SUM(LoginMACCount) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN  Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() AND LogDetails.LoginTime > = (select max(billtime) from bill where billgrcid = (select guestid from guest where (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) and (Bill.BillPlanId <> " & FreePlan & ") and Bill.BillType = 0))as extradev"

            SQL_query = "Select (SELECT TotalConcurDevice from plans where planid = " & PremiumPlanId & ") -  (SELECT SUM(LoginMACCount) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN  Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() AND LogDetails.LoginTime > = (select max(billtime) from bill where billgrcid = (select max(guestid) from guest where (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) and (Bill.BillPlanId <> " & FreePlan & ") and Bill.BillType = 0))as extradev"

            ExtraDevCnt = objDbase.scalarquery(SQL_query)


            'SQL_query = "SELECT TotalConcurDevice from plans where planid = " & PremiumPlanId
            'PremiumTotCnt = objDbase.scalarquery(SQL_query)

            'ExtraDevCnt = PremiumTotCnt - PremiumDevUsedCnt

            If ExtraDevCnt > 0 Then
                Return ExtraDevCnt
            Else
                Return 0
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-AddDevAvilinPremiumPlan", Now.ToString() & "-- IsAlreadyUpgrade Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-AddDevAvilinPremiumPlan", ex)
            Exit Function
        End Try

    End Function


    Public Function AddDevAvilinPremiumPlan_DiffPayPlan(ByVal LN As String, ByVal RN As String, ByVal FreePlan As String, ByVal PremiumPlanId As String) As Integer


        Dim SQL_query As String = ""

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim GetPremiumPlanId As Integer = 0
            Dim PremiumDevUsedCnt As Integer = 0
            Dim ExtraDevCnt As Integer = 0
            Dim PremiumTotCnt As Integer = 0
            ' SQL_query = "SELECT SUM(LoginMACCount) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
            'SQL_query = "Select (SELECT TotalConcurDevice from plans where planid = " & PremiumPlanId & ") - (SELECT SUM(LoginMACCount) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()) as extradev from plans"

            'SQL_query = "SELECT max(billplanid) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN  Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() AND LogDetails.LoginTime > = (select max(billtime) from bill where billgrcid = (select guestid from guest where (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) and (Bill.BillPlanId <> " & FreePlan & ") and Bill.BillType = 0)"
            SQL_query = "SELECT max(billplanid) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN  Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() AND LogDetails.LoginTime > = (select max(billtime) from bill where billgrcid = (select max(guestid) from guest where (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) and (Bill.BillPlanId <> " & FreePlan & ") and Bill.BillType = 0)"

            GetPremiumPlanId = objDbase.scalarquery(SQL_query)

            SQL_query = ""

            SQL_query = "Select (SELECT TotalConcurDevice from plans where planid = " & GetPremiumPlanId & ") -  (SELECT SUM(LoginMACCount) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN  Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() AND LogDetails.LoginTime > = (select max(billtime) from bill where billgrcid = (select max(guestid) from guest where (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) and (Bill.BillPlanId <> " & FreePlan & ") and Bill.BillType = 0))as extradev"


            ExtraDevCnt = objDbase.scalarquery(SQL_query)


            'SQL_query = "SELECT TotalConcurDevice from plans where planid = " & PremiumPlanId
            'PremiumTotCnt = objDbase.scalarquery(SQL_query)

            'ExtraDevCnt = PremiumTotCnt - PremiumDevUsedCnt

            If ExtraDevCnt > 0 Then
                Return ExtraDevCnt
            Else
                Return 0
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-DiffPayPlan", Now.ToString() & "--  Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-DiffPayPlan", ex)
            Exit Function
        End Try

    End Function


    Public Function AddDevAvilinPremiumPlan_DiffPayPlan_RegCode(ByVal RegCode As String, ByVal RN As String, ByVal FreePlan As String) As Integer


        Dim SQL_query As String = ""

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim GetPremiumPlanId As Integer = 0
            Dim PremiumDevUsedCnt As Integer = 0
            Dim ExtraDevCnt As Integer = 0
            Dim PremiumTotCnt As Integer = 0

            SQL_query = "SELECT max(billplanid) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN  Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestRegCode = '" & RegCode & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() AND LogDetails.LoginTime > = (select max(billtime) from bill where billgrcid = (select max(guestid) from guest where (Guest.GuestRegCode = '" & RegCode & "') AND (Guest.GuestRoomNo = '" & RN & "')) and (Bill.BillPlanId <> " & FreePlan & ") and Bill.BillType = 0)"

            GetPremiumPlanId = objDbase.scalarquery(SQL_query)

            SQL_query = ""

            SQL_query = "Select (SELECT TotalConcurDevice from plans where planid = " & GetPremiumPlanId & ") -  (SELECT SUM(LoginMACCount) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN  Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & FreePlan & ") AND (Guest.GuestRegCode = '" & RegCode & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() AND LogDetails.LoginTime > = (select max(billtime) from bill where billgrcid = (select max(guestid) from guest where (Guest.GuestRegCode = '" & RegCode & "') AND (Guest.GuestRoomNo = '" & RN & "')) and (Bill.BillPlanId <> " & FreePlan & ") and Bill.BillType = 0))as extradev"

            ExtraDevCnt = objDbase.scalarquery(SQL_query)


            If ExtraDevCnt > 0 Then
                Return ExtraDevCnt
            Else
                Return 0
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Excep-DiffPayPlan", Now.ToString() & "--  Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Excep-DiffPayPlan", ex)
            Exit Function
        End Try

    End Function
    Public Function DeviceAvilInFreePlan(ByVal LN As String, ByVal RN As String, ByVal FreePlan As String, ByVal PremiumPlanId As String) As Integer
        Dim SQL_query As String = ""
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim PremiumDevUsedCnt As Integer = 0
        Dim ExtraDevCnt As Integer = 0
        Dim PremiumTotCnt As Integer = 0

        SQL_query = "Select (SELECT TotalConcurDevice from plans where planid = " & FreePlan & ") - (SELECT SUM(LoginMACCount) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Bill.BillPlanId <> " & PremiumPlanId & ") AND (Guest.GuestName = '" & LN & "' OR Guest.GuestFirstName = '" & LN & "') AND (Guest.GuestRoomNo = '" & RN & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()) as extradev from plans"
        ExtraDevCnt = objDbase.scalarquery(SQL_query)


        If ExtraDevCnt > 0 Then
            Return ExtraDevCnt
        Else
            Return 0
        End If

    End Function

    Private Function CalTax(ByVal PAmount As Double, ByVal TaxinPercentage As Double) As Double
        Return (PAmount * TaxinPercentage / 100)
    End Function

    Private Function FormatAmount(ByVal Amount As Double) As String
        Return CStr(FormatNumber(Amount, 2, , , TriState.False))
    End Function

    ''' <summary>
    ''' Get the Error Message from the "ErrorCode" Table 
    ''' </summary>
    ''' <param name="Variable">ErrorId</param>
    ''' <returns>ErrorMessage</returns>
    ''' <remarks>0</remarks>
    Public Function GetErrorDesc(ByVal Variable As String) As String

        Dim SQL_query As String = ""
        Try

            Dim Ds As DataSet
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance


            SQL_query = "SELECT ErrorMessage From ErrorCode WHERE ErrorCode = '" & Variable & "'"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then
                GetErrorDesc = Ds.Tables(0).Rows(0).Item("ErrorMessage")
            Else
                GetErrorDesc = "0"
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("GetErrorEx", ex)

            ObjElog.write2LogFile("GetErrorDesc", SQL_query)
            GetErrorDesc = "0"
        End Try

    End Function

    ''' <summary>
    ''' Get the LoginSessionid  
    ''' </summary>
    ''' <param name="RN">Room Number</param>
    ''' <param name="RegCode">Reg.Code</param>
    ''' <returns>LoginSessionId</returns>
    ''' <remarks></remarks>
    Public Function FetchLoginSessionId(ByVal MAC As String) As String

        Try

            Dim Ds As DataSet
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim SQL_query As String
            SQL_query = "Select LoginSessionId from logdetails where LoginMAC = '" & MAC & "' order by loginid desc"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then
                FetchLoginSessionId = Ds.Tables(0).Rows(0).Item("LoginSessionId")
            Else
                FetchLoginSessionId = "NA"
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("FetchLoginSessionId-Ex", ex)
            FetchLoginSessionId = "NA"
        End Try

    End Function

    ''' <summary>
    ''' Get the LoginSessionid  
    ''' </summary>
    ''' <param name="RN">Room Number</param>
    ''' <param name="RegCode">Reg.Code</param>
    ''' <returns>LoginSessionId</returns>
    ''' <remarks></remarks>
    Public Function FetchRadiusUserName(ByVal RN As String, ByVal RegCode As String) As String


        Try

            Dim Ds As DataSet
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim SQL_query As String
            SQL_query = "select RadiusUserName from guest INNER JOIN radiususerlist on guest.guestid = radiususerlist.RadiusGuestid WHERE GuestRegCode='" & RegCode & "' AND guestroomno='" & RN & "' order by radiususerid desc"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then
                FetchRadiusUserName = Ds.Tables(0).Rows(0).Item("RadiusUserName")

            Else
                FetchRadiusUserName = "NA"

            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("FetchRadiusUserList-Ex", ex)
            FetchRadiusUserName = "NA"
        End Try

    End Function


    ''' <summary>
    ''' Get the LoginSessionid  
    ''' </summary>
    ''' <param name="RN">Room Number</param>
    ''' <param name="RegCode">Reg.Code</param>
    ''' <returns>LoginSessionId</returns>
    ''' <remarks></remarks>
    Public Function FetchLoginMAC(ByVal RN As String, ByVal RegCode As String) As DataSet

        Dim Ds As DataSet
        Try


            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Dim SQL_query As String
            SQL_query = "Select distinct(LoginMAC) from LogDetails where LoginBillId = (SELECT max(BillId)  from bill  where BillGrCId = (select GuestId from guest WHERE GuestRegCode='" & RegCode & "' AND guestroomno='" & RN & "' and gueststatus='A')) and LoginExpTime > '" & Now & "'"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            Return Ds

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("FetchLoginMAC-Ex", ex)
            Return Ds
        End Try

    End Function

    ''' <summary>
    ''' Check logout option for show the LOGOUT link in post login page
    ''' </summary>
    ''' <param name="PlanId"> Plan Id</param>
    ''' <returns>TRUE</returns>
    ''' <remarks>FALSE</remarks>
    Public Function IsAvilLogoutOption(ByVal PlanId As String) As Boolean

        Try

            Dim Ds As DataSet
            Dim PlanDuration, PlanValidity As Long

            Dim SQL_query As String = "SELECT PlanDuration, PlanValidity FROM plans WHERE planid = '" & PlanId & "'"

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then

                PlanDuration = Ds.Tables(0).Rows(0).Item("PlanDuration")
                PlanValidity = Ds.Tables(0).Rows(0).Item("PlanValidity")

                If PlanValidity > PlanDuration Then
                    Return True
                Else
                    Return False
                End If
            Else
                Return False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("IsAvilLogoutOption", ex)
            Return False
        End Try


    End Function

    ''' <summary>
    ''' Insert the data's in "MailAlert" table, Windows service will send the mail's
    ''' </summary>
    ''' <param name="FromAddr">From Mail Id</param>
    ''' <param name="ToAddr">To Mail Id</param>
    ''' <param name="CcAddr">CC Mail Id</param>
    ''' <param name="BCcAddr">BCC Mail Id</param>
    ''' <param name="Subject">Mail Subject</param>
    ''' <param name="Body">Mail Body</param>

    Public Sub MailAlertViaService(ByVal FromAddr As String,
                                   ByVal ToAddr As String,
                                   ByVal CcAddr As String,
                                   ByVal BCcAddr As String,
                                   ByVal Subject As String,
                                   ByVal Body As String)
        Dim SQL_query As String
        Dim objDBase As DbaseService

        Body = Replace(Body, "'", "''")

        Try
            objDBase = DbaseService.getInstance
            SQL_query = "INSERT INTO MailAlerts	(FromAddr, " &
                                                " toAddress, " &
                                                " ccAddress, " &
                                                " bccAddress, " &
                                                " msgSubject, " &
                                                " msgBody, " &
                                                " alertCreatedOn) " &
                                            "VALUES " &
                                               "('" & FromAddr & "', " &
                                               "'" & ToAddr & "', " &
                                               "'" & CcAddr & "', " &
                                               "'" & BCcAddr & "', " &
                                               "'" & Subject & "', " &
                                               "'" & Body & "', " &
                                               " GETDATE())"
            objDBase.insertUpdateDelete(SQL_query)
        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("EX-MailAlert", SQL_query)
            ObjElog.writeExceptionLogFile("EX-MailAlert", ex)
        End Try

    End Sub

    Public Sub DeleteLogdetails(ByVal loginid As String)
        Dim SQL_query As String
        Dim objDBase As DbaseService

        SQL_query = "delete from logdetails where loginid = " & loginid
        objDBase = DbaseService.getInstance
        objDBase.insertUpdateDelete(SQL_query)

    End Sub

    ' This function used for every login Free Access Guest or not for show the alert message
    Public Function IsFreeAccessLogin(ByVal GuestId As String) As Boolean


        Dim SQL_query As String
        Try

            Dim BillAmount As Integer
            Dim objDBase As DbaseService = DbaseService.getInstance
            Dim RefResultset As Odbc.OdbcDataReader

            SQL_query = "select billamount from bill where billgrcid =" & GuestId & " order by billid desc"
            BillAmount = objDBase.scalarquery(SQL_query)

            If BillAmount = 0 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", "Query: " & SQL_query)
            ObjElog.writeExceptionLogFile("Error", ex)
            Return False
        End Try
    End Function
    Public Function GetBandwidth(ByVal CompanyCode As String) As String
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim Bandwidth As String

        Try


            sql_query = "select DiscountBandwidth from Discount where DiscountCompanycode = '" & CompanyCode & "'"
            Ds = objDbase.DsWithoutUpdate(sql_query)
            If Ds.Tables(0).Rows.Count > 0 Then

                Bandwidth = Ds.Tables(0).Rows(0).Item("DiscountBandwidth")
                Return Bandwidth
            Else
                Bandwidth = "NA"
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GetBandwidth", ex)
            Exit Function
        End Try

    End Function

    Public Sub UpdateBulkCouponCred(ByVal UName As String, ByVal Pwd As String, ByVal Couponid As String)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim CouponType As String

        Try

            sql_query = "UPDATE coupons SET CouponUserId = '" & UName & "', CouponPassword = '" & Pwd & "' WHERE Couponid='" & Couponid & "' AND coupontype = 1"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-ChangeBulkCouponCred", ex)
            Exit Sub
        End Try

    End Sub

    Public Sub UpdateNormalCouponCred(ByVal UName As String, ByVal Pwd As String, ByVal Couponid As String)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim CouponType As String

        Try

            sql_query = "UPDATE coupons SET CouponUserId = '" & UName & "', CouponPassword = '" & Pwd & "' WHERE Couponid='" & Couponid & "' AND coupontype = 0"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-ChangeBulkCouponCred", ex)
            Exit Sub
        End Try

    End Sub

    Public Function IsCouponAvil(ByVal UName As String, ByVal Pwd As String) As Boolean
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim CouponType As String

        Try

            sql_query = "Select count(*) from Coupons where CouponUserId = '" & UName & "' And CouponPassword = '" & Pwd & "'"
            Dim RecCount As Integer = objDbase.scalarquery(sql_query)

            If RecCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-IsBulkCouponAvil", ex)
            Return True
        End Try

    End Function


    Public Function CheckRTAvilOrNot(ByVal UserId As String, ByVal password As String) As Boolean

        Dim SQL_query As String

        Try

            If password = "" Or password = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) WHERE ((Bill.BillType = 1) AND (Coupons.CouponUserId = '" & UserId & "') AND (CouponPassword = '" & password & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"

            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot", SQL_query)
            Exit Function
        End Try

    End Function

    Public Function CheckRTAvilOrNot_MySql(ByVal UserId As String, ByVal password As String) As Boolean

        Dim SQL_query As String

        Try

            If password = "" Or password = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) WHERE ((Bill.BillType = 1) AND (Coupons.CouponUserId = '" & UserId & "') AND (CouponPassword = '" & password & "')) AND date_add(logintime, INTERVAL loginplantime SECOND) > SYSDATE()"

            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot", SQL_query)
            Exit Function
        End Try

    End Function


    Public Function CheckRTAvilOrNot_RN(ByVal UserId As String, ByVal password As String) As Boolean

        Dim SQL_query As String

        Try

            If password = "" Or password = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            '  SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) WHERE ((Bill.BillType = 1) AND (Coupons.CouponUserId = '" & UserId & "') AND (CouponPassword = '" & password & "')) AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE (Bill.BillType = 31) AND (Guest.GuestCFA0 = '" & UserId & "') AND (Guest.GuestCFA1 = '" & password & "') AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"


            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot", SQL_query)
            Exit Function
        End Try

    End Function


    Public Function CheckRTAvilOrNot_RN_MySql(ByVal UserId As String, ByVal password As String) As Boolean

        Dim SQL_query As String

        Try

            If password = "" Or password = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId WHERE (LogDetails.LoginType = 31) AND (Guest.guestcfa0 = '" & UserId & "') AND (Guest.guestcfa1 = '" & password & "') AND date_add(logintime, INTERVAL loginplantime SECOND) > SYSDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot_RN_MySql", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot_RN_MySql", SQL_query)
            Exit Function
        End Try

    End Function


    Public Function CheckRTAvilOrNot_MAC_MySql(ByVal MAC As String) As Boolean

        Dim SQL_query As String

        Try

            If MAC = "" Or MAC = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId WHERE (LogDetails.LoginMAC = '" & MAC & "') AND date_add(logintime, INTERVAL loginplantime SECOND) > SYSDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot_MAC_MySql", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot_MAC_MySql", SQL_query)
            Exit Function
        End Try

    End Function



    Public Function CheckRTAvilOrNot_MAC_SQL_Coupon(ByVal MAC As String) As Boolean

        Dim SQL_query As String

        Try

            If MAC = "" Or MAC = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT Count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " &
               "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (LogDetails.LoginMAC = '" & MAC & "') AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE())"


            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot_MAC_SQL_Coupon", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot_MAC_SQL_Coupon", SQL_query)
            Exit Function
        End Try

    End Function


    Public Function CheckRTAvilOrNot_MAC_SQL_Room(ByVal MAC As String) As Boolean

        Dim SQL_query As String

        Try

            If MAC = "" Or MAC = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT Count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " &
               "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (LogDetails.LoginMAC = '" & MAC & "') AND (Guest.GuestStatus = 'A') AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE())"


            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot_MAC_SQL_Room", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot_MAC_SQL_Room", SQL_query)
            Exit Function
        End Try

    End Function

    Public Function FetchPayPlan(ByVal MAC As String) As String

        Dim SQL_query As String

        Try

            If MAC = "" Or MAC = Nothing Then
                Return False
            End If

            Dim Planid As String
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT (select BillPlanId from Bill where billid = loginbillid) as planid FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId WHERE (LogDetails.LoginMAC = '" & MAC & "') AND date_add(logintime, INTERVAL loginplantime SECOND) > SYSDATE() order by loginid desc"
            Planid = objDbase.scalarquery(SQL_query)

            Return Planid

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-FetchPayPlan", ex)
            logger.write2LogFile("Ex-FetchPayPlan", SQL_query)
            Exit Function
        End Try

    End Function


    Public Function FetchLoginCred(ByVal MAC As String) As DataSet

        Dim SQL_query As String
        Dim Ds As DataSet

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT GuestCFA0, GuestCFA1, LogoutTime FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId WHERE (LogDetails.LoginMAC = '" & MAC & "') AND date_add(logintime, INTERVAL loginplantime SECOND) > SYSDATE() order by loginid desc"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            Return Ds

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("FetchLoginMAC-Ex", ex)
            ObjElog.write2LogFile("FetchLoginMAC-Ex", SQL_query)
            Return Ds
        End Try

    End Function


    Public Function FetchLoginCred_Coupon_SQL(ByVal MAC As String) As DataSet

        Dim SQL_query As String
        Dim Ds As DataSet

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT CouponUserId, CouponPassword, BillPlanId FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " &
               "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (LogDetails.LoginMAC = '" & MAC & "')) ORDER BY  LogDetails.LoginId DESC"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            Return Ds

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-FetchLoginCred_Coupon", ex)
            ObjElog.write2LogFile("Ex-FetchLoginCred_Coupon", SQL_query)
            Return Ds
        End Try

    End Function

    Public Function FetchLoginCred_Room_SQL(ByVal MAC As String) As DataSet

        Dim SQL_query As String
        Dim Ds As DataSet

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT GuestRoomNo, GuestName, BillPlanId FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.GuestId = Bill.BillGrCId) " &
               "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (LogDetails.LoginMAC = '" & MAC & "')) ORDER BY  LogDetails.LoginId DESC"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            Return Ds

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-FetchLoginCred_Room_SQL", ex)
            ObjElog.write2LogFile("Ex-FetchLoginCred_Room_SQL", SQL_query)
            Return Ds
        End Try

    End Function


    Public Function FetchLoginCred_SQL(ByVal MAC As String) As DataSet

        Dim SQL_query As String
        Dim Ds As DataSet

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT GuestCFA0, GuestCFA1, LogoutTime FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId WHERE (LogDetails.LoginMAC = '" & MAC & "') AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE() order by loginid desc"

            Ds = objDbase.DsWithoutUpdate(SQL_query)

            Return Ds

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("FetchLoginMAC-Ex", ex)
            ObjElog.write2LogFile("FetchLoginMAC-Ex", SQL_query)
            Return Ds
        End Try

    End Function

    Public Function CheckRTAvilOrNot_RN_IsPay(ByVal UserId As String, ByVal password As String) As Boolean

        Dim SQL_query As String

        Try

            ' Dim objSysConfig As New CSysConfig
            ' Dim P_Planid As String = objSysConfig.GetConfig("PaymentGwPayPlanid")

            Dim indx As Integer
            Dim P_Planid As String
            Dim DsPlans As DataSet
            Dim objPlan As New CPlan
            DsPlans = objPlan.getAllPlans(PLANTYPES.ROOM, PLANSTATUS.ACTIVEONLY)

            For indx = 0 To DsPlans.Tables(0).Rows.Count - 1
                If indx = 0 Then
                    P_Planid = DsPlans.Tables(0).Rows(indx).Item("PlanId")
                Else
                    P_Planid = P_Planid & "," & DsPlans.Tables(0).Rows(indx).Item("PlanId")
                End If

            Next


            Dim PayPlanid As String = ""

            PayPlanid = FormatBillPayPlanId(P_Planid) '

            If password = "" Or password = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE (Bill.BillType = 31) AND (" & PayPlanid & ") AND (Guest.GuestCFA0 = '" & UserId & "') AND (Guest.GuestCFA1 = '" & password & "') AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot", SQL_query)
            Exit Function
        End Try

    End Function

    Public Function CheckRTAvilOrNot_RN_IsPay_MySql(ByVal UserId As String, ByVal password As String) As Boolean

        Dim SQL_query As String

        Try

            ' Dim objSysConfig As New CSysConfig
            ' Dim P_Planid As String = objSysConfig.GetConfig("PaymentGwPayPlanid")

            Dim Curdate As DateTime = Now
            Dim T_CurDate As String = ""
            T_CurDate = Format(Curdate, "yyyy-MM-dd HH:mm:ss")

            Dim indx As Integer
            Dim P_Planid As String
            Dim DsPlans As DataSet
            Dim objPlan As New CPlan
            DsPlans = objPlan.getAllPlans(PLANTYPES.ROOM, PLANSTATUS.ACTIVEONLY)

            For indx = 0 To DsPlans.Tables(0).Rows.Count - 1
                If indx = 0 Then
                    P_Planid = DsPlans.Tables(0).Rows(indx).Item("PlanId")
                Else
                    P_Planid = P_Planid & "," & DsPlans.Tables(0).Rows(indx).Item("PlanId")
                End If

            Next


            Dim PayPlanid As String = ""

            PayPlanid = FormatBillPayPlanId(P_Planid) '

            If password = "" Or password = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            ' SQL_query = "SELECT count(*) FROM Guest INNER JOIN LogDetails ON Guest.Guestid = LogDetails.LoginGrcId WHERE (LogDetails.LoginType = 31) AND (" & PayPlanid & ") AND (Guest.GuestCFA0 = '" & UserId & "') AND (Guest.GuestCFA1 = '" & password & "') AND date_add(logintime, INTERVAL loginplantime SECOND) > SYSDATE()"
            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) WHERE (Bill.BillType = 31) AND (" & PayPlanid & ") AND (Guest.GuestCFA0 = '" & UserId & "') AND (Guest.GuestCFA1 = '" & password & "') AND date_add(logintime, INTERVAL loginplantime SECOND) > SYSDATE()"
            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot_RN_IsPay", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot_RN_IsPay", SQL_query)
            Exit Function
        End Try

    End Function

    Private Function FormatBillPayPlanId(ByVal CompPlanid As String) As String

        Dim PlanCnt As Integer
        Dim StrPlanId As String
        Dim PlanArr() As String

        PlanArr = CompPlanid.Split(",")
        For PlanCnt = 0 To PlanArr.Length - 1
            If PlanCnt = PlanArr.Length - 1 Then
                StrPlanId = StrPlanId & " Bill.BillPlanId = " & PlanArr(PlanCnt)
            Else
                StrPlanId = StrPlanId & " Bill.BillPlanId = " & PlanArr(PlanCnt) & " OR"
            End If
        Next
        Return StrPlanId

    End Function

    Public Function BelAPI_CheckRTAvilOrNot(ByVal UserId As String, ByVal password As String) As Boolean

        Dim SQL_query As String

        Try

            If password = "" Or password = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) WHERE ((Bill.BillType = 1) AND (Coupons.CouponUserId = '" & UserId & "') AND (CouponPassword = '" & password & "')) AND LogDetails.logintime >= DateAdd(n, -5, GETDATE())"

            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-BelAPI_CheckRTAvilOrNot", ex)
            logger.write2LogFile("Ex-BelAPI_CheckRTAvilOrNot", SQL_query)
            Exit Function
        End Try

    End Function

    Public Function BelAPI_CheckRTAvilOrNot_APPS(ByVal UserId As String, ByVal password As String) As Boolean

        Dim SQL_query As String

        Try

            If password = "" Or password = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.GuestId = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Guest.GuestCFA0 = '" & UserId & "') AND (Guest.GuestCFA1 = '" & password & "')) AND LogDetails.logintime >= DateAdd(n, -5, GETDATE())"

            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-BelAPI_CheckRTAvilOrNot", ex)
            logger.write2LogFile("Ex-BelAPI_CheckRTAvilOrNot", SQL_query)
            Exit Function
        End Try

    End Function


    Public Function BelAPI_CheckRTAvilOrNot_APPS_MySql(ByVal UserId As String, ByVal password As String) As Boolean

        Dim SQL_query As String

        Try

            If password = "" Or password = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.GuestId = Bill.BillGrCId) WHERE ((Bill.BillType = 0) AND (Guest.GuestCFA0 = '" & UserId & "') AND (Guest.GuestCFA1 = '" & password & "')) AND LogDetails.logintime >= DATE_ADD(sysdate(),INTERVAL -5 MINUTE)"

            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-BelAPI_CheckRTAvilOrNot", ex)
            logger.write2LogFile("Ex-BelAPI_CheckRTAvilOrNot", SQL_query)
            Exit Function
        End Try

    End Function

    Public Function GuestInfo(ByVal MobileNo As String, ByVal EmailId As String, ByVal DOB As String, ByVal Gender As String) As Boolean

        Dim SQL_query As String
        Dim objDBase As DbaseService


        Try
            objDBase = DbaseService.getInstance
            SQL_query = "INSERT INTO GuestInfo	(GuestMobileNo, " &
                                                " GuestEmailId, " &
                                                " GuestDOB, " &
                                                " GuestGender) " &
                                            "VALUES " &
                                               "('" & MobileNo & "', " &
                                               "'" & EmailId & "', " &
                                               "'" & DOB & "', " &
                                               "'" & Gender & "')"
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("EX-GuestInfo", SQL_query)
            ObjElog.writeExceptionLogFile("EX-GuestInfo", ex)
        End Try

    End Function

    Public Function GuestInfo_LN_EMail(ByVal MobileNo As String, ByVal EmailId As String, ByVal Guestname As String) As Boolean

        Dim SQL_query As String
        Dim objDBase As DbaseService


        Try
            objDBase = DbaseService.getInstance
            SQL_query = "INSERT INTO GuestInfo (GuestMobileNo, " &
                                                " GuestEmailId, " &
                                                " GuestLoginDate, " &
                                                " GuestName) " &
                                            "VALUES " &
                                               "('" & MobileNo & "', " &
                                               "'" & EmailId & "', " &
                                               "'" & Now() & "', " &
                                               "'" & Guestname & "')"
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("EX-GuestInfo_LN_EMail", SQL_query)
            ObjElog.writeExceptionLogFile("EX-GuestInfo_LN_EMail", ex)
        End Try

    End Function

    Public Function GuestInfo_MySql(ByVal MobileNo As String, ByVal EmailId As String, ByVal DOB As String, ByVal Gender As String, ByVal NasId As String) As Boolean

        Dim SQL_query As String
        Dim objDBase As DbaseService

        Dim CurrentDate As DateTime = Now()
        Dim T_CurrentDate As String = ""
        T_CurrentDate = Format(CurrentDate, "yyyy-MM-dd HH:mm:ss")

        Try
            objDBase = DbaseService.getInstance
            SQL_query = "INSERT INTO GuestInfo	(GuestMobileNo, " &
                                                " GuestEmailId, " &
                                                " GuestDOB, " &
                                                " GuestLoginDate, " &
                                                " GuestNasId, " &
                                                " GuestGender) " &
                                            "VALUES " &
                                               "('" & MobileNo & "', " &
                                               "'" & EmailId & "', " &
                                               "'" & DOB & "', " &
                                               "'" & T_CurrentDate & "', " &
                                               "'" & NasId & "', " &
                                               "'" & Gender & "')"
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("EX-GuestInfo", SQL_query)
            ObjElog.writeExceptionLogFile("EX-GuestInfo", ex)
        End Try

    End Function

    Public Function GuestInfo_Invoice(ByVal MobileNo As String, ByVal EmailId As String, ByVal DOB As String, ByVal Gender As String, ByVal InvoiceNo As String, ByVal Couponid As String) As Boolean

        Dim SQL_query As String
        Dim objDBase As DbaseService


        Try
            objDBase = DbaseService.getInstance
            SQL_query = "INSERT INTO GuestInfo	(GuestMobileNo, " &
                                                " GuestEmailId, " &
                                                " GuestDOB, " &
                                                " GuestInvoice, " &
                                                " GuestLoginDate, " &
                                                " GuestCouponId, " &
                                                " GuestGender) " &
                                            "VALUES " &
                                               "('" & MobileNo & "', " &
                                               "'" & EmailId & "', " &
                                               "'" & DOB & "', " &
                                               "'" & InvoiceNo & "', " &
                                               "'" & Now() & "', " &
                                               "'" & Couponid & "', " &
                                               "'" & Gender & "')"
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("EX-GuestInfo", SQL_query)
            ObjElog.writeExceptionLogFile("EX-GuestInfo", ex)
        End Try

    End Function


    Public Function GuestInfo_Invoice_MySql(ByVal MobileNo As String, ByVal EmailId As String, ByVal DOB As String, ByVal Gender As String, ByVal InvoiceNo As String, ByVal Couponid As String, ByVal NasId As String) As Boolean

        Dim SQL_query As String
        Dim objDBase As DbaseService

        Dim CurrentDate As DateTime = Now()
        Dim T_CurrentDate As String = ""
        T_CurrentDate = Format(CurrentDate, "yyyy-MM-dd HH:mm:ss")

        Try
            objDBase = DbaseService.getInstance
            SQL_query = "INSERT INTO GuestInfo	(GuestMobileNo, " &
                                                " GuestEmailId, " &
                                                " GuestDOB, " &
                                                " GuestInvoice, " &
                                                " GuestLoginDate, " &
                                                " GuestCouponId, " &
                                                " GuestNasId, " &
                                                " GuestGender) " &
                                            "VALUES " &
                                               "('" & MobileNo & "', " &
                                               "'" & EmailId & "', " &
                                               "'" & DOB & "', " &
                                               "'" & InvoiceNo & "', " &
                                               "'" & T_CurrentDate & "', " &
                                               "'" & Couponid & "', " &
                                               "'" & NasId & "', " &
                                               "'" & Gender & "')"
            objDBase.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("EX-GuestInfo", SQL_query)
            ObjElog.writeExceptionLogFile("EX-GuestInfo", ex)
        End Try

    End Function
    Private Sub AddPostLoginWatch(ByVal MAC As String, ByVal LoginTime As Date, ByVal ExpTime As Date, ByVal RN As String, ByVal LN As String)

        Dim SQL_query As String
        Dim objDBase As DbaseService
        Dim ObjElog As LoggerService
        Try
            objDBase = DbaseService.getInstance
            SQL_query = "SELECT COUNT(*) FROM users WHERE MAC = '" & MAC & "'"
            Dim RecCount As Integer = objDBase.scalarquery(SQL_query)

            If RecCount = 0 Then


                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(RN, Now() & " -- MAC added in Users Table, MAC :" & MAC & vbCrLf)

                SQL_query = "INSERT INTO users (MAC, LoginTime, LoginExpTime, RoomNo, GuestName) VALUES ('" & MAC & "', '" & LoginTime & "', '" & ExpTime & "', '" & RN & "', '" & LN & "')"
                objDBase.insertUpdateDelete(SQL_query)
            End If


        Catch ex As Exception

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("EX-AddPostLoginWatch", SQL_query)
            ObjElog.writeExceptionLogFile("EX-AddPostLoginWatch", ex)
        End Try
    End Sub

    Public Sub DeletePostLoginWatch(ByVal RN As String, ByVal LN As String, ByVal MAC As String)

        Dim SQL_query As String
        Dim objDBase As DbaseService
        Dim ObjElog As LoggerService

        Try

            objDBase = DbaseService.getInstance
            SQL_query = "SELECT COUNT(*) FROM users WHERE MAC = '" & MAC & "'"
            Dim RecCount As Integer = objDBase.scalarquery(SQL_query)

            If RecCount <> 0 Then
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(RN, Now() & " -- MAC deleted from Users Table, MAC :" & MAC & vbCrLf)

                SQL_query = "DELETE FROM users WHERE roomno = '" & RN & "' and guestname = '" & LN & "' and MAC = '" & MAC & "'"
                objDBase = DbaseService.getInstance
                objDBase.insertUpdateDelete(SQL_query)
            End If


        Catch ex As Exception

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("EX-DeletePostLoginWatch", SQL_query)
            ObjElog.writeExceptionLogFile("EX-DeletePostLoginWatch", ex)
        End Try
    End Sub

    Public Function IsRegisteredMobileNo(ByVal MobileNo As String) As Boolean
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim CouponType As String

        Try

            sql_query = "Select count(*) from GuestInfo where GuestMobileNo = '" & MobileNo & "'"
            Dim RecCount As Integer = objDbase.scalarquery(sql_query)

            If RecCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-IsRegisteredMobileNO", ex)
            Return True
        End Try

    End Function

    Public Function IsPasswordAvil(ByVal MobileNo As String) As Boolean
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim CouponId As String

        Try

            sql_query = "SELECT couponid from Coupons where CouponUserId = '" & MobileNo & "' and couponcount = 1"
            CouponId = objDbase.scalarquery(sql_query)

            If CouponId <> "" Or CouponId <> Nothing Then
                sql_query = "Select count(*) from SMSResponse  where SMSCouponid = " & CouponId & " AND smssendstatus = 1"
                Dim RecCount As String = objDbase.scalarquery(sql_query)
                If RecCount = "0" Then
                    Return False
                Else
                    Return True
                End If

            Else
                Return False
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-IsPasswordAvil", ex)

            logger.write2LogFile("Ex-IsPasswordAvil", sql_query)
            Return False
        End Try

    End Function

    Public Function IsExpired(ByVal MobileNo As String) As Boolean
        Dim sqlQuery As String
        Try
            'SELECT COUNT(*) FROM Guest where GuestCFA0 = '919003073231' and GuestStatus = 'A' and GuestExpChkOutTime >= getdate()
            sqlQuery = "SELECT COUNT(*) FROM Guest WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = 31 AND GuestExpChkOutTime >= getdate()"
            Dim dbService As DbaseService = DbaseService.getInstance()
            Dim mobCount As Integer = dbService.scalarquery(sqlQuery)

            If mobCount > 0 Then
                Return False
            Else
                Return True

            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-IsExpired", ex)

            logger.write2LogFile("Ex-IsExpired", sqlQuery)
            Return True
        End Try
    End Function

    Public Function IsExpired_MySql(ByVal MobileNo As String) As Boolean
        Dim sqlQuery As String
        Try

            Dim CurrentDate As DateTime = Now()
            Dim T_CurrentDate As String = ""
            T_CurrentDate = Format(CurrentDate, "yyyy-MM-dd HH:mm:ss")

            'SELECT COUNT(*) FROM Guest where GuestCFA0 = '919003073231' and GuestStatus = 'A' and GuestExpChkOutTime >= getdate()
            sqlQuery = "SELECT COUNT(*) FROM Guest WHERE guestcfa0 = '" & MobileNo & "' AND guestUsertype = 31 AND guestexpchkoutTime >= '" & T_CurrentDate & "'"
            Dim dbService As DbaseService = DbaseService.getInstance()
            Dim mobCount As Integer = dbService.scalarquery(sqlQuery)

            If mobCount > 0 Then
                Return False
            Else
                Return True

            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-IsExpired", ex)

            logger.write2LogFile("Ex-IsExpired", sqlQuery)
            Return True
        End Try
    End Function

    Public Function GetPassword(ByVal UserId As String) As String

        Dim SQL_query As String
        Try

            If UserId = "" Or UserId = Nothing Then
                Dim logger As LoggerService = LoggerService.gtInstance
                logger.write2LogFile("Ex-GetPassword", "UserId Is Empty")
                Return ""
            End If


            Dim Password As String
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "select CouponPassword from Coupons where couponuserid = '" & UserId & "' order by couponid desc"
            Password = objDbase.scalarquery(SQL_query)
            Return Password

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GetPassword", ex)
            logger.write2LogFile("Ex-GetPassword", SQL_query)
            Exit Function
        End Try

    End Function

    Public Function GetPlanid(ByVal UserId As String) As String

        Dim SQL_query As String
        Try

            If UserId = "" Or UserId = Nothing Then
                Dim logger As LoggerService = LoggerService.gtInstance
                logger.write2LogFile("Ex-GetPlanid", "UserId Is Empty")
                Return "NA"
            End If


            Dim Password As String
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "select CouponPlanId from Coupons where couponuserid = '" & UserId & "' order by couponid desc"
            Password = objDbase.scalarquery(SQL_query)
            Return Password

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GetPlanid", ex)
            logger.write2LogFile("Ex-GetPlanid", SQL_query)
            Exit Function
        End Try

    End Function

    Public Sub ExtentExpiry(ByVal MobileNo As String)
        Try

            Dim objSysConfig As New CSysConfig
            Dim ExpiryDays As String = Trim(objSysConfig.GetConfig("ExpiryDays"))


            Dim sqlQuery As String = "UPDATE Guest SET GuestExpChkOutTime = dateAdd(d," & ExpiryDays & ",getdate()) WHERE GuestCFA0 = '" & MobileNo & "' AND GuestUserType = 31"
            Dim dbService As DbaseService = DbaseService.getInstance()
            dbService.insertUpdateDelete(sqlQuery)

        Catch ex As Exception
            Throw New Exception("Exception in ExtentExpiry", ex)
        End Try
    End Sub


    Public Function GetPassword_Guest(ByVal UserId As String) As String

        Dim SQL_query As String
        Try

            If UserId = "" Or UserId = Nothing Then
                Dim logger As LoggerService = LoggerService.gtInstance
                logger.write2LogFile("Ex-GetPassword_Guest", "UserId Is Empty")
                Return "NA"
            End If


            Dim Password As String
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "select GuestCFA1 from Guest where GuestCFA0 = '" & UserId & "' order by Guestid desc"
            Password = objDbase.scalarquery(SQL_query)
            Return Password

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GetPassword_Guest", ex)
            logger.write2LogFile("Ex-GetPassword_Guest", SQL_query)
            Exit Function
        End Try

    End Function


    Public Function GetLastPayPlanid(ByVal ExtraDeviceLoginid As String, ByVal Guestid As String) As String

        Try

            Dim SQL_query As String
            Dim Planid As String
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT billplanid FROM bill WHERE billplanid <> " & ExtraDeviceLoginid & " AND billgrcid = " & Guestid & " ORDER BY billid DESC"
            Planid = objDbase.scalarquery(SQL_query)
            Return Planid

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GetLastPayPlanid", ex)
            Exit Function
        End Try


    End Function

    Public Function GetLogoutCredential(ByVal MAC As String) As String
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim IPaddr As String

        Try

            'sql_query = "Select loginclientip, LoginMAC, LoginBillid from LogDetails where LoginId = (Select MAX(LoginId) from LogDetails where LoginBillId =(select max(BillId) from bill where billgrcid=(select guestid from Guest where guestroomno ='" & RN & "')))"
            sql_query = "select loginclientip from logdetails where loginmac='" & MAC & "' order by loginid desc"
            Ds = objDbase.DsWithoutUpdate(sql_query)
            If Ds.Tables(0).Rows.Count > 0 Then

                IPaddr = Ds.Tables(0).Rows(0).Item("loginclientip")
                Return IPaddr
            Else
                IPaddr = "NA"
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-LogoutCredential", ex)
            Exit Function
        End Try

    End Function

    Public Sub UpdateSMSResponse(ByVal MobileNo As String, ByVal Password As String, ByVal SMSResponse As String, ByVal SendStatus As Integer, ByVal SMSSendTime As Date)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim CouponId As String = ""

        If SMSResponse <> "" Or SMSResponse <> Nothing Then
            SMSResponse = SMSResponse.Replace("'", "''")
        Else
            SMSResponse = "NA"
        End If


        Try

            sql_query = "SELECT CouponId FROM Coupons WHERE CouponUserId = '" & MobileNo & "' AND CouponPassword = '" & Password & "'"
            CouponId = objDbase.scalarquery(sql_query)

            objDbase = DbaseService.getInstance
            sql_query = "UPDATE SMSResponse SET SMSResMsg = '" & SMSResponse & "', SMSRespReceivedTime = '" & Now() & "', SMSSendStatus = " & SendStatus & " WHERE SMSCouponid = '" & CouponId & "' AND SMSSendTime='" & SMSSendTime & "'"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSResponse", ex)

            logger.write2LogFile("EX-UpdateSMSResponse", sql_query)

            Exit Sub
        End Try

    End Sub


    Public Sub UpdateSMSSendResp(ByVal MobileNo As String, ByVal Password As String, ByVal SMSResponse As String, ByVal SendStatus As Integer, ByVal SMSSendTime As Date)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim CouponId As String = ""

        If SMSResponse <> "" Or SMSResponse <> Nothing Then
            SMSResponse = SMSResponse.Replace("'", "''")
            SMSResponse = Mid(SMSResponse, 1, 145)
        Else
            SMSResponse = "NA"
        End If


        Try

            objDbase = DbaseService.getInstance
            sql_query = "UPDATE SMSResponse SET SMSResMsg = '" & SMSResponse & "', SMSRespReceivedTime = '" & Now() & "', SMSSendStatus = " & SendStatus & " WHERE SMSMobileNo='" & MobileNo & "' AND SMSSendTime='" & SMSSendTime & "'"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSSendResp", ex)

            logger.write2LogFile("EX-UpdateSMSSendResp", sql_query)

            Exit Sub
        End Try

    End Sub

    Public Sub UpdateSMSResponse_MySql(ByVal MobileNo As String, ByVal Password As String, ByVal SMSResponse As String, ByVal SendStatus As Integer, ByVal SMSSendTime As String, ByVal couponid As String)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        If SMSResponse <> "" Or SMSResponse <> Nothing Then
            SMSResponse = SMSResponse.Replace("'", "''")
        Else
            SMSResponse = "NA"
        End If

        Dim Currentdate As DateTime = Now
        Dim T_Currentdate As String = ""
        T_Currentdate = Format(Currentdate, "yyyy-MM-dd HH:mm:ss")


        Try

            objDbase = DbaseService.getInstance
            sql_query = "UPDATE SMSResponse SET SMSResMsg = '" & SMSResponse & "', SMSRespReceivedTime = '" & T_Currentdate & "', SMSSendStatus = " & SendStatus & " WHERE SMSCouponid = '" & couponid & "' AND SMSSendTime='" & SMSSendTime & "'"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSResponse_MySql", ex)

            logger.write2LogFile("EX-UpdateSMSResponse_MySql", sql_query)

            Exit Sub
        End Try

    End Sub

    Public Sub UpdateSMSResponse_Service(ByVal CouponId As String, ByVal Password As String, ByVal SMSResponse As String, ByVal SendStatus As Integer, ByVal SMSSendTime As Date)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        If SMSResponse <> "" Or SMSResponse <> Nothing Then
            SMSResponse = SMSResponse.Replace("'", "''")
        Else
            SMSResponse = "NA"
        End If


        Try

            objDbase = DbaseService.getInstance
            'sql_query = "UPDATE SMSResponse SET SMSWebFetchTime = '" & Now() & "' WHERE SMSCouponid = '" & CouponId & "' AND SMSBindedOn='" & SMSSendTime & "'"
            sql_query = "UPDATE SMSResponse SET SMSWebFetchTime = '" & Now() & "' , smssendstatus=" & SendStatus & " WHERE SMSCouponid = '" & CouponId & "' AND SMSBindedOn='" & SMSSendTime & "'"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSResponse_Service", ex)

            logger.write2LogFile("EX-UpdateSMSResponse_Service", sql_query)

            Exit Sub
        End Try

    End Sub

    Public Sub UpdateSMSResponse_Service_MySql(ByVal CouponId As String, ByVal Password As String, ByVal SMSResponse As String, ByVal SendStatus As Integer, ByVal SMSSendTime As String, ByVal SMSID As String)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        If SMSResponse <> "" Or SMSResponse <> Nothing Then
            SMSResponse = SMSResponse.Replace("'", "''")
        Else
            SMSResponse = "NA"
        End If

        Dim CurDate As DateTime = Now
        Dim T_CurDate As String = ""
        T_CurDate = Format(CurDate, "yyyy-MM-dd HH:mm:ss")


        Try

            objDbase = DbaseService.getInstance
            ' sql_query = "UPDATE SMSResponse SET SMSWebFetchTime = '" & T_CurDate & "' , smssendstatus=" & SendStatus & " WHERE SMSCouponid = '" & CouponId & "' AND SMSBindedOn='" & SMSSendTime & "'"
            sql_query = "UPDATE SMSResponse SET SMSWebFetchTime = '" & T_CurDate & "' , smssendstatus=" & SendStatus & " WHERE SMSID = '" & SMSID & "' AND SMSBindedOn='" & SMSSendTime & "'"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSResponse_Service_MySql", ex)

            logger.write2LogFile("EX-UpdateSMSResponse_Service_MySql", sql_query)

            Exit Sub
        End Try

    End Sub

    Public Sub AddEasyLogin(ByVal MobileNo As String, ByVal Password As String, ByVal URL As String)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim RecCnt As Integer = 0

        Try

            sql_query = "SELECT Count(*) FROM EasyLogin WHERE EasyMobNo = '" & MobileNo & "' AND EasyPwd = '" & Password & "'"
            RecCnt = objDbase.scalarquery(sql_query)

            If RecCnt = 0 Then
                objDbase = DbaseService.getInstance
                sql_query = "INSERT INTO EasyLogin (EasyMobNo, " &
                                                    " EasyPwd, " &
                                                    " EasyLoginTime, " &
                                                    " EasyURL) " &
                                                "VALUES " &
                                                    "('" & MobileNo & "', " &
                                                     "'" & Password & "', " &
                                                     "'" & Now() & "', " &
                                                     "'" & URL & "')"
                objDbase.insertUpdateDelete(sql_query)
            Else
                objDbase = DbaseService.getInstance
                sql_query = "UPDATE EasyLogin SET EasyURL = '" & URL & "', EasyLoginTime ='" & Now() & "' WHERE EasyMobNo = '" & MobileNo & "' AND EasyPwd='" & Password & "'"
                objDbase.insertUpdateDelete(sql_query)

            End If


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-AddEasyLogin", ex)

            logger.write2LogFile("EX-AddEasyLogin", sql_query)

            Exit Sub
        End Try

    End Sub


    Public Sub AddEasyLogin_MySql(ByVal MobileNo As String, ByVal Password As String, ByVal URL As String)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim RecCnt As Integer = 0

        Dim CurDate As DateTime = Now
        Dim T_CurDate As String = ""
        T_CurDate = Format(CurDate, "yyyy-MM-dd HH:mm:ss")


        If URL = "" Or URL = Nothing Then
            URL = "http://www.google.co.in"
        Else
            URL = URL.Replace("'", "''")
        End If

        Try

            sql_query = "SELECT Count(*) FROM EasyLogin WHERE EasyMobNo = '" & MobileNo & "' AND EasyPwd = '" & Password & "'"
            RecCnt = objDbase.scalarquery(sql_query)

            If RecCnt = 0 Then
                objDbase = DbaseService.getInstance
                sql_query = "INSERT INTO EasyLogin (EasyMobNo, " &
                                                    " EasyPwd, " &
                                                    " EasyLoginTime, " &
                                                    " EasyURL) " &
                                                "VALUES " &
                                                    "('" & MobileNo & "', " &
                                                     "'" & Password & "', " &
                                                     "'" & T_CurDate & "', " &
                                                     "'" & URL & "')"
                objDbase.insertUpdateDelete(sql_query)
            Else
                objDbase = DbaseService.getInstance
                sql_query = "UPDATE EasyLogin SET EasyURL = '" & URL & "', EasyLoginTime ='" & T_CurDate & "' WHERE EasyMobNo = '" & MobileNo & "' AND EasyPwd='" & Password & "'"
                objDbase.insertUpdateDelete(sql_query)

            End If


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-AddEasyLogin_MySql", ex)

            logger.write2LogFile("EX-AddEasyLogin_MySql", sql_query)

            Exit Sub
        End Try

    End Sub

    Public Function FetchEasyLoginURL(ByVal MobileNo As String, ByVal Password As String) As String
        Dim sql_query As String
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim LoginURL As String = ""

        Try

            sql_query = "SELECT EasyURL FROM EasyLogin  WHERE EasyMobNo = '" & MobileNo & "' AND EasyPwd = '" & Password & "' order by easylogintime desc"

            'LoginURL = Convert.ToString(objDbase.scalarquery(sql_query))
            'LoginURL = objDbase.scalarquery(sql_query).ToString()

            LoginURL = CType(objDbase.scalarquery(sql_query), String)

            'Dim ObjElog As LoggerService
            'ObjElog = LoggerService.gtInstance
            'ObjElog.write2LogFile("Ex_OTPURL", Now() & " Query ---" & sql_query & vbCrLf)
            'ObjElog.write2LogFile("Ex_OTPURL", Now() & " URL ---" & LoginURL & vbCrLf)

            If LoginURL = "" Or LoginURL = Nothing Then
                Return "NA"
            Else
                Return LoginURL
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-FetchEasyLoginURL", ex)

            logger.write2LogFile("EX-FetchEasyLoginURL", sql_query)

            Return "NA"
        End Try

    End Function

    Public Sub UpdateSMSSendTime(ByVal MobileNo As String, ByVal Password As String, ByVal SMSSendTime As Date, ByVal couponid As String)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance


        Try

            objDbase = DbaseService.getInstance
            sql_query = "INSERT INTO SMSResponse (SMSCouponid, SMSSendTime) VALUES  ('" & couponid & "', '" & SMSSendTime & "')"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSSendTime", ex)

            logger.write2LogFile("EX-UpdateSMSSendTime", sql_query)

            Exit Sub
        End Try

    End Sub

    Public Sub AddSMSSentInfo(ByVal MobileNo As String, ByVal OTP As String, ByVal SMSSendTime As Date)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance


        Try

            objDbase = DbaseService.getInstance
            sql_query = "INSERT INTO SMSResponse (SMSOTP, SMSMobileNo, SMSSendTime) VALUES ('" & OTP & "', '" & MobileNo & "','" & SMSSendTime & "')"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-AddSMSSentInfo", ex)

            logger.write2LogFile("EX-AddSMSSentInfo", sql_query)

            Exit Sub
        End Try

    End Sub


    Public Sub UpdateSMSSendTime_MySql(ByVal MobileNo As String, ByVal Password As String, ByVal SMSSendTime As String, ByVal couponid As String)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance


        Try

            objDbase = DbaseService.getInstance
            sql_query = "INSERT INTO SMSResponse (SMSCouponid, SMSSendTime) VALUES  ('" & couponid & "', '" & SMSSendTime & "')"
            objDbase.insertUpdateDelete(sql_query)


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSSendTime_MySql", ex)

            logger.write2LogFile("EX-UpdateSMSSendTime_MySql", sql_query)

            Exit Sub
        End Try

    End Sub

    Public Function UpdateSMSSendTime_Service(ByVal MobileNo As String, ByVal Password As String, ByVal SMSSendTime As Date, ByVal CouponId As String, Optional ByVal IntMobNo As String = "NA", Optional ByVal IsAPP As String = "NA", Optional ByVal RegURL As String = "NA", Optional ByVal Nas As String = "NA", Optional ByVal uamip As String = "NA", Optional ByVal MAC As String = "NA") As String
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance


        Dim SMSStatus As String = ""
        Dim T_MobileNo As String = ""

        'If IntMobNo <> "NA" Then ' REM - Romaing Enabled Mobile
        '    T_MobileNo = "+" & MobileNo
        'Else
        '    T_MobileNo = "+91" & MobileNo
        'End If

        T_MobileNo = MobileNo


        Try


            sql_query = "select SMSSendStatus from SMSResponse where SMSCouponId='" & CouponId & "' and SMSMobileNo='" & T_MobileNo & "' and SMSWebFetchTime IS NULL order by SMSBindedOn desc"
            SMSStatus = objDbase.scalarquery(sql_query)

            If SMSStatus = "0" Then
                SMSStatus = "WAIT"
                Return SMSStatus
            End If

            objDbase = DbaseService.getInstance
            sql_query = "INSERT INTO SMSResponse (SMSCouponid, " &
                                                " SMSMobileNo, " &
                                                " SMSBindedOn) " &
                                            "VALUES " &
                                                "('" & CouponId & "', " &
                                                 "'" & T_MobileNo & "', " &
                                                 "'" & SMSSendTime & "')"
            objDbase.insertUpdateDelete(sql_query)


            '---------- START Added in Queue ------------------
            Dim objSysConfig As New CSysConfig
            Dim EnableQueue As String = objSysConfig.GetConfig("IsEnableQueue")

            If UCase(EnableQueue) = "YES" Then

                Dim QueueName As String = objSysConfig.GetConfig("QueueName")
                Dim LoginOTPURL As String = Trim(objSysConfig.GetConfig("LoginOTPURL"))
                Dim IsEnableOTPURL As String = Trim(objSysConfig.GetConfig("IsEnableOTPURL"))

                Dim IsEnableAdvt As String = Trim(objSysConfig.GetConfig("IsEnableAdvt"))
                Dim SMSAdvtContent As String = Trim(objSysConfig.GetConfig("SMSAdvtContent"))

                Dim IsEnableBitly As String = Trim(objSysConfig.GetConfig("IsEnableBitly"))

                Dim SMSID As String = ""
                Dim XMLStr As String = ""

                Dim objLogInOut As LogInOutService
                objLogInOut = LogInOutService.getInstance
                SMSID = objLogInOut.FetchSMSId(MobileNo, SMSSendTime, CouponId)


                If UCase(IsEnableOTPURL) = "YES" Then


                    Dim T_Url, T_Mob, T_Pwd As String
                    Dim OTPURL As String

                    Dim BitlyStatus As String = ""
                    Dim BitlyShortURL As String = ""

                    If UCase(IsEnableBitly) = "YES" Then

                        T_Url = "a=" & MobileNo & "$" & Password

                        OTPURL = LoginOTPURL & "?" & T_Url

                        Dim objPushSMS As PUSHSMSV1
                        objPushSMS = PUSHSMSV1.getInstance()
                        objPushSMS.Bitly_ShortenURL(OTPURL, BitlyStatus, BitlyShortURL)

                        If BitlyStatus <> "OK" Then
                            Dim ObjElog As LoggerService
                            ObjElog = LoggerService.gtInstance
                            ObjElog.write2LogFile(MobileNo, Now() & " --- Bitly is not working, ErrorMsg :" & BitlyStatus & vbCrLf)

                            BitlyShortURL = ""
                        End If

                    Else
                        Dim commonFun As PMSCommonFun
                        commonFun = PMSCommonFun.getInstance

                        T_Mob = commonFun.EncrptString(MobileNo)
                        T_Pwd = commonFun.EncrptString(Password)

                        'T_Url = T_Mob & "$" & T_Pwd
                        'T_Url = T_Mob & "%24" & T_Pwd
                        T_Url = "a%3D" & T_Mob & "%26b%3D" & T_Pwd

                        OTPURL = LoginOTPURL & "?" & T_Url
                    End If

                    If IsAPP = "APPSMS" Or IsAPP = "PAYSMS" Then
                        XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & QueueName & "</HotSpotName></SMS>"
                    Else

                        If UCase(IsEnableBitly) = "YES" Then
                            XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & QueueName & "</HotSpotName><ELogin>" & BitlyShortURL & "</ELogin><AdvtMsg>" & SMSAdvtContent & "</AdvtMsg></SMS>"
                        ElseIf UCase(IsEnableAdvt) = "YES" Then
                            XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & QueueName & "</HotSpotName><ELogin>" & OTPURL & "</ELogin><AdvtMsg>" & SMSAdvtContent & "</AdvtMsg></SMS>"
                        Else
                            XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & QueueName & "</HotSpotName><ELogin>" & OTPURL & "</ELogin><AdvtMsg></AdvtMsg></SMS>"
                        End If


                        '----------- START Update Easy Table -----------
                        If IsAPP = "" Then
                            Dim T_OS As String = ""
                            If RegURL <> "" Or RegURL <> Nothing Then
                                T_OS = Mid(RegURL, 1, 150)
                            End If

                            Dim EasyURL As String
                            EasyURL = "MAC=" & MAC & "&OS=" & T_OS & "&nasid=" & Nas & "&uamip=" & uamip

                            objLogInOut = LogInOutService.getInstance()
                            objLogInOut.AddEasyLogin(T_MobileNo, Password, EasyURL)
                        End If

                        '----------- END Update Easy Table -----------


                    End If

                Else
                    If UCase(IsEnableAdvt) = "YES" Then
                        XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & QueueName & "</HotSpotName><ELogin></ELogin><AdvtMsg>" & SMSAdvtContent & "</AdvtMsg></SMS>"
                    Else
                        XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & QueueName & "</HotSpotName><ELogin></ELogin><AdvtMsg></AdvtMsg></SMS>"
                    End If

                End If

                Dim ObjQue As New MsgQueueV3.QueueCom("SMSQ")
                ObjQue.addInQ(XMLStr, "test", Messaging.MessagePriority.Normal)


            End If

            '---------- END Added in Queue --------------------

            Return CouponId

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSSendTime_Service", ex)

            logger.write2LogFile("EX-UpdateSMSSendTime_Service", sql_query)

            Return "-1"
        End Try

    End Function

    Public Function UpdateSMSSendTime_Service_MySql(ByVal MobileNo As String, ByVal Password As String, ByVal SMSSendTime As String, ByVal CouponId As String, ByRef T_SMSID As String, Optional ByVal IntMobNo As String = "NA", Optional ByVal IsAPP As String = "NA") As String
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim SMSStatus As String = ""
        Dim T_MobileNo As String = ""

        T_MobileNo = MobileNo

        Try

            sql_query = "select SMSSendStatus from SMSResponse where SMSCouponId='" & CouponId & "' and SMSMobileNo='" & T_MobileNo & "' and SMSWebFetchTime IS NULL order by SMSBindedOn desc"
            SMSStatus = objDbase.scalarquery(sql_query)

            If SMSStatus = "0" Then
                SMSStatus = "WAIT"
                Return SMSStatus
            End If

            objDbase = DbaseService.getInstance
            sql_query = "INSERT INTO SMSResponse (SMSCouponid, " &
                                                " SMSMobileNo, " &
                                                " SMSBindedOn) " &
                                            "VALUES " &
                                                "('" & CouponId & "', " &
                                                 "'" & T_MobileNo & "', " &
                                                 "'" & SMSSendTime & "')"
            objDbase.insertUpdateDelete(sql_query)


            '---------- START Added in Queue ------------------
            Dim objSysConfig As New CSysConfig
            Dim EnableQueue As String = objSysConfig.GetConfig("IsEnableQueue")

            If UCase(EnableQueue) = "YES" Then

                Dim QueueName As String = objSysConfig.GetConfig("QueueName")
                Dim HotSpotName As String = objSysConfig.GetConfig("HotSpotName")
                Dim LoginOTPURL As String = Trim(objSysConfig.GetConfig("LoginOTPURL"))
                Dim IsEnableOTPURL As String = Trim(objSysConfig.GetConfig("IsEnableOTPURL"))

                Dim IsEnableAdvt As String = Trim(objSysConfig.GetConfig("IsEnableAdvt"))
                Dim SMSAdvtContent As String = Trim(objSysConfig.GetConfig("SMSAdvtContent"))

                Dim IsEnableBitly As String = Trim(objSysConfig.GetConfig("IsEnableBitly"))

                Dim SMSID As String = ""
                Dim XMLStr As String = ""

                Dim objLogInOut As LogInOutService
                objLogInOut = LogInOutService.getInstance
                SMSID = objLogInOut.FetchSMSId_MySql(MobileNo, SMSSendTime, CouponId)

                T_SMSID = SMSID '---------- For need other functions

                If UCase(IsEnableOTPURL) = "YES" Then

                    Dim T_Url, T_Mob, T_Pwd As String
                    Dim OTPURL As String

                    Dim BitlyStatus As String = ""
                    Dim BitlyShortURL As String = ""

                    If UCase(IsEnableBitly) = "YES" Then

                        T_Url = "a=" & MobileNo & "$" & Password

                        OTPURL = LoginOTPURL & "?" & T_Url

                        Dim objPushSMS As PUSHSMSV1
                        objPushSMS = PUSHSMSV1.getInstance()
                        objPushSMS.Bitly_ShortenURL(OTPURL, BitlyStatus, BitlyShortURL)

                        If BitlyStatus <> "OK" Then
                            Dim ObjElog As LoggerService
                            ObjElog = LoggerService.gtInstance
                            ObjElog.write2LogFile(MobileNo, Now() & " --- Bitly is not working, ErrorMsg :" & BitlyStatus & vbCrLf)

                            BitlyShortURL = ""
                        End If

                    Else
                        Dim commonFun As PMSCommonFun
                        commonFun = PMSCommonFun.getInstance

                        T_Mob = commonFun.EncrptString(MobileNo)
                        T_Pwd = commonFun.EncrptString(Password)

                        'T_Url = T_Mob & "$" & T_Pwd
                        'T_Url = T_Mob & "%24" & T_Pwd
                        T_Url = "a%3D" & T_Mob & "%26b%3D" & T_Pwd

                        OTPURL = LoginOTPURL & "?" & T_Url
                    End If

                    If IsAPP = "APPSMS" Or IsAPP = "PAYSMS" Then
                        XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & HotSpotName & "</HotSpotName></SMS>"
                    Else

                        If UCase(IsEnableBitly) = "YES" Then
                            XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & HotSpotName & "</HotSpotName><ELogin>" & BitlyShortURL & "</ELogin><AdvtMsg>" & SMSAdvtContent & "</AdvtMsg></SMS>"
                        ElseIf UCase(IsEnableAdvt) = "YES" Then
                            XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & HotSpotName & "</HotSpotName><ELogin>" & OTPURL & "</ELogin><AdvtMsg>" & SMSAdvtContent & "</AdvtMsg></SMS>"
                        Else
                            XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & HotSpotName & "</HotSpotName><ELogin>" & OTPURL & "</ELogin><AdvtMsg></AdvtMsg></SMS>"
                        End If


                    End If

                Else
                    ' XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & HotSpotName & "</HotSpotName><ELogin></ELogin></SMS>"

                    If UCase(IsEnableAdvt) = "YES" Then
                        XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & HotSpotName & "</HotSpotName><ELogin></ELogin><AdvtMsg>" & SMSAdvtContent & "</AdvtMsg></SMS>"
                    Else
                        XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & HotSpotName & "</HotSpotName><ELogin></ELogin><AdvtMsg></AdvtMsg></SMS>"
                    End If
                End If

                If QueueName = "" Or QueueName = Nothing Then
                    QueueName = "SMSQ"
                End If

                Dim ObjQue As New MsgQueueV3.QueueCom(QueueName)
                ObjQue.addInQ(XMLStr, "test", Messaging.MessagePriority.Normal)


            End If

            '---------- END Added in Queue --------------------

            Return CouponId

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSSendTime_Service_MySql", ex)

            logger.write2LogFile("EX-UpdateSMSSendTime_Service_MySql", sql_query)

            Return "-1"
        End Try

    End Function


    Public Function UpdateSMSSendTime_Service_BOTH(ByVal MobileNo As String, ByVal Password As String, ByVal SMSSendTime As Date, ByVal Couponid As String, Optional ByVal IntMobNo As String = "NA") As String
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance


        Dim SMSStatus As String = ""
        Dim T_MobileNo As String = ""

        'If IntMobNo <> "NA" Then ' REM - Romaing Enabled Mobile
        '    T_MobileNo = "+" & MobileNo
        'Else
        '    T_MobileNo = "+91" & MobileNo
        'End If

        T_MobileNo = MobileNo


        Try

            'sql_query = "select SMSSendStatus from smsresponse where SMSCouponId='" & CouponId & "' and SMSMobileNo='" & T_MobileNo & "' order by SMSBindedOn desc"
            'SMSStatus = objDbase.scalarquery(sql_query)

            'If SMSStatus = "0" Then
            '    SMSStatus = "WAIT"
            '    Return SMSStatus
            'End If

            objDbase = DbaseService.getInstance
            sql_query = "INSERT INTO SMSResponse (SMSCouponid, " &
                                                " SMSMobileNo, " &
                                                " SMSBindedOn) " &
                                            "VALUES " &
                                                "('" & Couponid & "', " &
                                                 "'" & T_MobileNo & "', " &
                                                 "'" & SMSSendTime & "')"
            objDbase.insertUpdateDelete(sql_query)


            '---------- START Added in Queue ------------------
            Dim objSysConfig As New CSysConfig
            Dim EnableQueue As String = objSysConfig.GetConfig("IsEnableQueue")
            Dim QueueName As String = objSysConfig.GetConfig("QueueName")

            If UCase(EnableQueue) = "YES" Then


                Dim SMSID As String = ""
                Dim XMLStr As String = ""
                Dim objLogInOut As LogInOutService
                objLogInOut = LogInOutService.getInstance

                SMSID = objLogInOut.FetchSMSId(MobileNo, SMSSendTime, Couponid)

                XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & QueueName & "</HotSpotName></SMS>"

                Dim ObjQue As New MsgQueueV3.QueueCom("SMSQ")
                ObjQue.addInQ(XMLStr, "test", Messaging.MessagePriority.Normal)


            End If

            '---------- END Added in Queue --------------------


            Return Couponid


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSSendTime_Service", ex)

            logger.write2LogFile("EX-UpdateSMSSendTime_Service", sql_query)

            Return "-1"
        End Try

    End Function

    Public Function UpdateSMSSendTime_Service_BOTH_MySql(ByVal MobileNo As String, ByVal Password As String, ByVal SMSSendTime As Date, ByVal Couponid As String, Optional ByVal IntMobNo As String = "NA") As String
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance


        Dim SMSStatus As String = ""
        Dim T_MobileNo As String = ""

        T_MobileNo = MobileNo

        Try



            objDbase = DbaseService.getInstance
            sql_query = "INSERT INTO SMSResponse (SMSCouponid, " &
                                                " SMSMobileNo, " &
                                                " SMSBindedOn) " &
                                            "VALUES " &
                                                "('" & Couponid & "', " &
                                                 "'" & T_MobileNo & "', " &
                                                 "'" & SMSSendTime & "')"
            objDbase.insertUpdateDelete(sql_query)


            '---------- START Added in Queue ------------------
            Dim objSysConfig As New CSysConfig
            Dim EnableQueue As String = objSysConfig.GetConfig("IsEnableQueue")
            Dim QueueName As String = objSysConfig.GetConfig("QueueName")

            If UCase(EnableQueue) = "YES" Then


                Dim SMSID As String = ""
                Dim XMLStr As String = ""
                Dim objLogInOut As LogInOutService
                objLogInOut = LogInOutService.getInstance

                SMSID = objLogInOut.FetchSMSId(MobileNo, SMSSendTime, Couponid)

                XMLStr = "<SMS><MobileNo>" & MobileNo & "</MobileNo><SMSMsg>" & Password & "</SMSMsg><SMSID>" & SMSID & "</SMSID><HotSpotName>" & QueueName & "</HotSpotName></SMS>"

                Dim ObjQue As New MsgQueueV3.QueueCom("SMSQ")
                ObjQue.addInQ(XMLStr, "test", Messaging.MessagePriority.Normal)


            End If

            '---------- END Added in Queue --------------------


            Return Couponid


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSSendTime_Service_BOTH_MySql", ex)

            logger.write2LogFile("EX-UpdateSMSSendTime_Service_BOTH_MySql", sql_query)

            Return "-1"
        End Try

    End Function

    Public Function FetchSMSId(ByVal MobileNo As String, ByVal SMSSendTime As Date, Couponid As String) As String
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim SMSID As String = ""

        Try

            sql_query = "SELECT SMSID FROM SMSResponse WHERE SMSCouponid = '" & Couponid & "' AND SMSMobileNo = '" & MobileNo & "' AND SMSBindedOn = '" & SMSSendTime & "'"
            SMSID = objDbase.scalarquery(sql_query)

            Return SMSID

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-FetchSMSId", ex)

            logger.write2LogFile("EX-FetchSMSId", sql_query)

            Exit Function
        End Try

    End Function


    Public Function FetchSMSId_MySql(ByVal MobileNo As String, ByVal SMSSendTime As String, Couponid As String) As String
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim SMSID As String = ""

        Try

            sql_query = "SELECT SMSID FROM SMSResponse WHERE SMSCouponid = '" & Couponid & "' AND SMSMobileNo = '" & MobileNo & "' AND SMSBindedOn = '" & SMSSendTime & "'"
            SMSID = objDbase.scalarquery(sql_query)

            Return SMSID

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-FetchSMSId_MySql", ex)

            logger.write2LogFile("EX-FetchSMSId_MySql", sql_query)

            Exit Function
        End Try

    End Function
    Public Function CheckSMSStatus(ByVal CouponId As String)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim Status As String = "0"

        Try

            sql_query = "SELECT SMSSendStatus FROM SMSResponse WHERE SMSCouponid = " & CouponId & "order by smssendtime desc"
            Status = objDbase.scalarquery(sql_query)

            Return Status

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckSMSStatus", ex)

            logger.write2LogFile("EX-CheckSMSStatus", sql_query)

            Return "-1"
        End Try

    End Function


    Public Function CheckSMSStatus_Service(ByVal CouponId As String) As String
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim Status As String = "0"

        Try

            sql_query = "SELECT SMSSendStatus FROM SMSResponse WHERE SMSCouponid = '" & CouponId & "' ORDER BY SMSBindedOn DESC"
            Status = objDbase.scalarquery(sql_query)

            Return Status

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckSMSStatus_Service", ex)

            logger.write2LogFile("EX-CheckSMSStatus_Service", sql_query)

            Return "-1"
        End Try

    End Function


    Public Function CheckSMSStatus_Service_MySql(ByVal SMSID As String) As String
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim Status As String = "0"

        Try

            ' sql_query = "SELECT SMSSendStatus FROM SMSResponse WHERE SMSCouponid = " & CouponId & " ORDER BY SMSBindedOn DESC"
            sql_query = "SELECT SMSSendStatus FROM SMSResponse WHERE SMSID = " & SMSID & " ORDER BY SMSBindedOn DESC"
            Status = objDbase.scalarquery(sql_query)

            Return Status

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckSMSStatus_Service", ex)

            logger.write2LogFile("EX-CheckSMSStatus_Service", sql_query)

            Return "-1"
        End Try

    End Function

    Public Function IsManuallyAddedMAC(ByVal MAC As String, ByRef BandUP As String, ByRef BandDown As String, ByRef GN As String) As Long

        Dim objlog As LoggerService
        objlog = LoggerService.gtInstance



        Try

            Dim SQL_query As String
            Dim IsAvilMAC As String = ""
            Dim AccessTime, UsageSec As Long
            Dim AddMACTime As DateTime
            Dim loginExpiryTime, DelMACDeleteOn As DateTime

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance
            Dim DS As DataSet


            SQL_query = "SELECT addmacaddress, DelMACDeleteOn, AddMACAccessTime, AddMACCreatedOn, AddMACBWUP, AddMACBWDN, AddMACGuestName FROM addmac WHERE addmacaddress='" & MAC & "' order by addmaccreatedon desc"

            Try
                ' objlog.write2LogFile("Manual" & MAC, SQL_query)
            Catch ex As Exception

            End Try


            DS = objDbase.DsWithoutUpdate(SQL_query)

            If DS.Tables(0).Rows.Count > 0 Then

                'If Not IsDBNull(DS.Tables(0).Rows(0).Item("DelMACDeleteOn")) Then
                '    Return -1
                'End If

                AccessTime = DS.Tables(0).Rows(0).Item("AddMACAccessTime")
                AddMACTime = DS.Tables(0).Rows(0).Item("AddMACCreatedOn")
                BandUP = DS.Tables(0).Rows(0).Item("AddMACBWUP")
                BandDown = DS.Tables(0).Rows(0).Item("AddMACBWDN")
                GN = DS.Tables(0).Rows(0).Item("AddMACGuestName")

                Try
                    objlog.write2LogFile("ManualMac_Relogin:-" & MAC, "AccessTime:-" & AccessTime & "addmactime" & AddMACTime)
                Catch ex As Exception

                End Try

                If AccessTime = 0 Then
                    Return 0
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, AccessTime, AddMACTime)
                    UsageSec = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    Try
                        objlog.write2LogFile("Manual" & MAC, "loginExpiryTime:-" & loginExpiryTime & "UsageSec" & UsageSec)
                    Catch ex As Exception

                    End Try


                    If UsageSec <= 0 Then
                        Return -1
                    Else
                        Return UsageSec
                    End If
                End If
            Else
                Return -1
            End If


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-IsManuallyAddedMAC", ex)
            Exit Function
        End Try


    End Function


    Public Function FetchCred_ManualAddedMAC(ByVal MAC As String, ByRef UN As String, ByRef Pwd As String) As Long

        Try

            Dim SQL_query As String
            Dim IsAvilMAC As String = ""
            Dim AccessTime, UsageSec As Long
            Dim AddMACTime As DateTime
            Dim loginExpiryTime, DelMACDeleteOn As DateTime

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance
            Dim DS As DataSet


            SQL_query = "SELECT addmacaddress, DelMACDeleteOn, AddMACAccessTime, AddMACCreatedOn, AddRadiusUN, AddRadiusPwd  FROM addmac WHERE addmacaddress='" & MAC & "' order by addmaccreatedon desc"
            DS = objDbase.DsWithoutUpdate(SQL_query)

            If DS.Tables(0).Rows.Count > 0 Then

                If Not IsDBNull(DS.Tables(0).Rows(0).Item("DelMACDeleteOn")) Then
                    Return -1
                End If

                AccessTime = DS.Tables(0).Rows(0).Item("AddMACAccessTime")
                AddMACTime = DS.Tables(0).Rows(0).Item("AddMACCreatedOn")
                UN = DS.Tables(0).Rows(0).Item("AddRadiusUN")
                Pwd = DS.Tables(0).Rows(0).Item("AddRadiusPwd")


                If AccessTime = 0 Then
                    Return 0
                Else
                    loginExpiryTime = DateAdd(DateInterval.Second, AccessTime, AddMACTime)
                    UsageSec = DateDiff(DateInterval.Second, Now(), loginExpiryTime)

                    If UsageSec <= 0 Then
                        Return -1
                    Else
                        Return UsageSec
                    End If
                End If
            Else
                Return -1
            End If


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-FetchCred_ManualAddedMAC", ex)
            Exit Function
        End Try


    End Function


    ''' <summary>
    ''' Check the Hotspot MAC Address. It is registered or Not
    ''' </summary>
    ''' <param name="HotSpotMAC">HotSpot MAC</param>
    ''' <returns>TRUE</returns>
    ''' <remarks>FALSE</remarks>

    Public Function IsValidHotspot(ByVal HotSpotMAC As String) As Boolean

        Dim sqlQuery As String
        Dim objDbase As DbaseService
        Dim DS As DataSet

        Dim T_HotspotName As String
        Dim T_HotSpotMAC As String
        Dim IsActive As Boolean

        Dim objSysConfig As New CSysConfig
        Dim HotSpotName As String = Trim(objSysConfig.GetConfig("HotSpotName"))

        HotSpotMAC = HotSpotMAC.Trim()

        objDbase = DbaseService.getInstance

        sqlQuery = "Select hotspotgroup, HotspotMAC, IsActive from hotspotinfo where Hotspotmac = '" & HotSpotMAC & "' "

        DS = objDbase.DsWithoutUpdate(sqlQuery)

        If DS.Tables(0).Rows.Count <= 0 Then
            Return False
        Else

            T_HotspotName = DS.Tables(0).Rows(0).Item("hotspotgroup")
            T_HotSpotMAC = DS.Tables(0).Rows(0).Item("HotspotMAC")
            IsActive = DS.Tables(0).Rows(0).Item("IsActive")

            If Not String.IsNullOrEmpty(T_HotspotName) And Not String.IsNullOrEmpty(T_HotSpotMAC) Then

                If (UCase(HotSpotMAC) = UCase(T_HotSpotMAC).Trim()) And (UCase(HotSpotName) = UCase(T_HotspotName).Trim()) And (IsActive = True) Then

                    Return True
                Else
                    Return False
                End If
            Else
                Return False
            End If

        End If

    End Function


    Public Sub mobile_Chk_Add(ByVal mobileNo As String, ByVal macID As String, ByVal usrOTP As String)
        Dim sqlStr As String = ""
        Try

            macID = macID.Replace("-", "")

            Dim dbaccess As DbaseService = DbaseService.getInstance()
            sqlStr = "insert into rsms (mobileNo, deviceid, status,  createdon, otpval) values ('" & mobileNo & "','" & macID & "',0, getdate(), '" & usrOTP & "')"
            dbaccess.insertUpdateDelete(sqlStr)

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-mobile_Chk_Add", ex)
            logger.write2LogFile("Ex-mobile_Chk_Add", sqlStr)
            Exit Sub
        End Try

    End Sub

    Public Sub up_Usr_OTP(ByVal mobNo As String, ByVal rOTP As String, ByVal mobCircle As String, ByVal mobOperator As String, ByVal dstmobileNo As String, ByVal RespTime As String)

        Dim sqlStr As String = ""
        Try


            Dim dbaccess As DbaseService = DbaseService.getInstance()
            sqlStr = "update rsms set status = 2, opcircle = '" & mobCircle & "', opname = '" & mobOperator & "', dstmobileNo = '" & dstmobileNo & "', resprectime = '" & RespTime & "' where mobileNo = '+" & mobNo & "' and otpval = '" & rOTP & "' and status = 0"
            dbaccess.insertUpdateDelete(sqlStr)

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-up_Usr_OTP", ex)
            logger.write2LogFile("Ex-up_Usr_OTP", sqlStr)
            Exit Sub
        End Try
    End Sub

    Public Function ReverseSMSStatus(ByVal usrMobNo As String, ByVal usrOTP As String) As String


        Dim sqlStr As String = ""
        Try


            Dim objSysConfig As New CSysConfig
            Dim RSMSInterval As String = objSysConfig.GetConfig("RSMSRespInterval")

            If RSMSInterval = Nothing Then
                RSMSInterval = 2
            End If

            Dim dbaccess As DbaseService = DbaseService.getInstance()
            ' sqlStr = "select top 1 * from rsms where mobileNo = '+" & usrMobNo & "' and otpval = '" & usrOTP & "' and dateadd(n, 2,createdon) > getdate() and status = 2 order by createdon desc"
            sqlStr = "select top 1 * from rsms where mobileNo = '+" & usrMobNo.Trim() & "' and otpval = '" & usrOTP.Trim() & "' and dateadd(n, " & RSMSInterval & " ,createdon) > getdate() and status = 2 order by createdon desc"
            'sqlStr = "select top 1 * from rsms where mobileNo = '" & usrMobNo & "' and otpval = '" & usrOTP & "' and dateadd(n, " & RSMSInterval & " ,createdon) > getdate() and status = 2 order by createdon desc"

            Dim ds As DataSet = dbaccess.DsWithoutUpdate(sqlStr)

            If ds.Tables(0).Rows.Count > 0 Then
                Return "SUCCESS"
            Else
                Return "FAILURE"
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-ReverseSMSStatus", ex)
            logger.write2LogFile("Ex-ReverseSMSStatus", sqlStr)

            Return "FAILURE"
        End Try
    End Function

    Private Sub AddUserTbl(ByVal MAC As String, ByVal LoginExpTime As String)

        Dim SQL_query As String = ""
        Try


            Dim objdb As DbaseService = DbaseService.getInstance

            SQL_query = "delete from Users where MAC='" & MAC & "'"
            objdb.insertUpdateDelete(SQL_query)

            SQL_query = "insert into users(MAC,LoginTime, LoginExpTime) values('" & MAC & "',getdate(),'" & LoginExpTime & "')"
            objdb.insertUpdateDelete(SQL_query)

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-AddUserTbl", ex)
            logger.write2LogFile("Ex-AddUserTbl", SQL_query)

        End Try
    End Sub

    Public Function Add_MAC_ADC(ByVal MAC As String, ByVal Plan_Time As String, ByVal BandUp As String, ByVal BandDown As String, ByVal GN As String) As String
        Dim XML_Str, AddResp As String
        Dim RXML As String = ""


        Dim IdleTimeout As String = Trim(ConfigurationManager.AppSettings("ADCIdleTimeOut"))
        Dim ADCVlanid As String = Trim(ConfigurationManager.AppSettings("ADCVlanid"))

        If ADCVlanid = "" Or ADCVlanid = Nothing Then
            ADCVlanid = ""
        End If


        XML_Str = "<MADC CMD='ADDMAC'>" &
                       "<SUB_MAC>" & MAC & "</SUB_MAC>" &
                       "<SUB_USER_NAME>" & GN & "</SUB_USER_NAME>" &
                       "<EXP_TIME>" & Plan_Time & "</EXP_TIME>" &
                       "<BANDWIDTH_UP>" & BandUp & "000" & "</BANDWIDTH_UP>" &
                       "<BANDWIDTH_DOWN>" & BandDown & "000" & "</BANDWIDTH_DOWN>" &
                       "<IDLETIMEOUT>" & IdleTimeout & "</IDLETIMEOUT>" &
                       "<SUB_PORTAL_ID></SUB_PORTAL_ID>" &
                       "<SUB_TRANS_ID></SUB_TRANS_ID>" &
                       "<SUB_VLAN>" & ADCVlanid & "</SUB_VLAN>" &
                  "</MADC>"

        AddResp = Cmd_ADC(XML_Str, RXML, MAC)
        If (AddResp = "OK") Then
            Add_MAC_ADC = "Success"
        Else
            Add_MAC_ADC = AddResp
        End If
    End Function

    Public Function Cmd_ADC(ByVal XMLCommand As String, ByVal ResXML As String, ByVal MAC As String) As String

        Dim ObjElog As LoggerService

        Dim ObjSysConfig As New CSysConfig
        Dim NomadixIP As String = Trim(ObjSysConfig.GetConfig("NomadixIP"))

        Dim XMLParser As New MSXML2.DOMDocument
        Dim XMLCom As New MSXML2.XMLHTTP
        Dim XML_addr, Nodx_Resp As String
        XML_addr = "http://" & NomadixIP & ":80/msensewebhandler/adclogincmd.php"
        XMLParser.async = False
        XMLParser.loadXML(XMLCommand)
        XMLCom.open("POST", XML_addr, False)

        Try
            XMLCom.send(XMLParser)
            XMLParser.async = False
            XMLParser.loadXML(XMLCom.responseText)
            Nodx_Resp = XMLParser.documentElement.attributes(0).text
            'errorlog.fsoLogFilew("XML Command :  " & XMLCommand)
            'errorlog.fsoLogFilew("XML Command Response:  " & XMLCom.responseText & vbCrLf)

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MAC, "================== ADC Command Started ==================" & vbCrLf _
                                    & Now() & " ADC URL: " & XML_addr & vbCrLf _
                                    & "--------------------  ADC Command: " & XMLCommand & vbCrLf _
                                    & "--------------------  ADC Response: " & XMLCom.responseText & vbCrLf)

            If (Nodx_Resp = "ERROR") Then
                'Check error and Return the needful information
                Nodx_Resp = XMLParser.getElementsByTagName("ERR_NO").item(0).text & ":" & XMLParser.getElementsByTagName("ERR_DESC").item(0).text
                Cmd_ADC = Nodx_Resp
            Else
                Cmd_ADC = Nodx_Resp
            End If
        Catch ex As Exception
            Cmd_ADC = ex.Message.ToString & XML_addr & ex.Source.ToString
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile(MAC, ex)

            Exit Function
        Finally
            XMLParser = Nothing
            XMLCom = Nothing
        End Try

    End Function

    Public Function Bandwidth_ADC(ByVal MAC As String, ByVal BandUp As String, ByVal BandDown As String) As String
        Dim XML_Str, AddResp, PTime As String
        Dim RXML As String = ""


        XML_Str = "<MADC CMD='SETBANDWIDTH'>" &
                                "<SUB_MAC>" & MAC & "</SUB_MAC>" &
                                "<BANDWIDTH_UP>" & BandUp & "000" & "</BANDWIDTH_UP>" &
                                "<BANDWIDTH_DOWN>" & BandDown & "000" & "</BANDWIDTH_DOWN>" &
                                "<SUB_PORTAL_ID></SUB_PORTAL_ID>" &
                                "<SUB_TRANS_ID></SUB_TRANS_ID>" &
                      "</MADC>"

        AddResp = Cmd_ADC(XML_Str, RXML, MAC)
        If (AddResp = "OK") Then
            Bandwidth_ADC = "Success"
        Else
            Bandwidth_ADC = AddResp
        End If
    End Function

    Public Sub AddGuestSMSSentInfo(ByVal Guestid As String, ByVal MobileNo As String, ByVal OTP As String, ByVal SMSSendTime As Date)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim dbService As DbaseService = DbaseService.getInstance()
        Dim id As String
        Try
            sql_query = "Insert INTO SMSResponse(SMSCouponId,SMSOTP,SMSMobileNo,SMSSendTime) VALUES('" & Guestid & "','" & OTP & "', '" & MobileNo & "', '" & SMSSendTime & "')"
            objDbase.insertUpdateDelete(sql_query)
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-AddSMSSentInfo", ex)

            logger.write2LogFile("EX-AddSMSSentInfo", sql_query)
            Exit Sub
        End Try

    End Sub

    Public Sub UpdateGuestSMSResponse(ByVal MobileNo As String, ByVal Password As String, ByVal SMSResponse As String, ByVal SendStatus As Integer, ByVal SMSSendTime As Date)
        Dim sql_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim GuestId As String = ""

        If SMSResponse <> "" Or SMSResponse <> Nothing Then
            SMSResponse = SMSResponse.Replace("'", "''")
        Else
            SMSResponse = "NA"
        End If
        Try
            sql_query = "SELECT GuestId FROM guest WHERE GuestCFA1 = '" & MobileNo & "' AND GuestCFA2 = '" & Password & "'"
            GuestId = objDbase.scalarquery(sql_query)
            If GuestId <> Nothing Then
                objDbase = DbaseService.getInstance
                sql_query = "UPDATE SMSResponse SET SMSResMsg = '" & SMSResponse & "', SMSRespReceivedTime = '" & Now() & "', SMSSendStatus = " & SendStatus & " WHERE SMSCouponid = '" & GuestId & "' AND SMSSendTime='" & SMSSendTime & "'"
                objDbase.insertUpdateDelete(sql_query)
            End If
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateSMSResponse", ex)

            logger.write2LogFile("EX-UpdateSMSResponse", sql_query)

            Exit Sub
        End Try
    End Sub

    Public Function getradiusIsManuallyAddedMAC(ByVal MAC As String) As DataSet

        Try

            Dim SQL_query As String
            Dim IsAvilMAC As String = ""
            Dim AccessTime, UsageSec As Long
            Dim AddMACTime As DateTime
            Dim loginExpiryTime, DelMACDeleteOn As DateTime

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance
            Dim DS As DataSet


            SQL_query = "SELECT AddRadiusUN, AddRadiusPwd FROM addmac WHERE addmacaddress='" & MAC & "' order by addmaccreatedon desc"
            DS = objDbase.DsWithoutUpdate(SQL_query)


            Return DS



        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-getradiusIsManuallyAddedMAC", ex)
            Exit Function
        End Try


    End Function

End Class
