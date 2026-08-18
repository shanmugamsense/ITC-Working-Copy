Imports System.Data.Odbc
Imports System.Configuration
Imports TekRadiusV1


Public Class FIASPMSWithMiFiV1
    Implements IPMSService

    Const PMSName As String = "ADC"
    Const PMSVersion As String = "1.2"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin


        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim ObjPlan As New CPlan

        Dim objElog As LoggerService
        objElog = LoggerService.gtInstance


        Try
            objElog.write2LogFile("surya", "newlogin")

        Catch ex As Exception

        End Try




        Dim ObjSysConfig As New CSysConfig
     

        '----------------------- START Blocked Room -------------------------------------
        Dim EnableRNBlock As String = Trim(ObjSysConfig.GetConfig("EnableRoomBlock"))

        If UCase(EnableRNBlock) = "YES" Then
            Dim ObjBlockRoom As BlockRoom
            ObjBlockRoom = BlockRoom.getInstance

            If ObjBlockRoom.IsBlocked(userContext.roomNo) Then
                Return "ROOM BLOCKED"
            End If
        End If
        '----------------------- END Blocked Room ------------------------------------------

        Dim AuthStatus As Boolean = doAuth(userContext)


        '----------------------- START FREE ROOM ACCESS  -------------------------------------
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)
        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE
        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
        End If
        '----------------------- END FREE ROOM ACCESS  -------------------------------------

        If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

        '  Dim objPlan As New CPlan
        If ObjPlan.getPlaninfo(userContext.selectedPlanId) = False Then

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)

            Return "Sorry for the inconvenience please call our Cyber Support"
        End If


        If AuthStatus Then

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " --- New Login Process ---------" & vbCrLf _
                              & "-----------------------  Plan: " & userContext.selectedPlanId & vbCrLf)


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

            ''$RadUN =  $projectName . "_" . $mobNo . "_". $randomString . "_" . $mydate;
            Dim projectName As String = "tsk"
            userContext.item("elinaid") = projectName & "_" & T_Uid & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
            userContext.item("elinapwd") = T_Uid.Trim


            '----------- START Upper Case ---------------
            userContext.item("elinaid") = UCase(userContext.item("elinaid"))
            userContext.item("elinapwd") = UCase(userContext.item("elinapwd"))
            '----------- END Upper Case ---------------

            Dim Temp_userId As String = userContext.item("elinaid")
            Dim Temp_Pwd As String = userContext.item("elinapwd")

            '---------------- END Create userid and password for freeradius  ----

            ObjPlan.getPlaninfo(userContext.selectedPlanId)

            Dim accessTime As String
            accessTime = ObjPlan.planTime


            Dim IsEnableBandwidth As String = Trim(ObjSysConfig.GetConfig("IsEnableBandwidth"))
            Dim BandwidthUpDwn As String = ConfigurationManager.AppSettings("BandwidthUpDwn")

            If BandwidthUpDwn = "" Or BandwidthUpDwn = Nothing Then
                BandwidthUpDwn = "group1"
            End If

            Dim RadiusType As String = ConfigurationManager.AppSettings("RadiusType")

            If UCase(RadiusType) = "TEKRADIUS" Then

                Dim occurence As Integer

                Dim planValidity As Long
                Dim Bandwidth As Integer
                Dim BandwidthDwn As Integer
                Dim BandwidthUp As Integer

                Dim obj_tekRadius As TekRadius
                obj_tekRadius = TekRadius.getInstance

                Dim TotalUsers As String = ObjSysConfig.GetConfig("TotalConcurUsers")
                Dim RadiusProfileByMAC As String = Trim(ObjSysConfig.GetConfig("RadiusProfileByMAC"))
                Dim IsFindGuestNoOfStay As String = Trim(ObjSysConfig.GetConfig("IsFindGuestNoOfStay"))

                If (UCase(RadiusProfileByMAC) = "YES") Then

                    Dim MAC As String = userContext.machineId
                    Dim MACWithColen As String = ""
                    If (MAC <> "" And MAC.Length = 12) Then
                        MACWithColen = MAC.Substring(0, 2) & ":" & MAC.Substring(2, 2) & ":" & MAC.Substring(4, 2) & ":" & MAC.Substring(6, 2) & ":" & MAC.Substring(8, 2) & ":" & MAC.Substring(10, 2)
                    End If

                    '----------- START Upper Case ---------------
                    userContext.item("elinaid") = UCase(MACWithColen)
                    userContext.item("elinapwd") = UCase(MACWithColen)
                    '----------- END Upper Case ---------------
                End If

                occurence = obj_tekRadius.Check_user(userContext.item("elinaid"))


                If UCase(IsFindGuestNoOfStay) = "YES" Then

                    Dim NoofDays As String = userContext.item("noofdays")
                    Dim T_NoofDays As Integer

                    If NoofDays = "" Or NoofDays = Nothing Then
                        T_NoofDays = 1
                    Else
                        T_NoofDays = CInt(NoofDays)
                    End If

                    accessTime = T_NoofDays * 86400
                    planValidity = accessTime
                Else
                    planValidity = ObjPlan.planValidity
                End If


                BandwidthDwn = ObjPlan.planBWDN
                BandwidthUp = ObjPlan.planBWUP


                If (UCase(RadiusProfileByMAC) = "YES") Then

                    If occurence < 1 Then

                        If (UCase(RadiusProfileByMAC) = "YES") Then

                            If UCase(IsEnableBandwidth) = "YES" Then



                                obj_tekRadius.adduser_TekRedius(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers, BandwidthDwn, BandwidthUp)
                            Else
                                obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers)
                            End If

                            'Add Device Details 
                            objLogInOut.AddDeviceDetails(userContext.item("grcid"), userContext.machineId, userContext.machineId)

                            objElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                                   & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                   & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                                                   & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                                   & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                                   & "-------------------- Successfully inserted" & vbCrLf)

                        Else
                            If UCase(IsEnableBandwidth) = "YES" Then
                                obj_tekRadius.adduser_TekRedius(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers, BandwidthDwn, BandwidthUp)
                            Else
                                obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers)
                            End If

                            objElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                                   & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                   & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                                                   & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                                   & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                                   & "-------------------- Successfully inserted" & vbCrLf)

                        End If




                    Else

                        objElog.write2LogFile(userContext.userId, Now() & " -- Username Available in Radius -- Username : " & userContext.item("elinaid") & vbCrLf)

                        'here check the MAC remaining time
                        Dim loginTime, RadExpiryTime As DateTime
                        loginTime = Now

                        Dim Rad_validity As Long
                        Rad_validity = obj_tekRadius.Get_user_Validity(userContext.item("elinaid"))
                        RadExpiryTime = DateAdd(DateInterval.Second, Rad_validity, loginTime)

                        If (RadExpiryTime <= Now) Then

                            objElog.write2LogFile(userContext.userId, Now() & " -- MAC Deleted from Radius -- Username : " & userContext.item("elinaid") & vbCrLf)

                            obj_tekRadius.DeleteRadProfile(userContext.item("elinaid"))

                            If UCase(IsEnableBandwidth) = "YES" Then
                                obj_tekRadius.adduser_TekRedius(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers, BandwidthDwn, BandwidthUp)
                            Else
                                obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers)
                            End If

                            'Add Device Details 
                            objLogInOut.AddDeviceDetails(userContext.item("grcid"), userContext.machineId, userContext.machineId)


                            objElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                                   & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                   & "-------------------- Radius Password: " & userContext.item("elinaid") & vbCrLf _
                                                   & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                                   & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                                   & "-------------------- Successfully inserted" & vbCrLf)

                        Else
                            objElog.write2LogFile(userContext.userId, Now() & " -- Radius Already Existing and Validity Available" & vbCrLf _
                                                    & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                    & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf)


                            If UCase(IsEnableBandwidth) = "YES" Then
                                obj_tekRadius.adduser_TekRedius(Temp_userId, Temp_Pwd, accessTime, planValidity, TotalUsers, BandwidthDwn, BandwidthUp)
                            Else
                                obj_tekRadius.adduser(Temp_userId, Temp_Pwd, accessTime, planValidity, TotalUsers)
                            End If

                            '----------- START Upper Case ---------------
                            userContext.item("elinaid") = UCase(Temp_userId)
                            userContext.item("elinapwd") = UCase(Temp_Pwd)

                            objElog.write2LogFile(userContext.userId, Now() & " -- Already MAC Existing in Radius and Validity also Available" & vbCrLf _
                                                   & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                   & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                                                   & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                                   & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                                   & "-------------------- Successfully inserted" & vbCrLf)
                        End If
                        
                    End If

                Else

                    If occurence < 1 Then


                        If UCase(IsEnableBandwidth) = "YES" Then
                            obj_tekRadius.adduser_TekRedius(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, planValidity, TotalUsers, BandwidthDwn, BandwidthUp)
                        Else
                            obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, planValidity, TotalUsers)
                        End If

                        objElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                               & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                               & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                                               & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                               & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                               & "-------------------- Successfully inserted" & vbCrLf)

                    Else

                        objElog.write2LogFile(userContext.userId, Now() & " -- Radius Already Existing" & vbCrLf _
                                                    & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                    & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf)
                    End If

                End If
               

            Else

                Dim i As Integer
                For i = 0 To 100

                    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                        objElog.write2LogFile(userContext.password, Now() & " --- IsAvilRadcheck ---------" & vbCrLf)
                    Else
                        objElog.write2LogFile(userContext.userId, Now() & " --- IsAvilRadcheck ---------" & vbCrLf)
                    End If


                    If IsAvilRadcheck(userContext.item("elinaid")) = False Then

                        userContext.item("elinaid") = userContext.roomNo & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")

                    Else
                        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                            InsertUserRT(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.password)

                            InsertRadReply(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.password)

                            If UCase(IsEnableBandwidth) = "YES" Then
                                mysql_insertusergroup(userContext.item("elinaid"), BandwidthUpDwn, userContext.password)
                            End If

                        Else
                            InsertUserRT(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)

                            '--------- Insert RadReply table
                            InsertRadReply(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, userContext.roomNo)


                            If UCase(IsEnableBandwidth) = "YES" Then
                                mysql_insertusergroup(userContext.item("elinaid"), BandwidthUpDwn, userContext.roomNo)
                            End If

                        End If

                        Exit For

                    End If
                Next
            End If



            objGuest = GuestService.getInstance
            objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))

            Return "SUCCESS"

        Else
            'Guest infomation not present in database 
            Dim tmsg As String
            tmsg = "INVALID CREDENTIAL"

            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, tmsg)

            Dim objMail As MailService
            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.RREGLF)

            Return tmsg
        End If


    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin


        Dim objSysConfig As New CSysConfig
        Dim ObjElog1 As LoggerService

        Try
            ObjElog1 = LoggerService.gtInstance
            ObjElog1.write2LogFile("surya", "relogin")

        Catch ex As Exception

        End Try





        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))
        Dim IsFindGuestNoOfStay As String = Trim(objSysConfig.GetConfig("IsFindGuestNoOfStay"))

        If UCase(InetAftChkOut) = "NO" Then
            Dim AuthStatus As Boolean
            AuthStatus = doAuth(userContext) '-- Authentication with RoomNo. and LastName

            If AuthStatus = False Then
                Return "CHECKOUT"
            End If

        End If
        ' --------------------END If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----


        ObjElog1 = LoggerService.gtInstance
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --- Re-Login Process --------- ")


        userContext.item("serviceaccess") = SERVICETYPE.CHARGED
        Dim objGuest As GuestService

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        '--------- START get Planid from plans table ---------------
        Dim objPlan2 As New CPlan
        Dim MaxDevLimit, MaxMACLimit As String
        objPlan2.getPlaninfo(userContext.item("planid"), "", "")
        MaxDevLimit = objPlan2.TotalConCurrentDev
        MaxMACLimit = MaxDevLimit
        '--------- END get Planid from plans table -----------------

        If userContext.pmsVersion = "9.1.2" Then  '------- Device Limitation 
            If userContext.item("loginbycookie") = False Then

                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    ObjElog1 = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                        ObjElog1.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                        userContext.item("devreachmsg") = "MAXDEVREACHED"

                        Return "MAXDEVREACHED"
                    Else
                        ObjElog1.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)

                    End If
                End If

            End If
        ElseIf userContext.pmsVersion = "9.1.3" Then '------- MAC Limitation

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"

                ObjElog1 = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                    ObjElog1.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                    userContext.item("devreachmsg") = "MAXMACREACHED"

                    Return "MAXMACREACHED"
                Else
                    ObjElog1.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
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

        Dim RadiusType As String = ConfigurationManager.AppSettings("RadiusType")

        If UCase(RadiusType) = "TEKRADIUS" Then

            Dim occurence As Integer

            Dim planValidity As Long
            Dim Bandwidth As Integer
            Dim BandwidthDwn As Integer
            Dim BandwidthUp As Integer

            '  Dim objPlan As New CPlan
            If objPlan.getPlaninfo(userContext.item("planid")) = False Then


                ObjElog1.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)

                Return "Sorry for the inconvenience please call our Cyber Support"
            End If

            planValidity = accessTime

            BandwidthDwn = objPlan.planBWDN
            BandwidthUp = objPlan.planBWUP


            Dim RadiusProfileByMAC As String = Trim(objSysConfig.GetConfig("RadiusProfileByMAC"))


            Dim obj_tekRadius As TekRadius
            obj_tekRadius = TekRadius.getInstance

            Dim TotalUsers As String = objSysConfig.GetConfig("TotalConcurUsers")
            Dim IsEnableBandwidth As String = Trim(objSysConfig.GetConfig("IsEnableBandwidth"))


            ''----------- START Upper Case ---------------
            'userContext.item("elinaid") = UCase(userContext.machineId)
            'userContext.item("elinapwd") = UCase(userContext.machineId)
            ''----------- END Upper Case ---------------

            Dim MAC As String = userContext.machineId
            Dim MACWithColen As String = ""
            If (MAC <> "" And MAC.Length = 12) Then
                MACWithColen = MAC.Substring(0, 2) & ":" & MAC.Substring(2, 2) & ":" & MAC.Substring(4, 2) & ":" & MAC.Substring(6, 2) & ":" & MAC.Substring(8, 2) & ":" & MAC.Substring(10, 2)
            End If

            '----------- START Upper Case ---------------
            userContext.item("elinaid") = UCase(MACWithColen)
            userContext.item("elinapwd") = UCase(MACWithColen)
            '----------- END Upper Case ---------------

            occurence = obj_tekRadius.Check_user(userContext.item("elinaid"))

            If occurence < 1 Then

                If (UCase(RadiusProfileByMAC) = "YES") Then

                    If UCase(IsEnableBandwidth) = "YES" Then
                        obj_tekRadius.adduser_TekRedius(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers, BandwidthDwn, BandwidthUp)
                    Else
                        obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers)
                    End If

                    'Add Device Details 
                    objLogInOut.AddDeviceDetails(userContext.item("grcid"), userContext.machineId, userContext.machineId)

                    ObjElog1.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                           & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                           & "-------------------- Radius Password: " & userContext.item("elinaid") & vbCrLf _
                                           & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                           & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                           & "-------------------- Successfully inserted" & vbCrLf)

                End If

                objGuest = GuestService.getInstance
                objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))


            Else

                ObjElog1.write2LogFile(userContext.userId, Now() & " -- Username Available in Radius -- Username : " & userContext.item("elinaid") & vbCrLf)

                'here check the MAC remaining time
                Dim loginTime, RadExpiryTime As DateTime
                loginTime = Now

                Dim Rad_validity As Long
                Rad_validity = obj_tekRadius.Get_user_Validity(userContext.item("elinaid"))
                RadExpiryTime = DateAdd(DateInterval.Second, Rad_validity, loginTime)

                If (RadExpiryTime <= Now) Then

                    ObjElog1.write2LogFile(userContext.userId, Now() & " -- MAC Deleted from Radius -- Username : " & userContext.item("elinaid") & vbCrLf)

                    obj_tekRadius.DeleteRadProfile(userContext.item("elinaid"))

                    If UCase(IsEnableBandwidth) = "YES" Then
                        obj_tekRadius.adduser_TekRedius(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers, BandwidthDwn, BandwidthUp)


                    Else
                        obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers)
                    End If

                    'Add Device Details 
                    objLogInOut.AddDeviceDetails(userContext.item("grcid"), userContext.machineId, userContext.machineId)


                    ObjElog1.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                           & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                           & "-------------------- Radius Password: " & userContext.item("elinaid") & vbCrLf _
                                           & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                           & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                           & "-------------------- Successfully inserted" & vbCrLf)


                    objGuest = GuestService.getInstance
                    objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))


                Else

                    ObjElog1.write2LogFile(userContext.userId, Now() & " --TT Radius Already Existing and Validity Available" & vbCrLf _
                                            & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                            & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf)


                    Dim id As String = userContext.item("elinaid")
                    Dim pid As String = userContext.item("elinapwd")



                    objGuest = GuestService.getInstance
                    ' objGuest.GetElinaUsrIdAndPwd(userContext)


                    Dim obj_tekRadius1 As TekRadius
                    obj_tekRadius1 = TekRadius.getInstance
                    Dim temp_username As String = userContext.item("elinaid")
                    obj_tekRadius1.UpdateUser(temp_username, accessTime)


                    ObjElog1.write2LogFile(userContext.userId, Now() & " --PP Radius" & vbCrLf _
                                                & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                                                & "-------------------- Radius RemainingTime  : " & accessTime & vbCrLf _
                                                & "-------------------- Successfully Updated" & vbCrLf)





                End If

            End If


        Else
            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password

                '--------- Update RadReply table
                UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.password)
            Else
                '--------- Update RadReply table
                UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
            End If
            '---------------- END Get UserId and password for re-login  ----
        End If




        ''-----------------------------------------

        'objGuest = GuestService.getInstance
        'objGuest.GetElinaUsrIdAndPwd(userContext)



        'Dim RadiusType As String = ConfigurationManager.AppSettings("RadiusType")

        'If UCase(RadiusType) = "TEKRADIUS" Then

        '    Dim obj_tekRadius1 As TekRadius
        '    obj_tekRadius1 = TekRadius.getInstance
        '    Dim temp_username As String = userContext.item("elinaid")
        '    obj_tekRadius1.UpdateUser(temp_username, accessTime)


        '    ObjElog1.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
        '                                & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
        '                                & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
        '                                & "-------------------- Radius RemainingTime  : " & accessTime & vbCrLf _
        '                                & "-------------------- Successfully Updated" & vbCrLf)
        'Else
        '    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password

        '        '--------- Update RadReply table
        '        UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.password)
        '    Else
        '        '--------- Update RadReply table
        '        UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
        '    End If
        '    '---------------- END Get UserId and password for re-login  ----
        'End If



        Return "SUCCESS"


    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth


        Dim sqlQuery, Guestname As String
        Dim Result As String = ""
        Dim NoofDays As Long = 0

        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim Ds As DataSet
        Dim objSysconfig As New CSysConfig

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Guestname = Replace(userContext.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "SELECT guestid, GuestName, GuestFirstName, GuestLanguage, GuestChkInTime, GuestExpChkOutTime, GuestCFA0, GuestCFA1, GuestCFA2, GuestCFA3, GuestCFA4, GuestTitle, GuestVIPStatus, GuestRegCode, GuestSharerStatus, GuestNoBillPost, GuestProfile FROM guest WHERE (GuestRoomNo = '" & userContext.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A' order by guestid desc"

        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then

            If userContext.item("grcid") = Nothing Then ' For Re-logintime get the Remaining time guest id only, dont get new check-in guestid
                userContext.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")
            End If

            userContext.item("guestname") = Ds.Tables(0).Rows(0).Item("GuestName")

            ' --- START Changes for simplified login, for save to centralized server -- Used in Regiser.aspx page
            If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestFirstName")) Then
                userContext.item("firstname") = Ds.Tables(0).Rows(0).Item("GuestFirstName")
            Else
                userContext.item("firstname") = ""
            End If

            If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestLanguage")) Then
                userContext.item("guestlang") = Ds.Tables(0).Rows(0).Item("GuestLanguage")
            Else
                userContext.item("guestlang") = ""
            End If

            If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime")) Then
                userContext.item("expcheckout") = Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime")
            Else
                userContext.item("expcheckout") = ""
            End If

            If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestChkInTime")) Then
                userContext.item("guestchkin") = Ds.Tables(0).Rows(0).Item("GuestChkInTime")
            Else
                userContext.item("guestchkin") = ""
            End If


            '-------------- START Give access based on CheckInTime and CheckOutTime ---------------
            Dim IsFindGuestNoOfStay As String = Trim(objSysconfig.GetConfig("IsFindGuestNoOfStay"))

            If UCase(IsFindGuestNoOfStay) = "YES" Then

                If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestChkInTime")) And Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime")) Then

                    If Ds.Tables(0).Rows(0).Item("GuestChkInTime") <> Nothing And Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime") <> Nothing Then

                        Dim FromDate As String = Now()
                        Dim FromDateArr() As String = FromDate.Split(" ")

                        Dim ToDate As String = Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime")
                        Dim ToDateArr() As String = ToDate.Split(" ")

                        Dim FromD As Date = FromDateArr(0)
                        Dim ToD As Date = ToDateArr(0)

                        NoofDays = DateDiff(DateInterval.Day, FromD, ToD) + Convert.ToInt32(Trim(objSysconfig.GetConfig("ExtendStay")))


                        '--------- START get LSG Plan --------------------------------------------------

                        objElog.write2LogFile(userContext.roomNo, Now() & " -- Number of Stay:" & NoofDays & vbCrLf)

                        If NoofDays > 0 Then
                            userContext.item("noofdays") = NoofDays
                        Else
                            userContext.item("noofdays") = "1"
                        End If



                    End If
                Else
                    objElog.write2LogFile(userContext.roomNo, Now() & " ==== GuestChkInTime or  GuestExpChkOutTime is EMPTY ==================" & vbCrLf)
                    userContext.item("noofdays") = "1"

                End If

            End If
            '-------------- END Give Access based on CheckInTime and CheckOutTime ---------------

            Result = "SUCCESS"
        Else
            Result = "FAILURE"
        End If

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userContext.roomNo, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                & "--------------------  Room Number: " & userContext.roomNo & vbCrLf _
                                & "--------------------  Last Name: " & userContext.guestName & vbCrLf _
                                & "--------------------  MAC: " & userContext.machineId & vbCrLf _
                                & "--------------------  Auth. Status: " & Result & vbCrLf _
                                & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)

        If UCase(Result) = "SUCCESS" Then
            Return True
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
        objDbase = DbaseService.getInstance

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

        Ctime = Now

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        '-------------------- START If Device limit reached, Forece to Call NEW login ---------
        If UCase(userContext.item("devreachmsg")) = "MAXDEVREACHED" Then

            If objLogInOut.MACBasedRT(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
                userContext.item("accessgrant") = Nothing
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

                Return 0

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call Re-Login " & vbCrLf)
            End If
        End If
        '-------------------- END If Device limit reached, Forece to Call NEW login ---------



        If userContext.item("loginbycookie") = True Then
            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
            "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                    "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        ElseIf objLogInOut.MACBasedRT(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
              "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
                      "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
        Else

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                         "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                 "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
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

    ''' <summary>
    ''' Check UserId availability in freeradius "Radcheck" table
    ''' </summary>
    ''' <param name="username"></param>
    ''' <returns></returns>
    ''' <remarks></remarks>
    Private Function IsAvilRadcheck(ByVal username As String) As Boolean

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")

        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            Dim ConnectionString As String

            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = DBConnection
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If



            Dim CommandText As String
            CommandText = "Select Count(*) as IsUsrExist from radcheck where username = '" & username & "' "
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsExistElinaUser = myCommand.ExecuteScalar()
            myConnection.Close()
            If IsExistElinaUser = 0 Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Throw ex

        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try

    End Function

    ''' <summary>
    ''' Insert Remaining time to freeradius - "radcheck" table
    ''' </summary>
    ''' <param name="user_name">UserId</param>
    ''' <param name="password">Password</param>
    ''' <param name="RT">AccessTime</param>
    ''' <param name="LogId">Log file Id</param>
    ''' <remarks>Used in NEW-Login only</remarks>
    Private Sub InsertUserRT(ByVal user_name As String, ByVal password As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String

            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = DBConnection
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            'CommandText = "insert into radcheck (username,attribute, op, value) values ('" & user_name & "','User-Password',':=','" & password & "'), " & _
            '                                    "('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            CommandText = "insert into radcheck (username,attribute, op, value) values ('" & user_name & "','User-Password',':=','" & password & "');"

            ObjElog.write2LogFile(Logid, Now() & "-- UserName: " & user_name & "---- Password: " & password & "----- Inserted in radcheck table " & vbCrLf)

            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.CommandText = CommandText
            myCommand.ExecuteNonQuery()
            myConnection.Close()

        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub

    Private Sub InsertRadReply(ByVal user_name As String, ByVal password As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try
            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = DBConnection
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()

            CommandText = "insert into radreply (username,attribute, op, value) values ('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            ObjElog.write2LogFile(Logid, Now() & "-- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Inserted in radreply table " & vbCrLf)

            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.CommandText = CommandText
            myCommand.ExecuteNonQuery()
            myConnection.Close()

        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub

    Private Sub mysql_insertusergroup(ByVal user_name As String, ByVal bmplanname As String, ByVal RoomNo As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try


            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = DBConnection
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "Select Count(*) as IsUserExist from radusergroup where username = '" & user_name & "'"
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsExistElinaUser = myCommand.ExecuteScalar()
            If IsExistElinaUser > 0 Then
                CommandText = "Update radusergroup set groupname = '" & bmplanname & "' where username = '" & user_name & "'"
                myCommand.CommandText = CommandText
                myCommand.ExecuteNonQuery()

                ObjElog.write2LogFile(RoomNo, Now() & "-- USERGROUP Table Started ------------------" & vbCrLf _
                                 & "-------------------- Updated usergroup UserName: " & user_name & vbCrLf _
                                  & "-------------------- Updated usergroup PlanName: " & bmplanname & vbCrLf)
            Else
                CommandText = "INSERT INTO radusergroup VALUES ('" & user_name & "','" & bmplanname & "',1);"
                myCommand.CommandText = CommandText
                myCommand.ExecuteNonQuery()

                ObjElog.write2LogFile(RoomNo, Now() & "-- USERGROUP Table Started ------------------" & vbCrLf _
                                  & "-------------------- Inserted usergroup UserName: " & user_name & vbCrLf _
                                   & "-------------------- Inserted usergroup PlanName: " & bmplanname & vbCrLf)
            End If
            myConnection.Close()
        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Sub

    Private Sub UpdateRadReplyRT(ByVal user_name As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = DBConnection
            Else
                ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384
            End If


            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "update radreply set value = '" & RT & "' where username = '" & user_name & "' and attribute = 'Session-Timeout'"

            ObjElog.write2LogFile(Logid, Now() & "-- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Updated in radreply table " & vbCrLf)

            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            myCommand.CommandText = CommandText
            myCommand.ExecuteNonQuery()
            myConnection.Close()

        Catch ex As Exception
            Throw ex
        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try

    End Sub

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class