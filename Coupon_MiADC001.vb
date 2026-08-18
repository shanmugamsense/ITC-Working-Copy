Imports System.Data.Odbc
Imports System.Configuration
Imports TekRadiusV1

''' <summary>
''' Coupon with SMS Authendication
''' </summary>
''' <remarks>
''' Version: 001 
''' Supports BelAir 20E AP Ericssion Ltd
''' </remarks>

Public Class Coupon_MiADC001
    Implements IPMSService


    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim ObjPlan As New CPlan

        Dim ObjSysConfig As New CSysConfig

        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Dim ElinaAutoUsername As String

        If doAuth(userContext) Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            If userContext.item("logunorpwd") <> "androidos" Then '--------- Dont Coupon Expired or Not

                If userContext.item("usertype") = EUSERTYPE.COUPON Then
                    objGuest = GuestService.getInstance
                    If userContext.item("couponcount") <= 0 Or Not objGuest.isValidCoupon(userContext) Then
                        objMail = MailService.getInstance
                        objMail.SendAdminMail(userContext, ErrTypes.CExp)
                        Return "COUPON EXPIRED"

                    End If
                End If

            End If

          

            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance

            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password

                ObjElog.write2LogFile(userContext.password, Now() & " --------- New Login Process ---------" & vbCrLf _
                                  & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)
            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " --------- New Login Process ---------" & vbCrLf _
                                  & "--------------------  Plan: " & userContext.selectedPlanId & vbCrLf)
            End If



            ObjPlan.getPlaninfo(userContext.selectedPlanId)

            Dim BandwidthUpDwn As String
            Dim accessTime As String
            accessTime = ObjPlan.planTime
            BandwidthUpDwn = ObjPlan.planBWDN

            '---------------- START Create userid and password for freeradius  ----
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
                Dim projectName As String = "tsk"

                userContext.item("elinaid") = projectName & "_" & T_Uid & "_" & ElinaAutoUsername & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                userContext.item("elinapwd") = T_Uid.Trim

            End If

            '----------- START Upper Case ---------------
            userContext.item("elinaid") = UCase(userContext.item("elinaid"))
            userContext.item("elinapwd") = UCase(userContext.item("elinapwd"))
            '----------- END Upper Case ---------------

            Dim Temp_userId As String = userContext.item("elinaid")
            Dim Temp_Pwd As String = userContext.item("elinapwd")

            Dim IsEnableBandwidth As String = Trim(ObjSysConfig.GetConfig("IsEnableBandwidth"))
            Dim IsBelAirAP As String = Trim(ObjSysConfig.GetConfig("IsBelAirAP"))

            ' Dim BandwidthUpDwn As String = ConfigurationSettings.AppSettings("BandwidthUpDwn")

            If BandwidthUpDwn = "" Or BandwidthUpDwn = Nothing Then
                BandwidthUpDwn = "group1"
            End If

            Dim RadiusType As String = ConfigurationManager.AppSettings("RadiusType")

            If UCase(RadiusType) = "TEKRADIUS" Then
                Dim occurence As Integer

                Dim planValidity As Long
                Dim BandwidthDwn As Integer
                Dim BandwidthUp As Integer
                BandwidthDwn = ObjPlan.planBWDN
                BandwidthUp = ObjPlan.planBWUP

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

                BandwidthDwn = ObjPlan.planBWDN
                BandwidthUp = ObjPlan.planBWUP
                planValidity = ObjPlan.planValidity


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

                            ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                                   & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                   & "-------------------- Radius Password: " & userContext.item("elinaid") & vbCrLf _
                                                   & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                                   & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                                   & "-------------------- Successfully inserted" & vbCrLf)

                        Else
                            If UCase(IsEnableBandwidth) = "YES" Then
                                obj_tekRadius.adduser_TekRedius(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, planValidity, TotalUsers, BandwidthDwn, BandwidthUp)
                            Else
                                obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, planValidity, TotalUsers)
                            End If

                            ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                                   & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                   & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                                                   & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                                   & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                                   & "-------------------- Successfully inserted" & vbCrLf)

                        End If

                    Else

                        ObjElog.write2LogFile(userContext.userId, Now() & " -- Username Available in Radius -- Username : " & userContext.item("elinaid") & vbCrLf)

                        'here check the MAC remaining time
                        Dim loginTime, RadExpiryTime As DateTime
                        loginTime = Now

                        Dim Rad_validity As Long
                        Rad_validity = obj_tekRadius.Get_user_Validity(userContext.item("elinaid"))
                        RadExpiryTime = DateAdd(DateInterval.Second, Rad_validity, loginTime)

                        If (RadExpiryTime <= Now) Then

                            ObjElog.write2LogFile(userContext.userId, Now() & " -- MAC Deleted from Radius -- Username : " & userContext.item("elinaid") & vbCrLf)

                            obj_tekRadius.DeleteRadProfile(userContext.item("elinaid"))

                            If UCase(IsEnableBandwidth) = "YES" Then
                                obj_tekRadius.adduser_TekRedius(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers, BandwidthDwn, BandwidthUp)
                            Else
                                obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinaid"), accessTime, planValidity, TotalUsers)
                            End If

                            'Add Device Details 
                            objLogInOut.AddDeviceDetails(userContext.item("grcid"), userContext.machineId, userContext.machineId)


                            ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                                   & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                   & "-------------------- Radius Password: " & userContext.item("elinaid") & vbCrLf _
                                                   & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                                   & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                                   & "-------------------- Successfully inserted" & vbCrLf)

                        Else
                            ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius Already Existing and Validity Available" & vbCrLf _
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

                            ObjElog.write2LogFile(userContext.userId, Now() & " -- Already MAC Existing in Radius and Validity also Available" & vbCrLf _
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

                        ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                                               & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                               & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                                               & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                                               & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                                               & "-------------------- Successfully inserted" & vbCrLf)

                    Else

                        ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius Already Existing" & vbCrLf _
                                                    & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                    & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf)
                    End If

                End If

                'If (UCase(RadiusProfileByMAC) = "YES") Then

                'End If

                'If occurence < 1 Then

                '    If UCase(IsEnableBandwidth) = "YES" Then

                '        obj_tekRadius.adduser_TekRedius(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, planValidity, TotalUsers, BandwidthUp, BandwidthDwn)
                '        '' obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, planValidity, TotalUsers, Bandwidth)
                '    Else
                '        obj_tekRadius.adduser(userContext.item("elinaid"), userContext.item("elinapwd"), accessTime, planValidity, TotalUsers)
                '    End If


                '    ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
                '                                & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                '                                & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                '                                & "-------------------- Bandwidth Down : " & BandwidthDwn & vbCrLf _
                '                                & "-------------------- Bandwidth UP   : " & BandwidthUp & vbCrLf _
                '                                & "-------------------- Successfully inserted" & vbCrLf)
                'Else

                '    ObjElog.write2LogFile(userContext.userId, Now() & " -- Radius Already Existing" & vbCrLf _
                '                                & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                '                                & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf)
                'End If
                ''''''''''Here I have to conform user name success fully inserted or not

            Else

                Dim i As Integer
                For i = 0 To 100

                    If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                        ObjElog.write2LogFile(userContext.password, Now() & " --- IsAvilRadcheck ---------" & vbCrLf)
                    Else
                        ObjElog.write2LogFile(userContext.userId, Now() & " --- IsAvilRadcheck ---------" & vbCrLf)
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

            '---------------- END Create userid and password for freeradius  ----

            Return "Success"
        Else
            'coupon not available write the code to diaply error msg 
            Dim tmsg As String

            If userContext.item("errormsg") = "Coupon Not Active" Then
                tmsg = "Coupon Not Active"
            Else
                tmsg = "Invalid User Id / Password.Try again."
            End If

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.CLF)


            Return tmsg

        End If
    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim objSysConfig As New CSysConfig


        Dim ObjElog1 As LoggerService
        ObjElog1 = LoggerService.gtInstance

        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- Re-Login Process --------- ")


        userContext.item("serviceaccess") = SERVICETYPE.CHARGED
        Dim objGuest As GuestService

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        If userContext.pmsVersion = "9.4.2" Then  '------- Device Limitation

            If userContext.item("loginbycookie") = False Then

                '--------- START get Planid from plans table ---------------
                Dim objPlan2 As New CPlan
                Dim MaxDevLimit As String
                objPlan2.getPlaninfo(userContext.item("planid"), "", "")
                MaxDevLimit = objPlan2.TotalConCurrentDev
                '--------- END get Planid from plans table -----------------

                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                            ObjElog.write2LogFile(userContext.password, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                        Else
                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                        End If

                        Return "MAXDEVREACHED"
                    Else

                        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                            ObjElog.write2LogFile(userContext.password, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                        Else
                            ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                        End If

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
        ObjElog1.write2LogFile(userContext.roomNo, Now() & " --------- RemainingTime:" & accessTime)

        'objGuest = GuestService.getInstance
        'objGuest.GetElinaUsrIdAndPwd(userContext)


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

                    ObjElog1.write2LogFile(userContext.userId, Now() & " MM-- Radius Already Existing and Validity Available" & vbCrLf _
                                            & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                            & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf)


                    objGuest = GuestService.getInstance
                    'objGuest.GetElinaUsrIdAndPwd(userContext)


                    Dim obj_tekRadius1 As TekRadius
                    obj_tekRadius1 = TekRadius.getInstance
                    Dim temp_username As String = userContext.item("elinaid")
                    obj_tekRadius1.UpdateUser(temp_username, accessTime)


                    ObjElog1.write2LogFile(userContext.userId, Now() & " --CC Radius" & vbCrLf _
                                                & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
                                                & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
                                                & "-------------------- Radius RemainingTime  : " & accessTime & vbCrLf _
                                                & "-------------------- Successfully Updated" & vbCrLf)

                End If

            End If

            'Dim obj_tekRadius As TekRadius
            'obj_tekRadius = TekRadius.getInstance
            'Dim temp_username As String = userContext.item("elinaid")
            'obj_tekRadius.UpdateUser(temp_username, accessTime)


            'ObjElog1.write2LogFile(userContext.userId, Now() & " -- Radius" & vbCrLf _
            '                            & "-------------------- Radius Username: " & userContext.item("elinaid") & vbCrLf _
            '                            & "-------------------- Radius Password: " & userContext.item("elinapwd") & vbCrLf _
            '                            & "-------------------- Radius RemainingTime  : " & accessTime & vbCrLf _
            '                            & "-------------------- Successfully Updated" & vbCrLf)
        Else

            If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
                ' UpdateUserRT(userContext.item("elinaid"), accessTime, userContext.password)

                '--------- Update RadReply table
                UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.password)
            Else
                ' UpdateUserRT(userContext.item("elinaid"), accessTime, userContext.roomNo)

                '--------- Update RadReply table
                UpdateRadReplyRT(userContext.item("elinaid"), accessTime, userContext.roomNo)
            End If

            '---------------- END Get UserId and password for re-login  ----
        End If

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

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew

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
                ' ConnectionString = "Provider=MSDASQL;DRIVER={MySQL ODBC 5.2 ANSI Driver};" & DBConnection & ";OPTION=3"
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
                ConnectionString = "DRIVER={MySQL ODBC 5.3 UNICODE Driver};" & DBConnection & ";OPTION=3"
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

    Private Sub InsertRadReply_BelAir(ByVal user_name As String, ByVal password As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()

            CommandText = "insert into radreply (username,attribute, op, value) values ('" & user_name & "','Session-Timeout',':=','" & RT & "');"

            ObjElog.write2LogFile(Logid, "-------------------- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Inserted in radreply table " & vbCrLf)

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
                ConnectionString = "DRIVER={MySQL ODBC 5.3 UNICODE Driver};" & DBConnection & ";OPTION=3"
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
    ''' <summary>
    ''' Update Remaining time to freeradius - "radcheck" table 
    ''' </summary>
    ''' <param name="user_name">UserId</param>
    ''' <param name="RT">AccessTime</param>
    ''' <param name="Logid">Log file id</param>
    ''' <remarks>Userd in Re-Login only</remarks>
    Private Sub UpdateUserRT(ByVal user_name As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            CommandText = "update radcheck set value = '" & RT & "' where username = '" & user_name & "' and attribute = 'Session-Timeout'"

            ObjElog.write2LogFile(Logid, Now() & "-- UserName: " & user_name & "---- RemainingTime: " & RT & "----- Updated in radcheck table " & vbCrLf)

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

    Private Sub UpdateRadReplyRT(ByVal user_name As String, ByVal RT As Long, ByVal Logid As String)

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        Try

            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = "DRIVER={MySQL ODBC 5.3 ANSI Driver};" & DBConnection & ";OPTION=3"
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

    Private Sub mysql_insertusergroup(ByVal user_name As String, ByVal bmplanname As String, ByVal RoomNo As String)

        Dim DBConnection As String = ConfigurationSettings.AppSettings("MySQLDBConnection")
        Dim IsNewDriver As String = ConfigurationManager.AppSettings("IsMysqlnewdriver")

        Dim IsExistElinaUser As Integer
        Dim myConnection As OdbcConnection
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try


            Dim ConnectionString As String
            If UCase(IsNewDriver) = "YES" Then
                ConnectionString = "DRIVER={MySQL ODBC 5.3 ANSI Driver};" & DBConnection & ";OPTION=3"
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

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth


        If userContext.item("logunorpwd") = "androidos" Then

            '-------------- START Populate the Guest table -------------- 
            Dim guestId As String = ""
            Dim objGuest As GuestService
            objGuest = GuestService.getInstance
            guestId = objGuest.NewCoupon(userContext)
            userContext.item("grcid") = guestId
            Return True
            '-------------- END Populate the Guest table ----------------
        End If

        Dim sqlQuery As String
        Dim objDbase As DbaseService
        Dim DS As DataSet
        Dim usrId As String = "", usrPwd As String = "", PassengerName As String = "", seatno As String = ""
        Dim paxid As String = ""
        Dim CouponStatus As Boolean = False
        Dim DepTime As DateTime
        Dim CCreadedTime, CouponExpiryTime As DateTime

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

            ElseIf userContext.item("logunorpwd") = "autogenotp" Then
                sqlQuery = "Select * from Coupons where CouponPassword = '" & userContext.password & "' order by couponid desc"

            ElseIf userContext.item("logunorpwd") = "timebasedauth" Then

                sqlQuery = "Select * from Coupons where CouponPassword = '" & userContext.password & "' order by couponid desc"
            Else
                sqlQuery = "Select * from Coupons where CouponUserId = '" & userContext.userId & "' And CouponPassword = '" & userContext.password & "' order by couponid desc"
            End If

            DS = objDbase.DsWithoutUpdate(sqlQuery)

            If DS.Tables(0).Rows.Count > 0 Then
                usrId = DS.Tables(0).Rows(0).Item("CouponUserId")
                usrPwd = DS.Tables(0).Rows(0).Item("CouponPassword")

                If userContext.item("logunorpwd") = "timebasedauth" Then '------ Coupon valid particular month only.

                    Dim objSysConfig As New CSysConfig
                    Dim ExpiryDays As Integer = Trim(objSysConfig.GetConfig("ExpiryDays"))

                    CCreadedTime = DS.Tables(0).Rows(0).Item("CouponCreatedTime")
                    CouponExpiryTime = DateAdd(DateInterval.Day, ExpiryDays, CCreadedTime)

                    If CouponExpiryTime >= Now() Then

                        userContext.selectedPlanId = DS.Tables(0).Rows(0).Item("CouponPlanid")
                        userContext.item("grcid") = DS.Tables(0).Rows(0).Item("CouponId")
                        userContext.item("couponcount") = DS.Tables(0).Rows(0).Item("CouponCount")
                        userContext.item("coupontype") = DS.Tables(0).Rows(0).Item("CouponType")
                        Return True
                    Else
                        Return False
                    End If

                End If

                If userContext.item("logunorpwd") = "pwd" Then
                    CouponStatus = DS.Tables(0).Rows(0).Item("couponisactive")

                    SaveEnterPassportNo(userContext.userId, userContext.password) ' Here save the guest entered passport number.

                    If CouponStatus = False Then
                        userContext.item("errormsg") = "Coupon Not Active"
                        Return False
                    End If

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

                ElseIf userContext.item("logunorpwd") = "autogenotp" Then

                    Dim Couponid As String = DS.Tables(0).Rows(0).Item("CouponId")

                    UpdateMobileNo(userContext.userId, Couponid) ' Update the mobile number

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

    Private Sub SaveEnterPassportNo(ByVal PassportNo As String, ByVal Pwd As String)
        Dim sql_query As String = ""
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Try
            objDbase = DbaseService.getInstance
            sql_query = "update Coupons set CouponEntPassportNo = '" & PassportNo & "' Where CouponPassword='" & Pwd & "'"
            objDbase.insertUpdateDelete(sql_query)
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-SaveEnterPassportNo", ex)

            logger.write2LogFile("EX-SaveEnterPassportNo", sql_query)

            Exit Sub
        End Try

    End Sub

    Private Sub UpdateMobileNo(ByVal MobileNo As String, ByVal CouponId As String)
        Dim sql_query As String = ""
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Try
            objDbase = DbaseService.getInstance
            sql_query = "update Coupons set CouponUserid = '" & MobileNo & "' Where CouponId='" & CouponId & "'"
            objDbase.insertUpdateDelete(sql_query)
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateMobileNo", ex)

            logger.write2LogFile("EX-UpdateMobileNo", sql_query)

            Exit Sub
        End Try

    End Sub

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet


        Dim SQL_query, OldMAC As String
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, GrCId, BillId, PlanId, Rtime As Long
        Dim AccessGranted As Boolean
        ' Dim Guestname As String
        Dim Ds As DataSet
        Dim Guestname As String = ""

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Ctime = Now

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance


        If objLogInOut.IsBulkCoupon(userContext.userId) Then

            ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Bulk Access Code " & vbCrLf)

            '' If New MAC with avail RT, it happen New-Login instead of new login for every user get full access time [Not happen re-login]
            '-------------------- START If Device limit reached, Forece to Call NEW login ---------
            If objLogInOut.MACBasedRT_AccessCode(userContext.userId, userContext.machineId) = False Then
                userContext.item("accessgrant") = Nothing
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call New Login " & vbCrLf)

                Return 0

            Else
                ObjElog.write2LogFile(userContext.roomNo, Now() & " -- Call Re-Login " & vbCrLf)
            End If
        End If


        '-------------------- END If Device limit reached, Forece to Call NEW login ---------


        If userContext.item("logunorpwd") = "pwd" Then

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponPassword = '" & userContext.password & "') " & _
                        "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

        ElseIf userContext.item("logunorpwd") = "seatno" Then '----------- Login from Lounge (SeatNo, SurName)

            Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                                               "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                                       "AND (Guest.GuestRoomNo = '" & userContext.userId & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"

        ElseIf userContext.item("logunorpwd") = "androidos" Then '----------- Login from Android OS Login

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Coupons ON Coupons.CouponId = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.COUPON & ") AND (CouponUserId = '" & userContext.userId & "') " & _
                        "AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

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