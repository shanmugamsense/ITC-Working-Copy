Public Class FIASPMSV001
    Implements IPMSService

    Dim PMSName As String = "FIAS"
    Dim PMSVersion As String = "001"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim billId, loginId As String
        Dim guestId As String = ""
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults


        Dim objBill As BillService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim objElog As LoggerService
        '----------------------- START Blocked Room -------------------------------------
        Dim objSysConfig As New CSysConfig
        Dim EnableRNBlock As String = Trim(objSysConfig.GetConfig("EnableRoomBlock"))

        If UCase(EnableRNBlock) = "YES" Then
            Dim ObjBlockRoom As BlockRoom
            ObjBlockRoom = BlockRoom.getInstance

            If ObjBlockRoom.IsBlocked(userContext.roomNo) Then
                Return "ROOM BLOCKED"
            End If
        End If
        '----------------------- END Blocked Room -------------------------------------

        '----------------------- START Blocked MAC -------------------------------------
        Dim EnableMACBlock As String = Trim(objSysConfig.GetConfig("EnableMACBlock"))

        If UCase(EnableMACBlock) = "YES" Then
            Dim ObjBlockMac As BlockMAC
            ObjBlockMac = BlockMAC.getInstance

            If ObjBlockMac.IsMACBlocked(userContext.machineId) Then
                Return "MAC BLOCKED"
            End If
        End If
        '----------------------- START Blocked MAC -------------------------------------

        '----------------------- FREE ROOM ACCESS START -------------------------------------
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)
        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE
        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
        End If
        '----------------------- FREE ROOM ACCESS END -------------------------------------

        Dim AuthStatus As Boolean

        If userContext.item("isasrapiauth") = "YES" Then 'For Somerset hotel
            AuthStatus = DoAuthentication_API(userContext)
            ' AuthStatus = True
            If AuthStatus Then
                Dim objGuest As GuestService
                objGuest = GuestService.getInstance
                guestId = objGuest.NewGuest(userContext)
                userContext.item("grcid") = guestId
            End If

        Else
            AuthStatus = DoAuthentication(userContext)
        End If



        '----------------------- START Separate page for Plan Selection --------------
        If AuthStatus Then
            If userContext.item("charge") = "NO" Then
                If userContext.selectedPlanId <= 0 Then Return "PLAN SELECTION" 'Some location default plan for 24 hours, binded in mifilogin
            End If
        End If
        '----------------------- END Separate page for Plan Selection --------------

        If AuthStatus Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            Dim objPlan As New CPlan
            If objPlan.getPlaninfo(userContext.selectedPlanId) = False Then
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)

                Return "Sorry for the inconvenience please call our Cyber Support"
            End If

            '------------ START IF ADC Gateway ----------------
            Dim GateWayName As String = Trim(objSysConfig.GetConfig("GatewayName"))
            If GateWayName = "ADC" Then
                PMSName = "ADC"
                PMSVersion = "1.2"


                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " --- New Login Process ---------" & vbCrLf _
                                  & "-----------------------  Plan: " & userContext.selectedPlanId & vbCrLf)


                '---------------- START Create userid and password for freeradius  ----
                userContext.item("elinaid") = userContext.roomNo & "_" & userContext.guestName & "_" & Now.ToString("ddMMyyyyHHmmssfff")
                userContext.item("elinapwd") = userContext.roomNo.Trim

                userContext.item("elinaid") = Trim(Replace(userContext.item("elinaid"), " ", "_"))
                userContext.item("elinapwd") = Trim(Replace(userContext.item("elinapwd"), " ", "_"))

                '----------- START Upper Case ---------------
                userContext.item("elinaid") = UCase(userContext.item("elinaid"))
                userContext.item("elinapwd") = UCase(userContext.item("elinapwd"))
                '----------- END Upper Case ---------------


                Dim objGuest As GuestService
                objGuest = GuestService.getInstance
                objGuest.ElinaUserAdd(userContext.item("grcid"), userContext.item("elinaid"), userContext.item("elinapwd"), userContext.item("usertype"))

                '---------------- END Create userid and password for freeradius  ----

                If userContext.item("elinaid") = "" Or userContext.machineId = "" Then
                    objElog = LoggerService.gtInstance
                    objElog.write2LogFile(userContext.roomNo, Now() & " --- New Login elinaid and MAC EMPTY" & vbCrLf)
                    Return "FAILURE"
                End If
            End If
            '------------ END IF ADC Gateway ----------------

            iGatewayFact = GatewayServiceFactory.getInstance
            iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
            iGatewayResult = iGateway.add(userContext)

            If UCase(iGatewayResult.gtStatus) = "OK" Then

                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " -- Gateway Status: SUCCESS" & vbCrLf)

                userContext.item("logintime") = Now

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                If billId = "-1" Then
                    Return "Failure"
                End If

                objLogInOut = LogInOutService.getInstance

                If userContext.pmsVersion = "1.1" Then  '------- Device Limitation
                    loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                ElseIf userContext.pmsVersion = "1.2" Then
                    loginId = objLogInOut.loginWithMACLimit(userContext, 1) '------- MAC Limitation

                Else
                    loginId = objLogInOut.login(userContext, 1)
                End If

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.ndxRLBPandANS)

                Return "Success"

            ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg
            Else
                Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg
            End If
        Else
            'Guest infomation not present in database 
            Dim tmsg As String

            Dim AuthInGuestName As String = Trim(objSysConfig.GetConfig("AuthInGuestName"))

            tmsg = Trim(objSysConfig.GetConfig("InvalidErrorMsg"))


            objLogInOut = LogInOutService.getInstance

            If UCase(AuthInGuestName) = "FN" Then
                objLogInOut.loginfail(userContext, "Invalid Roomno or Firstname")
            ElseIf UCase(AuthInGuestName) = "BOTH" Then
                objLogInOut.loginfail(userContext, " Roomno or lastname or firstname")
            Else
                objLogInOut.loginfail(userContext, "Invalid Roomno or Lastname")
            End If


            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.RLF)

            Return tmsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim loginId As String

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objLogInOut As LogInOutService
        Dim objMail As MailService
        Dim objSysConfig As New CSysConfig
        Dim objGuest As GuestService
        Dim objElog As LoggerService

        Dim DeleteMAC As String = "NA"

        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))

        If UCase(InetAftChkOut) = "NO" Then

            Dim AuthStatus As Boolean

            If userContext.item("isasrapiauth") = "YES" Then 'For Somerset hotel
                'AuthStatus = DoAuthentication_API(userContext)
                AuthStatus = True ' testing purpose
            Else
                AuthStatus = DoAuthentication(userContext)
            End If

            If AuthStatus = False Then
                Return "Checkout"
            End If

        End If
        ' --------------------END If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----


        '----------------------- START Blocked MAC -------------------------------------
        Dim EnableMACBlock As String = Trim(objSysConfig.GetConfig("EnableMACBlock"))

        If UCase(EnableMACBlock) = "YES" Then
            Dim ObjBlockMac As BlockMAC
            ObjBlockMac = BlockMAC.getInstance

            If ObjBlockMac.IsMACBlocked(userContext.machineId) Then
                Return "MAC BLOCKED"
            End If
        End If
        '----------------------- START Blocked MAC -------------------------------------

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userContext.roomNo, Now() & " --- Re-Login Process --------- ")

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED


        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))

        '--------- START get Planid from plans table ---------------
        Dim objPlan As New CPlan
        Dim MaxDevLimit As String
        Dim MaxMACLimit As String
        objPlan.getPlaninfo(userContext.item("planid"), "", "")
        MaxDevLimit = objPlan.TotalConCurrentDev
        MaxMACLimit = MaxDevLimit
        '--------- END get Planid from plans table -----------------

        If userContext.pmsVersion = "1.1" Then  '------- Device Limitation

            If userContext.item("loginbycookie") = False Then

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    objElog = LoggerService.gtInstance

                    '------------- START Check Sharer count ---------
                    Dim IsEnableSharerDevCnt As String = Trim(objSysConfig.GetConfig("IsEnableSharerDevCnt"))
                    If UCase(IsEnableSharerDevCnt) = "YES" Then
                        Dim T_MaxDevLimit As Integer = objLogInOut.CheckSharerCount(userContext.roomNo, userContext.guestName)

                        objElog.write2LogFile(userContext.roomNo, Now() & " -- IsEnableSharerDevCnt -- Count:" & T_MaxDevLimit & vbCrLf)

                        MaxDevLimit = MaxDevLimit * T_MaxDevLimit
                    End If
                    '------------- END Check Sharer count ---------

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                        'ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                        'Return "MAXDEVREACHED"

                        objElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                        userContext.item("devreachmsg") = "MAXDEVREACHED"

                        '------------- START Delete first login MAC, Once device limit reached ---------
                        Dim DelMacLmtRec As String = Trim(objSysConfig.GetConfig("IsEnableDelMacLmtRec"))
                        If UCase(DelMacLmtRec) = "YES" Then
                            objLogInOut = LogInOutService.getInstance
                            DeleteMAC = objLogInOut.FetchFirstLoginMACForDel(userContext.item("billid"))
                        Else
                            Return "MAXDEVREACHED"
                        End If
                        '------------- END Delete first login MAC, Once device limit reached ---------
                    Else
                        objElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    End If
                End If
            End If


        ElseIf userContext.pmsVersion = "1.2" Then '------- MAC Limitation

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"

                objElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                    objElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                    Return "MAXMACREACHED"
                Else
                    objElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                End If
            End If
        End If

        If userContext.item("loginbycookie") = True Then
            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If

        '----------------- START IF ADC Gateway ----------------------------------
        Dim GateWayName As String = Trim(objSysConfig.GetConfig("GatewayName"))
        If GateWayName = "ADC" Then

            PMSName = "ADC"
            PMSVersion = "1.2"

            Dim accessTime As Long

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


            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " --- RemainingTime:" & accessTime)

            '---------------- START Get UserId and password for re-login  ----

            objGuest = GuestService.getInstance
            objGuest.GetElinaUsrIdAndPwd(userContext)
        End If

        '----------------- END IF ADC Gateway ----------------------------------

        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" Then

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userContext.roomNo, Now() & " -- ReLogin Gateway Status: SUCCESS" & vbCrLf)

            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance

            If userContext.pmsVersion = "1.1" Then   '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "1.2" Then
                loginId = objLogInOut.loginWithMACLimit(userContext, 1) '------- MAC Limitation
            Else
                loginId = objLogInOut.login(userContext, 1)
            End If

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLANS)
            Else

                '------- START MAC change option is enable or disable --------
                If UCase(MacChangeOpt) = "NO" Then

                    '-------------- START Here delete first login mac ---------------
                    Dim DelMacLmtRec As String = Trim(objSysConfig.GetConfig("IsEnableDelMacLmtRec"))
                    If UCase(DelMacLmtRec) = "YES" Then

                        If DeleteMAC <> "NA" Then
                            userContext.item("oldmac") = DeleteMAC
                            iGateway.delete(userContext)
                            If UCase(iGatewayResult.gtStatus) = "OK" Then

                                '---------------- Update the Deleted MAC Status
                                objLogInOut = LogInOutService.getInstance
                                objLogInOut.UpdateDeleteStatus(DeleteMAC)

                                objElog = LoggerService.gtInstance
                                objElog.write2LogFile(userContext.roomNo, Now() & " --- Successfully Deleted -- MAC :" & DeleteMAC & vbCrLf)
                            Else

                                objElog = LoggerService.gtInstance
                                objElog.write2LogFile(userContext.roomNo, Now() & " --- Deletion Failure -- MAC :" & DeleteMAC & vbCrLf)
                            End If
                        End If
                    End If
                    '-------------- START Here delete first login mac ---------------

                    objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
                Else

                    '-- To delete old mac from nomadix , if the user logs in new laptop
                    iGateway.delete(userContext)

                    objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgS)
                End If
                '------- END MAC change option is enable or disable --------

            End If

            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then

            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance


            If userContext.pmsVersion = "1.1" Then   '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)

            ElseIf userContext.pmsVersion = "1.2" Then
                loginId = objLogInOut.loginWithMACLimit(userContext, 0) '------- MAC Limitation
            Else
                loginId = objLogInOut.login(userContext, 0)
            End If

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLF)
            Else
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLMACchgF)
            End If


            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        Else
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        End If
    End Function

    Private Function DoAuthentication(ByRef userCntxt As UserContext) As Boolean


        Dim sqlQuery, Guestname As String
        Dim Result As String = ""

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim Ds As DataSet

        Guestname = Replace(userCntxt.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))
        Dim IsComplimentary As String = Trim(objSysconfig.GetConfig("IsEnableComplimentary"))


        If IsComplimentary.ToUpper = "YES" Then

            If AuthInGuestName.ToUpper = "BOTH" Then
                sqlQuery = "SELECT guestid, GuestName, GuestCFA0, GuestCFA1, GuestCFA2, GuestCFA3, GuestCFA4, GuestCFA5, GuestCFA6, GuestCFA7, GuestCFA8, GuestCFA9 FROM guest WHERE (GuestRoomNo = '" & userCntxt.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A'"

            ElseIf AuthInGuestName.ToUpper = "FN" Then
                sqlQuery = "SELECT guestid, GuestName, GuestCFA0, GuestCFA1, GuestCFA2, GuestCFA3, GuestCFA4, GuestCFA5, GuestCFA6, GuestCFA7, GuestCFA8, GuestCFA9 FROM guest WHERE GuestRoomNo = '" & userCntxt.roomNo & "' AND GuestFirstName = '" & Guestname & "' and GuestStatus = 'A'"
            Else
                sqlQuery = "SELECT guestid, GuestName, GuestCFA0, GuestCFA1, GuestCFA2, GuestCFA3, GuestCFA4, GuestCFA5, GuestCFA6, GuestCFA7, GuestCFA8, GuestCFA9 FROM guest WHERE GuestRoomNo = '" & userCntxt.roomNo & "' AND GuestName = '" & Guestname & "' and GuestStatus = 'A'"
            End If
        Else
            If AuthInGuestName.ToUpper = "BOTH" Then
                sqlQuery = "SELECT guestid, GuestName, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE (GuestRoomNo = '" & userCntxt.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A'"

            ElseIf AuthInGuestName.ToUpper = "FN" Then
                sqlQuery = "SELECT guestid, GuestName, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE GuestRoomNo = '" & userCntxt.roomNo & "' AND GuestFirstName = '" & Guestname & "' and GuestStatus = 'A'"
            Else
                sqlQuery = "SELECT guestid, GuestName, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE GuestRoomNo = '" & userCntxt.roomNo & "' AND GuestName = '" & Guestname & "' and GuestStatus = 'A'"
            End If
        End If




        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then

            userCntxt.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")
            userCntxt.item("guestName") = Ds.Tables(0).Rows(0).Item("GuestName")

            '------------- START Enable Complimentary, Findout the Normal or complimentary guest, based on the code (GuestCFA0, GuestCFA1 .... ------------ 


            If IsComplimentary.ToUpper = "YES" Then
                Dim ComplColName As String = LCase(Trim(objSysconfig.GetConfig("ComplimentaryColName")))


                If ComplColName <> "" Then

                    If IsDBNull(Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName)) Then
                        userCntxt.item("compcode") = ""

                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- Normal Guest --------------------" & vbCrLf)
                    ElseIf Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName) = "" Then
                        userCntxt.item("compcode") = ""

                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- Normal Guest --------------------" & vbCrLf)

                    Else

                        userCntxt.item("compcode") = Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName)
                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- Complimentary Guest, CompCode:" & userCntxt.item("compcode") & " --------------------" & vbCrLf)

                        If userCntxt.item("compcode") <> "" Then
                            userCntxt.item("compcode") = "YES"
                        End If

                    End If
                Else
                    objElog = LoggerService.gtInstance
                    objElog.write2LogFile(userCntxt.roomNo, Now() & " ---- Complimentary Field Not configure properly --------------------" & vbCrLf)
                    userCntxt.item("compcode") = ""
                End If

            End If
            '------------- END Enable Complimentary, Findout the Normal or complimentary guest, based on the code (GuestCFA0, GuestCFA1 .... ------------ 


            '-------------- START Give access based on CheckInTime and CheckOutTime ---------------
            Dim IsFindGuestNoOfStay As String = Trim(objSysconfig.GetConfig("IsFindGuestNoOfStay"))

            If UCase(IsFindGuestNoOfStay) = "YES" Then
                Dim NoofDays As Long = 0
                If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestChkInTime")) And Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime")) Then

                    If Ds.Tables(0).Rows(0).Item("GuestChkInTime") <> Nothing And Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime") <> Nothing Then
                        NoofDays = DateDiff(DateInterval.Day, Ds.Tables(0).Rows(0).Item("GuestChkInTime"), Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime"))

                        objElog.write2LogFile(userCntxt.roomNo, Now() & " ==== Noofdays to access:" & NoofDays & vbCrLf)

                        If NoofDays > 0 Then
                            userCntxt.item("noofdays") = NoofDays
                        Else
                            userCntxt.item("noofdays") = "1"
                        End If
                    End If
                Else
                    objElog.write2LogFile(userCntxt.roomNo, Now() & " ==== GuestChkInTime or  GuestExpChkOutTime is EMPTY ==================" & vbCrLf)
                    userCntxt.item("noofdays") = "1"
                End If


            End If

            '-------------- END Give Access based on CheckInTime and CheckOutTime ---------------

            Result = "SUCCESS"
            'Return True
        Else
            Result = "FAILURE"
            'Return False
        End If

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userCntxt.roomNo, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                & "--------------------  Room Number: " & userCntxt.roomNo & vbCrLf _
                                & "--------------------  Last Name: " & userCntxt.guestName & vbCrLf _
                                & "--------------------  Auth. Status: " & Result & vbCrLf _
                                & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)
        If UCase(Result) = "SUCCESS" Then
            Return True
        Else
            Return False
        End If

    End Function

    Private Function DoAuthentication_API(ByRef userCntxt As UserContext) As Boolean

        Try

            Dim ObjAPI As New ASRAPIAuth

            Dim Result As String = ""

            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance

            Dim loginViaLNOrEmail As String = userCntxt.item("isasrapiauthisemailorln")
            Dim MsgId As String = Now.ToString("ddMMyyyyHHmmssfff")

            If (loginViaLNOrEmail = "EMAIL") Then
                Result = ObjAPI.GetStatus(MsgId, userCntxt.roomNo, userCntxt.guestName, "", "", "EMAIL")
            Else
                Result = ObjAPI.GetStatus(MsgId, "", "", userCntxt.roomNo, userCntxt.guestName, "LN")
            End If

            'Result = ObjAPI.GetStatus("", userCntxt.roomNo, userCntxt.guestName, "", "")
            '-------------- END Give Access based on CheckInTime and CheckOutTime ---------------


            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userCntxt.roomNo, Now() & " ==== ASR API Authentication Started ==================" & vbCrLf _
                                    & "--------------------  Email Id: " & userCntxt.roomNo & vbCrLf _
                                    & "--------------------  Password: " & userCntxt.guestName & vbCrLf _
                                    & "--------------------  Auth. Status: " & Result & vbCrLf _
                                    & Now() & " ==== ASR API Authentication Finished =================" & vbCrLf & vbCrLf)
            If UCase(Result) = "SUCCESS" Then
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-DoAuthentication_API", ex)

        End Try

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
        Dim sqlQuery, Guestname As String
        Dim Result As String = ""

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        Guestname = Replace(userContext.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "SELECT guestid, GuestName FROM guest WHERE (GuestRoomNo = '" & userContext.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A'"

        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then

            userContext.item("grcid") = RefResultset("GuestId")
            userContext.item("guestName") = RefResultset("GuestName")
            Result = "SUCCESS"
            'Return True
        Else
            Result = "FAILURE"
            'Return False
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

        If (userContext.item("isasrapiauth") = "YES") Then ' API auth with emailid and password

            If userContext.item("loginbycookie") = True Then
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                        "AND (Guest.GuestCFA0 = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf objLogInOut.MACBasedRT_APIAuth(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
                          "AND (Guest.GuestCFA0 = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                             "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                     "AND (Guest.GuestCFA0 = '" & userContext.roomNo & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
            End If

        Else

            If userContext.item("loginbycookie") = True Then
                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
                        "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf objLogInOut.MACBasedRT(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
                          "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                             "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                     "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
            End If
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

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred
        Return Nothing
    End Function
End Class



