Public Class FIASPMSV008
    Implements IPMSService

    Const PMSName As String = "FIAS"
    Const PMSVersion As String = "001"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults


        Dim objBill As BillService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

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
        AuthStatus = doAuth(userContext)

        '----------------------- START Separate page for Plan Selection --------------
        If AuthStatus Then
            If userContext.item("charge") = "NO" Then
                Return "PLAN SELECTION"
            End If
        End If
        '----------------------- END Separate page for Plan Selection --------------

        If AuthStatus Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

            Dim objPlan As New CPlan
            If objPlan.getPlaninfo(userContext.selectedPlanId) = False Then
                Dim objElog As LoggerService
                objElog = LoggerService.gtInstance
                objElog.write2LogFile(userContext.roomNo, Now() & " ------ PlanId not available in ""Plans"" table ---------" & vbCrLf)

                Return "Sorry for the inconvenience please call our Cyber Support"
            End If

            iGatewayFact = GatewayServiceFactory.getInstance
            iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
            iGatewayResult = iGateway.add(userContext)

            If UCase(iGatewayResult.gtStatus) = "OK" Then

                userContext.item("logintime") = Now

                Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

                If UCase(IsMultiLan) = "YES" Then
                    Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")
                    userContext.item("logintime") = T_Date
                End If

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                objLogInOut = LogInOutService.getInstance

                If userContext.pmsVersion = "8.1" Then  '------- Device Limitation
                    loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                ElseIf userContext.pmsVersion = "8.2" Then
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

            tmsg = "INVALID CREDENTIAL"
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, tmsg)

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

        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))

        If UCase(InetAftChkOut) = "NO" Then
            Dim AuthStatus As Boolean
            AuthStatus = doAuth(userContext) '-- Authentication with RoomNo. and LastName

            If AuthStatus = False Then
                Return "Checkout"
            End If

        End If
        ' --------------------END If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----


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

        If userContext.pmsVersion = "8.1" Then  '------- Device Limitation

            If userContext.item("loginbycookie") = False Then

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                        Return "MAXDEVREACHED"
                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    End If
                    userContext.item("isnewmac") = "YES" ' For split the bandwidth
                Else
                    userContext.item("isnewmac") = "NO" ' For split the bandwidth
                End If
            End If


        ElseIf userContext.pmsVersion = "8.2" Then '------- MAC Limitation

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"

                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance

                '------------- START Check Sharer count ---------
                Dim IsEnableSharerDevCnt As String = Trim(objSysConfig.GetConfig("IsEnableSharerDevCnt"))
                If UCase(IsEnableSharerDevCnt) = "YES" Then
                    Dim T_MaxDevLimit As Integer = objLogInOut.CheckSharerCount(userContext.roomNo, userContext.guestName)

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " -- IsEnableSharerDevCnt -- Count:" & T_MaxDevLimit & vbCrLf)

                    MaxMACLimit = MaxMACLimit * T_MaxDevLimit
                End If
                '------------- END Check Sharer count ---------


                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                    Return "MAXMACREACHED"
                Else
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                End If
                userContext.item("isnewmac") = "YES" ' For split the bandwidth
            Else
                userContext.item("isnewmac") = "NO" ' For split the bandwidth
            End If
        End If

        If userContext.item("loginbycookie") = True Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If


        objLogInOut = LogInOutService.getInstance
        userContext.item("devcnt") = objLogInOut.FetchMACCount(userContext.item("billid"))

        If userContext.item("isnewmac") = "YES" Then
            Dim T_DevCnt As Integer = userContext.item("devcnt")
            T_DevCnt = T_DevCnt + 1
            userContext.item("devcnt") = T_DevCnt
        End If

        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" Then
            userContext.item("logintime") = Now

            Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

            If UCase(IsMultiLan) = "YES" Then
                Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")
                userContext.item("logintime") = T_Date
            End If


            objLogInOut = LogInOutService.getInstance

            If userContext.pmsVersion = "8.1" Then   '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "8.2" Then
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
                    objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
                Else
                    '-- To delete old mac from nomadix , if the user logs in new laptop
                    iGateway.delete(userContext)

                    objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgS)
                End If
                '------- END MAC change option is enable or disable --------

            End If

            '---------- START SPIT the bandwidth for all MAC ---------

            Dim EnableSplitBandwidth As String = Trim(objSysConfig.GetConfig("SplitBandwidth"))
            If UCase(EnableSplitBandwidth) = "YES" Then
                If userContext.item("isnewmac") = "YES" Then
                    SplitBandwidth(userContext)
                Else
                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " ---  Re-Login MAC, Dont Split Bandwidth --- " & vbCrLf)
                End If

            End If
            '---------- END SPIT the bandwidth for all MAC -----------

            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then

            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance


            If userContext.pmsVersion = "8.1" Then   '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)

            ElseIf userContext.pmsVersion = "8.2" Then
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

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth

        Dim sqlQuery, Guestname As String
        Dim Result As String = ""
        Dim NoofDays As Long = 0
        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim Ds As DataSet

        Guestname = Replace(userContext.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        Dim AuthInGuestName As String = Trim(objSysconfig.GetConfig("AuthInGuestName"))
        Dim IsComplimentary As String = Trim(objSysconfig.GetConfig("IsEnableComplimentary"))


        If IsComplimentary.ToUpper = "YES" Then
            If AuthInGuestName.ToUpper = "BOTH" Then
                sqlQuery = "SELECT guestid, GuestName, GuestCFA0, GuestCFA1, GuestCFA2, GuestCFA3, GuestCFA4, GuestCFA5, GuestCFA6, GuestCFA7, GuestCFA8, GuestCFA9 FROM guest WHERE (GuestRoomNo = '" & userContext.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A'"

            ElseIf AuthInGuestName.ToUpper = "FN" Then
                sqlQuery = "SELECT guestid, GuestName, GuestCFA0, GuestCFA1, GuestCFA2, GuestCFA3, GuestCFA4, GuestCFA5, GuestCFA6, GuestCFA7, GuestCFA8, GuestCFA9 FROM guest WHERE GuestRoomNo = '" & userContext.roomNo & "' AND GuestFirstName = '" & Guestname & "' and GuestStatus = 'A'"
            Else
                sqlQuery = "SELECT guestid, GuestName, GuestCFA0, GuestCFA1, GuestCFA2, GuestCFA3, GuestCFA4, GuestCFA5, GuestCFA6, GuestCFA7, GuestCFA8, GuestCFA9 FROM guest WHERE GuestRoomNo = '" & userContext.roomNo & "' AND GuestName = '" & Guestname & "' and GuestStatus = 'A'"
            End If
        Else
            If AuthInGuestName.ToUpper = "BOTH" Then
                sqlQuery = "SELECT guestid, GuestName, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE (GuestRoomNo = '" & userContext.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A'"

            ElseIf AuthInGuestName.ToUpper = "FN" Then
                sqlQuery = "SELECT guestid, GuestName, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE GuestRoomNo = '" & userContext.roomNo & "' AND GuestFirstName = '" & Guestname & "' and GuestStatus = 'A'"
            Else
                sqlQuery = "SELECT guestid, GuestName, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE GuestRoomNo = '" & userContext.roomNo & "' AND GuestName = '" & Guestname & "' and GuestStatus = 'A'"
            End If

        End If



        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then

            userContext.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")
            userContext.item("guestName") = Ds.Tables(0).Rows(0).Item("GuestName")


            '-------------- START Give access based on CheckInTime and CheckOutTime ---------------
            Dim IsFindGuestNoOfStay As String = Trim(objSysconfig.GetConfig("IsFindGuestNoOfStay"))
            If UCase(IsFindGuestNoOfStay) = "YES" Then

                If userContext.item("disablenoofstay") = "YES" Then ' IF Enable "IsFindGuestNoOfStay" but another VLAN in same setup not provide this feature
                    objElog.write2LogFile(userContext.roomNo, Now() & " ---- Enabled ""IsFindGuestNoOfStay"" but This VLAN NOT applicable -------------" & vbCrLf)
                    userContext.item("noofdays") = "0"
                    userContext.item("guestcfa0") = "0"
                Else
                    If Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestChkInTime")) And Not IsDBNull(Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime")) Then

                        If Ds.Tables(0).Rows(0).Item("GuestChkInTime") <> Nothing And Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime") <> Nothing Then
                            NoofDays = DateDiff(DateInterval.Day, Ds.Tables(0).Rows(0).Item("GuestChkInTime"), Ds.Tables(0).Rows(0).Item("GuestExpChkOutTime"))

                            objElog.write2LogFile(userContext.roomNo, Now() & " ---- Noofdays to access:" & NoofDays & vbCrLf)

                            If NoofDays > 0 Then
                                userContext.item("noofdays") = NoofDays
                                userContext.item("guestcfa0") = NoofDays
                            Else
                                userContext.item("noofdays") = "1"
                                userContext.item("guestcfa0") = "1"
                            End If
                        Else
                            objElog.write2LogFile(userContext.roomNo, Now() & " ---- GuestChkInTime or  GuestExpChkOutTime is NULL -------------" & vbCrLf)
                            userContext.item("noofdays") = "1"
                        End If
                    Else
                        objElog.write2LogFile(userContext.roomNo, Now() & " ---- GuestChkInTime or  GuestExpChkOutTime is EMPTY -------------" & vbCrLf)
                        userContext.item("noofdays") = "1"
                    End If
                End If


            End If
            '-------------- END Give Access based on CheckInTime and CheckOutTime ---------------

            '------------- START Enable Complimentary, Findout the Normal or complimentary guest, based on the code (GuestCFA0, GuestCFA1 .... ------------ 


            If IsComplimentary.ToUpper = "YES" Then
                Dim ComplColName As String = LCase(Trim(objSysconfig.GetConfig("ComplimentaryColName")))

                If ComplColName <> "" Then

                    If IsDBNull(Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName)) Then
                        userContext.item("compcode") = ""

                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userContext.roomNo, Now() & " ---- Normal Guest --------------------" & vbCrLf)
                    ElseIf Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName) = "" Then
                        userContext.item("compcode") = ""

                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userContext.roomNo, Now() & " ---- Normal Guest --------------------" & vbCrLf)

                    Else

                        userContext.item("compcode") = Ds.Tables(0).Rows(0).Item("GuestCF" & ComplColName)
                        objElog = LoggerService.gtInstance
                        objElog.write2LogFile(userContext.roomNo, Now() & " ---- Complimentary Guest, CompCode:" & userContext.item("compcode") & " --------------------" & vbCrLf)

                        If userContext.item("compcode") <> "" Then
                            userContext.item("compcode") = "YES"
                        End If

                    End If
                Else
                    objElog = LoggerService.gtInstance
                    objElog.write2LogFile(userContext.roomNo, Now() & " ---- Complimentary Field Not configure properly --------------------" & vbCrLf)
                    userContext.item("compcode") = ""
                End If

            End If
            '------------- END Enable Complimentary, Findout the Normal or complimentary guest, based on the code (GuestCFA0, GuestCFA1 .... ------------ 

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

        Dim objSysConfig As New CSysConfig
        Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

        If UCase(IsMultiLan) = "YES" Then
            Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance

            '-------------------- START If Device limit reached, Forece to Call NEW login ---------
            If UCase(userContext.item("devreachmsg")) = "MAXDEVREACHED" Then

                If objLogInOut.MACBasedRT_FIAS(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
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
                        "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & T_Date & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf objLogInOut.MACBasedRT_FIAS(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                  "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
                          "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & T_Date & "')) ORDER BY  LogDetails.LoginId DESC"
            Else

                SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                             "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                     "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & T_Date & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
            End If
        Else
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance

            '-------------------- START If Device limit reached, Forece to Call NEW login ---------
            If UCase(userContext.item("devreachmsg")) = "MAXDEVREACHED" Then

                If objLogInOut.MACBasedRT_FIAS(userContext.roomNo, Guestname, userContext.machineId) = False Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login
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
                        "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginId DESC"

            ElseIf objLogInOut.MACBasedRT_FIAS(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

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

    Private Function SplitBandwidth(ByRef userContext As UserContext) As Boolean

        Dim SQL_query As String = ""
        Dim MACAddress As String = ""
        Dim Ds As DataSet
        Dim indx As Integer
        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Dim ObjElog As LoggerService

        Dim objSysConfig As New CSysConfig
        Dim PMSName1 As PMSNAMES
        Dim PMSVersion1 As String

        Dim commonFun As PMSCommonFun
        commonFun = PMSCommonFun.getInstance
        PMSName1 = commonFun.GetPMSType(Trim(objSysConfig.GetConfig("PMSName")))
        PMSVersion1 = objSysConfig.GetConfig("PMSVersion")

        SQL_query = "SELECT distinct(loginmac) FROM logdetails WHERE loginbillid = " & userContext.item("billid")

        Ds = objDbase.DsWithoutUpdate(SQL_query)

        For indx = 0 To Ds.Tables(0).Rows.Count - 1

            Dim TotCnt As Integer = Ds.Tables(0).Rows.Count

            MACAddress = Ds.Tables(0).Rows(indx).Item("LoginMAC")

            If userContext.machineId <> MACAddress Then

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.roomNo, Now() & " *** Bandwidth capping for MAC as " & MACAddress & vbCrLf)


                Dim Temp_UsrCont As UserContext
                Temp_UsrCont = New UserContext(userContext.roomNo, userContext.guestName, userContext.item("planid"), PMSNAMES.FIAS, PMSVersion1, MACAddress, "http://www.google.com")

                Temp_UsrCont.item("splitbandwidth") = "YES"
                Temp_UsrCont.item("serviceaccess") = SERVICETYPE.CHARGED
                Temp_UsrCont.item("accessgrant") = True
                Temp_UsrCont.item("planid") = userContext.item("planid")
                Temp_UsrCont.item("billid") = userContext.item("billid")
                Temp_UsrCont.item("devcnt") = TotCnt
                Temp_UsrCont.item("remainingtime") = userContext.item("remainingtime")
                Temp_UsrCont.item("isnewmac") = "YES"

                Dim iGateway As IGatewayService
                Dim iGatewayFact As GatewayServiceFactory
                Dim iGatewayResult As GatewayResults

                iGatewayFact = GatewayServiceFactory.getInstance
                iGateway = iGatewayFact.getGatewayService("FIAS", "001")
                iGatewayResult = iGateway.add(Temp_UsrCont)
            End If
        Next



    End Function

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class



