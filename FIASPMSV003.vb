Public Class FIASPMSV003
    Implements IPMSService

    Const PMSName = "FIAS"
    Const PMSVersion = "001"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim pmsRCode, pmsRMessage As String
        Dim guestId, billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults
        Dim objSysConfig As New CSysConfig

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

        '----------------------- START Blocked Room -----------------------------------
        Dim EnableRNBlock As String = Trim(objSysConfig.GetConfig("EnableRoomBlock"))

        If UCase(EnableRNBlock) = "YES" Then
            Dim ObjBlockRoom As BlockRoom
            ObjBlockRoom = BlockRoom.getInstance

            If ObjBlockRoom.IsBlocked(userContext.roomNo) Then
                Return "ROOM BLOCKED"
            End If
        End If

        '----------------------- END Blocked Room -------------------------------------

        Dim AuthStatus As Boolean
        If userContext.item("charge") <> "YES" Then ' Filled in Plan selection page, Don't redirect again

            '--------------------- START Authentication '---------------------
            AuthStatus = DoAuthGetGuestCFACodes(userContext) 'Auth And get "GuestCFA0" and "GuestCFA1" codes
            '--------------------- END Authentication '---------------------
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance

            If AuthStatus = True Then

                Dim EnableFreeAccess As String = objSysConfig.GetConfig("FreeRoomAccess")
                Dim IsFreeAvil As Boolean = False

                Dim PCRPlanId As String = objSysConfig.GetConfig("PCRFreePlanId")

                If PCRPlanId = Nothing Then
                    ObjElog.write2LogFile(userContext.roomNo, Now() & "--- 'PCRPlanId' Not configured in Config table.")
                End If

                If UCase(EnableFreeAccess) = "TRUE" Then ' Check the FreeAccess Enable or Not in hotel

                    ' If userContext.item("charge") = "UPGRADE" Then
                    If userContext.item("plancharge") = "NO" Then
                        ObjElog.write2LogFile(userContext.roomNo, Now() & "--- Login from www.upgrademe.in")
                        IsFreeAvil = True
                        Return "PAYPLAN"
                    Else

                        Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

                        Dim RNFreeAccess As New RoomFreeAccess.FreeAccess
                        If UCase(IsMultiLan) = "YES" Then
                            IsFreeAvil = RNFreeAccess.IsAvailFreeGuestIDAndPlanId_Lang(userContext.roomNo, userContext.item("grcid"))
                        Else
                            IsFreeAvil = RNFreeAccess.IsAvailFreeGuestIDAndPlanId(userContext.roomNo, userContext.item("grcid"))
                        End If


                    End If

                    If IsFreeAvil = True Then 'FreeAccess available for a guest

                        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

                        '-------------------- START Check PCR Member and PackageCode ---------------
                        If userContext.item("guestcfa1") <> "" Then 'If Non-PCR Member, Check PackageCode

                            Dim T_PlanId As String
                            ObjElog.write2LogFile(userContext.roomNo, Now() & "---" & userContext.item("guestcfa1"))
                            T_PlanId = GetPremiumFreePlan(userContext.item("guestcfa1"))

                            If T_PlanId = "-1" Then
                                If userContext.item("guestcfa0") <> "" Then
                                    ObjElog.write2LogFile(userContext.roomNo, Now() & " --- PCR Guest -- Planid:" & PCRPlanId)
                                    'Return "PCR" ---- Due to commanded, If PCR guest no need to play selection option.Need FREE access
                                    userContext.selectedPlanId = PCRPlanId
                                Else
                                    ObjElog.write2LogFile(userContext.roomNo, Now() & " --- Pay Guest ")
                                    Return "PAYPLAN"
                                End If
                            Else
                                ObjElog.write2LogFile(userContext.roomNo, Now() & " --- Package Guest ")
                                userContext.selectedPlanId = T_PlanId
                                userContext.item("upgrade") = "1"
                            End If
                        ElseIf userContext.item("guestcfa0") <> "" Then  'Check PCR MemberCode

                            If userContext.item("plancharge") = "YES" Then 'Check PCR MemberCode and Now selected the PayPlan from Upgarade.
                                userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
                            Else
                                ObjElog.write2LogFile(userContext.roomNo, Now() & " --- PCR Guest -- Planid:" & PCRPlanId)
                                'Return "PCR" ---- Due to commanded, If PCR guest no need to play selection option.Need FREE access
                                userContext.selectedPlanId = PCRPlanId
                            End If
                        Else
                            If userContext.item("plancharge") = "YES" Then 'Check PCR MemberCode and Now selected the PayPlan from Upgarade.
                                userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
                            Else
                                ObjElog.write2LogFile(userContext.roomNo, Now() & " --- Pay Guest ")
                                Return "PAYPLAN"
                            End If
                        End If
                        '-------------------- END Check PCR Member and PackageCode ---------------

                    ElseIf userContext.item("charge") = "YES" Then
                        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

                    ElseIf userContext.item("charge") = "UPGRADE" Then
                        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " --- Pay Guest ")
                        Return "PLAN SELECTION"
                    End If

                End If
            End If
        Else
            AuthStatus = True
        End If

        '===================== START FREE ACCESS FOR ROOM =================================
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)

        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE

        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        End If
        '===================== END FREE ACCESS FOR ROOM =================================

        If AuthStatus = True Then

            If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"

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
                loginId = objLogInOut.loginWithDevLimit(userContext, 1) '------- Device Limitation

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.ndxRLBPandANS)

                Return "Success"

            Else
                If UCase(userContext.item("charge")) = "UPGRADE" Then 'Upgrade time(MAC NotIn current list) we need to post the bill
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
                    loginId = objLogInOut.loginWithDevLimit(userContext, 1) '------- Device Limitation

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.ndxRLBPandANS)

                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                Else
                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg
                End If

            End If
        Else
            'Guest infomation not present in database 
            Dim tmsg As String
            tmsg = "Invalid Roomno and Lastname , please call reception for Roomno and lastname"

            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, "Invalid Roomno and Lastname")

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.RLF)

            Return tmsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim accessGrant As Boolean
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
            AuthStatus = DoAuthentication(userContext) '-- Authentication with RoomNo. and LastName

            If AuthStatus = False Then
                Return "Checkout"
            End If

        End If
        ' --------------------END If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        If userContext.item("plantype") = "0" And userContext.item("charge") <> "YES" Then 'First 30 min(it is configuration) FREE Access
            If UCase(userContext.machineId) <> UCase(userContext.item("oldmac")) Then
                Return "ALREADY USED"
            End If
        End If


        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))
        Dim ObjElog As LoggerService

        '---------------------- START If device limit reached or not -------------
        If userContext.item("loginbycookie") = False Then

            If userContext.item("charge") <> "UPGRADE" Then 'if upgrade time, no need to calculate the devices

                '--------- START get Planid from plans table ---------------
                Dim objPlan As New CPlan
                Dim MaxDevLimit As String
                objPlan.getPlaninfo(userContext.item("planid"), "", "")
                MaxDevLimit = objPlan.TotalConCurrentDev
                '--------- END get Planid from plans table -----------------


                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    ObjElog = LoggerService.gtInstance

                    objLogInOut = LogInOutService.getInstance
                    If objLogInOut.IsReachedMaxDev(userContext.item("billid"), MaxDevLimit) Then

                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Device Limit Reached -- MaxDevice Limit:" & MaxDevLimit & " ---- MAC : " & userContext.machineId & vbCrLf)
                        Return "MAXDEVREACHED"
                    Else
                        ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                    End If
                End If

            End If


        End If
        '---------------------- END If device limit reached or not -------------

        ObjElog = LoggerService.gtInstance
        If userContext.item("loginbycookie") = True Then
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        Else
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Not Available cookie ************************" & vbCrLf)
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
            loginId = objLogInOut.loginWithDevLimit(userContext, 1) '------- Device Limitation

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

            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then

            userContext.item("logintime") = Now

            Dim IsMultiLan As String = Trim(objSysConfig.GetConfig("IsMulLanguage"))

            If UCase(IsMultiLan) = "YES" Then
                Dim T_Date As String = Now.ToString("MM/dd/yyyy HH:mm:ss: fff")
                userContext.item("logintime") = T_Date
            End If

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.loginWithDevLimit(userContext, 0)  '------- Device Limitation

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

        Dim PlanAmount As Double
        Dim PAmt As String
        Dim sqlQuery, Guestname As String
        Dim Result As String

        Dim objSysconfig As New CSysConfig
        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        Guestname = Replace(userCntxt.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "Select guestid,GuestName from guest where GuestRoomNo = '" & userCntxt.roomNo & "' and GuestName = '" & Guestname & "' and GuestStatus = 'A'"

        RefResultset = objDbase.querySelect(sqlQuery)

        If RefResultset.HasRows Then

            userCntxt.item("grcid") = RefResultset("GuestId")
            userCntxt.item("guestName") = RefResultset("GuestName")
            'Return True
            Result = "SUCCESS"
        Else
            'Return False
            Result = "FAILURE"
        End If

        objElog = LoggerService.gtInstance
        objElog.write2LogFile(userCntxt.roomNo, Now() & " ==== Authentication Started ==================" & vbCrLf _
                                & "--------------------  Room Number: " & userCntxt.roomNo & vbCrLf _
                                & "--------------------  Last Name: " & Guestname & vbCrLf _
                                & "--------------------  Auth. Status: " & Result & vbCrLf _
                                & Now() & " ==== Authentication Finished =================" & vbCrLf & vbCrLf)
        If UCase(Result) = "SUCCESS" Then
            Return True
        Else
            Return False
        End If

    End Function

    Private Function DoAuthGetGuestCFACodes(ByRef userCntxt As UserContext) As Boolean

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

        sqlQuery = "SELECT GuestId, GuestName, GuestCFA0, GuestCFA1, GuestChkInTime, GuestExpChkOutTime FROM guest WHERE GuestRoomNo = '" & userCntxt.roomNo & "' AND GuestName = '" & Guestname & "' AND GuestStatus = 'A'"

        Ds = objDbase.DsWithoutUpdate(sqlQuery)

        If Ds.Tables(0).Rows.Count > 0 Then
            userCntxt.item("grcid") = Ds.Tables(0).Rows(0).Item("GuestId")
            userCntxt.item("guestName") = Ds.Tables(0).Rows(0).Item("GuestName")

            If IsDBNull(Ds.Tables(0).Rows(0).Item("GuestCFA0")) Then
                userCntxt.item("guestcfa0") = ""
            Else
                userCntxt.item("guestcfa0") = Ds.Tables(0).Rows(0).Item("GuestCFA0") 'Guest PCR MemberShip ID in "A0" field. EX: A0207883116 
            End If

            If IsDBNull(Ds.Tables(0).Rows(0).Item("GuestCFA1")) Then
                userCntxt.item("guestcfa1") = ""
            Else
                userCntxt.item("guestcfa1") = Ds.Tables(0).Rows(0).Item("GuestCFA1") 'Guest PackageCode in "A1" field.       EX: A1HSIA1 or A1HSIA2 or A1HSIA24 
            End If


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
        Else
            Result = "FAILURE"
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

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Private Function GetPremiumFreePlan(ByVal PCode As String) As String

        Dim objSysConfig As New CSysConfig
        Dim PackageCodes As String = Trim(UCase(objSysConfig.GetConfig("PackageCodes")))
        Dim GuestPkgCode As String = Trim(UCase(PCode))

        Dim PackArr() As String
        Dim GuestPackArr() As String
        Dim i, j As Integer
        Dim PackagePlanId As String

        Try
            GuestPackArr = GuestPkgCode.Split(",")
            PackArr = PackageCodes.Split(",")

            For i = 0 To GuestPackArr.Length - 1
                For j = 0 To PackArr.Length - 1
                    If Trim(GuestPackArr(i)) = Trim(PackArr(j)) Then
                        PackagePlanId = Mid(GuestPackArr(i), 5)

                        If PackagePlanId = "" Then
                            Return "-1"
                        Else
                            Return FetchPlanId(PackagePlanId)
                        End If
                    End If
                Next
            Next
            Return "-1"

        Catch ex As Exception

            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GetPremiumFreePlan", ex)

            Return "-1"
        End Try

    End Function

    Private Function FetchPlanId(ByVal PlanHour As String) As String

        Dim SQL_query As String
        Try

            SQL_query = "select PlanId from Plans where PlanShortName= '" & PlanHour & "' AND PlanType = 6 AND PlanGroup = 7"
            Dim objDBase As DbaseService = DbaseService.getInstance

            Dim tmpPlanId As Integer = objDBase.scalarquery(SQL_query)

            If tmpPlanId <> 0 Then
                Return tmpPlanId
            Else
                Return "-1"
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-FetchPlanId", ex)

            logger.write2LogFile("EX-FetchPlanId", SQL_query)
            Return "-1"
        End Try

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


            'If userContext.item("loginbycookie") = True Then
            '    SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
            '    "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.item("cookiemac") & "') " & _
            '            "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & T_Date & "')) ORDER BY  LogDetails.LoginId DESC"

            ''ElseIf objLogInOut.MACBasedRT_FIAS(userContext.roomNo, Guestname, userContext.machineId) Then 'Find MAC based remaining time, If MAC already login with avail RT, it happen RE-Login

            ''    SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
            ''      "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') AND (LogDetails.LoginMAC = '" & userContext.machineId & "') " & _
            ''              "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & T_Date & "')) ORDER BY  LogDetails.LoginId DESC"
            'Else

            SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                         "WHERE ((Bill.BillType = " & PMSBill.ROOM & " OR Bill.BillType = " & PMSBill.NR & ") AND (Guest.GuestName = '" & Guestname & "' OR Guest.GuestFirstName = '" & Guestname & "') " & _
                                                 "AND (Guest.GuestRoomNo = '" & userContext.roomNo & "') AND (Guest.GuestStatus = 'A') AND (LogDetails.LoginExpTime > '" & T_Date & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"
            'End If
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

    Public Function doAuthGetCred(ByRef userContext As UserContext) As String Implements IPMSService.doAuthGetCred

    End Function
End Class



