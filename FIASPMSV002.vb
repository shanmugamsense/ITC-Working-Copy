Public Class FIASPMSV002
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


        '===================== START Authentication =================================
        Dim AuthStatus As Boolean
        AuthStatus = DoAuthentication(userContext)
        '===================== END Authentication ===================================

        If AuthStatus = True Then

            Dim EnableFreeAccess As String = objSysConfig.GetConfig("FreeRoomAccess")

            If UCase(EnableFreeAccess) = "TRUE" Then ' Check the FreeAccess Enable or Not in hotel
                Dim RNFreeAccess As New RoomFreeAccess.FreeAccess
                Dim Temp_guestName As String = Replace(Mid(userContext.guestName, 1, 15), "'", "''")
                If RNFreeAccess.IsAvailFreeAccessWithGuestID(userContext.roomNo, userContext.item("grcid")) Then 'FreeAccess available for a guest
                    Dim FreePlanId As Long = objSysConfig.GetConfig("FreeRoomPlanId")
                    userContext.selectedPlanId = FreePlanId
                    userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
                    userContext.item("plantype") = "0"

                ElseIf userContext.item("charge") = "YES" Then
                    userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
                Else
                    Return "PLAN SELECTION"
                End If

            End If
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


                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                objLogInOut = LogInOutService.getInstance
                loginId = objLogInOut.loginWithMACLimit(userContext, 1) '------- MAC Limitation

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
        Dim MaxMACLimit As String

        If userContext.item("plantype") = "1" Then  ' 1 = STANDARD, 2 = DELUXE PLANS , 3 = PREMIUM PLANS
            MaxMACLimit = Trim(objSysConfig.GetConfig("MaxStandardMACLimit"))

        ElseIf userContext.item("plantype") = "2" Then
            MaxMACLimit = Trim(objSysConfig.GetConfig("MaxDeluxeMACLimit"))
        Else
            MaxMACLimit = Trim(objSysConfig.GetConfig("MaxPremiumMACLimit"))
        End If

        '---------------------- START If device limit reached or not -------------

        objLogInOut = LogInOutService.getInstance
        If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
            If MaxMACLimit = "" Then MaxMACLimit = "0"

            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance
            objLogInOut = LogInOutService.getInstance
            If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                ObjElog1.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                Return "MAXMACREACHED"
            Else
                ObjElog1.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
            End If
        End If
        '---------------------- END If device limit reached or not -------------

        Dim ObjElog As LoggerService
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

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.loginWithMACLimit(userContext, 1) '------- MAC Limitation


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

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.loginWithMACLimit(userContext, 0)  '------- MAC Limitation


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



