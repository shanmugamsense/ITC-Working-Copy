Public Class FIASPMSV004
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

        '===================== START Blocked Room ======================================
        Dim objSysConfig As New CSysConfig
        Dim EnableRNBlock As String = Trim(objSysConfig.GetConfig("EnableRoomBlock"))

        If UCase(EnableRNBlock) = "YES" Then
            Dim ObjBlockRoom As BlockRoom
            ObjBlockRoom = BlockRoom.getInstance

            If ObjBlockRoom.IsBlocked(userContext.roomNo) Then
                Return "ROOM BLOCKED"
            End If
        End If
        '===================== END Blocked Room ======================================

        Dim AuthStatus As Boolean
        AuthStatus = DoAuthentication(userContext)


        '===================== START COMPLEMENTARY FREE ROOM ACCESS OR NOT =================================

        Dim EnableFreeAccess As String = objSysConfig.GetConfig("FreeRoomAccess")

        If UCase(EnableFreeAccess) = "TRUE" Then ' Check the FreeAccess Enable or Not in hotel

            If AuthStatus = True Then
                Dim RNFreeAccess As New RoomFreeAccess.FreeAccess
                Dim Temp_guestName As String = Replace(Mid(userContext.guestName, 1, 15), "'", "''")

                If RNFreeAccess.IsAvailFreeAccessWithGuestID(userContext.roomNo, userContext.item("grcid")) Then
                    Dim FreePlanId As Long = objSysConfig.GetConfig("FreeRoomPlanId")
                    userContext.selectedPlanId = FreePlanId
                    userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

                ElseIf userContext.item("charge") = "YES" Then
                    userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

                Else
                    Return "PLAN SELECTION"
                End If
            End If

        Else
            Dim chkFreeAccess As New FreeAccess(userContext.roomNo)
            If chkFreeAccess.isFreeRoom() Then
                userContext.selectedPlanId = chkFreeAccess.freePlanId
                userContext.item("serviceaccess") = SERVICETYPE.FREE
            Else
                userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE
            End If
        End If

        '===================== END COMPLEMENTARY FREE ROOM ACCESS OR NOT =================================

        If AuthStatus Then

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

                If userContext.pmsVersion = "4.1" Then '------- Device Limitation
                    loginId = objLogInOut.loginWithDevLimit(userContext, 1)

                ElseIf userContext.pmsVersion = "4.2" Then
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
            tmsg = "Invalid Roomno and Lastname , please call reception for Roomno and lastname"

            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, "Invalid Roomno and Lastname")

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.RREGLF)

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

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        Dim objSysConfig As New CSysConfig
        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))
        'Dim MaxMACLimit As String = Trim(objSysConfig.GetConfig("RoomMaxMACLimit"))
        'Dim MaxDevLimit As String = Trim(objSysConfig.GetConfig("MaximumDeviceLimt"))

        '--------- START get Planid from plans table ---------------
        Dim objPlan As New CPlan
        Dim MaxDevLimit As String
        Dim MaxMACLimit As String
        objPlan.getPlaninfo(userContext.item("planid"), "", "")
        MaxDevLimit = objPlan.TotalConCurrentDev
        MaxMACLimit = MaxDevLimit
        '--------- END get Planid from plans table -----------------

        If userContext.pmsVersion = "4.1" Then '------- Device Limitation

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
                End If
            End If


        ElseIf userContext.pmsVersion = "4.2" Then '------- MAC Limitation

            objLogInOut = LogInOutService.getInstance
            If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                If MaxMACLimit = "" Then MaxMACLimit = "0"

                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.IsReachedMaxMAC(userContext.item("billid"), MaxMACLimit) Then

                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** MAC Limit Reached, MAC : " & userContext.machineId & vbCrLf)
                    Return "MAXMACREACHED"
                Else
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " **** Additional MAC address, MAC : " & userContext.machineId & vbCrLf)
                End If
            End If
        End If

        If userContext.item("loginbycookie") = True Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If

        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance

            If userContext.pmsVersion = "4.1" Then  '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)

            ElseIf userContext.pmsVersion = "4.2" Then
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

            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then

            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance


            If userContext.pmsVersion = "4.1" Then  '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)

            ElseIf userContext.pmsVersion = "4.2" Then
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

        Dim PlanAmount As Double
        Dim PAmt As String
        Dim sqlQuery, Guestname As String
        Dim Result As String = ""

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



