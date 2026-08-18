Imports MsgQueueV3
Public Class AmadeusPMSV001
    Implements IPMSService

    Const PMSName As String = "AMADEUS"
    Const PMSVersion As String = "1.1"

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

        Dim NRIdLen As String = Trim(objSysConfig.GetConfig("NRIdLength"))
        Dim AuthStatus As Boolean
        If userContext.roomNo.Trim.Length > NRIdLen Then
            AuthStatus = DoAuthentication_NR(userContext) 'Authendication for Non-Resident Guest
        Else
            AuthStatus = DoAuthentication(userContext)
        End If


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

                If userContext.pmsVersion = "1.1" Then  '------- Device Limitation
                    loginId = objLogInOut.loginWithDevLimit(userContext, 1)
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


        Dim objSysConfig As New CSysConfig
        ' --------------------START If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----
        Dim InetAftChkOut As String = Trim(objSysConfig.GetConfig("AllowInetAfterChkOut"))

        If UCase(InetAftChkOut) = "NO" Then
            Dim NRIdLen As String = Trim(objSysConfig.GetConfig("NRIdLength"))
            Dim AuthStatus As Boolean
            If userContext.roomNo.Trim.Length > NRIdLen Then
                AuthStatus = DoAuthentication_NR(userContext) 'Authendication for Non-Resident Guest
            Else
                AuthStatus = DoAuthentication(userContext)
            End If

            If AuthStatus = False Then
                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(userContext.roomNo, Now() & " ----- Guest Checkout")

                Return "Invalid Roomno and Lastname , please call reception for Roomno and lastname"
            End If

        End If
        ' --------------------END If Guest checkout then try to Re-login, it will not happen (AllowInetAfterChkOut = "NO") ----

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        Dim MacChangeOpt As String = Trim(objSysConfig.GetConfig("MACChangeOption"))


        If userContext.pmsVersion = "1.1" Then  '------- Device Limitation

            If userContext.item("loginbycookie") = False Then

                '--------- START get Planid from plans table ---------------
                Dim objPlan As New CPlan
                Dim MaxDevLimit As String
                objPlan.getPlaninfo(userContext.item("planid"), "", "")
                MaxDevLimit = objPlan.TotalConCurrentDev
                '--------- END get Planid from plans table -----------------

                objLogInOut = LogInOutService.getInstance
                If objLogInOut.FindAlreadyUsedMAC(userContext.item("billid"), userContext.machineId) Then
                    If MaxDevLimit = "" Then MaxDevLimit = "0"

                    Dim ObjElog As LoggerService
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

            If userContext.pmsVersion = "1.1" Then   '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 1)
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


            If userContext.pmsVersion = "1.1" Then   '------- Device Limitation
                loginId = objLogInOut.loginWithDevLimit(userContext, 0)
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

    ''' <summary>
    ''' Authendication for ROOM guest
    ''' </summary>
    ''' <param name="userCntxt"></param>
    ''' <returns>TRUE</returns>
    ''' <remarks>FALSE</remarks>
    Private Function DoAuthentication(ByRef userCntxt As UserContext) As Boolean

        Dim sqlQuery, Guestname As String
        Dim Result As String = ""

        Dim objElog As LoggerService
        Dim objPlan As New CPlan
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        Guestname = Replace(userCntxt.guestName, "'", "''") '---- Only for database operation

        objElog = LoggerService.gtInstance

        objDbase = DbaseService.getInstance

        sqlQuery = "Select guestid,GuestName from guest where (GuestRoomNo = '" & userCntxt.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestStatus = 'A'"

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


    ''' <summary>
    ''' Authendication for Non-Resident Guest
    ''' </summary>
    ''' <param name="userCntxt"></param>
    ''' <returns>TRUE</returns>
    ''' <remarks>FALSE</remarks>
    Private Function DoAuthentication_NR(ByRef userCntxt As UserContext) As String

        Const STX As Char = Chr(2)
        Const ETX As Char = Chr(3)

        Dim Result As String = ""
        Dim sqlQuery, Guestname As String
        Dim InqStr As String = ""
        ' Dim InqRespose As String = ""

        Dim objSysconfig As New CSysConfig
        Dim NRInqWaitSec As Integer = Trim(objSysconfig.GetConfig("NRInqWaitSec"))

        Dim objElog As LoggerService
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        objElog = LoggerService.gtInstance
        objDbase = DbaseService.getInstance

        If userCntxt.item("charge") <> "YES" Then

            InqStr = "I,B1" & userCntxt.roomNo

            objElog = LoggerService.gtInstance
            objElog.write2LogFile(userCntxt.roomNo, Now() & " --- START Send NR-Inquiry String --- " & vbCrLf _
                                & "------------------------ " & InqStr)

            Dim objMsgQ As MsgQueueV3.QueueCom = New QueueCom("toPms")
            objMsgQ.addInQ(InqStr, "NRQuery", Messaging.MessagePriority.Normal)

            '----------------- START waiting for the NR Room Inquiry Response --------
            NRInqWaitSec = NRInqWaitSec * 1000
            Threading.Thread.Sleep(NRInqWaitSec)
            '----------------- END waiting for the NR Room Inquiry Response --------

            objElog.write2LogFile(userCntxt.roomNo, Now() & " --- End Send NR-Inquiry String ------" & vbCrLf)

        End If

        '---------------------- START Check the Database -------------------
        Guestname = Replace(userCntxt.guestName, "'", "''") '---- Only for database operation

        sqlQuery = "SELECT COUNT(*) FROM guest WHERE (GuestRoomNo = '" & userCntxt.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestUserType = 4 AND GuestStatus = 'A'"
        Dim GuestCount As Integer = objDbase.scalarquery(sqlQuery)

        If GuestCount = 1 Then

            sqlQuery = "SELECT guestid, GuestName FROM guest WHERE (GuestRoomNo = '" & userCntxt.roomNo & "') AND (GuestName = '" & Guestname & "' OR GuestFirstName = '" & Guestname & "') AND GuestUserType = 4 AND GuestStatus = 'A'"

            RefResultset = objDbase.querySelect(sqlQuery)

            If RefResultset.HasRows Then

                userCntxt.item("grcid") = RefResultset("GuestId")
                userCntxt.item("guestName") = RefResultset("GuestName")
                userCntxt.item("usertype") = EUSERTYPE.NR
                Result = "SUCCESS"
                Return Result
            Else

                userCntxt.item("usertype") = EUSERTYPE.NR
                Result = "FAILURE"
                Return Result
            End If

        Else
            Result = "SHARER"
            Return Result
        End If

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew
        Return Nothing
    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet
        Return Nothing
    End Function

    Public Function doAuth(ByRef userContext As UserContext) As Boolean Implements IPMSService.doAuth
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



