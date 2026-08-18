
Public Class OPERAPMSRLPN4

    Implements IPMSService


    Const PMSName As String = "OPERAPMS"
    Const PMSVersion As String = "029.1"
    Const PMSVersion1 As String = "111"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim guestId, billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objDoAuth As New CRealAuth

        Dim objBill As BillService
        Dim objGuest As GuestService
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
        '----------------------- END Blocked Room ------------------------------------------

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


        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" And UCase(iGatewayResult.gtErrorMsg) = "SUCCESS" Then
            userContext.item("logintime") = Now
            objGuest = GuestService.getInstance
            guestId = objGuest.NewGuestRegcode(userContext)
            userContext.item("grcid") = guestId

            objBill = BillService.getInstance
            billId = objBill.RaiseBill(userContext)
            userContext.item("billid") = billId

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.login(userContext, 1)

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.ndxRLBPandANS)

            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "OK" And UCase(iGatewayResult.gtErrorMsg) = "INVALID_USER" Then
            'authentication was  failed.
            Dim tmsg As String = iGatewayResult.gtErrorMsg
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, tmsg)

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.ndxRLF)


            Return "INVALID CREDENTIAL"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

            'Return "Dear Guest, Sorry for the inconvenience please call our Cyber Support at Ext." & helpdeskext

        ElseIf UCase(iGatewayResult.gtErrorMsg) = "VALID_USER" Then
            Return "Success"

        Else
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        End If

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim loginId As String

        Dim ObjElog As LoggerService

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

        If userContext.item("loginbycookie") = True Then

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userContext.roomNo, Now() & " ************************ Cookie based login ************************" & vbCrLf)
        End If


        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion1)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.login(userContext, 1)

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLANS)
            Else
                '-- To delete old mac from nomadix , If the user login in new laptop
                iGateway.delete(userContext)
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLMACchgS)
            End If

            Return "Success"

        ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.login(userContext, 0)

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
        Return Nothing
    End Function

    Public Function getBalaceInet(ByRef userContext As UserContext) As Long Implements IPMSService.getBalaceInet
        Dim SQL_query, OldMAC As String
        Dim Ctime, Itime, Otime, Etime As DateTime
        Dim Accesstime, GrCId, BillId, PlanId, Rtime As Long
        Dim AccessGranted As Boolean
        Dim Guestname As String
        Dim RefResultset As Odbc.OdbcDataReader
        Dim objDbase As DbaseService

        Dim objLogInOut As LogInOutService
        objLogInOut = LogInOutService.getInstance

        Guestname = Replace(userContext.guestName, "'", "''")  '---- Only for database operation

        Ctime = Now

        objDbase = DbaseService.getInstance

        '-------------- Check the lastname and Regcode only for room Shifting -----------
        SQL_query = "SELECT * FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " & _
                                         "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (Guest.GuestName = '" & Guestname & "') " & _
                                                 "AND (GuestRegCode = '" & userContext.regCode & "') AND (LogDetails.LoginExpTime > '" & Ctime & "')) ORDER BY  LogDetails.LoginBillid DESC, LogDetails.LoginId DESC"


        RefResultset = objDbase.querySelect(SQL_query)


        If RefResultset.HasRows Then

            GrCId = RefResultset("GuestId")

            If Not IsDBNull(RefResultset("LogoutTime")) Then
                Otime = RefResultset("LogoutTime")
            Else
                Otime = #1/1/1970#
            End If

            Itime = RefResultset("LoginTime")
            Etime = RefResultset("LoginExpTime")
            Accesstime = RefResultset("LoginPlanTime")
            BillId = RefResultset("LoginBillId")
            PlanId = RefResultset("BillPlanId")
            AccessGranted = RefResultset("LoginAccessGranted")
            OldMAC = RefResultset("LoginMAC")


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
