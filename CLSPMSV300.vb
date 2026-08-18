Public Class CLSPMSV300
    Implements IPMSService


    Const PMSName As String = "CLS"
    Const PMSVersion As String = "3.0.0"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim billId, loginId As String
        Dim m_Blockcount As Integer
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults


        Dim objBill As BillService
        Dim objLogInOut As LogInOutService
        Dim objSysConfig As New CSysConfig
        Dim objMail As MailService
        Dim objPlan As New CPlan
        '=====================FREE ROOM ACCESS START=================================
        Dim chkFreeAccess As New FreeAccess(userContext.roomNo)

        If chkFreeAccess.isFreeRoom() Then
            userContext.selectedPlanId = chkFreeAccess.freePlanId
            userContext.item("serviceaccess") = SERVICETYPE.FREE

        Else
            userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        End If
        '=====================FREE ROOM ACCESS END===================================

        If userContext.selectedPlanId <= 0 Then Return "Please Select a Plan"


        If DoAuthentication(userContext) Then

            iGatewayFact = GatewayServiceFactory.getInstance
            iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
            iGatewayResult = iGateway.add(userContext)

            If UCase(iGatewayResult.gtStatus) = "OK" Then

                userContext.item("logintime") = Now

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext, CDbl(objSysConfig.GetConfig("PerDayMaxLimitAmt")))
                'billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                objLogInOut = LogInOutService.getInstance
                loginId = objLogInOut.login(userContext, 1)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.ndxRLBPandANS)

                Return "Success"


            ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

            Else
                Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

            End If


        Else
            '--------START Guest Infomation Not Present In Database -----------
            Dim tmsg As String
            Dim BlockCount As Integer

            BlockCount = objSysConfig.GetConfig("BlockCount")

            Dim ObjBlockMac As BlockMAC
            ObjBlockMac = BlockMAC.getInstance
            m_Blockcount = ObjBlockMac.BlockCount(userContext.machineId)

            objMail = MailService.getInstance

            If ObjBlockMac.BlockMAC(userContext.machineId, m_Blockcount) Then

                objMail.SendAdminMail(userContext, ErrTypes.RLFMACBK)
                tmsg = "Sorry! you have tried times with wrong credentials, so your Machine has been blocked to access internet, Please contact Welcomassistance"
            Else
                objMail.SendAdminMail(userContext, ErrTypes.RLF)
                tmsg = "Invalid Roomno and Password"
            End If

            userContext.item("failtype") = "1"
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, tmsg)


            Return tmsg
            '--------END Guest Infomation Not Present In Database -----------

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

        iGatewayFact = GatewayServiceFactory.getInstance
        iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
        iGatewayResult = iGateway.add(userContext)

        If UCase(iGatewayResult.gtStatus) = "OK" Then
            userContext.item("logintime") = Now

            objLogInOut = LogInOutService.getInstance
            loginId = objLogInOut.login(userContext, 1)

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.ndxRReLANS)
            Else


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

    Private Function DoAuthentication(ByRef userCntxt As UserContext) As Boolean

        Dim SQL_query As String

        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        objDbase = DbaseService.getInstance

        SQL_query = "Select guestid, GuestNofDStay, GuestCompCode,GuestName from guest where (GuestRoomNo = '" & userCntxt.roomNo & "' and GuestAltPassword = '" & userCntxt.password & "' and GuestStatus = 'A')"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then

            userCntxt.item("grcid") = RefResultset("GuestId")
            userCntxt.item("guestname") = RefResultset("GuestName")
            userCntxt.item("guestnoofstay") = RefResultset("GuestNofDStay")
            userCntxt.item("guestcompcode") = RefResultset("GuestCompCode")
            RefResultset.Close()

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



