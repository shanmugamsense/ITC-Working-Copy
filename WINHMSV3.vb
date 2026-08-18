Public Class WINHMSV3
    Implements IPMSService


    Const PMSName As String = "WINHMS"
    Const PMSVersion As String = "2.0.0"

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

        Dim AuthStatus As String
        AuthStatus = DoAuthentication(userContext)

        '===================== START COMPLEMENTARY FREE ROOM ACCESS OR NOT =================================

        Dim EnableFreeAccess As String = objSysConfig.GetConfig("FreeRoomAccess")

        If UCase(EnableFreeAccess) = "TRUE" Then ' Check the FreeAccess Enable or Not in hotel

            If UCase(AuthStatus) = "SUCCESS" Then
                Dim RNFreeAccess As New RoomFreeAccess.FreeAccess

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

        If AuthStatus = "SUCCESS" Then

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

            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userContext, AuthStatus)

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.RREGLF)

            Return AuthStatus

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
            loginId = objLogInOut.login(userContext, 1)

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

    Private Function DoAuthentication(ByRef userCntxt As UserContext) As String

#If DEBUG Then

        Dim gs As GuestService
        gs = GuestService.getInstance
        Dim tmpctx As New UserCredential
        tmpctx.usrId = userCntxt.roomNo
        tmpctx.passwd = "test"
        tmpctx.addtionalPasswd = userCntxt.regCode
        userCntxt.item("grcid") = gs.NewGuestRegcode(tmpctx)

        Return "SUCCESS"
#Else
        'Dim t As New Web2WinInterface.Web2WinAppInterface(userCntxt.roomNo, userCntxt.item("websessionid"))
        'Dim authdata As String = t.GetRoomInfo()


        'If UCase(authdata) = "" Then
        '    Return "PMS_TIMEDOUT"

        'ElseIf UCase(t.clientlastname) = "" Or UCase(t.clientlastname) = "NOT VALID ROOM" Then
        '    Return "INVALID ROOM NUMBER"
        '    Return "Dear Guest! There is a Technical problem.Please contact reception for the internet connection " ''''Delhi Metropolitan 
        'ElseIf UCase(t.clientlastname) = "" Then
        '    Return "Dear Guest! There is a Technical problem.Please contact reception for the internet connection " ''''Delhi Metropolitan 
        'ElseIf UCase(t.clientlastname) = "NOT VALID ROOM" Then
        '    Return "INVALID ROOM NUMBER"

        'Else
        '    If t.clientregcode = userCntxt.regCode Then
        '        Dim gs As GuestService
        '        gs = GuestService.getInstance
        '        Dim tmpctx As New UserCredential
        '        tmpctx.usrId = userCntxt.roomNo
        '        tmpctx.passwd = t.clientlastname
        '        tmpctx.addtionalPasswd = t.clientregcode
        '        userCntxt.item("grcid") = gs.NewGuestRegcode(tmpctx)

        '        Return "SUCCESS"

        '    Else
        '        Return "INVALID ROOM / REGCODE"

        '    End If
        'End If

#End If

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
