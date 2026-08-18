Public Class FidelioPMSServiceV238
    Implements IPMSService

    Const PMSName As String = "FIDELIO"
    Const PMSVersion As String = "2.3.8"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin
        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""
        Dim pmsGuestname As String = ""
        Dim guestId, billId, loginId As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults
        Dim objDbase As DbaseService
        Dim sql_query As String
        Dim loginprocess As String


        Dim objDoAuth As New CRealAuthV8

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService

        Dim objMail As MailService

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

        Call objDoAuth.DoAuthentication(userContext, pmsRMessage, pmsRCode, pmsGuestname)

        'Testing Purpose added.
        'pmsRCode = "0"


        userContext.item("pmsrcode") = pmsRCode
        userContext.item("pmsrmessage") = pmsRMessage
        userContext.item("guestname") = pmsGuestname


        Select Case pmsRCode
            Case "-1"
                Return pmsRMessage

            Case "0"

                objGuest = GuestService.getInstance
                guestId = objGuest.NewGuest(userContext)
                userContext.item("grcid") = guestId

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                iGatewayFact = GatewayServiceFactory.getInstance
                iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
                iGatewayResult = iGateway.add(userContext)

                If UCase(iGatewayResult.gtStatus) = "OK" Then
                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance
                    loginId = objLogInOut.login(userContext, 1)

                    loginprocess = ConfigurationSettings.AppSettings("LoginProcess")
                    If UCase(loginprocess) = "YES" Then
                        '--------------------------- START avoid Parallel Login Process ---------------
                        objDbase = DbaseService.getInstance
                        sql_query = "Update Process Set ProcessStatus = 2 Where (UsrIP1 = '" & userContext.item("UsrIP1") & "' And usrIP2 = '" & userContext.item("UsrIP2") & "')"
                        objDbase.insertUpdateDelete(sql_query)
                        '--------------------------- END avoid Parallel Login Process -----------------
                    End If
                    '--------------- START Add Users Table -------------------------------
                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.Users(userContext)
                    '--------------- END Add Users Table ---------------------------------

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLBPandANSGT)

                    Return "Success"

                ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance
                    loginId = objLogInOut.login(userContext, 0)


                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLFbutBPGT)

                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance
                    loginId = objLogInOut.login(userContext, 0)


                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLFbutBPGT)

                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                Else
                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                End If

            Case "15"
                'Time out

                'iGatewayFact = GatewayServiceFactory.getInstance
                'iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
                'iGatewayResult = iGateway.add(userContext)

                'If UCase(iGatewayResult.gtStatus) = "OK" Then
                '    userContext.item("logintime") = Now

                '    objLogInOut = LogInOutService.getInstance
                '    objLogInOut.LoginAudit(userContext)

                '    objMail = MailService.getInstance
                '    objMail.SendAdminMail(userContext, ErrTypes.NaLANSBF)

                '    Return "Success"

                'ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                '    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                'ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                '    userContext.item("logintime") = Now

                '    objLogInOut = LogInOutService.getInstance
                '    objLogInOut.loginfail(userContext, "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

                '    'objMail = MailService.getInstance
                '    'objMail.SendAdminMail(userContext, ErrTypes)

                '    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                'Else
                '    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                'End If
                Return "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage

            Case Else
                'authentication was  fail.

                Dim tmsg As String = "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                objLogInOut = LogInOutService.getInstance

                If userContext.item("accesstype") = "1" Then
                    userContext.item("guestname") = pmsRMessage
                Else
                    userContext.item("guestname") = userContext.guestName
                End If

                objLogInOut.loginfail(userContext, tmsg)
                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLFGT)

                '-----------------------START IF PMS send the error message, here modify the error msg
                Dim helpdeskext As String
                Dim objSysConfig As New CSysConfig
                helpdeskext = objSysConfig.GetConfig("HlpDskExt")

                If pmsRMessage = "ROOM VACANT" Or pmsRMessage = "GUEST NOT FOUND" Then
                    Return "Dear Guest, Room Vacant - Please Contact Our Help Desk at " & helpdeskext

                ElseIf pmsRMessage = "INVALID ROOM" Then
                    Return "Dear Guest, Invalid Roomnumber / Guestname - Please Contact Our Help Desk at " & helpdeskext

                Else
                    Return "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                End If
                '-----------------------END IF PMS send the error message, here modify the error msg
        End Select

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim loginId As String

        Dim objDbase As DbaseService
        Dim sql_query As String
        Dim loginprocess As String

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

            loginprocess = ConfigurationSettings.AppSettings("LoginProcess")
            If UCase(loginprocess) = "YES" Then
                '--------------------------- START avoid Parallel Login Process ---------------
                objDbase = DbaseService.getInstance
                sql_query = "Update Process Set ProcessStatus = 2 Where (UsrIP1 = '" & userContext.item("UsrIP1") & "' And usrIP2 = '" & userContext.item("UsrIP2") & "')"
                objDbase.insertUpdateDelete(sql_query)
                '--------------------------- END avoid Parallel Login Process -----------------

            End If

            '--------------- START Add Users Table -------------------------------
            objLogInOut = LogInOutService.getInstance
            objLogInOut.Users(userContext)
            '--------------- END Add Users Table ---------------------------------


            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
            Else
                '-- To delete old mac from nomadix , if the user logs in new laptop
                iGateway.delete(userContext)

                objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgS)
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
                objMail.SendAdminMail(userContext, ErrTypes.RReLF)
            Else
                '-- To delete old mac from nomadix , if the user logs in new laptop
                iGateway.delete(userContext)

                objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgF)
            End If


            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        Else
            Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

        End If

    End Function

    Public Function reNew(ByRef userContext As UserContext) As String Implements IPMSService.reNew

        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""
        Dim pmsGuestname As String = ""
        Dim guestId, billId, loginId As String
        ' Dim iGateway As IGatewayService
        ' Dim iGatewayFact As GatewayServiceFactory
        ' Dim iGatewayResult As GatewayResults
        Dim objDbase As DbaseService
        Dim sql_query As String
        Dim loginprocess As String


        Dim objDoAuth As New CRealAuthV8

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService

        Dim objMail As MailService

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

        Call objDoAuth.DoAuthentication(userContext, pmsRMessage, pmsRCode, pmsGuestname)

        'Testing Purpose added.
        pmsRCode = "0"


        userContext.item("pmsrcode") = pmsRCode
        userContext.item("pmsrmessage") = pmsRMessage
        userContext.item("guestname") = pmsGuestname


        Select Case pmsRCode
            Case "-1"
                Return pmsRMessage

            Case "0"

                objGuest = GuestService.getInstance
                guestId = objGuest.NewGuest(userContext)
                userContext.item("grcid") = guestId

                objBill = BillService.getInstance
                billId = objBill.RaiseBill(userContext)
                userContext.item("billid") = billId

                'iGatewayFact = GatewayServiceFactory.getInstance
                'iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
                'iGatewayResult = iGateway.add(userContext)

                'If UCase(iGatewayResult.gtStatus) = "OK" Then
                userContext.item("logintime") = Now

                objLogInOut = LogInOutService.getInstance
                loginId = objLogInOut.login(userContext, 1)

                loginprocess = ConfigurationSettings.AppSettings("LoginProcess")
                If UCase(loginprocess) = "YES" Then
                    '--------------------------- START avoid Parallel Login Process ---------------
                    objDbase = DbaseService.getInstance
                    sql_query = "Update Process Set ProcessStatus = 2 Where (UsrIP1 = '" & userContext.item("UsrIP1") & "' And usrIP2 = '" & userContext.item("UsrIP2") & "')"
                    objDbase.insertUpdateDelete(sql_query)
                    '--------------------------- END avoid Parallel Login Process -----------------
                End If
                '--------------- START Add Users Table -------------------------------
                objLogInOut = LogInOutService.getInstance
                objLogInOut.Users(userContext)
                '--------------- END Add Users Table ---------------------------------

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLBPandANSGT)

                Return "Success"

                'ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                '    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                'ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                '    userContext.item("logintime") = Now

                '    objLogInOut = LogInOutService.getInstance
                '    loginId = objLogInOut.login(userContext, 0)


                '    objMail = MailService.getInstance
                '    objMail.SendAdminMail(userContext, ErrTypes.RLFbutBPGT)

                '    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                'Else
                '    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                'End If

            Case "15"
                'Time out

                'iGatewayFact = GatewayServiceFactory.getInstance
                'iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
                'iGatewayResult = iGateway.add(userContext)

                'If UCase(iGatewayResult.gtStatus) = "OK" Then
                '    userContext.item("logintime") = Now

                '    objLogInOut = LogInOutService.getInstance
                '    objLogInOut.LoginAudit(userContext)

                '    objMail = MailService.getInstance
                '    objMail.SendAdminMail(userContext, ErrTypes.NaLANSBF)

                '    Return "Success"

                'ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                '    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                'ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                '    userContext.item("logintime") = Now

                '    objLogInOut = LogInOutService.getInstance
                '    objLogInOut.loginfail(userContext, "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

                '    'objMail = MailService.getInstance
                '    'objMail.SendAdminMail(userContext, ErrTypes)

                '    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                'Else
                '    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                'End If
                Return "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage

            Case Else
                'authentication was  fail.

                Dim tmsg As String = "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                objLogInOut = LogInOutService.getInstance

                If userContext.item("accesstype") = "1" Then
                    userContext.item("guestname") = pmsGuestname
                Else
                    userContext.item("guestname") = userContext.guestName
                End If

                objLogInOut.loginfail(userContext, tmsg)
                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLFGT)

                '-----------------------START IF PMS send the error message, here modify the error msg
                Dim helpdeskext As String
                Dim objSysConfig As New CSysConfig
                helpdeskext = objSysConfig.GetConfig("HlpDskExt")

                If pmsRMessage = "ROOM VACANT" Or pmsRMessage = "GUEST NOT FOUND" Then
                    Return "Dear Guest, Room Vacant - Please Contact Our Help Desk at " & helpdeskext

                ElseIf pmsRMessage = "INVALID ROOM" Then
                    Return "Dear Guest, Invalid Roomnumber / Guestname - Please Contact Our Help Desk at " & helpdeskext

                Else
                    Return "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                End If
                '-----------------------END IF PMS send the error message, here modify the error msg
        End Select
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

Friend Class CRealAuthV8
    Inherits System.Web.UI.Page

    Sub DoAuthentication(ByRef userCntxt As UserContext, ByRef RetMsg As String, ByRef RetCode As String, ByRef PMSGuestname As String)
        Dim PMSrcode As Integer
        Dim PMSrMsg As String = ""
        Dim ServiceTax, LuxuryTax, PlanAmount, tempPlanamount, MaxAmount As Double
        Dim PAmt, PAmtWithTax, PAmtStax, PAmtLTax, RoomNo, GuestName As String
        Dim Recordno As Integer
        Dim FirstLoginTime As Date
        Dim FirstLoginAccess As Long
        Dim PerdaySec As Long = 86400


        Dim RefObjPMS As Object
        Dim ObjSysconfig As New CSysConfig
        Dim ObjElog As LoggerService
        Dim ObjPlan As New CPlan

        ObjElog = LoggerService.gtInstance

        ObjPlan.getPlaninfo(userCntxt.selectedPlanId)
        PlanAmount = ObjPlan.planAmount
        userCntxt.item("perdayamount") = PlanAmount

        '--------------- START Perday bill amount limit --------------
        If ObjPlan.planTime < 86400 Then

            MaxAmount = Convert.ToDouble(ObjSysconfig.GetConfig("Dft24hrsAmount"))
            Dim objBill As BillService
            objBill = BillService.getInstance
            tempPlanamount = MaxAmount - objBill.GetOldBillAmount(userCntxt.roomNo, userCntxt.guestName)

            If tempPlanamount < 0 Then
                PlanAmount = 0
                userCntxt.item("perdayamount") = 0
                userCntxt.item("maxamountreached") = 1 'Posted perday limit amount
             
            ElseIf PlanAmount > tempPlanamount Then
                PlanAmount = tempPlanamount
                userCntxt.item("perdayamount") = PlanAmount

                FirstLoginTime = objBill.GetFirstLoginTime(userCntxt.roomNo, userCntxt.guestName)

                FirstLoginAccess = DateDiff(DateInterval.Second, FirstLoginTime, Now)
                userCntxt.item("firstloginAccess") = PerdaySec - FirstLoginAccess
                userCntxt.item("maxamountreached") = 1 ' Posted perday limit amount
            Else
                userCntxt.item("perdayamount") = PlanAmount
                userCntxt.item("maxamountreached") = 0 ' Posted Original Amount
            End If
        End If
        '--------------- END Perday bill amount limit --------------

        ServiceTax = CDbl(ObjSysconfig.GetConfig("ServiceTax"))
        LuxuryTax = CDbl(ObjSysconfig.GetConfig("LuxuaryTax"))

        PAmt = FormatAmount(PlanAmount)
        PAmtStax = FormatAmount(CalTax(PlanAmount, ServiceTax))
        PAmtLTax = FormatAmount(CalTax(PlanAmount, LuxuryTax))
        PAmtWithTax = FormatAmount(CDbl(PAmtLTax) + CDbl(PAmtStax) + PlanAmount)

        RoomNo = userCntxt.roomNo
        GuestName = Mid(userCntxt.guestName, 1, 16)

        'PMS Communication (Actuall Authentication) Started


        RefObjPMS = Server.CreateObject("msensePMSConn.pmsConnect")

        'Logging the PMS Transcation Started(1/2)
        ObjElog.write2LogFile(RoomNo, "================== Bill Posting Started ==================" & vbCrLf & vbCrLf _
                            & Now() & "--Request for Bill Post" & vbCrLf _
                            & "--------------------  Room Number: " & RoomNo & vbCrLf _
                            & "--------------------  Guest Name: " & GuestName & vbCrLf _
                            & "--------------------  Plan Amount: " & PAmt & vbCrLf _
                            & "--------------------  Service Tax: " & PAmtStax & vbCrLf _
                            & "--------------------  Luxury Tax: " & PAmtLTax & vbCrLf _
                            & "--------------------  PAmtWithTax: " & PAmtWithTax & vbCrLf _
                            & "--------------------  Recordno: " & Recordno & vbCrLf)
        'Logging the PMS Transcation Stopped(1/2)
        Try
            PMSrcode = RefObjPMS.validateUser(GuestName, RoomNo, PAmtWithTax, PAmt, PAmtStax, PAmtLTax, Recordno)
            PMSrMsg = RefObjPMS.return_mess
            PMSGuestname = RefObjPMS.return_guestname  'get the guestname from MsensePMSSrv
            RetCode = PMSrcode
            RetMsg = PMSrMsg
        Catch ex As Exception
            ObjElog.writeExceptionLogFile(userCntxt.roomNo, ex)
            RetCode = "-1"
            RetMsg = "MsensePMS 2.3.8 Configuration Error"
        End Try
        'PMS Communication (Actuall Authentication) Stopped

        'Logging the PMS Transcation Started(2/2)
        ObjElog.write2LogFile(RoomNo, Now() & "--PMS Return code: " & PMSrcode & vbCrLf _
                            & "--------------------  PMS Return Msg: " & PMSrMsg & vbCrLf _
                            & "======================= Bill Posting Finished =============================" & vbCrLf & vbCrLf)

        'Logging the PMS Transcation Stopped(2/2)
    End Sub

    Function CalTax(ByVal PAmount As Double, ByVal TaxinPercentage As Double) As Double
        Return (PAmount * TaxinPercentage / 100)
    End Function

    Function FormatAmount(ByVal Amount As Double) As String
        Return CStr(FormatNumber(Amount, 2, , , TriState.False))
    End Function

End Class

