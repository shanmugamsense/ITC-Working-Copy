Public Class FidelioPMSServiceV233
    Implements IPMSService

    Const PMSName = "FIDELIO"
    Const PMSVersion = "2.3.3"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin
        Dim pmsRCode, pmsRMessage As String
        Dim guestId, billId, loginId As String
        Dim loginprocess, sql_query As String
        Dim NightAudit As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objDoAuth As New CRealAuthC  'C - capping added

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objDbase As DbaseService
        Dim ObjElog As LoggerService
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

        Call objDoAuth.DoAuthentication(userContext, pmsRMessage, pmsRCode)

        'Testing Purpose added.
        'pmsRCode = "0"

        userContext.item("pmsrcode") = pmsRCode
        userContext.item("pmsrmessage") = pmsRMessage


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
                        Try

                            objDbase = DbaseService.getInstance
                            sql_query = "Update Process Set ProcessStatus = 2 Where (UsrIP1 = '" & userContext.item("UsrIP1") & "' And usrIP2 = '" & userContext.item("UsrIP2") & "')"
                            objDbase.insertUpdateDelete(sql_query)
                        Catch ex As Exception

                            ObjElog = LoggerService.gtInstance
                            ObjElog.write2LogFile("ProCount-Exception", "================== START Update status on PMS 2.3.3 ==================" & vbCrLf _
                          & "--------------------  Query: " & sql_query & vbCrLf _
                          & "================== END Update status on PMS2.3.3 ==================" & vbCrLf)
                        End Try
                        '--------------------------- END avoid Parallel Login Process -----------------

                        '-----START INSERT to ProcessCount table
                        Try

                            sql_query = "INSERT INTO processcount (processId, ProcessStatus,ProcessTime) SELECT processId, processstatus, now() FROM process WHERE UsrIP1 = '" & userContext.item("UsrIP1") & "' And usrIP2 = '" & userContext.item("UsrIP2") & "'"
                            objDbase.insertUpdateDelete(sql_query)
                        Catch ex As Exception

                            ObjElog = LoggerService.gtInstance
                            ObjElog.write2LogFile("ProCount-Exception", "================== START Update status on PMS 2.3.3 ==================" & vbCrLf _
                          & "--------------------  Query: " & sql_query & vbCrLf _
                          & "================== END Update status on PMS2.3.3 ==================" & vbCrLf)

                        End Try
                        '-----END INSERT to ProcessCount table
                    End If


                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLBPandANS)

                    Return "Success"

                ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then

                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance
                    loginId = objLogInOut.login(userContext, 0)

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLFbutBP)

                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                    userContext.item("logintime") = Now

                    objLogInOut = LogInOutService.getInstance
                    loginId = objLogInOut.login(userContext, 0)

                    objMail = MailService.getInstance
                    objMail.SendAdminMail(userContext, ErrTypes.RLFbutBP)

                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                Else
                    Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                End If

            Case "15"

                'Time out
                Dim objSysConfig As New CSysConfig
                NightAudit = objSysConfig.GetConfig("NightAudit")

                If UCase(NightAudit) = "YES" Then


                    iGatewayFact = GatewayServiceFactory.getInstance
                    iGateway = iGatewayFact.getGatewayService(PMSName, PMSVersion)
                    iGatewayResult = iGateway.add(userContext)

                    If UCase(iGatewayResult.gtStatus) = "OK" Then
                        userContext.item("logintime") = Now

                        objLogInOut = LogInOutService.getInstance
                        objLogInOut.LoginAudit(userContext)

                        loginprocess = ConfigurationSettings.AppSettings("LoginProcess")

                        If UCase(loginprocess) = "YES" Then
                            '--------------------------- START avoid Parallel Login Process ---------------
                            Try

                                objDbase = DbaseService.getInstance
                                sql_query = "Update Process Set ProcessStatus = 2 Where (UsrIP1 = '" & userContext.item("UsrIP1") & "' And usrIP2 = '" & userContext.item("UsrIP2") & "')"
                                objDbase.insertUpdateDelete(sql_query)
                            Catch ex As Exception

                                ObjElog = LoggerService.gtInstance
                                ObjElog.write2LogFile("ProCount-Exception", "================== START Update status on PMS 2.3.3 ==================" & vbCrLf _
                              & "--------------------  Query: " & sql_query & vbCrLf _
                              & "================== END Update status on PMS2.3.3 ==================" & vbCrLf)
                            End Try
                            '--------------------------- END avoid Parallel Login Process -----------------

                            '-----START INSERT to ProcessCount table
                            Try

                                sql_query = "INSERT INTO processcount (processId, ProcessStatus,ProcessTime) SELECT processId, processstatus, now() FROM process WHERE UsrIP1 = '" & userContext.item("UsrIP1") & "' And usrIP2 = '" & userContext.item("UsrIP2") & "'"
                                objDbase.insertUpdateDelete(sql_query)
                            Catch ex As Exception

                                ObjElog = LoggerService.gtInstance
                                ObjElog.write2LogFile("ProCount-Exception", "================== START Update status on PMS 2.3.3 ==================" & vbCrLf _
                              & "--------------------  Query: " & sql_query & vbCrLf _
                              & "================== END Update status on PMS2.3.3 ==================" & vbCrLf)

                            End Try
                            '-----END INSERT to ProcessCount table
                        End If


                        objMail = MailService.getInstance
                        objMail.SendAdminMail(userContext, ErrTypes.NaLANSBF)

                        Return "Success"

                    ElseIf UCase(iGatewayResult.gtStatus) = "TIMEDOUT" Then
                        Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                    ElseIf UCase(iGatewayResult.gtStatus) = "ERROR" Then
                        userContext.item("logintime") = Now

                        objLogInOut = LogInOutService.getInstance
                        objLogInOut.loginfail(userContext, "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg)

                        'objMail = MailService.getInstance
                        'objMail.SendAdminMail(userContext, ErrTypes)

                        Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                    Else
                        Return "GtErrorNo: " & iGatewayResult.gtErrorNo & " GtMessage: " & iGatewayResult.gtErrorMsg

                    End If
                Else
                    Return "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                End If

            Case Else
                'authentication was  fail.
                Dim tmsg As String = "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
                objLogInOut = LogInOutService.getInstance
                objLogInOut.loginfail(userContext, tmsg)

                objMail = MailService.getInstance
                objMail.SendAdminMail(userContext, ErrTypes.RLF)

                Return "ErrorCode: " & pmsRCode & " |  ErrorMsg: " & pmsRMessage
        End Select

    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin


        Dim accessGrant As Boolean
        Dim loginId, loginprocess, sql_query As String

        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objLogInOut As LogInOutService
        Dim objDbase As DbaseService
        Dim objMail As MailService

        '--------------START conformation for Before Delete the MAC change option, It redirect to Conformation.aspx page  --------------------
        Dim objSysConfig As New CSysConfig
        Dim MacOption As String = objSysConfig.GetConfig("MacDelConform")

        If UCase(MacOption) = "YES" Then
            If UCase(userContext.item("macdelconform")) <> "YES" Then
                If UCase(userContext.machineId) <> UCase(userContext.item("oldmac")) Then
                    Return "CONFORM"
                End If
            End If
        End If
        '--------------END conformation for Before Delete the MAC change option, It redirect to Conformation.aspx page --------------------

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

                '-----START INSERT to ProcessCount table
                sql_query = "INSERT INTO processcount (processId, ProcessStatus,ProcessTime) SELECT processId, processstatus, now() FROM process WHERE UsrIP1 = '" & userContext.item("UsrIP1") & "' And usrIP2 = '" & userContext.item("UsrIP2") & "'"
                objDbase.insertUpdateDelete(sql_query)
                '-----END INSERT to ProcessCount table
            End If

            objMail = MailService.getInstance

            If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
                objMail.SendAdminMail(userContext, ErrTypes.RReLANS)
            Else
                '-- To delete old mac from nomadix , If the user login in new laptop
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
                objMail.SendAdminMail(userContext, ErrTypes.RReLMACchgF)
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

Friend Class CRealAuthC
    Inherits System.Web.UI.Page

    Sub DoAuthentication(ByRef userCntxt As UserContext, ByRef RetMsg As String, ByRef RetCode As String)
        Dim PMSrcode As Integer
        Dim PMSrMsg As String
        Dim ServiceTax, LuxuryTax, PlanAmount As Double
        Dim PAmt, PAmtWithTax, PAmtStax, PAmtLTax, RoomNo, GuestName As String
        Dim Recordno As Integer

        Dim RefObjPMS As Object
        Dim ObjSysconfig As New CSysConfig
        Dim ObjElog As LoggerService
        Dim ObjPlan As New CPlan

        ObjElog = LoggerService.gtInstance

        ObjPlan.getPlaninfo(userCntxt.selectedPlanId)
        PlanAmount = ObjPlan.planAmount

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
            RetCode = PMSrcode
            RetMsg = PMSrMsg
        Catch ex As Exception
            ObjElog.writeExceptionLogFile(userCntxt.roomNo, ex)
            RetCode = "-1"
            RetMsg = "MsensePMS2.3.2 Configuration Error"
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

