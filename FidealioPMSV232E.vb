Imports FreeAccessWithTimeLimit
Public Class FidelioPMSServiceV232E
    Implements IPMSService


    Const PMSName As String = "FIDELIO"
    Const PMSVersion As String = "2.3.2"

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        '------------------ START FREE access ---------------
        ' Below condtion used for guest has validity but without cookies enter the credential
        ' Dont show the "planselection" page for guest, directly display "postlogin" page
        ' New guest means, display the "planselection" page, item("charge") Filled in "mifilogin" and "planselection" page

        If userContext.item("charge") = "NO" Then
            Return "PLAN SELECTION"
        End If
        '------------------ END FREE access ---------------


        Dim guestId, billId, loginId As String
        Dim NightAudit As String
        Dim iGateway As IGatewayService
        Dim iGatewayFact As GatewayServiceFactory
        Dim iGatewayResult As GatewayResults

        Dim objDoAuth As New CRealAuthE

        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService

        Dim objMail As MailService

        Dim pmsRCode As String = ""
        Dim pmsRMessage As String = ""

        '=====================FREE ROOM ACCESS START=================================
        'Dim chkFreeAccess As New FreeAccess(userContext.roomNo)

        'If chkFreeAccess.isFreeRoom() Then
        '    userContext.selectedPlanId = chkFreeAccess.freePlanId
        '    userContext.item("serviceaccess") = SERVICETYPE.FREE

        'Else
        userContext.item("serviceaccess") = SERVICETYPE.CHARGEABLE

        'End If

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

                    '--------------- START If guest used Free access updated in the "FreeAccess" Table (USED OR NOT) -------

                    Dim Obj_Freeaccess As Freeaccess_class
                    Obj_Freeaccess = Obj_Freeaccess.getInstance
                    If Obj_Freeaccess.IsFreeaccessplan(userContext.selectedPlanId) = True Then
                        Obj_Freeaccess.Freeaccessupdate(userContext.roomNo, userContext.guestName, Now())
                    End If

                    '--------------- END If guest used Free access updated in the "FreeAccess" Table (USED OR NOT) -------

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

                    '--------------- START If guest used Free access updated in the "FreeAccess" Table (USED OR NOT) -------
                    Dim Obj_Freeaccess As Freeaccess_class
                    Obj_Freeaccess = Obj_Freeaccess.getInstance
                    If Obj_Freeaccess.IsFreeaccessplan(userContext.selectedPlanId) = True Then
                        Obj_Freeaccess.Freeaccessupdate(userContext.roomNo, userContext.guestName, Now())
                    End If
                    '--------------- END If guest used Free access updated in the "FreeAccess" Table (USED OR NOT) -------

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

Friend Class CRealAuthE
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

