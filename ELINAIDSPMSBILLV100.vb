Public Class ELINAIDSPMSBILLV100
    Implements IPMSService

    Public Function newLogin(ByRef userContext As UserContext) As String Implements IPMSService.newLogin

        Dim guestId, billId, loginId As String
        Dim sql_query As String

        Dim objDbase As DbaseService
        Dim objBill As BillService
        Dim objGuest As GuestService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

        Dim ObjSysConfig As New CSysConfig
        Dim mailserviceenable As String = ObjSysConfig.GetConfig("MailServiceEnable")


        userContext.item("logintime") = Now

        objBill = BillService.getInstance
        billId = objBill.RaiseBill(userContext)
        userContext.item("billid") = billId

        objLogInOut = LogInOutService.getInstance
        loginId = objLogInOut.login(userContext, 1)

        If UCase(mailserviceenable) = "YES" Then
            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.ndxRLBPandANS)
        End If


        Return "Success"


    End Function

    Public Function reLogin(ByRef userContext As UserContext) As String Implements IPMSService.reLogin

        Dim accessGrant As Boolean
        Dim loginId As String
        Dim sql_query As String

        Dim objDbase As DbaseService
        Dim objLogInOut As LogInOutService
        Dim objMail As MailService

        Dim ObjSysConfig As New CSysConfig
        Dim mailserviceenable As String = ObjSysConfig.GetConfig("MailServiceEnable")

        userContext.item("serviceaccess") = SERVICETYPE.CHARGED

        userContext.item("logintime") = Now

        objLogInOut = LogInOutService.getInstance
        loginId = objLogInOut.login(userContext, 1)

        If UCase(mailserviceenable) = "YES" Then

            objMail = MailService.getInstance
            objMail.SendAdminMail(userContext, ErrTypes.ndxRReLANS)
        End If
        'If UCase(userContext.machineId) = UCase(userContext.item("oldmac")) Then
        '    objMail.SendAdminMail(userContext, ErrTypes.ndxRReLANS)
        'Else
        '    '-- To delete old mac from nomadix , if the user logs in new laptop

        '    objMail.SendAdminMail(userContext, ErrTypes.ndxRReLMACchgS)
        'End If

        Return "Success"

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



