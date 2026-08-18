Imports PMSPkgV1_0
Imports System.Threading

Public Class BillPost
    Inherits System.Web.UI.Page

    Private PMSName As PMSNAMES
    Private PMSVersion, CouponVersion As String
    Dim pgCookie As New CCookies
    Dim url As String
    Dim userContext As UserContext
    Dim UniqueLogid As String = ""
    Dim nasid, uamip As String
    Dim MACadd, visit_url, client_ip As String
#Region " Web Form Designer Generated Code "

    'This call is required by the Web Form Designer.
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

    End Sub

    'NOTE: The following placeholder declaration is required by the Web Form Designer.
    'Do not delete or move it.
    Private designerPlaceholderDeclaration As System.Object

    Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
        'CODEGEN: This method call is required by the Web Form Designer
        'Do not modify it using the code editor.
        InitializeComponent()
    End Sub

#End Region

    Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
        'Put user code to initialize the page here

        Try

            Dim commonFun As PMSCommonFun
            commonFun = PMSCommonFun.getInstance
            url = commonFun.BrowserQueryString(Request)

            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance
            ObjElog1.write2LogFile("LoginFlow", vbCrLf & Now() & url & vbCrLf)


            Dim objSysConfig As New CSysConfig
            '---------------------- START PMS Config --------------------------------------
            PMSName = commonFun.GetPMSType(Trim(objSysConfig.GetConfig("PMSName1")))
            PMSVersion = objSysConfig.GetConfig("PMSVersion1")
            CouponVersion = objSysConfig.GetConfig("CouponVersion1")
            '---------------------- END PMS Config ----------------------------------------

            '------------------------- START Getting paramters -------------------


            MACadd = Request.QueryString("client_mac")
            visit_url = Request.QueryString("userurl")
            client_ip = Request.QueryString("client_ip")
            ''------------------------- END Getting paramters -------------------


            '-------- START Generate the Unique Id ----------

            UniqueLogid = MACadd.Replace(":", "") & client_ip.Replace(".", "")
            '-------- END Generate the Unique Id ----------

            If UniqueLogid = "" Or UniqueLogid = Nothing Then

                ObjElog1.write2LogFile("Ex-SessionFileId", vbCrLf & Now() & " -- UniqueLogid missed in Billpost page" & vbCrLf)

                Response.Redirect("UserError.aspx?finderror=ERROR&ErrorCode=9")

            End If

            If Not IsPostBack() Then

                ObjElog1.write2LogFile("LoginFlow", vbCrLf & Now() & " -- Landed Page: Bill Post" & vbCrLf _
                                            & "------------------------ MAC: " & MACadd & vbCrLf _
                                            & "------------------------ IP : " & client_ip & vbCrLf _
                                            & "------------------------ URL : " & url & vbCrLf)


                '------------------- START De-Serialization --------------------------
                Dim UsrCred As Hashtable = Nothing
                userContext = New UserContext("", "")
                UsrCred = userContext.DeSerialize(UniqueLogid)
                '------------------- END De-Serialization --------------------------

                If IsNothing(UsrCred) Then

                    Response.Redirect("https://www.itchotels.com/in/en")
                End If

                Dim T_planid As String = "-1"
                If UsrCred.Item("accessgrant") Is Nothing Then
                    T_planid = UsrCred.Item("selectedPlanId")
                Else
                    T_planid = UsrCred.Item("planid")
                End If

                ObjElog1 = LoggerService.gtInstance
                ObjElog1.write2LogFile(UsrCred.Item("roomNo"), Now() & " -- BillPost -- UserId:" & UsrCred.Item("roomNo") & " -- Password:" & UsrCred.Item("guestname") & " -- PlanId:" & T_planid & " -- MAC:" & UsrCred.Item("machineId") & " -- AccessGranted:" & UsrCred.Item("accessgrant") & vbCrLf)


                If T_planid = "-1" Or T_planid = "" Or T_planid = Nothing Or T_planid = "0" Then

                    ObjElog1.write2LogFile("Ex-PlanidEmpty", Now() & " -- BillPost -- UserId:" & UsrCred.Item("roomNo") & " -- Password:" & UsrCred.Item("guestname") & " -- PlanId:" & T_planid & " -- MAC:" & UsrCred.Item("machineId") & vbCrLf)
                    Response.Redirect("https://www.itchotels.com/in/en")
                End If


                If UsrCred.Item("usertype") = EUSERTYPE.ROOM Then

                    If UsrCred.Item("roomNo") <> "" And UsrCred.Item("guestname") <> "" Then

                        Dim userCrdential As New UserContext(UsrCred.Item("roomNo"), UsrCred.Item("guestname"), "", T_planid, PMSName, PMSVersion, UsrCred.Item("machineId"), UsrCred.Item("requestedPage"))

                        userCrdential.item("grcid") = UsrCred.Item("grcid")
                        userCrdential.item("guestName") = UsrCred.Item("guestname")
                        userCrdential.item("usertype") = UsrCred.Item("usertype")
                        userCrdential.item("loginbycookie") = UsrCred.Item("loginbycookie")
                        userCrdential.item("device") = "1"
                        userCrdential.item("vlanid") = UsrCred.Item("nasid")
                        userCrdential.item("nasid") = UsrCred.Item("nasid")
                        userCrdential.item("mobno") = UsrCred.Item("mobno")
                        userCrdential.item("cookiemac") = UsrCred.Item("cookiemac")
                        userCrdential.item("devreachmsg") = UsrCred.Item("devreachmsg")
                        userCrdential.item("devicetype") = UsrCred.Item("devicetype")
                        userCrdential.item("accessgrant") = UsrCred.Item("accessgrant")
                        userCrdential.item("easylogin") = UsrCred.Item("easylogin")
                        userCrdential.item("devicetype") = UsrCred.Item("devicetype")
                        userCrdential.item("noofdays") = UsrCred.Item("noofdays")


                        userCrdential.item("mobos") = UsrCred.Item("mobos")
                        userCrdential.item("mobver") = UsrCred.Item("mobver")
                        userCrdential.item("ua") = UsrCred.Item("ua")
                        userCrdential.item("logunorpwd") = UsrCred.Item("logunorpwd")
                        userCrdential.item("loginfrompage") = UsrCred.Item("loginfrompage")

                        userCrdential.item("gatewayip") = UsrCred.Item("gatewayip")

                        If UsrCred.Item("accessgrant") Is Nothing Then
                            userCrdential.item("selectedPlanId") = UsrCred.Item("selectedPlanId")
                        Else
                            userCrdential.item("planid") = UsrCred.Item("planid")
                        End If

                        userCrdential.item("loginfrom") = UsrCred.Item("loginfrom")

                        login(userCrdential)


                    Else
                        ObjElog1.write2LogFile(Request.QueryString("Password"), Now() & "Credential Empty in billpost page" & vbCrLf)
                        Response.Redirect("UserError.aspx?finderror=ERROR&ErrorCode=33")
                    End If
                Else

                    If UsrCred.Item("roomNo") <> "" And UsrCred.Item("guestname") <> "" Then

                        Dim userCrdential As New UserContext(UsrCred.Item("roomNo"), UsrCred.Item("guestname"), T_planid, PMSNAMES.UNKNOWN, CouponVersion, UsrCred.Item("machineId"), UsrCred.Item("requestedPage"))

                        userCrdential.item("grcid") = UsrCred.Item("grcid")
                        userCrdential.item("guestName") = UsrCred.Item("guestname")
                        userCrdential.item("usertype") = UsrCred.Item("usertype")
                        userCrdential.item("loginbycookie") = UsrCred.Item("loginbycookie")
                        userCrdential.item("device") = "1"
                        userCrdential.item("vlanid") = UsrCred.Item("nasid")
                        userCrdential.item("nasid") = UsrCred.Item("nasid")
                        userCrdential.item("mobno") = UsrCred.Item("mobno")
                        userCrdential.item("cookiemac") = UsrCred.Item("cookiemac")
                        userCrdential.item("devreachmsg") = UsrCred.Item("devreachmsg")
                        userCrdential.item("devicetype") = UsrCred.Item("devicetype")
                        userCrdential.item("accessgrant") = UsrCred.Item("accessgrant")
                        userCrdential.item("easylogin") = UsrCred.Item("easylogin")
                        userCrdential.item("devicetype") = UsrCred.Item("devicetype")

                        userCrdential.item("mobos") = UsrCred.Item("mobos")
                        userCrdential.item("mobver") = UsrCred.Item("mobver")
                        userCrdential.item("ua") = UsrCred.Item("ua")
                        userCrdential.item("logunorpwd") = UsrCred.Item("logunorpwd")
                        userCrdential.item("loginfrompage") = UsrCred.Item("loginfrompage")

                        userCrdential.item("gatewayip") = UsrCred.Item("gatewayip")

                        If UsrCred.Item("accessgrant") Is Nothing Then
                            userCrdential.item("selectedPlanId") = UsrCred.Item("selectedPlanId")
                        Else
                            userCrdential.item("planid") = UsrCred.Item("planid")
                        End If

                        userCrdential.item("loginfrom") = UsrCred.Item("loginfrom")

                        loginCoupon(userCrdential)
                    End If

                End If



            End If

        Catch ex As ThreadAbortException

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-BillPostPageLoad", ex)

            Response.Redirect("UserError.aspx?finderror=ERROR&ErrorCode=33")
        End Try

    End Sub

    Private Sub login(ByRef userCrdential As UserContext)

        Dim GuestId As String = ""

        Dim objSysConfig As New CSysConfig
        '---------------------- START PMS Config --------------------------------------
        Dim HotelURL As String = objSysConfig.GetConfig("HotelURL")

        Dim output As String = ""
        Dim ProcessOutput As String = ""

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance
        Dim errInfo As String = ""
        Try

            '----------- START Avoid parallel login for restrict double posting ------------------------
            Dim FlagErr As String = "-1"
            Dim ProcessObj As ProcessService

            ProcessObj = ProcessService.gtInstance
            FlagErr = ProcessObj.AvoidParallelProcess(userCrdential.roomNo, userCrdential.guestName, userCrdential.machineId)
            '----------- END Avoid parallel login for restrict double posting --------------------------

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userCrdential.userId, Now() & " -- Process Return code: " & FlagErr & " -- MAC: " & userCrdential.machineId)

            If FlagErr = "0" Then

                Dim AAA As AAAService
                AAA = AAAService.getInstance
                output = AAA.AAA(userCrdential)


                ProcessObj = ProcessService.gtInstance
                ProcessObj.UpdateProcessTbl(userCrdential.roomNo, userCrdential.guestName, userCrdential.machineId)

            ElseIf FlagErr = "2" Then
                ProcessOutput = "MIFILOGIN"

            ElseIf FlagErr = "3" Then
                ProcessOutput = "PLAN SELECTION"

            Else
                ProcessOutput = "ERROR"
                ProcessObj = ProcessService.gtInstance
                ProcessObj.UpdateProcessTbl(userCrdential.roomNo, userCrdential.guestName, userCrdential.machineId)
            End If


        Catch ex As Exception


            errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  AAA-Exception" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & "" & vbCrLf
            'check the InnerException
            While Not IsNothing(ex.InnerException)
                errInfo = errInfo & "-----The following InnerException reported: " + ex.InnerException.ToString() & vbCrLf
                ex = ex.InnerException
            End While
            ObjElog.write2LogFile("AAA-Exception", errInfo)

            Dim ProcessObj As ProcessService
            ProcessObj = ProcessService.gtInstance
            ProcessObj.UpdateProcessTbl(userCrdential.roomNo, userCrdential.guestName, userCrdential.machineId)

        End Try

        ObjElog = LoggerService.gtInstance
        ObjElog.write2LogFile(userCrdential.userId, Now() & " -- PMS Response: " & output)


        If UCase(ProcessOutput) = "ERROR" Then
            Response.Redirect("UserError.aspx?encry=" & url & "&finderror=mifilogin&ErrorCode=10")

        ElseIf UCase(ProcessOutput) = "MIFILOGIN" Then
            Response.Redirect("BillProcess.aspx?encry=" & url & "&ProcessType=Mifilogin")

        ElseIf UCase(output) = "SUCCESS" Then

            Dim temp_url As String = "mac=" & MACadd & "&clientip=" & client_ip

            Dim commonFun As PMSCommonFun
            commonFun = PMSCommonFun.getInstance

            '---------------- START Here added the uniquelog id TO URL --------------

            Dim T_Url As String = ""

            T_Url = temp_url & "&logid=" & UniqueLogid
            T_Url = commonFun.EncrptQueryString_StringURL(T_Url)
            '---------------- END Here added the uniquelog id TO URL --------------

            userCrdential.item("loginfrompage") = "billpost"

            '---------- START Enable cookie or not -------------
            Dim IsEnableCookie As String = ""
            IsEnableCookie = objSysConfig.GetConfig("IsEnableCookie")

            If UCase(IsEnableCookie) = "YES" Then

                '------------------- START De-Serialization --------------------------
                Dim UsrCred As Hashtable = Nothing
                userContext = New UserContext("", "")
                UsrCred = userContext.DeSerialize(UniqueLogid)
                '------------------- END De-Serialization --------------------------

                If IsNothing(UsrCred) Then

                Else
                    GuestId = userCrdential.item("grcid")
                    If GuestId <> "" Or GuestId <> Nothing Then
                        pgCookie.SetCookieWithSerialize(UsrCred, Response)

                    End If
                End If


            End If
            '---------- END Enable cookie or not -------------


            If userCrdential.Serialize(UniqueLogid) Then
                Response.Redirect("https://www.itchotels.com/in/en")
                ' Response.Redirect(HotelURL)
            Else
                Response.Redirect("UserError.aspx?encry=" & url & "&finderror=mifilogin&ErrorCode=10")
            End If


        Else '''''Goes to Error page
            pgCookie.ResetCookie(HttpContext.Current.Response)

            If output = "" Or output = Nothing Then
                output = errInfo
            End If

            Dim objLogInOut As LogInOutService
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userCrdential, output)

            If UCase(output) = "INVALID CREDENTIAL" Then
                Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=4")

                'ElseIf UCase(output) = "MAXDEVREACHED" Then
                '    Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=17")

            ElseIf UCase(output) = "ROOM BLOCKED" Then
                Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=11")

            ElseIf UCase(output) = "CHECKOUT" Then
                Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=12")
            Else
                Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=10")
            End If
        End If

    End Sub

    Private Sub loginCoupon(ByRef userCrdential As UserContext)

        Dim GuestId As String = ""
        Dim objSysConfig As New CSysConfig
        Dim HotelURL As String = objSysConfig.GetConfig("HotelURL")


        Dim output As String = ""
        Dim ProcessOutput As String = ""

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance
        Dim errInfo As String = ""
        Try

            '----------- START Avoid parallel login for restrict double posting ------------------------
            Dim FlagErr As String = "-1"
            Dim ProcessObj As ProcessService

            ProcessObj = ProcessService.gtInstance
            FlagErr = ProcessObj.AvoidParallelProcess(userCrdential.roomNo, userCrdential.password, userCrdential.machineId)
            '----------- END Avoid parallel login for restrict double posting --------------------------

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(userCrdential.userId, Now() & " -- Process Return code: " & FlagErr & " -- MAC: " & userCrdential.machineId)

            If FlagErr = "0" Then

                Dim AAA As AAAService
                AAA = AAAService.getInstance
                output = AAA.AAA(userCrdential)


                ProcessObj = ProcessService.gtInstance
                ProcessObj.UpdateProcessTbl(userCrdential.roomNo, userCrdential.password, userCrdential.machineId)

            ElseIf FlagErr = "2" Then
                ProcessOutput = "MIFILOGIN"

            ElseIf FlagErr = "3" Then
                ProcessOutput = "PLAN SELECTION"

            Else
                ProcessOutput = "ERROR"
                ProcessObj = ProcessService.gtInstance
                ProcessObj.UpdateProcessTbl(userCrdential.roomNo, userCrdential.password, userCrdential.machineId)
            End If


        Catch ex As Exception


            errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  AAA-Exception" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & "" & vbCrLf
            'check the InnerException
            While Not IsNothing(ex.InnerException)
                errInfo = errInfo & "-----The following InnerException reported: " + ex.InnerException.ToString() & vbCrLf
                ex = ex.InnerException
            End While
            ObjElog.write2LogFile("AAA-Exception", errInfo)

            Dim ProcessObj As ProcessService
            ProcessObj = ProcessService.gtInstance
            ProcessObj.UpdateProcessTbl(userCrdential.roomNo, userCrdential.password, userCrdential.machineId)

        End Try

        ObjElog = LoggerService.gtInstance
        ObjElog.write2LogFile(userCrdential.userId, Now() & " -- PMS Response: " & output)


        If UCase(ProcessOutput) = "ERROR" Then
            Response.Redirect("UserError.aspx?encry=" & url & "&finderror=mifilogin&ErrorCode=10")

        ElseIf UCase(ProcessOutput) = "MIFILOGIN" Then
            Response.Redirect("BillProcess.aspx?encry=" & url & "&ProcessType=Mifilogin")

        ElseIf UCase(output) = "SUCCESS" Then

            Dim temp_url As String = "mac=" & MACadd & "&clientip=" & client_ip

            Dim commonFun As PMSCommonFun
            commonFun = PMSCommonFun.getInstance

            '---------------- START Here added the uniquelog id TO URL --------------

            Dim T_Url As String = ""

            T_Url = temp_url & "&logid=" & UniqueLogid
            T_Url = commonFun.EncrptQueryString_StringURL(T_Url)
            '---------------- END Here added the uniquelog id TO URL --------------

            userCrdential.item("loginfrompage") = "billpost"


            '---------- START Enable cookie or not -------------
            Dim IsEnableCookie As String = ""
            IsEnableCookie = objSysConfig.GetConfig("IsEnableCookie")

            If UCase(IsEnableCookie) = "YES" Then

                '------------------- START De-Serialization --------------------------
                Dim UsrCred As Hashtable = Nothing
                userContext = New UserContext("", "")
                UsrCred = userContext.DeSerialize(UniqueLogid)
                '------------------- END De-Serialization --------------------------

                If IsNothing(UsrCred) Then

                Else
                    GuestId = userCrdential.item("grcid")
                    If GuestId <> "" Or GuestId <> Nothing Then
                        pgCookie.SetCookieWithSerialize(UsrCred, Response)
                    End If
                End If

            End If
            '---------- END Enable cookie or not -------------


            If userCrdential.Serialize(UniqueLogid) Then
                '' Response.Redirect("UserInfo.aspx?encry=" & T_Url)

                Response.Redirect("https://www.itchotels.com/in/en")
            Else
                Response.Redirect("UserError.aspx?encry=" & url & "&finderror=mifilogin&ErrorCode=10")
            End If


        Else '''''Goes to Error page
            pgCookie.ResetCookie(HttpContext.Current.Response)

            If output = "" Or output = Nothing Then
                output = errInfo
            End If

            Dim objLogInOut As LogInOutService
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userCrdential, output)

            If UCase(output) = "INVALID CREDENTIAL" Then
                Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=4")

            ElseIf UCase(output) = "MAXDEVREACHED" Then
                Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=17")

            ElseIf UCase(output) = "ROOM BLOCKED" Then
                Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=11")

            ElseIf UCase(output) = "CHECKOUT" Then
                Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=12")
            Else
                Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=10")
            End If
        End If

    End Sub



End Class
