Imports PMSPkgV1_0
Imports System.Threading
Imports System.Net
Imports System.Globalization
Public Class couponlogin
    Inherits System.Web.UI.Page


    Public url As String
    Private planId As Long
    Dim pgCookie As New CCookies
    Private PMSName As PMSNAMES
    Private PMSVersion As String
    Private CouponVersion, CouponVersion1 As String
    Dim MAC, OS, nasid, uamip As String
    Dim UniqueLogid As String = ""
    Dim DeCryUrl As String = ""
    Protected WithEvents cmbplan As System.Web.UI.WebControls.DropDownList
    Dim devType As DEVICETYPE
    Dim vlanid As String
    Dim C_PlanId As String
    Dim loginurl, IP_Addr, ErrorMsg As String
    Dim pp As Integer = 0
    Dim country As String
    Dim mobile As String
    Public serverip As String

    Protected Sub otp_Click(sender As Object, e As EventArgs) Handles otp.Click

        ServicePointManager.Expect100Continue = True
        ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)


        Labelerr.Text = ""
        Dim mac As String
        Dim commonFun As PMSCommonFun

        commonFun = PMSCommonFun.getInstance

        commonFun = PMSCommonFun.getInstance
        url = Request.QueryString("encry")

        mac = commonFun.DecrptQueryString("client_mac", url)
        loginurl = commonFun.DecrptQueryString("login_url", url)
        IP_Addr = commonFun.DecrptQueryString("client_ip", url)
        ErrorMsg = commonFun.DecrptQueryString("error", url)
        OS = commonFun.DecrptQueryString("userurl", url)






        Dim extn As String = country_code.Value
        Dim objlog As LoggerService
        objlog = LoggerService.gtInstance


        Try
            Dim mob As String = ""
            Dim mob1 As String = ""


            Try
                mob = Request.Form("phone")
                Dim e1 As String


                extn = country_code.Value.Replace("+", "")

            Catch ex As Exception
                objlog.write2LogFile("err", ex.Message)
            End Try






            'If (txtRoomNo.Text.Trim() = "") Then

            '    Labelerr.Text = "Dear Guest, Please enter Access code."
            '    Return

            'End If



            Try


                mobile = mob





                country = extn

                objlog.write2LogFile(mobile, "Mobile" & mobile & " country " & country)
            Catch ex As Exception

            End Try









            Dim kk As String = ""



            Try
                kk = extn
            Catch ex As Exception

            End Try


            kk = country_code.Value.Replace("+", "")




            mob = Request.Form("phone")
            mob = kk & mob


            If mob = "" Then

                Labelerr.Text = "Dear Guest,<br>Please enter valid Mobile Number."
                Return

            Else

                Dim confcode As String = "NONRESIDENT"
                Dim otp As String = ""

                Dim objDbase As DbaseService
                objDbase = DbaseService.getInstance

                Try
                    Dim mt As String = "select mobile from block where status=1 and mobile='" & mob & "'"

                    Dim dst As DataSet
                    dst = objDbase.DsWithoutUpdate(mt)


                    If dst.Tables(0).Rows.Count > 0 Then
                        s222.Visible = True

                        Return

                    Else


                        s222.Visible = False
                    End If

                Catch ex As Exception

                End Try


                Try
                    Dim d1 As Date
                    Dim d2 As Date




                    Dim ys As DataSet
                    Dim ps As DataSet

                    d1 = DateAdd(DateInterval.Day, -1, Now)
                    d2 = DateAdd(DateInterval.Day, -2, Now)


                    Dim kt1 As String = "select * from eventlog where   ( mobile='" & mob & "' and remarks Like 'su%' and  year(logintime)=year(getdate()-1) and month(logintime) = month(getdate()-1) and day(logintime)  = day(getdate()-1) )  "
                    objlog.write2LogFile(mob, "kt1:" & kt1)
                    ys = objDbase.DsWithoutUpdate(kt1)
                    objlog.write2LogFile(mob, "ys:" & ys.Tables(0).Rows.Count)


                    Dim kt2 As String = "select * from eventlog where   ( mobile='" & mob & "' and remarks Like 'su%' and  year(logintime)=year(getdate()-2) and month(logintime) = month(getdate()-2) and day(logintime)  = day(getdate()-2) )  "
                    objlog.write2LogFile(mob, "kt2:" & kt2)
                    ps = objDbase.DsWithoutUpdate(kt2)
                    objlog.write2LogFile(mob, "ps:" & ps.Tables(0).Rows.Count)

                    Dim blockcount As Integer = 0

                    Try
                        Dim mt1 As String = "select mobile from block where status=0 and mobile='" & mob & "'"

                        Dim dst1 As DataSet
                        dst1 = objDbase.DsWithoutUpdate(mt1)
                        blockcount = dst1.Tables(0).Rows.Count
                    Catch ex As Exception

                    End Try

                    objlog.write2LogFile(mob, "blockcount:" & blockcount)

                    If blockcount = 0 Then
                        If ys.Tables(0).Rows.Count >= 1 And ps.Tables(0).Rows.Count >= 1 Then
                            s222.Visible = True



                            Dim mt3 As String = "select mobile from block where mobile='" & mob & "'"

                            Dim dst3 As DataSet
                            dst3 = objDbase.DsWithoutUpdate(mt3)


                            Try
                                objlog.write2LogFile(mob, "mobile exist in block:" & dst3.Tables(0).Rows.Count)
                            Catch ex As Exception

                            End Try


                            If dst3.Tables(0).Rows.Count > 0 Then

                                Dim kt3 As String = "Update block set status=1 where mobile='" & mob & "'"
                                objDbase.insertUpdateDelete(kt3)

                            Else

                                Dim kt3 As String = "insert into block(mobile,mac,dateofblock,status) values('" & mob & "','" & mac & "',getdate(),'1')"
                                objDbase.insertUpdateDelete(kt3)

                            End If


                        Return

                    Else

                        s222.Visible = False


                        End If
                    End If



                Catch ex As Exception

                End Try








                Dim st As String = ""


                    Try
                        Dim kt As String = "select distinct mac from eventlog where   ( mobile='" & mob & "' and remarks Like 'su%' and  year(logintime)=year(getdate()) and month(logintime) = month(getdate()) and day(logintime)  =day(getdate()) ) and ( DATEADD(hour,4,logintime)   > getdate() )"
                        Dim p1 As DataSet

                        p1 = objDbase.DsWithoutUpdate(kt)
                        objlog.write2LogFile("mobilecount", "Mobile:" & mob & " count=" & p1.Tables(0).Rows.Count)

                        If p1.Tables(0).Rows.Count >= 3 Then
                            s111.Visible = True
                            s9.Visible = False
                            Return
                        End If

                    Catch ex As Exception

                    End Try



                    Dim count As Integer = 0
                    Try
                        Dim kt As String = "select * from eventlog where   ( mobile='" & mob & "' and remarks Like 'su%' and  year(logintime)=year(getdate()) and month(logintime) = month(getdate()) and day(logintime)  =day(getdate()) ) and ( DATEADD(hour,4,logintime)   < getdate() )"
                        objlog.write2LogFile(mob, "query:" & kt)

                        Dim p1 As DataSet

                        p1 = objDbase.DsWithoutUpdate(kt)

                        If p1.Tables(0).Rows.Count > 0 Then
                            objlog.write2LogFile(mob, "Acccode : " & confcode & "deviceUsed: " & p1.Tables(0).Rows.Count)
                            P10.Visible = True
                            P20.Visible = True


                            commonFun = PMSCommonFun.getInstance
                            url = commonFun.BrowserQueryString(Request)
                            s1.Visible = False
                            s2.Visible = False
                            s3.Visible = False
                            s5.Visible = False
                            's60.Visible = True
                            s10.Visible = False
                            s9.Visible = False

                            Return


                            'count = 3 - p1.Tables(0).Rows.Count
                            'objDbase.insertUpdateDelete("update coupons set couponcount =" & count & " where couponuserid='" & confcode & "'")
                        End If
                    Catch ex As Exception
                    End Try













                Try





                            Try
                                otp = GenerateString()
                            Catch ex As Exception

                            End Try




                            Session("otp") = otp

                            objlog.write2LogFile("otp", otp & "couponid" & Session("couponid"))
                        Catch ex As Exception

                        End Try


                    ''  Dim SMS As PushSMSService
                    ''SMS = PushSMSService.getInstance

                    'Dim T_Struct As SMSResponse

                    Dim msg As String = ""
                    'kk = ""
                    'kk = country_code.Value.Replace("+", "")


                    'objlog.write2LogFile("mobile", "Extn " & kk & "Mobile " & Request.Form("phone"))


                    'If kk = 91 Then

                    '    Try
                    '        Dim ph As String = Request.Form("phone")
                    '        ph = 91 & ph
                    '        T_Struct = SMS.SendSMSToMobile_Unicel(ph, otp)
                    '        Session("mob") = ph
                    '    Catch ex As Exception

                    '    End Try






                    '    kk = 94
                    'End If

                    mob = Request.Form("phone")


                    kk = country_code.Value.Replace("+", "")


                    mobile = mob

                    Session("mob") = mob & kk


                    Try
                                Dim ob As gp2
                                ob = New gp2()
                                msg = otp & " is your internet access code. Thank you--- Microsense"
                                Dim status As String = ""
                                Dim hotelid As String = ""

                            Dim mo As String = Request.Form("phone")

                    Try
                        Dim objSysConfig As New CSysConfig
                        hotelid = objSysConfig.GetConfig("Hotelid")
                    Catch ex As Exception

                    End Try

                    Session("extn") = kk

                    kk = "+" & kk



                    Try
                        If mo.Contains("+") Then

                            mo=mo.Replace(kk,"'")
                        End If
                    Catch ex As Exception

                    End Try




                    status = ob.CreateProfile(mo, msg, hotelid, hotelid, kk)
                        Catch ex As Exception
                                objlog = LoggerService.gtInstance
                                objlog.write2LogFile("error", ex.Message)
                            End Try

                        End If










        Catch ex As Exception

        End Try




        Try

            s3.Visible = False
            's4.Visible = False
            s5.Visible = False
            's60.Visible = False

            s1.Visible = True
            s2.Visible = True

            s10.Visible = True
            s9.Visible = False
        Catch ex As Exception

        End Try
    End Sub

    Protected Sub btnLogin_Click1(sender As Object, e As EventArgs) Handles btnLogin.Click


        ServicePointManager.Expect100Continue = True
        ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)



        Dim cid As String = ""
        cid = txtotp.Text.Trim()
        Dim t As Integer = 0



        If UCase(cid) <> UCase(Session("otp")) Then
            Labelerr.Text = "Dear Guest,<br>Please enter valid OTP."
            chkIAgree.Checked = False
            Dim dt As String = "Mobile"
            Dim uagent As String = Request.ServerVariables("HTTP_USER_AGENT").Trim().ToLower()

            Try
                If uagent.Contains("windows ce") Then

                    dt = "Windows ce"


                ElseIf uagent.Contains("blackberry") Then

                    dt = "Blackberry"


                ElseIf uagent.Contains("iphone") Then
                    dt = "Iphone"

                ElseIf uagent.Contains("ipod") Then
                    dt = "Ipod"

                ElseIf uagent.Contains("ipad") Then

                    dt = "Ipad"


                ElseIf uagent.Contains("mobile") Then

                    dt = "mobile"

                ElseIf uagent.Contains("nokia") Then

                    dt = "Nokia"

                ElseIf uagent.Contains("android") Then

                    dt = "android"


                ElseIf uagent.Contains("safari") And Not uagent.Contains("chrome") Then

                    dt = "safari"

                Else
                    dt = "Laptop"

                End If


            Catch ex As Exception

            End Try



            Try
                insertLog("", Session("otp"), txtotp.Text, "NONRESIDENT", "Incorrect OTP", Request.Form("phone"), MAC, dt, uagent)
            Catch ex As Exception

            End Try


        Else

            Try
                Dim k As Integer = 0
                Dim ctime As DateTime = Now()
                Dim st As String

                Dim objDbase As DbaseService
                objDbase = DbaseService.getInstance

                st = "insert into coupons (CouponUserId,CouponPassword,CouponPlanid,CouponCreatedTime,CouponCreatedBy,CouponCount,CouponType) values('" & cid & "','" & cid & "',500,'" & ctime.ToString() & "','Admin',1000,0)"
                k = objDbase.insertUpdateDelete(st)



            Catch ex As Exception

            End Try



            Dim uid As String = ""
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.write2LogFile("OTPMAC", "mac=" & MAC & "otp entered" & cid & "couponid" & Session("couponid"))



            Try
                btnlogin_Click()
            Catch ex As Exception

            End Try

        End If



    End Sub

    Protected Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Response.Redirect("couponlogin1.aspx?encry=" & url)
    End Sub

    Dim GatewayIP As String

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load


        ServicePointManager.Expect100Continue = True
        ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)



        Try

            Dim objSysConfig As New CSysConfig
            '' Me.pageTitle.InnerText = objSysConfig.GetConfig("HotelName")
            serverip = objSysConfig.GetConfig("BillServer_IP")
            Dim commonFun As PMSCommonFun
            Dim userContext As UserContext
            Dim userCredential As UserCredential
            Dim getplanid As String

            commonFun = PMSCommonFun.getInstance
            url = Request.QueryString("encry")

            MAC = commonFun.DecrptQueryString("client_mac", url)
            loginurl = commonFun.DecrptQueryString("login_url", url)
            IP_Addr = commonFun.DecrptQueryString("client_ip", url)
            ErrorMsg = commonFun.DecrptQueryString("error", url)
            OS = commonFun.DecrptQueryString("userurl", url)


            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance

            If OS = "" Or OS = Nothing Then
                OS = "http://www.google.com"
            End If

            If loginurl <> "" Or loginurl <> Nothing Then
                Dim IPArr() As String
                IPArr = loginurl.Split("/")
                GatewayIP = IPArr(2)
            End If


            If MAC = "" Then
                ObjElog.write2LogFile("LoginFlow", vbCrLf & Now() & " -- MAC Address EMPTY" & vbCrLf)
                Response.Redirect("UserError.aspx?finderror=ERROR&ErrorCode=9")
            End If
            '-------- START Generate the Unique Id ----------
            UniqueLogid = MAC.Replace(":", "") & IP_Addr.Replace(".", "")
            '-------- END Generate the Unique Id ----------


            DeCryUrl = commonFun.DecrptQueryString_AllURL(url)

            If nasid = "" Or nasid = Nothing Then
                nasid = "NA"
            End If

            '----------------------START PMS Config --------------------------------------
            commonFun = PMSCommonFun.getInstance
            CouponVersion = objSysConfig.GetConfig("CouponVersion")
            '----------------------END PMS Config ----------------------------------------


            If UniqueLogid = "" Or UniqueLogid = Nothing Then
                ObjElog.write2LogFile("LoginFlow", vbCrLf & Now() & " -- Logid missed" & vbCrLf)
                Response.Redirect("UserError.aspx?finderror=ERROR&ErrorCode=9")
            End If

            devType = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("LoginFlow", vbCrLf & Now() & " -- Landed Page: Couponlogin page" & vbCrLf _
                                                & "----------------------- URL: " & DeCryUrl & vbCrLf _
                                                & "----------------------- Device Type: " & devType.ToString() & vbCrLf _
                                                & "----------------------- MAC: " & MAC & vbCrLf _
                                                & "----------------------- IP Address: " & IP_Addr & vbCrLf _
                                                & "----------------------- Idendified String: " & Request.ServerVariables("HTTP_USER_AGENT"))



            If Not IsPostBack() Then


                s1.Visible = False
                s2.Visible = False
                s3.Visible = True
                s111.Visible = False
                s5.Visible = True
                's60.Visible = True
                s10.Visible = False
                s9.Visible = True
                P10.Visible = False
                P20.Visible = False
                s222.Visible = False
                Dim objPlan As New CPlan

                Dim IsEnableCookie As String = ""
                IsEnableCookie = objSysConfig.GetConfig("IsEnableCookie")

                If UCase(IsEnableCookie) = "YES" Then

                    Dim objGuestSrv As GuestService

                    '######################## Begin Cookies ############################
                    If pgCookie.ReadCookie(Request) Then
                        objGuestSrv = GuestService.getInstance
                        userCredential = objGuestSrv.getGuestInfo(pgCookie)
                        getplanid = objGuestSrv.GetPlanid(pgCookie.grcId)
                        If IsNothing(getplanid) Then
                            getplanid = "-1"
                        End If
                        userContext = New UserContext(userCredential, PMSNAMES.UNKNOWN, CouponVersion, getplanid, "", HttpContext.Current.Request)
                        userContext.item("usertype") = EUSERTYPE.COUPON
                        userContext.item("accesstype") = 0
                        userContext.item("serviceaccess") = pgCookie.serviceAccess
                        userContext.item("loginbycookie") = True
                        ' userContext.item("nasid") = nasid
                        userContext.item("vlanid") = vlanid
                        userContext.item("cookiemac") = pgCookie.mac
                        userContext.item("requestedPage") = OS
                        userContext.item("gatewayip") = GatewayIP
                        userContext.item("devicetype") = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))


                        ObjElog.write2LogFile(userCredential.usrId, Now() & "----- Found cookies" & vbCrLf _
                                       & "------------------------- Password: " & userCredential.passwd & vbCrLf _
                                       & "------------------------- UserId: " & userCredential.usrId & vbCrLf _
                                       & "------------------------- cookie MAC: " & pgCookie.mac)

                        login(userContext)

                    End If
                    '' ######################## End Cookies ############################            
                End If

            End If

        Catch ex As ThreadAbortException

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-MifiPageLoad", ex)
        End Try

    End Sub

    Private Sub login(ByRef userCrdential As UserContext)
        Dim AAA As AAAService
        Dim output As String = ""
        Dim objSysConfig As New CSysConfig
        Dim errInfo As String = "NA"
        AAA = AAAService.getInstance


        Dim dt As String = "Mobile"
        Dim uagent As String = Request.ServerVariables("HTTP_USER_AGENT").Trim().ToLower()

        Try
            If uagent.Contains("windows ce") Then

                dt = "Windows ce"


            ElseIf uagent.Contains("blackberry") Then

                dt = "Blackberry"


            ElseIf uagent.Contains("iphone") Then
                dt = "Iphone"

            ElseIf uagent.Contains("ipod") Then
                dt = "Ipod"

            ElseIf uagent.Contains("ipad") Then

                dt = "Ipad"


            ElseIf uagent.Contains("mobile") Then

                dt = "mobile"

            ElseIf uagent.Contains("nokia") Then

                dt = "Nokia"

            ElseIf uagent.Contains("android") Then

                dt = "android"


            ElseIf uagent.Contains("safari") And Not uagent.Contains("chrome") Then

                dt = "safari"

            Else
                dt = "Laptop"

            End If


        Catch ex As Exception

        End Try














        Try
            output = AAA.AAA(userCrdential)

        Catch ex As Exception

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance

            errInfo = "Error Message : " & ex.Message & vbCrLf & "Error Source : " & ex.Source & "  AAA-Exception" & vbCrLf & "Error Description : " & ex.StackTrace & vbCrLf & "Error Date: " & Now & "" & vbCrLf
            'check the InnerException
            While Not IsNothing(ex.InnerException)
                errInfo = errInfo & "-----The following InnerException reported: " + ex.InnerException.ToString() & vbCrLf
                ex = ex.InnerException
            End While
            ObjElog.write2LogFile("AAA-Exception", errInfo)
        End Try

        Dim temp_url As String = ""
        Dim T_Url As String = ""

        Dim ObjLog As LogInOutService


        If UCase(output) = "SUCCESS" Then


            Try
                insertLog("", Session("otp"), txtotp.Text, "Non Resident", "Success", mobile, userCrdential.machineId, dt, uagent)
            Catch ex As Exception

            End Try




            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance

            userCrdential.item("loginfrompage") = "mifi"

            '' ObjElog1.write2LogFile(userCrdential.userId, UniqueLogid & vbCrLf)

            If userCrdential.Serialize(UniqueLogid) Then
                Dim stri1 As String = loginurl & "?username=" & userCrdential.item("elinaid") & "&password=" & userCrdential.item("elinapwd")

                ObjElog1.write2LogFile(userCrdential.userId, stri1 & vbCrLf)

                ''Response.Redirect("BillPost.aspx?" & DeCryUrl)

                Response.Redirect(stri1)
            Else
                Response.Redirect("UserError.aspx?encry=" & url & "&finderror=couponlogin&ErrorCode=10")
            End If



        ElseIf UCase(output) = "COOKIE" Then
            pgCookie.ResetCookie(HttpContext.Current.Response)
            Response.Redirect("Mifilogin.aspx?encry=" & url)

        Else
            Try
                insertLog("", Session("otp"), txtotp.Text, "text resident", output, mobile, userCrdential.machineId, dt, uagent)
            Catch ex As Exception

            End Try
            pgCookie.ResetCookie(HttpContext.Current.Response)

            If output = "" Or output = Nothing Then
                output = errInfo
            End If

            Dim objLogInOut As LogInOutService
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userCrdential, output)

            pgCookie.ResetCookie(HttpContext.Current.Response)

            If UCase(output) = "INVALID_USER" Then

                ObjLog = LogInOutService.getInstance
                Dim ErrMsg As String = ObjLog.GetErrorDesc(4)
                If ErrMsg <> "0" Then
                    Labelerr.Text = ErrMsg
                Else
                    Labelerr.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=4")

                Response.Redirect("BillPost.aspx?" & DeCryUrl)

            ElseIf UCase(output) = "COUPON EXPIRED" Then

                ObjLog = LogInOutService.getInstance
                Dim ErrMsg As String = ObjLog.GetErrorDesc(23)
                If ErrMsg <> "0" Then
                    Labelerr.Text = ErrMsg
                Else
                    Labelerr.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=23")

            ElseIf output = "Invalid User Id / Password.Try again." Then

                ObjLog = LogInOutService.getInstance
                Dim ErrMsg As String = ObjLog.GetErrorDesc(21)
                If ErrMsg <> "0" Then
                    Labelerr.Text = ErrMsg
                Else
                    Labelerr.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=21")

            ElseIf UCase(output) = "ROOM BLOCKED" Then

                ObjLog = LogInOutService.getInstance
                Dim ErrMsg As String = ObjLog.GetErrorDesc(11)
                If ErrMsg <> "0" Then
                    Labelerr.Text = ErrMsg
                Else
                    Labelerr.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=11")
            ElseIf UCase(output) = "MAXDEVREACHED" Then

                ObjLog = LogInOutService.getInstance
                Dim ErrMsg As String = ObjLog.GetErrorDesc(46)
                If ErrMsg <> "0" Then
                    Labelerr.Text = ErrMsg
                Else
                    Labelerr.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=11")
            Else
                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=5")

                ObjLog = LogInOutService.getInstance
                Dim ErrMsg As String = ObjLog.GetErrorDesc(10)
                If ErrMsg <> "0" Then
                    Labelerr.Text = ErrMsg
                Else
                    Labelerr.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If
            End If


        End If

    End Sub


    Private Sub btnlogin_Click()
        Dim TempErrCode As String = ""
        Dim TempErrMsg As String = ""
        Dim ObjElog As LoggerService


        ServicePointManager.Expect100Continue = True
        ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)



        Dim commonFun As PMSCommonFun
        commonFun = PMSCommonFun.getInstance()




        If TempErrCode = "19" Then

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("NONRESIDENT", Now() & " --  Access Code : " & "NONRESIDENT")

            Dim userCrdential As UserContext
            userCrdential = New UserContext(txtotp.Text.Trim(), txtotp.Text.Trim(), planId, PMSName, PMSVersion, "", "", HttpContext.Current.Request)
            userCrdential.item("usertype") = EUSERTYPE.COUPON
            userCrdential.item("device") = "1"
            userCrdential.item("gatewayip") = GatewayIP
            userCrdential.item("devicetype") = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))

            Dim objLogInOut As LogInOutService
            objLogInOut = LogInOutService.getInstance
            objLogInOut.loginfail(userCrdential, TempErrMsg)

            ''  Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=" & TempErrCode)

            Dim ObjLog As LogInOutService
            ObjLog = LogInOutService.getInstance
            Dim ErrMsg As String = ObjLog.GetErrorDesc(TempErrCode)
            If ErrMsg <> "0" Then
                Labelerr.Text = ErrMsg
            Else
                Labelerr.Text = "Dear Guest, Sorry for the inconvenience please call our support"
            End If


        Else
            ObjElog = LoggerService.gtInstance



            ObjElog.write2LogFile("NONRESIDENT", Now() & " --  Access Code : " & "NONRESIDENT")

            Dim userCrdential As New UserContext(txtotp.Text.Trim(), txtotp.Text.Trim(), "-1", PMSNAMES.UNKNOWN, CouponVersion, MAC, OS)
            userCrdential.item("usertype") = EUSERTYPE.COUPON
            userCrdential.item("devicetype") = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))
            userCrdential.item("device") = "1"
            userCrdential.item("gatewayip") = GatewayIP
            login(userCrdential)

        End If
        'Else

        '    ObjElog = LoggerService.gtInstance
        '    ObjElog.write2LogFile(txtRoomNo.Text, Now() & " --  Access Code : " & txtRoomNo.Text)

        '    ''Response.Redirect("UserError.aspx?encry=" & url & "&findurl=couponlogin&ErrorCode=10")

        '    Dim ObjLog As LogInOutService
        '    ObjLog = LogInOutService.getInstance
        '    Dim ErrMsg As String = ObjLog.GetErrorDesc(10)
        '    If ErrMsg <> "0" Then
        '        Labelerr.Text = ErrMsg
        '    Else
        '        Labelerr.Text = "Dear Guest, Sorry for the inconvenience please call our support"
        '    End If
        'End If

    End Sub
    Public Sub insertLog(ByVal name As String, ByVal otp As String, ByVal email As String, ByVal accesscode As String, ByVal remarks As String, ByVal mobile As String, ByVal mac As String, ByVal d1 As String, ByVal d2 As String)

        Try
            Dim ob As DbaseService
            ob = DbaseService.getInstance

            Dim logintime As DateTime
            logintime = Now

            Dim mextn As Integer
            mextn = Session("extn")

            Dim reg As RegionInfo

            reg = New RegionInfo(mextn)

            country = reg.EnglishName





            Dim st As String = "insert into Eventlog(otp,Accesscode,Name,mobile,logintime,email,remarks,mac,country,devicetype,devicedesc) values('" & otp & "','" & accesscode & "','" & name & "','" & Session("mob") & "',' " & logintime & "','" & email & "','" & remarks & "','" & mac & "','" & country & "','" & d1 & "','" & d2 & "')"
            ob.insertUpdateDelete(st)

        Catch ex As Exception

        End Try


    End Sub
    Private Function GenerateString() As String

        Dim xCharArray() As Char = "0123456789".ToCharArray
        Dim xNoArray() As Char = "0123456789".ToCharArray
        Dim xGenerator As System.Random = New System.Random()
        Dim xStr As String = String.Empty

        While xStr.Length < 4

            If xGenerator.Next(0, 2) = 0 Then
                xStr &= xCharArray(xGenerator.Next(0, xCharArray.Length))
            Else
                xStr &= xNoArray(xGenerator.Next(0, xNoArray.Length))
            End If

        End While

        Return xStr

    End Function

End Class