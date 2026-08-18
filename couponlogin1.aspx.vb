Imports PMSPkgV1_0
Imports System.Threading

Public Class couponlogin1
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


        Try
            btnlogin_Click()
        Catch ex As Exception

        End Try




        'Dim extn As String = country_code.Value.Replace("+", "")
        'Dim objlog As LoggerService
        'objlog = LoggerService.gtInstance


        'Try
        '    Dim mob As String = ""
        '    Dim mob1 As String = ""


        '    Try
        '        mob = Request.Form("phone")


        '    Catch ex As Exception

        '    End Try



        '    'If (txtRoomNo.Text.Trim() = "") Then

        '    '    Labelerr.Text = "Dear Guest, Please enter Access code."
        '    '    Return

        '    'End If



        '    Try


        '        mobile = mob





        '        country = extn

        '        objlog.write2LogFile("mob1", "Mobile" & mobile & " country " & country)
        '    Catch ex As Exception

        '    End Try









        '    Dim kk As String = ""



        '    Try
        '        kk = extn
        '    Catch ex As Exception

        '    End Try


        '    kk = extn

        '    mob = Request.Form("phone")
        '    mob = kk & mob


        '    If mob = "" Then

        '        Labelerr.Text = "Dear Guest,<br>Please enter valid Mobile Number."
        '        Return

        '    Else

        '        Dim confcode As String = "NONRESIDENT"
        '        Dim otp As String = ""

        '        Dim objDbase As DbaseService
        '        objDbase = DbaseService.getInstance

        '        Try
        '            Dim st As String = ""
        '            Dim s1 As DataSet
        '            Dim s2 As DataSet
        '            Dim s3 As DataSet
        '            Dim s4 As DataSet

        '            Dim count As Integer = 0
        '            Try
        '                Dim kt As String = "select distinct loginmac from logdetails where loginbillid in (select billid from bill where billtype=1 and billgrcid in (select couponid from coupons where couponuserid='" & confcode & "'))"
        '                Dim p1 As DataSet

        '                p1 = objDbase.DsWithoutUpdate(kt)

        '                If p1.Tables(0).Rows.Count > 0 Then

        '                    objlog.write2LogFile("Accesscode", "Acccode : " & confcode & "deviceUsed: " & p1.Tables(0).Rows.Count)

        '                    count = 3 - p1.Tables(0).Rows.Count


        '                    ' objDbase.insertUpdateDelete("update coupons set couponcount =" & count & " where couponuserid='" & confcode & "'")



        '                End If

        '            Catch ex As Exception

        '            End Try







        '            st = "select CouponId from coupons where CouponUserId='" & confcode & "' and couponcount >=1"
        '            s1 = objDbase.DsWithoutUpdate(st)
        '            If s1.Tables(0).Rows.Count > 0 Then


        '                objlog.write2LogFile("cp", "found")



        '            Else


        '                Labelerr.Text = "Dear Guest,<br> Please enter valid Access Code."
        '                Return


        '            End If

        '        Catch ex As Exception

        '        End Try


        '        Try
        '            Dim kt As String = "select * from eventlog where   ( mobile='" & mob & "' and remarks Like 'su%' and  year(logintime)=year(getdate()) and month(logintime) = month(getdate()) and day(logintime)  =day(getdate()) ) and ( DATEADD(hour,4,logintime)   < getdate() )"
        '            objlog.write2LogFile(mob, "query:" & kt)

        '            Dim p1 As DataSet

        '            p1 = objDbase.DsWithoutUpdate(kt)

        '            If p1.Tables(0).Rows.Count > 0 Then
        '                objlog.write2LogFile(mob, "Acccode : " & confcode & "deviceUsed: " & p1.Tables(0).Rows.Count)



        '                commonFun = PMSCommonFun.getInstance
        '                url = commonFun.BrowserQueryString(Request)
        '                s1.Visible = False
        '                s2.Visible = False
        '                s3.Visible = False
        '                s5.Visible = False
        '                's60.Visible = True
        '                s10.Visible = False
        '                s9.Visible = False

        '                Return


        '                'count = 3 - p1.Tables(0).Rows.Count
        '                'objDbase.insertUpdateDelete("update coupons set couponcount =" & count & " where couponuserid='" & confcode & "'")
        '            End If
        '        Catch ex As Exception
        '        End Try









        '        Try



        '            Try





        '                Try
        '                    otp = GenerateString()
        '                Catch ex As Exception

        '                End Try




        '                Session("otp") = otp

        '                objlog.write2LogFile("otp", otp & "couponid" & Session("couponid"))
        '            Catch ex As Exception

        '            End Try


        '            Dim SMS As PushSMSService
        '            SMS = PushSMSService.getInstance

        '            Dim T_Struct As SMSResponse

        '            Dim msg As String = ""


        '            mobile = mob

        '            Session("mob") = mob

        '            If (kk.StartsWith("91")) Then
        '                T_Struct = SMS.SendSMSToMobile_Unicel(mob, otp)



        '                Session("mob") = mob



        '                'Try
        '                '    Dim ob As gp2
        '                '    ob = New gp2()
        '                '    msg = otp & " is your internet access code. Thank you--- Microsense"
        '                '    Dim status As String = ""
        '                '    Dim hotelid As String = ""

        '                '    Try
        '                '        Dim objSysConfig As New CSysConfig
        '                '        hotelid = objSysConfig.GetConfig("Hotelid")
        '                '    Catch ex As Exception

        '                '    End Try
        '                '    status = ob.CreateProfile(mob, msg, hotelid, hotelid)
        '                'Catch ex As Exception
        '                '    objlog = LoggerService.gtInstance
        '                '    objlog.write2LogFile("error", ex.Message)
        '                'End Try




        '            Else
        '                Try
        '                    Dim ob As gp2
        '                    ob = New gp2()
        '                    msg = otp & " is your internet access code. Thank you--- Microsense"
        '                    Dim status As String = ""
        '                    Dim hotelid As String = ""

        '                    Try
        '                        Dim objSysConfig As New CSysConfig
        '                        hotelid = objSysConfig.GetConfig("Hotelid")
        '                    Catch ex As Exception

        '                    End Try
        '                    status = ob.CreateProfile(mob, msg, hotelid, hotelid)
        '                Catch ex As Exception
        '                    objlog = LoggerService.gtInstance
        '                    objlog.write2LogFile("error", ex.Message)
        '                End Try

        '            End If





        '            Try
        '                objlog.write2LogFile("CouponDeatis", "status" & T_Struct.SMSSentStatus)
        '                objlog.write2LogFile("CouponDeatis", "code" & T_Struct.SMSErrorCode)
        '                objlog.write2LogFile("CouponDeatis", "DESC" & T_Struct.SMSErrorDesc)
        '            Catch ex As Exception

        '            End Try

        '        Catch ex As Exception

        '        End Try


        '    End If

        'Catch ex As Exception

        'End Try




        'Try

        '    s3.Visible = False
        '    's4.Visible = False
        '    s5.Visible = False
        '    's60.Visible = False

        '    s1.Visible = True
        '    s2.Visible = True

        '    s10.Visible = True
        '    s9.Visible = False
        'Catch ex As Exception

        'End Try
    End Sub

    Protected Sub btnLogin_Click1(sender As Object, e As EventArgs) Handles btnLogin.Click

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

    Dim GatewayIP As String

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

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

                s5.Visible = False
                s60.Visible = True
                s10.Visible = False
                s9.Visible = True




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




        Dim commonFun As PMSCommonFun
        commonFun = PMSCommonFun.getInstance()




        If TempErrCode = "19" Then

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(txtRoomNo.Text, Now() & " --  Access Code : " & txtRoomNo.Text)

            Dim userCrdential As UserContext
            userCrdential = New UserContext(txtRoomNo.Text, txtRoomNo.Text, planId, PMSName, PMSVersion, "", "", HttpContext.Current.Request)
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
            ObjElog.write2LogFile(txtRoomNo.Text, Now() & " --  Access Code : " & txtRoomNo.Text)

            Dim userCrdential As New UserContext(txtRoomNo.Text, txtRoomNo.Text, "-1", PMSNAMES.UNKNOWN, CouponVersion, MAC, OS)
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



            Dim st As String = "insert into Eventlog(otp,Accesscode,Name,mobile,logintime,email,remarks,mac,country,devicetype,devicedesc) values('" & otp & "','" & accesscode & "','" & name & "','" & Session("mob") & "',' " & logintime & "','" & email & "','" & remarks & "','" & mac & "','" & country & "','" & d1 & "','" & d2 & "')"
            ob.insertUpdateDelete(st)

        Catch ex As Exception

        End Try


    End Sub
    Private Function GenerateString() As String

        Dim xCharArray() As Char = "ABCDEFGHIJKLMNOPQRSTUVWXYZ".ToCharArray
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