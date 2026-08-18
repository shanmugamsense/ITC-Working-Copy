Imports PMSPkgV1_0
Imports System.Threading

Public Class guestdet1
    Inherits System.Web.UI.Page

    Protected pageTitle As New HtmlGenericControl

    Public url As String
    Private planId As Long = 150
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
    Dim GatewayIP As String

    Public serverip As String = ""
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        Try


            Dim objSysConfig As New CSysConfig
            Me.pageTitle.InnerText = objSysConfig.GetConfig("HotelName")


            Dim commonFun As PMSCommonFun
            Dim userContext As UserContext
            Dim userCredential As UserCredential
            Dim getplanid As String

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance

            commonFun = PMSCommonFun.getInstance
            url = Request.QueryString("encry")

            MAC = commonFun.DecrptQueryString("client_mac", url)
            loginurl = commonFun.DecrptQueryString("login_url", url)
            IP_Addr = commonFun.DecrptQueryString("client_ip", url)
            ErrorMsg = commonFun.DecrptQueryString("error", url)
            OS = commonFun.DecrptQueryString("userurl", url)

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
            PMSName = commonFun.GetPMSType(Trim(objSysConfig.GetConfig("PMSName")))
            PMSVersion = objSysConfig.GetConfig("PMSVersion")
            CouponVersion = objSysConfig.GetConfig("CouponVersion")
            '----------------------END PMS Config ----------------------------------------



            If UniqueLogid = "" Or UniqueLogid = Nothing Then
                ObjElog.write2LogFile("LoginFlow", vbCrLf & Now() & " -- Logid missed" & vbCrLf)
                Response.Redirect("UserError.aspx?finderror=ERROR&ErrorCode=9")
            End If


            devType = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("LoginFlow", vbCrLf & Now() & " -- Landed Page: Mifilogin page" & vbCrLf _
                                                & "----------------------- URL: " & DeCryUrl & vbCrLf _
                                                & "----------------------- Device Type: " & devType.ToString() & vbCrLf _
                                                & "----------------------- MAC: " & MAC & vbCrLf _
                                                & "----------------------- IP Address: " & IP_Addr & vbCrLf _
                                                & "----------------------- Idendified String: " & Request.ServerVariables("HTTP_USER_AGENT"))



            MAC = MAC.Replace(":", "")


            Dim IsEnableMacBasedLogin As String = objSysConfig.GetConfig("IsEnableMACBasedLogin")

            If UCase(IsEnableMacBasedLogin) = "YES" Then
                '-------- START MAC Based login --------------------
                If MAC <> "" Then

                    MAC = MAC.Replace("-", "")
                    MAC = MAC.Replace(":", "")

                    Dim objLogInOut As LogInOutService
                    objLogInOut = LogInOutService.getInstance

                    If objLogInOut.CheckRTAvilOrNot_MAC_SQL_Coupon(MAC) Then         ' ------------- Check RT avil or not for Coupon

                        Dim Ds As DataSet
                        Dim Userid, Pwd As String

                        Ds = objLogInOut.FetchLoginCred_Coupon_SQL(MAC)

                        If Ds.Tables(0).Rows.Count > 0 Then

                            Userid = Ds.Tables(0).Rows(0).Item("CouponUserId")
                            Pwd = Ds.Tables(0).Rows(0).Item("CouponPassword")

                            If Userid <> "" And Pwd <> "" Then

                                Dim userCrdential As New UserContext(Userid, Pwd, "-1", PMSNAMES.UNKNOWN, CouponVersion, MAC, OS)
                                userCrdential.item("usertype") = EUSERTYPE.COUPON
                                userCrdential.item("devicetype") = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))
                                userCrdential.item("device") = "1"
                                userCrdential.item("nasid") = nasid
                                userCrdential.item("vlanid") = nasid
                                ''  userCrdential.item("sessionid") = Sessionid
                                userCrdential.item("requestedPage") = OS
                                userCrdential.item("loginfrom") = "macbasedlogin"

                                ObjElog.write2LogFile(Userid, Now() & " -- MAC based Coupon Login -- MAC:" & MAC & " -- User Id:" & Userid & " -- Password:" & Pwd)

                                '  login(userCrdential)
                                Exit Sub
                            Else
                                ObjElog.write2LogFile(Userid, Now() & " -- DB Credentials empty")
                            End If
                        End If
                    ElseIf CheckRTAvilOrNot_MAC_SQL_Room(MAC) Then          ' ------------- Check RT avil or not for Room

                        Dim Ds As DataSet
                        Dim Userid, Pwd As String

                        Ds = objLogInOut.FetchLoginCred_Room_SQL(MAC)

                        If Ds.Tables(0).Rows.Count > 0 Then

                            Userid = Ds.Tables(0).Rows(0).Item("GuestRoomNo")
                            Pwd = Ds.Tables(0).Rows(0).Item("GuestName")

                            If Userid <> "" And Pwd <> "" Then


                                Dim userCrdential As New UserContext(Userid, Pwd, planId, PMSName, PMSVersion, MAC, OS)
                                userCrdential.item("usertype") = EUSERTYPE.ROOM
                                userCrdential.item("device") = "1"
                                userCrdential.item("nasid") = nasid
                                userCrdential.item("vlanid") = nasid
                                ''userCrdential.item("sessionid") = Sessionid
                                userCrdential.item("devicetype") = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))
                                userCrdential.item("requestedPage") = OS
                                userCrdential.item("loginfrom") = "macbasedlogin"
                                ObjElog.write2LogFile(Userid, Now() & " -- MAC based Room Login -- MAC:" & MAC & " -- RoomNo:" & Userid & " -- Last Name:" & Pwd)

                                ' login(userCrdential)
                                Exit Sub
                            Else
                                ObjElog.write2LogFile(Userid, Now() & " -- DB Credentials empty")
                            End If
                        End If
                    End If

                End If
            End If

            '-------- END MAC Based login --------------------

            If Not IsPostBack() Then

                Dim objPlan As New CPlan

                Dim IsEnableCookie As String = ""
                IsEnableCookie = objSysConfig.GetConfig("IsEnableCookie")

                If UCase(IsEnableCookie) = "YES" Then

                    Dim objGuestSrv As GuestService

                    '-------------------------------- Begin Cookies --------------------------------
                    If pgCookie.ReadCookie(Request) Then

                        If pgCookie.expiryTime > Now() And pgCookie.userType = EUSERTYPE.ROOM Then

                            objGuestSrv = GuestService.getInstance
                            userCredential = objGuestSrv.getGuestInfo(pgCookie.grcId)
                            getplanid = objGuestSrv.GetPlanid(pgCookie.grcId)
                            userContext = New UserContext(userCredential, PMSName, PMSVersion, getplanid, "", "", "", "", HttpContext.Current.Request)
                            userContext.item("usertype") = EUSERTYPE.ROOM
                            userContext.item("serviceaccess") = pgCookie.serviceAccess
                            userContext.item("cookiemac") = pgCookie.mac
                            userContext.item("loginbycookie") = True
                            userContext.item("device") = "1"
                            userContext.item("requestedPage") = OS
                            userContext.item("gatewayip") = GatewayIP
                            userContext.item("devicetype") = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))

                            ObjElog = LoggerService.gtInstance
                            ObjElog.write2LogFile(userCredential.usrId, Now() & "----- Found cookies" & vbCrLf _
                                         & "------------------------- Reg.Code: " & userCredential.passwd & vbCrLf _
                                         & "------------------------- Room No: " & userCredential.usrId & vbCrLf _
                                         & "------------------------- cookie MAC: " & pgCookie.mac)

                            ' login(userContext)

                        Else
                            objGuestSrv = GuestService.getInstance
                            userCredential = objGuestSrv.getGuestInfo(pgCookie)
                            getplanid = objGuestSrv.GetPlanid(pgCookie.grcId)

                            userContext = New UserContext(userCredential, PMSNAMES.UNKNOWN, CouponVersion, getplanid, "", "", "", "", HttpContext.Current.Request)
                            userContext.item("usertype") = EUSERTYPE.COUPON
                            userContext.item("accesstype") = 0
                            userContext.item("serviceaccess") = pgCookie.serviceAccess
                            userContext.item("loginbycookie") = True
                            userContext.item("vlanid") = vlanid
                            userContext.item("cookiemac") = pgCookie.mac
                            userContext.item("requestedPage") = OS
                            userContext.item("gatewayip") = GatewayIP
                            userContext.item("devicetype") = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))


                            ObjElog.write2LogFile(userCredential.usrId, Now() & "----- Found cookies" & vbCrLf _
                                           & "------------------------- Password: " & userCredential.passwd & vbCrLf _
                                           & "------------------------- UserId: " & userCredential.usrId & vbCrLf _
                                           & "------------------------- cookie MAC: " & pgCookie.mac)

                            ' login(userContext)
                        End If


                    End If
                    '' -------------------------------- End Cookies --------------------------------            
                End If

            End If

        Catch ex As ThreadAbortException

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-MifiPageLoad", ex)
        End Try



        Try
            Dim r1 As String = ""
            Dim r2 As String = ""

            Try
                Dim objlog As LoggerService
                objlog = LoggerService.gtInstance


                r1 = Request.QueryString("ln")



                Try
                    Dim str1() = r1.Split(",")
                    Dim ind As Integer = 0
                    ind = str1.Length - 1

                    r1 = str1(ind)
                    '    ObjElog.write2LogFile("Mac_" & commonFun.DecrptQueryString("MA", qs), "MIFI after split r1" & r1)

                Catch ex As Exception

                End Try

                r2 = Request.QueryString("tt")



                Try
                    Dim str1() = r2.Split(",")
                    Dim ind As Integer = 0
                    ind = str1.Length - 1

                    r2 = str1(ind)
                    '    ObjElog.write2LogFile("Mac_" & commonFun.DecrptQueryString("MA", qs), "MIFI after split r1" & r1)

                Catch ex As Exception

                End Try
                tit.InnerText = "Welcome back, " & r2 & " " & r1 & " !"
            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

    End Sub


    Public Function CheckRTAvilOrNot_MAC_SQL_Room(ByVal MAC As String) As Boolean

        Dim SQL_query As String

        Try

            If MAC = "" Or MAC = Nothing Then
                Return False
            End If

            Dim MACBasedRTCount As Integer
            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT Count(*) FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " &
               "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (LogDetails.LoginMAC = '" & MAC & "')  AND DATEADD(s,CAST(loginplantime AS int),logintime) > GETDATE())"


            MACBasedRTCount = objDbase.scalarquery(SQL_query)
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.write2LogFile("Relogin", "mac=" & MAC & "count" & MACBasedRTCount)


            If MACBasedRTCount = 0 Then
                Return False
            Else
                Return True
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CheckRTAvilOrNot_MAC_SQL_Room", ex)
            logger.write2LogFile("Ex-CheckRTAvilOrNot_MAC_SQL_Room", SQL_query)
            Exit Function
        End Try

    End Function


    Private Sub login(ByRef userCrdential As UserContext)

        Dim ErrMsg As String = ""
        Dim AAA As AAAService
        Dim output As String = ""
        Dim objSysConfig As New CSysConfig
        Dim errInfo As String = "NA"
        AAA = AAAService.getInstance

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


        If UCase(output) = "SUCCESS" Then


            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance

            userCrdential.item("loginfrompage") = "mifi"

            ''ObjElog1.write2LogFile(userCrdential.userId, UniqueLogid & vbCrLf)

            If userCrdential.Serialize(UniqueLogid) Then

                Dim stri1 As String = loginurl & "?username=" & userCrdential.item("elinaid") & "&password=" & userCrdential.item("elinapwd")
                ObjElog1.write2LogFile(userCrdential.userId, stri1 & vbCrLf)

                '---------  TESTING for Billpost Page
                'Dim stri1 As String = ""
                ''  Response.Redirect("BillPost.aspx?" & DeCryUrl)

                Response.Redirect(stri1)
            Else
                Response.Redirect("UserError.aspx?encry=" & url & "&finderror=mifilogin&ErrorCode=10")
            End If

        ElseIf UCase(output) = "COOKIE" Then
            pgCookie.ResetCookie(HttpContext.Current.Response)
            Response.Redirect("Mifilogin.aspx?encry=" & url)

        Else

            pgCookie.ResetCookie(HttpContext.Current.Response)

            If output = "" Or output = Nothing Then
                output = errInfo
            End If



            pgCookie.ResetCookie(HttpContext.Current.Response)

            If UCase(output) = "COUPON EXPIRED" Then
                ''Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=23")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(23)
                If ErrMsg <> "0" Then
                    lblErrorMsg.Text = ErrMsg
                Else
                    lblErrorMsg.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

            ElseIf output = "INVALID CREDENTIAL" Then
                ' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=4")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(4)
                If ErrMsg <> "0" Then
                    lblErrorMsg.Text = ErrMsg
                Else
                    lblErrorMsg.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If


            ElseIf output = "Invalid User Id / Password.Try again." Then
                ''Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=21")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(21)
                If ErrMsg <> "0" Then
                    lblErrorMsg.Text = ErrMsg
                Else
                    lblErrorMsg.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

            ElseIf UCase(output) = "ROOM BLOCKED" Then

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=11")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(11)
                If ErrMsg <> "0" Then
                    lblErrorMsg.Text = ErrMsg
                Else
                    lblErrorMsg.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

            ElseIf UCase(output) = "MAXDEVREACHED" Then

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=11")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(46)
                If ErrMsg <> "0" Then
                    lblErrorMsg.Text = ErrMsg
                Else
                    lblErrorMsg.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

            ElseIf UCase(output) = "CHECKOUT" Then

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=11")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(18)
                If ErrMsg <> "0" Then
                    lblErrorMsg.Text = ErrMsg
                Else
                    lblErrorMsg.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If
            Else
                ''Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=5")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(5)
                If ErrMsg <> "0" Then
                    lblErrorMsg.Text = ErrMsg
                Else
                    lblErrorMsg.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If
            End If


        End If

    End Sub





    Private Sub login1(ByRef userCrdential As UserContext)

        Dim ErrMsg As String = ""
        Dim AAA As AAAService
        Dim output As String = ""
        Dim objSysConfig As New CSysConfig
        Dim errInfo As String = "NA"
        AAA = AAAService.getInstance
        serverip = objSysConfig.GetConfig("BillServer_IP")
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


        If UCase(output) = "SUCCESS" Then


            Dim ObjElog1 As LoggerService
            ObjElog1 = LoggerService.gtInstance

            userCrdential.item("loginfrompage") = "mifi"

            ''ObjElog1.write2LogFile(userCrdential.userId, UniqueLogid & vbCrLf)

            If userCrdential.Serialize(UniqueLogid) Then

                Dim stri1 As String = loginurl & "?username=" & userCrdential.item("elinaid") & "&password=" & userCrdential.item("elinapwd")
                ObjElog1.write2LogFile(userCrdential.userId, stri1 & vbCrLf)

                '---------  TESTING for Billpost Page
                'Dim stri1 As String = ""
                ''  Response.Redirect("BillPost.aspx?" & DeCryUrl)

                Response.Redirect(stri1)
            Else
                Response.Redirect("UserError.aspx?encry=" & url & "&finderror=mifilogin&ErrorCode=10")
            End If

        ElseIf UCase(output) = "COOKIE" Then
            pgCookie.ResetCookie(HttpContext.Current.Response)
            Response.Redirect("Mifilogin.aspx?encry=" & url)

        Else

            pgCookie.ResetCookie(HttpContext.Current.Response)

            If output = "" Or output = Nothing Then
                output = errInfo
            End If



            pgCookie.ResetCookie(HttpContext.Current.Response)

            If UCase(output) = "COUPON EXPIRED" Then
                ''Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=23")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(23)
                If ErrMsg <> "0" Then
                    lblerr1.Text = ErrMsg
                Else
                    lblerr1.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

            ElseIf output = "INVALID CREDENTIAL" Then
                ' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=4")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(4)
                If ErrMsg <> "0" Then
                    lblerr1.Text = ErrMsg
                Else
                    lblerr1.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If


            ElseIf output = "Invalid User Id / Password.Try again." Then
                ''Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=21")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(21)
                If ErrMsg <> "0" Then
                    lblerr1.Text = ErrMsg
                Else
                    lblerr1.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

            ElseIf UCase(output) = "ROOM BLOCKED" Then

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=11")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(11)
                If ErrMsg <> "0" Then
                    lblerr1.Text = ErrMsg
                Else
                    lblerr1.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

            ElseIf UCase(output) = "MAXDEVREACHED" Then

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=11")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(46)
                If ErrMsg <> "0" Then
                    lblerr1.Text = ErrMsg
                Else
                    lblerr1.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If

            ElseIf UCase(output) = "CHECKOUT" Then

                '' Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=11")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(18)
                If ErrMsg <> "0" Then
                    lblerr1.Text = ErrMsg
                Else
                    lblerr1.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If
            Else
                ''Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=5")

                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(5)
                If ErrMsg <> "0" Then
                    lblerr1.Text = ErrMsg
                Else
                    lblerr1.Text = "Dear Guest, Sorry for the inconvenience please call our support"
                End If
            End If


        End If

    End Sub

    Private Sub btnlogin_Click(sender As Object, e As System.EventArgs) Handles btnLogin1.Click


        Try

            Dim name As String = ""
            Dim commonFun As PMSCommonFun
            commonFun = PMSCommonFun.getInstance()

            Dim TempErrCode As String = ""
            Dim TempErrMsg As String = ""
            Dim ObjElog As LoggerService

            ObjElog = LoggerService.gtInstance()

            Dim r1 As String = ""
            Dim r2 As String = ""
            Dim room_No As String = ""
            Dim last_Name As String = ""

            Try
                r1 = Request.QueryString("rg")
                r2 = Request.QueryString("ln")

            Catch ex As Exception

            End Try

            Try
                Dim str1() = r1.Split(",")
                Dim ind As Integer = 0
                ind = str1.Length - 1

                r1 = str1(ind)
                '    ObjElog.write2LogFile("Mac_" & commonFun.DecrptQueryString("MA", qs), "MIFI after split r1" & r1)

            Catch ex As Exception

            End Try
            '  ObjElog.write2LogFile("Mac_" & commonFun.DecrptQueryString("MA", qs), "MIFI before split r2" & r2)

            Try
                Dim str2() = r2.Split(",")
                Dim ind As Integer = 0
                ind = str2.Length - 1

                r2 = str2(ind)
                ' ObjElog.write2LogFile("Mac_" & commonFun.DecrptQueryString("MA", qs), "MIFI after split r2" & r2)

            Catch ex As Exception

            End Try

            Try
                If r1 <> "" And r2 <> "" Then
                    If room_No = "" Then
                        room_No = r1
                    End If
                    If last_Name = "" Then
                        last_Name = r2
                    End If
                End If

            Catch ex As Exception

            End Try


            Dim room As String = ""
            Dim regcode As String = ""
            Dim guestname1 As String = ""
            Dim firname As String = ""

            Try

                regcode = gp.getregcode(room_No, last_Name)

                Dim GT As DataTable
                GT = gp.getGuestDetails1(regcode)


                room = GT.Rows(0)(1)
                regcode = GT.Rows(0)(3)
                guestname1 = GT.Rows(0)(2)
                firname = GT.Rows(0)(4)

                Dim title As String = ""
                Dim lang As String = ""
                Dim a6 As String = ""
                Dim a8 As String = ""
                Dim a9 As String = ""
                Dim vip As String = ""
                Dim a5 As String = ""

                Try
                    lang = GT.Rows(0)(5)
                Catch ex As Exception

                End Try

                Try
                    title = GT.Rows(0)(6)
                Catch ex As Exception

                End Try
                Try
                    a6 = GT.Rows(0)(7)
                Catch ex As Exception

                End Try

                Try
                    a8 = GT.Rows(0)(8)
                Catch ex As Exception

                End Try

                Try
                    vip = GT.Rows(0)(9)
                Catch ex As Exception

                End Try

                Try
                    a9 = GT.Rows(0)(10)
                Catch ex As Exception

                End Try

                Try
                    a5 = GT.Rows(0)(11)
                Catch ex As Exception

                End Try

                Dim r3 As String = ""


                r3 = Request.QueryString("ht")


                Try
                    Dim str1() = r3.Split(",")
                    Dim ind As Integer = 0
                    ind = str1.Length - 1

                    r3 = str1(ind)
                    '    ObjElog.write2LogFile("Mac_" & commonFun.DecrptQueryString("MA", qs), "MIFI after split r1" & r1)

                Catch ex As Exception

                End Try

                gp.Autoconnect(room, guestname1, firname, regcode, a6, a8, a9, a5, MAC, r3)
            Catch ex As Exception

            End Try



            Try
                Dim room1 As Long = room_No

                If room1 >= 9000 And room1 <= 9999 Then

                    Dim err As String = ""
                    err = "Roomno:PMROOM"
                    Try
                        lblErrorMsg.Text = "Dear Guest, Access Denied, Kindly dial 0 for WelcomAssistance. "

                        Dim msg As String = " PM Room Number access denied."
                        Try
                            Dim objDBase As DbaseService
                            objDBase = DbaseService.getInstance

                            Dim SQL_query1 As String = ""
                            SQL_query1 = "INSERT INTO GeneralLoginFails	(FailRoomNo, FailGuestName, FailMAC, FailUserType, FailRemarks,FailMsg,FailTime,FailAccessType) VALUES ('" & room_No & "', '" & Replace(last_Name, "'", "''") & "', '" & MAC & "', 0, '" & msg & "', '" & msg & "','" & Now() & "', '" & 0 & "') "
                            objDBase.insertUpdateDelete(SQL_query1)
                        Catch ex As Exception
                            ObjElog = LoggerService.gtInstance
                            ObjElog.write2LogFile("err", ex.Message)

                        End Try




                        Return
                    Catch ex As Exception

                    End Try



                End If
            Catch ex As Exception

            End Try



            Try



                If room_No <> "" And last_Name <> "" Then








                    Dim objSysConfig As New CSysConfig

                    Try
                        planId = objSysConfig.GetConfig("FreePlanId")
                    Catch ex As Exception

                    End Try



                    If (planId = 0) Then
                        planId = 150
                    End If


                    Dim count As String = ""
                    ObjElog = LoggerService.gtInstance











                    Try

                        ' gp.Autoconnect()
                        ObjElog = LoggerService.gtInstance
                        ObjElog.write2LogFile("Auto connect" & room_No, Now() & " -- Auto connect  Room Number: " & room_No & " -- Last Name: " & last_Name & "planid" & planId & "count" & count)

                        ObjElog.write2LogFile("Auto connect" & room_No, Now() & "Auto connect -- pmsname : " & PMSName & " -- PMSVersion : " & PMSVersion & "os" & OS & vbCrLf)


                    Catch ex As Exception

                    End Try






                    '  Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=" & TempErrCode)



                    Dim userCrdential As New UserContext(room_No.Trim, last_Name, "", planId, PMSName, PMSVersion, MAC, OS)
                    userCrdential.item("usertype") = EUSERTYPE.ROOM

                    Try
                        userCrdential.item("devicetype") = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))
                    Catch ex As Exception

                    End Try





                    userCrdential.item("device") = "1"
                    userCrdential.item("gatewayip") = GatewayIP
                    userCrdential.item("pid") = planId
                    login(userCrdential)
                End If



            Catch ex As Exception

            End Try


        Catch ex As Exception

        End Try







    End Sub
    Public Function Maccount(ByVal guestname As String, ByVal roomno As String, ByVal mac As String) As Integer

        mac = mac.Replace(":", "")

        Dim ind As Integer = 0
        Dim objDbase As DbaseService
        Dim objlog As PMSPkgV1_0.LoggerService
        objlog = PMSPkgV1_0.LoggerService.gtInstance
        Dim ds As DataSet
        Try
            objDbase = DbaseService.getInstance
        Catch ex As Exception

        End Try

        Dim Ctime As DateTime
        Ctime = Now

        Try
            Dim sql_query As String = ""

            sql_query = "SELECT distinct LOGINMAC FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " &
                             "WHERE (Bill.BillType = " & PMSBill.ROOM &
                                    "  AND Guest.gueststatus='A' and Guest.GuestName='" & guestname.Replace("'", "''") & "' and   LOGINMAC <> '" & mac & "' and LoginExpTime > '" & Ctime & "'  and Guest.GuestRoomNo = '" & roomno & "' ) "



            Try

                ds = objDbase.DsWithoutUpdate(sql_query)
                ind = ds.Tables(0).Rows.Count

                Dim z As Integer = 0


                Dim band As Integer
                If ind = 1 Then
                    band = 10

                End If
                If ind = 2 Then
                    band = 7

                End If

                If ind >= 3 Then
                    band = 5

                End If

                While z < ind
                    Try
                        '' ob.Add(band, 604800, ds.Tables(0).Rows(z)(0))
                    Catch ex As Exception

                    End Try
                    z = z + 1
                End While




            Catch ex As Exception

            End Try
        Catch ex As Exception

        End Try

        Try
            objlog.write2LogFile(roomno, "pmaccount" & "no of wireless mac=" & ind)
        Catch ex As Exception

        End Try

        Return ind


    End Function




End Class