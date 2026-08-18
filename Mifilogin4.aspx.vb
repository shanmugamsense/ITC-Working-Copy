Imports PMSPkgV1_0
Imports System.Threading

Public Class Mifilogin4
    Inherits System.Web.UI.Page

    Protected pageTitle As New HtmlGenericControl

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
    Dim GatewayIP As String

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

            Dim mymac As String = ""
            Dim CheckBCMachine As BCACCESS
            mymac = MAC.Replace(":", "")
            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance

            Try

                CheckBCMachine = New BCACCESS(mymac)



                If CheckBCMachine.isDefaultPlan() = False Then
                    Response.Redirect("Mifilogin5.aspx?encry=" & url)
                End If
            Catch ex As Exception

            End Try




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

                                ' login(userCrdential)
                                Exit Sub
                            Else
                                ObjElog.write2LogFile(Userid, Now() & " -- DB Credentials empty")
                            End If
                        End If
                    ElseIf objLogInOut.CheckRTAvilOrNot_MAC_SQL_Room(MAC) Then          ' ------------- Check RT avil or not for Room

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

                            'login(userContext)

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

                            '  login(userContext)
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



    End Sub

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

    'Private Sub btnlogin_Click(sender As Object, e As System.EventArgs) Handles btnLogin.Click

    '    Dim name As String = ""
    '    Dim commonFun As PMSCommonFun
    '    commonFun = PMSCommonFun.getInstance()

    '    Dim TempErrCode As String = ""
    '    Dim TempErrMsg As String = ""
    '    Dim ObjElog As LoggerService

    '    ObjElog = LoggerService.gtInstance()

    '    Dim r1 As String = ""
    '    Dim r2 As String = ""
    '    Dim room_No As String = ""
    '    Dim last_Name As String = ""
    '    Dim r3 As String = ""
    '    Try
    '        r1 = Request.QueryString("rm")
    '        r2 = Request.QueryString("ln")
    '        r3 = Request.QueryString("pp")
    '    Catch ex As Exception

    '    End Try

    '    Try
    '        Dim str1() = r1.Split(",")
    '        Dim ind As Integer = 0
    '        ind = str1.Length - 1

    '        r1 = str1(ind)
    '        '    ObjElog.write2LogFile("Mac_" & commonFun.DecrptQueryString("MA", qs), "MIFI after split r1" & r1)

    '    Catch ex As Exception

    '    End Try
    '    '  ObjElog.write2LogFile("Mac_" & commonFun.DecrptQueryString("MA", qs), "MIFI before split r2" & r2)

    '    Try
    '        Dim str2() = r2.Split(",")
    '        Dim ind As Integer = 0
    '        ind = str2.Length - 1

    '        r2 = str2(ind)
    '        ' ObjElog.write2LogFile("Mac_" & commonFun.DecrptQueryString("MA", qs), "MIFI after split r2" & r2)

    '    Catch ex As Exception

    '    End Try

    '    Try
    '        If r1 <> "" And r2 <> "" Then
    '            If room_No = "" Then
    '                room_No = r1
    '            End If
    '            If last_Name = "" Then
    '                last_Name = r2
    '            End If
    '        End If

    '    Catch ex As Exception

    '    End Try














    '    Try



    '        If room_No <> "" And last_Name <> "" Then




    '            Dim p1 As String = ""

    '            Dim res As String = ""

    '            p1 = txtAccessCode.Text.Trim()

    '            res = getname(room_No, last_Name, p1)
    '            If res = "-1" Or res = "" Then

    '                lblerr1.Text = "Dear Guest, please enter a valid password, Kindly dial 6 for WelcomAssistance."


    '                Try
    '                    Dim msg As String = "Dear Guest, please enter a valid password, Kindly dial 6 for WelcomAssistance."
    '                    Try
    '                        Dim objDBase As DbaseService
    '                        objDBase = DbaseService.getInstance

    '                        Dim SQL_query As String = ""
    '                        SQL_query = "INSERT INTO GeneralLoginFails	(FailRoomNo, p1, FailMAC, FailUserType, FailRemarks,FailMsg,FailTime,FailAccessType) VALUES ('" & room_No.Trim() & "', '" & Replace(last_Name.Trim(), "'", "''") & "', '" & MAC & "', 0, " & 7 & ", '" & msg & "','" & Now() & "', '" & 0 & "') "
    '                        objDBase.insertUpdateDelete(SQL_query)
    '                    Catch ex As Exception
    '                        ObjElog = LoggerService.gtInstance
    '                        ObjElog.write2LogFile("err", ex.Message)

    '                    End Try
    '                Catch ex As Exception

    '                End Try



    '                Return



    '            Else



    '                Dim objSysConfig As New CSysConfig
    '                planId = objSysConfig.GetConfig("FreePlanId")

    '                If (planId = 0) Then
    '                    TempErrCode = "15"
    '                    TempErrMsg = "FreePlanId Not Configured In Config table"
    '                End If


    '                Dim oid As String = ""

    '                oid = getMEMB(room_No, last_Name)

    '                If oid = "" Or oid = "-1" Then

    '                Else
    '                    planId = 23
    '                End If



    '                ObjElog = LoggerService.gtInstance
    '                ObjElog.write2LogFile(room_No, Now() & " --  Room Number: " & room_No & " -- Last Name: " & last_Name & "planid" & planId)










    '                '  Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=" & TempErrCode)

    '                ObjElog = LoggerService.gtInstance
    '                ObjElog.write2LogFile(room_No, Now() & " --  Entered Room Number as : " & room_No & " -- Entered Last Name as : " & last_Name & vbCrLf)
    '                ObjElog.write2LogFile(room_No, Now() & " -- Plan : " & planId & " -- mac : " & MAC & vbCrLf)
    '                ObjElog.write2LogFile(room_No, Now() & " -- pmsname : " & PMSName & " -- PMSVersion : " & PMSVersion & "os" & OS & vbCrLf)


    '                Dim userCrdential As New UserContext(room_No.Trim, last_Name, "", planId, PMSName, PMSVersion, MAC, OS)
    '                userCrdential.item("usertype") = EUSERTYPE.ROOM
    '                userCrdential.item("devicetype") = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))
    '                userCrdential.item("device") = "1"
    '                userCrdential.item("gatewayip") = GatewayIP


    '                Try
    '                    If r3 = "1" Then
    '                        Dim room As String = ""
    '                        Dim regcode As String = ""
    '                        Dim guestname1 As String = ""
    '                        Dim firname As String = ""



    '                        regcode = gp.getregcode(room_No, last_Name)

    '                        Dim GT As DataTable
    '                        GT = gp.getGuestDetails1(regcode)


    '                        room = GT.Rows(0)(1)
    '                        regcode = GT.Rows(0)(3)
    '                        guestname1 = GT.Rows(0)(2)
    '                        firname = GT.Rows(0)(4)

    '                        Dim title As String = ""
    '                        Dim lang As String = ""
    '                        Dim a6 As String = ""
    '                        Dim a8 As String = ""
    '                        Dim a9 As String = ""
    '                        Dim vip As String = ""
    '                        Dim a5 As String = ""

    '                        Try
    '                            lang = GT.Rows(0)(5)
    '                        Catch ex As Exception

    '                        End Try

    '                        Try
    '                            title = GT.Rows(0)(6)
    '                        Catch ex As Exception

    '                        End Try
    '                        Try
    '                            a6 = GT.Rows(0)(7)
    '                        Catch ex As Exception

    '                        End Try

    '                        Try
    '                            a8 = GT.Rows(0)(8)
    '                        Catch ex As Exception

    '                        End Try

    '                        Try
    '                            vip = GT.Rows(0)(9)
    '                        Catch ex As Exception

    '                        End Try

    '                        Try
    '                            a9 = GT.Rows(0)(10)
    '                        Catch ex As Exception

    '                        End Try

    '                        Try
    '                            a5 = GT.Rows(0)(11)
    '                        Catch ex As Exception

    '                        End Try


    '                        Dim dd As New gp()
    '                        dd.CreateProfile(guestname1, firname, lang, title, MAC, a6, a8, vip, a9, regcode, a5, room_No)
    '                    End If
    '                Catch ex As Exception

    '                End Try




    '                login(userCrdential)
    '            End If
    '        End If


    '    Catch ex As Exception

    '    End Try




    'End Sub


    Public Function getname(ByVal roomno As String, ByVal name As String, pd As String) As String
        Try
            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            Dim obj As LoggerService
            obj = LoggerService.gtInstance





            ' Dim str As String = "select guestname from guest where guestroomno ='" & roomno & "'    and gueststatus='A'  and ( guestname='" & name & "' or guestfirstname like '" & name & "%'  or guestfirstname like '%" & name & "'  or GuestFirstName+guestname = '" & name & "' )"


            Dim str As String = "Select GuestRegcode from guest where GuestRoomNo='" & roomno & "' And pwd='" & pd & "' And Gueststatus='A' and  pwd is not null order by guestid desc"

            Dim ds As DataSet



            Try
                ds = objDBase.DsWithoutUpdate(str)
                obj.write2LogFile("passcount", "Returned regcode" & ds.Tables(0).Rows(0)(0) & "Roomno" & roomno)
            Catch ex As Exception

            End Try

            Try
                If ds.Tables(0).Rows.Count >= 1 Then

                    Return ds.Tables(0).Rows(0)(0)

                Else





                    Return "-1"

                End If
            Catch ex As Exception

            End Try



        Catch ex As Exception

        End Try


    End Function


    Public Function getMEMB(ByVal roomno As String, ByVal name As String) As String
        Try
            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            Dim obj As LoggerService
            obj = LoggerService.gtInstance





            Dim str As String = "select guestcfa1 from guest where guestroomno ='" & roomno & "' and guestcfa1='CITC'   and gueststatus='A'  and ( guestname='" & name & "' or guestfirstname like '" & name & "%'  or guestfirstname like '%" & name & "'  or GuestFirstName+guestname = '" & name & "' )  "
            Dim ds As DataSet



            Try
                ds = objDBase.DsWithoutUpdate(str)
                obj.write2LogFile("member", "Returned Member" & ds.Tables(0).Rows(0)(0) & "Roomno" & roomno)
            Catch ex As Exception

            End Try

            Try
                If ds.Tables(0).Rows.Count >= 1 Then

                    Return ds.Tables(0).Rows(0)(0)

                Else





                    Return "-1"

                End If
            Catch ex As Exception

            End Try



        Catch ex As Exception

        End Try


    End Function


    Public Function setpwd(ByVal roomno As String, ByVal name As String, p1 As String) As String
        Try
            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            Dim obj As LoggerService
            obj = LoggerService.gtInstance





            Dim str As String = "update guest set pwd='" & p1 & "' where guestroomno ='" & roomno & "'    and gueststatus='A'  and ( guestname='" & name & "' or guestfirstname like '" & name & "%'  or guestfirstname like '%" & name & "'  or GuestFirstName+guestname = '" & name & "' )"
            Dim ds As DataSet



            Try
                objDBase.insertUpdateDelete(str)
                '  obj.write2LogFile("namecount", "Returned guestname" & ds.Tables(0).Rows(0)(0) & "Roomno" & roomno)
            Catch ex As Exception

            End Try

            Try






                Return "1"


            Catch ex As Exception

            End Try






        Catch ex As Exception

        End Try


    End Function




    Protected Sub ChkFreePlanUsed(ByVal mac As String)
        Dim altpassword As String
        Dim altpassword1 As String
        Dim roomno As String
        Dim commonFun As PMSCommonFun
        Dim RtnMsg As String

        Dim CheckBCMachine As BCACCESS
        Dim objSysConfig As New CSysConfig
        Dim UI, UURL, MAC1, SC, OS As String
        'Variable Declaration End =======================

        Dim accesstype As Integer = 1
        accesstype = 1

        mac = mac.Replace(":", "")
        Dim objlog As LoggerService
        objlog = LoggerService.gtInstance

        Try

            CheckBCMachine = New BCACCESS(mac)
            If CheckBCMachine.isBCMachine Then
                If CheckBCMachine.isActiveBCMachine Then
                    Dim userCrdential As UserContext

                    roomno = CheckBCMachine.RoomNo

                    If CheckBCMachine.isNSG Then
                        altpassword = ""
                    Else
                        altpassword = CheckBCMachine.GetAltPassword(CheckBCMachine.GuestID)
                    End If
                    Try  ' objlog.write2LogFile("mybc", "room" & roomno)
                        objlog.write2LogFile("mybc", "room" & roomno)


                    Catch ex As Exception

                    End Try

                    Try
                        altpassword1 = CheckBCMachine.GetAltPassword1(CheckBCMachine.GuestID)
                        objlog.write2LogFile("mybc", "name" & altpassword1)
                    Catch ex As Exception

                    End Try


                    If CheckBCMachine.isDefaultPlan() = True Then


                        Dim gid1 As String = CheckBCMachine.GuestID
                        Dim planId1 As String = "6"
                        Try

                            Dim objDBase As DbaseService
                            objDBase = DbaseService.getInstance
                            Dim sq As String = "Select billid from bill where  billtype=0 and BillGrCId = " & CheckBCMachine.GuestID
                            Dim ds As DataSet
                            ds = objDBase.DsWithoutUpdate(sq)

                            ' If ds.Tables(0).Rows.Count = 0 Then

                            Dim billdate As DateTime = Now
                            Dim sql_query As String
                            sql_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BilltmpNoofDays) VALUES (" & CheckBCMachine.GuestID & ", " & planId1 & ", " & 0 & ", " & 0 & ", '" & billdate & "', '" & mac & "', " & 0 & ", '" & 0 & "', " & 1 & ")"

                            objDBase.insertUpdateDelete(sql_query)




                            ' End If
                            Dim sql_query1 As String
                            sql_query1 = "Select max(billid) from bill where BillGrCId = " & CheckBCMachine.GuestID
                            Dim ds1 As DataSet

                            ds1 = objDBase.DsWithoutUpdate(sql_query1)
                            Dim billid As String = ds1.Tables(0).Rows(0)(0)
                            Dim s1 As String
                            Dim ReqURL As String = "google"
                            Dim logintime As DateTime = Now
                            Dim exptime As DateTime
                            exptime = logintime.AddMinutes(30)

                            s1 = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginAccessType, LoginType) VALUES (" & billid & ", '" & mac & "', '" & ReqURL & "', '" & 1800 & "','" & logintime & "','" & exptime & "', " & 1 & "," & 0 & ", " & 0 & " ) "
                            objDBase.insertUpdateDelete(s1)



                        Catch ex As Exception
                            objlog.write2LogFile("myerr", ex.Message)
                        End Try





                        'userCrdential = New UserContext(roomno, altpassword, CheckBCMachine.DefaultPlanID, PMSName, PMSVersion, HttpContext.Current.Request)

                        'If CheckBCMachine.isNSG Then
                        '    userCrdential.item("usertype") = EUSERTYPE.BCNSG
                        '    userCrdential.item("grcid") = CheckBCMachine.NSGID
                        'Else
                        '    userCrdential.item("usertype") = EUSERTYPE.BC
                        '    userCrdential.item("grcid") = CheckBCMachine.GuestID
                        'End If

                        'userCrdential.item("accesstype") = accesstype
                        'userCrdential.item("billtype") = 2
                        'userCrdential.item("noofhours") = 1
                        'userCrdential.item("FreePlan") = 1
                        'If CheckBCMachine.isRequiredValidity = True Then
                        '    userCrdential.item("UseValidity") = 1
                        '    userCrdential.item("FreeAccessTime") = CheckBCMachine.FREEACCTIME
                        'Else
                        '    userCrdential.item("UseValidity") = 0
                        '    userCrdential.item("FreeAccessTime") = 0
                        'End If

                        'login(userCrdential)

                        Dim commonFun1 As PMSCommonFun

                        commonFun1 = PMSCommonFun.getInstance()
                        Dim userCrdential1 As New UserContext(roomno, altpassword1, "", 6, PMSName, PMSVersion, mac, OS)
                        userCrdential1.item("usertype") = EUSERTYPE.ROOM
                        userCrdential1.item("devicetype") = commonFun1.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))
                        userCrdential1.item("device") = "1"
                        userCrdential1.item("gatewayip") = GatewayIP
                        login(userCrdential1)



                    Else
                        Response.Redirect("Mifilogin5.aspx?encry=" & url)
                    End If

                Else
                    Response.Redirect("~/UserError.aspx?" & url & "&Title=Dear Guest,&Msg=Your Internet service is not yet activated. &Msg2=Please contact your Business Centre Associate. &Msg3=Thank you !&find=error")
                End If
            Else
                Response.Redirect("~/UserError.aspx?" & url & "&Title=Dear Guest,&Msg=Your Internet service is not yet activated. &Msg2=Please contact your Business Centre Associate. &Msg3=Thank you !&find=error")
                '######################## End BCMachine ############################
            End If
        Catch ex As Exception
            If ex.Message.ToUpper().Contains("THREAD") And ex.Message.ToUpper().Contains("ABORT") Then
                'Do nothing
            Else
                Dim ObjLog1 As LoggerService = LoggerService.gtInstance
                ObjLog1.writeExceptionLogFile("MIFI_LOGIN_EXP", ex)
            End If
        End Try

    End Sub

    Protected Sub btnLogin_Click(ByVal sender As Object, ByVal e As System.Web.UI.ImageClickEventArgs) Handles btnLogin.Click
        Try
            ChkFreePlanUsed(MAC)
        Catch ex As Exception

        End Try

    End Sub


End Class