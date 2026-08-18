Imports PMSPkgV1_0
Imports System.Threading

Public Class Mifilogin
    Inherits System.Web.UI.Page

    Protected pageTitle As New HtmlGenericControl

    Public url As String = ""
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
    Dim spp As String = ""
    Dim room_No As String = ""
    Dim last_name As String = ""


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
               "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (LogDetails.LoginMAC = '" & MAC & "') AND (Guest.GuestStatus in ( 'A','D')) and LogDetails.LoginIsCheckOut=0 )"


            MACBasedRTCount = objDbase.scalarquery(SQL_query)

            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance
            objlog.write2LogFile("TEmprelogin", "Mac :" & MAC & "count :" & MACBasedRTCount)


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


    Public Function FetchLoginCred_Room_SQL(ByVal MAC As String) As DataSet

        Dim SQL_query As String
        Dim Ds As DataSet
        Dim objlog As LoggerService
        objlog = LoggerService.gtInstance
        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            SQL_query = "SELECT GuestRoomNo, GuestName, BillPlanId,Guestid FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.GuestId = Bill.BillGrCId) " &
               "WHERE ((Bill.BillType = " & PMSBill.ROOM & ") AND (LogDetails.LoginMAC = '" & MAC & "') AND ( LogDetails.LoginIsCheckOut = 0)  ) ORDER BY  LogDetails.LoginId DESC"

            Ds = objDbase.DsWithoutUpdate(SQL_query)


            Try

                If Ds.Tables(0).Rows.Count > 0 Then

                    Dim st As String = "select dateadd(hour,4,GuestChkOutTime) from guest where gueststatus='D' and guestid=" & Ds.Tables(0).Rows(0)(3)

                    objlog.write2LogFile("Guestafterchk", "Query=:" & st)



                    Dim dt As DataSet = objDbase.DsWithoutUpdate(st)

                    If dt.Tables(0).Rows.Count > 0 Then

                        Dim kk As String = "update logdetails set loginexptime='" & dt.Tables(0).Rows(0)(0) & "' where loginmac='" & MAC & "'"
                        objDbase.insertUpdateDelete(kk)
                        objlog.write2LogFile("Guestafterchk", "Query1=:" & kk)
                    End If


                End If


            Catch ex As Exception

                objlog = LoggerService.gtInstance
                objlog.write2LogFile("pp", ex.Message)
            End Try




            Return Ds

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-FetchLoginCred_Room_SQL", ex)
            ObjElog.write2LogFile("Ex-FetchLoginCred_Room_SQL", SQL_query)
            Return Ds
        End Try

    End Function

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        Try


            Dim objSysConfig As New CSysConfig
            Me.pageTitle.InnerText = objSysConfig.GetConfig("HotelName")
            serverip = objSysConfig.GetConfig("BillServer_IP")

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

                                login(userCrdential)
                                Exit Sub
                            Else
                                ObjElog.write2LogFile(Userid, Now() & " -- DB Credentials empty")
                            End If
                        End If
                    ElseIf CheckRTAvilOrNot_MAC_SQL_Room(MAC) Then          ' ------------- Check RT avil or not for Room





                        Dim Ds As DataSet
                        Dim Userid, Pwd As String

                        Ds = FetchLoginCred_Room_SQL(MAC)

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
                                ObjElog.write2LogFile(Userid, Now() & " -- MAC based Room Re Login -- MAC:" & MAC & " -- RoomNo:" & Userid & " -- Last Name:" & Pwd)

                                login(userCrdential)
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

                            login(userContext)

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

                            login(userContext)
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








        Dim objlog As LoggerService
        objlog = LoggerService.gtInstance

        Try
            Dim dd As New gp()

            Dim Obj_Guest As CentralGuestInfo = Nothing

            Dim mk As String = MAC

            mk = mk.Replace(":", "")

            Dim GuestList As New List(Of CentralGuestInfo)
            GuestList = dd.FetchProfileByMAC(mk)

            Obj_Guest = GuestList.Item(0)


            Try

                objlog.write2LogFile("Primary", "result" & Obj_Guest.Result)
            Catch ex As Exception

            End Try
            If Obj_Guest.Result = "SUCCESS" Then

                Dim cnt As Integer = 0

                While cnt < GuestList.Count




                    Try

                        Obj_Guest = GuestList.Item(cnt)

                        If gp.getGuestStatusLog10(Obj_Guest.FirstName, Obj_Guest.LastName, Obj_Guest.mobilenumber, Obj_Guest.ticnumber) <> 0 Then

                            Dim regcode As String = "0"


                            Try

                                regcode = gp.getGuestStatusLog100(Obj_Guest.FirstName, Obj_Guest.LastName, Obj_Guest.mobilenumber, Obj_Guest.ticnumber)
                            Catch ex As Exception

                            End Try

                            If regcode <> "0" Then
                                objlog.write2LogFile("apimacReg", "regcode=" & regcode & "firstname" & Obj_Guest.FirstName & "Last Name" & Obj_Guest.LastName)
                                Response.Redirect("guestdet1.aspx?encry=" & url & "&rg=" & regcode & "&ln=" & Obj_Guest.LastName & "&tt=" & Obj_Guest.Title & "&ht=" & Obj_Guest.Language)
                            End If


                        End If


                    Catch ex As Exception
                        objlog.write2LogFile("error", ex.Message)
                    End Try

                    cnt = cnt + 1
                End While


                Try
                    Obj_Guest = GuestList.Item(0)
                Catch ex As Exception

                End Try



                Response.Redirect("guestdet.aspx?encry=" & url & "&ln=" & Obj_Guest.LastName & "&tt=" & Obj_Guest.Title & "&ht=" & Obj_Guest.Language & "&fn=" & Obj_Guest.FirstName)






            End If

        Catch ex As Exception

        End Try

    End Sub

    Private Sub login1(ByRef userCrdential As UserContext)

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



    Private Sub btnlogin_Click(sender As Object, e As System.EventArgs) Handles btnlogin.Click
        Dim pp As Integer = 0
        Dim name As String = ""

        Dim TempErrCode As String = ""
        Dim TempErrMsg As String = ""
        Dim ObjElog As LoggerService
        Dim gid As String

        Try
            Dim room As Long = txtRoomNo.Text.Trim()

            'If room = 110 Then

            '    Dim err As String = ""
            '    err = "Roomno:PMROOM"
            '    Try
            '        lblErrorMsg.Text = "Dear Guest, Access Denied, Kindly dial 6 for WelcomAssistance. "

            '        Dim msg As String = " PM Room Number access denied."
            '        Try
            '            Dim objDBase As DbaseService
            '            objDBase = DbaseService.getInstance

            '            Dim SQL_query1 As String = ""
            '            SQL_query1 = "INSERT INTO GeneralLoginFails	(FailRoomNo, FailGuestName, FailMAC, FailUserType, FailRemarks,FailMsg,FailTime,FailAccessType) VALUES ('" & txtRoomNo.Text.Trim() & "', '" & Replace(txtAccCode.Text.Trim(), "'", "''") & "', '" & MAC & "', 0, '" & msg & "', '" & msg & "','" & Now() & "', '" & 0 & "') "
            '            objDBase.insertUpdateDelete(SQL_query1)
            '        Catch ex As Exception
            '            ObjElog = LoggerService.gtInstance
            '            ObjElog.write2LogFile("err", ex.Message)

            '        End Try




            '        Return
            '    Catch ex As Exception

            '    End Try



            'End If
        Catch ex As Exception

        End Try


        If txtRoomNo.Text <> "" And txtAccCode.Text <> "" Then


            Dim commonFun As PMSCommonFun
            commonFun = PMSCommonFun.getInstance()

            If commonFun.ValidateLastName(UCase(txtAccCode.Text)) = False Then
                TempErrCode = "14"
                TempErrMsg = "Dear Guest, Please enter álphabets in last name"

            End If


            Try
                If getname(txtRoomNo.Text.Trim(), txtAccCode.Text.Trim()) = "-1" Then


                    Dim err As String = ""

                    If getname1(txtRoomNo.Text.Trim()) = "-1" Then
                        err = "Roomno:NA"
                    Else
                        err = "Roomno:" & txtRoomNo.Text.Trim()

                    End If





                    Try
                        lblErrorMsg.Text = "Dear Guest, please enter your valid Room Number and First or Last Name, Kindly dial 6 for WelcomAssistance. "

                        Dim msg As String = "Dear Guest, Please enter valid Room Number and GuestName."
                        Try
                            Dim objDBase As DbaseService
                            objDBase = DbaseService.getInstance

                            Dim SQL_query As String = ""
                            SQL_query = "INSERT INTO GeneralLoginFails	(FailRoomNo, FailGuestName, FailMAC, FailUserType, FailRemarks,FailMsg,FailTime,FailAccessType) VALUES ('" & txtRoomNo.Text.Trim() & "', '" & Replace(txtAccCode.Text.Trim(), "'", "''") & "', '" & MAC & "', 0, '" & err & "', '" & msg & "','" & Now() & "', '" & 0 & "') "
                            objDBase.insertUpdateDelete(SQL_query)

                            SQL_query = "INSERT INTO LoginFails	(FailUserId, FailPassword, FailMAC, FailUserType, FailRemarks,FailTime) VALUES ('" & txtRoomNo.Text.Trim() & "', '" & Replace(txtAccCode.Text.Trim(), "'", "''") & "', '" & MAC & "', 0, '" & err & msg & "','" & Now() & "') "
                            objDBase.insertUpdateDelete(SQL_query)

                        Catch ex As Exception
                            ObjElog = LoggerService.gtInstance
                            ObjElog.write2LogFile("err", ex.Message)

                        End Try




                        Return
                    Catch ex As Exception

                    End Try


                Else


                    Try

                        If chk2.Checked = True Then





                            pp = 1
                            spp = 1
                            '  dd.CreateProfile(guestname1, firname, lang, title, MAC, a6, a8, vip, a9, regcode, a5, roomNo)


                        End If
                    Catch ex As Exception

                    End Try








                    gid = getname(txtRoomNo.Text.Trim(), txtAccCode.Text.Trim())

                    name = getLname(txtRoomNo.Text.Trim(), txtAccCode.Text.Trim())



                    Try
                        room_No = txtRoomNo.Text.Trim()
                        last_name = getLname(txtRoomNo.Text.Trim(), txtAccCode.Text.Trim())

                        If room_No <> "" And last_Name <> "" Then

                            Dim objSysConfig As New CSysConfig

                            Try
                                planId = objSysConfig.GetConfig("FreePlanId")
                            Catch ex As Exception

                            End Try

                            If planId = 0 Then
                                planId = 150
                            End If



                            Dim count As String
                            ObjElog = LoggerService.gtInstance

                            'If room_No = 101 Or room_No = 109 Or room_No = 208 Then
                            '    planId = 50
                            'End If





                            ObjElog = LoggerService.gtInstance
                            ObjElog.write2LogFile(room_No, Now() & " --  Entered Room Number as : " & room_No & " -- Entered Last Name as : " & last_Name & vbCrLf)
                            ObjElog.write2LogFile(room_No, Now() & "Device count : " & count & " -- Plan : " & planId & " -- mac : " & MAC & vbCrLf)
                            '  ObjElog.write2LogFile(room_No, Now() & " -- pmsname : " & PMSName & " -- PMSVersion : " & PMSVersion & "os" & OS & vbCrLf)


                            Dim userCrdential As New UserContext(room_No.Trim, last_Name, "", planId, PMSName, PMSVersion, MAC, OS)
                            userCrdential.item("usertype") = EUSERTYPE.ROOM
                            userCrdential.item("devicetype") = commonFun.FindDeviceType(Request.ServerVariables("HTTP_USER_AGENT"))
                            userCrdential.item("device") = "1"
                            userCrdential.item("gatewayip") = GatewayIP
                            userCrdential.item("pid") = planId

                            Try
                                If spp = "1" Then
                                    Dim room As String = ""
                                    Dim regcode As String = ""
                                    Dim guestname1 As String = ""
                                    Dim firname As String = ""



                                    regcode = gp.getregcode(room_No, last_name)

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


                                    Dim dd As New gp()
                                    dd.CreateProfile(guestname1, firname, lang, title, MAC, a6, a8, vip, a9, regcode, a5, room_No)
                                End If
                            Catch ex As Exception

                            End Try


                            'Try

                            '    Dim objDBase As DbaseService
                            '    objDBase = DbaseService.getInstance
                            '    Dim sq As String = "Select billid from bill where  billtype=0 and BillGrCId = " & gid
                            '    Dim ds As DataSet
                            '    ds = objDBase.DsWithoutUpdate(sq)

                            '    If ds.Tables(0).Rows.Count = 0 Then

                            '        Dim billdate As DateTime = Now
                            '        Dim sql_query As String
                            '        sql_query = "INSERT INTO Bill (BillGrCId, BillPlanId, BillAmount, BillType, BillTime, BillMAC, BillPostedAmount, BillVlanId, BilltmpNoofDays) VALUES (" & gid & ", " & planId & ", " & 0 & ", " & 0 & ", '" & billdate & "', '" & MAC & "', " & 0 & ", '" & 0 & "', " & 1 & ")"

                            '        objDBase.insertUpdateDelete(sql_query)




                            '    End If
                            '    Dim sql_query1 As String
                            '    sql_query1 = "Select max(billid) from bill where BillGrCId = " & gid
                            '    Dim ds1 As DataSet

                            '    ds1 = objDBase.DsWithoutUpdate(sql_query1)
                            '    Dim billid As String = ds1.Tables(0).Rows(0)(0)
                            '    Dim s1 As String
                            '    Dim ReqURL As String = "google"
                            '    Dim logintime As DateTime = Now
                            '    Dim exptime As DateTime
                            '    exptime = logintime.AddDays(3)

                            '    s1 = "INSERT INTO LogDetails	(LoginBillId, LoginMAC, LoginURL, LoginPlanTime, LoginTime, LoginExpTime, LoginAccessGranted, LoginAccessType, LoginType) VALUES (" & billid & ", '" & MAC & "', '" & ReqURL & "', '" & 86400 & "','" & logintime & "','" & exptime & "', " & 1 & "," & 0 & ", " & 0 & " ) "
                            '    objDBase.insertUpdateDelete(s1)



                            'Catch ex As Exception

                            'End Try






                            login(userCrdential)


                            '  Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=" & TempErrCode)
                        Else


                        End If


                    Catch ex As Exception

                    End Try




                    ' Response.Redirect("Mifilogin1.aspx?encry=" & url & "&ln=" & name & "&rm=" & txtRoomNo.Text.Trim() & "&pp=" & pp)

                End If

            Catch ex As Exception

            End Try

        End If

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

    Public Function getname(ByVal roomno As String, ByVal name As String) As String
        Try
            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            Dim obj As LoggerService
            obj = LoggerService.gtInstance

            Try
                Dim k As String = "update guest   set Guestname=guestfirstname where    guestname=''   and gueststatus='A'"
                objDBase.insertUpdateDelete(k)
            Catch ex As Exception

            End Try



            Dim str As String = "select guestname from guest where guestroomno ='" & roomno & "'    and gueststatus='A'  and ( guestname='" & name.Replace("'", "''") & "' or guestfirstname like '" & name.Replace("'", "''") & "%'  or guestfirstname like '%" & name.Replace("'", "''") & "'  or GuestFirstName+guestname = '" & name.Replace("'", "''") & "' )"
            Dim ds As DataSet



            Try
                ds = objDBase.DsWithoutUpdate(str)
                obj.write2LogFile("namecount", "Returned guestname" & ds.Tables(0).Rows(0)(0) & "Roomno" & roomno)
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






    Public Function getname1(ByVal room As String) As String
        Try
            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            Dim obj As LoggerService
            obj = LoggerService.gtInstance




            Dim str As String = "select guestroomno from guest where guestroomno='" & room & "'"
            Dim ds As DataSet



            Try
                ds = objDBase.DsWithoutUpdate(str)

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

    Public Function getLname(ByVal roomno As String, ByVal name As String) As String
        Try
            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            Dim obj As LoggerService
            obj = LoggerService.gtInstance





            Dim str As String = "select guestname from guest where guestroomno ='" & roomno & "'    and gueststatus='A'  and ( guestname='" & name.Replace("'", "''") & "' or guestfirstname like '" & name.Replace("'", "''") & "%'  or guestfirstname like '%" & name.Replace("'", "''") & "'  or GuestFirstName+guestname = '" & name.Replace("'", "''") & "' )"
            Dim ds As DataSet



            Try
                ds = objDBase.DsWithoutUpdate(str)
                obj.write2LogFile("namecount", "Returned guestname" & ds.Tables(0).Rows(0)(0) & "Roomno" & roomno)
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





    'Public Function Maccount(ByVal guestname As String, ByVal roomno As String, ByVal mac As String) As Integer

    '    mac = mac.Replace(":", "")

    '    Dim ind As Integer = 0
    '    Dim objDbase As DbaseService
    '    Dim objlog As LoggerService
    '    objlog = LoggerService.gtInstance
    '    Dim ds As DataSet
    '    Try
    '        objDbase = DbaseService.getInstance
    '    Catch ex As Exception

    '    End Try

    '    Dim Ctime As DateTime
    '    Ctime = Now

    '    Try
    '        Dim sql_query As String = ""

    '        sql_query = "SELECT distinct LOGINMAC FROM ((LogDetails LEFT JOIN Bill ON LogDetails.LoginBillId = Bill.Billid) LEFT JOIN Guest ON Guest.Guestid = Bill.BillGrCId) " &
    '                         "WHERE (Bill.BillType = " & PMSBill.ROOM &
    '                                " and  Guest.gueststatus='A' AND  Guest.guestid='" & guestname.Replace("'", "''") & "' and   LOGINMAC <> '" & mac & "'  and loginmac not in (select BCMachineMAC from BCMachine) and LoginExpTime > '" & Ctime & "'  and Guest.GuestRoomNo = '" & roomno & "' ) "



    '        Try

    '            ds = objDbase.DsWithoutUpdate(sql_query)
    '            ind = ds.Tables(0).Rows.Count

    '        Catch ex As Exception

    '        End Try
    '    Catch ex As Exception

    '    End Try

    '    Try
    '        objlog.write2LogFile("maccount", "no of wireless mac=" & ind)
    '    Catch ex As Exception

    '    End Try

    '    Return ind


    'End Function




End Class