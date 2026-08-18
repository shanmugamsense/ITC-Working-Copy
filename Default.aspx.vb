Imports PMSPkgV1_0
Imports Microsense.Mobile
Public Class _Default
    Inherits System.Web.UI.Page

    Public url As String = ""
    Private User_agent As String


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Dim mac As String = Request.QueryString("client_mac")

        mac = mac.Replace(":", "")
        Dim commonFun As PMSCommonFun
        commonFun = PMSCommonFun.getInstance()
        Try
            Dim objSysConfig As New CSysConfig
            Dim CheckBCMachine As BCACCESS1
            Dim BCMachineURL As String = ""

            CheckBCMachine = New BCACCESS1(mac)
            If CheckBCMachine.isBCMachine Then

                If CheckBCMachine.isActiveBCMachine Then
                    commonFun = PMSCommonFun.getInstance()
                    url = commonFun.EncrptQueryString(Request)
                    Response.Redirect("Mifilogin4.aspx?encry=" & url)
                Else
                    Response.Redirect("UserError.aspx?encry=" & commonFun.EncrptQueryString(Request) & "&findurl=mifilogin&ErrorCode=31")
                End If



            End If


        Catch ex As Exception

        End Try




        '------------ START MObile APPS  -----------------


        Dim ErrorMsg As String = Request.QueryString("error")
        If ErrorMsg <> "" Then


            ObjElog.write2LogFile("LoginFlow", vbCrLf & Now() & " -- Error Msg: " & ErrorMsg & vbCrLf _
                                  & "------------------------ MAC:" & Request.QueryString("client_mac"))
            Response.Redirect("UserError.aspx?" & url & "&findurl=couponlogin&ErrorCode=10")
        End If

        commonFun = PMSCommonFun.getInstance()
        url = commonFun.EncrptQueryString(Request)

        Try

            ObjElog = LoggerService.gtInstance
            Dim url1 As String = commonFun.BrowserQueryString(Request)
            ObjElog.write2LogFile("myurl", "default.aspx?" & url1)
        Catch ex As Exception

        End Try






        Try
            Dim browserprops As HttpBrowserCapabilities = Request.Browser
            Dim browsername As String = browserprops.Browser
            Dim version As String = browserprops.Version
            Dim platform As String = browserprops.Platform
            Dim cookiesupport As Boolean = browserprops.Cookies
            Dim userAgent As String = Request.ServerVariables("HTTP_USER_AGENT")

            If String.IsNullOrEmpty(userAgent) Then
                userAgent = ""
            End If

            ObjElog.write2LogFile("HTTP_USER_AGENT", userAgent)

            Dim mobile As Boolean = MobileManager.IsMobileDevice(userAgent)

            Dim SQL_QUERY As String = ""


            Try
                If mobile = True Then
                    Dim brand As String = MobileManager.MobileDeviceType
                    SQL_QUERY = MobileManager.GetMobileSQL(mac, browsername, version, platform, cookiesupport, brand)
                Else
                    SQL_QUERY = MobileManager.GetLaptopSQL(mac, browsername, version, platform, cookiesupport)
                End If
            Catch ex As Exception

            End Try







            Try
                Dim objDBase As DbaseService
                objDBase = DbaseService.getInstance
                objDBase.insertUpdateDelete(SQL_QUERY)
            Catch ex As Exception

            End Try

            If block(Request.QueryString("client_mac")) = 1 Then
                Response.Redirect("UserError.aspx?encry=" & url & "&findurl=mifilogin&ErrorCode=28")

            End If


            '--------------------------------------------------------------------------------------------------------

            Dim objSysConfig As New CSysConfig


            Response.Redirect("Mifilogin.aspx?encry=" & url)



        Catch ex As Exception

        End Try





    End Sub


    Public Function block(ByVal mac As String) As Integer
        Try
            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            Dim obj As LoggerService
            obj = LoggerService.gtInstance

            mac = mac.Replace(":", "")


            Dim str As String = "select * from blockmac where blockmac='" & mac & "' and isblocked=1"
            Dim ds As DataSet



            Try
                ds = objDBase.DsWithoutUpdate(str)
                '  obj.write2LogFile("namecount", "Returned guestname" & ds.Tables(0).Rows(0)(0) & "Roomno" & roomno)
            Catch ex As Exception

            End Try

            Try
                If ds.Tables(0).Rows.Count >= 1 Then

                    Return 1


                Else





                    Return 0

                End If
            Catch ex As Exception

            End Try



        Catch ex As Exception

        End Try


    End Function






End Class