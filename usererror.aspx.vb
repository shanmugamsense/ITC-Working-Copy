Imports PMSPkgV1_0
Imports System.IO
Imports System.Threading


Public Class usererror
    Inherits System.Web.UI.Page

    Public url As String
    Public Errmessage As String
    Protected pageTitle As New HtmlGenericControl
    Dim ExtNo As String
    Dim UniqueLogid As String = ""
    Protected WithEvents btnBack As Global.System.Web.UI.WebControls.Button

    Public serverip As String
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Request.QueryString("ErrorCode") = "28" Then
            Button2.Visible = False
        End If
        Try

            'Put user code to initialize the page here
            Dim objSysConfig As New CSysConfig
            Dim commonFun As PMSCommonFun
            Dim finderror, ExtNo As String
            Me.pageTitle.InnerText = objSysConfig.GetConfig("HotelName")

            If Not IsPostBack Then


                serverip = objSysConfig.GetConfig("BillServer_IP")




                Dim ObjElog As LoggerService
                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile("LoginFlow", vbCrLf & Now() & " -- Landed Page: UserError Page" & vbCrLf _
                                            & "------------------------ Error MSg: " & Request.QueryString("msg") & vbCrLf _
                                            & "------------------------ Error Code: " & Request.QueryString("ErrorCode"))
            End If

            commonFun = PMSCommonFun.getInstance
            url = commonFun.BrowserQueryString(Request, 2)

            ExtNo = objSysConfig.GetConfig("HlpDskExt")


            Dim ErrorCode As String = "0"
            Dim ErrMsg As String = ""

            If Request.QueryString("ErrorCode") <> "" Then
                Dim ObjLog As LogInOutService
                ObjLog = LogInOutService.getInstance
                ErrMsg = ObjLog.GetErrorDesc(Request.QueryString("ErrorCode"))
                If ErrMsg <> "0" Then
                    msgPara.InnerText = ErrMsg
                Else
                    msgPara.InnerText = "Dear Guest, Internet not Activated Kindly dial 6 for WelcomAssistance."
                End If
            Else
                msgPara.InnerText = "Dear Guest, Internet not Activated Kindly dial 6 for WelcomAssistance."
            End If

            finderror = Request.QueryString("finderror")



        Catch ex As ThreadAbortException

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Ex-UserErrorPageLoad", ex)

        End Try

    End Sub

    Private Sub butBack2Login_Click(sender As Object, e As System.EventArgs) Handles Button2.Click

        Response.Redirect("mifilogin.aspx?" & url)


    End Sub
End Class