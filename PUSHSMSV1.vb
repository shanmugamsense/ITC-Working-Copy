Imports System.Net
Imports System.IO
Imports System.Net.Cache
Imports MsgQueueV3
Imports System.Xml
Imports System.Text.RegularExpressions

Public Class PUSHSMSV1
    Private Shared gtPushSMSServiceinst As PUSHSMSV1
    Sub New()

    End Sub
    Public Shared Function getInstance() As PUSHSMSV1
        If gtPushSMSServiceinst Is Nothing Then gtPushSMSServiceinst = New PUSHSMSV1
        Return gtPushSMSServiceinst
    End Function

    Private Function SendSMSToMobile(ByVal MobileNo As String, ByVal Password As String, ByVal Couponid As String, Optional ByVal IsAPP As String = "NA") As String

        Dim SendSMSURL As String = ""
        Dim Result As String

        Dim objLogInOut As LogInOutService
        Dim ObjElog As LoggerService
        Dim objSysConfig As New CSysConfig
        Dim SMSSendTime As Date = Now()

        Try


            Dim SMSContent As String = Trim(objSysConfig.GetConfig("SMSContent"))
            Dim SMSEasyContent As String = Trim(objSysConfig.GetConfig("SMSEasyContent"))
            Dim SMSIPAddr As String = Trim(objSysConfig.GetConfig("SMSIP"))
            Dim SMSUsrName As String = Trim(objSysConfig.GetConfig("SMSUserName"))
            Dim SMSPwd As String = Trim(objSysConfig.GetConfig("SMSPassword"))
            Dim SMSSend As String = Trim(objSysConfig.GetConfig("SMSSend"))
            Dim IsEnableOTPURL As String = Trim(objSysConfig.GetConfig("IsEnableOTPURL"))
            Dim LoginOTPURL As String = Trim(objSysConfig.GetConfig("LoginOTPURL"))

            Dim IsEnableAdvt As String = Trim(objSysConfig.GetConfig("IsEnableAdvt"))
            Dim SMSAdvtContent As String = Trim(objSysConfig.GetConfig("SMSAdvtContent"))

            Dim IsEnableBitly As String = Trim(objSysConfig.GetConfig("IsEnableBitly"))

            '---------- START Populate the SendTime in "SMSResponse" Table -----------
            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSSendTime(MobileNo, Password, SMSSendTime, Couponid)
            '---------- END Populate the SendTime in "SMSResponse" Table -------------

            ' SendSMSURL = "http://103.250.30.5/SendSMS/sendmsg.php?uname=TataOpti&pass=N%28B%29p$C8&send=12345&dest=91" & MobileNo & "&msg=" & SMSContent & Password
            'SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=91" & MobileNo & "&msg=" & SMSContent & Password



            If UCase(IsEnableOTPURL) = "YES" Then

                Dim T_Url, T_Mob, T_Pwd As String
                Dim OTPURL As String

                Dim BitlyStatus As String = ""
                Dim BitlyShortURL As String = ""

                If UCase(IsEnableBitly) = "YES" Then

                    T_Url = "a=" & MobileNo & "$" & Password

                    OTPURL = LoginOTPURL & "?" & T_Url

                    Bitly_ShortenURL(OTPURL, BitlyStatus, BitlyShortURL)

                    If BitlyStatus <> "OK" Then
                        ObjElog = LoggerService.gtInstance
                        ObjElog.write2LogFile(MobileNo, Now() & " --- Bitly is not working, ErrorMsg :" & BitlyStatus & vbCrLf)

                        BitlyShortURL = ""
                    End If

                Else
                    Dim commonFun As PMSCommonFun
                    commonFun = PMSCommonFun.getInstance

                    T_Mob = commonFun.EncrptString(MobileNo)
                    T_Pwd = commonFun.EncrptString(Password)

                    'T_Url = T_Mob & "$" & T_Pwd
                    'T_Url = T_Mob & "%24" & T_Pwd
                    T_Url = "a%3D" & T_Mob & "%26b%3D" & T_Pwd

                    OTPURL = LoginOTPURL & "?" & T_Url
                End If


                If IsAPP = "APPSMS" Or IsAPP = "PAYSMS" Then
                    SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password
                Else
                    If UCase(IsEnableBitly) = "YES" Then
                        SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " ." & BitlyShortURL & " " & SMSAdvtContent

                    ElseIf UCase(IsEnableAdvt) = "YES" Then
                        SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " ." & SMSAdvtContent
                    Else
                        SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " ." & SMSEasyContent & " " & OTPURL
                    End If

                End If

            Else
                If UCase(IsEnableAdvt) = "YES" Then
                    SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " " & SMSAdvtContent
                Else
                    SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password
                End If
            End If


            Dim IsEnableSMSLog As String = objSysConfig.GetConfig("IsEnableSMSLog")
            ObjElog = LoggerService.gtInstance
            If UCase(IsEnableSMSLog) = "YES" Then
                ObjElog.write2LogFile(MobileNo, Now() & " --- URL: " & SendSMSURL & vbCrLf)
            End If


            Dim httpReq As HttpWebRequest = DirectCast(WebRequest.Create(SendSMSURL), HttpWebRequest)
            httpReq.CachePolicy = New HttpRequestCachePolicy(HttpRequestCacheLevel.NoCacheNoStore)
            httpReq.KeepAlive = False
            httpReq.Timeout = 20 * 1000
            Dim httpRes As HttpWebResponse = DirectCast(httpReq.GetResponse(), HttpWebResponse)
            Dim responseFromServer As String

            If httpRes.StatusCode = HttpStatusCode.OK Then
                Dim dataStream As Stream = httpRes.GetResponseStream()
                Dim reader As New StreamReader(dataStream)
                responseFromServer = reader.ReadToEnd()
                reader.Close()


                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: SUCCESS -- SMSResponse: " & responseFromServer & vbCrLf)


                If IsNumeric(responseFromServer) Then
                    Result = "SUCCESS"

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse(MobileNo, Password, responseFromServer, 1, SMSSendTime)
                Else
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- " & responseFromServer & vbCrLf)

                    Result = "SMS_ERROR_" & responseFromServer

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse(MobileNo, Password, responseFromServer, 2, SMSSendTime)
                End If



                'If (responseFromServer.IndexOf("No credit left in account") <> -1) Then
                '    ObjElog = LoggerService.gtInstance
                '    ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE" & vbCrLf)

                '    'Result = "SMS_GATEWAY_ERROR"
                '    Result = "SMS_ERROR_NOCREDIT"

                '    objLogInOut = LogInOutService.getInstance
                '    objLogInOut.UpdateSMSResponse(MobileNo, Password, responseFromServer, 2, SMSSendTime)
                'Else
                '    Result = "SUCCESS"

                '    objLogInOut = LogInOutService.getInstance
                '    objLogInOut.UpdateSMSResponse(MobileNo, Password, responseFromServer, 1, SMSSendTime)
                'End If

            Else
                'Result = "SMS_SEND_ERROR"
                Result = "SMS_GWERR_" & httpRes.StatusCode.ToString

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- ErrorCode: " & httpRes.StatusCode.ToString & vbCrLf)

                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse(MobileNo, Password, responseFromServer, 2, SMSSendTime)
            End If


        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSResponse(MobileNo, Password, EX.Message.ToString(), 2, SMSSendTime)

            'Result = "SMS_SEND_ERROR"
            Result = "SMS_EX_" & EX.Message.ToString()
        End Try

        Return Result

    End Function

    Private Function SendSMSToMobile_Fortune(ByVal MobileNo As String, ByVal Password As String, ByVal Couponid As String, Optional ByVal IsAPP As String = "NA") As String

        Dim SendSMSURL As String = ""
        Dim Result As String

        Dim objLogInOut As LogInOutService
        Dim ObjElog As LoggerService
        Dim objSysConfig As New CSysConfig
        Dim SMSSendTime As Date = Now()

        Try


            Dim SMSContent As String = Trim(objSysConfig.GetConfig("SMSContent"))
            Dim SMSIPAddr As String = Trim(objSysConfig.GetConfig("SMSIP"))
            Dim SMSUsrName As String = Trim(objSysConfig.GetConfig("SMSUserName"))
            Dim SMSPwd As String = Trim(objSysConfig.GetConfig("SMSPassword"))
            Dim SMSSend As String = Trim(objSysConfig.GetConfig("SMSSend"))

            '---------- START Populate the SendTime in "SMSResponse" Table -----------
            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSSendTime(MobileNo, Password, SMSSendTime, Couponid)
            '---------- END Populate the SendTime in "SMSResponse" Table -------------

            'SendSMSURL = "http://sms.fortunemicrosystem.com/sendsmsv2.asp?user=username&password=mypassword&sender=Internet&text=This+is+a+sample+sms&PhoneNumber=919822012345&track=1"
            SendSMSURL = "http://" & SMSIPAddr & "?user=" & SMSUsrName & "&password=" & SMSPwd & "&sender=" & SMSSend & "&text=" & SMSContent & Password & "&PhoneNumber=" & MobileNo & "&track=1"

            ' SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password


            Dim IsEnableSMSLog As String = objSysConfig.GetConfig("IsEnableSMSLog")
            ObjElog = LoggerService.gtInstance
            If UCase(IsEnableSMSLog) = "YES" Then
                ObjElog.write2LogFile(MobileNo, Now() & " --- URL: " & SendSMSURL & vbCrLf)
            End If


            Dim httpReq As HttpWebRequest = DirectCast(WebRequest.Create(SendSMSURL), HttpWebRequest)
            httpReq.CachePolicy = New HttpRequestCachePolicy(HttpRequestCacheLevel.NoCacheNoStore)
            httpReq.KeepAlive = False
            httpReq.Timeout = 20 * 1000
            Dim httpRes As HttpWebResponse = DirectCast(httpReq.GetResponse(), HttpWebResponse)
            Dim responseFromServer As String
            ' Dim Resp_MsgId As String

            If httpRes.StatusCode = HttpStatusCode.OK Then
                Dim dataStream As Stream = httpRes.GetResponseStream()
                Dim reader As New StreamReader(dataStream)
                responseFromServer = reader.ReadToEnd()
                reader.Close()


                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: SUCCESS -- SMSResponse: " & responseFromServer & vbCrLf)


                If responseFromServer.Contains("Message Submitted") Then
                    'Dim MsgSPos As Integer = InStr(responseFromServer, "MsgId")
                    'Resp_MsgId = Mid(responseFromServer, MsgSPos)

                    Result = "SUCCESS"

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse(MobileNo, Password, responseFromServer, 1, SMSSendTime)
                Else

                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- " & responseFromServer & vbCrLf)

                    If responseFromServer <> "" Or responseFromServer <> Nothing Then
                        responseFromServer = Mid(responseFromServer, 1, 100)
                    End If

                    Result = "SMS_ERROR_" & responseFromServer

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse(MobileNo, Password, responseFromServer, 2, SMSSendTime)
                End If



            Else
                'Result = "SMS_SEND_ERROR"
                Result = "SMS_GWERR_" & httpRes.StatusCode.ToString

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- ErrorCode: " & httpRes.StatusCode.ToString & vbCrLf)

                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse(MobileNo, Password, responseFromServer, 2, SMSSendTime)
            End If


        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSResponse(MobileNo, Password, EX.Message.ToString(), 2, SMSSendTime)

            'Result = "SMS_SEND_ERROR"
            Result = "SMS_EX_" & EX.Message.ToString()
        End Try

        Return Result

    End Function

    Private Function SendSMSToMobile_ValueFirst(ByVal MobileNo As String, ByVal Password As String, ByVal Couponid As String, Optional ByVal IsAPP As String = "NA") As String

        Dim SendSMSURL As String = ""
        Dim Result As String

        Dim objLogInOut As LogInOutService
        Dim ObjElog As LoggerService
        Dim objSysConfig As New CSysConfig
        Dim SMSSendTime As Date = Now()

        Try


            Dim SMSContent As String = Trim(objSysConfig.GetConfig("SMSContent"))
            ' Dim SMSEasyContent As String = Trim(objSysConfig.GetConfig("SMSEasyContent"))
            Dim SMSIPAddr As String = Trim(objSysConfig.GetConfig("SMSIP"))
            Dim SMSUsrName As String = Trim(objSysConfig.GetConfig("SMSUserName"))
            Dim SMSPwd As String = Trim(objSysConfig.GetConfig("SMSPassword"))
            Dim SMSSend As String = Trim(objSysConfig.GetConfig("SMSSend"))
            ' Dim IsEnableOTPURL As String = Trim(objSysConfig.GetConfig("IsEnableOTPURL"))
            Dim GSMID As String = Trim(objSysConfig.GetConfig("GSMID"))

            '---------- START Populate the SendTime in "SMSResponse" Table -----------
            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSSendTime(MobileNo, Password, SMSSendTime, Couponid)
            '---------- END Populate the SendTime in "SMSResponse" Table -------------

            SendSMSURL = "http://" & SMSIPAddr

            Dim RequestURL As String
            RequestURL = SendSMSURL.Trim() & "?data=<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
            RequestURL = RequestURL & "<!DOCTYPE MESSAGE SYSTEM ""http://127.0.0.1/psms/dtd/message.dtd"" >"
            RequestURL = RequestURL & "<MESSAGE>"
            RequestURL = RequestURL & "<USER USERNAME=""" & SMSUsrName & """ PASSWORD=""" & SMSPwd & """/>"
            RequestURL = RequestURL & "<SMS UDH=""0"" CODING=""1"" TEXT=""" & SMSContent & " " & Password & ". Thank you." & """ PROPERTY="""" ID=""1"" DLR=""1"" VALIDITY=""0"">"
            RequestURL = RequestURL & "<ADDRESS FROM=""" & GSMID & """ TO=""" & MobileNo & """ SEQ=""10"" />"
            RequestURL = RequestURL & "</SMS></MESSAGE>"
            RequestURL = RequestURL & "&action=send"


            Dim IsEnableSMSLog As String = objSysConfig.GetConfig("IsEnableSMSLog")
            ObjElog = LoggerService.gtInstance
            If UCase(IsEnableSMSLog) = "YES" Then
                ObjElog.write2LogFile(MobileNo, Now() & " --- URL: " & RequestURL & vbCrLf)
            End If
            Dim T_SMSResp, T_SMSStatus As String

            Dim httpReq As HttpWebRequest = DirectCast(WebRequest.Create(RequestURL), HttpWebRequest)
            httpReq.CachePolicy = New HttpRequestCachePolicy(HttpRequestCacheLevel.NoCacheNoStore)
            httpReq.KeepAlive = False
            httpReq.Timeout = 20 * 1000
            Dim httpRes As HttpWebResponse = DirectCast(httpReq.GetResponse(), HttpWebResponse)
            Dim responseFromServer As String

            If httpRes.StatusCode = HttpStatusCode.OK Then
                Dim dataStream As Stream = httpRes.GetResponseStream()
                Dim reader As New StreamReader(dataStream)
                responseFromServer = reader.ReadToEnd()
                reader.Close()

              
                SMSresParser(responseFromServer, T_SMSResp, T_SMSStatus)

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Response: " & T_SMSResp & vbCrLf _
                                    & " ------------------------ SMS STATUS :" & T_SMSStatus)


                If T_SMSStatus = "SUCCESS" Then
                    Result = "SUCCESS"

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse(MobileNo, Password, T_SMSResp, 1, SMSSendTime)
                Else
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- " & responseFromServer & vbCrLf)

                    Result = T_SMSStatus

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse(MobileNo, Password, T_SMSResp, 2, SMSSendTime)
                End If




            Else
                'Result = "SMS_SEND_ERROR"
                Result = "SMS_GWERR_" & httpRes.StatusCode.ToString

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- ErrorCode: " & httpRes.StatusCode.ToString & vbCrLf)

                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse(MobileNo, Password, Result, 2, SMSSendTime)
            End If


        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSResponse(MobileNo, Password, EX.Message.ToString(), 2, SMSSendTime)

            'Result = "SMS_SEND_ERROR"
            Result = "SMS_EX_" & EX.Message.ToString()
        End Try

        Return Result

    End Function

    Private Function SendSMSToMobile_ValueFirst_MySql(ByVal MobileNo As String, ByVal Password As String, ByVal Couponid As String, Optional ByVal IsAPP As String = "NA") As String

        Dim SendSMSURL As String = ""
        Dim Result As String

        Dim objLogInOut As LogInOutService
        Dim ObjElog As LoggerService
        Dim objSysConfig As New CSysConfig
        Dim SMSSendTime As Date = Now()

        Dim T_SMSSendTime As String = ""
        T_SMSSendTime = Format(SMSSendTime, "yyyy-MM-dd HH:mm:ss")

        Try


            Dim SMSContent As String = Trim(objSysConfig.GetConfig("SMSContent"))
            ' Dim SMSEasyContent As String = Trim(objSysConfig.GetConfig("SMSEasyContent"))
            Dim SMSIPAddr As String = Trim(objSysConfig.GetConfig("SMSIP"))
            Dim SMSUsrName As String = Trim(objSysConfig.GetConfig("SMSUserName"))
            Dim SMSPwd As String = Trim(objSysConfig.GetConfig("SMSPassword"))
            Dim SMSSend As String = Trim(objSysConfig.GetConfig("SMSSend"))
            ' Dim IsEnableOTPURL As String = Trim(objSysConfig.GetConfig("IsEnableOTPURL"))
            Dim GSMID As String = Trim(objSysConfig.GetConfig("GSMID"))

            '---------- START Populate the SendTime in "SMSResponse" Table -----------
            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSSendTime(MobileNo, Password, T_SMSSendTime, Couponid)
            '---------- END Populate the SendTime in "SMSResponse" Table -------------

            SendSMSURL = "http://" & SMSIPAddr

            Dim RequestURL As String
            RequestURL = SendSMSURL.Trim() & "?data=<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
            RequestURL = RequestURL & "<!DOCTYPE MESSAGE SYSTEM ""http://127.0.0.1/psms/dtd/message.dtd"" >"
            RequestURL = RequestURL & "<MESSAGE>"
            RequestURL = RequestURL & "<USER USERNAME=""" & SMSUsrName & """ PASSWORD=""" & SMSPwd & """/>"
            RequestURL = RequestURL & "<SMS UDH=""0"" CODING=""1"" TEXT=""" & SMSContent & " " & Password & ". Thank you." & """ PROPERTY="""" ID=""1"" DLR=""1"" VALIDITY=""0"">"
            RequestURL = RequestURL & "<ADDRESS FROM=""" & GSMID & """ TO=""" & MobileNo & """ SEQ=""10"" />"
            RequestURL = RequestURL & "</SMS></MESSAGE>"
            RequestURL = RequestURL & "&action=send"


            Dim IsEnableSMSLog As String = objSysConfig.GetConfig("IsEnableSMSLog")
            ObjElog = LoggerService.gtInstance
            If UCase(IsEnableSMSLog) = "YES" Then
                ObjElog.write2LogFile(MobileNo, Now() & " --- URL: " & RequestURL & vbCrLf)
            End If
            Dim T_SMSResp, T_SMSStatus As String

            Dim httpReq As HttpWebRequest = DirectCast(WebRequest.Create(RequestURL), HttpWebRequest)
            httpReq.CachePolicy = New HttpRequestCachePolicy(HttpRequestCacheLevel.NoCacheNoStore)
            httpReq.KeepAlive = False
            httpReq.Timeout = 20 * 1000
            Dim httpRes As HttpWebResponse = DirectCast(httpReq.GetResponse(), HttpWebResponse)
            Dim responseFromServer As String

            If httpRes.StatusCode = HttpStatusCode.OK Then
                Dim dataStream As Stream = httpRes.GetResponseStream()
                Dim reader As New StreamReader(dataStream)
                responseFromServer = reader.ReadToEnd()
                reader.Close()


                SMSresParser(responseFromServer, T_SMSResp, T_SMSStatus)

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Response: " & T_SMSResp & vbCrLf _
                                    & " ------------------------ SMS STATUS :" & T_SMSStatus)


                If T_SMSStatus = "SUCCESS" Then
                    Result = "SUCCESS"

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse(MobileNo, Password, T_SMSResp, 1, T_SMSSendTime)
                Else
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- " & responseFromServer & vbCrLf)

                    Result = T_SMSStatus

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse(MobileNo, Password, T_SMSResp, 2, T_SMSSendTime)
                End If




            Else
                'Result = "SMS_SEND_ERROR"
                Result = "SMS_GWERR_" & httpRes.StatusCode.ToString

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- ErrorCode: " & httpRes.StatusCode.ToString & vbCrLf)

                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse(MobileNo, Password, Result, 2, T_SMSSendTime)
            End If


        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSResponse(MobileNo, Password, EX.Message.ToString(), 2, T_SMSSendTime)

            'Result = "SMS_SEND_ERROR"
            Result = "SMS_EX_" & EX.Message.ToString()
        End Try

        Return Result

    End Function

    Private Function SMSresParser(ByVal smsresp As String, ByRef SMSResponse As String, ByRef SMSStatus As String) As String

        Dim smsres As New XmlDocument

        If IsNothing(smsres) Then

            ' Return "ERROR_NORESPONSE"
            SMSStatus = "ERROR_NORESPONSE"
            Exit Function
        Else

            smsres.LoadXml(smsresp)
        End If

        Dim GUID, errCode As String
        errCode = "" : GUID = ""

        Dim _element As XmlElement
        _element = smsres.SelectSingleNode("/MESSAGEACK/GUID")
        If Not IsNothing(_element) Then
            GUID = _element.GetAttribute("GUID")
        End If

        _element = smsres.SelectSingleNode("/MESSAGEACK/GUID/ERROR")
        If Not IsNothing(_element) Then
            errCode = _element.GetAttribute("CODE")
        End If

        _element = smsres.SelectSingleNode("/MESSAGEACK/Err")
        If Not IsNothing(_element) Then
            errCode = _element.GetAttribute("Code")
        End If


        If errCode <> "" Then
            '  Return "ERROR_" & errCode
            SMSResponse = "ERROR_" & errCode
            SMSStatus = "ERROR"
        Else
            SMSResponse = GUID
            SMSStatus = "SUCCESS"
            ' Return "SUCCESS"
        End If

    End Function

    Private Function SendSMSToMobile_MySql(ByVal MobileNo As String, ByVal Password As String, ByVal Couponid As String, Optional ByVal IsAPP As String = "NA") As String

        Dim SendSMSURL As String = ""
        Dim Result As String

        Dim objLogInOut As LogInOutService
        Dim ObjElog As LoggerService
        Dim objSysConfig As New CSysConfig
        Dim SMSSendTime As Date = Now()

        Dim T_SMSSendTime As String = ""
        T_SMSSendTime = Format(SMSSendTime, "yyyy-MM-dd HH:mm:ss")

        Try


            Dim SMSContent As String = Trim(objSysConfig.GetConfig("SMSContent"))
            Dim SMSEasyContent As String = Trim(objSysConfig.GetConfig("SMSEasyContent"))
            Dim SMSIPAddr As String = Trim(objSysConfig.GetConfig("SMSIP"))
            Dim SMSUsrName As String = Trim(objSysConfig.GetConfig("SMSUserName"))
            Dim SMSPwd As String = Trim(objSysConfig.GetConfig("SMSPassword"))
            Dim SMSSend As String = Trim(objSysConfig.GetConfig("SMSSend"))
            Dim IsEnableOTPURL As String = Trim(objSysConfig.GetConfig("IsEnableOTPURL"))
            Dim LoginOTPURL As String = Trim(objSysConfig.GetConfig("LoginOTPURL"))

            Dim IsEnableAdvt As String = Trim(objSysConfig.GetConfig("IsEnableAdvt"))
            Dim SMSAdvtContent As String = Trim(objSysConfig.GetConfig("SMSAdvtContent"))

            Dim IsEnableBitly As String = Trim(objSysConfig.GetConfig("IsEnableBitly"))

            '---------- START Populate the SendTime in "SMSResponse" Table -----------
            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSSendTime_MySql(MobileNo, Password, T_SMSSendTime, Couponid)
            '---------- END Populate the SendTime in "SMSResponse" Table -------------

            ' SendSMSURL = "http://103.250.30.5/SendSMS/sendmsg.php?uname=TataOpti&pass=N%28B%29p$C8&send=12345&dest=91" & MobileNo & "&msg=" & SMSContent & Password
            'SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=91" & MobileNo & "&msg=" & SMSContent & Password



            If UCase(IsEnableOTPURL) = "YES" Then

                Dim T_Url, T_Mob, T_Pwd As String
                Dim OTPURL As String

                Dim BitlyStatus As String = ""
                Dim BitlyShortURL As String = ""

                If UCase(IsEnableBitly) = "YES" Then

                    T_Url = "a=" & MobileNo & "$" & Password

                    OTPURL = LoginOTPURL & "?" & T_Url

                    Bitly_ShortenURL(OTPURL, BitlyStatus, BitlyShortURL)

                    If BitlyStatus <> "OK" Then
                        ObjElog = LoggerService.gtInstance
                        ObjElog.write2LogFile(MobileNo, Now() & " --- Bitly is not working, ErrorMsg :" & BitlyStatus & vbCrLf)

                        BitlyShortURL = ""
                    End If

                Else
                    Dim commonFun As PMSCommonFun
                    commonFun = PMSCommonFun.getInstance

                    T_Mob = commonFun.EncrptString(MobileNo)
                    T_Pwd = commonFun.EncrptString(Password)

                    'T_Url = T_Mob & "$" & T_Pwd
                    'T_Url = T_Mob & "%24" & T_Pwd
                    T_Url = "a%3D" & T_Mob & "%26b%3D" & T_Pwd

                    OTPURL = LoginOTPURL & "?" & T_Url
                End If

                'If IsAPP = "APPSMS" Or IsAPP = "PAYSMS" Then
                '    SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password
                'Else
                '    '  SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " ." & SMSEasyContent & " " & OTPURL
                '    If UCase(IsEnableAdvt) = "YES" Then
                '        SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " ." & SMSEasyContent & " " & OTPURL & " " & SMSAdvtContent
                '    Else
                '        SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " ." & SMSEasyContent & " " & OTPURL
                '    End If
                'End If

                If IsAPP = "APPSMS" Or IsAPP = "PAYSMS" Then
                    SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password
                Else
                    If UCase(IsEnableBitly) = "YES" Then
                        SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " ." & BitlyShortURL & " " & SMSAdvtContent

                    ElseIf UCase(IsEnableAdvt) = "YES" Then
                        SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " ." & SMSAdvtContent
                    Else
                        SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " ." & SMSEasyContent & " " & OTPURL
                    End If

                End If

            Else
                '  SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password

                If UCase(IsEnableAdvt) = "YES" Then
                    SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password & " " & SMSAdvtContent
                Else
                    SendSMSURL = "http://" & SMSIPAddr & "/SendSMS/sendmsg.php?uname=" & SMSUsrName & "&pass=" & SMSPwd & "&send=" & SMSSend & "&dest=" & MobileNo & "&msg=" & SMSContent & Password
                End If
            End If


            Dim IsEnableSMSLog As String = objSysConfig.GetConfig("IsEnableSMSLog")
            ObjElog = LoggerService.gtInstance
            If UCase(IsEnableSMSLog) = "YES" Then
                ObjElog.write2LogFile(MobileNo, Now() & " --- URL: " & SendSMSURL & vbCrLf)
            End If


            Dim httpReq As HttpWebRequest = DirectCast(WebRequest.Create(SendSMSURL), HttpWebRequest)
            httpReq.CachePolicy = New HttpRequestCachePolicy(HttpRequestCacheLevel.NoCacheNoStore)
            httpReq.KeepAlive = False
            httpReq.Timeout = 20 * 1000
            Dim httpRes As HttpWebResponse = DirectCast(httpReq.GetResponse(), HttpWebResponse)
            Dim responseFromServer As String

            If httpRes.StatusCode = HttpStatusCode.OK Then
                Dim dataStream As Stream = httpRes.GetResponseStream()
                Dim reader As New StreamReader(dataStream)
                responseFromServer = reader.ReadToEnd()
                reader.Close()


                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: SUCCESS -- SMSResponse: " & responseFromServer & vbCrLf)


                If IsNumeric(responseFromServer) Then
                    Result = "SUCCESS"

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse_MySql(MobileNo, Password, responseFromServer, 1, T_SMSSendTime, Couponid)
                Else
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- " & responseFromServer & vbCrLf)

                    Result = "SMS_ERROR_" & responseFromServer

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse_MySql(MobileNo, Password, responseFromServer, 2, T_SMSSendTime, Couponid)
                End If

            Else
                'Result = "SMS_SEND_ERROR"
                Result = "SMS_GWERR_" & httpRes.StatusCode.ToString

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- ErrorCode: " & httpRes.StatusCode.ToString & vbCrLf)

                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse_MySql(MobileNo, Password, responseFromServer, 2, T_SMSSendTime, Couponid)
            End If


        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSResponse_MySql(MobileNo, Password, EX.Message.ToString(), 2, T_SMSSendTime, Couponid)

            'Result = "SMS_SEND_ERROR"
            Result = "SMS_EX_" & EX.Message.ToString()
        End Try

        Return Result

    End Function

    Private Function SendSMSToService(ByVal MobileNo As String, ByVal Password As String, ByVal Couponid As String, Optional ByVal CountryCode As String = "NA", Optional ByVal IsAPP As String = "NA", Optional ByVal ReqURL As String = "NA", Optional ByVal Nas As String = "NA", Optional ByVal uamip As String = "NA", Optional ByVal MAC As String = "NA") As String

        Dim SendSMSURL As String = ""
        Dim Result As String

        Dim objLogInOut As LogInOutService
        Dim ObjElog As LoggerService
        Dim objSysConfig As New CSysConfig
        Dim SMSSendTime As Date = Now()
        Dim SMSResponse As String = ""
        Dim SMSTimeSpan As String = "0"
        Dim SMSTryCount As String = "0"
        Dim T_SMSResponse As String = ""
        SMSTimeSpan = Trim(objSysConfig.GetConfig("SMSTimeSpan"))
        SMSTryCount = Trim(objSysConfig.GetConfig("SMSTryCount"))

        Try

            '---------- START Populate the SendTime in "SMSResponse" Table -----------
            objLogInOut = LogInOutService.getInstance
            T_SMSResponse = objLogInOut.UpdateSMSSendTime_Service(MobileNo, Password, SMSSendTime, Couponid, CountryCode, IsAPP, ReqURL, Nas, uamip, MAC)
            '---------- END Populate the SendTime in "SMSResponse" Table -------------

            '------------- START If SMS already in process -------------------------
            Dim WaitStatus As String = ""
            If T_SMSResponse = "WAIT" Then

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS STATUS : WAIT" & vbCrLf)

                Dim LoopIndex1 As Integer
                For LoopIndex1 = 0 To SMSTryCount - 1
                    WaitStatus = objLogInOut.UpdateSMSSendTime_Service(MobileNo, Password, SMSSendTime, Couponid, CountryCode, IsAPP, ReqURL, Nas, uamip, MAC)

                    If WaitStatus <> "WAIT" Then
                        Exit For
                    Else
                        If LoopIndex1 <> SMSTryCount - 1 Then
                            WaitforResponse(SMSTimeSpan)
                        End If

                    End If
                Next


                If T_SMSResponse = "WAIT" Then
                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse_Service(Couponid, Password, SMSResponse, 2, SMSSendTime)

                    Result = "FAILURE"
                Else
                    Result = "FAILURE"
                End If


                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS STATUS Response: " & Result & vbCrLf)

                Return Result
            End If
            '------------- END If SMS already in process -------------------------

            If Couponid = "-1" Then Exit Function

            '------- START wait for SMS Response ----------
            Dim LoopIndex As Integer
            For LoopIndex = 0 To SMSTryCount - 1
                SMSResponse = objLogInOut.CheckSMSStatus_Service(Couponid)

                If SMSResponse = "1" Or SMSResponse = "2" Or SMSResponse = "-1" Then
                    Exit For
                Else
                    If LoopIndex <> SMSTryCount - 1 Then
                        WaitforResponse(SMSTimeSpan)
                    End If

                End If
            Next

            '------- END wait for SMS Response ------------

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- SMS STATUS CODE : " & SMSResponse & vbCrLf)


            If SMSResponse = "1" Then
                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse_Service(Couponid, Password, SMSResponse, 1, SMSSendTime)
                Result = "SUCCESS"


            ElseIf SMSResponse = "2" Then
                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse_Service(Couponid, Password, SMSResponse, 2, SMSSendTime)

                Result = "FAILURE_MOB"
            Else
                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse_Service(Couponid, Password, SMSResponse, 2, SMSSendTime)

                Result = "FAILURE"
            End If

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- SMS STATUS Response: " & Result & vbCrLf)


        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSResponse(MobileNo, Password, EX.Message.ToString(), 2, SMSSendTime)

            Result = "SMS_SEND_ERROR"
        End Try

        Return Result

    End Function

    Private Function SendSMSToService_MySql(ByVal MobileNo As String, ByVal Password As String, ByVal Couponid As String, Optional ByVal CountryCode As String = "NA", Optional ByVal IsAPP As String = "NA") As String

        Dim SendSMSURL As String = ""
        Dim Result As String

        Dim objLogInOut As LogInOutService
        Dim ObjElog As LoggerService
        Dim objSysConfig As New CSysConfig
        Dim SMSSendTime As Date = Now()

        Dim T_SMSSendTime As String = ""
        T_SMSSendTime = Format(SMSSendTime, "yyyy-MM-dd HH:mm:ss")

        Dim T_SMSID As String = ""
        Dim SMSResponse As String = ""
        Dim SMSTimeSpan As String = "0"
        Dim SMSTryCount As String = "0"
        Dim T_SMSResponse As String = ""
        SMSTimeSpan = Trim(objSysConfig.GetConfig("SMSTimeSpan"))
        SMSTryCount = Trim(objSysConfig.GetConfig("SMSTryCount"))

        Try

            '---------- START Populate the SendTime in "SMSResponse" Table -----------

            objLogInOut = LogInOutService.getInstance
            T_SMSResponse = objLogInOut.UpdateSMSSendTime_Service_MySql(MobileNo, Password, T_SMSSendTime, Couponid, T_SMSID, CountryCode, IsAPP)
            '---------- END Populate the SendTime in "SMSResponse" Table -------------

            '------------- START If SMS already in process -------------------------
            Dim WaitStatus As String = ""
            If T_SMSResponse = "WAIT" Then

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS STATUS : WAIT" & vbCrLf)

                Dim LoopIndex1 As Integer
                For LoopIndex1 = 0 To SMSTryCount - 1
                    WaitStatus = objLogInOut.UpdateSMSSendTime_Service_MySql(MobileNo, Password, T_SMSSendTime, Couponid, CountryCode)

                    If WaitStatus <> "WAIT" Then
                        Exit For
                    Else
                        If LoopIndex1 <> SMSTryCount - 1 Then
                            WaitforResponse(SMSTimeSpan)
                        End If

                    End If
                Next


                If T_SMSResponse = "WAIT" Then
                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateSMSResponse_Service_MySql(Couponid, Password, SMSResponse, 2, T_SMSSendTime, T_SMSID)

                    Result = "FAILURE"
                Else
                    Result = "FAILURE"
                End If


                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS STATUS Response: " & Result & vbCrLf)

                Return Result
            End If
            '------------- END If SMS already in process -------------------------

            If Couponid = "-1" Then Exit Function

            '------- START wait for SMS Response ----------
            Dim LoopIndex As Integer
            For LoopIndex = 0 To SMSTryCount - 1
                SMSResponse = objLogInOut.CheckSMSStatus_Service_MySql(T_SMSID)

                If SMSResponse = "1" Or SMSResponse = "2" Or SMSResponse = "-1" Then
                    Exit For
                Else
                    If LoopIndex <> SMSTryCount - 1 Then
                        WaitforResponse(SMSTimeSpan)
                    End If

                End If
            Next

            '------- END wait for SMS Response ------------

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- SMS STATUS CODE : " & SMSResponse & vbCrLf)


            If SMSResponse = "1" Then
                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse_Service_MySql(Couponid, Password, SMSResponse, 1, T_SMSSendTime, T_SMSID)
                Result = "SUCCESS"


            ElseIf SMSResponse = "2" Then
                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse_Service_MySql(Couponid, Password, SMSResponse, 2, T_SMSSendTime, T_SMSID)

                Result = "FAILURE_MOB"
            Else
                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateSMSResponse_Service_MySql(Couponid, Password, SMSResponse, 2, T_SMSSendTime, T_SMSID)

                Result = "FAILURE"
            End If

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- SMS STATUS Response: " & Result & vbCrLf)


        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            objLogInOut = LogInOutService.getInstance
            'objLogInOut.UpdateSMSResponse_MySql(MobileNo, Password, EX.Message.ToString(), 2, T_SMSSendTime)
            objLogInOut.UpdateSMSResponse_Service_MySql(Couponid, Password, SMSResponse, 2, T_SMSSendTime, T_SMSID)

            Result = "SMS_SEND_ERROR"
        End Try

        Return Result

    End Function

    Private Function SendSMSToService_BOTH(ByVal MobileNo As String, ByVal Password As String, ByVal Couponid As String, Optional ByVal CountryCode As String = "NA") As String

        Dim SendSMSURL As String = ""
        Dim Result As String

        Dim objLogInOut As LogInOutService
        Dim ObjElog As LoggerService
        Dim objSysConfig As New CSysConfig
        Dim SMSSendTime As Date = Now()
        Dim SMSResponse As String = ""
        Dim SMSTimeSpan As String = "0"
        Dim SMSTryCount As String = "0"
        Dim T_SMSResponse As String = ""
        SMSTimeSpan = Trim(objSysConfig.GetConfig("SMSTimeSpan"))
        SMSTryCount = Trim(objSysConfig.GetConfig("SMSTryCount"))

        Try

            '---------- START Populate the SendTime in "SMSResponse" Table -----------
            objLogInOut = LogInOutService.getInstance
            T_SMSResponse = objLogInOut.UpdateSMSSendTime_Service_BOTH(MobileNo, Password, SMSSendTime, Couponid, CountryCode)
            '---------- END Populate the SendTime in "SMSResponse" Table -------------

        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSResponse(MobileNo, Password, EX.Message.ToString(), 2, SMSSendTime)

            Result = "SMS_SEND_ERROR"
        End Try

        Return Result

    End Function


    Private Function SendSMSToService_BOTH_MySql(ByVal MobileNo As String, ByVal Password As String, ByVal Couponid As String, Optional ByVal CountryCode As String = "NA") As String

        Dim SendSMSURL As String = ""
        Dim Result As String

        Dim objLogInOut As LogInOutService
        Dim ObjElog As LoggerService
        Dim objSysConfig As New CSysConfig
        Dim SMSSendTime As Date = Now()

        Dim T_SMSSendTime As String = ""
        T_SMSSendTime = Format(SMSSendTime, "yyyy-MM-dd HH:mm:ss")


        Dim SMSResponse As String = ""
        Dim SMSTimeSpan As String = "0"
        Dim SMSTryCount As String = "0"
        Dim T_SMSResponse As String = ""
        SMSTimeSpan = Trim(objSysConfig.GetConfig("SMSTimeSpan"))
        SMSTryCount = Trim(objSysConfig.GetConfig("SMSTryCount"))

        Try

            '---------- START Populate the SendTime in "SMSResponse" Table -----------
            objLogInOut = LogInOutService.getInstance
            T_SMSResponse = objLogInOut.UpdateSMSSendTime_Service_BOTH_MySql(MobileNo, Password, T_SMSSendTime, Couponid, CountryCode)
            '---------- END Populate the SendTime in "SMSResponse" Table -------------


        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSResponse_MySql(MobileNo, Password, EX.Message.ToString(), 2, T_SMSSendTime, Couponid)

            Result = "SMS_SEND_ERROR"
        End Try

        Return Result

    End Function

    Private Sub WaitforResponse(Optional ByVal DelaySeconds As Integer = 1)
        Dim SecCount, Sec2, Sec1 As Integer
        SecCount = 0
        Sec2 = 0
        While SecCount < DelaySeconds + 1
            Sec1 = Second(Date.Now)
            If Sec1 <> Sec2 Then
                Sec2 = Second(Date.Now)
                SecCount = SecCount + 1
            End If
        End While
    End Sub

    Public Function SendSMS(ByVal user_mobile As String, ByVal NASID As String, Optional ByVal CountryCode As String = "NA", Optional ByVal IsAPP As String = "NA", Optional ByVal ReqURL As String = "NA", Optional ByVal uamip As String = "NA", Optional ByVal MAC As String = "NA") As String

        Dim SQL_query, currentime As String
        Dim struserpwd, strReturnValue, Couponid As String
        'Dim struserid As String
        Dim DS As DataSet
        Dim objDbase As DbaseService
        Dim PlanId As String
        objDbase = DbaseService.getInstance

        Dim ObjElog As LoggerService
        Dim SMSTryCount As String
        Dim SMSTimeSpan As String
        Dim IsEnableSMSService, SMSVendor As String

        currentime = Format(Now(), "yyyy-MM-dd H:mm:ss")

        Dim objSysConfig As New CSysConfig
        PlanId = Trim(objSysConfig.GetConfig("DftFreePlanId"))
        SMSTryCount = Trim(objSysConfig.GetConfig("SMSTryCount"))
        SMSTimeSpan = Trim(objSysConfig.GetConfig("SMSTimeSpan"))
        IsEnableSMSService = Trim(objSysConfig.GetConfig("IsEnableSMSService"))
        SMSVendor = Trim(objSysConfig.GetConfig("SMSVendor"))

        If SMSTryCount = "" Or SMSTryCount = Nothing Then SMSTryCount = 1
        If SMSTimeSpan = "" Or SMSTimeSpan = Nothing Then SMSTimeSpan = 1


        If PlanId = "0" Or PlanId = "" Or PlanId = Nothing Then Return "Please configure the ""DftFreePlanId"" in Config table"

        '--------------- Check already coupon avilable for the mobile number -----------
        If UCase(IsAPP) = "APPSMS" Then
            SQL_query = "SELECT count(*) from coupons where CouponUserId = '" & user_mobile & "' and couponcount =1 and couponcreatedby='APPSMS'"
        Else
            SQL_query = "SELECT count(*) from coupons where CouponUserId = '" & user_mobile & "' and couponcount =1"
        End If

        Dim RecCnt As Integer = objDbase.scalarquery(SQL_query)
        '--------------- Check already coupon avilable for the mobile number -----------

        '--------------- Update the mobile number for the particular password
        If RecCnt = 0 Then

            If UCase(IsAPP) = "APPSMS" Then

                SQL_query = "UPDATE coupons SET couponcreatedby='APPSMS', CouponUserId = '" & user_mobile & "', CouponNasId = '" & NASID & "'" & _
           ",CouponCreatedTime = '" & currentime & "' WHERE couponid = (SELECT MIN(couponid) FROM coupons WHERE CouponCreatedby ='' AND " & _
            "couponcount = 1 AND couponType = 0 AND couponplanid=" & PlanId & ")"

            Else

                SQL_query = "UPDATE coupons SET couponcreatedby='SMS', CouponUserId = '" & user_mobile & "', CouponNasId = '" & NASID & "'" & _
           ",CouponCreatedTime = '" & currentime & "' WHERE couponid = (SELECT MIN(couponid) FROM coupons WHERE CouponCreatedby ='' AND " & _
            "couponcount = 1 AND couponType = 0 AND couponplanid=" & PlanId & ")"
            End If

        Else
            If UCase(IsAPP) = "APPSMS" Then
                SQL_query = "UPDATE coupons SET couponcreatedby='APPSMS', CouponNasId = '" & NASID & "', CouponCreatedTime = '" & currentime & "' WHERE couponid = (SELECT MAX(couponid) FROM coupons WHERE " & _
                       "couponcount = 1 AND couponType = 0 AND CouponUserId ='" & user_mobile & "' AND couponcreatedby='APPSMS')"
            Else
                SQL_query = "UPDATE coupons SET couponcreatedby='SMS', CouponNasId = '" & NASID & "', CouponCreatedTime = '" & currentime & "' WHERE couponid = (SELECT MAX(couponid) FROM coupons WHERE " & _
                       "couponcount = 1 AND couponType = 0 AND CouponUserId ='" & user_mobile & "')"
            End If

        End If

        objDbase.insertUpdateDelete(SQL_query)

        '------------- Get the coupon password for send the SMS
        If UCase(IsAPP) = "APPSMS" Then
            SQL_query = "SELECT couponpassword, couponid FROM coupons WHERE CouponUserId='" & user_mobile & "' AND CouponCreatedTime ='" & currentime & "' AND couponcreatedby='APPSMS'"
        Else
            SQL_query = "SELECT couponpassword, couponid FROM coupons WHERE CouponUserId='" & user_mobile & "' AND CouponCreatedTime ='" & currentime & "'"
        End If

        DS = objDbase.DsWithoutUpdate(SQL_query)

        If DS.Tables(0).Rows.Count > 0 Then
            If Not IsDBNull(DS.Tables(0).Rows(0).Item("couponpassword")) Then
                struserpwd = DS.Tables(0).Rows(0).Item("couponpassword")
                Couponid = DS.Tables(0).Rows(0).Item("couponid")


                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(user_mobile, Now() & " --- ActivationCode: " & struserpwd & vbCrLf)

                If UCase(IsEnableSMSService) = "YES" Then
                    strReturnValue = SendSMSToService(user_mobile, struserpwd, Couponid, CountryCode, IsAPP, ReqURL, NASID, uamip, MAC)  '--------- SMS send via windows Service

                ElseIf UCase(IsEnableSMSService) = "BOTH" Then

                    strReturnValue = SendSMSToService_BOTH(user_mobile, struserpwd, Couponid, CountryCode)  '--------- SMS send via windows Service


                    Dim LoopIndex As Integer
                    For LoopIndex = 0 To SMSTryCount - 1
                        strReturnValue = SendSMSToMobile(user_mobile, struserpwd, Couponid, IsAPP)

                        'strReturnValue = "SUCCESS" ' -------- Testing purpose

                        If strReturnValue = "SUCCESS" Then
                            Exit For
                        Else
                            If LoopIndex <> SMSTryCount - 1 Then
                                WaitforResponse(SMSTimeSpan)
                            End If

                        End If
                    Next
                Else
                    Dim LoopIndex As Integer
                    For LoopIndex = 0 To SMSTryCount - 1

                        If UCase(SMSVendor) = "VALUEFIRST" Then
                            strReturnValue = SendSMSToMobile_ValueFirst(user_mobile, struserpwd, Couponid, IsAPP)
                        ElseIf UCase(SMSVendor) = "FORTUNE" Then
                            strReturnValue = SendSMSToMobile_Fortune(user_mobile, struserpwd, Couponid, IsAPP)
                        Else

                            strReturnValue = SendSMSToMobile(user_mobile, struserpwd, Couponid, IsAPP)
                        End If


                        'strReturnValue = "SUCCESS" ' -------- Testing purpose

                        If strReturnValue = "SUCCESS" Then
                            Exit For
                        Else
                            If LoopIndex <> SMSTryCount - 1 Then
                                WaitforResponse(SMSTimeSpan)
                            End If

                        End If
                    Next
                End If


                If strReturnValue.Contains("0x211 - No credit left in account") Then 'If strReturnValue = "SMS_GATEWAY_ERROR" Then  

                    ' SQL_query = "UPDATE coupons SET couponcreatedby='', CouponUserId = 'ozone', CouponNasId = '' where couponpassword ='" & struserpwd & "'"
                    SQL_query = "UPDATE coupons SET couponcreatedby='', CouponUserId = 'ozone', CouponNasId = '' WHERE couponid = (SELECT MAX(couponid) FROM coupons WHERE " & _
                                  "couponcount = 1 AND CouponUserId ='" & user_mobile & "' AND couponpassword ='" & struserpwd & "')"
                    objDbase.insertUpdateDelete(SQL_query)

                End If

                Return strReturnValue

            End If
        Else
            If RecCnt = 0 Then
                strReturnValue = "Userid not available!"
            Else
                strReturnValue = "Activation code has been used already!"
            End If

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(user_mobile, Now() & " --- " & strReturnValue & vbCrLf)

            Return strReturnValue
        End If

    End Function

    Public Function SendSMS_AutoGen(ByVal user_mobile As String, ByVal NASID As String, Optional ByVal CountryCode As String = "NA", Optional ByVal IsAPP As String = "NA", Optional ByVal ReqURL As String = "NA", Optional ByVal uamip As String = "NA", Optional ByVal MAC As String = "NA") As String

        Dim SQL_query, currentime As String
        Dim struserpwd, strReturnValue, Couponid As String
        'Dim struserid As String
        Dim DS As DataSet
        Dim objDbase As DbaseService
        Dim PlanId As String
        objDbase = DbaseService.getInstance

        Dim ObjElog As LoggerService
        Dim SMSTryCount As String
        Dim SMSTimeSpan As String
        Dim IsEnableSMSService, SMSVendor As String

        currentime = Format(Now(), "yyyy-MM-dd H:mm:ss")

        Dim objSysConfig As New CSysConfig
        PlanId = Trim(objSysConfig.GetConfig("DftFreePlanId"))
        SMSTryCount = Trim(objSysConfig.GetConfig("SMSTryCount"))
        SMSTimeSpan = Trim(objSysConfig.GetConfig("SMSTimeSpan"))
        IsEnableSMSService = Trim(objSysConfig.GetConfig("IsEnableSMSService"))
        SMSVendor = Trim(objSysConfig.GetConfig("SMSVendor"))

        If SMSTryCount = "" Or SMSTryCount = Nothing Then SMSTryCount = 1
        If SMSTimeSpan = "" Or SMSTimeSpan = Nothing Then SMSTimeSpan = 1


        If PlanId = "0" Or PlanId = "" Or PlanId = Nothing Then Return "Please configure the ""DftFreePlanId"" in Config table"





        DS = objDbase.DsWithoutUpdate(SQL_query)

        If DS.Tables(0).Rows.Count > 0 Then
            If Not IsDBNull(DS.Tables(0).Rows(0).Item("couponpassword")) Then
                struserpwd = DS.Tables(0).Rows(0).Item("couponpassword")
                Couponid = DS.Tables(0).Rows(0).Item("couponid")


                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(user_mobile, Now() & " --- ActivationCode: " & struserpwd & vbCrLf)

                If UCase(IsEnableSMSService) = "YES" Then
                    strReturnValue = SendSMSToService(user_mobile, struserpwd, Couponid, CountryCode, IsAPP, ReqURL, NASID, uamip, MAC)  '--------- SMS send via windows Service

                ElseIf UCase(IsEnableSMSService) = "BOTH" Then

                    strReturnValue = SendSMSToService_BOTH(user_mobile, struserpwd, Couponid, CountryCode)  '--------- SMS send via windows Service


                    Dim LoopIndex As Integer
                    For LoopIndex = 0 To SMSTryCount - 1
                        strReturnValue = SendSMSToMobile(user_mobile, struserpwd, Couponid, IsAPP)

                        'strReturnValue = "SUCCESS" ' -------- Testing purpose

                        If strReturnValue = "SUCCESS" Then
                            Exit For
                        Else
                            If LoopIndex <> SMSTryCount - 1 Then
                                WaitforResponse(SMSTimeSpan)
                            End If

                        End If
                    Next
                Else
                    Dim LoopIndex As Integer
                    For LoopIndex = 0 To SMSTryCount - 1

                        If UCase(SMSVendor) = "VALUEFIRST" Then
                            strReturnValue = SendSMSToMobile_ValueFirst(user_mobile, struserpwd, Couponid, IsAPP)
                        ElseIf UCase(SMSVendor) = "FORTUNE" Then
                            strReturnValue = SendSMSToMobile_Fortune(user_mobile, struserpwd, Couponid, IsAPP)
                        Else

                            strReturnValue = SendSMSToMobile(user_mobile, struserpwd, Couponid, IsAPP)
                        End If


                        'strReturnValue = "SUCCESS" ' -------- Testing purpose

                        If strReturnValue = "SUCCESS" Then
                            Exit For
                        Else
                            If LoopIndex <> SMSTryCount - 1 Then
                                WaitforResponse(SMSTimeSpan)
                            End If

                        End If
                    Next
                End If


                If strReturnValue.Contains("0x211 - No credit left in account") Then 'If strReturnValue = "SMS_GATEWAY_ERROR" Then  

                    ' SQL_query = "UPDATE coupons SET couponcreatedby='', CouponUserId = 'ozone', CouponNasId = '' where couponpassword ='" & struserpwd & "'"
                    SQL_query = "UPDATE coupons SET couponcreatedby='', CouponUserId = 'ozone', CouponNasId = '' WHERE couponid = (SELECT MAX(couponid) FROM coupons WHERE " & _
                                  "couponcount = 1 AND CouponUserId ='" & user_mobile & "' AND couponpassword ='" & struserpwd & "')"
                    objDbase.insertUpdateDelete(SQL_query)

                End If

                Return strReturnValue

            End If
        Else
          

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(user_mobile, Now() & " --- " & strReturnValue & vbCrLf)

            Return strReturnValue
        End If

    End Function

    Private Function GeneratePassword(ByVal MAC As String) As String

        Try

            Dim objSysConfig As New CSysConfig
            Dim OTPLen As String = Trim(objSysConfig.GetConfig("OTPLength"))
            Dim GenLen As Integer = (objSysConfig.GetConfig("OTPRamLength"))

            If MAC = "" Or MAC = Nothing Then
                Return "MAC EMPTY"
            End If

            If OTPLen = "" Or OTPLen = Nothing Then OTPLen = 6

            Dim MACAddr As String = String.Empty
            Dim collection As MatchCollection = Regex.Matches(MAC, "\d")
            For Each m As Match In collection
                MACAddr += m.ToString()
            Next

            Dim InputMAC As String = Now()
            Dim T_Date As String = String.Empty
            Dim collection1 As MatchCollection = Regex.Matches(InputMAC, "\d")
            For Each m As Match In collection1
                T_Date += m.ToString()
            Next


            '------------ START Generate Randam number -----------
            Dim rand As Random = New Random
            Dim newpassword As String = ""
            Dim pwdcharacter As String = ""
            Dim j As Integer

            If GenLen = 0 Then GenLen = 4

            For j = 1 To GenLen

                pwdcharacter = rand.Next(1, 9)
                newpassword = newpassword & pwdcharacter
            Next
            '------------ START Generate Randam number -----------

        Catch ex As Exception

        End Try


    End Function


    Public Function SendSMS_MySql(ByVal user_mobile As String, ByVal NASID As String, Optional ByVal CountryCode As String = "NA", Optional ByVal IsAPP As String = "NA") As String

        Dim SQL_query, currentime As String
        Dim struserpwd, strReturnValue, Couponid As String
        'Dim struserid As String
        Dim DS As DataSet
        Dim objDbase As DbaseService
        Dim PlanId As String
        objDbase = DbaseService.getInstance

        Dim ObjElog As LoggerService
        Dim SMSTryCount As String
        Dim SMSTimeSpan As String
        Dim IsEnableSMSService, SMSVendor As String

        currentime = Format(Now(), "yyyy-MM-dd HH:mm:ss")

        Dim objSysConfig As New CSysConfig
        PlanId = Trim(objSysConfig.GetConfig("DftFreePlanId"))
        SMSTryCount = Trim(objSysConfig.GetConfig("SMSTryCount"))
        SMSTimeSpan = Trim(objSysConfig.GetConfig("SMSTimeSpan"))
        IsEnableSMSService = Trim(objSysConfig.GetConfig("IsEnableSMSService"))
        SMSVendor = Trim(objSysConfig.GetConfig("SMSVendor"))

        If SMSTryCount = "" Or SMSTryCount = Nothing Then SMSTryCount = 1
        If SMSTimeSpan = "" Or SMSTimeSpan = Nothing Then SMSTimeSpan = 1


        If PlanId = "0" Or PlanId = "" Or PlanId = Nothing Then Return "Please configure the ""DftFreePlanId"" in Config table"


        '--------------- Check already coupon avilable for the mobile number -----------
        If UCase(IsAPP) = "APPSMS" Then
            SQL_query = "SELECT count(*) from Coupons where CouponUserId = '" & user_mobile & "' and couponcount =1 and couponcreatedby='APPSMS'"
        Else
            SQL_query = "SELECT count(*) from Coupons where CouponUserId = '" & user_mobile & "' and couponcount =1"
        End If

        Dim RecCnt As Integer = objDbase.scalarquery(SQL_query)
        '--------------- Check already coupon avilable for the mobile number -----------

        '--------------- Update the mobile number for the particular password
        If RecCnt = 0 Then

            If UCase(IsAPP) = "APPSMS" Then

                SQL_query = "UPDATE Coupons SET couponcreatedby='APPSMS', CouponUserId = '" & user_mobile & "', CouponNasId = '" & NASID & "', CouponCreatedTime = '" & currentime & "' WHERE couponid = " & _
                            "(select * from (SELECT MIN(st.couponid) FROM Coupons as st WHERE st.CouponCreatedby ='' AND  st.couponcount = 1 AND st.couponType = 0 AND st.couponplanid=" & PlanId & ") as tt)"

            Else

                SQL_query = "UPDATE Coupons SET couponcreatedby='SMS', CouponUserId = '" & user_mobile & "', CouponNasId = '" & NASID & "', CouponCreatedTime = '" & currentime & "' WHERE couponid = " & _
                                "(select * from (SELECT MIN(st.couponid) FROM Coupons as st WHERE st.CouponCreatedby ='' AND st.couponcount = 1 AND st.couponType = 0 AND st.couponplanid=" & PlanId & ") as tt)"
            End If

        Else
            If UCase(IsAPP) = "APPSMS" Then
                SQL_query = "UPDATE Coupons SET couponcreatedby='APPSMS', CouponNasId = '" & NASID & "', CouponCreatedTime = '" & currentime & "' WHERE couponid = " & _
                            "(select * from (SELECT MAX(st.couponid) FROM Coupons as st WHERE st.couponcount = 1 AND st.couponType = 0 AND st.CouponUserId ='" & user_mobile & "' AND st.couponcreatedby='APPSMS') as tbltest)"
            Else

                SQL_query = "UPDATE Coupons SET couponcreatedby='SMS', CouponNasId = '" & NASID & "', CouponCreatedTime = '" & currentime & "' WHERE couponid = " & _
                             "(select * from (SELECT MAX(st.couponid) FROM Coupons as st WHERE st.couponcount = 1 AND st.couponType = 0 AND st.CouponUserId  ='" & user_mobile & "') as tbltest)"
            End If

        End If

        objDbase.insertUpdateDelete(SQL_query)

        '------------- Get the coupon password for send the SMS
        If UCase(IsAPP) = "APPSMS" Then
            SQL_query = "SELECT couponpassword, couponid FROM Coupons WHERE CouponUserId='" & user_mobile & "' AND CouponCreatedTime ='" & currentime & "' AND couponcreatedby='APPSMS'"
        Else
            SQL_query = "SELECT couponpassword, couponid FROM Coupons WHERE CouponUserId='" & user_mobile & "' AND CouponCreatedTime ='" & currentime & "'"
        End If

        DS = objDbase.DsWithoutUpdate(SQL_query)

        If DS.Tables(0).Rows.Count > 0 Then
            If Not IsDBNull(DS.Tables(0).Rows(0).Item("couponpassword")) Then
                struserpwd = DS.Tables(0).Rows(0).Item("couponpassword")
                Couponid = DS.Tables(0).Rows(0).Item("couponid")


                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(user_mobile, Now() & " --- ActivationCode: " & struserpwd & vbCrLf)

                If UCase(IsEnableSMSService) = "YES" Then
                    strReturnValue = SendSMSToService_MySql(user_mobile, struserpwd, Couponid, CountryCode, IsAPP)  '--------- SMS send via windows Service

                ElseIf UCase(IsEnableSMSService) = "BOTH" Then

                    strReturnValue = SendSMSToService_BOTH_MySql(user_mobile, struserpwd, Couponid, CountryCode)  '--------- SMS send via windows Service


                    Dim LoopIndex As Integer
                    For LoopIndex = 0 To SMSTryCount - 1


                        'strReturnValue = "SUCCESS" ' -------- Testing purpose


                        If UCase(SMSVendor) = "VALUEFIRST" Then
                            strReturnValue = SendSMSToMobile_ValueFirst(user_mobile, struserpwd, Couponid, IsAPP)
                        Else
                            strReturnValue = SendSMSToMobile_MySql(user_mobile, struserpwd, Couponid, IsAPP)
                        End If

                        If strReturnValue = "SUCCESS" Then
                            Exit For
                        Else
                            If LoopIndex <> SMSTryCount - 1 Then
                                WaitforResponse(SMSTimeSpan)
                            End If

                        End If
                    Next
                Else
                    Dim LoopIndex As Integer
                    For LoopIndex = 0 To SMSTryCount - 1
                        'strReturnValue = SendSMSToMobile_MySql(user_mobile, struserpwd, Couponid, IsAPP)

                        ''strReturnValue = "SUCCESS" ' -------- Testing purpose

                        'If strReturnValue = "SUCCESS" Then
                        '    Exit For
                        'Else
                        '    If LoopIndex <> SMSTryCount - 1 Then
                        '        WaitforResponse(SMSTimeSpan)
                        '    End If

                        'End If

                        'strReturnValue = "SUCCESS" ' -------- Testing purpose


                        If UCase(SMSVendor) = "VALUEFIRST" Then
                            strReturnValue = SendSMSToMobile_ValueFirst_MySql(user_mobile, struserpwd, Couponid, IsAPP)
                        Else
                            strReturnValue = SendSMSToMobile_MySql(user_mobile, struserpwd, Couponid, IsAPP)
                        End If

                        If strReturnValue = "SUCCESS" Then
                            Exit For
                        Else
                            If LoopIndex <> SMSTryCount - 1 Then
                                WaitforResponse(SMSTimeSpan)
                            End If

                        End If
                    Next
                End If


                If strReturnValue.Contains("0x211 - No credit left in account") Then 'If strReturnValue = "SMS_GATEWAY_ERROR" Then  

                    SQL_query = "UPDATE Coupons SET couponcreatedby='', CouponUserId = 'ozone', CouponNasId = '' WHERE couponid = " & _
                                "(select * from (SELECT MAX(couponid) FROM Coupons as t WHERE  t.couponcount = 1 AND t.CouponUserId ='" & user_mobile & "' AND t.couponpassword ='" & struserpwd & "') as tt)"
                    objDbase.insertUpdateDelete(SQL_query)

                End If

                Return strReturnValue

            End If
        Else
            If RecCnt = 0 Then
                strReturnValue = "Userid not available!"
            Else
                strReturnValue = "Activation code has been used already!"
            End If

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(user_mobile, Now() & " --- " & strReturnValue & vbCrLf)

            Return strReturnValue
        End If

    End Function

    Public Sub Bitly_ShortenURL(url As String, ByRef status As String, ByRef ShortURL As String)

        Try

            Dim objSysConfig As New CSysConfig
            Dim BitlyLoginId As String = Trim(objSysConfig.GetConfig("BitlyLoginId"))
            Dim BitlyAPIKey As String = Trim(objSysConfig.GetConfig("BitlyAPIKey"))

            Dim xml As Boolean = True

            url = Uri.EscapeUriString(url)
            Dim reqUri As String = [String].Format("http://api.bit.ly/v3/shorten?" + "login={0}&apiKey={1}&format={2}&longUrl={3}", BitlyLoginId, BitlyAPIKey, If(xml, "xml", "txt"), url)

            Dim req As HttpWebRequest = DirectCast(WebRequest.Create(reqUri), HttpWebRequest)
            req.Timeout = 10000
            ' 10 seconds
            ' if the function fails and format==txt throws an exception
            Dim stm As Stream = req.GetResponse().GetResponseStream()

            Dim doc As New XmlDocument()
            doc.Load(stm)

            ' error checking for xml
            If doc("response")("status_code").InnerText <> "200" Then
                status = doc("response")("status_txt").InnerText
                Exit Sub
            Else
                status = doc("response")("status_txt").InnerText
                ShortURL = doc("response")("data")("url").InnerText
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-Bitly_ShortenURL", ex)
        End Try

    End Sub
End Class


