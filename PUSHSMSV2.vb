Imports PMSPkgV1_0
Imports System.Net
Imports System.Net.Cache
Imports System.IO
Imports System.Xml


Public Class PUSHSMSV2
    Private Shared gtPushSMSServiceInst As PUSHSMSV2 = Nothing

    Dim SMSIPAddr As String
    Dim SMSUsrName As String
    Dim SMSPwd As String
    Dim GSMID As String
    Dim IsEnableSMSLog As String
    Dim SMSContent1 As String
    Dim SMSContent2 As String

    Private Sub New()

    End Sub

    Public Shared Function getInstance() As PUSHSMSV2
        If gtPushSMSServiceInst Is Nothing Then gtPushSMSServiceInst = New PUSHSMSV2
        Return gtPushSMSServiceInst
    End Function


    Public Function SendSMS(ByVal MobileNo As String, ByVal MAC As String) As String

        Dim SQL_query, GuestId, strReturnValue As String
        Dim SMSTryCount, SMSTimeSpan, SMSVendor, IsEnableSMSService As String
        Dim OTPLen As String
        Dim SMSResult As String = ""
        Dim objSysConfig As New CSysConfig
        IsEnableSMSService = Trim(objSysConfig.GetConfig("IsEnableSMSService"))
        SMSTryCount = Trim(objSysConfig.GetConfig("SMSTryCount"))
        SMSTimeSpan = Trim(objSysConfig.GetConfig("SMSTimeSpan"))
        SMSVendor = Trim(objSysConfig.GetConfig("SMSVendor"))
        OTPLen = Trim(objSysConfig.GetConfig("OTPLength"))


        If SMSTryCount = "" Or SMSTryCount = Nothing Then SMSTryCount = 1
        If SMSTimeSpan = "" Or SMSTimeSpan = Nothing Then SMSTimeSpan = 1

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance

        '------------- START Generate OTP -----------------------------
        Dim commonFun As PMSCommonFun
        commonFun = PMSCommonFun.getInstance
        Dim OTP As String = commonFun.GenerateOTP(MAC, OTPLen)
        '------------- END Generate OTP --------------------------------

        If MAC <> Nothing And MobileNo <> Nothing Then
            Dim objGuest As GuestService
            objGuest = GuestService.getInstance
            GuestId = objGuest.InsertMobileOTP(MAC, MobileNo, OTP)
        End If

        If UCase(IsEnableSMSService) = "YES" Then
            'strReturnValue = SendSMSToService(user_mobile, struserpwd, Couponid, CountryCode, IsAPP, ReqURL, NASID, uamip, MAC)  '--------- SMS send via windows Service

        Else
            Dim Res_Struct As PushSMSGupShup.SMSResponse

            Res_Struct.SMSSentStatus = PushSMSGupShup.SMSSENTSTAUS.FAILURE
            Res_Struct.SMSErrorCode = ""
            Res_Struct.SMSErrorDesc = ""


            Dim objLogInOut As LogInOutService

            Dim SMSSendTime As Date = Now()


            objLogInOut = LogInOutService.getInstance
            objLogInOut.AddSMSSentInfo(MobileNo, OTP, SMSSendTime)

            Dim LoopIndex As Integer
            For LoopIndex = 0 To SMSTryCount - 1

                If UCase(SMSVendor) = "VALUEFIRST" Then
                    strReturnValue = SendSMSToMobile_ValueFirst(MobileNo, OTP, GuestId, "NA")
                ElseIf UCase(SMSVendor) = "FORTUNE" Then
                    '  strReturnValue = SendSMSToMobile_Fortune(user_mobile, struserpwd, Couponid, IsAPP)
                ElseIf UCase(SMSVendor) = "GUPSHUP" Then

                    Dim ObjPushSMS As PushSMSGupShup
                    ObjPushSMS = PushSMSGupShup.getInstance


                    Res_Struct = ObjPushSMS.SendSMSToMobile_GupShup(MobileNo, OTP)
                Else
                    'strReturnValue = SendSMSToMobile(user_mobile, struserpwd, Couponid, IsAPP)
                End If

                If Res_Struct.SMSSentStatus = PushSMSGupShup.SMSSENTSTAUS.SUCCESS Then

                    Exit For
                Else
                    If LoopIndex <> SMSTryCount - 1 Then
                        WaitforResponse(SMSTimeSpan)
                    End If
                End If
            Next

            Dim SMSSendStatus As Integer = 0
            If Res_Struct.SMSSentStatus = PushSMSGupShup.SMSSENTSTAUS.SUCCESS Then
                SMSSendStatus = 1
                SMSResult = "SUCCESS"
            Else
                SMSSendStatus = 2
                SMSResult = Res_Struct.SMSErrorDesc.ToString()
            End If

            '--------------- START Update the SMS Send Status -------------------
            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateSMSSendResp(MobileNo, OTP, Res_Struct.SMSErrorDesc.ToString(), SMSSendStatus, SMSSendTime)
            '--------------- END Update the SMS Send Status -------------------

            Return SMSResult

        End If




    End Function

    Private Function SendSMSToMobile_ValueFirst(ByVal MobileNo As String, ByVal OTP As String, ByVal GuestId As String, Optional ByVal IsAPP As String = "NA") As String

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
            objLogInOut.AddGuestSMSSentInfo(GuestId, MobileNo, OTP, SMSSendTime)
            '---------- END Populate the SendTime in "SMSResponse" Table -------------

            SendSMSURL = "http://" & SMSIPAddr

            Dim RequestURL As String
            RequestURL = SendSMSURL.Trim() & "?data=<?xml version=""1.0"" encoding=""ISO-8859-1""?>"
            RequestURL = RequestURL & "<!DOCTYPE MESSAGE SYSTEM ""http://127.0.0.1/psms/dtd/message.dtd"" >"
            RequestURL = RequestURL & "<MESSAGE>"
            RequestURL = RequestURL & "<USER USERNAME=""" & SMSUsrName & """ PASSWORD=""" & SMSPwd & """/>"
            RequestURL = RequestURL & "<SMS UDH=""0"" CODING=""1"" TEXT=""" & SMSContent & " " & OTP & ". Thank you." & """ PROPERTY="""" ID=""1"" DLR=""1"" VALIDITY=""0"">"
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
                    objLogInOut.UpdateGuestSMSResponse(MobileNo, OTP, T_SMSResp, 1, SMSSendTime)
                Else
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- " & responseFromServer & vbCrLf)

                    Result = T_SMSStatus

                    objLogInOut = LogInOutService.getInstance
                    objLogInOut.UpdateGuestSMSResponse(MobileNo, OTP, T_SMSResp, 2, SMSSendTime)
                End If


            Else
                'Result = "SMS_SEND_ERROR"
                Result = "SMS_GWERR_" & httpRes.StatusCode.ToString

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Send STATUS: FAILURE -- ErrorCode: " & httpRes.StatusCode.ToString & vbCrLf)

                objLogInOut = LogInOutService.getInstance
                objLogInOut.UpdateGuestSMSResponse(MobileNo, OTP, Result, 2, SMSSendTime)
            End If


        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            objLogInOut = LogInOutService.getInstance
            objLogInOut.UpdateGuestSMSResponse(MobileNo, OTP, EX.Message.ToString(), 2, SMSSendTime)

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

    Public Function ValidateOTP(ByVal MobileNo As String, ByVal OTP As String) As Boolean


        Dim sqlQuery As String = ""
        Dim DS As DataSet
        Dim T_mob, T_OTP As String

        Try

            Dim objDbase As DbaseService
            objDbase = DbaseService.getInstance

            sqlQuery = "select SMSMobileNo, SMSOTP from smsresponse where SMSMobileNo ='" & MobileNo & "' order by smsid desc"

            DS = objDbase.DsWithoutUpdate(sqlQuery)
            If DS.Tables(0).Rows.Count > 0 Then
                T_OTP = DS.Tables(0).Rows(0).Item("SMSOTP")

                If Not String.IsNullOrEmpty(MobileNo) And Not String.IsNullOrEmpty(OTP) Then
                    If T_OTP.ToUpper() = OTP.ToUpper() Then
                        Return True
                    Else
                        Return False
                    End If
                Else
                    Return False
                End If
            Else
                Return False
            End If


        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Ex-ValidateOTP", "Query:" & sqlQuery)
            Throw ex
        End Try

    End Function

End Class
