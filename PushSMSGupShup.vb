Imports PMSPkgV1_0
Imports System.Net
Imports System.Net.Cache
Imports System.IO
Imports System.Xml


Public Class PushSMSGupShup
    Private Shared gtPushSMSServiceInst As PushSMSGupShup = Nothing

    Dim SMSIPAddr As String
    Dim SMSUsrName As String
    Dim SMSPwd As String
    Dim GSMID As String
    Dim IsEnableSMSLog As String
    Dim SMSContent1 As String
    Dim SMSContent2 As String

    Private Sub New()
        getSMSConfig()
    End Sub

    Public Shared Function getInstance() As PushSMSGupShup
        If gtPushSMSServiceInst Is Nothing Then gtPushSMSServiceInst = New PushSMSGupShup
        Return gtPushSMSServiceInst
    End Function

    Public Sub ChangeInstConfig()
        getSMSConfig()
    End Sub

    Private Sub getSMSConfig()
        Dim objSysConfig As New CSysConfig

        SMSIPAddr = Trim(objSysConfig.GetConfig("SMSIP"))
        SMSUsrName = Trim(objSysConfig.GetConfig("SMSUserName"))
        SMSPwd = Trim(objSysConfig.GetConfig("SMSPassword"))
        IsEnableSMSLog = Trim(objSysConfig.GetConfig("IsEnableSMSLog"))
        SMSContent1 = Trim(objSysConfig.GetConfig("SMSContent1"))
        SMSContent2 = Trim(objSysConfig.GetConfig("SMSContent2"))
    End Sub

    Public Function SendSMSToMobile_GupShup(ByVal MobileNo As String, ByVal OTP As String) As SMSResponse

        Dim tmp_SMSResponse As SMSResponse

        tmp_SMSResponse.SMSSentStatus = SMSSENTSTAUS.FAILURE
        tmp_SMSResponse.SMSErrorCode = ""
        tmp_SMSResponse.SMSErrorDesc = ""
        
        Dim SendSMSURL As String = ""
        Dim ObjElog As LoggerService

        Try

            'SendSMSURL = "http://enterprise.smsgupshup.com/GatewayAPI/rest?method=SendMessage&send_to=919962393105&msg=Dear%20Guest,your%20OTP%20123456%20to%20connect%20to%20solar%20powered%20wifi%20at%20Mango%20Mist%20Resorts&msg_type=TEXT&userid=2000148078&auth_scheme=plain&password=mangomist&v=1.1&format=text"
            SendSMSURL = "http://" & SMSIPAddr & "/GatewayAPI/rest?method=SendMessage&send_to=" & MobileNo & "&msg=" & SMSContent1 & " " & OTP & " " & SMSContent2 & "&msg_type=TEXT&userid=" & SMSUsrName & "&auth_scheme=plain&password=" & SMSPwd & "&v=1.1&format=text"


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

                tmp_SMSResponse = CheckSMSStatus_GupShup(responseFromServer)

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS Code: " & tmp_SMSResponse.SMSErrorCode & vbCrLf _
                                    & " ------------------------ SMS Desc :" & tmp_SMSResponse.SMSErrorDesc & vbCrLf _
                                    & " ------------------------ SMS STATUS :" & tmp_SMSResponse.SMSSentStatus)


                'objLogInOut = LogInOutService.getInstance
                'objLogInOut.UpdateSMSResponse_GenOTP(MobileNo, OTP, tmp_SMSResponse.SMSErrorDesc, 1, SMSSendTime)

                Return tmp_SMSResponse

            Else
                tmp_SMSResponse.SMSSentStatus = SMSSENTSTAUS.FAILURE
                tmp_SMSResponse.SMSErrorCode = "-1"
                tmp_SMSResponse.SMSErrorDesc = "SMS_GWERR_" & httpRes.StatusCode.ToString

                'objLogInOut = LogInOutService.getInstance
                'objLogInOut.UpdateSMSResponse_GenOTP(MobileNo, OTP, httpRes.StatusCode.ToString, 2, SMSSendTime)

                ObjElog = LoggerService.gtInstance
                ObjElog.write2LogFile(MobileNo, Now() & " --- SMS API Service is not working -- HTTP Error Code: " & httpRes.StatusCode.ToString & vbCrLf)

                Return tmp_SMSResponse
            End If


        Catch EX As Exception

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(MobileNo, Now() & " --- " & EX.Message.ToString())

            tmp_SMSResponse.SMSSentStatus = SMSSENTSTAUS.FAILURE
            tmp_SMSResponse.SMSErrorCode = "-1"
            tmp_SMSResponse.SMSErrorDesc = "SMS_EX_" & EX.Message.ToString()

            'objLogInOut = LogInOutService.getInstance
            'objLogInOut.UpdateSMSResponse_GenOTP(MobileNo, OTP, EX.Message.ToString(), 2, SMSSendTime)

            Return tmp_SMSResponse
        End Try
    End Function

    Private Function CheckSMSStatus_GupShup(ByVal smsresp As String) As SMSResponse

        'Sample SMS Response as follows
        'success | 919812345678 | 728014710863298817-1234567890
        'error | 107 | The specified version "1.2" is invalid. Please specify version as "1.1" 

        Dim tmp_SMSResponse As SMSResponse

        tmp_SMSResponse.SMSSentStatus = SMSSENTSTAUS.FAILURE
        tmp_SMSResponse.SMSErrorCode = ""
        tmp_SMSResponse.SMSErrorDesc = ""

        If IsNothing(smsresp) Then
            tmp_SMSResponse.SMSSentStatus = SMSSENTSTAUS.FAILURE
            tmp_SMSResponse.SMSErrorCode = "ERROR_NO RESPONSE"

            Return tmp_SMSResponse
        End If

        Dim Arr() As String = Nothing
        Arr = smsresp.Split("|")


        If Arr.Length = 3 Then
            If UCase(Trim(Arr(0))) = "SUCCESS" Then
                tmp_SMSResponse.SMSSentStatus = SMSSENTSTAUS.SUCCESS
                tmp_SMSResponse.SMSErrorCode = Arr(1)
                tmp_SMSResponse.SMSErrorDesc = Arr(2)

                Return tmp_SMSResponse

            Else
                tmp_SMSResponse.SMSSentStatus = SMSSENTSTAUS.FAILURE
                tmp_SMSResponse.SMSErrorCode = Arr(1)
                tmp_SMSResponse.SMSErrorDesc = Arr(2)

                Return tmp_SMSResponse

            End If
        Else
            tmp_SMSResponse.SMSSentStatus = SMSSENTSTAUS.FAILURE
            tmp_SMSResponse.SMSErrorCode = "ERROR_NOT GETING PROPER SMS RESPONSE"

            Return tmp_SMSResponse
        End If

    End Function

    Public Structure SMSResponse
        Dim SMSSentStatus As SMSSENTSTAUS
        Dim SMSErrorCode As String
        Dim SMSErrorDesc As String
    End Structure

    Public Enum SMSSENTSTAUS
        SUCCESS = 1
        FAILURE = 2
    End Enum
End Class
