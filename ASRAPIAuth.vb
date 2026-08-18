Imports PMSPkgV1_0
Imports Newtonsoft.Json.Linq

Imports System.Net
Imports System.Net.Cache
Imports System.IO
Imports System.Xml
Imports System.Text
Imports System.Collections.Generic


Public Class ASRAPIAuth

    Dim objSysConfig As New CSysConfig

    Dim URL As String = objSysConfig.GetConfig("ASR_API_URL")
    Dim ApiClientId As String = objSysConfig.GetConfig("ASR_API_ClientId")
    Dim ApiSecret As String = objSysConfig.GetConfig("ASR_API_ClientSecret")

    Dim API_TerminalId As String = objSysConfig.GetConfig("ASR_API_TerminalId")
    Dim API_PropertyCode As String = objSysConfig.GetConfig("ASR_API_PropertyCode")


    Dim LogFile As String = "ApiInteg"


    Public Function GetStatus(ByVal messageId As String, ByVal EmailId As String, ByVal password As String, ByVal roomId As String, ByVal primaryGuestLastName As String, ByVal LNOrEmail As String) As String

        Try

            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance

            Dim JsonReq As String = GenerateJson_GetStatus(messageId, EmailId, password, roomId, primaryGuestLastName, LNOrEmail)
            If JsonReq <> "NA" Then
                Dim JsonResp As String = CommandAPI(JsonReq)
                If (JsonResp <> "EXCEP") Then
                    Dim jsonObj As JObject = JObject.Parse(JsonResp)
                    Dim status As String = jsonObj.Item("status")
                    If UCase(status) = "TRUE" Then

                        objElog.write2LogFile(LogFile, Now() & " --- GetStatus SUCCESS" & vbCrLf)

                        Return "SUCCESS"

                    Else

                        objElog.write2LogFile(LogFile, Now() & " --- GetStatus Failure " & vbCrLf)

                        Return "FAILURE"
                    End If
                Else
                    objElog.write2LogFile(LogFile, Now() & " --- GetStatus -- Result : Exception" & vbCrLf)
                    Return "EXCEP"
                End If
            Else
                objElog.write2LogFile(LogFile, Now() & " --- GetStatus Failure " & vbCrLf)
                Return "NA"
            End If
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GetStatus-Api", ex)
            Return "EXCEP"
        End Try

    End Function


    Private Function GenerateJson_GetStatus(ByVal messageId As String, ByVal EmailId As String, ByVal password As String, ByVal roomId As String, ByVal primaryGuestLastName As String, ByVal LNOrEmail As String) As String

        Try

            Dim JsonRequest As String = ""
            Dim Quotes As String = """"

            If (LNOrEmail = "LN") Then
                JsonRequest = "{""messageId"":" & Quotes & messageId & Quotes & ", ""terminalId"":" & Quotes & API_TerminalId & Quotes & " ,""propertyCode"":" & Quotes & API_PropertyCode & Quotes & ", ""asrmemberEmail"":" & Quotes & EmailId & Quotes & ", ""password"":" & Quotes & password & Quotes & ", ""action"":"""", ""roomId"":" & Quotes & roomId & Quotes & ", ""primaryGuestLastName"":" & Quotes & primaryGuestLastName & Quotes & " }"
            Else
                JsonRequest = "{""messageId"":" & Quotes & messageId & Quotes & ", ""terminalId"":" & Quotes & API_TerminalId & Quotes & " ,""propertyCode"":" & Quotes & API_PropertyCode & Quotes & ", ""asrmemberEmail"":" & Quotes & EmailId & Quotes & ", ""password"":" & Quotes & password & Quotes & ", ""action"":""login"", ""roomId"":" & Quotes & roomId & Quotes & ", ""primaryGuestLastName"":" & Quotes & primaryGuestLastName & Quotes & " }"
            End If

            Return JsonRequest

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GenerateJson_GetStatus", ex)
            Return "NA"
        End Try

    End Function


    Private Function CommandAPI(ByVal Json_request As String) As String

        Dim ObjElog As LoggerService
        Dim Result As String

        Try

            ServicePointManager.SecurityProtocol = CType(768, SecurityProtocolType) Or CType(3072, SecurityProtocolType)


            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(LogFile, Now() & " --- Request: " & Json_request & vbCrLf)


            Dim httpReq As HttpWebRequest = DirectCast(WebRequest.Create(URL), HttpWebRequest)
            httpReq.CachePolicy = New HttpRequestCachePolicy(HttpRequestCacheLevel.NoCacheNoStore)
            httpReq.KeepAlive = False
            httpReq.Timeout = 20 * 1000
            httpReq.Method = "POST"

            Dim postData As String = Json_request
            Dim byteArray As Byte() = Encoding.UTF8.GetBytes(postData)
            httpReq.ContentType = "application/json"
            httpReq.Headers.Add("client_id", ApiClientId)
            httpReq.Headers.Add("client_secret", ApiSecret)

            httpReq.ContentLength = byteArray.Length

            Dim dataStream As Stream = httpReq.GetRequestStream()
            dataStream.Write(byteArray, 0, byteArray.Length)
            dataStream.Close()

            Dim httpRes As HttpWebResponse = DirectCast(httpReq.GetResponse(), HttpWebResponse)

            Dim responseFromServer As String = ""
            If httpRes.StatusCode = HttpStatusCode.OK Then
                Dim dataStreamRes As Stream = httpRes.GetResponseStream()
                Dim reader As New StreamReader(dataStreamRes)
                responseFromServer = reader.ReadToEnd()
                reader.Close()
            End If

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(LogFile, Now() & " --- Response: " & responseFromServer & vbCrLf)

            Return responseFromServer

        Catch EX As Exception
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(LogFile, Now() & " --- " & EX.Message.ToString())

            Result = "EX_" & EX.Message.ToString()
            Return "EXCEP"
        End Try

    End Function
   
End Class

