
Imports Newtonsoft.Json.Linq

Imports System.Net
Imports System.Net.Cache
Imports System.IO
Imports System.Xml
Imports System.Text
Imports System.Collections.Generic

Imports PMSPkgV1_0



Public Structure CentralGuestInfo2
    Dim LastName As String
    Dim FirstName As String
    Dim Language As String
    Dim ticnumber As String
    Dim mobilenumber As String
    Dim emailid As String
    Dim Title As String
    Dim Result As String
    Dim Status As Integer
End Structure
Public Class gp2



    Dim URL As String = "https://smsapi.microsensenetworks.com/smsmgmt.php"


    Dim ApiUserId As String = "microsense"
    Dim ApiPwd As String = "m1c60@890#"
    Dim ApiKey As String = "2bed9314dd4b59e81b40840fae94738b"

    Dim LogFile As String = "ApiInteg"


    Public Function CreateProfile(ByVal mobilenumber As String, ByVal msg As String, ByVal hid As String, ByVal sms As String, ByVal ext As String) As String








        Try

            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance











            Dim JsonReq As String = GenerateJson_Createprofile(mobilenumber, msg, hid, sms, ext)
            If JsonReq <> "NA" Then
                Dim JsonResp As String = CommandAPI(JsonReq)
                If (JsonResp <> "EXCEP") Then
                    Dim jsonObj As JObject = JObject.Parse(JsonResp)
                    If jsonObj.Item("respcode") = "0" Then

                        objElog.write2LogFile(LogFile, Now() & " --- Api call  SUCCESS" & vbCrLf)





                        Return "SUCCESS"

                    Else

                        objElog.write2LogFile(LogFile, Now() & " --- Api call Failure -- Error Desc:" & jsonObj.Item("respdesc").ToString & vbCrLf)

                        Return jsonObj.Item("respdesc")
                    End If
                Else
                    objElog.write2LogFile(LogFile, Now() & " --- Api call -- Result : Exception" & vbCrLf)
                    Return "EXCEP"
                End If
            Else
                objElog.write2LogFile(LogFile, Now() & " --- Api call Failure " & vbCrLf)
                Return "NA"
            End If
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CreateProfile-Api", ex)
            Return "EXCEP"
        End Try

    End Function










    Public Function GenerateJson_Createprofile(ByVal mobilenumber As String, ByVal msg As String, ByVal hid As String, ByVal sms As String, ByVal ext As String) As String

        Try





            Dim deviceid As String = "MSENSE"

            Dim fd As String = msg


            Dim hotelid As String = hid

            Dim JsonRequest As String = ""
            Dim Quotes As String = """"

            If ext = "+91" Then
                JsonRequest = "{""userid"":" & Quotes & ApiUserId & Quotes & ", ""password"":" & Quotes & ApiPwd & Quotes & " ,""key"":" & Quotes & ApiKey & Quotes & ", ""hotelid"":" & Quotes & hotelid & Quotes & ", ""action"":""unicel"", ""data"":[{""smsgsmid"":" & Quotes & deviceid & Quotes & ",""smscountrycode"":" & Quotes & ext & Quotes & ", ""smsmobileno"":" & Quotes & mobilenumber & Quotes & ", ""smsmessage"":" & Quotes & fd & Quotes & " } ] }"
            Else
                JsonRequest = "{""userid"":" & Quotes & ApiUserId & Quotes & ", ""password"":" & Quotes & ApiPwd & Quotes & " ,""key"":" & Quotes & ApiKey & Quotes & ", ""hotelid"":" & Quotes & hotelid & Quotes & ", ""action"":""valuefirst"", ""data"":[{""smsgsmid"":" & Quotes & deviceid & Quotes & ",""smscountrycode"":" & Quotes & ext & Quotes & ", ""smsmobileno"":" & Quotes & mobilenumber & Quotes & ", ""smsmessage"":" & Quotes & fd & Quotes & " } ] }"
            End If







            Return JsonRequest

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GenerateJson_Createprofile", ex)
            Return "NA"
        End Try

    End Function






    Private Function CommandAPI(ByVal Json_request As String) As String

        Dim ObjElog As LoggerService
        Dim Result As String

        Try

            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(LogFile, Now() & " --- Request: " & Json_request & vbCrLf)

            Dim EncodedJsonReq As String = System.Uri.EscapeDataString(Json_request)

            Dim httpReq As HttpWebRequest = DirectCast(WebRequest.Create(URL), HttpWebRequest)
            httpReq.CachePolicy = New HttpRequestCachePolicy(HttpRequestCacheLevel.NoCacheNoStore)
            httpReq.KeepAlive = False
            httpReq.Timeout = 20 * 1000
            httpReq.Method = "POST"

            Dim postData As String = "para=" & EncodedJsonReq
            Dim byteArray As Byte() = Encoding.UTF8.GetBytes(postData)
            httpReq.ContentType = "application/x-www-form-urlencoded"
            httpReq.ContentLength = byteArray.Length

            Dim dataStream As Stream = httpReq.GetRequestStream()
            dataStream.Write(byteArray, 0, byteArray.Length)
            dataStream.Close()

            Dim httpRes As HttpWebResponse = DirectCast(httpReq.GetResponse(), HttpWebResponse)

            Dim responseFromServer As String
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

