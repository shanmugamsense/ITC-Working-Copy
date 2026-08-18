Imports security
Imports System.Text.RegularExpressions
Imports System.IO
Imports System.Collections
Imports System.Runtime.Serialization.Formatters.Binary
Imports System.Runtime.Serialization

Public Class PMSCommonFun
    Private Shared gtPMSCommonFunInst As PMSCommonFun

    Private Sub New()
        'nothing
    End Sub

    Public Shared Function getInstance() As PMSCommonFun
        If gtPMSCommonFunInst Is Nothing Then gtPMSCommonFunInst = New PMSCommonFun
        Return gtPMSCommonFunInst
    End Function

    Public Function BrowserQueryString(ByRef Req As HttpRequest, Optional ByVal Rcount As Integer = 0) As String

        Dim querykeys As String()
        Dim queryvalue As String()
        Dim i As Integer
        Dim url As String

        Try

            'Dim ObjElog As LoggerService = LoggerService.gtInstance
            'ObjElog.write2LogFile("DeviceUA", Now() & Req.ServerVariables("HTTP_USER_AGENT"))

            querykeys = Req.QueryString.AllKeys()
            For i = 0 To querykeys.Length - (Rcount + 1)
                url = url & querykeys(i) & "=" & Req.QueryString.Item(querykeys(i)) & "&"
            Next
            Return url.Substring(0, url.Length - 1)
        Catch ex As Exception
            Exit Function
            'we need to add some code to capture error in the log file
        End Try
    End Function

    Public Function GetPMSType(ByVal PMSName As String) As PMSNAMES
        Select Case UCase(PMSName)
            Case "CLS"
                Return PMSNAMES.CLS
            Case "IDS"
                Return PMSNAMES.IDS
            Case "OPERA"
                Return PMSNAMES.OPERA
            Case "FIDELIO"
                Return PMSNAMES.FIDELIO
            Case "BRILLIANT"
                Return PMSNAMES.BRILLIANT
            Case "WINHMS"
                Return PMSNAMES.WINHMS
            Case "AMADEUS"
                Return PMSNAMES.AMADEUS
            Case "ELINA"
                Return PMSNAMES.ELINA
            Case "FIAS"
                Return PMSNAMES.FIAS
            Case "ADS"
                Return PMSNAMES.ADS
            Case "MOBILEAPP"
                Return PMSNAMES.MOBILEAPP
            Case Else
                Return PMSNAMES.UNKNOWN
        End Select
    End Function

    Public Function EncrptQueryString(ByRef Req As HttpRequest) As String
        Dim querykeys As String()
        Dim i As Integer
        Dim url As String = ""
        Dim EnCrpt As New Datasealing

        Try
            querykeys = Req.QueryString.AllKeys()
            For i = 0 To querykeys.Length - 1
                url = url & querykeys(i) & "=" & Req.QueryString.Item(querykeys(i)) & "&"
            Next

            If Trim(url) = "" Then
                Return ""

            Else
                Return EnCrpt.GetEncryptedData(url.Substring(0, url.Length - 1))

            End If

        Catch ex As Exception
            Throw ex

        End Try
    End Function

    Public Function DecrptQueryString(ByVal Key As String, ByVal EQrystr As String) As String
        Dim url As String
        Dim EnCrpt As New Datasealing
        Dim tmpKey As String
        Dim tmpKeyPos, tmpKeyValPos As Integer
        Try
            If Trim(EQrystr) = "" Then
                Return ""

            Else
                url = "&" & EnCrpt.GetDecryptedData(EQrystr)
                tmpKey = "&" & UCase(Key) & "="

                tmpKeyPos = InStr(UCase(url), tmpKey)

                If tmpKeyPos > 0 Then
                    tmpKeyValPos = InStr(Mid(url, tmpKeyPos + tmpKey.Length), "&")
                    If tmpKeyValPos > 0 Then
                        Return Mid(Mid(url, tmpKeyPos + tmpKey.Length), 1, tmpKeyValPos - 1)
                    Else
                        Return Mid(url, tmpKeyPos + tmpKey.Length)
                    End If

                Else
                    Return ""

                End If

            End If

        Catch ex As Exception

            'Dim ObjElog As LoggerService
            'ObjElog = LoggerService.gtInstance
            'ObjElog.write2LogFile("DecrptQueryString", Now() & " -- Key:" & Key & " -- URL:" & EQrystr)

            ' Throw ex

        End Try

    End Function

    Public Function EncrptQueryString_StringURL(ByRef URLStr As String) As String

        Dim url As String = ""
        Dim EnCrpt As New Datasealing

        Try
            If Trim(URLStr) = "" Then
                Return ""
            Else
                Return EnCrpt.GetEncryptedData(URLStr.Substring(0, URLStr.Length))
            End If

        Catch ex As Exception
            Throw ex
        End Try

    End Function

    Public Function DecrptQueryString_AllURL(ByVal EQrystr As String) As String
        Dim url As String
        Dim EnCrpt As New Datasealing

        Try
            If Trim(EQrystr) = "" Then
                Return ""

            Else
                url = "&" & EnCrpt.GetDecryptedData(EQrystr)
                Return url
            End If

        Catch ex As Exception
            'Throw ex

            'Dim ObjElog As LoggerService
            'ObjElog = LoggerService.gtInstance
            'ObjElog.write2LogFile("DecrptQueryString_AllURL", Now() & "-- URL:" & EQrystr)

        End Try

    End Function

    Public Function EncrptString(ByVal Str As String) As String

        Dim EnCrpt As New Datasealing

        Try
            If Trim(Str) = "" Then
                Return ""
            Else
                Return EnCrpt.GetEncryptedData(Str.Substring(0, Str.Length))
            End If

        Catch ex As Exception
            Throw ex
        End Try

    End Function


    Public Function DecrptString(ByVal ENCstr As String) As String

        Dim EnCrpt As New Datasealing

        Try
            If Trim(ENCstr) = "" Then
                Return ""
            Else
                Return EnCrpt.GetDecryptedData(ENCstr)
            End If

        Catch ex As Exception
            Throw ex
        End Try

    End Function

    Public Function DecrptString_MySql(ByVal ENCstr As String) As String

        Dim EnCrpt As New Datasealing

        Try
            If Trim(ENCstr) = "" Then
                Return ""
            Else
                Return EnCrpt.GetDecryptedData(ENCstr)
            End If

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Ex-DecrptString_MySql", Now() & "-- URL:" & ENCstr)

            Return "NA"
        End Try

    End Function

    Public Function FindDeviceType(ByVal userAgent As String) As Integer
        Dim u As String = userAgent 'Request.ServerVariables("HTTP_USER_AGENT")
        Dim b As New Regex("android|avantgo|blackberry|blazer|compal|elaine|fennec|hiptop|iemobile|ip(hone|od)|iris|kindle|lge |maemo|midp|mmp|opera m(ob|in)i|palm( os)?|phone|p(ixi|re)\/|plucker|pocket|psp|symbian|treo|up\.(browser|link)|vodafone|wap|windows (ce|phone)|xda|xiino", RegexOptions.IgnoreCase)
        Dim v As New Regex("1207|6310|6590|3gso|4thp|50[1-6]i|770s|802s|a wa|abac|ac(er|oo|s\-)|ai(ko|rn)|al(av|ca|co)|amoi|an(ex|ny|yw)|aptu|ar(ch|go)|as(te|us)|attw|au(di|\-m|r |s )|avan|be(ck|ll|nq)|bi(lb|rd)|bl(ac|az)|br(e|v)w|bumb|bw\-(n|u)|c55\/|capi|ccwa|cdm\-|cell|chtm|cldc|cmd\-|co(mp|nd)|craw|da(it|ll|ng)|dbte|dc\-s|devi|dica|dmob|do(c|p)o|ds(12|\-d)|el(49|ai)|em(l2|ul)|er(ic|k0)|esl8|ez([4-7]0|os|wa|ze)|fetc|fly(\-|_)|g1 u|g560|gene|gf\-5|g\-mo|go(\.w|od)|gr(ad|un)|haie|hcit|hd\-(m|p|t)|hei\-|hi(pt|ta)|hp( i|ip)|hs\-c|ht(c(\-| |_|a|g|p|s|t)|tp)|hu(aw|tc)|i\-(20|go|ma)|i230|iac( |\-|\/)|ibro|idea|ig01|ikom|im1k|inno|ipaq|iris|ja(t|v)a|jbro|jemu|jigs|kddi|keji|kgt( |\/)|klon|kpt |kwc\-|kyo(c|k)|le(no|xi)|lg( g|\/(k|l|u)|50|54|e\-|e\/|\-[a-w])|libw|lynx|m1\-w|m3ga|m50\/|ma(te|ui|xo)|mc(01|21|ca)|m\-cr|me(di|rc|ri)|mi(o8|oa|ts)|mmef|mo(01|02|bi|de|do|t(\-| |o|v)|zz)|mt(50|p1|v )|mwbp|mywa|n10[0-2]|n20[2-3]|n30(0|2)|n50(0|2|5)|n7(0(0|1)|10)|ne((c|m)\-|on|tf|wf|wg|wt)|nok(6|i)|nzph|o2im|op(ti|wv)|oran|owg1|p800|pan(a|d|t)|pdxg|pg(13|\-([1-8]|c))|phil|pire|pl(ay|uc)|pn\-2|po(ck|rt|se)|prox|psio|pt\-g|qa\-a|qc(07|12|21|32|60|\-[2-7]|i\-)|qtek|r380|r600|raks|rim9|ro(ve|zo)|s55\/|sa(ge|ma|mm|ms|ny|va)|sc(01|h\-|oo|p\-)|sdk\/|se(c(\-|0|1)|47|mc|nd|ri)|sgh\-|shar|sie(\-|m)|sk\-0|sl(45|id)|sm(al|ar|b3|it|t5)|so(ft|ny)|sp(01|h\-|v\-|v )|sy(01|mb)|t2(18|50)|t6(00|10|18)|ta(gt|lk)|tcl\-|tdg\-|tel(i|m)|tim\-|t\-mo|to(pl|sh)|ts(70|m\-|m3|m5)|tx\-9|up(\.b|g1|si)|utst|v400|v750|veri|vi(rg|te)|vk(40|5[0-3]|\-v)|vm40|voda|vulc|vx(52|53|60|61|70|80|81|83|85|98)|w3c(\-| )|webc|whit|wi(g |nc|nw)|wmlb|wonu|x700|xda(\-|2|g)|yas\-|your|zeto|zte\-", RegexOptions.IgnoreCase)
        If b.IsMatch(u) Or v.IsMatch(Left(u, 4)) Then

            Return 2 '"MOBILE"

        Else

            Return 1 '"PC"

        End If
    End Function

    Public Function FindOSAndVersion(ByVal userAgent As String, ByRef userContext As UserContext)

        Try



            Dim UA As String = userAgent 'Request.ServerVariables("HTTP_USER_AGENT")

            'Dim UA As String = "Mozilla/5.0 (Mobile; Windows Phone 8.1; Android 4.0; ARM; Trident/7.0; Touch; rv:11.0; IEMobile/11.0; NOKIA; Lumia 625) like iPhone OS 7_0_3 Mac OS X AppleWebKit/537 (KHTML, like Gecko) Mobile Safari/537"
            ' Dim UA As String = "Mozilla/5.0 (Linux; U; Android 4.3; en-us; GT-I9300 Build/JSS15J) AppleWebKit/534.30 (KHTML, like Gecko) Version/4.0 Mobile Safari/534.30"

            'Mozilla/5.0 (Linux; Android 5.1; Nexus 5 Build/LMY47I) AppleWebKit/537.36 (KHTML, like Gecko) Version/4.0 Chrome/40.0.0.0 Mobile Safari/537.36
            'Dim UA As String = "Mozilla/5.0 (Android; Mobile; rv:37.0) Gecko/37.0 Firefox/37.0"
            ' Dim UA As String = "Mozilla/5.0 (Symbian/3; Series60/5.3 NokiaN8-00/111.040.1511; Profile/MIDP-2.1 Configuration/CLDC-1.1 ) AppleWebKit/535.1 (KHTML, like Gecko) NokiaBrowser/8.3.1.4 Mobile Safari/535.1 3gpp-gba"

            Dim mobileOS As String = ""
            Dim mobileOSver As String = ""
            Dim uaindex As Integer


            '------------ START find the mobile OS -----------
            If UA.Contains("Windows Phone") Then
                mobileOS = "Windows"
                uaindex = UA.IndexOf("Windows Phone ")

            ElseIf UA.Contains("iPad") Or UA.Contains("iPhone") Then
                mobileOS = "iOS"
                uaindex = UA.IndexOf("OS ")

            ElseIf UA.Contains("Android") Then

                mobileOS = "Android"
                uaindex = UA.IndexOf("Android ")

            ElseIf UA.Contains("BlackBerry") Then

                mobileOS = "BlackBerry"
                uaindex = UA.IndexOf("BlackBerry ")

            ElseIf UA.Contains("Symbian") Then
                mobileOS = "Symbian"
                uaindex = UA.IndexOf("Series")

            ElseIf UA.Contains("Windows") Then
                mobileOS = "Windows OS"
                '  uaindex = UA.IndexOf("Series")
            Else
                mobileOS = "Unknown"
            End If
            '------------ END find the mobile OS -----------

            '------------ START find the mobile version -----------
            If (mobileOS = "Windows" And uaindex > -1) Then
                mobileOSver = UA.Substring(uaindex + 14, 3)

            ElseIf (mobileOS = "iOS" And uaindex > -1) Then
                mobileOSver = UA.Substring(uaindex + 3, 3)
                mobileOSver = mobileOSver.Replace("_", ".")

            ElseIf (mobileOS = "Android" And uaindex > -1) Then
                mobileOSver = UA.Substring(uaindex + 8, 5)
                mobileOSver = mobileOSver.Replace(";", "")
                mobileOSver = mobileOSver.Replace(" ", "")

            ElseIf UA.Contains("BlackBerry") Then
                mobileOSver = UA.Substring(uaindex + 11, 4)

            ElseIf UA.Contains("Symbian") Then
                mobileOSver = UA.Substring(uaindex + 6, 6)

            ElseIf mobileOS = "Windows OS" Then
                mobileOSver = "NA"
            Else
                mobileOSver = "Unknown"
            End If
            '------------ END find the mobile version -----------

            If mobileOS = "Unknown" Then
                userContext.item("mobos") = "Unknown"
                userContext.item("mobver") = "Unknown"
            Else
                userContext.item("mobos") = mobileOS
                userContext.item("mobver") = mobileOSver
            End If

            userContext.item("ua") = UA
        Catch ex As Exception
            userContext.item("mobos") = "Unknown"
            userContext.item("mobver") = "Unknown"
            userContext.item("ua") = "NA"
        End Try

    End Function

    Public Function ValidateCoupon(ByVal input As String) As Boolean

        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = UCase(objSysConfig.GetConfig("AllowInputsInCoupons"))

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- Coupons is EMPTY." & vbCrLf)

            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- ""AllowInputsInCoupons"" Varible_Name not added in the ""Config"" table." & vbCrLf)

            Return False
        End If

        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                Return False
            End If
        Next
        Return True

    End Function


    Public Function ValidatePasspotNo(ByVal input As String) As Boolean

        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = UCase(objSysConfig.GetConfig("AllowInputsInPassportNo"))

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- Coupons is EMPTY." & vbCrLf)

            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- ""AllowInputsInPassportNo"" Varible_Name not added in the ""Config"" table." & vbCrLf)

            Return False
        End If

        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                Return False
            End If
        Next
        Return True

    End Function


    Public Function ValidateBulkCoupon(ByVal input As String) As Boolean

        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = UCase(objSysConfig.GetConfig("AllowInputsInBulkCoupons"))

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- Coupons is EMPTY." & vbCrLf)

            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- ""AllowInputsInBulkCoupons"" Varible_Name not added in the ""Config"" table." & vbCrLf)

            Return False
        End If

        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                Return False
            End If
        Next
        Return True

    End Function

    Public Function ValidateRoomNo(ByVal input As String) As Boolean

        Dim objSysConfig As New CSysConfig

        Dim AllowInput As String = objSysConfig.GetConfig("AllowInputsInRoomNo")

        input = input.Trim()


        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- Room Number is EMPTY." & vbCrLf)

            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- ""AllowInputsInRoomNo"" Varible_Name not added in the ""Config"" table." & vbCrLf)

            Return False
        End If


        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                Return False
            End If
        Next
        Return True

    End Function

    Public Function ValidateCountryCode(ByVal input As String, ByVal RN As String) As Boolean

        Dim objSysConfig As New CSysConfig

        Dim AllowInput As String = objSysConfig.GetConfig("AllowInputsInCountryCode")

        input = input.Trim()


        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- CountryCode is EMPTY." & vbCrLf)

            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- ""AllowInputsInCountryCode"" Varible_Name not added in the ""Config"" table." & vbCrLf)

            Return False
        End If

        If Not IsNumeric(input) Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- Mobile Number should be numeric -- MobileNo: " & input & vbCrLf)

            Return False
        End If


        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                Return False
            End If
        Next
        Return True

    End Function

    Public Function ValidateMobileNo(ByVal input As String) As Boolean


        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = objSysConfig.GetConfig("AllowInputsInMobileNo")

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- MobileNo is EMPTY." & vbCrLf)

            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- ""AllowInputsInMobileNo"" Varible_Name not added in the ""Config"" table." & vbCrLf)

            Return False
        End If

        If input.Length < 10 Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- Mobile Number less then 10 digit -- MobileNo: " & input & vbCrLf)
            Return False
        End If


        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                Return False
            End If
        Next
        Return True

    End Function

    Public Function ValidateMobileNo(ByVal input As String, ByVal RN As String, ByRef ErrorCode As String) As Boolean


        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = objSysConfig.GetConfig("AllowInputsInMobileNo")

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- MobileNo is EMPTY." & vbCrLf)
            ErrorCode = 1
            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- ""AllowInputsInMobileNo"" Varible_Name not added in the ""Config"" table." & vbCrLf)
            ErrorCode = 2
            Return False

        End If

        If input.Length < 10 Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- Mobile Number less then 10 digit -- MobileNo: " & input & vbCrLf)
            ErrorCode = 3
            Return False
        End If


        If input.Contains("+") Or input.Contains(" ") Then

            If input.Contains("+") And input.Length = "13" Then

            ElseIf input.Contains("+") And input.Length = "14" Then
            Else
                Return False
            End If
           

        ElseIf input.Length = "11" Then
            Dim FirstNumber As String = ""
            FirstNumber = Mid(input, 1, 1)
            If FirstNumber <> "0" Then
                Return False
            End If
        ElseIf input.Length <> "10" Then
            Return False
        End If



        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                ErrorCode = 5
                Return False
            End If
        Next
        Return True

    End Function


    Public Function ValidateSeatNo(ByVal input As String, ByVal SeatNo As String, ByRef ErrorCode As String) As Boolean


        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = objSysConfig.GetConfig("AllowInputsInSeatNo")

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- SeatNo. is EMPTY." & vbCrLf)
            ErrorCode = 1
            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(SeatNo, Now() & " --- ""AllowInputsInSeatNo"" Varible_Name not added in the ""Config"" table." & vbCrLf)
            ErrorCode = 2
            Return False

        End If

        If input.Length < 2 Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(SeatNo, Now() & " --- SeatNo. should be 2 digit -- SeatNo: " & input & vbCrLf)
            ErrorCode = 3
            Return False
        End If

        If input.Length > 4 Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(SeatNo, Now() & " --- SeatNo. maximum 4 digit -- SeatNo: " & input & vbCrLf)
            ErrorCode = 4
            Return False
        End If


        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                ErrorCode = 5
                Return False
            End If
        Next

        If input.Length = "2" Then

            Dim First As String = ""
            Dim Second As String = ""
            First = Mid(input, 1, 1)

            Second = Mid(input, 2, 1)

            If Not IsNumeric(First) Then
                ErrorCode = 6
                Return False
            End If

            If IsNumeric(Second) Then
                ErrorCode = 6
                Return False
            End If
        End If

        If input.Length = "3" Then

            Dim First As String = ""
            Dim Second As String = ""
            Dim Third As String = ""

            First = Mid(input, 1, 1)
            Second = Mid(input, 2, 1)
            Third = Mid(input, 3, 1)

            If Not IsNumeric(First) Then
                ErrorCode = 7
                Return False
            End If


            If Not IsNumeric(Second) Then
                ErrorCode = 7
                Return False
            End If

            If IsNumeric(Third) Then
                ErrorCode = 7
                Return False
            End If

        End If


        If input.Length = "4" Then

            Dim First As String = ""
            Dim Second As String = ""
            Dim Third As String = ""
            Dim Fourth As String = ""

            First = Mid(input, 1, 1)
            Second = Mid(input, 2, 1)
            Third = Mid(input, 3, 1)
            Fourth = Mid(input, 4, 1)

            If Not IsNumeric(First) Then
                ErrorCode = 8
                Return False
            End If


            If Not IsNumeric(Second) Then
                ErrorCode = 8
                Return False
            End If


            If Not IsNumeric(Third) Then
                ErrorCode = 8
                Return False
            End If

            If IsNumeric(Fourth) Then
                ErrorCode = 8
                Return False
            End If

        End If


        Return True

    End Function

    Public Function ValidateMobileNo_India(ByVal input As String, ByVal RN As String, ByRef ErrorCode As String) As Boolean


        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = objSysConfig.GetConfig("AllowInputsInMobileNo")

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- MobileNo is EMPTY." & vbCrLf)
            ErrorCode = 1
            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- ""AllowInputsInMobileNo"" Varible_Name not added in the ""Config"" table." & vbCrLf)
            ErrorCode = 2
            Return False

        End If

        If input.Contains("+") Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- + not allowed in front of mobile no.: " & input & vbCrLf)
            ErrorCode = 5
            Return False
        End If

        Dim GetFirstval As String = input.Substring(0, 1)

        If GetFirstval = "0" Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- ZERO not allowed in front of mobile no.: " & input & vbCrLf)
            ErrorCode = 4
            Return False
        End If

        If input.Length <> 10 Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- Mobile Number should be 10 digit -- MobileNo: " & input & vbCrLf)
            ErrorCode = 3
            Return False
        End If


        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                ErrorCode = 6
                Return False
            End If
        Next
        Return True

    End Function

    Public Function ValidateMobileNo_Int(ByVal input As String, ByVal RN As String, ByRef ErrorCode As String) As Boolean


        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = objSysConfig.GetConfig("AllowInputsInMobileNo")

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- MobileNo is EMPTY." & vbCrLf)
            ErrorCode = 1
            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- ""AllowInputsInMobileNo"" Varible_Name not added in the ""Config"" table." & vbCrLf)
            ErrorCode = 2
            Return False

        End If


        If input.Contains("+") Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- + not allowed in front of mobile no.: " & input & vbCrLf)
            ErrorCode = 6
            Return False
        End If

        Dim GetFirstval As String = input.Substring(0, 1)

        If GetFirstval = "0" Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- ZERO not allowed in front of mobile no.: " & input & vbCrLf)
            ErrorCode = 7
            Return False
        End If

        If Not IsNumeric(input) Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- Mobile Number should be numeric -- MobileNo: " & input & vbCrLf)
            ErrorCode = 4
            Return False
        End If

        If input.Length < 5 Or input.Length > 15 Then ' < 5 or >15
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile(RN, Now() & " --- Mobile Number less then 10 digit -- MobileNo: " & input & " -- length:" & input.Length & vbCrLf)
            ErrorCode = 3
            Return False
        End If


        'If input.Contains("+") Or input.Contains(" ") Then

        '    If input.Contains("+") And input.Length = "13" Then

        '    ElseIf input.Contains("+") And input.Length = "14" Then
        '    Else
        '        Return False
        '    End If


        'ElseIf input.Length = "11" Then
        '    Dim FirstNumber As String = ""
        '    FirstNumber = Mid(input, 1, 1)
        '    If FirstNumber <> "0" Then
        '        Return False
        '    End If
        'ElseIf input.Length <> "10" Then
        '    Return False
        'End If



        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                ErrorCode = 5
                Return False
            End If
        Next
        Return True

    End Function

    Public Function ValidateRegCode(ByVal input As String) As Boolean

        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = objSysConfig.GetConfig("AllowInputsInRegCode")

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- RegCode is EMPTY." & vbCrLf)

            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- ""AllowInputsInRegCode"" Varible_Name not added in the ""Config"" table." & vbCrLf)

            Return False
        End If

        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                Return False
            End If
        Next
        Return True

    End Function

    Public Function ValidateLastName(ByVal input As String) As Boolean

        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = UCase(objSysConfig.GetConfig("AllowInputsInLastName"))

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- LastName is EMPTY." & vbCrLf)

            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- ""AllowInputsInLastName"" Varible_Name not added in the ""Config"" table." & vbCrLf)

            Return False
        End If

        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                Return False
            End If
        Next
        Return True

    End Function


    Public Function ValidateSecurePassword(ByVal input As String) As Boolean

        Dim objSysConfig As New CSysConfig
        Dim AllowInput As String = UCase(objSysConfig.GetConfig("AllowInputsInSecurePwd"))

        input = input.Trim()

        If input = "" Then

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- SecurePwd is EMPTY." & vbCrLf)

            Return False
        End If

        If AllowInput = Nothing Or UCase(AllowInput) = "NULL" Then
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("Error", Now() & " --- ""AllowInputsInSecurePwd"" Varible_Name not added in the ""Config"" table." & vbCrLf)

            Return False
        End If

        Dim i As Integer
        Dim Get_char As String
        Dim specialchar As String = AllowInput

        For i = 1 To input.Length
            Get_char = Mid(input, i, 1)
            If specialchar.IndexOf(Get_char) = -1 Then
                Return False
            End If
        Next
        Return True

    End Function

    ''' <summary>
    ''' Generate Unique ID used for Serialize and DeSerialize 
    ''' </summary>
    ''' <param name="MAC">MAC Address</param>
    ''' <returns>Unique ID</returns>

    Public Function GenerateUniqueId(ByVal MAC As String) As String

        If MAC <> Nothing Then
            MAC = MAC.Replace("-", "")
            MAC = MAC.Replace(":", "")
        End If

        Dim GetDate As String = Now.ToString("ddMMyyyyHHmmssfff")
        GenerateUniqueId = MAC & GetDate
        Return GenerateUniqueId

    End Function

    ''' <summary>
    ''' Find the Remaining Time with help of logintime and current time
    ''' </summary>
    ''' <param name="Ctime"></param>
    ''' <param name="Itime"></param>
    ''' <param name="Otime"></param>
    ''' <param name="Etime"></param>
    ''' <param name="Ptime"></param>
    ''' <returns></returns>
    ''' <remarks></remarks>
    Public Function remainingTime(ByVal Ctime As DateTime, ByVal Itime As DateTime, ByVal Otime As DateTime, ByVal Etime As DateTime, ByVal Ptime As Long) As Long
        Dim I2CSec, CrO2Esec, RSec, UsageSec As Long
        If Otime = #1/1/1970# Then
            I2CSec = DateDiff(DateInterval.Second, Itime, Ctime)
            'CrO2Esec = DateDiff(DateInterval.Second, Ctime, Etime)
            RSec = Ptime - I2CSec
        Else
            UsageSec = DateDiff(DateInterval.Second, Itime, Otime)
            CrO2Esec = DateDiff(DateInterval.Second, Ctime, Etime)
            RSec = Ptime - UsageSec
            If RSec > CrO2Esec Then RSec = CrO2Esec
        End If
        If RSec < 0 Then Return 0
        Return RSec
    End Function

    Public Function MobileApps(ByVal User_agent As String, ByVal URL As String) As String

        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        ObjElog.write2LogFile("MobileApps", Now() & " --- Step-1 (Default page) User Agent: " & User_agent & vbCrLf)

        ObjElog.write2LogFile("MobileApps", Now() & " --- Step-1 (Default page) User request URL: " & URL & vbCrLf)

        Dim MobURL As String = ""
        If URL.Contains("?") Then
            Dim str As String()
            str = Split(URL, "?")
            MobURL = str(1)
        Else
            MobURL = URL
        End If

        Dim MobileAppSMSUrl As String = ConfigurationManager.AppSettings("MobileAppSMSURL")

        Dim str_xmlresponse As String
        str_xmlresponse = "<Microsense>" & _
        "<SMSURL>" & MobileAppSMSUrl & "?" & MobURL & "</SMSURL>" & _
        "</Microsense>"
        ObjElog.write2LogFile("MobileApps", Now() & " --- Step-2 (Default page) XML response: " & str_xmlresponse & vbCrLf)

        Return str_xmlresponse

        'Response.Clear()
        'Response.Write(str_xmlresponse)
        'Response.ContentType = "text/xml"
        'Response.End()
    End Function

    Public Function GenerateOTP(ByVal MAC As String, ByVal T_OTPLen As String) As String


        '--- OTP Len = "4" means MAC=1, DATE=1, AutoGen number =2  EX: 4567
        '--- OTP Len = "5" means MAC=2, DATE=2, AutoGen number =1  EX: 45678
        '--- OTP Len = "6" means MAC=2, DATE=2, AutoGen number =2  EX: 456789
        '--- OTP Len = "7" means MAC=2, DATE=2, AutoGen number =3  EX: 3474345
        '--- OTP Len ABOVE "7" means MAC=3, DATE=3, AutoGen number =3  EX: 123456789

        Dim OTPLen As Integer = 0
        Try

            If String.IsNullOrEmpty(T_OTPLen) Then
                OTPLen = 6
            Else
                OTPLen = T_OTPLen
            End If


            Dim MACAddr As String = String.Empty
            Dim OTP As String = ""


            Dim StrLen As Integer = 0
            If OTPLen = 5 Or OTPLen = 6 Or OTPLen = 7 Then
                StrLen = 2
            ElseIf OTPLen = 4 Then
                StrLen = 1
            Else
                StrLen = 3
            End If

            '---------- START GET OTP value from MAC ----------
            If Not String.IsNullOrEmpty(MAC) Then

                Dim collection As MatchCollection = Regex.Matches(MAC, "\d")
                For Each m As Match In collection
                    MACAddr += m.ToString()
                Next

                MACAddr = MACAddr.Substring(0, StrLen)
            End If
            '---------- END GET OTP value from MAC ----------

            '---------- START GET OTP value from DATE ----------
            Dim InputMAC As String = Now()
            Dim T_Date As String = String.Empty
            Dim collection1 As MatchCollection = Regex.Matches(InputMAC, "\d")
            For Each m As Match In collection1
                T_Date += m.ToString()
            Next

            T_Date = T_Date.Substring(0, StrLen)

            '---------- END GET OTP value from DATE ----------

            '------------ START Generate Randam number -----------
            Dim rand As Random = New Random
            Dim newpassword As String = ""
            Dim pwdcharacter As String = ""
            Dim j As Integer

            If OTPLen = 5 Then
                StrLen = StrLen - 1
            ElseIf OTPLen = 4 Or OTPLen = 7 Then
                StrLen = StrLen + 1
            End If

            For j = 1 To StrLen

                pwdcharacter = rand.Next(1, 9)
                newpassword = newpassword & pwdcharacter
            Next
            '------------ START Generate Randam number -----------

            OTP = MACAddr & T_Date & newpassword

            Return OTP

        Catch ex As Exception

        End Try


    End Function

End Class
