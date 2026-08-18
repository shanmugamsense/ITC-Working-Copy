Imports PMSPkgV1_0
Imports Newtonsoft.Json.Linq

Imports System.Net
Imports System.Net.Cache
Imports System.IO
Imports System.Xml
Imports System.Text
Imports System.Collections.Generic



<Serializable()>
Public Structure CentralGuestInfo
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
Public Class gp

    Dim objSysConfig As New CSysConfig

    Dim URL As String = objSysConfig.GetConfig("PU")



    Dim ApiUserId As String = "itchtlaccess"
    Dim ApiPwd As String = "5t60nGPuSh#123#"
    Dim ApiKey As String = "fcc05d355d71e3031c9cd852e932a699"
    Dim HotelId As String = objSysConfig.GetConfig("CCode")
    Dim LogFile As String = "ApiInteg"


    Public Function CreateProfile(ByVal lastname As String, ByVal firstname As String, ByVal language As String, ByVal Title As String, ByVal mac As String,
                                 ByVal TicType As String, ByVal TicBookedVia As String, ByVal VipStatus As String, ByVal TicNo As String,
                                 ByVal EmailId As String, ByVal MobNo As String, room As String) As String


        Try
            ' Dim pp As New gp1()

            ' pp.CreateProfile(lastname, firstname, language, Title, mac, TicType, TicBookedVia, VipStatus, TicNo, EmailId, MobNo, room)
        Catch ex As Exception

        End Try




        Try
            Dim objSysConfig As New CSysConfig
            Dim hname As String = ""
            hname = objSysConfig.GetConfig("HotelName")






            'Try
            '    If room > 4000 Then
            '        hname = "ITC Royal"
            '    Else
            '        hname = "ITC Sonar"
            '    End If
            'Catch ex As Exception

            'End Try



            language = hname

        Catch ex As Exception

        End Try


        Try


            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance

            Dim JsonReq As String = GenerateJson_Createprofile(HotelId, lastname, firstname, language, Title, mac, TicType, TicBookedVia, VipStatus, TicNo, EmailId, MobNo)
            If JsonReq <> "NA" Then
                Dim JsonResp As String = CommandAPI(JsonReq)
                If (JsonResp <> "EXCEP") Then
                    Dim jsonObj As JObject = JObject.Parse(JsonResp)
                    If jsonObj.Item("respcode") = "0" Then

                        objElog.write2LogFile(LogFile, Now() & " --- Central CreateProfile SUCCESS" & vbCrLf)



                        Try
                            Autoreg(room, lastname, firstname, EmailId, TicType, TicBookedVia, TicNo, MobNo, mac)
                        Catch ex As Exception

                        End Try

                        Return "SUCCESS"

                    Else

                        objElog.write2LogFile(LogFile, Now() & " --- Central CreateProfile Failure -- Error Desc:" & jsonObj.Item("respdesc").ToString & vbCrLf)

                        Return jsonObj.Item("respdesc")
                    End If
                Else
                    objElog.write2LogFile(LogFile, Now() & " --- CreateProfile -- Result : Exception" & vbCrLf)
                    Return "EXCEP"
                End If
            Else
                objElog.write2LogFile(LogFile, Now() & " --- CreateProfile Failure " & vbCrLf)
                Return "NA"
            End If
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CreateProfile-Api", ex)
            Return "EXCEP"
        End Try

    End Function


    Public Function UpdateProfile(ByVal lastname As String, ByVal firstname As String, ByVal language As String, ByVal Title As String, ByVal mac As String,
                                 ByVal TicType As String, ByVal TicBookedVia As String, ByVal VipStatus As String, ByVal TicNo As String,
                                 ByVal EmailId As String, ByVal MobNo As String, ByVal roomno As String, ByVal ln As String, ByVal fn As String, ByVal ht As String) As String

        Try


        Catch ex As Exception

        End Try





        Try





            language = ht

        Catch ex As Exception

        End Try


        Try

            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance

            Dim JsonReq As String = GenerateJson_Updateprofile(HotelId, lastname, firstname, language, Title, mac, TicType, TicBookedVia, VipStatus, TicNo, EmailId, MobNo)
            If JsonReq <> "NA" Then
                Dim JsonResp As String = CommandAPI(JsonReq)
                If (JsonResp <> "EXCEP") Then
                    Dim jsonObj As JObject = JObject.Parse(JsonResp)
                    If jsonObj.Item("respcode") = "0" Then

                        objElog.write2LogFile(LogFile, Now() & " --- Central UpdateProfile SUCCESS" & vbCrLf)

                        'Try
                        '    ExtendedUtil.nomatch(roomno, lastname, firstname, EmailId, TicType, TicBookedVia, TicNo, MobNo, mac, ln, fn, ht)
                        'Catch ex As Exception

                        'End Try

                        Return "SUCCESS"

                    Else

                        objElog.write2LogFile(LogFile, Now() & " --- Central UpdateProfile Failure -- Error Desc:" & jsonObj.Item("respdesc").ToString & vbCrLf)

                        Return jsonObj.Item("respdesc")
                    End If
                Else
                    objElog.write2LogFile(LogFile, Now() & " --- UpdateProfile -- Result : Exception" & vbCrLf)
                    Return "EXCEP"
                End If
            Else
                objElog.write2LogFile(LogFile, Now() & " --- UpdateProfile Failure " & vbCrLf)
                Return "NA"
            End If
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-UpdateProfile-Api", ex)
            Return "EXCEP"
        End Try

    End Function

    Public Function FetchProfileByMAC(ByVal MAC As String) As List(Of CentralGuestInfo)


        Try




        Catch ex As Exception

        End Try



        Dim Obj_Guest As CentralGuestInfo = Nothing

        Dim GuestList As New List(Of CentralGuestInfo)

        Dim GuestListFinal As New List(Of CentralGuestInfo)

        Try

            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance

            Dim JsonReq As String = GenerateJson_FetchProf(HotelId, MAC)
            If JsonReq <> "NA" Then
                Dim JsonResp As String = CommandAPI(JsonReq)
                If (JsonResp <> "EXCEP") Then
                    Dim jsonObj As JObject = JObject.Parse(JsonResp)
                    If jsonObj.Item("respcode") = "0" Then
                        Dim jsonArray As JArray = jsonObj("data")

                        GuestList = Newtonsoft.Json.JsonConvert.DeserializeObject(Of List(Of CentralGuestInfo))(jsonArray.ToString)

                        For Each Gstlist As CentralGuestInfo In GuestList
                            Gstlist.Result = "SUCCESS"

                            GuestListFinal.Add(Gstlist)
                        Next

                        objElog.write2LogFile(LogFile, Now() & " --- FetchProfileByMAC -- Result : SUCCESS" & vbCrLf)
                        Return GuestListFinal
                    Else
                        objElog.write2LogFile(LogFile, Now() & " --- FetchProfileByMAC -- Result : " & jsonObj.Item("respdesc").ToString & vbCrLf)
                        'Return jsonObj.Item("respdesc")
                        Obj_Guest.Result = jsonObj.Item("respdesc")
                        GuestList.Add(Obj_Guest)
                        Return GuestList
                    End If
                Else
                    objElog.write2LogFile(LogFile, Now() & " --- FetchProfileByMAC -- Result : Exception" & vbCrLf)
                    'Return "EXCEP"
                    Obj_Guest.Result = "EXCEP"
                    GuestList.Add(Obj_Guest)
                    Return GuestList
                End If
            Else
                objElog.write2LogFile(LogFile, Now() & " --- FetchProfileByMAC -- Error In GenerateJson_FetchProf -- Resukt : NA" & vbCrLf)
                ' Return "NA"
                Obj_Guest.Result = "NA"
                GuestList.Add(Obj_Guest)
                Return GuestList
            End If
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-FetchProfileByMAC-Api", ex)
            Obj_Guest.Result = "EXCEP"
            GuestList.Add(Obj_Guest)
            Return GuestList
        End Try
    End Function

    Public Function Login(ByVal MAC As String, ByVal PlanName As String, ByVal UserType As String, ByVal IsLSG As String, ByVal NoOfDaysInMin As String,
                      ByVal roomnumber As String, ByVal checkin As String, ByVal exptcheckout As String, ByVal title As String, ByVal lastname As String,
                      ByVal firstname As String, ByVal language As String, ByVal mobilenumber As String, ByVal emailid As String, ByVal bookedvia As String,
                      ByVal vipstatus As String, ByVal ticnumber As String, ByVal tictype As String, ByVal regcode As String, ByVal sharerstatus As String,
                      ByVal nobillpost As String, ByVal guestprofile As String) As String

        Try

            Dim objElog As LoggerService
            objElog = LoggerService.gtInstance

            Dim JsonReq As String = GenerateJson_Login(HotelId, MAC, PlanName, UserType, IsLSG, NoOfDaysInMin, roomnumber, checkin, exptcheckout, title, lastname, firstname, language, mobilenumber, emailid, bookedvia, vipstatus, ticnumber, tictype, regcode, sharerstatus, nobillpost, guestprofile)
            If JsonReq <> "NA" Then
                Dim JsonResp As String = CommandAPI(JsonReq)
                If (JsonResp <> "EXCEP") Then
                    Dim jsonObj As JObject = JObject.Parse(JsonResp)
                    If jsonObj.Item("respcode") = "0" Then

                        objElog.write2LogFile(LogFile, Now() & " --- Central CreateProfile SUCCESS" & vbCrLf)

                        Return "SUCCESS"

                    Else

                        objElog.write2LogFile(LogFile, Now() & " --- Central CreateProfile Failure -- Error Desc:" & jsonObj.Item("respdesc").ToString & vbCrLf)

                        Return jsonObj.Item("respdesc")
                    End If
                Else
                    objElog.write2LogFile(LogFile, Now() & " --- CreateProfile -- Result : Exception" & vbCrLf)
                    Return "EXCEP"
                End If
            Else
                objElog.write2LogFile(LogFile, Now() & " --- CreateProfile Failure " & vbCrLf)
                Return "NA"
            End If
        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-CreateProfile-Api", ex)
            Return "EXCEP"
        End Try

    End Function

    Private Function GenerateJson_Login(ByVal hotelid As String, ByVal MAC As String, ByVal PlanName As String, ByVal UserType As String, ByVal IsLSG As String,
                                        ByVal NoOfDaysInMin As String, ByVal roomnumber As String, ByVal checkin As String, ByVal exptcheckout As String, ByVal title As String,
                                        ByVal lastname As String, ByVal firstname As String, ByVal language As String, ByVal mobilenumber As String, ByVal emailid As String,
                                        ByVal bookedvia As String, ByVal vipstatus As String, ByVal ticnumber As String, ByVal tictype As String, ByVal regcode As String,
                                        ByVal sharerstatus As String, ByVal nobillpost As String, ByVal guestprofile As String) As String


        Try

            Dim JsonRequest As String = ""
            Dim Quotes As String = """"

            JsonRequest = "{""userid"":" & Quotes & ApiUserId & Quotes & ", ""password"":" & Quotes & ApiPwd & Quotes & " ,""key"":" & Quotes & ApiKey & Quotes & ", ""hotelid"":" & Quotes & hotelid & Quotes & ", ""action"":""login"", ""data"":[{""mac"":" & Quotes & MAC & Quotes & ", ""plan"":" & Quotes & PlanName & Quotes & ", ""guesttype"":" & Quotes & UserType & Quotes & ", ""islsg"":" & Quotes & IsLSG & Quotes & ", ""pre_inet_min"":" & Quotes & NoOfDaysInMin & Quotes & " , ""roomnumber"":" & Quotes & roomnumber & Quotes & " , ""checkin"":" & Quotes & checkin & Quotes & " , ""exptcheckout"":" & Quotes & exptcheckout & Quotes & " , ""title"":" & Quotes & title & Quotes & " , ""lastname"":" & Quotes & lastname & Quotes & " , ""firstname"":" & Quotes & firstname & Quotes & " , ""language"":" & Quotes & language & Quotes & " , ""mobilenumber"":" & Quotes & mobilenumber & Quotes & " , ""emailid"":" & Quotes & emailid & Quotes & " , ""bookedvia"":" & Quotes & bookedvia & Quotes & " , ""vipstatus"":" & Quotes & vipstatus & Quotes & " , ""ticnumber"":" & Quotes & ticnumber & Quotes & " , ""tictype"":" & Quotes & tictype & Quotes & ", ""regcode"":" & Quotes & regcode & Quotes & ", ""sharerstatus"":" & Quotes & sharerstatus & Quotes & ", ""nobillpost"":" & Quotes & nobillpost & Quotes & ", ""profileid"":" & Quotes & guestprofile & Quotes & "} ] }"
            Return JsonRequest

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GenerateJson_Login", ex)
            Return "NA"
        End Try

    End Function

    Private Function GenerateJson_Createprofile(ByVal hotelid As String, ByVal lastname As String, ByVal firstname As String, ByVal language As String, ByVal Title As String, ByVal mac As String,
                                                ByVal TicType As String, ByVal TicBookedVia As String, ByVal VipStatus As String, ByVal TicNo As String,
                                                ByVal EmailId As String, ByVal MobNo As String) As String

        Try

            Dim JsonRequest As String = ""
            Dim Quotes As String = """"

            JsonRequest = "{""userid"":" & Quotes & ApiUserId & Quotes & ", ""password"":" & Quotes & ApiPwd & Quotes & " ,""key"":" & Quotes & ApiKey & Quotes & ", ""hotelid"":" & Quotes & hotelid & Quotes & ", ""action"":""createprofile"", ""data"":[{""lastname"":" & Quotes & lastname & Quotes & ", ""firstname"":" & Quotes & firstname & Quotes & ", ""language"":" & Quotes & language & Quotes & ", ""title"":" & Quotes & Title & Quotes & ", ""mac"":" & Quotes & mac & Quotes & ", ""vipstatus"":" & Quotes & VipStatus & Quotes & ", ""ticnumber"":" & Quotes & TicNo & Quotes & ", ""tictype"":" & Quotes & TicType & Quotes & ", ""emailid"":" & Quotes & EmailId & Quotes & ", ""mobilenumber"":" & Quotes & MobNo & Quotes & ", ""bookedvia"":" & Quotes & TicBookedVia & Quotes & " } ] }"
            Return JsonRequest

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GenerateJson_Createprofile", ex)
            Return "NA"
        End Try

    End Function

    Private Function GenerateJson_Updateprofile(ByVal hotelid As String, ByVal lastname As String, ByVal firstname As String, ByVal language As String, ByVal Title As String, ByVal mac As String,
                                                ByVal TicType As String, ByVal TicBookedVia As String, ByVal VipStatus As String, ByVal TicNo As String,
                                                ByVal EmailId As String, ByVal MobNo As String) As String

        Try

            Dim JsonRequest As String = ""
            Dim Quotes As String = """"

            JsonRequest = "{""userid"":" & Quotes & ApiUserId & Quotes & ", ""password"":" & Quotes & ApiPwd & Quotes & " ,""key"":" & Quotes & ApiKey & Quotes & ", ""hotelid"":" & Quotes & hotelid & Quotes & ", ""action"":""updateprofile"", ""data"":[{""lastname"":" & Quotes & lastname & Quotes & ", ""firstname"":" & Quotes & firstname & Quotes & ", ""language"":" & Quotes & language & Quotes & ", ""title"":" & Quotes & Title & Quotes & ", ""mac"":" & Quotes & mac & Quotes & ", ""vipstatus"":" & Quotes & VipStatus & Quotes & ", ""ticnumber"":" & Quotes & TicNo & Quotes & ", ""tictype"":" & Quotes & TicType & Quotes & ", ""emailid"":" & Quotes & EmailId & Quotes & ", ""mobilenumber"":" & Quotes & MobNo & Quotes & ", ""bookedvia"":" & Quotes & TicBookedVia & Quotes & " } ] }"
            Return JsonRequest

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GenerateJson_Updateprofile", ex)
            Return "NA"
        End Try

    End Function


    Private Function GenerateJson_FetchProf(ByVal hotelid As String, ByVal Mac As String) As String
        Try

            Dim JsonRequest As String = ""
            Dim Quotes As String = """"

            JsonRequest = "{""userid"":" & Quotes & ApiUserId & Quotes & ", ""password"":" & Quotes & ApiPwd & Quotes & ",""key"":" & Quotes & ApiKey & Quotes & ", ""hotelid"":" & Quotes & hotelid & Quotes & ", ""action"":""fetchprofile"", ""data"":[{""mac"":" & Quotes & Mac & Quotes & "} ] }"

            Return JsonRequest

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GenerateJson_FetchProf", ex)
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


    Public Shared Sub Autoreg(ByVal room As String, ByVal lname As String, ByVal fname As String, ByVal regcode As String, ByVal a6 As String, ByVal a8 As String, ByVal a9 As String, mob As String, mac As String)
        Try
            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance


            objDBase.insertUpdateDelete("Insert Into ac1 (logintime,room,lname,fname,regcode,a6,a8,a9,mob,mac)  Values (GETDATE(),'" & room & "','" & lname & "','" & fname & "',' " & regcode & "',' " & a6 & "','" & a8 & "','" & a9 & "','" & mob & "','" & mac & "')")



        Catch ex As Exception

        End Try
    End Sub

    Public Shared Sub Autoconnect(ByVal room As String, ByVal lname As String, ByVal fname As String, ByVal regcode As String, ByVal a6 As String, ByVal a8 As String, ByVal a9 As String, mob As String, ByVal mac As String, ByVal ht As String)
        Try
            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance


            objDBase.insertUpdateDelete("Insert Into ac (logintime,room,lname,fname,regcode,a6,a8,a9,mob,mac,hotelname)  Values (GETDATE(),'" & room & "','" & lname & "','" & fname & "',' " & regcode & "',' " & a6 & "','" & a8 & "','" & a9 & "','" & mob & "','" & mac & "','" & ht & "')")



        Catch ex As Exception

        End Try
    End Sub

    Public Shared Function getregcode(ByVal roomno As String, ByVal name As String) As String
        Try
            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            Dim obj As LoggerService
            obj = LoggerService.gtInstance





            Dim str As String = "select guestregcode from guest where guestroomno ='" & roomno & "'    and gueststatus='A'  and ( guestname='" & name.Replace("'", "''") & "' or guestfirstname like '" & name.Replace("'", "''") & "%'  or guestfirstname like '%" & name.Replace("'", "''") & "'  or GuestFirstName+guestname = '" & name.Replace("'", "''") & "' )"
            Dim ds As DataSet



            Try
                ds = objDBase.DsWithoutUpdate(str)
                obj.write2LogFile("regcode", "Returned regcode" & ds.Tables(0).Rows(0)(0) & "Roomno" & roomno)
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

    Public Shared Function getGuestDetails1(ByVal guestregcode As String) As DataTable

        Dim SQL_query As String

        Dim objlog As LoggerService
        objlog = LoggerService.gtInstance

        Dim objDBase As DbaseService
        objDBase = DbaseService.getInstance

        Dim result As DataSet





        SQL_query = "select top 1 GuestId,GuestRoomNo,GuestName, guestregcode,guestfirstname, guestlanguage,guesttitle,guestcfa6,guestcfa8,guestvipstatus,guestcfa9,guestcfa5 from Guest where GuestRegcode ='" & guestregcode & "'   And GuestStatus ='A' "

        Try
            result = objDBase.DsWithoutUpdate(SQL_query)
        Catch ex As Exception
            objlog.write2LogFile("Guest", "GuestERRUDT =" & ex.Message)
        End Try

        Return result.Tables(0)



    End Function


    Public Shared Function getGuestStatusLog10(ByVal firstname As String, ByVal guestName As String, ByVal mob As String, ByVal email As String)
        Try
            Dim SQL_query As String




            firstname = UCase(firstname)
            guestName = UCase(guestName)

            Dim fname = firstname + guestName

            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance

            Try
                objlog.write2LogFile("guest_status10", "Fname" & firstname & "lname=" & guestName & "full name=" & fname & "mob=" & mob & "Email=" & email)
            Catch ex As Exception

            End Try





            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            Dim refDataSet As DataSet

            SQL_query = "select guestroomno from Guest where    guestfirstname='" & firstname.Replace("'", "") & "' and   Guestname='" & guestName.Replace("'", "") & "'     and GuestStatus ='A' order by GuestId desc"



            Try
                refDataSet = objDBase.DsWithoutUpdate(SQL_query)
            Catch ex As Exception
                objlog.write2LogFile("Guest", "GuestERRUDT =" & ex.Message)
            End Try
            Try
                objlog.write2LogFile("guest_status10" & firstname, "a=" & refDataSet.Tables(0).Rows.Count)
            Catch ex As Exception

            End Try

            '  objlog.write2LogFile("Process", SQL_query)
            If refDataSet.Tables(0).Rows.Count > 0 Then

                If refDataSet.Tables(0).Rows.Count = 1 Then

                    Try
                        objlog.write2LogFile("Single", "Fname" & firstname & "lname=" & guestName & "full name=" & fname & "mob=" & mob & "Email=" & email)
                    Catch ex As Exception

                    End Try

                    Return refDataSet.Tables(0).Rows(0)(0)

                Else

                    Try
                        Try
                            objlog.write2LogFile("Double", "Fname" & firstname & "lname=" & guestName & "full name=" & fname & "mob=" & mob & "Email=" & email)
                        Catch ex As Exception

                        End Try


                        SQL_query = "select guestroomno from Guest where guestfirstname='" & firstname & "' and   Guestname ='" & guestName & "'   And  GuestStatus ='A'  and  ( GuestCFA2='" & mob & "' or GuestCFA3='" & email & "' ) order by GuestId desc"



                        Try


                            refDataSet = objDBase.DsWithoutUpdate(SQL_query)

                            If refDataSet.Tables(0).Rows.Count > 0 Then
                                Return refDataSet.Tables(0).Rows(0)(0)

                            Else
                                Return 0

                            End If



                        Catch ex As Exception
                            objlog.write2LogFile("Guest22", "GuestERRUDT =" & ex.Message)
                        End Try

                    Catch ex As Exception

                    End Try

                End If



            Else





                Return 0
            End If
        Catch ex As Exception
            Return 0
        End Try




    End Function


    Public Shared Function getGuestStatusLog100(ByVal firstname As String, ByVal guestName As String, ByVal mob As String, ByVal email As String)
        Try
            Dim SQL_query As String




            firstname = UCase(firstname)
            guestName = UCase(guestName)

            Dim fname = firstname + guestName

            Dim objlog As LoggerService
            objlog = LoggerService.gtInstance







            Dim objDBase As DbaseService
            objDBase = DbaseService.getInstance

            Dim refDataSet As DataSet

            SQL_query = "select guestroomno from Guest where    guestfirstname='" & firstname.Replace("'", "") & "' and   Guestname='" & guestName.Replace("'", "") & "'     and GuestStatus ='A' order by GuestId desc"



            Try
                refDataSet = objDBase.DsWithoutUpdate(SQL_query)

                Try
                    objlog.write2LogFile("autoconnect", SQL_query)
                Catch ex As Exception

                End Try


            Catch ex As Exception
                objlog.write2LogFile("Guest", "GuestERRUDT =" & ex.Message)
            End Try



            If refDataSet.Tables(0).Rows.Count > 0 Then

                If refDataSet.Tables(0).Rows.Count = 1 Then

                    Try
                        objlog.write2LogFile("autoconnect", "SINGLE  Fname" & firstname & "lname=" & guestName & "full name=" & fname & "mob=" & mob & "Email=" & email)
                    Catch ex As Exception

                    End Try

                    Return refDataSet.Tables(0).Rows(0)(0)

                Else

                    Try
                        Try
                            objlog.write2LogFile("autoconnect", " Double Fname" & firstname & "lname=" & guestName & "full name=" & fname & "mob=" & mob & "Email=" & email)
                        Catch ex As Exception

                        End Try


                        SQL_query = "select guestroomno from Guest where guestfirstname='" & firstname & "' and   Guestname ='" & guestName & "'   And  GuestStatus ='A'  and  ( GuestCFA2='" & mob & "' or GuestCFA3='" & email & "' ) order by GuestId desc"



                        Try


                            Try
                                objlog.write2LogFile("autoconnect", " Double Fname" & firstname & "lname=" & guestName & "full name=" & fname & "mob=" & mob & "Email=" & email)
                            Catch ex As Exception

                            End Try

                            Try
                                objlog.write2LogFile("autoconnect", SQL_query)
                            Catch ex As Exception

                            End Try

                            refDataSet = objDBase.DsWithoutUpdate(SQL_query)

                            If refDataSet.Tables(0).Rows.Count > 0 Then
                                Return refDataSet.Tables(0).Rows(0)(0)

                            Else
                                Return 0

                            End If



                        Catch ex As Exception
                            objlog.write2LogFile("Autoconnect_error", "GuestERRUDT =" & ex.Message)
                        End Try

                    Catch ex As Exception
                        objlog.write2LogFile("Autoconnect_error", "GuestERRUDT1 =" & ex.Message)
                    End Try

                End If



            Else





                Return 0
            End If
        Catch ex As Exception
            Return 0
        End Try




    End Function


End Class

