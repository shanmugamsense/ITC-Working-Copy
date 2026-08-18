Public Enum nomadixCommand
    ADD
    AUTHORIZE
    DELETE
    QUERY
End Enum

Public Class NdxGatewayResults
    Inherits GatewayResults

    Dim nasId As String
    Dim respIP As String

    Sub New()
        MyBase.New()

        nasId = ""
        respIP = ""
    End Sub

    Sub New(ByVal XMLResponse As String)

        Me.New()

        Dim ndxGtResponse As Hashtable

        ndxGtResponse = ndxResponseParser(XMLResponse, nomadixCommand.ADD)

        initResults(ndxGtResponse)
        ndxGtResponse.Clear()
    End Sub

    Protected Overrides Sub initResults(ByRef ndxGtResponse As Hashtable)
        nasId = ndxGtResponse.Item("nomadixId")
        respIP = ndxGtResponse.Item("ndxResponseIP")

        'ndxGtResponse.Remove("nomadixId")
        'ndxGtResponse.Remove("nomadixIP")

        MyBase.initResults(ndxGtResponse)
    End Sub


    ReadOnly Property ndxNasId() As String
        Get
            Return nasId
        End Get
    End Property

    ReadOnly Property ndxResponseIP() As String
        Get
            Return respIP
        End Get
    End Property

    Public Shared Function ndxResponseParser(ByVal ndxXMLResponse As String, ByVal ndxCommand As nomadixCommand) As Hashtable
        Dim rStatus, rNasId, rRespIP, rErrorCode, rErrorMessage, rDataVal, rMAC, _
                rRoomNo, rPassword, rUserName, rExpireTime, rExpTimeUnits, rPayMethod, rUserStatus As String

        Dim ndxGtResponse As New Hashtable

        rStatus = "" : rErrorCode = "" : rErrorMessage = "" : rDataVal = "-1" : rNasId = "" : rRespIP = "" : rMAC = ""
        rRoomNo = "" : rPassword = "" : rUserName = "" : rExpireTime = "-1" : rExpTimeUnits = "-1" : rPayMethod = ""

        If ndxXMLResponse = "TimedOut" Then
            rStatus = ndxXMLResponse
            rErrorMessage = ndxXMLResponse
            rErrorCode = "-1"

        ElseIf ndxXMLResponse <> "" Then
            Dim ObjXMLParser As New MSXML2.DOMDocument
            ObjXMLParser.async = False
            ObjXMLParser.loadXML(ndxXMLResponse)

            rStatus = ObjXMLParser.documentElement.attributes(0).text
            rNasId = ObjXMLParser.documentElement.attributes(1).text
            rRespIP = ObjXMLParser.documentElement.attributes(2).text

            If UCase(rStatus) = "OK" Then

                Select Case ndxCommand
                    Case nomadixCommand.AUTHORIZE
                        rUserStatus = ObjXMLParser.getElementsByTagName("STATUS").item(0).text
                        rPayMethod = ObjXMLParser.getElementsByTagName("PAYMENT_METHOD").item(0).text
                        rErrorCode = "0"
                        rErrorMessage = rUserStatus

                    Case nomadixCommand.QUERY
                        rMAC = ObjXMLParser.getElementsByTagName("MAC_ADDR").item(0).text
                        rUserName = ObjXMLParser.getElementsByTagName("USER_NAME").item(0).text
                        rPassword = ObjXMLParser.getElementsByTagName("PASSWORD").item(0).text
                        rExpireTime = ObjXMLParser.getElementsByTagName("EXPIRY_TIME").item(0).text
                        rExpTimeUnits = ObjXMLParser.getElementsByTagName("EXPIRY_TIME").item(0).attributes(0).text
                        rRoomNo = ObjXMLParser.getElementsByTagName("ROOM_NUMBER").item(0).text
                        rPayMethod = ObjXMLParser.getElementsByTagName("PAYMENT_METHOD").item(0).text
                        rDataVal = ObjXMLParser.getElementsByTagName("DATA_VOLUME").item(0).text
                        rErrorCode = "0"
                        rErrorMessage = "Success"
                    Case Else
                        rErrorCode = "0"
                        rErrorMessage = "Success"

                End Select


            Else
                rErrorCode = ObjXMLParser.getElementsByTagName("ERROR_NUM").item(0).text
                rErrorMessage = ObjXMLParser.getElementsByTagName("ERROR_DESC").item(0).text
            End If

        Else
            rStatus = "Nomdix Response is Empty"

        End If

        ndxGtResponse.Add("gtStatus", rStatus)
        ndxGtResponse.Add("gtErrorNo", rErrorCode)
        ndxGtResponse.Add("gtErrorMessage", rErrorMessage)
        ndxGtResponse.Add("gtDataVal", "-1")
        ndxGtResponse.Add("nomadixId", rNasId)
        ndxGtResponse.Add("ndxResponseIP", rRespIP)
        ndxGtResponse.Add("ndxUserStatus", rUserStatus)
        ndxGtResponse.Add("ndxPayMethod", rPayMethod)
        ndxGtResponse.Add("ndxUserName", rUserName)
        ndxGtResponse.Add("ndxRoomNo", rRoomNo)
        ndxGtResponse.Add("ndxPassword", rPassword)
        ndxGtResponse.Add("ndxExpireTime", rExpireTime)
        ndxGtResponse.Add("ndxExpTimeUnits", rExpTimeUnits)
        ndxGtResponse.Add("ndxDataValume", rDataVal)

        Return ndxGtResponse

    End Function
End Class

Public Class NdxAuthGatewayResults
    Inherits NdxGatewayResults

    Dim userStatus As String
    Dim payMethod As String

    Sub New()
        MyBase.New()

        userStatus = ""
        payMethod = ""
    End Sub

    Sub New(ByVal XMLResponse As String)
        Me.New()

        Dim ndxGtResponse As Hashtable

        ndxGtResponse = ndxResponseParser(XMLResponse, nomadixCommand.AUTHORIZE)
        userStatus = ndxGtResponse.Item("ndxUserStatus")
        payMethod = ndxGtResponse.Item("ndxPayMethod")

        'ndxGtResponse.Remove("ndxUserStatus")
        'ndxGtResponse.Remove("ndxPayMethod")

        MyBase.initResults(ndxGtResponse)
        ndxGtResponse.Clear()

    End Sub

    ReadOnly Property ndxUserStatus() As String
        Get
            Return userStatus
        End Get
    End Property

    ReadOnly Property ndxPayMethod() As String
        Get
            Return payMethod
        End Get
    End Property
End Class

Public Class NdxQueryGatewayResults
    Inherits NdxGatewayResults

    Dim MAC As String
    Dim userName As String
    Dim password As String
    Dim expTime, expUnits As String
    Dim roomNo As String
    Dim payMethod As String
    Dim dataval As String

    Sub New()
        MyBase.New()
        MAC = ""
        userName = ""
        password = ""
        expTime = ""
        expUnits = ""
        roomNo = ""
        payMethod = ""
        dataval = ""
    End Sub

    Sub New(ByVal XMLResponse As String)

        Me.New()

        Dim ndxGtResponse As Hashtable

        ndxGtResponse = ndxResponseParser(XMLResponse, nomadixCommand.QUERY)
        userName = ndxGtResponse.Item("ndxUserName")
        password = ndxGtResponse.Item("ndxPassword")
        expTime = ndxGtResponse.Item("ndxExpireTime")
        expUnits = ndxGtResponse.Item("ndxExpTimeUnits")
        roomNo = ndxGtResponse.Item("ndxRoomNo")
        payMethod = ndxGtResponse.Item("ndxPayMethod")
        dataval = ndxGtResponse.Item("ndxDataValume")

        MyBase.initResults(ndxGtResponse)
        ndxGtResponse.Clear()
    End Sub

    ReadOnly Property ndxMachineId()
        Get
            Return MAC
        End Get
    End Property

    ReadOnly Property ndxUserName() As String
        Get
            Return userName
        End Get
    End Property

    ReadOnly Property ndxPassword() As String
        Get
            Return password
        End Get
    End Property

    ReadOnly Property ndxExpireTime() As String
        Get
            Return expTime
        End Get
    End Property

    ReadOnly Property ndxExpUnits() As String
        Get
            Return expUnits
        End Get
    End Property

    ReadOnly Property ndxRoomNo() As String
        Get
            Return roomNo
        End Get
    End Property

    ReadOnly Property ndxPayMethod() As String
        Get
            Return payMethod
        End Get
    End Property

    ReadOnly Property ndxDateVolume() As String
        Get
            Return dataval
        End Get
    End Property
End Class

Public Class Nomadix
    'Private nomadixIPAddress As String
    Protected nomadixIPAddress As String
    'Private nomadixPortNo As String
    Protected nomadixPortNo As String

    'Logging purpose
    Protected logroom As String

    Sub New()
        Dim ObjSysConfig As New CSysConfig
        nomadixIPAddress = ObjSysConfig.GetConfig("NomadixIP")
        nomadixPortNo = ObjSysConfig.GetConfig("NomadixPort")
    End Sub

    Sub New(ByVal ndxIP As String, Optional ByVal ndxPort As String = "1111")
        nomadixIPAddress = ndxIP
        nomadixPortNo = ndxPort
    End Sub

    Public ReadOnly Property NomadixIP() As String
        Get
            Return nomadixIPAddress
        End Get
    End Property

    Public ReadOnly Property NomadixPort() As String
        Get
            Return nomadixPortNo
        End Get
    End Property

    Public ReadOnly Property NomadixCMDURL() As String
        Get
            Return "http://" & nomadixIPAddress & ":" & NomadixPort & "/usg/command.xml"
        End Get
    End Property

    Protected Function execute(ByVal XMLCommand As String) As String
        Dim ObjXMLParser As New MSXML2.DOMDocument
        Dim ObjXMLCom As New MSXML2.XMLHTTP
        Dim ObjElog As LoggerService

        ObjXMLParser.async = False
        ObjXMLParser.loadXML(XMLCommand)

        'Logging Nomadix Transcation Started(1/2)
        ObjElog = LoggerService.gtInstance
        ObjElog.write2LogFile(logroom, "================== Nomadix Command Started ==================" & vbCrLf _
                                & Now() & " Nomadix URL: " & NomadixCMDURL & vbCrLf _
                                & "--------------------  Nomadix Command: " & XMLCommand)
        'Logging Nomadix Transcation Stopped(1/2)

        Try
            ObjXMLCom.open("POST", NomadixCMDURL, False)
            ObjXMLCom.send(ObjXMLParser)

            'Logging Nomadix Transcation Started(2/2)
            ObjElog.write2LogFile(logroom, Now() & "--Nomadix Response: " & ObjXMLCom.responseText & vbCrLf & vbCrLf _
                                    & "================== Nomadix Command Ended ==================" & vbCrLf & vbCrLf)
            'Logging Nomadix Transcation Stopped(2/2)

            Return ObjXMLCom.responseText

        Catch ex As Exception
            ObjElog.writeExceptionLogFile(logroom, ex)
            Return "TimedOut"

        Finally
            ObjXMLParser = Nothing
            ObjXMLCom = Nothing
        End Try
    End Function

    Protected Function addMAC(ByVal userContext As UserContext) As NdxGatewayResults
        Dim XMLCommand, planTime, planAmount, userName, ndxResponse, ExtraTime As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan
        Dim Bandwidthup, Bandwidthdown As Long
        Dim objSysConfig As New CSysConfig
        Dim NomadixUserDisplay As String

        NomadixUserDisplay = objSysConfig.GetConfig("NomadixUserDisplay")

        If UCase(NomadixUserDisplay) = "R" Then
            userName = userContext.userId & "_" & Now.ToString("ddMMyyyyHHmmssfff")
        ElseIf UCase(NomadixUserDisplay) = "N" Then
            userName = userContext.guestName & "_" & Now.ToString("ddMMyyyyHHmmssfff")
        Else
            userName = userContext.userId & "_" & userContext.guestName & "_" & Now.ToString("ddMMyyyyHHmmssfff")
        End If



        If UCase(IPType) = "PRIVATE" Then
            IPType = ""
        Else
            IPType = UCase(IPType)
        End If

        If UserContext.item("accessgrant") Is Nothing Then

            If UserContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                ObjPlan.getPlaninfo(UserContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                ObjPlan.getPlaninfo(UserContext.selectedPlanId)

            End If


            With ObjPlan
                planTime = .planTime
                planAmount = .planAmount
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN

            End With
            '------------START Extra Time Get from Config Table

            ExtraTime = objSysConfig.GetConfig("ExtraTime")
            planTime = Convert.ToInt32(planTime) + Convert.ToInt32(ExtraTime)

            '------------END Extra Time Get from Config Table

        Else

            If UserContext.item("accessgrant") Then
                planTime = UserContext.item("remainingtime")
                planAmount = 0.0
            Else
                planTime = UserContext.item("remainingtime")
                planAmount = 0.0
            End If

            ObjPlan.getPlaninfo(UserContext.item("planid"))
            With ObjPlan
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
            End With

        End If


        '-------------------- START Enable Default Access Time ---------------------------
        Dim IsEnableGtDftAccess As String = objSysConfig.GetConfig("IsEnableGtDftAccess")
        If UCase(IsEnableGtDftAccess) = "YES" And userContext.item("usertype") = EUSERTYPE.ROOM Then
            planTime = objSysConfig.GetConfig("GtDftAccessTime")
        End If
        '-------------------- END Enable Default Access Time -----------------------------

        XMLCommand = "<USG COMMAND='USER_ADD' MAC_ADDR='" & UserContext.machineId & "'>" & _
                            "<USER_NAME >" & userName & "</USER_NAME>" & _
                            "<PASSWORD></PASSWORD>" & _
                            "<EXPIRY_TIME UNITS='SECONDS'>" & planTime & "</EXPIRY_TIME>" & _
                            "<ROOM_NUMBER>" & UserContext.roomNo & "</ROOM_NUMBER>" & _
                            "<PAYMENT_METHOD>ROOM_OPEN</PAYMENT_METHOD>" & _
                            "<IP_TYPE>" & IPType & "</IP_TYPE>" & _
                            "<CONFIRMATION></CONFIRMATION>" & _
                            "<PAYMENT>" & planAmount & "</PAYMENT>" & _
                      "</USG>"


        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)
    End Function

    Protected Function addMACwithBW(ByVal userContext As UserContext) As NdxGatewayResults
        Dim XMLCommand, planTime, planAmount, userName, ndxResponse, ExtraTime As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan
        Dim Bandwidthup, Bandwidthdown As String
        Dim IsPublicIp As Boolean = False
        Dim objSysConfig As New CSysConfig
        Dim NomadixUserDisplay As String

        NomadixUserDisplay = objSysConfig.GetConfig("NomadixUserDisplay")

        If UCase(NomadixUserDisplay) = "R" Then
            userName = userContext.userId & "_" & Now.ToString("ddMMyyyyHHmmssfff") & "_" & userContext.machineId
        ElseIf UCase(NomadixUserDisplay) = "N" Then
            userName = userContext.guestName & "_" & Now.ToString("ddMMyyyyHHmmssfff") & "_" & userContext.machineId
        Else
            userName = userContext.userId & "_" & userContext.guestName & "_" & Now.ToString("ddMMyyyyHHmmssfff")
        End If


        If UCase(IPType) = "PRIVATE" Then
            IPType = ""
        Else
            IPType = UCase(IPType)
        End If


        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else

                If userContext.item("isextradevlogin") = "YES" Then
                    ObjPlan.getPlaninfo(userContext.item("extradevbwplanid")) 'If come from Extra device login page, get Bandwidth from earlier login
                Else
                    ObjPlan.getPlaninfo(userContext.selectedPlanId)
                End If


            End If

            With ObjPlan
                planTime = .planTime
                planAmount = .planAmount
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
                IsPublicIp = .isPublicIPPlan
            End With


            '-------------- START Promo code bandwidth for Contract wifi user ---------------

            Dim IsEnablePromoCode As String
            IsEnablePromoCode = Trim(objSysConfig.GetConfig("IsEnablePromoCode"))

            If UCase(IsEnablePromoCode) = "YES" Then

                If userContext.item("compbandwidth") <> "" Or userContext.item("compbandwidth") <> Nothing Then
                    Bandwidthup = userContext.item("compbandwidth")
                    Bandwidthdown = Bandwidthup

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " --  Bandwidth Set as :" & userContext.item("compbandwidth") & vbCrLf)
                End If
               
            End If
            '-------------- END Promo code bandwidth for Contract wifi user ---------------

            '-------------- START Give access based on CheckInTime and CheckOutTime ---------------
            Dim IsFindGuestNoOfStay As String = Trim(objSysConfig.GetConfig("IsFindGuestNoOfStay"))

            'If UCase(IsFindGuestNoOfStay) = "YES" Then
            '    If userContext.item("guestcfa0") <> "" Then
            '        Dim NoofDays As Integer = userContext.item("noofdays")
            '        planTime = NoofDays * 86400
            '    End If
            'End If

            If UCase(IsFindGuestNoOfStay) = "YES" And userContext.item("usertype") = EUSERTYPE.ROOM Then

                If userContext.item("disablenoofstay") <> "YES" Then ' IF Enable "IsFindGuestNoOfStay" but another VLAN in same setup not provide this feature

                    Dim NoofDays As String = userContext.item("noofdays")
                    Dim T_NoofDays As Integer

                    If NoofDays = "" Or NoofDays = Nothing Then
                        T_NoofDays = 1
                    Else
                        T_NoofDays = CInt(NoofDays)
                    End If

                    planTime = T_NoofDays * 86400
                End If

            End If
            '-------------- END Give Access based on CheckInTime and CheckOutTime ---------------

            '-------------- START If LSG Plan Duration ---------------

            Dim LSGPlanId As Long = objSysConfig.GetConfig("LongStayPlanId")

            If userContext.selectedPlanId = LSGPlanId Then
                Dim NoofDays As Integer = userContext.item("noofdays")
                planTime = NoofDays * 86400
                planAmount = userContext.item("billamount")
            End If
            '-------------- END If LSG Plan Duration ---------------

            '------------START Extra Time Get from Config Table

            ExtraTime = objSysConfig.GetConfig("ExtraTime")
            planTime = Convert.ToInt32(planTime) + Convert.ToInt32(ExtraTime)

            '------------END Extra Time Get from Config Table

            'If UCase(IsFindGuestNoOfStay) = "YES" And userContext.item("usertype") = EUSERTYPE.ROOM Then
            '    '----------- START set "IP_TYPE" as 'Private' or 'Public' AND Set Unlimited bandwidth Internet ------------
            '    If IsPublicIp = True Then
            '        IPType = "Public"
            '        'planTime = 0 '--------- Internet access upto checkout time like (2 days, 3 days, etc )
            '    Else
            '        IPType = "Private"
            '    End If
            '    '----------- END set "IP_TYPE" as 'Private' or 'Public' AND Set Unlimited bandwidth Internet ------------
            'Else
            '    '----------- START set "IP_TYPE" as 'Private' or 'Public' AND Set Unlimited bandwidth Internet ------------
            '    If IsPublicIp = True Then
            '        IPType = "Public"
            '        planTime = 0 '--------- SET Unlimited Access
            '    Else
            '        IPType = "Private"
            '    End If
            '    '----------- END set "IP_TYPE" as 'Private' or 'Public' AND Set Unlimited bandwidth Internet ------------
            'End If

            '----------- START set "IP_TYPE" as 'Private' or 'Public' AND Set Unlimited bandwidth Internet ------------
            If IsPublicIp = True Then
                IPType = "Public"
                planTime = 0 '--------- SET Unlimited Access
            Else
                IPType = "Private"
            End If
            '----------- END set "IP_TYPE" as 'Private' or 'Public' AND Set Unlimited bandwidth Internet ------------

        Else

            If userContext.item("accessgrant") Then
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            Else
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            End If

            If userContext.item("isextradevlogin") = "YES" Then
                ObjPlan.getPlaninfo(userContext.item("extradevbwplanid")) 'If come from Extra device login page, get Bandwidth from earlier login
            Else
                ObjPlan.getPlaninfo(userContext.item("planid"))

            End If

            With ObjPlan
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
                IsPublicIp = .isPublicIPPlan
            End With

            'Dim IsFindGuestNoOfStay As String = Trim(objSysConfig.GetConfig("IsFindGuestNoOfStay"))

            '----------- START set "IP_TYPE" as 'Private' or 'Public' AND Set Unlimited bandwidth Internet ------------
            'If UCase(IsFindGuestNoOfStay) = "YES" And userContext.item("usertype") = EUSERTYPE.ROOM Then

            '    If IsPublicIp = True Then
            '        IPType = "Public"
            '        'planTime = 0 '--------- Internet access upto checkout time like (2 days, 3 days, etc )
            '    Else
            '        IPType = "Private"
            '    End If
            'Else
            '    If IsPublicIp = True Then
            '        IPType = "Public"
            '        planTime = 0 '--------- SET Unlimited Access
            '    Else
            '        IPType = "Private"
            '    End If
            'End If

            '----------- START set "IP_TYPE" as 'Private' or 'Public' AND Set Unlimited bandwidth Internet ------------
            If IsPublicIp = True Then
                IPType = "Public"
                planTime = 0 '--------- SET Unlimited Access
            Else
                IPType = "Private"
            End If
            '----------- END set "IP_TYPE" as 'Private' or 'Public' AND Set Unlimited bandwidth Internet ------------

            '-------------- START Promo code bandwidth for Contract wifi user ---------------

            Dim IsEnablePromoCode As String
            IsEnablePromoCode = Trim(objSysConfig.GetConfig("IsEnablePromoCode"))

            If UCase(IsEnablePromoCode) = "YES" Then

                If userContext.item("companycode") <> "" Or userContext.item("companycode") <> Nothing Then
                    Dim objLogInOut As LogInOutService
                    objLogInOut = LogInOutService.getInstance
                    Bandwidthup = objLogInOut.GetBandwidth(userContext.item("companycode"))
                    Bandwidthdown = Bandwidthup

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " --  Bandwidth Set as :" & Bandwidthup & vbCrLf)
                End If

            End If
            '-------------- END Promo code bandwidth for Contract wifi user ---------------

            '-------------- START SPLIT the total bandwidth to all device for a guest (Ex :2048 as total BW, split 2 device, each device 1024)
            'If userContext.item("splitbandwidth") = "YES" Then

            Dim EnableSplitBandwidth As String = Trim(objSysConfig.GetConfig("SplitBandwidth"))

            If UCase(EnableSplitBandwidth) = "YES" Then
                If userContext.item("isnewmac") = "YES" Or userContext.item("isnewmac") = "NO" Then
                    Dim ClngBandwidth As Long = CLng(Bandwidthup)
                    Dim devCount As Integer = CInt(userContext.item("devcnt"))

                    Bandwidthup = ClngBandwidth / devCount
                    Bandwidthup = FormatNumber(Bandwidthup, 0)

                    Bandwidthup = Bandwidthup.Replace(",", "")
                    Bandwidthdown = Bandwidthup

                    Dim ObjElog As LoggerService
                    ObjElog = LoggerService.gtInstance
                    ObjElog.write2LogFile(userContext.roomNo, Now() & " --  Total MAC :" & devCount & " -- Split Bandwidth:" & Bandwidthdown & vbCrLf)


                End If
            End If
         
            '-------------- END SPLIT the total bandwidth to all device for a guest (Ex :2048 as total BW, split 2 device, each device 1024)
        End If

        Dim PMSVersion As String = objSysConfig.GetConfig("PMSVersion")

        If PMSVersion = "2.3.8" Then
            If ObjPlan.planTime < 86400 Then
                planTime = objSysConfig.GetConfig("Dft24hrsAccessTime")
            End If
        End If

        '-------------------- START Enable Default Access Time ---------------------------
        Dim IsEnableGtDftAccess As String = objSysConfig.GetConfig("IsEnableGtDftAccess")
        If UCase(IsEnableGtDftAccess) = "YES" And userContext.item("usertype") = EUSERTYPE.ROOM Then
            planTime = objSysConfig.GetConfig("GtDftAccessTime")
        End If
        '-------------------- END Enable Default Access Time -----------------------------



        XMLCommand = "<USG COMMAND='USER_ADD' MAC_ADDR='" & userContext.machineId & "'>" & _
                            "<USER_NAME >" & userName & "</USER_NAME>" & _
                            "<PASSWORD></PASSWORD>" & _
                            "<EXPIRY_TIME UNITS='SECONDS'>" & planTime & "</EXPIRY_TIME>" & _
                            "<ROOM_NUMBER>" & userContext.roomNo & "</ROOM_NUMBER>" & _
                            "<PAYMENT_METHOD>ROOM_OPEN</PAYMENT_METHOD>" & _
                            "<IP_TYPE>" & IPType & "</IP_TYPE>" & _
                            "<CONFIRMATION></CONFIRMATION>" & _
                            "<PAYMENT>" & planAmount & "</PAYMENT>" & _
                            "<BANDWIDTH_MAX_UP>" & Bandwidthup & "</BANDWIDTH_MAX_UP>" & _
                            "<BANDWIDTH_MAX_DOWN>" & Bandwidthdown & "</BANDWIDTH_MAX_DOWN>" & _
                      "</USG>"


        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)
    End Function

    Protected Function addMAC_ADC(ByVal userContext As UserContext) As NdxGatewayResults
        Dim XMLCommand, userName, ndxResponse, password As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan


        XMLCommand = "<MADC CMD='RADIUSLOGIN'>" & _
                                "<SUB_USER_NAME>" & userName & "</SUB_USER_NAME>" & _
                                "<SUB_PASSWORD>" & password & "</SUB_PASSWORD>" & _
                                "<SUB_MAC>" & userContext.machineId & "</SUB_MAC>" & _
                                "<SUB_SES_UNID>" & userContext.machineId & "</SUB_SES_UNID>" & _
                                "<SUB_PORTAL_ID>" & userContext.machineId & "</SUB_PORTAL_ID>" & _
                                "<SUB_TRANS_ID>" & userContext.machineId & "</SUB_TRANS_ID>" & _
                      "</MADC>"


        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)
    End Function

    Protected Function RadiusLogin(ByVal userContext As UserContext) As NdxGatewayResults
        Dim XMLCommand, planTime, planAmount, userName, password, ndxResponse, ExtraTime As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan
        Dim Bandwidthup, Bandwidthdown As Long
        Dim objSysConfig As New CSysConfig
        Dim Objlog As LoggerService

        Try

            userName = userContext.item("aduserid")
            password = userContext.item("adpassword")

            If UCase(IPType) = "PRIVATE" Then
                IPType = ""
            Else
                IPType = UCase(IPType)
            End If

            If userContext.item("accessgrant") Is Nothing Then

                If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

                Else
                    ObjPlan.getPlaninfo(userContext.selectedPlanId)

                End If


                With ObjPlan
                    planTime = .planTime
                    planAmount = .planAmount
                    Bandwidthup = .planBWUP
                    Bandwidthdown = .planBWDN

                End With
                '------------START Extra Time Get from Config Table

                ExtraTime = objSysConfig.GetConfig("ExtraTime")
                planTime = Convert.ToInt32(planTime) + Convert.ToInt32(ExtraTime)

                '------------END Extra Time Get from Config Table

            Else

                If userContext.item("accessgrant") Then
                    planTime = userContext.item("remainingtime")
                    planAmount = 0.0
                Else
                    planTime = userContext.item("remainingtime")
                    planAmount = 0.0
                End If

                ObjPlan.getPlaninfo(userContext.item("planid"))
                With ObjPlan
                    Bandwidthup = .planBWUP
                    Bandwidthdown = .planBWDN
                End With

            End If

            XMLCommand = "<USG COMMAND='RADIUS_LOGIN'>" & _
                                "<SUB_USER_NAME>" & userName & "</SUB_USER_NAME>" & _
                                "<SUB_PASSWORD>" & password & "</SUB_PASSWORD>" & _
                                "<SUB_MAC_ADDR>" & userContext.machineId & "</SUB_MAC_ADDR>" & _
                                "<PORTAL_SUB_ID></PORTAL_SUB_ID>" & _
                         "</USG>"


            ndxResponse = execute(XMLCommand)

            Return New NdxGatewayResults(ndxResponse)

        Catch ex As Exception
            Objlog = LoggerService.gtInstance
            Objlog.writeExceptionLogFile(logroom, ex)
        End Try

    End Function

    Protected Function RadiusLogoutByMAC(ByVal MACaddress As String) As NdxGatewayResults
        Dim XMLCommand, ndxResponse As String

        XMLCommand = "<USG COMMAND='LOGOUT'>" & _
                        "<SUB_MAC_ADDR>" & MACaddress & "</SUB_MAC_ADDR>" & _
                        "<SUB_USER_NAME></SUB_USER_NAME>" & _
                     "</USG>"


        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)
    End Function

    Protected Function deleteByMAC(ByVal MACaddress As String) As NdxGatewayResults
        Dim XMLCommand, ndxResponse As String

        XMLCommand = "<USG COMMAND='USER_DELETE'>" & _
                        "<USER ID_TYPE='MAC_ADDR'>" & MACaddress & "</USER>" & _
                     "</USG>"


        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)
    End Function

    Protected Function deleteByUser(ByVal userName As String) As NdxGatewayResults
        Dim XMLCommand, ndxResponse As String

        XMLCommand = "<USG COMMAND='USER_DELETE'>" & _
                        "<USER ID_TYPE='USER_NAME'>" & userName & "</USER>" & _
                     "</USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)

    End Function

    Protected Function queryByMAC(ByVal MACaddress As String) As NdxQueryGatewayResults
        Dim XMLCommand, ndxResponse As String

        XMLCommand = "<USG COMMAND='USER_QUERY'>" & _
                        "<USER ID_TYPE='MAC_ADDR'>" & MACaddress & "</USER>" & _
                     "</USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxQueryGatewayResults(ndxResponse)

    End Function

    Protected Function queryByUser(ByVal userName As String) As NdxQueryGatewayResults
        Dim XMLCommand, ndxResponse As String

        XMLCommand = "<USG COMMAND='USER_QUERY'>" & _
                        "<USER ID_TYPE='USER_NAME'>" & userName & "</USER>" & _
                     "</USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxQueryGatewayResults(ndxResponse)

    End Function

    Protected Function authroise(ByVal MACaddress As String) As NdxAuthGatewayResults
        Dim XMLCommand, ndxResponse As String

        XMLCommand = "<USG COMMAND='USER_AUTHORIZE' MAC_ADDR='" & MACaddress & "'></USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxAuthGatewayResults(ndxResponse)

    End Function

    Protected Function updateCache(ByVal MACaddress As String) As NdxGatewayResults
        Dim XMLCommand, ndxResponse As String

        'XMLCommand = "<USG COMMAND='CACHE_UPDATE' MAC_ADDR='" & MACaddress & "'>" & _
        '                "<PAYMENT_METHOD>ROOM_OPEN</PAYMENT_METHOD>" & _
        '             "</USG>"
        XMLCommand = "<USG COMMAND='CACHE_UPDATE' MAC_ADDR='" & MACaddress & "'>" & _
                      "</USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)

    End Function

    Protected Function setBandWidthUp(ByVal MACaddress As String, ByVal SpeedinKbps As String) As NdxGatewayResults
        Dim XMLCommand, ndxResponse As String

        XMLCommand = "<USG COMMAND='SET_BANDWIDTH_UP' SUBSCRIBER='" & MACaddress & "'>" & _
                            "<BANDWIDTH_UP>" & SpeedinKbps & "</BANDWIDTH_UP>" & _
                     "</USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)

    End Function

    Protected Function setBandWidthDown(ByVal MACaddress As String, ByVal SpeedinKbps As String) As NdxGatewayResults
        Dim XMLCommand, ndxResponse As String

        XMLCommand = "<USG COMMAND='SET_BANDWIDTH_DOWN' SUBSCRIBER='" & MACaddress & "'>" & _
                            "<BANDWIDTH_DOWN>" & SpeedinKbps & "</BANDWIDTH_DOWN>" & _
                     "</USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)

    End Function

    Protected Function UserPayment_PMS(ByVal userContext As UserContext) As NdxGatewayResults

        Dim XMLCommand, planTime, planAmount, userName, ndxResponse As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan

        userName = userContext.roomNo & Now.ToString("ddMMyyyyHHmmssfff")

        If UCase(IPType) = "PRIVATE" Then
            IPType = ""
        Else
            IPType = UCase(IPType)
        End If

        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                ObjPlan.getPlaninfo(userContext.selectedPlanId)

            End If

            With ObjPlan
                planTime = .planTime
                'planTime = 0 '-->  for le meridian delhi
                planAmount = .planAmount
            End With
        Else

            If userContext.item("accessgrant") Then
                planTime = userContext.item("remainingtime")
                'planTime = 0
                planAmount = 0.0
            Else
                planTime = userContext.item("remainingtime")
                'planTime = 0
                planAmount = 0.0

            End If

        End If

        XMLCommand = "<USG COMMAND='USER_PAYMENT' PAYMENT_METHOD='PMS'>" & _
                        "<USER_NAME>" & userName & "</USER_NAME>" & _
                        "<PASSWORD ENCRYPT='FALSE'></PASSWORD>" & _
                        "<EXPIRY_TIME UNITS='SECONDS'>" & planTime & "</EXPIRY_TIME>" & _
                        "<ROOM_NUMBER>" & userContext.roomNo & "</ROOM_NUMBER>" & _
                        "<MAC_ADDR>" & userContext.machineId & "</MAC_ADDR>" & _
                        "<PAYMENT>" & planAmount & "</PAYMENT>" & _
                    "</USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)
    End Function

    Protected Function addMAC_PMS(ByVal userContext As UserContext) As NdxGatewayResults

        Dim XMLCommand, planTime, planAmount, userName, ndxResponse As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan

        Dim NomadixUserDisplay As String
        Dim objSysConfig As New CSysConfig
        NomadixUserDisplay = objSysConfig.GetConfig("NomadixUserDisplay")

        If UCase(NomadixUserDisplay) = "R" Then
            userName = userContext.userId & Now.ToString("ddMMyyyyHHmmssfff")
        ElseIf UCase(NomadixUserDisplay) = "N" Then
            userName = userContext.guestName & Now.ToString("ddMMyyyyHHmmssfff")
        Else
            userName = userContext.userId & userContext.guestName & Now.ToString("ddMMyyyyHHmmssfff")
        End If

        ' userName = userContext.guestName & Now.ToString("ddMMyyyyHHmmssfff")

        If UCase(IPType) = "PRIVATE" Then
            IPType = ""
        Else
            IPType = UCase(IPType)
        End If

        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                ObjPlan.getPlaninfo(userContext.selectedPlanId)

            End If

            With ObjPlan
                planTime = .planTime
                planAmount = .planAmount
            End With
        Else

            If userContext.item("accessgrant") Then
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            Else
                planTime = userContext.item("remainingtime")
                planAmount = 0.0

            End If

        End If

        XMLCommand = "<USG COMMAND='USER_PAYMENT' PAYMENT_METHOD='PMS'>" & _
                        "<USER_NAME>" & userContext.machineId & "</USER_NAME>" & _
                        "<REAL_NAME>" & userContext.guestName & "</REAL_NAME>" & _
                        "<PASSWORD ENCRYPT='FALSE'></PASSWORD>" & _
                        "<EXPIRY_TIME UNITS='SECONDS'>" & planTime & "</EXPIRY_TIME>" & _
                        "<ROOM_NUMBER>" & userContext.roomNo & "</ROOM_NUMBER>" & _
                        "<PAYMENT>" & planAmount & "</PAYMENT>" & _
                    "</USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)
    End Function

    Protected Function addMAC_PMSBW(ByVal userContext As UserContext) As NdxGatewayResults

        Dim XMLCommand, planTime, planAmount, ndxResponse As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan
        Dim Bandwidthup, Bandwidthdown As String

        ' Dim NomadixUserDisplay As String
        Dim objSysConfig As New CSysConfig
        'NomadixUserDisplay = objSysConfig.GetConfig("NomadixUserDisplay")

        'If UCase(NomadixUserDisplay) = "R" Then
        '    userName = userContext.userId & Now.ToString("ddMMyyyyHHmmssfff")
        'ElseIf UCase(NomadixUserDisplay) = "N" Then
        '    userName = userContext.guestName & Now.ToString("ddMMyyyyHHmmssfff")
        'Else
        '    userName = userContext.userId & userContext.guestName & Now.ToString("ddMMyyyyHHmmssfff")
        'End If

        ' userName = userContext.guestName & Now.ToString("ddMMyyyyHHmmssfff")

        If UCase(IPType) = "PRIVATE" Then
            IPType = ""
        Else
            IPType = UCase(IPType)
        End If

        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                ObjPlan.getPlaninfo(userContext.selectedPlanId)

            End If

            With ObjPlan
                planTime = .planTime
                planAmount = .planAmount
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
            End With
        Else

            If userContext.item("accessgrant") Then
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            Else
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            End If

            ObjPlan.getPlaninfo(userContext.item("planid"))
            With ObjPlan
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
            End With

        End If

        XMLCommand = "<USG COMMAND='USER_PAYMENT' PAYMENT_METHOD='PMS'>" & _
                       "<USER_NAME>" & userContext.machineId & "</USER_NAME>" & _
                       "<REAL_NAME>" & userContext.guestName & "</REAL_NAME>" & _
                       "<PASSWORD ENCRYPT='FALSE'></PASSWORD>" & _
                       "<EXPIRY_TIME UNITS='SECONDS'>" & planTime & "</EXPIRY_TIME>" & _
                       "<ROOM_NUMBER>" & userContext.roomNo & "</ROOM_NUMBER>" & _
                       "<PAYMENT>" & planAmount & "</PAYMENT>" & _
                       "<BANDWIDTH_MAX_UP>" & Bandwidthup & "</BANDWIDTH_MAX_UP>" & _
                       "<BANDWIDTH_MAX_DOWN>" & Bandwidthdown & "</BANDWIDTH_MAX_DOWN>" & _
                   "</USG>"


        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)
    End Function

    Protected Function addMAC_PMSRGR(ByVal userContext As UserContext) As NdxGatewayResults

        Dim XMLCommand, planTime, planAmount, userName, ndxResponse As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan

        userName = userContext.guestName & Now.ToString("ddMMyyyyHHmmssfff")

        If UCase(IPType) = "PRIVATE" Then
            IPType = ""
        Else
            IPType = UCase(IPType)
        End If

        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                ObjPlan.getPlaninfo(userContext.selectedPlanId)

            End If

            With ObjPlan
                planTime = .planTime
                planAmount = .planAmount
            End With
        Else

            If userContext.item("accessgrant") Then
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            Else
                planTime = userContext.item("remainingtime")
                planAmount = 0.0

            End If

        End If

        XMLCommand = "<USG COMMAND='USER_PAYMENT' PAYMENT_METHOD='PMS'>" & _
                        "<USER_NAME >" & userName & "</USER_NAME>" & _
                        "<REAL_NAME>" & userContext.guestName & "</REAL_NAME>" & _
                        "<PASSWORD ENCRYPT='FALSE'></PASSWORD>" & _
                        "<EXPIRY_TIME UNITS='SECONDS'>" & planTime & "</EXPIRY_TIME>" & _
                        "<ROOM_NUMBER>" & userContext.roomNo & "</ROOM_NUMBER>" & _
                        "<PAYMENT>" & planAmount & "</PAYMENT>" & _
                        "<MAC_ADDR>" & userContext.machineId & "</MAC_ADDR>" & _
                        "<REG_NUMBER>" & userContext.regCode & "</REG_NUMBER>" & _
                     "</USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)
    End Function

    Protected Function addMAC_PMSRGRBW(ByVal userContext As UserContext) As NdxGatewayResults

        Dim XMLCommand, planTime, planAmount, userName, ndxResponse As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan
        Dim Bandwidthup, Bandwidthdown As String

        'userName = userContext.guestName & Now.ToString("ddMMyyyyHHmmssfff")
        Dim NomadixUserDisplay As String
        Dim objSysConfig As New CSysConfig
        NomadixUserDisplay = objSysConfig.GetConfig("NomadixUserDisplay")

        If UCase(NomadixUserDisplay) = "R" Then
            userName = userContext.userId & Now.ToString("ddMMyyyyHHmmssfff")
        ElseIf UCase(NomadixUserDisplay) = "N" Then
            userName = userContext.guestName & Now.ToString("ddMMyyyyHHmmssfff")
        Else
            userName = userContext.userId & userContext.guestName & Now.ToString("ddMMyyyyHHmmssfff")
        End If

        If UCase(IPType) = "PRIVATE" Then
            IPType = ""
        Else
            IPType = UCase(IPType)
        End If

        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                ObjPlan.getPlaninfo(userContext.selectedPlanId)

            End If

            With ObjPlan
                planTime = .planTime
                planAmount = .planAmount
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
            End With
        Else

            If userContext.item("accessgrant") Then
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            Else
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            End If

            ObjPlan.getPlaninfo(userContext.item("planid"))
            With ObjPlan
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
            End With

        End If


        XMLCommand = "<USG COMMAND='USER_PAYMENT' PAYMENT_METHOD='PMS'>" & _
                        "<USER_NAME >" & userName & "</USER_NAME>" & _
                        "<REAL_NAME>" & userContext.guestName & "</REAL_NAME>" & _
                        "<PASSWORD ENCRYPT='FALSE'></PASSWORD>" & _
                        "<EXPIRY_TIME UNITS='SECONDS'>" & planTime & "</EXPIRY_TIME>" & _
                        "<ROOM_NUMBER>" & userContext.roomNo & "</ROOM_NUMBER>" & _
                        "<PAYMENT>" & planAmount & "</PAYMENT>" & _
                        "<MAC_ADDR>" & userContext.machineId & "</MAC_ADDR>" & _
                        "<REG_NUMBER>" & userContext.regCode & "</REG_NUMBER>" & _
                        "<BANDWIDTH_MAX_UP>" & Bandwidthup & "</BANDWIDTH_MAX_UP>" & _
                        "<BANDWIDTH_MAX_DOWN>" & Bandwidthdown & "</BANDWIDTH_MAX_DOWN>" & _
                     "</USG>"

        ndxResponse = execute(XMLCommand)

        Return New NdxGatewayResults(ndxResponse)
    End Function

    Protected Sub TdelaySec(ByVal DelaySeconds As Integer)
        Dim SecCount, Sec2, Sec1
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

End Class

Public Class NomadixGtService
    Inherits Nomadix
    Implements IGatewayService


    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add

        Dim addResp As NdxGatewayResults
        Dim authResp As NdxAuthGatewayResults
        logroom = userContext.roomNo

        authResp = authroise(userContext.machineId)

        If UCase(authResp.gtStatus) = "TIMEDOUT" Then Return authResp

        addResp = addMAC(userContext)

        If UCase(addResp.gtStatus) = "OK" Then
            addResp = updateCache(userContext.machineId)
            If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
        End If

        Return addResp



    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete
        logroom = userContext.roomNo
        deleteByMAC(userContext.item("oldmac"))
    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        logroom = userContext.roomNo
        Return queryByMAC(userContext.machineId)
    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update

        Dim addResp As NdxGatewayResults

        '=================18-SEP-2008 Bandwidth management purpose added the following Starts==================
        Dim objPlan As New CPlan

        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                objPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                objPlan.getPlaninfo(userContext.selectedPlanId)

            End If

        Else
            objPlan.getPlaninfo(userContext.item("planid"))

        End If

        '=================18-SEP-2008 Bandwidth management purpose added the following Ends====================

        logroom = userContext.roomNo


        addResp = setBandWidthUp(userContext.machineId, objPlan.planBWUP)

        If UCase(addResp.gtStatus) = "TIMEDOUT" Then
            Return addResp

        ElseIf UCase(addResp.gtStatus) = "OK" Then
            addResp = setBandWidthDown(userContext.machineId, objPlan.planBWUP)

        End If

        Return addResp

    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout
        logroom = userContext.roomNo
        deleteByMAC(userContext.machineId())
    End Function
End Class

Public Class NomadixGtIPService
    Inherits Nomadix
    Implements IGatewayService


    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add
        Dim addResp As NdxGatewayResults
        Dim authResp As NdxAuthGatewayResults
        logroom = userContext.roomNo

        nomadixIPAddress = userContext.NomadixIP

        authResp = authroise(userContext.machineId)

        If UCase(authResp.gtStatus) = "TIMEDOUT" Then Return authResp

        addResp = addMAC(userContext)

        If UCase(addResp.gtStatus) = "OK" Then
            addResp = updateCache(userContext.machineId)
            If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
        End If

        Return addResp
    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete
        logroom = userContext.roomNo
        'nomadixIPAddress = userContext.NomadixIP
        'deleteByMAC(userContext.item("oldmac"))

        nomadixIPAddress = userContext.NomadixIP
        deleteByMAC(userContext.machineId)

    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout
        logroom = userContext.roomNo
        nomadixIPAddress = userContext.NomadixIP

        deleteByMAC(userContext.machineId())
    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        logroom = userContext.roomNo
        nomadixIPAddress = userContext.NomadixIP

        Return queryByMAC(userContext.machineId)
    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update
        Return Nothing
    End Function
End Class

Public Class NomadixGtServiceBW
    Inherits Nomadix
    Implements IGatewayService

    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add


        Dim objSysConfig As New CSysConfig
        Dim NomadixType As String

        NomadixType = objSysConfig.GetConfig("NomadixType")

        If UCase(NomadixType) = "NEW" Then

            '------------------------ START This code for Bandwidhcapping new nomadix Version-----------
            Dim addRespBW As NdxGatewayResults
            Dim authRespBW As NdxAuthGatewayResults
            logroom = userContext.roomNo

            authRespBW = authroise(userContext.machineId)

            If UCase(authRespBW.gtStatus) = "TIMEDOUT" Then Return authRespBW

            addRespBW = addMACwithBW(userContext)

            If UCase(addRespBW.gtStatus) = "OK" Then
                addRespBW = updateCache(userContext.machineId)
                If UCase(addRespBW.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
            End If

            Return addRespBW
            '------------------------ END This code for Bandwidhcapping new nomadix Version-----------

        Else

            '------------------------ START This code for Bandwidhcapping OLD nomadix Version-----------
            Dim addResp As NdxGatewayResults
            Dim authResp As NdxAuthGatewayResults

            Dim planTime, planAmount As String
            Dim ObjPlan As New CPlan
            Dim Bandwidthup, Bandwidthdown As Long

            logroom = userContext.roomNo

            If userContext.item("accessgrant") Is Nothing Then

                If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                    ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

                Else
                    ObjPlan.getPlaninfo(userContext.selectedPlanId)

                End If

                With ObjPlan
                    planTime = .planTime
                    planAmount = .planAmount
                    Bandwidthup = .planBWUP
                    Bandwidthdown = .planBWDN

                End With
            Else

                If userContext.item("accessgrant") Then
                    planTime = userContext.item("remainingtime")
                    planAmount = 0.0
                Else
                    planTime = userContext.item("remainingtime")
                    planAmount = 0.0
                End If

                ObjPlan.getPlaninfo(userContext.item("planid"))
                With ObjPlan
                    Bandwidthup = .planBWUP
                    Bandwidthdown = .planBWDN
                End With

            End If

            authResp = authroise(userContext.machineId)

            If UCase(authResp.gtStatus) = "TIMEDOUT" Then Return authResp

            addResp = addMAC(userContext)

            If UCase(addResp.gtStatus) = "OK" Then
                addResp = updateCache(userContext.machineId)

                If UCase(addResp.gtStatus) = "ERROR" Then
                    deleteByMAC(userContext.machineId)
                Else

                    '----------------- START Based on the "GuestCFA0" code, provide bandwidth -----------
                    Dim IsCompbandwidth As String = Trim(objSysConfig.GetConfig("IsCompforbandwidth"))

                    If UCase(IsCompbandwidth) = "YES" Then
                        Dim Planid As String = ObjPlan.FetchCompPlanid(userContext)

                        If Planid <> Nothing Then
                            ObjPlan.getPlaninfo(Planid)

                            With ObjPlan
                                Bandwidthup = .planBWUP
                                Bandwidthdown = .planBWDN

                            End With
                        End If
                    End If
                    '----------------- END Based on the "GuestCFA0" code, provide bandwidth -----------

                    addResp = setBandWidthUp(userContext.machineId, Bandwidthup)

                    If UCase(addResp.gtStatus) = "OK" Then
                        addResp = setBandWidthDown(userContext.machineId, Bandwidthdown)

                        If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)

                    Else
                        deleteByMAC(userContext.machineId)
                    End If

                End If
            End If
            Return addResp

            '------------------------ END This code for Bandwidhcapping OLD nomadix Version-----------
        End If


    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete
        logroom = userContext.roomNo
        deleteByMAC(userContext.item("oldmac"))
    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        logroom = userContext.roomNo
        Return queryByMAC(userContext.machineId)
    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update

        Dim addResp As NdxGatewayResults

        '=================18-SEP-2008 Bandwidth management purpose added the following Starts==================
        Dim objPlan As New CPlan

        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                objPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                objPlan.getPlaninfo(userContext.selectedPlanId)

            End If

        Else
            objPlan.getPlaninfo(userContext.item("planid"))

        End If

        '=================18-SEP-2008 Bandwidth management purpose added the following Ends====================

        logroom = userContext.roomNo


        addResp = setBandWidthUp(userContext.machineId, objPlan.planBWUP)

        If UCase(addResp.gtStatus) = "TIMEDOUT" Then
            Return addResp

        ElseIf UCase(addResp.gtStatus) = "OK" Then
            addResp = setBandWidthDown(userContext.machineId, objPlan.planBWUP)

        End If

        Return addResp

    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout
        logroom = userContext.roomNo
        deleteByMAC(userContext.machineId())
    End Function
End Class

Public Class NomadixGtServiceOldVersionBW
    Inherits Nomadix
    Implements IGatewayService

    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add

        '------------------------ START This code for Bandwidhcapping new nomadix Version-----------
        'Dim addResp As NdxGatewayResults
        'Dim authResp As NdxAuthGatewayResults
        'logroom = userContext.roomNo

        'authResp = authroise(userContext.machineId)

        'If UCase(authResp.gtStatus) = "TIMEDOUT" Then Return authResp

        'addResp = addMACwithBW(userContext)

        'If UCase(addResp.gtStatus) = "OK" Then
        '    addResp = updateCache(userContext.machineId)
        '    If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
        'End If

        'Return addResp
        '------------------------ END This code for Bandwidhcapping new nomadix Version-----------

        '------------------------ START This code for Bandwidhcapping OLD nomadix Version-----------
        Dim addResp As NdxGatewayResults
        Dim authResp As NdxAuthGatewayResults

        Dim planTime, planAmount As String
        Dim ObjPlan As New CPlan
        Dim Bandwidthup, Bandwidthdown As Long

        logroom = userContext.roomNo

        '==================

        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                ObjPlan.getPlaninfo(userContext.selectedPlanId)

            End If


            With ObjPlan
                planTime = .planTime
                planAmount = .planAmount
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN

            End With
        Else

            If userContext.item("accessgrant") Then
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            Else
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            End If

            ObjPlan.getPlaninfo(userContext.item("planid"))
            With ObjPlan
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
            End With

        End If
        '==================

        authResp = authroise(userContext.machineId)

        If UCase(authResp.gtStatus) = "TIMEDOUT" Then Return authResp

        addResp = addMAC(userContext)

        If UCase(addResp.gtStatus) = "OK" Then
            addResp = updateCache(userContext.machineId)

            If UCase(addResp.gtStatus) = "ERROR" Then
                deleteByMAC(userContext.machineId)
            Else
                addResp = setBandWidthUp(userContext.machineId, Bandwidthup)

                If UCase(addResp.gtStatus) = "OK" Then
                    addResp = setBandWidthDown(userContext.machineId, Bandwidthdown)

                    If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)

                Else
                    deleteByMAC(userContext.machineId)
                End If

            End If
        End If
        Return addResp

        '------------------------ END This code for Bandwidhcapping OLD nomadix Version-----------

    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete
        logroom = userContext.roomNo
        deleteByMAC(userContext.item("oldmac"))
    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        logroom = userContext.roomNo
        Return queryByMAC(userContext.machineId)
    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update

        Dim addResp As NdxGatewayResults

        '=================18-SEP-2008 Bandwidth management purpose added the following Starts==================
        Dim objPlan As New CPlan

        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                objPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                objPlan.getPlaninfo(userContext.selectedPlanId)

            End If

        Else
            objPlan.getPlaninfo(userContext.item("planid"))

        End If

        '=================18-SEP-2008 Bandwidth management purpose added the following Ends====================

        logroom = userContext.roomNo


        addResp = setBandWidthUp(userContext.machineId, objPlan.planBWUP)

        If UCase(addResp.gtStatus) = "TIMEDOUT" Then
            Return addResp

        ElseIf UCase(addResp.gtStatus) = "OK" Then
            addResp = setBandWidthDown(userContext.machineId, objPlan.planBWUP)

        End If

        Return addResp

    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout
        logroom = userContext.roomNo
        deleteByMAC(userContext.machineId())
    End Function
End Class

Public Class NomadixGtServiceA
    Inherits Nomadix
    Implements IGatewayService

    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add

        Dim addResp As NdxGatewayResults
        Dim authResp As NdxAuthGatewayResults


        Dim ObjPlan As New CPlan


        logroom = userContext.roomNo

        '================== START BandwidthUp and down

        'If userContext.item("accessgrant") Is Nothing Then

        '    If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
        '        ObjPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

        '    Else
        '        ObjPlan.getPlaninfo(userContext.selectedPlanId)

        '    End If


        '    With ObjPlan
        '        planTime = .planTime
        '        planAmount = .planAmount
        '        Bandwidthup = .planBWUP
        '        Bandwidthdown = .planBWDN

        '    End With
        'Else

        '    If userContext.item("accessgrant") Then
        '        planTime = userContext.item("remainingtime")
        '        planAmount = 0.0
        '    Else
        '        planTime = userContext.item("remainingtime")
        '        planAmount = 0.0
        '    End If

        '    ObjPlan.getPlaninfo(userContext.item("planid"))
        '    With ObjPlan
        '        Bandwidthup = .planBWUP
        '        Bandwidthdown = .planBWDN
        '    End With

        'End If
        '================== START BandwidthUp and down

        deleteByMAC(userContext.machineId)  'fidelio 2.3.2A version

        authResp = authroise(userContext.machineId)

        If UCase(authResp.gtStatus) = "TIMEDOUT" Then Return authResp

        addResp = addMAC(userContext)

        If UCase(addResp.gtStatus) = "OK" Then
            addResp = updateCache(userContext.machineId)

            If UCase(addResp.gtStatus) = "ERROR" Then
                deleteByMAC(userContext.machineId)

            Else
                'addResp = setBandWidthUp(userContext.machineId, Bandwidthup)

                'If UCase(addResp.gtStatus) = "OK" Then
                '    addResp = setBandWidthDown(userContext.machineId, Bandwidthdown)

                '    If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)

                'Else
                '    deleteByMAC(userContext.machineId)
                'End If

            End If
        End If


        Return addResp

    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete
        logroom = userContext.roomNo
        deleteByMAC(userContext.item("oldmac"))
    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        logroom = userContext.roomNo
        Return queryByMAC(userContext.machineId)
    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update

        Dim addResp As NdxGatewayResults

        '=================18-SEP-2008 Bandwidth management purpose added the following Starts==================
        Dim objPlan As New CPlan

        If userContext.item("accessgrant") Is Nothing Then

            If userContext.item("coupontype") = ECOUPONTYPE.BULKEXTRA Then
                objPlan.getPlaninfo(userContext.selectedPlanId, ECOUPONTYPE.BULKEXTRA)

            Else
                objPlan.getPlaninfo(userContext.selectedPlanId)

            End If

        Else
            objPlan.getPlaninfo(userContext.item("planid"))

        End If

        '=================18-SEP-2008 Bandwidth management purpose added the following Ends====================

        logroom = userContext.roomNo


        addResp = setBandWidthUp(userContext.machineId, objPlan.planBWUP)

        If UCase(addResp.gtStatus) = "TIMEDOUT" Then
            Return addResp

        ElseIf UCase(addResp.gtStatus) = "OK" Then
            addResp = setBandWidthDown(userContext.machineId, objPlan.planBWUP)

        End If

        Return addResp

    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout
        logroom = userContext.roomNo
        deleteByMAC(userContext.machineId())
    End Function
End Class

Public Class NomaidxPMSGtService
    Inherits Nomadix
    Implements IGatewayService

    Private processDelay As Integer

    Sub New()
        MyBase.New()
        Dim ObjSysConfig As New CSysConfig
        processDelay = ObjSysConfig.GetConfig("NomadixProcessTime")

    End Sub

    Sub New(ByVal ndxIP As String, ByVal ndxProcDelay As Integer, Optional ByVal ndxPort As String = "1111")
        MyBase.New(ndxIP, ndxPort)
        processDelay = ndxProcDelay

    End Sub

    ReadOnly Property ndxProcessDelay() As String
        Get
            Return processDelay
        End Get
    End Property

    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add

        'Dim addResp As NdxGatewayResults
        'Dim authResp As NdxAuthGatewayResults
        'logroom = userContext.roomNo

        'authResp = authroise(userContext.machineId)

        'If UCase(authResp.gtStatus) = "TIMEDOUT" Then Return authResp

        'addResp = addMAC_PMSRGR(userContext) 'RGR Roomno,guestname,regcode

        'If UCase(addResp.gtStatus) = "OK" Then
        '    TdelaySec(processDelay)
        '    authResp = authroise(userContext.machineId)
        '    If UCase(authResp.gtStatus) = "OK" And UCase(authResp.ndxUserStatus) = "VALID_USER" Then
        '        addResp = updateCache(userContext.machineId)
        '        If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
        '        Return addResp
        '    ElseIf UCase(authResp.gtStatus) = "OK" Then
        '        Return authResp
        '    End If
        'Else
        '    Return addResp
        'End If

        '-------------- START Check the user autorize command "INVALID_USER" or "VALID_USER" ------------

        Dim addResp As NdxGatewayResults
        Dim authResp As NdxAuthGatewayResults
        logroom = userContext.roomNo

        authResp = authroise(userContext.machineId)

        If UCase(authResp.gtStatus) = "TIMEDOUT" Or UCase(authResp.ndxUserStatus) = "VALID_USER" Then Return authResp

        addResp = addMAC_PMSRGR(userContext) 'RGR Roomno,guestname,regcode

        If UCase(addResp.gtStatus) = "OK" Then
            TdelaySec(processDelay)
            authResp = authroise(userContext.machineId)
            If UCase(authResp.gtStatus) = "OK" And UCase(authResp.ndxUserStatus) = "VALID_USER" Then
                addResp = updateCache(userContext.machineId)
                If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
                Return addResp
            ElseIf UCase(authResp.gtStatus) = "OK" Then
                Return authResp
            End If
        Else
            Return addResp
        End If

        '-------------- END Check the user autorize command "INVALID_USER" or "VALID_USER" ------------

    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update

    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout
        logroom = userContext.roomNo
        deleteByMAC(userContext.machineId())
    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete
        logroom = userContext.roomNo
        deleteByMAC(userContext.item("oldmac"))
    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        logroom = userContext.roomNo
        Return queryByMAC(userContext.machineId)
    End Function
End Class

Public Class NomaidxPMSGtServiceBW
    Inherits Nomadix
    Implements IGatewayService

    Private processDelay As Integer

    Sub New()
        MyBase.New()
        Dim ObjSysConfig As New CSysConfig
        processDelay = ObjSysConfig.GetConfig("NomadixProcessTime")

    End Sub

    Sub New(ByVal ndxIP As String, ByVal ndxProcDelay As Integer, Optional ByVal ndxPort As String = "1111")
        MyBase.New(ndxIP, ndxPort)
        processDelay = ndxProcDelay

    End Sub

    ReadOnly Property ndxProcessDelay() As String
        Get
            Return processDelay
        End Get
    End Property

    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add

        '-------------- START Check the user autorize command "INVALID_USER" or "VALID_USER" ------------

        Dim addResp As NdxGatewayResults
        Dim authResp As NdxAuthGatewayResults
        logroom = userContext.roomNo

        authResp = authroise(userContext.machineId)

        If UCase(authResp.gtStatus) = "TIMEDOUT" Or UCase(authResp.ndxUserStatus) = "VALID_USER" Then Return authResp

        addResp = addMAC_PMSRGRBW(userContext) 'RGR Roomno,guestname,regcode With Bandwidth capping

        If UCase(addResp.gtStatus) = "OK" Then
            TdelaySec(processDelay)
            authResp = authroise(userContext.machineId)
            If UCase(authResp.gtStatus) = "OK" And UCase(authResp.ndxUserStatus) = "VALID_USER" Then
                addResp = updateCache(userContext.machineId)
                If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
                Return addResp
            ElseIf UCase(authResp.gtStatus) = "OK" Then
                Return authResp
            End If
        Else
            Return addResp
        End If

        '-------------- END Check the user autorize command "INVALID_USER" or "VALID_USER" ------------

    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update

    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout
        logroom = userContext.roomNo
        deleteByMAC(userContext.machineId())
    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete
        logroom = userContext.roomNo
        deleteByMAC(userContext.item("oldmac"))
    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        logroom = userContext.roomNo
        Return queryByMAC(userContext.machineId)
    End Function
End Class

Public Class NomaidxPMSRLBWGtService
    Inherits Nomadix
    Implements IGatewayService

    Private processDelay As Integer

    Sub New()
        MyBase.New()
        Dim ObjSysConfig As New CSysConfig
        processDelay = ObjSysConfig.GetConfig("NomadixProcessTime")

    End Sub

    Sub New(ByVal ndxIP As String, ByVal ndxProcDelay As Integer, Optional ByVal ndxPort As String = "1111")
        MyBase.New(ndxIP, ndxPort)
        processDelay = ndxProcDelay

    End Sub

    ReadOnly Property ndxProcessDelay() As String
        Get
            Return processDelay
        End Get
    End Property

    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add

        'Dim addResp As NdxGatewayResults
        'Dim authResp As NdxAuthGatewayResults
        'logroom = userContext.roomNo

        'authResp = authroise(userContext.machineId)

        'If UCase(authResp.gtStatus) = "TIMEDOUT" Then Return authResp

        'addResp = addMAC_PMSBW(userContext)

        'If UCase(addResp.gtStatus) = "OK" Then
        '    TdelaySec(processDelay)
        '    authResp = authroise(userContext.machineId)
        '    If UCase(authResp.gtStatus) = "OK" And UCase(authResp.ndxUserStatus) = "VALID_USER" Then
        '        addResp = updateCache(userContext.machineId)
        '        If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
        '        Return addResp
        '    ElseIf UCase(authResp.gtStatus) = "OK" Then
        '        Return authResp
        '    End If
        'Else
        '    Return addResp

        'End If

        '-------------- START Check the user autorize command "INVALID_USER" or "VALID_USER" ------------

        Dim addResp As NdxGatewayResults
        Dim authResp As NdxAuthGatewayResults
        logroom = userContext.roomNo

        authResp = authroise(userContext.machineId)

        If UCase(authResp.gtStatus) = "TIMEDOUT" Or UCase(authResp.ndxUserStatus) = "VALID_USER" Then Return authResp

        addResp = addMAC_PMSBW(userContext)

        If UCase(addResp.gtStatus) = "OK" Then
            TdelaySec(processDelay)
            authResp = authroise(userContext.machineId)
            If UCase(authResp.gtStatus) = "OK" And UCase(authResp.ndxUserStatus) = "VALID_USER" Then
                addResp = updateCache(userContext.machineId)
                If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
                Return addResp
            ElseIf UCase(authResp.gtStatus) = "OK" Then
                Return authResp
            End If
        Else
            Return addResp

        End If
        '-------------- END Check the user autorize command "INVALID_USER" or "VALID_USER" ------------

    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete

    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        logroom = userContext.roomNo
        Return queryByMAC(userContext.machineId)
    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update

    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout

    End Function
End Class

Public Class NomaidxPMSRLGtService
    Inherits Nomadix
    Implements IGatewayService



    Private processDelay As Integer

    Sub New()
        MyBase.New()
        Dim ObjSysConfig As New CSysConfig
        processDelay = ObjSysConfig.GetConfig("NomadixProcessTime")

    End Sub

    Sub New(ByVal ndxIP As String, ByVal ndxProcDelay As Integer, Optional ByVal ndxPort As String = "1111")
        MyBase.New(ndxIP, ndxPort)
        processDelay = ndxProcDelay

    End Sub

    ReadOnly Property ndxProcessDelay() As String
        Get
            Return processDelay
        End Get
    End Property

    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add

        'Dim addResp As NdxGatewayResults
        'Dim authResp As NdxAuthGatewayResults
        'logroom = userContext.roomNo

        'authResp = authroise(userContext.machineId)

        'If UCase(authResp.gtStatus) = "TIMEDOUT" Then Return authResp

        'addResp = addMAC_PMS(userContext)

        'If UCase(addResp.gtStatus) = "OK" Then
        '    TdelaySec(processDelay)
        '    authResp = authroise(userContext.machineId)
        '    If UCase(authResp.gtStatus) = "OK" And UCase(authResp.ndxUserStatus) = "VALID_USER" Then
        '        addResp = updateCache(userContext.machineId)
        '        If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
        '        Return addResp
        '    ElseIf UCase(authResp.gtStatus) = "OK" Then
        '        Return authResp
        '    End If
        'Else
        '    Return addResp

        'End If

        '-------------- START Check the user autorize command "INVALID_USER" or "VALID_USER" ------------
        Dim addResp As NdxGatewayResults
        Dim authResp As NdxAuthGatewayResults
        logroom = userContext.roomNo

        authResp = authroise(userContext.machineId)

        If UCase(authResp.gtStatus) = "TIMEDOUT" Or UCase(authResp.ndxUserStatus) = "VALID_USER" Then Return authResp

        addResp = addMAC_PMS(userContext)

        If UCase(addResp.gtStatus) = "OK" Then
            TdelaySec(processDelay)
            authResp = authroise(userContext.machineId)
            If UCase(authResp.gtStatus) = "OK" And UCase(authResp.ndxUserStatus) = "VALID_USER" Then
                addResp = updateCache(userContext.machineId)
                If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
                Return addResp
            ElseIf UCase(authResp.gtStatus) = "OK" Then
                Return authResp
            End If
        Else
            Return addResp

        End If
        '-------------- END Check the user autorize command "INVALID_USER" or "VALID_USER" ------------

    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete

    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        logroom = userContext.roomNo
        Return queryByMAC(userContext.machineId)
    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update

    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout

    End Function
End Class

Public Class NomadixPMSRGtService
    Inherits Nomadix
    Implements IGatewayService



    Private processDelay As Integer

    Sub New()
        MyBase.New()
        Dim ObjSysConfig As New CSysConfig
        processDelay = ObjSysConfig.GetConfig("NomadixProcessTime")

    End Sub

    Sub New(ByVal ndxIP As String, ByVal ndxProcDelay As Integer, Optional ByVal ndxPort As String = "1111")
        MyBase.New(ndxIP, ndxPort)
        processDelay = ndxProcDelay

    End Sub

    ReadOnly Property ndxProcessDelay() As String
        Get
            Return processDelay
        End Get
    End Property

    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add

        Dim addResp As NdxGatewayResults
        Dim authResp As NdxAuthGatewayResults
        logroom = userContext.roomNo


        authResp = authroise(userContext.machineId)

        If UCase(authResp.gtStatus) = "TIMEDOUT" Then Return authResp

        ' addResp = addMAC(userContext)


        If UCase(addResp.gtStatus) = "OK" Then
            addResp = UserPayment_PMS(userContext)

            If UCase(addResp.gtStatus) = "OK" Then
                TdelaySec(processDelay)
                authResp = authroise(userContext.machineId)

                If UCase(authResp.gtStatus) = "OK" And UCase(authResp.ndxUserStatus) = "VALID_USER" Then
                    addResp = updateCache(userContext.machineId)
                    If UCase(addResp.gtStatus) = "ERROR" Then deleteByMAC(userContext.machineId)
                    Return addResp

                ElseIf UCase(authResp.gtStatus) = "OK" Then
                    Return authResp
                End If
            Else
                deleteByMAC(userContext.machineId)
                Return addResp
            End If

        Else
            Return addResp
        End If

    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete

    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        logroom = userContext.roomNo
        Return queryByMAC(userContext.machineId)
    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update

    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout

    End Function
End Class

