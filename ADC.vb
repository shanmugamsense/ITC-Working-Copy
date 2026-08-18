Imports System.Data.Odbc
Imports System.Configuration

Public Enum ADCCommand
    LOGIN
    LOGOUT
End Enum

Public Class ADCGatewayResults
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

        Dim adcGtResponse As Hashtable

        adcGtResponse = adcResponseParser(XMLResponse)

        initResults(adcGtResponse)
        adcGtResponse.Clear()
    End Sub

    Protected Overrides Sub initResults(ByRef ndxGtResponse As Hashtable)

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

    Public Shared Function adcResponseParser(ByVal adcXMLResponse As String) As Hashtable

        Dim rStatus, rErrorMessage, rErrorCode, rNasId, rRespIP As String

        rStatus = "" : rErrorMessage = "" : rErrorCode = "" : rNasId = "" : rRespIP = ""

        Dim adcGtResponse As New Hashtable

        ' adcXMLResponse = "<MADC RESP=""OK"" IP=""192.168.2.7""><SUB_PORTAL_ID></SUB_PORTAL_ID><SUB_TRANS_ID></SUB_TRANS_ID></MADC>"

        If adcXMLResponse = "TimedOut" Then
            rStatus = adcXMLResponse
            rErrorMessage = adcXMLResponse
            rErrorCode = "-1"

        ElseIf adcXMLResponse <> "" Then
            Dim ObjXMLParser As New MSXML2.DOMDocument
            ObjXMLParser.async = False
            ObjXMLParser.loadXML(adcXMLResponse)

            rStatus = ObjXMLParser.documentElement.attributes(0).text
            rNasId = ObjXMLParser.documentElement.attributes(1).text
            ' rRespIP = ObjXMLParser.documentElement.attributes(2).text

            If UCase(rStatus) = "OK" Then

                rErrorCode = "0"
                ' rErrorMessage = "Success"
                rErrorMessage = ObjXMLParser.getElementsByTagName("ERR_DESC").item(0).text
            Else
                rErrorCode = ObjXMLParser.getElementsByTagName("ERR_NO").item(0).text
                rErrorMessage = ObjXMLParser.getElementsByTagName("ERR_DESC").item(0).text
            End If

        Else
            rStatus = "ADC Response is Empty"

        End If

        adcGtResponse.Add("gtStatus", rStatus)
        adcGtResponse.Add("gtErrorNo", rErrorCode)
        adcGtResponse.Add("gtErrorMessage", rErrorMessage)
        'adcGtResponse.Add("gtTransId", rErrorCode)


        Return adcGtResponse

    End Function
End Class


Public Class ADC

    Protected ADCIPAddress As String
    Protected ADCPortNo As String
    Private processDelay As Integer
    Private BeforeprocessDelay As Integer
    Private TryCnt As Integer

    'Logging purpose
    Protected logroom As String

    Sub New()
        Dim ObjSysConfig As New CSysConfig
        ADCIPAddress = ObjSysConfig.GetConfig("NomadixIP")
        ADCPortNo = ObjSysConfig.GetConfig("NomadixPort")
        processDelay = ObjSysConfig.GetConfig("NomadixProcessTime")
        BeforeprocessDelay = ObjSysConfig.GetConfig("BeforeNomadixProcessTime")
        TryCnt = ObjSysConfig.GetConfig("ADCTryCount")

    End Sub

    Sub New(ByVal adcIP As String, Optional ByVal adcPort As String = "80")
        ADCIPAddress = adcIP
        ADCPortNo = adcPort
    End Sub

    Public ReadOnly Property ADCIP() As String
        Get
            Return ADCIPAddress
        End Get
    End Property

    Public ReadOnly Property ADCPort() As String
        Get
            Return ADCPortNo
        End Get
    End Property

    Public ReadOnly Property ADCCMDURL() As String
        Get
            Return "http://" & ADCIPAddress & ":" & ADCPortNo & "/msensewebhandler/adclogincmd.php"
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
        ObjElog.write2LogFile(logroom, "================== ADC Command Started ==================" & vbCrLf _
                                & Now() & " ADC URL: " & ADCCMDURL & vbCrLf _
                                & "--------------------  ADC Command: " & XMLCommand)
        'Logging Nomadix Transcation Stopped(1/2)

        Try
            ObjXMLCom.open("POST", ADCCMDURL, False)
            ObjXMLCom.send(ObjXMLParser)

            'Logging Nomadix Transcation Started(2/2)
            ObjElog.write2LogFile(logroom, Now() & "--ADC Response: " & ObjXMLCom.responseText & vbCrLf & vbCrLf _
                                    & "================== ADC Command Ended ==================" & vbCrLf & vbCrLf)
            'Logging Nomadix Transcation Stopped(2/2)

            'Return "<MADC RESP=""OK"" IP=""192.168.2.7""><SUB_PORTAL_ID></sUB_PORTAL_ID><SUB_TRANS_ID></SUB_TRANS_ID></MADC>"
            Return ObjXMLCom.responseText

        Catch ex As Exception
            ObjElog.writeExceptionLogFile(logroom, ex)
            Return "TimedOut"

        Finally
            ObjXMLParser = Nothing
            ObjXMLCom = Nothing
        End Try
    End Function


    Protected Function RadiusLogin(ByVal userContext As UserContext) As ADCGatewayResults
        Dim XMLCommand, ndxResponse As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan

        Dim PortalId, TransId, Vlanid As String
        PortalId = userContext.item("portalid")
        TransId = userContext.item("transid")
        Vlanid = userContext.item("vlanid")

        Dim T_MAC As String = ""
        If userContext.machineId <> "" Then
            T_MAC = Mid(userContext.machineId, 1, 2) & "-" & Mid(userContext.machineId, 3, 2) & "-" & Mid(userContext.machineId, 5, 2) & "-" & Mid(userContext.machineId, 7, 2) & "-" & Mid(userContext.machineId, 9, 2) & "-" & Mid(userContext.machineId, 11, 2)
        End If


        XMLCommand = "<MADC CMD='RADIUSLOGIN'>" & _
                                "<SUB_USER_NAME>" & userContext.item("elinaid") & "</SUB_USER_NAME>" & _
                                "<SUB_PASSWORD>" & userContext.item("elinapwd") & "</SUB_PASSWORD>" & _
                                "<SUB_MAC>" & T_MAC & "</SUB_MAC>" & _
                                "<SUB_SES_UNID>" & userContext.item("sessionid") & "</SUB_SES_UNID>" & _
                                "<SUB_PORTAL_ID>" & PortalId & "</SUB_PORTAL_ID>" & _
                                "<SUB_TRANS_ID>" & TransId & "</SUB_TRANS_ID>" & _
                                "<SUB_VLAN>" & Vlanid & "</SUB_VLAN>" & _
                      "</MADC>"


        ndxResponse = execute(XMLCommand)

        Return New ADCGatewayResults(ndxResponse)
    End Function

    Protected Function AddMAC(ByVal userContext As UserContext) As ADCGatewayResults
        Dim XMLCommand, ndxResponse As String
        Dim planTime, planAmount, IdleTimeout As String
        Dim Bandwidthup, Bandwidthdown As String
        Dim MaxUpload, MaxDownload, MaxUsage As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan

        Dim PortalId, TransId, Vlanid As String
        PortalId = userContext.item("portalid")
        TransId = userContext.item("transid")
        Vlanid = userContext.item("vlanid")

        If userContext.item("accessgrant") Is Nothing Then

            ObjPlan.getPlaninfo_ADC(userContext.selectedPlanId)


            With ObjPlan
                planTime = .planTime
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
                IdleTimeout = .planIdleTimeout
                MaxUpload = .PlanMaxUpload
                MaxDownload = .PlanMaxDownload
                MaxUsage = .PlanMaxUsage
            End With

        Else

            If userContext.item("accessgrant") Then
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            Else
                planTime = userContext.item("remainingtime")
                planAmount = 0.0
            End If

            ObjPlan.getPlaninfo_ADC(userContext.item("planid"))

            With ObjPlan
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
                IdleTimeout = .planIdleTimeout
                MaxUpload = .PlanMaxUpload
                MaxDownload = .PlanMaxDownload
                MaxUsage = .PlanMaxUsage
            End With
        End If

        Dim T_MAC As String = ""
        If userContext.machineId <> "" Then
            T_MAC = Mid(userContext.machineId, 1, 2) & "-" & Mid(userContext.machineId, 3, 2) & "-" & Mid(userContext.machineId, 5, 2) & "-" & Mid(userContext.machineId, 7, 2) & "-" & Mid(userContext.machineId, 9, 2) & "-" & Mid(userContext.machineId, 11, 2)
        End If


        XMLCommand = "<MADC CMD='ADDMAC'>" & _
                         "<SUB_MAC>" & T_MAC & "</SUB_MAC>" & _
                         "<SUB_USER_NAME>" & userContext.item("elinaid") & "</SUB_USER_NAME>" & _
                         "<EXP_TIME>" & planTime & "</EXP_TIME>" & _
                         "<BANDWIDTH_UP>" & Bandwidthup & "000" & "</BANDWIDTH_UP>" & _
                         "<BANDWIDTH_DOWN>" & Bandwidthdown & "000" & "</BANDWIDTH_DOWN>" & _
                         "<MAXDOWNLOAN>" & MaxDownload & "</MAXDOWNLOAN>" & _
                         "<MAXUPLOAD>" & MaxUpload & "</MAXUPLOAD>" & _
                         "<MAXUSAGE>" & MaxUsage & "</MAXUSAGE>" & _
                         "<IDLETIMEOUT>" & IdleTimeout & "</IDLETIMEOUT>" & _
                         "<SUB_PORTAL_ID>" & PortalId & "</SUB_PORTAL_ID>" & _
                         "<SUB_TRANS_ID>" & TransId & "</SUB_TRANS_ID>" & _
                         "<SUB_VLAN>" & Vlanid & "</SUB_VLAN>" & _
                    "</MADC>"



        ndxResponse = execute(XMLCommand)

        Return New ADCGatewayResults(ndxResponse)
    End Function

    Protected Function RadiusBandWidth(ByVal userContext As UserContext) As ADCGatewayResults
        Dim XMLCommand, ndxResponse As String
        Dim IPType As String = ""
        Dim ObjPlan As New CPlan
        Dim Bandwidthup, Bandwidthdown, Vlanid As String

        Dim PortalId, TransId As String
        PortalId = userContext.item("portalid")
        TransId = userContext.item("transid")
        Vlanid = userContext.item("vlanid")


        If userContext.item("accessgrant") Is Nothing Then
            ObjPlan.getPlaninfo(userContext.selectedPlanId)

            With ObjPlan
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN
            End With
        Else
            ObjPlan.getPlaninfo(userContext.item("planid"))

            With ObjPlan
                Bandwidthup = .planBWUP
                Bandwidthdown = .planBWDN

            End With
        End If

        Dim T_MAC As String = ""
        If userContext.machineId <> "" Then
            T_MAC = Mid(userContext.machineId, 1, 2) & "-" & Mid(userContext.machineId, 3, 2) & "-" & Mid(userContext.machineId, 5, 2) & "-" & Mid(userContext.machineId, 7, 2) & "-" & Mid(userContext.machineId, 9, 2) & "-" & Mid(userContext.machineId, 11, 2)
        End If


        XMLCommand = "<MADC CMD='SETBANDWIDTH'>" & _
                                "<SUB_MAC>" & T_MAC & "</SUB_MAC>" & _
                                "<BANDWIDTH_UP>" & Bandwidthup & "000" & "</BANDWIDTH_UP>" & _
                                "<BANDWIDTH_DOWN>" & Bandwidthdown & "000" & "</BANDWIDTH_DOWN>" & _
                                "<SUB_PORTAL_ID>" & PortalId & "</SUB_PORTAL_ID>" & _
                                "<SUB_TRANS_ID>" & TransId & "</SUB_TRANS_ID>" & _
                                "<SUB_VLAN>" & Vlanid & "</SUB_VLAN>" & _
                      "</MADC>"


        ndxResponse = execute(XMLCommand)

        Return New ADCGatewayResults(ndxResponse)
    End Function


    Protected Function RadiusLogout(ByVal UserName As String, ByVal MACaddress As String, Optional ByVal PortalId As String = "NA", Optional ByVal TransId As String = "NA") As ADCGatewayResults
        Dim XMLCommand, ndxResponse As String


        XMLCommand = "<MADC CMD='RADIUSLOGOUT'>" & _
                        "<SUB_USER_NAME>" & UserName & "</SUB_USER_NAME>" & _
                        "<SUB_MAC>" & MACaddress & "</SUB_MAC>" & _
                        "<SUB_PORTAL_ID>" & PortalId & "</SUB_PORTAL_ID>" & _
                        "<SUB_TRANS_ID>" & TransId & "</SUB_TRANS_ID>" & _
                     "</MADC>"


        ndxResponse = execute(XMLCommand)

        Return New ADCGatewayResults(ndxResponse)
    End Function

    Protected Function RadiusLogout_Coupon(ByVal UserName As String, ByVal MACaddress As String, ByVal VLanid As String, Optional ByVal PortalId As String = "NA", Optional ByVal TransId As String = "NA") As ADCGatewayResults
        Dim XMLCommand, ndxResponse As String

        Dim T_MAC As String = ""
        If MACaddress <> "" Then
            T_MAC = Mid(MACaddress, 1, 2) & "-" & Mid(MACaddress, 3, 2) & "-" & Mid(MACaddress, 5, 2) & "-" & Mid(MACaddress, 7, 2) & "-" & Mid(MACaddress, 9, 2) & "-" & Mid(MACaddress, 11, 2)
        End If

        XMLCommand = "<MADC CMD='RADIUSLOGOUT'>" & _
                        "<SUB_USER_NAME>" & UserName & "</SUB_USER_NAME>" & _
                        "<SUB_MAC>" & T_MAC & "</SUB_MAC>" & _
                        "<SUB_PORTAL_ID>" & PortalId & "</SUB_PORTAL_ID>" & _
                        "<SUB_TRANS_ID>" & TransId & "</SUB_TRANS_ID>" & _
                        "<SUB_VLAN>" & Vlanid & "</SUB_VLAN>" & _
                     "</MADC>"


        ndxResponse = execute(XMLCommand)

        Return New ADCGatewayResults(ndxResponse)
    End Function


    Protected Function CheckRadpostauth(ByVal userContext As UserContext) As Boolean


        Dim T_MAC As String = ""

        If userContext.machineId <> "" Then
            T_MAC = Mid(userContext.machineId, 1, 2) & "-" & Mid(userContext.machineId, 3, 2) & "-" & Mid(userContext.machineId, 5, 2) & "-" & Mid(userContext.machineId, 7, 2) & "-" & Mid(userContext.machineId, 9, 2) & "-" & Mid(userContext.machineId, 11, 2)
        End If

        Dim DBConnection As String = ConfigurationManager.AppSettings("MySQLDBConnection")

        Dim IsSuccess As Integer
        Dim myConnection As OdbcConnection = Nothing
        Dim ObjElog As LoggerService
        ObjElog = LoggerService.gtInstance

        Try
            Dim ConnectionString As String
            Dim Result As String = ""
            ConnectionString = "DRIVER={MySQL ODBC 5.1 Driver};" & DBConnection & ";OPTION=" & 1 + 2 + 8 + 32 + 2048 + 16384

            Dim CommandText As String
            'CommandText = "Select Count(*) as IsSuccess from radpostauth where username = '" & userContext.item("elinaid") & "' and reply='Access-Accept' and AcctSessionid = '" & userContext.item("sessionid") & "' And CallingStationId = '" & T_MAC & "'"
            CommandText = "Select Count(*) as IsSuccess from radpostauth where username = '" & userContext.item("elinaid") & "' and reply='Access-Accept' and authdate >= DATE_SUB(now(),INTERVAL 2 MINUTE) and CallingStationId = '" & T_MAC & "'"

            myConnection = New OdbcConnection(ConnectionString)
            myConnection.Open()
            Dim myCommand As New OdbcCommand(CommandText, myConnection)
            IsSuccess = myCommand.ExecuteScalar()
            myConnection.Close()
            If IsSuccess = 0 Then

                ObjElog.write2LogFile(logroom, Now() & "-- Radpostauth Status: Failure" & vbCrLf)
                Return False
            Else
                ObjElog.write2LogFile(logroom, Now() & "-- Radpostauth Status: Success" & vbCrLf)
                Return True
            End If

        Catch ex As Exception
            Throw ex

        Finally
            If myConnection.State = ConnectionState.Open Then myConnection.Close()
        End Try
    End Function

    Protected Function RadiusStatus(ByVal userContext As UserContext) As ADCGatewayResults

        Dim Response As String
        Dim Index As Integer
        Dim Status As Boolean = False
        For Index = 0 To TryCnt - 1

            '------------- START after raised the RADIUSLOGIN command wait a seconds---------
            If Index = 0 Then
                TdelaySec(BeforeprocessDelay)
            End If
            '------------- END After raised the RADIUSLOGIN command wait a seconds---------

            Status = CheckRadpostauth(userContext)

            If Status Then
                Response = "<MADC RESP=""OK"" IP=""192.168.2.7""><SUB_PORTAL_ID></SUB_PORTAL_ID><SUB_TRANS_ID></SUB_TRANS_ID><ERR_NO></ERR_NO><ERR_DESC>success</ERR_DESC></MADC>"

                Exit For
            Else
                If Index <> TryCnt - 1 Then
                    TdelaySec(processDelay)
                End If

            End If
        Next

        If Status = False Then
            Response = "<MADC RESP=""ERROR"" IP=""192.168.2.7""><SUB_PORTAL_ID></SUB_PORTAL_ID><SUB_TRANS_ID></SUB_TRANS_ID><ERR_NO></ERR_NO><ERR_DESC>PostAuthFailure</ERR_DESC></MADC>"
        End If


        Return New ADCGatewayResults(Response)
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


Public Class ADCGtService
    Inherits ADC
    Implements IGatewayService

    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add

        Dim addResp As ADCGatewayResults
        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
            logroom = userContext.password
        Else
            logroom = userContext.roomNo
        End If

        addResp = RadiusLogin(userContext)

        If UCase(addResp.gtStatus) = "OK" And UCase(addResp.gtErrorMsg) = "SUCCESS" Then
            addResp = RadiusStatus(userContext)
        End If

        Return addResp

    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete
        Dim DelResp As ADCGatewayResults
        logroom = userContext.roomNo
        DelResp = RadiusLogout(userContext.roomNo, userContext.machineId())
        Return DelResp
    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
       Return Nothing
    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update
        Dim addResp As ADCGatewayResults
        logroom = userContext.roomNo

        addResp = RadiusBandWidth(userContext)

        Return addResp
    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout
        Dim DelResp As ADCGatewayResults

        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
            logroom = userContext.password
        Else
            logroom = userContext.roomNo
        End If

        Dim CouponVersion As String = ""
        Dim Vlanid As String = ""
        Vlanid = userContext.item("vlanid")
        
        DelResp = RadiusLogout_Coupon(userContext.item("adcusername"), userContext.machineId(), Vlanid)

        Return DelResp

    End Function

End Class

Public Class ADCGtServiceADDMAC
    Inherits ADC
    Implements IGatewayService

    Public Function add(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.add

        Dim addResp As ADCGatewayResults
        logroom = userContext.roomNo

        addResp = AddMAC(userContext)

        Return addResp

    End Function

    Public Function delete(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.delete
        Dim DelResp As ADCGatewayResults
        logroom = userContext.roomNo
        DelResp = RadiusLogout(userContext.roomNo, userContext.machineId())
        Return DelResp
    End Function

    Public Function query(ByVal userContext As UserContext) As Object Implements IGatewayService.query
        Return Nothing
    End Function

    Public Function update(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.update
        Dim addResp As ADCGatewayResults
        logroom = userContext.roomNo

        addResp = RadiusBandWidth(userContext)

        Return addResp
    End Function

    Public Function logout(ByVal userContext As UserContext) As GatewayResults Implements IGatewayService.logout
        Dim DelResp As ADCGatewayResults

        If userContext.item("logunorpwd") = "pwd" Then ' Log write userid or password
            logroom = userContext.password
        Else
            logroom = userContext.roomNo
        End If

        Dim CouponVersion As String = ""
        Dim Vlanid As String = ""
        Vlanid = userContext.item("vlanid")

        DelResp = RadiusLogout_Coupon(userContext.item("adcusername"), userContext.machineId(), Vlanid)

        Return DelResp

    End Function

End Class


