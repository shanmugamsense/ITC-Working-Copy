Public Class GatewayResults
    Dim status As String
    Dim errorNo As String
    Dim errorMessage As String
    Dim dataVal As String

    Sub New()
        status = ""
        errorNo = ""
        errorMessage = ""
        dataVal = ""
    End Sub

    Protected Overridable Sub initResults(ByRef gtResponse As Hashtable)
        status = gtResponse.Item("gtStatus")
        errorNo = gtResponse.Item("gtErrorNo")
        errorMessage = gtResponse.Item("gtErrorMessage")
        dataVal = gtResponse.Item("gtDataVal")
    End Sub


    ReadOnly Property gtStatus()
        Get
            Return status
        End Get
    End Property

    ReadOnly Property gtErrorNo()
        Get
            Return errorNo
        End Get
    End Property

    ReadOnly Property gtErrorMsg()
        Get
            Return errorMessage
        End Get
    End Property

    ReadOnly Property gtDataVal()
        Get
            Return dataVal
        End Get
    End Property
End Class

Public Interface IGatewayService
    Function add(ByVal userContext As UserContext) As GatewayResults
    Function delete(ByVal userContext As UserContext) As GatewayResults 'wired to wireless mac changes(delete the old MAC)
    Function update(ByVal userContext As UserContext) As GatewayResults
    Function logout(ByVal userContext As UserContext) As GatewayResults  'logout for timer page(delete current MAC)
    Function query(ByVal userContext As UserContext) As Object
End Interface

Public Class GatewayServiceFactory
    Private Shared GatewayServiceInst As GatewayServiceFactory

    Private Sub New()
        'Nothing
    End Sub

    Public Shared Function getInstance() As GatewayServiceFactory
        If GatewayServiceInst Is Nothing Then GatewayServiceInst = New GatewayServiceFactory
        Return GatewayServiceInst
    End Function

    Public Function getGatewayService(ByVal pmsName As String, ByVal pmsVersion As String) As IGatewayService
        Select Case UCase(pmsName)
            Case "OPERAPMS"
                Select Case UCase(pmsVersion)
                    Case "029"
                        Return New NomaidxPMSGtService
                    Case "029.1"
                        Return New NomaidxPMSGtServiceBW  'Added Bandwidth capping
                    Case "029.2"
                        Return New NomaidxPMSGtService
                    Case "000"
                        Return New NomadixGtService
                    Case "111"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping
                End Select

            Case "FIDELIO"
                Select Case UCase(pmsVersion)
                    Case "2.3.2"
                        Return New NomadixGtService
                    Case "2.3.2A"
                        Return New NomadixGtServiceA
                    Case "2.3.2B"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping
                    Case "2.3.3"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping
                    Case "2.3.3A"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping
                    Case "2.3.7"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping
                    Case "2.3.8"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping
                    Case "2.3.9"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping 

                    Case "2.1"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping
                End Select

            Case "OPERAPMSRL"
                Select Case UCase(pmsVersion)
                    Case "031"
                        Return New NomaidxPMSRLGtService
                    Case "032"
                        Return New NomaidxPMSRLBWGtService  'Added Bandwidth capping
                    Case "000"
                        Return New NomadixGtService
                    Case "001"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping
                End Select

            Case "OPERAPMSR"
                Select Case UCase(pmsVersion)
                    Case "030"
                        Return New NomadixPMSRGtService
                    Case "000"
                        Return New NomadixGtService
                End Select


            Case "COUPONS"
                Select Case UCase(pmsVersion)
                    Case "001"
                        Return New NomadixGtService
                    Case "002"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping
                    Case "003"
                        Return New NomadixGtService    'Only one MAC for One coupon
                    Case "004"
                        Return New NomadixGtIPService  'Multiple nomadix
                    Case "008"
                        Return New NomadixGtService
                End Select

            Case "IDS"
                Select Case UCase(pmsVersion)
                    Case "2.0.0"
                        Return New NomadixGtServiceBW           'Added Bandwidth capping
                    Case "3.0.0"
                        Return New NomadixGtService
                    Case "4.0.0"
                        Return New NomadixGtServiceBW           'Added Bandwidth capping
                    Case "5.0.0"
                        Return New NomadixGtServiceOldVersionBW 'Added Bandwidth capping for old version Nomadix
                    Case "6.0.0"
                        Return New NomadixGtServiceBW           'Added Bandwidth capping for old version Nomadix
                End Select

            Case "CLS"
                Select Case UCase(pmsVersion)
                    Case "3.0.0"
                        Return New NomadixGtService
                End Select


            Case "WINHMS"
                Select Case UCase(pmsVersion)
                    Case "1.0.0"
                        Return New NomadixGtService
                    Case "2.0.0"
                        Return New NomadixGtServiceBW  'Added Bandwidth capping
                End Select

            Case "FIAS"
                Select Case UCase(pmsVersion)
                    Case "001"
                        Return New NomadixGtServiceBW   'Added Bandwidth capping
                End Select

            Case "AMADEUS"
                Select Case UCase(pmsVersion)
                    Case "1.1"
                        Return New NomadixGtServiceBW   'Added Bandwidth capping
                    Case "2.1"
                        Return New NomadixGtServiceBW   'Added Bandwidth capping
                End Select


            Case "ADC"
                Select Case UCase(pmsVersion)
                    Case "1.1"
                        Return New ADCGtService
                    Case "1.2"
                        Return New ADCGtServiceADDMAC

                End Select

        End Select
    End Function

End Class