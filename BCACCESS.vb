Imports PMSPkgV1_0

Public Class BCACCESS
    Private BCMAC As String
    Private BCBILLROOMNO As String
    Private BCACCESSID As Long
    Private BCID As Long
    Private BCSTATUS As String
    Private BCGUESTID As Long
    Private BCNSGID As Integer
    Private BCUSEFREEVALIDITY As Integer
    Private BCFREEACCTIME As Long
    Public Sub New(ByVal MAC As String)
        BCMAC = Nothing
        BCBILLROOMNO = Nothing
        BCACCESSID = 0L
        BCID = 0L
        BCGUESTID = 0L
        BCSTATUS = Nothing
        BCNSGID = 0
        BCUSEFREEVALIDITY = 0
        BCFREEACCTIME = 0L
        Find_BCDetails(MAC)
    End Sub
    Private Sub Find_BCDetails(ByVal MAC As String)
        Dim SQL_query As String
        Dim BCMasterDetails, BCDetails As DataSet
        Dim objDBase As DbaseService
        Dim ObjLog As LoggerService
        Dim AccessTime As Long
        AccessTime = 0L

        ObjLog = LoggerService.gtInstance
        SQL_query = "select BCMachineId,BCMachineMAC from BCMachine where BCMachineMAC='" & MAC & "'"
        ObjLog.write2LogFile("BC", "GetBCID:" & SQL_query)
        Try
            objDBase = DbaseService.getInstance
            BCMasterDetails = objDBase.DsWithoutUpdate(SQL_query)
            If BCMasterDetails.Tables(0).Rows.Count > 0 Then
                BCID = BCMasterDetails.Tables(0).Rows(0).Item("BCMachineId")
                BCMAC = BCMasterDetails.Tables(0).Rows(0).Item("BCMachineMAC")
            Else
                BCID = 0L
                BCMAC = Nothing
            End If

            If BCID > 0L Then
                SQL_query = "select RoomNo,Status,PlanID,GuestID,NSVisitorID,Validity from BCMachineUsage where ID=(select Max(ID) from BCMachineUsage where BCID=" & BCID & " and Status='A')"
                ObjLog.write2LogFile("BC", "GetBCDetails:" & SQL_query)

                BCDetails = objDBase.DsWithoutUpdate(SQL_query)
                If BCDetails.Tables(0).Rows.Count > 0 Then
                    BCBILLROOMNO = BCDetails.Tables(0).Rows(0).Item("RoomNo")
                    BCACCESSID = BCDetails.Tables(0).Rows(0).Item("PlanID")
                    BCSTATUS = BCDetails.Tables(0).Rows(0).Item("Status")
                    BCGUESTID = BCDetails.Tables(0).Rows(0).Item("GuestID")
                    BCNSGID = BCDetails.Tables(0).Rows(0).Item("NSVisitorID")
                    AccessTime = BCDetails.Tables(0).Rows(0).Item("Validity")
                    If AccessTime > 0L Then
                        BCUSEFREEVALIDITY = 1
                        BCFREEACCTIME = AccessTime
                    Else
                        BCUSEFREEVALIDITY = 0
                        BCFREEACCTIME = 1800
                    End If
                Else
                    BCBILLROOMNO = Nothing
                    BCACCESSID = 0L
                    BCGUESTID = 0L
                    BCSTATUS = Nothing
                    BCNSGID = 0
                    BCFREEACCTIME = 0L
                    BCUSEFREEVALIDITY = 0
                End If
            End If
        Catch ex As Exception

        End Try
    End Sub
    Public Function GetAltPassword(ByVal GuestId As Integer) As String
        Dim SQL_query As String
        Dim GuestDetails As DataSet
        Dim objDBase As DbaseService
        Dim GuestAltPassowrd As String
        GuestAltPassowrd = ""
        Try
            SQL_query = "select Guestregcode from guest where guestid=" & GuestId
            objDBase = DbaseService.getInstance
            GuestDetails = objDBase.DsWithoutUpdate(SQL_query)
            If GuestDetails.Tables(0).Rows.Count > 0 Then
                GuestAltPassowrd = GuestDetails.Tables(0).Rows(0).Item("Guestregcode")
            End If
        Catch ex As Exception
            GuestAltPassowrd = ""
        End Try
        Return GuestAltPassowrd
    End Function

    Public Function GetAltPassword1(ByVal GuestId As Integer) As String
        Dim SQL_query As String
        Dim GuestDetails As DataSet
        Dim objDBase As DbaseService
        Dim GuestAltPassowrd As String
        GuestAltPassowrd = ""
        Try
            SQL_query = "select guestname from guest where guestid=" & GuestId
            objDBase = DbaseService.getInstance
            GuestDetails = objDBase.DsWithoutUpdate(SQL_query)
            If GuestDetails.Tables(0).Rows.Count > 0 Then
                GuestAltPassowrd = GuestDetails.Tables(0).Rows(0).Item("guestname")
            End If
        Catch ex As Exception
            GuestAltPassowrd = ""
        End Try
        Return GuestAltPassowrd
    End Function
    Public Function isDefaultPlan() As Boolean

        Dim objlog As LoggerService
        objlog = LoggerService.gtInstance



        Dim SQL_query As String
        Dim PlanDetails As DataSet
        Dim objDBase As DbaseService
        Dim DefaultPlan As Boolean
        Dim CurrentTime As DateTime
        Dim BILLPLANID As Integer
        Dim objSysConfig As New CSysConfig
        Dim DefaultPlanDuration As Long
        Dim BillGuestId As Long

        If BCGUESTID > 0L Then
            BillGuestId = BCGUESTID
        Else
            BillGuestId = BCNSGID
        End If

        'DefaultPlanDuration = CLng(objSysConfig.GetConfig("DefaultBCDuration")) * 86400
        DefaultPlanDuration = 0
        BILLPLANID = 0
        DefaultPlan = False
        'SQL_query = "select BillTime,billPlanId from bill where billid=(select Min(billid) from bill where billgrcid=" & BillGuestId & " and billtype=2)"
        'SQL_query = "select * from bill where convert(varchar(20),getdate(),101)=convert(varchar(20),billtime,101) and billtype=2 and billgrcid=" & BillGuestId
        SQL_query = "select * from bill where billid=(select max(billid) from bill where billgrcid=" & BillGuestId & " and billplanid=6) and convert(varchar(20),getdate(),101)=convert(varchar(20),billtime,101)"

        objDBase = DbaseService.getInstance
        Try
            CurrentTime = Now
            PlanDetails = objDBase.DsWithoutUpdate(SQL_query)

            Try
                objlog.write2LogFile("test", SQL_query)
            Catch ex As Exception

            End Try


            If PlanDetails.Tables(0).Rows.Count > 0 Then
                DefaultPlan = False
                Try
                    objlog.write2LogFile("test", "false")
                Catch ex As Exception

                End Try

            Else

                Try
                    objlog.write2LogFile("test", "true")
                Catch ex As Exception

                End Try

                DefaultPlan = True
            End If
        Catch ex As Exception

        End Try
        Return DefaultPlan
    End Function
    ReadOnly Property isBCMachine() As Boolean
        Get
            If BCID > 0L Then
                Return True
            Else
                Return False
            End If
        End Get
    End Property
    ReadOnly Property isActiveBCMachine() As Boolean
        Get
            If BCSTATUS Is Nothing Then
                Return False
            Else
                Return True
            End If
        End Get
    End Property
    ReadOnly Property isNSG() As Boolean
        Get
            If BCNSGID > 0 Then
                Return True
            Else
                Return False
            End If
        End Get
    End Property
    ReadOnly Property isRequiredValidity() As Boolean
        Get
            If BCUSEFREEVALIDITY > 0 Then
                Return True
            Else
                Return False
            End If
        End Get
    End Property
    ReadOnly Property FREEACCTIME() As Long
        Get
            If BCFREEACCTIME > 0L Then
                Return BCFREEACCTIME
            Else
                Return 0
            End If
        End Get
    End Property

    ReadOnly Property DefaultPlanID() As Long
        Get

            If BCACCESSID > 0L Then
                Return BCACCESSID
            Else
                Return 6
            End If
        End Get
    End Property

    ReadOnly Property RoomNo() As String
        Get
            If BCBILLROOMNO Is Nothing Then
                Return ""
            Else
                Return BCBILLROOMNO
            End If
        End Get
    End Property

    ReadOnly Property GuestID() As Long
        Get
            Dim ObjSysConfig As New CSysConfig
            If BCGUESTID > 0L Then
                Return BCGUESTID
            Else
                Return 0
            End If
        End Get
    End Property
    ReadOnly Property NSGID() As Long
        Get
            If BCNSGID > 0 Then
                Return BCNSGID
            Else
                Return 0
            End If
        End Get
    End Property


End Class
