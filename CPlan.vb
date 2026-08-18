Public Enum PLANSTATUS
    ALL
    ACTIVEONLY
    DIACTIVEONLY
End Enum

Public Enum PLANTYPES
    ROOM
    NORMALCOUPON
    BULKCOUPON
    BULKEXTRACOUPON
    BC
    BANQUET
    FREE
End Enum

Public Enum PLANGROUP
    STANDARD = 0
    PREMIUM = 7
    Deluxe = 8
End Enum

Public Class CPlan
    Dim id As String
    Dim name As String
    Dim time As Long 'In Seconds
    Dim validity As Long 'In Seconds
    Dim Amount As Double
    Dim PlanType As Integer
    Dim IsActive As Boolean
    Dim publicip As Boolean
    Dim bandwidthUP, bandwidthDN As Long 'In KB
    Dim TotalConCurDev As Integer
    Dim IsMacChange As Boolean
    Dim PlanDesc As String
    Dim IdleTimeout As Long
    Dim MaxUpload As String
    Dim MaxDownload As String
    Dim MaxUsage As String


    Public Function getPlaninfo_ADC(ByVal ErPlanId As String) As Boolean


        If ErPlanId = "" Or ErPlanId = Nothing Then
            Return False
        End If

        Dim SQL_query, planId As String
        Dim objDbase As DbaseService

        Dim Ds As DataSet

        objDbase = DbaseService.getInstance

        id = ErPlanId

        planId = ErPlanId


        SQL_query = "SELECT * from Plans where planid = " & planId

        Ds = objDbase.DsWithoutUpdate(SQL_query)

        If Ds.Tables(0).Rows.Count > 0 Then
            name = Ds.Tables(0).Rows(0).Item("planname")
            time = Ds.Tables(0).Rows(0).Item("PlanDuration")
            validity = Ds.Tables(0).Rows(0).Item("PlanValidity")

            Amount = Ds.Tables(0).Rows(0).Item("PlanAmount")

            PlanType = Ds.Tables(0).Rows(0).Item("PlanType")
            IsActive = Ds.Tables(0).Rows(0).Item("IsActivePlan")
            publicip = Ds.Tables(0).Rows(0).Item("PubIPFeature")
            bandwidthUP = Ds.Tables(0).Rows(0).Item("PlanBandup")
            bandwidthDN = Ds.Tables(0).Rows(0).Item("PlanBanddown")
            IdleTimeout = Ds.Tables(0).Rows(0).Item("PlanIdleTimeout")
            MaxUpload = Ds.Tables(0).Rows(0).Item("PlanMaxUpload")
            MaxDownload = Ds.Tables(0).Rows(0).Item("PlanMaxDownload")
            MaxUsage = Ds.Tables(0).Rows(0).Item("PlanMaxUsage")

            Return True
        Else
            Return False
        End If


    End Function

    Public Function getPlaninfo(ByVal ErPlanId As String, Optional ByVal couponType As ECOUPONTYPE = ECOUPONTYPE.NA) As Boolean


        If ErPlanId = "" Or ErPlanId = Nothing Then
            Return False
        End If

        Dim SQL_query, planId As String
        Dim bulkExtraAmt As Double
        Dim objDbase As DbaseService

        Dim Ds As DataSet

        objDbase = DbaseService.getInstance

        id = ErPlanId

        If couponType = ECOUPONTYPE.BULKEXTRA Then
            SQL_query = "SELECT * from BulkExtras where bulkextraId = " & ErPlanId
            Ds = objDbase.DsWithoutUpdate(SQL_query)
            If Ds.Tables(0).Rows.Count > 0 Then
                planId = Ds.Tables(0).Rows(0).Item("bulkextraPlanId")
                bulkExtraAmt = Ds.Tables(0).Rows(0).Item("bulkextraAmount")
                Return True
            Else
                Return False
            End If
        Else
            planId = ErPlanId

        End If


        SQL_query = "SELECT * from Plans where planid = " & planId
        Ds = objDbase.DsWithoutUpdate(SQL_query)

        If Ds.Tables(0).Rows.Count > 0 Then
            name = Ds.Tables(0).Rows(0).Item("planname")
            time = Ds.Tables(0).Rows(0).Item("PlanDuration")
            validity = Ds.Tables(0).Rows(0).Item("PlanValidity")

            If couponType = ECOUPONTYPE.BULKEXTRA Then
                Amount = bulkExtraAmt
            Else
                Amount = Ds.Tables(0).Rows(0).Item("PlanAmount")
            End If

            PlanType = Ds.Tables(0).Rows(0).Item("PlanType")
            IsActive = Ds.Tables(0).Rows(0).Item("IsActivePlan")
            publicip = Ds.Tables(0).Rows(0).Item("PubIPFeature")
            bandwidthUP = Ds.Tables(0).Rows(0).Item("PlanBandup")
            bandwidthDN = Ds.Tables(0).Rows(0).Item("PlanBanddown")

            Return True
        Else
            Return False
        End If

    End Function

    Public Function getPlaninfo(ByVal ErPlanId As String, ByVal PlanType As String, ByVal DevCount As String) As Boolean


        Dim SQL_query As String
        Dim Ds As DataSet
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        Try

            SQL_query = "SELECT * from Plans where planid = " & ErPlanId
            Ds = objDbase.DsWithoutUpdate(SQL_query)

            If Ds.Tables(0).Rows.Count > 0 Then
                name = Ds.Tables(0).Rows(0).Item("planname")
                time = Ds.Tables(0).Rows(0).Item("PlanDuration")
                validity = Ds.Tables(0).Rows(0).Item("PlanValidity")
                Amount = Ds.Tables(0).Rows(0).Item("PlanAmount")
                PlanType = Ds.Tables(0).Rows(0).Item("PlanType")
                IsActive = Ds.Tables(0).Rows(0).Item("IsActivePlan")
                publicip = Ds.Tables(0).Rows(0).Item("PubIPFeature")
                bandwidthUP = Ds.Tables(0).Rows(0).Item("PlanBandup")
                bandwidthDN = Ds.Tables(0).Rows(0).Item("PlanBanddown")
                TotalConCurDev = Ds.Tables(0).Rows(0).Item("TotalConcurDevice")

                If Not IsDBNull(Ds.Tables(0).Rows(0).Item("PlanDescription")) Then
                    PlanDesc = Ds.Tables(0).Rows(0).Item("PlanDescription")
                End If
                Return True
            Else
                Return False
            End If

        Catch ex As Exception

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Error", ex)
        End Try

        'Dim SQL_query As String
        'Dim RefResultset As Odbc.OdbcDataReader
        'Dim objDbase As DbaseService

        'objDbase = DbaseService.getInstance

        'Try

        '    SQL_query = "SELECT * from plans where planid = " & ErPlanId
        '    RefResultset = objDbase.querySelect(SQL_query)

        '    If RefResultset.Read Then
        '        name = RefResultset("planname")
        '        time = RefResultset("PlanDuration")
        '        validity = RefResultset("PlanValidity")
        '        Amount = RefResultset("PlanAmount")
        '        PlanType = RefResultset("PlanType")
        '        IsActive = RefResultset("IsActivePlan")
        '        publicip = RefResultset("PubIPFeature")
        '        bandwidthUP = RefResultset("PlanBandup")
        '        bandwidthDN = RefResultset("PlanBanddown")
        '        TotalConCurDev = RefResultset("TotalConcurDevice")

        '        If Not IsDBNull(RefResultset("PlanDescription")) Then
        '            PlanDesc = RefResultset("PlanDescription")
        '        End If

        '        RefResultset.Close()
        '        Return True
        '    Else
        '        RefResultset.Close()
        '        Return False
        '    End If

        'Catch ex As Exception

        '    Dim ObjElog As LoggerService
        '    ObjElog = LoggerService.gtInstance
        '    ObjElog.writeExceptionLogFile("Error", ex)
        'End Try
    End Function

    Public Function getPlaninfo(ByVal ErPlanId As String, ByVal PlanType As String, ByVal DevCount As String, ByVal IsMACChangeOpt As String) As Boolean
        Dim SQL_query As String
        Dim DS As DataSet
        Dim objDbase As DbaseService

        objDbase = DbaseService.getInstance

        Try

            SQL_query = "SELECT * from Plans where planid = " & ErPlanId
            DS = objDbase.DsWithoutUpdate(SQL_query)

            If DS.Tables(0).Rows.Count > 0 Then
                name = DS.Tables(0).Rows(0).Item("planname")
                time = DS.Tables(0).Rows(0).Item("PlanDuration")
                validity = DS.Tables(0).Rows(0).Item("PlanValidity")
                Amount = DS.Tables(0).Rows(0).Item("PlanAmount")
                PlanType = DS.Tables(0).Rows(0).Item("PlanType")
                IsActive = DS.Tables(0).Rows(0).Item("IsActivePlan")
                publicip = DS.Tables(0).Rows(0).Item("PubIPFeature")
                bandwidthUP = DS.Tables(0).Rows(0).Item("PlanBandup")
                bandwidthDN = DS.Tables(0).Rows(0).Item("PlanBanddown")
                TotalConCurDev = DS.Tables(0).Rows(0).Item("TotalConcurDevice")
                IsMacChange = DS.Tables(0).Rows(0).Item("IsMacChangePlan")
                PlanDesc = DS.Tables(0).Rows(0).Item("PlanDescription")
                Return True
            Else
                Return False
            End If

        Catch ex As Exception

            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.writeExceptionLogFile("Error", ex)
        End Try
    End Function

    'Public Function getPlaninfo(ByVal Planid As Long, ByVal planType As ECOUPONTYPE) As Boolean
    '    Dim SQL_query As String
    '    Dim objDbase As DbaseService

    '    Dim RefResultset As Odbc.OdbcDataReader

    '    objDbase = DbaseService.getInstance

    '    SQL_query = "SELECT * from plans where planid = " & Planid
    '    RefResultset = objDbase.querySelect(SQL_query)
    '    id = Planid
    '    If RefResultset.Read Then
    '        name = RefResultset("planname")
    '        time = RefResultset("PlanDuration")
    '        validity = RefResultset("PlanValidity")
    '        Amount = RefResultset("PlanAmount")
    '        PlanType = RefResultset("PlanType")
    '        IsActive = RefResultset("IsActivePlan")
    '        publicip = RefResultset("PubIPFeature")
    '        bandwidthUP = RefResultset("PlanBandup")
    '        bandwidthDN = RefResultset("PlanBanddown")
    '        RefResultset.Close()
    '        Return True
    '    Else
    '        RefResultset.Close()
    '        Return False
    '    End If
    'End Function

    Public Function getPlaninfo(ByVal Planname As String, ByVal PlanType As Integer) As Boolean
        Dim SQL_query As String
        Dim objDbase As DbaseService

        Dim DS As DataSet

        objDbase = DbaseService.getInstance

        SQL_query = "select * from Plans where Planname = '" & Planname & "' And PlanType = " & PlanType
        DS = objDbase.DsWithoutUpdate(SQL_query)

        If DS.Tables(0).Rows.Count > 0 Then
            name = DS.Tables(0).Rows(0).Item("planname")
            time = DS.Tables(0).Rows(0).Item("DurationSeconds")
            validity = DS.Tables(0).Rows(0).Item("Validity")
            Amount = DS.Tables(0).Rows(0).Item("Amount")
            IsActive = DS.Tables(0).Rows(0).Item("IsActive")
            publicip = DS.Tables(0).Rows(0).Item("PubIP")
            bandwidthUP = DS.Tables(0).Rows(0).Item("Bandup")
            bandwidthDN = DS.Tables(0).Rows(0).Item("Banddown")
            Return True
        Else
            Return False
        End If
    End Function

    Public Function GetSeparateAmountToPMS(ByVal planId As String) As Double
        Dim SQL_query As String
        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader = Nothing

        objDbase = DbaseService.getInstance

        SQL_query = "SELECT PlanAmountToPMS from Plans where planid = " & planId
        Dim PlanPostAmount As Double = objDbase.scalarquery(SQL_query)
        Return PlanPostAmount

    End Function

    Public Function IsDispPlanAftDevRec(ByVal planId As String) As Boolean
        Dim SQL_query As String = ""
        Dim IsShowPlans As Boolean = False
        Try

            Dim objDbase As DbaseService
            Dim RefResultset As Odbc.OdbcDataReader = Nothing

            objDbase = DbaseService.getInstance

            SQL_query = "SELECT IsDispPlanAftDevRec FROM plans WHERE planid = " & planId
            IsShowPlans = objDbase.scalarquery(SQL_query)
            Return IsShowPlans

        Catch ex As Exception
            Dim ObjElog As LoggerService
            ObjElog = LoggerService.gtInstance
            ObjElog.write2LogFile("EX-IsDispPlanAftDevRec", SQL_query)
            ObjElog.writeExceptionLogFile("EX-IsDispPlanAftDevRec", ex)

            IsShowPlans = False
            Return IsShowPlans
        End Try

    End Function


    Public Function getAllPlans(ByVal reqPlanType As PLANTYPES, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String = ""
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = False"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "select * from Plans where PlanType = " & reqPlanType & " " & QueryPart2 & " Order By PlanDuration DESC"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

    Public Function getAllPlans_DevCnt(ByVal reqPlanType As PLANTYPES, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String = ""
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = False"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "select * from Plans where PlanType = " & reqPlanType & " " & QueryPart2 & " Order By TotalConcurDevice DESC"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

    Public Function getAllPlans_Asc(ByVal reqPlanType As PLANTYPES, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String = ""
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = False"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "select * from Plans where PlanType = " & reqPlanType & " " & QueryPart2 & " Order By PlanDuration"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

    Public Function getAllPlansOnlyFREE(ByVal reqPlanType As PLANTYPES, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String = ""
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = False"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "select * from Plans where PlanType = " & reqPlanType & " " & QueryPart2 & " Order By PlanDuration DESC"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

    Public Function getAllPlans_PlanGroup(ByVal reqPlanType As PLANGROUP, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String = ""
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = False"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "SELECT * FROM Plans WHERE PlanGroup = " & reqPlanType & " " & QueryPart2 & " Order By PlanDuration Desc"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

    Public Function getAllPlans_PlanGroup_OrderByAmount(ByVal reqPlanType As PLANGROUP, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String = ""
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = False"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "SELECT * FROM Plans WHERE PlanGroup = " & reqPlanType & " " & QueryPart2 & " Order By PlanAmount Asc"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

    Public Function getAllPlansOrderByAmount(ByVal reqPlanType As PLANTYPES, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String = ""
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 0"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "select * from Plans where PlanType = " & reqPlanType & " " & QueryPart2 & " Order By PlanAmount Asc"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function


    Public Function getAllPlansOrderByPlanAmtToPMS(ByVal reqPlanType As PLANTYPES, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String = ""
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 0"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "select * from Plans where PlanType = " & reqPlanType & " " & QueryPart2 & " Order By PlanAmountToPMS Asc"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

    Public Function getAllPlansOrderByAmountDesc(ByVal reqPlanType As PLANTYPES, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String = ""
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 0"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "select * from Plans where PlanType = " & reqPlanType & " " & QueryPart2 & " Order By PlanAmount DESC"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

    Public Function getAllPlansWithFreePlan(ByVal reqPlanType As PLANTYPES, ByVal reqPlanTypeFree As PLANTYPES, ByVal reqPlanStatus As PLANSTATUS) As DataSet
        Dim SQL_query As String
        Dim QueryPart2 As String = ""

        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        If reqPlanStatus = PLANSTATUS.ACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 1"
        ElseIf reqPlanStatus = PLANSTATUS.DIACTIVEONLY Then
            QueryPart2 = " And IsActivePlan = 0"
        ElseIf reqPlanStatus = PLANSTATUS.ALL Then
            QueryPart2 = ""
        End If

        SQL_query = "select * from Plans where (PlanType = " & reqPlanTypeFree & " or PlanType = " & reqPlanType & ") " & QueryPart2 & " Order By PlanAmount Asc"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

    Public Function getCountryCode() As DataSet
        Dim SQL_query As String = ""
        Dim objDbase As DbaseService
        Dim refDataSet As DataSet

        objDbase = DbaseService.getInstance

        SQL_query = "select * from CountryCode where IsActive = 1 order by cname asc"
        refDataSet = objDbase.DsWithoutUpdate(SQL_query)

        Return refDataSet
    End Function

    Public Function FetchPlanId(ByVal Userid As String) As String
        Dim sql_query As String = ""

        Dim objDbase As DbaseService
        objDbase = DbaseService.getInstance
        Dim T_Planid As String = "0"


        Try

            sql_query = "select CouponPlanId from Coupons where CouponUserid='" & Userid & "' order by Couponid desc"
            T_Planid = objDbase.scalarquery(sql_query)

            If T_Planid = "" Or T_Planid = Nothing Then
                Return "-1"
            Else
                Return T_Planid
            End If


        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-GetPlanId", ex)

            logger.write2LogFile("EX-GetPlanId", sql_query)

            Return "-1"
        End Try

    End Function

    Public Function FetchCompPlanid(ByRef userCntxt As UserContext) As String

        Dim SQL_query As String = ""

        Try

            Dim PlanId As Integer
            Dim objDBase As DbaseService = DbaseService.getInstance

            SQL_query = "SELECT CompPlanid FROM complimentary WHERE compcode = '" & userCntxt.item("guestcfa0") & "'"
            PlanId = objDBase.scalarquery(SQL_query)
            If PlanId <> 0 Then
                Return PlanId
            Else
                Return Nothing
            End If

        Catch ex As Exception
            Dim logger As LoggerService = LoggerService.gtInstance
            logger.writeExceptionLogFile("Ex-FetchCompPlanid", ex)

            logger.write2LogFile("EX-FetchCompPlanid", SQL_query)

            Return Nothing
        End Try

    End Function


    ReadOnly Property planId() As String
        Get
            Return id
        End Get
    End Property

    ReadOnly Property planName() As String
        Get
            Return name
        End Get
    End Property

    ReadOnly Property planTime() As Long
        Get
            Return time
        End Get
    End Property

    ReadOnly Property planTimeinHMS() As String
        Get
            Return GetPlanTime2(time)
        End Get
    End Property

    ReadOnly Property planValidity() As Long
        Get
            Return validity
        End Get
    End Property

    ReadOnly Property planValidityinHMS() As String
        Get
            Return GetPlanTime2(validity)
        End Get
    End Property

    ReadOnly Property planAmount() As Double
        Get
            Return Amount
        End Get
    End Property

    ReadOnly Property isCouponPlan() As Boolean
        Get
            Return PlanType
        End Get
    End Property

    ReadOnly Property isActivePlan() As Boolean
        Get
            Return IsActive
        End Get
    End Property

    ReadOnly Property isPublicIPPlan() As Boolean
        Get
            Return publicip
        End Get
    End Property

    ReadOnly Property planBWUP() As String
        Get
            Return bandwidthUP
        End Get
    End Property

    ReadOnly Property planBWDN() As String
        Get
            Return bandwidthDN
        End Get
    End Property

    ReadOnly Property TotalConCurrentDev() As String
        Get
            Return TotalConCurDev
        End Get
    End Property

    ReadOnly Property IsMacChangePlan() As String
        Get
            Return IsMacChange
        End Get
    End Property

    ReadOnly Property PlanDescription() As String
        Get
            Return PlanDesc
        End Get
    End Property

    ReadOnly Property planIdleTimeout() As Long
        Get
            Return IdleTimeout
        End Get
    End Property

    ReadOnly Property PlanMaxUpload() As Long
        Get
            Return MaxUpload
        End Get
    End Property

    ReadOnly Property PlanMaxDownload() As Long
        Get
            Return MaxDownload
        End Get
    End Property

    ReadOnly Property PlanMaxUsage() As Long
        Get
            Return MaxUsage
        End Get
    End Property

    'Returns the clocktimes to the format "HH:MM:SS"  from seconds
    Private Function Sec2HMS(ByVal Clockticks As Long) As String
        Dim HH, MM, SS, Rticks
        HH = CLng(((Clockticks / 3600) * 10 - 4.9) / 10)
        Rticks = Clockticks - (HH * 3600)
        MM = CLng(((Rticks / 60) * 10 - 4.9) / 10)
        SS = Clockticks - (MM * 60 + HH * 3600)
        Return HH & "Hrs: " & MM & "Min: " & SS & "Sec"
    End Function

    Public Function GetPlanTime2(ByVal Planduration As Long) As String
        Dim lngDurationSec As Long
        lngDurationSec = Planduration
        If (lngDurationSec \ 2678400) > 0 Then
            Return CStr(lngDurationSec \ 2678400) & " Month(s)"
        ElseIf (lngDurationSec \ 86400) = 7 Or (lngDurationSec \ 86400) = 14 Or (lngDurationSec \ 86400) = 21 Or (lngDurationSec \ 86400) = 28 Then
            Return CStr(lngDurationSec \ (86400 * 7)) & " Week(s)"
        ElseIf (lngDurationSec \ 86400) >= 1 Then
            Return CStr(lngDurationSec \ 86400) & " Day(s)"
        ElseIf (lngDurationSec \ 3600) > 0 Then
            Return CStr(lngDurationSec \ 3600) & " Hour(s)"
        ElseIf (lngDurationSec \ 60) > 0 Then
            Return CStr(lngDurationSec \ 60) & " Minute(s)"
        End If
    End Function

    Public Function GetPlanTime2DaysOnly(ByVal Planduration As Long) As String
        Dim lngDurationSec As Long
        lngDurationSec = Planduration
        If (lngDurationSec \ 2678400) > 0 Then
            Return CStr(lngDurationSec \ 86400)
        ElseIf (lngDurationSec \ 86400) = 7 Or (lngDurationSec \ 86400) = 14 Or (lngDurationSec \ 86400) = 21 Or (lngDurationSec \ 86400) = 28 Then
            Return CStr(lngDurationSec \ 86400)
        ElseIf (lngDurationSec \ 86400) >= 1 Then
            Return CStr(lngDurationSec \ 86400)
        ElseIf (lngDurationSec \ 3600) > 0 Then
            Return CStr(lngDurationSec \ 3600)
        ElseIf (lngDurationSec \ 60) > 0 Then
            Return CStr(lngDurationSec \ 60)
        End If
    End Function

End Class
