Public Class FreeAccess
    Private _freeRoomNo As String
    Private _remarks As String
    Private _freeAccessId As Long

    Public Sub New(ByVal roomNo As String)
        Call getRoomInfo(roomNo)
    End Sub

    Private Sub getRoomInfo(ByVal roomNo As String)
        Dim SQL_query As String

        Dim objDbase As DbaseService
        Dim RefResultset As Odbc.OdbcDataReader

        objDbase = DbaseService.getInstance

        SQL_query = "SELECT * FROM FreeAccess WHERE (FreeAccessRoom = '" & roomNo & "' AND IsActiveFreeAccess = 1)"
        RefResultset = objDbase.querySelect(SQL_query)

        If RefResultset.Read() Then
            _freeRoomNo = RefResultset("FreeAccessRoom")
            _remarks = RefResultset("FreeAccessRemarks")
            _freeAccessId = RefResultset("FreeAccessPlanId")
        Else
            _freeRoomNo = Nothing
            _remarks = Nothing
            _freeAccessId = 0
        End If
    End Sub



    ReadOnly Property isFreeRoom() As Boolean
        Get
            If _freeRoomNo Is Nothing Then
                Return False
            Else
                Return True
            End If
        End Get
    End Property

    ReadOnly Property freePlanId() As Long
        Get
            Dim ObjSysConfig As New CSysConfig

            If _freeAccessId > 0 Then
                Return _freeAccessId
            Else
                Return ObjSysConfig.GetConfig("DftFreePlanId")
            End If
        End Get
    End Property

End Class
