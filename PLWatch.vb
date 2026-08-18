
Public Class PLWatch
    Private Shared gtplwatch As PLWatch

    Private Sub New()
        'nothing
    End Sub

    Public Shared Function getInstance() As PLWatch
        If gtplwatch Is Nothing Then gtplwatch = New PLWatch
        Return gtplwatch
    End Function

    Public Sub CreateWatch(ByVal MAC As String)
        Dim SQL_query As String
        Dim objDBase As DbaseService
        Dim Maccount As Integer = -1


        objDBase = DbaseService.getInstance
        SQL_query = "select count(*) as MACCount from PostLoginWatch where PLWMAC = '" & MAC & "'"

        Maccount = objDBase.scalarquery(SQL_query)

        If Maccount > 0 Then
            'Update based on MAC update now, n
            SQL_query = "update PostLoginWatch set PLWTime = '" & Now & "', PLWStatus='n' where PLWMAC = '" & MAC & "'"
        Else
            'inser, now, n
            SQL_query = "insert into PostLoginWatch(PLWMAC, PLWTime, PLWStatus) values('" & MAC & "', '" & Now & "','n')"

        End If
        objDBase.insertUpdateDelete(SQL_query)

    End Sub

    Public Sub DeleteWatch(ByVal MAC As String)
        Dim SQL_query As String
        Dim objDBase As DbaseService

        SQL_query = "delete from PostLoginWatch where PLWMAC = '" & MAC & "'"
        objDBase = DbaseService.getInstance
        objDBase.insertUpdateDelete(SQL_query)

    End Sub

End Class
