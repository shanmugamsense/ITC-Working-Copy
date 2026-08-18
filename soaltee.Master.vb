Imports PMSPkgV1_0

Public Class soaltee
    Inherits System.Web.UI.MasterPage

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        'Dim objSysConfig As New CSysConfig
        'Me.PageTitle.InnerText = objSysConfig.GetConfig("HotelName")

        Dim ObjSysConfig As New CSysConfig

        If LiPrintLink.HRef = "#" Then
            LiPrintLink.HRef = ObjSysConfig.GetConfig("Print_URL")
        End If

    End Sub

End Class