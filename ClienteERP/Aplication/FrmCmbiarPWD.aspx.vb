Imports Telerik.Web.UI

Public Class FrmCmbiarPWD
    Inherits RadAjaxPage

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        On Error Resume Next
        If Not User.Identity.IsAuthenticated Then
            Response.Redirect("~/Sesion/Login.aspx", True)
        End If
    End Sub

    Private Sub CambiarPassw_Unload(sender As Object, e As System.EventArgs) Handles Me.Unload
        Me.Dispose()
    End Sub

End Class
