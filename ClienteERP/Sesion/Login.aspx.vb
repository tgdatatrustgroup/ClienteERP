Public Class Login
    Inherits Telerik.Web.UI.RadAjaxPage

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not IsPostBack Then
        End If
    End Sub

    Private Sub Login_Unload(sender As Object, e As EventArgs) Handles Me.Unload
        Me.Dispose()
    End Sub

    Private Sub Login1_LoggedIn(sender As Object, e As EventArgs) Handles Login1.LoggedIn
        Response.Redirect("~/Aplication/FrmAbout.aspx", True)
    End Sub
End Class