Imports System.Data
Imports System.Data.SqlClient

Public Class FrmCPrgntaRspsta
    Inherits Telerik.Web.UI.RadAjaxPage

    Dim conexstr As String

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not User.Identity.IsAuthenticated Then
            Response.Redirect("~/Sesion/Login.aspx", True)
        End If
    End Sub

    Private Sub Btn_CancelPrRes_Click(sender As Object, e As EventArgs) Handles Btn_CancelPrRes.Click
        Response.Redirect("~/Aplication/FrmAbout.aspx", True)
    End Sub

    Private Sub Btn_CambiarPrRes_Click(sender As Object, e As EventArgs) Handles Btn_CambiarPrRes.Click
        If Membership.ValidateUser(User.Identity.Name, txb_CurrentPw.Text) = True Then
            Dim authProvider As New MiMshipProvider.Ms_Provider
            Dim como As Integer
            Dim conn As SqlConnection = New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
            Dim cmd As SqlCommand = New SqlCommand("Update TbDetalle_SeguridadUsuarios Set DSU_PAnswer = @PW, DSU_PQstion = @PQ Where USA_Codigo = (Select USA_Codigo From TBUsuarioAplic Where Usa_Alias = @NN);", conn)
            cmd.Parameters.Add("@PW", SqlDbType.VarChar, 255).Value = authProvider.EncPassword(txb_RspNew.Text)
            cmd.Parameters.Add("@PQ", SqlDbType.VarChar, 255).Value = txb_QstNew.Text
            cmd.Parameters.Add("@NN", SqlDbType.VarChar, 255).Value = User.Identity.Name

            Try
                conn.Open()
                como = cmd.ExecuteNonQuery
                If como > 0 Then
                    lbl_Errores.Text = "Se ha modificado con éxito la pregunta y respuesta de seguridad"
                End If
            Catch erroNoAfil As SqlException
                lbl_Errores.Text = "Se ha generado un error al intentar modificar la pregunta y respuesta de seguridad"
            Finally
                conn.Close()
            End Try
        Else
            lbl_Errores.Text = "El password suministrado no es correcto. Imposible modificar."
        End If
    End Sub

End Class