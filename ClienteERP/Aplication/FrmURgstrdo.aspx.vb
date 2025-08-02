Imports System.Data
Imports System.Data.SqlClient

Public Class FrmURgstrdo
    Inherits Telerik.Web.UI.RadAjaxPage
    Dim conexstr As String

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If User.Identity.IsAuthenticated Then
            conexstr = ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString
            TraerDatosBasicos(User.Identity.Name)
        Else
            Response.Redirect("~/Sesion/Login.aspx", True)
        End If
    End Sub

    Private Sub TraerDatosBasicos(ByVal Nck_Nme_User As String)
        Dim conn As New SqlConnection(conexstr)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing

        cadena = "Select Usa_Nombre From TbUsuarioAplic Where Usa_Alias = @NN;"

        Dim cmd As SqlCommand = New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@NN", SqlDbType.VarChar, 255).Value = Nck_Nme_User

        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                reader.Read()
                lbl_Persona.Text = reader.GetValue(0)
                lbl_Bienvenido.Text = "Bienvenido(a)"
                lbl_Persona.Text = "Señor(a): " & lbl_Persona.Text
            End If
        Catch e As SqlException
            Throw e
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Sub

    Private Sub Btn_AceptarBienvenida_Click(sender As Object, e As System.EventArgs) Handles Btn_AceptarBienvenida.Click
        Response.Redirect("~/Aplication/FrmAbout.aspx", True)
    End Sub

    Private Sub Bienvenida_Unload(sender As Object, e As System.EventArgs) Handles Me.Unload
        Me.Dispose()
    End Sub

End Class