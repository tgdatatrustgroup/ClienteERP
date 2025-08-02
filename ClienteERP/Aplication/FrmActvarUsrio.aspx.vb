Imports Telerik.Web.UI
Imports System
Imports System.Data
Imports System.Data.Sql
Imports System.Data.SqlClient
Imports Telerik.Web.UI.OrgChartStyles
Imports Telerik.Web.UI.Map

Public Class FrmActvarUsrio
    Inherits Telerik.Web.UI.RadAjaxPage

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not User.Identity.IsAuthenticated Then
            Response.Redirect("~/Sesion/Login.aspx", True)
        Else
            If User.IsInRole("1") = False Then 'SuperUsuario
                Response.Redirect("~/Sesion/Login.aspx", True)
            Else
                hfl_MK.Value = ConfigurationManager.AppSettings.Get("MyBase")
                Rdg_Usrios.DataBind()
                RadAjaxManager1.AjaxSettings.AddAjaxSetting(Rdg_Usrios, Rdg_Usrios)
                RadAjaxManager1.AjaxSettings.AddAjaxSetting(Rdg_Usrios, Wnd_MdfcarPwd)
                RadAjaxManager1.AjaxSettings.AddAjaxSetting(btn_CnclarCPwd, Wnd_MdfcarPwd)
                RadAjaxManager1.AjaxSettings.AddAjaxSetting(btn_CnclarCPwd, Rdg_Usrios)

                RadAjaxManager1.AjaxSettings.AddAjaxSetting(Rdg_Usrios, Wnd_ActvarUsrio)
                RadAjaxManager1.AjaxSettings.AddAjaxSetting(btn_CnclarActvarUsrio, Wnd_ActvarUsrio)
                RadAjaxManager1.AjaxSettings.AddAjaxSetting(btn_CnclarActvarUsrio, Rdg_Usrios)
            End If
        End If
    End Sub

    Private Sub Rdg_Usrios_ItemDataBound(sender As Object, e As GridItemEventArgs) Handles Rdg_Usrios.ItemDataBound
        If (TypeOf e.Item Is GridDataItem) Then
            Dim miItem As GridDataItem = DirectCast(e.Item, GridDataItem)
            Dim TPwd As String = miItem("TPwd").Text
            Dim Actvo As String = miItem("Actvo").Text
            Dim Nmbre As String = miItem("Nombre").Text
            Dim btnCPwd As ImageButton = DirectCast(miItem("CPwd").Controls(0), ImageButton)
            Dim btnBlquear As ImageButton = DirectCast(miItem("Actvar").Controls(0), ImageButton)
            If TPwd = "Con Pwd" Then
                btnCPwd.ToolTip = "Cambiar Pwd a " & Nmbre
                btnCPwd.ImageUrl = "~/Images/Edit16.png"
                btnBlquear.Visible = True
                If Actvo = "Activo" Then
                    btnBlquear.ImageUrl = "~/Images/lcked.png"
                    btnBlquear.ToolTip = "Desactivar Usuario de " & Nmbre
                Else
                    btnBlquear.ImageUrl = "~/Images/unlcked.png"
                    btnBlquear.ToolTip = "Activar Usuario de " & Nmbre
                End If
            Else
                btnCPwd.ToolTip = "Crear Pwd a " & Nmbre
                btnCPwd.ImageUrl = "~/Images/Psw.png"
                btnBlquear.Visible = False
            End If
        End If
    End Sub

    Private Sub LmpiarNvoPwd()
        lbl_ErrorMdfcarPwd.Text = String.Empty
        lbl_OkMdfcarPwd.Text = String.Empty
        tbx_NvoPwd.Text = String.Empty
        tbx_CNvoPwd.Text = String.Empty
        btn_CnclarCPwd.Text = "Cancelar"
        btn_CmbiarPwd.Visible = True
    End Sub

    Private Sub LmpiarActvarUsrio()
        lbl_ErrorActvarUsrio.Text = String.Empty
        lbl_OkActvarUsrio.Text = String.Empty
        btn_CnclarActvarUsrio.Text = "Cancelar"
        btn_ActvarUsrio.Visible = True
    End Sub

    Private Sub Rdg_Usrios_ItemCommand(sender As Object, e As GridCommandEventArgs) Handles Rdg_Usrios.ItemCommand
        Select Case e.CommandName
            Case "CPwd"                       '--1. Crear o Cambiar Pwd a Usuario
                LmpiarNvoPwd()
                If DirectCast(e.Item, GridDataItem)("TPwd").Text = "Con Pwd" Then
                    lbl_TitCmbiarPwd.Text = "Cambiar Password a " & DirectCast(e.Item, GridDataItem)("Nombre").Text
                Else
                    lbl_TitCmbiarPwd.Text = "Crear Password a " & DirectCast(e.Item, GridDataItem)("Nombre").Text
                End If
                hfl_CUsrioPwd.Value = DirectCast(e.Item, GridDataItem).GetDataKeyValue("US_Codigo").ToString
                Wnd_MdfcarPwd.Visible = True
            Case "Actvar"                      '--2. Activar o Desactivar Usuario.
                LmpiarActvarUsrio()
                If DirectCast(e.Item, GridDataItem)("Actvo").Text = "Activo" Then
                    lbl_TitActvarUsrio.Text = "Desactivar Usuario a " & DirectCast(e.Item, GridDataItem)("Nombre").Text
                Else
                    lbl_TitActvarUsrio.Text = "Activar Usuario a " & DirectCast(e.Item, GridDataItem)("Nombre").Text
                End If
                hfl_CUsrioActvar.Value = DirectCast(e.Item, GridDataItem).GetDataKeyValue("Codigo").ToString
                Wnd_ActvarUsrio.Visible = True
        End Select
    End Sub

    Private Sub btn_CmbiarPwd_Click(sender As Object, e As EventArgs) Handles btn_CmbiarPwd.Click
        If Page.IsValid Then
            Dim authProvider As New MiMshipProvider.Ms_Provider
            Dim conn As SqlConnection = New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
            Dim cadena As String
            If lbl_TitCmbiarPwd.Text.Contains("Cambiar ") Then
                cadena = "Update TBDETALLE_SEGURIDADUSUARIOS Set DSU_PSSWRD = @NP, DSU_IPFLLDOS = 0, DSU_FIPFLLDOS = GETDATE(), DSU_FIAFLLDOS = GETDATE(), DSU_IAFLLDOS = 0, DSU_UCPSSWRD = GETDATE() Where USA_CODIGO = @CD;"
                Dim cmd As SqlCommand = New SqlCommand(cadena, conn)
                cmd.Parameters.Add("@NP", SqlDbType.VarChar, 255).Value = authProvider.EncPassword(tbx_NvoPwd.Text)
                cmd.Parameters.Add("@CD", SqlDbType.BigInt).Value = hfl_CUsrioPwd.Value
                Try
                    conn.Open()
                    cmd.ExecuteNonQuery()
                    btn_CnclarCPwd.Text = "Cerrar"
                    btn_CmbiarPwd.Visible = False
                    lbl_OkMdfcarPwd.Text = "Se ha modificado el password de acceso con éxito."
                Catch erroNoAfil As SqlException
                    lbl_ErrorMdfcarPwd.Text = "Se ha generado el siguiente error al intentar cambiar el password: " & erroNoAfil.Message
                Finally
                    conn.Close()
                End Try
            Else
                cadena = "Insert Into TBDETALLE_SEGURIDADUSUARIOS (USA_CODIGO, DSU_PSSWRD, DSU_ACTVO, DSU_FCRCION, DSU_APRVDO, DSU_IPFLLDOS, DSU_FIPFLLDOS, DSU_IAFLLDOS, DSU_FIAFLLDOS) Values (@CD, @NP, 0, GETDATE(), 1, 0, GETDATE(), 0, GETDATE());"
                Dim cmd As SqlCommand = New SqlCommand(cadena, conn)
                cmd.Parameters.Add("@NP", SqlDbType.VarChar, 255).Value = authProvider.EncPassword(tbx_NvoPwd.Text)
                cmd.Parameters.Add("@CD", SqlDbType.BigInt).Value = hfl_CUsrioPwd.Value
                Try
                    conn.Open()
                    cmd.ExecuteNonQuery()
                    btn_CnclarCPwd.Text = "Cerrar"
                    btn_CmbiarPwd.Visible = False
                    lbl_OkMdfcarPwd.Text = "Se ha creado el password de acceso con éxito."
                Catch erroNoAfil As SqlException
                    lbl_ErrorMdfcarPwd.Text = "Se ha generado el siguiente error al intentar crear el password: " & erroNoAfil.Message
                Finally
                    conn.Close()
                End Try
            End If
        End If
    End Sub

    Private Sub btn_CnclarCPwd_Click(sender As Object, e As EventArgs) Handles btn_CnclarCPwd.Click
        If btn_CnclarCPwd.Text = "Cerrar" Then
            Rdg_Usrios.Rebind()
        End If
        Wnd_MdfcarPwd.Visible = False
    End Sub

    Private Sub btn_ActvarUsrio_Click(sender As Object, e As EventArgs) Handles btn_ActvarUsrio.Click
        Dim authProvider As New MiMshipProvider.Ms_Provider
        Dim conn As SqlConnection = New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String

        If lbl_TitActvarUsrio.Text.Contains("Activar ") Then
            cadena = "Update TBDETALLE_SEGURIDADUSUARIOS Set DSU_ACTVO = 0, DSU_APRVDO = 1,  DSU_IPFLLDOS = 0, DSU_FIPFLLDOS = GETDATE(), DSU_FIAFLLDOS = GETDATE(), DSU_IAFLLDOS = 0 Where USA_CODIGO = @CD;"
            Dim cmd As SqlCommand = New SqlCommand(cadena, conn)
            cmd.Parameters.Add("@CD", SqlDbType.BigInt).Value = hfl_CUsrioActvar.Value
            Try
                conn.Open()
                cmd.ExecuteNonQuery()
                btn_CnclarActvarUsrio.Text = "Cerrar"
                btn_ActvarUsrio.Visible = False
                lbl_OkActvarUsrio.Text = "Se ha activado el usuario con éxito."
            Catch erroNoAfil As SqlException
                lbl_ErrorMdfcarPwd.Text = "Se ha generado el siguiente error al intentar activar el usuario: " & erroNoAfil.Message
            Finally
                conn.Close()
            End Try
        Else
            cadena = "Update TBDETALLE_SEGURIDADUSUARIOS Set DSU_ACTVO = 1, DSU_APRVDO = 0,  DSU_IPFLLDOS = 0, DSU_FIPFLLDOS = GETDATE(), DSU_FIAFLLDOS = GETDATE(), DSU_IAFLLDOS = 0 Where USA_CODIGO = @CD;"
            Dim cmd As SqlCommand = New SqlCommand(cadena, conn)
            cmd.Parameters.Add("@CD", SqlDbType.BigInt).Value = hfl_CUsrioActvar.Value
            Try
                conn.Open()
                cmd.ExecuteNonQuery()
                btn_CnclarActvarUsrio.Text = "Cerrar"
                btn_ActvarUsrio.Visible = False
                lbl_OkActvarUsrio.Text = "Se ha desactivado el usuario con éxito."
            Catch erroNoAfil As SqlException
                lbl_ErrorMdfcarPwd.Text = "Se ha generado el siguiente error al intentar desactivar el usuario: " & erroNoAfil.Message
            Finally
                conn.Close()
            End Try
        End If
    End Sub

    Private Sub btn_CnclarActvarUsrio_Click(sender As Object, e As EventArgs) Handles btn_CnclarActvarUsrio.Click
        If btn_CnclarActvarUsrio.Text = "Cerrar" Then
            Rdg_Usrios.Rebind()
        End If
        Wnd_ActvarUsrio.Visible = False
    End Sub
End Class