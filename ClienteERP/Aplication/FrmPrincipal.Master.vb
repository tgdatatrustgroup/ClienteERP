Imports System.Data
Imports System.Data.SqlClient
Imports Telerik.Web.UI
Imports Telerik.Web.UI.Skins

Public Class FrmPrincipal
    Inherits System.Web.UI.MasterPage

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not Page.User.Identity.IsAuthenticated Then
            Response.Redirect("~/Sesion/Login.aspx", True)
        Else
            If Not IsPostBack Then
                Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
                Image1.ToolTip = conn.Database
                PonerMenu()
            End If
        End If
    End Sub

    Private Sub PonerMenu()
        Dim UserId As String
        UserId = Page.User.Identity.Name

        Dim Conta As Integer
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing

        cadena = "SELECT M.MNU_CODIGO As CMnu, M.MNU_DESCRIPCION As Ttip, M.MNU_BREVEDESCRIPCION As DMnu, M.MNU_CODIGO_PREDECESOR As PdreMnu, "
        cadena += "M.MNU_ORDEN As OMnu, Isnull((Select 1 From TBOPCION As O Where O.MNU_CODIGO = M.MNU_CODIGO), 0) As IsOP, "
        cadena += "Isnull((Select O.OPC_CODIGO From TBOPCION As O Where O.MNU_CODIGO = M.MNU_CODIGO), NULL) As COp, "
        cadena += "Case Isnull((Select 1 From TBOPCION As O Where O.MNU_CODIGO = M.MNU_CODIGO), 0) "
        cadena += "When 0 Then Null When 1 Then (Select O.OPC_BREVEDESCRIPCION From TBOPCION As O Where O.MNU_CODIGO = M.MNU_CODIGO) End As QEjcta, "
        cadena += "Case Isnull((Select 1 From TBOPCION As O Where O.MNU_CODIGO = M.MNU_CODIGO), 0) "
        cadena += "When 0 Then 1 Else Isnull((Select 1 From TBOPCION As O, TBOPCION_ROL As RL Where RL.OPC_CODIGO = O.OPC_CODIGO And "
        cadena += "O.MNU_CODIGO = M.MNU_CODIGO And RL.ROL_CODIGO = (Select RU.ROL_CODIGO from TBUSUARIOAPLIC As UA, TBROL_USUARIO As RU "
        cadena += "Where RU.USA_CODIGO = UA.USA_CODIGO AND UA.USA_ALIAS = @UN AND UA.CERP_CODIGO = M.CERP_CODIGO)), 0) End As VUsrio FROM TBMENU As M WHERE CERP_CODIGO = (Select CERP_CODIGO From TbUsuarioAplic Where USA_Alias =  @UN And CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK)) Order By PdreMnu Asc, OMnu Asc " 'IsOp Asc, 
        '0	    1       2       3           4       5       6       7       8 
        'CMnu   Ttip	DMnu	PdreMnu	    OMnu	IsOP	COp	    QEjcta	VUsrio
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = UserId
        cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = ConfigurationManager.AppSettings.Get("MyBase")
        Try
            RadMenu1.Items.Clear()
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                Dim dt = New DataTable()
                dt.Load(reader)
                Dim miRow As DataRow = dt.Rows(0)

                Dim miItemMenu As New RadMenuItem()
                Dim subItemMenu As New RadMenuItem()

                miItemMenu = New RadMenuItem()
                miItemMenu.Text = miRow.Item(2)
                miItemMenu.ToolTip = miRow.Item(1)
                miItemMenu.Attributes("Cmnu") = miRow.Item(0)

                If Not IsDBNull(miRow.Item(7)) Then
                    If miRow.Item(7).ToString.ToUpper = "AUTO" Then
                        miItemMenu.NavigateUrl = "frmAuto.aspx?N=" & miRow.Item(6)
                    Else
                        miItemMenu.NavigateUrl = miRow.Item(7)
                    End If
                End If
                RadMenu1.Items.Add(miItemMenu)

                dt.Rows.RemoveAt(0)
                Dim LEncntre As Boolean
                Conta = 0
                While dt.Rows.Count > 0
                    If Conta + 1 > dt.Rows.Count() Then
                        Exit While
                    End If
                    miRow = dt.Rows(Conta)
                    If miRow.Item(8) = 1 Then
                        LEncntre = False
                        For Each item As RadMenuItem In RadMenu1.GetAllItems()
                            If item.Attributes("Cmnu") = miRow.Item(3) Then
                                miItemMenu = New RadMenuItem()
                                miItemMenu.Text = miRow.Item(2)
                                miItemMenu.ToolTip = miRow.Item(1)
                                miItemMenu.Attributes("Cmnu") = miRow.Item(0)

                                If Not IsDBNull(miRow.Item(7)) Then
                                    If miRow.Item(7).ToString.ToUpper = "AUTO" Then
                                        miItemMenu.NavigateUrl = "frmAuto.aspx?N=" & miRow.Item(6)
                                    Else
                                        miItemMenu.NavigateUrl = miRow.Item(7)
                                    End If
                                End If

                                item.Items.Add(miItemMenu)
                                LEncntre = True
                                Exit For
                            End If
                        Next
                        If LEncntre = True Then
                            dt.Rows.RemoveAt(Conta)
                            Conta = 0
                        Else
                            Conta += 1
                        End If
                    Else
                        dt.Rows.RemoveAt(Conta)
                        Conta = 0
                    End If
                End While

                subItemMenu = New RadMenuItem()
                subItemMenu.Text = "Cambiar Contraseña"
                subItemMenu.NavigateUrl = "FrmCmbiarPwd.aspx"

                miItemMenu = New RadMenuItem()
                miItemMenu.Text = "Sesión"
                miItemMenu.Items.Add(subItemMenu)

                subItemMenu = New RadMenuItem()
                subItemMenu.Text = "Pregunta y Respuesta de Seguridad"
                subItemMenu.NavigateUrl = "FrmCPrgntaRspsta.aspx"
                miItemMenu.Items.Add(subItemMenu)

                subItemMenu = New RadMenuItem()
                subItemMenu.Text = "Usuario Registrado"
                subItemMenu.NavigateUrl = "FrmURgstrdo.aspx"
                miItemMenu.Items.Add(subItemMenu)

                subItemMenu = New RadMenuItem()
                subItemMenu.Text = "Cerrar Sesión"
                subItemMenu.ToolTip = "Click para cerrar Sesión"
                miItemMenu.Items.Add(subItemMenu)

                RadMenu1.Items.Add(miItemMenu)

                For Each item As RadMenuItem In RadMenu1.GetAllItems()
                    If item.Items.Count = 0 And item.NavigateUrl = String.Empty And item.Text <> "Cerrar Sesión" Then
                        item.Remove()
                    End If
                Next
            End If
        Catch e As SqlException

        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Sub


    Private Sub RadMenu1_ItemClick(sender As Object, e As RadMenuEventArgs) Handles RadMenu1.ItemClick
        If e.Item.Text = "Cerrar Sesión" Then
            FormsAuthentication.SignOut()
            FormsAuthentication.RedirectToLoginPage()
        End If
    End Sub

End Class