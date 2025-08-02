Imports System.Data.SqlClient
Imports System.Drawing
Imports Telerik.Web.UI

Public Class FrmAuto
    Inherits RadAjaxPage

    Private HflPreVrbles(0 To 8) As String
    Private HflVrbles(0 To 20, 0 To 40) As String

    Public Shared WStepActve As Integer
    Public Shared VntnaActual As Integer
    Public Shared GridActual As String
    Public Shared W1StepActve As Integer
    Private Viene_NeedData As Boolean = False

    Enum TpoPrmtro
        TpoSelect = 1
        TpoInsert = 2
        TpoUpdate = 3
        TpoDelete = 4
        TpoSiguiente = 5
        TpoAnterior = 6
        TpoGrabar = 7
    End Enum

    Private Function TraerCdgoPrsnaUsuario() As String
        TraerCdgoPrsnaUsuario = "0"
        Dim conexstr = ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString
        Dim conn As New SqlConnection(conexstr)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        cadena = "SELECT USA_CODIGO FROM TBUSUARIOAPLIC WHERE USA_ALIAS = @NN"
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@NN", SqlDbType.VarChar, 255).Value = User.Identity.Name
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                reader.Read()
                If Not IsDBNull(reader.GetValue(0)) Then
                    TraerCdgoPrsnaUsuario = CStr(reader.GetValue(0)).Trim
                Else
                    TraerCdgoPrsnaUsuario = "0"
                End If
            End If
        Catch e As SqlException
            TraerCdgoPrsnaUsuario = "0"
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Function

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not User.Identity.IsAuthenticated Then
            Response.Redirect("~/Sesion/Login.aspx", True)
        Else
            If IsDBNull(Request.QueryString("N")) Then
                Response.Redirect("~/Sesion/Login.aspx", True)
            Else
                If Not IsPostBack Then
                    WStepActve = 0
                    Hfl_CdgoUsrio.Value = TraerCdgoPrsnaUsuario()
                    If HflPreVrbles(1) = "1" Then
                        Dim miGrid As RadGrid = FindControlRecursive2(PHCntndor, "RadGrid0")
                        PoneData(miGrid, 0)
                        If miGrid.Items.Count > 0 Then
                            miGrid.Items(0).Selected = True
                        End If
                        PonerAyudaVisual(miGrid)
                    End If
                    'Lbl_Titulo.Width = Unit.Pixel((Request.Browser.ScreenPixelsWidth) * 2 - 100)
                End If
            End If
        End If
    End Sub

    Private Function PoneInfoPreBsca() As Boolean
        PoneInfoPreBsca = True
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        '0.OPC_TITULO,              -->Título de la Opción
        '1.OPC_DIVIDIDO,            -->La opción es dividida si o no
        '2.OPC_TOTAL_OPCIONES,      -->Total de Divisiones de la opción
        '3.OPC_MUESTRA_RESUMEN,     -->La opción Muestra Resumen al Final 0=No 1=Si
        '4.OPC_MANEJAPANELES,       -->La opción Maneja Paneles 0=Solo Data 1=Paneles
        '5.TGP_CODIGO,              -->Si Maneja Paneles: Código del Tipo de Grupos de Paneles

        'faltan estas opciones
        '6.OPC_GRILLASJERARQUIA,    -->La opción Maneja Grillas en Jerarquia 0=Wizard 1=Jerarquia
        '7.OPC_MANEJATABS,          -->Si Maneja Grillas en Jerarquia: Maneja Tabs 0=No 1=Si
        '8.OPC_TIPOEDICION          -->Tipo de Edición: 0=Ventana Flotante 1=Editar en Grilla
        '                     0             1               2                    3                   4              5                6                  7                8
        cadena = "Select OPC_TITULO, OPC_DIVIDIDO, OPC_TOTAL_OPCIONES, OPC_MUESTRA_RESUMEN, OPC_MANEJAPANELES, TGP_CODIGO, OPC_GRILLASJERARQUIA, OPC_MANEJATABS, OPC_TIPOEDICION From TBOPCION Where OPC_CODIGO = @OP;"
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@OP", SqlDbType.BigInt).Value = Request.QueryString("N").ToString
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                reader.Read()

                HflPreVrbles(0) = reader.GetValue(0)                                ' Opc_Titulo
                If IsDBNull(reader.GetValue(1)) Then
                    HflPreVrbles(1) = "0"
                Else
                    HflPreVrbles(1) = IIf(reader.GetBoolean(1) = True, "1", "0")    ' Opc_Dividido
                End If
                HflPreVrbles(2) = reader.GetValue(2)                                ' Opc_Total_Opciones
                If IsDBNull(reader.GetValue(3)) Then
                    HflPreVrbles(3) = "0"
                Else
                    HflPreVrbles(3) = IIf(reader.GetBoolean(3) = True, "1", "0")    ' Opc_Muestra_Resumen
                End If
                If IsDBNull(reader.GetValue(4)) Then
                    HflPreVrbles(4) = "0"
                Else
                    HflPreVrbles(4) = IIf(reader.GetBoolean(4) = True, "1", "0")    ' Opc_ManejaPaneles
                End If
                If IsDBNull(reader.GetValue(5)) Then
                    HflPreVrbles(5) = "-1"
                Else
                    HflPreVrbles(5) = reader.GetValue(5)                            ' Tgp_Codigo: Tipo de Panel
                End If
                If IsDBNull(reader.GetValue(6)) Then
                    HflPreVrbles(6) = "0"
                Else
                    HflPreVrbles(6) = IIf(reader.GetBoolean(6) = True, "1", "0")    ' Opc_GrillasJerarquia
                End If
                If IsDBNull(reader.GetValue(7)) Then
                    HflPreVrbles(7) = "0"
                Else
                    HflPreVrbles(7) = IIf(reader.GetBoolean(7) = True, "1", "0")    ' Opc_ManejaTabs
                End If
                If IsDBNull(reader.GetValue(8)) Then
                    HflPreVrbles(8) = "0"
                Else
                    HflPreVrbles(8) = IIf(reader.GetBoolean(8) = True, "1", "0")    ' Opc_TipoEdicion
                End If
                ConfigurarPaneles()
                ReDim HflVrbles(0 To HflPreVrbles(2) - 1, 0 To 40)
            End If
        Catch e As SqlException
            PoneInfoPreBsca = False
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Function

    Private Sub PnerPnles(ByRef miPnel As RadPane, ByVal CualPnel As String)
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        ' 0.DPNL_CODIGO,                -->Código del Panel
        ' 1.DPNL_ES_FIJO,               -->El Panel es Fijo si o no
        ' 2.DPNL_ANCHO,                 -->Ancho del Panel
        ' 2.DPNL_ALTO,                  -->Alto del Panel
        ' 3.DPNL_ANCHO_MAXIMO,          -->Ancho Máximo del Panel
        ' 3.DPNL_ALTO_MAXIMO,           -->Alto Máximo del Panel
        ' 4.DPNL_TITULO,                -->Título para el Panel
        ' 5.DPNL_COLOR_BACKGROUND,      -->Color del Background del Panel
        ' 6.DPNL_TIENE_BOTONES,         -->El Panel tiene un barra de botones Si o No
        ' 7.DPNL_UBICACION_BOTONES,     -->Ubicación de la Barra de botones T,L,R,B
        ' 8.DPNL_VISTA_PARAPANEL        -->Vista a Mostrar en el Panel
        ' 9.DPNL_VISTA_CAMPOFILTRO      -->Campo de la Vista con el que se filtra
        '10.DPNL_CAMPOXAFILTRO          -->Campo de los que se envia en la opción con el cual se va a filtrar contra la vista

        '                          0            1            2              3                4                5                     6                     7                     8                    9                       10
        If CualPnel = "L" Or CualPnel = "R" Then
            cadena = "Select DPNL_CODIGO, DPNL_ES_FIJO, DPNL_ANCHO, DPNL_ANCHO_MAXIMO, DPNL_TITULO, DPNL_COLOR_BACKGROUND, DPNL_TIENE_BOTONES, DPNL_UBICACION_BOTONES, DPNL_VISTA_PARAPANEL, DPNL_VISTA_CAMPOFILTRO, DPNL_CAMPOXAFILTRO "
        Else
            cadena = "Select DPNL_CODIGO, DPNL_ES_FIJO, DPNL_ALTO, DPNL_ALTO_MAXIMO, DPNL_TITULO, DPNL_COLOR_BACKGROUND, DPNL_TIENE_BOTONES, DPNL_UBICACION_BOTONES, DPNL_VISTA_PARAPANEL, DPNL_VISTA_CAMPOFILTRO, DPNL_CAMPOXAFILTRO "
        End If
        cadena += "From TBDETALLE_PANELES Where OPC_CODIGO = @OP And DPNL_LRTB = '" & CualPnel & "'"
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@OP", SqlDbType.BigInt).Value = Request.QueryString("N").ToString
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                reader.Read()
                miPnel.ID = "RPnel" & CualPnel
                If Not IsDBNull(reader.GetValue(1)) Then
                    miPnel.Locked = reader.GetBoolean(1)
                End If
                If Not IsDBNull(reader.GetValue(2)) Then
                    miPnel.Width = Unit.Pixel(reader.GetValue(2))
                End If
                If Not IsDBNull(reader.GetValue(3)) Then
                    miPnel.MaxWidth = reader.GetValue(3)
                End If
                If Not IsDBNull(reader.GetValue(4)) Then
                    Dim miLabel As New Label
                    miLabel.Text = reader.GetValue(4)
                    miLabel.CssClass = "subtituCuadrado"
                    miLabel.Width = Unit.Percentage(99.2)
                    miPnel.Controls.Add(miLabel)
                End If
                If Not IsDBNull(reader.GetValue(5)) Then
                    miPnel.BackColor = ColorTranslator.FromHtml("#" & reader.GetValue(5))
                End If
                If Not IsDBNull(reader.GetValue(6)) Then
                    Dim miGVsta As New RadGrid
                    If reader.GetBoolean(6) = True Then
                        If Not IsDBNull(reader.GetValue(7)) Then
                            Dim miRSplter As New RadSplitter
                            miRSplter.ID = "RSpliterP" & CualPnel
                            miRSplter.Height = Unit.Pixel(836)
                            miRSplter.Width = Unit.Percentage(100)
                            miRSplter.Skin = "WebBlue"
                            Dim miRPne As RadPane
                            Dim miRadTBar As New RadToolBar

                            Select Case reader.GetValue(7)
                                Case "T"
                                    miRSplter.Orientation = Orientation.Horizontal
                                    miRPne = New RadPane
                                    miRPne.Height = Unit.Pixel(36)
                                    miRadTBar.ID = "TbarP" & CualPnel
                                    miRadTBar.Skin = "Office2007"
                                    miRadTBar.Orientation = Orientation.Horizontal
                                    PnerBtnesRToolBar(reader.GetValue(0), miRadTBar)
                                    miRPne.Controls.Add(miRadTBar)
                                    miRSplter.Controls.Add(miRPne)

                                    miRPne = New RadPane
                                    miGVsta.ID = "RGridVsta" & CualPnel
                                    miGVsta.RenderMode = RenderMode.Lightweight

                                    miRPne.Controls.Add(miGVsta)
                                    miRSplter.Controls.Add(miRPne)
                                    miPnel.Controls.Add(miRSplter)
                                Case "B"
                                    miRSplter.Orientation = Orientation.Horizontal
                                    miRPne = New RadPane
                                    miGVsta.ID = "RGridVsta" & CualPnel
                                    miGVsta.RenderMode = RenderMode.Lightweight

                                    miRPne.Controls.Add(miGVsta)
                                    miRSplter.Controls.Add(miRPne)
                                    miPnel.Controls.Add(miRSplter)

                                    miRPne = New RadPane
                                    miRPne.Height = Unit.Pixel(36)
                                    miRadTBar.ID = "TbarP" & CualPnel
                                    miRadTBar.Skin = "Office2007"
                                    miRadTBar.Orientation = Orientation.Horizontal
                                    PnerBtnesRToolBar(reader.GetValue(0), miRadTBar)

                                    miRPne.Controls.Add(miRadTBar)
                                    miRSplter.Controls.Add(miRPne)
                                Case "L"
                                    miRSplter.Orientation = Orientation.Vertical
                                    miRPne = New RadPane
                                    miRPne.Width = Unit.Pixel(84)
                                    miRadTBar.ID = "TbarP" & CualPnel
                                    miRadTBar.Skin = "Office2007"
                                    miRadTBar.Orientation = Orientation.Vertical
                                    PnerBtnesRToolBar(reader.GetValue(0), miRadTBar)
                                    miRPne.Controls.Add(miRadTBar)
                                    miRSplter.Controls.Add(miRPne)

                                    miRPne = New RadPane
                                    miGVsta.ID = "RGridVsta" & CualPnel
                                    miGVsta.RenderMode = RenderMode.Lightweight

                                    miRPne.Controls.Add(miGVsta)
                                    miRSplter.Controls.Add(miRPne)
                                    miPnel.Controls.Add(miRSplter)
                                Case "R"
                                    miRSplter.Orientation = Orientation.Vertical
                                    miRPne = New RadPane
                                    miGVsta.ID = "RGridVsta" & CualPnel
                                    miGVsta.RenderMode = RenderMode.Lightweight

                                    miRPne.Controls.Add(miGVsta)
                                    miRSplter.Controls.Add(miRPne)
                                    miPnel.Controls.Add(miRSplter)

                                    miRPne = New RadPane
                                    miRPne.Width = Unit.Pixel(84)
                                    miRadTBar.ID = "TbarP" & CualPnel
                                    miRadTBar.Skin = "Office2007"
                                    miRadTBar.Orientation = Orientation.Vertical
                                    PnerBtnesRToolBar(reader.GetValue(0), miRadTBar)

                                    miRPne.Controls.Add(miRadTBar)
                                    miRSplter.Controls.Add(miRPne)
                            End Select
                            Select Case CualPnel
                                Case "L"
                                    AddHandler miRadTBar.ButtonClick, AddressOf TbarPL_ButtonClick
                                    AddHandler miGVsta.NeedDataSource, AddressOf RGridVstaL_NeedDataSource
                                    Hfl_CVstaL.Value = reader.GetValue(8)
                                Case "R"
                                    AddHandler miRadTBar.ButtonClick, AddressOf TbarPR_ButtonClick
                                    AddHandler miGVsta.NeedDataSource, AddressOf RGridVstaR_NeedDataSource
                                    Hfl_CVstaR.Value = reader.GetValue(8)
                                Case "T"
                                    AddHandler miRadTBar.ButtonClick, AddressOf TbarPT_ButtonClick
                                    AddHandler miGVsta.NeedDataSource, AddressOf RGridVstaT_NeedDataSource
                                    Hfl_CVstaT.Value = reader.GetValue(8)
                                Case "B"
                                    AddHandler miRadTBar.ButtonClick, AddressOf TbarPB_ButtonClick
                                    AddHandler miGVsta.NeedDataSource, AddressOf RGridVstaB_NeedDataSource
                                    Hfl_CVstaB.Value = reader.GetValue(8)
                            End Select
                        End If
                    Else
                        miGVsta.ID = "RGridVsta" & CualPnel
                        miGVsta.RenderMode = RenderMode.Lightweight
                        Select Case CualPnel
                            Case "L"
                                Hfl_CVstaL.Value = reader.GetValue(8)
                                AddHandler miGVsta.NeedDataSource, AddressOf RGridVstaL_NeedDataSource
                            Case "R"
                                Hfl_CVstaR.Value = reader.GetValue(8)
                                AddHandler miGVsta.NeedDataSource, AddressOf RGridVstaR_NeedDataSource
                            Case "T"
                                Hfl_CVstaT.Value = reader.GetValue(8)
                                AddHandler miGVsta.NeedDataSource, AddressOf RGridVstaT_NeedDataSource
                            Case "B"
                                Hfl_CVstaB.Value = reader.GetValue(8)
                                AddHandler miGVsta.NeedDataSource, AddressOf RGridVstaB_NeedDataSource
                        End Select
                        miPnel.Controls.Add(miGVsta)
                    End If
                End If
            End If
        Catch e As SqlException

        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Sub

    Public Function GetDataTable(ByVal QVsta As String) As DataTable
        Dim conn As SqlConnection = New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
        Dim adapter As New SqlDataAdapter()
        adapter.SelectCommand = New SqlCommand("Select * From " & QVsta, conn)
        Dim myDataTable As New DataTable()
        conn.Open()
        Try
            adapter.Fill(myDataTable)
        Finally
            conn.Close()
        End Try
        Return myDataTable
    End Function

    Public Function GetDataTableH(ByVal Query As String) As DataTable
        Dim conn As SqlConnection = New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
        Dim adapter As New SqlDataAdapter()
        adapter.SelectCommand = New SqlCommand(Query, conn)
        Dim myDataTable As New DataTable()
        conn.Open()
        Try
            adapter.Fill(myDataTable)
        Finally
            conn.Close()
        End Try
        Return myDataTable
    End Function

    Protected Sub TbarPL_ButtonClick(sender As Object, e As RadToolBarEventArgs)

    End Sub

    Protected Sub TbarPR_ButtonClick(sender As Object, e As RadToolBarEventArgs)

    End Sub

    Protected Sub TbarPT_ButtonClick(sender As Object, e As RadToolBarEventArgs)

    End Sub

    Protected Sub TbarPB_ButtonClick(sender As Object, e As RadToolBarEventArgs)

    End Sub

    Protected Sub RGridVstaL_NeedDataSource(ByVal sender As Object, ByVal e As Telerik.Web.UI.GridNeedDataSourceEventArgs)
        Dim grid As RadGrid = TryCast(sender, RadGrid)
        grid.DataSource = GetDataTable(Hfl_CVstaL.Value)
    End Sub

    Protected Sub RGridVstaR_NeedDataSource(ByVal sender As Object, ByVal e As Telerik.Web.UI.GridNeedDataSourceEventArgs)
        Dim grid As RadGrid = TryCast(sender, RadGrid)
        grid.DataSource = GetDataTable(Hfl_CVstaR.Value)
    End Sub

    Protected Sub RGridVstaT_NeedDataSource(ByVal sender As Object, ByVal e As Telerik.Web.UI.GridNeedDataSourceEventArgs)
        Dim grid As RadGrid = TryCast(sender, RadGrid)
        grid.DataSource = GetDataTable(Hfl_CVstaT.Value)
    End Sub

    Protected Sub RGridVstaB_NeedDataSource(ByVal sender As Object, ByVal e As Telerik.Web.UI.GridNeedDataSourceEventArgs)
        Dim grid As RadGrid = TryCast(sender, RadGrid)
        grid.DataSource = GetDataTable(Hfl_CVstaB.Value)
    End Sub

    Private Sub PnerBtnesRToolBar(ByVal Cdgo As Int64, ByRef miTBar As RadToolBar)
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        ' 0.TBP_CONSECUTIVO,        -->Consecutivo del Botón
        ' 1.TBP_TEXTO_BOTON,        -->Texto para el Botón
        ' 2.TBP_STOREPROCEDURE,     -->Store Procedure que Ejecuta al click del botón
        ' 3.TBP_CAMPOXASP,          -->Campo que se envía al procedimiento almacenado
        '                       0                 1                 2                 3      
        cadena = "Select TBP_CONSECUTIVO, TBP_TEXTO_BOTON, TBP_STOREPROCEDURE, TBP_CAMPOXASP From TBBOTONES_ENPANELES Where DPNL_CODIGO = @CD Order By TBP_ORDEN Asc"
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@CD", SqlDbType.BigInt).Value = Cdgo
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                Dim miRTBotom As RadToolBarButton
                While reader.Read()
                    miRTBotom = New RadToolBarButton
                    miRTBotom.ID = "Bt_" & reader.GetValue(0)
                    miRTBotom.Text = reader.GetValue(1)
                    miRTBotom.ToolTip = "Ejecutar el ST " & reader.GetValue(2)
                    miTBar.Items.Add(miRTBotom)
                End While
            End If
        Catch e As SqlException

        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Sub

    Private Sub PnerSplitBar(ByRef miSplit As RadSplitBar, ByVal Cnsctvo As Integer, ByVal ComoExpande As SplitBarCollapseMode)
        miSplit.ID = "RSplitBar" & Cnsctvo.ToString
        miSplit.CollapseMode = ComoExpande
    End Sub

    Private Sub PnerPnelData(ByRef miDiv As Panel)
        Dim milabel As New Label
        miDiv.ID = "PHData"
        milabel = New Label
        milabel.Text = HflPreVrbles(0)
        milabel.CssClass = "subtituCuadrado"
        milabel.Width = Unit.Percentage(99.8)
        miDiv.Controls.Add(milabel)
    End Sub

    Private Sub ConfigurarPaneles()
        Dim miDiv As New Panel
        If HflPreVrbles(4) = "1" Then
            Dim miRadSplitter As New RadSplitter
            miRadSplitter.ID = "RSpliter"
            miRadSplitter.Height = Unit.Pixel(840)
            miRadSplitter.Width = Unit.Percentage(100)
            miRadSplitter.Skin = "WebBlue"

            Dim miRPne As RadPane
            Dim miSplitBar As RadSplitBar
            Select Case HflPreVrbles(5)
                Case 2 'PanelIzquierdo y PanelDerecho con Data
                    miRadSplitter.Orientation = Orientation.Vertical
                    miRPne = New RadPane
                    PnerPnles(miRPne, "L")
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Forward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    miRPne.ID = "RPnelR"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSplitter.Controls.Add(miRPne)

                Case 3 'PanelIzquierdo con Data y PanelDerecho
                    miRadSplitter.Orientation = Orientation.Vertical
                    miRPne = New RadPane
                    miRPne.ID = "RPnelL"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Backward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    PnerPnles(miRPne, "R")
                    miRadSplitter.Controls.Add(miRPne)
                Case 4 'PanelSuperior y PanelInferior con Data
                    miRadSplitter.Orientation = Orientation.Horizontal
                    miRPne = New RadPane
                    PnerPnles(miRPne, "T")
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Forward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    miRPne.ID = "RPnelB"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSplitter.Controls.Add(miRPne)
                Case 5 'PanelSuperior con Data e PanelInferior
                    miRadSplitter.Orientation = Orientation.Horizontal
                    miRPne = New RadPane
                    miRPne.ID = "RPnelT"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Backward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    PnerPnles(miRPne, "B")
                    miRadSplitter.Controls.Add(miRPne)
                Case 6 'PanelSuperior, PanelCentral con Data y PanelInferior;
                    miRadSplitter.Orientation = Orientation.Horizontal
                    miRPne = New RadPane
                    PnerPnles(miRPne, "T")
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Forward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    miRadSplitter.Orientation = Orientation.Horizontal
                    miRPne = New RadPane
                    miRPne.ID = "RPnelC"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 2, SplitBarCollapseMode.Backward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    PnerPnles(miRPne, "B")
                    miRadSplitter.Controls.Add(miRPne)
                Case 7 'PanelIzquierdo, PanelCentral con Data y PanelDerecho;
                    miRadSplitter.Orientation = Orientation.Vertical
                    miRPne = New RadPane
                    PnerPnles(miRPne, "L")
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Forward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    miRPne.ID = "RPnelCntral"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 2, SplitBarCollapseMode.Backward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    PnerPnles(miRPne, "R")
                    miRadSplitter.Controls.Add(miRPne)
                Case 8 'PanelIzquierdo de altura al 100%, PanelSuperior y PanelInferior con Data
                    miRadSplitter.Orientation = Orientation.Vertical
                    miRPne = New RadPane
                    PnerPnles(miRPne, "L")
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Forward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    Dim miRpneN As New RadPane
                    miRpneN.ID = "RpneCntndorR"

                    Dim miRadSp As New RadSplitter
                    miRadSp.ID = "RSpliter2"
                    miRadSp.RenderMode = RenderMode.Lightweight
                    miRadSp.Orientation = Orientation.Horizontal

                    miRPne = New RadPane
                    PnerPnles(miRPne, "T")
                    miRadSp.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 2, SplitBarCollapseMode.Forward)
                    miRadSp.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    miRPne.ID = "RPnelB"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSp.Controls.Add(miRPne)

                    miRpneN.Controls.Add(miRadSp)
                    miRadSplitter.Controls.Add(miRpneN)
                Case 9 'PanelSuperior ancho al 100%, PanelIzquierdo y PanelDerecho con Data
                    miRadSplitter.Orientation = Orientation.Horizontal
                    miRPne = New RadPane
                    PnerPnles(miRPne, "T")
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Forward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    Dim miRpneN As New RadPane
                    miRpneN.ID = "RpneCntndorR"

                    Dim miRadSp As New RadSplitter
                    miRadSp.ID = "RSpliter2"
                    miRadSp.RenderMode = RenderMode.Lightweight
                    miRadSp.Orientation = Orientation.Vertical

                    miRPne = New RadPane
                    PnerPnles(miRPne, "L")
                    miRadSp.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 2, SplitBarCollapseMode.Forward)
                    miRadSp.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    miRPne.ID = "RPnelR"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSp.Controls.Add(miRPne)

                    miRpneN.Controls.Add(miRadSp)
                    miRadSplitter.Controls.Add(miRpneN)
                Case 10 'PanelSuperior ancho al 100%, PanelIzquierdo, PanelCentral con Data y PanelDerecho
                    miRadSplitter.Orientation = Orientation.Horizontal
                    miRPne = New RadPane
                    PnerPnles(miRPne, "T")
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Forward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    Dim miRpneN As New RadPane
                    miRpneN.ID = "RpneCntndorR"

                    Dim miRadSp As New RadSplitter
                    miRadSp.ID = "RSpliter2"
                    miRadSp.RenderMode = RenderMode.Lightweight
                    miRadSp.Orientation = Orientation.Vertical

                    miRPne = New RadPane
                    PnerPnles(miRPne, "L")
                    miRadSp.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 2, SplitBarCollapseMode.Forward)
                    miRadSp.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    miRPne.ID = "RPnelC"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSp.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 3, SplitBarCollapseMode.Backward)
                    miRadSp.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    PnerPnles(miRPne, "R")
                    miRadSp.Controls.Add(miRPne)

                    miRpneN.Controls.Add(miRadSp)
                    miRadSplitter.Controls.Add(miRpneN)
                Case 11 'PanelSuperior ancho al 100%, PanelIzquierdo, PanelDerecho con Data y PanelInferior con Ancho al 100%
                    miRadSplitter.Orientation = Orientation.Horizontal
                    miRPne = New RadPane
                    PnerPnles(miRPne, "T")
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Forward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    Dim miRpneN As New RadPane
                    miRpneN.ID = "RpneCntndorR"

                    Dim miRadSp As New RadSplitter
                    miRadSp.ID = "RSpliter2"
                    miRadSp.RenderMode = RenderMode.Lightweight
                    miRadSp.Orientation = Orientation.Vertical

                    miRPne = New RadPane
                    PnerPnles(miRPne, "L")
                    miRadSp.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 2, SplitBarCollapseMode.Forward)
                    miRadSp.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    miRPne.ID = "RPnelC"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSp.Controls.Add(miRPne)

                    miRpneN.Controls.Add(miRadSp)
                    miRadSplitter.Controls.Add(miRpneN)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 3, SplitBarCollapseMode.Backward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    PnerPnles(miRPne, "B")
                    miRadSplitter.Controls.Add(miRPne)
                Case 12 'PanelSuperior ancho al 100%, PanelIzquierdo, PanelCentral con Data, PanelDerecho y PanelInferior con ancho al 100%
                    miRadSplitter.Orientation = Orientation.Horizontal
                    miRPne = New RadPane
                    PnerPnles(miRPne, "T")
                    miRadSplitter.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 1, SplitBarCollapseMode.Forward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    Dim miRpneN As New RadPane
                    miRpneN.ID = "RpneCntndorR"

                    Dim miRadSp As New RadSplitter
                    miRadSp.ID = "RSpliter2"
                    miRadSp.RenderMode = RenderMode.Lightweight
                    miRadSp.Orientation = Orientation.Vertical

                    miRPne = New RadPane
                    PnerPnles(miRPne, "L")
                    miRadSp.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 2, SplitBarCollapseMode.Forward)
                    miRadSp.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    miRPne.ID = "RPnelC"
                    miDiv = New Panel
                    PnerPnelData(miDiv)
                    miRPne.Controls.Add(miDiv)
                    miRadSp.Controls.Add(miRPne)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 3, SplitBarCollapseMode.Backward)
                    miRadSp.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    PnerPnles(miRPne, "R")
                    miRadSp.Controls.Add(miRPne)

                    miRpneN.Controls.Add(miRadSp)
                    miRadSplitter.Controls.Add(miRpneN)

                    miSplitBar = New RadSplitBar
                    PnerSplitBar(miSplitBar, 4, SplitBarCollapseMode.Backward)
                    miRadSplitter.Controls.Add(miSplitBar)

                    miRPne = New RadPane
                    PnerPnles(miRPne, "B")
                    miRadSplitter.Controls.Add(miRPne)
            End Select
            PHCntndor.Controls.Add(miRadSplitter)
        Else
            miDiv = New Panel
            PnerPnelData(miDiv)
            PHCntndor.Controls.Add(miDiv)
        End If

        Dim milabel2 As New Label
        Dim miTable As New Table
        Dim mirow As New TableRow
        Dim miCell As New TableCell
        miCell.Text = "Última Acción:"
        miCell.CssClass = "templateText"
        mirow.Controls.Add(miCell)
        miCell = New TableCell
        milabel2 = New Label
        milabel2.ID = "Lbl_UltmaAccion"
        milabel2.Width = Unit.Percentage(100)
        miCell.Controls.Add(milabel2)
        mirow.Controls.Add(miCell)
        miTable.Controls.Add(mirow)
        PHCntndor.Controls.Add(miTable)

        miDiv = New Panel
        miDiv.ID = "Wnd_Wzard"
        miDiv.Visible = False
        miDiv.CssClass = "panelTransp"
        miDiv.Style.Add("width", "100%")
        miDiv.Style.Add("height", "100%")
        miDiv.Style.Add("position", "fixed")
        miDiv.Style.Add("left", "0")
        miDiv.Style.Add("top", "0")
        miDiv.Style.Add("z-index", "2008")
        PHCntndor.Controls.Add(miDiv)

        Dim miBtn As New RadButton
        miBtn.ID = "btn_Close"
        miBtn.Image.ImageUrl = "~/Images/close.png"
        miBtn.ButtonType = RadButtonType.LinkButton
        miBtn.ToolTip = "Cerrar o Cancelar"
        miBtn.Visible = False
        PHCntndor.Controls.Add(miBtn)

        AddHandler miBtn.Click, AddressOf btn_Close_Click
    End Sub

    Private Function PoneInfoBsca(ByRef TneOpcnes As Boolean) As Boolean
        PoneInfoBsca = True
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        ' 0.CTbla          --> Código de la Tabla Automática
        ' 1.NTbla          --> Nombre de la Tabla Automática
        ' 2.CCntrol        --> Código del Control Automático
        ' 3.NCntrol        --> Nombre del Control Automático
        ' 4.Ttlo           --> Título de la Opción
        ' 5.CDvdo          --> Como Divido
        ' 6.TGrpos         --> Total Grupos
        ' 7.RcbeSlccion    --> La Opción Recibe Selección Si o No?
        ' 8.CmpoRcbe       --> Campo que Recibe Selección en la Opción
        ' 9.ASlect         --> Acción Select
        '10.CASlect        --> Código del Tipo de Acción Select
        '11.NASlect        --> Nombre del Tipo de Acción Select
        '12.AInsert        --> Acción Insert
        '13.CAInsert       --> Código del Tipo de Acción Insert
        '14.NAInsert       --> Nombre del Tipo de Acción Insert
        '15.AUpdate        --> Acción Update
        '16.CAUpdte        --> Código del Tipo de Acción Update
        '17.NAUpdte        --> Nombre del Tipo de Acción Update
        '18.ADlte          --> Acción Delete
        '19.CADlte         --> Código del Tipo de Acción Delete
        '20.NADlte         --> Nombre del Tipo de Acción Delete
        '21.EnviaSlccion   --> La Opción Envia Selección Si o No?
        '22.CmpoEnvia      --> Campo que se Envia en la Selección de la Opción
        '23.CSkin          --> Código del Skin para la Opción
        '24.NSkin          --> Nombre del Skin para la Opción
        '25.COpcnes        --> Código del Registro de Opciones Automáticas
        '26.SLctra         --> La Opción es de Solo Lectura Si o No?
        '27.ASgnte         --> Acción al botón Siguiente
        '28.CASgnte        --> Código del Tipo de Acción al Botón Siguiente
        '29.NASgnte        --> Nombre del Tipo de Acción al Botón Siguiente
        '30.AAntrior       --> Acción al Botón Anterior
        '31.CAAntrior      --> Código del Tipo de Acción al Botón Anterior
        '32.NAAntrior      --> Nombre del Tipo de Acción al Botón Anterior
        '33.AGrbar         --> Acción al Botón Grabar
        '34.CAGrbar        --> Código del Tipo de Acción al Botón Grabar
        '35.NAGrbar        --> Nombre del Tipo de Acción al Botón Grabar
        '36.LCmposAV       --> Lista de los Campos a Mostrar en Ayuda
        '37.GCheck         --> La Opción Permite Seleccionar con Check Box Si o No?
        '38.OpRSlccion     --> Código de la Opción de la Cual se Recibe Selección
        '39.EsUnTab        --> La Opción es un Tab Si o No?
        '40.CdgoOp         --> Código de la Opción
        '                  0      1       2        3      4      5      6          7          8        9        10       11       12       13        14        15       16       17
        cadena = "Select CTbla, NTbla, CCntrol, NCntrol, Ttlo, CDvdo, TGrpos, RcbeSlccion, CmpoRcbe, ASlect, CASlect, NASlect, AInsert, CAInsert, NAInsert, AUpdate, CAUpdte, NAUpdte, "
        '            18     19      20         21           22       23     24      25      26      27       28      29        30        31        32         33      34       35
        cadena += "ADlte, CADlte, NADlte, EnviaSlccion, CmpoEnvia, CSkin, NSkin, COpcnes, SLctra, ASgnte, CASgnte, NASgnte, AAntrior, CAAntrior, NAAntrior, AGrbar, CAGrbar, NAGrbar, "
        '             36       37        38         39       40
        cadena += "LCmposAV, GCheck, OpRSlccion, EsUnTab, COpcnes From Vs_Opcnes Where COpcion = @OP;"
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@OP", SqlDbType.BigInt).Value = Request.QueryString("N").ToString
        Dim Pos As Integer
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                Pos = 0
                While reader.Read()
                    HflVrbles(Pos, 0) = reader.GetValue(0)              'CTbla
                    HflVrbles(Pos, 1) = reader.GetValue(1)              'NTbla
                    HflVrbles(Pos, 2) = reader.GetValue(2)              'CCntrol
                    HflVrbles(Pos, 3) = reader.GetValue(3)              'NCntrol
                    HflVrbles(Pos, 4) = reader.GetValue(4)              'Ttlo
                    HflVrbles(Pos, 5) = reader.GetValue(5)              'CDvdo
                    HflVrbles(Pos, 6) = reader.GetValue(6)              'TGrpos
                    If Not IsDBNull(reader.GetValue(7)) Then
                        HflVrbles(Pos, 7) = reader.GetValue(7)          'RcbeSlccion
                        If Not IsDBNull(reader.GetValue(8)) Then
                            HflVrbles(Pos, 8) = reader.GetValue(8)      'CmpoRcbe
                        Else
                            HflVrbles(Pos, 8) = String.Empty            'CmpoRcbe
                        End If
                    Else
                        HflVrbles(Pos, 7) = String.Empty                'RcbeSlccion
                        HflVrbles(Pos, 8) = String.Empty                'CmpoRcbe
                    End If
                    If Not IsDBNull(reader.GetValue(9)) Then
                        HflVrbles(Pos, 9) = reader.GetValue(9)          'ASlect
                    Else
                        HflVrbles(Pos, 9) = String.Empty                'ASlect
                    End If
                    If Not IsDBNull(reader.GetValue(10)) Then
                        HflVrbles(Pos, 10) = reader.GetValue(10)        'CASlect
                    Else
                        HflVrbles(Pos, 10) = String.Empty               'CASlect
                    End If
                    If Not IsDBNull(reader.GetValue(11)) Then
                        HflVrbles(Pos, 11) = reader.GetValue(11)        'NASlect
                    Else
                        HflVrbles(Pos, 11) = String.Empty               'NASlect
                    End If
                    If Not IsDBNull(reader.GetValue(12)) Then
                        HflVrbles(Pos, 12) = reader.GetValue(12)        'AInsert
                    Else
                        HflVrbles(Pos, 12) = String.Empty               'AInsert
                    End If
                    If Not IsDBNull(reader.GetValue(13)) Then
                        HflVrbles(Pos, 13) = reader.GetValue(13)        'CAInsert
                    Else
                        HflVrbles(Pos, 13) = String.Empty               'CAInsert
                    End If
                    If Not IsDBNull(reader.GetValue(14)) Then
                        HflVrbles(Pos, 14) = reader.GetValue(14)        'NAInsert
                    Else
                        HflVrbles(Pos, 14) = String.Empty               'NAInsert
                    End If
                    If Not IsDBNull(reader.GetValue(15)) Then
                        HflVrbles(Pos, 15) = reader.GetValue(15)        'AUpdate
                    Else
                        HflVrbles(Pos, 15) = String.Empty               'AUpdate
                    End If
                    If Not IsDBNull(reader.GetValue(16)) Then
                        HflVrbles(Pos, 16) = reader.GetValue(16)        'CAUpdate
                    Else
                        HflVrbles(Pos, 16) = String.Empty               'CAUpdate
                    End If
                    If Not IsDBNull(reader.GetValue(17)) Then
                        HflVrbles(Pos, 17) = reader.GetValue(17)        'NAUpdate
                    Else
                        HflVrbles(Pos, 17) = String.Empty               'NAUpdate
                    End If
                    If Not IsDBNull(reader.GetValue(18)) Then
                        HflVrbles(Pos, 18) = reader.GetValue(18)        'ADlte
                    Else
                        HflVrbles(Pos, 18) = String.Empty               'ADlte
                    End If
                    If Not IsDBNull(reader.GetValue(19)) Then
                        HflVrbles(Pos, 19) = reader.GetValue(19)        'CADlte
                    Else
                        HflVrbles(Pos, 19) = String.Empty               'CADlte
                    End If
                    If Not IsDBNull(reader.GetValue(20)) Then
                        HflVrbles(Pos, 20) = reader.GetValue(20)        'NADlte
                    Else
                        HflVrbles(Pos, 20) = String.Empty               'NADlte
                    End If
                    If Not IsDBNull(reader.GetValue(21)) Then
                        HflVrbles(Pos, 21) = reader.GetValue(21)        'EnviaSlccion
                        If Not IsDBNull(reader.GetValue(22)) Then
                            HflVrbles(Pos, 22) = reader.GetValue(22)    'CmpoEnvia
                        Else
                            HflVrbles(Pos, 22) = String.Empty           'CmpoEnvia
                        End If
                    Else
                        HflVrbles(Pos, 21) = String.Empty               'EnviaSlccion
                        HflVrbles(Pos, 22) = String.Empty               'CmpoEnvia
                    End If
                    If Not IsDBNull(reader.GetValue(23)) Then
                        HflVrbles(Pos, 23) = reader.GetValue(23)        'CSkin
                    Else
                        HflVrbles(Pos, 23) = String.Empty               'CSkin
                    End If
                    If Not IsDBNull(reader.GetValue(24)) Then
                        HflVrbles(Pos, 24) = reader.GetValue(24)        'NSkin
                    Else
                        HflVrbles(Pos, 24) = String.Empty               'NSkin
                    End If
                    HflVrbles(Pos, 25) = reader.GetValue(25)            'COpcnes
                    HflVrbles(Pos, 26) = reader.GetValue(26)            'SLctra
                    If Not IsDBNull(reader.GetValue(27)) Then
                        HflVrbles(Pos, 27) = reader.GetValue(27)        'ASgnte
                    Else
                        HflVrbles(Pos, 27) = String.Empty               'ASgnte
                    End If
                    If Not IsDBNull(reader.GetValue(28)) Then
                        HflVrbles(Pos, 28) = reader.GetValue(28)        'CASgnte
                    Else
                        HflVrbles(Pos, 28) = String.Empty               'CASgnte
                    End If
                    If Not IsDBNull(reader.GetValue(29)) Then
                        HflVrbles(Pos, 29) = reader.GetValue(29)        'NASgnte
                    Else
                        HflVrbles(Pos, 29) = String.Empty               'NASgnte
                    End If
                    If Not IsDBNull(reader.GetValue(30)) Then
                        HflVrbles(Pos, 30) = reader.GetValue(30)        'AAntrior
                    Else
                        HflVrbles(Pos, 30) = String.Empty               'AAntrior
                    End If
                    If Not IsDBNull(reader.GetValue(31)) Then
                        HflVrbles(Pos, 31) = reader.GetValue(31)        'CAAntrior
                    Else
                        HflVrbles(Pos, 31) = String.Empty               'CAAntrior
                    End If
                    If Not IsDBNull(reader.GetValue(32)) Then
                        HflVrbles(Pos, 32) = reader.GetValue(32)        'NAAntrior
                    Else
                        HflVrbles(Pos, 32) = String.Empty               'NAAntrior
                    End If
                    If Not IsDBNull(reader.GetValue(33)) Then
                        HflVrbles(Pos, 33) = reader.GetValue(33)        'AGrbar
                    Else
                        HflVrbles(Pos, 33) = String.Empty               'AGrbar
                    End If
                    If Not IsDBNull(reader.GetValue(34)) Then
                        HflVrbles(Pos, 34) = reader.GetValue(34)        'CAGrbar
                    Else
                        HflVrbles(Pos, 34) = String.Empty               'CAGrbar
                    End If
                    If Not IsDBNull(reader.GetValue(35)) Then
                        HflVrbles(Pos, 35) = reader.GetValue(35)        'NAGrbar
                    Else
                        HflVrbles(Pos, 35) = String.Empty               'NAGrbar
                    End If
                    If Not IsDBNull(reader.GetValue(36)) Then
                        HflVrbles(Pos, 36) = reader.GetValue(36)        'LCmposAV
                    Else
                        HflVrbles(Pos, 36) = String.Empty               'LCmposAV
                    End If
                    HflVrbles(Pos, 37) = reader.GetValue(37)            'GCheck
                    If Not IsDBNull(reader.GetValue(38)) Then
                        HflVrbles(Pos, 38) = reader.GetValue(38)        'OpRSlccion
                    Else
                        HflVrbles(Pos, 38) = String.Empty               'OpRSlccion
                    End If
                    HflVrbles(Pos, 39) = reader.GetValue(39)            'EsUnTab
                    HflVrbles(Pos, 40) = reader.GetValue(40)            'Código de la Opción
                    Pos += 1
                End While
            Else
                TneOpcnes = False
            End If
        Catch e As SqlException
            PoneInfoBsca = False
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Function

    Private Function PnerAlncion(ByVal CdgoAlncion As Integer) As HorizontalAlign
        Select Case CdgoAlncion
            Case 1
                Return HorizontalAlign.Left
            Case 2
                Return HorizontalAlign.Right
            Case 3
                Return HorizontalAlign.Center
            Case 4
                Return HorizontalAlign.Justify
            Case Else
                Return HorizontalAlign.Left
        End Select
    End Function

    Private Sub AddClmnsOneMore(ByRef MiGrid As RadGrid, ByVal pos As Integer)
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        ' 0.CAT_NOMBRE,                     -->Nombre del Campo
        ' 1.CAT_ETIQUETACAMPO,              -->Etiqueta a Mostrar
        ' 2.CAT_MAXLONGITUD,                -->Máxima Longitud
        ' 3.CAT_MOSTRAR,                    -->El Campo se Muestra Si o No?
        ' 4.CAT_ESCAMPORELACIONADO,         -->El Valor del Campo es Relacionado Si o No?
        ' 5.CAT_TIPORELACION,               -->Tipo de Relación 0=Normal 1=Especial 2=Media
        ' 6.TAU_CODIGO,                     -->Código de la Tabla con la cual esta relacionada el campo para el caso de relación Normal y Media.
        ' 7.CAT_CAMPORELACION,              -->Campo de la Tabla con la cual esta relacionada para el caso de relación Normal y Media.
        ' 8.CAT_DESCRIPCIONRELACION,        -->Campos a mostrar en descripción del combo para el caso de relación Normal y Media.
        ' 9.TAU_CODIGOTABLAESPECIAL,        -->Código de la Tabla Especial de Parametros con la cual esta relacionada el campo para el caso de relación Especial.
        '10.CAT_CAMPORELACIONESPECIAL,      -->Campo de la Tabla Especial de Parametros con la cual esta relacionada para el caso de relación Especial.
        '11.CAT_VALORCAMPORELACIONADO,      -->Valor del Campo Relacionado
        '12.TAU_CODIGOTABLACAMPOSESPECIAL,  -->Código de la 2da Tabla Especial con la cual esta relacionada el campo para el caso de relación Especial.
        '13.CAT_CAMPORELACIONADOTCR,        -->Campo de la 2da Tabla Especial de Parametros con la cual esta relacionada para el caso de relación Especial.
        '14.CAT_DESCRIPCIONRELACIONTCR,     -->Campos a mostrar en descripción del combo para el caso de relación Especial.
        '15.CAT_CAMPOAENVIARTCR,            -->Campos de la tabla especial que se envia para almacenar para el caso de relación Especial.

        '16.TCP_CODIGO,                     -->Código del Tipo de Campo: 1=String; 2=Numeric; 3=Date; 4=Boolean; 5=Decimal; 6=Multimedia

        '17.CAT_CODIGO,                     -->Código del Campo Automático

        '18.CAT_PERMITIRSELECCIONNULOS,     -->Si el campo es Relacionado: Permitir Selección de Nulos Si o No?
        '19.TAL_CODIGO,                     ok-->Tipo de Alineación para el campo en cuadros de texto.
        '20.CAT_FORMATOESTANDAR,            ok-->Formato con el cual se presenta el campo en cuadros de texto.
        '21.CAT_RUTAMULTIMEDIA,             -->Si el tipo de campo es multimedia, Ruta en la cual se graban los archivos en el servidor.
        '22.CAT_ESCOMBORELACIONADOHIJO,     -->Si el Campo es Relacionado: Es un Combo Relacionado que depende de la selección en otro combo Si o No?
        '23.CAT_COMBORELACIONADOPADRE,      -->Si el valor anterior es si: Código del Campo con el cual se relaciona como hijo.
        '24.CAT_CAMPORELACIONADOHIJO        -->Si el valor preanterior es si: Nombre del campo con el cual se relaciona el combo hijo con el combo padre.
        '                     0               1                2               3                 4                  5                6               7                  8
        cadena = "Select CAT_NOMBRE, CAT_ETIQUETACAMPO, CAT_MAXLONGITUD, CAT_MOSTRAR, CAT_ESCAMPORELACIONADO, CAT_TIPORELACION, TAU_CODIGO, CAT_CAMPORELACION, CAT_DESCRIPCIONRELACION, "
        '                    9                          10                          11                          12                          13                         14                      15
        cadena += "TAU_CODIGOTABLAESPECIAL, CAT_CAMPORELACIONESPECIAL, CAT_VALORCAMPORELACIONADO, TAU_CODIGOTABLACAMPOSESPECIAL, CAT_CAMPORELACIONADOTCR, CAT_DESCRIPCIONRELACIONTCR, CAT_CAMPOAENVIARTCR, "
        '               16         17                   18                  19               20                  21                      22                        23                          24
        cadena += "TCP_CODIGO, CAT_CODIGO, CAT_PERMITIRSELECCIONNULOS, TAL_CODIGO, CAT_FORMATOESTANDAR, CAT_RUTAMULTIMEDIA, CAT_ESCOMBORELACIONADOHIJO, CAT_COMBORELACIONADOPADRE, CAT_CAMPORELACIONADOHIJO "
        cadena += "From TBCAMPOS_AUTOMATICOS Where OAU_Codigo = @OA Order by CAT_ORDEN ASC"
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@OA", SqlDbType.BigInt).Value = HflVrbles(pos, 25)
        Try
            If HflVrbles(pos, 37).Length > 0 Then
                If HflVrbles(pos, 37) = True Then
                    Dim CheckSlectClumn As New GridClientSelectColumn With {.Exportable = False, .UniqueName = "ClientSelectColumn"}
                    CheckSlectClumn.HeaderStyle.Width = Unit.Pixel(38)
                    CheckSlectClumn.ItemStyle.Width = Unit.Pixel(38)
                    CheckSlectClumn.ItemStyle.HorizontalAlign = HorizontalAlign.Center
                    MiGrid.MasterTableView.Columns.Add(CheckSlectClumn)
                End If
            End If
            If HflVrbles(pos, 26) <> 1 Then
                If HflVrbles(HflPreVrbles(2) - 1, 15).Length > 0 Then
                    Dim EditColumn As New GridEditCommandColumn With {.Exportable = False, .UniqueName = "EditCommandColumn"}
                    EditColumn.HeaderStyle.Width = Unit.Pixel(50)
                    EditColumn.ItemStyle.Width = Unit.Pixel(50)
                    EditColumn.ItemStyle.HorizontalAlign = HorizontalAlign.Center
                    MiGrid.MasterTableView.Columns.Add(EditColumn)
                End If
                If HflVrbles(HflPreVrbles(2) - 1, 18).Length > 0 Then
                    Dim ButtonColumn As New GridButtonColumn
                    ButtonColumn.ButtonType = GridButtonColumnType.ImageButton
                    ButtonColumn.CommandName = "Delete"
                    ButtonColumn.Exportable = False
                    ButtonColumn.UniqueName = "DeleteColumn"
                    ButtonColumn.HeaderStyle.Width = Unit.Pixel(38)
                    ButtonColumn.ItemStyle.Width = Unit.Pixel(38)
                    ButtonColumn.ItemStyle.HorizontalAlign = HorizontalAlign.Center
                    MiGrid.MasterTableView.Columns.Add(ButtonColumn)
                End If
            Else
                Dim ButtonColumn As New GridButtonColumn
                ButtonColumn.ButtonType = GridButtonColumnType.ImageButton
                ButtonColumn.CommandName = "Cntrol"
                ButtonColumn.Exportable = False
                ButtonColumn.UniqueName = "CntrolColumn"
                ButtonColumn.HeaderStyle.Width = Unit.Pixel(1)
                ButtonColumn.ItemStyle.Width = Unit.Pixel(1)
                ButtonColumn.ItemStyle.HorizontalAlign = HorizontalAlign.Center
                MiGrid.MasterTableView.Columns.Add(ButtonColumn)
            End If
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                Dim boundColumn As GridBoundColumn
                Dim numericColumn As GridNumericColumn
                Dim dateColumn As GridDateTimeColumn
                Dim checkColumn As GridCheckBoxColumn

                While reader.Read()
                    If reader.GetValue(4) = False Then
                        Select Case reader.GetValue(16)
                            Case 1, 6 'String y Multimedia
                                boundColumn = New GridBoundColumn()
                                boundColumn.DataField = reader.GetValue(0)
                                boundColumn.UniqueName = reader.GetValue(0)
                                boundColumn.HeaderText = reader.GetValue(1)
                                boundColumn.AllowFiltering = True
                                boundColumn.ItemStyle.Width = Unit.Pixel(200)
                                boundColumn.HeaderStyle.Width = Unit.Pixel(200)
                                boundColumn.FilterControlWidth = Unit.Pixel(150)

                                If reader.GetValue(2) <> -1 Then
                                    boundColumn.MaxLength = reader.GetValue(2)
                                Else
                                    boundColumn.ReadOnly = True
                                    boundColumn.InsertVisiblityMode = GridColumnVisibilityMode.AlwaysHidden
                                End If
                                If reader.GetValue(3) = 0 Then
                                    boundColumn.Visible = False
                                Else
                                    boundColumn.Visible = True
                                End If
                                If Not IsDBNull(reader.GetValue(20)) Then
                                    boundColumn.DataFormatString = reader.GetValue(20)
                                End If
                                boundColumn.ItemStyle.HorizontalAlign = PnerAlncion(IIf(IsDBNull(reader.GetValue(19)), 0, reader.GetValue(19)))
                                MiGrid.MasterTableView.Columns.Add(boundColumn)
                            Case 2 'Numeric
                                numericColumn = New GridNumericColumn()
                                numericColumn.DataField = reader.GetValue(0)
                                numericColumn.UniqueName = reader.GetValue(0)
                                numericColumn.HeaderText = reader.GetValue(1)
                                numericColumn.DecimalDigits = 0
                                numericColumn.AllowFiltering = True
                                numericColumn.ItemStyle.Width = Unit.Pixel(150)
                                numericColumn.HeaderStyle.Width = Unit.Pixel(150)
                                numericColumn.FilterControlWidth = Unit.Pixel(100)

                                If reader.GetValue(2) <> -1 Then
                                    numericColumn.MaxLength = reader.GetValue(2)
                                Else
                                    numericColumn.ReadOnly = True
                                    numericColumn.InsertVisiblityMode = GridColumnVisibilityMode.AlwaysHidden
                                End If
                                If reader.GetValue(3) = 0 Then
                                    numericColumn.Visible = False
                                Else
                                    numericColumn.Visible = True
                                End If
                                If Not IsDBNull(reader.GetValue(20)) Then
                                    numericColumn.DataFormatString = reader.GetValue(20)
                                End If
                                numericColumn.ItemStyle.HorizontalAlign = PnerAlncion(IIf(IsDBNull(reader.GetValue(19)), 0, reader.GetValue(19)))
                                MiGrid.MasterTableView.Columns.Add(numericColumn)
                            Case 3 'Date
                                dateColumn = New GridDateTimeColumn()
                                dateColumn.DataField = reader.GetValue(0)
                                dateColumn.UniqueName = reader.GetValue(0)
                                dateColumn.HeaderText = reader.GetValue(1)
                                dateColumn.AllowFiltering = True
                                dateColumn.ItemStyle.Width = Unit.Pixel(180)
                                dateColumn.HeaderStyle.Width = Unit.Pixel(180)
                                dateColumn.FilterControlWidth = Unit.Pixel(130)

                                If reader.GetValue(2) = -1 Then
                                    dateColumn.ReadOnly = True
                                    dateColumn.InsertVisiblityMode = GridColumnVisibilityMode.AlwaysHidden
                                End If
                                If reader.GetValue(3) = 0 Then
                                    dateColumn.Visible = False
                                Else
                                    dateColumn.Visible = True
                                End If
                                If Not IsDBNull(reader.GetValue(20)) Then
                                    dateColumn.DataFormatString = reader.GetValue(20)
                                End If
                                dateColumn.ItemStyle.HorizontalAlign = PnerAlncion(IIf(IsDBNull(reader.GetValue(19)), 0, reader.GetValue(19)))
                                MiGrid.MasterTableView.Columns.Add(dateColumn)
                            Case 4 'Boolean
                                checkColumn = New GridCheckBoxColumn()
                                checkColumn.DataField = reader.GetValue(0)
                                checkColumn.UniqueName = reader.GetValue(0)
                                checkColumn.HeaderText = reader.GetValue(1)
                                checkColumn.AllowFiltering = True
                                checkColumn.ItemStyle.Width = Unit.Pixel(100)
                                checkColumn.HeaderStyle.Width = Unit.Pixel(100)
                                checkColumn.FilterControlWidth = Unit.Pixel(50)

                                If reader.GetValue(2) = -1 Then
                                    checkColumn.ReadOnly = True
                                    checkColumn.InsertVisiblityMode = GridColumnVisibilityMode.AlwaysHidden
                                End If
                                If reader.GetValue(3) = 0 Then
                                    checkColumn.Visible = False
                                Else
                                    checkColumn.Visible = True
                                End If
                                checkColumn.ItemStyle.HorizontalAlign = PnerAlncion(IIf(IsDBNull(reader.GetValue(19)), 0, reader.GetValue(19)))
                                MiGrid.MasterTableView.Columns.Add(checkColumn)
                            Case 5 'Decimal
                                numericColumn = New GridNumericColumn()
                                numericColumn.DataField = reader.GetValue(0)
                                numericColumn.UniqueName = reader.GetValue(0)
                                numericColumn.HeaderText = reader.GetValue(1)
                                numericColumn.DecimalDigits = 2
                                numericColumn.AllowFiltering = True
                                numericColumn.ItemStyle.Width = Unit.Pixel(150)
                                numericColumn.HeaderStyle.Width = Unit.Pixel(150)
                                numericColumn.FilterControlWidth = Unit.Pixel(100)

                                If reader.GetValue(2) <> -1 Then
                                    numericColumn.MaxLength = reader.GetValue(2)
                                Else
                                    numericColumn.ReadOnly = True
                                    numericColumn.InsertVisiblityMode = GridColumnVisibilityMode.AlwaysHidden
                                End If
                                If reader.GetValue(3) = 0 Then
                                    numericColumn.Visible = False
                                Else
                                    numericColumn.Visible = True
                                End If
                                If Not IsDBNull(reader.GetValue(20)) Then
                                    numericColumn.DataFormatString = reader.GetValue(20)
                                End If
                                numericColumn.ItemStyle.HorizontalAlign = PnerAlncion(IIf(IsDBNull(reader.GetValue(19)), 0, reader.GetValue(19)))
                                MiGrid.MasterTableView.Columns.Add(numericColumn)
                        End Select
                    Else
                        boundColumn = New GridBoundColumn()
                        boundColumn.DataField = reader.GetValue(0)
                        boundColumn.UniqueName = reader.GetValue(0)
                        boundColumn.HeaderText = reader.GetValue(1)
                        boundColumn.AllowFiltering = True
                        boundColumn.ItemStyle.Width = Unit.Pixel(200)
                        boundColumn.HeaderStyle.Width = Unit.Pixel(200)
                        boundColumn.FilterControlWidth = Unit.Pixel(150)

                        If reader.GetValue(2) <> -1 Then
                            boundColumn.MaxLength = reader.GetValue(2)
                        Else
                            boundColumn.ReadOnly = True
                            boundColumn.InsertVisiblityMode = GridColumnVisibilityMode.AlwaysHidden
                        End If
                        If reader.GetValue(3) = 0 Then
                            boundColumn.Visible = False
                        Else
                            boundColumn.Visible = True
                        End If
                        If Not IsDBNull(reader.GetValue(20)) Then
                            boundColumn.DataFormatString = reader.GetValue(20)
                        End If
                        boundColumn.ItemStyle.HorizontalAlign = PnerAlncion(IIf(IsDBNull(reader.GetValue(19)), 0, reader.GetValue(19)))
                        MiGrid.MasterTableView.Columns.Add(boundColumn)
                    End If
                End While
            End If
        Catch e As SqlException
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Sub

    Private Function RtrnaCdnaCmpos(ByVal CdnaIncial As String, ByVal CSprdor As String, Optional ByVal Antpner As String = "") As String
        RtrnaCdnaCmpos = String.Empty
        Dim CmposArray() As String = Split(CdnaIncial, CSprdor)
        Dim i As Integer
        For i = 0 To CmposArray.Length - 1
            RtrnaCdnaCmpos += "Isnull(Convert(Varchar(Max), " + Antpner + CmposArray(i) + "), '') + ' ' + "
        Next
        RtrnaCdnaCmpos = RtrnaCdnaCmpos.Remove(RtrnaCdnaCmpos.Length - 9, 9)
    End Function

    Private Function TraeNmbreTbla(ByVal Ctabla As Int64) As String
        TraeNmbreTbla = String.Empty
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        cadena = "Select TAU_DESCRIPCION From TBTABLAS_AUTOMATICAS Where TAU_CODIGO = @TC;"
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@TC", SqlDbType.BigInt).Value = Ctabla
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                reader.Read()
                TraeNmbreTbla = reader.GetValue(0)
            End If
        Catch e As SqlException
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Function

    Private Sub TraeIndiceTabla(ByVal tabla As String, ByRef Indices As String())
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        Dim i As Integer = 0
        cadena = "Select COL_NAME(ic.OBJECT_ID,ic.column_id) AS ColumnName FROM sys.indexes As i INNER JOIN sys.index_columns As ic On "
        cadena += "i.OBJECT_ID = ic.OBJECT_ID And i.index_id = ic.index_id And i.is_primary_key = 1 And OBJECT_NAME(ic.OBJECT_ID) = @TB;"
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@TB", SqlDbType.VarChar, 50).Value = tabla
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                While reader.Read()
                    Indices(i) = reader.GetValue(0)
                    i += 1
                End While
                ReDim Preserve Indices(0 To i - 1)
            End If
        Catch e As SqlException
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Sub

    Private Sub PoneData(ByRef MiGrid As RadGrid)
        Dim MPos As Integer = MiGrid.ID.ToString.Remove(0, 7)

        Dim miSqlDSrce = New SqlDataSource()
        miSqlDSrce.ID = "SqlDtaSrceG" & MPos
        miSqlDSrce.ConnectionString = ConfigurationManager.ConnectionStrings("SqlServicesC").ToString
        If HflVrbles(MPos, 7) = "1" Then 'Campo Recibe Selección
            If MPos - 1 > -1 Then
                Dim i As Integer = TraePosDeQuienEnvia(MPos)
                If HflVrbles(i, 21) = "1" Then 'Campo Envia Selección
                    miSqlDSrce.SelectCommand = ArmaSelect2(MPos, i)
                Else
                    miSqlDSrce.SelectCommand = HflVrbles(MPos, 9)
                End If
            Else
                miSqlDSrce.SelectCommand = HflVrbles(MPos, 9)
            End If
        Else
            miSqlDSrce.SelectCommand = HflVrbles(MPos, 9)
        End If

        MiGrid.DataSource = miSqlDSrce
        If Viene_NeedData = False Then
            MiGrid.DataBind()
            MiGrid.Items(0).Selected = True
            PonerAyudaVisual(MiGrid)
        End If
    End Sub

    Private Sub PoneData2(ByRef MiGrid As RadGrid)
        Dim MPos As Integer = MiGrid.ID.ToString.Remove(0, 7)

        Dim miSqlDSrce = New SqlDataSource()
        miSqlDSrce.ID = "SqlDtaSrceG" & MPos
        miSqlDSrce.ConnectionString = ConfigurationManager.ConnectionStrings("SqlServicesC").ToString
        miSqlDSrce.SelectCommand = HflVrbles(MPos - 1, 9)
        MiGrid.DataSource = miSqlDSrce
        If Viene_NeedData = False Then
            MiGrid.DataBind()
            MiGrid.Items(0).Selected = True
        End If
    End Sub

    Private Function TraePosDeQuienEnvia(ByVal MPos As Integer) As Integer
        Dim Encntre As Boolean
        Encntre = False
        For TraePosDeQuienEnvia = MPos To 0 Step -1
            If HflVrbles(TraePosDeQuienEnvia, 25) = HflVrbles(MPos, 38) Then
                Encntre = True
                Exit For
            End If
        Next
        If Encntre = False Then
            TraePosDeQuienEnvia = MPos - 1
        End If
    End Function

    Private Function ArmaSelect2(ByVal MPos As Integer, ByVal i As Integer) As String
        If HflVrbles(MPos, 9).ToUpper.Contains(" WHERE ") = True Then
            'If HflVrbles(MPos, 9).ToUpper.Contains(" FROM VS") = True Then
            '    ArmaSelect2 = HflVrbles(MPos, 9) & " AND " & "P_" & HflVrbles(MPos, 8)
            'Else
            ArmaSelect2 = HflVrbles(MPos, 9) & " AND " & HflVrbles(MPos, 8)
            'End If
        Else
            'If HflVrbles(MPos, 9).ToUpper.Contains(" FROM VS") = True Then
            '    ArmaSelect2 = HflVrbles(MPos, 9) & " Where " & "P_" & HflVrbles(MPos, 8)
            'Else
            ArmaSelect2 = HflVrbles(MPos, 9) & " Where " & HflVrbles(MPos, 8)
            'End If
        End If
        Dim GridAntrior As RadGrid = FindControlRecursive2(PHCntndor, "RadGrid" & i)
        Dim VlresAEnviar As String = String.Empty
        ArmaSelect2 += " In ("
        Dim c As Integer
        If GridAntrior.SelectedItems.Count > 0 Then
            For c = 0 To GridAntrior.SelectedItems.Count - 1
                If Not IsNothing(DirectCast(GridAntrior.SelectedItems(c), GridDataItem).GetDataKeyValue(HflVrbles(i, 22))) Then
                    VlresAEnviar += DirectCast(GridAntrior.SelectedItems(c), GridDataItem).GetDataKeyValue(HflVrbles(i, 22)).ToString & ","
                Else
                    VlresAEnviar += DirectCast(GridAntrior.SelectedItems(c), GridDataItem)(HflVrbles(i, 22)).Text & ","
                End If
            Next c
            VlresAEnviar = VlresAEnviar.Remove(VlresAEnviar.Length - 1, 1)
        Else
            VlresAEnviar = "-1"
        End If
        VlresAEnviar += ")"
        ArmaSelect2 += VlresAEnviar
    End Function

    Private Sub PoneData(ByRef MiGrid As RadGrid, ByVal MPos As Integer)
        Dim miSqlDSrce = New SqlDataSource()
        miSqlDSrce.ID = "SqlDtaSrceG" & MPos
        miSqlDSrce.ConnectionString = ConfigurationManager.ConnectionStrings("SqlServicesC").ToString
        If HflVrbles(MPos, 7) = "1" Then 'Campo Recibe Selección
            If MPos - 1 > -1 Then
                Dim i As Integer = TraePosDeQuienEnvia(MPos)
                If HflVrbles(i, 21) = "1" Then 'Campo Envia Selección
                    miSqlDSrce.SelectCommand = ArmaSelect2(MPos, i)
                Else
                    miSqlDSrce.SelectCommand = HflVrbles(MPos, 9)
                End If
            Else
                miSqlDSrce.SelectCommand = HflVrbles(MPos, 9)
            End If
        Else
            miSqlDSrce.SelectCommand = HflVrbles(MPos, 9)
        End If

        MiGrid.DataSource = miSqlDSrce
        If Viene_NeedData = False Then
            MiGrid.DataBind()
        End If
    End Sub

    Private Sub RadGrid1_NeedDataSource(sender As Object, e As GridNeedDataSourceEventArgs)
        Dim grid As RadGrid = TryCast(sender, RadGrid)
        Viene_NeedData = True
        PoneData2(grid)
        Viene_NeedData = False
    End Sub

    Private Sub RadGrid1M_NeedDataSource(sender As Object, e As GridNeedDataSourceEventArgs)
        Dim grid As RadGrid = TryCast(sender, RadGrid)
        Viene_NeedData = True
        PoneData(grid)
        Viene_NeedData = False
    End Sub

    Private Sub RadGridH_NeedDataSource(sender As Object, e As GridNeedDataSourceEventArgs)
        If Not e.IsFromDetailTable Then
            Dim grid As RadGrid = TryCast(sender, RadGrid)
            grid.DataSource = GetDataTableH("")
        End If
    End Sub

    Private Sub RadGrid1M_SelectedIndexChanged(sender As Object, e As EventArgs)
        Dim grid As RadGrid = TryCast(sender, RadGrid)
        Viene_NeedData = True
        PoneData(grid)
        PonerAyudaVisual(grid)
        Viene_NeedData = False
    End Sub

    Private Sub PonerAyudaVisual(ByRef MiGrid As RadGrid)
        Dim MPos As Integer = MiGrid.ID.ToString.Remove(0, 7)
        If HflVrbles(MPos, 36).Length > 0 Then
            Dim LCampos() As String = Split(HflVrbles(MPos, 36), ",")
            Dim i As Integer
            Dim cadena As String = String.Empty
            If MiGrid.SelectedItems.Count > 0 Then
                For i = 0 To LCampos.Length - 1
                    If Not IsNothing(DirectCast(MiGrid.SelectedItems(0), GridDataItem)(LCampos(i)).Text) Then
                        cadena += DirectCast(MiGrid.SelectedItems(0), GridDataItem)(LCampos(i)).Text + " "
                    End If
                Next
                cadena = Strings.Left(cadena, Strings.Len(cadena) - 1)
            End If
            Dim miWzard As RadWizard = FindControlRecursive2(PHCntndor, "RadWizard0")
            miWzard.WizardSteps(MPos).Title = HflVrbles(MPos, 4) & ": " & cadena
        End If
    End Sub

    Private Sub RadGrid1M_ItemCommand(sender As Object, e As GridCommandEventArgs)
        Select Case e.CommandName
            Case RadGrid.InitInsertCommandName
                e.Canceled = True
                GridActual = sender.id
                LlnarDivPopup("A", "")
                Dim miWzard As Panel = FindControlRecursive2(PHCntndor, "Wnd_Wzard")
                miWzard.Visible = True
            Case RadGrid.EditCommandName
                e.Canceled = True
                GridActual = sender.id

                Dim i As Integer
                Dim Llaves As String = String.Empty
                Dim Indices(0 To 10) As String
                TraeIndiceTabla(HflVrbles(WStepActve, 1), Indices)
                For i = 0 To Indices.Length - 1
                    Llaves += DirectCast(e.Item, GridDataItem).GetDataKeyValue(Indices(i)).ToString & ";"
                Next
                Llaves = Llaves.Substring(0, Llaves.Length - 1)

                LlnarDivPopup("U", Llaves)
                Dim miWzard As Panel = FindControlRecursive2(PHCntndor, "Wnd_Wzard")
                miWzard.Visible = True
            Case RadGrid.DeleteCommandName
                e.Canceled = True
                GridActual = sender.id

                Dim i As Integer
                Dim Llaves As String = String.Empty
                Dim Indices(0 To 10) As String
                TraeIndiceTabla(HflVrbles(WStepActve, 1), Indices)
                For i = 0 To Indices.Length - 1
                    Llaves += DirectCast(e.Item, GridDataItem).GetDataKeyValue(Indices(i)).ToString & ";"
                Next
                Llaves = Llaves.Substring(0, Llaves.Length - 1)

                LlnarDivPopup("E", Llaves)
                Dim miWzard As Panel = FindControlRecursive2(PHCntndor, "Wnd_Wzard")
                miWzard.Visible = True
        End Select
    End Sub

    Private Sub LlnarDivPopup(ByVal Accion As String, ByVal Llaves As String)
        Dim miWzard As Panel = FindControlRecursive2(PHCntndor, "Wnd_Wzard")
        miWzard.Controls.Clear()
        Dim miDiv As New HtmlGenericControl("IFRAME")
        miDiv.Attributes.Clear()
        miDiv.Style.Clear()
        miDiv.Style.Add("width", "800px")
        miDiv.Style.Add("height", "600px")
        miDiv.Style.Add("position", "fixed")
        miDiv.Style.Add("left", "50%")
        miDiv.Style.Add("top", "50%")
        miDiv.Style.Add("margin-left", "-400px")
        miDiv.Style.Add("margin-top", "-300px")
        miDiv.Style.Add("border", "2px solid Black")

        Dim VlorAEnviar As String = String.Empty

        If WStepActve - 1 >= 0 Then
            Dim Q As Integer = TraePosDeQuienEnvia(WStepActve)
            If HflVrbles(Q, 21) = True Then
                Dim miGrid As RadGrid = FindControlRecursive2(PHCntndor, "RadGrid" & Q)
                VlorAEnviar = DirectCast(miGrid.SelectedItems(0), GridDataItem)(HflVrbles(Q, 22)).Text
            End If
        End If

        miDiv.Attributes.Add("src", "frmVzorCrud.aspx?C=" & Accion & "&O=" & HflVrbles(WStepActve, 25) & "&D=" & IIf(HflPreVrbles(1) = "1", 1, 0) & "&S=" & HflPreVrbles(2) & "&V=" & VlorAEnviar & "&L=" & Llaves)

        Dim mibtn As RadButton = FindControlRecursive2(PHCntndor, "btn_Close")
        mibtn.Skin = HflVrbles(W1StepActve, 24)
        mibtn.Style.Clear()
        mibtn.Style.Add("position", "fixed")
        mibtn.Style.Add("left", "50%")
        mibtn.Style.Add("top", "50%")
        mibtn.Style.Add("padding", "0")
        mibtn.Style.Add("margin-top", "-296px")
        mibtn.Style.Add("margin-left", "382px")
        mibtn.Style.Add("width", "24px")
        mibtn.Style.Add("height", "24px")
        mibtn.Style.Add("z-index", "2010")
        mibtn.Visible = True
        VntnaActual = 1

        miWzard.Controls.Add(miDiv)
    End Sub

    Private Sub RadGrid1_ItemCommand(sender As Object, e As GridCommandEventArgs)
        Select Case e.CommandName
            Case RadGrid.InitInsertCommandName
                e.Canceled = True
                GridActual = sender.id
                LlnarDivPopup("A", "")
                Dim miWzard As Panel = FindControlRecursive2(PHCntndor, "Wnd_Wzard")
                miWzard.Visible = True
            Case RadGrid.EditCommandName
                e.Canceled = True
                GridActual = sender.id

                Dim i As Integer
                Dim Llaves As String = String.Empty
                Dim Indices(0 To 10) As String
                TraeIndiceTabla(HflVrbles(WStepActve, 1), Indices)
                For i = 0 To Indices.Length - 1
                    Llaves += DirectCast(e.Item, GridDataItem).GetDataKeyValue(Indices(i)).ToString & ";"
                Next
                Llaves = Llaves.Substring(0, Llaves.Length - 1)

                LlnarDivPopup("U", Llaves)
                Dim miWzard As Panel = FindControlRecursive2(PHCntndor, "Wnd_Wzard")
                miWzard.Visible = True
            Case RadGrid.DeleteCommandName
                e.Canceled = True
                GridActual = sender.id

                Dim i As Integer
                Dim Llaves As String = String.Empty
                Dim Indices(0 To 10) As String
                TraeIndiceTabla(HflVrbles(WStepActve, 1), Indices)
                For i = 0 To Indices.Length - 1
                    Llaves += DirectCast(e.Item, GridDataItem).GetDataKeyValue(Indices(i)).ToString & ";"
                Next
                Llaves = Llaves.Substring(0, Llaves.Length - 1)

                LlnarDivPopup("E", Llaves)
                Dim miWzard As Panel = FindControlRecursive2(PHCntndor, "Wnd_Wzard")
                miWzard.Visible = True
        End Select
    End Sub

    Private Function FindControlRecursive(ByRef micontrol As Control, id As String) As Control
        If (micontrol.ID = "Txb_" & id) Or (micontrol.ID = "Ntxb_" & id) Or (micontrol.ID = "Rdp_" & id) Or (micontrol.ID = "Rsw_" & id) Or (micontrol.ID = "Cmb_" & id) Then
            Return micontrol
        End If
        For Each ctrl As Control In micontrol.Controls
            Dim FoundCtl As Control = FindControlRecursive(ctrl, id)
            If Not IsNothing(FoundCtl) Then
                Return FoundCtl
            End If
        Next
        Return Nothing
    End Function

    Private Sub LmpiarCmposWzard(ByRef ControlInicial As Control)
        For Each ctrl As Control In ControlInicial.Controls
            If TypeOf ctrl Is RadTextBox Then
                Dim miTxt As RadTextBox = DirectCast(ctrl, RadTextBox)
                miTxt.Text = String.Empty
            ElseIf TypeOf ctrl Is RadNumericTextBox Then
                Dim miTxt As RadNumericTextBox = DirectCast(ctrl, RadNumericTextBox)
                miTxt.Text = String.Empty
            ElseIf TypeOf ctrl Is RadDatePicker Then
                Dim miDte As RadDatePicker = DirectCast(ctrl, RadDatePicker)
                miDte.Clear()
            ElseIf TypeOf ctrl Is RadSwitch Then
                Dim miSwt As RadSwitch = DirectCast(ctrl, RadSwitch)
                miSwt.Checked = False
            ElseIf TypeOf ctrl Is RadComboBox Then
                Dim miDdl As RadComboBox = DirectCast(ctrl, RadComboBox)
                miDdl.ClearSelection()
                miDdl.Text = String.Empty
            ElseIf (TypeOf ctrl Is RadWizard) Or (TypeOf ctrl Is RadWizardStep) Or (TypeOf ctrl Is HtmlGenericControl) Then
                LmpiarCmposWzard(ctrl)
            End If
        Next
    End Sub

    Private Sub FrmAuto_Init(sender As Object, e As EventArgs) Handles Me.Init
        If PoneInfoPreBsca() = False Then
            Response.Redirect("~/Sesion/Login.aspx", True)
        Else
            Dim TneOpcnes As Boolean = True
            If PoneInfoBsca(TneOpcnes) = False Then
                Response.Redirect("~/Sesion/Login.aspx", True)
            Else
                If TneOpcnes = True Then
                    If HflPreVrbles(1) = "1" Then 'Inicia con RadWizards
                        If HflPreVrbles(6) = "1" Then       'Jerarquia
                            DefineHierarchy()
                        Else                                'Radgrid en RadWizard
                            DefineWizardStructureOneMore()
                        End If
                    Else                             'Inicia con un único Radgrid
                        DefineGridStructure()
                    End If
                Else
                    SinDefinir()
                End If
            End If
        End If
    End Sub

    Private Sub DefineHierarchy()
        'HflVrbles(2) --> Tiene el total de posiciones
        Dim Pos As Integer = 0
        Dim Indices(0 To 10) As String
        TraeIndiceTabla(HflVrbles(HflPreVrbles(2) - 1, 1), Indices)

        Dim grid As New RadGrid()
        grid.ID = "RadGridH"
        grid.Style("width") = "99.6vw"
        grid.PageSize = 10
        grid.RenderMode = RenderMode.Lightweight
        grid.AutoGenerateColumns = False
        grid.ShowStatusBar = True
        grid.CellSpacing = 0
        grid.GridLines = GridLines.None

        grid.AllowAutomaticInserts = False
        grid.AllowAutomaticDeletes = False
        grid.AllowAutomaticUpdates = False
        grid.AllowPaging = True
        grid.AllowSorting = True
        grid.AllowFilteringByColumn = True
        If HflVrbles(HflPreVrbles(2) - 1, 37).Length > 0 Then
            If HflVrbles(HflPreVrbles(2) - 1, 37) = True Then
                grid.AllowMultiRowSelection = True
            End If
        End If

        grid.FilterType = GridFilterType.Classic
        grid.GroupingEnabled = True
        grid.LocalizationPath = "~/App_GlobalResources"
        grid.ShowFooter = True
        grid.ShowGroupPanel = True
        grid.Skin = HflVrbles(HflPreVrbles(2) - 1, 24)

        grid.PagerStyle.Mode = GridPagerMode.NextPrevAndNumeric
        grid.PagerStyle.AlwaysVisible = True
        grid.PagerStyle.PageButtonCount = 10

        grid.ClientSettings.AllowDragToGroup = True
        grid.ClientSettings.AllowColumnsReorder = True
        grid.ClientSettings.ColumnsReorderMethod = GridClientSettings.GridColumnsReorderMethod.Reorder
        grid.ClientSettings.EnableRowHoverStyle = True
        grid.ClientSettings.EnablePostBackOnRowClick = True
        grid.ClientSettings.ReorderColumnsOnClient = True
        grid.ClientSettings.Scrolling.AllowScroll = True
        grid.ClientSettings.Scrolling.AllowScroll = True
        grid.ClientSettings.Scrolling.UseStaticHeaders = False
        grid.ClientSettings.Scrolling.UseStaticHeaders = True
        grid.ClientSettings.Selecting.AllowRowSelect = True

        grid.ExportSettings.HideStructureColumns = True
        grid.ExportSettings.ExportOnlyData = True
        grid.ExportSettings.OpenInNewWindow = True
        grid.ExportSettings.UseItemStyles = True
        grid.ExportSettings.FileName = "ERPTGData_Export"
        grid.ExportSettings.Excel.Format = GridExcelExportFormat.ExcelML

        grid.FilterMenu.RenderMode = RenderMode.Lightweight
        grid.FilterMenu.EnableImageSprites = False

        grid.GroupingSettings.CaseSensitive = False
        grid.GroupingSettings.ShowUnGroupButton = True

        grid.MasterTableView.Name = "GridH" & Pos
        grid.MasterTableView.AllowFilteringByColumn = True
        grid.MasterTableView.AllowMultiColumnSorting = True
        grid.MasterTableView.DataKeyNames = Indices
        grid.MasterTableView.CommandItemDisplay = GridCommandItemDisplay.Top
        grid.MasterTableView.HorizontalAlign = HorizontalAlign.NotSet
        grid.MasterTableView.TableLayout = GridTableLayout.Fixed

        grid.MasterTableView.CommandItemSettings.ShowExportToExcelButton = True
        If HflVrbles(HflPreVrbles(2) - 1, 26) = 1 Then
            grid.MasterTableView.CommandItemSettings.ShowAddNewRecordButton = False
        Else
            grid.MasterTableView.CommandItemSettings.ShowAddNewRecordButton = True
            grid.MasterTableView.CommandItemSettings.AddNewRecordText = "Adicionar"
        End If

        grid.MasterTableView.ExpandCollapseColumn.FilterControlAltText = "Filter ExpandColumn column"
        grid.MasterTableView.ExpandCollapseColumn.Visible = True
        grid.MasterTableView.HierarchyLoadMode = GridChildLoadMode.ServerBind

        grid.MasterTableView.RowIndicatorColumn.FilterControlAltText = "Filter RowIndicator column"
        grid.MasterTableView.RowIndicatorColumn.Visible = True

        AddClmnsOneMore(grid, HflPreVrbles(2) - 1)
        Dim midiv As Panel = FindControlRecursive2(PHCntndor, "PHData")
        midiv.Controls.Add(grid)

        AddHandler grid.NeedDataSource, AddressOf RadGridH_NeedDataSource
        AddHandler grid.DetailTableDataBind, AddressOf RadGridH_DetailTableDataBind
        AddHandler grid.ItemCommand, AddressOf RadGridH_ItemCommand

    End Sub

    Private Function TraeCmpoEnvdo(ByVal Cdgo As Integer, ByRef VlorEnvdo As Int64, ByRef Hpos As Integer) As Boolean
        TraeCmpoEnvdo = False
        Dim Encntrdo As Boolean = False
        Dim I As Integer
        For I = Hpos To 0 Step -1
            If HflVrbles(I, 40) = Cdgo Then
                Encntrdo = True
                Exit For
            End If
        Next
        If Encntrdo = True Then TraeCmpoEnvdo = True
        Return TraeCmpoEnvdo
    End Function

    Protected Sub RadGridH_DetailTableDataBind(source As Object, e As Telerik.Web.UI.GridDetailTableDataBindEventArgs)
        Dim dataItem As GridDataItem = DirectCast(e.DetailTableView.ParentItem, GridDataItem)
        'GridH
        Dim HPos As Integer = CInt(Strings.Mid(e.DetailTableView.Name, 5))
        Dim Cadena As String
        'Separar Order
        Dim Orden As String = String.Empty
        If HflVrbles(HPos, 9).ToUpper.Contains("ORDER BY ") Then
            Cadena = HflVrbles(HPos, 9).ToUpper
            Cadena = Cadena.PadLeft(Cadena.Length - Cadena.IndexOf("ORDER BY "))
            Orden = HflVrbles(HPos, 9).ToUpper.PadRight(Cadena.IndexOf("ORDER BY "))
        Else
            Cadena = HflVrbles(HPos, 9).ToUpper
        End If
        If Cadena.Contains("WHERE ") Then
            If HflVrbles(HPos, 8) <> String.Empty And HflVrbles(HPos, 38) <> String.Empty Then 'Campo Enviado y Opción de la que Recibe Selección
                Dim VlorEnvdo As Int64
                If TraeCmpoEnvdo(HflVrbles(HPos, 40), VlorEnvdo, HPos - 1) = True Then
                    Cadena += " And " & HflVrbles(HPos, 8).ToUpper & " = " & VlorEnvdo & " " & Orden
                    Cadena = Cadena.Trim()
                End If
            End If
        Else
            If HflVrbles(HPos, 8) <> String.Empty And HflVrbles(HPos, 38) <> String.Empty Then 'Campo Enviado y Opción de la que Recibe Selección
                Dim VlorEnvdo As Int64
                If TraeCmpoEnvdo(HflVrbles(HPos, 40), VlorEnvdo, HPos - 1) = True Then
                    Cadena += " Where " & HflVrbles(HPos, 8).ToUpper & " = " & VlorEnvdo & " " & Orden
                    Cadena = Cadena.Trim()
                End If
            End If
        End If
        e.DetailTableView.DataSource = GetDataTableH(Cadena)
    End Sub

    Private Sub DefineWizardStructureOneMore()
        Dim pos As Integer
        Dim miRadWzard As New RadWizard
        miRadWzard.ID = "RadWizard" & pos
        miRadWzard.Style.Add("padding", "0")
        miRadWzard.Skin = HflVrbles(pos, 24)
        miRadWzard.RenderMode = RenderMode.Auto
        miRadWzard.Height = Unit.Percentage(100)
        miRadWzard.Width = Unit.Percentage(100)
        miRadWzard.BackColor = Drawing.Color.White
        miRadWzard.DisplayCancelButton = False
        miRadWzard.DisplayNavigationBar = True
        miRadWzard.DisplayProgressBar = True
        miRadWzard.DisplayNavigationButtons = True
        miRadWzard.Localization.Finish = "Finalizar"
        miRadWzard.Localization.Next = "Siguiente"
        miRadWzard.Localization.Previous = "Anterior"
        miRadWzard.Localization.Cancel = "Cancelar"
        Dim miWzardStep As RadWizardStep
        For pos = 0 To HflPreVrbles(2) - 1
            miWzardStep = New RadWizardStep
            'miWzardStep.Attributes.Add("style", "overflow:auto")
            miWzardStep.Title = HflVrbles(pos, 4)
            If pos = 0 Then
                miWzardStep.StepType = RadWizardStepType.Start
            Else
                If pos = HflPreVrbles(2) - 1 Then
                    If HflPreVrbles(3) = "1" Then
                        miWzardStep.StepType = RadWizardStepType.Step
                    Else
                        miWzardStep.StepType = RadWizardStepType.Finish
                    End If
                Else
                    miWzardStep.StepType = RadWizardStepType.Step
                End If
            End If
            miWzardStep.CausesValidation = True
            miWzardStep.ValidationGroup = "VRWzard" & pos
            DefineGridStructureOneMore(miWzardStep, pos)
            miRadWzard.WizardSteps.Add(miWzardStep)
        Next

        If HflPreVrbles(3) = "1" Then
            'Paso Resumen del Proceso
            miWzardStep = New RadWizardStep
            miWzardStep.Title = "Resumen"
            miWzardStep.StepType = RadWizardStepType.Finish
            miWzardStep.CausesValidation = False
            miRadWzard.WizardSteps.Add(miWzardStep)
        End If

        Dim miDiv As Panel = FindControlRecursive2(PHCntndor, "PHData")
        miDiv.Controls.Add(miRadWzard)

        AddHandler miRadWzard.ActiveStepChanged, AddressOf RadWizardOne_ActiveStepChanged
        AddHandler miRadWzard.CancelButtonClick, AddressOf RadWizardOne_CancelButtonClick
        AddHandler miRadWzard.NavigationBarButtonClick, AddressOf RadWizardOne_NavigationBarButtonClick
        AddHandler miRadWzard.NextButtonClick, AddressOf RadWizardOne_NextButtonClick
        AddHandler miRadWzard.PreviousButtonClick, AddressOf RadWizardOne_PreviousButtonClick
        AddHandler miRadWzard.FinishButtonClick, AddressOf RadWizardOne_FinishButtonClick
    End Sub

    Private Function FindControlRecursive2(ByRef micontrol As Control, id As String) As Control
        If micontrol.ID = id Then
            Return micontrol
        End If
        For Each ctrl As Control In micontrol.Controls
            Dim FoundCtl As Control = FindControlRecursive2(ctrl, id)
            If Not IsNothing(FoundCtl) Then
                Return FoundCtl
            End If
        Next
        Return Nothing
    End Function

    'Private Sub DefineWizardStructure()
    '    Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
    '    Dim cadena As String
    '    Dim reader As SqlDataReader = Nothing

    '    cadena = "Select count(*) From TBDIVISIONES_AUTOMATICAS Where OAU_CODIGO = @OA; "
    '    '                    0            1                 2                     3                    4                  5                   6                 7
    '    cadena += "Select DAU_CODIGO, DAU_TITULO, DAU_ACCION_SIGUIENTE, TAC_CODIGO_SIGUIENTE, DAU_ACCION_ANTERIOR, TAC_CODIGO_ANTERIOR, DAU_ACCION_GRABAR, TAC_CODIGO_GRABAR "
    '    cadena += "From TBDIVISIONES_AUTOMATICAS Where OAU_CODIGO = @OA Order By DAU_ORDEN Asc; "
    '    Dim cmd As New SqlCommand(cadena, conn)
    '    cmd.Parameters.Add("@OA", SqlDbType.BigInt).Value = HflVrbles(CantPsos - 1, 25)
    '    Try
    '        conn.Open()
    '        reader = cmd.ExecuteReader()
    '        If reader.HasRows Then
    '            reader.Read()
    '            Dim numRows As Integer = reader.GetValue(0)
    '            reader.NextResult()

    '            Dim miDiv As New HtmlGenericControl("div")
    '            miDiv.Style.Add("width", "800px")
    '            miDiv.Style.Add("height", "600px")
    '            miDiv.Style.Add("position", "fixed")
    '            miDiv.Style.Add("left", "50%")
    '            miDiv.Style.Add("top", "50%")
    '            miDiv.Style.Add("margin-left", "-400px")
    '            miDiv.Style.Add("margin-top", "-300px")
    '            miDiv.Style.Add("border", "2px solid Black")
    '            miDiv.Style.Add("background-color", "white")

    '            Dim milbelTtlo As New Label
    '            milbelTtlo.ID = "Lbl_TituloW"
    '            milbelTtlo.CssClass = "subtituCuadrado"
    '            milbelTtlo.Width = Unit.Pixel(796)
    '            miDiv.Controls.Add(milbelTtlo)

    '            Dim miRadWzard As New RadWizard
    '            miRadWzard.ID = "MWz_OAUC_" & HflVrbles(CantPsos - 1, 25)
    '            miRadWzard.Skin = HflVrbles(CantPsos - 1, 24)
    '            miRadWzard.RenderMode = RenderMode.Auto
    '            miRadWzard.Height = Unit.Pixel(560)
    '            miRadWzard.Width = Unit.Pixel(800)
    '            miRadWzard.BackColor = Drawing.Color.White
    '            miRadWzard.DisplayCancelButton = True
    '            miRadWzard.DisplayNavigationBar = True
    '            miRadWzard.DisplayProgressBar = True
    '            miRadWzard.DisplayNavigationButtons = True
    '            miRadWzard.Font.Bold = True
    '            miRadWzard.Localization.Finish = "Finalizar"
    '            miRadWzard.Localization.Next = "Siguiente"
    '            miRadWzard.Localization.Previous = "Anterior"
    '            miRadWzard.Localization.Cancel = "Cancelar"

    '            Dim conta As Integer = 0
    '            Dim miWzardStep As RadWizardStep
    '            Dim milbelASgnte As Label
    '            Dim milbelAAntrior As Label
    '            Dim milbelAGrbar As Label
    '            While reader.Read()
    '                miWzardStep = New RadWizardStep
    '                milbelASgnte = New Label
    '                milbelAAntrior = New Label
    '                milbelAGrbar = New Label
    '                milbelASgnte.Visible = False
    '                milbelAAntrior.Visible = False
    '                milbelAGrbar.Visible = False
    '                If IsDBNull(reader.GetValue(2)) Then
    '                    milbelASgnte.Text = String.Empty
    '                Else
    '                    milbelASgnte.Text = reader.GetValue(2)
    '                End If
    '                If IsDBNull(reader.GetValue(4)) Then
    '                    milbelAAntrior.Text = String.Empty
    '                Else
    '                    milbelAAntrior.Text = reader.GetValue(4)
    '                End If
    '                If IsDBNull(reader.GetValue(6)) Then
    '                    milbelAGrbar.Text = String.Empty
    '                Else
    '                    milbelAGrbar.Text = reader.GetValue(6)
    '                End If
    '                miWzardStep.ID = "MWzS_DAUC_" & reader.GetValue(0)
    '                miWzardStep.Title = reader.GetValue(1)
    '                miWzardStep.Font.Bold = False
    '                If conta = 0 Then
    '                    miWzardStep.StepType = RadWizardStepType.Start
    '                ElseIf conta = numRows - 1 Then
    '                    miWzardStep.StepType = RadWizardStepType.Finish
    '                Else
    '                    miWzardStep.StepType = RadWizardStepType.Step
    '                End If
    '                miWzardStep.CausesValidation = True
    '                miWzardStep.ValidationGroup = "VRWzard" & conta
    '                miWzardStep.Controls.Add(milbelASgnte)
    '                miWzardStep.Controls.Add(milbelAAntrior)
    '                miWzardStep.Controls.Add(milbelAGrbar)
    '                DefineFieldsWizardStructure(miWzardStep, reader.GetValue(0))
    '                miRadWzard.WizardSteps.Add(miWzardStep)
    '                conta += 1
    '            End While
    '            'Paso Resumen del Proceso
    '            'miWzardStep = New RadWizardStep
    '            'miWzardStep.Title = "Resumen"
    '            'miWzardStep.StepType = RadWizardStepType.Finish
    '            'miWzardStep.CausesValidation = False
    '            'miWzardStep.DisplayCancelButton = False
    '            'miRadWzard.WizardSteps.Add(miWzardStep)
    '            miDiv.Controls.Add(miRadWzard)
    '            Wnd_Wzard.Controls.Add(miDiv)

    '            AddHandler miRadWzard.ActiveStepChanged, AddressOf RadWizard1_ActiveStepChanged
    '            AddHandler miRadWzard.CancelButtonClick, AddressOf RadWizard1_CancelButtonClick
    '            AddHandler miRadWzard.FinishButtonClick, AddressOf RadWizard1_FinishButtonClick
    '            AddHandler miRadWzard.NavigationBarButtonClick, AddressOf RadWizard1_NavigationBarButtonClick
    '            AddHandler miRadWzard.NextButtonClick, AddressOf RadWizard1_NextButtonClick
    '            AddHandler miRadWzard.PreviousButtonClick, AddressOf RadWizard1_PreviousButtonClick
    '        End If
    '    Catch e As SqlException
    '    Finally
    '        If reader IsNot Nothing Then reader.Close()
    '        conn.Close()
    '    End Try
    'End Sub

    'Protected Sub RadWizard1_ActiveStepChanged(sender As Object, e As EventArgs)
    '    'Dim activeStepIndex As Integer = TryCast(sender, RadWizard).ActiveStep.Index
    '    W1StepActve = TryCast(sender, RadWizard).ActiveStep.Index
    'End Sub

    'Protected Sub RadWizard1_CancelButtonClick(sender As Object, e As WizardEventArgs)
    '    'Label1.Text = "You clicked on Cancel button"
    '    Wnd_Wzard.Visible = False
    'End Sub

    'Protected Sub RadWizard1_FinishButtonClick(sender As Object, e As WizardEventArgs)
    '    'Label1.Text = "You clicked on Finish button"
    '    Dim milbelTtlo As Label = FindControlRecursive2(Wnd_Wzard, "Lbl_TituloW")
    '    If milbelTtlo.Text.Contains("Adicionar Registro") = True Then 'Adicionar
    '        If Not IsNothing(HflVrbles(0, 12)) Then
    '            If HflVrbles(0, 13) = 1 Then 'Select

    '            ElseIf HflVrbles(0, 13) = 2 Then 'Store Procedure

    '            End If
    '        End If
    '    Else 'Actualizar
    '        If Not IsNothing(HflVrbles(0, 15)) Then
    '            If HflVrbles(0, 16) = 1 Then 'Select

    '            ElseIf HflVrbles(0, 16) = 2 Then 'Store Procedure

    '            End If
    '        End If
    '    End If
    '    'Wnd_Wzard.Visible = False
    'End Sub

    'Protected Sub RadWizard1_NavigationBarButtonClick(sender As Object, e As WizardEventArgs)
    '    'Label1.Text = "You clicked on NavigationBarButton button"
    'End Sub

    'Protected Sub RadWizard1_NextButtonClick(sender As Object, e As WizardEventArgs)
    '    'Label1.Text = "You clicked on NextButton button"
    'End Sub

    'Protected Sub RadWizard1_PreviousButtonClick(sender As Object, e As WizardEventArgs)
    '    'Label1.Text = "You clicked on PreviousButton button"
    'End Sub

    Protected Sub RadWizardOne_ActiveStepChanged(sender As Object, e As EventArgs)
        WStepActve = TryCast(sender, RadWizard).ActiveStep.Index
    End Sub

    Protected Sub RadWizardOne_CancelButtonClick(sender As Object, e As WizardEventArgs)
        'Label1.Text = "You clicked on Cancel button"
        'Wnd_Wzard.Visible = False
    End Sub

    Protected Sub RadWizardOne_NavigationBarButtonClick(sender As Object, e As WizardEventArgs)
        Dim cntnuar As Boolean
        If e.CurrentStepIndex < e.NextStepIndex Then
            If HflVrbles(e.CurrentStepIndex, 28).Length > 0 Then
                If HflVrbles(e.CurrentStepIndex, 28) = 2 Then
                    ArmarPrcdmnto(e.NextStepIndex, HflVrbles(e.NextStepIndex, 27), TpoPrmtro.TpoSiguiente, cntnuar)
                    cntnuar = True
                End If
            Else
                cntnuar = True
            End If
        Else
            If UBound(HflVrbles, 1) <= e.CurrentStepIndex Then
                If HflVrbles(e.CurrentStepIndex - 1, 31).Length > 0 Then
                    If HflVrbles(e.CurrentStepIndex - 1, 31) = 2 Then
                        ArmarPrcdmnto(e.NextStepIndex, HflVrbles(e.NextStepIndex, 30), TpoPrmtro.TpoAnterior, cntnuar)
                        cntnuar = True
                    End If
                Else
                    cntnuar = True
                End If
            Else
                If HflVrbles(e.CurrentStepIndex, 31).Length > 0 Then
                    If HflVrbles(e.CurrentStepIndex, 31) = 2 Then
                        ArmarPrcdmnto(e.NextStepIndex, HflVrbles(e.NextStepIndex, 30), TpoPrmtro.TpoAnterior, cntnuar)
                        cntnuar = True
                    End If
                Else
                    cntnuar = True
                End If
            End If
        End If
        If cntnuar = True Then
            PnerWhere(e.NextStepIndex)
        End If
    End Sub

    Protected Sub RadWizardOne_NextButtonClick(sender As Object, e As WizardEventArgs)
        Dim cntnuar As Boolean
        If HflVrbles(e.CurrentStepIndex, 28).Length > 0 Then
            If HflVrbles(e.CurrentStepIndex, 28) = 2 Then
                ArmarPrcdmnto(e.CurrentStepIndex, HflVrbles(e.CurrentStepIndex, 27), TpoPrmtro.TpoSiguiente, cntnuar)
                cntnuar = True
            End If
        Else
            cntnuar = True
        End If
        If cntnuar = True Then
            PnerWhere(e.NextStepIndex)
        End If
    End Sub

    Protected Sub RadWizardOne_PreviousButtonClick(sender As Object, e As WizardEventArgs)
        Dim cntnuar As Boolean
        If UBound(HflVrbles, 1) <= e.CurrentStepIndex Then
            If HflVrbles(e.CurrentStepIndex - 1, 31).Length > 0 Then
                If HflVrbles(e.CurrentStepIndex - 1, 31) = 2 Then
                    ArmarPrcdmnto(e.NextStepIndex, HflVrbles(e.NextStepIndex, 30), TpoPrmtro.TpoAnterior, cntnuar)
                    cntnuar = True
                End If
            Else
                cntnuar = True
            End If
        Else
            If HflVrbles(e.CurrentStepIndex, 31).Length > 0 Then
                If HflVrbles(e.CurrentStepIndex, 31) = 2 Then
                    ArmarPrcdmnto(e.NextStepIndex, HflVrbles(e.NextStepIndex, 30), TpoPrmtro.TpoAnterior, cntnuar)
                    cntnuar = True
                End If
            Else
                cntnuar = True
            End If
        End If
        If cntnuar = True Then
            PnerWhere(e.NextStepIndex)
        End If
    End Sub

    Protected Sub RadWizardOne_FinishButtonClick(sender As Object, e As WizardEventArgs)
        Dim cntnuar As Boolean
        If HflVrbles(e.CurrentStepIndex, 34).Length > 0 Then
            If HflVrbles(e.CurrentStepIndex, 34) = 2 Then
                ArmarPrcdmnto(e.CurrentStepIndex, HflVrbles(e.CurrentStepIndex, 33), TpoPrmtro.TpoGrabar, cntnuar)
                cntnuar = True
            End If
        Else
            cntnuar = True
        End If
        If cntnuar = True Then
            PnerWhere(e.NextStepIndex)
        End If
    End Sub

    Private Sub ArmarPrcdmnto(ByVal Pos As Integer, ByVal NPrcdmnto As String, ByVal CTpoPrmtro As TpoPrmtro, ByRef cntnuar As Boolean)
        Dim conexstr As String
        Dim Cdgo As Int64
        Dim Mnsje As String = String.Empty
        conexstr = ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString
        Dim conn As SqlConnection = New SqlConnection(conexstr)
        Dim cmd As SqlCommand = New SqlCommand(NPrcdmnto, conn)

        Hfl_CdgoPrmter.Value = String.Empty
        Hfl_NmbreCdgoPrmter.Value = String.Empty
        Hfl_MnsjePrmter.Value = String.Empty
        Hfl_NmbreMnsjePrmter.Value = String.Empty
        cmd.Parameters.Clear()
        cmd.CommandType = CommandType.StoredProcedure
        PonerParametros(cmd, CTpoPrmtro, Pos)
        Try
            conn.Open()
            cmd.ExecuteNonQuery()
            If Hfl_CdgoPrmter.Value = "True" Then
                Cdgo = cmd.Parameters(Hfl_NmbreCdgoPrmter.Value).Value
            End If
            If Hfl_MnsjePrmter.Value = "True" Then
                Mnsje = cmd.Parameters(Hfl_NmbreMnsjePrmter.Value).Value
            End If

            Dim milabel As RadLabel = FindControlRecursive2(PHCntndor, "Lbl_UltmaAccion")
            If Hfl_CdgoPrmter.Value = "True" Then
                Select Case True
                    Case Cdgo > 0 'Advertencia
                        If Hfl_MnsjePrmter.Value = "True" Then
                            milabel.Text = Mnsje
                            milabel.ForeColor = Color.Black
                        End If
                    Case Cdgo < 0 'Error
                        If Hfl_MnsjePrmter.Value = "True" Then
                            milabel.Text = Mnsje
                            milabel.ForeColor = Color.Red
                        End If
                    Case Cdgo = 0
                        If Hfl_MnsjePrmter.Value = "True" Then
                            milabel.Text = Mnsje
                            milabel.ForeColor = Color.Blue
                        End If
                End Select
            End If
        Catch ex As SqlException
            Dim milabel As RadLabel = FindControlRecursive2(PHCntndor, "Lbl_UltmaAccion")
            milabel.Text = ex.Message
            milabel.ForeColor = Color.Red
        Finally
            conn.Close()
        End Try
    End Sub

    Private Sub PonerParametros(ByRef miSqlCmmand As SqlCommand, ByVal TpoPrmtro As TpoPrmtro, ByVal pos As Integer)
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        '                 0    1         2      3     4      5       6
        cadena = "Select ES, NPRMTRO, TPOVLOR, VLOR, CMPO, DType, CMaxLen From VS_ACCIONESPARAMETROS Where CDGO = @COA And TPOPRMTRO = @TP Order By ORDEN Asc;"
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@COA", SqlDbType.BigInt).Value = HflVrbles(pos, 25)
        cmd.Parameters.Add("@TP", SqlDbType.TinyInt).Value = TpoPrmtro
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                Dim miPrmter As SqlParameter
                While reader.Read()
                    miPrmter = New SqlParameter
                    If reader.GetValue(0) = False Then 'ES -- Parametro de Entrada o Salida
                        miPrmter.Direction = ParameterDirection.Input
                    Else
                        miPrmter.Direction = ParameterDirection.Output
                    End If
                    miPrmter.ParameterName = reader.GetValue(1) 'NPRMTRO -- Nombre del Parametro
                    Select Case reader.GetValue(2)'TPOVLOR
                        Case 1 'CAMPO
                            BuscarCampoEnFilaSeleccionadaDeGrilla(pos, reader.GetValue(4), miPrmter, reader.GetValue(5), IIf(IsDBNull(reader.GetValue(6)), "", reader.GetValue(6)))
                        Case 2 'CODIGO USUARIO
                            miPrmter.DbType = DbType.Int64
                            miPrmter.Value = Hfl_CdgoUsrio.Value
                        Case 3 'CONSTANTE
                            miPrmter.DbType = DbType.Int64
                            miPrmter.Value = reader.GetValue(3)
                        Case 4 'CODIGO DE SALIDA
                            Hfl_CdgoPrmter.Value = "True"
                            Hfl_NmbreCdgoPrmter.Value = miPrmter.ParameterName
                            miPrmter.DbType = DbType.Int64
                            miPrmter.Value = 0
                        Case 5 'MENSAJE DE SALIDA
                            Hfl_MnsjePrmter.Value = "True"
                            Hfl_NmbreMnsjePrmter.Value = miPrmter.ParameterName
                            miPrmter.DbType = DbType.String
                            miPrmter.Value = String.Empty
                            If Not IsDBNull(reader.GetValue(6)) Then
                                miPrmter.Size = reader.GetValue(6)
                            End If
                        Case 6 'HEREDADO
                            BuscarCampoHeredadoEnGrillas(pos, reader.GetValue(4), miPrmter, reader.GetValue(5), IIf(IsDBNull(reader.GetValue(6)), "", reader.GetValue(6)))
                    End Select
                    miSqlCmmand.Parameters.Add(miPrmter)
                End While
            End If
        Catch e As SqlException
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Sub

    Private Sub BuscarCampoHeredadoEnGrillas(ByVal Pos As Integer, ByVal NCmpo As String, ByRef mPrmter As SqlParameter, ByVal DType As String, ByVal Sze As String)
        Dim i As Integer = TraePosDeQuienEnvia(Pos)
        Dim GridAntrior As RadGrid = FindControlRecursive2(PHCntndor, "RadGrid" & i)
        Select Case DType.ToUpper
            Case "VARCHAR"
                mPrmter.DbType = DbType.String
            Case "INT"
                mPrmter.DbType = DbType.Int32
            Case "BIGINT"
                mPrmter.DbType = DbType.Int64
            Case "DATE"
                mPrmter.DbType = DbType.Date
            Case "DATETIME"
                mPrmter.DbType = DbType.DateTime
            Case "DECIMAL"
                mPrmter.DbType = DbType.Decimal
            Case "MONEY"
                mPrmter.DbType = DbType.Currency
        End Select
        If Sze.Length > 0 Then
            mPrmter.Size = Sze
        End If
        If Not IsNothing(DirectCast(GridAntrior.SelectedItems(0), GridDataItem)(NCmpo).Text) Then
            mPrmter.Value = DirectCast(GridAntrior.SelectedItems(0), GridDataItem)(NCmpo).Text
        Else
            mPrmter.Value = DirectCast(GridAntrior.SelectedItems(0), GridDataItem).GetDataKeyValue(NCmpo).ToString
        End If
    End Sub

    Private Sub BuscarCampoEnFilaSeleccionadaDeGrilla(ByVal Pos As Integer, ByVal NCmpo As String, ByRef mPrmter As SqlParameter, ByVal DType As String, ByVal Sze As String)
        Dim miGrid As RadGrid = FindControlRecursive2(PHCntndor, "RadGrid" & Pos)
        Dim miItem As GridDataItem = miGrid.MasterTableView.Items(miGrid.SelectedItems(0).ItemIndex)
        Select Case DType.ToUpper
            Case "VARCHAR"
                mPrmter.DbType = DbType.String
            Case "INT"
                mPrmter.DbType = DbType.Int32
            Case "BIGINT"
                mPrmter.DbType = DbType.Int64
            Case "DATE"
                mPrmter.DbType = DbType.Date
            Case "DATETIME"
                mPrmter.DbType = DbType.DateTime
            Case "DECIMAL"
                mPrmter.DbType = DbType.Decimal
            Case "MONEY"
                mPrmter.DbType = DbType.Currency
        End Select
        If Sze.Length > 0 Then
            mPrmter.Size = Sze
        End If
        If Not IsNothing(miItem(NCmpo).Text) Then
            mPrmter.Value = miItem(NCmpo).Text
        Else
            mPrmter.Value = miItem.GetDataKeyValue(NCmpo).ToString
        End If
    End Sub

    Private Sub PnerWhere(ByVal Pos As Integer)
        If Pos <= HflPreVrbles(2) - 1 Then
            If HflVrbles(Pos, 7) = "1" Then
                Dim i As Integer = TraePosDeQuienEnvia(Pos)
                If HflVrbles(i, 21) = "1" Then
                    Dim GridActual As RadGrid = FindControlRecursive2(PHCntndor, "RadGrid" & Pos)
                    Dim miSqlDSrce As New SqlDataSource()
                    miSqlDSrce.ConnectionString = ConfigurationManager.ConnectionStrings("SqlServicesC").ToString
                    If HflVrbles(Pos, 10) = "1" Then 'Es Sentencia SQL Para Select
                        miSqlDSrce.SelectCommand = ArmaSelect2(Pos, i) ' Cadena
                    End If
                    GridActual.DataSource = miSqlDSrce
                    GridActual.DataBind()
                End If
            End If
        End If
    End Sub

    'Private Sub DefineFieldsWizardStructure(ByRef miWzardStep As RadWizardStep, ByVal Cdgo As Int64)
    '    Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
    '    Dim cadena As String
    '    Dim reader As SqlDataReader = Nothing

    '    '                     0               1                2               3                 4                  5                6               7                  8
    '    cadena = "Select CDA_NOMBRE, CDA_ETIQUETACAMPO, CDA_MAXLONGITUD, CDA_MOSTRAR, CDA_ESCAMPORELACIONADO, CDA_TIPORELACION, TAU_CODIGO, CDA_CAMPORELACION, CDA_DESCRIPCIONRELACION, "
    '    '                    9                          10                          11                          12                          13                         14                      15
    '    cadena += "TAU_CODIGOTABLAESPECIAL, CDA_CAMPORELACIONESPECIAL, CDA_VALORCAMPORELACIONADO, TAU_CODIGOTABLACAMPOSESPECIAL, CDA_CAMPORELACIONADOTCR, CDA_DESCRIPCIONRELACIONTCR, CDA_CAMPOAENVIARTCR, "
    '    '               16         17
    '    cadena += "TCP_CODIGO, CDA_CODIGO From TBCAMPOS_DIVISIONESAUTOMATICAS Where DAU_Codigo = @CO Order by CDA_ORDEN ASC"

    '    Dim cmd As New SqlCommand(cadena, conn)
    '    cmd.Parameters.Add("@CO", SqlDbType.BigInt).Value = Cdgo
    '    Try
    '        conn.Open()
    '        reader = cmd.ExecuteReader()
    '        If reader.HasRows Then
    '            Dim miLabeF As RadLabel
    '            Dim miTextF As RadTextBox
    '            Dim miNumeF As RadNumericTextBox
    '            Dim miDateF As RadDatePicker
    '            Dim miSwitF As RadSwitch
    '            Dim miDropF As RadComboBox
    '            Dim miDiv As HtmlGenericControl
    '            Dim miRFVldtor As RequiredFieldValidator
    '            Dim miSqlDSrce As SqlDataSource

    '            While reader.Read()
    '                If reader.GetValue(4) = 0 Then
    '                    Select Case reader.GetValue(16)
    '                        Case 1 'String
    '                            miDiv = New HtmlGenericControl("div")
    '                            miDiv.Style.Add("width", "100%")
    '                            miTextF = New RadTextBox
    '                            miLabeF = New RadLabel
    '                            miLabeF.ID = "Lbl_" & reader.GetValue(0)
    '                            miLabeF.Text = reader.GetValue(1)
    '                            miLabeF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miLabeF.Width = Unit.Percentage(25)
    '                            miTextF.ID = "Txb_" & reader.GetValue(0)
    '                            miTextF.Width = Unit.Percentage(71)
    '                            miTextF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miTextF.ValidationGroup = miWzardStep.ValidationGroup

    '                            miRFVldtor = New RequiredFieldValidator
    '                            miRFVldtor.ID = "Rfv_" & reader.GetValue(0)
    '                            miRFVldtor.ControlToValidate = miTextF.ID
    '                            miRFVldtor.EnableClientScript = True
    '                            miRFVldtor.ValidationGroup = miWzardStep.ValidationGroup
    '                            miRFVldtor.ForeColor = Drawing.Color.Red
    '                            miRFVldtor.ErrorMessage = "Campo Requerido"
    '                            miRFVldtor.Text = "*"
    '                            miRFVldtor.ToolTip = miRFVldtor.ErrorMessage

    '                            If reader.GetValue(2) <> -1 Then
    '                                miTextF.MaxLength = reader.GetValue(2)
    '                            Else
    '                                miTextF.ReadOnly = True
    '                                miTextF.BackColor = Color.LightGray
    '                            End If
    '                            If reader.GetValue(3) = 0 Then
    '                                miLabeF.Visible = False
    '                                miTextF.Visible = False
    '                                miRFVldtor.Visible = False
    '                            Else
    '                                miLabeF.Visible = True
    '                                miTextF.Visible = True
    '                                miRFVldtor.Visible = True
    '                            End If
    '                            miDiv.Controls.Add(miLabeF)
    '                            miDiv.Controls.Add(miTextF)
    '                            miDiv.Controls.Add(miRFVldtor)
    '                            miWzardStep.Controls.Add(miDiv)
    '                        Case 2, 5 'Numeric
    '                            miDiv = New HtmlGenericControl("div")
    '                            miDiv.Style.Add("width", "100%")
    '                            miNumeF = New RadNumericTextBox
    '                            miLabeF = New RadLabel
    '                            miLabeF.ID = "Lbl_" & reader.GetValue(0)
    '                            miLabeF.Text = reader.GetValue(1)
    '                            miLabeF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miLabeF.Width = Unit.Percentage(25)
    '                            miNumeF.ID = "Ntxb_" & reader.GetValue(0)
    '                            miNumeF.Width = Unit.Percentage(71)
    '                            miNumeF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miNumeF.ValidationGroup = miWzardStep.ValidationGroup
    '                            If reader.GetValue(16) = 2 Then
    '                                miNumeF.NumberFormat.DecimalDigits = 0
    '                            Else
    '                                miNumeF.NumberFormat.DecimalDigits = 2
    '                            End If

    '                            miRFVldtor = New RequiredFieldValidator
    '                            miRFVldtor.ID = "Rfv_" & reader.GetValue(0)
    '                            miRFVldtor.ControlToValidate = miNumeF.ID
    '                            miRFVldtor.EnableClientScript = True
    '                            miRFVldtor.ValidationGroup = miWzardStep.ValidationGroup
    '                            miRFVldtor.ForeColor = Drawing.Color.Red
    '                            miRFVldtor.ErrorMessage = "Campo Requerido"
    '                            miRFVldtor.Text = "*"
    '                            miRFVldtor.ToolTip = miRFVldtor.ErrorMessage

    '                            If reader.GetValue(3) = 0 Then
    '                                miLabeF.Visible = False
    '                                miNumeF.Visible = False
    '                                miRFVldtor.Visible = False
    '                            Else
    '                                miLabeF.Visible = True
    '                                miNumeF.Visible = True
    '                                miRFVldtor.Visible = True
    '                            End If
    '                            If reader.GetValue(2) <> -1 Then
    '                                miNumeF.MaxLength = reader.GetValue(2)
    '                            Else
    '                                miNumeF.ReadOnly = True
    '                                miNumeF.BackColor = Color.LightGray
    '                                miRFVldtor.Visible = False
    '                            End If
    '                            miDiv.Controls.Add(miLabeF)
    '                            miDiv.Controls.Add(miNumeF)
    '                            miDiv.Controls.Add(miRFVldtor)
    '                            miWzardStep.Controls.Add(miDiv)
    '                        Case 3 'Date
    '                            miDiv = New HtmlGenericControl("div")
    '                            miDiv.Style.Add("width", "100%")
    '                            miDateF = New RadDatePicker
    '                            miLabeF = New RadLabel
    '                            miLabeF.ID = "Lbl_" & reader.GetValue(0)
    '                            miLabeF.Text = reader.GetValue(1)
    '                            miLabeF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miLabeF.Width = Unit.Percentage(25)
    '                            miDateF.ID = "Rdp_" & reader.GetValue(0)
    '                            miDateF.Width = Unit.Percentage(71)
    '                            miDateF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miDateF.DateInput.ValidationGroup = miWzardStep.ValidationGroup

    '                            miRFVldtor = New RequiredFieldValidator
    '                            miRFVldtor.ID = "Rfv_" & reader.GetValue(0)
    '                            miRFVldtor.ControlToValidate = miDateF.ID
    '                            miRFVldtor.EnableClientScript = True
    '                            miRFVldtor.ValidationGroup = miWzardStep.ValidationGroup
    '                            miRFVldtor.ForeColor = Drawing.Color.Red
    '                            miRFVldtor.ErrorMessage = "Campo Requerido"
    '                            miRFVldtor.Text = "*"
    '                            miRFVldtor.ToolTip = miRFVldtor.ErrorMessage

    '                            If reader.GetValue(2) = -1 Then
    '                                miDateF.Enabled = True
    '                            End If
    '                            If reader.GetValue(3) = 0 Then
    '                                miLabeF.Visible = False
    '                                miDateF.Visible = False
    '                                miRFVldtor.Visible = False
    '                            Else
    '                                miLabeF.Visible = True
    '                                miDateF.Visible = True
    '                                miRFVldtor.Visible = True
    '                            End If
    '                            miDiv.Controls.Add(miLabeF)
    '                            miDiv.Controls.Add(miDateF)
    '                            miDiv.Controls.Add(miRFVldtor)
    '                            miWzardStep.Controls.Add(miDiv)
    '                        Case 4 'Boolean
    '                            miDiv = New HtmlGenericControl("div")
    '                            miDiv.Style.Add("width", "100%")
    '                            miSwitF = New RadSwitch
    '                            miLabeF = New RadLabel
    '                            miLabeF.ID = "Lbl_" & reader.GetValue(0)
    '                            miLabeF.Text = reader.GetValue(1)
    '                            miLabeF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miLabeF.Width = Unit.Percentage(25)
    '                            miSwitF.ID = "Rsw_" & reader.GetValue(0)
    '                            miSwitF.Width = Unit.Percentage(71)
    '                            miSwitF.ToggleStates.ToggleStateOff.Text = "NO"
    '                            miSwitF.ToggleStates.ToggleStateOn.Text = "SI"
    '                            miSwitF.Skin = "Vista"

    '                            If reader.GetValue(2) = -1 Then
    '                                miSwitF.Enabled = True
    '                            End If
    '                            If reader.GetValue(3) = 0 Then
    '                                miLabeF.Visible = False
    '                                miSwitF.Visible = False
    '                            Else
    '                                miLabeF.Visible = True
    '                                miSwitF.Visible = True
    '                            End If
    '                            miDiv.Controls.Add(miLabeF)
    '                            miDiv.Controls.Add(miSwitF)
    '                            miWzardStep.Controls.Add(miDiv)
    '                    End Select
    '                Else
    '                    Select Case reader.GetValue(5)
    '                        Case "0" 'Tipo de Relación Normal
    '                            miDiv = New HtmlGenericControl("div")
    '                            miDiv.Style.Add("width", "100%")
    '                            miLabeF = New RadLabel
    '                            miDropF = New RadComboBox
    '                            miDropF.DataValueField = "LCCdgo" 'Strings.Right(reader.GetValue(7), reader.GetValue(7).ToString.Length - reader.GetValue(7).ToString.IndexOf("_") - 1)
    '                            miDropF.DataTextField = "LCDscrpcion" 'Strings.Right(reader.GetValue(6), reader.GetValue(6).ToString.Length - reader.GetValue(6).ToString.IndexOf("_") - 1)

    '                            miLabeF.ID = "Lbl_" & reader.GetValue(0)
    '                            miLabeF.Text = reader.GetValue(1)
    '                            miLabeF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miLabeF.Width = Unit.Percentage(25)
    '                            miDropF.ID = "Cmb_" & reader.GetValue(0)
    '                            miDropF.Width = Unit.Percentage(71)
    '                            miDropF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miDropF.EmptyMessage = "Seleccione..."
    '                            miDropF.ValidationGroup = miWzardStep.ValidationGroup
    '                            miDropF.MarkFirstMatch = True
    '                            miDropF.Filter = RadComboBoxFilter.Contains

    '                            miRFVldtor = New RequiredFieldValidator
    '                            miRFVldtor.ID = "Rfv_" & reader.GetValue(0)
    '                            miRFVldtor.ControlToValidate = miDropF.ID
    '                            miRFVldtor.EnableClientScript = True
    '                            miRFVldtor.ValidationGroup = miWzardStep.ValidationGroup
    '                            miRFVldtor.ForeColor = Drawing.Color.Red
    '                            miRFVldtor.ErrorMessage = "Campo Requerido"
    '                            miRFVldtor.Text = "*"
    '                            miRFVldtor.ToolTip = miRFVldtor.ErrorMessage

    '                            If reader.GetValue(2) = -1 Then
    '                                miDropF.Enabled = True
    '                            End If
    '                            If reader.GetValue(3) = 0 Then
    '                                miLabeF.Visible = False
    '                                miDropF.Visible = False
    '                                miRFVldtor.Visible = False
    '                            Else
    '                                miLabeF.Visible = True
    '                                miDropF.Visible = True
    '                                miRFVldtor.Visible = True
    '                            End If
    '                            miDiv.Controls.Add(miLabeF)
    '                            miDiv.Controls.Add(miDropF)
    '                            miDiv.Controls.Add(miRFVldtor)
    '                            miWzardStep.Controls.Add(miDiv)

    '                            miSqlDSrce = New SqlDataSource()
    '                            miSqlDSrce.ID = "SqlDtaSrceW" & reader.GetValue(17).ToString
    '                            miSqlDSrce.ConnectionString = ConfigurationManager.ConnectionStrings("SqlServices").ToString
    '                            miSqlDSrce.SelectCommand = "Select " + reader.GetValue(7) + " As LCCdgo, " + RtrnaCdnaCmpos(reader.GetValue(8), ",") + " As LCDscrpcion From " + TraeNmbreTbla(reader.GetValue(6)) + " Order By " + reader.GetValue(7)
    '                            '"Select " + reader.GetValue(6) + " As " + Strings.Right(reader.GetValue(6), reader.GetValue(6).ToString.Length - reader.GetValue(6).ToString.IndexOf("_") - 1) + ", " + reader.GetValue(7) + " As " + Strings.Right(reader.GetValue(7), reader.GetValue(7).ToString.Length - reader.GetValue(7).ToString.IndexOf("_") - 1) + " From " + TraeNmbreTbla(reader.GetValue(5)) + " Order By " + Strings.Right(reader.GetValue(6), reader.GetValue(6).ToString.Length - reader.GetValue(6).ToString.IndexOf("_") - 1)
    '                            miWzardStep.Controls.Add(miSqlDSrce)
    '                            miDropF.DataSourceID = miSqlDSrce.ID
    '                        Case "1" 'Tipo de Relación Especial
    '                            miDiv = New HtmlGenericControl("div")
    '                            miDiv.Style.Add("width", "100%")
    '                            miLabeF = New RadLabel
    '                            miDropF = New RadComboBox
    '                            miDropF.DataValueField = "LCCdgo" 'Strings.Right(reader.GetValue(7), reader.GetValue(7).ToString.Length - reader.GetValue(7).ToString.IndexOf("_") - 1)
    '                            miDropF.DataTextField = "LCDscrpcion" 'Strings.Right(reader.GetValue(6), reader.GetValue(6).ToString.Length - reader.GetValue(6).ToString.IndexOf("_") - 1)

    '                            miLabeF.ID = "Lbl_" & reader.GetValue(0)
    '                            miLabeF.Text = reader.GetValue(1)
    '                            miLabeF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miLabeF.Width = Unit.Percentage(25)
    '                            miDropF.ID = "Cmb_" & reader.GetValue(0)
    '                            miDropF.Width = Unit.Percentage(71)
    '                            miDropF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miDropF.EmptyMessage = "Seleccione..."
    '                            miDropF.ValidationGroup = miWzardStep.ValidationGroup
    '                            miDropF.MarkFirstMatch = True
    '                            miDropF.Filter = RadComboBoxFilter.Contains

    '                            miRFVldtor = New RequiredFieldValidator
    '                            miRFVldtor.ID = "Rfv_" & reader.GetValue(0)
    '                            miRFVldtor.ControlToValidate = miDropF.ID
    '                            miRFVldtor.EnableClientScript = True
    '                            miRFVldtor.ValidationGroup = miWzardStep.ValidationGroup
    '                            miRFVldtor.ForeColor = Drawing.Color.Red
    '                            miRFVldtor.ErrorMessage = "Campo Requerido"
    '                            miRFVldtor.Text = "*"
    '                            miRFVldtor.ToolTip = miRFVldtor.ErrorMessage

    '                            If reader.GetValue(2) = -1 Then
    '                                miDropF.Enabled = True
    '                            End If
    '                            If reader.GetValue(3) = 0 Then
    '                                miLabeF.Visible = False
    '                                miDropF.Visible = False
    '                                miRFVldtor.Visible = False
    '                            Else
    '                                miLabeF.Visible = True
    '                                miDropF.Visible = True
    '                                miRFVldtor.Visible = True
    '                            End If
    '                            miDiv.Controls.Add(miLabeF)
    '                            miDiv.Controls.Add(miDropF)
    '                            miDiv.Controls.Add(miRFVldtor)
    '                            miWzardStep.Controls.Add(miDiv)

    '                            miSqlDSrce = New SqlDataSource()
    '                            miSqlDSrce.ID = "SqlDtaSrceW" & reader.GetValue(17).ToString
    '                            miSqlDSrce.ConnectionString = ConfigurationManager.ConnectionStrings("SqlServices").ToString
    '                            miSqlDSrce.SelectCommand = "Select CP." + reader.GetValue(15) + " As LCCdgo, " + RtrnaCdnaCmpos(reader.GetValue(14), ",", "CP.") + " As LCDscrpcion From " + TraeNmbreTbla(reader.GetValue(9)) + " As TP," + TraeNmbreTbla(reader.GetValue(12)) + " As CP Where TP." + reader.GetValue(10) + " = CP." + reader.GetValue(13) + " And CP." + reader.GetValue(13) + " = " + reader.GetValue(11) + " Order By " + reader.GetValue(15)
    '                            '"Select " + reader.GetValue(6) + " As " + Strings.Right(reader.GetValue(6), reader.GetValue(6).ToString.Length - reader.GetValue(6).ToString.IndexOf("_") - 1) + ", " + reader.GetValue(7) + " As " + Strings.Right(reader.GetValue(7), reader.GetValue(7).ToString.Length - reader.GetValue(7).ToString.IndexOf("_") - 1) + " From " + TraeNmbreTbla(reader.GetValue(5)) + " Order By " + Strings.Right(reader.GetValue(6), reader.GetValue(6).ToString.Length - reader.GetValue(6).ToString.IndexOf("_") - 1)
    '                            miWzardStep.Controls.Add(miSqlDSrce)
    '                            miDropF.DataSourceID = miSqlDSrce.ID
    '                        Case "2" 'Tipo de Relación Media
    '                            miDiv = New HtmlGenericControl("div")
    '                            miDiv.Style.Add("width", "100%")
    '                            miLabeF = New RadLabel
    '                            miDropF = New RadComboBox
    '                            miDropF.DataValueField = "LCCdgo" 'Strings.Right(reader.GetValue(7), reader.GetValue(7).ToString.Length - reader.GetValue(7).ToString.IndexOf("_") - 1)
    '                            miDropF.DataTextField = "LCDscrpcion" 'Strings.Right(reader.GetValue(6), reader.GetValue(6).ToString.Length - reader.GetValue(6).ToString.IndexOf("_") - 1)

    '                            miLabeF.ID = "Lbl_" & reader.GetValue(0)
    '                            miLabeF.Text = reader.GetValue(1)
    '                            miLabeF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miLabeF.Width = Unit.Percentage(25)
    '                            miDropF.ID = "Cmb_" & reader.GetValue(0)
    '                            miDropF.Width = Unit.Percentage(71)
    '                            miDropF.Skin = HflVrbles(CantPsos - 1, 24)
    '                            miDropF.EmptyMessage = "Seleccione..."
    '                            miDropF.ValidationGroup = miWzardStep.ValidationGroup
    '                            miDropF.MarkFirstMatch = True
    '                            miDropF.Filter = RadComboBoxFilter.Contains

    '                            miRFVldtor = New RequiredFieldValidator
    '                            miRFVldtor.ID = "Rfv_" & reader.GetValue(0)
    '                            miRFVldtor.ControlToValidate = miDropF.ID
    '                            miRFVldtor.EnableClientScript = True
    '                            miRFVldtor.ValidationGroup = miWzardStep.ValidationGroup
    '                            miRFVldtor.ForeColor = Drawing.Color.Red
    '                            miRFVldtor.ErrorMessage = "Campo Requerido"
    '                            miRFVldtor.Text = "*"
    '                            miRFVldtor.ToolTip = miRFVldtor.ErrorMessage

    '                            If reader.GetValue(2) = -1 Then
    '                                miDropF.Enabled = True
    '                            End If
    '                            If reader.GetValue(3) = 0 Then
    '                                miLabeF.Visible = False
    '                                miDropF.Visible = False
    '                                miRFVldtor.Visible = False
    '                            Else
    '                                miLabeF.Visible = True
    '                                miDropF.Visible = True
    '                                miRFVldtor.Visible = True
    '                            End If
    '                            miDiv.Controls.Add(miLabeF)
    '                            miDiv.Controls.Add(miDropF)
    '                            miDiv.Controls.Add(miRFVldtor)
    '                            miWzardStep.Controls.Add(miDiv)

    '                            miSqlDSrce = New SqlDataSource()
    '                            miSqlDSrce.ID = "SqlDtaSrceW" & reader.GetValue(17).ToString
    '                            miSqlDSrce.ConnectionString = ConfigurationManager.ConnectionStrings("SqlServices").ToString
    '                            miSqlDSrce.SelectCommand = "Select " + reader.GetValue(7) + " As LCCdgo, " + RtrnaCdnaCmpos(reader.GetValue(8), ",") + " As LCDscrpcion From " + TraeNmbreTbla(reader.GetValue(6)) + " Where " ^ reader.GetValue(10) & " = " & reader.GetValue(11) & " Order By " + reader.GetValue(7)
    '                            '"Select " + reader.GetValue(6) + " As " + Strings.Right(reader.GetValue(6), reader.GetValue(6).ToString.Length - reader.GetValue(6).ToString.IndexOf("_") - 1) + ", " + reader.GetValue(7) + " As " + Strings.Right(reader.GetValue(7), reader.GetValue(7).ToString.Length - reader.GetValue(7).ToString.IndexOf("_") - 1) + " From " + TraeNmbreTbla(reader.GetValue(5)) + " Order By " + Strings.Right(reader.GetValue(6), reader.GetValue(6).ToString.Length - reader.GetValue(6).ToString.IndexOf("_") - 1)
    '                            miWzardStep.Controls.Add(miSqlDSrce)
    '                            miDropF.DataSourceID = miSqlDSrce.ID
    '                    End Select
    '                End If
    '            End While
    '        End If
    '    Catch e As SqlException
    '    Finally
    '        If reader IsNot Nothing Then reader.Close()
    '        conn.Close()
    '    End Try
    'End Sub

    Private Sub DefineGridStructureOneMore(ByRef miWzardStep As RadWizardStep, ByVal Pos As Integer)
        Dim Indices(0 To 10) As String
        TraeIndiceTabla(HflVrbles(Pos, 1), Indices)

        Dim grid As New RadGrid()
        grid.ID = "RadGrid" & Pos
        grid.GridLines = GridLines.None

        grid.Style("width") = "99.6vw"
        grid.PageSize = 10
        grid.AllowPaging = True
        grid.RenderMode = RenderMode.Lightweight
        grid.AutoGenerateColumns = False
        grid.ShowStatusBar = True
        grid.CellSpacing = 0
        grid.GridLines = GridLines.None
        grid.AllowAutomaticInserts = False
        grid.AllowAutomaticDeletes = False
        grid.AllowAutomaticUpdates = False
        grid.AllowSorting = True
        grid.AllowFilteringByColumn = True
        If HflVrbles(Pos, 37).Length > 0 Then
            If HflVrbles(Pos, 37) = True Then
                grid.AllowMultiRowSelection = True
            End If
        End If
        grid.FilterType = GridFilterType.Classic
        grid.LocalizationPath = "~/App_GlobalResources"
        grid.ShowFooter = True
        grid.ShowGroupPanel = True
        grid.Skin = HflVrbles(Pos, 24)

        grid.PagerStyle.Mode = GridPagerMode.NextPrevAndNumeric
        grid.PagerStyle.AlwaysVisible = True
        grid.PagerStyle.PageButtonCount = 10

        grid.ClientSettings.EnableRowHoverStyle = True

        grid.ClientSettings.EnablePostBackOnRowClick = True
        grid.ClientSettings.Scrolling.AllowScroll = True
        grid.ClientSettings.Scrolling.UseStaticHeaders = False
        grid.ClientSettings.AllowDragToGroup = True
        grid.ClientSettings.ReorderColumnsOnClient = True
        grid.ClientSettings.AllowColumnsReorder = True
        grid.ClientSettings.ColumnsReorderMethod = GridClientSettings.GridColumnsReorderMethod.Reorder
        grid.ClientSettings.Selecting.AllowRowSelect = True
        grid.ClientSettings.Scrolling.UseStaticHeaders = True
        grid.ClientSettings.Scrolling.AllowScroll = True

        grid.GroupingSettings.CaseSensitive = False
        grid.GroupingSettings.ShowUnGroupButton = True

        grid.ExportSettings.HideStructureColumns = "true"
        grid.ExportSettings.ExportOnlyData = True
        grid.ExportSettings.OpenInNewWindow = True
        grid.ExportSettings.UseItemStyles = True
        grid.ExportSettings.FileName = "ERPTGData_Export"
        grid.ExportSettings.Excel.Format = GridExcelExportFormat.ExcelML

        grid.FilterMenu.RenderMode = RenderMode.Lightweight
        grid.FilterMenu.EnableImageSprites = False

        grid.MasterTableView.AllowFilteringByColumn = True
        grid.MasterTableView.DataKeyNames = Indices
        grid.MasterTableView.CommandItemDisplay = GridCommandItemDisplay.Top
        grid.MasterTableView.EditMode = GridEditMode.EditForms
        grid.MasterTableView.HorizontalAlign = HorizontalAlign.NotSet
        grid.MasterTableView.TableLayout = GridTableLayout.Fixed

        grid.MasterTableView.CommandItemSettings.ShowExportToExcelButton = True
        If HflVrbles(Pos, 26) = 1 Then
            grid.MasterTableView.CommandItemSettings.ShowAddNewRecordButton = False
        Else
            grid.MasterTableView.CommandItemSettings.ShowAddNewRecordButton = True
            grid.MasterTableView.CommandItemSettings.AddNewRecordText = "Adicionar"
        End If

        grid.MasterTableView.RowIndicatorColumn.FilterControlAltText = "Filter RowIndicator column"
        grid.MasterTableView.RowIndicatorColumn.Visible = True

        AddClmnsOneMore(grid, Pos)
        miWzardStep.Controls.Add(grid)

        AddHandler grid.ItemCommand, AddressOf RadGrid1M_ItemCommand
        AddHandler grid.NeedDataSource, AddressOf RadGrid1M_NeedDataSource
        AddHandler grid.SelectedIndexChanged, AddressOf RadGrid1M_SelectedIndexChanged
    End Sub

    Private Sub SinDefinir()
        Dim miLbel As New Label
        miLbel.Text = "No se ha definido la opción"
        miLbel.ForeColor = Color.Red
        miLbel.Font.Bold = True
        miLbel.Font.Size = FontSize.XXLarge
        PHCntndor.Controls.Clear()
        PHCntndor.Controls.Add(miLbel)
    End Sub

    Private Sub DefineGridStructure(Optional como As Boolean = False)
        Dim Indices(0 To 10) As String
        TraeIndiceTabla(HflVrbles(HflPreVrbles(2) - 1, 1), Indices)

        Dim grid As New RadGrid()
        grid.ID = "RadGrid1"
        grid.Style("width") = "99.6vw"
        grid.PageSize = 10
        grid.AllowPaging = True '
        grid.RenderMode = RenderMode.Lightweight
        grid.AutoGenerateColumns = False
        grid.ShowStatusBar = True '
        grid.CellSpacing = 0 '
        grid.GridLines = GridLines.None
        grid.AllowAutomaticInserts = False '
        grid.AllowAutomaticDeletes = False '
        grid.AllowAutomaticUpdates = False '
        grid.AllowSorting = True '
        grid.AllowFilteringByColumn = True '
        If HflVrbles(HflPreVrbles(2) - 1, 37).Length > 0 Then
            If HflVrbles(HflPreVrbles(2) - 1, 37) = True Then
                grid.AllowMultiRowSelection = True
            End If
        End If
        grid.FilterType = GridFilterType.Classic
        grid.LocalizationPath = "~/App_GlobalResources" '
        grid.ShowFooter = True '
        grid.ShowGroupPanel = True '
        grid.Skin = HflVrbles(HflPreVrbles(2) - 1, 24) '

        grid.PagerStyle.Mode = GridPagerMode.NextPrevAndNumeric
        grid.PagerStyle.AlwaysVisible = True
        grid.PagerStyle.PageButtonCount = 10

        grid.ClientSettings.EnableRowHoverStyle = True '
        grid.ClientSettings.EnablePostBackOnRowClick = True
        grid.ClientSettings.Scrolling.AllowScroll = True
        grid.ClientSettings.Scrolling.UseStaticHeaders = False
        grid.ClientSettings.AllowDragToGroup = True '
        grid.ClientSettings.ReorderColumnsOnClient = True '
        grid.ClientSettings.AllowColumnsReorder = True '
        grid.ClientSettings.ColumnsReorderMethod = GridClientSettings.GridColumnsReorderMethod.Reorder '
        grid.ClientSettings.Selecting.AllowRowSelect = True '
        grid.ClientSettings.Scrolling.UseStaticHeaders = True
        grid.ClientSettings.Scrolling.AllowScroll = True

        grid.GroupingSettings.CaseSensitive = False '
        grid.GroupingSettings.ShowUnGroupButton = True '

        grid.ExportSettings.HideStructureColumns = True '
        grid.ExportSettings.ExportOnlyData = True '
        grid.ExportSettings.OpenInNewWindow = True
        grid.ExportSettings.UseItemStyles = True '
        grid.ExportSettings.FileName = "ERPTGData_Export" '
        grid.ExportSettings.Excel.Format = GridExcelExportFormat.ExcelML '

        grid.FilterMenu.RenderMode = RenderMode.Lightweight
        grid.FilterMenu.EnableImageSprites = False

        grid.MasterTableView.AllowFilteringByColumn = True
        grid.MasterTableView.DataKeyNames = Indices
        grid.MasterTableView.CommandItemDisplay = GridCommandItemDisplay.Top
        grid.MasterTableView.EditMode = GridEditMode.EditForms
        grid.MasterTableView.HorizontalAlign = HorizontalAlign.NotSet
        grid.MasterTableView.TableLayout = GridTableLayout.Fixed

        grid.MasterTableView.CommandItemSettings.ShowExportToExcelButton = True
        If HflVrbles(HflPreVrbles(2) - 1, 26) = 1 Then
            grid.MasterTableView.CommandItemSettings.ShowAddNewRecordButton = False
        Else
            grid.MasterTableView.CommandItemSettings.ShowAddNewRecordButton = True
            grid.MasterTableView.CommandItemSettings.AddNewRecordText = "Adicionar"
        End If

        grid.MasterTableView.RowIndicatorColumn.FilterControlAltText = "Filter RowIndicator column"
        grid.MasterTableView.RowIndicatorColumn.Visible = True

        AddClmnsOneMore(grid, HflPreVrbles(2) - 1)
        Dim midiv As Panel = FindControlRecursive2(PHCntndor, "PHData")
        midiv.Controls.Add(grid)

        AddHandler grid.ItemCommand, AddressOf RadGrid1_ItemCommand
        AddHandler grid.NeedDataSource, AddressOf RadGrid1_NeedDataSource
    End Sub

    Private Sub btn_Close_Click(sender As Object, e As EventArgs)
        Dim miBtn As RadButton = FindControlRecursive2(PHCntndor, "btn_Close")
        miBtn.Visible = False
        Select Case VntnaActual
            Case 1
                Dim miWzard As Panel = FindControlRecursive2(PHCntndor, "Wnd_Wzard")
                miWzard.Visible = False
                Dim miGrid As RadGrid = FindControlRecursive2(PHCntndor, GridActual)
                miGrid.Rebind()
        End Select
    End Sub
End Class
