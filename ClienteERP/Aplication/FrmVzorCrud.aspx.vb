Imports System.Data.SqlClient
Imports System.Drawing
Imports Telerik.Web.UI

Public Class frmVzorCrud
    Inherits RadAjaxPage

    Private miWhere As String

    Private HflVrbles(0 To 24) As String

    Private Sub frmVzorCrud_Init(sender As Object, e As EventArgs) Handles Me.Init
        Dim milbelTtlo As New Label
        milbelTtlo.ID = "Lbl_TituloW"
        milbelTtlo.CssClass = "subtituCuadrado"
        milbelTtlo.Width = Unit.Percentage(100%)
        milbelTtlo.Style.Add("padding-top", "3px")

        PoneInfoBsca()
        Select Case Request.QueryString("C").ToString
            Case "A"
                milbelTtlo.Text = "Adicionar Registro en " & HflVrbles(4)
                miDiv.Controls.Add(milbelTtlo)
                AddClmnsWzard()
            Case "U"
                milbelTtlo.Text = "Editar Registro en " & HflVrbles(4)
                miDiv.Controls.Add(milbelTtlo)
                AddClmnsWzard()
            Case "E"
                milbelTtlo.Text = "Eliminar Registro en " & HflVrbles(4)
                miDiv.Controls.Add(milbelTtlo)
                AddClmnsWzard()
        End Select
    End Sub

    Private Sub PnerInfoRgstro()
        miWhere = String.Empty
        Dim VIndces() As String = Split(Request.QueryString("L").ToString, ";")

        Dim i As Integer
        Dim CIndces(0 To 10) As String
        TraeIndiceTabla(HflVrbles(1), CIndces)
        For i = 0 To CIndces.Length - 1
            miWhere += CIndces(i).ToString & " = " & VIndces(i).ToString & " And "
        Next
        miWhere = miWhere.Substring(0, miWhere.Length - 5)
        Dim cnslta As String = "Select * From " & HflVrbles(1) & " Where " & miWhere
        hfl_MWhere.Value = miWhere

        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
        Dim reader As SqlDataReader = Nothing
        Dim cmd As New SqlCommand(cnslta, conn)
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                reader.Read()
                For i = 0 To reader.FieldCount - 1
                    BscarCmpo(reader, i)
                Next i
            End If
        Catch e As SqlException
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Sub

    Private Sub BscarCmpo(ByRef CReader As SqlDataReader, ByVal i As Integer)
        Dim nCampo As String = CReader.GetName(i)
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing

        '                     0               1                2               3                 4                  5                6               7                  8
        cadena = "Select CAT_NOMBRE, CAT_ETIQUETACAMPO, CAT_MAXLONGITUD, CAT_MOSTRAR, CAT_ESCAMPORELACIONADO, CAT_TIPORELACION, TAU_CODIGO, CAT_CAMPORELACION, CAT_DESCRIPCIONRELACION, "
        '                    9                          10                          11                          12                          13                         14                      15
        cadena += "TAU_CODIGOTABLAESPECIAL, CAT_CAMPORELACIONESPECIAL, CAT_VALORCAMPORELACIONADO, TAU_CODIGOTABLACAMPOSESPECIAL, CAT_CAMPORELACIONADOTCR, CAT_DESCRIPCIONRELACIONTCR, CAT_CAMPOAENVIARTCR, "
        '               16         17                   18                  19               20                  21                      22                        23                          24
        cadena += "TCP_CODIGO, CAT_CODIGO, CAT_PERMITIRSELECCIONNULOS, TAL_CODIGO, CAT_FORMATOESTANDAR, CAT_RUTAMULTIMEDIA, CAT_ESCOMBORELACIONADOHIJO, CAT_COMBORELACIONADOPADRE, CAT_CAMPORELACIONADOHIJO "
        cadena += "From TBCAMPOS_AUTOMATICOS Where OAU_Codigo = @OA And CAT_NOMBRE = @CN;"

        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@OA", SqlDbType.BigInt).Value = Request.QueryString("O").ToString
        cmd.Parameters.Add("@CN", SqlDbType.VarChar, 50).Value = nCampo
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                reader.Read()
                If reader.GetValue(2) <> -1 Then
                    If reader.GetValue(4) = False Then
                        Select Case reader.GetValue(16)
                            Case 1 'String
                                If reader.GetValue(3) = True Then
                                    Dim strC As RadTextBox = FindControlRecursive2(miDiv, reader.GetValue(0))
                                    If Not IsDBNull(CReader.GetValue(i)) Then
                                        strC.Text = CReader.GetValue(i)
                                    End If
                                End If
                            Case 2 'Numeric
                                If reader.GetValue(3) = True Then
                                    Dim nmrC As RadNumericTextBox = FindControlRecursive2(miDiv, reader.GetValue(0))
                                    If Not IsDBNull(CReader.GetValue(i)) Then
                                        nmrC.Value = CDbl(CReader.GetValue(i))
                                    End If
                                End If
                            Case 3 'Date
                                If reader.GetValue(3) = True Then
                                    Dim dteC As RadDatePicker = FindControlRecursive2(miDiv, reader.GetValue(0))
                                    If Not IsDBNull(CReader.GetValue(i)) Then
                                        dteC.DbSelectedDate = CReader.GetDateTime(i)
                                    End If
                                End If
                            Case 4 'Boolean
                                If reader.GetValue(3) = True Then
                                    Dim chkC As RadCheckBox = FindControlRecursive2(miDiv, reader.GetValue(0))
                                    If Not IsDBNull(CReader.GetValue(i)) Then
                                        chkC.Checked = CReader.GetBoolean(i)
                                    End If
                                End If
                            Case 5 'Decimal
                                If reader.GetValue(3) = True Then
                                    Dim nmrC As RadNumericTextBox = FindControlRecursive2(miDiv, reader.GetValue(0))
                                    If Not IsDBNull(CReader.GetValue(i)) Then
                                        nmrC.Value = CReader.GetDecimal(i)
                                    End If
                                End If
                        End Select
                    Else
                        If reader.GetValue(3) = True Then
                            Dim cmbC As RadComboBox = FindControlRecursive2(miDiv, "Cmp_" + reader.GetValue(0))
                            If cmbC.Items.Count = 0 Then cmbC.DataBind()
                            If Not IsDBNull(CReader.GetValue(i)) Then
                                If Not IsNothing(cmbC.FindItemByValue(CReader.GetValue(i), True).Index) Then
                                    cmbC.SelectedIndex = cmbC.FindItemByValue(CReader.GetValue(i), True).Index
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Catch e As SqlException
            Dim err As String
            err = e.Message
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Sub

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

    Private Sub AddClmnsWzard()
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing

        '                       0                  1                   2                  3                     4                      5                 6                7                          8
        cadena = "Select TA.CAT_NOMBRE, TA.CAT_ETIQUETACAMPO, TA.CAT_MAXLONGITUD, TA.CAT_MOSTRAR, TA.CAT_ESCAMPORELACIONADO, TA.CAT_TIPORELACION, TA.TAU_CODIGO, TA.CAT_CAMPORELACION, TA.CAT_DESCRIPCIONRELACION, "
        '                        9                          10                           11                                12                            13                         14
        cadena += "TA.TAU_CODIGOTABLAESPECIAL, TA.CAT_CAMPORELACIONESPECIAL, TA.CAT_VALORCAMPORELACIONADO, TA.TAU_CODIGOTABLACAMPOSESPECIAL, TA.CAT_CAMPORELACIONADOTCR, TA.CAT_DESCRIPCIONRELACIONTCR, "
        '                      15                 16            17     
        cadena += "TA.CAT_CAMPOAENVIARTCR, TA.TCP_CODIGO, TA.CAT_CODIGO, "
        '                                                                                                                                                  18
        cadena += "(Select IS_NULLABLE from information_schema.columns where upper(table_name) = @TN And upper(column_name) = upper(TA.CAT_NOMBRE)) As ISNULLABLE, "
        cadena += "(Select 1 FROM sys.indexes As i INNER JOIN sys.index_columns As ic On i.OBJECT_ID = ic.OBJECT_ID And i.index_id = ic.index_id And i.is_primary_key = 1 And "
        '                                                                                                                                                                                                                           19    
        cadena += "OBJECT_NAME(ic.OBJECT_ID) = @TN And COL_NAME(ic.OBJECT_ID,ic.column_id) in (Select COLUMN_NAME From information_schema.columns where upper(table_name) = @TN And upper(column_name) = upper(TA.CAT_NOMBRE))) As IsKey, "
        '                                                                                                                                                                                                                   20    
        cadena += "(SELECT replace(replace(object_definition(C.default_object_id),'(',''),')','') FROM sys.columns As C Where COL_NAME(C.OBJECT_ID, C.column_id) =	TA.CAT_NOMBRE  And OBJECT_NAME(C.OBJECT_ID) = @TN) As VDfault, "
        '                      21                  22                23                 24                       25                          26                        27
        cadena += "CAT_PERMITIRSELECCIONNULOS, TAL_CODIGO, CAT_FORMATOESTANDAR, CAT_RUTAMULTIMEDIA, CAT_ESCOMBORELACIONADOHIJO, CAT_COMBORELACIONADOPADRE, CAT_CAMPORELACIONADOHIJO"
        '                                                                                                                                                                                                         28    
        'cadena += ", Case TA.CAT_ESCAMPORELACIONADO  When 1 Then Isnull((Select T1.CAT_NOMBRE From TBCAMPOS_AUTOMATICOS As T1 Where T1.CAT_COMBORELACIONADOPADRE=TA.CAT_NOMBRE),'<CNPdre>') Else Null End As PdreDCmbo "
        cadena += " From TBCAMPOS_AUTOMATICOS As TA Where TA.OAU_Codigo = @OA Order By TA.CAT_ORDEN ASC"

        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@OA", SqlDbType.BigInt).Value = Request.QueryString("O").ToString
        cmd.Parameters.Add("@TN", SqlDbType.VarChar, -1).Value = HflVrbles(1)
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                Dim tbleC As New Table
                tbleC.Style.Add("width", "100%")
                tbleC.Style.Add("border", "none")
                tbleC.Style.Add("border-collapse", "collapse")
                tbleC.Style.Add("margin", "4px")
                Dim tRow As New TableRow
                Dim tCell1 As New TableCell
                Dim tCell2 As New TableCell
                Dim tCell3 As New TableCell

                Dim lbelC As New RadLabel
                Dim rfvC As New RequiredFieldValidator
                Dim strC As New RadTextBox
                Dim asynUP As New RadAsyncUpload
                Dim nmrC As New RadNumericTextBox
                Dim dteC As New RadDatePicker
                Dim chkC As New RadCheckBox
                Dim cmbC As New RadComboBox
                While reader.Read()
                    If reader.GetValue(2) <> -1 Then
                        If reader.GetValue(4) = False Then
                            Select Case reader.GetValue(16)
                                Case 1 'String
                                    If reader.GetValue(3) = True Then
                                        tRow = New TableRow
                                        tRow.Style.Add("width", "100%")
                                        tCell1 = New TableCell
                                        tCell2 = New TableCell
                                        tCell3 = New TableCell
                                        lbelC = New RadLabel
                                        tCell1.Style.Add("width", "20%")
                                        tCell2.Style.Add("width", "75%")
                                        tCell3.Style.Add("width", "5%")

                                        strC = New RadTextBox()
                                        strC.ID = reader.GetValue(0)
                                        lbelC.Text = reader.GetValue(1)
                                        lbelC.Skin = HflVrbles(24)
                                        lbelC.Width = Unit.Percentage(100)
                                        strC.Skin = HflVrbles(24)
                                        strC.Width = Unit.Percentage(100)

                                        If Not IsDBNull(reader.GetValue(20)) Then
                                            strC.Text = reader.GetValue(20)
                                        End If

                                        If reader.GetValue(2) <> -1 Then
                                            strC.MaxLength = reader.GetValue(2)
                                        Else
                                            strC.ReadOnly = True
                                        End If

                                        If Not IsDBNull(reader.GetValue(22)) Then
                                            strC.EnabledStyle.HorizontalAlign = PnerAlncion(IIf(IsDBNull(reader.GetValue(22)), 0, reader.GetValue(22)))
                                        End If

                                        If Request.QueryString("C").ToString = "E" Then
                                            strC.ReadOnly = True
                                        Else
                                            If Request.QueryString("C").ToString = "U" Then
                                                If Not IsDBNull(reader.GetValue(19)) Then
                                                    strC.ReadOnly = True
                                                End If
                                            End If
                                        End If

                                        If Request.QueryString("C").ToString <> "E" Then
                                            If reader.GetValue(18) <> "YES" Then
                                                rfvC = New RequiredFieldValidator()
                                                rfvC.ControlToValidate = strC.ID
                                                rfvC.ErrorMessage = "¡El valor del campo: " & lbelC.Text & " es requerido!"
                                                rfvC.ToolTip = rfvC.ErrorMessage
                                                rfvC.CssClass = "letraError"
                                                rfvC.Text = "*"
                                                rfvC.Display = ValidatorDisplay.Dynamic
                                                tCell3.Controls.Add(rfvC)
                                            End If
                                        End If

                                        tCell1.Controls.Add(lbelC)
                                        tCell2.Controls.Add(strC)

                                        tRow.Controls.Add(tCell1)
                                        tRow.Controls.Add(tCell2)
                                        tRow.Controls.Add(tCell3)
                                        tbleC.Controls.Add(tRow)
                                    End If
                                Case 2 'Numeric
                                    If reader.GetValue(3) = True Then
                                        tRow = New TableRow
                                        tRow.Style.Add("width", "100%")
                                        tCell1 = New TableCell
                                        tCell2 = New TableCell
                                        tCell3 = New TableCell
                                        lbelC = New RadLabel
                                        tCell1.Style.Add("width", "20%")
                                        tCell2.Style.Add("width", "75%")
                                        tCell3.Style.Add("width", "5%")

                                        nmrC = New RadNumericTextBox()
                                        nmrC.ID = reader.GetValue(0)
                                        lbelC.Skin = HflVrbles(24)
                                        lbelC.Width = Unit.Percentage(100)
                                        nmrC.Width = Unit.Percentage(100)
                                        nmrC.Skin = HflVrbles(24)
                                        lbelC.Text = reader.GetValue(1)
                                        nmrC.NumberFormat.DecimalDigits = 0

                                        If Not IsDBNull(reader.GetValue(20)) Then
                                            nmrC.Text = reader.GetValue(20)
                                        End If

                                        If reader.GetValue(2) <> -1 Then
                                            nmrC.MaxLength = reader.GetValue(2)
                                        Else
                                            nmrC.ReadOnly = True
                                        End If

                                        If Not IsDBNull(reader.GetValue(22)) Then
                                            nmrC.EnabledStyle.HorizontalAlign = PnerAlncion(IIf(IsDBNull(reader.GetValue(22)), 0, reader.GetValue(22)))
                                        End If

                                        If Request.QueryString("C").ToString = "E" Then
                                            nmrC.ReadOnly = True
                                        Else
                                            If Request.QueryString("C").ToString = "U" Then
                                                If Not IsDBNull(reader.GetValue(19)) Then
                                                    nmrC.ReadOnly = True
                                                End If
                                            End If
                                        End If

                                        If Request.QueryString("C").ToString <> "E" Then
                                            If reader.GetValue(18) <> "YES" Then
                                                rfvC = New RequiredFieldValidator()
                                                rfvC.ControlToValidate = nmrC.ID
                                                rfvC.ErrorMessage = "¡El valor del campo: " & lbelC.Text & " es requerido!"
                                                rfvC.ToolTip = rfvC.ErrorMessage
                                                rfvC.CssClass = "letraError"
                                                rfvC.Text = "*"
                                                rfvC.Display = ValidatorDisplay.Dynamic
                                                tCell3.Controls.Add(rfvC)
                                            End If
                                        End If

                                        tCell1.Controls.Add(lbelC)
                                        tCell2.Controls.Add(nmrC)

                                        tRow.Controls.Add(tCell1)
                                        tRow.Controls.Add(tCell2)
                                        tRow.Controls.Add(tCell3)
                                        tbleC.Controls.Add(tRow)
                                    End If
                                Case 3 'Date
                                    If reader.GetValue(3) = True Then
                                        tRow = New TableRow
                                        tRow.Style.Add("width", "100%")
                                        tCell1 = New TableCell
                                        tCell2 = New TableCell
                                        tCell3 = New TableCell
                                        lbelC = New RadLabel
                                        tCell1.Style.Add("width", "20%")
                                        tCell2.Style.Add("width", "75%")
                                        tCell3.Style.Add("width", "5%")

                                        dteC = New RadDatePicker()
                                        dteC.ID = reader.GetValue(0)
                                        dteC.Skin = HflVrbles(24)
                                        dteC.Width = Unit.Percentage(100)
                                        lbelC.Text = reader.GetValue(1)
                                        lbelC.Skin = HflVrbles(24)
                                        lbelC.Width = Unit.Percentage(100)

                                        If Not IsDBNull(reader.GetValue(20)) Then
                                            dteC.DbSelectedDate = reader.GetValue(20)
                                        End If

                                        If reader.GetValue(2) = -1 Then
                                            dteC.Enabled = False
                                        End If

                                        If Request.QueryString("C").ToString = "E" Then
                                            dteC.Enabled = False
                                        Else
                                            If Request.QueryString("C").ToString = "U" Then
                                                If Not IsDBNull(reader.GetValue(19)) Then
                                                    dteC.Enabled = False
                                                End If
                                            End If
                                        End If

                                        If Request.QueryString("C").ToString <> "E" Then
                                            If reader.GetValue(18) <> "YES" Then
                                                rfvC = New RequiredFieldValidator()
                                                rfvC.ControlToValidate = dteC.ID
                                                rfvC.ErrorMessage = "¡El valor del campo: " & lbelC.Text & " es requerido!"
                                                rfvC.ToolTip = rfvC.ErrorMessage
                                                rfvC.CssClass = "letraError"
                                                rfvC.Text = "*"
                                                rfvC.Display = ValidatorDisplay.Dynamic
                                                tCell3.Controls.Add(rfvC)
                                            End If
                                        End If

                                        tCell1.Controls.Add(lbelC)
                                        tCell2.Controls.Add(dteC)

                                        tRow.Controls.Add(tCell1)
                                        tRow.Controls.Add(tCell2)
                                        tRow.Controls.Add(tCell3)
                                        tbleC.Controls.Add(tRow)
                                    End If
                                Case 4 'Boolean
                                    If reader.GetValue(3) = True Then
                                        tRow = New TableRow
                                        tRow.Style.Add("width", "100%")
                                        tCell1 = New TableCell
                                        tCell2 = New TableCell
                                        tCell3 = New TableCell
                                        lbelC = New RadLabel
                                        tCell1.Style.Add("width", "20%")
                                        tCell2.Style.Add("width", "75%")
                                        tCell3.Style.Add("width", "5%")

                                        chkC = New RadCheckBox()
                                        chkC.ID = reader.GetValue(0)
                                        chkC.Skin = HflVrbles(24)
                                        chkC.AutoPostBack = False
                                        lbelC.Text = reader.GetValue(1)
                                        lbelC.Skin = HflVrbles(24)
                                        lbelC.Width = Unit.Percentage(100)
                                        chkC.Width = Unit.Percentage(100)

                                        If Not IsDBNull(reader.GetValue(20)) Then
                                            chkC.Checked = IIf(reader.GetValue(20) = "1", True, False)
                                        End If

                                        If reader.GetValue(2) = -1 Then
                                            chkC.Enabled = False
                                        End If

                                        If Request.QueryString("C").ToString = "E" Then
                                            chkC.Enabled = False
                                        Else
                                            If Request.QueryString("C").ToString = "U" Then
                                                If Not IsDBNull(reader.GetValue(19)) Then
                                                    chkC.Enabled = False
                                                End If
                                            End If
                                        End If

                                        tCell1.Controls.Add(lbelC)
                                        tCell2.Controls.Add(chkC)
                                        tRow.Controls.Add(tCell1)
                                        tRow.Controls.Add(tCell2)
                                        tRow.Controls.Add(tCell3)
                                        tbleC.Controls.Add(tRow)
                                    End If
                                Case 5 'Decimal
                                    If reader.GetValue(3) = True Then
                                        tRow = New TableRow
                                        tRow.Style.Add("width", "100%")
                                        tCell1 = New TableCell
                                        tCell2 = New TableCell
                                        tCell3 = New TableCell
                                        lbelC = New RadLabel
                                        tCell1.Style.Add("width", "20%")
                                        tCell2.Style.Add("width", "75%")
                                        tCell3.Style.Add("width", "5%")

                                        nmrC = New RadNumericTextBox()
                                        nmrC.ID = reader.GetValue(0)
                                        nmrC.Skin = HflVrbles(24)
                                        nmrC.Width = Unit.Percentage(100)
                                        lbelC.Text = reader.GetValue(1)
                                        lbelC.Skin = HflVrbles(24)
                                        lbelC.Width = Unit.Percentage(100)
                                        nmrC.NumberFormat.DecimalDigits = 2

                                        If Not IsDBNull(reader.GetValue(20)) Then
                                            nmrC.Text = reader.GetValue(20)
                                        End If

                                        If reader.GetValue(2) <> -1 Then
                                            nmrC.MaxLength = reader.GetValue(2)
                                        Else
                                            nmrC.ReadOnly = True
                                        End If

                                        If Not IsDBNull(reader.GetValue(22)) Then
                                            nmrC.EnabledStyle.HorizontalAlign = PnerAlncion(IIf(IsDBNull(reader.GetValue(22)), 0, reader.GetValue(22)))
                                        End If

                                        If Request.QueryString("C").ToString = "E" Then
                                            nmrC.ReadOnly = True
                                        Else
                                            If Request.QueryString("C").ToString = "U" Then
                                                If Not IsDBNull(reader.GetValue(19)) Then
                                                    nmrC.ReadOnly = True
                                                End If
                                            End If
                                        End If

                                        If Request.QueryString("C").ToString <> "E" Then
                                            If reader.GetValue(18) <> "YES" Then
                                                rfvC = New RequiredFieldValidator()
                                                rfvC.ControlToValidate = nmrC.ID
                                                rfvC.ErrorMessage = "¡El valor del campo: " & lbelC.Text & " es requerido!"
                                                rfvC.ToolTip = rfvC.ErrorMessage
                                                rfvC.CssClass = "letraError"
                                                rfvC.Text = "*"
                                                rfvC.Display = ValidatorDisplay.Dynamic
                                                tCell3.Controls.Add(rfvC)
                                            End If
                                        End If

                                        tCell1.Controls.Add(lbelC)
                                        tCell2.Controls.Add(nmrC)

                                        tRow.Controls.Add(tCell1)
                                        tRow.Controls.Add(tCell2)
                                        tRow.Controls.Add(tCell3)
                                        tbleC.Controls.Add(tRow)
                                    End If
                                Case 6 'Multimedia
                                    If reader.GetValue(3) = True Then
                                        tRow = New TableRow
                                        tRow.Style.Add("width", "100%")
                                        tCell1 = New TableCell
                                        tCell2 = New TableCell
                                        tCell3 = New TableCell
                                        lbelC = New RadLabel
                                        tCell1.Style.Add("width", "20%")
                                        tCell2.Style.Add("width", "75%")
                                        tCell3.Style.Add("width", "5%")

                                        asynUP = New RadAsyncUpload()
                                        asynUP.ID = reader.GetValue(0)
                                        asynUP.Skin = HflVrbles(24)
                                        asynUP.Width = Unit.Percentage(100)
                                        asynUP.MaxFileSize = 80000000
                                        asynUP.AllowedFileExtensions = {"pdf", "bmp", "jpg", "png", "mp3"}
                                        asynUP.Localization.Select = "Cargar"
                                        asynUP.ToolTip = "Cargar Multimedia"
                                        asynUP.Localization.Remove = "Remover"

                                        lbelC.Text = reader.GetValue(1)
                                        lbelC.Skin = HflVrbles(24)
                                        lbelC.Width = Unit.Percentage(100)

                                        If Request.QueryString("C").ToString <> "E" Then
                                            If reader.GetValue(18) <> "YES" Then
                                                rfvC = New RequiredFieldValidator()
                                                rfvC.ControlToValidate = asynUP.ID
                                                rfvC.ErrorMessage = "¡El valor del campo: " & lbelC.Text & " es requerido!"
                                                rfvC.ToolTip = rfvC.ErrorMessage
                                                rfvC.CssClass = "letraError"
                                                rfvC.Text = "*"
                                                rfvC.Display = ValidatorDisplay.Dynamic
                                                tCell3.Controls.Add(rfvC)
                                            End If
                                        End If

                                        tCell1.Controls.Add(lbelC)
                                        tCell2.Controls.Add(asynUP)

                                        tRow.Controls.Add(tCell1)
                                        tRow.Controls.Add(tCell2)
                                        tRow.Controls.Add(tCell3)
                                        tbleC.Controls.Add(tRow)
                                    End If
                            End Select
                        Else
                            Select Case reader.GetValue(5)
                                Case "0" 'Tipo de Relación Normal
                                    If reader.GetValue(3) = True Then
                                        Dim miSqlDSrce = New SqlDataSource()
                                        'miSqlDSrce.ID = "SqlDSC_" + reader.GetValue(17).ToString
                                        miSqlDSrce.ID = "SqlDSC_" + reader.GetValue(0)

                                        tRow = New TableRow
                                        tRow.Style.Add("width", "100%")
                                        tCell1 = New TableCell
                                        tCell2 = New TableCell
                                        tCell3 = New TableCell
                                        lbelC = New RadLabel
                                        tCell1.Style.Add("width", "20%")
                                        tCell2.Style.Add("width", "75%")
                                        tCell3.Style.Add("width", "5%")

                                        cmbC = New RadComboBox
                                        cmbC.ID = "Cmp_" + reader.GetValue(0)
                                        cmbC.Skin = HflVrbles(24)
                                        cmbC.EmptyMessage = "Seleccione...."
                                        cmbC.Width = Unit.Percentage(100)
                                        cmbC.DataValueField = "LCCdgo"
                                        cmbC.DataTextField = "LCDscrpcion"
                                        cmbC.HighlightTemplatedItems = "true"
                                        cmbC.Filter = RadComboBoxFilter.Contains
                                        cmbC.MarkFirstMatch = "true"
                                        cmbC.ChangeTextOnKeyBoardNavigation = False

                                        lbelC.Text = reader.GetValue(1)
                                        lbelC.Width = Unit.Percentage(100)
                                        lbelC.Skin = HflVrbles(24)

                                        Dim miSelect As String = String.Empty
                                        If Not IsDBNull(reader.GetValue(21)) Then
                                            If reader.GetBoolean(21) = True Then
                                                miSelect += "Select -1 As LCCdgo, '--Sin Seleccionar--' As LCDscrpcion union all "
                                            End If
                                        End If
                                        miSelect += "Select " + reader.GetValue(7) + " As LCCdgo, " + RtrnaCdnaCmpos(reader.GetValue(8), ",") + " As LCDscrpcion From " + TraeNmbreTbla(reader.GetValue(6)) + " Order By LCCdgo"

                                        miSqlDSrce.ConnectionString = ConfigurationManager.ConnectionStrings("SqlServicesC").ToString
                                        miSqlDSrce.SelectCommand = miSelect
                                        form1.Controls.Add(miSqlDSrce)

                                        cmbC.DataSourceID = miSqlDSrce.ID

                                        If Request.QueryString("C").ToString <> "E" Then
                                            If reader.GetValue(18) <> "YES" Then
                                                rfvC = New RequiredFieldValidator()
                                                rfvC.ControlToValidate = cmbC.ID
                                                rfvC.ErrorMessage = "¡El valor del campo: " & lbelC.Text & " es requerido!"
                                                rfvC.ToolTip = rfvC.ErrorMessage
                                                rfvC.CssClass = "letraError"
                                                rfvC.Text = "*"
                                                rfvC.Display = ValidatorDisplay.Dynamic
                                                tCell3.Controls.Add(rfvC)
                                            End If
                                        End If

                                        If Not IsDBNull(reader.GetValue(20)) Then
                                                If cmbC.Items.Count = 0 Then cmbC.DataBind()
                                                cmbC.SelectedIndex = cmbC.FindChildByValue(Of RadComboBoxItem)(reader.GetValue(22).ToString, True).Index
                                            End If

                                            If Request.QueryString("C").ToString = "E" Then
                                                cmbC.Enabled = False
                                            End If

                                            tCell1.Controls.Add(lbelC)
                                            tCell2.Controls.Add(cmbC)

                                            tRow.Controls.Add(tCell1)
                                            tRow.Controls.Add(tCell2)
                                            tRow.Controls.Add(tCell3)
                                            tbleC.Controls.Add(tRow)
                                        End If
                                        Case "1" 'Tipo de Relación Especial
                                    If reader.GetValue(3) = True Then
                                        Dim miSqlDSrce = New SqlDataSource()
                                        'miSqlDSrce.ID = "SqlDSC_" + reader.GetValue(17).ToString
                                        miSqlDSrce.ID = "SqlDSC_" + reader.GetValue(0)

                                        tRow = New TableRow
                                        tRow.Style.Add("width", "100%")
                                        tCell1 = New TableCell
                                        tCell2 = New TableCell
                                        tCell3 = New TableCell
                                        lbelC = New RadLabel
                                        tCell1.Style.Add("width", "20%")
                                        tCell2.Style.Add("width", "75%")
                                        tCell3.Style.Add("width", "5%")

                                        cmbC = New RadComboBox
                                        cmbC.ID = "Cmp_" + reader.GetValue(0)
                                        cmbC.Skin = HflVrbles(24)
                                        cmbC.Width = Unit.Percentage(100)
                                        cmbC.EmptyMessage = "Seleccione...."
                                        cmbC.DataValueField = "LCCdgo"
                                        cmbC.DataTextField = "LCDscrpcion"
                                        cmbC.HighlightTemplatedItems = "true"
                                        cmbC.Filter = RadComboBoxFilter.Contains
                                        cmbC.MarkFirstMatch = "true"
                                        cmbC.ChangeTextOnKeyBoardNavigation = False

                                        lbelC.Text = reader.GetValue(1)
                                        lbelC.Width = Unit.Percentage(100)
                                        lbelC.Skin = HflVrbles(24)

                                        Dim miSelect As String = String.Empty
                                        If Not IsDBNull(reader.GetValue(21)) Then
                                            If reader.GetBoolean(21) = True Then
                                                miSelect += "Select -1 As LCCdgo, '--Sin Seleccionar--' As LCDscrpcion union all "
                                            End If
                                        End If
                                        miSelect += "Select CP." + reader.GetValue(15) + " As LCCdgo, " + RtrnaCdnaCmpos(reader.GetValue(14), ",", "CP.") + " As LCDscrpcion From " + TraeNmbreTbla(reader.GetValue(9)) + " As TP," + TraeNmbreTbla(reader.GetValue(12)) + " As CP Where TP." + reader.GetValue(10) + " = CP." + reader.GetValue(13) + " And CP." + reader.GetValue(13) + " = " + reader.GetValue(11) + " Order By LCCdgo"

                                        miSqlDSrce.ConnectionString = ConfigurationManager.ConnectionStrings("SqlServicesC").ToString
                                        miSqlDSrce.SelectCommand = miSelect
                                        form1.Controls.Add(miSqlDSrce)

                                        cmbC.DataSourceID = miSqlDSrce.ID

                                        If Request.QueryString("C").ToString <> "E" Then
                                            If reader.GetValue(18) <> "YES" Then
                                                rfvC = New RequiredFieldValidator()
                                                rfvC.ControlToValidate = cmbC.ID
                                                rfvC.ErrorMessage = "¡El valor del campo: " & lbelC.Text & " es requerido!"
                                                rfvC.ToolTip = rfvC.ErrorMessage
                                                rfvC.CssClass = "letraError"
                                                rfvC.Text = "*"
                                                rfvC.Display = ValidatorDisplay.Dynamic
                                                tCell3.Controls.Add(rfvC)
                                            End If
                                        End If

                                        If Not IsDBNull(reader.GetValue(20)) Then
                                            If cmbC.Items.Count = 0 Then cmbC.DataBind()
                                            cmbC.SelectedIndex = cmbC.FindChildByValue(Of RadComboBoxItem)(reader.GetValue(20).ToString, True).Index
                                        End If

                                        If Request.QueryString("C").ToString = "E" Then
                                            cmbC.Enabled = False
                                        End If

                                        tCell1.Controls.Add(lbelC)
                                        tCell2.Controls.Add(cmbC)

                                        tRow.Controls.Add(tCell1)
                                        tRow.Controls.Add(tCell2)
                                        tRow.Controls.Add(tCell3)
                                        tbleC.Controls.Add(tRow)
                                    End If
                                Case "2" 'Tipo de Relación Media
                                    If reader.GetValue(3) = True Then
                                        Dim miSqlDSrce = New SqlDataSource()
                                        'miSqlDSrce.ID = "SqlDSC_" + reader.GetValue(17).ToString
                                        miSqlDSrce.ID = "SqlDSC_" + reader.GetValue(0)

                                        tRow = New TableRow
                                        tRow.Style.Add("width", "100%")
                                        tCell1 = New TableCell
                                        tCell2 = New TableCell
                                        tCell3 = New TableCell
                                        lbelC = New RadLabel
                                        tCell1.Style.Add("width", "20%")
                                        tCell2.Style.Add("width", "75%")
                                        tCell3.Style.Add("width", "5%")

                                        cmbC = New RadComboBox
                                        cmbC.ID = "Cmp_" + reader.GetValue(0)
                                        cmbC.Skin = HflVrbles(24)
                                        cmbC.EmptyMessage = "Seleccione...."
                                        cmbC.Width = Unit.Percentage(100)
                                        cmbC.DataValueField = "LCCdgo"
                                        cmbC.DataTextField = "LCDscrpcion"
                                        cmbC.HighlightTemplatedItems = "true"
                                        cmbC.Filter = RadComboBoxFilter.Contains
                                        cmbC.MarkFirstMatch = "true"
                                        cmbC.ChangeTextOnKeyBoardNavigation = False

                                        lbelC.Text = reader.GetValue(1)
                                        lbelC.Width = Unit.Percentage(100)
                                        lbelC.Skin = HflVrbles(24)

                                        Dim miSelect As String = String.Empty
                                        If Not IsDBNull(reader.GetValue(21)) Then
                                            If reader.GetBoolean(21) = True Then
                                                miSelect += "Select -1 As LCCdgo, '--Sin Seleccionar--' As LCDscrpcion union all "
                                            End If
                                        End If
                                        miSelect += "Select " + reader.GetValue(7) + " As LCCdgo, " + RtrnaCdnaCmpos(reader.GetValue(8), ",") + " As LCDscrpcion From " + TraeNmbreTbla(reader.GetValue(6)) + " Where " & reader.GetValue(10) & " = " & reader.GetValue(11) & " Order By LCCdgo"

                                        miSqlDSrce.ConnectionString = ConfigurationManager.ConnectionStrings("SqlServicesC").ToString
                                        miSqlDSrce.SelectCommand = miSelect
                                        form1.Controls.Add(miSqlDSrce)

                                        cmbC.DataSourceID = miSqlDSrce.ID

                                        If Request.QueryString("C").ToString <> "E" Then
                                            If reader.GetValue(18) <> "YES" Then
                                                rfvC = New RequiredFieldValidator()
                                                rfvC.ControlToValidate = cmbC.ID
                                                rfvC.ErrorMessage = "¡El valor del campo: " & lbelC.Text & " es requerido!"
                                                rfvC.ToolTip = rfvC.ErrorMessage
                                                rfvC.CssClass = "letraError"
                                                rfvC.Text = "*"
                                                rfvC.Display = ValidatorDisplay.Dynamic
                                                tCell3.Controls.Add(rfvC)
                                            End If
                                        End If

                                        If Not IsDBNull(reader.GetValue(20)) Then
                                            If cmbC.Items.Count = 0 Then cmbC.DataBind()
                                            cmbC.SelectedIndex = cmbC.FindChildByValue(Of RadComboBoxItem)(reader.GetValue(20).ToString, True).Index
                                        End If

                                        If Request.QueryString("C").ToString = "E" Then
                                            cmbC.Enabled = False
                                        End If

                                        tCell1.Controls.Add(lbelC)
                                        tCell2.Controls.Add(cmbC)

                                        tRow.Controls.Add(tCell1)
                                        tRow.Controls.Add(tCell2)
                                        tRow.Controls.Add(tCell3)
                                        tbleC.Controls.Add(tRow)
                                    End If
                            End Select
                        End If
                    End If
                End While
                tRow = New TableRow
                tRow.Style.Add("width", "100%")
                tCell1 = New TableCell
                tCell1.ColumnSpan = 3
                Dim miHr As New HtmlGenericControl("HR")
                miHr.Style.Clear()
                miHr.Style.Add("class", "lineas")
                tCell1.Controls.Add(miHr)
                tRow.Controls.Add(tCell1)
                tbleC.Controls.Add(tRow)

                tRow = New TableRow
                tRow.Style.Add("width", "100%")
                tCell1 = New TableCell
                tCell2 = New TableCell
                tCell2.Style.Add("text-align", "left")
                Dim BtnC As New RadButton
                BtnC.ID = "BtnAddUp"
                BtnC.Skin = HflVrbles(24)
                BtnC.Width = Unit.Percentage(94)
                BtnC.SingleClick = True
                Select Case Request.QueryString("C").ToString
                    Case "A"
                        BtnC.Text = "Adicionar"
                        BtnC.SingleClickText = "Adicionando..."
                    Case "U"
                        BtnC.Text = "Actualizar"
                        BtnC.SingleClickText = "Actualizando..."
                    Case "E"
                        BtnC.Text = "Eliminar"
                        BtnC.SingleClickText = "Eliminando..."
                End Select
                tCell2.Controls.Add(BtnC)
                tCell2.ColumnSpan = 2
                tRow.Controls.Add(tCell1)
                tRow.Controls.Add(tCell2)
                tbleC.Controls.Add(tRow)

                tRow = New TableRow
                tRow.Style.Add("width", "100%")
                tCell1 = New TableCell
                tCell1.ColumnSpan = 3
                miHr = New HtmlGenericControl("HR")
                miHr.Style.Clear()
                miHr.Style.Add("class", "lineas")
                tCell1.Controls.Add(miHr)
                tRow.Controls.Add(tCell1)
                tbleC.Controls.Add(tRow)

                tRow = New TableRow
                tRow.Style.Add("width", "100%")
                tCell1 = New TableCell
                tCell1.ColumnSpan = 3
                Dim vSmC As New ValidationSummary()
                vSmC.Style.Clear()
                vSmC.Style.Add("class", "letraError")
                tCell1.Controls.Add(vSmC)
                tRow.Controls.Add(tCell1)
                tbleC.Controls.Add(tRow)

                tRow = New TableRow
                tRow.Style.Add("width", "100%")
                tCell1 = New TableCell
                tCell1.ColumnSpan = 3
                Dim lblError As New RadLabel
                lblError.ID = "lblError"
                lblError.CssClass = "letraError"
                lblError.ForeColor = Color.Red
                tCell1.Controls.Add(lblError)
                tRow.Controls.Add(tCell1)
                tbleC.Controls.Add(tRow)

                tRow = New TableRow
                tRow.Style.Add("width", "100%")
                tCell1 = New TableCell
                tCell1.ColumnSpan = 3
                Dim lblOK As New RadLabel
                lblOK.ID = "lblOK"
                lblOK.CssClass = "LetraAzulPeq"
                lblOK.ForeColor = Color.Blue
                tCell1.Controls.Add(lblOK)
                tRow.Controls.Add(tCell1)
                tbleC.Controls.Add(tRow)

                miDiv.Controls.Add(tbleC)
                AddHandler BtnC.Click, AddressOf BtnC_Click
            End If
        Catch e As SqlException
            Dim err As String
            err = e.Message
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Sub

    Private Sub BtnC_Click(sender As Object, e As EventArgs)
        If Page.IsValid() Then
            Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
            Dim cadena As String
            Dim reader As SqlDataReader = Nothing
            '                                 0                             1                         2                  3                  4                  5                  6                  7
            cadena = "Select Isnull(OAU_RECIBE_SELECCION, 0), Isnull(OAU_CAMPO_RECIBE, ''), OAU_ACCION_INSERT, TAC_CODIGO_INSERT, OAU_ACCION_UPDATE, TAC_CODIGO_UPDATE, OAU_ACCION_DELETE, TAC_CODIGO_DELETE From TBOPCIONES_AUTOMATICAS Where OAU_CODIGO = @OP;"
            Dim cmd As New SqlCommand(cadena, conn)
            cmd.Parameters.Add("@OP", SqlDbType.BigInt).Value = Request.QueryString("O").ToString
            Try
                conn.Open()
                reader = cmd.ExecuteReader()
                If reader.HasRows Then
                    reader.Read()
                    Select Case Request.QueryString("C").ToString
                        Case "A"
                            PrcsarInsert(reader.GetValue(2), reader.GetValue(3))
                        Case "U"
                            PrcsarUpdte(reader.GetValue(4), reader.GetValue(5))
                        Case "E"
                            PrcsarDlte(reader.GetValue(6), reader.GetValue(7))
                    End Select
                End If
                Dim BtnAddUp As RadButton
                BtnAddUp = FindControlRecursive2(miDiv, "BtnAddUp")
                BtnAddUp.Enabled = False
            Catch ex As SqlException
                Dim lblError As RadLabel
                lblError = FindControlRecursive2(miDiv, "lblError")
                lblError.Text = "Se ha generado el siguiente error: " & ex.Message
            Finally
                If reader IsNot Nothing Then reader.Close()
                conn.Close()
            End Try
        End If
    End Sub

    Private Sub PnerPrmtros(ByRef cmd As SqlCommand, ByRef reader As SqlDataReader)
        '0.CAT_NOMBRE             = Nombre del Campo
        '1.CAT_MAXLONGITUD        = Máxima Longitud del Campo (-1) 
        '2.TCP_CODIGO             = Tipo de Campo (1 = STRING; 2 = NUMERIC; 3 = DATE; 4 = BOOLEAN, 5 = DECIMAL)
        '3.CAT_ESCAMPORELACIONADO = Es campo relacionado
        '4.CAT_MOSTRAR            = Mostrar Si o No

        Select Case reader.GetValue(2)'Tipo de Campo
            Case 1 'String
                cmd.Parameters.Add(reader.GetValue(0), SqlDbType.VarChar, reader.GetValue(1)).Value = TraeVlorCmpo(reader.GetValue(0), reader.GetValue(2))
            Case 2 'Numeric
                If reader.GetValue(3) = False Or reader.GetValue(4) = False Then 'No es Relacionado o No se Muestra
                    cmd.Parameters.Add(reader.GetValue(0), SqlDbType.BigInt).Value = IIf(TraeVlorCmpo(reader.GetValue(0), reader.GetValue(2)) = "{Null}", DBNull.Value, TraeVlorCmpo(reader.GetValue(0), reader.GetValue(2)))
                Else
                    cmd.Parameters.Add(reader.GetValue(0), SqlDbType.BigInt).Value = IIf(TraeVlorCmpo2(reader.GetValue(0)) = "{Null}", DBNull.Value, TraeVlorCmpo2(reader.GetValue(0)))
                End If
            Case 3 'Date
                cmd.Parameters.Add(reader.GetValue(0), SqlDbType.DateTime).Value = IIf(TraeVlorCmpo(reader.GetValue(0), reader.GetValue(2)) = "{Null}", DBNull.Value, TraeVlorCmpo(reader.GetValue(0), reader.GetValue(2)))
            Case 4 'Boolean
                cmd.Parameters.Add(reader.GetValue(0), SqlDbType.Bit).Value = TraeVlorCmpo(reader.GetValue(0), reader.GetValue(2))
            Case 5 'Decimal
                cmd.Parameters.Add(reader.GetValue(0), SqlDbType.Decimal).Value = IIf(TraeVlorCmpo(reader.GetValue(0), reader.GetValue(2)) = "{Null}", DBNull.Value, TraeVlorCmpo(reader.GetValue(0), reader.GetValue(2)))
        End Select
    End Sub

    Private Function TraeVlorCmpo(ByVal NmbreCmpo As String, ByVal TpoCmpo As Integer) As String
        TraeVlorCmpo = String.Empty
        Select Case TpoCmpo
            Case 1 'RadTextbox
                Dim Cntrol As RadTextBox = FindControlRecursive2(miDiv, NmbreCmpo)
                If IsNothing(Cntrol.Text) = True Then
                    TraeVlorCmpo = DBNull.Value.ToString
                Else
                    TraeVlorCmpo = Cntrol.Text
                End If
            Case 2 'RadNumericTextBox
                Dim Cntrol As RadNumericTextBox = FindControlRecursive2(miDiv, NmbreCmpo)
                If Cntrol Is Nothing Then
                    If NmbreCmpo = HflVrbles(8) Then
                        TraeVlorCmpo = Request.QueryString("V").ToString
                    Else
                        TraeVlorCmpo = "{Null}"
                    End If
                Else
                    If IsNothing(Cntrol.Value) = True Then
                        TraeVlorCmpo = "{Null}"
                    Else
                        TraeVlorCmpo = Cntrol.Value
                    End If
                End If
            Case 3 'RadDatePicker
                Dim Cntrol As RadDatePicker = FindControlRecursive2(miDiv, NmbreCmpo)
                If IsNothing(Cntrol.DbSelectedDate) = True Then
                    TraeVlorCmpo = "{Null}"
                Else
                    TraeVlorCmpo = Cntrol.DbSelectedDate
                End If
            Case 4 'RadCheckBox
                Dim Cntrol As RadCheckBox = FindControlRecursive2(miDiv, NmbreCmpo)
                TraeVlorCmpo = Cntrol.Checked
            Case 5 'RadNumericTextBox
                Dim Cntrol As RadNumericTextBox = FindControlRecursive2(miDiv, NmbreCmpo)
                If IsNothing(Cntrol.Value) = True Then
                    TraeVlorCmpo = "{Null}"
                Else
                    TraeVlorCmpo = Cntrol.Value
                End If
        End Select

    End Function

    Private Function TraeVlorCmpo2(ByVal NmbreCmpo As String) As String
        Dim Cntrol As RadComboBox = FindControlRecursive2(miDiv, "Cmp_" + NmbreCmpo)
        If Cntrol.SelectedIndex = -1 Then
            TraeVlorCmpo2 = "{Null}"
        Else
            TraeVlorCmpo2 = Cntrol.SelectedValue
        End If
    End Function

    Private Function TraerCdgoUsuario() As String
        TraerCdgoUsuario = "0"
        Dim conexstr = ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString
        Dim conn As SqlConnection = New SqlConnection(conexstr)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        cadena = "Select US_CODIGO From TBUSUARIOAPLIC Where US_ALIAS = @NN"
        Dim cmd As SqlCommand = New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@NN", SqlDbType.VarChar, 255).Value = User.Identity.Name
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                reader.Read()
                If Not IsDBNull(reader.GetValue(0)) Then
                    TraerCdgoUsuario = CStr(reader.GetValue(0)).Trim
                End If
            End If
        Catch e As SqlException
            TraerCdgoUsuario = "0"
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
    End Function

    Private Sub PonerParametros(ByRef cmd As SqlCommand, ByRef reader As SqlDataReader)
        '0.ES           = Parametro de Entrada(0) o Salida(1)
        '1.NPRMTRO      = Nombre del Parametro
        '2.TPOVLOR      = Tipo de Valor: 1=Campo; 2=Código Usuario; 3=Constante; 4=Código de Salida; 5=Mensaje de Salida; 6=Heredado
        '3.VLOR         = Valor del Campo: Nombre del Campo o Variable para asignar el valor; -1=Código Usuario
        '4.DType        = Data Base Type
        '5.CMaxLeN      = Data Base Len
        '6.MLngtud      = Longitud del campo definida por el usuario al crear los campos en formas automaticas creador.
        '7.Mstrar       = Mostrar(0) el campo o no(1)
        '8.TCampo       = Tipo de Campo: 1 STRING; 2 NUMERIC; 3 DATE; 4 BOOLEAN; 5 DECIMAL
        '9.EsRlcndo     = Es un valor Relacionado 0=No 1=Si
        Dim miPrmter As New SqlParameter
        If reader.GetValue(0) = False Then 'ES -- Parametro de Entrada o Salida
            miPrmter.Direction = ParameterDirection.Input
        Else
            miPrmter.Direction = ParameterDirection.Output
        End If

        miPrmter = New SqlParameter
        If reader.GetValue(0) = False Then 'ES -- Parametro de Entrada o Salida
            miPrmter.Direction = ParameterDirection.Input
        Else
            miPrmter.Direction = ParameterDirection.Output
        End If
        miPrmter.ParameterName = reader.GetValue(1) 'NPRMTRO -- Nombre del Parametro
        Select Case reader.GetValue(2)'TPOVLOR
            Case 1 'CAMPO
                miPrmter.DbType = reader.GetValue(4)
                If Not IsDBNull(reader.GetValue(5)) Then
                    miPrmter.Size = reader.GetValue(5)
                Else
                    miPrmter.Size = reader.GetValue(6)
                End If
                If reader.GetValue(9) = False Then 'No es Relacionado
                    miPrmter.Value = IIf(TraeVlorCmpo(reader.GetValue(1), reader.GetValue(8)) = "{Null}", DBNull.Value, TraeVlorCmpo(reader.GetValue(1), reader.GetValue(8)))
                Else
                    miPrmter.Value = IIf(TraeVlorCmpo2(reader.GetValue(1)) = "{Null}", DBNull.Value, TraeVlorCmpo2(reader.GetValue(1)))
                End If
            Case 2 'CODIGO USUARIO
                miPrmter.DbType = DbType.Int64
                miPrmter.Value = TraerCdgoUsuario()
            Case 3 'CONSTANTE
                miPrmter.DbType = DbType.Int64
                miPrmter.Value = reader.GetValue(3)
            Case 4 'CODIGO DE SALIDA
                Hfl_CdgoPrmter.Value = "True"
                Hfl_NmbreCdgoPrmter.Value = miPrmter.ParameterName
                miPrmter.DbType = DbType.Int64
                miPrmter.Value = 0
            Case 5 'MENSAJE DE SALIDA
                Hfl_MsnjePrmter.Value = "True"
                Hfl_NmbreMsnjePrmter.Value = miPrmter.ParameterName
                miPrmter.DbType = DbType.String
                miPrmter.Value = String.Empty
                If Not IsDBNull(reader.GetValue(6)) Then
                    miPrmter.Size = reader.GetValue(6)
                End If
        End Select
        cmd.Parameters.Add(miPrmter)
    End Sub

    Private Sub PrcsarInsert(ByVal AInsert As String, ByVal CmoInsrto As Integer)
        Dim lblOK As RadLabel
        lblOK = FindControlRecursive2(miDiv, "lblOK")
        lblOK.Text = String.Empty
        Dim lblError As RadLabel
        lblError = FindControlRecursive2(miDiv, "lblError")
        lblError.Text = String.Empty
        If CmoInsrto = 1 Then 'Sentencia Sql
            Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
            Dim conn2 As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
            Dim cadena As String = AInsert
            '                                   0               1           2                  3                  4
            Dim cadena2 As String = "Select CAT_NOMBRE, CAT_MAXLONGITUD, TCP_CODIGO, CAT_ESCAMPORELACIONADO, CAT_MOSTRAR  From TBCAMPOS_AUTOMATICOS Where OAU_CODIGO = @OAU And CAT_MAXLONGITUD > -1"
            Dim reader2 As SqlDataReader = Nothing
            Dim cmd As New SqlCommand(cadena, conn)
            Dim cmd2 As New SqlCommand(cadena2, conn2)
            Try
                cmd2.Parameters.Add("@OAU", SqlDbType.BigInt).Value = Request.QueryString("O").ToString
                conn2.Open()
                reader2 = cmd2.ExecuteReader()
                If reader2.HasRows Then
                    While reader2.Read()
                        PnerPrmtros(cmd, reader2)
                    End While
                End If
                conn.Open()
                cmd.ExecuteNonQuery()
                lblOK.Text = "¡Se ha insertado con éxito el nuevo registro!"
            Catch ex As SqlException
                lblError.Text = "Se ha generado el siguiente error en Procesar Insert(SSQL): " & ex.Message
            Finally
                If reader2 IsNot Nothing Then reader2.Close()
                conn.Close()
                conn2.Close()
            End Try
        Else            'Procedimiento Almacenado
            Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
            Dim conn2 As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
            Dim cadena2 As String
            '                 0      1        2      3      4       5       6        7       8       9    
            cadena2 = "Select ES, NPRMTRO, TPOVLOR, VLOR, DType, CMaxLen, MLngtud, Mstrar, TCmpo, EsRlcndo From Vs_CrudParametros "
            cadena2 += "Where CDGO = @COA And TPOPRMTRO = 2 Order By ORDEN Asc;" '2 = Insertar
            Hfl_CdgoPrmter.Value = String.Empty
            Hfl_NmbreCdgoPrmter.Value = String.Empty
            Hfl_MsnjePrmter.Value = String.Empty
            Hfl_NmbreMsnjePrmter.Value = String.Empty
            Dim reader2 As SqlDataReader = Nothing
            Dim cmd As New SqlCommand(AInsert, conn)
            cmd.CommandType = CommandType.StoredProcedure
            cmd.Parameters.Clear()
            Dim cmd2 As New SqlCommand(cadena2, conn2)
            Dim Cdgo As Int64
            Dim Mnsje As String = String.Empty
            Try
                cmd2.Parameters.Add("@COA", SqlDbType.BigInt).Value = Request.QueryString("O").ToString
                conn2.Open()
                reader2 = cmd2.ExecuteReader()
                If reader2.HasRows Then
                    While reader2.Read()
                        PonerParametros(cmd, reader2)
                    End While
                    Try
                        conn.Open()
                        cmd.ExecuteNonQuery()
                        If Hfl_CdgoPrmter.Value = "True" Then
                            Cdgo = cmd.Parameters(Hfl_NmbreCdgoPrmter.Value).Value
                        End If
                        If Hfl_MsnjePrmter.Value = "True" Then
                            Mnsje = cmd.Parameters(Hfl_NmbreMsnjePrmter.Value).Value
                        End If
                        If Hfl_CdgoPrmter.Value = "True" Then
                            Select Case True
                                Case Cdgo > 0 'Advertencia
                                    If Hfl_MsnjePrmter.Value = "True" Then
                                        lblOK.Text = Mnsje
                                    End If
                                Case Cdgo < 0 'Error
                                    If Hfl_MsnjePrmter.Value = "True" Then
                                        lblError.Text = Mnsje
                                    End If
                                Case Cdgo = 0
                                    If Hfl_MsnjePrmter.Value = "True" Then
                                        lblOK.Text = Mnsje
                                    End If
                            End Select
                        End If
                    Catch ex As SqlException
                        lblError.Text = ex.Message
                    Finally
                        conn.Close()
                    End Try
                End If
            Catch ex As SqlException
                lblError.Text = "Se ha generado el siguiente error en Procesar Insert(SP): " & ex.Message
            Finally
                If reader2 IsNot Nothing Then reader2.Close()
                conn.Close()
                conn2.Close()
            End Try
        End If
    End Sub

    Private Sub PrcsarUpdte(ByVal AUpdte As String, ByVal CmoActlzo As Integer)
        Dim lblOK As RadLabel
        lblOK = FindControlRecursive2(miDiv, "lblOK")
        lblOK.Text = String.Empty
        Dim lblError As RadLabel
        lblError = FindControlRecursive2(miDiv, "lblError")
        lblError.Text = String.Empty
        If CmoActlzo = 1 Then 'Sentencia Sql
            Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
            Dim conn2 As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
            If AUpdte.Contains("Where") = True Then
                miWhere = hfl_MWhere.Value
                AUpdte = Strings.Left(AUpdte, InStr(AUpdte, "Where") + 5)
                Dim cadena As String = AUpdte + " " + miWhere
                '                                   0               1           2                  3                   4 
                Dim cadena2 As String = "Select CAT_NOMBRE, CAT_MAXLONGITUD, TCP_CODIGO, CAT_ESCAMPORELACIONADO, CAT_MOSTRAR From TBCAMPOS_AUTOMATICOS Where OAU_CODIGO = @OAU" ' And CAT_MAXLONGITUD > -1"
                Dim reader2 As SqlDataReader = Nothing
                Dim cmd As New SqlCommand(cadena, conn)
                Dim cmd2 As New SqlCommand(cadena2, conn2)
                Try
                    cmd2.Parameters.Add("@OAU", SqlDbType.BigInt).Value = Request.QueryString("O").ToString
                    conn2.Open()
                    reader2 = cmd2.ExecuteReader()
                    If reader2.HasRows Then
                        While reader2.Read()
                            PnerPrmtros(cmd, reader2)
                        End While
                    End If
                    conn.Open()
                    cmd.ExecuteNonQuery()
                    lblOK.Text = "¡Se ha Actualizado con éxito el registro!"
                Catch ex As SqlException
                    lblError.Text = "Se ha generado el siguiente error en Procesar Update(SSQL): " & ex.Message
                Finally
                    If reader2 IsNot Nothing Then reader2.Close()
                    conn.Close()
                    conn2.Close()
                End Try
            Else
                lblError.Text = "La cadena Update no contiene la cláusula Where."
            End If
        Else                  'Procedimiento Almacenado
            Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
            Dim conn2 As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
            Dim cadena2 As String
            '                 0      1        2      3      4       5       6        7       8       9    
            cadena2 = "Select ES, NPRMTRO, TPOVLOR, VLOR, DType, CMaxLen, MLngtud, Mstrar, TCmpo, EsRlcndo From Vs_CrudParametros "
            cadena2 += "Where CDGO = @COA And TPOPRMTRO = 3 Order By ORDEN Asc;" '3 = Update
            Hfl_CdgoPrmter.Value = String.Empty
            Hfl_NmbreCdgoPrmter.Value = String.Empty
            Hfl_MsnjePrmter.Value = String.Empty
            Hfl_NmbreMsnjePrmter.Value = String.Empty
            Dim reader2 As SqlDataReader = Nothing
            Dim cmd As New SqlCommand(AUpdte, conn)
            cmd.CommandType = CommandType.StoredProcedure
            cmd.Parameters.Clear()
            Dim cmd2 As New SqlCommand(cadena2, conn2)
            Dim Cdgo As Int64
            Dim Mnsje As String = String.Empty
            Try
                cmd2.Parameters.Add("@COA", SqlDbType.BigInt).Value = Request.QueryString("O").ToString
                conn2.Open()
                reader2 = cmd2.ExecuteReader()
                If reader2.HasRows Then
                    While reader2.Read()
                        PonerParametros(cmd, reader2)
                    End While
                    Try
                        conn.Open()
                        cmd.ExecuteNonQuery()
                        If Hfl_CdgoPrmter.Value = "True" Then
                            Cdgo = cmd.Parameters(Hfl_NmbreCdgoPrmter.Value).Value
                        End If
                        If Hfl_MsnjePrmter.Value = "True" Then
                            Mnsje = cmd.Parameters(Hfl_NmbreMsnjePrmter.Value).Value
                        End If
                        If Hfl_CdgoPrmter.Value = "True" Then
                            Select Case True
                                Case Cdgo > 0 'Advertencia
                                    If Hfl_MsnjePrmter.Value = "True" Then
                                        lblOK.Text = Mnsje
                                    End If
                                Case Cdgo < 0 'Error
                                    If Hfl_MsnjePrmter.Value = "True" Then
                                        lblError.Text = Mnsje
                                    End If
                                Case Cdgo = 0
                                    If Hfl_MsnjePrmter.Value = "True" Then
                                        lblOK.Text = Mnsje
                                    End If
                            End Select
                        End If
                    Catch ex As SqlException
                        lblError.Text = ex.Message
                    Finally
                        conn.Close()
                    End Try
                End If
            Catch ex As SqlException
                lblError.Text = "Se ha generado el siguiente error en Procesar Update(SP): " & ex.Message
            Finally
                If reader2 IsNot Nothing Then reader2.Close()
                conn.Close()
                conn2.Close()
            End Try
        End If
    End Sub

    Private Sub PrcsarDlte(ByVal ADlte As String, ByVal CmoBrro As Integer)
        Dim lblOK As RadLabel
        lblOK = FindControlRecursive2(miDiv, "lblOK")
        lblOK.Text = String.Empty
        Dim lblError As RadLabel
        lblError = FindControlRecursive2(miDiv, "lblError")
        lblError.Text = String.Empty
        If CmoBrro = 1 Then 'Sentencia Sql
            Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
            If ADlte.Contains("Where") = True Then
                miWhere = hfl_MWhere.Value
                ADlte = Strings.Left(ADlte, InStr(ADlte, "Where") + 5)
                Dim cadena As String = ADlte + " " + miWhere
                Dim cmd As New SqlCommand(cadena, conn)
                Try
                    conn.Open()
                    cmd.ExecuteNonQuery()
                    lblOK.Text = "¡Se ha Eliminado con éxito el registro!"
                Catch ex As SqlException
                    lblError.Text = "Se ha generado el siguiente error en Procesar Delete(SSQL): " & ex.Message
                Finally
                    conn.Close()
                End Try
            Else
                lblError.Text = "La cadena Delete no contiene la cláusula Where."
            End If
        Else                  'Procedimiento Almacenado
            Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServicesC").ConnectionString)
            Dim conn2 As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
            Dim cadena2 As String
            '                 0      1        2      3      4       5       6        7       8       9
            cadena2 = "Select ES, NPRMTRO, TPOVLOR, VLOR, DType, CMaxLen, MLngtud, Mstrar, TCmpo, EsRlcndo From Vs_CrudParametros "
            cadena2 += "Where CDGO = @COA And TPOPRMTRO = 4 Order By ORDEN Asc;" '4 = Delete
            Hfl_CdgoPrmter.Value = String.Empty
            Hfl_NmbreCdgoPrmter.Value = String.Empty
            Hfl_MsnjePrmter.Value = String.Empty
            Hfl_NmbreMsnjePrmter.Value = String.Empty
            Dim reader2 As SqlDataReader = Nothing
            Dim cmd As New SqlCommand(ADlte, conn)
            cmd.CommandType = CommandType.StoredProcedure
            cmd.Parameters.Clear()
            Dim cmd2 As New SqlCommand(cadena2, conn2)
            Dim Cdgo As Int64
            Dim Mnsje As String = String.Empty
            Try
                cmd2.Parameters.Add("@COA", SqlDbType.BigInt).Value = Request.QueryString("O").ToString
                conn2.Open()
                reader2 = cmd2.ExecuteReader()
                If reader2.HasRows Then
                    While reader2.Read()
                        PonerParametros(cmd, reader2)
                    End While
                    Try
                        conn.Open()
                        cmd.ExecuteNonQuery()
                        If Hfl_CdgoPrmter.Value = "True" Then
                            Cdgo = cmd.Parameters(Hfl_NmbreCdgoPrmter.Value).Value
                        End If
                        If Hfl_MsnjePrmter.Value = "True" Then
                            Mnsje = cmd.Parameters(Hfl_NmbreMsnjePrmter.Value).Value
                        End If
                        If Hfl_CdgoPrmter.Value = "True" Then
                            Select Case True
                                Case Cdgo > 0 'Advertencia
                                    If Hfl_MsnjePrmter.Value = "True" Then
                                        lblOK.Text = Mnsje
                                    End If
                                Case Cdgo < 0 'Error
                                    If Hfl_MsnjePrmter.Value = "True" Then
                                        lblError.Text = Mnsje
                                    End If
                                Case Cdgo = 0
                                    If Hfl_MsnjePrmter.Value = "True" Then
                                        lblOK.Text = Mnsje
                                    End If
                            End Select
                        End If
                    Catch ex As SqlException
                        lblError.Text = ex.Message
                    Finally
                        conn.Close()
                    End Try
                End If
            Catch ex As SqlException
                lblError.Text = "Se ha generado el siguiente error en Procesar Delete(SP): " & ex.Message
            Finally
                If reader2 IsNot Nothing Then reader2.Close()
                conn.Close()
                conn2.Close()
            End Try
        End If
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

    Private Function PoneInfoBsca() As Boolean
        PoneInfoBsca = True
        Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("SqlServices").ConnectionString)
        Dim cadena As String
        Dim reader As SqlDataReader = Nothing
        cadena = "Select CTbla, NTbla, CCntrol, NCntrol, Ttlo, CDvdo, TGrpos, RcbeSlccion, CmpoRcbe, ASlect, CASlect, NASlect, AInsert, CAInsert, NAInsert, AUpdate, CAUpdte, NAUpdte, "
        cadena += "ADlte, CADlte, NADlte, EnviaSlccion, CmpoEnvia, CSkin, NSkin From Vs_Opcnes Where COpcnes = @OP;"
        Dim cmd As New SqlCommand(cadena, conn)
        cmd.Parameters.Add("@OP", SqlDbType.BigInt).Value = Request.QueryString("O").ToString
        Dim Pos As Integer
        Try
            conn.Open()
            reader = cmd.ExecuteReader()
            If reader.HasRows Then
                Pos = 0
                While reader.Read()
                    HflVrbles(0) = reader.GetValue(0) 'CTbla
                    HflVrbles(1) = reader.GetValue(1) 'NTbla
                    HflVrbles(2) = reader.GetValue(2) 'CCntrol
                    HflVrbles(3) = reader.GetValue(3) 'NCntrol
                    HflVrbles(4) = reader.GetValue(4) 'Ttlo
                    HflVrbles(5) = reader.GetValue(5) 'CDvdo
                    HflVrbles(6) = reader.GetValue(6) 'TGrpos
                    HflVrbles(7) = reader.GetValue(7) 'RcbeSlccion
                    If Not IsDBNull(reader.GetValue(8)) Then
                        HflVrbles(8) = reader.GetValue(8) 'CmpoRcbe
                    Else
                        HflVrbles(8) = String.Empty 'CmpoRcbe
                    End If
                    HflVrbles(9) = reader.GetValue(9) 'ASlect
                    HflVrbles(10) = reader.GetValue(10) 'CASlect
                    HflVrbles(11) = reader.GetValue(11) 'NASlect
                    HflVrbles(12) = reader.GetValue(12) 'AInsert
                    HflVrbles(13) = reader.GetValue(13) 'CAInsert
                    HflVrbles(14) = reader.GetValue(14) 'NAInsert
                    HflVrbles(15) = reader.GetValue(15) 'AUpdate
                    HflVrbles(16) = reader.GetValue(16) 'CAUpdte
                    HflVrbles(17) = reader.GetValue(17) 'NAUpdte
                    HflVrbles(18) = reader.GetValue(18) 'ADlte
                    HflVrbles(19) = reader.GetValue(19) 'CADlte
                    HflVrbles(20) = reader.GetValue(20) 'NADlte
                    HflVrbles(21) = reader.GetValue(21) 'EnviaSlccion
                    If Not IsDBNull(reader.GetValue(22)) Then
                        HflVrbles(22) = reader.GetValue(22) 'CmpoEnvia
                    Else
                        HflVrbles(22) = String.Empty 'CmpoEnvia
                    End If
                    HflVrbles(23) = reader.GetValue(23) 'CSkin
                    HflVrbles(24) = reader.GetValue(24) 'NSkin
                    Pos += 1
                End While
            End If
        Catch e As SqlException
            PoneInfoBsca = False
        Finally
            If reader IsNot Nothing Then reader.Close()
            conn.Close()
        End Try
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

    Private Function RtrnaCdnaCmpos(ByVal CdnaIncial As String, ByVal CSprdor As String, Optional ByVal Antpner As String = "") As String
        RtrnaCdnaCmpos = String.Empty
        Dim CmposArray() As String = Split(CdnaIncial, CSprdor)
        Dim i As Integer
        For i = 0 To CmposArray.Length - 1
            RtrnaCdnaCmpos += "Isnull(Convert(Varchar(Max), " + Antpner + CmposArray(i) + "), '') + ' ' + "
        Next
        RtrnaCdnaCmpos = RtrnaCdnaCmpos.Remove(RtrnaCdnaCmpos.Length - 9, 9)
    End Function

    Private Sub frmVzorCrud_Load(sender As Object, e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            If Request.QueryString("C").ToString = "U" Or Request.QueryString("C").ToString = "E" Then
                PnerInfoRgstro()
            End If
        End If
    End Sub
End Class