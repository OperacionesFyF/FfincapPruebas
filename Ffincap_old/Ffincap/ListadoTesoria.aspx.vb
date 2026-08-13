Imports System.Data.SqlClient
Imports System.Globalization
Imports ClosedXML.Excel
Public Class ListadoTesoria
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim azureFile As New AzureFile
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            AddHandler rptPendientes.ItemDataBound, AddressOf rptPendientes_ItemDataBound

            If Not IsPostBack Then
                CargarEPS()
                CargarARL()
                CargarNI()
                CargarFiltroNit()
                CargarComprobante()
                CargarComprobantesPendientes()
            End If
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Validaciones"

    Private Property NitFiltro As String
        Get
            Return If(ViewState("NitFiltro") IsNot Nothing,
              ViewState("NitFiltro").ToString(), "")
        End Get
        Set(value As String)
            ViewState("NitFiltro") = value
        End Set
    End Property

    Protected Sub btnFiltrarNit_Click(sender As Object, e As EventArgs)
        NitFiltro = ddlFiltroNit.SelectedValue.Trim()
        PaginaActual = 0
        BindPagina()
    End Sub

    Protected Sub btnLimpiarFiltro_Click(sender As Object, e As EventArgs)
        NitFiltro = ""
        ddlFiltroNit.SelectedIndex = 0
        PaginaActual = 0
        BindPagina()
    End Sub
    Private Sub BindPagina()
        Dim lista = ListaCompleta

        If Not String.IsNullOrEmpty(NitFiltro) Then
            lista = lista.Where(Function(x) x.Nit = NitFiltro).ToList()
        End If

        Dim total As Integer = lista.Count
        Dim paginas As Integer = Math.Max(1, CInt(Math.Ceiling(total / PAGE_SIZE)))
        Dim pagActual As Integer = Math.Min(PaginaActual, paginas - 1)

        If total > 0 Then
            Dim pagina = lista.Skip(pagActual * PAGE_SIZE).Take(PAGE_SIZE).ToList()
            _nitAnterior = ""
            rptPendientes.DataSource = pagina
            rptPendientes.DataBind()
        Else
            rptPendientes.DataSource = Nothing
            rptPendientes.DataBind()
        End If

        Dim desde As Integer = If(total = 0, 0, pagActual * PAGE_SIZE + 1)
        Dim hasta As Integer = Math.Min((pagActual + 1) * PAGE_SIZE, total)
        lblInfoPagina.InnerText = $"Mostrando {desde}–{hasta} de {total} comprobantes  |  Página {pagActual + 1} de {paginas}"
        btnPrimera.Enabled = pagActual > 0
        btnAnterior.Enabled = pagActual > 0
        btnSiguiente.Enabled = pagActual < paginas - 1
        btnUltima.Enabled = pagActual < paginas - 1
    End Sub
    Private Function ValidarCamposObligatorios() As Boolean
        If String.IsNullOrEmpty(ddlEPS.SelectedValue) OrElse ddlEPS.SelectedValue = "" Then
            reportarError("Debe seleccionar una EPS")
            Return False
        End If
        If String.IsNullOrEmpty(ddlEMPRESA.SelectedValue) OrElse ddlEMPRESA.SelectedValue = "" Then
            reportarError("Debe seleccionar una EMPRESA")
            Return False
        End If
        If String.IsNullOrEmpty(txtFechaPago.Text.Trim()) Then
            reportarError("Debe ingresar la Fecha de Pago")
            Return False
        End If
        Dim fechaPago As DateTime
        If Not DateTime.TryParse(txtFechaPago.Text, fechaPago) Then
            reportarError("La Fecha de Pago no es válida")
            Return False
        End If
        If String.IsNullOrEmpty(txtValor.Text) Then
            reportarError("Debe ingresar el Valor Pagado")
            Return False
        End If
        Dim valor As Decimal
        If Not Decimal.TryParse(txtValor.Text, valor) Then
            reportarError("El Valor Pagado debe ser un número válido")
            Return False
        End If
        If valor <= 0 Then
            reportarError("El Valor Pagado debe ser mayor a cero")
            Return False
        End If
        If String.IsNullOrEmpty(ddlRecibocaja.SelectedValue) OrElse ddlRecibocaja.SelectedValue = "" Then
            reportarError("Debe seleccionar un Recibo de Caja")
            Return False
        End If
        Return True
    End Function
#End Region
#Region "Funciones usuario"
    Private Function ParseFechaSeguro(cell As IXLCell) As DateTime?
        Try
            If cell.IsEmpty() Then Return Nothing
            If cell.DataType = XLDataType.DateTime Then
                Return cell.GetDateTime().Date
            End If
            If cell.DataType = XLDataType.Number Then
                Return DateTime.FromOADate(cell.GetDouble()).Date
            End If
            Dim valor As String = cell.GetString().Trim()
            If String.IsNullOrWhiteSpace(valor) Then Return Nothing
            Dim fecha As DateTime
            If DateTime.TryParse(valor, New Globalization.CultureInfo("es-CO"), Globalization.DateTimeStyles.None, fecha) Then
                If fecha.Year = 1900 Then Return Nothing
                Return fecha.Date
            End If
            Return Nothing
        Catch
            Return Nothing
        End Try
    End Function
    Private Sub CargarARL()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT UPPER(NOMBRE_ARL) AS NOMBRE_ARL FROM ARLS ORDER BY NOMBRE_ARL"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlARL.DataSource = reader
                ddlARL.DataTextField = "NOMBRE_ARL"
                ddlARL.DataValueField = "NOMBRE_ARL"
                ddlARL.DataBind()
                reader.Close()
            End Using
            ddlARL.Items.Insert(0, New ListItem("ARL", ""))
        Catch ex As Exception
            reportarError("Error al cargar EPS: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarEPS()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT UPPER(NOMBRE_EPS) AS NOMBRE_EPS FROM EPSS ORDER BY NOMBRE_EPS"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEPS.DataSource = reader
                ddlEPS.DataTextField = "NOMBRE_EPS"
                ddlEPS.DataValueField = "NOMBRE_EPS"
                ddlEPS.DataBind()
                reader.Close()
            End Using
            ddlEPS.Items.Insert(0, New ListItem("EPS", ""))
        Catch ex As Exception
            reportarError("Error al cargar ARL: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarNI()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT EMPRESA FROM EMPRESAS ORDER BY EMPRESA"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEMPRESA.DataSource = reader
                ddlEMPRESA.DataTextField = "EMPRESA"
                ddlEMPRESA.DataValueField = "EMPRESA"
                ddlEMPRESA.DataBind()
                reader.Close()
            End Using
            ddlEMPRESA.Items.Insert(0, New ListItem("Empresa", ""))
        Catch ex As Exception
            reportarError("Error al cargar Empresas: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarValores()
        Try
            If String.IsNullOrEmpty(ddlEPS.SelectedValue) OrElse ddlEPS.SelectedValue = "" OrElse String.IsNullOrEmpty(ddlARL.SelectedValue) OrElse ddlARL.SelectedValue = "" Then
                Return
            End If
            If String.IsNullOrEmpty(ddlEMPRESA.SelectedValue) OrElse ddlEMPRESA.SelectedValue = "" Then
                Return
            End If
            Using con As New SqlConnection(connectionString)
                con.Open()
                Dim sqlNit As String = "SELECT NIT FROM EMPRESAS WHERE EMPRESA = @Empresa"
                Dim cmdNit As New SqlCommand(sqlNit, con)
                cmdNit.Parameters.AddWithValue("@Empresa", ddlEMPRESA.SelectedValue)
                Dim nit As Object = cmdNit.ExecuteScalar()
                If nit Is Nothing Then Return
                Dim nitsEspeciales As String() = {"8600023043", "860002554", "900279810", "860015536"}
                Dim usarDropDown As Boolean = nitsEspeciales.Contains(nit.ToString().Trim())
                txtValor.Visible = Not usarDropDown
                ddlValor.Visible = usarDropDown
                If Not usarDropDown Then Return
                Dim entidad As String
                If Not String.IsNullOrEmpty(ddlARL.SelectedValue) Then
                    entidad = ObtenerNombreARLParaBusqueda(ddlARL.SelectedValue)
                Else
                    entidad = ddlEPS.SelectedValue.Trim().ToUpper()
                End If
                Dim fechaPago As DateTime
                Dim hayFecha As Boolean = False
                If Not String.IsNullOrEmpty(txtFechaPago.Text.Trim()) Then
                    If DateTime.TryParse(txtFechaPago.Text, fechaPago) Then
                        hayFecha = True
                    End If
                End If
                Dim sql As String
                If nit = "860015536" And hayFecha Then
                    sql = "SELECT DISTINCT C.VALOR_PAGADO AS TOTAL_HISPAGOS " &
                      "FROM CAJA C " &
                      "WHERE C.NIT = '860015536' " &
                      "AND C.NOMBRE_ENTIDAD LIKE '%' + @Entidad + '%' " &
                      "AND C.FECHA_PAGO = @FechaPago " &
                      "AND NOT EXISTS (SELECT 1 FROM HISPAGOS H WHERE H.NUMCOMPAG = C.RECIBO_CAJA AND H.FECPAG = @FechaPago) " &
                      "AND EXISTS (SELECT 1 FROM RADICACIONES R WHERE R.NIT = C.NIT AND R.ESTADO_INCAPACIDAD = '14') " &
                      "ORDER BY C.VALOR_PAGADO"
                ElseIf nit = "860015536" Then
                    sql = "SELECT DISTINCT C.VALOR_PAGADO AS TOTAL_HISPAGOS " &
                      "FROM CAJA C " &
                      "WHERE C.NIT = '860015536' " &
                      "AND C.NOMBRE_ENTIDAD LIKE '%' + @Entidad + '%' " &
                      "AND NOT EXISTS (SELECT 1 FROM HISPAGOS H WHERE H.NUMCOMPAG = C.RECIBO_CAJA) " &
                      "AND EXISTS (SELECT 1 FROM RADICACIONES R WHERE R.NIT = C.NIT AND R.ESTADO_INCAPACIDAD = '14') " &
                      "ORDER BY C.VALOR_PAGADO"
                ElseIf hayFecha Then
                    sql = "SELECT DISTINCT ISNULL(SUM(CAST(RT.VALAPR AS DECIMAL(18,2))), 0) AS TOTAL_HISPAGOS " &
                      "FROM HISPAGOS RT " &
                      "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                      "WHERE R.NIT = @Nit " &
                      "AND R.ESTADO_INCAPACIDAD = '14' " &
                      "AND RT.OBSERV LIKE '%' + @Entidad + '%' " &
                      "AND ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago)) <= 1 " &
                      "GROUP BY RT.NUMCOMPAG " &
                      "ORDER BY TOTAL_HISPAGOS"
                Else
                    sql = "SELECT DISTINCT ISNULL(SUM(CAST(RT.VALAPR AS DECIMAL(18,2))), 0) AS TOTAL_HISPAGOS " &
                        "FROM HISPAGOS RT " &
                        "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                        "WHERE R.NIT = @Nit " &
                        "AND R.ESTADO_INCAPACIDAD = '14' " &
                        "AND RT.OBSERV LIKE '%' + @Entidad + '%' " &
                        "GROUP BY RT.NUMCOMPAG " &
                        "ORDER BY TOTAL_HISPAGOS"
                End If
                Dim cmd As New SqlCommand(sql, con)
                cmd.Parameters.AddWithValue("@Nit", nit)
                cmd.Parameters.AddWithValue("@Entidad", entidad)
                If hayFecha Then
                    cmd.Parameters.AddWithValue("@FechaPago", fechaPago)
                End If
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlValor.Items.Clear()
                ddlValor.DataSource = reader
                ddlValor.DataTextField = "TOTAL_HISPAGOS"
                ddlValor.DataValueField = "TOTAL_HISPAGOS"
                ddlValor.DataBind()
                reader.Close()
                If ddlValor.Items.Count = 0 Then
                    ddlValor.Items.Insert(0, New ListItem("No hay valores disponibles", ""))
                Else
                    ddlValor.Items.Insert(0, New ListItem("-- Seleccione un valor --", ""))
                End If
            End Using
        Catch ex As Exception
            reportarError("Error al cargar valores: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarFiltroNit()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT EMPRESA, NIT FROM EMPRESAS ORDER BY EMPRESA ASC"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlFiltroNit.DataSource = reader
                ddlFiltroNit.DataTextField = "EMPRESA"
                ddlFiltroNit.DataValueField = "NIT"
                ddlFiltroNit.DataBind()
                reader.Close()
            End Using
            ddlFiltroNit.Items.Insert(0, New ListItem("-- Todos --", ""))
        Catch ex As Exception
            reportarError("Error al cargar filtro empresa: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarComprobante()
        Try
            If String.IsNullOrEmpty(ddlEPS.SelectedValue) AndAlso String.IsNullOrEmpty(ddlARL.SelectedValue) Then
                ddlRecibocaja.Items.Clear()
                ddlRecibocaja.Items.Insert(0, New ListItem("Seleccione una EPS o ARL primero", ""))
                Return
            End If
            If String.IsNullOrEmpty(ddlEMPRESA.SelectedValue) OrElse ddlEMPRESA.SelectedValue = "" Then
                ddlRecibocaja.Items.Clear()
                ddlRecibocaja.Items.Insert(0, New ListItem("Seleccione Empresa y EPS primero", ""))
                Return
            End If
            Using con As New SqlConnection(connectionString)
                con.Open()
                Dim sqlNit As String = "SELECT NIT FROM EMPRESAS WHERE EMPRESA = @Empresa"
                Dim cmdNit As New SqlCommand(sqlNit, con)
                cmdNit.Parameters.AddWithValue("@Empresa", ddlEMPRESA.SelectedValue)
                Dim nit As Object = cmdNit.ExecuteScalar()
                If nit Is Nothing Then
                    ddlRecibocaja.Items.Clear()
                    ddlRecibocaja.Items.Insert(0, New ListItem("NIT no encontrado", ""))
                    Return
                End If
                Dim entidad As String
                If Not String.IsNullOrEmpty(ddlARL.SelectedValue) Then
                    entidad = ObtenerNombreARLParaBusqueda(ddlARL.SelectedValue)
                Else
                    entidad = ddlEPS.SelectedValue.Trim().ToUpper()
                End If
                Dim fechaPago As DateTime
                Dim hayFecha As Boolean = False
                If Not String.IsNullOrEmpty(txtFechaPago.Text.Trim()) Then
                    If DateTime.TryParse(txtFechaPago.Text, fechaPago) Then
                        hayFecha = True
                    End If
                End If
                Dim valorSeleccionado As Decimal
                Dim hayValor As Boolean = False
                Dim valorTexto As String = If(ddlValor.Visible, ddlValor.SelectedValue, txtValor.Text)
                If Not String.IsNullOrEmpty(valorTexto) AndAlso valorTexto <> "" Then
                    If Decimal.TryParse(valorTexto, valorSeleccionado) Then
                        hayValor = True
                    End If
                End If
                Dim sql As String
                If nit = "860015536" And hayFecha And hayValor Then
                    sql = "SELECT DISTINCT C.RECIBO_CAJA AS NUMCOMPAG " &
                      "FROM CAJA C " &
                      "WHERE C.NIT = '860015536' " &
                      "AND C.NOMBRE_ENTIDAD LIKE '%' + @Entidad + '%' " &
                      "AND C.FECHA_PAGO = @FechaPago " &
                      "AND C.VALOR_PAGADO = @ValorSeleccionado " &
                      "AND NOT EXISTS (SELECT 1 FROM HISPAGOS H WHERE H.NUMCOMPAG = C.RECIBO_CAJA AND H.FECPAG = @FechaPago) " &
                      "AND EXISTS (SELECT 1 FROM RADICACIONES R WHERE R.NIT = C.NIT AND R.ESTADO_INCAPACIDAD = '14') "
                ElseIf nit = "860015536" And hayFecha Then
                    sql = "SELECT DISTINCT C.RECIBO_CAJA AS NUMCOMPAG " &
                      "FROM CAJA C " &
                      "WHERE C.NIT = '860015536' " &
                      "AND C.NOMBRE_ENTIDAD LIKE '%' + @Entidad + '%' " &
                      "AND C.FECHA_PAGO = @FechaPago " &
                      "AND NOT EXISTS (SELECT 1 FROM HISPAGOS H WHERE H.NUMCOMPAG = C.RECIBO_CAJA AND H.FECPAG = @FechaPago) " &
                      "AND EXISTS (SELECT 1 FROM RADICACIONES R WHERE R.NIT = C.NIT AND R.ESTADO_INCAPACIDAD = '14') "
                ElseIf nit = "860015536" And hayValor Then
                    sql = "SELECT DISTINCT C.RECIBO_CAJA AS NUMCOMPAG " &
                      "FROM CAJA C " &
                      "WHERE C.NIT = '860015536' " &
                      "AND C.NOMBRE_ENTIDAD LIKE '%' + @Entidad + '%' " &
                      "AND C.VALOR_PAGADO = @ValorSeleccionado " &
                      "AND NOT EXISTS (SELECT 1 FROM HISPAGOS H WHERE H.NUMCOMPAG = C.RECIBO_CAJA) " &
                      "AND EXISTS (SELECT 1 FROM RADICACIONES R WHERE R.NIT = C.NIT AND R.ESTADO_INCAPACIDAD = '14') "
                ElseIf nit = "860015536" Then
                    sql = "SELECT DISTINCT C.RECIBO_CAJA AS NUMCOMPAG " &
                      "FROM CAJA C " &
                      "WHERE C.NIT = '860015536' " &
                      "AND C.NOMBRE_ENTIDAD LIKE '%' + @Entidad + '%' " &
                      "AND NOT EXISTS (SELECT 1 FROM HISPAGOS H WHERE H.NUMCOMPAG = C.RECIBO_CAJA) " &
                      "AND EXISTS (SELECT 1 FROM RADICACIONES R WHERE R.NIT = C.NIT AND R.ESTADO_INCAPACIDAD = '14') "
                ElseIf hayFecha AndAlso hayValor Then
                    sql = "SELECT TOP 1 RT.NUMCOMPAG, " &
                    "MIN(ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago))) AS DiferenciaMinima, " &
                    "SUM(RT.VALAPR) AS TotalVALAPR " &
                    "FROM HISPAGOS RT " &
                    "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                    "WHERE R.NIT = @Nit " &
                    "AND R.ESTADO_INCAPACIDAD = '14' " &
                    "AND RT.OBSERV LIKE '%' + @Entidad + '%' " &
                    "AND ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago)) <= 3 " &
                    "GROUP BY RT.NUMCOMPAG " &
                    "ORDER BY ABS(SUM(RT.VALAPR) - @ValorSeleccionado) ASC, DiferenciaMinima ASC, RT.NUMCOMPAG"
                ElseIf hayFecha Then
                    sql = "SELECT DISTINCT RT.NUMCOMPAG, " &
                  "MIN(ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago))) AS DiferenciaMinima " &
                  "FROM HISPAGOS RT " &
                  "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                  "WHERE R.NIT = @Nit " &
                  "AND R.ESTADO_INCAPACIDAD = '14' " &
                  "AND RT.OBSERV LIKE '%' + @Entidad + '%' " &
                  "AND ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago)) <= 3 " &
                  "GROUP BY RT.NUMCOMPAG " &
                  "ORDER BY DiferenciaMinima ASC, RT.NUMCOMPAG"
                ElseIf hayValor Then
                    sql = "SELECT TOP 1 RT.NUMCOMPAG, SUM(RT.VALAPR) AS TotalVALAPR " &
                     "FROM HISPAGOS RT " &
                     "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                     "WHERE R.NIT = @Nit " &
                     "AND R.ESTADO_INCAPACIDAD = '14' " &
                     "AND RT.OBSERV LIKE '%' + @Entidad + '%' " &
                     "GROUP BY RT.NUMCOMPAG " &
                     "ORDER BY ABS(SUM(RT.VALAPR) - @ValorSeleccionado) ASC, RT.NUMCOMPAG"
                Else
                    sql = "SELECT DISTINCT RT.NUMCOMPAG " &
                  "FROM HISPAGOS RT " &
                  "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                  "WHERE R.NIT = @Nit " &
                  "AND R.ESTADO_INCAPACIDAD = '14' " &
                  "AND RT.OBSERV LIKE '%' + @Entidad + '%' " &
                  "ORDER BY RT.NUMCOMPAG"
                End If
                Dim cmd As New SqlCommand(sql, con)
                cmd.Parameters.AddWithValue("@Nit", nit)
                cmd.Parameters.AddWithValue("@Entidad", entidad)
                If hayFecha Then
                    cmd.Parameters.AddWithValue("@FechaPago", fechaPago)
                End If
                If hayValor Then
                    cmd.Parameters.AddWithValue("@ValorSeleccionado", valorSeleccionado)
                End If
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlRecibocaja.Items.Clear()
                ddlRecibocaja.DataSource = reader
                ddlRecibocaja.DataTextField = "NUMCOMPAG"
                ddlRecibocaja.DataValueField = "NUMCOMPAG"
                ddlRecibocaja.DataBind()
                reader.Close()
                If ddlRecibocaja.Items.Count = 0 Then
                    ddlRecibocaja.Items.Insert(0, New ListItem("No hay comprobantes con estos filtros", ""))
                Else
                    ddlRecibocaja.Items.Insert(0, New ListItem("-- Seleccione --", ""))
                End If
            End Using
        Catch ex As Exception
            reportarError("Error al cargar Comprobantes: " & ex.Message)
            ddlRecibocaja.Items.Clear()
            ddlRecibocaja.Items.Insert(0, New ListItem("Error al cargar", ""))
        End Try
    End Sub
    Private Function ObtenerNombreARLParaBusqueda(valorARL As String) As String
        Dim nombreARL As String = valorARL.Trim().ToUpper()

        Select Case True
            Case nombreARL.Contains("COLMENA")
                Return "ARL COLMENA"
            Case nombreARL.Contains("SURA ARL")
                Return "ARL SURA"
            Case nombreARL.Contains("POSITIVA")
                Return "ARL POSITIVA"
            Case nombreARL.Contains("LIBERTY")
                Return "ARL LIBERTY"
            Case nombreARL.Contains("BOLIVAR")
                Return "ARL BOLIVAR"
            Case nombreARL.Contains("AXXA") OrElse nombreARL.Contains("AXA")
                Return "ARL AXA"
            Case Else
                Return nombreARL
        End Select
    End Function
    Protected Sub ddlARL_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs) Handles ddlARL.SelectedIndexChanged
        CargarValores()
        CargarComprobante()
    End Sub
    Protected Sub ddlValor_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtValor.TextChanged
        CargarComprobante()
    End Sub
    Protected Sub txtFechaPago_TextChanged(ByVal sender As Object, ByVal e As EventArgs) Handles txtFechaPago.TextChanged
        CargarValores()
        CargarComprobante()
    End Sub
    Protected Sub ddlEMPRESA_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs) Handles ddlEMPRESA.SelectedIndexChanged
        CargarValores()
        CargarComprobante()
    End Sub
    Protected Sub ddlEPS_SelectedIndexChanged(ByVal sender As Object, ByVal e As EventArgs) Handles ddlEPS.SelectedIndexChanged
        CargarValores()
        CargarComprobante()
    End Sub
    Protected Sub btnGuardarCaja_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnGuardarCaja.Click
        Try
            GuardarCaja()
            CargarComprobantesPendientes()
        Catch ex As Exception
            reportarError("Error al guardar: " & ex.Message)
        End Try
    End Sub
    Private Sub GuardarCaja()
        Try
            Using con As New SqlConnection(connectionString)
                con.Open()

                Dim cmdNit As New SqlCommand("SELECT NIT FROM EMPRESAS WHERE EMPRESA = @Empresa", con)
                cmdNit.Parameters.AddWithValue("@Empresa", ddlEMPRESA.SelectedValue)
                Dim nit As Object = cmdNit.ExecuteScalar()
                If nit Is Nothing Then
                    reportarError("No se encontró el NIT de la empresa seleccionada")
                    Return
                End If

                Dim fechaPago As DateTime
                If Not DateTime.TryParse(txtFechaPago.Text.Trim(), fechaPago) Then
                    reportarError("La Fecha de Pago no es válida")
                    Return
                End If

                Dim valorPagado As Decimal
                Dim valorTexto As String = If(ddlValor.Visible, ddlValor.SelectedValue, txtValor.Text).Trim()
                If Not Decimal.TryParse(valorTexto, valorPagado) Then
                    reportarError("El Valor Pagado debe ser un número válido")
                    Return
                End If

                Dim entidad As String
                If Not String.IsNullOrEmpty(ddlARL.SelectedValue) Then
                    entidad = ObtenerNombreARLParaBusqueda(ddlARL.SelectedValue)
                Else
                    entidad = ddlEPS.SelectedValue.Trim().ToUpper()
                End If

                Dim reciboCaja As String = ddlRecibocaja.SelectedValue.Trim()
                If String.IsNullOrEmpty(reciboCaja) Then
                    reportarError("Debe seleccionar un Recibo de Caja")
                    Return
                End If

                If nit.ToString().Trim() = "860015536" Then
                    ActualizarNumCompagParaNit860015536(con, nit, entidad, reciboCaja, fechaPago, valorPagado)
                End If

                Dim idPerfil As Integer = 0
                Dim cmdPerfil As New SqlCommand("SELECT IDPERFIL FROM USUARIOS WHERE EMAIL = @Email", con)
                cmdPerfil.Parameters.AddWithValue("@Email", Session("Email").ToString())
                Dim objPerfil As Object = cmdPerfil.ExecuteScalar()
                If objPerfil IsNot Nothing Then idPerfil = Convert.ToInt32(objPerfil)

                Dim totalComprobante As Decimal = ObtenerSumaHispagos(con, reciboCaja, nit, entidad, Nothing)
                Dim totalYaProcesadas As Decimal = ObtenerSumaHispagos(con, reciboCaja, nit, entidad, New String() {"7", "11"})
                Dim totalEn14 As Decimal = ObtenerSumaHispagos(con, reciboCaja, nit, entidad, New String() {"14"})
                Dim diferencia As Decimal = valorPagado - totalComprobante

                ' ── Segundo pago parcial: ya había incapacidades en 7/11 y quedan en 14 ──
                Dim esSegundoPasoParcial As Boolean =
                totalYaProcesadas > 0 AndAlso totalEn14 > 0 AndAlso valorPagado = totalEn14

                If esSegundoPasoParcial Then
                    InsertarTesoreria(con, reciboCaja, nit, fechaPago, entidad, valorPagado)
                    ActualizarEstadosIncapacidadesFiltradas(con, reciboCaja, nit, entidad, True)
                    MostrarResultadosValidacion(reciboCaja, valorPagado, totalEn14, 0)
                    reportarExito($"Segundo pago procesado. {totalEn14:N2} actualizadas correctamente.")
                    Return
                End If

                ' ── Sin diferencia: flujo normal ──
                If diferencia = 0 Then
                    InsertarTesoreria(con, reciboCaja, nit, fechaPago, entidad, valorPagado)
                    ActualizarEstadosIncapacidades(con, reciboCaja, nit, entidad)
                    MostrarResultadosValidacion(reciboCaja, valorPagado, totalComprobante, 0)
                    Return
                End If

                ' ── Con diferencia: buscar combinación exacta con backtracking ──
                Dim listaEn14 As List(Of DetalleIncapacidad) = ObtenerDetalleEn14(con, reciboCaja, nit, entidad)
                Dim indicesExactos As New HashSet(Of Integer)
                Dim hayExacto As Boolean = BuscarSubsetSumExacto(listaEn14, valorPagado, indicesExactos)

                If Not hayExacto Then
                    For Each item In listaEn14
                        item.Pasa = False
                        item.NuevoEstado = "14"
                        item.Motivo = "No existe combinación de incapacidades que sume exactamente el valor digitado"
                    Next
                    Dim jsonNoComb As String = ConstruirJsonModal(reciboCaja, valorPagado, totalComprobante, diferencia, listaEn14)
                    hfJsonDetalle.Value = jsonNoComb
                    Dim scriptNoComb As String =
                    "abrirModal(" & jsonNoComb & ");" &
                    "document.getElementById('mdlAlertaNoCombinacion').style.display='block';" &
                    "document.getElementById('btnConfirmarModal').disabled=true;" &
                    "document.getElementById('btnConfirmarModal').style.opacity='0.4';" &
                    "document.getElementById('btnConfirmarModal').style.cursor='not-allowed';"
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalDif", scriptNoComb, True)
                    Return
                End If

                ' ── Marcar cuáles pasan y cuáles no ──
                For i As Integer = 0 To listaEn14.Count - 1
                    Dim item = listaEn14(i)
                    If indicesExactos.Contains(i) Then
                        item.Pasa = True
                        Dim variacion As Decimal = item.Valinc * 0.05D
                        item.NuevoEstado = If(item.Valapr >= (item.Valinc - variacion), "7", "11")
                        item.Motivo = $"Incluida en combinación exacta = {valorPagado:N2}"
                    Else
                        item.Pasa = False
                        item.NuevoEstado = "14"
                        item.Motivo = "No forma parte de la combinación exacta con el valor digitado"
                    End If
                Next

                If hfConfirmado.Value = "1" Then
                    hfConfirmado.Value = "0"

                    ' Solo insertar la suma de las que efectivamente pasan a 7 u 11
                    Dim valorQuePasa As Decimal = listaEn14.Where(Function(x) x.Pasa).Sum(Function(x) x.Valapr)
                    InsertarTesoreria(con, reciboCaja, nit, fechaPago, entidad, valorQuePasa)

                    For Each item In listaEn14
                        If item.Pasa Then
                            Dim sqlUpd As String =
                            "UPDATE RADICACIONES SET ESTADO_INCAPACIDAD=@Estado WHERE NO_RADICACION=@NoRad"
                            Dim cmdUpd As New SqlCommand(sqlUpd, con)
                            cmdUpd.Parameters.AddWithValue("@Estado", item.NuevoEstado)
                            cmdUpd.Parameters.AddWithValue("@NoRad", item.NoRad)
                            cmdUpd.ExecuteNonQuery()
                            InsertarLog("INFO",
                            $"[PERFIL1] Estado 14→{item.NuevoEstado} para {item.NoRad} - Recibo: {reciboCaja}",
                            Session("usuario").ToString(), "GuardarCaja-PerfilAdmin", Nothing)
                        End If
                    Next

                    Dim cantActualizadas As Integer = listaEn14.Where(Function(x) x.Pasa).Count
                    Dim cantPendientes As Integer = listaEn14.Where(Function(x) Not x.Pasa).Count
                    reportarAdvertencia($"Guardado con diferencia confirmada. " &
                    $"Actualizadas: {cantActualizadas} | " &
                    $"Pendientes en 14: {cantPendientes} | " &
                    $"Diferencia: {Math.Abs(diferencia):N2}")
                Else
                    Dim json As String = ConstruirJsonModal(reciboCaja, valorPagado, totalComprobante, diferencia, listaEn14)
                    hfJsonDetalle.Value = json
                    Dim script As String = $"abrirModal({json});"
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalDif", script, True)
                End If

            End Using
        Catch ex As Exception
            reportarError("Error al guardar en TESORERIA: " & ex.Message)
        End Try
    End Sub
    Private Function BuscarSubsetSumExacto(lista As List(Of DetalleIncapacidad),
                                        target As Decimal,
                                        ByRef indices As HashSet(Of Integer)) As Boolean
        indices = New HashSet(Of Integer)
        Dim listaOrdenada As List(Of Tuple(Of Integer, Decimal)) =
        lista.Select(Function(x, i) New Tuple(Of Integer, Decimal)(i, x.Valapr)) _
             .OrderBy(Function(x) x.Item2) _
             .Take(50) _
             .ToList()
        Dim resultado As New HashSet(Of Integer)
        If BacktrackSubset(listaOrdenada, target, 0, 0D, resultado) Then
            indices = resultado
            Return True
        End If
        Return False
    End Function
    Private Function BacktrackSubset(lista As List(Of Tuple(Of Integer, Decimal)),
                                   target As Decimal,
                                   startIndex As Integer,
                                   acumulado As Decimal,
                                   ByRef seleccionados As HashSet(Of Integer)) As Boolean
        If acumulado = target Then Return True
        If acumulado > target OrElse startIndex >= lista.Count Then Return False
        For i As Integer = startIndex To lista.Count - 1
            Dim sumaRestante As Decimal = lista.Skip(i).Sum(Function(x) x.Item2)
            If acumulado + sumaRestante < target Then Return False
            seleccionados.Add(lista(i).Item1)
            If BacktrackSubset(lista, target, i + 1, acumulado + lista(i).Item2, seleccionados) Then
                Return True
            End If
            seleccionados.Remove(lista(i).Item1)
        Next
        Return False
    End Function

    Private Class DetalleIncapacidad
        Public Property NoRad As String
        Public Property Valapr As Decimal
        Public Property Valinc As Decimal
        Public Property Pasa As Boolean
        Public Property NuevoEstado As String
        Public Property Motivo As String
    End Class
    Private Function ObtenerSumaHispagos(con As SqlConnection, reciboCaja As String,
                                     nit As Object, entidad As String,
                                     estados As String()) As Decimal
        Dim filtro As String = ""
        If estados IsNot Nothing AndAlso estados.Length > 0 Then
            Dim lista As String = String.Join(",", estados.Select(Function(e) $"'{e}'"))
            filtro = $" AND R.ESTADO_INCAPACIDAD IN ({lista})"
        End If
        Dim sql As String =
        "SELECT ISNULL(SUM(CAST(RT.VALAPR AS DECIMAL(18,2))),0) " &
        "FROM HISPAGOS RT LEFT JOIN RADICACIONES R ON RT.NUMRAD=R.NUMRAD " &
        "WHERE RT.NUMCOMPAG=@RC AND R.NIT=@Nit " &
        "AND RT.OBSERV LIKE '%'+@Entidad+'%'" & filtro
        Dim cmd As New SqlCommand(sql, con)
        cmd.Parameters.AddWithValue("@RC", reciboCaja)
        cmd.Parameters.AddWithValue("@Nit", nit)
        cmd.Parameters.AddWithValue("@Entidad", entidad)
        Return Convert.ToDecimal(cmd.ExecuteScalar())
    End Function
    Private Function ObtenerDetalleEn14(con As SqlConnection, reciboCaja As String,
                                     nit As Object, entidad As String) As List(Of DetalleIncapacidad)
        Dim lista As New List(Of DetalleIncapacidad)
        Dim sql As String =
        "SELECT R.NO_RADICACION, CAST(RT.VALAPR AS DECIMAL(18,2)) AS VALAPR, R.VALINC " &
        "FROM HISPAGOS RT INNER JOIN RADICACIONES R ON RT.NUMRAD=R.NUMRAD " &
        "WHERE RT.NUMCOMPAG=@RC AND R.NIT=@Nit " &
        "AND R.ESTADO_INCAPACIDAD='14' " &
        "AND RT.OBSERV LIKE '%'+@Entidad+'%' " &
        "ORDER BY CAST(RT.VALAPR AS DECIMAL(18,2)) DESC"
        Dim cmd As New SqlCommand(sql, con)
        cmd.Parameters.AddWithValue("@RC", reciboCaja)
        cmd.Parameters.AddWithValue("@Nit", nit)
        cmd.Parameters.AddWithValue("@Entidad", entidad)
        Dim reader As SqlDataReader = cmd.ExecuteReader()
        While reader.Read()
            lista.Add(New DetalleIncapacidad With {
            .NoRad = If(IsDBNull(reader("NO_RADICACION")), "", reader("NO_RADICACION").ToString()),
            .Valapr = If(IsDBNull(reader("VALAPR")), 0D, Convert.ToDecimal(reader("VALAPR"))),
            .Valinc = If(IsDBNull(reader("VALINC")), 0D, Convert.ToDecimal(reader("VALINC")))
        })
        End While
        reader.Close()
        Return lista
    End Function
    Private Sub InsertarTesoreria(con As SqlConnection, reciboCaja As String,
                           nit As Object, fechaPago As DateTime,
                           entidad As String, valorPagado As Decimal)

        Dim sqlExiste As String =
        "SELECT COUNT(1) FROM TESORERIA " &
        "WHERE RECIBO_CAJA = @RC AND NIT = @Nit"
        Dim cmdExiste As New SqlCommand(sqlExiste, con)
        cmdExiste.Parameters.AddWithValue("@RC", reciboCaja)
        cmdExiste.Parameters.AddWithValue("@Nit", nit)
        Dim existe As Boolean = Convert.ToInt32(cmdExiste.ExecuteScalar()) > 0

        If existe Then
            Dim sqlUpdate As String =
            "UPDATE TESORERIA SET VALOR_PAGADO = VALOR_PAGADO + @VP " &
            "WHERE RECIBO_CAJA = @RC AND NIT = @Nit"
            Dim cmdUpdate As New SqlCommand(sqlUpdate, con)
            cmdUpdate.Parameters.AddWithValue("@VP", valorPagado)
            cmdUpdate.Parameters.AddWithValue("@RC", reciboCaja)
            cmdUpdate.Parameters.AddWithValue("@Nit", nit)
            cmdUpdate.ExecuteNonQuery()

            InsertarLog("INFO",
            $"[TESORERIA-UPDATE] Recibo {reciboCaja} / NIT {nit} sumado +{valorPagado:N2}",
            Session("usuario").ToString(), "InsertarTesoreria-Update", Nothing)
        Else
            Dim sqlInsert As String =
            "INSERT INTO TESORERIA (RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO) " &
            "VALUES (@RC, @Nit, @FP, @Ent, @VP)"
            Dim cmdInsert As New SqlCommand(sqlInsert, con)
            cmdInsert.Parameters.AddWithValue("@RC", reciboCaja)
            cmdInsert.Parameters.AddWithValue("@Nit", nit)
            cmdInsert.Parameters.AddWithValue("@FP", fechaPago)
            cmdInsert.Parameters.AddWithValue("@Ent", entidad)
            cmdInsert.Parameters.AddWithValue("@VP", valorPagado)
            cmdInsert.ExecuteNonQuery()

            InsertarLog("INFO",
            $"[TESORERIA-INSERT] Recibo {reciboCaja} / NIT {nit} valor {valorPagado:N2}",
            Session("usuario").ToString(), "InsertarTesoreria-Insert", Nothing)
        End If
    End Sub
    Private Function ConstruirJsonModal(reciboCaja As String, valorDigitado As Decimal,
                                     totalComprobante As Decimal, diferencia As Decimal,
                                     detalle As List(Of DetalleIncapacidad)) As String
        Dim sb As New System.Text.StringBuilder()
        sb.Append("{")
        sb.Append($"""recibo"":""{reciboCaja}"",")
        sb.Append($"""valorDigitado"":{valorDigitado.ToString("F2", System.Globalization.CultureInfo.InvariantCulture)},")
        sb.Append($"""totalComprobante"":{totalComprobante.ToString("F2", System.Globalization.CultureInfo.InvariantCulture)},")
        sb.Append($"""diferencia"":{diferencia.ToString("F2", System.Globalization.CultureInfo.InvariantCulture)},")
        sb.Append("""detalle"":[")
        For i As Integer = 0 To detalle.Count - 1
            Dim d As DetalleIncapacidad = detalle(i)
            If i > 0 Then sb.Append(",")
            sb.Append("{")
            sb.Append($"""noRad"":""{d.NoRad}"",")
            sb.Append($"""valapr"":{d.Valapr.ToString("F2", System.Globalization.CultureInfo.InvariantCulture)},")
            sb.Append($"""valinc"":{d.Valinc.ToString("F2", System.Globalization.CultureInfo.InvariantCulture)},")
            sb.Append($"""pasa"":{If(d.Pasa, "true", "false")},")
            sb.Append($"""nuevoEstado"":""{d.NuevoEstado}"",")
            sb.Append($"""motivo"":""{d.Motivo.Replace("""", "'")}""")
            sb.Append("}")
        Next
        sb.Append("]}")
        Return sb.ToString()
    End Function
    Private Sub ActualizarEstadosIncapacidadesFiltradas(con As SqlConnection, reciboCaja As String,
                                             nit As Object, entidad As String,
                                             soloEstado14 As Boolean)
        Try
            Dim sqlSelect As String =
        "SELECT RT.NUMRAD, R.NO_RADICACION, RT.VALAPR, R.VALINC, R.NUMERO_IDENTIFICACION " &
        "FROM HISPAGOS RT " &
        "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
        "WHERE RT.NUMCOMPAG = @ReciboCaja " &
        "AND R.NIT = @Nit " &
        "AND R.ESTADO_INCAPACIDAD = '14' " &
        "AND RT.OBSERV LIKE '%' + @Entidad + '%'"

            Dim cmdSelect As New SqlCommand(sqlSelect, con)
            cmdSelect.Parameters.AddWithValue("@ReciboCaja", reciboCaja)
            cmdSelect.Parameters.AddWithValue("@Nit", nit)
            cmdSelect.Parameters.AddWithValue("@Entidad", entidad)

            ' Item1 = NUMRAD, Item2 = NO_RADICACION, Item3 = nuevoEstado, Item4 = NUMERO_IDENTIFICACION
            Dim incapacidadesActualizar As New List(Of Tuple(Of String, String, String, String))

            Dim reader As SqlDataReader = cmdSelect.ExecuteReader()
            While reader.Read()
                Dim numrad As String = If(IsDBNull(reader("NUMRAD")), "", reader("NUMRAD").ToString())
                Dim numIncap As String = If(IsDBNull(reader("NO_RADICACION")), "", reader("NO_RADICACION").ToString())
                Dim NumI As String = If(IsDBNull(reader("NUMERO_IDENTIFICACION")), "", reader("NUMERO_IDENTIFICACION").ToString())
                Dim valapr As Decimal = If(IsDBNull(reader("VALAPR")), 0D, Convert.ToDecimal(reader("VALAPR")))
                Dim valinc As Decimal = If(IsDBNull(reader("VALINC")), 0D, Convert.ToDecimal(reader("VALINC")))
                Dim variacion As Decimal = valinc * 0.05D
                Dim nuevoEstado As String = If(valapr >= (valinc - variacion), "7", "11")
                incapacidadesActualizar.Add(New Tuple(Of String, String, String, String)(numrad, numIncap, nuevoEstado, NumI))
            End While
            reader.Close()

            For Each item In incapacidadesActualizar
                If TieneOtrosPagosPendientes(con, item.Item1, reciboCaja, nit) Then
                    InsertarLog("INFO",
                $"[2DO-PAGO] NUMRAD {item.Item1} (NO_RAD {item.Item2}) conserva estado 14: tiene pagos pendientes - Recibo: {reciboCaja}",
                Session("usuario").ToString(), "ActualizarEstados-SegundoPago", Nothing)
                    Continue For
                End If

                Dim sqlUpdate As String =
            "UPDATE RADICACIONES SET ESTADO_INCAPACIDAD = @NuevoEstado " &
            "WHERE NO_RADICACION = @NumIncap AND NUMERO_IDENTIFICACION = @NumI"

                Dim cmdUpdate As New SqlCommand(sqlUpdate, con)
                cmdUpdate.Parameters.AddWithValue("@NuevoEstado", item.Item3)
                cmdUpdate.Parameters.AddWithValue("@NumIncap", item.Item2)
                cmdUpdate.Parameters.AddWithValue("@NumI", item.Item4)
                cmdUpdate.ExecuteNonQuery()

                InsertarLog("INFO",
            $"[2DO-PAGO] Estado 14→{item.Item3} para NO_RADICACION {item.Item2} - Recibo: {reciboCaja}",
            Session("usuario").ToString(), "ActualizarEstados-SegundoPago", Nothing)
            Next

        Catch ex As Exception
            reportarError("Error al actualizar estados filtradas: " & ex.Message)
        End Try
    End Sub
    Private Sub ActualizarNumCompagParaNit860015536(con As SqlConnection, nit As Object, entidad As String,
                                             reciboCaja As String, fechaPago As DateTime, valorPagado As Decimal)
        Try
            Dim sqlCandidatos As String =
        "SELECT RT.NUMRAD, R.NO_RADICACION, CAST(RT.VALAPR AS DECIMAL(18,2)) AS VALAPR, RT.FECPAG " &
        "FROM HISPAGOS RT " &
        "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
        "WHERE R.NIT = @Nit " &
        "AND UPPER(RT.OBSERV) = UPPER(@Entidad) " &
        "AND R.ESTADO_INCAPACIDAD in ('14','7','11') " &
        "AND (RT.NUMCOMPAG IS NULL OR RT.NUMCOMPAG = '') " &
        "AND RT.FECPAG BETWEEN DATEADD(DAY, -10, @FechaPago) AND DATEADD(DAY, 10, @FechaPago) " &
        "ORDER BY ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago)) ASC, RT.FECPAG ASC"

            Dim cmdCand As New SqlCommand(sqlCandidatos, con)
            cmdCand.Parameters.AddWithValue("@Nit", nit)
            cmdCand.Parameters.AddWithValue("@Entidad", entidad)
            cmdCand.Parameters.AddWithValue("@FechaPago", fechaPago)

            Dim candidatos As New List(Of DetalleCandidatoHispago)
            Using reader As SqlDataReader = cmdCand.ExecuteReader()
                While reader.Read()
                    candidatos.Add(New DetalleCandidatoHispago With {
                .NumRad = reader("NUMRAD").ToString(),
                .NoRad = If(IsDBNull(reader("NO_RADICACION")), "", reader("NO_RADICACION").ToString()),
                .Valapr = Convert.ToDecimal(reader("VALAPR")),
                .Fecpag = Convert.ToDateTime(reader("FECPAG"))
            })
                End While
            End Using

            If candidatos.Count = 0 Then
                reportarAdvertencia($"No se encontraron registros pendientes en HISPAGOS para {entidad} (NIT {nit}) en el rango ±10 días de {fechaPago:dd/MM/yyyy}")
                Return
            End If

            Dim gruposPorFecha = candidatos.
            Select(Function(c, i) New With {.Cand = c, .IndiceOriginal = i}).
            GroupBy(Function(x) x.Cand.Fecpag.Date).
            OrderBy(Function(g) Math.Abs((g.Key - fechaPago.Date).Days))

            Dim indicesEncontrados As HashSet(Of Integer) = Nothing
            Dim listaGrupoUsado As List(Of DetalleCandidatoHispago) = Nothing
            Dim fechaGrupoUsado As DateTime? = Nothing

            For Each grupo In gruposPorFecha
                Dim listaGrupo As List(Of DetalleCandidatoHispago) = grupo.Select(Function(x) x.Cand).ToList()
                Dim indicesGrupo As New HashSet(Of Integer)
                If BuscarSubsetSumExactoNit860015536(listaGrupo, valorPagado, indicesGrupo) Then
                    indicesEncontrados = indicesGrupo
                    listaGrupoUsado = listaGrupo
                    fechaGrupoUsado = grupo.Key
                    Exit For
                End If
            Next

            If indicesEncontrados Is Nothing Then
                reportarAdvertencia($"No se encontró ninguna combinación de registros en HISPAGOS con la misma FECPAG que sume exactamente ${valorPagado:N2} para {entidad} (NIT {nit}) en el rango ±10 días de {fechaPago:dd/MM/yyyy}")
                Return
            End If

            For Each i As Integer In indicesEncontrados
                AsignarReciboCajaANumrad(con, reciboCaja, listaGrupoUsado(i).NumRad, listaGrupoUsado(i).Valapr,
                                  nit, entidad, listaGrupoUsado(i).Fecpag)
            Next

            Dim cantidadAsignada As Integer = indicesEncontrados.Count
            InsertarLog("INFO",
        $"[NIT-860015536] Recibo {reciboCaja} asignado a {cantidadAsignada} registro(s) de HISPAGOS " &
        $"con FECPAG {fechaGrupoUsado.Value:dd/MM/yyyy} que suman exactamente ${valorPagado:N2} ({entidad}, fecha base {fechaPago:dd/MM/yyyy})",
        Session("usuario").ToString(), "ActualizarNumCompagParaNit860015536", Nothing)

        Catch ex As Exception
            reportarError("Error al actualizar NUMCOMPAG para NIT 860015536: " & ex.Message)
        End Try
    End Sub
    Private Class DetalleCandidatoHispago
        Public Property NumRad As String
        Public Property NoRad As String
        Public Property Valapr As Decimal
        Public Property Fecpag As DateTime
    End Class
    Private Function BuscarSubsetSumExactoNit860015536(lista As List(Of DetalleCandidatoHispago),
                                                     target As Decimal,
                                                     ByRef indices As HashSet(Of Integer)) As Boolean
        indices = New HashSet(Of Integer)

        Dim listaOrdenada As List(Of Tuple(Of Integer, Decimal)) =
        lista.Select(Function(x, i) New Tuple(Of Integer, Decimal)(i, x.Valapr)) _
             .OrderBy(Function(x) x.Item2) _
             .Take(100) _
             .ToList()

        Dim resultado As New HashSet(Of Integer)
        If BacktrackSubset(listaOrdenada, target, 0, 0D, resultado) Then
            indices = resultado
            Return True
        End If
        Return False
    End Function

    Private Sub AsignarReciboCajaANumrad(con As SqlConnection, reciboCaja As String, numrad As String,
                                     valorPagado As Decimal, nit As Object, entidad As String, fecha As Object)
        Dim sqlUpdateHispagos As String =
        "UPDATE HISPAGOS SET NUMCOMPAG = @ReciboCaja " &
        "WHERE NUMRAD = @NumRad AND (NUMCOMPAG IS NULL OR NUMCOMPAG = '')"
        Dim cmdH As New SqlCommand(sqlUpdateHispagos, con)
        cmdH.Parameters.AddWithValue("@ReciboCaja", reciboCaja)
        cmdH.Parameters.AddWithValue("@NumRad", numrad)
        cmdH.ExecuteNonQuery()
        Dim sqlUpdateRtaeps As String =
        "UPDATE RTAEPS SET NUMCOMPAG = @ReciboCaja " &
        "WHERE NUMRAD = @NumRad AND (NUMCOMPAG IS NULL OR NUMCOMPAG = '')"
        Dim cmdR As New SqlCommand(sqlUpdateRtaeps, con)
        cmdR.Parameters.AddWithValue("@ReciboCaja", reciboCaja)
        cmdR.Parameters.AddWithValue("@NumRad", numrad)
        cmdR.ExecuteNonQuery()
        InsertarLog("INFO",
        $"RECIBO_CAJA {reciboCaja} asignado a NUMRAD {numrad} (valor=${valorPagado:N2}, fecha={CDate(fecha):dd/MM/yyyy}) para NIT {nit} / {entidad}",
        Session("usuario").ToString(),
        "AsignarReciboCajaANumrad",
        Nothing)
    End Sub
    Private Sub ActualizarNumCompag(con As SqlConnection, nit As Object, entidad As String, numCompag As String, fechaPago As DateTime)
        Try
            Dim sqlUpdateHispagos As String = "UPDATE HISPAGOS " &
                                     "SET NUMCOMPAG = @NumCompag " &
                                     "FROM HISPAGOS RT " &
                                     "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                                     "WHERE R.NIT = @Nit " &
                                     "AND RT.OBSERV LIKE '%' + @Entidad + '%' " &
                                     "AND R.ESTADO_INCAPACIDAD = '14' " &
                                     "AND ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago)) <= 3 " &
                                     "AND (RT.NUMCOMPAG IS NULL OR RT.NUMCOMPAG = '')"
            Dim cmdHispagos As New SqlCommand(sqlUpdateHispagos, con)
            cmdHispagos.Parameters.AddWithValue("@NumCompag", numCompag)
            cmdHispagos.Parameters.AddWithValue("@Nit", nit)
            cmdHispagos.Parameters.AddWithValue("@Entidad", entidad)
            cmdHispagos.Parameters.AddWithValue("@FechaPago", fechaPago)
            Dim rowsAffectedHispagos As Integer = cmdHispagos.ExecuteNonQuery()
        Catch ex As Exception
            reportarError("Error al actualizar NUMCOMPAG: " & ex.Message)
        End Try
    End Sub
    Private Sub ValidarContraHispagos(con As SqlConnection, reciboCaja As String, nit As Object, entidad As String, valorPagadoTesoreria As Decimal)
        Try
            Dim sqlSuma As String = "SELECT ISNULL(SUM(CAST(RT.VALAPR AS DECIMAL(18,2))), 0) AS TOTAL_HISPAGOS " &
                           "FROM HISPAGOS RT " &
                           "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                           "WHERE RT.NUMCOMPAG = @ReciboCaja " &
                           "AND R.NIT = @Nit " &
                           "AND RT.OBSERV LIKE '%' + @Entidad + '%'"
            Dim cmdSuma As New SqlCommand(sqlSuma, con)
            cmdSuma.Parameters.AddWithValue("@ReciboCaja", reciboCaja)
            cmdSuma.Parameters.AddWithValue("@Nit", nit)
            cmdSuma.Parameters.AddWithValue("@Entidad", entidad)
            Dim totalHispagos As Decimal = Convert.ToDecimal(cmdSuma.ExecuteScalar())
            Dim diferencia As Decimal = valorPagadoTesoreria - totalHispagos
            If diferencia = 0 Then
                ActualizarEstadosIncapacidades(con, reciboCaja, nit, entidad)
            End If
            MostrarResultadosValidacion(reciboCaja, valorPagadoTesoreria, totalHispagos, diferencia)
        Catch ex As Exception
            reportarError("Error al validar contra HISPAGOS: " & ex.Message)
        End Try
    End Sub
    Private Sub ActualizarEstadosIncapacidades(con As SqlConnection, reciboCaja As String, nit As Object, entidad As String)
        Try
            Dim sqlSelect As String = "SELECT R.NO_RADICACION, RT.VALAPR, R.VALINC, RT.NUMRAD " &
                     "FROM HISPAGOS RT " &
                     "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                     "WHERE RT.NUMCOMPAG = @ReciboCaja " &
                     "AND R.NIT = @Nit " &
                     "AND R.ESTADO_INCAPACIDAD = '14' " &
                     "AND RT.OBSERV LIKE '%' + @Entidad + '%'"
            Dim cmdSelect As New SqlCommand(sqlSelect, con)
            cmdSelect.Parameters.AddWithValue("@ReciboCaja", reciboCaja)
            cmdSelect.Parameters.AddWithValue("@Nit", nit)
            cmdSelect.Parameters.AddWithValue("@Entidad", entidad)
            Dim incapacidadesActualizar As New List(Of Tuple(Of String, String))
            Dim reader As SqlDataReader = cmdSelect.ExecuteReader()
            Dim registros As New List(Of Tuple(Of String, Decimal, Decimal, String))
            While reader.Read()
                Dim numIncap As String = If(IsDBNull(reader("NO_RADICACION")), "", reader("NO_RADICACION").ToString())
                Dim valapr As Decimal = If(IsDBNull(reader("VALAPR")), 0D, Convert.ToDecimal(reader("VALAPR")))
                Dim valinc As Decimal = If(IsDBNull(reader("VALINC")), 0D, Convert.ToDecimal(reader("VALINC")))
                Dim numrad As String = If(IsDBNull(reader("NUMRAD")), "", reader("NUMRAD").ToString())
                registros.Add(New Tuple(Of String, Decimal, Decimal, String)(numIncap, valapr, valinc, numrad))
            End While
            reader.Close()
            For Each reg In registros
                Dim numIncap As String = reg.Item1
                Dim valapr As Decimal = reg.Item2
                Dim valinc As Decimal = reg.Item3
                Dim numrad As String = reg.Item4
                Dim estaCompleto As Boolean = EstaCompletoEnTesoreria(con, numrad, nit)
                If Not estaCompleto Then
                    InsertarLog("INFO",
        $"NUMRAD {numrad} conserva estado 14: TESORERIA aún no completa vs CAJA - Recibo: {reciboCaja}",
        Session("usuario").ToString(), "ActualizarEstados", Nothing)
                    Continue For
                End If
                Dim variacionCincoPorciento As Decimal = valinc * 0.05D
                Dim nuevoEstado As String = If(valapr >= (valinc - variacionCincoPorciento), "7", "11")
                incapacidadesActualizar.Add(New Tuple(Of String, String)(numIncap, nuevoEstado))
            Next
            For Each item In incapacidadesActualizar
                Dim sqlUpdate As String = "UPDATE RADICACIONES SET ESTADO_INCAPACIDAD = @NuevoEstado " &
                         "WHERE NO_RADICACION = @NumIncap"
                Dim cmdUpdate As New SqlCommand(sqlUpdate, con)
                cmdUpdate.Parameters.AddWithValue("@NuevoEstado", item.Item2)
                cmdUpdate.Parameters.AddWithValue("@NumIncap", item.Item1)
                cmdUpdate.ExecuteNonQuery()
                InsertarLog("INFO",
           $"Estado actualizado de 14 a {item.Item2} para NO_RADICACION {item.Item1} - Recibo: {reciboCaja}",
           Session("usuario").ToString(), "ActualizarEstadosTesoreria", Nothing)
            Next
        Catch ex As Exception
            reportarError("Error al actualizar estados de incapacidades: " & ex.Message)
        End Try
    End Sub
    Private Function EstaCompletoEnTesoreria(con As SqlConnection,
                                         numrad As String,
                                         nit As Object) As Boolean
        ' Obtener todos los comprobantes del NUMRAD
        Dim sqlCompag As String =
    "SELECT DISTINCT H.NUMCOMPAG " &
    "FROM HISPAGOS H " &
    "WHERE H.NUMRAD = @Numrad " &
    "AND H.NUMCOMPAG IS NOT NULL AND H.NUMCOMPAG <> ''"
        Dim cmdCompag As New SqlCommand(sqlCompag, con)
        cmdCompag.Parameters.AddWithValue("@Numrad", numrad)
        Dim comprobantes As New List(Of String)
        Dim reader As SqlDataReader = cmdCompag.ExecuteReader()
        While reader.Read()
            comprobantes.Add(reader("NUMCOMPAG").ToString())
        End While
        reader.Close()

        If comprobantes.Count = 0 Then Return False

        For Each compag As String In comprobantes


            Dim sqlTes As String =
        "SELECT ISNULL(SUM(VALOR_PAGADO), 0) FROM TESORERIA " &
        "WHERE RECIBO_CAJA = @RC AND NIT = @Nit"
            Dim cmdTes As New SqlCommand(sqlTes, con)
            cmdTes.Parameters.AddWithValue("@RC", compag)
            cmdTes.Parameters.AddWithValue("@Nit", nit)
            Dim valorTes As Decimal = Convert.ToDecimal(cmdTes.ExecuteScalar())

            If valorTes > 0 Then

                Continue For
            End If

            Dim sqlCaja As String =
        "SELECT ISNULL(SUM(VALOR_PAGADO), 0) FROM CAJA " &
        "WHERE RECIBO_CAJA = @RC AND NIT = @Nit"
            Dim cmdCaja As New SqlCommand(sqlCaja, con)
            cmdCaja.Parameters.AddWithValue("@RC", compag)
            cmdCaja.Parameters.AddWithValue("@Nit", nit)
            Dim valorCaja As Decimal = Convert.ToDecimal(cmdCaja.ExecuteScalar())

            If valorCaja > 0 Then
                ' Existe en CAJA pero NO en TESORERIA → pago pendiente real → bloquear
                Return False
            End If


            Dim sqlFecha As String =
        "SELECT TOP 1 FECPAG FROM HISPAGOS " &
        "WHERE NUMCOMPAG = @RC AND NUMRAD = @Numrad"
            Dim cmdFecha As New SqlCommand(sqlFecha, con)
            cmdFecha.Parameters.AddWithValue("@RC", compag)
            cmdFecha.Parameters.AddWithValue("@Numrad", numrad)
            Dim objFecha As Object = cmdFecha.ExecuteScalar()

            If objFecha Is Nothing OrElse IsDBNull(objFecha) Then
                ' Sin fecha: tratar como pendiente para no asumir
                Return False
            End If

            Dim fecPag As DateTime = Convert.ToDateTime(objFecha)

            If fecPag.Year >= 2026 Then
                InsertarLog("INFO",
                $"NUMRAD {numrad} bloqueado: comprobante {compag} fecha {fecPag:dd/MM/yyyy} >= 2026, sin CAJA ni TESORERIA",
                Session("usuario").ToString(), "EstaCompletoEnTesoreria", Nothing)
                Return False
            End If

            InsertarLog("INFO",
            $"NUMRAD {numrad}: comprobante {compag} fecha {fecPag:dd/MM/yyyy} < 2026, sin CAJA → se omite (histórico)",
            Session("usuario").ToString(), "EstaCompletoEnTesoreria", Nothing)

        Next

        Return True
    End Function

    Private Function TieneOtrosPagosPendientes(con As SqlConnection,
                                        numrad As String,
                                        reciboCajaActual As String,
                                        nit As Object) As Boolean
        Dim sql As String =
                "SELECT H.NUMCOMPAG, H.FECPAG " &
                "FROM HISPAGOS H " &
                "INNER JOIN RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                "WHERE H.NUMRAD = @Numrad " &
                "AND R.NIT = @Nit " &
                "AND H.NUMCOMPAG <> @ReciboCajaActual " &
                "AND H.NUMCOMPAG IS NOT NULL AND H.NUMCOMPAG <> '' " &
                "AND NOT EXISTS (
                    SELECT 1 FROM TESORERIA T WHERE T.RECIBO_CAJA = H.NUMCOMPAG
                )"
        Dim cmd As New SqlCommand(sql, con)
        cmd.Parameters.AddWithValue("@Numrad", numrad)
        cmd.Parameters.AddWithValue("@Nit", nit)
        cmd.Parameters.AddWithValue("@ReciboCajaActual", reciboCajaActual)

        Dim reader = cmd.ExecuteReader()
        Dim hayPendienteReal As Boolean = False
        While reader.Read()
            Dim fecPag As DateTime = Convert.ToDateTime(reader("FECPAG"))
            If fecPag.Year >= 2026 Then
                hayPendienteReal = True
                Exit While
            End If
        End While
        reader.Close()
        Return hayPendienteReal
    End Function


    Private Sub MostrarResultadosValidacion(reciboCaja As String, valorTesoreria As Decimal, valorHispagos As Decimal, diferencia As Decimal)
        Try
            tblExcepcion.Visible = False
            lblTotalLeidos.Visible = True
            txtTotalLeidos.Visible = True
            lblNumCargaExitosa.Visible = True
            txtNumCargaExitosa.Visible = True
            lblNumCargaError.Visible = True
            txtNumCargaError.Visible = True
            lblNumPagCargaError.Visible = True
            txtNumPagCargaError.Visible = True
            lblTotalLeidos.Text = "Recibo de Caja:"
            lblNumCargaExitosa.Text = "Valor en TESORERÍA:"
            lblNumCargaError.Text = "Valor en HISPAGOS:"
            lblNumPagCargaError.Text = "Diferencia:"
            txtTotalLeidos.Text = reciboCaja
            txtNumCargaExitosa.Text = valorTesoreria.ToString("N2")
            txtNumCargaError.Text = valorHispagos.ToString("N2")
            txtNumPagCargaError.Text = diferencia.ToString("N2")
            If diferencia = 0 Then
                reportarExito($" Registro guardado exitosamente. Los valores coinciden: ${valorTesoreria:N2}")
            ElseIf diferencia > 0 Then
                reportarAdvertencia($" Registro guardado. TESORERÍA excede a HISPAGOS por: ${Math.Abs(diferencia):N2}")
            Else
                reportarAdvertencia($" Registro guardado. HISPAGOS excede a TESORERÍA por: ${Math.Abs(diferencia):N2}")
            End If
            txtValor.Text = ""
            If ddlValor.Items.Count > 0 Then ddlValor.SelectedIndex = 0
            txtFechaPago.Text = ""
            ddlEPS.SelectedIndex = 0
            ddlEMPRESA.SelectedIndex = 0
            ddlRecibocaja.SelectedIndex = 0
        Catch ex As Exception
            reportarError("Error al mostrar resultados: " & ex.Message)
        End Try
    End Sub
    Private Sub InsertarLog(nivel As String,
                        mensaje As String,
                        usuario As String,
                        proceso As String,
                        Optional identificador As Long? = Nothing)
        Dim idValue As String = If(identificador.HasValue,
                               identificador.Value.ToString(),
                               "NULL")
        Dim sqlLog As String =
        $"INSERT INTO {database}..logs " &
        $"(log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
        $"VALUES (N'{mensaje.Replace("'", "''")}', GETDATE(), " &
        $"N'{nivel}', '{usuario}', '{proceso}', {idValue})"
        cls.Ejecutar(sqlLog)
    End Sub
    Private Function ParseFecha(fechaStr As String) As String
        If String.IsNullOrWhiteSpace(fechaStr) Then
            Return String.Empty
        End If
        Dim fecha As DateTime
        If DateTime.TryParseExact(fechaStr.Trim(),
                              {"dd/MM/yyyy", "d/MM/yyyy"},
                              CultureInfo.GetCultureInfo("es-CO"),
                              DateTimeStyles.None,
                              fecha) Then
            Return fecha.ToString("yyyy-MM-dd")
        End If
        If DateTime.TryParse(fechaStr.Trim(),
                         CultureInfo.GetCultureInfo("es-CO"),
                         DateTimeStyles.None,
                         fecha) Then
            Return fecha.ToString("yyyy-MM-dd")
        End If
        Return String.Empty
    End Function
    Private Function DeterminarEstadoIncapacidad(incap As Integer, estado As String, tipo As String, valor As String) As String
        If incap <= 0 Then Return "No existe incap"
        If Not {"2", "11", "12", "3"}.Contains(estado) Then Return "Estado no admitido"
        If tipo = "5" AndAlso {"0", "1"}.Contains(valor) Then Return "LMA SIN VL"
        Return "Ok"
    End Function

    <Serializable()>
    Public Class ComprobantePendiente
        Public Property NumComPag As String
        Public Property Nit As String
        Public Property Situacion As String
        Public Property SituacionDescripcion As String
        Public Property TotalComprobante As Decimal
        Public Property ValorPendiente As Decimal
        Public Property RegistrosEn14 As Integer
        Public Property TotalRegistros As Integer
    End Class

    Protected Function GetColorFila(situacion As String) As String
        Select Case situacion
            Case "TOTAL14" : Return "#ffebee"
            Case "SINCARGO" : Return "#e3f2fd"
            Case Else : Return "#ffffff"
        End Select
    End Function


    Private _nitAnterior As String = ""

    Protected Function IsFirstOfNit(item As Object) As Boolean
        Dim comp = DirectCast(item, ComprobantePendiente)
        If comp.Nit <> _nitAnterior Then
            _nitAnterior = comp.Nit
            Return True
        End If
        Return False
    End Function
    Protected Function FormatearValor(valor As Object) As String
        If IsDBNull(valor) OrElse valor Is Nothing Then Return "$ 0,00"
        Return String.Format("{0:N2}", Convert.ToDecimal(valor))
    End Function

    Private Sub CargarComprobantesPendientes()
        Dim lista As New List(Of ComprobantePendiente)
        Using cn As New SqlConnection(connectionString)
            cn.Open()
            Dim sql As String =
"SELECT " &
"    r.NIT, " &
"    h.NUMCOMPAG, " &
"    SUM(CAST(h.VALAPR AS DECIMAL(18,2)))                                                       AS TotalComprobante, " &
"    SUM(CASE WHEN r.ESTADO_INCAPACIDAD='14' THEN CAST(h.VALAPR AS DECIMAL(18,2)) ELSE 0 END)  AS ValorPendiente, " &
"    COUNT(CASE WHEN r.ESTADO_INCAPACIDAD='14' THEN 1 END)                                     AS RegistrosEn14, " &
"    COUNT(*)                                                                                   AS TotalRegistros " &
"FROM HISPAGOS h " &
"INNER JOIN RADICACIONES r ON h.NUMRAD = r.NUMRAD " &
"WHERE h.NUMCOMPAG IS NOT NULL AND h.NUMCOMPAG <> '' " &
"  AND EXISTS ( " &
"      SELECT 1 FROM HISPAGOS h2 " &
"      INNER JOIN RADICACIONES r2 ON h2.NUMRAD = r2.NUMRAD " &
"      WHERE h2.NUMCOMPAG = h.NUMCOMPAG " &
"        AND r2.ESTADO_INCAPACIDAD = '14' " &
"        AND r2.NIT = r.NIT " &
"  ) " &
"GROUP BY r.NIT, h.NUMCOMPAG " &
"ORDER BY r.NIT, h.NUMCOMPAG"
            Using cmd As New SqlCommand(sql, cn)
                Using dr As SqlDataReader = cmd.ExecuteReader()
                    While dr.Read()
                        Dim total As Integer = Convert.ToInt32(dr("TotalRegistros"))
                        Dim en14 As Integer = Convert.ToInt32(dr("RegistrosEn14"))
                        Dim sit As String = If(en14 = total, "TOTAL14", "PARCIAL")
                        lista.Add(New ComprobantePendiente With {
                        .Nit = dr("NIT").ToString(),
                        .NumComPag = dr("NUMCOMPAG").ToString(),
                        .Situacion = sit,
                        .SituacionDescripcion = If(sit = "TOTAL14",
                            "Todos los registros en estado 14 (sin pago aplicado)",
                            "Pago parcial — aún tiene registros en estado 14"),
                        .TotalComprobante = Convert.ToDecimal(dr("TotalComprobante")),
                        .ValorPendiente = Convert.ToDecimal(dr("ValorPendiente")),
                        .RegistrosEn14 = en14,
                        .TotalRegistros = total
                    })
                    End While
                End Using
            End Using
            Dim sqlSinCargo As String =
        "SELECT DISTINCT c.NIT, c.RECIBO_CAJA AS NUMCOMPAG " &
        "FROM CAJA c " &
        "WHERE c.RECIBO_CAJA IS NOT NULL AND c.RECIBO_CAJA <> '' " &
        "  AND NOT EXISTS (SELECT 1 FROM HISPAGOS h WHERE h.NUMCOMPAG = c.RECIBO_CAJA) " &
        "ORDER BY c.NIT, c.RECIBO_CAJA"
            Using cmd2 As New SqlCommand(sqlSinCargo, cn)
                Using dr2 As SqlDataReader = cmd2.ExecuteReader()
                    While dr2.Read()
                        lista.Add(New ComprobantePendiente With {
                        .Nit = dr2("NIT").ToString(),
                        .NumComPag = dr2("NUMCOMPAG").ToString(),
                        .Situacion = "SINCARGO",
                        .SituacionDescripcion = "En caja pero sin asignar en HISPAGOS",
                        .TotalComprobante = 0,
                        .ValorPendiente = 0,
                        .RegistrosEn14 = 0,
                        .TotalRegistros = 0
                    })
                    End While
                End Using
            End Using
        End Using
        Dim listaOrdenada = lista.OrderBy(Function(x) x.Nit) _
                            .ThenBy(Function(x) x.NumComPag).ToList()
        ListaCompleta = listaOrdenada
        PaginaActual = 0
        BindPagina()
    End Sub
    Protected Sub btnPagina_Click(sender As Object, e As EventArgs)
        Dim lista = ListaCompleta
        Dim paginas As Integer = Math.Max(1, CInt(Math.Ceiling(lista.Count / PAGE_SIZE)))
        Dim arg As String = DirectCast(sender, Button).CommandArgument

        Select Case arg
            Case "anterior" : PaginaActual = Math.Max(0, PaginaActual - 1)
            Case "siguiente" : PaginaActual = Math.Min(paginas - 1, PaginaActual + 1)
            Case "ultima" : PaginaActual = paginas - 1
            Case Else : PaginaActual = 0
        End Select

        BindPagina()
    End Sub
    Protected Sub rptPendientes_ItemDataBound(sender As Object, e As RepeaterItemEventArgs)
        If e.Item.ItemType = ListItemType.Item OrElse
       e.Item.ItemType = ListItemType.AlternatingItem Then
            Dim comp = DirectCast(e.Item.DataItem, ComprobantePendiente)
            Dim trEncabezado = DirectCast(e.Item.FindControl("trEncabezadoNit"), HtmlControl)
            Dim litNit = DirectCast(e.Item.FindControl("litNit"), Literal)
            If comp.Nit <> _nitAnterior Then
                _nitAnterior = comp.Nit
                trEncabezado.Visible = True
                litNit.Text = comp.Nit
            Else
                trEncabezado.Visible = False
            End If
        End If
    End Sub
    Private Const PAGE_SIZE As Integer = 10

    Private Property PaginaActual As Integer
        Get
            Return If(ViewState("PaginaActual") IsNot Nothing,
                  Convert.ToInt32(ViewState("PaginaActual")), 0)
        End Get
        Set(value As Integer)
            ViewState("PaginaActual") = value
        End Set
    End Property

    Private Property ListaCompleta As List(Of ComprobantePendiente)
        Get
            Return If(ViewState("ListaCompleta") IsNot Nothing,
                  DirectCast(ViewState("ListaCompleta"),
                             List(Of ComprobantePendiente)),
                  New List(Of ComprobantePendiente))
        End Get
        Set(value As List(Of ComprobantePendiente))
            ViewState("ListaCompleta") = value
        End Set
    End Property
#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim prefijos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "gv", "mvi", "check"}
            Dim content As Control = Page.FindControl("ContentPlaceHolder2")
            If content IsNot Nothing Then
                OcultarControles(content.Controls, prefijos)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub OcultarControles(ByVal controls As ControlCollection, ByVal prefijos As String())
        For Each ctrl As Control In controls
            If ctrl.ID IsNot Nothing Then
                For Each prefijo As String In prefijos
                    If ctrl.ID.StartsWith(prefijo, StringComparison.OrdinalIgnoreCase) Then
                        ctrl.Visible = False
                        Exit For
                    End If
                Next
            End If
            If ctrl.HasControls() Then
                OcultarControles(ctrl.Controls, prefijos)
            End If
        Next
    End Sub
#End Region
#Region "Control Error - Advertencia"
    Private Sub reportarError(ByVal pi_sError As String)
        Try
            Me.lblError.Text = pi_sError
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        Catch ex As Exception
            Me.lblError.Text = ex.Message
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        End Try
    End Sub

    Private Sub inicializarError()
        Try
            Me.lblError.Visible = False
            Me.imgError.Visible = False
        Catch ex As Exception
            Me.lblError.Text = ex.Message
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        End Try
    End Sub

    Private Sub reportarAdvertencia(ByVal pi_sMensaje As String)
        Try
            Me.lblAdvertencia.Text = pi_sMensaje
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        Catch ex As Exception
            Me.lblAdvertencia.Text = ex.Message
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        End Try
    End Sub

    Private Sub inicializarAdvertencia()
        Try
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
        Catch ex As Exception
            Me.lblAdvertencia.Text = ex.Message
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        End Try
    End Sub

    Private Sub reportarExito(ByVal pi_sMensaje As String)
        Try
            Me.lblExito.Text = pi_sMensaje
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        Catch ex As Exception
            Me.lblExito.Text = ex.Message
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        End Try
    End Sub

    Private Sub inicializarExito()
        Try
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
        Catch ex As Exception
            Me.lblExito.Text = ex.Message
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        End Try
    End Sub
#End Region
End Class