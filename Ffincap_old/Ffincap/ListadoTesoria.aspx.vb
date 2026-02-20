Imports System.Data.SqlClient
Imports System.Globalization
Imports System.Runtime.InteropServices
Imports ClosedXML.Excel
Imports DocumentFormat.OpenXml.Drawing.Diagrams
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
            If Not IsPostBack Then
                CargarEPS()
                CargarARL()
                CargarNI()
                CargarComprobante()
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
                ElseIf hayFecha And hayValor Then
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
    ' Agregar esta función de mapeo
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
                Return "AXA COLPATRIA"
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
        Catch ex As Exception
            reportarError("Error al guardar: " & ex.Message)
        End Try
    End Sub
    Private Sub GuardarCaja()
        Try
            Using con As New SqlConnection(connectionString)
                con.Open()
                Dim sqlNit As String = "SELECT NIT FROM EMPRESAS WHERE EMPRESA = @Empresa"
                Dim cmdNit As New SqlCommand(sqlNit, con)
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
                Dim diferencia As Decimal = valorPagado - totalHispagos
                If diferencia <> 0 Then
                    MostrarResultadosValidacion(reciboCaja, valorPagado, totalHispagos, diferencia)
                    reportarError($"No se puede guardar el registro. Los valores no coinciden. Diferencia: ${Math.Abs(diferencia):N2}")
                    Return
                End If
                Dim sqlInsert As String = "INSERT INTO TESORERIA (RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO) " &
                    "VALUES (@ReciboCaja, @Nit, @FechaPago, @NombreEntidad, @ValorPagado)"
                Dim cmdInsert As New SqlCommand(sqlInsert, con)
                cmdInsert.Parameters.AddWithValue("@ReciboCaja", reciboCaja)
                cmdInsert.Parameters.AddWithValue("@Nit", nit)
                cmdInsert.Parameters.AddWithValue("@FechaPago", fechaPago)
                cmdInsert.Parameters.AddWithValue("@NombreEntidad", entidad)
                cmdInsert.Parameters.AddWithValue("@ValorPagado", valorPagado)
                cmdInsert.ExecuteNonQuery()
                ActualizarEstadosIncapacidades(con, reciboCaja, nit, entidad)
                MostrarResultadosValidacion(reciboCaja, valorPagado, totalHispagos, diferencia)
            End Using
        Catch ex As Exception
            reportarError("Error al guardar en TESORERIA: " & ex.Message)
        End Try
    End Sub
    Private Sub ActualizarNumCompagParaNit860015536(con As SqlConnection, nit As Object, entidad As String, reciboCaja As String, fechaPago As DateTime, valorPagado As Decimal)
        Try
            ' Paso 1: Buscar la fecha exacta donde la suma de registros SIN NUMCOMPAG
            ' coincida exactamente con el valor del recibo, dentro del rango ±3 días
            Dim sqlBuscarFechaConSuma As String =
            "SELECT FECPAG " &
            "FROM HISPAGOS RT " &
            "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
            "WHERE R.NIT = @Nit " &
            "AND UPPER(RT.OBSERV) = UPPER(@Entidad) " &
            "AND RT.FECPAG BETWEEN DATEADD(DAY, -3, @FechaPago) AND DATEADD(DAY, 3, @FechaPago) " &
            "AND (RT.NUMCOMPAG IS NULL OR RT.NUMCOMPAG = '') " &
            "AND R.ESTADO_INCAPACIDAD = '14' " &
            "GROUP BY FECPAG " &
            "HAVING SUM(CAST(RT.VALAPR AS DECIMAL(18,2))) = @ValorPagado"

            Dim cmdBuscarFecha As New SqlCommand(sqlBuscarFechaConSuma, con)
            cmdBuscarFecha.Parameters.AddWithValue("@Nit", nit)
            cmdBuscarFecha.Parameters.AddWithValue("@Entidad", entidad)
            cmdBuscarFecha.Parameters.AddWithValue("@FechaPago", fechaPago)
            cmdBuscarFecha.Parameters.AddWithValue("@ValorPagado", valorPagado)
            Dim fechaEncontrada As Object = cmdBuscarFecha.ExecuteScalar()

            ' Paso 2: Si no hay suma por fecha, intentar match por registro individual exacto
            ' Esto maneja el caso donde cada recibo corresponde a UN solo NUMRAD
            If fechaEncontrada Is Nothing Then
                Dim sqlBuscarIndividual As String =
                "SELECT TOP 1 RT.NUMRAD, RT.FECPAG " &
                "FROM HISPAGOS RT " &
                "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                "WHERE R.NIT = @Nit " &
                "AND UPPER(RT.OBSERV) = UPPER(@Entidad) " &
                "AND RT.FECPAG BETWEEN DATEADD(DAY, -3, @FechaPago) AND DATEADD(DAY, 3, @FechaPago) " &
                "AND (RT.NUMCOMPAG IS NULL OR RT.NUMCOMPAG = '') " &
                "AND R.ESTADO_INCAPACIDAD = '14' " &
                "AND CAST(RT.VALAPR AS DECIMAL(18,2)) = @ValorPagado " &
                "ORDER BY ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago)) ASC"

                Dim cmdIndividual As New SqlCommand(sqlBuscarIndividual, con)
                cmdIndividual.Parameters.AddWithValue("@Nit", nit)
                cmdIndividual.Parameters.AddWithValue("@Entidad", entidad)
                cmdIndividual.Parameters.AddWithValue("@FechaPago", fechaPago)
                cmdIndividual.Parameters.AddWithValue("@ValorPagado", valorPagado)

                Dim readerInd As SqlDataReader = cmdIndividual.ExecuteReader()
                Dim numradIndividual As String = Nothing
                If readerInd.Read() Then
                    numradIndividual = readerInd("NUMRAD").ToString()
                    fechaEncontrada = readerInd("FECPAG")
                End If
                readerInd.Close()

                If numradIndividual Is Nothing Then
                    reportarAdvertencia($"No se encontró ningún registro con valor exacto ${valorPagado:N2} (rango ±3 días desde {fechaPago:dd/MM/yyyy})")
                    Return
                End If

                ' Actualizar solo ese NUMRAD específico
                AsignarReciboCajaANumrad(con, reciboCaja, numradIndividual, valorPagado, nit, entidad, fechaEncontrada)
                Return
            End If

            ' Paso 3: Hay fecha con suma exacta — buscar todos los NUMRAD de esa fecha
            Dim sqlBuscarIncapacidades As String =
            "SELECT RT.NUMRAD " &
            "FROM HISPAGOS RT " &
            "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
            "WHERE R.NIT = @Nit " &
            "AND UPPER(RT.OBSERV) = UPPER(@Entidad) " &
            "AND RT.FECPAG = @FechaEncontrada " &
            "AND (RT.NUMCOMPAG IS NULL OR RT.NUMCOMPAG = '') " &
            "AND R.ESTADO_INCAPACIDAD = '14'"

            Dim cmdBuscar As New SqlCommand(sqlBuscarIncapacidades, con)
            cmdBuscar.Parameters.AddWithValue("@Nit", nit)
            cmdBuscar.Parameters.AddWithValue("@Entidad", entidad)
            cmdBuscar.Parameters.AddWithValue("@FechaEncontrada", fechaEncontrada)

            Dim numradsCoincidentes As New List(Of String)
            Dim readerFecha As SqlDataReader = cmdBuscar.ExecuteReader()
            While readerFecha.Read()
                numradsCoincidentes.Add(readerFecha("NUMRAD").ToString())
            End While
            readerFecha.Close()

            If numradsCoincidentes.Count = 0 Then
                reportarAdvertencia($"No se encontraron registros para actualizar en la fecha {CDate(fechaEncontrada):dd/MM/yyyy}")
                Return
            End If

            For Each numrad As String In numradsCoincidentes
                AsignarReciboCajaANumrad(con, reciboCaja, numrad, valorPagado, nit, entidad, fechaEncontrada)
            Next

        Catch ex As Exception
            reportarError("Error al actualizar NUMCOMPAG para NIT 860015536: " & ex.Message)
        End Try
    End Sub

    ' Método auxiliar para no repetir el UPDATE en HISPAGOS y RTAEPS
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
            Dim sqlSelect As String = "SELECT R.NO_RADICACION, RT.VALAPR, R.VALINC " &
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
            Dim reader As SqlDataReader = cmdSelect.ExecuteReader()
            Dim incapacidadesActualizar As New List(Of Tuple(Of String, String))
            While reader.Read()
                Dim numIncap As String = If(IsDBNull(reader("NO_RADICACION")), "", reader("NO_RADICACION").ToString())
                Dim valapr As Decimal = If(IsDBNull(reader("VALAPR")), 0D, Convert.ToDecimal(reader("VALAPR")))
                Dim valinc As Decimal = If(IsDBNull(reader("VALINC")), 0D, Convert.ToDecimal(reader("VALINC")))
                Dim variacionCincoPorciento As Decimal = valinc * 0.05D
                Dim nuevoEstado As String = If(valapr >= (valinc - variacionCincoPorciento), "7", "11")
                incapacidadesActualizar.Add(New Tuple(Of String, String)(numIncap, nuevoEstado))
            End While
            reader.Close()
            For Each item In incapacidadesActualizar
                Dim sqlUpdate As String = "UPDATE RADICACIONES SET ESTADO_INCAPACIDAD = @NuevoEstado " &
                             "WHERE NO_RADICACION = @NumIncap"
                Dim cmdUpdate As New SqlCommand(sqlUpdate, con)
                cmdUpdate.Parameters.AddWithValue("@NuevoEstado", item.Item2)
                cmdUpdate.Parameters.AddWithValue("@NumIncap", item.Item1)
                cmdUpdate.ExecuteNonQuery()
                InsertarLog("INFO",
               $"Estado actualizado de 14 a {item.Item2} para NO_RADICACION {item.Item1} - Recibo: {reciboCaja}",
               Session("usuario").ToString(),
               "ActualizarEstadosTesoreria",
               Nothing)
            Next
        Catch ex As Exception
            reportarError("Error al actualizar estados de incapacidades: " & ex.Message)
        End Try
    End Sub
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