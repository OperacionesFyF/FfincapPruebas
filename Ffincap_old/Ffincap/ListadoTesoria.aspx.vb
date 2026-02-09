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
            If Not IsPostBack Then
                CargarEPS()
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
            reportarError("Error al cargar EPS: " & ex.Message)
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
            If String.IsNullOrEmpty(ddlEPS.SelectedValue) OrElse ddlEPS.SelectedValue = "" Then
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
                Dim nitsEspeciales As String() = {"8600023043", "860002554", "900279810"}
                Dim usarDropDown As Boolean = nitsEspeciales.Contains(nit.ToString().Trim())
                txtValor.Visible = Not usarDropDown
                ddlValor.Visible = usarDropDown
                If Not usarDropDown Then Return
                Dim entidad As String = ddlEPS.SelectedValue.Trim().ToUpper()
                Dim fechaPago As DateTime
                Dim hayFecha As Boolean = False
                If Not String.IsNullOrEmpty(txtFechaPago.Text.Trim()) Then
                    If DateTime.TryParse(txtFechaPago.Text, fechaPago) Then
                        hayFecha = True
                    End If
                End If
                Dim sql As String
                If hayFecha Then
                    sql = "SELECT DISTINCT ISNULL(SUM(CAST(RT.VALAPR AS DECIMAL(18,2))), 0) AS TOTAL_HISPAGOS " &
                      "FROM HISPAGOS RT " &
                      "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                      "WHERE R.NIT = @Nit " &
                      "AND R.ESTADO_INCAPACIDAD = '14' " &
                      "AND RT.OBSERV = @Entidad " &
                      "AND ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago)) <= 3 " &
                      "GROUP BY RT.NUMCOMPAG " &
                      "ORDER BY TOTAL_HISPAGOS"
                Else
                    sql = "SELECT DISTINCT ISNULL(SUM(CAST(RT.VALAPR AS DECIMAL(18,2))), 0) AS TOTAL_HISPAGOS " &
                      "FROM HISPAGOS RT " &
                      "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                      "WHERE R.NIT = @Nit " &
                      "AND R.ESTADO_INCAPACIDAD = '14' " &
                      "AND RT.OBSERV = @Entidad " &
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
            If String.IsNullOrEmpty(ddlEPS.SelectedValue) OrElse ddlEPS.SelectedValue = "" Then
                ddlRecibocaja.Items.Clear()
                ddlRecibocaja.Items.Insert(0, New ListItem("Seleccione Empresa y EPS primero", ""))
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
                If nit.ToString().Trim() = "860015536" Then
                    ddlRecibocaja.Visible = False
                    txtReciboCaja.Visible = True
                    Return
                Else
                    ddlRecibocaja.Visible = True
                    txtReciboCaja.Visible = False
                End If
                Dim entidad As String = ddlEPS.SelectedValue.Trim().ToUpper()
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
                If hayFecha And hayValor Then
                    sql = "SELECT TOP 1 RT.NUMCOMPAG, " &
                    "MIN(ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago))) AS DiferenciaMinima, " &
                    "SUM(RT.VALAPR) AS TotalVALAPR " &
                    "FROM HISPAGOS RT " &
                    "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                    "WHERE R.NIT = @Nit " &
                    "AND R.ESTADO_INCAPACIDAD = '14' " &
                    "AND RT.OBSERV = @Entidad " &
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
                  "AND RT.OBSERV = @Entidad " &
                  "AND ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago)) <= 3 " &
                  "GROUP BY RT.NUMCOMPAG " &
                  "ORDER BY DiferenciaMinima ASC, RT.NUMCOMPAG"
                ElseIf hayValor Then
                    sql = "SELECT TOP 1 RT.NUMCOMPAG, SUM(RT.VALAPR) AS TotalVALAPR " &
                     "FROM HISPAGOS RT " &
                     "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                     "WHERE R.NIT = @Nit " &
                     "AND R.ESTADO_INCAPACIDAD = '14' " &
                     "AND RT.OBSERV = @Entidad " &
                     "GROUP BY RT.NUMCOMPAG " &
                     "ORDER BY ABS(SUM(RT.VALAPR) - @ValorSeleccionado) ASC, RT.NUMCOMPAG"
                Else
                    sql = "SELECT DISTINCT RT.NUMCOMPAG " &
                  "FROM HISPAGOS RT " &
                  "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                  "WHERE R.NIT = @Nit " &
                  "AND R.ESTADO_INCAPACIDAD = '14' " &
                  "AND RT.OBSERV = @Entidad " &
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

                Dim entidad As String = ddlEPS.SelectedValue.Trim().ToUpper()
                Dim reciboCaja As String = ""

                ' Caso especial NIT 860015536
                If nit.ToString().Trim() = "860015536" Then
                    reciboCaja = txtReciboCaja.Text.Trim()
                    If String.IsNullOrEmpty(reciboCaja) Then
                        reportarError("Debe ingresar el NUMCOMPAG")
                        Return
                    End If

                    ' Buscar radicaciones que sumen exactamente el valor
                    Dim radicacionesSeleccionadas As List(Of String) = BuscarRadicacionesQueSuman(con, nit, entidad, fechaPago, valorPagado)

                    If radicacionesSeleccionadas Is Nothing OrElse radicacionesSeleccionadas.Count = 0 Then
                        reportarError($"No se encontraron radicaciones que sumen exactamente ${valorPagado:N2}")
                        Return
                    End If

                    ' Actualizar NUMCOMPAG solo en las radicaciones seleccionadas
                    ActualizarNumCompagEspecifico(con, radicacionesSeleccionadas, reciboCaja)

                    ' Validar que la suma sea exacta
                    Dim totalHispagos As Decimal = ValidarSumaRadicaciones(con, radicacionesSeleccionadas, reciboCaja, nit, entidad)

                    Dim diferencia As Decimal = valorPagado - totalHispagos

                    If Math.Abs(diferencia) >= 0.01D Then
                        reportarError($"No se puede guardar. Los valores no coinciden. Diferencia: ${Math.Abs(diferencia):N2}")
                        Return
                    End If

                    ' Insertar en TESORERIA
                    Dim sqlInsert As String = "INSERT INTO TESORERIA (RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO) " &
                             "VALUES (@ReciboCaja, @Nit, @FechaPago, @NombreEntidad, @ValorPagado)"
                    Dim cmdInsert As New SqlCommand(sqlInsert, con)
                    cmdInsert.Parameters.AddWithValue("@ReciboCaja", reciboCaja)
                    cmdInsert.Parameters.AddWithValue("@Nit", nit)
                    cmdInsert.Parameters.AddWithValue("@FechaPago", fechaPago)
                    cmdInsert.Parameters.AddWithValue("@NombreEntidad", entidad)
                    cmdInsert.Parameters.AddWithValue("@ValorPagado", valorPagado)
                    cmdInsert.ExecuteNonQuery()

                    ' Actualizar estados solo de las radicaciones seleccionadas
                    ActualizarEstadosIncapacidadesEspecifico(con, radicacionesSeleccionadas, reciboCaja)

                    MostrarResultadosValidacion(reciboCaja, valorPagado, totalHispagos, diferencia)
                Else
                    ' Proceso normal para otros NITs
                    reciboCaja = ddlRecibocaja.SelectedValue.Trim()

                    Dim sqlSuma As String = "SELECT ISNULL(SUM(CAST(RT.VALAPR AS DECIMAL(18,2))), 0) AS TOTAL_HISPAGOS " &
                       "FROM HISPAGOS RT " &
                       "LEFT JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                       "WHERE RT.NUMCOMPAG = @ReciboCaja " &
                       "AND R.NIT = @Nit " &
                       "AND RT.OBSERV = @Entidad"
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
                End If
            End Using
        Catch ex As Exception
            reportarError("Error al guardar en TESORERIA: " & ex.Message)
        End Try
    End Sub

    Private Function BuscarRadicacionesQueSuman(con As SqlConnection, nit As Object, entidad As String, fechaPago As DateTime, valorObjetivo As Decimal) As List(Of String)
        Try
            ' Obtener todas las radicaciones candidatas
            Dim sqlSelect As String = "SELECT DISTINCT R.NO_RADICACION, ISNULL(SUM(CAST(RT.VALAPR AS DECIMAL(18,2))), 0) AS TOTAL " &
                                 "FROM HISPAGOS RT " &
                                 "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                                 "WHERE R.NIT = @Nit " &
                                 "AND RT.OBSERV = @Entidad " &
                                 "AND R.ESTADO_INCAPACIDAD = '14' " &
                                 "AND (RT.NUMCOMPAG IS NULL OR RT.NUMCOMPAG = '') " &
                                 "GROUP BY R.NO_RADICACION " &
                                 "ORDER BY R.NO_RADICACION"

            Dim cmd As New SqlCommand(sqlSelect, con)
            cmd.Parameters.AddWithValue("@Nit", nit)
            cmd.Parameters.AddWithValue("@Entidad", entidad)

            Dim registros As New List(Of Tuple(Of String, Decimal))()
            Dim reader As SqlDataReader = cmd.ExecuteReader()

            While reader.Read()
                Dim noRadicacion As String = reader("NO_RADICACION").ToString()
                Dim total As Decimal = Convert.ToDecimal(reader("TOTAL"))
                registros.Add(New Tuple(Of String, Decimal)(noRadicacion, total))
            End While
            reader.Close()

            ' Buscar combinación que sume exactamente el valor
            Return EncontrarCombinacionExacta(registros, valorObjetivo)

        Catch ex As Exception
            reportarError("Error al buscar radicaciones: " & ex.Message)
            Return Nothing
        End Try
    End Function

    Private Function EncontrarCombinacionExacta(registros As List(Of Tuple(Of String, Decimal)), valorObjetivo As Decimal) As List(Of String)
        Dim n As Integer = registros.Count

        ' Probar todas las combinaciones posibles
        For i As Integer = 1 To (2 ^ n) - 1
            Dim suma As Decimal = 0
            Dim seleccionados As New List(Of String)()

            For j As Integer = 0 To n - 1
                If (i And (1 << j)) > 0 Then
                    suma += registros(j).Item2
                    seleccionados.Add(registros(j).Item1)
                End If
            Next

            ' Verificar si la suma es exacta (con tolerancia de 1 centavo)
            If Math.Abs(suma - valorObjetivo) < 0.01D Then
                Return seleccionados
            End If
        Next

        Return Nothing
    End Function

    Private Sub ActualizarNumCompagEspecifico(con As SqlConnection, radicaciones As List(Of String), numCompag As String)
        Try
            For Each noRadicacion As String In radicaciones
                ' Actualizar HISPAGOS
                Dim sqlUpdateHispagos As String = "UPDATE HISPAGOS " &
                                             "SET NUMCOMPAG = @NumCompag " &
                                             "FROM HISPAGOS RT " &
                                             "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                                             "WHERE R.NO_RADICACION = @NoRadicacion"

                Dim cmdHispagos As New SqlCommand(sqlUpdateHispagos, con)
                cmdHispagos.Parameters.AddWithValue("@NumCompag", numCompag)
                cmdHispagos.Parameters.AddWithValue("@NoRadicacion", noRadicacion)
                cmdHispagos.ExecuteNonQuery()

                ' Actualizar RTAEPS
                Dim sqlUpdateRtaeps As String = "UPDATE RTAEPS " &
                                           "SET NUMCOMPAG = @NumCompag " &
                                           "FROM RTAEPS RT " &
                                           "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                                           "WHERE R.NO_RADICACION = @NoRadicacion"

                Dim cmdRtaeps As New SqlCommand(sqlUpdateRtaeps, con)
                cmdRtaeps.Parameters.AddWithValue("@NumCompag", numCompag)
                cmdRtaeps.Parameters.AddWithValue("@NoRadicacion", noRadicacion)
                cmdRtaeps.ExecuteNonQuery()
            Next

            InsertarLog("INFO",
           $"NUMCOMPAG {numCompag} asignado a {radicaciones.Count} radicaciones para NIT 860015536",
           Session("usuario").ToString(),
           "ActualizarNumCompagEspecifico",
           Nothing)

        Catch ex As Exception
            reportarError("Error al actualizar NUMCOMPAG: " & ex.Message)
        End Try
    End Sub

    Private Function ValidarSumaRadicaciones(con As SqlConnection, radicaciones As List(Of String), reciboCaja As String, nit As Object, entidad As String) As Decimal
        Try
            Dim total As Decimal = 0

            For Each noRadicacion As String In radicaciones
                Dim sqlSuma As String = "SELECT ISNULL(SUM(CAST(RT.VALAPR AS DECIMAL(18,2))), 0) AS TOTAL " &
                                   "FROM HISPAGOS RT " &
                                   "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                                   "WHERE R.NO_RADICACION = @NoRadicacion " &
                                   "AND RT.NUMCOMPAG = @ReciboCaja"

                Dim cmd As New SqlCommand(sqlSuma, con)
                cmd.Parameters.AddWithValue("@NoRadicacion", noRadicacion)
                cmd.Parameters.AddWithValue("@ReciboCaja", reciboCaja)

                total += Convert.ToDecimal(cmd.ExecuteScalar())
            Next

            Return total

        Catch ex As Exception
            reportarError("Error al validar suma: " & ex.Message)
            Return 0
        End Try
    End Function

    Private Sub ActualizarEstadosIncapacidadesEspecifico(con As SqlConnection, radicaciones As List(Of String), reciboCaja As String)
        Try
            For Each noRadicacion As String In radicaciones
                Dim sqlSelect As String = "SELECT R.NO_RADICACION, RT.VALAPR, R.VALINC " &
                         "FROM HISPAGOS RT " &
                         "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                         "WHERE R.NO_RADICACION = @NoRadicacion " &
                         "AND RT.NUMCOMPAG = @ReciboCaja " &
                         "AND R.ESTADO_INCAPACIDAD = '14'"

                Dim cmdSelect As New SqlCommand(sqlSelect, con)
                cmdSelect.Parameters.AddWithValue("@NoRadicacion", noRadicacion)
                cmdSelect.Parameters.AddWithValue("@ReciboCaja", reciboCaja)

                Dim reader As SqlDataReader = cmdSelect.ExecuteReader()

                If reader.Read() Then
                    Dim valapr As Decimal = If(IsDBNull(reader("VALAPR")), 0D, Convert.ToDecimal(reader("VALAPR")))
                    Dim valinc As Decimal = If(IsDBNull(reader("VALINC")), 0D, Convert.ToDecimal(reader("VALINC")))

                    Dim variacionCincoPorciento As Decimal = valinc * 0.05D
                    Dim nuevoEstado As String = If(valapr >= (valinc - variacionCincoPorciento), "7", "11")

                    reader.Close()

                    Dim sqlUpdate As String = "UPDATE RADICACIONES SET ESTADO_INCAPACIDAD = @NuevoEstado " &
                             "WHERE NO_RADICACION = @NumIncap"
                    Dim cmdUpdate As New SqlCommand(sqlUpdate, con)
                    cmdUpdate.Parameters.AddWithValue("@NuevoEstado", nuevoEstado)
                    cmdUpdate.Parameters.AddWithValue("@NumIncap", noRadicacion)
                    cmdUpdate.ExecuteNonQuery()

                    InsertarLog("INFO",
                   $"Estado actualizado de 14 a {nuevoEstado} para NO_RADICACION {noRadicacion} - Recibo: {reciboCaja}",
                   Session("usuario").ToString(),
                   "ActualizarEstadosTesoreria",
                   Nothing)
                Else
                    reader.Close()
                End If
            Next

        Catch ex As Exception
            reportarError("Error al actualizar estados: " & ex.Message)
        End Try
    End Sub
    Private Sub ActualizarNumCompag(con As SqlConnection, nit As Object, entidad As String, numCompag As String, fechaPago As DateTime)
        Try
            Dim sqlUpdateHispagos As String = "UPDATE HISPAGOS " &
                                         "SET NUMCOMPAG = @NumCompag " &
                                         "FROM HISPAGOS RT " &
                                         "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                                         "WHERE R.NIT = @Nit " &
                                         "AND RT.OBSERV = @Entidad " &
                                         "AND R.ESTADO_INCAPACIDAD = '14' " &
                                         "AND ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago)) <= 3 " &
                                         "AND (RT.NUMCOMPAG IS NULL OR RT.NUMCOMPAG = '')"
            Dim cmdHispagos As New SqlCommand(sqlUpdateHispagos, con)
            cmdHispagos.Parameters.AddWithValue("@NumCompag", numCompag)
            cmdHispagos.Parameters.AddWithValue("@Nit", nit)
            cmdHispagos.Parameters.AddWithValue("@Entidad", entidad)
            cmdHispagos.Parameters.AddWithValue("@FechaPago", fechaPago)
            Dim rowsAffectedHispagos As Integer = cmdHispagos.ExecuteNonQuery()
            Dim sqlUpdateRtaeps As String = "UPDATE RTAEPS " &
                                       "SET NUMCOMPAG = @NumCompag " &
                                       "FROM RTAEPS RT " &
                                       "INNER JOIN RADICACIONES R ON RT.NUMRAD = R.NUMRAD " &
                                       "WHERE R.NIT = @Nit " &
                                       "AND RT.OBSERV = @Entidad " &
                                       "AND R.ESTADO_INCAPACIDAD = '14' " &
                                       "AND ABS(DATEDIFF(DAY, RT.FECPAG, @FechaPago)) <= 3 " &
                                       "AND (RT.NUMCOMPAG IS NULL OR RT.NUMCOMPAG = '')"
            Dim cmdRtaeps As New SqlCommand(sqlUpdateRtaeps, con)
            cmdRtaeps.Parameters.AddWithValue("@NumCompag", numCompag)
            cmdRtaeps.Parameters.AddWithValue("@Nit", nit)
            cmdRtaeps.Parameters.AddWithValue("@Entidad", entidad)
            cmdRtaeps.Parameters.AddWithValue("@FechaPago", fechaPago)
            Dim rowsAffectedRtaeps As Integer = cmdRtaeps.ExecuteNonQuery()
            InsertarLog("INFO",
           $"NUMCOMPAG {numCompag} asignado a {rowsAffectedHispagos} registros en HISPAGOS y {rowsAffectedRtaeps} registros en RTAEPS para NIT {nit}",
           Session("usuario").ToString(),
           "ActualizarNumCompag",
           Nothing)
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
                           "AND RT.OBSERV = @Entidad"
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
                         "AND RT.OBSERV = @Entidad"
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