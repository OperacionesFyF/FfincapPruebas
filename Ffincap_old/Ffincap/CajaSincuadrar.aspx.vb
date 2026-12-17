Imports System.Data.SqlClient
Imports System.Diagnostics
Imports System.Globalization
Imports System.IO
Imports ClosedXML.Excel
Public Class CajaSincuadrar
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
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
                CargarFiltros()
                Session("ModoEdicion") = Nothing
            End If

            inicializarAdvertencia()
            inicializarError()
            inicializarExito()

            ' Mostrar mensajes pendientes guardados antes del Redirect (PRG)
            If Session("MensajeExito") IsNot Nothing Then
                reportarExito(Session("MensajeExito").ToString())
                Session("MensajeExito") = Nothing
            End If
            If Session("MensajeAdvertencia") IsNot Nothing Then
                reportarAdvertencia(Session("MensajeAdvertencia").ToString())
                Session("MensajeAdvertencia") = Nothing
            End If
            If Session("MensajeError") IsNot Nothing Then
                reportarError(Session("MensajeError").ToString())
                Session("MensajeError") = Nothing
            End If

            ' Refrescar grilla cuando sea necesario
            If Not IsPostBack OrElse Session("RefrescarGrilla") IsNot Nothing Then
                cargarListadoCargaPagos()
                Session("RefrescarGrilla") = Nothing
            End If

            ' Restaurar botón y modal según modo edición persistente
            If Session("ModoEdicion") IsNot Nothing AndAlso Session("ModoEdicion").ToString().Trim() <> "" Then
                btnGuardarCaja.Text = "Actualizar"
                btnCancelar.Visible = True
                btnGuardarCaja.CommandArgument = Session("ModoEdicion").ToString()
                AplicarModalEdicion(True)
            Else
                AplicarModalEdicion(False)
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    ''' <summary>
    ''' Activa o desactiva la presentación del formulario como ventana modal.
    ''' </summary>
    Private Sub AplicarModalEdicion(activo As Boolean)
        overlayEdicion.Visible = activo
        cajaForm.Attributes("class") = If(activo, "cajaOpaca modal-edicion", "cajaOpaca")
    End Sub

    Protected Sub btnCancelar_Click(sender As Object, e As EventArgs) Handles btnCancelar.Click
        Session("ModoEdicion") = Nothing
        Response.Redirect(Request.RawUrl, False)
        Context.ApplicationInstance.CompleteRequest()
    End Sub

    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
            cargarListadoCargaPagos()
        Catch ex As Exception
            reportarErrorDos(ex.Message)
        End Try
    End Sub

    Private Sub cargarListadoCargaPagos()
        Try
            Dim dt As DataTable = ObtenerPagosFiltrados()
            Me.grdConfi.DataSource = dt
            Me.grdConfi.DataBind()
            Me.grdConfi.Visible = True
        Catch ex As Exception
            reportarError("Error en cargarListadoCargaPagos: " & ex.Message)
            Me.grdConfi.Visible = False
        End Try
    End Sub

    ''' <summary>Consulta TESORERIA_CONFLICTO aplicando los filtros del buscador (los vacíos se ignoran).</summary>
    Private Function ObtenerPagosFiltrados() As DataTable
        Dim sb As New StringBuilder(
        "SELECT RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO " &
        "FROM " & database & "..TESORERIA_CONFLICTO WHERE activo = 1")

        Dim dt As New DataTable()
        Using con As New SqlConnection(connectionString)
            Using cmd As New SqlCommand()
                cmd.Connection = con

                Dim nit As Long
                If Long.TryParse(ddlFiltroEmpresa.SelectedValue, nit) Then
                    sb.Append(" AND NIT = @nit")
                    cmd.Parameters.AddWithValue("@nit", nit)
                End If

                If Not String.IsNullOrEmpty(ddlFiltroEntidad.SelectedValue) Then
                    sb.Append(" AND NOMBRE_ENTIDAD = @entidad")
                    cmd.Parameters.AddWithValue("@entidad", ddlFiltroEntidad.SelectedValue)
                End If

                Dim fecha As DateTime
                If DateTime.TryParse(txtFiltroFecha.Text.Trim(), fecha) Then
                    sb.Append(" AND CAST(FECHA_PAGO AS DATE) = @fecha")
                    cmd.Parameters.AddWithValue("@fecha", fecha.Date)
                End If

                Dim valor As Decimal
                If Decimal.TryParse(txtFiltroValor.Text.Trim(), NumberStyles.Number,
                                CultureInfo.GetCultureInfo("es-CO"), valor) Then
                    sb.Append(" AND VALOR_PAGADO = @valor")
                    cmd.Parameters.AddWithValue("@valor", valor)
                End If

                sb.Append(" ORDER BY FECHA_PAGO DESC")
                cmd.CommandText = sb.ToString()

                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        Return dt
    End Function

    Private Sub CargarFiltros()
        Try
            Using con As New SqlConnection(connectionString)
                con.Open()

                Using cmd As New SqlCommand("SELECT EMPRESA, NIT FROM EMPRESAS ORDER BY EMPRESA", con)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        ddlFiltroEmpresa.DataSource = reader
                        ddlFiltroEmpresa.DataTextField = "EMPRESA"
                        ddlFiltroEmpresa.DataValueField = "NIT"
                        ddlFiltroEmpresa.DataBind()
                    End Using
                End Using

                Using cmd As New SqlCommand(
                "SELECT UPPER(NOMBRE_EPS) AS ENTIDAD FROM EPSS " &
                "UNION SELECT UPPER(NOMBRE_ARL) FROM ARLS ORDER BY ENTIDAD", con)
                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        ddlFiltroEntidad.DataSource = reader
                        ddlFiltroEntidad.DataTextField = "ENTIDAD"
                        ddlFiltroEntidad.DataValueField = "ENTIDAD"
                        ddlFiltroEntidad.DataBind()
                    End Using
                End Using
            End Using
            ddlFiltroEmpresa.Items.Insert(0, New ListItem("Todas", ""))
            ddlFiltroEntidad.Items.Insert(0, New ListItem("Todas", ""))
        Catch ex As Exception
            reportarError("Error al cargar filtros: " & ex.Message)
        End Try
    End Sub

    Private Function FiltrosValidos() As Boolean
        Dim tmp As DateTime
        If txtFiltroFecha.Text.Trim() <> "" AndAlso Not DateTime.TryParse(txtFiltroFecha.Text.Trim(), tmp) Then
            reportarError("La fecha del filtro no es válida.")
            Return False
        End If
        Dim v As Decimal
        If txtFiltroValor.Text.Trim() <> "" AndAlso
       Not Decimal.TryParse(txtFiltroValor.Text.Trim(), NumberStyles.Number,
                            CultureInfo.GetCultureInfo("es-CO"), v) Then
            reportarError("El valor del filtro no es válido (ej: 73.273,50).")
            Return False
        End If
        Return True
    End Function

    Protected Sub btnBuscar_Click(sender As Object, e As EventArgs) Handles btnBuscar.Click
        If Not FiltrosValidos() Then Return
        grdConfi.PageIndex = 0
        cargarListadoCargaPagos()
    End Sub

    Protected Sub btnLimpiar_Click(sender As Object, e As EventArgs) Handles btnLimpiar.Click
        ddlFiltroEmpresa.SelectedIndex = 0
        ddlFiltroEntidad.SelectedIndex = 0
        txtFiltroFecha.Text = ""
        txtFiltroValor.Text = ""
        grdConfi.PageIndex = 0
        cargarListadoCargaPagos()
    End Sub

    Protected Sub btnExcel_Click(sender As Object, e As EventArgs) Handles btnExcel.Click
        Try
            If Not FiltrosValidos() Then Return

            Dim dt As DataTable = ObtenerPagosFiltrados()
            If dt.Rows.Count = 0 Then
                reportarAdvertencia("No hay datos para exportar con los filtros actuales.")
                Return
            End If

            Using wb As New XLWorkbook()
                Dim ws = wb.Worksheets.Add("Recibos")

                ws.Cell(1, 1).Value = "RECIBO CAJA"
                ws.Cell(1, 2).Value = "NIT"
                ws.Cell(1, 3).Value = "NOMBRE ENTIDAD"
                ws.Cell(1, 4).Value = "FECHA PAGO"
                ws.Cell(1, 5).Value = "VALOR PAGADO"
                ws.Range(1, 1, 1, 5).Style.Font.Bold = True
                ws.Range(1, 1, 1, 5).Style.Fill.BackgroundColor = XLColor.LightGray

                Dim fila As Integer = 2
                For Each r As DataRow In dt.Rows
                    ws.Cell(fila, 1).Value = r("RECIBO_CAJA").ToString()
                    ws.Cell(fila, 2).Value = Convert.ToInt64(r("NIT"))
                    ws.Cell(fila, 3).Value = r("NOMBRE_ENTIDAD").ToString()
                    ws.Cell(fila, 4).Value = Convert.ToDateTime(r("FECHA_PAGO")).Date
                    ws.Cell(fila, 5).Value = Convert.ToDecimal(r("VALOR_PAGADO"))
                    fila += 1
                Next

                ws.Column(2).Style.NumberFormat.Format = "#,##0"
                ws.Column(4).Style.NumberFormat.Format = "dd/MM/yyyy"
                ws.Column(5).Style.NumberFormat.Format = "#,##0.00"
                ws.Columns().AdjustToContents()

                Using ms As New MemoryStream()
                    wb.SaveAs(ms)
                    Response.Clear()
                    Response.Buffer = True
                    Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    Response.AddHeader("Content-Disposition",
                    "attachment; filename=Recibos_" & DateTime.Now.ToString("yyyyMMdd_HHmmss") & ".xlsx")
                    Response.BinaryWrite(ms.ToArray())
                    Response.Flush()
                    Response.SuppressContent = True
                    Context.ApplicationInstance.CompleteRequest()
                End Using
            End Using

        Catch ex As Exception
            reportarError("Error al generar Excel: " & ex.Message)
        End Try
    End Sub

#End Region

#Region "Validaciones"

    Private Function ValidarCamposObligatorios() As Boolean

        If String.IsNullOrEmpty(ddlEPS.SelectedValue) AndAlso String.IsNullOrEmpty(ddlARL.SelectedValue) Then
            reportarError("Debe seleccionar una EPS o una ARL")
            Return False
        End If

        If Not String.IsNullOrEmpty(ddlEPS.SelectedValue) AndAlso Not String.IsNullOrEmpty(ddlARL.SelectedValue) Then
            reportarError("No puede seleccionar EPS y ARL al mismo tiempo")
            Return False
        End If

        If String.IsNullOrEmpty(ddlEMPRESA.SelectedValue) Then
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

        Dim textoValor As String = txtValor.Text.Trim()
        If String.IsNullOrEmpty(textoValor) Then
            reportarError("Debe ingresar el Valor Pagado")
            Return False
        End If

        ' Un punto sin coma solo es válido como separador de miles (grupos de 3 dígitos)
        If textoValor.Contains(".") AndAlso Not textoValor.Contains(",") Then
            If textoValor.Split("."c).Last().Length <> 3 Then
                reportarError("Formato de valor inválido. Use coma para decimales (ej: 73.273,50).")
                Return False
            End If
        End If

        Dim valor As Decimal
        If Not Decimal.TryParse(textoValor, NumberStyles.Number,
                            CultureInfo.GetCultureInfo("es-CO"), valor) Then
            reportarError("El Valor Pagado debe ser un número válido")
            Return False
        End If

        If valor <= 0 Then
            reportarError("El Valor Pagado debe ser mayor a cero")
            Return False
        End If

        If String.IsNullOrEmpty(txtRecibocaja.Text.Trim()) Then
            reportarError("Debe ingresar el Recibo de Caja")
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
                Dim sqlLocal As String = "SELECT UPPER(NOMBRE_ARL) AS NOMBRE_ARL FROM ARLS ORDER BY NOMBRE_ARL"
                Dim cmd As New SqlCommand(sqlLocal, con)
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
            reportarError("Error al cargar ARL: " & ex.Message)
        End Try
    End Sub

    Private Sub CargarEPS()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sqlLocal As String = "SELECT UPPER(NOMBRE_EPS) AS NOMBRE_EPS FROM EPSS ORDER BY NOMBRE_EPS"
                Dim cmd As New SqlCommand(sqlLocal, con)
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
                Dim sqlLocal As String = "SELECT EMPRESA, NIT FROM EMPRESAS ORDER BY EMPRESA"
                Dim cmd As New SqlCommand(sqlLocal, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEMPRESA.DataSource = reader
                ddlEMPRESA.DataTextField = "EMPRESA"
                ddlEMPRESA.DataValueField = "NIT"
                ddlEMPRESA.DataBind()
                reader.Close()
            End Using
            ddlEMPRESA.Items.Insert(0, New ListItem("Empresa", ""))
        Catch ex As Exception
            reportarError("Error al cargar Empresas: " & ex.Message)
        End Try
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
            If Not ValidarCamposObligatorios() Then Return

            ' ── Parse fecha ────────────────────────────────────────────
            Dim fechaPago As DateTime
            If Not DateTime.TryParseExact(txtFechaPago.Text.Trim(),
                                          {"dd/MM/yyyy", "d/MM/yyyy", "yyyy-MM-dd"},
                                          CultureInfo.GetCultureInfo("es-CO"),
                                          DateTimeStyles.None, fechaPago) Then
                If Not DateTime.TryParse(txtFechaPago.Text.Trim(),
                                         CultureInfo.GetCultureInfo("es-CO"),
                                         DateTimeStyles.None, fechaPago) Then
                    reportarError("La Fecha de Pago no es válida.")
                    Return
                End If
            End If

            ' ── Parse valor ────────────────────────────────────────────
            Dim valor As Decimal
            If Not Decimal.TryParse(txtValor.Text.Trim(), NumberStyles.Number,
                                    CultureInfo.GetCultureInfo("es-CO"), valor) Then
                reportarError("El Valor Pagado no es un número válido.")
                Return
            End If

            Dim recibo As String = txtRecibocaja.Text.Trim()
            Dim nit As Long
            If Not Long.TryParse(ddlEMPRESA.SelectedValue.Trim(), nit) Then
                reportarError("El NIT seleccionado no es válido.")
                Return
            End If

            ' ── Entidad (EPS o ARL) ────────────────────────────────────
            Dim nombreEntidad As String
            If ddlEPS.SelectedValue <> "" AndAlso ddlARL.SelectedValue <> "" Then
                reportarError("No puede seleccionar EPS y ARL al mismo tiempo.")
                Return
            ElseIf ddlEPS.SelectedValue <> "" Then
                nombreEntidad = ddlEPS.SelectedValue.Trim()
            ElseIf ddlARL.SelectedValue <> "" Then
                nombreEntidad = ddlARL.SelectedValue.Trim()
            Else
                reportarError("Debe seleccionar una EPS o una ARL.")
                Return
            End If

            Dim usuario As String = If(String.IsNullOrEmpty(CStr(Session("usuario"))), "SISTEMA", CStr(Session("usuario")))
            Dim modoEdicion As String = TryCast(Session("ModoEdicion"), String)

            Using con As New SqlConnection(connectionString)
                con.Open()

                If Not String.IsNullOrEmpty(modoEdicion) Then
                    ' ══════════ MODO EDICIÓN (UPDATE) ══════════
                    If recibo <> modoEdicion Then
                        Using cmdDup As New SqlCommand(
                            $"SELECT COUNT(*) FROM {database}..TESORERIA_CONFLICTO WHERE RECIBO_CAJA = @r AND activo = 1", con)
                            cmdDup.Parameters.AddWithValue("@r", recibo)
                            If Convert.ToInt32(cmdDup.ExecuteScalar()) > 0 Then
                                reportarError($"El recibo '{recibo}' ya existe en otro registro.")
                                Return
                            End If
                        End Using
                    End If

                    Dim sqlUpdate As String =
                        $"UPDATE {database}..TESORERIA_CONFLICTO SET " &
                        "NIT = @nit, FECHA_PAGO = @fecha, NOMBRE_ENTIDAD = @entidad, " &
                        "VALOR_PAGADO = @valor, RECIBO_CAJA = @reciboNuevo " &
                        "WHERE RECIBO_CAJA = @reciboOriginal AND activo = 1"

                    Using cmd As New SqlCommand(sqlUpdate, con)
                        cmd.Parameters.AddWithValue("@nit", nit)
                        cmd.Parameters.AddWithValue("@fecha", fechaPago)
                        cmd.Parameters.AddWithValue("@entidad", nombreEntidad)
                        cmd.Parameters.AddWithValue("@valor", valor)
                        cmd.Parameters.AddWithValue("@reciboNuevo", recibo)
                        cmd.Parameters.AddWithValue("@reciboOriginal", modoEdicion)

                        Dim filas As Integer = cmd.ExecuteNonQuery()
                        If filas = 0 Then
                            Session("ModoEdicion") = Nothing
                            btnCancelar.Visible = False
                            btnGuardarCaja.Text = "Ingresar"
                            AplicarModalEdicion(False)
                            reportarError("El registro ya no existe o fue modificado por otro usuario.")
                            Return
                        End If
                    End Using

                    InsertarLog("INFO",
                        $"UPDATE caja - Recibo: {modoEdicion} → {recibo} | NIT: {nit} | Entidad: {nombreEntidad} | Valor: {valor}",
                        usuario, "EditarCaja")

                    Session("ModoEdicion") = Nothing
                    Session("MensajeExito") = "Registro actualizado correctamente."
                Else
                    ' ══════════ MODO NUEVO (INSERT) ══════════
                    Using cmdChk As New SqlCommand(
                        $"SELECT COUNT(*) FROM {database}..TESORERIA_CONFLICTO WHERE RECIBO_CAJA = @recibo AND activo = 1", con)
                        cmdChk.Parameters.AddWithValue("@recibo", recibo)
                        If Convert.ToInt32(cmdChk.ExecuteScalar()) > 0 Then
                            Session("MensajeAdvertencia") = $"El recibo de caja '{recibo}' ya existe. No se insertó un duplicado."
                            Session("RefrescarGrilla") = True
                            Response.Redirect(Request.RawUrl, False)
                            Context.ApplicationInstance.CompleteRequest()
                            Return
                        End If
                    End Using

                    Dim sqlInsert As String =
                        $"INSERT INTO {database}..TESORERIA_CONFLICTO " &
                        "(RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO, ACTIVO, FECHA_RESUELTA) " &
                        "VALUES (@recibo, @nit, @fecha, @entidad, @valor, 1, NULL)"

                    Using cmd As New SqlCommand(sqlInsert, con)
                        cmd.Parameters.AddWithValue("@recibo", recibo)
                        cmd.Parameters.AddWithValue("@nit", nit)
                        cmd.Parameters.AddWithValue("@fecha", fechaPago)
                        cmd.Parameters.AddWithValue("@entidad", nombreEntidad)
                        cmd.Parameters.AddWithValue("@valor", valor)
                        cmd.ExecuteNonQuery()
                    End Using

                    InsertarLog("INFO",
                        $"INSERT caja - Recibo: {recibo} | NIT: {nit} | Entidad: {nombreEntidad} | Valor: {valor}",
                        usuario, "GuardarCaja")

                    Session("MensajeExito") = "Registro guardado correctamente."
                End If
            End Using

            Session("RefrescarGrilla") = True

            ' Post/Redirect/Get: evita re-inserción con F5 (y cierra el modal)
            Response.Redirect(Request.RawUrl, False)
            Context.ApplicationInstance.CompleteRequest()

        Catch ex As Exception
            reportarError("Error al guardar en caja: " & ex.Message)
        End Try
    End Sub

    Private Sub InsertarLog(nivel As String,
                            mensaje As String,
                            usuario As String,
                            proceso As String,
                            Optional identificador As Long? = Nothing)
        Try
            Dim idValue As String = If(identificador.HasValue, identificador.Value.ToString(), "NULL")
            Dim usuarioSeguro As String = If(String.IsNullOrEmpty(usuario), "SISTEMA", usuario.Replace("'", "''"))
            Dim sqlLog As String =
                $"INSERT INTO {database}..logs " &
                "(log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                $"VALUES (N'{mensaje.Replace("'", "''")}', GETDATE(), " &
                $"N'{nivel}', N'{usuarioSeguro}', N'{proceso}', {idValue})"
            cls.Ejecutar(sqlLog)
        Catch
            ' No romper flujo principal si falla el log
        End Try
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

#Region "Acciones sobre la grilla (Editar / Eliminar)"

    Protected Sub grdConfi_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles grdConfi.RowCommand
        Try
            Dim recibo As String = Convert.ToString(e.CommandArgument)

            Select Case e.CommandName
                Case "Editar"
                    CargarParaEditar(recibo)
                    Return

                Case "Eliminar"
                    If EliminarRegistro(recibo) Then
                        If String.Equals(TryCast(Session("ModoEdicion"), String), recibo) Then
                            Session("ModoEdicion") = Nothing
                        End If
                        Session("MensajeExito") = $"Registro '{recibo}' eliminado correctamente."
                        Session("RefrescarGrilla") = True
                        Response.Redirect(Request.RawUrl, False)
                        Context.ApplicationInstance.CompleteRequest()
                    Else
                        cargarListadoCargaPagos()
                    End If
                    Return
            End Select

        Catch ex As Exception
            reportarError("Error en acción de grilla: " & ex.Message)
        End Try
    End Sub

    Private Sub CargarParaEditar(recibo As String)
        Try
            Dim sqlSel As String =
            $"SELECT RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO " &
            $"FROM {database}..TESORERIA_CONFLICTO " &
            "WHERE RECIBO_CAJA = @recibo AND activo = 1"

            Dim dt As New DataTable()
            Using con As New SqlConnection(connectionString)
                Using cmd As New SqlCommand(sqlSel, con)
                    cmd.Parameters.AddWithValue("@recibo", recibo)
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            If dt.Rows.Count = 0 Then
                reportarAdvertencia("No se encontró el registro a editar.")
                cargarListadoCargaPagos()
                Return
            End If

            Dim r = dt.Rows(0)

            txtRecibocaja.Text = r("RECIBO_CAJA").ToString()
            txtFechaPago.Text = Convert.ToDateTime(r("FECHA_PAGO")).ToString("yyyy-MM-dd")
            txtValor.Text = Convert.ToDecimal(r("VALOR_PAGADO")).ToString("N2", CultureInfo.GetCultureInfo("es-CO"))

            Dim nit As String = r("NIT").ToString()
            ddlEMPRESA.SelectedIndex = 0
            If ddlEMPRESA.Items.FindByValue(nit) IsNot Nothing Then
                ddlEMPRESA.SelectedValue = nit
            End If

            Dim entidad As String = r("NOMBRE_ENTIDAD").ToString()
            ddlEPS.SelectedIndex = 0
            ddlARL.SelectedIndex = 0

            If ddlEPS.Items.FindByValue(entidad) IsNot Nothing Then
                ddlEPS.SelectedValue = entidad
            ElseIf ddlARL.Items.FindByValue(entidad) IsNot Nothing Then
                ddlARL.SelectedValue = entidad
            End If

            ' Estado del modo edición
            Session("ModoEdicion") = recibo
            btnGuardarCaja.Text = "Actualizar"
            btnGuardarCaja.CommandArgument = recibo
            btnCancelar.Visible = True
            AplicarModalEdicion(True)



        Catch ex As Exception
            reportarError("Error al cargar para editar: " & ex.Message)
        End Try
    End Sub

    Private Function EliminarRegistro(recibo As String) As Boolean
        Try

            Dim sqlDel As String =
            $"UPDATE {database}..TESORERIA_CONFLICTO SET activo = 0 " &
            "WHERE RECIBO_CAJA = @recibo AND activo = 1"

            Dim filas As Integer
            Using con As New SqlConnection(connectionString)
                Using cmd As New SqlCommand(sqlDel, con)
                    cmd.Parameters.AddWithValue("@recibo", recibo)
                    con.Open()
                    filas = cmd.ExecuteNonQuery()
                End Using
            End Using

            If filas = 0 Then
                reportarAdvertencia($"El registro '{recibo}' ya no existe o ya fue eliminado.")
                Return False
            End If

            InsertarLog("INFO",
            $"DELETE lógico caja - Recibo: {recibo}",
            If(String.IsNullOrEmpty(CStr(Session("usuario"))), "SISTEMA", CStr(Session("usuario"))),
            "EliminarCaja")

            Return True

        Catch ex As Exception
            reportarError("Error al eliminar: " & ex.Message)
            Return False
        End Try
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

    Private Sub reportarErrorDos(ByVal pi_sError As String)
        Try
            Me.lblErrorDos.Text = pi_sError
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
        Catch ex As Exception
            Me.lblErrorDos.Text = ex.Message
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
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