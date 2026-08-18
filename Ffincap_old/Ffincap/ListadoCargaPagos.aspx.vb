Imports System.Data.SqlClient
Imports System.IO
Public Class ListadoCargaPagos
    Inherits System.Web.UI.Page


#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

    ' ============================================================
    ' MÉTODO DE AUDITORÍA PARA REGISTRAR ACCIONES
    ' ============================================================
    Private Sub RegistrarAccionUsuario(accion As String, Optional cantidad As Integer = 1)
        Try
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "ANONIMO")
            Dim fechaHoy As Date = Date.Today

            Dim columna As String = ""

            Select Case accion
                ' === CARGAS DE ARCHIVOS ===
                Case "PAGOS_CARGADOS_TOTAL" : columna = "CANT_PAGOS_CARGADOS_TOTAL"

                ' === PROCESAMIENTO ===
                Case "PAGOS_PROCESADOS_OK" : columna = "CANT_PAGOS_PROCESADOS_OK"

                ' === CAMBIOS DE ESTADO ===
                Case "ESTADO_1" : columna = "CANT_ESTADO_1"
                Case "ESTADO_2" : columna = "CANT_ESTADO_2"
                Case "ESTADO_3" : columna = "CANT_ESTADO_3"
                Case "ESTADO_4" : columna = "CANT_ESTADO_4"
                Case "ESTADO_5" : columna = "CANT_ESTADO_5"
                Case "ESTADO_6" : columna = "CANT_ESTADO_6"
                Case "ESTADO_7" : columna = "CANT_ESTADO_7"
                Case "ESTADO_9" : columna = "CANT_ESTADO_9"
                Case "ESTADO_10" : columna = "CANT_ESTADO_10"
                Case "ESTADO_11" : columna = "CANT_ESTADO_11"
                Case "ESTADO_12" : columna = "CANT_ESTADO_12"
                Case "ESTADO_14" : columna = "CANT_ESTADO_14"

                ' === OTRAS ===
                Case "REGISTRO_NUEVO" : columna = "CANT_REGISTROS_NUEVOS"
                Case "ACTUALIZACION" : columna = "CANT_ACTUALIZACIONES"
                Case "PDF_SUBIDO" : columna = "CANT_PDF_SUBIDOS"
                Case "PDF_DESCARGADO" : columna = "CANT_PDF_DESCARGADOS"

                Case Else : Return
            End Select

            Dim sqlAud As String = $"
                IF EXISTS (SELECT 1 FROM AUDITORIA_ACCIONES_USUARIO 
                           WHERE USUARIO = @usuario AND FECHA = @fecha)
                BEGIN
                    UPDATE AUDITORIA_ACCIONES_USUARIO 
                    SET 
                        {columna} = {columna} + @cantidad,
                        TOTAL_ACCIONES = TOTAL_ACCIONES + @cantidad,
                        ULTIMA_ACTUALIZACION = SWITCHOFFSET(GETDATE(), '-05:00')
                    WHERE USUARIO = @usuario AND FECHA = @fecha
                END
                ELSE
                BEGIN
                    INSERT INTO AUDITORIA_ACCIONES_USUARIO (
                        USUARIO, FECHA, {columna}, TOTAL_ACCIONES, ULTIMA_ACTUALIZACION
                    )
                    VALUES (@usuario, @fecha, @cantidad, @cantidad, SWITCHOFFSET(GETDATE(), '-05:00'))
                END
            "

            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@usuario", usuario))
            parametros.Add(New SqlParameter("@fecha", fechaHoy))
            parametros.Add(New SqlParameter("@cantidad", cantidad))
            cls.EjecutarConParametros(sqlAud, parametros)

        Catch ex As Exception
            ' Log silencioso
        End Try
    End Sub
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                cargarListado()
                CargarEstado()
                CargarNI()
                CargarEntidad()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnBusqueda_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBusqueda.Click
        Try
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub CargarNI()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT DISTINCT E.EMPRESA " &
                               "FROM " & database & "..EMPRESAS E " &
                               "INNER JOIN " & database & "..PAGOS_RESULTADO_CARGA P ON E.NIT = P.NIT " &
                               "ORDER BY E.EMPRESA"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEMPRESA.DataSource = reader
                ddlEMPRESA.DataTextField = "EMPRESA"
                ddlEMPRESA.DataValueField = "EMPRESA"
                ddlEMPRESA.DataBind()
                reader.Close()
            End Using
            ddlEMPRESA.Items.Insert(0, New ListItem("--Seleccionar Empresa--", ""))
        Catch ex As Exception
            reportarError("Error al cargar Empresas: " & ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            sql = "SELECT " &
        "P.ID, " &
        "P.NIT, " &
        "P.NO_RADICACION, " &
        "P.NUMERO_IDENTIFICACION, " &
        "P.FECHA_INICIO, " &
        "P.FECHA_FIN, " &
        "P.DIAS_RECONOCIDOS, " &
        "P.NO_AUTORIZADOR, " &
        "P.VALOR_PAGADO, " &
        "P.FECHA_PAGO, " &
        "P.OBSERVACION_EPS_ARL, " &
        "P.RC_NO_COMPROBANTE_PAGO, " &
        "P.ESTADO_CARGA, " &
        "R.ORIGEN_ENFERMEDAD, " &
        "R.ESTADO_INCAPACIDAD " &
      "FROM " & database & "..PAGOS_RESULTADO_CARGA P " &
      "LEFT JOIN " & database & "..RADICACIONES R " &
        "ON R.NO_RADICACION = P.NO_RADICACION " &
        "AND R.FECHA_INICIO_INCAPACIDAD = CAST(P.FECHA_INICIO AS DATE) " &
        "AND R.FECHA_FIN_INCAPACIDAD = CAST(P.FECHA_FIN AS DATE) "
            ds = cls.CrearDS(sql)
            grdConfi.DataSource = ds
            grdConfi.DataBind()
            cargarResumen(ds)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub CargarEstado()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT ESTADO_CARGA FROM PAGOS_RESULTADO_CARGA GROUP BY ESTADO_CARGA ORDER BY COUNT(*) DESC"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEstado.DataSource = reader
                ddlEstado.DataTextField = "ESTADO_CARGA"
                ddlEstado.DataValueField = "ESTADO_CARGA"
                ddlEstado.DataBind()
                reader.Close()
            End Using
            ddlEstado.Items.Insert(0, New ListItem("--Seleccionar ESTADO--", ""))
        Catch ex As Exception
            reportarError("Error al cargar ESTADO " & ex.Message)
        End Try
    End Sub
    Private Sub CargarEntidad()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT OBSERVACION_EPS_ARL FROM PAGOS_RESULTADO_CARGA GROUP BY OBSERVACION_EPS_ARL ORDER BY COUNT(*) DESC"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlentidad.DataSource = reader
                ddlentidad.DataTextField = "OBSERVACION_EPS_ARL"
                ddlentidad.DataValueField = "OBSERVACION_EPS_ARL"
                ddlentidad.DataBind()
                reader.Close()
            End Using
            ddlentidad.Items.Insert(0, New ListItem("--Seleccionar Entidad--", ""))
        Catch ex As Exception
            reportarError("Error al cargar EntidadO: " & ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            Dim nitEmpresa As String = ""
            If Me.ddlEMPRESA.SelectedValue.Trim() <> "" Then
                Dim queryNit As String = "SELECT NIT FROM " & database & "..EMPRESAS WHERE EMPRESA = '" & Me.ddlEMPRESA.SelectedValue.Trim() & "' "
                Dim dsNit As DataSet = cls.CrearDS(queryNit)
                If dsNit.Tables(0).Rows.Count > 0 Then
                    nitEmpresa = dsNit.Tables(0).Rows(0)("NIT").ToString().Trim()
                End If
            End If
            queryInicio = "SELECT " &
    "P.ID, P.NIT, P.NO_RADICACION, P.NUMERO_IDENTIFICACION, " &
    "P.FECHA_INICIO, P.FECHA_FIN, P.DIAS_RECONOCIDOS, P.NO_AUTORIZADOR, " &
    "P.VALOR_PAGADO, P.FECHA_PAGO, P.OBSERVACION_EPS_ARL, " &
    "P.RC_NO_COMPROBANTE_PAGO, P.ESTADO_CARGA, " &
    "R.ORIGEN_ENFERMEDAD, R.ESTADO_INCAPACIDAD " &
    "FROM " & database & "..PAGOS_RESULTADO_CARGA P " &
    "LEFT JOIN " & database & "..RADICACIONES R " &
    "ON R.NO_RADICACION = P.NO_RADICACION " &
    "AND R.FECHA_INICIO_INCAPACIDAD = TRY_CAST(P.FECHA_INICIO AS DATE) " &
    "AND R.FECHA_FIN_INCAPACIDAD = TRY_CAST(P.FECHA_FIN AS DATE) " &
    "AND P.NIT = R.NIT " &
    "AND P.NUMERO_IDENTIFICACION = R.NUMERO_IDENTIFICACION " &
    "WHERE 1=1 " &
    "AND (R.ESTADO_INCAPACIDAD NOT IN (8,6) OR R.ESTADO_INCAPACIDAD IS NULL) "
            queryInicioBase = queryInicio
            If nitEmpresa <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.NIT = '" & nitEmpresa & "' "
            End If
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If

            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.FECHA_INICIO = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.ddlEstado.SelectedValue.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.ESTADO_CARGA = '" & Me.ddlEstado.SelectedValue.Trim() & "' "
            End If
            If Me.ddlentidad.SelectedValue.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.OBSERVACION_EPS_ARL = '" & Me.ddlentidad.SelectedValue.Trim() & "' "
            End If
            ds = cls.CrearDS(queryInicio)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()
            Dim whereParaResumen As String = queryInicio.Substring(queryInicio.IndexOf("WHERE"))
            cargarResumen(ds)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCambiarNit_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(13).Text
            Dim Nit As String = filaSeleccionar.Cells(1).Text
            Dim noRadicacion As String = filaSeleccionar.Cells(2).Text
            If estadoCarga = "Nit diferente" Then
                sql = $"UPDATE {database}..RADICACIONES " &
              $"SET NIT = '{Nit}' " &
              $"WHERE NO_RADICACION = '{noRadicacion}' "
                cls.Ejecutar(sql)
                reportarExito("Se actualizó el nit para la incacidad: " & noRadicacion)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCrearIncapacidad_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(14).Text

            Session("nitempresaC") = filaSeleccionar.Cells(1).Text
            Session("cargaNumIdentificacion") = filaSeleccionar.Cells(3).Text
            Session("cargaFecInicia") = filaSeleccionar.Cells(4).Text
            Session("cargaFecFinal") = filaSeleccionar.Cells(5).Text

            Dim fechaPagoText As String = filaSeleccionar.Cells(10).Text
            Dim fechaPago As DateTime
            Dim formatos() As String = {"dd/MM/yyyy", "yyyy-MM-dd", "d/MM/yyyy"}
            Dim cultura As Globalization.CultureInfo = Globalization.CultureInfo.InvariantCulture

            If DateTime.TryParseExact(fechaPagoText, formatos, cultura,
                                   Globalization.DateTimeStyles.None, fechaPago) Then
                Session("FecPago") = fechaPago.ToString("yyyy-MM-dd")
            Else
                Session("FecPago") = fechaPagoText
            End If

            If estadoCarga = "No existe incap" OrElse estadoCarga = "Doble Pago" Then
                Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=listadoCargaPagosN", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function obtenerFilaEstado(sender As Object, ByRef fila As GridViewRow, ByRef estado As String) As Boolean
        Dim boton As ImageButton = CType(sender, ImageButton)
        Dim celda As TableCell = boton.Parent
        fila = CType(celda.Parent, GridViewRow)
        estado = fila.Cells(14).Text
        Return True
    End Function
    Protected Sub imgbttCargar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila As GridViewRow = Nothing
            Dim estado As String = ""
            If Not obtenerFilaEstado(sender, fila, estado) Then
                reportarError("No se pudo obtener la fila")
                Exit Sub
            End If
            Dim numRadicacion As String = fila.Cells(2).Text
            sql = $"SELECT ESTADO_INCAPACIDAD 
                FROM {database}..RADICACIONES 
                WHERE NO_RADICACION = '{numRadicacion}'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontró la radicación")
                myModal.Style("display") = "none"
                Exit Sub
            End If
            Dim ESTADO_INCAPACIDAD As String = ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString()
            Me.hdfAccionModal.Value = "ACTUALIZAR"
            If estado = "Fechas diferentes" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Fechas diferentes"
                textoContenModal.InnerText = $"¿Desea conservar las fechas de la incapacidad {numRadicacion}?"
                hdfNumRadicado.Value = numRadicacion
                hdfId.Value = grdConfi.DataKeys(fila.RowIndex).Values(0).ToString()
                Exit Sub
            End If
            If estado = "Pago ya reportado" Then
                Dim nit As String = fila.Cells(1).Text
                Dim observacion As String = fila.Cells(11).Text
                sql = $"SELECT TOP 1 TC.RECIBO_CAJA, TC.VALOR_PAGADO, TC.FECHA_PAGO, TC.NOMBRE_ENTIDAD " &
                        $"FROM {database}..TESORERIA_CONFLICTO TC " &
                        $"WHERE TC.ACTIVO = 1 " &
                        $"AND TC.NIT = {nit} " &
                        $"AND TC.NOMBRE_ENTIDAD = '{observacion}' " &
                        $"AND ABS(DATEDIFF(DAY, TC.FECHA_PAGO, " &
                        $"    (SELECT MAX(CAST(P.FECHA_PAGO AS DATE)) " &
                        $"     FROM {database}..PAGOS_RESULTADO_CARGA P " &
                        $"     WHERE P.NIT = '{nit}' " &
                        $"     AND P.OBSERVACION_EPS_ARL = '{observacion}'))) <= 10 " &
                        $"ORDER BY ABS(DATEDIFF(DAY, TC.FECHA_PAGO, " &
                        $"    (SELECT MAX(CAST(P.FECHA_PAGO AS DATE)) " &
                        $"     FROM {database}..PAGOS_RESULTADO_CARGA P " &
                        $"     WHERE P.NIT = '{nit}' " &
                        $"     AND P.OBSERVACION_EPS_ARL = '{observacion}'))) ASC "
                ds = cls.CrearDS(sql)
                Dim infoTesoreria As String = ""
                If ds.Tables(0).Rows.Count > 0 Then
                    Dim row = ds.Tables(0).Rows(0)
                    hdfReciboTesoreria.Value = row("RECIBO_CAJA").ToString()
                    infoTesoreria = "<table style='width:100%;border-collapse:collapse;margin-top:10px;font-size:13px;'>" &
                        "<tr style='background:#f0f0f0;'>" &
                        "<td style='padding:6px;border:1px solid #ccc;font-weight:bold;'>Recibo de Caja</td>" &
                        $"<td style='padding:6px;border:1px solid #ccc;'>{row("RECIBO_CAJA")}</td>" &
                        "</tr><tr>" &
                        "<td style='padding:6px;border:1px solid #ccc;font-weight:bold;'>Entidad</td>" &
                        $"<td style='padding:6px;border:1px solid #ccc;'>{row("NOMBRE_ENTIDAD")}</td>" &
                        "</tr><tr style='background:#f0f0f0;'>" &
                        "<td style='padding:6px;border:1px solid #ccc;font-weight:bold;'>Valor Pagado</td>" &
                        $"<td style='padding:6px;border:1px solid #ccc;'>${CDec(row("VALOR_PAGADO")):n0}</td>" &
                        "</tr><tr>" &
                        "<td style='padding:6px;border:1px solid #ccc;font-weight:bold;'>Fecha Pago</td>" &
                        $"<td style='padding:6px;border:1px solid #ccc;'>{CDate(row("FECHA_PAGO")):dd/MM/yyyy}</td>" &
                        "</tr></table>"
                Else
                    infoTesoreria = "<p style='color:red;'> No se encontró registro activo en Tesorería para este NIT y entidad.</p>"
                    hdfReciboTesoreria.Value = ""
                End If
                hdfNumRadicado.Value = numRadicacion
                hdfId.Value = grdConfi.DataKeys(fila.RowIndex).Values(0).ToString()
                hdfNit.Value = nit
                hdfObservacion.Value = observacion
                Me.hdfAccionModal.Value = "PAGO_REPORTADO"
                Dim contenidoModal As String =
                    "<p style='margin-bottom:8px;'>Este pago ya fue reportado en Tesorería.</p>" &
                    infoTesoreria &
                    "<p style='margin-top:12px;font-weight:bold;'>¿Confirma que se trata del mismo reporte?</p>"
                mostrarModal("Pago ya reportado", contenidoModal)
                Exit Sub
            End If
            If estado = "Nit diferente" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Nit diferentes"
                textoContenModal.InnerText = $"¿Desea conservar el nit que tiene la incapacidad {numRadicacion}?"
                hdfNumRadicado.Value = numRadicacion
                hdfId.Value = grdConfi.DataKeys(fila.RowIndex).Values(0).ToString()
                Exit Sub
            End If
            If estado = "Estado no permitido" AndAlso ESTADO_INCAPACIDAD = "7" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Estado no permitido"
                textoContenModal.InnerText = $"¿Desea agregar un nuevo pago a la incapacidad {numRadicacion} que está en estado 7?"
                hdfNumRadicado.Value = numRadicacion
                hdfId.Value = grdConfi.DataKeys(fila.RowIndex).Values(0).ToString()
                Exit Sub
            End If
            If estado = "Doble Pago" AndAlso ESTADO_INCAPACIDAD = "7" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Doble Pago"
                textoContenModal.InnerText = $"¿Acepta este doble pago con numero de radicacion {numRadicacion} que está en estado 7?"
                hdfNumRadicado.Value = numRadicacion
                hdfId.Value = grdConfi.DataKeys(fila.RowIndex).Values(0).ToString()
                Exit Sub
            End If
            If estado = "Menores dias pagados" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Menores dias pagados"
                textoContenModal.InnerText = $"¿Acepta que este  pago con numero de radicacion {numRadicacion} sea menores dias pagados?"
                hdfNumRadicado.Value = numRadicacion
                hdfId.Value = grdConfi.DataKeys(fila.RowIndex).Values(0).ToString()
                Exit Sub
            End If
            If estado = "Menor valor pagado" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Menor valor pagado"
                textoContenModal.InnerText = $"¿Acepta que este  pago con numero de radicacion {numRadicacion} sea menor valor pagado?"
                hdfNumRadicado.Value = numRadicacion
                hdfId.Value = grdConfi.DataKeys(fila.RowIndex).Values(0).ToString()
                Exit Sub
            End If
            If estado = "Mayores dias pagados" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Mayores dias pagados"
                textoContenModal.InnerText = $"¿Acepta que este  pago con numero de radicacion {numRadicacion} sea Mayores dias pagados?"
                hdfNumRadicado.Value = numRadicacion
                hdfId.Value = grdConfi.DataKeys(fila.RowIndex).Values(0).ToString()

                Exit Sub
            End If
            If estado = "Prevaladicacion" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Prevaladicacion"
                textoContenModal.InnerText = $"¿Acepta que este  pago con numero de radicacion {numRadicacion} este en Prevaladicacion?"
                hdfNumRadicado.Value = numRadicacion
                hdfId.Value = grdConfi.DataKeys(fila.RowIndex).Values(0).ToString()

                Exit Sub
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttAsociar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim boton As ImageButton = CType(sender, ImageButton)
            Dim celda As TableCell = boton.Parent
            Dim fila As GridViewRow = CType(celda.Parent, GridViewRow)
            hdfIdAsociar.Value = grdConfi.DataKeys(fila.RowIndex).Values(0).ToString()
            hdfNitAsociar.Value = fila.Cells(1).Text
            hdfNumIdentAsociar.Value = fila.Cells(3).Text
            hdfFecIniAsociar.Value = fila.Cells(4).Text
            hdfFecFinAsociar.Value = fila.Cells(5).Text
            hdfEstadoCargaAsociar.Value = fila.Cells(14).Text
            txtNuevoNoRadicacion.Text = ""
            textoResultadoAsociar.InnerHtml = ""
            btnConfirmarAsociar.Visible = False
            myModalAsociar.Style("display") = "block"
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnBuscarAsociar_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim nuevoRad As String = txtNuevoNoRadicacion.Text.Trim()
            If String.IsNullOrWhiteSpace(nuevoRad) Then
                textoResultadoAsociar.InnerHtml = "<p style='color:red;'>Debe ingresar un número de radicación.</p>"
                btnConfirmarAsociar.Visible = False
                Exit Sub
            End If
            Dim nit As String = hdfNitAsociar.Value
            Dim numIdent As String = hdfNumIdentAsociar.Value
            Dim fecIni As String = ""
            Dim fecFin As String = ""
            Dim dtTemp As DateTime
            If DateTime.TryParse(hdfFecIniAsociar.Value, dtTemp) Then
                fecIni = dtTemp.ToString("yyyy-MM-dd")
            End If
            If DateTime.TryParse(hdfFecFinAsociar.Value, dtTemp) Then
                fecFin = dtTemp.ToString("yyyy-MM-dd")
            End If
            Dim sqlBuscar As String = $"SELECT TOP 1 NUMRAD, NO_RADICACION, NIT, NUMERO_IDENTIFICACION, " &
                                  $"FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, ESTADO_INCAPACIDAD " &
                                  $"FROM {database}..RADICACIONES " &
                                  $"WHERE NO_RADICACION = '{nuevoRad}'"
            Dim dsRad As DataSet = cls.CrearDS(sqlBuscar)
            If dsRad.Tables(0).Rows.Count = 0 Then
                textoResultadoAsociar.InnerHtml = "<p style='color:red;'>No se encontró ninguna radicación con ese número.</p>"
                btnConfirmarAsociar.Visible = False
                Exit Sub
            End If
            Dim row = dsRad.Tables(0).Rows(0)
            Dim fecIniRad As String = CDate(row("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd")
            Dim fecFinRad As String = CDate(row("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd")
            Dim estadoIncap As String = row("ESTADO_INCAPACIDAD").ToString()
            Dim nuevoCargaEstado As String = ""
            Dim colorEstado As String = "green"
            Dim mensajeEstado As String = ""
            If fecIniRad = fecIni AndAlso fecFinRad = fecFin Then
                nuevoCargaEstado = "Ok"
                mensajeEstado = " Las fechas coinciden exactamente. Se marcará como <b>Ok</b>."
            Else
                nuevoCargaEstado = "Fechas diferentes"
                colorEstado = "orange"
                mensajeEstado = $" Fechas diferentes. Pago: {fecIni} - {fecFin} | Radicación: {fecIniRad} - {fecFinRad}. Se marcará como <b>Fechas diferentes</b>."
            End If
            Dim html As String =
            "<table style='width:100%;border-collapse:collapse;margin-top:10px;font-size:13px;'>" &
            "<tr style='background:#f0f0f0;'><td style='padding:5px;border:1px solid #ccc;font-weight:bold;'>Campo</td><td style='padding:5px;border:1px solid #ccc;font-weight:bold;'>Valor</td></tr>" &
            $"<tr><td style='padding:5px;border:1px solid #ccc;'>No. Radicación</td><td style='padding:5px;border:1px solid #ccc;'>{row("NO_RADICACION")}</td></tr>" &
            $"<tr><td style='padding:5px;border:1px solid #ccc;'>NIT</td><td style='padding:5px;border:1px solid #ccc;'>{row("NIT")}</td></tr>" &
            $"<tr><td style='padding:5px;border:1px solid #ccc;'>Identificación</td><td style='padding:5px;border:1px solid #ccc;'>{row("NUMERO_IDENTIFICACION")}</td></tr>" &
            $"<tr><td style='padding:5px;border:1px solid #ccc;'>Fecha inicio</td><td style='padding:5px;border:1px solid #ccc;'>{fecIniRad}</td></tr>" &
            $"<tr><td style='padding:5px;border:1px solid #ccc;'>Fecha fin</td><td style='padding:5px;border:1px solid #ccc;'>{fecFinRad}</td></tr>" &
            $"<tr><td style='padding:5px;border:1px solid #ccc;'>Estado incapacidad</td><td style='padding:5px;border:1px solid #ccc;'>{estadoIncap}</td></tr>" &
            "</table>" &
            $"<p style='margin-top:10px;color:{colorEstado};'>{mensajeEstado}</p>"
            textoResultadoAsociar.InnerHtml = html
            btnConfirmarAsociar.Visible = True
            hdfEstadoCargaAsociar.Value = nuevoCargaEstado
        Catch ex As Exception
            textoResultadoAsociar.InnerHtml = $"<p style='color:red;'>Error: {ex.Message}</p>"
            btnConfirmarAsociar.Visible = False
        End Try
    End Sub
    Protected Sub btnConfirmarAsociar_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim nuevoRad As String = txtNuevoNoRadicacion.Text.Trim()
            Dim id As String = hdfIdAsociar.Value
            Dim nuevoCargaEstado As String = hdfEstadoCargaAsociar.Value
            If String.IsNullOrWhiteSpace(nuevoRad) OrElse String.IsNullOrWhiteSpace(id) Then
                textoResultadoAsociar.InnerHtml = "<p style='color:red;'>Datos incompletos para confirmar.</p>"
                Exit Sub
            End If
            Dim sqlUpdate As String = $"UPDATE {database}..PAGOS_RESULTADO_CARGA " &
                                  $"SET NO_RADICACION = '{nuevoRad}', " &
                                  $"    ESTADO_CARGA = '{nuevoCargaEstado}' " &
                                  $"WHERE ID = '{id}'"
            cls.Ejecutar(sqlUpdate)
            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
            $"VALUES ('Asociación manual: ID {id} → NO_RADICACION {nuevoRad}, ESTADO_CARGA {nuevoCargaEstado}', " &
            "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), " &
            $"'INFO', '{Session("usuario")}', 'AsociarRadicacion', '{nuevoRad}')"
            cls.Ejecutar(logSql)
            myModalAsociar.Style("display") = "none"
            btnConfirmarAsociar.Visible = False
            reportarExito($"Radicación asociada correctamente. NO_RADICACION: {nuevoRad} | Estado: {nuevoCargaEstado}")
            cargarBusqueda()
        Catch ex As Exception
            reportarError("Error al confirmar asociación: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnCerrarModalAsociar_Click(ByVal sender As Object, ByVal e As EventArgs)
        myModalAsociar.Style("display") = "none"
    End Sub
    Protected Sub imgbttCorregirFechas_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim id As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0).ToString()
            Dim noRadicacion As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(1).ToString()
            Dim Nit As String = filaSeleccionar.Cells(1).Text
            Dim numeroIdentificacion As String = filaSeleccionar.Cells(3).Text
            Dim fecInicio As String = filaSeleccionar.Cells(4).Text
            Dim fecFinal As String = filaSeleccionar.Cells(5).Text

            Dim sqlBuscarNumRad As String =
            "SELECT TOP 1 NUMRAD FROM " & database & "..RADICACIONES " &
            "WHERE NO_RADICACION = '" & noRadicacion.Trim() & "'"
            Dim dsBuscar As DataSet = cls.CrearDS(sqlBuscarNumRad)

            If dsBuscar.Tables(0).Rows.Count > 0 Then
                Dim numRad As String = dsBuscar.Tables(0).Rows(0)("NUMRAD").ToString()

                Session("numRadicado") = numRad
                Session("nitSel") = Nit
                Session("ID") = id
                Session("nit") = Nit
                Session("identificacion") = numeroIdentificacion
                Session("fecInicio") = fecInicio
                Session("fecFinal") = fecFinal

                Response.Redirect("~/DetalleCargaPagos.aspx", False)
            Else
                reportarError("No se encontró la radicación en la base de datos.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub mostrarModal(titulo As String, contenido As String)
        myModal.Style("display") = "block"
        tituloModal.InnerText = titulo
        textoContenModal.InnerHtml = contenido
    End Sub
    Protected Sub btnAceptarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAceptarModal.Click
        Try
            If Me.hdfAccionModal.Value = "ELIMINAR" Then
                Dim id As String = Me.hdfId.Value
                If String.IsNullOrEmpty(id) Then
                    reportarError("No se pudo obtener el ID del registro a eliminar")
                    myModal.Style("display") = "none"
                    Return
                End If
                Dim queryEliminar As String = "DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA WHERE ID = '" & id & "'"
                Dim resultado As Integer = cls.Ejecutar(queryEliminar)
                If resultado > 0 Then
                    reportarExito("El registro se eliminó correctamente")
                Else
                    reportarAdvertencia("No se pudo eliminar el registro")
                End If
            ElseIf Me.hdfAccionModal.Value = "ACTUALIZAR" Then
                sql = $"SELECT NIT FROM {database}..EMPRESAS WHERE CODEMP = '{Session("empresa")}'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarError("No se encontró la empresa")
                    myModal.Style("display") = "none"
                    Exit Sub
                End If
                Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()
                sql = $"UPDATE {database}..PAGOS_RESULTADO_CARGA " &
                  $"SET ESTADO_CARGA = 'Ok' " &
                  $"WHERE ID = '{hdfId.Value}' "
                cls.Ejecutar(sql)
                reportarExito("Se actualizó correctamente la incapacidad: " & hdfNumRadicado.Value)
            ElseIf Me.hdfAccionModal.Value = "PAGO_REPORTADO" Then
                Dim nitP As String = Me.hdfNit.Value
                Dim observacion As String = Me.hdfObservacion.Value
                Dim recibo As String = Me.hdfReciboTesoreria.Value
                sql = $"UPDATE {database}..PAGOS_RESULTADO_CARGA " &
                      $"SET ESTADO_CARGA = 'OkTesoreria' " &
                        $"WHERE ID = '{hdfId.Value}' "
                cls.Ejecutar(sql)
                sql = $"SELECT COUNT(*) AS PENDIENTES " &
                      $"FROM {database}..PAGOS_RESULTADO_CARGA " &
                      $"WHERE NIT = '{nitP}' " &
                      $"AND OBSERVACION_EPS_ARL = '{observacion}' " &
                      $"AND ESTADO_CARGA = 'Pago ya reportado' "
                Dim dsPendientes As DataSet = cls.CrearDS(sql)
                Dim pendientes As Integer = Convert.ToInt32(dsPendientes.Tables(0).Rows(0)("PENDIENTES"))
                If pendientes = 0 Then
                    sql = $"UPDATE {database}..TESORERIA_CONFLICTO " &
                          $"SET ACTIVO = 0, " &
                          $"    FECHA_RESUELTA = CONVERT(DATETIME, SWITCHOFFSET(SYSDATETIMEOFFSET(), '-05:00')) " &
                          $"WHERE ACTIVO = 1 " &
                          $"AND NIT = {nitP} " &
                          $"AND NOMBRE_ENTIDAD = '{observacion}' " &
                          $"AND RECIBO_CAJA = '{recibo}' "
                    cls.Ejecutar(sql)
                    reportarExito("Pago confirmado y Tesorería cerrada. Radicación: " & hdfNumRadicado.Value)
                Else
                    reportarExito($"Pago confirmado. Quedan {pendientes} incapacidad(es) pendientes por confirmar para esta entidad. Radicación: " & hdfNumRadicado.Value)
                End If
            End If
            cargarBusqueda()
            myModal.Style("display") = "none"
            Me.hdfAccionModal.Value = ""
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnCerrarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCerrarModal.Click
        myModal.Style("display") = "none"
    End Sub
    Protected Sub imgbttEliminar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim identificacion As String = filaSeleccionar.Cells(3).Text
            Dim fecInicio As String = filaSeleccionar.Cells(4).Text
            Me.hdfAccionModal.Value = "ELIMINAR"
            Me.myModal.Style("display") = "block"
            Me.tituloModal.InnerText = "Eliminar pago"
            Me.textoContenModal.InnerText = "¿Desea borrar el pago de " & identificacion & " con fecha inicial " & fecInicio & " ?"
            Me.hdfId.Value = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Me.hdfNumRadicado.Value = filaSeleccionar.Cells(2).Text
            Me.hdfNumIdentificacion.Value = filaSeleccionar.Cells(3).Text
            Me.hdfFecInicio.Value = filaSeleccionar.Cells(4).Text
            Me.hdfNit.Value = filaSeleccionar.Cells(1).Text
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnConfirmarEliminar_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim id As String = Me.hdfId.Value
            If String.IsNullOrEmpty(id) Then
                reportarError("No se pudo obtener el ID del registro a eliminar")
                Return
            End If
            Dim queryEliminar As String = "DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA WHERE ID = '" & id & "'"
            Dim resultado As Integer = cls.Ejecutar(queryEliminar)
            If resultado > 0 Then
                reportarExito("El registro se eliminó correctamente")
                Me.myModal.Style("display") = "none"
                cargarBusqueda()
            Else
                reportarAdvertencia("No se pudo eliminar el registro")
            End If
        Catch ex As Exception
            reportarError("Error al eliminar: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            sql = "SELECT COUNT(*) AS Cargados " &
          "FROM " & database & "..PAGOS_RESULTADO_CARGA " &
          "WHERE (ESTADO_CARGA='Ok' OR ESTADO_CARGA='OkTesoreria')"
            ds = cls.CrearDS(sql)
            Dim cargados As Integer = ds.Tables(0).Rows(0)("Cargados")

            If cargados = 0 Then
                reportarAdvertencia("No hay pagos en estado 'Ok' para cargar")
                Exit Sub
            End If

            sql = "SELECT * " &
          "FROM " & database & "..PAGOS_RESULTADO_CARGA " &
          "WHERE (ESTADO_CARGA='Ok' OR ESTADO_CARGA='OkTesoreria')"
            ds = cls.CrearDS(sql)
            Dim dataTable As DataTable = ds.Tables(0)
            Dim exitosos As Integer = 0
            Dim errores As Integer = 0
            Dim mensajesError As New List(Of String)

            For Each row As DataRow In dataTable.Rows
                Try
                    Dim fechaInicio As DateTime
                    Dim fechaFin As DateTime
                    Dim fechaCobro As DateTime
                    Dim fechaPago As DateTime

                    If Not DateTime.TryParse(row("FECHA_INICIO").ToString(), fechaInicio) Then
                        mensajesError.Add("Error en fecha inicio para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If
                    If Not DateTime.TryParse(row("FECHA_FIN").ToString(), fechaFin) Then
                        mensajesError.Add("Error en fecha fin para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If
                    If Not DateTime.TryParse(row("FECHA_COBRO").ToString(), fechaCobro) Then
                        mensajesError.Add("Error en fecha cobro para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If
                    If Not DateTime.TryParse(row("FECHA_PAGO").ToString(), fechaPago) Then
                        mensajesError.Add("Error en fecha pago para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If

                    Dim numDiasReconocidos As Integer = 0
                    Dim valorPagado As Decimal = 0

                    If Not Integer.TryParse(row("DIAS_RECONOCIDOS").ToString().Trim(), numDiasReconocidos) Then
                        mensajesError.Add("Error en días reconocidos para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If
                    If Not Decimal.TryParse(row("VALOR_PAGADO").ToString().Trim(), valorPagado) Then
                        mensajesError.Add("Error en valor pagado para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If

                    Dim parametros As New List(Of SqlParameter)()
                    parametros.Add(New SqlParameter("@Id", row("ID").ToString()))
                    parametros.Add(New SqlParameter("@Identificacion", row("NUMERO_IDENTIFICACION").ToString().Trim()))
                    parametros.Add(New SqlParameter("@Nit", row("NIT").ToString().Trim()))
                    parametros.Add(New SqlParameter("@FechaInicio", fechaInicio))
                    parametros.Add(New SqlParameter("@FechaFin", fechaFin))
                    parametros.Add(New SqlParameter("@FechaCobro", fechaCobro))
                    parametros.Add(New SqlParameter("@FechaPago", fechaPago))
                    parametros.Add(New SqlParameter("@NumDiasReconocidos", numDiasReconocidos))
                    parametros.Add(New SqlParameter("@NumAutorizacion", row("NO_AUTORIZADOR").ToString().Trim()))
                    parametros.Add(New SqlParameter("@ValorPagado", valorPagado))
                    parametros.Add(New SqlParameter("@Observaciones", row("OBSERVACION_EPS_ARL").ToString().Trim()))
                    parametros.Add(New SqlParameter("@NumComprobante", row("RC_NO_COMPROBANTE_PAGO").ToString().Trim()))
                    parametros.Add(New SqlParameter("@Usuario", Session("usuario").ToString()))
                    parametros.Add(New SqlParameter("@NO_RADICACION", row("NO_RADICACION").ToString().Trim()))

                    Dim paramMensaje As New SqlParameter("@Mensaje", SqlDbType.VarChar, 500)
                    paramMensaje.Direction = ParameterDirection.Output
                    parametros.Add(paramMensaje)

                    Dim paramExito As New SqlParameter("@Exito", SqlDbType.Bit)
                    paramExito.Direction = ParameterDirection.Output
                    parametros.Add(paramExito)

                    cls.EjecutarSP("sp_CargarPagoIncapacidad", parametros)

                    Dim exito As Boolean = If(paramExito.Value IsNot DBNull.Value,
                                  Convert.ToBoolean(paramExito.Value), False)

                    If exito Then
                        exitosos += 1
                    Else
                        Dim mensaje As String = If(paramMensaje.Value IsNot DBNull.Value,
                                       paramMensaje.Value.ToString(), "Error desconocido")
                        mensajesError.Add("ID " & row("ID").ToString() & ": " & mensaje)
                        errores += 1
                    End If

                Catch ex As Exception
                    mensajesError.Add("ID " & row("ID").ToString() & ": " & ex.Message)
                    errores += 1
                End Try
            Next

            If exitosos > 0 Then
                RegistrarAccionUsuario("PAGOS_PROCESADOS_OK", exitosos)
            End If

            vertificarCorrecciones()
            cargarListado()

            If exitosos > 0 AndAlso errores = 0 Then
                reportarExito("Se cargaron exitosamente " & exitosos & " pago(s)")
            ElseIf exitosos > 0 AndAlso errores > 0 Then
                reportarAdvertencia("Se cargaron " & exitosos & " pago(s) exitosamente. " &
                      errores & " pago(s) con errores. Revisar log para detalles.")
                For Each msgError As String In mensajesError
                    Debug.WriteLine(msgError)
                Next
            Else
                reportarError("No se pudo cargar ningún pago. Errores: " & String.Join(" | ", mensajesError))
            End If

        Catch ex As Exception
            reportarError("Error general al cargar pagos: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnActualizar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnActualizar.Click
        vertificarCorrecciones()
        cargarListado()
    End Sub
    Private Sub vertificarCorrecciones()
        Try
            sql = "SELECT * " &
            " FROM " & database & "..PAGOS_RESULTADO_CARGA "
            ds = cls.CrearDS(sql)
            Dim dataTable As DataTable = ds.Tables(0)
            For Each row As DataRow In dataTable.Rows
                Dim id As String = row("ID").ToString()
                Dim numRadicacion As String = row("NO_RADICACION").ToString()
                Dim numIdentificacion As String = row("NUMERO_IDENTIFICACION").ToString()
                Dim nit As String = row("NIT").ToString()
                Dim fechaInicio As String = CDate(row("FECHA_INICIO").ToString()).ToString("yyyy-MM-dd")
                Dim fechaFinal As String = CDate(row("FECHA_FIN").ToString()).ToString("yyyy-MM-dd")
                Dim estadoCargaInicial As String = row("ESTADO_CARGA").ToString()
                Dim estadoCarga As String = row("ESTADO_CARGA").ToString()
                If estadoCargaInicial = "Ok" Then
                ElseIf estadoCargaInicial = "LMA SIN VL" Then
                    sql = " SELECT VALINC FROM " & database & "..RADICACIONES " &
                    " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                    " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal &
                    "' AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows(0)("VALINC").ToString() = "0" OrElse ds.Tables(0).Rows(0)("VALINC").ToString() = "1" Then
                    Else
                        estadoCarga = "Ok"
                    End If
                ElseIf estadoCargaInicial = "Estado no admitido" Then
                    sql = " SELECT * FROM " & database & "..RADICACIONES " &
                    " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                    " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal &
                    "' AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "2" OrElse
                   ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "11" OrElse
                   ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "12" Then
                        estadoCarga = "Ok"
                    End If
                ElseIf estadoCargaInicial = "Fechas diferentes" OrElse estadoCargaInicial = "Nit diferente" OrElse estadoCargaInicial = "Cambio de origen" Then
                    sql = "SELECT ESTADO_INCAPACIDAD " &
                      "FROM " & database & "..RADICACIONES " &
                      "WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' " &
                      "AND NIT = '" & nit & "' " &
                      "AND FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' " &
                      "AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' " &
                      "AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)
                    If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                        estadoCarga = "Ok"
                    Else
                        estadoCarga = "Fechas diferentes"
                    End If
                ElseIf estadoCargaInicial = "Existe en tabla" Then
                    sql = " DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                    " WHERE ESTADO_CARGA IN ('Existe en tabla') AND " &
                    " USUARIO_CARGA = '" & Session("usuario") & "' AND " &
                    " NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                    " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                    " FECHA_INICIO = '" & fechaInicio & "' AND " &
                    " FECHA_FIN = '" & fechaFinal & "' "
                    ds = cls.CrearDS(sql)
                ElseIf estadoCargaInicial = "No existe incap" Then
                    sql = " SELECT * FROM " & database & "..RADICACIONES " &
                      " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                      " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' "
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows.Count > 0 Then
                        numRadicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                        estadoCarga = "Ok"
                        sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                              "NO_RADICACION = '" & numRadicacion.Trim() & "', " &
                              "ESTADO_CARGA = 'Ok' " &
                              "WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                              "NIT = '" & nit.Trim() & "' AND " &
                              "FECHA_INICIO = '" & fechaInicio & "' AND " &
                              "FECHA_FIN = '" & fechaFinal & "'"
                        cls.Ejecutar(sql)
                    Else
                        sql = " SELECT * FROM " & database & "..RADICACIONES " &
                          " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                          " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' "
                        ds = cls.CrearDS(sql)
                        If ds.Tables(0).Rows.Count > 0 Then
                            numRadicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                            Dim nuevaFechaFin As String = CDate(ds.Tables(0).Rows(0)("FECHA_FIN_INCAPACIDAD").ToString()).ToString("yyyy-MM-dd")
                            estadoCarga = "Ok"
                            sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                              "NO_RADICACION = '" & numRadicacion.Trim() & "', " &
                              "ESTADO_CARGA = 'Ok', " &
                              "FECHA_FIN = '" & nuevaFechaFin & "' " &
                              "WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                              "NIT = '" & nit.Trim() & "' AND " &
                              "FECHA_INICIO = '" & fechaInicio & "'"
                            cls.Ejecutar(sql)
                        End If
                    End If
                End If
                If estadoCarga <> estadoCargaInicial Then
                    sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                      " ESTADO_CARGA = '" & estadoCarga.Trim() & "'" &
                      " WHERE NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                      " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                      " FECHA_INICIO = '" & fechaInicio & "' AND " &
                      " FECHA_FIN = '" & fechaFinal & "' "
                    cls.Ejecutar(sql)
                End If
            Next
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarResumen(ds As DataSet)
        Try
            Dim dt As DataTable = ds.Tables(0)
            If dt.Rows.Count = 0 Then
                lblResumen.Text = ""
                Exit Sub
            End If
            Dim total As Integer = dt.Rows.Count
            Dim valorTotal As Decimal = 0
            Dim enOk As Integer = 0
            Dim noOk As Integer = 0
            Dim estadoConteo As New Dictionary(Of String, Integer)
            Dim nitConteo As New Dictionary(Of String, Integer)
            For Each row As DataRow In dt.Rows
                Dim val As Decimal = 0
                Decimal.TryParse(row("VALOR_PAGADO").ToString(), val)
                valorTotal += val
                Dim estado As String = row("ESTADO_CARGA").ToString().Trim()
                If estado = "Ok" OrElse estado = "OK" OrElse estado = "OkTesoreria" Then
                    enOk += 1
                Else
                    noOk += 1
                    If Not estadoConteo.ContainsKey(estado) Then estadoConteo(estado) = 0
                    estadoConteo(estado) += 1
                End If
                Dim nit As String = row("NIT").ToString().Trim()
                If Not nitConteo.ContainsKey(nit) Then nitConteo(nit) = 0
                nitConteo(nit) += 1
            Next
            Dim pctOk As Decimal = If(total > 0, Math.Round((enOk / total) * 100, 1), 0)
            Dim pctNoOk As Decimal = If(total > 0, Math.Round((noOk / total) * 100, 1), 0)
            Dim sb As New System.Text.StringBuilder()
            sb.Append("<div style='margin-bottom:6px;'>")
            sb.Append($"<b>Total:</b> {total} &nbsp;|&nbsp; ")
            sb.Append($"<b>Valor:</b> ${valorTotal:n0} &nbsp;|&nbsp; ")
            sb.Append($"<b style='color:green;'>OK:</b> {enOk} ")
            sb.Append($"<span style='color:green;font-size:0.9em;'>({pctOk}%)</span> &nbsp;|&nbsp; ")
            sb.Append($"<b style='color:red;'>No OK:</b> {noOk} ")
            sb.Append($"<span style='color:red;font-size:0.9em;'>({pctNoOk}%)</span>")
            sb.Append("</div>")
            If estadoConteo.Count > 0 Then
                sb.Append("<div style='margin-top:4px;'><b>Por estado (No OK):</b> ")
                For Each kvp In estadoConteo.OrderByDescending(Function(x) x.Value)
                    Dim pctEstado As Decimal = Math.Round((kvp.Value / total) * 100, 1)
                    Dim pctSobreNoOk As Decimal = If(noOk > 0, Math.Round((kvp.Value / noOk) * 100, 1), 0)
                    sb.Append($"<span style='margin-right:12px;'>")
                    sb.Append($"<b>{kvp.Key}:</b> {kvp.Value} ")
                    sb.Append($"<span style='color:#c0392b;font-size:0.85em;'>({pctEstado}% del total / {pctSobreNoOk}% del No OK)</span>")
                    sb.Append("</span>")
                Next
                sb.Append("</div>")
            End If
            lblResumen.Text = sb.ToString()
        Catch ex As Exception
            reportarError("Error resumen: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnDescargarExcel_Click(sender As Object, e As EventArgs)
        descargarExcelPAGOS_RESULTADO_CARGA()
    End Sub
    Private Sub descargarExcelPAGOS_RESULTADO_CARGA()
        Try
            Dim sql As String = $"SELECT P.NO_RADICACION, P.NIT, E.EMPRESA, P.NUMERO_IDENTIFICACION, 
       P.FECHA_INICIO, P.FECHA_FIN, R.DIAS_INCAPACIDAD, R.TIPO_CONTINGENCIA, 
       P.OBSERVACION_EPS_ARL, P.DIAS_RECONOCIDOS, P.NO_AUTORIZADOR, P.VALOR_PAGADO, 
       P.RC_NO_COMPROBANTE_PAGO, P.FECHA_PAGO, P.ESTADO_CARGA 
       FROM {database}..PAGOS_RESULTADO_CARGA P 
       LEFT JOIN {database}..RADICACIONES R 
           ON R.NO_RADICACION = P.NO_RADICACION 
           AND R.NIT = P.NIT
           AND R.NUMERO_IDENTIFICACION = P.NUMERO_IDENTIFICACION
           AND R.FECHA_INICIO_INCAPACIDAD = TRY_CAST(P.FECHA_INICIO AS DATE) 
           AND R.FECHA_FIN_INCAPACIDAD = TRY_CAST(P.FECHA_FIN AS DATE) 
       LEFT JOIN {database}..EMPRESAS E ON P.NIT = E.NIT  
       ORDER BY P.NO_RADICACION DESC"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No hay registros en PAGOS_RESULTADO_CARGA para exportar.")
                Return
            End If
            Dim wb As New ClosedXML.Excel.XLWorkbook()
            Dim ws = wb.Worksheets.Add("Detalle")
            ws.Cell(1, 1).InsertTable(ds.Tables(0))
            Dim wsConsolidado = wb.Worksheets.Add("Consolidado")
            Dim dt As DataTable = ds.Tables(0)
            wsConsolidado.Cell(1, 1).Value = "EPS (OBSERVACION_EPS_ARL)"
            wsConsolidado.Cell(1, 2).Value = "EMPRESA"
            wsConsolidado.Cell(1, 3).Value = "NIT"
            wsConsolidado.Cell(1, 4).Value = "CANTIDAD REGISTROS"
            wsConsolidado.Cell(1, 5).Value = "VALOR TOTAL PAGADO"
            wsConsolidado.Cell(1, 6).Value = "REGISTROS OK"
            wsConsolidado.Cell(1, 7).Value = "REGISTROS NO OK"
            Dim rngHeader = wsConsolidado.Range("A1:G1")
            rngHeader.Style.Font.Bold = True
            rngHeader.Style.Fill.BackgroundColor = ClosedXML.Excel.XLColor.FromArgb(91, 155, 213)
            rngHeader.Style.Font.FontColor = ClosedXML.Excel.XLColor.White
            rngHeader.Style.Alignment.Horizontal = ClosedXML.Excel.XLAlignmentHorizontalValues.Center
            Dim grupos = dt.AsEnumerable() _
            .GroupBy(Function(r) New With {
                Key .Eps = r("OBSERVACION_EPS_ARL").ToString().Trim(),
                Key .Empresa = r("EMPRESA").ToString().Trim(),
                Key .Nit = r("NIT").ToString().Trim()
            }) _
            .OrderBy(Function(g) g.Key.Eps) _
            .ThenBy(Function(g) g.Key.Empresa)
            Dim fila As Integer = 2
            For Each grupo In grupos
                Dim cantidad As Integer = grupo.Count()
                Dim valorTotal As Decimal = 0
                Dim enOk As Integer = 0
                Dim noOk As Integer = 0
                For Each r In grupo
                    Dim v As Decimal = 0
                    Decimal.TryParse(r("VALOR_PAGADO").ToString(), v)
                    valorTotal += v
                    If r("ESTADO_CARGA").ToString().Trim().ToUpper() = "OK" Then
                        enOk += 1
                    Else
                        noOk += 1
                    End If
                Next
                wsConsolidado.Cell(fila, 1).Value = grupo.Key.Eps
                wsConsolidado.Cell(fila, 2).Value = grupo.Key.Empresa
                wsConsolidado.Cell(fila, 3).Value = grupo.Key.Nit
                wsConsolidado.Cell(fila, 4).Value = cantidad
                wsConsolidado.Cell(fila, 5).Value = valorTotal
                wsConsolidado.Cell(fila, 5).Style.NumberFormat.Format = "#,##0"
                wsConsolidado.Cell(fila, 6).Value = enOk
                wsConsolidado.Cell(fila, 7).Value = noOk
                If noOk > 0 Then
                    wsConsolidado.Cell(fila, 7).Style.Font.FontColor = ClosedXML.Excel.XLColor.Red
                    wsConsolidado.Cell(fila, 7).Style.Font.Bold = True
                End If

                fila += 1
            Next
            wsConsolidado.Cell(fila, 1).Value = "TOTAL"
            wsConsolidado.Cell(fila, 1).Style.Font.Bold = True
            wsConsolidado.Cell(fila, 4).FormulaA1 = $"=SUM(D2:D{fila - 1})"
            wsConsolidado.Cell(fila, 5).FormulaA1 = $"=SUM(E2:E{fila - 1})"
            wsConsolidado.Cell(fila, 5).Style.NumberFormat.Format = "#,##0"
            wsConsolidado.Cell(fila, 6).FormulaA1 = $"=SUM(F2:F{fila - 1})"
            wsConsolidado.Cell(fila, 7).FormulaA1 = $"=SUM(G2:G{fila - 1})"
            wsConsolidado.Range($"A{fila}:G{fila}").Style.Fill.BackgroundColor = ClosedXML.Excel.XLColor.FromArgb(217, 217, 217)
            wsConsolidado.Range($"A{fila}:G{fila}").Style.Font.Bold = True
            wsConsolidado.Columns().AdjustToContents()
            Dim fileName = $"PAGOS_RESULTADO_CARGA_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
            Dim filePath = Server.MapPath("~/TempExcel/" & fileName)
            Dim carpetaTemporal = Path.GetDirectoryName(filePath)
            If Not Directory.Exists(carpetaTemporal) Then Directory.CreateDirectory(carpetaTemporal)
            wb.SaveAs(filePath)
            Response.Clear()
            Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            Response.AppendHeader("Content-Disposition", $"attachment; filename={fileName}")
            Response.TransmitFile(filePath)
            Response.End()

            Try
                File.Delete(filePath)
            Catch exClean As Exception
            End Try

        Catch ex As Exception
            reportarError("Error al generar Excel: " & ex.Message)
        End Try
    End Sub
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