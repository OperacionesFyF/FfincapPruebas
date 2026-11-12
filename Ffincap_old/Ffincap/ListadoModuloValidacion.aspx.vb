Imports System.Data
Imports System.Data.SqlClient
Imports System.IO
Imports System.Text
Imports System.Collections.Generic
Imports System.Configuration
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports System.Web.UI.HtmlControls
Imports ClosedXML.Excel
Imports Azure
Imports Azure.Storage.Files.Shares
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports iText.Kernel.Pdf
Imports iText.Kernel.Utils
Imports iText.Layout
Imports iText.Layout.Element
Imports iText.Layout.Properties
Imports iText.IO.Image
Imports iText.Kernel.Font
Imports iText.IO.Font.Constants
Imports iText.Kernel.Colors

Public Class ListadoModuloValidacion
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"

    ' ============================================================
    ' MÉTODO DE AUDITORÍA PARA REGISTRAR ACCIONES
    ' ============================================================
    Private Sub RegistrarAccionUsuario(accion As String, Optional cantidad As Integer = 1)
        Try
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "ANONIMO")
            Dim fechaHoy As Date = Date.Today

            Dim columna As String = ""

            Select Case accion
                Case "PAGOS_CARGADOS_TOTAL" : columna = "CANT_PAGOS_CARGADOS_TOTAL"
                Case "PAGOS_PROCESADOS_OK" : columna = "CANT_PAGOS_PROCESADOS_OK"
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

            Dim parametros As New List(Of System.Data.SqlClient.SqlParameter)()
            parametros.Add(New System.Data.SqlClient.SqlParameter("@usuario", usuario))
            parametros.Add(New System.Data.SqlClient.SqlParameter("@fecha", fechaHoy))
            parametros.Add(New System.Data.SqlClient.SqlParameter("@cantidad", cantidad))
            cls.EjecutarConParametros(sqlAud, parametros)

        Catch ex As Exception
            ' Log silencioso
        End Try
    End Sub
#End Region

#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load

        If Request.QueryString("vistaPDF") = "true" Then
            Try
                Dim nit As String = Request.QueryString("nit")
                Dim numeroIdent As String = Request.QueryString("numeroIdent")
                Dim radicacion As String = Request.QueryString("radicacion")

                If Not String.IsNullOrEmpty(nit) AndAlso Not String.IsNullOrEmpty(numeroIdent) AndAlso Not String.IsNullOrEmpty(radicacion) Then
                    Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                    Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
                    Dim fileClient As ShareFileClient = directoryClient.GetFileClient(radicacion & ".pdf")

                    If fileClient.Exists() Then
                        Dim downloadResponse = fileClient.Download()
                        Response.Clear()
                        Response.ContentType = "application/pdf"
                        Response.AddHeader("Content-Disposition", $"inline; filename={radicacion}.pdf")

                        Using stream As IO.Stream = downloadResponse.Value.Content
                            stream.CopyTo(Response.OutputStream)
                        End Using

                        Response.Flush()
                        Response.End()
                    Else
                        Response.Write("<script>alert('El archivo PDF no se encontró en Azure.'); window.close();</script>")
                        Response.End()
                    End If
                End If
            Catch ex As Exception
                Response.Write($"<script>alert('Error al descargar el PDF: {ex.Message.Replace("'", "\'")}'); window.close();</script>")
                Response.End()
            End Try
            Exit Sub
        End If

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
            ddlEMPRESA.Items.Insert(0, New System.Web.UI.WebControls.ListItem("--Seleccionar Empresa--", ""))
        Catch ex As Exception
            reportarError("Error al cargar Empresas: " & ex.Message)
        End Try
    End Sub
#End Region

#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            sql = "SELECT  * FROM " & database & "..VALIDACION_CORREO_SISTEMA P "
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
                Dim sql As String = "SELECT Estado FROM VALIDACION_CORREO_SISTEMA GROUP BY Estado ORDER BY COUNT(*) DESC"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEstado.DataSource = reader
                ddlEstado.DataTextField = "Estado"
                ddlEstado.DataValueField = "Estado"
                ddlEstado.DataBind()
                reader.Close()
            End Using
            ddlEstado.Items.Insert(0, New System.Web.UI.WebControls.ListItem("--Seleccionar ESTADO--", ""))
        Catch ex As Exception
            reportarError("Error al cargar ESTADO " & ex.Message)
        End Try
    End Sub

    Private Sub CargarEntidad()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT Eps FROM VALIDACION_CORREO_SISTEMA GROUP BY Eps ORDER BY COUNT(*) DESC"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlentidad.DataSource = reader
                ddlentidad.DataTextField = "Eps"
                ddlentidad.DataValueField = "Eps"
                ddlentidad.DataBind()
                reader.Close()
            End Using
            ddlentidad.Items.Insert(0, New System.Web.UI.WebControls.ListItem("--Seleccionar Entidad--", ""))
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
            queryInicio = "SELECT * FROM " & database & "..VALIDACION_CORREO_SISTEMA P "
            queryInicioBase = queryInicio
            If nitEmpresa <> "" Then
                queryInicio = queryInicio & palabraAnd & " NitAportante = '" & nitEmpresa & "' "
            End If
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " numrad = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " Cedula = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FechaInicio= '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.ddlEstado.SelectedValue.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " ESTADO = '" & Me.ddlEstado.SelectedValue.Trim() & "' "
            End If
            If Me.ddlentidad.SelectedValue.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " Eps = '" & Me.ddlentidad.SelectedValue.Trim() & "' "
            End If
            ds = cls.CrearDS(queryInicio)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()
            cargarResumen(ds)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub imgbttCrearIncapacidad_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = CType(sender, ImageButton)
            Dim celda As TableCell = CType(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = CType(celda.Parent, GridViewRow)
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

            If estadoCarga = "NO_ENCONTRADA" Then
                Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=listadoCargaPagosN", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Function obtenerFilaEstado(sender As Object, ByRef fila As GridViewRow, ByRef estado As String) As Boolean
        Try
            Dim boton As ImageButton = CType(sender, ImageButton)
            Dim celda As TableCell = CType(boton.Parent, TableCell)
            fila = CType(celda.Parent, GridViewRow)
            estado = fila.Cells(14).Text
            Return True
        Catch
            Return False
        End Try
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
            Dim celda As TableCell = CType(boton.Parent, TableCell)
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

    Protected Sub grdConfi_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Try
                Dim nit As String = DataBinder.Eval(e.Row.DataItem, "NitAportante").ToString()
                Dim numeroIdent As String = DataBinder.Eval(e.Row.DataItem, "Cedula").ToString()
                Dim numeroRadicacion As String = DataBinder.Eval(e.Row.DataItem, "NO_RADICACION").ToString()

                Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
                Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")

                Dim btnUnirYDescargarPdfs As ImageButton = CType(e.Row.FindControl("UnirYDescargarPdfs"), ImageButton)
                If btnUnirYDescargarPdfs IsNot Nothing Then
                    Try
                        btnUnirYDescargarPdfs.Visible = fileClient.Exists()
                    Catch ex As Exception
                        btnUnirYDescargarPdfs.Visible = False
                    End Try
                End If
            Catch ex As Exception
            End Try
        End If
    End Sub

    Protected Sub UnirYDescargarPdfs_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim boton As ImageButton = CType(sender, ImageButton)
            Dim fila As GridViewRow = CType(boton.NamingContainer, GridViewRow)
            If fila.RowIndex < 0 OrElse grdConfi.DataKeys Is Nothing OrElse grdConfi.DataKeys.Count <= fila.RowIndex Then
                Throw New Exception("No se pudo obtener la fila seleccionada o los DataKeys.")
            End If
            Dim dataKey As DataKey = grdConfi.DataKeys(fila.RowIndex)
            Dim nit As String = Convert.ToString(dataKey("NitAportante"))
            Dim numeroIdent As String = Convert.ToString(dataKey("Cedula"))
            Dim numeroRadicacion As String = Convert.ToString(dataKey("NO_RADICACION"))
            If String.IsNullOrEmpty(nit) OrElse String.IsNullOrEmpty(numeroRadicacion) OrElse String.IsNullOrEmpty(numeroIdent) Then
                Throw New Exception("Los valores NIT, NUM_RADICACION o NUMERO_IDENTIFICACION están vacíos o nulos.")
            End If
            Dim url As String = $"{Request.Url.AbsolutePath}?vistaPDF=true&nit={Server.UrlEncode(nit)}&numeroIdent={Server.UrlEncode(numeroIdent)}&radicacion={Server.UrlEncode(numeroRadicacion)}"
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirPDF", $"window.open('{url}', '_blank');", True)
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", $"alert('Error al abrir el PDF: {ex.Message.Replace("'", "\'")}');", True)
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
            Dim sqlUpdate As String = $"UPDATE {database}..VALIDACION_CORREO_SISTEMA " &
                                  $"SET NO_RADICACION = '{nuevoRad}', " &
                                  $"    Estado = '{nuevoCargaEstado}' " &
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
            Dim lbttEditar As ImageButton = CType(sender, ImageButton)
            Dim celda As TableCell = CType(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = CType(celda.Parent, GridViewRow)
            Dim id As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0).ToString()
            Dim noRadicacion As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(2).ToString()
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
                Response.Redirect("~/DetalleValidacion.aspx", False)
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
                Dim queryEliminar As String = "DELETE FROM " & database & "..VALIDACION_CORREO_SISTEMA WHERE ID = '" & id & "'"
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
                sql = $"UPDATE {database}..VALIDACION_CORREO_SISTEMA " &
                  $"SET ESTADO= 'Ok' " &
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
            Dim lbttEditar As ImageButton = CType(sender, ImageButton)
            Dim celda As TableCell = CType(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = CType(celda.Parent, GridViewRow)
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
            Dim queryEliminar As String = "DELETE FROM " & database & "..VALIDACION_CORREO_SISTEMA WHERE ID = '" & id & "'"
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
          "FROM " & database & "..VALIDACION_CORREO_SISTEMA " &
          "WHERE (Estado='Ok')"
            ds = cls.CrearDS(sql)
            Dim cargados As Integer = ds.Tables(0).Rows(0)("Cargados")

            If cargados = 0 Then
                reportarAdvertencia("No hay pagos en estado 'Ok' para cargar")
                Exit Sub
            End If

            sql = "SELECT * " &
          "FROM " & database & "..VALIDACION_CORREO_SISTEMA " &
          "WHERE (Estado='Ok')"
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

                    Dim parametros As New List(Of System.Data.SqlClient.SqlParameter)()
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@Id", row("ID").ToString()))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@Identificacion", row("NUMERO_IDENTIFICACION").ToString().Trim()))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@Nit", row("NIT").ToString().Trim()))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@FechaInicio", fechaInicio))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@FechaFin", fechaFin))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@FechaCobro", fechaCobro))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@FechaPago", fechaPago))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@NumDiasReconocidos", numDiasReconocidos))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@NumAutorizacion", row("NO_AUTORIZADOR").ToString().Trim()))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@ValorPagado", valorPagado))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@Observaciones", row("OBSERVACION_EPS_ARL").ToString().Trim()))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@NumComprobante", row("RC_NO_COMPROBANTE_PAGO").ToString().Trim()))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@Usuario", Session("usuario").ToString()))
                    parametros.Add(New System.Data.SqlClient.SqlParameter("@NO_RADICACION", row("NO_RADICACION").ToString().Trim()))

                    Dim paramMensaje As New System.Data.SqlClient.SqlParameter("@Mensaje", SqlDbType.VarChar, 500)
                    paramMensaje.Direction = ParameterDirection.Output
                    parametros.Add(paramMensaje)

                    Dim paramExito As New System.Data.SqlClient.SqlParameter("@Exito", SqlDbType.Bit)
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
            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                lblResumen.Text = "No hay registros para mostrar"
                lblResumen.Visible = True
                Exit Sub
            End If

            Dim contadorEstados As New Dictionary(Of String, Integer)()

            For Each row As DataRow In ds.Tables(0).Rows
                Dim estado As String = row("Estado").ToString()
                If contadorEstados.ContainsKey(estado) Then
                    contadorEstados(estado) += 1
                Else
                    contadorEstados.Add(estado, 1)
                End If
            Next

            Dim totalProcesados As Integer = ds.Tables(0).Rows.Count

            Dim resumen As New StringBuilder()
            resumen.AppendLine(" RESUMEN DE VALIDACIONES")
            resumen.AppendLine($"Total procesados: {totalProcesados}")
            resumen.AppendLine("")
            resumen.AppendLine(" DETALLE POR ESTADO:")
            resumen.AppendLine("" & New String("-"c, 40))

            Dim hayEstadosFiltrados As Boolean = False
            For Each kvp As KeyValuePair(Of String, Integer) In contadorEstados
                If kvp.Value > 1 Then
                    Dim icono As String = ObtenerIconoEstado(kvp.Key)
                    resumen.AppendLine($"{icono} {kvp.Key}: {kvp.Value} registros")
                    hayEstadosFiltrados = True
                End If
            Next

            If Not hayEstadosFiltrados Then
                resumen.AppendLine(" Todos los estados tienen 1 registro o menos")
                resumen.AppendLine("")
                For Each kvp As KeyValuePair(Of String, Integer) In contadorEstados
                    Dim icono As String = ObtenerIconoEstado(kvp.Key)
                    resumen.AppendLine($"{icono} {kvp.Key}: {kvp.Value} registro")
                Next
            End If

            resumen.AppendLine("")
            resumen.AppendLine($" Actualizado: {DateTime.Now:dd/MM/yyyy HH:mm}")

            lblResumen.Text = resumen.ToString()
            lblResumen.Visible = True

        Catch ex As Exception
            lblError.Text = "Error al cargar resumen: " & ex.Message
            lblError.Visible = True
        End Try
    End Sub

    Private Function ObtenerIconoEstado(estado As String) As String
        Select Case estado
            Case "Ya validada"
                Return "✅"
            Case "PRORROGA"
                Return "🔄"
            Case "TRANSCRITA SIN PAGO_MENOR 2 DIAS"
                Return "📋"
            Case "VALIDAR PDF"
                Return "📄"
            Case "NO_ENCONTRADA"
                Return "⚠️"
            Case "SIN_CLASIFICAR"
                Return "❓"
            Case Else
                Return "📌"
        End Select
    End Function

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


    Protected Sub imgbttCartaFaltanDias_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            ' 1. Obtener el ID del registro seleccionado
            Dim btn As ImageButton = CType(sender, ImageButton)
            Dim fila As GridViewRow = CType(btn.NamingContainer, GridViewRow)
            Dim idRegistro As String = grdConfi.DataKeys(fila.RowIndex).Values("ID").ToString()

            ' 2. Consultar datos del registro y la empresa
            ' ── CORRECCIÓN: Se agrega V.DiasTotales al SELECT ──
            Dim sqlDatos As String = $"
            SELECT V.NO_RADICACION, V.Cedula, V.NitAportante, V.FechaInicio, V.FechaFin, 
                   V.DiasPagar, V.DiasTotales, V.Eps, V.NumeroEps,
                   E.EMPRESA AS NombreEmpresa,
                   (SELECT TOP 1 APELLIDOS_NOMBRES FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = V.Cedula) AS NombreTrabajador
            FROM {database}..VALIDACION_CORREO_SISTEMA V
            LEFT JOIN {database}..EMPRESAS E ON V.NitAportante = E.NIT
            WHERE V.ID = '{idRegistro}'"

            Dim dsDatos As DataSet = cls.CrearDS(sqlDatos)
            If dsDatos.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontraron los datos del registro.")
                Exit Sub
            End If

            Dim row = dsDatos.Tables(0).Rows(0)
            Dim empresa As String = If(IsDBNull(row("NombreEmpresa")), "EMPRESA DESCONOCIDA", row("NombreEmpresa").ToString())
            Dim trabajador As String = If(IsDBNull(row("NombreTrabajador")), "TRABAJADOR DESCONOCIDO", row("NombreTrabajador").ToString())
            Dim cedula As String = row("Cedula").ToString()
            Dim noRadicado As String = row("NO_RADICACION").ToString() ' Radicado EPS (ej: 2414)
            Dim eps As String = row("Eps").ToString()
            Dim nit As String = row("NitAportante").ToString()
            Dim fecIni As String = CDate(row("FechaInicio")).ToString("dd/MM/yyyy")
            Dim fecFin As String = CDate(row("FechaFin")).ToString("dd/MM/yyyy")

            ' ── CORRECCIÓN: Asignar correctamente los días ──
            ' Días autorizados por el médico / que vienen en el PDF (DiasTotales)
            Dim diasPdf As Integer = 0
            If Not IsDBNull(row("DiasTotales")) Then
                Integer.TryParse(row("DiasTotales").ToString(), diasPdf)
            End If
            ' Fallback por si DiasTotales está en 0 por algún error
            If diasPdf = 0 Then
                diasPdf = CInt(DateDiff(DateInterval.Day, CDate(row("FechaInicio")), CDate(row("FechaFin"))) + 1)
            End If

            ' Días reconocidos económicamente por la EPS (DiasPagar)
            Dim diasReconocidosEps As Integer = 0
            If Not IsDBNull(row("DiasPagar")) Then
                Integer.TryParse(row("DiasPagar").ToString(), diasReconocidosEps)
            End If

            ' Cálculo de días pendientes
            Dim diasFaltantes As Integer = diasPdf - diasReconocidosEps
            If diasFaltantes < 0 Then diasFaltantes = 0

            ' 3. Generar PDF con iText 7
            Dim fileName As String = $"Carta_FaltanDias_{cedula}_{DateTime.Now:yyyyMMddHHmmss}.pdf"
            Dim tempFolder As String = Server.MapPath("~/TempDocs/")
            If Not IO.Directory.Exists(tempFolder) Then IO.Directory.CreateDirectory(tempFolder)
            Dim filePath As String = IO.Path.Combine(tempFolder, fileName)

            Using fs As New IO.FileStream(filePath, IO.FileMode.Create)
                Dim writer As New PdfWriter(fs)
                writer.SetCloseStream(False)
                Using pdfDoc As New PdfDocument(writer)
                    Dim document As New Document(pdfDoc, iText.Kernel.Geom.PageSize.LETTER)
                    document.SetMargins(72, 72, 72, 72)

                    Dim fontNormal As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA)
                    Dim fontNegrita As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_BOLD)

                    Dim AddParrafo = Sub(texto As String, esNegrita As Boolean, alineacion As Integer, espacioDespues As Single)
                                         Dim p As New Paragraph(texto)
                                         p.SetFont(If(esNegrita, fontNegrita, fontNormal))
                                         p.SetFontSize(11)
                                         p.SetTextAlignment(alineacion)
                                         p.SetMarginBottom(espacioDespues)
                                         document.Add(p)
                                     End Sub

                    ' Encabezado
                    AddParrafo($"Bogotá, D.C., {DateTime.Now:dd} de {DateTime.Now:MMMM} de {DateTime.Now.Year}", False, TextAlignment.LEFT, 12)
                    AddParrafo("Señores", False, TextAlignment.LEFT, 12)
                    AddParrafo($"{eps}", False, TextAlignment.LEFT, 12)
                    AddParrafo("Prestaciones Económicas", False, TextAlignment.LEFT, 12)
                    AddParrafo("Ciudad.", False, TextAlignment.LEFT, 24)

                    AddParrafo("Asunto: Solicitud de Revisión, validación y pago de días faltantes por transcribir y/o liquidar de incapacidad y/o Licencias Médicas.", True, TextAlignment.JUSTIFIED, 12)
                    AddParrafo($"Trabajador: {trabajador} -- C.C. {cedula}", False, TextAlignment.JUSTIFIED, 12)
                    AddParrafo($"Empresa: {empresa} -- NIT {nit}", False, TextAlignment.JUSTIFIED, 12)
                    AddParrafo("Reciban un cordial saludo.", False, TextAlignment.JUSTIFIED, 24)

                    ' Cuerpo (Texto ajustado con las variables correctas)
                    AddParrafo($"Por medio del presente, solicitamos de manera respetuosa la revisión, validación y reconocimiento económico de la incapacidad médica otorgada al(la) señor(a) {trabajador}, identificado(a) con cédula de ciudadanía No. {cedula}, cuya incapacidad fue emitida con fecha de inicio {fecIni} y fecha de finalización {fecFin}.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo($"Conforme a la información suministrada por {eps}, mediante radicado No. {noRadicado}, únicamente fueron reconocidos económicamente ({diasReconocidosEps}) días de incapacidad. Sin embargo, el médico tratante autorizó un total de ({diasPdf}) días, quedando ({diasFaltantes}) días pendientes de liquidación y pago.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo("Es importante señalar que, en el Artículo 206 de la Ley 100 de 1993 establece expresamente que las EPS deben reconocer las incapacidades por enfermedad general cuando estas han sido debidamente certificadas por el médico tratante.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo("Así mismo, el Decreto 780 de 2016, en el Libro 2, Parte 5, Título 3, determina que la EPS no puede negar, reducir o fraccionar el pago de incapacidades sin una justificación médica y jurídica plenamente fundada y notificada.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo("Para el caso que nos ocupa, la incapacidad cuenta con los soportes médicos requeridos y ha sido otorgada dentro del marco legal vigente.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo($"Por lo anterior, solicitamos respetuosamente que se proceda con la transcripción, reconocimiento y pago de los días faltantes, en aras de garantizar los derechos del(la) trabajador(a) {trabajador}, así como el cumplimiento de las obligaciones legales a cargo de la EPS.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo("Agradecemos su atención y quedamos atentos a sus comentarios y al trámite correspondiente.", False, TextAlignment.JUSTIFIED, 24)

                    ' Firma
                    AddParrafo("Atentamente,", False, TextAlignment.LEFT, 48)
                    Try
                        Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                        Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient("FIRMAS/MARCE")
                        Dim fileClient As ShareFileClient = directoryClient.GetFileClient("firma.png")
                        If fileClient.Exists() Then
                            Dim downloadResponse = fileClient.Download()
                            Using ms As New IO.MemoryStream()
                                downloadResponse.Value.Content.CopyTo(ms)
                                Dim imgBytes As Byte() = ms.ToArray()
                                Dim firmaImg As iText.Layout.Element.Image = New iText.Layout.Element.Image(ImageDataFactory.Create(imgBytes))
                                firmaImg.SetWidth(130)
                                firmaImg.SetHeight(50)
                                firmaImg.SetHorizontalAlignment(TextAlignment.LEFT)
                                document.Add(firmaImg)
                            End Using
                        End If
                    Catch
                    End Try

                    AddParrafo("Claudia Marcela Henao Jiménez", False, TextAlignment.LEFT, 12)
                    AddParrafo(empresa, False, TextAlignment.LEFT, 12)

                    document.Close()
                End Using
            End Using

            ' 4. Descargar
            Response.Clear()
            Response.ContentType = "application/pdf"
            Response.AppendHeader("Content-Disposition", $"attachment; filename={fileName}")
            Response.TransmitFile(filePath)
            Response.End()

            Try : IO.File.Delete(filePath) : Catch : End Try

        Catch ex As Exception
            reportarError("Error al generar la carta de faltan días: " & ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCartaProrroga_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            ' ============================================================
            ' 1. Obtener el ID del registro seleccionado
            ' ============================================================
            Dim btn As ImageButton = CType(sender, ImageButton)
            Dim fila As GridViewRow = CType(btn.NamingContainer, GridViewRow)
            Dim idRegistro As String = grdConfi.DataKeys(fila.RowIndex).Values("ID").ToString()

            ' ============================================================
            ' 2. Consultar datos del registro actual y de la empresa
            ' ============================================================
            Dim sqlDatos As String = $"
        SELECT V.NO_RADICACION, V.Cedula, V.NitAportante, V.FechaInicio, V.FechaFin, V.DiasPagar, V.Eps,
               E.EMPRESA AS NombreEmpresa,
               (SELECT TOP 1 APELLIDOS_NOMBRES FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = V.Cedula) AS NombreTrabajador
        FROM {database}..VALIDACION_CORREO_SISTEMA V
        LEFT JOIN {database}..EMPRESAS E ON V.NitAportante = E.NIT
        WHERE V.ID = '{idRegistro}'"

            Dim dsDatos As DataSet = cls.CrearDS(sqlDatos)
            If dsDatos.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontraron los datos del registro.")
                Exit Sub
            End If

            Dim row = dsDatos.Tables(0).Rows(0)
            Dim empresa As String = If(IsDBNull(row("NombreEmpresa")), "EMPRESA DESCONOCIDA", row("NombreEmpresa").ToString())
            Dim trabajador As String = If(IsDBNull(row("NombreTrabajador")), "TRABAJADOR DESCONOCIDO", row("NombreTrabajador").ToString())
            Dim cedula As String = row("Cedula").ToString()
            Dim noRadicado As String = row("NO_RADICACION").ToString()
            Dim eps As String = row("Eps").ToString()
            Dim nit As String = row("NitAportante").ToString()
            Dim fecIni As String = CDate(row("FechaInicio")).ToString("dd/MM/yyyy")
            Dim fecFin As String = CDate(row("FechaFin")).ToString("dd/MM/yyyy")
            Dim dias As String = row("DiasPagar").ToString()

            ' ============================================================
            ' 3. Buscar la incapacidad ANTERIOR (prórroga)
            ' ============================================================
            Dim fechaInicioComparar As String = CDate(row("FechaInicio")).ToString("yyyy-MM-dd")
            Dim sqlAnterior As String =
        "SELECT TOP 1 NO_RADICACION, TXTNUMINCEPS, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD " &
        "FROM " & database & "..RADICACIONES " &
        "WHERE NUMERO_IDENTIFICACION = '" & cedula & "' " &
        "  AND NIT = '" & nit & "' " &
        "  AND NO_RADICACION <> '" & noRadicado & "' " &
        "  AND FECHA_FIN_INCAPACIDAD < CONVERT(DATE, '" & fechaInicioComparar & "', 120) " &
        "  AND DATEDIFF(DAY, FECHA_FIN_INCAPACIDAD, CONVERT(DATE, '" & fechaInicioComparar & "', 120)) BETWEEN 0 AND 30 " &
        "ORDER BY FECHA_FIN_INCAPACIDAD DESC"

            Dim dsAnterior As DataSet = cls.CrearDS(sqlAnterior)
            Dim numIncAnterior As String = "XXXXXXXXX"
            Dim fecIniAnterior As String = "XX/XX/XXXX"
            Dim fecFinAnterior As String = "XX/XX/XXXX"
            Dim diasAnterior As String = "XX"

            If dsAnterior.Tables(0).Rows.Count > 0 Then
                Dim rAnt = dsAnterior.Tables(0).Rows(0)
                numIncAnterior = If(IsDBNull(rAnt("TXTNUMINCEPS")), "XXXXXXXXX", rAnt("TXTNUMINCEPS").ToString().Trim())
                fecIniAnterior = CDate(rAnt("FECHA_INICIO_INCAPACIDAD")).ToString("dd/MM/yyyy")
                fecFinAnterior = CDate(rAnt("FECHA_FIN_INCAPACIDAD")).ToString("dd/MM/yyyy")
                diasAnterior = rAnt("DIAS_INCAPACIDAD").ToString().Trim()
            End If

            ' ============================================================
            ' 4. Generar el PDF con iText 7
            ' ============================================================
            Dim fileName As String = $"Carta_Prorroga_{cedula}_{DateTime.Now:yyyyMMddHHmmss}.pdf"
            Dim tempFolder As String = Server.MapPath("~/TempDocs/")
            If Not IO.Directory.Exists(tempFolder) Then IO.Directory.CreateDirectory(tempFolder)
            Dim filePath As String = IO.Path.Combine(tempFolder, fileName)

            Using fs As New IO.FileStream(filePath, IO.FileMode.Create)
                Dim writer As New PdfWriter(fs)
                writer.SetCloseStream(False)
                Using pdfDoc As New PdfDocument(writer)
                    Dim document As New Document(pdfDoc, iText.Kernel.Geom.PageSize.LETTER)
                    document.SetMargins(72, 72, 72, 72)

                    Dim fontNormal As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA)
                    Dim fontNegrita As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_BOLD)

                    ' --- Función auxiliar para agregar párrafos (CORREGIDA) ---
                    Dim AddParrafo = Sub(texto As String, esNegrita As Boolean, alineacion As Integer, espacioDespues As Single)
                                         Dim p As New Paragraph(texto)
                                         p.SetFont(If(esNegrita, fontNegrita, fontNormal))
                                         p.SetFontSize(11)
                                         p.SetTextAlignment(alineacion)
                                         p.SetMarginBottom(espacioDespues)
                                         document.Add(p)
                                     End Sub

                    ' --- Encabezado ---
                    AddParrafo("Respetados señores:", False, TextAlignment.LEFT, 12)
                    AddParrafo($"EPS {eps} Atr. Prestaciones Económicas", False, TextAlignment.LEFT, 12)
                    AddParrafo("Ciudad", False, TextAlignment.LEFT, 24)

                    AddParrafo("Asunto: Solicitud de revisión, validación, liquidación y pago de incapacidad – Prorroga Decreto 1427 de 2022", True, TextAlignment.JUSTIFIED, 12)
                    AddParrafo($"Trabajador: Sr(a). {trabajador} – CC {cedula}", False, TextAlignment.JUSTIFIED, 12)
                    AddParrafo($"Empleador: {empresa} – NIT {nit}", False, TextAlignment.JUSTIFIED, 24)

                    ' --- Cuerpo ---
                    AddParrafo($"Atentamente, nos permitimos solicitar de manera formal la validación, liquidación y reconocimiento económico de la incapacidad médica No. {noRadicado}, correspondiente al Sr(a). {trabajador}, identificado(a) con cédula de ciudadanía No. {cedula}, expedida por el periodo comprendido entre el {fecIni} y el {fecFin}, por un total de {dias} días con número de incapacidad {noRadicado}.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo($"Lo anterior, en consideración a que dicha incapacidad constituye una prórroga de la incapacidad anterior No. {numIncAnterior}, emitida entre el {fecIniAnterior} y el {fecFinAnterior}, por {diasAnterior} días, circunstancia que, de conformidad con lo previsto en el Decreto 1427 de 2022, y normas concordantes, implica la continuidad del evento de salud.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo("En tal sentido, y atendiendo al principio de integralidad y continuidad en la prestación del servicio de salud, dicha incapacidad no procede como un evento nuevo, razón por la cual corresponde el reconocimiento económico de los días de incapacidad causados, en los términos establecidos por la normativa vigente y la interpretación reiterada del sistema frente a incapacidades prorrogadas.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo("Adicionalmente, se precisa que la correcta clasificación de la incapacidad como prórroga tiene efectos directos en la obligación de reconocimiento económico por parte de esa entidad, evitando la fragmentación indebida del evento de salud y garantizando la protección del trabajador frente a contingencias económicas derivadas de la pérdida de capacidad laboral temporal.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo($"Para efectos de verificación y trámite, se adjuntan las incapacidades médicas emitida previamente, con el fin de que se proceda a la validación integral del caso y se adelante la correspondiente liquidación y pago de los valores adeudados a favor de la empresa {empresa}, identificada con NIT {nit}.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo("En virtud de lo anterior, solicitamos se emita respuesta de fondo dentro de los términos legales establecidos en la Ley 1755 de 2015, informando el estado del trámite y, de ser procedente, la fecha estimada de pago.", False, TextAlignment.JUSTIFIED, 12)

                    AddParrafo("Agradecemos remitir la respuesta al correo electrónico: xxxxxxxxx@xxxx.com.co", False, TextAlignment.JUSTIFIED, 24)

                    AddParrafo("Atentamente.", False, TextAlignment.LEFT, 48)

                    ' ============================================================
                    ' 5. Insertar la firma desde Azure
                    ' ============================================================
                    Try
                        Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                        Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient("FIRMAS/MARCE")
                        Dim fileClient As ShareFileClient = directoryClient.GetFileClient("firma.png")

                        If fileClient.Exists() Then
                            Dim downloadResponse = fileClient.Download()
                            Using ms As New IO.MemoryStream()
                                downloadResponse.Value.Content.CopyTo(ms)
                                Dim imgBytes As Byte() = ms.ToArray()

                                Dim firmaImg As iText.Layout.Element.Image = New iText.Layout.Element.Image(ImageDataFactory.Create(imgBytes))
                                firmaImg.SetWidth(130)
                                firmaImg.SetHeight(50)
                                firmaImg.SetHorizontalAlignment(TextAlignment.LEFT)
                                document.Add(firmaImg)
                            End Using
                        Else
                            AddParrafo("[Firma no encontrada en Azure]", False, TextAlignment.LEFT, 12)
                        End If
                    Catch exFirma As Exception
                        AddParrafo("[Error al cargar firma: " & exFirma.Message & "]", False, TextAlignment.LEFT, 12)
                    End Try

                    AddParrafo("Claudia Marcela Henao Jiménez", False, TextAlignment.LEFT, 12)
                    AddParrafo(empresa, False, TextAlignment.LEFT, 12)
                    AddParrafo("Anexo: Lo enunciado", False, TextAlignment.LEFT, 12)

                    document.Close()
                End Using
            End Using

            ' ============================================================
            ' 6. Descargar el PDF
            ' ============================================================
            Response.Clear()
            Response.ContentType = "application/pdf"
            Response.AppendHeader("Content-Disposition", $"attachment; filename={fileName}")
            Response.TransmitFile(filePath)
            Response.End()

            Try : IO.File.Delete(filePath) : Catch : End Try

        Catch ex As Exception
            reportarError("Error al generar la carta: " & ex.Message)
        End Try
    End Sub

#End Region

#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim prefijos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "gv", "mvi", "check"}
            Dim content As System.Web.UI.Control = Page.FindControl("ContentPlaceHolder2")
            If content IsNot Nothing Then
                OcultarControles(content.Controls, prefijos)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub OcultarControles(ByVal controls As System.Web.UI.ControlCollection, ByVal prefijos As String())
        For Each ctrl As System.Web.UI.Control In controls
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