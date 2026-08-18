Imports System.Data.SqlClient
Imports Azure.Storage.Files.Shares
Public Class ListadoReenvioIncapacidades
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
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
                Case "ESTADO_12" : columna = "CANT_ESTADO_12"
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
        End Try
    End Sub

#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Request.QueryString("vistaPDF") = "true" Then
            MostrarPdfDesdeAzure()
            Return
        End If
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                If Session("idperfil")?.ToString() = "4" Then
                    grdConfi.Columns(12).Visible = False
                End If
                cargarListado()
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
    Protected Sub imgbttTramitada_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estado As String = filaSeleccionar.Cells(9).Text
            If estado = "3" Then
                Me.myModal.Style("display") = "block"
                Me.tituloModal.InnerText = "Cambiar estado de reenvío"
                Me.textoContenModal.InnerText = "¿Desea cambiar el estado de la incapacidad " & filaSeleccionar.Cells(1).Text & " al estado 12?"
                Me.hdfNumRad.Value = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
                Me.hdfNumRadicado.Value = filaSeleccionar.Cells(1).Text
                Me.hdfNumIdentificacion.Value = filaSeleccionar.Cells(3).Text
                Me.hdfFecInicio.Value = filaSeleccionar.Cells(5).Text
                Me.hdfFecFinal.Value = filaSeleccionar.Cells(6).Text
            Else
                Me.myModal.Style("display") = "block"
                Me.tituloModal.InnerText = "Acción no permitida"
                Me.textoContenModal.InnerText = "La incapacidad no se encuentra en estado 3."
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim numRadicado As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Session("numRadicado") = numRadicado
            Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=listadoReenviadas", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnAceptarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAceptar.Click
        Try
            Dim fechaInicio As Date = Date.ParseExact(Me.hdfFecInicio.Value, "dd/MM/yyyy", Globalization.CultureInfo.InvariantCulture)
            Dim fechaFinal As Date = Date.ParseExact(Me.hdfFecFinal.Value, "dd/MM/yyyy", Globalization.CultureInfo.InvariantCulture)
            Dim fechaInicioSql As String = fechaInicio.ToString("yyyy-MM-dd")
            Dim fechaFinalSql As String = fechaFinal.ToString("yyyy-MM-dd")
            sql = "SELECT NIT " &
              "FROM " & database & "..EMPRESAS " &
              "WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            Dim nit = ds.Tables(0).Rows(0)("NIT").ToString()

            sql = "UPDATE " & database & "..RADICACIONES SET " &
              "ESTADO_INCAPACIDAD = '12' " &
              "WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
              "NIT = '" & nit & "' AND " &
              "ESTADO_INCAPACIDAD <> '8' AND " &
              "NUMERO_IDENTIFICACION = '" & Me.hdfNumIdentificacion.Value & "' AND " &
              "FECHA_INICIO_INCAPACIDAD = '" & fechaInicioSql & "' AND " &
              "FECHA_FIN_INCAPACIDAD = '" & fechaFinalSql & "'"
            cls.Ejecutar(sql)
            RegistrarAccionUsuario("ESTADO_12")

            ocultarMensajes()
            mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                               "('Se actualizó ESTADO_INCAPACIDAD a 12 en RADICACIONES - NO_RADICACION: " & Me.hdfNumRadicado.Value &
                               ", NIT: " & nit &
                               ", NUMERO_IDENTIFICACION: " & Me.hdfNumIdentificacion.Value &
                               ", FECHA_INICIO_INCAPACIDAD: " & fechaInicioSql &
                               ", FECHA_FIN_INCAPACIDAD: " & fechaFinalSql &
                               "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                               "', 'ActualizarEstadoIncapacidad', '" & Me.hdfNumRadicado.Value & "')"
            cls.Ejecutar(logSql)
            sql = "SELECT * " &
              "FROM " & database & "..RADICACIONES " &
              "WHERE NIT = '" & nit & "' AND " &
              "ESTADO_INCAPACIDAD = '3' ORDER BY FECHA_RECEPCION DESC"
            ds = cls.CrearDS(sql)
            grdConfi.DataSource = ds
            grdConfi.DataBind()
            reportarExito("Se actualizó correctamente la incapacidad: " & Me.hdfNumRadicado.Value)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
        Me.myModal.Style("display") = "none"
    End Sub
    Protected Sub btnCerrarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCerrarModal.Click
        Me.myModal.Style("display") = "none"
    End Sub
#End Region

#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            sql = "SELECT NIT " &
            " FROM " & database & "..EMPRESAS " &
            " WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            Dim nit = ds.Tables(0).Rows(0)("NIT").ToString()
            sql = "SELECT TOP 100 *" &
            " FROM " & database & "..RADICACIONES " &
            " WHERE NIT = '" & nit & "' AND ESTADO_INCAPACIDAD = '3' ORDER BY FECHA_RECEPCION DESC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen incapacidades en estado 3.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim nit As String
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            sql = "SELECT NIT " &
            " FROM " & database & "..EMPRESAS " &
                " WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            nit = ds.Tables(0).Rows(0)("NIT").ToString()
            queryInicio = "SELECT TOP 100 * FROM " & database & "..RADICACIONES WHERE NIT = '" & nit & "' AND ESTADO_INCAPACIDAD = '3' "
            queryInicioBase = "SELECT TOP 100 * FROM " & database & "..RADICACIONES WHERE NIT = '" & nit & "' AND ESTADO_INCAPACIDAD = '3' "
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_INICIO_INCAPACIDAD = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_RECEPCION = '" & Me.txtBusFecFF.Text.Trim() & "' "
            End If
            If queryInicio <> queryInicioBase Then
                ds = cls.CrearDS(queryInicio)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            Else
                ds = cls.CrearDS(queryInicioBase)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Try
                Dim nit = DataBinder.Eval(e.Row.DataItem, "NIT").ToString()
                Dim numeroIdent = DataBinder.Eval(e.Row.DataItem, "NUMERO_IDENTIFICACION").ToString()
                Dim numeroRadicacion = DataBinder.Eval(e.Row.DataItem, "NO_RADICACION").ToString()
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
    Private Sub MostrarPdfDesdeAzure()
        Try
            Dim nit As String = Request.QueryString("nit")
            Dim numeroIdent As String = Request.QueryString("numeroIdent")
            Dim numeroRadicacion As String = Request.QueryString("radicacion")
            If String.IsNullOrEmpty(nit) OrElse String.IsNullOrEmpty(numeroIdent) OrElse String.IsNullOrEmpty(numeroRadicacion) Then
                Throw New Exception("Parámetros inválidos.")
            End If
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")
            If fileClient.Exists() Then
                Dim downloadResponse = fileClient.Download()
                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", $"inline; filename={numeroRadicacion}.pdf")
                Using stream As IO.Stream = downloadResponse.Value.Content
                    stream.CopyTo(Response.OutputStream)
                End Using
                Response.Flush()
                HttpContext.Current.ApplicationInstance.CompleteRequest()
            Else
                Response.Write("<script>alert('El archivo PDF no se encontró.'); window.close();</script>")
            End If
        Catch ex As Exception
            Response.Write("<script>alert('Error al mostrar el PDF: " & ex.Message.Replace("'", "\'") & "'); window.close();</script>")
        End Try
    End Sub
    Protected Sub UnirYDescargarPdfs_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim boton As ImageButton = CType(sender, ImageButton)
            Dim fila As GridViewRow = CType(boton.NamingContainer, GridViewRow)
            If fila.RowIndex < 0 OrElse grdConfi.DataKeys Is Nothing OrElse grdConfi.DataKeys.Count <= fila.RowIndex Then
                Throw New Exception("No se pudo obtener la fila seleccionada o los DataKeys.")
            End If
            Dim nit As String = fila.Cells(2).Text.Trim()
            Dim numeroRadicacion As String = fila.Cells(1).Text.Trim()
            Dim numeroIdent As String = fila.Cells(3).Text.Trim()
            If String.IsNullOrEmpty(nit) OrElse String.IsNullOrEmpty(numeroRadicacion) OrElse String.IsNullOrEmpty(numeroIdent) Then
                Throw New Exception("Los valores NIT, NUM_RADICACION o NUMERO_IDENTIFICACION están vacíos o nulos.")
            End If
            Dim url As String = $"{Request.Url.AbsolutePath}?vistaPDF=true&nit={nit}&numeroIdent={numeroIdent}&radicacion={numeroRadicacion}"
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirPDF", $"window.open('{url}', '_blank');", True)
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", $"alert('Error al abrir el PDF: {ex.Message.Replace("'", "\'")}');", True)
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


    Private Sub ocultarMensajes()
        Try
            Me.lblError.Text = ""
            Me.lblError.Visible = False
            Me.lblError.Visible = False
            Me.imgError.Visible = False
            Me.lblAdvertencia.Text = ""
            Me.lblAdvertencia.Visible = False
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
            Me.lblExito.Text = ""
            Me.lblExito.Visible = False
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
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
