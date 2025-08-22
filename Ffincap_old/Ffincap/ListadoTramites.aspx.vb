Imports Azure.Storage.Files.Shares

Public Class ListadoTramites
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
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
            grdConfi.PageIndex = e.NewPageIndex
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function obtenerFilaEstado(sender As Object, ByRef fila As GridViewRow, ByRef estado As String) As Boolean
        Dim boton As ImageButton = CType(sender, ImageButton)
        Dim celda As TableCell = boton.Parent
        fila = CType(celda.Parent, GridViewRow)
        estado = fila.Cells(10).Text
        Return True
    End Function
    Protected Sub imgbttDevuelta_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila As GridViewRow
            Dim estado As String
            If obtenerFilaEstado(sender, fila, estado) AndAlso (estado = "2" Or estado = "12") Then
                Session("numRadicado") = fila.Cells(1).Text
                Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=devuelta", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttRechazada_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila As GridViewRow
            Dim estado As String
            If obtenerFilaEstado(sender, fila, estado) AndAlso (estado = "2" Or estado = "12") Then
                Session("numRadicado") = fila.Cells(1).Text
                Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=rechazada", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttTramitada_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila As GridViewRow
            Dim estado As String
            If obtenerFilaEstado(sender, fila, estado) AndAlso estado = "8" Then
                With fila
                    myModal.Style("display") = "block"
                    tituloModal.InnerText = "Cambiar estado a tramitada"
                    textoContenModal.InnerText = $"¿Desea cambiar el estado de la incapacidad { .Cells(2).Text }, con número de identificación { .Cells(4).Text } que empieza el día { .Cells(6).Text } y finaliza el día { .Cells(7).Text } al estado 2?"
                    hdfNumRad.Value = .Cells(1).Text
                    hdfNumRadicado.Value = .Cells(2).Text
                    hdfNumIdentificacion.Value = .Cells(4).Text
                    hdfFecInicio.Value = .Cells(6).Text
                    hdfFecFinal.Value = .Cells(7).Text
                End With
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttAutorizaPago_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila As GridViewRow
            Dim estado As String
            If obtenerFilaEstado(sender, fila, estado) Then
                Dim valorIncap As Integer = Integer.Parse(fila.Cells(11).Text)
                If (estado = "2" Or estado = "12") And valorIncap > 0 Then
                    Session("numRadicado") = fila.Cells(1).Text
                    Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=autorizaPago", False)
                Else
                    mostrarModal("Acción no permitida", "La incapacidad debe tener un valor superior a 0.")
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttAutorizaSinPago_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila As GridViewRow
            Dim estado As String
            If obtenerFilaEstado(sender, fila, estado) Then
                Dim diasIncap As Integer = Integer.Parse(fila.Cells(8).Text)
                If (estado = "2" Or estado = "12") And diasIncap <= 2 Then
                    Session("numRadicado") = fila.Cells(1).Text
                    Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=autorizaSinPago", False)
                Else
                    mostrarModal("Acción no permitida", "La incapacidad supera los 2 días.")
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub mostrarModal(titulo As String, contenido As String)
        myModal.Style("display") = "block"
        tituloModal.InnerText = titulo
        textoContenModal.InnerText = contenido
    End Sub
    Protected Sub btnAceptarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAceptarModal.Click
        Try
            sql = $"SELECT NIT FROM {database}..EMPRESAS WHERE CODEMP = '{Session("empresa")}'"
            ds = cls.CrearDS(sql)
            Dim nit = ds.Tables(0).Rows(0)("NIT").ToString()
            sql = $"UPDATE {database}..RADICACIONES SET ESTADO_INCAPACIDAD = '2' WHERE NUMRAD = '{hdfNumRad.Value}' AND NO_RADICACION = '{hdfNumRadicado.Value}' AND NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{hdfNumIdentificacion.Value}' AND FECHA_INICIO_INCAPACIDAD = '{CDate(hdfFecInicio.Value):yyyy-MM-dd}' AND FECHA_FIN_INCAPACIDAD = '{CDate(hdfFecFinal.Value):yyyy-MM-dd}'"
            cls.Ejecutar(sql)
            sql = $"SELECT * FROM {database}..RADICACIONES WHERE NIT = '{nit}' AND ESTADO_INCAPACIDAD IN ('2','8') ORDER BY FECHA_RECEPCION DESC"
            ds = cls.CrearDS(sql)
            grdConfi.DataSource = ds
            grdConfi.DataBind()
            reportarExito("Se actualizó correctamente la incapacidad: " & hdfNumRadicado.Value)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
        myModal.Style("display") = "none"
    End Sub
    Protected Sub btnCerrarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCerrarModal.Click
        myModal.Style("display") = "none"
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
            " WHERE NIT = '" & nit & "' AND " &
            " ESTADO_INCAPACIDAD IN ('2','12') ORDER BY FECHA_RECEPCION DESC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen incapacidades en estado 2.")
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
            queryInicio = "SELECT TOP 100 * FROM " & database & "..RADICACIONES WHERE NIT = '" & nit & "' AND ESTADO_INCAPACIDAD IN ('2','12') "
            queryInicioBase = "SELECT TOP 100 * FROM " & database & "..RADICACIONES WHERE NIT = '" & nit & "' AND ESTADO_INCAPACIDAD IN ('2','12') "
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

                Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
                Dim shareName As String = "soportes"
                Dim shareClient As New ShareClient(connectionString, shareName)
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

            Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
            Dim shareName As String = "soportes"

            Dim shareClient As New ShareClient(connectionString, shareName)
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

            Dim nit As String = fila.Cells(3).Text.Trim()
            Dim numeroRadicacion As String = fila.Cells(2).Text.Trim()
            Dim numeroIdent As String = fila.Cells(4).Text.Trim()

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