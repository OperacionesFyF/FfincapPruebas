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
                sql = $"SELECT idperfil FROM usuarios WHERE email = '{Session("Email")}'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count > 0 Then
                    Session("perfilUsuario") = Convert.ToInt32(ds.Tables(0).Rows(0)("idperfil"))
                Else
                    Session("perfilUsuario") = 0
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
            If obtenerFilaEstado(sender, fila, estado) AndAlso (estado = "2" Or estado = "12" Or estado = "7" Or estado = "11" Or estado = "5" Or estado = "10" Or estado = "9" Or estado = "3") Then
                Session("numRadicado") = fila.Cells(1).Text
                Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=devuelta", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttRechazada_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            If Convert.ToInt32(Session("perfilUsuario")) = 4 Then Return
            Dim fila As GridViewRow
            Dim estado As String
            If obtenerFilaEstado(sender, fila, estado) AndAlso (estado = "2" Or estado = "12" Or estado = "7" Or estado = "11" Or estado = "5" Or estado = "10" Or estado = "9" Or estado = "3") Then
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
            ' ── Bloqueo servidor: perfil 4 no puede autorizar pago ─────────
            If Convert.ToInt32(Session("perfilUsuario")) = 4 Then Return
            ' ──────────────────────────────────────────────────────────────
            Dim fila As GridViewRow
            Dim estado As String
            If obtenerFilaEstado(sender, fila, estado) Then
                If (estado = "2" Or estado = "12" Or estado = "5" Or estado = "10" Or estado = "9" Or estado = "3") Then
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
            ' ── Bloqueo servidor: perfil 4 no puede autorizar sin pago ─────
            If Convert.ToInt32(Session("perfilUsuario")) = 4 Then Return
            ' ──────────────────────────────────────────────────────────────
            Dim fila As GridViewRow
            Dim estado As String
            If obtenerFilaEstado(sender, fila, estado) Then
                Dim diasIncap As Integer = Integer.Parse(fila.Cells(8).Text)

                If (estado = "2" Or estado = "12" Or estado = "7" Or estado = "11" Or estado = "5" Or estado = "10" Or estado = "9" Or estado = "3") Then
                    If estado = "7" OrElse diasIncap <= 2 Then
                        Session("numRadicado") = fila.Cells(1).Text
                        Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=autorizaSinPago", False)
                    Else
                        mostrarModal("Acción no permitida", "La incapacidad supera los 2 días.")
                    End If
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

            sql = "SELECT TOP 100 * " &
              " FROM " & database & "..RADICACIONES r " &
              " LEFT JOIN " & database & "..rtaeps h ON r.numrad = h.numrad " &
              " WHERE r.NIT = '" & nit & "' " &
              " AND ( " &
              "     r.ESTADO_INCAPACIDAD IN ('2', '12','5','10','9','3') " &
              "     OR ( " &
              "         r.ESTADO_INCAPACIDAD  IN ('7','11') " &
              "         AND ISNULL(h.VALAPR, 0) = 0 " &
              "     ) " &
              " ) " &
              " ORDER BY r.FECHA_RECEPCION DESC"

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
            sql = "SELECT NIT " &
        " FROM " & database & "..EMPRESAS " &
        " WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()

            Dim queryBase As String =
              " FROM " & database & "..RADICACIONES r " &
              " LEFT JOIN " & database & "..rtaeps h ON r.numrad = h.numrad " &
              " WHERE r.NIT = '" & nit & "' " &
              " AND ( " &
              "     r.ESTADO_INCAPACIDAD IN ('2', '12','5','10','9','3') " &
              "     OR ( " &
              "         r.ESTADO_INCAPACIDAD IN ('7','11') " &
              "         AND ISNULL(h.VALAPR, 0) = 0 " &
              "     ) " &
              " ) "

            Dim filtros As String = ""

            If Me.txtBusNumRad.Text.Trim() <> "" Then
                filtros &= " AND r.NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                filtros &= " AND r.NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                filtros &= " AND r.FECHA_INICIO_INCAPACIDAD = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                filtros &= " AND r.FECHA_RECEPCION = '" & Me.txtBusFecFF.Text.Trim() & "' "
            End If

            sql = "SELECT TOP 100 * " & queryBase & filtros & " ORDER BY r.FECHA_RECEPCION DESC"

            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_DataBound(sender As Object, e As EventArgs) Handles grdConfi.DataBound
        Try
            Dim perfil As Integer = 0
            If Session("perfilUsuario") IsNot Nothing Then
                perfil = Convert.ToInt32(Session("perfilUsuario"))
            End If

            For Each fila As GridViewRow In grdConfi.Rows
                Dim btnPdf As ImageButton = CType(fila.FindControl("UnirYDescargarPdfs"), ImageButton)
                If btnPdf IsNot Nothing Then
                    btnPdf.Visible = True
                End If

                If perfil = 4 Then
                    For Each col As DataControlField In grdConfi.Columns
                        If col.HeaderText = "Rechazada" OrElse
                       col.HeaderText = "Autoriza pago" OrElse
                       col.HeaderText = "Autoriza sin pago" Then
                            col.Visible = True
                        End If
                    Next
                End If
            Next

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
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