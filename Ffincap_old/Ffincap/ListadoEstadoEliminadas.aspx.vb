Public Class ListadoEstadoEliminadas
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

#End Region

#Region "Acciones Forma"

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                If Session("idperfil")?.ToString() <> "1" Then
                    grdConfi.Columns(11).Visible = False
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


    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs) _
    Handles grdConfi.PageIndexChanging
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
            cargarListado()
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
            Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=listadoEliminadas", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub imgbttTramitada_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try

            Dim imgBtn As ImageButton = CType(sender, ImageButton)
            Dim filaSeleccionar As GridViewRow = CType(imgBtn.NamingContainer, GridViewRow)

            Dim estado As String = filaSeleccionar.Cells(9).Text

            If estado = "6" Then
                Me.hdfMostrarModal.Value = "1"
                Me.tituloModal.InnerText = "Tramitar Incapacidad"
                Me.textoContenModal.InnerText = "¿Desea marcar la incapacidad " & filaSeleccionar.Cells(1).Text & " como TRAMITADA (Estado 12)?"
                Me.hdfNumRad.Value = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0).ToString()
                Me.hdfNumRadicado.Value = filaSeleccionar.Cells(1).Text
                Me.hdfNumIdentificacion.Value = filaSeleccionar.Cells(3).Text
                If filaSeleccionar.Cells(5).Text <> "" Then
                    Me.hdfFecInicio.Value = filaSeleccionar.Cells(5).Text
                End If
                If filaSeleccionar.Cells(6).Text <> "" Then
                    Me.hdfFecFinal.Value = filaSeleccionar.Cells(6).Text
                End If
            Else
                Me.hdfMostrarModal.Value = "1"
                Me.tituloModal.InnerText = "Acción no permitida"
                Me.textoContenModal.InnerText = "La incapacidad no se encuentra en un estado válido. Estado actual: " & estado
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnAceptarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAceptar.Click
        Try
            Dim numrad As String = Me.hdfNumRad.Value

            sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()

            sql = "UPDATE " & database & "..RADICACIONES SET " &
              "ESTADO_INCAPACIDAD = '12' " &
              "WHERE NUMRAD = '" & numrad & "' AND NIT = '" & nit & "'"

            cls.Ejecutar(sql)

            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                               "('Se actualizó ESTADO_INCAPACIDAD a 12 (TRAMITADA) - NUMRAD: " & numrad &
                               ", NIT: " & nit &
                               ", NO_RADICACION: " & Me.hdfNumRadicado.Value &
                               "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), " &
                               "'INFO', '" & Session("usuario") & "', 'TramitarIncapacidad', '" & Me.hdfNumRadicado.Value & "')"
            cls.Ejecutar(logSql)

            cargarListado()
            reportarExito("La incapacidad " & Me.hdfNumRadicado.Value & " ha sido marcada como TRAMITADA (Estado 12)")

        Catch ex As Exception
            reportarError(ex.Message)
        End Try

        Me.hdfMostrarModal.Value = "0"
    End Sub
    Protected Sub btnCerrarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCerrarModal.Click
        Me.hdfMostrarModal.Value = "0"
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
            " WHERE NIT = '" & nit & "' AND ESTADO_INCAPACIDAD = '6' ORDER BY FECHA_RECEPCION DESC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen incapacidades.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub cargarBusqueda()
        Try

            '''''' INICIO NUEVO 22/12/2023

            Dim nit As String
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String

            sql = "SELECT NIT " &
            " FROM " & database & "..EMPRESAS " &
                " WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)

            nit = ds.Tables(0).Rows(0)("NIT").ToString()

            queryInicio = "SELECT TOP 100 * FROM " & database & "..RADICACIONES WHERE NIT = '" & nit & "' AND ESTADO_INCAPACIDAD = '6' "
            queryInicioBase = "SELECT TOP 100 * FROM " & database & "..RADICACIONES WHERE NIT = '" & nit & "' AND ESTADO_INCAPACIDAD = '6' "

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