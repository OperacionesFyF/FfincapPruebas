Imports System.Security.Cryptography.X509Certificates
Imports Azure.Storage.Files.Shares

Public Class ListadoIncapacidadesEmpresas
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"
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
            Me.grdConfi.PageIndex = e.NewPageIndex
            cargarBusqueda()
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
            Dim nit As String = filaSeleccionar.Cells(1).Text
            Session("numRadicado") = numRadicado
            Session("nit") = nit
            Response.Redirect("~/DetalleIncapacidad.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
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
            If nit = "2" Then
                sql = "SELECT TOP 300 * " &
                " FROM " & database & "..RADICACIONES " &
                    " WHERE NIT  IN ('800070965','800226175','830054090','830501720','860007335','860013626','860079456','860501448','860502036','890300383','900164089','900716160','900780571','901040215','901043534','901196014','901489480','901521912','901528731')ORDER BY FECHA_INICIO_INCAPACIDAD DESC"
                ds = cls.CrearDS(sql)
            ElseIf nit = "1" Then
                sql = "SELECT TOP 300 * " &
            " FROM " & database & "..RADICACIONES " &
                " ORDER BY FECHA_INICIO_INCAPACIDAD DESC"
                ds = cls.CrearDS(sql)
            Else
                sql = "SELECT TOP 300 * " &
            " FROM " & database & "..RADICACIONES " &
                " WHERE NIT = '" & nit & "' ORDER BY FECHA_INICIO_INCAPACIDAD DESC"
                ds = cls.CrearDS(sql)
            End If

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones registradas.")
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
            Dim queryFinalBase As String
            sql = "SELECT NIT " &
            " FROM " & database & "..EMPRESAS " &
                " WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            nit = ds.Tables(0).Rows(0)("NIT").ToString()
            If nit = "2" Then
                queryInicio = "SELECT TOP 200 * FROM " & database & "..RADICACIONES WHERE NIT  IN ('800070965','800226175','830054090','830501720','860007335','860013626','860079456','860501448','860502036','890300383','900164089','900716160','900780571','901040215','901043534','901196014','901489480','901521912','901528731') "
            ElseIf nit = "1" Then
                queryInicio = "SELECT TOP 200 * FROM " & database & "..RADICACIONES"
            Else
                queryInicio = "SELECT TOP 200 * FROM " & database & "..RADICACIONES WHERE NIT = '" & nit & "' "
            End If
            If nit = "2" Then
                queryInicioBase = "SELECT TOP 200 * FROM " & database & "..RADICACIONES WHERE  IN ('800070965','800226175','830054090','830501720','860007335','860013626','860079456','860501448','860502036','890300383','900164089','900716160','900780571','901040215','901043534','901196014','901489480','901521912','901528731') "
            ElseIf nit = "1" Then
                queryInicioBase = "SELECT TOP 200 * FROM " & database & "..RADICACIONES  "
            Else
                queryInicioBase = "SELECT TOP 200 * FROM " & database & "..RADICACIONES WHERE NIT = '" & nit & "' "
            End If
            queryFinalBase = " ORDER BY FECHA_INICIO_INCAPACIDAD DESC"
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
                ds = cls.CrearDS(queryInicio & queryFinalBase)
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
            ' Datos del usuario desde sesión
            Dim usuarioEmail As String = If(Session("Email") IsNot Nothing, Session("Email").ToString(), "Desconocido")
            Dim usuarioNombre As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "Desconocido")
            Dim empresaNombre As String = If(Session("Empresa") IsNot Nothing, Session("Empresa").ToString(), "Desconocida")
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")
            If fileClient.Exists() Then
                ' Detectar si es visualización o descarga
                Dim disposition As String = Request.QueryString("disposition")
                Dim esDescarga As Boolean = (disposition = "download")
                Dim accion As String = If(esDescarga, "DESCARGA", "VISUALIZACIÓN")

                ' ---- LOG para registrar quien vio el pdf----
                Dim mensaje As String = "El usuario con correo " & usuarioEmail &
                                    " perteneciente de la empresa " & empresaNombre &
                                    " con nit " & nit &
                                    " realizó la " & accion &
                                    " del documento radicado: " & numeroRadicacion &
                                    " del usuario con numero de identificacion: " & numeroIdent
                Dim logSql As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                   "VALUES ('" & mensaje.Replace("'", "''") & "', " &
                                   "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
                                   "'INFO', '" & usuarioNombre & "', '" & accion & " PDF', '" & nit & "')"
                cls.Ejecutar(logSql)

                Dim downloadResponse = fileClient.Download()
                Response.Clear()
                Response.ContentType = "application/pdf"

                ' inline = visualizar en navegador / attachment = forzar descarga
                Dim contentDisposition As String = If(esDescarga, "attachment", "inline")
                Response.AddHeader("Content-Disposition", $"{contentDisposition}; filename={numeroRadicacion}.pdf")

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

            Dim nit As String = fila.Cells(1).Text.Trim()
            Dim numeroRadicacion As String = fila.Cells(2).Text.Trim()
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