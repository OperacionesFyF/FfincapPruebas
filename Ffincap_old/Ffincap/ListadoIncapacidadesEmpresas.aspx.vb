Imports System.Data.SqlClient
Imports Azure.Storage.Files.Shares

Public Class ListadoIncapacidadesEmpresas
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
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
                CargarOrigen()
                Dim nit As String = ObtenerNit()
                txtBusNumRad.Visible = (nit = "860015536")
                lblBusNumRad.Visible = (nit = "860015536")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function ObtenerNit() As String
        sql = "SELECT NIT " &
        " FROM " & database & "..EMPRESAS " &
        " WHERE CODEMP = '" & Session("empresa") & "'"
        ds = cls.CrearDS(sql)
        Return ds.Tables(0).Rows(0)("NIT").ToString()
    End Function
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
            Dim numRadicado As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values("NUMRAD").ToString()
            Dim nit As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values("NIT").ToString()
            ' Se guarda en sesión por si el botón "Descargar PDF" del modal la necesita
            Session("numRadicado") = numRadicado
            Session("nit") = nit
            hfNumRadSeleccionado.Value = numRadicado

            CargarDetalleModal(numRadicado, nit)

            ' Refresca el UpdatePanel del modal y lo abre en el cliente
            upnlModal.Update()
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal_" & numRadicado, "abrirModalDetalle();", True)
        Catch ex As Exception
            lblErrorModal.Text = "Error al abrir el detalle: " & ex.Message
            lblErrorModal.Visible = True
            upnlModal.Update()
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalErr", "abrirModalDetalle();", True)
        End Try
    End Sub

    Private Sub CargarDetalleModal(numRadicado As String, nit As String)
        lblErrorModal.Visible = False

        Dim sqlDet As String = "SELECT TOP 1 * FROM " & database & "..RADICACIONES WHERE NUMRAD = '" & numRadicado & "' AND NIT = '" & nit & "'"
        Dim dsDet As DataSet = cls.CrearDS(sqlDet)

        If dsDet Is Nothing OrElse dsDet.Tables.Count = 0 OrElse dsDet.Tables(0).Rows.Count = 0 Then
            lblErrorModal.Text = "No se encontró información para el radicado."
            lblErrorModal.Visible = True
            Return
        End If

        Dim row As DataRow = dsDet.Tables(0).Rows(0)
        Dim nitE As String = row("NIT").ToString()
        Dim numIdentificacion As String = row("NUMERO_IDENTIFICACION").ToString()

        lblMIdentificacion.Text = numIdentificacion
        lblMNumIncap.Text = row("NO_RADICACION").ToString()

        Dim fecRecepcionDt As Date = If(IsDBNull(row("FECHA_RECEPCION")), Date.MinValue, CDate(row("FECHA_RECEPCION")))
        Dim fecInicioDt As Date = If(IsDBNull(row("FECHA_INICIO_INCAPACIDAD")), Date.MinValue, CDate(row("FECHA_INICIO_INCAPACIDAD")))
        Dim fecFinDt As Date = If(IsDBNull(row("FECHA_FIN_INCAPACIDAD")), Date.MinValue, CDate(row("FECHA_FIN_INCAPACIDAD")))

        lblMFecRecepcion.Text = If(fecRecepcionDt = Date.MinValue, "", fecRecepcionDt.ToString("dd/MM/yyyy"))
        lblMFecInicio.Text = If(fecInicioDt = Date.MinValue, "", fecInicioDt.ToString("dd/MM/yyyy"))
        lblMFecFin.Text = If(fecFinDt = Date.MinValue, "", fecFinDt.ToString("dd/MM/yyyy"))
        lblMDias.Text = row("DIAS_INCAPACIDAD").ToString()
        lblMDiagnostico.Text = row("DIAGNOSTICO").ToString()
        lblMFecCausacion.Text = If(IsDBNull(row("FECCAU")), "", CDate(row("FECCAU")).ToString("dd/MM/yyyy"))
        lblMValorIncap.Text = row("VALINC").ToString()


        Dim contingencia As String = row("TIPO_CONTINGENCIA").ToString()
        Dim estado As String = row("ESTADO_INCAPACIDAD").ToString()
        Dim CAUDEV As String = row("CAUDEV").ToString()

        ' Estado
        sql = "SELECT DESCIPCION_ESTADO_INCAPACIDAD FROM " & database & "..ESTADOS_INCAPACIDAD WHERE ESTADO_INCAPACIDAD = '" & estado & "'"
        ds = cls.CrearDS(sql)
        If ds.Tables(0).Rows.Count > 0 Then
            lblMEstado.Text = ds.Tables(0).Rows(0)("DESCIPCION_ESTADO_INCAPACIDAD").ToString()
        End If

        ' Empleado / ARL
        sql = "SELECT TOP 1 APELLIDOS_NOMBRES, CODARL FROM " & database & "..EMPLEADO WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "'"
        Dim dsEmp As DataSet = cls.CrearDS(sql)
        Dim arl As String = ""
        If dsEmp.Tables(0).Rows.Count > 0 Then
            lblMNombre.Text = dsEmp.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
            arl = dsEmp.Tables(0).Rows(0)("CODARL").ToString()
        End If

        ' EPS
        sql = "SELECT NOMBRE_EPS FROM " & database & "..EPSS WHERE EPS = " &
              "(SELECT TOP 1 CODEPS FROM " & database & "..HISTORICO_EPSS " &
              "WHERE NUM_IDENTIFICACION_EMPLEADO = '" & numIdentificacion & "' " &
              "AND '" & fecInicioDt.ToString("yyyy-MM-dd") & "' >= FECHA_INICIAL AND '" & fecFinDt.ToString("yyyy-MM-dd") & "' <= FECHA_FINAL)"
        ds = cls.CrearDS(sql)
        If ds.Tables(0).Rows.Count > 0 Then
            lblMEps.Text = ds.Tables(0).Rows(0)("NOMBRE_EPS").ToString()
        End If

        ' ARL
        If Not String.IsNullOrEmpty(arl) Then
            sql = "SELECT NOMBRE_ARL FROM " & database & "..ARLS WHERE ARL = '" & arl & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                lblMArl.Text = ds.Tables(0).Rows(0)("NOMBRE_ARL").ToString()
            End If
        End If

        ' Contingencia
        sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA = '" & contingencia & "'"
        ds = cls.CrearDS(sql)
        If ds.Tables(0).Rows.Count > 0 Then
            lblMContingencia.Text = ds.Tables(0).Rows(0)("DESCRIPCION_TIPO_CONTINGENCIA").ToString()
        End If

        ' Empresa
        sql = $"SELECT EMPRESA FROM {database}..EMPRESAS WHERE NIT = '{nitE}'"
        Dim dsEmpresa As DataSet = cls.CrearDS(sql)
        If dsEmpresa.Tables(0).Rows.Count > 0 Then
            lblMNit.Text = nitE & " - " & dsEmpresa.Tables(0).Rows(0)("EMPRESA").ToString()
        Else
            lblMNit.Text = nitE
        End If
        ' Respuesta EPS (pago)
        sql = "SELECT TOP 1 * FROM " & database & "..RTAEPS WHERE NUMRAD = '" & numRadicado & "'"
        ds = cls.CrearDS(sql)
        If ds.Tables(0).Rows.Count > 0 Then
            Dim rta As DataRow = ds.Tables(0).Rows(0)
            lblMDiasRec.Text = rta("NUMDIAREC").ToString()
            lblMValorPag.Text = rta("VALAPR").ToString()
            lblMFecPag.Text = If(IsDBNull(rta("FECPAG")), "", CDate(rta("FECPAG")).ToString("dd/MM/yyyy"))
            lblMRecibo.Text = rta("NUMCOMPAG").ToString()
            lblMEntidad.Text = rta("OBSERV").ToString()
        End If
        ' Causal devolución
        sql = "SELECT DESCRIPCIONSIT FROM " & database & "..TIPOSCAUST WHERE CODSINTR = '" & CAUDEV & "'"
        ds = cls.CrearDS(sql)
        If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
            lblMDevolucion.Text = ds.Tables(0).Rows(0)("DESCRIPCIONSIT").ToString()
        Else
            lblMDevolucion.Text = "Sin causal de devolución"
        End If

        ' Desglose de pagos (solo se muestra si HISPAGOS tiene más de 1 registro)
        CargarDesglosePagosModal(numRadicado)
    End Sub

    Private Sub CargarDesglosePagosModal(numRadicado As String)
        Try
            sql = "SELECT NUMDIAREC, VALAPR, OBSERV, NUMCOMPAG, FECPAG " &
                  "FROM " & database & "..HISPAGOS " &
                  "WHERE NUMRAD = '" & numRadicado & "' " &
                  "ORDER BY FECPAG DESC"
            Dim dsPagos As DataSet = cls.CrearDS(sql)

            If dsPagos IsNot Nothing AndAlso dsPagos.Tables.Count > 0 AndAlso dsPagos.Tables(0).Rows.Count > 1 Then
                rptPagosModal.DataSource = dsPagos.Tables(0)
                rptPagosModal.DataBind()
                pnlDesglosePagosModal.Visible = True
            Else
                pnlDesglosePagosModal.Visible = False
            End If
        Catch ex As Exception
            pnlDesglosePagosModal.Visible = False
        End Try
    End Sub
    Protected Sub btnDescargarPdfModal_Click(sender As Object, e As EventArgs)
        Try
            Dim nit As String = Session("nit")
            Dim numRadicado As String = hfNumRadSeleccionado.Value
            Dim numIdentificacion As String = lblMIdentificacion.Text
            Dim nombreArchivo As String = lblMNumIncap.Text & ".pdf"

            Dim usuarioEmail As String = If(Session("Email") IsNot Nothing, Session("Email").ToString(), "Desconocido")
            Dim usuarioNombre As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "Desconocido")
            Dim empresaNombre As String = If(Session("Empresa") IsNot Nothing, Session("Empresa").ToString(), "Desconocida")

            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(nombreArchivo)

            If fileClient.Exists() Then
                Dim mensaje As String = "El usuario con correo " & usuarioEmail &
                                    " perteneciente de la empresa " & empresaNombre &
                                    " con nit " & nit &
                                    " descargó el documento: " & nombreArchivo &
                                    " del usuario con numero de identificacion: " & numIdentificacion
                Dim logSql As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                   "VALUES ('" & mensaje.Replace("'", "''") & "', " &
                                   "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
                                   "'INFO', '" & usuarioNombre & "', 'DESCARGA PDF', '" & nit & "')"
                cls.Ejecutar(logSql)

                Dim downloadResponse = fileClient.Download()
                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", "attachment; filename=" & nombreArchivo)
                Using stream As IO.Stream = downloadResponse.Value.Content
                    stream.CopyTo(Response.OutputStream)
                End Using
                Response.Flush()
                Response.End()
            Else
                lblErrorModal.Text = "El archivo PDF no se encontró en Azure Files."
                lblErrorModal.Visible = True
                upnlModal.Update()
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalPdfErr", "abrirModalDetalle();", True)
            End If
        Catch ex As Exception
            lblErrorModal.Text = "Error al descargar el PDF: " & ex.Message
            lblErrorModal.Visible = True
            upnlModal.Update()
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalPdfErr2", "abrirModalDetalle();", True)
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

            Dim fromJoin As String = " FROM " & database & "..RADICACIONES R " &
        " INNER JOIN " & database & "..EMPLEADO E " &
        " ON E.NIT_EMPRESA = R.NIT AND E.NUMERO_IDENTIFICACION = R.NUMERO_IDENTIFICACION " &
        " LEFT JOIN " & database & "..RTAEPS L " &  ' Cambiado a LEFT JOIN
        " ON L.NUMRAD = R.NUMRAD "

            If nit = "2" Then
                sql = "SELECT TOP 300 R.*, E.APELLIDOS_NOMBRES, L.VALAPR " & fromJoin &
            " WHERE R.NIT IN ('800070965','800226175','830054090','830501720','860007335','860013626','860079456','860501448','860502036','890300383','900164089','900716160','900780571','901040215','901043534','901196014','901489480','901521912','901528731') " &
            " ORDER BY R.FECHA_INICIO_INCAPACIDAD DESC"
                ds = cls.CrearDS(sql)
            ElseIf nit = "1" Then
                sql = "SELECT TOP 300 R.*, E.APELLIDOS_NOMBRES, L.VALAPR " & fromJoin &
            " ORDER BY R.FECHA_INICIO_INCAPACIDAD DESC"
                ds = cls.CrearDS(sql)
            Else
                sql = "SELECT TOP 300 R.*, E.APELLIDOS_NOMBRES, L.VALAPR " & fromJoin &
            " WHERE R.NIT = '" & nit & "' ORDER BY R.FECHA_INICIO_INCAPACIDAD DESC"
                ds = cls.CrearDS(sql)
            End If

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones registradas.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()

            grdConfi.Columns(9).Visible = (nit = "860015536")

            grdConfi.Columns(1).Visible = (nit = "2")

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub CargarOrigen()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT ORIGEN_ENFERMEDAD, DESCRIPCION_ORIGEN_ENFERMEDAD FROM ORIGEN_ENFERMEDADES"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlOrigen.DataSource = reader
            ddlOrigen.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
            ddlOrigen.DataValueField = "ORIGEN_ENFERMEDAD"
            ddlOrigen.DataBind()
        End Using
        ddlOrigen.Items.Insert(0, New ListItem("Origen", ""))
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

            ' R = RADICACIONES, E = EMPLEADO (APELLIDOS_NOMBRES), L = RTAEPS (VALAPR)
            Dim fromJoin As String = " FROM " & database & "..RADICACIONES R " &
        " INNER JOIN " & database & "..EMPLEADO E " &
        " ON E.NIT_EMPRESA = R.NIT AND E.NUMERO_IDENTIFICACION = R.NUMERO_IDENTIFICACION " &
        " LEFT JOIN " & database & "..RTAEPS L " &  ' Cambiado a LEFT JOIN
        " ON L.NUMRAD = R.NUMRAD "

            If nit = "2" Then
                queryInicio = "SELECT TOP 200 R.*, E.APELLIDOS_NOMBRES, L.VALAPR " & fromJoin &
            " WHERE R.NIT IN ('800070965','800226175','830054090','830501720','860007335','860013626','860079456','860501448','860502036','890300383','900164089','900716160','900780571','901040215','901043534','901196014','901489480','901521912','901528731') "
            ElseIf nit = "1" Then
                queryInicio = "SELECT TOP 200 R.*, E.APELLIDOS_NOMBRES, L.VALAPR " & fromJoin & " WHERE 1=1 "
            Else
                queryInicio = "SELECT TOP 200 R.*, E.APELLIDOS_NOMBRES, L.VALAPR " & fromJoin & " WHERE R.NIT = '" & nit & "' "
            End If

            queryInicioBase = queryInicio
            queryFinalBase = " ORDER BY R.FECHA_INICIO_INCAPACIDAD DESC"

            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " R.TXTMEDTELCTO = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " R.NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " R.FECHA_INICIO_INCAPACIDAD = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " R.FECHA_FIN_INCAPACIDAD = '" & Me.txtBusFecFF.Text.Trim() & "' "
            End If
            If Me.txtNombre.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " E.APELLIDOS_NOMBRES LIKE '%" & Me.txtNombre.Text.Trim() & "%' "
            End If
            If Me.ddlOrigen.SelectedValue.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " R.TIPO_CONTINGENCIA = '" & Me.ddlOrigen.SelectedValue.Trim() & "' "
            End If

            If queryInicio <> queryInicioBase Then
                ds = cls.CrearDS(queryInicio & queryFinalBase)
            Else
                ds = cls.CrearDS(queryInicioBase & queryFinalBase)
            End If

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()

            grdConfi.Columns(9).Visible = (nit = "860015536")

            grdConfi.Columns(1).Visible = (nit = "2")

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Try
                ' Intentar obtener el NIT y otros datos
                Dim nit As String = ""
                Dim numeroIdent As String = ""
                Dim numeroRadicacion As String = ""

                Try
                    nit = DataBinder.Eval(e.Row.DataItem, "NIT").ToString()
                Catch ex As Exception
                    nit = ""
                End Try

                Try
                    numeroIdent = DataBinder.Eval(e.Row.DataItem, "NUMERO_IDENTIFICACION").ToString()
                Catch ex As Exception
                    numeroIdent = ""
                End Try

                Try
                    numeroRadicacion = DataBinder.Eval(e.Row.DataItem, "NO_RADICACION").ToString()
                Catch ex As Exception
                    numeroRadicacion = ""
                End Try

                ' Solo intentar conectar a Azure si tenemos todos los datos necesarios
                If Not String.IsNullOrEmpty(nit) AndAlso Not String.IsNullOrEmpty(numeroIdent) AndAlso Not String.IsNullOrEmpty(numeroRadicacion) Then
                    Try
                        Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                        Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
                        Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")
                        Dim btnUnirYDescargarPdfs As ImageButton = CType(e.Row.FindControl("UnirYDescargarPdfs"), ImageButton)
                        If btnUnirYDescargarPdfs IsNot Nothing Then
                            btnUnirYDescargarPdfs.Visible = fileClient.Exists()
                        End If
                    Catch ex As Exception
                        ' Si falla Azure, ocultar el botón
                        Dim btnUnirYDescargarPdfs As ImageButton = CType(e.Row.FindControl("UnirYDescargarPdfs"), ImageButton)
                        If btnUnirYDescargarPdfs IsNot Nothing Then
                            btnUnirYDescargarPdfs.Visible = False
                        End If
                    End Try
                Else
                    ' Si faltan datos, ocultar el botón
                    Dim btnUnirYDescargarPdfs As ImageButton = CType(e.Row.FindControl("UnirYDescargarPdfs"), ImageButton)
                    If btnUnirYDescargarPdfs IsNot Nothing Then
                        btnUnirYDescargarPdfs.Visible = False
                    End If
                End If
            Catch ex As Exception
                ' Silenciar errores en RowDataBound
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

            Dim rowIndex As Integer = fila.RowIndex

            If rowIndex < 0 OrElse grdConfi.DataKeys Is Nothing OrElse grdConfi.DataKeys.Count <= rowIndex Then
                Throw New Exception("No se pudo obtener la fila seleccionada o los DataKeys.")
            End If

            Dim nit As String = grdConfi.DataKeys(rowIndex).Values("NIT").ToString().Trim()
            Dim numeroRadicacion As String = grdConfi.DataKeys(rowIndex).Values("NO_RADICACION").ToString().Trim()
            Dim numeroIdent As String = grdConfi.DataKeys(rowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()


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