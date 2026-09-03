Imports System.Data.SqlClient
Imports System.IO
Imports Azure.Storage.Files.Shares
Public Class ConsolaAdministracion
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
    Dim mdIncap As New ModelIncapacidad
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
                CargarEstadosBusqueda()
                CargarEPSBusqueda()
                CargarOrigenesBusqueda()
                CargarDiagnosticos()
                CargarTiposContingenciaBusqueda()
                CargarCaudevBusqueda()
                CargartipospagBusqueda()
                CargartiposrecBusqueda()
            Else
                ' Si el modal estaba abierto y es un postback, restaurarlo
                If ModalAbierto Then
                    ' Verificar que los datos de sesión aún existan
                    Dim seleccionados As List(Of String) = TryCast(Session("EdicionMasiva_NumRads"), List(Of String))
                    If seleccionados IsNot Nothing AndAlso seleccionados.Count > 0 Then
                        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "restaurarModal", "mostrarModalEdicion();", True)
                    Else
                        ModalAbierto = False
                    End If
                End If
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
            Dim dataKey As DataKey = grdConfi.DataKeys(fila.RowIndex)
            Dim nit As String = Convert.ToString(dataKey("NIT"))
            Dim numeroIdent As String = Convert.ToString(dataKey("NUMERO_IDENTIFICACION"))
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
    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim numRad As String = grdConfi.DataKeys(filaSeleccionar.RowIndex)("NUMRAD").ToString()

            Session("EdicionMasiva_NumRads") = New List(Of String) From {numRad}
            Me.hdfModoEdicionRad.Value = "individual"
            lblCantidadSeleccionados.Text = "Editando radicado NUMRAD " & numRad & " (todos los campos)"

            CargarCombosEdicionMasiva()
            CargarDetalleIndividualRadicacion(numRad)

            ddlNumRadPago.Items.Clear()
            ddlNumRadPago.Items.Add(New ListItem(numRad, numRad))
            CargarPagosYRtaeps(numRad)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal", "mostrarModalEdicion();", True)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub CargarDetalleIndividualRadicacion(numrad As String)
        Try
            Dim dsDet As DataSet = cls.CrearDS(
            $"SELECT R.*, D.DIADES, OE.DESCRIPCION_ORIGEN_ENFERMEDAD, TC.DESCRIPCION_TIPO_CONTINGENCIA, " &
            $"TA.DESCRIPCION_TIPO_ATENCION, TR.DESCRIPCION_TRAMITE " &
            $"FROM {database}..RADICACIONES R " &
            $"LEFT JOIN {database}..DIAGNOSTICOS D ON D.DIAGNOSTICO = R.DIAGNOSTICO " &
            $"LEFT JOIN {database}..ORIGEN_ENFERMEDADES OE ON OE.ORIGEN_ENFERMEDAD = R.ORIGEN_ENFERMEDAD " &
            $"LEFT JOIN {database}..TIPOS_CONTINGENCIAS TC ON TC.TIPO_CONTINGENCIA = R.TIPO_CONTINGENCIA " &
            $"LEFT JOIN {database}..TIPOS_ATENCION TA ON TA.TIPO_ATENCION = R.TIPO_ATENCION " &
            $"LEFT JOIN {database}..TRAMITES TR ON TR.TRAMITE = R.TRAMITE " &
            $"WHERE R.NUMRAD = '{numrad}'")

            If dsDet.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No se encontró el radicado.")
                Exit Sub
            End If

            Dim row As DataRow = dsDet.Tables(0).Rows(0)

            ddlEdEstado.SelectedValue = row("ESTADO_INCAPACIDAD").ToString()
            SetDdlPorTexto(ddlEdDiagnostico, row("DIADES").ToString())
            SetDdlPorTexto(ddlEdOrigen, row("DESCRIPCION_ORIGEN_ENFERMEDAD").ToString())
            SetDdlPorTexto(ddlEdTipoContin, row("DESCRIPCION_TIPO_CONTINGENCIA").ToString())
            SetDdlPorTexto(ddlEdTipoAte, row("DESCRIPCION_TIPO_ATENCION").ToString())
            SetDdlPorTexto(ddlEdTramite, row("DESCRIPCION_TRAMITE").ToString())
            ddlEdProrroga.SelectedValue = row("PRORGA").ToString()

            txtEdValInc.Text = row("VALINC").ToString()
            txtEdFecIncEps.Text = If(IsDBNull(row("FECINCEPS")), "", CDate(row("FECINCEPS")).ToString("yyyy-MM-dd"))
            txtEdNumIncEps.Text = row("TXTNUMINCEPS").ToString()
            txtEdNomMedico.Text = row("TXTMEDNOM").ToString()
            txtEdTelMedico.Text = row("TXTMEDTELCTO").ToString()
            txtEdObserv.Text = row("OBSERV").ToString()

            txtEdNumIdentificacion.Text = row("NUMERO_IDENTIFICACION").ToString()
            txtEdFecInicia.Text = CDate(row("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd")
            txtEdFecFinal.Text = CDate(row("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd")
            txtEdFecFF.Text = CDate(row("FECHA_RECEPCION")).ToString("yyyy-MM-dd")
            txtEdFecRecEmp.Text = CDate(row("FECRECEMP")).ToString("yyyy-MM-dd")
            txtEdFecCausacion.Text = If(IsDBNull(row("FECCAU")), "", CDate(row("FECCAU")).ToString("yyyy-MM-dd"))
            txtEdNumIdenMedico.Text = row("TXTMEDNUMIDE").ToString()
            txtEdRMMedico.Text = row("TXTMEDRM").ToString()
        Catch ex As Exception
            reportarError("Error cargando el detalle: " & ex.Message)
        End Try
    End Sub

    Private Sub SetDdlPorTexto(ddl As DropDownList, texto As String)
        Dim item As ListItem = ddl.Items.FindByText(texto)
        If item IsNot Nothing Then
            ddl.SelectedValue = item.Value
        End If
    End Sub



#End Region
#Region "Funciones usuario"
    Protected Sub grdConfi_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Try
                Dim nit As String = DataBinder.Eval(e.Row.DataItem, "NIT").ToString()
                Dim numeroIdent As String = DataBinder.Eval(e.Row.DataItem, "NUMERO_IDENTIFICACION").ToString()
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

    Private Sub ConfigurarColumnaCondicional(ByRef query As String, ByVal nit As String)
        If nit = "860015536" Then
            query = query.Replace("R.NIT,", "R.TXTMEDTELCTO AS VALOR_DINAMICO,")
        Else
            query = query.Replace("R.NIT,", "R.NIT AS VALOR_DINAMICO,")
        End If
    End Sub
    Private Sub cargarListado()
        Try
            Using conn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand(database & "..SP_ListadoAuditoria", conn)
                    cmd.CommandType = CommandType.StoredProcedure
                    cmd.Parameters.AddWithValue("@CODEMP", Session("empresa"))
                    cmd.Parameters.AddWithValue("@NumeroRadicacion", DBNull.Value)
                    cmd.Parameters.AddWithValue("@NumeroIdentificacion", DBNull.Value)
                    cmd.Parameters.AddWithValue("@FechaInicioIncapacidad", DBNull.Value)
                    cmd.Parameters.AddWithValue("@FechaRecepcion", DBNull.Value)
                    cmd.Parameters.AddWithValue("@EstadoIncapacidad", DBNull.Value)
                    cmd.Parameters.AddWithValue("@NombreEPS", DBNull.Value)
                    cmd.Parameters.AddWithValue("@TipoContingencia", DBNull.Value)
                    cmd.Parameters.AddWithValue("@OrigenEnfermedad", DBNull.Value)
                    Dim adapter As New SqlDataAdapter(cmd)
                    ds = New DataSet()
                    adapter.Fill(ds)
                    If ds.Tables(0).Rows.Count = 0 Then
                        reportarAdvertencia("No existen radicaciones registradas.")
                        Exit Sub
                    End If
                    grdConfi.DataSource = ds
                    grdConfi.DataBind()
                    Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()
                    ConfigurarEncabezadoDinamico(nit)
                End Using
            End Using
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub CargarDiagnosticos()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT DIADES FROM " & database & "..DIAGNOSTICOS GROUP BY DIADES ORDER BY DIADES"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlBusDiag.DataSource = reader
            ddlBusDiag.DataTextField = "DIADES"
            ddlBusDiag.DataValueField = "DIADES"
            ddlBusDiag.DataBind()
        End Using
        ddlBusDiag.Items.Insert(0, New ListItem("Todos", ""))
    End Sub
    Private Sub CargarOrigenesBusqueda()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT ORIGEN_ENFERMEDAD, DESCRIPCION_ORIGEN_ENFERMEDAD FROM ORIGEN_ENFERMEDADES ORDER BY DESCRIPCION_ORIGEN_ENFERMEDAD"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlBusOrigen.DataSource = reader
            ddlBusOrigen.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
            ddlBusOrigen.DataValueField = "ORIGEN_ENFERMEDAD"
            ddlBusOrigen.DataBind()
        End Using
        ddlBusOrigen.Items.Insert(0, New ListItem("Todos", ""))
    End Sub

    Private Sub CargarTiposContingenciaBusqueda()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT TIPO_CONTINGENCIA, DESCRIPCION_TIPO_CONTINGENCIA FROM TIPOS_CONTINGENCIAS ORDER BY DESCRIPCION_TIPO_CONTINGENCIA"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlBusTipoCont.DataSource = reader
            ddlBusTipoCont.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
            ddlBusTipoCont.DataValueField = "TIPO_CONTINGENCIA"
            ddlBusTipoCont.DataBind()
        End Using
        ddlBusTipoCont.Items.Insert(0, New ListItem("Todos", ""))
    End Sub

    Private Sub CargarEstadosBusqueda()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT ESTADO_INCAPACIDAD, DESCIPCION_ESTADO_INCAPACIDAD FROM ESTADOS_INCAPACIDAD ORDER BY DESCIPCION_ESTADO_INCAPACIDAD"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlBusEstado.DataSource = reader
            ddlBusEstado.DataTextField = "DESCIPCION_ESTADO_INCAPACIDAD"
            ddlBusEstado.DataValueField = "ESTADO_INCAPACIDAD"
            ddlBusEstado.DataBind()
        End Using
        ddlBusEstado.Items.Insert(0, New ListItem("Todos", ""))
    End Sub

    Private Sub CargarEPSBusqueda()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT NOMBRE_EPS FROM EPSS ORDER BY NOMBRE_EPS"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlBusEPS.DataSource = reader
            ddlBusEPS.DataTextField = "NOMBRE_EPS"
            ddlBusEPS.DataValueField = "NOMBRE_EPS"
            ddlBusEPS.DataBind()
        End Using
        ddlBusEPS.Items.Insert(0, New ListItem("Todos", ""))
    End Sub

    Private Sub CargarCaudevBusqueda()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT CODSINTR, DESCRIPCIONSIT FROM TIPOSCAUST ORDER BY DESCRIPCIONSIT"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlBusCaudev.DataSource = reader
            ddlBusCaudev.DataTextField = "DESCRIPCIONSIT"
            ddlBusCaudev.DataValueField = "CODSINTR"
            ddlBusCaudev.DataBind()
        End Using
        ddlBusCaudev.Items.Insert(0, New ListItem("Todos", ""))
    End Sub

    Private Sub CargartipospagBusqueda()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT CAUPAG, DESCRIPCION_CAUPAG FROM tipospag "
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlBusPag.DataSource = reader
            ddlBusPag.DataTextField = "DESCRIPCION_CAUPAG"
            ddlBusPag.DataValueField = "CAUPAG"
            ddlBusPag.DataBind()
        End Using
        ddlBusPag.Items.Insert(0, New ListItem("Todos", ""))
    End Sub

    Private Sub CargartiposrecBusqueda()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT CODREC, DESREC FROM tiposrec ORDER BY DESREC"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlBusRec.DataSource = reader
            ddlBusRec.DataTextField = "DESREC"
            ddlBusRec.DataValueField = "CODREC"
            ddlBusRec.DataBind()
        End Using
        ddlBusRec.Items.Insert(0, New ListItem("Todos", ""))
    End Sub


    Private Sub cargarBusqueda()
        Try
            Using conn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand(database & "..SP_ListadoAuditoria", conn)
                    cmd.CommandType = CommandType.StoredProcedure
                    cmd.Parameters.AddWithValue("@CODEMP", Session("empresa"))
                    If Me.txtBusNumRad.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@NumeroRadicacion", Me.txtBusNumRad.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@NumeroRadicacion", DBNull.Value)
                    End If

                    If Me.txtNEps.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@RadicadoEPS", Me.txtNEps.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@RadicadoEPS", DBNull.Value)
                    End If

                    If Me.txtBusNumIdent.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@NumeroIdentificacion", Me.txtBusNumIdent.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@NumeroIdentificacion", DBNull.Value)
                    End If

                    If Me.txtBusFecIni.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@FechaInicioIncapacidad", Convert.ToDateTime(Me.txtBusFecIni.Text.Trim()))
                    Else
                        cmd.Parameters.AddWithValue("@FechaInicioIncapacidad", DBNull.Value)
                    End If

                    If Me.txtBusFecFF.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@FechaRecepcion", Convert.ToDateTime(Me.txtBusFecFF.Text.Trim()))
                    Else
                        cmd.Parameters.AddWithValue("@FechaRecepcion", DBNull.Value)
                    End If

                    ' --- NUEVOS FILTROS ---
                    If Me.txtBusFecFin.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@FechaFinIncapacidad", Convert.ToDateTime(Me.txtBusFecFin.Text.Trim()))
                    Else
                        cmd.Parameters.AddWithValue("@FechaFinIncapacidad", DBNull.Value)
                    End If

                    If Me.txtBusNIT.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@NIT", Me.txtBusNIT.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@NIT", DBNull.Value)
                    End If

                    If ddlBusDiag.SelectedValue <> "" Then
                        cmd.Parameters.AddWithValue("@Diagnostico", ddlBusDiag.SelectedValue)
                    Else
                        cmd.Parameters.AddWithValue("@Diagnostico", DBNull.Value)
                    End If

                    If ddlBusOrigen.SelectedValue <> "" Then
                        cmd.Parameters.AddWithValue("@OrigenEnfermedad", Convert.ToInt32(ddlBusOrigen.SelectedValue))
                    Else
                        cmd.Parameters.AddWithValue("@OrigenEnfermedad", DBNull.Value)
                    End If

                    If ddlBusTipoCont.SelectedValue <> "" Then
                        cmd.Parameters.AddWithValue("@TipoContingencia", Convert.ToInt32(ddlBusTipoCont.SelectedValue))
                    Else
                        cmd.Parameters.AddWithValue("@TipoContingencia", DBNull.Value)
                    End If

                    If ddlBusEstado.SelectedValue <> "" Then
                        cmd.Parameters.AddWithValue("@EstadoIncapacidad", Convert.ToInt32(ddlBusEstado.SelectedValue))
                    Else
                        cmd.Parameters.AddWithValue("@EstadoIncapacidad", DBNull.Value)
                    End If

                    If ddlBusEPS.SelectedValue <> "" Then
                        cmd.Parameters.AddWithValue("@NombreEPS", ddlBusEPS.SelectedValue)
                    Else
                        cmd.Parameters.AddWithValue("@NombreEPS", DBNull.Value)
                    End If

                    If txtBusObsRad.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@ObservacionRad", txtBusObsRad.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@ObservacionRad", DBNull.Value)
                    End If

                    If txtBusObsPago.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@ObservacionPago", txtBusObsPago.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@ObservacionPago", DBNull.Value)
                    End If

                    If txtBusNumCompag.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@NumeroComprobante", txtBusNumCompag.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@NumeroComprobante", DBNull.Value)
                    End If

                    If txtBusFecPag.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@FechaPago", Convert.ToDateTime(txtBusFecPag.Text.Trim()))
                    Else
                        cmd.Parameters.AddWithValue("@FechaPago", DBNull.Value)
                    End If

                    If ddlBusCaudev.SelectedValue <> "" Then
                        cmd.Parameters.AddWithValue("@CausaDevolucion", ddlBusCaudev.SelectedValue)
                    Else
                        cmd.Parameters.AddWithValue("@CausaDevolucion", DBNull.Value)
                    End If

                    If ddlBusPag.SelectedValue <> "" Then
                        cmd.Parameters.AddWithValue("@CausaPago", ddlBusPag.SelectedValue)
                    Else
                        cmd.Parameters.AddWithValue("@CausaPago", DBNull.Value)
                    End If

                    If ddlBusRec.SelectedValue <> "" Then
                        cmd.Parameters.AddWithValue("@CausaRechazo", ddlBusRec.SelectedValue)
                    Else
                        cmd.Parameters.AddWithValue("@CausaRechazo", DBNull.Value)
                    End If

                    ' --- NO incluir ddlEstados, ddlEPS, ddlOrigen porque NO existen ---

                    Dim adapter As New SqlDataAdapter(cmd)
                    ds = New DataSet()
                    adapter.Fill(ds)

                    If ds.Tables(0).Rows.Count = 0 Then
                        reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
                        Exit Sub
                    End If

                    Me.grdConfi.DataSource = ds
                    Me.grdConfi.DataBind()

                    Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()
                    ConfigurarEncabezadoDinamico(nit)
                End Using
            End Using
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnLimpiar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnLimpiar.Click
        Try
            txtBusNumRad.Text = String.Empty
            txtBusNumIdent.Text = String.Empty
            txtBusFecIni.Text = String.Empty
            txtBusFecFF.Text = String.Empty
            txtBusFecFin.Text = String.Empty
            txtBusNIT.Text = String.Empty
            txtBusObsRad.Text = String.Empty
            txtBusObsPago.Text = String.Empty
            txtBusNumCompag.Text = String.Empty
            txtBusFecPag.Text = String.Empty
            txtNEps.Text = String.Empty

            ' Limpiar los combos que existen
            If ddlBusDiag.Items.Count > 0 Then ddlBusDiag.SelectedIndex = 0
            If ddlBusOrigen.Items.Count > 0 Then ddlBusOrigen.SelectedIndex = 0
            If ddlBusTipoCont.Items.Count > 0 Then ddlBusTipoCont.SelectedIndex = 0
            If ddlBusEstado.Items.Count > 0 Then ddlBusEstado.SelectedIndex = 0
            If ddlBusEPS.Items.Count > 0 Then ddlBusEPS.SelectedIndex = 0
            If ddlBusCaudev.Items.Count > 0 Then ddlBusCaudev.SelectedIndex = 0
            If ddlBusRec.Items.Count > 0 Then ddlBusRec.SelectedIndex = 0
            If ddlBusPag.Items.Count > 0 Then ddlBusPag.SelectedIndex = 0

            cargarListado()
        Catch ex As Exception
            reportarError("Error al limpiar filtros: " & ex.Message)
        End Try
    End Sub

    Private Sub ConfigurarEncabezadoDinamico(ByVal nit As String)
        If grdConfi.HeaderRow IsNot Nothing Then
            Dim lblHeader As Label = CType(grdConfi.HeaderRow.FindControl("lblHeaderDinamico"), Label)
            If lblHeader IsNot Nothing Then
                If nit = "860015536" Then
                    lblHeader.Text = "Secuencial"
                Else
                    lblHeader.Text = "Nit"
                End If
            End If
        End If
    End Sub
    Private Property ModalAbierto As Boolean
        Get
            If ViewState("ModalAbierto") Is Nothing Then
                Return False
            End If
            Return Convert.ToBoolean(ViewState("ModalAbierto"))
        End Get
        Set(value As Boolean)
            ViewState("ModalAbierto") = value
        End Set
    End Property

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
    Private Function ObtenerNumRadSeleccionados() As List(Of String)
        Dim lista As New List(Of String)
        For Each fila As GridViewRow In grdConfi.Rows
            Dim chk As CheckBox = CType(fila.FindControl("chkSeleccionar"), CheckBox)
            If chk IsNot Nothing AndAlso chk.Checked Then
                Dim numrad As String = grdConfi.DataKeys(fila.RowIndex)("NUMRAD").ToString()
                lista.Add(numrad)
            End If
        Next
        Return lista
    End Function

    Protected Sub btnEditarSeleccionados_Click(sender As Object, e As EventArgs)
        Try
            Dim seleccionados As List(Of String) = ObtenerNumRadSeleccionados()
            If seleccionados.Count = 0 Then
                reportarAdvertencia("Debes seleccionar al menos un radicado.")
                Exit Sub
            End If
            Me.hdfModoEdicionRad.Value = "masivo"
            Session("EdicionMasiva_NumRads") = seleccionados
            lblCantidadSeleccionados.Text = seleccionados.Count.ToString() & " radicado(s) seleccionado(s)."

            CargarCombosEdicionMasiva()

            ddlNumRadPago.Items.Clear()
            For Each n As String In seleccionados
                ddlNumRadPago.Items.Add(New ListItem(n, n))
            Next
            If ddlNumRadPago.Items.Count > 0 Then
                ddlNumRadPago.SelectedIndex = 0
            End If
            CargarPagosYRtaeps(ddlNumRadPago.SelectedValue)

            ModalAbierto = True

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal", "mostrarModalEdicion();", True)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub CargarCombosEdicionMasiva()
        Dim con As New SqlConnection(connectionString)
        con.Open()

        CargarComboConNoCambiar(ddlEdDiagnostico, "SELECT DIADES FROM " & database & "..DIAGNOSTICOS GROUP BY DIADES", "DIADES")
        CargarComboConNoCambiar(ddlEdOrigen, "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES ORDER BY ORIGEN_ENFERMEDAD", "DESCRIPCION_ORIGEN_ENFERMEDAD")
        CargarComboConNoCambiar(ddlEdTipoContin, "SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS", "DESCRIPCION_TIPO_CONTINGENCIA")
        CargarComboConNoCambiar(ddlEdTipoAte, "SELECT DESCRIPCION_TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION", "DESCRIPCION_TIPO_ATENCION")
        CargarComboConNoCambiar(ddlEdTramite, "SELECT DESCRIPCION_TRAMITE FROM " & database & "..TRAMITES", "DESCRIPCION_TRAMITE")

        ddlEdEstado.Items.Clear()
        ddlEdEstado.Items.Add(New ListItem("-- No cambiar --", ""))
        Using cmd As New SqlCommand("SELECT ESTADO_INCAPACIDAD, DESCIPCION_ESTADO_INCAPACIDAD FROM " & database & "..ESTADOS_INCAPACIDAD", con)
            Using reader As SqlDataReader = cmd.ExecuteReader()
                While reader.Read()
                    ddlEdEstado.Items.Add(New ListItem(reader("DESCIPCION_ESTADO_INCAPACIDAD").ToString(), reader("ESTADO_INCAPACIDAD").ToString()))
                End While
            End Using
        End Using
        con.Close()
    End Sub

    Private Sub CargarComboConNoCambiar(ddl As DropDownList, sql As String, campoTexto As String)
        ddl.Items.Clear()
        ddl.Items.Add(New ListItem("-- No cambiar --", ""))
        Dim dsCombo As DataSet = cls.CrearDS(sql)
        If dsCombo.Tables(0).Rows.Count > 0 Then
            For Each row As DataRow In dsCombo.Tables(0).Rows
                Dim valor As String = row(campoTexto).ToString()
                ddl.Items.Add(New ListItem(valor, valor))
            Next
        End If
    End Sub
    Protected Sub btnGuardarRadicacion_Click(sender As Object, e As EventArgs)
        Try
            Dim seleccionados As List(Of String) = TryCast(Session("EdicionMasiva_NumRads"), List(Of String))
            If seleccionados Is Nothing OrElse seleccionados.Count = 0 Then
                reportarAdvertencia("No hay radicados seleccionados.")
                Exit Sub
            End If

            ' --- Recolectar valores (NO objetos SqlParameter, solo strings) ---
            Dim valores As New Dictionary(Of String, String)

            If ddlEdEstado.SelectedValue <> "" Then valores("ESTADO_INCAPACIDAD") = ddlEdEstado.SelectedValue

            If ddlEdDiagnostico.SelectedValue <> "" Then
                Dim diag = cls.CrearDS($"SELECT DIAGNOSTICO FROM {database}..DIAGNOSTICOS WHERE DIADES = '{ddlEdDiagnostico.SelectedValue.Replace("'", "''")}'")
                If diag.Tables(0).Rows.Count > 0 Then valores("DIAGNOSTICO") = diag.Tables(0).Rows(0)("DIAGNOSTICO").ToString()
            End If
            If ddlEdOrigen.SelectedValue <> "" Then
                Dim v = cls.CrearDS($"SELECT ORIGEN_ENFERMEDAD FROM {database}..ORIGEN_ENFERMEDADES WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '{ddlEdOrigen.SelectedValue.Replace("'", "''")}'")
                If v.Tables(0).Rows.Count > 0 Then valores("ORIGEN_ENFERMEDAD") = v.Tables(0).Rows(0)(0).ToString()
            End If
            If ddlEdTipoContin.SelectedValue <> "" Then
                Dim v = cls.CrearDS($"SELECT TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE DESCRIPCION_TIPO_CONTINGENCIA = '{ddlEdTipoContin.SelectedValue.Replace("'", "''")}'")
                If v.Tables(0).Rows.Count > 0 Then valores("TIPO_CONTINGENCIA") = v.Tables(0).Rows(0)(0).ToString()
            End If
            If ddlEdTipoAte.SelectedValue <> "" Then
                Dim v = cls.CrearDS($"SELECT TIPO_ATENCION FROM {database}..TIPOS_ATENCION WHERE DESCRIPCION_TIPO_ATENCION = '{ddlEdTipoAte.SelectedValue.Replace("'", "''")}'")
                If v.Tables(0).Rows.Count > 0 Then valores("TIPO_ATENCION") = v.Tables(0).Rows(0)(0).ToString()
            End If
            If ddlEdTramite.SelectedValue <> "" Then
                Dim v = cls.CrearDS($"SELECT TRAMITE FROM {database}..TRAMITES WHERE DESCRIPCION_TRAMITE = '{ddlEdTramite.SelectedValue.Replace("'", "''")}'")
                If v.Tables(0).Rows.Count > 0 Then valores("TRAMITE") = v.Tables(0).Rows(0)(0).ToString()
            End If
            If ddlEdProrroga.SelectedValue <> "" Then valores("PRORGA") = ddlEdProrroga.SelectedValue
            If txtEdValInc.Text.Trim() <> "" Then valores("VALINC") = txtEdValInc.Text.Trim()
            If txtEdFecIncEps.Text.Trim() <> "" Then valores("FECINCEPS") = txtEdFecIncEps.Text.Trim()
            If txtEdNumIncEps.Text.Trim() <> "" Then valores("TXTNUMINCEPS") = txtEdNumIncEps.Text.Trim()
            If txtEdNomMedico.Text.Trim() <> "" Then valores("TXTMEDNOM") = txtEdNomMedico.Text.Trim()
            If txtEdTelMedico.Text.Trim() <> "" Then valores("TXTMEDTELCTO") = txtEdTelMedico.Text.Trim()
            If txtEdObserv.Text.Trim() <> "" Then valores("OBSERV") = txtEdObserv.Text.Trim()

            If valores.Count = 0 Then
                reportarAdvertencia("No modificaste ningún campo.")
                ModalAbierto = True
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "mantenerModal", "mostrarModalEdicion();", True)
                Exit Sub
            End If

            Dim setClauses As New List(Of String)
            For Each campo As String In valores.Keys
                setClauses.Add($"{campo} = @{campo}")
            Next

            Dim actualizados As Integer = 0
            Dim errores As New List(Of String)

            For Each numrad As String In seleccionados
                Try
                    Dim parametros As New List(Of SqlParameter)
                    For Each kvp As KeyValuePair(Of String, String) In valores
                        parametros.Add(New SqlParameter($"@{kvp.Key}", kvp.Value))
                    Next
                    parametros.Add(New SqlParameter("@NUMRAD", numrad))

                    Dim sqlUpd As String = $"UPDATE {database}..RADICACIONES SET {String.Join(", ", setClauses)} WHERE NUMRAD = @NUMRAD"
                    cls.EjecutarConParametros(sqlUpd, parametros)

                    Dim logParams As New List(Of SqlParameter) From {
                    New SqlParameter("@mensaje", $"Edición masiva sobre NUMRAD {numrad}: {String.Join(", ", setClauses)}"),
                    New SqlParameter("@nivel", "INFO"),
                    New SqlParameter("@usuario", If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES")),
                    New SqlParameter("@proceso", "EDICION_MASIVA_RADICACION"),
                    New SqlParameter("@identificador", numrad)
                }
                    cls.EjecutarConParametros("INSERT INTO logs (log_message, Nivel, USUARIO, PROCESO, IDENTIFICADOR, Fecha) VALUES (@mensaje, @nivel, @usuario, @proceso, @identificador, GETDATE())", logParams)

                    mdIncap.ActualizarFecRtaeps(numrad)
                    actualizados += 1
                Catch exFila As Exception
                    errores.Add($"NUMRAD {numrad}: {exFila.Message}")
                End Try
            Next

            If errores.Count > 0 Then
                reportarAdvertencia($"Se actualizaron {actualizados} de {seleccionados.Count}. Errores: {String.Join(" | ", errores)}")
            Else
                reportarExito($"Se actualizaron {actualizados} radicado(s) correctamente.")
            End If

            cargarListado()

            ' Mantener el modal abierto si hay seleccionados
            If seleccionados IsNot Nothing AndAlso seleccionados.Count > 0 Then
                ModalAbierto = True
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "mantenerModal", "mostrarModalEdicion();", True)
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "cerrarModalOk", "cerrarModalEdicion();", True)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub GuardarEdicionIndividual(numrad As String)
        Dim diagnostico As String = "" : Dim origen As String = ""
        Dim tipoContin As String = "" : Dim tipoAte As String = ""
        Dim tramite As String = ""

        Dim diag = cls.CrearDS($"SELECT DIAGNOSTICO FROM {database}..DIAGNOSTICOS WHERE DIADES = '{ddlEdDiagnostico.SelectedValue.Replace("'", "''")}'")
        If diag.Tables(0).Rows.Count > 0 Then diagnostico = diag.Tables(0).Rows(0)(0).ToString()

        Dim v1 = cls.CrearDS($"SELECT ORIGEN_ENFERMEDAD FROM {database}..ORIGEN_ENFERMEDADES WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '{ddlEdOrigen.SelectedValue.Replace("'", "''")}'")
        If v1.Tables(0).Rows.Count > 0 Then origen = v1.Tables(0).Rows(0)(0).ToString()

        Dim v2 = cls.CrearDS($"SELECT TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE DESCRIPCION_TIPO_CONTINGENCIA = '{ddlEdTipoContin.SelectedValue.Replace("'", "''")}'")
        If v2.Tables(0).Rows.Count > 0 Then tipoContin = v2.Tables(0).Rows(0)(0).ToString()

        Dim v3 = cls.CrearDS($"SELECT TIPO_ATENCION FROM {database}..TIPOS_ATENCION WHERE DESCRIPCION_TIPO_ATENCION = '{ddlEdTipoAte.SelectedValue.Replace("'", "''")}'")
        If v3.Tables(0).Rows.Count > 0 Then tipoAte = v3.Tables(0).Rows(0)(0).ToString()

        Dim v4 = cls.CrearDS($"SELECT TRAMITE FROM {database}..TRAMITES WHERE DESCRIPCION_TRAMITE = '{ddlEdTramite.SelectedValue.Replace("'", "''")}'")
        If v4.Tables(0).Rows.Count > 0 Then tramite = v4.Tables(0).Rows(0)(0).ToString()

        Dim parametros As New List(Of SqlParameter) From {
        New SqlParameter("@ESTADO", ddlEdEstado.SelectedValue),
        New SqlParameter("@DIAGNOSTICO", diagnostico),
        New SqlParameter("@ORIGEN", origen),
        New SqlParameter("@TIPOCONTIN", tipoContin),
        New SqlParameter("@TIPOATE", tipoAte),
        New SqlParameter("@TRAMITE", tramite),
        New SqlParameter("@PRORGA", ddlEdProrroga.SelectedValue),
        New SqlParameter("@VALINC", txtEdValInc.Text.Trim()),
        New SqlParameter("@FECINCEPS", If(txtEdFecIncEps.Text.Trim() = "", CType(DBNull.Value, Object), txtEdFecIncEps.Text.Trim())),
        New SqlParameter("@TXTNUMINCEPS", txtEdNumIncEps.Text.Trim()),
        New SqlParameter("@TXTMEDNOM", txtEdNomMedico.Text.Trim()),
        New SqlParameter("@TXTMEDTELCTO", txtEdTelMedico.Text.Trim()),
        New SqlParameter("@OBSERV", txtEdObserv.Text.Trim()),
        New SqlParameter("@FECHA_INICIO", txtEdFecInicia.Text.Trim()),
        New SqlParameter("@FECHA_FIN", txtEdFecFinal.Text.Trim()),
        New SqlParameter("@FECHA_RECEPCION", txtEdFecFF.Text.Trim()),
        New SqlParameter("@FECRECEMP", txtEdFecRecEmp.Text.Trim()),
        New SqlParameter("@FECCAU", If(txtEdFecCausacion.Text.Trim() = "", CType(DBNull.Value, Object), txtEdFecCausacion.Text.Trim())),
        New SqlParameter("@TXTMEDNUMIDE", txtEdNumIdenMedico.Text.Trim()),
        New SqlParameter("@TXTMEDRM", txtEdRMMedico.Text.Trim()),
        New SqlParameter("@NUMRAD", numrad)
    }

        Dim sqlUpd As String =
        $"UPDATE {database}..RADICACIONES SET " &
        "ESTADO_INCAPACIDAD=@ESTADO, DIAGNOSTICO=@DIAGNOSTICO, ORIGEN_ENFERMEDAD=@ORIGEN, " &
        "TIPO_CONTINGENCIA=@TIPOCONTIN, TIPO_ATENCION=@TIPOATE, TRAMITE=@TRAMITE, PRORGA=@PRORGA, " &
        "VALINC=@VALINC, FECINCEPS=@FECINCEPS, TXTNUMINCEPS=@TXTNUMINCEPS, TXTMEDNOM=@TXTMEDNOM, " &
        "TXTMEDTELCTO=@TXTMEDTELCTO, OBSERV=@OBSERV, FECHA_INICIO_INCAPACIDAD=@FECHA_INICIO, " &
        "FECHA_FIN_INCAPACIDAD=@FECHA_FIN, FECHA_RECEPCION=@FECHA_RECEPCION, FECRECEMP=@FECRECEMP, " &
        "FECCAU=@FECCAU, TXTMEDNUMIDE=@TXTMEDNUMIDE, TXTMEDRM=@TXTMEDRM, " &
        "DIAS_INCAPACIDAD = DATEDIFF(DAY, @FECHA_INICIO, @FECHA_FIN) + 1 " &
        "WHERE NUMRAD = @NUMRAD"

        cls.EjecutarConParametros(sqlUpd, parametros)

        Dim logParams As New List(Of SqlParameter) From {
        New SqlParameter("@mensaje", $"Edición individual completa sobre NUMRAD {numrad} desde consola administración"),
        New SqlParameter("@nivel", "INFO"),
        New SqlParameter("@usuario", If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES")),
        New SqlParameter("@proceso", "EDICION_INDIVIDUAL_RADICACION"),
        New SqlParameter("@identificador", numrad)
    }
        cls.EjecutarConParametros("INSERT INTO logs (log_message, Nivel, USUARIO, PROCESO, IDENTIFICADOR, Fecha) VALUES (@mensaje, @nivel, @usuario, @proceso, @identificador, GETDATE())", logParams)

        mdIncap.ActualizarFecRtaeps(numrad)
        reportarExito("Radicado actualizado correctamente (todos los campos).")
        cargarListado()
    End Sub

    Private Sub GuardarEdicionMasiva(seleccionados As List(Of String))
        Dim setClauses As New List(Of String)
        Dim parametrosBase As New List(Of SqlParameter)

        Dim AgregarSiTiene = Sub(campo As String, valor As String)
                                 If Not String.IsNullOrWhiteSpace(valor) Then
                                     setClauses.Add($"{campo} = @{campo}")
                                     parametrosBase.Add(New SqlParameter($"@{campo}", valor))
                                 End If
                             End Sub

        If ddlEdEstado.SelectedValue <> "" Then AgregarSiTiene("ESTADO_INCAPACIDAD", ddlEdEstado.SelectedValue)
        If ddlEdDiagnostico.SelectedValue <> "" Then
            Dim diag = cls.CrearDS($"SELECT DIAGNOSTICO FROM {database}..DIAGNOSTICOS WHERE DIADES = '{ddlEdDiagnostico.SelectedValue.Replace("'", "''")}'")
            If diag.Tables(0).Rows.Count > 0 Then AgregarSiTiene("DIAGNOSTICO", diag.Tables(0).Rows(0)("DIAGNOSTICO").ToString())
        End If
        If ddlEdOrigen.SelectedValue <> "" Then
            Dim v = cls.CrearDS($"SELECT ORIGEN_ENFERMEDAD FROM {database}..ORIGEN_ENFERMEDADES WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '{ddlEdOrigen.SelectedValue.Replace("'", "''")}'")
            If v.Tables(0).Rows.Count > 0 Then AgregarSiTiene("ORIGEN_ENFERMEDAD", v.Tables(0).Rows(0)(0).ToString())
        End If
        If ddlEdTipoContin.SelectedValue <> "" Then
            Dim v = cls.CrearDS($"SELECT TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE DESCRIPCION_TIPO_CONTINGENCIA = '{ddlEdTipoContin.SelectedValue.Replace("'", "''")}'")
            If v.Tables(0).Rows.Count > 0 Then AgregarSiTiene("TIPO_CONTINGENCIA", v.Tables(0).Rows(0)(0).ToString())
        End If
        If ddlEdTipoAte.SelectedValue <> "" Then
            Dim v = cls.CrearDS($"SELECT TIPO_ATENCION FROM {database}..TIPOS_ATENCION WHERE DESCRIPCION_TIPO_ATENCION = '{ddlEdTipoAte.SelectedValue.Replace("'", "''")}'")
            If v.Tables(0).Rows.Count > 0 Then AgregarSiTiene("TIPO_ATENCION", v.Tables(0).Rows(0)(0).ToString())
        End If
        If ddlEdTramite.SelectedValue <> "" Then
            Dim v = cls.CrearDS($"SELECT TRAMITE FROM {database}..TRAMITES WHERE DESCRIPCION_TRAMITE = '{ddlEdTramite.SelectedValue.Replace("'", "''")}'")
            If v.Tables(0).Rows.Count > 0 Then AgregarSiTiene("TRAMITE", v.Tables(0).Rows(0)(0).ToString())
        End If
        AgregarSiTiene("PRORGA", ddlEdProrroga.SelectedValue)
        AgregarSiTiene("VALINC", txtEdValInc.Text.Trim())
        AgregarSiTiene("FECINCEPS", txtEdFecIncEps.Text.Trim())
        AgregarSiTiene("TXTNUMINCEPS", txtEdNumIncEps.Text.Trim())
        AgregarSiTiene("TXTMEDNOM", txtEdNomMedico.Text.Trim())
        AgregarSiTiene("TXTMEDTELCTO", txtEdTelMedico.Text.Trim())
        AgregarSiTiene("OBSERV", txtEdObserv.Text.Trim())

        If setClauses.Count = 0 Then
            reportarAdvertencia("No modificaste ningún campo.")
            Exit Sub
        End If

        Dim actualizados As Integer = 0
        For Each numrad As String In seleccionados
            Dim sqlUpd As String = $"UPDATE {database}..RADICACIONES SET {String.Join(", ", setClauses)} WHERE NUMRAD = @NUMRAD"
            Dim parametros As New List(Of SqlParameter)(parametrosBase)
            parametros.Add(New SqlParameter("@NUMRAD", numrad))
            cls.EjecutarConParametros(sqlUpd, parametros)

            Dim logParams As New List(Of SqlParameter) From {
            New SqlParameter("@mensaje", $"Edición masiva sobre NUMRAD {numrad}: {String.Join(", ", setClauses)}"),
            New SqlParameter("@nivel", "INFO"),
            New SqlParameter("@usuario", If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES")),
            New SqlParameter("@proceso", "EDICION_MASIVA_RADICACION"),
            New SqlParameter("@identificador", numrad)
        }
            cls.EjecutarConParametros("INSERT INTO logs (log_message, Nivel, USUARIO, PROCESO, IDENTIFICADOR, Fecha) VALUES (@mensaje, @nivel, @usuario, @proceso, @identificador, GETDATE())", logParams)

            mdIncap.ActualizarFecRtaeps(numrad)
            actualizados += 1
        Next

        reportarExito($"Se actualizaron {actualizados} radicado(s) correctamente.")
        cargarListado()
    End Sub
    Protected Sub ddlNumRadPago_SelectedIndexChanged(sender As Object, e As EventArgs)
        CargarPagosYRtaeps(ddlNumRadPago.SelectedValue)
        ModalAbierto = True
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "mantenerModal", "mostrarModalEdicion();", True)
    End Sub


    Private Sub CargarPagosYRtaeps(numrad As String)
        Try
            If String.IsNullOrEmpty(numrad) Then Exit Sub

            Dim dsPagos As DataSet = cls.CrearDS($"SELECT IDPAGO, NUMDIAREC, VALAPR, NUMAUTPAG, FECCOB, OBSERV, NUMCOMPAG, FECPAG FROM {database}..HISPAGOS WHERE NUMRAD = '{numrad}' ORDER BY IDPAGO DESC")
            grdPagosEdit.DataSource = dsPagos
            grdPagosEdit.DataBind()

            ' --- Cargar los tres combos de causal ---
            CargarComboConNoCambiar(ddlEdCaudev, $"SELECT DESCRIPCIONSIT FROM {database}..TIPOSCAUST", "DESCRIPCIONSIT")
            CargarComboConNoCambiar(ddlEdCaurec, $"SELECT DESREC FROM {database}..TIPOSREC", "DESREC")
            CargarComboConNoCambiar(ddlEdCaupag, $"SELECT DESCRIPCION_CAUPAG FROM {database}..TIPOSPAG", "DESCRIPCION_CAUPAG")

            ' --- Traer RTAEPS con las descripciones de la causal que tenga cargada ---
            Dim dsRt As DataSet = cls.CrearDS(
                $"SELECT RT.NUMAUTPAG, RT.FECCOB, RT.FECPAG, RT.OBSERV, " &
                $"DV.DESCRIPCIONSIT, RC.DESREC, PG.DESCRIPCION_CAUPAG " &
                $"FROM {database}..RTAEPS RT " &
                $"LEFT JOIN {database}..TIPOSCAUST DV ON DV.CODSINTR = RT.CAUDEV " &
                $"LEFT JOIN {database}..TIPOSREC RC ON RC.CODREC = RT.CAUDEV " &
                $"LEFT JOIN {database}..TIPOSPAG PG ON PG.CAUPAG = RT.CAUDEV " &
                $"WHERE RT.NUMRAD = '{numrad}'")

            If dsRt.Tables(0).Rows.Count > 0 Then
                Dim row = dsRt.Tables(0).Rows(0)
                txtRtEdNumAutPago.Text = row("NUMAUTPAG").ToString()
                txtRtEdFecCob.Text = If(IsDBNull(row("FECCOB")), "", CDate(row("FECCOB")).ToString("yyyy-MM-dd"))
                txtRtEdFecPag.Text = If(IsDBNull(row("FECPAG")), "", CDate(row("FECPAG")).ToString("yyyy-MM-dd"))
                txtRtEdObserv.Text = row("OBSERV").ToString()

                ' Solo uno de los tres va a tener match; los otros dos quedan en blanco
                If Not IsDBNull(row("DESCRIPCIONSIT")) Then SetDdlPorTexto(ddlEdCaudev, row("DESCRIPCIONSIT").ToString())
                If Not IsDBNull(row("DESREC")) Then SetDdlPorTexto(ddlEdCaurec, row("DESREC").ToString())
                If Not IsDBNull(row("DESCRIPCION_CAUPAG")) Then SetDdlPorTexto(ddlEdCaupag, row("DESCRIPCION_CAUPAG").ToString())
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdPagosEdit_RowEditing(sender As Object, e As GridViewEditEventArgs)
        grdPagosEdit.EditIndex = e.NewEditIndex
        CargarPagosYRtaeps(ddlNumRadPago.SelectedValue)
    End Sub

    Protected Sub grdPagosEdit_RowCancelingEdit(sender As Object, e As GridViewCancelEditEventArgs)
        grdPagosEdit.EditIndex = -1
        CargarPagosYRtaeps(ddlNumRadPago.SelectedValue)
    End Sub

    Protected Sub grdPagosEdit_RowUpdating(sender As Object, e As GridViewUpdateEventArgs)
        Try
            Dim numrad As String = ddlNumRadPago.SelectedValue
            Dim idPago As String = grdPagosEdit.DataKeys(e.RowIndex)("IDPAGO").ToString()

            Dim numDiaRec As String = Convert.ToString(e.NewValues("NUMDIAREC")).Trim()
            Dim valApr As String = Convert.ToString(e.NewValues("VALAPR")).Trim()
            Dim numAutPag As String = Convert.ToString(e.NewValues("NUMAUTPAG")).Trim()
            Dim fecCobTxt As String = Convert.ToString(e.NewValues("FECCOB")).Trim()
            Dim observ As String = Convert.ToString(e.NewValues("OBSERV")).Trim()
            Dim numCompag As String = Convert.ToString(e.NewValues("NUMCOMPAG")).Trim()
            Dim fecPagTxt As String = Convert.ToString(e.NewValues("FECPAG")).Trim()

            ' --- Parseo robusto de fechas, sin depender de la cultura del servidor ---
            Dim fecCobValue As Object = ParsearFechaSegura(fecCobTxt)
            Dim fecPagValue As Object = ParsearFechaSegura(fecPagTxt)

            Dim paramsUpd As New List(Of SqlParameter) From {
            New SqlParameter("@NUMDIAREC", numDiaRec),
            New SqlParameter("@VALAPR", valApr),
            New SqlParameter("@NUMAUTPAG", numAutPag),
            New SqlParameter("@FECCOB", fecCobValue),
            New SqlParameter("@OBSERV", observ),
            New SqlParameter("@NUMCOMPAG", numCompag),
            New SqlParameter("@FECPAG", fecPagValue),
            New SqlParameter("@IDPAGO", idPago)
        }
            cls.EjecutarConParametros(
            $"UPDATE {database}..HISPAGOS SET NUMDIAREC=@NUMDIAREC, VALAPR=@VALAPR, NUMAUTPAG=@NUMAUTPAG, FECCOB=@FECCOB, OBSERV=@OBSERV, NUMCOMPAG=@NUMCOMPAG, FECPAG=@FECPAG WHERE IDPAGO=@IDPAGO",
            paramsUpd)

            Dim sumaValapr As Double = Convert.ToDouble(cls.EjecutarScalar($"SELECT COALESCE(SUM(VALAPR),0) FROM {database}..HISPAGOS WHERE NUMRAD='{numrad}'"))
            Dim sumaDias As Double = Convert.ToDouble(cls.EjecutarScalar($"SELECT COALESCE(SUM(NUMDIAREC),0) FROM {database}..HISPAGOS WHERE NUMRAD='{numrad}'"))

            Dim paramsRt As New List(Of SqlParameter) From {
            New SqlParameter("@VALAPR", sumaValapr),
            New SqlParameter("@NUMDIAREC", sumaDias),
            New SqlParameter("@ULTVALAPR", valApr),
            New SqlParameter("@ULTNUMDIAREC", numDiaRec),
            New SqlParameter("@NUMCOMPAG", numCompag),
            New SqlParameter("@FECPAG", fecPagValue),
            New SqlParameter("@NUMRAD", numrad)
        }
            cls.EjecutarConParametros(
            $"UPDATE {database}..RTAEPS SET VALAPR=@VALAPR, NUMDIAREC=@NUMDIAREC, ULTVALAPR=@ULTVALAPR, ULTNUMDIAREC=@ULTNUMDIAREC, NUMCOMPAG=@NUMCOMPAG, FECPAG=@FECPAG WHERE NUMRAD=@NUMRAD",
            paramsRt)

            If chkActualizarEstadoPago.Checked Then
                Dim valinc As Double = Convert.ToDouble(cls.EjecutarScalar($"SELECT VALINC FROM {database}..RADICACIONES WHERE NUMRAD='{numrad}'"))
                Dim variacion5 As Double = valinc * 0.05
                Dim nuevoEstado As String = If(sumaValapr >= (valinc - variacion5), "7", "11")
                cls.EjecutarConParametros(
                $"UPDATE {database}..RADICACIONES SET ESTADO_INCAPACIDAD=@ESTADO WHERE NUMRAD=@NUMRAD",
                New List(Of SqlParameter) From {New SqlParameter("@ESTADO", nuevoEstado), New SqlParameter("@NUMRAD", numrad)})
            End If

            mdIncap.ActualizarFecRtaeps(numrad)

            Dim logParams As New List(Of SqlParameter) From {
            New SqlParameter("@mensaje", $"Edición de pago IDPAGO={idPago} en NUMRAD={numrad}. Nuevo VALAPR={valApr}, NUMDIAREC={numDiaRec}. RTAEPS recalculado: VALAPR total={sumaValapr}, NUMDIAREC total={sumaDias}"),
            New SqlParameter("@nivel", "INFO"),
            New SqlParameter("@usuario", If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES")),
            New SqlParameter("@proceso", "EDICION_PAGO_INDIVIDUAL"),
            New SqlParameter("@identificador", numrad)
        }
            cls.EjecutarConParametros("INSERT INTO logs (log_message, Nivel, USUARIO, PROCESO, IDENTIFICADOR, Fecha) VALUES (@mensaje, @nivel, @usuario, @proceso, @identificador, GETDATE())", logParams)

            grdPagosEdit.EditIndex = -1
            CargarPagosYRtaeps(numrad)
            reportarExito("Pago actualizado y RTAEPS recalculado correctamente.")

            ModalAbierto = True
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "mantenerModal", "mostrarModalEdicion();", True)
        Catch ex As Exception
            reportarError(ex.Message)
            ModalAbierto = True
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "mantenerModalError", "mostrarModalEdicion();", True)
        End Try
    End Sub

    Private Function ParsearFechaSegura(texto As String) As Object
        If String.IsNullOrWhiteSpace(texto) Then Return DBNull.Value

        Dim fecha As DateTime
        Dim formatos As String() = {"yyyy-MM-dd", "dd/MM/yyyy", "dd/MM/yyyy HH:mm:ss", "M/d/yyyy h:mm:ss tt"}

        If DateTime.TryParseExact(texto, formatos, System.Globalization.CultureInfo.InvariantCulture,
                               System.Globalization.DateTimeStyles.None, fecha) Then
            Return fecha.Date
        End If

        ' Último recurso: intento genérico
        If DateTime.TryParse(texto, System.Globalization.CultureInfo.CurrentCulture,
                          System.Globalization.DateTimeStyles.None, fecha) Then
            Return fecha.Date
        End If

        Return DBNull.Value ' Si no se puede parsear, mejor NULL que reventar el UPDATE
    End Function


    Protected Sub btnGuardarRtaeps_Click(sender As Object, e As EventArgs)
        Try
            Dim seleccionados As List(Of String) = TryCast(Session("EdicionMasiva_NumRads"), List(Of String))
            If seleccionados Is Nothing OrElse seleccionados.Count = 0 Then
                reportarAdvertencia("No hay radicados seleccionados.")
                Exit Sub
            End If

            ' --- Validar que solo una causal esté seleccionada ---
            Dim seleccionCausales As Integer = 0
            If ddlEdCaudev.SelectedValue <> "" Then seleccionCausales += 1
            If ddlEdCaurec.SelectedValue <> "" Then seleccionCausales += 1
            If ddlEdCaupag.SelectedValue <> "" Then seleccionCausales += 1

            If seleccionCausales > 1 Then
                reportarAdvertencia("Solo puedes seleccionar una causal: devolución, rechazo o pago (no varias a la vez).")
                ModalAbierto = True
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "mantenerModal", "mostrarModalEdicion();", True)
                Exit Sub
            End If

            ' --- Obtener el código de la causal seleccionada ---
            Dim codigoCausal As Object = DBNull.Value

            If ddlEdCaudev.SelectedValue <> "" Then
                Dim dsCau = cls.CrearDS($"SELECT CODSINTR FROM {database}..TIPOSCAUST WHERE DESCRIPCIONSIT = '{ddlEdCaudev.SelectedValue.Replace("'", "''")}'")
                If dsCau.Tables(0).Rows.Count > 0 Then codigoCausal = dsCau.Tables(0).Rows(0)(0)
            ElseIf ddlEdCaurec.SelectedValue <> "" Then
                Dim dsCau = cls.CrearDS($"SELECT CODREC FROM {database}..TIPOSREC WHERE DESREC = '{ddlEdCaurec.SelectedValue.Replace("'", "''")}'")
                If dsCau.Tables(0).Rows.Count > 0 Then codigoCausal = dsCau.Tables(0).Rows(0)(0)
            ElseIf ddlEdCaupag.SelectedValue <> "" Then
                Dim dsCau = cls.CrearDS($"SELECT CAUPAG FROM {database}..TIPOSPAG WHERE DESCRIPCION_CAUPAG = '{ddlEdCaupag.SelectedValue.Replace("'", "''")}'")
                If dsCau.Tables(0).Rows.Count > 0 Then codigoCausal = dsCau.Tables(0).Rows(0)(0)
            End If

            Dim actualizados As Integer = 0
            Dim errores As New List(Of String)

            ' --- Obtener valores del formulario ---
            Dim numAutPago As String = txtRtEdNumAutPago.Text.Trim()
            Dim fecCob As Object = If(String.IsNullOrWhiteSpace(txtRtEdFecCob.Text), DBNull.Value, txtRtEdFecCob.Text.Trim())
            Dim fecPag As Object = If(String.IsNullOrWhiteSpace(txtRtEdFecPag.Text), DBNull.Value, txtRtEdFecPag.Text.Trim())
            Dim observ As String = txtRtEdObserv.Text.Trim()

            For Each numrad As String In seleccionados
                Try
                    ' ========================================
                    ' 1. ACTUALIZAR O INSERTAR EN HISPAGOS
                    ' ========================================

                    ' Verificar si ya existe un pago para este radicado
                    Dim existePago As Object = cls.EjecutarScalar($"SELECT COUNT(*) FROM {database}..HISPAGOS WHERE NUMRAD = '{numrad}'")

                    If Convert.ToInt32(existePago) > 0 Then
                        ' --- ACTUALIZAR el último pago existente ---
                        Dim idPago As Object = cls.EjecutarScalar($"SELECT TOP 1 IDPAGO FROM {database}..HISPAGOS WHERE NUMRAD = '{numrad}' ORDER BY IDPAGO DESC")

                        If idPago IsNot Nothing AndAlso idPago IsNot DBNull.Value Then
                            ' Obtener el VALAPR actual del pago
                            Dim valAprObj As Object = cls.EjecutarScalar($"SELECT VALAPR FROM {database}..HISPAGOS WHERE IDPAGO = '{idPago}'")
                            Dim valApr As String = If(valAprObj IsNot Nothing AndAlso valAprObj IsNot DBNull.Value, valAprObj.ToString(), "0")

                            ' Obtener NUMDIAREC actual
                            Dim numDiaRecObj As Object = cls.EjecutarScalar($"SELECT NUMDIAREC FROM {database}..HISPAGOS WHERE IDPAGO = '{idPago}'")
                            Dim numDiaRec As String = If(numDiaRecObj IsNot Nothing AndAlso numDiaRecObj IsNot DBNull.Value, numDiaRecObj.ToString(), "0")

                            ' ACTUALIZAR HISPAGOS con los nuevos valores
                            Dim paramsPago As New List(Of SqlParameter) From {
                            New SqlParameter("@NUMAUTPAG", numAutPago),
                            New SqlParameter("@FECCOB", fecCob),
                            New SqlParameter("@FECPAG", fecPag),
                            New SqlParameter("@OBSERV", observ),
                            New SqlParameter("@IDPAGO", idPago)
                        }

                            Dim sqlPago As String = $"UPDATE {database}..HISPAGOS SET NUMAUTPAG=@NUMAUTPAG, FECCOB=@FECCOB, FECPAG=@FECPAG, OBSERV=@OBSERV WHERE IDPAGO=@IDPAGO"
                            cls.EjecutarConParametros(sqlPago, paramsPago)

                            ' Si NUMCOMPAG está vacío, usar NUMAUTPAG
                            Dim numCompagObj As Object = cls.EjecutarScalar($"SELECT NUMCOMPAG FROM {database}..HISPAGOS WHERE IDPAGO = '{idPago}'")
                            If numCompagObj Is Nothing OrElse numCompagObj Is DBNull.Value OrElse String.IsNullOrEmpty(numCompagObj.ToString()) Then
                                If Not String.IsNullOrEmpty(numAutPago) Then
                                    Dim paramsCompag As New List(Of SqlParameter) From {
                                    New SqlParameter("@NUMCOMPAG", numAutPago),
                                    New SqlParameter("@IDPAGO", idPago)
                                }
                                    cls.EjecutarConParametros($"UPDATE {database}..HISPAGOS SET NUMCOMPAG=@NUMCOMPAG WHERE IDPAGO=@IDPAGO", paramsCompag)
                                End If
                            End If

                            ' Obtener el valor actualizado de VALAPR y NUMDIAREC para RTAEPS
                            valAprObj = cls.EjecutarScalar($"SELECT VALAPR FROM {database}..HISPAGOS WHERE IDPAGO = '{idPago}'")
                            valApr = If(valAprObj IsNot Nothing AndAlso valAprObj IsNot DBNull.Value, valAprObj.ToString(), "0")

                            numDiaRecObj = cls.EjecutarScalar($"SELECT NUMDIAREC FROM {database}..HISPAGOS WHERE IDPAGO = '{idPago}'")
                            numDiaRec = If(numDiaRecObj IsNot Nothing AndAlso numDiaRecObj IsNot DBNull.Value, numDiaRecObj.ToString(), "0")
                        End If
                    Else
                        ' --- INSERTAR nuevo pago en HISPAGOS ---
                        ' Obtener VALINC de la radicación para usarlo como VALAPR por defecto
                        Dim valIncObj As Object = cls.EjecutarScalar($"SELECT VALINC FROM {database}..RADICACIONES WHERE NUMRAD = '{numrad}'")
                        Dim valInc As String = If(valIncObj IsNot Nothing AndAlso valIncObj IsNot DBNull.Value, valIncObj.ToString(), "0")

                        ' Obtener días de incapacidad
                        Dim diasObj As Object = cls.EjecutarScalar($"SELECT DIAS_INCAPACIDAD FROM {database}..RADICACIONES WHERE NUMRAD = '{numrad}'")
                        Dim dias As String = If(diasObj IsNot Nothing AndAlso diasObj IsNot DBNull.Value, diasObj.ToString(), "0")

                        Dim paramsInsert As New List(Of SqlParameter) From {
                        New SqlParameter("@NUMRAD", numrad),
                        New SqlParameter("@NUMDIAREC", dias),
                        New SqlParameter("@VALAPR", valInc),
                        New SqlParameter("@NUMAUTPAG", numAutPago),
                        New SqlParameter("@FECCOB", fecCob),
                        New SqlParameter("@OBSERV", observ),
                        New SqlParameter("@NUMCOMPAG", If(String.IsNullOrEmpty(numAutPago), "", numAutPago)),
                        New SqlParameter("@FECPAG", fecPag)
                    }

                        Dim sqlInsert As String = $"
                        INSERT INTO {database}..HISPAGOS (NUMRAD, NUMDIAREC, VALAPR, NUMAUTPAG, FECCOB, OBSERV, NUMCOMPAG, FECPAG) 
                        VALUES (@NUMRAD, @NUMDIAREC, @VALAPR, @NUMAUTPAG, @FECCOB, @OBSERV, @NUMCOMPAG, @FECPAG)"

                        cls.EjecutarConParametros(sqlInsert, paramsInsert)

                        ' Obtener los valores insertados para RTAEPS
                        dias = "0" : valInc = "0"
                        Dim ultIdPago As Object = cls.EjecutarScalar($"SELECT MAX(IDPAGO) FROM {database}..HISPAGOS WHERE NUMRAD = '{numrad}'")
                        If ultIdPago IsNot Nothing AndAlso ultIdPago IsNot DBNull.Value Then
                            Dim valAprObj2 As Object = cls.EjecutarScalar($"SELECT VALAPR FROM {database}..HISPAGOS WHERE IDPAGO = '{ultIdPago}'")
                            valInc = If(valAprObj2 IsNot Nothing AndAlso valAprObj2 IsNot DBNull.Value, valAprObj2.ToString(), "0")

                            Dim numDiaRecObj2 As Object = cls.EjecutarScalar($"SELECT NUMDIAREC FROM {database}..HISPAGOS WHERE IDPAGO = '{ultIdPago}'")
                            dias = If(numDiaRecObj2 IsNot Nothing AndAlso numDiaRecObj2 IsNot DBNull.Value, numDiaRecObj2.ToString(), "0")
                        End If
                    End If
                    Dim sumaValapr As Object = cls.EjecutarScalar($"SELECT COALESCE(SUM(VALAPR), 0) FROM {database}..HISPAGOS WHERE NUMRAD = '{numrad}'")
                    Dim sumaDias As Object = cls.EjecutarScalar($"SELECT COALESCE(SUM(NUMDIAREC), 0) FROM {database}..HISPAGOS WHERE NUMRAD = '{numrad}'")

                    ' Obtener el último pago para ULT VALAPR y ULT NUMDIAREC
                    Dim ultPago As Object = cls.EjecutarScalar($"SELECT TOP 1 IDPAGO FROM {database}..HISPAGOS WHERE NUMRAD = '{numrad}' ORDER BY IDPAGO DESC")
                    Dim ultValApr As String = "0"
                    Dim ultNumDiaRec As String = "0"

                    If ultPago IsNot Nothing AndAlso ultPago IsNot DBNull.Value Then
                        Dim ultValObj As Object = cls.EjecutarScalar($"SELECT VALAPR FROM {database}..HISPAGOS WHERE IDPAGO = '{ultPago}'")
                        ultValApr = If(ultValObj IsNot Nothing AndAlso ultValObj IsNot DBNull.Value, ultValObj.ToString(), "0")

                        Dim ultDiaObj As Object = cls.EjecutarScalar($"SELECT NUMDIAREC FROM {database}..HISPAGOS WHERE IDPAGO = '{ultPago}'")
                        ultNumDiaRec = If(ultDiaObj IsNot Nothing AndAlso ultDiaObj IsNot DBNull.Value, ultDiaObj.ToString(), "0")
                    End If

                    ' --- ACTUALIZAR RTAEPS con los totales ---
                    Dim paramsRt As New List(Of SqlParameter) From {
                    New SqlParameter("@VALAPR", sumaValapr),
                    New SqlParameter("@NUMDIAREC", sumaDias),
                    New SqlParameter("@ULTVALAPR", ultValApr),
                    New SqlParameter("@ULTNUMDIAREC", ultNumDiaRec),
                    New SqlParameter("@NUMAUTPAG", numAutPago),
                    New SqlParameter("@FECCOB", fecCob),
                    New SqlParameter("@FECPAG", fecPag),
                    New SqlParameter("@OBSERV", observ),
                    New SqlParameter("@CAUDEV", codigoCausal),
                    New SqlParameter("@NUMRAD", numrad)
                }

                    Dim sqlRt As String = $"
                    UPDATE {database}..RTAEPS SET 
                        VALAPR = @VALAPR, 
                        NUMDIAREC = @NUMDIAREC, 
                        ULTVALAPR = @ULTVALAPR, 
                        ULTNUMDIAREC = @ULTNUMDIAREC, 
                        NUMAUTPAG = @NUMAUTPAG, 
                        FECCOB = @FECCOB, 
                        FECPAG = @FECPAG, 
                        OBSERV = @OBSERV, 
                        CAUDEV = @CAUDEV 
                    WHERE NUMRAD = @NUMRAD"

                    cls.EjecutarConParametros(sqlRt, paramsRt)

                    ' --- ACTUALIZAR ESTADO de la incapacidad si el checkbox está marcado ---
                    If chkActualizarEstadoPago.Checked Then
                        Dim valinc As Double = Convert.ToDouble(cls.EjecutarScalar($"SELECT VALINC FROM {database}..RADICACIONES WHERE NUMRAD='{numrad}'"))
                        sumaValapr = Convert.ToDouble(sumaValapr)
                        Dim variacion5 As Double = valinc * 0.05
                        Dim nuevoEstado As String = If(sumaValApr >= (valinc - variacion5), "7", "11") ' 7 = Pagada, 11 = Pago parcial

                        cls.EjecutarConParametros(
                        $"UPDATE {database}..RADICACIONES SET ESTADO_INCAPACIDAD=@ESTADO WHERE NUMRAD=@NUMRAD",
                        New List(Of SqlParameter) From {New SqlParameter("@ESTADO", nuevoEstado), New SqlParameter("@NUMRAD", numrad)})
                    End If

                    mdIncap.ActualizarFecRtaeps(numrad)
                    actualizados += 1

                Catch exFila As Exception
                    errores.Add($"NUMRAD {numrad}: {exFila.Message}")
                End Try
            Next

            ' ========================================
            ' 3. MOSTRAR RESULTADOS
            ' ========================================

            If errores.Count > 0 Then
                reportarAdvertencia($"Se actualizaron {actualizados} de {seleccionados.Count}. Errores: {String.Join(" | ", errores)}")
            Else
                reportarExito($"Se actualizaron {actualizados} radicado(s) en HISPAGOS y RTAEPS correctamente.")
            End If

            ' Recargar datos y mantener modal
            CargarPagosYRtaeps(ddlNumRadPago.SelectedValue)
            ModalAbierto = True
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "mantenerModal", "mostrarModalEdicion();", True)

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
            Me.lblErrorModal.Text = pi_sError
            Me.lblErrorModal.Visible = True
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