Imports System.Data.SqlClient
Imports System.Diagnostics.Eventing.Reader
Imports Azure
Imports Azure.Storage.Files.Shares
Imports PdfSharp.Logging
Imports IO = System.IO
Imports Microsoft.Graph.Models
Imports Azure.Identity
Imports System.Threading.Tasks
Imports Microsoft.Graph
Imports iText.Kernel.Pdf
Imports iText.Kernel.Utils

Public Class RegistrarIncapacidades
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"
    Private _correoRemitente As String = ""
    Private Sub RegistrarAccionUsuario(accion As String, Optional cantidad As Integer = 1)
        Try
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "ANONIMO")
            Dim fechaHoy As Date = Date.Today
            Dim columna As String = ""
            Select Case accion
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
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            Dim numeroRadicado As String
            Dim tramite As String
            If Not IsPostBack Then
                sql = "SELECT DESCRIPCIONSIT, CODSINTR FROM " & database & "..TIPOSCAUST ORDER BY DESCRIPCIONSIT "
                ds = cls.CrearDS(sql)
                Me.ddlCausalPendiente.DataSource = ds
                Me.ddlCausalPendiente.DataTextField = "DESCRIPCIONSIT"
                Me.ddlCausalPendiente.DataValueField = "CODSINTR"
                Me.ddlCausalPendiente.DataBind()
                Me.ddlCausalPendiente.Items.Insert(0, New System.Web.UI.WebControls.ListItem("-- Seleccione --", ""))
            End If
            tramite = Request.QueryString.Item("tramite")
            If tramite = "listadoCargaPagosN" AndAlso Session("nitempresaC") IsNot Nothing AndAlso Session("nitempresaC").ToString() <> "" Then
                If Not IsPostBack Then
                    Me.txtNit.Text = Session("nitempresaC").ToString()
                    Me.hdfNitSesion.Value = Session("nitempresaC").ToString()

                End If
            Else
                If Not IsPostBack Then
                    sql = "SELECT NIT FROM " & database & "..empresas WHERE CODEMP ='" & Session("empresa") & "'"
                    ds = cls.CrearDS(sql)
                    Me.txtNit.Text = ds.Tables(0).Rows(0).Item("NIT").ToString
                    Me.hdfNitSesion.Value = ds.Tables(0).Rows(0).Item("NIT").ToString
                End If
            End If
            If Not IsPostBack Then
                numeroRadicado = Session("numRadicado")
                sql = "SELECT DIADES FROM " & database & "..DIAGNOSTICOS GROUP BY DIADES"
                ds = cls.CrearDS(sql)
                Me.ddlDiagnostico.DataSource = ds
                Me.ddlDiagnostico.DataTextField = "DIADES"
                Me.ddlDiagnostico.DataBind()
                sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES ORDER BY ORIGEN_ENFERMEDAD"
                ds = cls.CrearDS(sql)
                Me.ddlOriEnfermedad.DataSource = ds
                Me.ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
                Me.ddlOriEnfermedad.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA IN ('1','4','5','6')"
                ds = cls.CrearDS(sql)
                Me.ddlTipoContin.DataSource = ds
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION"
                ds = cls.CrearDS(sql)
                Me.ddlTipoAte.DataSource = ds
                Me.ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
                Me.ddlTipoAte.DataBind()
                sql = "SELECT DESCRIPCION_TRAMITE FROM " & database & "..TRAMITES WHERE TRAMITE = '1'"
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
                If tramite = "listadoCargaPagosN" Then
                    Me.hdfNumRad.Value = "0"
                    Me.hdfNumRadicado.Value = "0"
                    Me.hdfEstadoIncapacidad.Value = "1"
                    If Session("cargaNumIdentificacion") IsNot Nothing Then
                        Me.txtNumIdentificacion.Text = Session("cargaNumIdentificacion").ToString()
                        cargarDatosEmpleado(Me.txtNumIdentificacion.Text)
                        If Response.IsRequestBeingRedirected Then
                            Exit Sub
                        End If
                    End If
                    Dim fecInicia As String = If(Session("cargaFecInicia") IsNot Nothing, Session("cargaFecInicia").ToString(), "")
                    Dim fecFinal As String = If(Session("cargaFecFinal") IsNot Nothing, Session("cargaFecFinal").ToString(), "")
                    Dim dtInicio As DateTime = DateTime.MinValue
                    Dim dtFinal As DateTime = DateTime.MinValue
                    Dim formatos() As String = {"dd/MM/yyyy", "yyyy-MM-dd", "d/MM/yyyy", "dd/M/yyyy"}
                    Dim cultura As Globalization.CultureInfo = Globalization.CultureInfo.InvariantCulture
                    Dim inicioOk As Boolean = DateTime.TryParseExact(fecInicia, formatos, cultura,
                                                  Globalization.DateTimeStyles.None, dtInicio)
                    Dim finalOk As Boolean = DateTime.TryParseExact(fecFinal, formatos, cultura,
                                                  Globalization.DateTimeStyles.None, dtFinal)
                    If Not inicioOk Then inicioOk = DateTime.TryParse(fecInicia, dtInicio)
                    If Not finalOk Then finalOk = DateTime.TryParse(fecFinal, dtFinal)
                    If inicioOk Then
                        Me.txtFecInicia.Text = dtInicio.ToString("yyyy-MM-dd")
                    End If
                    If finalOk Then
                        Me.txtFecFinal.Text = dtFinal.ToString("yyyy-MM-dd")
                    End If
                    ' ── Cálculo de días (único, correcto) ──
                    If inicioOk AndAlso finalOk Then
                        Me.txtDiasInc.Text = ((dtFinal - dtInicio).Days + 1).ToString()
                    End If
                    If Me.txtNumIdentificacion.Text.Length >= 4 AndAlso inicioOk Then
                        Dim ultimos4Raw As String = Me.txtNumIdentificacion.Text.Substring(
                                                        Me.txtNumIdentificacion.Text.Length - 4, 4)
                        Dim ultimos4 As String = ultimos4Raw.TrimStart("0"c)
                        Dim fechaFormato As String = dtInicio.ToString("ddMMyy")
                        Me.txtNumRadicado.Text = ultimos4 & fechaFormato
                    End If
                    Dim FechaPago As String = If(Session("FecPago") IsNot Nothing,
                             Session("FecPago").ToString(), "")
                    Dim dtFechaPago As DateTime
                    If DateTime.TryParse(FechaPago, dtFechaPago) Then
                        Me.txtFecFF.Text = dtFechaPago.ToString("yyyy-MM-dd")
                        Me.txtFecRecEmp.Text = dtFechaPago.ToString("yyyy-MM-dd")
                        Dim ultimoDiaMes As New DateTime(
                                dtFechaPago.Year,
                                dtFechaPago.Month,
                                DateTime.DaysInMonth(dtFechaPago.Year, dtFechaPago.Month)
                              )
                        Me.txtFecCausacion.Text = ultimoDiaMes.ToString("yyyy-MM-dd")
                    End If
                    Me.txtValIncap.Text = "0"
                    Me.txtObservacion.Text = "SIN REGISTRO CLIENTE"
                    Me.checkIncapacidad.Checked = True
                    btnSubirPDF.Visible = True
                    Button1.Visible = True
                    Me.btnRegresar.Visible = True
                    ViewState("entidadCarga") = If(Session("cargaEntidad") IsNot Nothing,
                      System.Web.HttpUtility.HtmlDecode(Session("cargaEntidad").ToString()).Replace(ChrW(160), " ").Trim(), "")
                    Session.Remove("cargaEntidad")
                    Session.Remove("cargaNumIdentificacion")
                    Session.Remove("cargaFecInicia")
                    Session.Remove("cargaFecFinal")
                ElseIf numeroRadicado <> "" Then
                    If tramite = "rechazada" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarRechazo()
                        btnSubirPDF.Visible = True
                        Button1.Visible = True
                        btnReemplazarPDF.Visible = True
                    ElseIf tramite = "autorizaPago" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarAutorizaPago()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "autorizaSinPago" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarAutorizaSinPago()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "listadoPagos" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoPago()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "devuelta" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarDevuelta()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "listadoPagosTotales" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoPagoTotal()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "listadoReenviadas" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoReenviadas()
                        cargarListadoCargaPagos()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "listadoIncapTotales" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarlistadoIncapTotales()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "listadoCargaPagos" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoCargaPagos()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "listadoRepetidas" Then
                        Me.hdfNumRad.Value = 0
                        Me.hdfNumRadicado.Value = numeroRadicado
                        cargarlistadoRepetidas()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "listadoAutorizadasSinPago" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarlistadoAutorizadasSinPago()
                        cargarListadoCargaPagos()
                        Button1.Visible = True
                        btnReemplazarPDF.Visible = True
                        btnSubirPDF.Visible = True
                    ElseIf tramite = "listadoEliminadas" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoEliminadas()
                        Button1.Visible = True
                        btnReemplazarPDF.Visible = True
                        btnSubirPDF.Visible = True
                    ElseIf tramite = "eliminar" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarParaEliminar()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "listadoRechazadas" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoRechazadas()
                        cargarListadoCargaPagos()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    ElseIf tramite = "listadoReprocesadas" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                    Else
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        btnSubirPDF.Visible = True
                        btnReemplazarPDF.Visible = True
                        Button1.Visible = True
                        btnPendiente.Visible = True
                    End If
                ElseIf Request.QueryString.Item("regIncapInterac") = "si" Then
                    cargarDetalleRegNueEmpl()
                End If
                Session.Remove("numRadicado")
                Dim idPerfil As Integer = 0
                If Session("idperfil") IsNot Nothing Then
                    Integer.TryParse(Session("idperfil").ToString(), idPerfil)
                End If
                If idPerfil = 1 OrElse idPerfil = 9 Then
                    Me.txtNit.ReadOnly = False
                Else
                    Me.txtNit.ReadOnly = True
                End If
            End If
        Catch ex As Exception
        End Try
    End Sub
#Region "Acciones objetos"
    Private Sub RegistrarLog(mensaje As String, nivel As String, usuario As String, proceso As String, identificador As String)
        Try
            Dim sqlLog As String =
            "INSERT INTO logs (log_message, Nivel, USUARIO, PROCESO, IDENTIFICADOR, Fecha) " &
            "VALUES (@mensaje, @nivel, @usuario, @proceso, @identificador, GETDATE())"
            Dim parametros As New List(Of SqlParameter) From {
            New SqlParameter("@mensaje", mensaje),
            New SqlParameter("@nivel", nivel),
            New SqlParameter("@usuario", usuario),
            New SqlParameter("@proceso", proceso),
            New SqlParameter("@identificador", identificador)
        }
            cls.EjecutarConParametros(sqlLog, parametros)
        Catch
        End Try
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = " UPDATE " & database & "..RADICACIONES SET " &
                                " ESTADO_INCAPACIDAD = '6'" &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                                " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
            cls.Ejecutar(sql)
            RegistrarAccionUsuario("ESTADO_6")
            RegistrarLog($"Se elimino la radicación: No_radicacion={Me.hdfNumRadicado.Value}, NIT={ Me.hdfNitSesion.Value.Trim()}, cedula={Me.txtNumIdentificacion.Text}, FechaInicio={Me.txtFecInicia.Text}, FechaFin={ Me.txtFecFinal.Text},Estado =6, NUMRAD={Me.hdfNumRad.Value.Trim() }",
                    "INFO",
                    If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
                    "ELIMINAR REGISTRO",
                    Me.hdfNumRadicado.Value)
            mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
            ocultarProcesamientoOk()
            Me.imgErrorDos.Visible = False
            Me.lblErrorDos.Visible = False
            Me.imgAdvertenciaDos.Visible = False
            Me.lblAdvertenciaDos.Visible = False
            Me.imgExitoDos.Visible = False
            Me.lblExitoDos.Visible = False
            reportarExito("Se eliminó la incapacidad seleccionada.")
            Me.hdfNombreGestion.Value = "PasoEstadoASeis"
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Async Function GetGraphClient() As Task(Of GraphServiceClient)
        Try
            Dim nit As String = Me.hdfNitSesion.Value.Trim()
            Dim metodo As String = ObtenerMetodoCorreoPorNit(nit)
            sql = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo WHERE METODO=@metodo"
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@metodo", metodo))
            Dim ds As DataSet = cls.CrearDSParametros(sql, parametros)
            Dim tenantId As String = ""
            Dim clientId As String = ""
            Dim clientSecret As String = ""
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = ds.Tables(0).Rows(0)
                tenantId = row("tenantId").ToString()
                clientId = row("clientId").ToString()
                clientSecret = row("clientSecret").ToString()
                _correoRemitente = row("CORREO").ToString().Trim()
            Else
                Throw New Exception($"No se encontró configuración de correo para el método '{metodo}' (NIT: {nit})")
            End If
            Dim clientSecretCredential As New ClientSecretCredential(tenantId, clientId, clientSecret)
            Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})
            Return graphClient
        Catch ex As Exception
            RegistrarLog($"Error obteniendo GraphClient: {ex.Message}", "ERROR", "SISTEMA", "GetGraphClient", "")
            Throw
        End Try
    End Function
    Private Function ObtenerCorreosResponsable(nit As String) As Tuple(Of String, String, String)
        Try
            Dim nitBusqueda As String = nit.Trim()
            Dim nitFundacion As String() = {
            "800070965", "800226175", "830054090", "830501720", "860007335",
            "860013626", "860079456", "860501448", "860502036", "890300383",
            "900164089", "900716160", "900780571", "901040215", "901043534",
            "901196014", "901489480", "901521912", "901528731"
        }
            Dim nitLimpio As String = nit.Replace(" ", "").Replace(".", "").Replace("-", "").Trim()
            If nitFundacion.Contains(nitLimpio) Then
                nitBusqueda = "2"
            End If
            Dim sqlCorreo As String = "SELECT CORREOS_RESPONSABLES, COPIA, COPIA2 FROM " & database &
                                  "..CORREOS_RESPONSABLES WHERE NIT_EMPRESA = '" & nitBusqueda & "'"
            Dim dsCorreo As DataSet = cls.CrearDS(sqlCorreo)
            If dsCorreo IsNot Nothing AndAlso dsCorreo.Tables.Count > 0 AndAlso dsCorreo.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = dsCorreo.Tables(0).Rows(0)
                Dim correoResp As String = row("CORREOS_RESPONSABLES").ToString().Trim()
                Dim copia As String = If(row("COPIA") IsNot DBNull.Value, row("COPIA").ToString().Trim(), "")
                Dim copia2 As String = If(row("COPIA2") IsNot DBNull.Value, row("COPIA2").ToString().Trim(), "")
                Return New Tuple(Of String, String, String)(correoResp, copia, copia2)
            End If
        Catch ex As Exception
            RegistrarLog($"Error obteniendo correos responsable para NIT {nit}: {ex.Message}", "ERROR", "SISTEMA", "ObtenerCorreosResponsable", "")
        End Try
        Return New Tuple(Of String, String, String)("", "", "")
    End Function
    Private Function ObtenerMetodoCorreoPorNit(nit As String) As String
        Dim nitFyf As String() = {
        "860074450",
        "900279810",
        "800106962",
        "900532504",
        "901300741",
        "860002554",
        "8600023043",
        "860015536"
    }
        Dim nitAuxiliar As String() = {
        "892400643",
        "800139545"
    }
        Dim nitFundacion As String() = {
        "800070965",
        "800226175",
        "830054090",
        "830501720",
        "860007335",
        "860013626",
        "860079456",
        "860501448",
        "860502036",
        "890300383",
        "900164089",
        "900716160",
        "900780571",
        "901040215",
        "901043534",
        "901196014",
        "901489480",
        "901521912",
        "901528731"
    }
        Dim nitLimpio As String = nit.Replace(" ", "").Replace(".", "").Replace("-", "").Trim()
        If nitFyf.Contains(nitLimpio) Then
            Return "fyf"
        ElseIf nitAuxiliar.Contains(nitLimpio) Then
            Return "auxiliar"
        ElseIf nitFundacion.Contains(nitLimpio) Then
            Return "FUNDACION"
        Else
            RegistrarLog($"NIT {nit} no encontrado en las listas configuradas, usando 'fyf' por defecto",
                     "WARN", "SISTEMA", "ObtenerMetodoCorreoPorNit", "")
            Return "fyf"
        End If
    End Function
    Protected Sub btnConfirmarPendiente_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnConfirmarPendiente.Click
        Try
            If Me.ddlCausalPendiente.SelectedValue = "" Then
                reportarAdvertencia("Debe seleccionar una causal antes de continuar.")
                Exit Sub
            End If
            Dim CODDEV As String = Me.ddlCausalPendiente.SelectedValue.Trim()
            Dim causalTexto As String = Me.ddlCausalPendiente.SelectedItem.Text.Trim()
            sql = " UPDATE " & database & "..RADICACIONES SET " &
                            " ESTADO_INCAPACIDAD = '0'" &
                            " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                            " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                            " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                            " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                            " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                            " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
            cls.Ejecutar(sql)
            RegistrarAccionUsuario("ESTADO_0")
            RegistrarLog($"Se paso a 0 la radicación: No_radicacion={Me.hdfNumRadicado.Value}, NIT={Me.hdfNitSesion.Value.Trim()}, cedula={Me.txtNumIdentificacion.Text}, FechaInicio={Me.txtFecInicia.Text}, FechaFin={Me.txtFecFinal.Text}, Estado=0, causal={causalTexto}, NUMRAD={Me.hdfNumRad.Value.Trim()}",
                "INFO",
                If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
                "PENDIENTE POR TRAMITAR",
                Me.hdfNumRadicado.Value)
            sql = " UPDATE " & database & "..RTAEPS SET " &
                            " CAUDEV = '" & CODDEV & "' " &
                            " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
            cls.Ejecutar(sql)
            RegistrarLog($"Se registró la causal '{causalTexto}' (CODDEV={CODDEV}) en RTAEPS para NUMRAD={Me.hdfNumRad.Value.Trim()}",
                "INFO",
                If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
                "CAUSAL PENDIENTE",
                Me.hdfNumRadicado.Value)
            mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
            Try
                Task.Run(Function() EnviarCorreoCausalAsync(causalTexto, CODDEV)).GetAwaiter().GetResult()
            Catch exCorreo As Exception
                RegistrarLog($"Error enviando correo de causal: {exCorreo.Message}", "ERROR",
                If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
                "ENVIO_CORREO_CAUSAL", Me.hdfNumRadicado.Value)
            End Try
            ocultarProcesamientoOk()
            Me.imgErrorDos.Visible = False
            Me.lblErrorDos.Visible = False
            Me.imgAdvertenciaDos.Visible = False
            Me.lblAdvertenciaDos.Visible = False
            Me.imgExitoDos.Visible = False
            Me.lblExitoDos.Visible = False
            reportarExito("El nuevo estado de la incapacidad es 0. Se notificó por correo la causal seleccionada.")
            Me.hdfNombreGestion.Value = "PasoEstadoASeis"
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Async Function EnviarCorreoCausalAsync(causal As String, CODDEV As String) As Task
        Try
            Dim nit As String = Me.hdfNitSesion.Value.Trim()
            Dim correos = ObtenerCorreosResponsable(nit)
            Dim correoResponsable As String = correos.Item1
            Dim correoCopia As String = correos.Item2
            Dim correoCopia2 As String = correos.Item3
            If String.IsNullOrWhiteSpace(correoResponsable) Then
                RegistrarLog($"No se encontró correo responsable para NIT {nit}, no se envía correo de causal.",
            "WARN", "SISTEMA", "ENVIO_CORREO_CAUSAL", Me.hdfNumRadicado.Value)
                Return
            End If
            Dim plantilla As String = ObtenerPlantillaCorreo(causal)
            If plantilla Is Nothing Then
                RegistrarLog($"No existe plantilla configurada para la causal '{causal}', no se envía correo.",
            "WARN", "SISTEMA", "ENVIO_CORREO_CAUSAL", Me.hdfNumRadicado.Value)
                Return
            End If
            Dim cuerpo As String = plantilla.
                    Replace("XXXXXX_FECHA", Me.txtFecInicia.Text).
                    Replace("XXXXXX_NOMBRE", Me.txtNombre.Text).
                    Replace("XXXXX_CEDULA", Me.txtNumIdentificacion.Text).
                    Replace("XXXX_EPS", Me.txtEps.Text)
            Dim adjuntoBytes As Byte() = DescargarPdfActual()
            Dim nombreAdjunto As String = Me.hdfNumRadicado.Value & ".pdf"
            Dim graphClient = Await GetGraphClient()
            Dim remitente As String = _correoRemitente
            If String.IsNullOrWhiteSpace(remitente) Then
                RegistrarLog("No se pudo determinar el correo remitente desde ConfiguracionCorreo.",
            "ERROR", "SISTEMA", "ENVIO_CORREO_CAUSAL", Me.hdfNumRadicado.Value)
                Return
            End If

            Dim adjuntos As New List(Of Attachment)()
            If adjuntoBytes IsNot Nothing AndAlso adjuntoBytes.Length > 0 Then
                adjuntos.Add(New FileAttachment() With {
            .OdataType = "#microsoft.graph.fileAttachment",
            .Name = nombreAdjunto,
            .ContentBytes = adjuntoBytes,
            .ContentType = "application/pdf"
        })
            End If
            Dim separadores As Char() = {";"c, ","c}
            Dim toList As New List(Of Recipient)()
            Dim toDirecciones As New List(Of String)()
            For Each c As String In correoResponsable.Split(separadores, StringSplitOptions.RemoveEmptyEntries)
                Dim limpio As String = c.Trim()
                If limpio <> "" AndAlso Not toDirecciones.Contains(limpio) Then
                    toDirecciones.Add(limpio)
                    toList.Add(New Recipient() With {
                    .EmailAddress = New EmailAddress() With {.Address = limpio}
                })
                End If
            Next
            Dim ccList As New List(Of Recipient)()
            Dim ccDirecciones As New List(Of String)()
            If Not String.IsNullOrWhiteSpace(correoCopia) Then
                For Each c As String In correoCopia.Split(separadores, StringSplitOptions.RemoveEmptyEntries)
                    Dim limpio As String = c.Trim()
                    If limpio <> "" AndAlso Not ccDirecciones.Contains(limpio) AndAlso
                   Not toDirecciones.Contains(limpio) Then
                        ccDirecciones.Add(limpio)
                    End If
                Next
            End If
            If Not String.IsNullOrWhiteSpace(correoCopia2) Then
                For Each c As String In correoCopia2.Split(separadores, StringSplitOptions.RemoveEmptyEntries)
                    Dim limpio As String = c.Trim()
                    If limpio <> "" AndAlso Not ccDirecciones.Contains(limpio) AndAlso
                   Not toDirecciones.Contains(limpio) Then
                        ccDirecciones.Add(limpio)
                    End If
                Next
            End If
            If Not String.IsNullOrWhiteSpace(remitente) AndAlso
           Not ccDirecciones.Contains(remitente) AndAlso
           Not toDirecciones.Contains(remitente) Then
                ccDirecciones.Add(remitente)
            End If
            For Each c As String In ccDirecciones
                ccList.Add(New Recipient() With {
                .EmailAddress = New EmailAddress() With {.Address = c}
            })
            Next
            Dim mensaje As New Message() With {
            .Subject = causal,
            .Body = New ItemBody() With {
                .ContentType = BodyType.Html,
                .Content = cuerpo
            },
            .ToRecipients = toList,
            .CcRecipients = ccList,
            .Attachments = adjuntos
        }
            Dim requestBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody() With
                {
            .Message = mensaje,
            .SaveToSentItems = True
        }
            Await graphClient.Users(remitente).SendMail.PostAsync(requestBody)
            RegistrarLog($"Correo de causal '{causal}' enviado. From: {remitente} | To: {String.Join(", ", toDirecciones)} | CC: {String.Join(", ", ccDirecciones)}.",
        "INFO", "SISTEMA", "ENVIO_CORREO_CAUSAL", Me.hdfNumRadicado.Value)
        Catch ex As Exception
            Dim errorMsg As String = ex.Message
            If ex.InnerException IsNot Nothing Then
                errorMsg &= " | Inner: " & ex.InnerException.Message
            End If
            RegistrarLog($"Error en EnviarCorreoCausalAsync: {errorMsg}", "ERROR", "SISTEMA",
        "ENVIO_CORREO_CAUSAL", Me.hdfNumRadicado.Value)
        End Try
    End Function
    Private Function ObtenerPlantillaCorreo(causal As String) As String
        Dim causalNormalizada As String = causal.Trim().ToUpper()
        Dim plantillaSinClave As String =
                "Estimados señores:<br/><br/>
                Reciban un cordial saludo, atentamente informamos que la incapacidad de fecha inicio <b>XXXXXX_FECHA</b> correspondiente al trabajador.(a) <b>XXXXXX_NOMBRE</b> identificado(a) con cedula de ciudadania <b>XXXXX_CEDULA</b>, no ha sido posible radicar ante la eps <b>XXXX_EPS</b> por la siguiente causa:<br/><br/>
                <b>" & causal & "</b><br/><br/>
                Por lo anterior, solicitamos realizar el tramite en el portal de la eps para obtener las credenciales de acceso y/o la correspondiente actualizacion de la clave,<br/>
                En espera de sus prontos comentarios.<br/><br/>
                Cordialmente,<br/>
                FYF CONSULTORES."
        Dim plantillaSinAfiliacion As String =
                "Estimados señores:<br/><br/>
                Reciban un cordial saludo, atentamente informamos que la incapacidad de fecha inicio <b>XXXXXX_FECHA</b> correspondiente al trabajador.(a) <b>XXXXXX_NOMBRE</b> identificado(a) con cedula de ciudadania <b>XXXXX_CEDULA</b>, no ha sido posible radicar ante la eps <b>XXXX_EPS</b> por la siguiente causa:<br/><br/>
                <b>" & causal & "</b><br/><br/>
                Por lo anterior, solicitamos la remision del documento de afiliacion del empleado, asi como las planillas de pago de aportes al sistema general de seguridad social en salud correspondientes a la fecha de inicio de la incapacidad.<br/>
                En espera de sus prontos comentarios.<br/><br/>
                Cordialmente,<br/>
                FYF CONSULTORES."
        Select Case causalNormalizada
            Case "SIN CLAVE PARA ACCESO AL PORTAL DE LA EPS"
                Return plantillaSinClave
            Case "TRABAJADOR SIN REGISTRO DE AFILIACION ANTE LA EPS"
                Return plantillaSinAfiliacion
            Case Else
                Return Nothing
        End Select
    End Function
    Private Function DescargarPdfActual() As Byte()
        Try
            Dim nit As String = Me.hdfNitSesion.Value
            Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
            Dim numRadicado As String = Me.hdfNumRadicado.Value & ".pdf"
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)
            If fileClient.Exists() Then
                Dim downloadResponse = fileClient.Download()
                Using ms As New IO.MemoryStream()
                    downloadResponse.Value.Content.CopyTo(ms)
                    Return ms.ToArray()
                End Using
            End If
        Catch ex As Exception
            RegistrarLog($"Error descargando PDF para adjuntar al correo: {ex.Message}", "ERROR", "SISTEMA",
            "DescargarPdfActual", Me.hdfNumRadicado.Value)
        End Try
        Return Nothing
    End Function
    Protected Sub btnPendiente_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnPendiente.Click
        Try
            sql = " UPDATE " & database & "..RADICACIONES SET " &
                                " ESTADO_INCAPACIDAD = '0'" &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                                " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
            cls.Ejecutar(sql)
            RegistrarAccionUsuario("ESTADO_0")
            RegistrarLog($"Se paso a 0 la radicación: No_radicacion={Me.hdfNumRadicado.Value}, NIT={ Me.hdfNitSesion.Value.Trim()}, cedula={Me.txtNumIdentificacion.Text}, FechaInicio={Me.txtFecInicia.Text}, FechaFin={ Me.txtFecFinal.Text},Estado =6, NUMRAD={Me.hdfNumRad.Value.Trim() }",
                    "INFO",
                    If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
                    "PENDIENTE POR TRAMITAR",
                    Me.hdfNumRadicado.Value)
            mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
            ocultarProcesamientoOk()
            Me.imgErrorDos.Visible = False
            Me.lblErrorDos.Visible = False
            Me.imgAdvertenciaDos.Visible = False
            Me.lblAdvertenciaDos.Visible = False
            Me.imgExitoDos.Visible = False
            Me.lblExitoDos.Visible = False
            reportarExito("El nuevo estado de la incapacidad es 0.")
            Me.hdfNombreGestion.Value = "PasoEstadoASeis"
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnDescargarPDF_Click(sender As Object, e As EventArgs)
        Try
            Dim nit As String = Me.hdfNitSesion.Value
            Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
            Dim numRadicado As String = Me.hdfNumRadicado.Value & ".pdf"
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)
            If fileClient.Exists() Then
                btnSubirPDF.Visible = False
                Dim downloadResponse = fileClient.Download()
                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", "attachment; filename=" & numRadicado)
                Using stream As IO.Stream = downloadResponse.Value.Content
                    stream.CopyTo(Response.OutputStream)
                End Using
                Response.Flush()
                Response.End()
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('El archivo PDF no se encontró en Azure Files. Puede subirlo manualmente.');", True)
            End If
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Ocurrió un error al descargar el PDF: " & ex.Message.Replace("'", "\'") & "');", True)
        End Try
    End Sub
    Protected Sub btnSubirPDF_Click(sender As Object, e As EventArgs)
        divUploadControls.Visible = True
    End Sub
    Protected Sub btnConfirmarSubida_Click(sender As Object, e As EventArgs)
        Try
            If fuPDF.HasFile Then
                Dim extension As String = System.IO.Path.GetExtension(fuPDF.FileName).ToLower()
                If extension = ".pdf" Then
                    Dim nit As String = Me.hdfNitSesion.Value
                    Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
                    Dim numRadicado As String = Me.hdfNumRadicado.Value & ".pdf"
                    Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                    Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
                    directoryClient.CreateIfNotExists()
                    Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)
                    Dim newPdfBytes As Byte()
                    Using ms As New IO.MemoryStream()
                        fuPDF.PostedFile.InputStream.CopyTo(ms)
                        newPdfBytes = ms.ToArray()
                    End Using
                    Dim finalPdfBytes As Byte()
                    Dim fileExists As Boolean = False
                    Try
                        Dim props = fileClient.GetProperties()
                        fileExists = props.Value.ContentLength > 0
                    Catch
                        fileExists = False
                    End Try
                    If fileExists Then
                        Dim existingPdfBytes As Byte()
                        Using ms As New IO.MemoryStream()
                            fileClient.Download().Value.Content.CopyTo(ms)
                            existingPdfBytes = ms.ToArray()
                        End Using
                        If rblPosicion.SelectedValue = "primero" Then
                            finalPdfBytes = MergePdfs(newPdfBytes, existingPdfBytes)
                        Else
                            finalPdfBytes = MergePdfs(existingPdfBytes, newPdfBytes)
                        End If
                    Else
                        finalPdfBytes = newPdfBytes
                    End If
                    fileClient.Create(finalPdfBytes.Length)
                    Dim bufferSize As Integer = 4 * 1024 * 1024
                    Dim position As Long = 0
                    Using inputStream As New IO.MemoryStream(finalPdfBytes)
                        Dim buffer(bufferSize - 1) As Byte
                        Dim bytesRead As Integer
                        Do
                            bytesRead = inputStream.Read(buffer, 0, bufferSize)
                            If bytesRead > 0 Then
                                Using chunk As New IO.MemoryStream(buffer, 0, bytesRead)
                                    fileClient.UploadRange(New HttpRange(position, bytesRead), chunk)
                                End Using
                                position += bytesRead
                            End If
                        Loop While bytesRead > 0
                    End Using
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                    "alert('El archivo PDF se ha combinado y subido correctamente a Azure Files.');", True)
                    fuPDF.Visible = False
                    btnConfirmarSubida.Visible = False
                    btnSubirPDF.Visible = False
                    rblPosicion.Visible = False
                Else
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                    "alert('Por favor seleccione un archivo PDF.');", True)
                End If
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                "alert('Por favor seleccione un archivo para subir.');", True)
            End If
            RegistrarAccionUsuario("PDF_SUBIDO")
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
            "alert('Error al subir el PDF: " & ex.Message.Replace("'", "\'") & "');", True)
        End Try
    End Sub
    Protected Sub btnReemplazarPDF_Click(sender As Object, e As EventArgs)
        divReplaceControls.Visible = True
        divUploadControls.Visible = False
        btnReemplazarPDF.Visible = False
        btnSubirPDF.Visible = False
    End Sub
    Protected Sub btnCancelarReemplazo_Click(sender As Object, e As EventArgs)
        divReplaceControls.Visible = False
        btnReemplazarPDF.Visible = True
        btnSubirPDF.Visible = True
    End Sub
    Protected Sub btnConfirmarReemplazo_Click(sender As Object, e As EventArgs)
        Try
            If fuPDFReemplazar.HasFile Then
                Dim extension As String = System.IO.Path.GetExtension(fuPDFReemplazar.FileName).ToLower()
                If extension = ".pdf" Then
                    Dim nit As String = Me.hdfNitSesion.Value
                    Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
                    Dim numRadicado As String = Me.hdfNumRadicado.Value & ".pdf"
                    Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                    Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
                    directoryClient.CreateIfNotExists()
                    Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)
                    Dim newPdfBytes As Byte()
                    Using ms As New IO.MemoryStream()
                        fuPDFReemplazar.PostedFile.InputStream.CopyTo(ms)
                        newPdfBytes = ms.ToArray()
                    End Using
                    If fileClient.Exists() Then
                        fileClient.Delete()
                    End If
                    fileClient.Create(newPdfBytes.Length)
                    Dim bufferSize As Integer = 4 * 1024 * 1024
                    Dim position As Long = 0
                    Using inputStream As New IO.MemoryStream(newPdfBytes)
                        Dim buffer(bufferSize - 1) As Byte
                        Dim bytesRead As Integer
                        Do
                            bytesRead = inputStream.Read(buffer, 0, bufferSize)
                            If bytesRead > 0 Then
                                Using chunk As New IO.MemoryStream(buffer, 0, bytesRead)
                                    fileClient.UploadRange(New HttpRange(position, bytesRead), chunk)
                                End Using
                                position += bytesRead
                            End If
                        Loop While bytesRead > 0
                    End Using
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                    "alert('El PDF ha sido reemplazado correctamente en Azure Files.');", True)
                    divReplaceControls.Visible = False
                    btnReemplazarPDF.Visible = False
                    btnSubirPDF.Visible = False
                Else
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                    "alert('Por favor seleccione un archivo PDF válido.');", True)
                End If
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                "alert('Por favor seleccione un archivo para reemplazar.');", True)
            End If
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
            "alert('Error al reemplazar el PDF: " & ex.Message.Replace("'", "\'") & "');", True)
        End Try
    End Sub
    Private Function MergePdfs(firstPdf As Byte(), secondPdf As Byte()) As Byte()
        Using outputMs As New IO.MemoryStream()
            Using pdfWriter As New PdfWriter(outputMs)
                pdfWriter.SetCloseStream(False)
                Using pdfDocSalida As New PdfDocument(pdfWriter)
                    Dim merger As New PdfMerger(pdfDocSalida)

                    ' Fusionar primer PDF
                    Using msIn1 As New IO.MemoryStream(firstPdf)
                        Using reader1 As New PdfReader(msIn1)
                            Using pdfDoc1 As New PdfDocument(reader1)
                                merger.Merge(pdfDoc1, 1, pdfDoc1.GetNumberOfPages())
                            End Using
                        End Using
                    End Using

                    ' Fusionar segundo PDF
                    Using msIn2 As New IO.MemoryStream(secondPdf)
                        Using reader2 As New PdfReader(msIn2)
                            Using pdfDoc2 As New PdfDocument(reader2)
                                merger.Merge(pdfDoc2, 1, pdfDoc2.GetNumberOfPages())
                            End Using
                        End Using
                    End Using
                End Using
            End Using
            Return outputMs.ToArray()
        End Using
    End Function
    Private Sub cargarListadoCargaPagos()
        Try
            bloquearCampos()
            Dim numrad As String = Session("numRadicado")
            sql = "SELECT NUMRAD, IDPAGO, NUMDIAREC, VALAPR, NUMAUTPAG, FECCOB, OBSERV, FECPAG, NUMCOMPAG,ESTADO " &
                      "FROM " & database & "..HISPAGOS " &
                      "WHERE NUMRAD = '" & numrad & "' " &
                     "ORDER BY FECPAG DESC"
            ds = cls.CrearDS(sql)
            If ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertenciaDos("No existe ningún pago registrado para esta incapacidad: " & Me.hdfNumRadicado.Value)
                Me.grdConfi.Visible = False
            Else
                Me.imgAdvertenciaDos.Visible = False
                Me.lblAdvertenciaDos.Visible = False
                Me.grdConfi.Visible = True
            End If
            Me.grdConfi.DataSource = ds.Tables(0)
            Me.grdConfi.DataBind()
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
            Me.btnPendiente.Visible = False
            If Request.QueryString.Item("tramite") = "listadoReenviadas" Then
                Me.lblCausalDevol.Visible = True
                Me.ddlCausalDevol.Visible = True
                Me.lblObservacionesUno.Visible = True
                Me.txtObservacionesUno.Visible = True
            ElseIf Request.QueryString.Item("tramite") = "listadoRechazadas" Then
                Me.lblCausalRechazo.Visible = True
                Me.ddlCausalRechazo.Visible = True
                Me.lblOservacionesDos.Visible = True
                Me.txtOservacionesDos.Visible = True
            Else
                Me.lblCausalDevol.Visible = False
                Me.ddlCausalDevol.Visible = False
                Me.lblObservacionesUno.Visible = False
                Me.txtObservacionesUno.Visible = False
            End If
            Debug.WriteLine("Filas en GridView: " & ds.Tables(0).Rows.Count.ToString())
        Catch ex As Exception
            reportarError("Error en cargarListadoCargaPagos: " & ex.Message)
            Me.grdConfi.Visible = False
        End Try
    End Sub
    Private Function EsEntidadARL(entidad As String) As Boolean
        If String.IsNullOrWhiteSpace(entidad) Then Return False
        Dim nombre As String = entidad.Trim().ToUpper()
        Dim aliasesArl As String() = {"ARL SURA", "SURA ARL", "ARL POSITIVA", "POSITIVA",
                                  "ARL BOLIVAR", "SEGUROS BOLIVAR", "ARL COLMENA"}
        If aliasesArl.Contains(nombre) OrElse nombre.StartsWith("ARL ") Then Return True
        Dim ps As New List(Of SqlParameter) From {New SqlParameter("@nombre", nombre)}
        Dim d As DataSet = cls.CrearDSParametros(
        "SELECT TOP 1 1 FROM " & database & "..ARLS WHERE UPPER(NOMBRE_ARL) = @nombre", ps)
        Return d IsNot Nothing AndAlso d.Tables.Count > 0 AndAlso d.Tables(0).Rows.Count > 0
    End Function


    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            If Request.QueryString.Item("tramite") = "listadoCargaPagosN" Then
                RegistrarRadicacionCargaPagos()
                Exit Sub
            End If
            Dim nuevoRegistro As Boolean = Me.hdfNumRadicado.Value = "0"
            Dim nitEmpresa As String = Me.hdfNitSesion.Value
            Dim nombre As String
            Dim diasIncapacidad As String
            Dim diagnostico As String
            Dim origenEnfermedad As String
            Dim tipoContingencia As String
            Dim tipoAtencion As String
            Dim tramite As String
            Dim prorroga As String
            Dim numDocumentos As Integer
            Dim estadoIncapacidad As String
            Dim fecRadEps As Date
            Dim numRadEps As String
            Dim documentos As String
            Dim finalDocumentos As New List(Of String)
            Dim fechaInicio As DateTime
            Dim fechaFinal As DateTime
            Dim fechaFinProrroga As DateTime
            Dim empConsul As Integer = 0
            Dim empNitConsul As Integer = 0
            Dim Nit As String = Session("nit")
            ocultarMensajes()
            If nuevoRegistro Then
                If Me.txtNumRadicado.Text = "" Or Me.ddlDiagnostico.SelectedValue = "" Or Me.txtNumIdentificacion.Text = "" Or Me.txtFecFF.Text = "" Or Me.ddlOriEnfermedad.SelectedValue = "" Or Me.txtFecRecEmp.Text = "" Or Me.ddlTipoContin.SelectedValue = "" Or Me.txtFecInicia.Text = "" Or Me.ddlTipoAte.SelectedValue = "" Or Me.txtFecFinal.Text = "" Or Me.ddlTramite.SelectedValue = "" Or Me.txtValIncap.Text = "" Or Me.ddlProrroga.SelectedValue = "" Or Me.txtFecCausacion.Text = "" Or Me.checkIncapacidad.Checked = "False" And Me.checkHisClinica.Checked = "False" And Me.checkFotocCedula.Checked = "False" And Me.checkCerRecNacido.Checked = "False" And Me.checkRegCivNacido.Checked = "False" And Me.checkOtros.Checked = "False" Then
                    reportarAdvertencia("Todos los campos deben estar completos.")
                Else
                    sql = "SELECT TOP 1 NUMRAD FROM " & database & "..RADICACIONES " &
                      " WHERE NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "' AND " &
                      " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                      " NIT = '" & nitEmpresa & "' AND " &
                      " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                      " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "' ORDER BY FECHA_FIN_INCAPACIDAD DESC "
                    ds = cls.CrearDS(sql)
                    If ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                        reportarAdvertencia("La incapacidad con número de radicado: " & Me.txtNumRadicado.Text & ", ya existe.")
                    Else
                        Dim sqlDuplicadoFechas As String =
                        "SELECT TOP 1 NO_RADICACION, NUMRAD " &
                        "FROM " & database & "..RADICACIONES " &
                        "WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text.Trim() & "' AND " &
                        "NIT = '" & nitEmpresa & "' AND " &
                        "FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                        "FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "' " &
                        "ORDER BY FECHA_FIN_INCAPACIDAD DESC "
                        Dim dsDuplicadoFechas As DataSet = cls.CrearDS(sqlDuplicadoFechas)
                        If dsDuplicadoFechas IsNot Nothing AndAlso dsDuplicadoFechas.Tables.Count > 0 AndAlso dsDuplicadoFechas.Tables(0).Rows.Count > 0 Then
                            Dim radicadoExistente As String = dsDuplicadoFechas.Tables(0).Rows(0)("NO_RADICACION").ToString()
                            reportarAdvertencia("El trabajador con identificación " & Me.txtNumIdentificacion.Text.Trim() &
                        " ya tiene registrada una incapacidad con las mismas fechas (" &
                        Me.txtFecInicia.Text & " al " & Me.txtFecFinal.Text &
                        ") bajo el radicado: " & radicadoExistente &
                        ". No se permite registrar nuevamente.")
                        Else
                            Dim fecRecEmpValid As DateTime
                            Dim fecCausalValid As DateTime
                            Dim resFecCausalValid As String = ""
                            If DateTime.TryParse(Me.txtFecRecEmp.Text, fecRecEmpValid) Then
                                If DateTime.TryParse(Me.txtFecCausacion.Text, fecCausalValid) Then
                                    If fecRecEmpValid <= fecCausalValid Then
                                        resFecCausalValid = "Ok"
                                    Else
                                        reportarAdvertencia("Error, la fecha de empresa debe ser menor o igual a la fecha de causación.")
                                    End If
                                Else
                                    reportarAdvertencia("No se logro convertir la fecha de causación.")
                                End If
                            Else
                                reportarAdvertencia("No se logro convertir la fecha de recepción empresa.")
                            End If
                            If resFecCausalValid <> "Ok" Then
                            ElseIf resFecCausalValid = "Ok" Then
                                sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO" &
                                    " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "'"
                                ds = cls.CrearDS(sql)
                                empConsul = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                                sql = " SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO" &
                                    " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                    " NIT_EMPRESA = '" & Me.txtNit.Text & "'"
                                dsDos = cls.CrearDS(sql)
                                empNitConsul = Integer.Parse(dsDos.Tables(0).Rows(0)("CANTIDAD").ToString())
                                If empConsul <= 0 Then
                                    reportarAdvertencia("Empleado no existe.")
                                ElseIf empConsul > 0 And empNitConsul <= 0 Then
                                    reportarAdvertencia("Empleado existe pero esta con otro nit.")
                                ElseIf empConsul > 0 And empNitConsul > 0 Then
                                    If Me.checkIncapacidad.Checked Then
                                        finalDocumentos.Add("1")
                                        numDocumentos = numDocumentos + 1
                                    End If
                                    If Me.checkHisClinica.Checked Then
                                        finalDocumentos.Add("2")
                                        numDocumentos = numDocumentos + 1
                                    End If
                                    If Me.checkFotocCedula.Checked Then
                                        finalDocumentos.Add("3")
                                        numDocumentos = numDocumentos + 1
                                    End If
                                    If Me.checkCerRecNacido.Checked Then
                                        finalDocumentos.Add("4")
                                        numDocumentos = numDocumentos + 1
                                    End If
                                    If Me.checkRegCivNacido.Checked Then
                                        finalDocumentos.Add("5")
                                        numDocumentos = numDocumentos + 1
                                    End If
                                    If Me.checkOtros.Checked Then
                                        finalDocumentos.Add("7")
                                        numDocumentos = numDocumentos + 1
                                    End If
                                    documentos = String.Join(",", finalDocumentos)
                                    sql = "SELECT ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES " &
                                        " WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '" & Me.ddlOriEnfermedad.SelectedValue & "'"
                                    ds = cls.CrearDS(sql)
                                    origenEnfermedad = ds.Tables(0).Rows(0)("ORIGEN_ENFERMEDAD").ToString()
                                    sql = "SELECT TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS " &
                                        " WHERE DESCRIPCION_TIPO_CONTINGENCIA = '" & Me.ddlTipoContin.SelectedValue & "'"
                                    ds = cls.CrearDS(sql)
                                    tipoContingencia = ds.Tables(0).Rows(0)("TIPO_CONTINGENCIA").ToString()
                                    sql = "SELECT TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION" &
                                        " WHERE DESCRIPCION_TIPO_ATENCION = '" & Me.ddlTipoAte.SelectedValue & "'"
                                    ds = cls.CrearDS(sql)
                                    tipoAtencion = ds.Tables(0).Rows(0)("TIPO_ATENCION").ToString()
                                    sql = "SELECT TRAMITE FROM " & database & "..TRAMITES" &
                                        " WHERE DESCRIPCION_TRAMITE = '" & Me.ddlTramite.SelectedValue & "'"
                                    ds = cls.CrearDS(sql)
                                    tramite = ds.Tables(0).Rows(0)("TRAMITE").ToString()
                                    Dim tipoTramite As String = ""
                                    If origenEnfermedad = "1" Then
                                        If tipoContingencia = "1" Then
                                            If tipoAtencion = "1" Or tipoAtencion = "2" Then
                                                If tramite = "1" Then
                                                    tipoTramite = "ok"
                                                Else
                                                    tipoTramite = "tramiteIncon"
                                                End If
                                            Else
                                                tipoTramite = "atencionIncon"
                                            End If
                                        ElseIf tipoContingencia = "4" Then
                                            If tipoAtencion = "1" Or tipoAtencion = "2" Then
                                                If tramite = "1" Then
                                                    tipoTramite = "ok"
                                                Else
                                                    tipoTramite = "tramiteIncon"
                                                End If
                                            Else
                                                tipoTramite = "atencionIncon"
                                            End If
                                        ElseIf tipoContingencia = "5" Then
                                            If tipoAtencion = "1" Or tipoAtencion = "2" Then
                                                If tramite = "2" Then
                                                    tipoTramite = "ok"
                                                Else
                                                    tipoTramite = "tramiteIncon"
                                                End If
                                            Else
                                                tipoTramite = "atencionIncon"
                                            End If
                                        ElseIf tipoContingencia = "6" Then
                                            If tipoAtencion = "1" Then
                                                If tramite = "3" Then
                                                    tipoTramite = "ok"
                                                Else
                                                    tipoTramite = "tramiteIncon"
                                                End If
                                            Else
                                                tipoTramite = "atencionIncon"
                                            End If
                                        Else
                                            tipoTramite = "contingenciaIncon"
                                        End If
                                    ElseIf origenEnfermedad = "2" Then
                                        If tipoContingencia = "3" Then
                                            If tipoAtencion = "1" Or tipoAtencion = "2" Then
                                                If tramite = "1" Then
                                                    tipoTramite = "ok"
                                                Else
                                                    tipoTramite = "tramiteIncon"
                                                End If
                                            Else
                                                tipoTramite = "atencionIncon"
                                            End If
                                        ElseIf tipoContingencia = "2" Then
                                            If tipoAtencion = "1" Or tipoAtencion = "2" Then
                                                If tramite = "1" Then
                                                    tipoTramite = "ok"
                                                Else
                                                    tipoTramite = "tramiteIncon"
                                                End If
                                            Else
                                                tipoTramite = "atencionIncon"
                                            End If
                                        Else
                                            tipoTramite = "contingenciaIncon"
                                        End If
                                    Else
                                        tipoTramite = "origenIncon"
                                    End If
                                    If tipoTramite = "origenIncon" Or tipoTramite = "contingenciaIncon" Or tipoTramite = "atencionIncon" Or tipoTramite = "tramiteIncon" Then
                                        If tipoTramite = "origenIncon" Then
                                            reportarAdvertencia("El origen de enfermedad no es coherente con los otros tipos.")
                                        ElseIf tipoTramite = "contingenciaIncon" Then
                                            reportarAdvertencia("El tipo de contingencia no es coherente con los otros tipos.")
                                        ElseIf tipoTramite = "atencionIncon" Then
                                            reportarAdvertencia("El tipo de atención no es coherente con los otros tipos.")
                                        ElseIf tipoTramite = "tramiteIncon" Then
                                            reportarAdvertencia("El trámite no es coherente con los otros tipos.")
                                        End If
                                    ElseIf tipoTramite = "ok" Then
                                        sql = "SELECT DIAGNOSTICO FROM " & database & "..DIAGNOSTICOS" &
                                        " WHERE DIADES = '" & Me.ddlDiagnostico.SelectedValue & "'"
                                        ds = cls.CrearDS(sql)
                                        diagnostico = ds.Tables(0).Rows(0)("DIAGNOSTICO").ToString()
                                        Dim diferenciaDias As Integer = 0
                                        sql = " SELECT TOP 1 FECHA_FIN_INCAPACIDAD FROM " & database & "..RADICACIONES " &
                                            " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text.ToString().Trim() & "' AND " &
                                            " NIT = '" & nitEmpresa & "' AND " &
                                            " DIAGNOSTICO = '" & diagnostico &
                                            "' ORDER BY FECHA_FIN_INCAPACIDAD DESC "
                                        dsDos = cls.CrearDS(sql)
                                        If dsDos.Tables(0).Rows.Count > 0 Then
                                            If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) Then
                                            Else
                                                reportarError("No se logro convertir la fecha inicio: " & Me.txtFecInicia.Text)
                                            End If
                                            If DateTime.TryParse(dsDos.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"), fechaFinProrroga) Then
                                            Else
                                                reportarError("No se logro convertir la fecha final de la prorroga: " & dsDos.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"))
                                            End If
                                            If fechaInicio >= fechaFinProrroga Then
                                                diferenciaDias = (fechaInicio - fechaFinProrroga).Days
                                                If diferenciaDias >= 0 And (diferenciaDias + 1) <= 31 Then
                                                    prorroga = "S"
                                                Else
                                                    prorroga = "N"
                                                End If
                                            Else
                                                prorroga = "N"
                                            End If
                                        Else
                                            prorroga = "N"
                                        End If
                                        sql = "INSERT INTO " & database & "..RADICACIONES (" &
                                              "NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECHA_RECEPCION, FECRECEMP, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, FECCAU, " &
                                              "DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, TRAMITE, PRORGA, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, " &
                                              "TXTNUMINCEPS, TOTAL_DOCUMENTOS_ENTREGADOS, ESTADO_INCAPACIDAD, VALINC, TIPLOT, CAUDEV, FLGREL) VALUES (" &
                                              $"'{Me.txtNumRadicado.Text}', '{nitEmpresa}', '{Me.txtNumIdentificacion.Text}', '{Me.txtFecFF.Text}', '{Me.txtFecRecEmp.Text}', " &
                                              $"'{Me.txtFecInicia.Text}', '{Me.txtFecFinal.Text}', '{Me.txtDiasInc.Text}', '{Me.txtFecCausacion.Text}', '{diagnostico}', " &
                                              $"'{origenEnfermedad}', '{tipoContingencia}', '{tipoAtencion}', '{tramite}', '{prorroga}', '{Me.txtObservacion.Text.ToUpper}', " &
                                              $"'{Me.txtNumIdenMedico.Text}', '{Me.txtNomMedico.Text.ToUpper}', '{Me.txtRMMedico.Text}', '{Me.txtNumTelMedico.Text}', '', " &
                                              $"'{numDocumentos}', '1', '{Me.txtValIncap.Text}', '0', '0', 'S')"
                                        cls.Ejecutar(sql)
                                        RegistrarAccionUsuario("REGISTRO_NUEVO")
                                        RegistrarLog(
                                        $"Se ingresó la incapacidad con el número de radicación {Me.txtNumRadicado.Text} , de la empresa con NIT{ Me.hdfNitSesion.Value.Trim()} , para el trabajador con número de identificación  {Me.txtNumIdentificacion.Text} . Fecha de inicio de la incapacidad: {Me.txtFecInicia.Text} , fecha de fin:  { Me.txtFecFinal.Text} con un diagnostico {diagnostico} para un orgigen enfermedad tipo {origenEnfermedad} ",
                                        "INFO",
                                        If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
                                        "INGRESO MANUAL INCAPACIDAD ",
                                        Me.hdfNumRadicado.Value)
                                        mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                                        sql = " SELECT TOP 1 NUMRAD FROM " & database & "..RADICACIONES " &
                                            " WHERE NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "' AND " &
                                            " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                            " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                            " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "' ORDER BY FECHA_FIN_INCAPACIDAD DESC "
                                        ds = cls.CrearDS(sql)
                                        Me.hdfNumRad.Value = ds.Tables(0).Rows(0)("NUMRAD").ToString()
                                        sql = "INSERT INTO " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS (NO_RADICACION,DOCUMENTO_ANEXO) " &
                                        " VALUES " &
                                        " ('" & Me.hdfNumRad.Value & "', '" & documentos & "')"
                                        cls.Ejecutar(sql)
                                        sql = "INSERT INTO " & database & "..RTAEPS (NUMLOTE,NUMRAD,NUMDIAREC,ULTNUMDIAREC,FECCOB,FECPAG) " &
                                            " VALUES " &
                                            " ('" & Me.hdfNumRad.Value & "', '" & Me.hdfNumRad.Value & "', '0', '0', NULL, NULL)"
                                        cls.Ejecutar(sql)
                                        ocultarProcesamientoOk()
                                        reportarExito("Se registró correctamente")
                                        sql = $"SELECT TOP 1 * FROM {database}..RECURSOS_HUMANOS WHERE " &
                                          $"NIT = '{nitEmpresa}' AND NUMERO_IDENTIFICACION = '{Me.txtNumIdentificacion.Text}' AND (" &
                                          $"FECHA_INICIO = '{Me.txtFecInicia.Text}' OR " &
                                          $"DATEADD(DAY, 1, FECHA_INICIO) = '{Me.txtFecInicia.Text}' OR " &
                                          $"DATEADD(DAY, -1, FECHA_INICIO) = '{Me.txtFecInicia.Text}' OR " &
                                          $"DATEADD(DAY, NUMERO_DIAS, FECHA_INICIO) = '{Me.txtFecInicia.Text}' OR " &
                                          $"FECHA_FIN = '{Me.txtFecFinal.Text}' OR " &
                                          $"DATEADD(DAY, 1, FECHA_FIN) = '{Me.txtFecFinal.Text}' OR " &
                                          $"DATEADD(DAY, -1, FECHA_FIN) = '{Me.txtFecFinal.Text}') " &
                                          "ORDER BY CASE " &
                                          $"WHEN FECHA_INICIO = '{Me.txtFecInicia.Text}' THEN 0 " &
                                          $"WHEN DATEADD(DAY, NUMERO_DIAS, FECHA_INICIO) = '{Me.txtFecInicia.Text}' THEN 1 ELSE 2 END"
                                        Dim dsRH = cls.CrearDS(sql)
                                        If dsRH.Tables(0).Rows.Count > 0 Then
                                            Dim rowRH As DataRow = dsRH.Tables(0).Rows(0)
                                            Dim noRad As String = Me.txtNumRadicado.Text
                                            Dim numRadicacion As String = rowRH("SECUENCIAL_INCAPACIDAD").ToString()
                                            Dim cedula As String = rowRH("NUMERO_IDENTIFICACION").ToString()
                                            Dim valorDouble As Double = Convert.ToDouble(rowRH("VALOR_INCAP"))
                                            Dim nombres As String = rowRH("APELLIDOS_NOMBRES").ToString()
                                            Dim entidad As String = rowRH("NOMBRE_ENTIDAD").ToString()
                                            Dim observaciones As String = rowRH("OBSERVACIONES").ToString()
                                            Dim numIncap As String = rowRH("NUMERO_INCAPACIDAD").ToString()
                                            Dim nombreConcepto As String = rowRH("NOMBRE_CONCEPTO").ToString()
                                            Dim rango As String = rowRH("RANGO").ToString()
                                            Dim ano As String = ""
                                            If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) Then
                                                ano = fechaInicio.Year.ToString()
                                            Else
                                                reportarError("Fecha de inicio inválida: " & Me.txtFecInicia.Text)
                                                Exit Sub
                                            End If
                                            Dim descripcionContingencia As String = ""
                                            If tipoContingencia <> "" Then
                                                Dim dsCont = cls.CrearDS($"SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA = '{tipoContingencia}'")
                                                If dsCont.Tables(0).Rows.Count > 0 Then
                                                    descripcionContingencia = dsCont.Tables(0).Rows(0)("DESCRIPCION_TIPO_CONTINGENCIA").ToString()
                                                End If
                                            End If
                                        End If
                                        Me.btnRegisNuevo.Visible = True
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            ElseIf Request.QueryString.Item("tramite") = "listadoRepetidas" Then
                RegistrarRadicacion()
            ElseIf Request.QueryString.Item("tramite") = "listadoCargaPagosN" Then
                RegistrarRadicacionCargaPagos()
            ElseIf Request.QueryString.Item("tramite") = "listadoCargaPagos" Then
                If Me.hdfNitSesion.Value.Trim() = "" Or Me.hdfNumRadicado.Value = "" Then
                    reportarAdvertencia("La petición debe tener nit y número de radicado.")
                Else
                    registrarLisTotal()
                    Me.btnRegresar.Visible = True
                End If
            ElseIf Request.QueryString.Item("tramite") = "listadoIncapTotales" Then
                If Me.hdfNitSesion.Value.Trim() = "" Or Me.hdfNumRadicado.Value = "" Then
                    reportarAdvertencia("La petición debe tener nit y número de radicado.")
                Else
                    registrarLisTotal()
                End If
            Else
                If Request.QueryString.Item("tramite") = "devuelta" Then
                    If ValidarCampos() Then
                        Dim causalDevolucion As String = ObtenerCausalDevolucion()
                        ActualizarRtaeps(causalDevolucion)
                        RegistrarLogRtaeps(causalDevolucion)
                        ActualizarRadicaciones()
                        RegistrarLogRadicaciones()
                        ActualizarFechaRtaeps()
                        RegistrarAccionUsuario("ESTADO_3")
                        Me.hdfNombreGestion.Value = "PasoEstadoDosATres"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                ElseIf Request.QueryString.Item("tramite") = "tramite" Then
                    ActualizarRadicacion()
                ElseIf Request.QueryString.Item("tramite") = "rechazada" Then
                    If Me.ddlCausalRechazo.SelectedValue = "" Or Me.txtOservacionesDos.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else

                        Dim rechazo As String = ObtenerCodigoRechazo()
                        sql = " UPDATE " & database & "..RTAEPS SET " &
        " CAUDEV = '" & rechazo & "', " &
        " OBSERV = '" & Me.txtOservacionesDos.Text.Trim().Replace("'", "''") & "' " &
        " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        Dim filasRtaeps As Integer = cls.Ejecutar(sql)

                        RegistrarLog($"listadoRechazadas - UPDATE RTAEPS NUMRAD={Me.hdfNumRad.Value.Trim()}, CODREC={rechazo}, filas={filasRtaeps}",
             "INFO", "SISTEMA", "RECHAZADA", Me.hdfNumRadicado.Value)

                        If filasRtaeps = 0 Then
                            reportarAdvertencia("No se actualizó RTAEPS: el NUMRAD no coincide.")
                            Exit Sub
                        End If

                        RegistrarLog(
    $"la incapacidad con el número de radicación {Me.txtNumRadicado.Text} , de la empresa con NIT{Me.hdfNitSesion.Value.Trim()}, para el trabajador con número de identificación {Me.txtNumIdentificacion.Text} fue rechazada con la causal {rechazo} con la observacion{Me.txtOservacionesDos.Text.Trim()}",
    "INFO",
    If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
    "RECHAZADA",
    Me.hdfNumRadicado.Value)

                        sql = " UPDATE " & database & "..RADICACIONES SET " &
        " ESTADO_INCAPACIDAD = '4'" &
        " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
        " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
        " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
        " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
        " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
        " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                        Dim filasRad As Integer = cls.Ejecutar(sql)

                        RegistrarLog($"listadoRechazadas - UPDATE RADICACIONES NUMRAD={Me.hdfNumRad.Value.Trim()}, filas={filasRad}",
             "INFO", "SISTEMA", "RECHAZADA", Me.hdfNumRadicado.Value)

                        If filasRad = 0 Then
                            reportarAdvertencia("No se actualizó RADICACIONES a estado 4.")
                            Exit Sub
                        End If

                        RegistrarAccionUsuario("ESTADO_4")
                        RegistrarLog(
    $"Se realizó el cambio de estado a '4' para la incapacidad con el número de radicación {Me.txtNumRadicado.Text} , de la empresa con NIT{Me.hdfNitSesion.Value.Trim()} , para el trabajador con número de identificación {Me.txtNumIdentificacion.Text} se  ",
    "INFO",
    If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "RadicacionManual"),
    "RECHAZADA",
    Me.hdfNumRadicado.Value)

                        mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                        Me.hdfNombreGestion.Value = "PasoEstadoDosACuatro"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")

                        Me.btnRegresar.Visible = True

                    End If
                ElseIf Request.QueryString.Item("tramite") = "autorizaPago" Then
                    If Me.txtNumDiasRec.Text.Trim() = "" Or Me.txtValorAprobado.Text.Trim() = "" Or Me.txtNumAutPago.Text.Trim() = "" Or Me.txtFechaCobro.Text.Trim() = "" Or Me.txtObservacionesTres.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        Dim diasInc As Integer = 0
                        Dim numDiasRec As Integer = 0
                        Dim resulValidDiasRec As String = ""
                        Dim Radicado As String = Session("numRadicado")
                        If Me.txtDiasInc.Text = "" Or Me.txtNumDiasRec.Text = "" Then
                        Else
                            If Integer.TryParse(Me.txtDiasInc.Text, diasInc) AndAlso Integer.TryParse(Me.txtNumDiasRec.Text, numDiasRec) Then
                                If numDiasRec <= diasInc Then
                                    Me.lblAdvertencia.Text = ""
                                    Me.lblAdvertencia.Visible = False
                                    Me.imgAdvertencia.Visible = False
                                    resulValidDiasRec = "Ok"
                                Else
                                    reportarAdvertencia("El número de días reconocidos debe ser igual o menor a los días de la incapacidad.")
                                End If
                            Else
                                reportarError("No se logro convertir el número de días y número de días reconocidos.")
                            End If
                        End If
                        If resulValidDiasRec = "Ok" Then
                            sql = " UPDATE " & database & "..RTAEPS SET " &
                                " NUMDIAREC = '" & Me.txtNumDiasRec.Text & "', " &
                                " ULTNUMDIAREC = '" & Me.txtNumDiasRec.Text & "', " &
                                " VALAPR = '" & Me.txtValorAprobado.Text & "', " &
                                " ULTVALAPR = '" & Me.txtValorAprobado.Text & "', " &
                                " NUMAUTPAG = '" & Me.txtNumAutPago.Text.ToUpper() & "', " &
                                " FECCOB = '" & Me.txtFechaCobro.Text & "', " &
                                " OBSERV = '" & Me.txtObservacionesTres.Text.Trim() & "' " &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                            cls.Ejecutar(sql)
                            RegistrarLog(
                                    $"Se realizó autoriza para pago la incapacidad con el número de radicación {Me.txtNumRadicado.Text} con  {Me.txtNumDiasRec.Text} dias autorizados por un valor de {Me.txtValorAprobado.Text} con una fecha de cobro { Me.txtFechaCobro.Text} con las observaciones {Me.txtObservacionesTres.Text} ",
                                    "INFO",
                                    If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
                                    "AUTORIZADO PAGO MANUAL",
                                    Me.hdfNumRadicado.Value)
                            sql = "SELECT VALINC FROM " & database & "..RADICACIONES " &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                                " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                            ds = cls.CrearDS(sql)
                            Dim valorEsperado As Integer = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim())
                            Dim valorReconocidoEps As Integer = Integer.Parse(Me.txtValorAprobado.Text.Trim())
                            Dim variacionCincoPorc As Integer = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim()) * 0.05
                            If valorReconocidoEps >= (valorEsperado - variacionCincoPorc) Then
                                sql = " UPDATE " & database & "..RADICACIONES SET " &
                                    " ESTADO_INCAPACIDAD = '5'" &
                                    " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                    " NO_RADICACION = '" & Me.txtNumRadicado.Text & "' AND " &
                                    " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                    " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                    " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                    " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                                cls.Ejecutar(sql)
                                RegistrarAccionUsuario("ESTADO_5")
                                RegistrarLog(
                                    $"Se realizó el cambio de estado a '5' para la incapacidad con el número de radicación {Me.txtNumRadicado.Text} , de la empresa con NIT{ Me.hdfNitSesion.Value.Trim()} , para el trabajador con número de identificación  {Me.txtNumIdentificacion.Text}   ",
                                    "INFO",
                                    If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
                                    "AUTORIZADO PAGO ",
                                   Me.hdfNumRadicado.Value)
                                mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                                Me.hdfNombreGestion.Value = "PasoEstadoDosACinco"
                                ocultarProcesamientoOk()
                                reportarExito("Se actualizó correctamente")
                                Me.btnRegresar.Visible = True
                            ElseIf valorReconocidoEps < (valorEsperado - variacionCincoPorc) Then
                                sql = "UPDATE " & database & "..RADICACIONES SET " &
                                    " ESTADO_INCAPACIDAD = '10'" &
                                    " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                    " NO_RADICACION = '" & Me.txtNumRadicado.Text & "' AND " &
                                    " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                    " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                    " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                    " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                                cls.Ejecutar(sql)
                                RegistrarAccionUsuario("ESTADO_10")
                                RegistrarLog(
                                    $"Se realizó el cambio de estado a '10' para la incapacidad con el número de radicación {Me.txtNumRadicado.Text} , de la empresa con NIT{ Me.hdfNitSesion.Value.Trim()} , para el trabajador con número de identificación  {Me.txtNumIdentificacion.Text}  ",
                                    "INFO",
                                    If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "RadicacionManual"),
                                    "AUTORIZADO PAGO PARCIAL",
                                    Me.hdfNumRadicado.Value)
                                mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                                Me.hdfNombreGestion.Value = "PasoEstadoDosADiez"
                                ocultarProcesamientoOk()
                                reportarExito("Se actualizó correctamente")
                                Me.btnRegresar.Visible = True
                            End If
                        Else
                        End If
                    End If
                ElseIf Request.QueryString.Item("tramite") = "autorizaSinPago" Then
                    If Me.txtObservacionesTres.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        sql = " UPDATE " & database & "..RTAEPS SET " &
                                " NUMDIAREC = '0', " &
                                " ULTNUMDIAREC = '0', " &
                                " VALAPR = '0', " &
                                " ULTVALAPR = '0', " &
                                " NUMAUTPAG = '0', " &
                                " FECCOB = '" & Date.Now.ToString("yyyy-MM-dd") & "', " &
                                " OBSERV = '" & Me.txtObservacionesTres.Text.Trim() & "' " &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value & "'"
                        cls.Ejecutar(sql)
                        RegistrarLog(
                                   $"Se realizó el cambio para la incapacidad con número de radicación {Me.txtNumRadicado.Text}, correspondiente a la empresa con NIT {Me.hdfNitSesion.Value.Trim()}, para el trabajador con número de identificación {Me.txtNumIdentificacion.Text}. Las observaciones fueron registradas de la siguiente manera: {Me.txtObservacionesTres.Text.Trim()}.",
                                    "INFO",
                                    If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
                                    "AUTORIZADO SIN PAGO",
                                    Me.hdfNumRadicado.Value)
                        sql = " UPDATE " & database & "..RADICACIONES SET " &
                                " ESTADO_INCAPACIDAD = '9'" &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                                " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                        cls.Ejecutar(sql)
                        RegistrarAccionUsuario("ESTADO_9")
                        RegistrarLog(
                                    $"Se realizó el cambio de estado a '9' para la incapacidad con el número de radicación {Me.txtNumRadicado.Text} , de la empresa con NIT{ Me.hdfNitSesion.Value.Trim()} , para el trabajador con número de identificación  {Me.txtNumIdentificacion.Text}  ",
                                    "INFO",
                                    If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "OPERACIONES"),
                                    "AUTORIZADO SIN PAGO",
                                    Me.hdfNumRadicado.Value)
                        mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                        Me.hdfNombreGestion.Value = "PasoEstadoDosANueve"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                ElseIf Request.QueryString.Item("tramite") = "listadoPagos" Then
                    If Me.txtNumComproPago.Text.Trim() = "" Or Me.txtFechaPagoLis.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        Dim fechaCobro As DateTime
                        Dim fechaPago As DateTime
                        Dim formatos() As String = {"dd/MM/yyyy", "yyyy-MM-dd"}
                        If Not DateTime.TryParseExact(Me.txtFechaCobro.Text.Trim(),
                                      formatos,
                                      Globalization.CultureInfo.InvariantCulture,
                                      Globalization.DateTimeStyles.None,
                                      fechaCobro) Then
                            reportarError("Formato inválido en Fecha Cobro: " & Me.txtFechaCobro.Text)
                            Exit Sub
                        End If
                        If Not DateTime.TryParseExact(Me.txtFechaPagoLis.Text.Trim(),
                                      formatos,
                                      Globalization.CultureInfo.InvariantCulture,
                                      Globalization.DateTimeStyles.None,
                                      fechaPago) Then
                            reportarError("Formato inválido en Fecha Pago: " & Me.txtFechaPagoLis.Text)
                            Exit Sub
                        End If
                        Dim estadoIncapAct As String
                        Dim valorEsperado As Integer
                        sql = " SELECT ESTADO_INCAPACIDAD, VALINC FROM " & database & "..RADICACIONES " &
                              " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        ds = cls.CrearDS(sql)
                        estadoIncapAct = ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString()
                        valorEsperado = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString())
                        sql = "INSERT INTO " & database & "..HISPAGOS " &
                              "(NUMLOTE,NUMRAD,NUMDIAREC,VALAPR,NUMAUTPAG,FECCOB,OBSERV,NUMCOMPAG,FECPAG) VALUES (" &
                              "'" & Me.hdfNumRad.Value.Trim() & "', " &
                              "'" & Me.hdfNumRad.Value.Trim() & "', " &
                              "'" & Me.txtNumDiasRec.Text & "', " &
                              "'" & Me.txtValorAprobado.Text.Replace(",", ".") & "', " &
                              "'" & Me.txtNumAutPago.Text & "', " &
                              "'" & fechaCobro.ToString("yyyy-MM-dd") & "', " &
                              "'" & Me.txtObservacionesTres.Text & "', " &
                              "'" & Me.txtNumComproPago.Text & "', " &
                              "'" & fechaPago.ToString("yyyy-MM-dd") & "')"
                        cls.Ejecutar(sql)
                        Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                          "VALUES ('Se insertó un nuevo registro un nuevo pago para el numero de radicacion: " & Me.hdfNumRadicado.Value.Trim() &
                          ", para la cantidad de dias: " & Me.txtNumDiasRec.Text &
                          ", con un valor de: " & Me.txtValorAprobado.Text &
                          ", con el numero de autorizacion pago: " & Me.txtNumAutPago.Text &
                          ", su fecha de cobro: " & Me.txtFechaCobro.Text &
                          ", con numero de comprobante: " & Me.txtNumComproPago.Text &
                          ",fecha de pago: " & Me.txtFechaPagoLis.Text &
                          "y Entidad que paga: " & Me.txtObservacionesTres.Text &
                          "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'PAGOS MANUEALES', '" & Me.hdfNumRadicado.Value & "')"
                        cls.Ejecutar(logSql)
                        Dim sqlValinc As String = "SELECT VALINC FROM " & database & "..RADICACIONES WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        Dim valinc As Double = Convert.ToDouble(cls.EjecutarScalar(sqlValinc))
                        Dim sqlPagos As String = "SELECT COALESCE(SUM(VALAPR), 0) FROM " & database & "..HISPAGOS WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        Dim valapr As Double = Convert.ToDouble(cls.EjecutarScalar(sqlPagos))
                        Dim sqldIAS As String = "SELECT COALESCE(SUM(NUMDIAREC), 0) FROM " & database & "..HISPAGOS WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        Dim numdiarec As Double = Convert.ToDouble(cls.EjecutarScalar(sqldIAS))
                        Dim variacionCincoPorcT As Double = valinc * 0.05
                        Dim nuevoEstado As String = If(valapr >= (valinc - variacionCincoPorcT), "7", "11")
                        Dim descripcionEstado As String = If(nuevoEstado = "7", "PAGADA", "CXC PAGO PARCIAL")
                        sql = "UPDATE " & database & "..RADICACIONES SET ESTADO_INCAPACIDAD = '" & nuevoEstado & "' WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)
                        If nuevoEstado = "7" Then
                            RegistrarAccionUsuario("ESTADO_7")
                        Else
                            RegistrarAccionUsuario("ESTADO_11")
                        End If
                        Dim logMessagess As String = "El nuevo estado es : " & nuevoEstado & " para la incapacidad con numero de radicacion " & Me.hdfNumRadicado.Value
                        Dim logSqlss As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                          "VALUES ('" & logMessagess.Replace("'", "''") & "',(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'PAGOS MANUALES', " & Me.hdfNumRadicado.Value & ")"
                        cls.Ejecutar(logSqlss)
                        sql = "UPDATE " & database & "..RTAEPS SET " &
                              "VALAPR = '" & valapr.ToString().Replace(",", ".") & "', " &
                              "NUMDIAREC = '" & numdiarec & "', " &
                              "NUMCOMPAG = '" & Me.txtNumComproPago.Text.Trim() & "', " &
                              "FECPAG = '" & fechaPago.ToString("yyyy-MM-dd") & "' " &
                              "WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)
                        Dim logSqls As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                          "VALUES ('Se actualizó pago total para la incapacidad con numero de radicacion : " & Me.hdfNumRadicado.Value &
                          ", por un valor total de pago de : " & valapr.ToString().Replace(",", ".") &
                          ", para un total de  " & Me.txtFechaPagoLis.Text &
                          " dias pagados totales y con una fehca de pago  de  " & fechaPago.ToString("yyyy-MM-dd") &
                          " y con el comprobante de pago  " & Me.txtNumComproPago.Text.Trim() &
                          "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarRTAEPS', '" & Me.hdfNumRadicado.Value & "')"
                        cls.Ejecutar(logSqls)
                        mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                        Dim sqlRtaeps As String = "SELECT NUMDIAREC, VALAPR, NUMCOMPAG, FECPAG " &
                          "FROM " & database & "..RTAEPS " &
                          "WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        Dim dsRtaeps As DataSet = cls.CrearDS(sqlRtaeps)
                        If dsRtaeps.Tables(0).Rows.Count > 0 Then
                            Dim diasReconocidos As String = dsRtaeps.Tables(0).Rows(0)("NUMDIAREC").ToString()
                            Dim valorAprobado As Double = Convert.ToDouble(dsRtaeps.Tables(0).Rows(0)("VALAPR"))
                            Dim rcHusi As String = dsRtaeps.Tables(0).Rows(0)("NUMCOMPAG").ToString()
                            Dim fecPagContab As String = dsRtaeps.Tables(0).Rows(0)("FECPAG").ToString()
                        End If
                        sql = "SELECT * FROM " & database & "..HISPAGOS WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        ds = cls.CrearDS(sql)
                        If ds.Tables(0).Rows.Count = 0 Then
                            reportarAdvertenciaDos("No existe ningún pago en la incapacidad: " & Me.hdfNumRadicado.Value)
                        End If
                        grdConfi.DataSource = ds
                        grdConfi.DataBind()
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                ElseIf Request.QueryString.Item("tramite") = "listadoReenviadas" Then
                    If Me.ddlCausalDevol.SelectedValue = "" Or Me.txtObservacionesUno.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        Dim causalDevolucíon As String = ObtenerCausalDevolucion()
                        sql = " UPDATE " & database & "..RTAEPS SET " &
                                " CAUDEV = '" & causalDevolucíon & "', " &
                                " OBSERV = '" & Me.txtObservacionesUno.Text.Trim().Replace("'", "''") & "' " &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)
                        Dim logSql1 As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                            "VALUES ('Se actualizó la causal de devolucion para el numero de radicacdo  " & Me.hdfNumRadicado.Value.Trim() &
                            "con la observacion:  " & Me.txtObservacionesUno.Text &
                            "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'DEVOLUCIONES', '" & Me.hdfNumRadicado.Value.Trim() & "')"
                        cls.Ejecutar(logSql1)
                        sql = " UPDATE " & database & "..RADICACIONES SET " &
                                " ESTADO_INCAPACIDAD = '3'" &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                                " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                        cls.Ejecutar(sql)
                        Dim logSql2 As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                        "VALUES ('Se cambio el estado de la incapacidad a 3 para la incapacidad con numero de radicacion web: " & Me.hdfNumRadicado.Value.Trim() &
                        " de la persona con numero de identificacion " & Me.txtNumIdentificacion.Text &
                        " perteneciente a la empresa con nit " & Me.hdfNitSesion.Value.Trim() &
                        "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), " &
                        "'INFO', '" & Session("usuario") & "', 'ActualizarEstadoIncapacidad', '" &
                        Me.hdfNumRadicado.Value.Trim() & "')"
                        cls.Ejecutar(logSql2)
                        Me.hdfNombreGestion.Value = "ActualizadoEstadoTres"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True

                    End If
                ElseIf Request.QueryString.Item("tramite") = "listadoAutorizadasSinPago" Then
                    If Me.txtObservacionesTres.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        sql = " UPDATE " & database & "..RTAEPS Set " &
                                " OBSERV = '" & Me.txtObservacionesTres.Text.ToString().ToUpper().Trim() & "' " &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)
                        Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                           "VALUES ('Se actualizó la incapacidad con numero de radicacion " & Me.hdfNumRadicado.Value.Trim() &
                           "la nueva observacion es  " & Me.txtObservacionesTres.Text.ToString().ToUpper().Trim() & "' " &
                           "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'AUTORIZA SIN PAGO', '" & Me.hdfNumRadicado.Value.Trim() & "')"
                        cls.Ejecutar(logSql)
                        Me.hdfNombreGestion.Value = "ActualizadoEstadoNueve"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                ElseIf Me.txtNumRadicado.Text = "" Or Me.ddlDiagnostico.SelectedValue = "" Or Me.txtNumIdentificacion.Text = "" Or Me.txtFecFF.Text = "" Or Me.ddlOriEnfermedad.SelectedValue = "" Or Me.txtNumIncEps.Text = "" Or Me.txtFecRecEmp.Text = "" Or Me.ddlTipoContin.SelectedValue = "" Or Me.txtFecInicia.Text = "" Or Me.ddlTipoAte.SelectedValue = "" Or Me.txtFecFinal.Text = "" Or Me.ddlTramite.SelectedValue = "" Or Me.txtValIncap.Text = "" Or Me.ddlProrroga.SelectedValue = "" Or Me.txtFecCausacion.Text = "" Or Me.checkIncapacidad.Checked = "False" And Me.checkHisClinica.Checked = "False" And Me.checkFotocCedula.Checked = "False" And Me.checkCerRecNacido.Checked = "False" And Me.checkRegCivNacido.Checked = "False" And Me.checkOtros.Checked = "False" Or Me.txtFecRadEps.Text = "" Then
                    reportarAdvertencia("Todos los campos deben estar completos.")
                Else
                    Dim checks As Dictionary(Of CheckBox, String) = New Dictionary(Of CheckBox, String) From {
                            {Me.checkIncapacidad, "1"},
                            {Me.checkHisClinica, "2"},
                            {Me.checkFotocCedula, "3"},
                            {Me.checkCerRecNacido, "4"},
                            {Me.checkRegCivNacido, "5"},
                            {Me.checkOtros, "7"}
                        }
                    For Each kvp As KeyValuePair(Of CheckBox, String) In checks
                        If kvp.Key.Checked Then
                            finalDocumentos.Add(kvp.Value)
                            numDocumentos += 1
                        End If
                    Next
                    documentos = String.Join(",", finalDocumentos)
                    sql = "SELECT NIT_EMPRESA, APELLIDOS_NOMBRES FROM " & database & "..EMPLEADO" &
                            " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "'"
                    ds = cls.CrearDS(sql)
                    nitEmpresa = ds.Tables(0).Rows(0)("NIT_EMPRESA").ToString()
                    nombre = ds.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
                    sql = "SELECT ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES " &
                            " WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '" & Me.ddlOriEnfermedad.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    origenEnfermedad = ds.Tables(0).Rows(0)("ORIGEN_ENFERMEDAD").ToString()
                    sql = "SELECT TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS " &
                            " WHERE DESCRIPCION_TIPO_CONTINGENCIA = '" & Me.ddlTipoContin.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    tipoContingencia = ds.Tables(0).Rows(0)("TIPO_CONTINGENCIA").ToString()
                    sql = "SELECT TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION" &
                            " WHERE DESCRIPCION_TIPO_ATENCION = '" & Me.ddlTipoAte.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    tipoAtencion = ds.Tables(0).Rows(0)("TIPO_ATENCION").ToString()
                    sql = "SELECT TRAMITE FROM " & database & "..TRAMITES" &
                            " WHERE DESCRIPCION_TRAMITE = '" & Me.ddlTramite.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    tramite = ds.Tables(0).Rows(0)("TRAMITE").ToString()
                    If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) AndAlso DateTime.TryParse(Me.txtFecFinal.Text, fechaFinal) Then
                        Dim diferencia As TimeSpan = fechaFinal - fechaInicio
                        Dim diferenciaEnDias As Integer = diferencia.Days + 1
                        diasIncapacidad = diferenciaEnDias.ToString()
                    Else
                        reportarError("No se lograron convertir las fechas")
                    End If
                    sql = "SELECT DIAGNOSTICO FROM " & database & "..DIAGNOSTICOS" &
                            " WHERE DIADES = '" & Me.ddlDiagnostico.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    diagnostico = ds.Tables(0).Rows(0)("DIAGNOSTICO").ToString()
                    estadoIncapacidad = Me.hdfEstadoIncapacidad.Value
                    fecRadEps = Me.txtFecRadEps.Text
                    numRadEps = Me.txtNumIncEps.Text
                    If estadoIncapacidad = "1" Then
                        If Not String.IsNullOrEmpty(Me.txtNumIncEps.Text) And Not String.IsNullOrEmpty(Me.txtFecRadEps.Text) Then
                            estadoIncapacidad = "2"
                            fecRadEps = Me.txtFecRadEps.Text
                            numRadEps = Me.txtNumIncEps.Text
                            sql = "UPDATE " & database & "..RADICACIONES SET " &
                                " FECHA_RECEPCION = '" & Me.txtFecFF.Text & "'," &
                                " FECRECEMP = '" & Me.txtFecRecEmp.Text & "'," &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "'," &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'," &
                                " DIAS_INCAPACIDAD = '" & diasIncapacidad & "'," &
                                " FECCAU = '" & Me.txtFecCausacion.Text & " '," &
                                " DIAGNOSTICO = '" & diagnostico & "'," &
                                " ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'," &
                                " TIPO_CONTINGENCIA = '" & tipoContingencia & "'," &
                                " TIPO_ATENCION = '" & tipoAtencion & "'," &
                                " TRAMITE = '" & tramite & "'," &
                                " PRORGA = '" & Me.ddlProrroga.SelectedValue & "'," &
                                " OBSERV = '" & Me.txtObservacion.Text.ToUpper & "'," &
                                " TXTMEDNUMIDE = '" & Me.txtNumIdenMedico.Text & "'," &
                                " TXTMEDNOM = '" & Me.txtNomMedico.Text.ToUpper & "'," &
                                " TXTMEDRM = '" & Me.txtRMMedico.Text & "'," &
                                " TXTMEDTELCTO = '" & Me.txtNumTelMedico.Text & "'," &
                                " TXTNUMINCEPS = '" & Me.txtNumIncEps.Text.ToUpper & "'," &
                                " TOTAL_DOCUMENTOS_ENTREGADOS = '" & numDocumentos.ToString() & "'," &
                                " ESTADO_INCAPACIDAD = '" & estadoIncapacidad & "'," &
                                " VALINC = '" & Me.txtValIncap.Text & "'," &
                                " FECINCEPS = '" & CDate(fecRadEps.ToString()).ToString("yyyy-MM-dd") & "'" &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.ToString().Trim() & "' AND " &
                                " NO_RADICACION = '" & Me.hdfNumRadicado.Value.ToString().Trim() & "'"
                            cls.Ejecutar(sql)
                            Dim logSql1 As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                            "VALUES ('Se actualizo  la incapacidad  con el numero de radicacion : " & Me.hdfNumRadicado.Value.Trim() &
                            "los nuevo datos son  FECHA_RECEPCION: " & Me.txtFecFF.Text & ", FECRECEMP: " & Me.txtFecRecEmp.Text & ", FECHA_INICIO_INCAPACIDAD: " & Me.txtFecInicia.Text & ", FECHA_FIN_INCAPACIDAD: " & Me.txtFecFinal.Text &
                            ", DIAS_INCAPACIDAD: " & diasIncapacidad & ", FECCAU: " & Me.txtFecCausacion.Text & ", DIAGNOSTICO: " & diagnostico & ", ORIGEN_ENFERMEDAD: " & origenEnfermedad & ", TIPO_CONTINGENCIA: " & tipoContingencia & ", TIPO_ATENCION: " & tipoAtencion & ", TRAMITE: " & tramite & ", PRORGA: " & Me.ddlProrroga.SelectedValue & ", OBSERV: " & Me.txtObservacion.Text.ToUpper & ", TXTNUMINCEPS: " & Me.txtNumIncEps.Text.ToUpper &
                            "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ACTUALIZACION', '" & Me.hdfNumRadicado.Value.Trim() & "')"
                            cls.Ejecutar(logSql1)

                            sql = "UPDATE " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS SET " &
                            " DOCUMENTO_ANEXO = '" & documentos & "'" &
                            " WHERE NO_RADICACION = '" & Me.hdfNumRad.Value.Trim() & "'"
                            cls.Ejecutar(sql)
                            Dim logSql2 As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                            "VALUES ('Actualización en RADICACIONES_DOCUMENTOS_ANEXOS - NO_RADICACION: " & Me.hdfNumRad.Value.Trim() &
                            "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarDocumentosAnexos', '" & Me.hdfNumRad.Value.Trim() & "')"
                            cls.Ejecutar(logSql2)
                            mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                            Me.hdfNombreGestion.Value = "PasoEstadoUnoADos"
                            ocultarProcesamientoOk()
                            reportarExito("Se actualizó correctamente")
                            Me.btnRegresar.Visible = True
                        Else
                            reportarError("No se logro pasar al estado 2 debido al número de radicación de la eps y fecha de radición.")
                        End If
                    End If
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Function ObtenerCodigoRechazo() As String
        Dim valor As String = Me.ddlCausalRechazo.SelectedValue.Trim()


        If valor <> "" AndAlso valor.All(AddressOf Char.IsDigit) Then
            Return valor
        End If

        Dim idx As Integer = valor.IndexOf(" - ")
        If idx > 0 Then
            Dim codigo As String = valor.Substring(0, idx).Trim()
            If codigo <> "" AndAlso codigo.All(AddressOf Char.IsDigit) Then
                Return codigo
            End If
        End If

        Dim ps As New List(Of SqlParameter) From {New SqlParameter("@desrec", valor)}
        Dim d As DataSet = cls.CrearDSParametros(
        "SELECT CODREC FROM " & database & "..TIPOSREC WHERE DESREC = @desrec", ps)

        If d Is Nothing OrElse d.Tables.Count = 0 OrElse d.Tables(0).Rows.Count = 0 Then
            Throw New Exception("No se encontró la causal de rechazo para el valor: " & valor)
        End If
        Return d.Tables(0).Rows(0)("CODREC").ToString()
    End Function
    Private Sub ActualizarRadicacion()
        Dim sql As String = ""
        Dim observaciones As String = Me.txtObservacion.Text.Replace("'", "''").Trim()
        Dim tieneFecha As Boolean = Not String.IsNullOrWhiteSpace(Me.txtFecRadEps.Text)
        Dim tieneNumero As Boolean = Not String.IsNullOrWhiteSpace(Me.txtNumIncEps.Text)
        If tieneFecha Xor tieneNumero Then
            reportarError("Falta completar datos de radicación: debe ingresar tanto la fecha como el número de radicación EPS.")
            Return
        End If
        If String.IsNullOrWhiteSpace(Me.txtFecRadEps.Text) AndAlso String.IsNullOrWhiteSpace(Me.txtNumIncEps.Text) Then
            sql = "UPDATE " & database & "..RADICACIONES SET " &
                      "OBSERV = '" & observaciones & "' " &
                      "WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                      "NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                      "NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                      "NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                      "FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                      "FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
            reportarError("Fecha radicacion y numero de radicacion vacio")
            reportarExito("Se actualizó correctamente las observaciones")
            InsertarLog("Se actualizó la incapacidad con numero de  radicado: " & Me.hdfNumRadicado.Value &
                ", con los siguientes datos : " & Me.hdfNumRad.Value.Trim() &
                " las nuevas observaciones: " & observaciones)
        Else
            sql = "UPDATE " & database & "..RADICACIONES SET " &
                      "FECINCEPS = '" & Me.txtFecRadEps.Text & "', " &
                      "TXTNUMINCEPS = '" & Me.txtNumIncEps.Text.ToUpper & "', " &
                      "OBSERV = '" & observaciones & "', " &
                      "ESTADO_INCAPACIDAD = '2' " &
                      "WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                      "NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                      "NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                      "NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                      "FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                      "FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
            RegistrarAccionUsuario("ACTUALIZACION")
            reportarExito("Se radicado la incapacidad de forma correcta nuevo estado es 2")
            InsertarLog("Se actualizó la incapacidad con numero de  radicado: " & Me.hdfNumRadicado.Value &
                ", con los siguientes datos fecha radicacion eps : " & Me.txtFecRadEps.Text.Trim() & ", numero radicacion eps : " & Me.txtNumIncEps.Text.ToUpper.Trim() & "con las siguientes observaciones: " & observaciones &
                " el nuevo estado es 2")
        End If
        Dim filasAfectadas As Integer = cls.Ejecutar(sql)
        If filasAfectadas > 0 Then
            ocultarProcesamientoOk()
        Else
            reportarError("No se encontró el registro para actualizar")
        End If
    End Sub
    Private Sub InsertarLog(logMessage As String)
        Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                           "('" & logMessage & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" &
                           Session("usuario") & "', 'RADICACION', '" & Me.hdfNumRadicado.Value & "')"
        cls.Ejecutar(logSql)
    End Sub
    Private Sub ActualizarRtaeps(causalDevolucion As String)
        Dim sql As String = "UPDATE " & database & "..RTAEPS SET " &
                        " CAUDEV = '" & causalDevolucion & "', " &
                        " OBSERV = '" & Me.txtObservacionesUno.Text.Trim() & "' " &
                        " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
        cls.Ejecutar(sql)
    End Sub
    Private Sub RegistrarLogRtaeps(causalDevolucion As String)
        Dim logSqlUpdateRTAEPS As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                          "('Se actualizó la causal de devolucion  para el numero de radicacion: " & Me.hdfNumRadicado.Value.Trim() & " la nueva causal es " & causalDevolucion & " con las observaciones: " & Me.txtObservacionesUno.Text.Trim() & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" &
                          Session("usuario") & "', 'DEVOLUCION', '" & Me.hdfNumRadicado.Value & "')"
        cls.Ejecutar(logSqlUpdateRTAEPS)
    End Sub
    Private Sub ActualizarRadicaciones()
        Dim sql As String = "UPDATE " & database & "..RADICACIONES SET " &
                        " ESTADO_INCAPACIDAD = '3' " &
                        " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                        " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                        " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                        " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                        " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                        " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
        cls.Ejecutar(sql)
    End Sub
    Private Sub RegistrarLogRadicaciones()
        Dim logSqlUpdateRADICACIONES As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                  "('Se actualizo la incapacidad   para el numero de radicacion: " & Me.hdfNumRadicado.Value.Trim() & " el nuevo estado es 3 " & " para la persona con numero de identificacion: " & Me.txtNumIdentificacion.Text & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" &
                  Session("usuario") & "', 'DEVOLUCION', '" & Me.hdfNumRadicado.Value & "')"
        cls.Ejecutar(logSqlUpdateRADICACIONES)
    End Sub
    Private Sub ActualizarFechaRtaeps()
        mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
    End Sub
    Private Function ValidarCampos() As Boolean
        If Me.ddlCausalDevol.SelectedValue = "" Or Me.txtObservacionesUno.Text.Trim() = "" Then
            reportarAdvertencia("Todos los campos deben estar completos.")
            Return False
        End If
        Return True
    End Function

    Private Function ObtenerCausalDevolucion() As String
        Dim valor As String = Me.ddlCausalDevol.SelectedValue.Trim()

        If valor <> "" AndAlso valor.All(AddressOf Char.IsDigit) Then
            Return valor
        End If

        Dim idx As Integer = valor.IndexOf(" - ")
        If idx > 0 Then
            Dim codigo As String = valor.Substring(0, idx).Trim()
            If codigo <> "" AndAlso codigo.All(AddressOf Char.IsDigit) Then
                Return codigo
            End If
        End If

        Dim ps As New List(Of SqlParameter) From {New SqlParameter("@desdev", valor)}
        Dim ds As DataSet = cls.CrearDSParametros(
        "SELECT CODDEV FROM " & database & "..TIPOSDEV WHERE DESDEV = @desdev", ps)
        If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
            Throw New Exception("No se encontró la causal de devolución seleccionada: " & valor)
        End If
        Return ds.Tables(0).Rows(0)("CODDEV").ToString()
    End Function
    Private Sub cargarDatosEmpleado(numeroIdentif As String)
        Try
            Dim nombre As String
            Dim eps As String
            Dim afp As String
            Dim arl As String
            sql = "SELECT NIT_EMPRESA, APELLIDOS_NOMBRES, CODEPS, CODAFP, CODARL FROM " & database & "..EMPLEADO" &
              " WHERE NUMERO_IDENTIFICACION = '" & numeroIdentif & "' AND NIT_EMPRESA = '" & Me.txtNit.Text & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                nombre = ds.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
                Me.txtNombre.Text = nombre
                eps = ds.Tables(0).Rows(0)("CODEPS").ToString()
                afp = ds.Tables(0).Rows(0)("CODAFP").ToString()
                arl = ds.Tables(0).Rows(0)("CODARL").ToString()
                sql = "SELECT upper(NOMBRE_EPS) as NOMBRE_EPS FROM " & database & "..EPSS WHERE EPS ='" & eps & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count > 0 Then
                    Me.txtEps.Text = ds.Tables(0).Rows(0)("NOMBRE_EPS").ToString()
                End If
                sql = "SELECT upper(NOMBRE_AFP) as NOMBRE_AFP FROM " & database & "..AFPS WHERE AFP ='" & afp & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count > 0 Then
                    Me.txtAfp.Text = ds.Tables(0).Rows(0)("NOMBRE_AFP").ToString()
                End If
                sql = "SELECT upper(NOMBRE_ARL) NOMBRE_ARL FROM " & database & "..ARLS WHERE ARL ='" & arl & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count > 0 Then
                    Me.txtArl.Text = ds.Tables(0).Rows(0)("NOMBRE_ARL").ToString()
                End If
            Else
                reportarAdvertencia("Empleado no encontrado para el NIT " & Me.txtNit.Text)
                Session("cc") = numeroIdentif
                Session("noRadic") = Me.txtNumRadicado.Text
                Session("nitSel") = Me.txtNit.Text
                Session("nombre") = Me.txtNombre.Text
                Session("fecFF") = Me.txtFecFF.Text
                Session("fecRecEmp") = Me.txtFecRecEmp.Text
                Session("fecInicia") = Me.txtFecInicia.Text
                Session("fecFinal") = Me.txtFecFinal.Text
                Session("diasInc") = Me.txtDiasInc.Text
                Session("fecCausacion") = Me.txtFecCausacion.Text
                Session("diagnostico") = Me.ddlDiagnostico.Text
                Session("eps") = Me.txtEps.Text
                Session("afp") = Me.txtAfp.Text
                Session("arl") = Me.txtArl.Text
                Session("ddlOriEnfermedad") = Me.ddlOriEnfermedad.Text
                Session("ddlTipoContin") = Me.ddlTipoContin.Text
                Session("ddlTipoAte") = Me.ddlTipoAte.Text
                Session("ddlTramite") = Me.ddlTramite.Text
                Session("ddlProrroga") = Me.ddlProrroga.Text
                Session("numIdenMedico") = Me.txtNumIdenMedico.Text
                Session("nomMedico") = Me.txtNomMedico.Text
                Session("rMMedico") = Me.txtRMMedico.Text
                Session("numTelMedico") = Me.txtNumTelMedico.Text
                Session("numDocEnt") = Me.txtNumDocEnt.Text
                Session("observacion") = Me.txtObservacion.Text
                Session("valIncap") = Me.txtValIncap.Text
                Session("numIncEps") = Me.txtNumIncEps.Text
                Dim tramite As String = Request.QueryString.Item("tramite")
                If tramite = "listadoCargaPagosN" Then
                    Session("ListadoRd") = "listadoCargaPagosN"
                    Session("NitP") = Me.txtNit.Text
                    Response.Redirect("~/RegistrarEmpleados.aspx?regIncapInterac=si", False)
                Else
                    Response.Redirect("~/RegistrarEmpleados.aspx?regIncapInterac=si", False)
                End If
            End If
        Catch ex As Exception
            reportarError("Error cargando datos del empleado: " & ex.Message)
        End Try
    End Sub
    Private Sub RegistrarRadicacionCargaPagos()
        Dim nitcargaP As String = Me.txtNit.Text
        If String.IsNullOrWhiteSpace(hdfNitSesion.Value) OrElse String.IsNullOrWhiteSpace(hdfNumRadicado.Value) Then
            reportarAdvertencia("La petición debe tener NIT y número de radicado.")
            Exit Sub
        End If
        Dim camposObligatorios =
             {
        txtNumRadicado.Text, ddlDiagnostico.SelectedValue, txtNumIdentificacion.Text,
        txtFecFF.Text, ddlOriEnfermedad.SelectedValue, txtFecRecEmp.Text,
        ddlTipoContin.SelectedValue, txtFecInicia.Text, ddlTipoAte.SelectedValue,
        txtFecFinal.Text, ddlTramite.SelectedValue, txtValIncap.Text,
        ddlProrroga.SelectedValue, txtFecCausacion.Text
             }
        If camposObligatorios.Any(Function(c) String.IsNullOrWhiteSpace(c)) OrElse
       Not {checkIncapacidad, checkHisClinica, checkFotocCedula, checkCerRecNacido, checkRegCivNacido, checkOtros}.Any(Function(chk) chk.Checked) Then
            reportarAdvertencia("Todos los campos deben estar completos.")
            Exit Sub
        End If
        Dim sql = $"SELECT TOP 1 NUMRAD FROM {database}..RADICACIONES 
                WHERE NO_RADICACION = '{txtNumRadicado.Text.Trim()}' 
                AND NIT = '{nitcargaP}' 
                AND NUMERO_IDENTIFICACION = '{txtNumIdentificacion.Text}' 
                AND FECHA_INICIO_INCAPACIDAD = '{txtFecInicia.Text}' 
                AND FECHA_FIN_INCAPACIDAD = '{txtFecFinal.Text}'"
        Dim ds = cls.CrearDS(sql)
        If ds.Tables(0).Rows.Count > 0 Then
            reportarAdvertencia($"La incapacidad con número de radicado: {txtNumRadicado.Text} ya existe.")
            Exit Sub
        End If
        Dim checks As New Dictionary(Of CheckBox, String) From {
        {checkIncapacidad, "1"}, {checkHisClinica, "2"}, {checkFotocCedula, "3"},
        {checkCerRecNacido, "4"}, {checkRegCivNacido, "5"}, {checkOtros, "7"}}
        Dim documentos = String.Join(",", checks.Where(Function(kvp) kvp.Key.Checked).Select(Function(kvp) kvp.Value))
        Dim numDocumentos = documentos.Split(","c).Length
        Dim nitEmpresa = ObtenerDato($"SELECT NIT_EMPRESA FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = '{txtNumIdentificacion.Text}'", "NIT_EMPRESA")
        Dim diagnostico = ObtenerDato($"SELECT DIAGNOSTICO FROM {database}..DIAGNOSTICOS WHERE DIADES = '{ddlDiagnostico.SelectedValue}'", "DIAGNOSTICO")
        Dim origenEnfermedad = ObtenerDato($"SELECT ORIGEN_ENFERMEDAD FROM {database}..ORIGEN_ENFERMEDADES WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '{ddlOriEnfermedad.SelectedValue}'", "ORIGEN_ENFERMEDAD")
        Dim tipoContingencia = ObtenerDato($"SELECT TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE DESCRIPCION_TIPO_CONTINGENCIA = '{ddlTipoContin.SelectedValue}'", "TIPO_CONTINGENCIA")
        Dim tipoAtencion = ObtenerDato($"SELECT TIPO_ATENCION FROM {database}..TIPOS_ATENCION WHERE DESCRIPCION_TIPO_ATENCION = '{ddlTipoAte.SelectedValue}'", "TIPO_ATENCION")
        Dim tramite = ObtenerDato($"SELECT TRAMITE FROM {database}..TRAMITES WHERE DESCRIPCION_TRAMITE = '{ddlTramite.SelectedValue}'", "TRAMITE")
        Dim entidadPago As String = If(ViewState("entidadCarga") IsNot Nothing, ViewState("entidadCarga").ToString(), "")
        If entidadPago <> "" Then
            If EsEntidadARL(entidadPago) Then
                origenEnfermedad = "2"
                tipoContingencia = "3"
                tramite = "1"
            Else
                origenEnfermedad = "1"
                If tipoContingencia <> "5" AndAlso tipoContingencia <> "6" Then
                    tipoContingencia = "1"
                    tramite = "1"
                End If
            End If
        End If
        If String.IsNullOrWhiteSpace(origenEnfermedad) OrElse String.IsNullOrWhiteSpace(tipoContingencia) Then
            reportarAdvertencia("No se pudo determinar el origen de enfermedad o el tipo de contingencia.")
            Exit Sub
        End If
        sql = $"INSERT INTO {database}..RADICACIONES 
                (NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECHA_RECEPCION, FECRECEMP, FECHA_INICIO_INCAPACIDAD, 
                 FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, FECCAU, DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, 
                 TIPO_ATENCION, TRAMITE, PRORGA, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, 
                 TXTNUMINCEPS, TOTAL_DOCUMENTOS_ENTREGADOS, ESTADO_INCAPACIDAD, VALINC, TIPLOT, CAUDEV, FLGREL)
                VALUES
                ('{txtNumRadicado.Text}', '{nitcargaP}', '{txtNumIdentificacion.Text}', '{txtFecFF.Text}', '{txtFecRecEmp.Text}', 
                 '{txtFecInicia.Text}', '{txtFecFinal.Text}', '{txtDiasInc.Text}', '{txtFecCausacion.Text}', '{diagnostico}', 
                 '{origenEnfermedad}', '{tipoContingencia}', '{tipoAtencion}', '{tramite}', '{ddlProrroga.SelectedValue}', 
                 '{txtObservacion.Text.ToUpper}', '{txtNumIdenMedico.Text}', '{txtNomMedico.Text.ToUpper}', 
                 '{txtRMMedico.Text}', '{txtNumTelMedico.Text}', '0', '{numDocumentos}', '1', 
                 '{txtValIncap.Text}', '0', '0', 'S')"
        cls.Ejecutar(sql)
        Dim log = $"
            INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR)
            VALUES (
            'Se registro una nueva incapacidad radicado: {txtNumRadicado.Text}, empresa: {nitcargaP}, empleado: {txtNumIdentificacion.Text} con los siguientes datos FECHA_RECEPCION {txtFecFF.Text} ,FECRECEMP {txtFecRecEmp.Text} ,FECHA_INICIO_INCAPACIDAD {txtFecInicia.Text} ,FECHA_FIN_INCAPACIDAD {txtFecFinal.Text} ,DIAS_INCAPACIDAD {txtDiasInc.Text}, DIAGNOSTICO{diagnostico}  ,OBSERV{txtObservacion.Text.ToUpper} ',
            SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time',
            'INFO', '{Session("usuario")}', 'PAGOS', '{txtNumRadicado.Text}')"
        cls.Ejecutar(log)
        sql = $"SELECT TOP 1 NUMRAD FROM {database}..RADICACIONES 
            WHERE NO_RADICACION = '{txtNumRadicado.Text}' 
            AND NUMERO_IDENTIFICACION = '{txtNumIdentificacion.Text}' 
            ORDER BY FECHA_FIN_INCAPACIDAD DESC"
        ds = cls.CrearDS(sql)
        hdfNumRad.Value = ds.Tables(0).Rows(0)("NUMRAD").ToString()
        sql = $"INSERT INTO {database}..RADICACIONES_DOCUMENTOS_ANEXOS 
        (NO_RADICACION, DOCUMENTO_ANEXO) 
        VALUES ('{hdfNumRad.Value}', '{documentos}')"
        cls.Ejecutar(sql)
        Dim sqlCheckRtaeps As String = $"SELECT COUNT(*) FROM {database}..RTAEPS WHERE NUMRAD = '{hdfNumRad.Value}'"
        Dim dsCheckRtaeps As DataSet = cls.CrearDS(sqlCheckRtaeps)
        Dim existeRtaeps As Boolean = Convert.ToInt32(dsCheckRtaeps.Tables(0).Rows(0)(0)) > 0
        If Not existeRtaeps Then
            Dim sqlInsertRtaeps As String = $"INSERT INTO {database}..RTAEPS (NUMLOTE, NUMRAD, NUMDIAREC, ULTNUMDIAREC, FECCOB, FECPAG) " &
                                        $"VALUES ('{hdfNumRad.Value}', '{hdfNumRad.Value}', '0', '0', NULL, NULL)"
            cls.Ejecutar(sqlInsertRtaeps)
        End If
        ocultarProcesamientoOk()
        reportarExito("Se registró correctamente")
        Me.btnRegresar.Visible = True
    End Sub
    Private Sub RegistrarRadicacion()
        If String.IsNullOrWhiteSpace(hdfNitSesion.Value) OrElse String.IsNullOrWhiteSpace(hdfNumRadicado.Value) Then
            reportarAdvertencia("La petición debe tener NIT y número de radicado.")
            Exit Sub
        End If
        Dim camposObligatorios =
            {
        txtNumRadicado.Text, ddlDiagnostico.SelectedValue, txtNumIdentificacion.Text,
        txtFecFF.Text, ddlOriEnfermedad.SelectedValue, txtFecRecEmp.Text,
        ddlTipoContin.SelectedValue, txtFecInicia.Text, ddlTipoAte.SelectedValue,
        txtFecFinal.Text, ddlTramite.SelectedValue, txtValIncap.Text,
        ddlProrroga.SelectedValue, txtFecCausacion.Text
    }
        If camposObligatorios.Any(Function(c) String.IsNullOrWhiteSpace(c)) OrElse
       Not {checkIncapacidad, checkHisClinica, checkFotocCedula, checkCerRecNacido, checkRegCivNacido, checkOtros}.Any(Function(chk) chk.Checked) Then
            reportarAdvertencia("Todos los campos deben estar completos.")
            Exit Sub
        End If
        Dim sql = $"SELECT TOP 1 NUMRAD FROM {database}..RADICACIONES 
                WHERE NO_RADICACION = '{txtNumRadicado.Text.Trim()}' 
                AND NIT = '{txtNit.Text}' 
                AND NUMERO_IDENTIFICACION = '{txtNumIdentificacion.Text}' 
                AND FECHA_INICIO_INCAPACIDAD = '{txtFecInicia.Text}' 
                AND FECHA_FIN_INCAPACIDAD = '{txtFecFinal.Text}'"
        Dim ds = cls.CrearDS(sql)
        If ds.Tables(0).Rows.Count > 0 Then
            reportarAdvertencia($"La incapacidad con número de radicado: {txtNumRadicado.Text} ya existe.")
            Exit Sub
        End If
        Dim checks As New Dictionary(Of CheckBox, String) From {
        {checkIncapacidad, "1"}, {checkHisClinica, "2"}, {checkFotocCedula, "3"},
        {checkCerRecNacido, "4"}, {checkRegCivNacido, "5"}, {checkOtros, "7"}}
        Dim documentos = String.Join(",", checks.Where(Function(kvp) kvp.Key.Checked).Select(Function(kvp) kvp.Value))
        Dim numDocumentos = documentos.Split(","c).Length
        Dim nitEmpresa = ObtenerDato($"SELECT NIT_EMPRESA FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = '{txtNumIdentificacion.Text}'", "NIT_EMPRESA")
        Dim diagnostico = ObtenerDato($"SELECT DIAGNOSTICO FROM {database}..DIAGNOSTICOS WHERE DIADES = '{ddlDiagnostico.SelectedValue}'", "DIAGNOSTICO")
        Dim origenEnfermedad = ObtenerDato($"SELECT ORIGEN_ENFERMEDAD FROM {database}..ORIGEN_ENFERMEDADES WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '{ddlOriEnfermedad.SelectedValue}'", "ORIGEN_ENFERMEDAD")
        Dim tipoContingencia = ObtenerDato($"SELECT TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE DESCRIPCION_TIPO_CONTINGENCIA = '{ddlTipoContin.SelectedValue}'", "TIPO_CONTINGENCIA")
        Dim tipoAtencion = ObtenerDato($"SELECT TIPO_ATENCION FROM {database}..TIPOS_ATENCION WHERE DESCRIPCION_TIPO_ATENCION = '{ddlTipoAte.SelectedValue}'", "TIPO_ATENCION")
        Dim tramite = ObtenerDato($"SELECT TRAMITE FROM {database}..TRAMITES WHERE DESCRIPCION_TRAMITE = '{ddlTramite.SelectedValue}'", "TRAMITE")
        sql = $"
                INSERT INTO {database}..RADICACIONES 
                (NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECHA_RECEPCION, FECRECEMP, FECHA_INICIO_INCAPACIDAD, 
                 FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, FECCAU, DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, 
                 TIPO_ATENCION, TRAMITE, PRORGA, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, 
                 TXTNUMINCEPS, TOTAL_DOCUMENTOS_ENTREGADOS, ESTADO_INCAPACIDAD, VALINC, TIPLOT, CAUDEV, FLGREL)
                VALUES
                ('{txtNumRadicado.Text}', '{nitEmpresa}', '{txtNumIdentificacion.Text}', '{txtFecFF.Text}', '{txtFecRecEmp.Text}', 
                 '{txtFecInicia.Text}', '{txtFecFinal.Text}', '{txtDiasInc.Text}', '{txtFecCausacion.Text}', '{diagnostico}', 
                 '{origenEnfermedad}', '{tipoContingencia}', '{tipoAtencion}', '{tramite}', '{ddlProrroga.SelectedValue}', 
                 '{txtObservacion.Text.ToUpper}', '{txtNumIdenMedico.Text}', '{txtNomMedico.Text.ToUpper}', 
                 '{txtRMMedico.Text}', '{txtNumTelMedico.Text}', '0', '{numDocumentos}', '1', 
                 '{txtValIncap.Text}', '0', '0', 'S')"
        cls.Ejecutar(sql)
        Dim log = $"
            INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR)
            VALUES (
            'Se registro una nueva incapacidad radicado: {txtNumRadicado.Text}, empresa: {nitEmpresa}, empleado: {txtNumIdentificacion.Text} con los datos FECHA_RECEPCION {txtFecFF.Text} ,FECRECEMP {txtFecRecEmp.Text} ,FECHA_INICIO_INCAPACIDAD {txtFecInicia.Text} ,FECHA_FIN_INCAPACIDAD {txtFecFinal.Text} ,DIAS_INCAPACIDAD {txtDiasInc.Text}, DIAGNOSTICO{diagnostico}  ,OBSERV{txtObservacion.Text}',
            SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time',
            'INFO', '{Session("usuario")}', 'PAGOS', '{txtNumRadicado.Text}')"
        cls.Ejecutar(log)
        sql = $"SELECT TOP 1 NUMRAD FROM {database}..RADICACIONES 
            WHERE NO_RADICACION = '{txtNumRadicado.Text}' 
            AND NUMERO_IDENTIFICACION = '{txtNumIdentificacion.Text}' 
            ORDER BY FECHA_FIN_INCAPACIDAD DESC"
        ds = cls.CrearDS(sql)
        hdfNumRad.Value = ds.Tables(0).Rows(0)("NUMRAD").ToString()
        sql = $"INSERT INTO {database}..RADICACIONES_DOCUMENTOS_ANEXOS 
            (NO_RADICACION, DOCUMENTO_ANEXO) 
            VALUES ('{hdfNumRad.Value}', '{documentos}')"
        cls.Ejecutar(sql)
    End Sub
    Private Function ObtenerDato(query As String, campo As String) As String
        Dim ds = cls.CrearDS(query)
        If ds.Tables(0).Rows.Count > 0 Then
            Return ds.Tables(0).Rows(0)(campo).ToString()
        End If
        Return ""
    End Function
    Private Sub registrarLisTotal()
        Try
            Dim nitEmpresa As String = Me.hdfNitSesion.Value
            Dim nombre As String
            Dim diasIncapacidad As String
            Dim diagnostico As String
            Dim origenEnfermedad As String
            Dim tipoContingencia As String
            Dim tipoAtencion As String
            Dim tramite As String
            Dim numDocumentos As Integer
            Dim estadoIncapacidad As String
            Dim fecRadEps As String
            Dim numRadEps As String
            Dim documentos As String
            Dim finalDocumentos As New List(Of String)
            Dim fechaInicio As DateTime
            Dim fechaFinal As DateTime
            Dim empConsul As Integer = 0
            Dim empNitConsul As Integer = 0
            If Me.txtNumRadicado.Text = "" Or Me.ddlDiagnostico.SelectedValue = "" Or Me.txtNumIdentificacion.Text = "" Or Me.txtFecFF.Text = "" Or Me.ddlOriEnfermedad.SelectedValue = "" Or Me.txtFecRecEmp.Text = "" Or Me.ddlTipoContin.SelectedValue = "" Or Me.txtFecInicia.Text = "" Or Me.ddlTipoAte.SelectedValue = "" Or Me.txtFecFinal.Text = "" Or Me.ddlTramite.SelectedValue = "" Or Me.txtValIncap.Text = "" Or Me.ddlProrroga.SelectedValue = "" Or Me.txtFecCausacion.Text = "" Or Me.checkIncapacidad.Checked = "False" And Me.checkHisClinica.Checked = "False" And Me.checkFotocCedula.Checked = "False" And Me.checkCerRecNacido.Checked = "False" And Me.checkRegCivNacido.Checked = "False" And Me.checkOtros.Checked = "False" Then
                reportarAdvertencia("Todos los campos deben estar completos.")
            Else
                If Me.checkIncapacidad.Checked Then
                    finalDocumentos.Add("1")
                    numDocumentos = numDocumentos + 1
                End If
                If Me.checkHisClinica.Checked Then
                    finalDocumentos.Add("2")
                    numDocumentos = numDocumentos + 1
                End If
                If Me.checkFotocCedula.Checked Then
                    finalDocumentos.Add("3")
                    numDocumentos = numDocumentos + 1
                End If
                If Me.checkCerRecNacido.Checked Then
                    finalDocumentos.Add("4")
                    numDocumentos = numDocumentos + 1
                End If
                If Me.checkRegCivNacido.Checked Then
                    finalDocumentos.Add("5")
                    numDocumentos = numDocumentos + 1
                End If
                If Me.checkOtros.Checked Then
                    finalDocumentos.Add("7")
                    numDocumentos = numDocumentos + 1
                End If
                documentos = String.Join(",", finalDocumentos)
                sql = "SELECT NIT_EMPRESA, APELLIDOS_NOMBRES FROM " & database & "..EMPLEADO" &
                        " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "'"
                ds = cls.CrearDS(sql)
                nitEmpresa = ds.Tables(0).Rows(0)("NIT_EMPRESA").ToString()
                nombre = ds.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
                sql = "SELECT ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES " &
                        " WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '" & Me.ddlOriEnfermedad.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                origenEnfermedad = ds.Tables(0).Rows(0)("ORIGEN_ENFERMEDAD").ToString()
                sql = "SELECT TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS " &
                        " WHERE DESCRIPCION_TIPO_CONTINGENCIA = '" & Me.ddlTipoContin.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                tipoContingencia = ds.Tables(0).Rows(0)("TIPO_CONTINGENCIA").ToString()
                Debug.WriteLine("tipoContingencia: " & sql)
                sql = "SELECT TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION" &
                        " WHERE DESCRIPCION_TIPO_ATENCION = '" & Me.ddlTipoAte.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                tipoAtencion = ds.Tables(0).Rows(0)("TIPO_ATENCION").ToString()
                sql = "SELECT TRAMITE FROM " & database & "..TRAMITES" &
                        " WHERE DESCRIPCION_TRAMITE = '" & Me.ddlTramite.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                tramite = ds.Tables(0).Rows(0)("TRAMITE").ToString()
                If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) AndAlso DateTime.TryParse(Me.txtFecFinal.Text, fechaFinal) Then
                    Dim diferencia As TimeSpan = fechaFinal - fechaInicio
                    Dim diferenciaEnDias As Integer = diferencia.Days + 1
                    diasIncapacidad = diferenciaEnDias.ToString()
                Else
                    diasIncapacidad = "0"
                    reportarError("No se lograron convertir las fechas")
                End If
                Dim idPerfilReg As Integer = 0
                If Session("idperfil") IsNot Nothing Then
                    Integer.TryParse(Session("idperfil").ToString(), idPerfilReg)
                End If
                Dim nitIngresado As String = Me.txtNit.Text.Trim()
                Dim estadoBd As Integer = 0
                Dim dsEstado As DataSet = cls.CrearDS(
                $"SELECT ESTADO_INCAPACIDAD
                  FROM {database}..RADICACIONES
                  WHERE NUMRAD = '{Me.hdfNumRad.Value.Trim()}'")
                If dsEstado.Tables(0).Rows.Count > 0 Then
                    Integer.TryParse(dsEstado.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString(), estadoBd)
                End If
                If (idPerfilReg = 1 OrElse idPerfilReg = 9) AndAlso
                       (estadoBd = 1 OrElse estadoBd = 2) AndAlso
                       Not String.IsNullOrWhiteSpace(nitIngresado) Then
                    Dim dsNitBD As DataSet = cls.CrearDS(
                            $"SELECT NIT FROM {database}..RADICACIONES WHERE NUMRAD = '{Me.hdfNumRad.Value.Trim()}'")
                    Dim nitEnBD As String = ""
                    If dsNitBD.Tables(0).Rows.Count > 0 Then
                        nitEnBD = dsNitBD.Tables(0).Rows(0)("NIT").ToString().Trim()
                    End If

                    If Not String.IsNullOrWhiteSpace(nitIngresado) AndAlso nitIngresado <> nitEnBD Then
                        If (idPerfilReg = 1 OrElse idPerfilReg = 9) AndAlso (estadoBd = 1 OrElse estadoBd = 2) Then
                            Dim nitOk As Boolean = ValidarYCambiarNit(
                                    nitIngresado,
                                    Me.txtNumIdentificacion.Text.Trim(),
                                    Me.hdfNumRad.Value.Trim())
                        Else
                            reportarAdvertencia("Solo se puede cambiar el NIT si el perfil es autorizado y el estado de la incapacidad es 1 o 2.")
                        End If
                    End If
                    If nitIngresado <> nitEnBD Then
                        Dim nitOk As Boolean = ValidarYCambiarNit(
                                                nitIngresado,
                                                Me.txtNumIdentificacion.Text.Trim(),
                                                Me.hdfNumRad.Value.Trim())
                    End If
                Else
                    reportarAdvertencia("El estado es diferente a 2 o 1  ")
                End If
                sql = "SELECT DIAGNOSTICO FROM " & database & "..DIAGNOSTICOS" &
                        " WHERE DIADES = '" & Me.ddlDiagnostico.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                diagnostico = ds.Tables(0).Rows(0)("DIAGNOSTICO").ToString()
                estadoIncapacidad = Me.hdfEstadoIncapacidad.Value
                fecRadEps = Me.txtFecRadEps.Text
                numRadEps = Me.txtNumIncEps.Text
                If estadoIncapacidad = "1" Then
                    fecRadEps = "1999-01-01"
                    If Me.txtNumIncEps.Text.ToString().Trim() <> "" Or Me.txtNumIncEps.Text.ToString().Trim() <> "0" Or Me.txtNumIncEps.Text.ToString().Trim() <> "1" Then
                        numRadEps = Me.txtNumIncEps.Text.ToUpper
                    Else
                        numRadEps = ""
                    End If
                    If Me.hdfNumRadicado.Value <> Me.txtNumRadicado.Text.ToString().Trim() Then
                        sql = "SELECT COUNT(*) AS CONTADOR FROM " & database & "..RADICACIONES " &
                            "WHERE NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "' AND " &
                            "NIT = '" & Me.txtNit.Text.ToString().Trim() & "'"
                        ds = cls.CrearDS(sql)
                        Dim consulNoRadic As Integer = Integer.Parse(ds.Tables(0).Rows(0)("CONTADOR").ToString())
                        If consulNoRadic > 0 Then
                            reportarAdvertencia("El número radicación " & Me.txtNumRadicado.Text.ToString().Trim() & " ya fue registrado en la empresa seleccionada.")
                        Else
                            sql = "UPDATE " & database & "..RADICACIONES SET " &
                            " NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "'," &
                            " FECHA_RECEPCION = '" & Me.txtFecFF.Text & "'," &
                            " FECRECEMP = '" & Me.txtFecRecEmp.Text & "'," &
                            " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "'," &
                            " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'," &
                            " DIAS_INCAPACIDAD = '" & diasIncapacidad & "'," &
                            " FECCAU = '" & Me.txtFecCausacion.Text & " '," &
                            " DIAGNOSTICO = '" & diagnostico & "'," &
                            " ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'," &
                            " TIPO_CONTINGENCIA = '" & tipoContingencia & "'," &
                            " TIPO_ATENCION = '" & tipoAtencion & "'," &
                            " TRAMITE = '" & tramite & "'," &
                            " PRORGA = '" & Me.ddlProrroga.SelectedValue & "'," &
                            " OBSERV = '" & Me.txtObservacion.Text.ToUpper & "'," &
                            " TXTMEDNUMIDE = '" & Me.txtNumIdenMedico.Text & "'," &
                            " TXTMEDNOM = '" & Me.txtNomMedico.Text.ToUpper & "'," &
                            " TXTMEDRM = '" & Me.txtRMMedico.Text & "'," &
                            " TXTMEDTELCTO = '" & Me.txtNumTelMedico.Text & "'," &
                            " TXTNUMINCEPS = '" & numRadEps & "'," &
                            " TOTAL_DOCUMENTOS_ENTREGADOS = '" & numDocumentos.ToString() & "'," &
                            " VALINC = '" & Me.txtValIncap.Text & "'," &
                            " FECINCEPS = '" & fecRadEps & "'" &
                            " WHERE NUMRAD = '" & Me.hdfNumRad.Value.ToString().Trim() & "' AND " &
                            " NIT = '" & nitEmpresa.Trim() & "'"
                            cls.Ejecutar(sql)
                            Dim log = $"
                                    INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR)
                                    VALUES (
                                    'Se realizo una actualizacion para la incapacidad con no.radicacion: {Me.txtNumRadicado.Text.ToString().Trim() }, empresa: {nitEmpresa}, empleado: {txtNumIdentificacion.Text} con los datos FECHA_RECEPCION {txtFecFF.Text} ,FECRECEMP {txtFecRecEmp.Text} ,FECHA_INICIO_INCAPACIDAD {txtFecInicia.Text} ,FECHA_FIN_INCAPACIDAD {txtFecFinal.Text} ,DIAS_INCAPACIDAD {txtDiasInc.Text}, DIAGNOSTICO{diagnostico}  ,OBSERV{txtObservacion.Text} con un valor de {Me.txtValIncap.Text }',
                                    SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time',
                                    'INFO', '{Session("usuario")}', 'PAGOS', '{txtNumRadicado.Text}')"
                            cls.Ejecutar(log)
                            sql = "UPDATE " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS SET " &
                            " DOCUMENTO_ANEXO = '" & documentos & "'" &
                            " WHERE NO_RADICACION = '" & Me.hdfNumRad.Value.Trim() & "'"
                            cls.Ejecutar(sql)
                            Me.hdfNombreGestion.Value = "ActualizadoListadoTotal"
                            ocultarProcesamientoOk()
                            reportarExito("Se actualizó correctamente")
                            Me.btnRegresar.Visible = True
                        End If
                    Else
                        sql = "UPDATE " & database & "..RADICACIONES SET " &
                        " FECHA_RECEPCION = '" & Me.txtFecFF.Text & "'," &
                        " FECRECEMP = '" & Me.txtFecRecEmp.Text & "'," &
                        " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "'," &
                        " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'," &
                        " DIAS_INCAPACIDAD = '" & diasIncapacidad & "'," &
                        " FECCAU = '" & Me.txtFecCausacion.Text & " '," &
                        " DIAGNOSTICO = '" & diagnostico & "'," &
                        " ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'," &
                        " TIPO_CONTINGENCIA = '" & tipoContingencia & "'," &
                        " TIPO_ATENCION = '" & tipoAtencion & "'," &
                        " TRAMITE = '" & tramite & "'," &
                        " PRORGA = '" & Me.ddlProrroga.SelectedValue & "'," &
                        " OBSERV = '" & Me.txtObservacion.Text.ToUpper & "'," &
                        " TXTMEDNUMIDE = '" & Me.txtNumIdenMedico.Text & "'," &
                        " TXTMEDNOM = '" & Me.txtNomMedico.Text.ToUpper & "'," &
                        " TXTMEDRM = '" & Me.txtRMMedico.Text & "'," &
                        " TXTMEDTELCTO = '" & Me.txtNumTelMedico.Text & "'," &
                        " TXTNUMINCEPS = '" & numRadEps & "'," &
                        " TOTAL_DOCUMENTOS_ENTREGADOS = '" & numDocumentos.ToString() & "'," &
                        " VALINC = '" & Me.txtValIncap.Text & "'," &
                        " FECINCEPS = '" & fecRadEps & "'" &
                        " WHERE NUMRAD = '" & Me.hdfNumRad.Value.ToString().Trim() & "' AND " &
                        " NO_RADICACION = '" & Me.hdfNumRadicado.Value.ToString().Trim() & "'"
                        cls.Ejecutar(sql)
                        Dim log = $"
                        INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR)
                        VALUES (
                        'Se realizo una actualizacion para la incapacidad con no.radicacion: {Me.txtNumRadicado.Text.ToString().Trim() }, empresa: {nitEmpresa}, empleado: {txtNumIdentificacion.Text} con los datos FECHA_RECEPCION {txtFecFF.Text} ,FECRECEMP {txtFecRecEmp.Text} ,FECHA_INICIO_INCAPACIDAD {txtFecInicia.Text} ,FECHA_FIN_INCAPACIDAD {txtFecFinal.Text} ,DIAS_INCAPACIDAD: {txtDiasInc.Text}, DIAGNOSTICO:{diagnostico}  ,OBSERV:{txtObservacion.Text} con un valor de {Me.txtValIncap.Text }',
                        SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time',
                        'INFO', '{Session("usuario")}', 'PAGOS', '{txtNumRadicado.Text}')"
                        cls.Ejecutar(log)
                        sql = "UPDATE " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS SET " &
                        " DOCUMENTO_ANEXO = '" & documentos & "'" &
                        " WHERE NO_RADICACION = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)
                        Me.hdfNombreGestion.Value = "ActualizadoListadoTotal"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                Else
                    If Me.hdfNumRadicado.Value <> Me.txtNumRadicado.Text.ToString().Trim() Then
                        sql = "SELECT COUNT(*) AS CONTADOR FROM " & database & "..RADICACIONES " &
                            "WHERE NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "' AND " &
                            "NIT = '" & Me.txtNit.Text.ToString().Trim() & "'"
                        ds = cls.CrearDS(sql)
                        Dim consulNoRadic As Integer = Integer.Parse(ds.Tables(0).Rows(0)("CONTADOR").ToString())
                        If consulNoRadic > 0 Then
                            reportarAdvertencia("El número radicación " & Me.txtNumRadicado.Text.ToString().Trim() & " ya fue registrado en la empresa seleccionada.")
                        Else
                            If Me.txtFecRadEps.Text.ToString().Trim() = "" Or Me.txtNumIncEps.Text.ToString().Trim() = "" Then
                                reportarAdvertencia("El número radicación EPS y la fecha de radicación EPS deben estar completos.")
                            Else
                                sql = "UPDATE " & database & "..RADICACIONES SET " &
                                " NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "'," &
                                " FECHA_RECEPCION = '" & Me.txtFecFF.Text & "'," &
                                " FECRECEMP = '" & Me.txtFecRecEmp.Text & "'," &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "'," &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'," &
                                " DIAS_INCAPACIDAD = '" & diasIncapacidad & "'," &
                                " FECCAU = '" & Me.txtFecCausacion.Text & " '," &
                                " DIAGNOSTICO = '" & diagnostico & "'," &
                                " ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'," &
                                " TIPO_CONTINGENCIA = '" & tipoContingencia & "'," &
                                " TIPO_ATENCION = '" & tipoAtencion & "'," &
                                " TRAMITE = '" & tramite & "'," &
                                " PRORGA = '" & Me.ddlProrroga.SelectedValue & "'," &
                                " OBSERV = '" & Me.txtObservacion.Text.ToUpper & "'," &
                                " TXTMEDNUMIDE = '" & Me.txtNumIdenMedico.Text & "'," &
                                " TXTMEDNOM = '" & Me.txtNomMedico.Text.ToUpper & "'," &
                                " TXTMEDRM = '" & Me.txtRMMedico.Text & "'," &
                                " TXTMEDTELCTO = '" & Me.txtNumTelMedico.Text & "'," &
                                " TXTNUMINCEPS = '" & Me.txtNumIncEps.Text.ToUpper & "'," &
                                " TOTAL_DOCUMENTOS_ENTREGADOS = '" & numDocumentos.ToString() & "'," &
                                " ESTADO_INCAPACIDAD = '" & estadoIncapacidad & "'," &
                                " VALINC = '" & Me.txtValIncap.Text & "'," &
                                " FECINCEPS = '" & CDate(fecRadEps.ToString()).ToString("yyyy-MM-dd") & "'" &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.ToString().Trim() & "' AND " &
                                " NIT = '" & nitEmpresa.Trim() & "'"
                                cls.Ejecutar(sql)

                                Dim logRadC As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                    "('Se actualizó la radicación - NO_RADICACION: " & Me.txtNumRadicado.Text.ToString().Trim().Replace("'", "''") &
                                    ", empresa: " & nitEmpresa.Trim().Replace("'", "''") &
                                    ", empleado: " & Me.txtNumIdentificacion.Text.Trim().Replace("'", "''") &
                                    ", FECHA_RECEPCION: " & Me.txtFecFF.Text &
                                    ", FECRECEMP: " & Me.txtFecRecEmp.Text &
                                    ", FECHA_INICIO_INCAPACIDAD: " & Me.txtFecInicia.Text &
                                    ", FECHA_FIN_INCAPACIDAD: " & Me.txtFecFinal.Text &
                                    ", DIAS_INCAPACIDAD: " & diasIncapacidad &
                                    ", DIAGNOSTICO: " & diagnostico.Replace("'", "''") &
                                    ", OBSERV: " & Me.txtObservacion.Text.ToUpper().Replace("'", "''") &
                                    ", ESTADO_INCAPACIDAD: " & estadoIncapacidad &
                                    ", FECINCEPS: " & CDate(fecRadEps.ToString()).ToString("yyyy-MM-dd") &
                                    ", VALINC: " & Me.txtValIncap.Text &
                                    "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                                    "', 'ActualizarRadicacion', '" & Me.hdfNumRad.Value.ToString().Trim() & "')"
                                cls.Ejecutar(logRadC)

                                sql = "UPDATE " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS SET " &
                                " DOCUMENTO_ANEXO = '" & documentos & "'" &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRad.Value.Trim() & "'"
                                cls.Ejecutar(sql)
                                Me.hdfNombreGestion.Value = "ActualizadoListadoTotal"
                                ocultarProcesamientoOk()
                                reportarExito("Se actualizó correctamente")
                                Me.btnRegresar.Visible = True
                            End If
                        End If
                    Else
                        Dim fecIncepsFinal As String
                        Dim numIncEpsFinal As String
                        If Me.txtFecRadEps.Text.ToString().Trim() <> "" Then
                            fecIncepsFinal = CDate(Me.txtFecRadEps.Text).ToString("yyyy-MM-dd")
                        Else
                            fecIncepsFinal = If(fecRadEps <> "", CDate(fecRadEps.ToString()).ToString("yyyy-MM-dd"), "1999-01-01")
                        End If
                        numIncEpsFinal = If(Me.txtNumIncEps.Text.ToString().Trim() <> "", Me.txtNumIncEps.Text.ToUpper, numRadEps)
                        sql = "UPDATE " & database & "..RADICACIONES SET " &
                                " FECHA_RECEPCION = '" & Me.txtFecFF.Text & "'," &
                                " FECRECEMP = '" & Me.txtFecRecEmp.Text & "'," &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "'," &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'," &
                                " DIAS_INCAPACIDAD = '" & diasIncapacidad & "'," &
                                " FECCAU = '" & Me.txtFecCausacion.Text & " '," &
                                " DIAGNOSTICO = '" & diagnostico & "'," &
                                " ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'," &
                                " TIPO_CONTINGENCIA = '" & tipoContingencia & "'," &
                                " TIPO_ATENCION = '" & tipoAtencion & "'," &
                                " TRAMITE = '" & tramite & "'," &
                                " PRORGA = '" & Me.ddlProrroga.SelectedValue & "'," &
                                " OBSERV = '" & Me.txtObservacion.Text.ToUpper & "'," &
                                " TXTMEDNUMIDE = '" & Me.txtNumIdenMedico.Text & "'," &
                                " TXTMEDNOM = '" & Me.txtNomMedico.Text.ToUpper & "'," &
                                " TXTMEDRM = '" & Me.txtRMMedico.Text & "'," &
                                " TXTMEDTELCTO = '" & Me.txtNumTelMedico.Text & "'," &
                                " TXTNUMINCEPS = '" & numIncEpsFinal & "'," &
                                " TOTAL_DOCUMENTOS_ENTREGADOS = '" & numDocumentos.ToString() & "'," &
                                " VALINC = '" & Me.txtValIncap.Text & "'," &
                                " FECINCEPS = '" & fecIncepsFinal & "'" &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.ToString().Trim() & "' AND " &
                                " NO_RADICACION = '" & Me.hdfNumRadicado.Value.ToString().Trim() & "'"
                        cls.Ejecutar(sql)
                        Dim log = $"
                            INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR)
                            VALUES (
                            'Se realizo una actualizacion para la incapacidad con no.radicacion: {Me.txtNumRadicado.Text.ToString().Trim()}, empresa: {nitEmpresa}, empleado: {txtNumIdentificacion.Text} con los datos FECHA_RECEPCION {txtFecFF.Text} ,FECRECEMP {txtFecRecEmp.Text} ,FECHA_INICIO_INCAPACIDAD {txtFecInicia.Text} ,FECHA_FIN_INCAPACIDAD {txtFecFinal.Text} ,DIAS_INCAPACIDAD: {txtDiasInc.Text}, DIAGNOSTICO:{diagnostico}  ,OBSERV:{txtObservacion.Text} con un valor de {Me.txtValIncap.Text}',
                            SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time',
                            'INFO', '{Session("usuario")}', 'ACTUALIZAR', '{txtNumRadicado.Text}')"
                        cls.Ejecutar(log)
                        sql = "UPDATE " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS SET " &
                            " DOCUMENTO_ANEXO = '" & documentos & "'" &
                            " WHERE NO_RADICACION = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)
                        Me.hdfNombreGestion.Value = "ActualizadoListadoTotal"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function ValidarYCambiarNit(nitNuevo As String, numeroIdentificacion As String, numRad As String) As Boolean
        Try
            Dim dsEmp As DataSet = cls.CrearDS(
            $"SELECT NIT FROM {database}..EMPRESAS WHERE NIT = '{nitNuevo}'")
            If dsEmp.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("La empresa con NIT " & nitNuevo & " no existe.")
                Return False
            End If
            Dim dsEmpl As DataSet = cls.CrearDS(
            $"SELECT NUMERO_IDENTIFICACION FROM {database}..EMPLEADO " &
            $"WHERE NIT_EMPRESA = '{nitNuevo}' " &
            $"AND NUMERO_IDENTIFICACION = '{numeroIdentificacion}'")
            If dsEmpl.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("El empleado con identificación " & numeroIdentificacion &
                                " no existe en la empresa con NIT " & nitNuevo & ".")
                Return False
            End If
            cls.Ejecutar(
            $"UPDATE {database}..RADICACIONES SET NIT = '{nitNuevo}' " &
            $"WHERE NUMRAD = '{numRad}'")
            RegistrarLog(
            $"Se cambió el NIT a {nitNuevo} en la radicación { Me.txtNumRadicado.Text.ToString().Trim()} para el empleado {numeroIdentificacion}",
            "INFO",
            If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "Sistema"),
            "CAMBIO_NIT",
            numRad)
            Return True
        Catch ex As Exception
            reportarError("Error al validar o cambiar NIT: " & ex.Message)
            Return False
        End Try
    End Function
    Protected Sub btnRegisNuevo_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegisNuevo.Click
        Try
            Response.Redirect("~/RegistrarIncapacidades.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Dim tramite As String = Request.QueryString.Item("tramite")
            If tramite = "devuelta" Then
                Response.Redirect("~/ListadoTramites.aspx", False)
            ElseIf tramite = "rechazada" Then
                Response.Redirect("~/ListadoTramites.aspx", False)
            ElseIf tramite = "tramite" Then
                Response.Redirect("~/ListadoIncapacidades.aspx", False)
            ElseIf tramite = "autorizaPago" Then
                Response.Redirect("~/ListadoTramites.aspx", False)
            ElseIf tramite = "autorizaSinPago" Then
                Response.Redirect("~/ListadoTramites.aspx", False)
            ElseIf tramite = "listadoReenviadas" Then
                Response.Redirect("~/ListadoReenvioIncapacidades.aspx", False)
            ElseIf tramite = "listadoPagos" Then
                Response.Redirect("~/ListadoPagos.aspx", False)
            ElseIf tramite = "listadoPagosTotales" Then
                Response.Redirect("~/listadoPagosTotales.aspx", False)
            ElseIf tramite = "listadoIncapTotales" Then
                Response.Redirect("~/ListadoIncapacidadesTotales.aspx", False)
            ElseIf tramite = "listadoRechazadas" Then
                Response.Redirect("~/ListadoRechazadasIncapacidades.aspx", False)
            ElseIf tramite = "listadoCargaPagos" Then
                Response.Redirect("~/ListadoCargaPagos.aspx", False)
            ElseIf tramite = "listadoCargaPagosN" Then
                Response.Redirect("~/ListadoCargaPagos.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub DiasAutorizados_TextChanged(sender As Object, ByVal e As EventArgs)
        Try
            Dim diasInc As Integer = 0
            Dim numDiasRec As Integer = 0
            If Me.txtDiasInc.Text = "" Or Me.txtNumDiasRec.Text = "" Then
            Else
                If Integer.TryParse(Me.txtDiasInc.Text, diasInc) AndAlso Integer.TryParse(Me.txtNumDiasRec.Text, numDiasRec) Then
                    If numDiasRec <= diasInc Then
                        Me.lblAdvertencia.Text = ""
                        Me.lblAdvertencia.Visible = False
                        Me.imgAdvertencia.Visible = False
                    Else
                        reportarAdvertencia("El número de días reconocidos debe ser igual o menor a los días de la incapacidad.")
                    End If
                Else
                    reportarError("No se logro convertir el número de días y número de días reconocidos.")
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub Usuario_TextChanged(sender As Object, ByVal e As EventArgs)
        Try
            Dim numeroIdentif As String = Me.txtNumIdentificacion.Text.ToString().Trim()
            Dim nombre As String
            Dim eps As String
            Dim afp As String
            Dim arl As String
            Dim empConsul As Integer = 0
            Dim empNitConsul As Integer = 0
            ocultarMensajes()
            If numeroIdentif = "" Then
                Me.txtNombre.Text = ""
                Me.txtEps.Text = ""
                Me.txtAfp.Text = ""
                Me.txtArl.Text = ""
            Else
                Me.txtNombre.Text = ""
                Me.txtEps.Text = ""
                Me.txtAfp.Text = ""
                Me.txtArl.Text = ""
                sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO" &
                    " WHERE NUMERO_IDENTIFICACION = '" & numeroIdentif & "'"
                ds = cls.CrearDS(sql)
                empConsul = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO" &
                    " WHERE NUMERO_IDENTIFICACION = '" & numeroIdentif & "' AND " &
                    " NIT_EMPRESA = '" & Me.txtNit.Text & "'"
                dsDos = cls.CrearDS(sql)
                empNitConsul = Integer.Parse(dsDos.Tables(0).Rows(0)("CANTIDAD").ToString())
                If empConsul <= 0 Then
                    Dim numDocumentos As Integer
                    Dim documentos As String = ""
                    Dim finalDocumentos As New List(Of String)
                    Try
                        If Me.checkIncapacidad.Checked Then
                            finalDocumentos.Add("1")
                            numDocumentos = numDocumentos + 1
                        End If
                        If Me.checkHisClinica.Checked Then
                            finalDocumentos.Add("2")
                            numDocumentos = numDocumentos + 1
                        End If
                        If Me.checkFotocCedula.Checked Then
                            finalDocumentos.Add("3")
                            numDocumentos = numDocumentos + 1
                        End If
                        If Me.checkCerRecNacido.Checked Then
                            finalDocumentos.Add("4")
                            numDocumentos = numDocumentos + 1
                        End If
                        If Me.checkRegCivNacido.Checked Then
                            finalDocumentos.Add("5")
                            numDocumentos = numDocumentos + 1
                        End If
                        If Me.checkOtros.Checked Then
                            finalDocumentos.Add("7")
                            numDocumentos = numDocumentos + 1
                        End If
                        documentos = String.Join(",", finalDocumentos)
                    Catch ex As Exception
                    End Try
                    Session("cc") = numeroIdentif
                    Session("noRadic") = Me.txtNumRadicado.Text
                    Session("nitSel") = Me.txtNit.Text
                    Session("nombre") = Me.txtNombre.Text
                    Session("fecFF") = Me.txtFecFF.Text
                    Session("fecRecEmp") = Me.txtFecRecEmp.Text
                    Session("fecInicia") = Me.txtFecInicia.Text
                    Session("fecFinal") = Me.txtFecFinal.Text
                    Session("diasInc") = Me.txtDiasInc.Text
                    Session("fecCausacion") = Me.txtFecCausacion.Text
                    Session("diagnostico") = Me.ddlDiagnostico.Text
                    Session("eps") = Me.txtEps.Text
                    Session("afp") = Me.txtAfp.Text
                    Session("arl") = Me.txtArl.Text
                    Session("ddlOriEnfermedad") = Me.ddlOriEnfermedad.Text
                    Session("ddlTipoContin") = Me.ddlTipoContin.Text
                    Session("ddlTipoAte") = Me.ddlTipoAte.Text
                    Session("ddlTramite") = Me.ddlTramite.Text
                    Session("ddlProrroga") = Me.ddlProrroga.Text
                    Session("numIdenMedico") = Me.txtNumIdenMedico.Text
                    Session("nomMedico") = Me.txtNomMedico.Text
                    Session("rMMedico") = Me.txtRMMedico.Text
                    Session("numTelMedico") = Me.txtNumTelMedico.Text
                    Session("numDocEnt") = Me.txtNumDocEnt.Text
                    Session("totalDocEnt") = documentos
                    Session("observacion") = Me.txtObservacion.Text
                    Session("valIncap") = Me.txtValIncap.Text
                    Session("numIncEps") = Me.txtNumIncEps.Text
                    Dim tramite As String = Request.QueryString.Item("tramite")
                    If tramite = "listadoCargaPagosN" Then
                        Session("ListadoRd") = "listadoCargaPagosN"
                        Response.Redirect("~/RegistrarEmpleados.aspx?regIncapInterac=si", False)
                    Else
                        Response.Redirect("~/RegistrarEmpleados.aspx?regIncapInterac=si", False)
                    End If

                ElseIf empConsul > 0 And empNitConsul <= 0 Then
                    reportarAdvertencia("Empleado existe pero esta con otro nit.")
                ElseIf empConsul > 0 And empNitConsul > 0 Then
                    sql = "SELECT NIT_EMPRESA,APELLIDOS_NOMBRES,CODEPS,CODAFP,CODARL FROM " & database & "..EMPLEADO" &
                        " WHERE NUMERO_IDENTIFICACION = '" & numeroIdentif & "' AND " &
                        " NIT_EMPRESA = '" & Me.txtNit.Text & "'"
                    ds = cls.CrearDS(sql)
                    nombre = ds.Tables(0).Rows(0).Item("APELLIDOS_NOMBRES")
                    Me.txtNombre.Text = nombre.ToString
                    eps = ds.Tables(0).Rows(0).Item("CODEPS")
                    afp = ds.Tables(0).Rows(0).Item("CODAFP")
                    arl = ds.Tables(0).Rows(0).Item("CODARL")
                    sql = "SELECT upper(NOMBRE_EPS) as NOMBRE_EPS FROM " & database & "..EPSS " &
                        " WHERE EPS ='" & eps & "'"
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows.Count <> 0 Then
                        eps = ds.Tables(0).Rows(0).Item("NOMBRE_EPS").ToString
                        Me.txtEps.Text = eps.ToString
                    End If
                    sql = "SELECT upper(NOMBRE_AFP) as NOMBRE_AFP FROM " & database & "..AFPS " &
                        " WHERE AFP ='" & afp & "'"
                    ds = cls.CrearDS(sql)
                    afp = ds.Tables(0).Rows(0).Item("NOMBRE_AFP").ToString
                    Me.txtAfp.Text = afp.ToString
                    sql = "SELECT upper(NOMBRE_ARL) NOMBRE_ARL FROM " & database & "..ARLS " &
                        " WHERE ARL ='" & arl & "'"
                    ds = cls.CrearDS(sql)
                    arl = ds.Tables(0).Rows(0).Item("NOMBRE_ARL").ToString
                    Me.txtArl.Text = arl.ToString
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub Fecha_Inici_Fin_Changed(sender As Object, ByVal e As EventArgs)
        Try
            Dim fechaInicio As DateTime
            Dim fechaFinal As DateTime
            Me.errorFecInicia.Text = ""
            If Me.txtFecInicia.Text = "" Or Me.txtFecFinal.Text = "" Then
            Else
                If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) Then
                    If DateTime.TryParse(Me.txtFecFinal.Text, fechaFinal) Then
                        If fechaInicio <= fechaFinal Then
                            Dim diferencia As TimeSpan = fechaFinal - fechaInicio
                            Dim diferenciaEnDias As Integer = diferencia.Days + 1
                            Me.txtDiasInc.Text = diferenciaEnDias.ToString()
                        Else
                            Me.errorFecInicia.Text = "Fecha inicial debe ser menor"
                        End If
                    Else
                        reportarError("No se lograron convertir las fechas de inicio y fin")
                    End If
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub Fecha_Causacion_Changed(sender As Object, ByVal e As EventArgs)
        Try
            Dim fechaRecEmpr As DateTime
            Dim fechaCausacion As DateTime
            Me.errorFecCausacion.Text = ""
            If Me.txtFecRecEmp.Text = "" Or Me.txtFecCausacion.Text = "" Then
            Else
                If DateTime.TryParse(Me.txtFecRecEmp.Text, fechaRecEmpr) Then
                    If DateTime.TryParse(Me.txtFecCausacion.Text, fechaCausacion) Then
                        If fechaRecEmpr <= fechaCausacion Then
                            Me.errorFecCausacion.Text = ""
                        Else
                            Me.errorFecCausacion.Text = "Fecha rec. empresa debe ser menor"
                        End If
                    Else
                        reportarError("No se lograron convertir las fechas de inicio y fin")
                    End If
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
        Catch ex As Exception
            reportarErrorDos(ex.Message)
        End Try
    End Sub
    Protected Sub ddlOriEnfermedad_IndexChanged(sender As Object, e As EventArgs)
        Try
            If Me.ddlOriEnfermedad.SelectedValue = "Comun" Then
                sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD " &
                   " FROM " & database & "..ORIGEN_ENFERMEDADES ORDER BY ORIGEN_ENFERMEDAD "
                ds = cls.CrearDS(sql)
                Me.ddlOriEnfermedad.DataSource = ds
                Me.ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
                Me.ddlOriEnfermedad.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA " &
                    " FROM " & database & "..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA IN ('1','4','5','6')"
                ds = cls.CrearDS(sql)
                Me.ddlTipoContin.DataSource = ds
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_ATENCION " &
                    " FROM " & database & "..TIPOS_ATENCION "
                ds = cls.CrearDS(sql)
                Me.ddlTipoAte.DataSource = ds
                Me.ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
                Me.ddlTipoAte.DataBind()
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '1' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            ElseIf Me.ddlOriEnfermedad.SelectedValue = "Profesional" Then
                sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD " &
                   " FROM " & database & "..ORIGEN_ENFERMEDADES ORDER BY ORIGEN_ENFERMEDAD DESC"
                ds = cls.CrearDS(sql)
                Me.ddlOriEnfermedad.DataSource = ds
                Me.ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
                Me.ddlOriEnfermedad.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA " &
                    " FROM " & database & "..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA IN ('2','3')"
                ds = cls.CrearDS(sql)
                Me.ddlTipoContin.DataSource = ds
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_ATENCION " &
                    " FROM " & database & "..TIPOS_ATENCION "
                ds = cls.CrearDS(sql)
                Me.ddlTipoAte.DataSource = ds
                Me.ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
                Me.ddlTipoAte.DataBind()
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '1' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub ddlOriConting_IndexChanged(sender As Object, e As EventArgs)
        Try
            If Me.ddlTipoContin.SelectedValue = "Maternidad" Then
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '2' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            ElseIf Me.ddlTipoContin.SelectedValue = "Paternidad" Then
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '3' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            Else
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '1' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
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
            Dim numIdPago As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(1)
            Session("numRadicado") = numRadicado
            Session("numIdPago") = numIdPago
            Response.Redirect("~/RegistrarAjusteIncapacidad.aspx?", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones empleado"
    Private Sub cargardetalle()
        Try
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@NUMRAD", Session("numRadicado")))
            ds = cls.EjecutarSPConResultado("SP_DetalleRadicacion", parametros)
            If ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontró información de la radicación.")
                Exit Sub
            End If
            Dim row As DataRow = ds.Tables(0).Rows(0)
            Dim numRad As String = row("NUMRAD").ToString()
            Dim numRadicado As String = row("NO_RADICACION").ToString()
            Dim nitEmpresa As String = row("NIT").ToString()
            Dim numIdentificacion As String = row("NUMERO_IDENTIFICACION").ToString()
            Dim nombre As String = If(IsDBNull(row("APELLIDOS_NOMBRES")), "", row("APELLIDOS_NOMBRES").ToString())
            Dim fecFF As Date = CDate(row("FECHA_RECEPCION"))
            Dim fecRecEmp As Date = CDate(row("FECRECEMP"))
            Dim fecInicia As Date = CDate(row("FECHA_INICIO_INCAPACIDAD"))
            Dim fecFinal As Date = CDate(row("FECHA_FIN_INCAPACIDAD"))
            Dim diasIncapacidad As String = row("DIAS_INCAPACIDAD").ToString()
            Dim fecCausacion As Date = CDate(row("FECCAU"))
            Dim diagnostico As String = If(IsDBNull(row("DIAGNOSTICO_DESCRIPCION")), "", row("DIAGNOSTICO_DESCRIPCION").ToString())
            Dim origenEnfermedad As String = row("ORIGEN_ENFERMEDAD").ToString()
            Dim tipoContingencia As String = row("TIPO_CONTINGENCIA").ToString()
            Dim tipoAtencion As String = row("TIPO_ATENCION").ToString()
            Dim tramite As String = row("TRAMITE").ToString()
            Dim prorroga As String = row("PRORGA").ToString()
            Dim numIdentiMedico As String = row("TXTMEDNUMIDE").ToString()
            Dim nombreMedico As String = row("TXTMEDNOM").ToString()
            Dim rmMedico As String = row("TXTMEDRM").ToString()
            Dim telMedico As String = row("TXTMEDTELCTO").ToString()
            Dim numIncapEps As String = row("TXTNUMINCEPS").ToString()
            Dim observaciones As String = row("OBSERV").ToString()
            Dim valorIncap As String = row("VALINC").ToString()
            Dim numDocumentos As String = row("TOTAL_DOCUMENTOS_ENTREGADOS").ToString()
            Dim estadoIncapacidad As String = row("ESTADO_INCAPACIDAD").ToString()
            Dim fecIncEps As Date = If(IsDBNull(row("FECINCEPS")), Date.MinValue, CDate(row("FECINCEPS")))
            Dim fecCamSistem As Date = If(IsDBNull(row("FECACTEST")), Date.MinValue, CDate(row("FECACTEST")))
            Dim eps As String = "No encontrada"
            If ds.Tables.Count > 1 AndAlso ds.Tables(1).Rows.Count > 0 Then
                eps = ds.Tables(1).Rows(0)("NOMBRE_EPS").ToString()
            End If
            Dim afp As String = ""
            If ds.Tables.Count > 2 AndAlso ds.Tables(2).Rows.Count > 0 Then
                afp = ds.Tables(2).Rows(0)("NOMBRE_AFP").ToString()
            End If
            Dim arl As String = ""
            If ds.Tables.Count > 3 AndAlso ds.Tables(3).Rows.Count > 0 Then
                arl = ds.Tables(3).Rows(0)("NOMBRE_ARL").ToString()
            End If
            If ds.Tables.Count > 4 AndAlso ds.Tables(4).Rows.Count > 0 Then
                Dim documentos As String = ds.Tables(4).Rows(0)("DOCUMENTO_ANEXO").ToString()
                Dim numDocus As String() = documentos.Split(New Char() {","c}, StringSplitOptions.RemoveEmptyEntries)
                For Each docu As String In numDocus
                    Select Case docu
                        Case "1" : Me.checkIncapacidad.Checked = True
                        Case "2" : Me.checkHisClinica.Checked = True
                        Case "3" : Me.checkFotocCedula.Checked = True
                        Case "4" : Me.checkCerRecNacido.Checked = True
                        Case "5" : Me.checkRegCivNacido.Checked = True
                        Case "7" : Me.checkOtros.Checked = True
                    End Select
                Next
            End If
            CargarCatalogosDetalle(origenEnfermedad, tipoContingencia, tipoAtencion, tramite)
            Me.txtNumRadicado.Text = numRadicado
            Me.txtNit.Text = nitEmpresa
            Me.txtNumIdentificacion.Text = numIdentificacion
            Me.txtNombre.Text = nombre
            Me.txtFecFF.Text = fecFF.ToString("yyyy-MM-dd")
            Me.txtFecRecEmp.Text = fecRecEmp.ToString("yyyy-MM-dd")
            Me.txtFecInicia.Text = fecInicia.ToString("yyyy-MM-dd")
            Me.txtFecFinal.Text = fecFinal.ToString("yyyy-MM-dd")
            Me.txtDiasInc.Text = diasIncapacidad
            Me.txtFecCausacion.Text = fecCausacion.ToString("yyyy-MM-dd")
            If fecCamSistem <> Date.MinValue Then
                Me.txtFecCamSis.Text = fecCamSistem.ToString("yyyy-MM-dd")
            End If
            Me.ddlDiagnostico.Text = diagnostico
            Me.txtEps.Text = eps
            Me.txtAfp.Text = afp
            Me.txtArl.Text = arl
            Me.ddlProrroga.Text = prorroga
            Me.txtNumIdenMedico.Text = numIdentiMedico
            Me.txtNomMedico.Text = nombreMedico
            Me.txtRMMedico.Text = rmMedico
            Me.txtNumTelMedico.Text = telMedico
            Me.txtNumDocEnt.Text = numDocumentos
            Me.txtObservacion.Text = observaciones
            Me.txtValIncap.Text = valorIncap
            Me.txtNumIncEps.Text = numIncapEps
            Me.hdfNumRad.Value = numRad
            Me.hdfNumRadicado.Value = numRadicado
            Me.hdfEstadoIncapacidad.Value = estadoIncapacidad
            If estadoIncapacidad = "1" Then
                Me.txtFecRadEps.Text = ""
            ElseIf fecIncEps <> Date.MinValue Then
                Me.txtFecRadEps.Text = fecIncEps.ToString("yyyy-MM-dd")
            End If
            Me.btnRegistrar.Text = "Registrar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnPendiente.Visible = False
            Me.txtNumRadicado.Enabled = False
            Me.txtNumIdentificacion.Enabled = False
            Me.txtNumIncEps.Enabled = True
            Me.txtFecRadEps.Enabled = True
            ProcesarTramiteEspecifico(row)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub CargarCatalogosDetalle(origenEnf As String, tipoCont As String, tipoAte As String, tram As String)
        Try
            Dim parametros As New List(Of SqlParameter)()
            parametros.Clear()
            parametros.Add(New SqlParameter("@TipoCatalogo", "ORIGEN_ENFERMEDAD"))
            parametros.Add(New SqlParameter("@OrigenEnfermedad", Convert.ToInt32(origenEnf)))
            Dim dsOrigen = cls.EjecutarSPConResultado("SP_ObtenerCatalogos", parametros)
            Me.ddlOriEnfermedad.DataSource = dsOrigen
            Me.ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
            Me.ddlOriEnfermedad.DataBind()
            If tipoCont = "1" Or tipoCont = "4" Or tipoCont = "5" Or tipoCont = "6" Then
                parametros.Clear()
                parametros.Add(New SqlParameter("@TipoCatalogo", "TIPO_CONTINGENCIA_GRUPO1"))
                parametros.Add(New SqlParameter("@TipoContingencia", Convert.ToInt32(tipoCont)))
                Dim dsCont = cls.EjecutarSPConResultado("SP_ObtenerCatalogos", parametros)
                Me.ddlTipoContin.DataSource = dsCont
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
                Dim tipoTramite As String = "TRAMITE_TIPO1"
                If tipoCont = "5" Then tipoTramite = "TRAMITE_TIPO2"
                If tipoCont = "6" Then tipoTramite = "TRAMITE_TIPO3"
                parametros.Clear()
                parametros.Add(New SqlParameter("@TipoCatalogo", tipoTramite))
                parametros.Add(New SqlParameter("@Tramite", Convert.ToInt32(tram)))
                Dim dsTram = cls.EjecutarSPConResultado("SP_ObtenerCatalogos", parametros)
                Me.ddlTramite.DataSource = dsTram
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            ElseIf tipoCont = "2" Or tipoCont = "3" Then
                parametros.Clear()
                parametros.Add(New SqlParameter("@TipoCatalogo", "TIPO_CONTINGENCIA_GRUPO2"))
                parametros.Add(New SqlParameter("@TipoContingencia", Convert.ToInt32(tipoCont)))
                Dim dsCont = cls.EjecutarSPConResultado("SP_ObtenerCatalogos", parametros)
                Me.ddlTipoContin.DataSource = dsCont
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
                parametros.Clear()
                parametros.Add(New SqlParameter("@TipoCatalogo", "TRAMITE_TIPO1"))
                parametros.Add(New SqlParameter("@Tramite", Convert.ToInt32(tram)))
                Dim dsTram = cls.EjecutarSPConResultado("SP_ObtenerCatalogos", parametros)
                Me.ddlTramite.DataSource = dsTram
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            End If
            parametros.Clear()
            parametros.Add(New SqlParameter("@TipoCatalogo", "TIPO_ATENCION"))
            parametros.Add(New SqlParameter("@TipoAtencion", Convert.ToInt32(tipoAte)))
            Dim dsAte = cls.EjecutarSPConResultado("SP_ObtenerCatalogos", parametros)
            Me.ddlTipoAte.DataSource = dsAte
            Me.ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
            Me.ddlTipoAte.DataBind()
        Catch ex As Exception
            reportarError("Error cargando catálogos: " & ex.Message)
        End Try
    End Sub
    Private Sub ProcesarTramiteEspecifico(mainRow As DataRow)
        Try
            Dim tramite As String = Request.QueryString.Item("tramite")
            Dim parametros As New List(Of SqlParameter)()
            Select Case tramite
                Case "devuelta"
                    Dim sqlObservDevol As String = "SELECT CAUDEV, OBSERV FROM " & database & "..RTAEPS " &
                                    " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                    Dim dsObservDevol As DataSet = cls.CrearDS(sqlObservDevol)

                    Dim caudevActual As String = ""
                    If dsObservDevol IsNot Nothing AndAlso dsObservDevol.Tables.Count > 0 AndAlso dsObservDevol.Tables(0).Rows.Count > 0 Then
                        Me.txtObservacionesUno.Text = If(IsDBNull(dsObservDevol.Tables(0).Rows(0)("OBSERV")), "", dsObservDevol.Tables(0).Rows(0)("OBSERV").ToString())
                        caudevActual = If(IsDBNull(dsObservDevol.Tables(0).Rows(0)("CAUDEV")), "", dsObservDevol.Tables(0).Rows(0)("CAUDEV").ToString().Trim())
                    End If

                    Dim filtroActual As String = ""
                    If caudevActual <> "" AndAlso caudevActual.All(AddressOf Char.IsDigit) Then
                        filtroActual = " OR CODDEV = '" & caudevActual & "'"
                    End If

                    Dim sqlCausales As String =
                    "SELECT CODDEV, CONCAT(CAST(CODDEV AS VARCHAR(5)), ' - ', DESDEV) AS DESDEV " &
                    "FROM " & database & "..TIPOSDEV " &
                    "WHERE ACTIVOS = '1'" & filtroActual & " " &
                    "ORDER BY CASE WHEN CODDEV = '" & If(caudevActual = "", "-1", caudevActual) & "' THEN 0 ELSE 1 END, CODDEV"

                    Dim dsCausales As DataSet = cls.CrearDS(sqlCausales)
                    Me.ddlCausalDevol.DataSource = dsCausales
                    Me.ddlCausalDevol.DataValueField = "CODDEV"
                    Me.ddlCausalDevol.DataTextField = "DESDEV"
                    Me.ddlCausalDevol.DataBind()
                Case "rechazada"
                    parametros.Clear()
                    parametros.Add(New SqlParameter("@TipoCatalogo", "CAUSALES_RECHAZO"))
                    Dim dsRec = cls.EjecutarSPConResultado("SP_ObtenerCatalogos", parametros)
                    Me.ddlCausalRechazo.DataSource = dsRec
                    Me.ddlCausalRechazo.DataValueField = "CODREC"
                    Me.ddlCausalRechazo.DataTextField = "DESREC"
                    Me.ddlCausalRechazo.DataBind()
                Case "listadoPagos", "listadoPagosTotales", "listadoEliminadas", "eliminar"
                    If Not IsDBNull(mainRow("NUMDIAREC")) Then Me.txtNumDiasRec.Text = mainRow("NUMDIAREC").ToString()
                    If Not IsDBNull(mainRow("VALAPR")) Then Me.txtValorAprobado.Text = mainRow("VALAPR").ToString()
                    If Not IsDBNull(mainRow("NUMAUTPAG")) Then Me.txtNumAutPago.Text = mainRow("NUMAUTPAG").ToString()
                    If Not IsDBNull(mainRow("FECCOB")) AndAlso mainRow("FECCOB").ToString() <> "" Then
                        Me.txtFechaCobro.Text = CDate(mainRow("FECCOB")).ToString("yyyy-MM-dd")
                    End If
                    If Not IsDBNull(mainRow("OBSERV_RTAEPS")) Then Me.txtObservacionesTres.Text = mainRow("OBSERV_RTAEPS").ToString()
                    If mainRow.Table.Columns.Contains("NUMCOMPAG") AndAlso Not IsDBNull(mainRow("NUMCOMPAG")) AndAlso mainRow("NUMCOMPAG").ToString() <> "" Then
                        Me.txtNumComproPago.Text = mainRow("NUMCOMPAG").ToString()
                    Else
                        Me.txtNumComproPago.Text = ""
                    End If
                    If mainRow.Table.Columns.Contains("FECPAG") AndAlso Not IsDBNull(mainRow("FECPAG")) AndAlso mainRow("FECPAG").ToString() <> "" Then
                        Me.txtFechaPagoLis.Text = CDate(mainRow("FECPAG")).ToString("yyyy-MM-dd")
                    Else
                        Me.txtFechaPagoLis.Text = ""
                    End If
                    If ds.Tables.Count > 5 Then
                        If ds.Tables(5).Rows.Count = 0 Then
                            reportarAdvertenciaDos("No existe ningún pago en la incapacidad: " & Me.hdfNumRadicado.Value)
                        End If
                        grdConfi.DataSource = ds.Tables(5)
                        grdConfi.DataBind()
                        grdConfi.Visible = True
                    End If
                Case "listadoAutorizadasSinPago"
                    If Not IsDBNull(mainRow("OBSERV_RTAEPS")) Then
                        Me.txtObservacionesTres.Text = mainRow("OBSERV_RTAEPS").ToString()
                    End If
                Case "listadoIncapTotales"
                    Me.txtNumRadicado.Enabled = True
            End Select
        Catch ex As Exception
            reportarError("Error procesando trámite: " & ex.Message)
        End Try
    End Sub
    Private Sub cargarDetalleRegNueEmpl()
        Try
            Dim eps As String
            Dim afp As String
            Dim arl As String
            Dim nombre As String
            sql = "SELECT APELLIDOS_NOMBRES,CODEPS,CODAFP,CODARL FROM " & database & "..EMPLEADO " &
                " WHERE NUMERO_IDENTIFICACION = '" & Session("cc") & "'"
            ds = cls.CrearDS(sql)
            nombre = ds.Tables(0).Rows(0).Item("APELLIDOS_NOMBRES")
            eps = ds.Tables(0).Rows(0).Item("CODEPS")
            afp = ds.Tables(0).Rows(0).Item("CODAFP")
            arl = ds.Tables(0).Rows(0).Item("CODARL")
            sql = "SELECT TOP 1 EP.NOMBRE_EPS AS NOMBRE_EPS FROM " & database & "..EPSS EP " &
                "INNER JOIN " & database & "..HISTORICO_EPSS ON EP.EPS = CODEPS WHERE NUM_IDENTIFICACION_EMPLEADO = '" &
                Session("cc") & "' AND ESTADO = '1'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                eps = ds.Tables(0).Rows(0).Item("NOMBRE_EPS").ToString
                Me.txtEps.Text = eps
            End If
            sql = "SELECT NOMBRE_AFP FROM " & database & "..AFPS " &
                " WHERE AFP ='" & afp & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                afp = ds.Tables(0).Rows(0).Item("NOMBRE_AFP").ToString
                Me.txtAfp.Text = afp
            End If
            sql = "SELECT NOMBRE_ARL FROM " & database & "..ARLS " &
                " WHERE ARL ='" & arl & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                arl = ds.Tables(0).Rows(0).Item("NOMBRE_ARL").ToString
                Me.txtArl.Text = arl
            End If
            sql = "SELECT DIADES FROM " & database & "..DIAGNOSTICOS ORDER BY " &
                " CASE WHEN DIADES = '" & Session("diagnostico") &
                " ' THEN 0 ELSE 1 END, DIADES ASC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                Me.ddlDiagnostico.DataSource = ds
                Me.ddlDiagnostico.DataTextField = "DIADES"
                Me.ddlDiagnostico.DataBind()
            End If
            sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES ORDER BY " &
                " CASE WHEN DESCRIPCION_ORIGEN_ENFERMEDAD = '" & Session("ddlOriEnfermedad") &
                " ' THEN 0 ELSE 1 END, DESCRIPCION_ORIGEN_ENFERMEDAD ASC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                Me.ddlOriEnfermedad.DataSource = ds
                Me.ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
                Me.ddlOriEnfermedad.DataBind()
            End If
            sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS ORDER BY " &
                " CASE WHEN DESCRIPCION_TIPO_CONTINGENCIA = '" & Session("ddlTipoContin") &
                " ' THEN 0 ELSE 1 END, DESCRIPCION_TIPO_CONTINGENCIA ASC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                Me.ddlTipoContin.DataSource = ds
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
            End If
            sql = "SELECT DESCRIPCION_TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION ORDER BY " &
                " CASE WHEN DESCRIPCION_TIPO_ATENCION = '" & Session("ddlTipoAte") &
                " ' THEN 0 ELSE 1 END, DESCRIPCION_TIPO_ATENCION ASC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                Me.ddlTipoAte.DataSource = ds
                Me.ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
                Me.ddlTipoAte.DataBind()
            End If
            sql = "SELECT DESCRIPCION_TRAMITE FROM " & database & "..TRAMITES ORDER BY " &
                " CASE WHEN DESCRIPCION_TRAMITE = '" & Session("ddlTramite") &
                " ' THEN 0 ELSE 1 END, DESCRIPCION_TRAMITE ASC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            End If
            Try
                Dim documentos As String = Session("totalDocEnt")
                If documentos <> "" Then
                    Dim numDocus As String() = documentos.Split(New Char() {","c}, StringSplitOptions.RemoveEmptyEntries)
                    For Each docu As String In numDocus
                        Select Case docu
                            Case "1"
                                Me.checkIncapacidad.Checked = True
                            Case "2"
                                Me.checkHisClinica.Checked = True
                            Case "3"
                                Me.checkFotocCedula.Checked = True
                            Case "4"
                                Me.checkCerRecNacido.Checked = True
                            Case "5"
                                Me.checkRegCivNacido.Checked = True
                            Case "7"
                                Me.checkOtros.Checked = True
                        End Select
                    Next
                End If
            Catch ex As Exception
            End Try
            Me.txtNumRadicado.Text = Session("noRadic")
            Me.txtNit.Text = Session("nitSel")
            Me.txtNumIdentificacion.Text = Session("cc")
            Me.txtNombre.Text = nombre
            Me.txtFecFF.Text = Session("fecFF")
            Me.txtFecRecEmp.Text = Session("fecRecEmp")
            Me.txtFecInicia.Text = Session("fecInicia")
            Me.txtFecFinal.Text = Session("fecFinal")
            Me.txtDiasInc.Text = Session("diasInc")
            Me.txtFecCausacion.Text = Session("fecCausacion")
            Me.ddlProrroga.Text = Session("ddlProrroga")
            Me.txtNumIdenMedico.Text = Session("numIdenMedico")
            Me.txtNomMedico.Text = Session("nomMedico")
            Me.txtRMMedico.Text = Session("rMMedico")
            Me.txtNumTelMedico.Text = Session("numTelMedico")
            Me.txtNumDocEnt.Text = Session("numDocEnt")
            Me.txtObservacion.Text = Session("observacion")
            Me.txtValIncap.Text = Session("valIncap")
            Me.txtNumIncEps.Text = Session("numIncEps")
            Me.hdfNumRad.Value = 0
            Me.hdfNumRadicado.Value = "0"
            Me.hdfEstadoIncapacidad.Value = 0
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.txtNumIncEps.Enabled = False
            Me.txtFecRadEps.Enabled = False
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub bloquearCampos()
        Me.txtNumRadicado.Enabled = False
        Me.txtNit.Enabled = False
        Me.txtNumIdentificacion.Enabled = False
        Me.txtNombre.Enabled = False
        Me.txtFecFF.Enabled = False
        Me.txtFecRecEmp.Enabled = False
        Me.txtFecInicia.Enabled = False
        Me.txtFecFinal.Enabled = False
        Me.txtDiasInc.Enabled = False
        Me.txtFecCausacion.Enabled = False
        Me.ddlDiagnostico.Enabled = False
        Me.txtEps.Enabled = False
        Me.txtAfp.Enabled = False
        Me.txtArl.Enabled = False
        Me.ddlOriEnfermedad.Enabled = False
        Me.ddlTipoContin.Enabled = False
        Me.ddlTipoAte.Enabled = False
        Me.ddlTramite.Enabled = False
        Me.ddlProrroga.Enabled = False
        Me.txtNumIdenMedico.Enabled = False
        Me.txtNomMedico.Enabled = False
        Me.txtRMMedico.Enabled = False
        Me.txtNumTelMedico.Enabled = False
        Me.txtNumIncEps.Enabled = False
        Me.txtNumDocEnt.Enabled = False
        Me.txtObservacion.Enabled = False
        Me.txtValIncap.Enabled = False
        Me.lblFecRadEps.Enabled = False
        Me.checkIncapacidad.Enabled = False
        Me.checkHisClinica.Enabled = False
        Me.checkFotocCedula.Enabled = False
        Me.checkCerRecNacido.Enabled = False
        Me.checkRegCivNacido.Enabled = False
        Me.checkOtros.Enabled = False
        Me.txtFecRadEps.Enabled = False
        Me.lblCausalDevol.Visible = False
        Me.ddlCausalDevol.Visible = False
        Me.lblObservacionesUno.Visible = False
        Me.txtObservacionesUno.Visible = False
        Me.errorCausalDevol.Visible = False
        Me.errorObservacionesUno.Visible = False
        Me.lblCausalRechazo.Visible = False
        Me.ddlCausalRechazo.Visible = False
        Me.lblOservacionesDos.Visible = False
        Me.txtOservacionesDos.Visible = False
        Me.errorCausalRechazo.Visible = False
        Me.errorOservacionesDos.Visible = False
        Me.lblNumDiasRec.Visible = False
        Me.txtNumDiasRec.Visible = False
        Me.lblValorAprobado.Visible = False
        Me.txtValorAprobado.Visible = False
        Me.lblNumAutPago.Visible = False
        Me.txtNumAutPago.Visible = False
        Me.lblFechaCobro.Visible = False
        Me.txtFechaCobro.Visible = False
        Me.lblObservacionesTres.Visible = False
        Me.txtObservacionesTres.Visible = False
        Me.errorNumDiasRec.Visible = False
        Me.errorValorAprobado.Visible = False
        Me.errorNumAutPago.Visible = False
        Me.errorFechaCobro.Visible = False
        Me.errorObservacionesTres.Visible = False
    End Sub
    Private Sub cargarTramite()
        Try
            bloquearCampos()
            Me.txtObservacion.Enabled = True
            Me.txtFecRadEps.Enabled = True
            Me.txtNumIncEps.Enabled = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarDevuelta()
        Try
            bloquearCampos()
            Me.lblCausalDevol.Visible = True
            Me.ddlCausalDevol.Visible = True
            Me.lblObservacionesUno.Visible = True
            Me.txtObservacionesUno.Visible = True
            Me.errorCausalDevol.Visible = True
            Me.errorObservacionesUno.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
            Me.btnRegistrar.OnClientClick = "return mostrarModalConfirmacionDevolucion();"
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarRechazo()
        Try
            bloquearCampos()
            Me.lblCausalRechazo.Visible = True
            Me.ddlCausalRechazo.Visible = True
            Me.lblOservacionesDos.Visible = True
            Me.txtOservacionesDos.Visible = True
            Me.errorCausalRechazo.Visible = True
            Me.errorOservacionesDos.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarAutorizaPago()
        Try
            bloquearCampos()
            Me.lblNumDiasRec.Visible = True
            Me.txtNumDiasRec.Visible = True
            Me.lblValorAprobado.Visible = True
            Me.txtValorAprobado.Visible = True
            Me.lblNumAutPago.Visible = True
            Me.txtNumAutPago.Visible = True
            Me.lblFechaCobro.Visible = True
            Me.txtFechaCobro.Visible = True
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.errorNumDiasRec.Visible = True
            Me.errorValorAprobado.Visible = True
            Me.errorNumAutPago.Visible = True
            Me.errorFechaCobro.Visible = True
            Me.errorObservacionesTres.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarAutorizaSinPago()
        Try
            bloquearCampos()
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.errorObservacionesTres.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoPago()
        Try
            bloquearCampos()
            grdConfi.Columns(9).Visible = False
            Me.lblNumDiasRec.Visible = True
            Me.txtNumDiasRec.Visible = True
            Me.txtNumDiasRec.Enabled = True
            Me.lblValorAprobado.Visible = True
            Me.txtValorAprobado.Visible = True
            Me.txtValorAprobado.Enabled = True
            Me.lblNumAutPago.Visible = True
            Me.txtNumAutPago.Visible = True
            Me.txtNumAutPago.Enabled = True
            Me.lblFechaCobro.Visible = True
            Me.txtFechaCobro.Visible = True
            Me.txtFechaCobro.Enabled = True
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.txtObservacionesTres.Enabled = True
            Me.lblNumComproPago.Visible = True
            Me.txtNumComproPago.Visible = True
            Me.lblFechaPagoLis.Visible = True
            Me.txtFechaPagoLis.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoPagoTotal()
        Try
            bloquearCampos()
            Me.lblNumDiasRec.Visible = False
            Me.txtNumDiasRec.Visible = False
            Me.lblValorAprobado.Visible = False
            Me.txtValorAprobado.Visible = False
            Me.lblNumAutPago.Visible = False
            Me.txtNumAutPago.Visible = False
            Me.lblFechaCobro.Visible = False
            Me.txtFechaCobro.Visible = False
            Me.lblObservacionesTres.Visible = False
            Me.txtObservacionesTres.Visible = False
            Me.lblNumComproPago.Visible = False
            Me.txtNumComproPago.Visible = False
            Me.lblFechaPagoLis.Visible = False
            Me.txtFechaPagoLis.Visible = False
            Me.btnRegistrar.Visible = False
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegisNuevo.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub cargarListadoReenviadas()
        Try
            bloquearCampos()
            Me.lblCausalDevol.Visible = True
            Me.ddlCausalDevol.Visible = True
            Me.lblObservacionesUno.Visible = True
            Me.txtObservacionesUno.Visible = True
            Me.errorCausalDevol.Visible = True
            Me.errorObservacionesUno.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True

            sql = "SELECT CAUDEV, OBSERV FROM " & database & "..RTAEPS " &
          " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = ds.Tables(0).Rows(0)
                Me.txtObservacionesUno.Text = If(IsDBNull(row("OBSERV")), "", row("OBSERV").ToString())
                Dim caudevActual As String = If(IsDBNull(row("CAUDEV")), "", row("CAUDEV").ToString().Trim())

                ' --- Filtro: solo ACTIVOS='1' + la causal actual aunque esté inactiva ---
                Dim filtroActual As String = ""
                If Not String.IsNullOrWhiteSpace(caudevActual) Then
                    filtroActual = " OR CODDEV = '" & caudevActual.Replace("'", "''") & "'"
                End If

                sql = "SELECT CODDEV, CONCAT(CAST(CODDEV AS VARCHAR(5)), ' - ', DESDEV) AS DESDEV " &
                  "FROM " & database & "..TIPOSDEV " &
                  "WHERE ACTIVOS = '1'" & filtroActual & " " &
                  "ORDER BY CASE WHEN CODDEV = '" & caudevActual.Replace("'", "''") & "' THEN 0 ELSE 1 END, CODDEV"

                ds = cls.CrearDS(sql)
                Me.ddlCausalDevol.DataSource = ds
                Me.ddlCausalDevol.DataValueField = "CODDEV"
                Me.ddlCausalDevol.DataTextField = "DESDEV"
                Me.ddlCausalDevol.DataBind()

                ' Preseleccionar la causal actual si existe en la lista
                If Not String.IsNullOrWhiteSpace(caudevActual) Then
                    Dim item As System.Web.UI.WebControls.ListItem = Me.ddlCausalDevol.Items.FindByValue(caudevActual)
                    If item IsNot Nothing Then
                        Me.ddlCausalDevol.ClearSelection()
                        item.Selected = True
                    End If
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarlistadoIncapTotales()
        Try
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarlistadoRepetidas()
        Try
            Dim numRadicado As String
            Dim nitEmpresa As String
            Dim numIdentificacion As String
            Dim nombre As String
            Dim fecFF As Date
            Dim fecRecEmp As Date
            Dim fecInicia As Date
            Dim fecFinal As Date
            Dim diasIncapacidad As String
            Dim fecCausacion As Date
            Dim diagnostico As String
            Dim eps As String
            Dim afp As String
            Dim arl As String
            Dim origenEnfermedad As String
            Dim tipoContingencia As String
            Dim tipoAtencion As String
            Dim tramite As String
            Dim prorroga As String
            Dim numIdentiMedico As String
            Dim nombreMedico As String
            Dim rmMedico As String
            Dim telMedico As String
            Dim numIncapEps As String
            Dim observaciones As String
            Dim valorIncap As String
            Dim numDocumentos As String
            Dim estadoIncapacidad As String
            sql = "SELECT *" &
                " FROM " & database & "..RADICACIONES_REPETIDAS " &
                " WHERE NIT = '" & Session("nit") & "' AND " &
                " NO_RADICACION = '" & Session("numRadicado") & "'"
            ds = cls.CrearDS(sql)
            numRadicado = ds.Tables(0).Rows(0).Item("NO_RADICACION")
            nitEmpresa = ds.Tables(0).Rows(0).Item("NIT")
            numIdentificacion = ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION")
            fecFF = CDate(ds.Tables(0).Rows(0).Item("FECHA_RECEPCION"))
            fecRecEmp = CDate(ds.Tables(0).Rows(0).Item("FECRECEMP"))
            fecInicia = CDate(ds.Tables(0).Rows(0).Item("FECHA_INICIO_INCAPACIDAD"))
            fecFinal = CDate(ds.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"))
            diasIncapacidad = ds.Tables(0).Rows(0).Item("DIAS_INCAPACIDAD")
            fecCausacion = CDate(ds.Tables(0).Rows(0).Item("FECCAU"))
            diagnostico = ds.Tables(0).Rows(0).Item("DIAGNOSTICO")
            origenEnfermedad = ds.Tables(0).Rows(0).Item("ORIGEN_ENFERMEDAD")
            tipoContingencia = ds.Tables(0).Rows(0).Item("TIPO_CONTINGENCIA")
            tipoAtencion = ds.Tables(0).Rows(0).Item("TIPO_ATENCION")
            tramite = ds.Tables(0).Rows(0).Item("TRAMITE")
            prorroga = ds.Tables(0).Rows(0).Item("PRORGA")
            numIdentiMedico = ds.Tables(0).Rows(0).Item("TXTMEDNUMIDE")
            nombreMedico = ds.Tables(0).Rows(0).Item("TXTMEDNOM")
            rmMedico = ds.Tables(0).Rows(0).Item("TXTMEDRM")
            telMedico = ds.Tables(0).Rows(0).Item("TXTMEDTELCTO")
            numIncapEps = ds.Tables(0).Rows(0).Item("TXTNUMINCEPS")
            observaciones = ds.Tables(0).Rows(0).Item("OBSERV")
            valorIncap = ds.Tables(0).Rows(0).Item("VALINC").ToString()
            numDocumentos = ds.Tables(0).Rows(0).Item("TOTAL_DOCUMENTOS_ENTREGADOS").ToString()
            estadoIncapacidad = ds.Tables(0).Rows(0).Item("ESTADO_INCAPACIDAD").ToString()
            sql = "SELECT APELLIDOS_NOMBRES,CODEPS,CODAFP,CODARL FROM " & database & "..EMPLEADO " &
                " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                nombre = ds.Tables(0).Rows(0).Item("APELLIDOS_NOMBRES")
                eps = ds.Tables(0).Rows(0).Item("CODEPS")
                afp = ds.Tables(0).Rows(0).Item("CODAFP")
                arl = ds.Tables(0).Rows(0).Item("CODARL")
            Else
                nombre = "EMPLEADO NO REGISTRADO"
                eps = "99"
                afp = "99"
                arl = "99"
            End If
            sql = "SELECT NOMBRE_EPS FROM " & database & "..EPSS " &
                " WHERE EPS ='" & eps & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                eps = ds.Tables(0).Rows(0).Item("NOMBRE_EPS").ToString
            End If
            sql = "SELECT NOMBRE_AFP FROM " & database & "..AFPS " &
                " WHERE AFP ='" & afp & "'"
            ds = cls.CrearDS(sql)
            afp = ds.Tables(0).Rows(0).Item("NOMBRE_AFP").ToString
            sql = "SELECT NOMBRE_ARL FROM " & database & "..ARLS " &
                " WHERE ARL ='" & arl & "'"
            ds = cls.CrearDS(sql)
            arl = ds.Tables(0).Rows(0).Item("NOMBRE_ARL").ToString
            sql = "SELECT DIADES FROM " & database & "..DIAGNOSTICOS" &
                            " WHERE DIAGNOSTICO = '" & diagnostico & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                diagnostico = ds.Tables(0).Rows(0)("DIADES").ToString()
            Else
                diagnostico = "9999-Nombre Diagnostico no legible"
            End If
            sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES " &
                    " WHERE ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'"
            ds = cls.CrearDS(sql)
            origenEnfermedad = ds.Tables(0).Rows(0)("DESCRIPCION_ORIGEN_ENFERMEDAD").ToString()
            sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS " &
                    " WHERE TIPO_CONTINGENCIA = '" & tipoContingencia & "'"
            ds = cls.CrearDS(sql)
            tipoContingencia = ds.Tables(0).Rows(0)("DESCRIPCION_TIPO_CONTINGENCIA").ToString()
            sql = "SELECT DESCRIPCION_TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION" &
                    " WHERE TIPO_ATENCION = '" & tipoAtencion & "'"
            ds = cls.CrearDS(sql)
            tipoAtencion = ds.Tables(0).Rows(0)("DESCRIPCION_TIPO_ATENCION").ToString()
            sql = "SELECT DESCRIPCION_TRAMITE FROM " & database & "..TRAMITES" &
                    " WHERE TRAMITE = '" & tramite & "'"
            ds = cls.CrearDS(sql)
            tramite = ds.Tables(0).Rows(0)("DESCRIPCION_TRAMITE").ToString()
            Me.txtNumRadicado.Text = numRadicado
            Me.txtNit.Text = nitEmpresa
            Me.txtNumIdentificacion.Text = numIdentificacion
            Me.txtNombre.Text = nombre
            Me.txtFecFF.Text = fecFF.ToString("yyyy-MM-dd")
            Me.txtFecRecEmp.Text = fecRecEmp.ToString("yyyy-MM-dd")
            Me.txtFecInicia.Text = fecInicia.ToString("yyyy-MM-dd")
            Me.txtFecFinal.Text = fecFinal.ToString("yyyy-MM-dd")
            Me.txtDiasInc.Text = diasIncapacidad
            Me.txtFecCausacion.Text = fecCausacion.ToString("yyyy-MM-dd")
            Me.ddlDiagnostico.Text = diagnostico
            Me.txtEps.Text = eps
            Me.txtAfp.Text = afp
            Me.txtArl.Text = arl
            Me.ddlOriEnfermedad.Text = origenEnfermedad
            Me.ddlTipoContin.Text = tipoContingencia
            Me.ddlTipoAte.Text = tipoAtencion
            Me.ddlTramite.Text = tramite
            Me.ddlProrroga.Text = prorroga
            Me.txtNumIdenMedico.Text = numIdentiMedico
            Me.txtNomMedico.Text = nombreMedico
            Me.txtRMMedico.Text = rmMedico
            Me.txtNumTelMedico.Text = telMedico
            Me.txtNumIncEps.Text = numIncapEps
            Me.txtNumDocEnt.Text = numDocumentos
            Me.txtObservacion.Text = observaciones
            Me.txtValIncap.Text = valorIncap
            Me.hdfNumRadicado.Value = numRadicado
            Me.hdfEstadoIncapacidad.Value = estadoIncapacidad
            Me.btnRegistrar.Text = "Registrar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarlistadoAutorizadasSinPago()
        Try
            bloquearCampos()
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.errorObservacionesTres.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoEliminadas()
        Try
            bloquearCampos()
            Me.lblNumDiasRec.Visible = True
            Me.txtNumDiasRec.Visible = True
            Me.txtNumDiasRec.Enabled = False
            Me.lblValorAprobado.Visible = True
            Me.txtValorAprobado.Visible = True
            Me.txtValorAprobado.Enabled = False
            Me.lblNumAutPago.Visible = True
            Me.txtNumAutPago.Visible = True
            Me.txtNumAutPago.Enabled = False
            Me.lblFechaCobro.Visible = True
            Me.txtFechaCobro.Visible = True
            Me.txtFechaCobro.Enabled = False
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.txtObservacionesTres.Enabled = False
            Me.lblNumComproPago.Visible = True
            Me.txtNumComproPago.Visible = True
            Me.txtNumComproPago.Enabled = False
            Me.lblFechaPagoLis.Visible = True
            Me.txtFechaPagoLis.Visible = True
            Me.txtFechaPagoLis.Enabled = False
            Me.btnRegistrar.Visible = False
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegisNuevo.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarParaEliminar()
        Try
            bloquearCampos()
            Me.lblNumDiasRec.Visible = True
            Me.txtNumDiasRec.Visible = True
            Me.txtNumDiasRec.Enabled = False
            Me.lblValorAprobado.Visible = True
            Me.txtValorAprobado.Visible = True
            Me.txtValorAprobado.Enabled = False
            Me.lblNumAutPago.Visible = True
            Me.txtNumAutPago.Visible = True
            Me.txtNumAutPago.Enabled = False
            Me.lblFechaCobro.Visible = True
            Me.txtFechaCobro.Visible = True
            Me.txtFechaCobro.Enabled = False
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.txtObservacionesTres.Enabled = False
            Me.lblNumComproPago.Visible = True
            Me.txtNumComproPago.Visible = True
            Me.txtNumComproPago.Enabled = False
            Me.lblFechaPagoLis.Visible = True
            Me.txtFechaPagoLis.Visible = True
            Me.txtFechaPagoLis.Enabled = False
            Me.btnRegistrar.Visible = False
            Me.btnEliminar.Visible = True
            Me.btnPendiente.Visible = False
            Me.btnRegisNuevo.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoRechazadas()
        Try
            bloquearCampos()
            Me.lblCausalRechazo.Visible = True
            Me.ddlCausalRechazo.Visible = True
            Me.lblOservacionesDos.Visible = True
            Me.txtOservacionesDos.Visible = True
            Me.lblFecRtaEpsAct.Visible = True
            Me.txtFecRtaEpsAct.Visible = True
            Me.errorCausalRechazo.Visible = True
            Me.errorOservacionesDos.Visible = True
            Me.errorFecRtaEpsAct.Visible = True
            Me.btnRegistrar.Visible = False
            Me.btnEliminar.Visible = False
            Me.btnPendiente.Visible = False
            Me.btnRegresar.Visible = True
            Me.ddlCausalRechazo.Enabled = True
            Me.txtOservacionesDos.Enabled = False
            Me.txtFecRtaEpsAct.Enabled = False

            Dim sql1 As String = "SELECT CAUDEV, OBSERV, FECACTEST FROM " & database & "..RTAEPS " &
                     "WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
            Dim ds1 As DataSet = cls.CrearDS(sql1)

            If ds1 IsNot Nothing AndAlso ds1.Tables.Count > 0 AndAlso ds1.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = ds1.Tables(0).Rows(0)

                Me.txtOservacionesDos.Text = If(IsDBNull(row("OBSERV")), "", row("OBSERV").ToString())

                If Not IsDBNull(row("FECACTEST")) AndAlso row("FECACTEST").ToString() <> "" Then
                    Me.txtFecRtaEpsAct.Text = CDate(row("FECACTEST")).ToString("yyyy-MM-dd")
                Else
                    Me.txtFecRtaEpsAct.Text = ""
                End If

                Dim codRecActual As String = If(IsDBNull(row("CAUDEV")), "", row("CAUDEV").ToString().Trim())

                ' --- Consulta corregida: solo ACTIVOS='1' + la causal actual aunque esté inactiva ---
                Dim filtroActual As String = ""
                If Not String.IsNullOrWhiteSpace(codRecActual) Then
                    filtroActual = " OR CODREC = '" & codRecActual.Replace("'", "''") & "'"
                End If

                sql = "SELECT CODREC, CONCAT(CAST(CODREC AS VARCHAR(10)), ' - ', DESREC) AS DESREC " &
              "FROM " & database & "..TIPOSREC " &
              "WHERE ACTIVOS = '1'" & filtroActual & " " &
              "ORDER BY CASE WHEN CODREC = '" & codRecActual.Replace("'", "''") & "' THEN 0 ELSE 1 END, CODREC"

                Dim ds2 As DataSet = cls.CrearDS(sql)
                Me.ddlCausalRechazo.DataSource = ds2
                Me.ddlCausalRechazo.DataValueField = "CODREC"
                Me.ddlCausalRechazo.DataTextField = "DESREC"
                Me.ddlCausalRechazo.DataBind()

                ' Preseleccionar la causal actual si existe en la lista
                If Not String.IsNullOrWhiteSpace(codRecActual) Then
                    Dim item As System.Web.UI.WebControls.ListItem = Me.ddlCausalRechazo.Items.FindByValue(codRecActual)
                    If item IsNot Nothing Then
                        Me.ddlCausalRechazo.ClearSelection()
                        item.Selected = True
                    End If
                End If
            Else
                Throw New Exception("No se encontraron datos para el número de radicado.")
            End If

            Dim emailUsuario As String = If(Session("Email") IsNot Nothing, Session("Email").ToString(), "")
            If emailUsuario <> "" Then
                Dim sql3 As String = "SELECT IDPERFIL FROM " & database & "..USUARIOS WHERE EMAIL = '" & emailUsuario.Replace("'", "''") & "'"
                Dim ds3 As DataSet = cls.CrearDS(sql3)
                If ds3 IsNot Nothing AndAlso ds3.Tables.Count > 0 AndAlso ds3.Tables(0).Rows.Count > 0 Then
                    Dim Idperfil As String = ds3.Tables(0).Rows(0)("IDPERFIL").ToString()
                    Me.btnActualizar.Visible = (Idperfil = "1")
                Else
                    Me.btnActualizar.Visible = False
                End If
            Else
                Me.btnActualizar.Visible = False
            End If
        Catch ex As Exception
            reportarError("Error en cargarListadoRechazadas: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnActualizar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnActualizar.Click
        Try
            Dim Desrec As String = ObtenerCodigoRechazo()
            Dim sql As String = "UPDATE " & database & "..RTAEPS SET CAUDEV = '" & Desrec & "' WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
            cls.Ejecutar(sql)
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
    Private Sub ocultarMensajes()
        Try
            Me.lblError.Text = ""
            Me.lblError.Visible = False
            Me.imgError.Visible = False
            Me.lblAdvertencia.Text = ""
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
            Me.lblExito.Text = ""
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
    Private Sub inicializarErrorDos()
        Try
            Me.lblErrorDos.Visible = False
            Me.imgErrorDos.Visible = False
        Catch ex As Exception
            Me.lblErrorDos.Text = ex.Message
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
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
    Private Sub reportarAdvertenciaDos(ByVal pi_sMensaje As String)
        Try
            Me.lblAdvertenciaDos.Text = pi_sMensaje
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
        Catch ex As Exception
            Me.lblAdvertenciaDos.Text = ex.Message
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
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
    Private Sub inicializarAdvertenciaDos()
        Try
            Me.lblAdvertenciaDos.Visible = False
            Me.imgAdvertenciaDos.Visible = False
        Catch ex As Exception
            Me.lblAdvertenciaDos.Text = ex.Message
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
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
    Private Sub reportarExitoDos(ByVal pi_sMensaje As String)
        Try
            Me.lblExitoDos.Text = pi_sMensaje
            Me.lblExitoDos.Visible = True
            Me.imgExitoDos.Visible = True
        Catch ex As Exception
            Me.lblExitoDos.Text = ex.Message
            Me.lblExitoDos.Visible = True
            Me.imgExitoDos.Visible = True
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
    Private Sub inicializarExitoDos()
        Try
            Me.lblExitoDos.Visible = False
            Me.imgExitoDos.Visible = False
        Catch ex As Exception
            Me.lblExitoDos.Text = ex.Message
            Me.lblExitoDos.Visible = True
            Me.imgExitoDos.Visible = True
        End Try
    End Sub
#End Region
End Class