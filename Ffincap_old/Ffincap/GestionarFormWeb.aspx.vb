Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Threading.Tasks
Imports System.Web.UI.WebControls
Imports Azure
Imports Azure.Identity
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports iText.IO.Font.Constants
Imports iText.Kernel.Font
Imports iText.Kernel.Pdf
Imports iText.Kernel.Utils
Imports iText.Layout
Imports iText.Layout.Element
Imports iText.Layout.Properties
Imports Microsoft.Graph
Imports Microsoft.Graph.Models
Public Class GestionarFormWeb
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim azureFile As New AzureFile
    Dim mdIncap As New ModelIncapacidad
    Dim correo As New Correo
    Dim database As String = ConfigurationManager.ConnectionStrings("databaseAzure").ConnectionString
    Dim databaseo As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"
    Private _correoRemitente As String = ""



    ' ============================================================
    ' MÉTODO DE AUDITORÍA PARA REGISTRAR ACCIONES
    ' ============================================================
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
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@usuario", usuario))
            parametros.Add(New SqlParameter("@fecha", fechaHoy))
            parametros.Add(New SqlParameter("@cantidad", cantidad))
            cls.EjecutarConParametros(sqlAud, parametros)

        Catch ex As Exception
        End Try
    End Sub
#End Region
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            Session("dtDatos") = CrearTablaTemporal()
            BindGrid()
        End If
    End Sub
    Private Sub BindGrid()
        Dim dt As DataTable = CType(Session("dtDatos"), DataTable)
        GridView1.DataSource = dt
        GridView1.DataBind()
    End Sub
#Region "Acciones objetos"
    Protected Sub btnDescargarBD_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarBD.Click
        Try
            If String.IsNullOrWhiteSpace(txtFecDesde.Text) OrElse String.IsNullOrWhiteSpace(txtFecHasta.Text) Then
                Throw New Exception("Debe ingresar un rango de fechas válido.")
            End If
            Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
            Dim fechaIniSelec As Date = CDate(txtFecDesde.Text)
            Dim fechaFinSelec As Date = CDate(txtFecHasta.Text)
            Dim nit As String = ""
            Using cn As New SqlConnection(connectionString)
                cn.Open()
                Using cmd As New SqlCommand("SELECT NIT FROM EMPRESAS WHERE CODEMP=@CODEMP", cn)
                    cmd.Parameters.Add("@CODEMP", SqlDbType.VarChar, 20).Value = Session("empresa").ToString()
                    Dim r = cmd.ExecuteScalar()
                    If r Is Nothing Then Throw New Exception("No se encontró el NIT de la empresa.")
                    nit = r.ToString()
                End Using
            End Using
            Using cn As New SqlConnection(connectionString)
                cn.Open()
                Using cmdDelete As New SqlCommand("
            DELETE FROM RADICACIONES_RESULTADO_CARGA
            WHERE NIT = @NIT
              AND (CONVERT(DATE, FECHA_RECEPCION) < @FechaIni 
                   OR CONVERT(DATE, FECHA_RECEPCION) > @FechaFin)", cn)
                    cmdDelete.Parameters.Add("@NIT", SqlDbType.VarChar, 20).Value = nit
                    cmdDelete.Parameters.Add("@FechaIni", SqlDbType.Date).Value = fechaIniSelec
                    cmdDelete.Parameters.Add("@FechaFin", SqlDbType.Date).Value = fechaFinSelec
                    Dim registrosEliminados As Integer = cmdDelete.ExecuteNonQuery()
                    If registrosEliminados > 0 Then
                        reportarExito($"Se eliminaron {registrosEliminados} registros fuera del rango de fechas.")
                    End If
                End Using
            End Using
            Dim dtFormularios As New DataTable()
            Using cn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand("
        SELECT *
        FROM RADICACIONES_FORMULARIOS
        WHERE CONVERT(DATE, FEC_RADICACION_SIST) BETWEEN @FechaIni AND @FechaFin
          AND NIT = @NIT", cn)

                    cmd.Parameters.Add("@FechaIni", SqlDbType.Date).Value = fechaIniSelec
                    cmd.Parameters.Add("@FechaFin", SqlDbType.Date).Value = fechaFinSelec
                    cmd.Parameters.Add("@NIT", SqlDbType.VarChar, 20).Value = nit
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dtFormularios)
                    End Using
                End Using
            End Using
            If dtFormularios.Rows.Count = 0 Then
                reportarError("No se encontraron registros.")
                Exit Sub
            End If
            Dim totalInsertados As Integer = 0
            Using cn As New SqlConnection(connectionString)
                cn.Open()
                For Each row As DataRow In dtFormularios.Rows
                    Dim yaExiste As Boolean = False
                    Using cmdExiste As New SqlCommand("
            SELECT 1
            FROM RADICACIONES_RESULTADO_CARGA
            WHERE NO_RADICACION=@NR AND NIT=@NIT", cn)
                        cmdExiste.Parameters.Add("@NR", SqlDbType.VarChar, 20).Value = row("NUM_RADICACION_WEB").ToString()
                        cmdExiste.Parameters.Add("@NIT", SqlDbType.VarChar, 20).Value = nit
                        yaExiste = (cmdExiste.ExecuteScalar() IsNot Nothing)
                    End Using
                    If yaExiste Then Continue For
                    Dim estadoCarga As String = "OK"
                    Using cmdDupIgual As New SqlCommand("
            SELECT 1 
            FROM RADICACIONES
            WHERE NUMERO_IDENTIFICACION=@ID
              AND NO_RADICACION=@NR
              AND FECHA_RECEPCION = @FECRE 
              AND NIT=@NIT", cn)

                        cmdDupIgual.Parameters.Add("@ID", SqlDbType.VarChar, 20).Value = row("NUMERO_IDENTIFICACION").ToString()
                        cmdDupIgual.Parameters.Add("@FI", SqlDbType.Date).Value = row("FECHA_INICIA_INCAP")
                        cmdDupIgual.Parameters.Add("@FF", SqlDbType.Date).Value = row("FECHA_FINAL_INCAP")
                        cmdDupIgual.Parameters.Add("@FECRE", SqlDbType.Date).Value = row("FEC_RADICACION_SIST")
                        cmdDupIgual.Parameters.Add("@NR", SqlDbType.VarChar, 20).Value = row("NUM_RADICACION_WEB").ToString()
                        cmdDupIgual.Parameters.Add("@NIT", SqlDbType.VarChar, 20).Value = nit

                        If cmdDupIgual.ExecuteScalar() IsNot Nothing Then
                            estadoCarga = "Ya fue ingresada"
                        End If
                    End Using

                    If estadoCarga = "OK" Then
                        Using cmdDup As New SqlCommand("
                SELECT 1 
                FROM RADICACIONES
                WHERE NUMERO_IDENTIFICACION=@ID
                  AND NO_RADICACION=@NR
                  AND FECHA_RECEPCION <> @FECRE 
                  AND NIT=@NIT", cn)
                            cmdDup.Parameters.Add("@ID", SqlDbType.VarChar, 20).Value = row("NUMERO_IDENTIFICACION").ToString()
                            cmdDup.Parameters.Add("@FI", SqlDbType.Date).Value = row("FECHA_INICIA_INCAP")
                            cmdDup.Parameters.Add("@FF", SqlDbType.Date).Value = row("FECHA_FINAL_INCAP")
                            cmdDup.Parameters.Add("@FECRE", SqlDbType.Date).Value = row("FEC_RADICACION_SIST")
                            cmdDup.Parameters.Add("@NR", SqlDbType.VarChar, 20).Value = row("NUM_RADICACION_WEB").ToString()
                            cmdDup.Parameters.Add("@NIT", SqlDbType.VarChar, 20).Value = nit
                            If cmdDup.ExecuteScalar() IsNot Nothing Then
                                estadoCarga = "DUPLICADA"
                            End If
                        End Using
                    End If
                    If estadoCarga = "OK" Then
                        Using cmdEmp As New SqlCommand("
                SELECT 1
                FROM EMPLEADO
                WHERE NUMERO_IDENTIFICACION=@ID
                  AND NIT_EMPRESA=@NIT", cn)
                            cmdEmp.Parameters.Add("@ID", SqlDbType.VarChar, 20).Value = row("NUMERO_IDENTIFICACION").ToString()
                            cmdEmp.Parameters.Add("@NIT", SqlDbType.VarChar, 20).Value = nit
                            If cmdEmp.ExecuteScalar() Is Nothing Then
                                estadoCarga = "EMPLEADO NO EXISTE"
                            End If
                        End Using
                    End If
                    Dim dias, origen, contingencia, atencion, tramite, totalDocs As Integer
                    Integer.TryParse(row("DIAS_INCAPACIDAD").ToString(), dias)
                    Integer.TryParse(row("ORIGEN_ENFERMEDAD").ToString(), origen)
                    Integer.TryParse(row("TIPO_CONTINGENCIA").ToString(), contingencia)
                    Integer.TryParse(row("TIPO_ATENCION").ToString(), atencion)
                    Integer.TryParse(row("TRAMITE").ToString(), tramite)
                    Integer.TryParse(row("TOTAL_DOC_ENTREGADOS").ToString(), totalDocs)
                    Using cmdIns As New SqlCommand("
                                INSERT INTO RADICACIONES_RESULTADO_CARGA (
                                    NO_RADICACION, NIT, NUMERO_IDENTIFICACION,
                                    FECRECEMP, FECHA_RECEPCION,
                                    FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD,
                                    DIAS_INCAPACIDAD, DIAGNOSTICO,
                                    ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, TRAMITE,
                                    DOCUMENTO_ANEXO, TOTAL_DOCUMENTOS_ENTREGADOS,
                                    PRORGA, OBSERV, FLGREL, FECCAU, VALINC,
                                    ESTADO_CARGA, USUARIO_CARGA
                                ) VALUES (
                                    @NR,@NIT,@ID,
                                    @FREC,@FREC,
                                    @FI,@FF,
                                    @DIAS,@DIAG,
                                    @ORIG,@CONT,@ATEN,@TRAM,
                                    @DOC,@TOT,
                                    'N',@OBS,@FLG,@CAU,0,
                                    @EST,@USR
                                )", cn)
                        cmdIns.Parameters.Add("@NR", SqlDbType.VarChar, 20).Value = row("NUM_RADICACION_WEB").ToString()
                        cmdIns.Parameters.Add("@NIT", SqlDbType.VarChar, 20).Value = nit
                        cmdIns.Parameters.Add("@ID", SqlDbType.VarChar, 20).Value = row("NUMERO_IDENTIFICACION").ToString()
                        cmdIns.Parameters.Add("@FREC", SqlDbType.Date).Value = row("FECHA_RECEP_EMPRESA")
                        cmdIns.Parameters.Add("@FI", SqlDbType.Date).Value = row("FECHA_INICIA_INCAP")
                        cmdIns.Parameters.Add("@FF", SqlDbType.Date).Value = row("FECHA_FINAL_INCAP")
                        cmdIns.Parameters.Add("@DIAS", SqlDbType.Int).Value = dias
                        cmdIns.Parameters.Add("@DIAG", SqlDbType.VarChar, 8).Value = row("DIAGNOSTICO").ToString()
                        cmdIns.Parameters.Add("@ORIG", SqlDbType.Int).Value = origen
                        cmdIns.Parameters.Add("@CONT", SqlDbType.Int).Value = contingencia
                        cmdIns.Parameters.Add("@ATEN", SqlDbType.Int).Value = atencion
                        cmdIns.Parameters.Add("@TRAM", SqlDbType.Int).Value = tramite
                        cmdIns.Parameters.Add("@DOC", SqlDbType.VarChar, 15).Value = If(IsDBNull(row("DOCUMENTO_ANEXO")), "", row("DOCUMENTO_ANEXO").ToString())
                        cmdIns.Parameters.Add("@TOT", SqlDbType.Int).Value = totalDocs
                        cmdIns.Parameters.Add("@OBS", SqlDbType.VarChar, 200).Value = If(IsDBNull(row("OBSERVACION")), "", row("OBSERVACION").ToString())
                        cmdIns.Parameters.Add("@FLG", SqlDbType.Char, 1).Value = If(IsDBNull(row("DOC_INCAP_MEDICA")), "N", row("DOC_INCAP_MEDICA").ToString())
                        cmdIns.Parameters.Add("@CAU", SqlDbType.Date).Value = If(IsDBNull(row("FECHA_CAUSACION")), DBNull.Value, row("FECHA_CAUSACION"))
                        cmdIns.Parameters.Add("@EST", SqlDbType.VarChar, 30).Value = estadoCarga
                        cmdIns.Parameters.Add("@USR", SqlDbType.VarChar, 30).Value = Session("usuario").ToString()
                        cmdIns.ExecuteNonQuery()
                        totalInsertados += 1
                    End Using
                Next
            End Using
            reportarExito($"{totalInsertados} registros insertados correctamente.")
            Dim dtResultado As New DataTable()
            Using cn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand("
                        SELECT 
                            E.*,
                            R.CODEPS,
                            R.FECHA_CAUSACION,
                            R.OBSERVACIONES_DOCS,
                            R.DOC_INCAP_MEDICA,
                            R.DOC_RESUMEN_ATENCION,
                            R.DOC_FOTO_CEDULA,
                            R.DOC_REG_CIV_NACIMIENTO,
                            R.DOC_FURIPS,
                            R.TOTAL_DOC_ENTREGADOS,
                            R.DOC_INCAP_MEDICA_MADRE,
                            R.FEC_RADICACION_SIST
                        FROM RADICACIONES_RESULTADO_CARGA E
                        LEFT JOIN RADICACIONES_FORMULARIOS R
                            ON E.NO_RADICACION = R.NUM_RADICACION_WEB
                           AND E.NIT = R.NIT
                        WHERE CONVERT(DATE, E.FECHA_RECEPCION) BETWEEN @FechaIni AND @FechaFin
                          AND E.NIT = @NIT
                        ORDER BY E.NO_RADICACION ASC", cn)
                    cmd.Parameters.Add("@FechaIni", SqlDbType.Date).Value = fechaIniSelec
                    cmd.Parameters.Add("@FechaFin", SqlDbType.Date).Value = fechaFinSelec
                    cmd.Parameters.Add("@NIT", SqlDbType.VarChar, 20).Value = nit
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dtResultado)
                    End Using
                End Using
            End Using
            GridView1.DataSource = dtResultado
            GridView1.DataBind()
            Session("DatosGrid") = dtResultado
            btnDescargarExcel.Visible = True
            btnCargar.Visible = True
            btnAzure.Visible = True
            btnDescargarPdfs.Visible = True
            btnEnvairCorreo.Visible = True
            btnExcelVpn.Visible = True
            btnEliminar.Visible = True
            imgbttActualizar_Click.Visible = True
        Catch ex As Exception
            reportarError("Error al descargar e insertar la base de datos: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarGridFormularios(ByVal fechaIni As Date, ByVal fechaFin As Date, ByVal nit As String)
        Try
            Dim connectionString As String = System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
            Dim dtResultado As New DataTable()
            Using cn As New SqlConnection(connectionString)
                Dim selectResultado As String = "
                          SELECT *
                FROM RADICACIONES_RESULTADO_CARGA 
                WHERE CONVERT(DATE, FECHA_RECEPCION)BETWEEN  @FechaIni AND @FechaFin
                  AND NIT = @NIT ORDER BY NO_RADICACION ASC"
                Using cmd As New SqlCommand(selectResultado, cn)
                    cmd.Parameters.AddWithValue("@FechaIni", fechaIni)
                    cmd.Parameters.AddWithValue("@FechaFin", fechaFin)
                    cmd.Parameters.AddWithValue("@NIT", nit)
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dtResultado)
                    End Using
                End Using
            End Using
            GridView1.DataSource = dtResultado
            GridView1.DataBind()
            Session("DatosGrid") = dtResultado
        Catch ex As Exception
            reportarError("Error al cargar el Grid de formularios: " & ex.Message)
        End Try
    End Sub
    Protected Sub GridView1_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView1.RowCommand
        If e.CommandName = "UnirPDF" Then
            Dim args = e.CommandArgument.ToString().Split("|"c)
            UnirYDescargarPdfs(args(1), args(0))
        ElseIf e.CommandName = "EditarRegistro" Then
            Dim args = e.CommandArgument.ToString().Split("|"c)
            AbrirModalEdicion(args(0), args(1))
        ElseIf e.CommandName = "CartaAlcance" Then
            Dim args = e.CommandArgument.ToString().Split("|"c)
            AbrirModalCarta(args(0), args(1))
        End If
    End Sub
    Protected Sub AbrirModalCarta(noRadicacion As String, numeroIdent As String)
        Try
            hfCartaNoRad.Value = noRadicacion
            hfCartaNumIdent.Value = numeroIdent
            Dim dt As New DataTable()
            Dim sqlDoc As String = "SELECT DOCUMENTO_ANEXO, DESCRIPCION_DOCUMENTO_ANEXO 
                        FROM DOCUMENTOS_ANEXOS 
                        ORDER BY DESCRIPCION_DOCUMENTO_ANEXO"
            Using cn As New SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
                Using cmd As New SqlCommand(sqlDoc, cn)
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using
            lstDocumentosAnexo.Items.Clear()
            lstDocumentosAnexo.DataSource = dt
            lstDocumentosAnexo.DataTextField = "DESCRIPCION_DOCUMENTO_ANEXO"
            lstDocumentosAnexo.DataValueField = "DOCUMENTO_ANEXO"
            lstDocumentosAnexo.DataBind()
            Dim dtCorreos As New DataTable()
            Dim sqlCorreos As String = "SELECT email FROM usuarios WHERE idperfil <> '7' AND email IS NOT NULL AND email <> '' and estado='1' ORDER BY email"
            Using cn As New SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
                Using cmd As New SqlCommand(sqlCorreos, cn)
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dtCorreos)
                    End Using
                End Using
            End Using
            lstCorreosNotificacion.Items.Clear()
            lstCorreosNotificacion.DataSource = dtCorreos
            lstCorreosNotificacion.DataTextField = "email"
            lstCorreosNotificacion.DataValueField = "email"
            lstCorreosNotificacion.DataBind()
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalCarta",
        "document.getElementById('modalCarta').style.display='flex';", True)
        Catch ex As Exception
            reportarError("Error al abrir carta: " & ex.Message)
        End Try
    End Sub
    Private Function ObtenerMetodoCorreoPorNit(nit As String) As String
        Return "Operaciones"
    End Function
    Private Async Function GetGraphClient() As Task(Of GraphServiceClient)
        Try
            Dim nit As String = If(Session("nit") IsNot Nothing, Session("nit").ToString(), "")
            If String.IsNullOrWhiteSpace(nit) Then
                Using cn As New SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
                    cn.Open()
                    Using cmd As New SqlCommand("SELECT NIT FROM EMPRESAS WHERE CODEMP=@CODEMP", cn)
                        cmd.Parameters.AddWithValue("@CODEMP", Session("empresa").ToString())
                        Dim r = cmd.ExecuteScalar()
                        If r IsNot Nothing Then nit = r.ToString()
                    End Using
                End Using
            End If
            Dim metodo As String = ObtenerMetodoCorreoPorNit(nit)
            Dim sql As String = "SELECT TOP 1 * FROM ConfiguracionCorreo WHERE METODO=@metodo"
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
            RegistrarLog($"Error obteniendo GraphClient: {ex.Message}", "ERROR", Session("usuario").ToString(), "GetGraphClient", "")
            Throw
        End Try
    End Function
    Private Async Function EnviarCorreoConAdjunto(destinatarios As String,
                                              asunto As String,
                                              archivoBytes As Byte(),
                                              nombreArchivo As String) As Task
        Try
            Dim graphClient As GraphServiceClient = Await GetGraphClient()
            Dim listaDestinatarios As New List(Of Recipient)
            For Each email In destinatarios.Split(";"c)
                If Not String.IsNullOrWhiteSpace(email) Then
                    listaDestinatarios.Add(New Recipient With {
                    .EmailAddress = New EmailAddress With {.Address = email.Trim()}
                })
                End If
            Next
            If listaDestinatarios.Count = 0 Then
                Throw New Exception("No hay destinatarios válidos para enviar el correo.")
            End If
            Dim mensaje As New Message With {
            .Subject = asunto,
            .Body = New ItemBody With {
                .ContentType = BodyType.Html,
                .Content = "<p>Buen día,</p>" &
                           "<p>Adjunto encontrará la carta de alcance generada.</p>" &
                           "<p>Cordialmente,<br/>Área de Incapacidades</p>"
            },
            .ToRecipients = listaDestinatarios
        }
            Dim adjunto As New FileAttachment With {
            .Name = nombreArchivo,
            .ContentBytes = archivoBytes,
            .OdataType = "#microsoft.graph.fileAttachment"
        }
            mensaje.Attachments = New List(Of Attachment) From {adjunto}
            Dim saveRequest As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
                        .Message = mensaje,
                        .SaveToSentItems = True
                    }
            Await graphClient.Users(_correoRemitente).SendMail.PostAsync(saveRequest)
            RegistrarLog($"Correo enviado a: {destinatarios} | Remitente: {_correoRemitente}",
                     "INFO", Session("usuario").ToString(), "EnviarCorreoConAdjunto", "")
        Catch ex As Exception
            RegistrarLog($"Error en EnviarCorreoConAdjunto: {ex.Message} | StackTrace: {ex.StackTrace}",
                     "ERROR", Session("usuario").ToString(), "EnviarCorreoConAdjunto", "")
            Throw
        End Try
    End Function
    Protected Async Sub btnGenerarCarta_Click(sender As Object, e As EventArgs) Handles btnGenerarCarta.Click
        Try
            Dim noRadicacion As String = hfCartaNoRad.Value.Trim()
            Dim numeroIdent As String = hfCartaNumIdent.Value.Trim()
            If String.IsNullOrEmpty(noRadicacion) OrElse String.IsNullOrEmpty(numeroIdent) Then
                reportarAdvertencia("No se recibió la radicación o la identificación.")
                Return
            End If
            Dim docsSeleccionados As New List(Of String)
            Dim docsDescripcion As New List(Of String)
            For Each item As System.Web.UI.WebControls.ListItem In lstDocumentosAnexo.Items
                If item.Selected Then
                    docsSeleccionados.Add(item.Value)
                    docsDescripcion.Add(item.Text)
                End If
            Next
            If docsSeleccionados.Count = 0 Then
                reportarAdvertencia("Debe seleccionar al menos un documento soporte.")
                Return
            End If
            Dim correosSeleccionados As New List(Of String)
            For Each item As System.Web.UI.WebControls.ListItem In lstCorreosNotificacion.Items
                If item.Selected AndAlso Not String.IsNullOrWhiteSpace(item.Value) Then
                    correosSeleccionados.Add(item.Value.Trim())
                End If
            Next
            Dim nit As String = ""
            Dim nombreEps As String = ""
            Dim nombreEmpresa As String = ""
            Dim correoColaborador As String = ""
            Dim nombreTrabajador As String = ""
            Dim fechaRecepcion As DateTime = DateTime.MinValue
            Dim fechaIni As DateTime = DateTime.MinValue
            Dim fechaFin As DateTime = DateTime.MinValue
            Dim dias As Integer = 0
            Dim numRadicacionEps As String = ""
            Dim fechaRadicacionEps As DateTime = DateTime.MinValue
            Dim tipoContingencia As Integer = 0
            Dim connStr As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
            Using cn As New SqlConnection(connStr)
                cn.Open()
                Dim sqlRad As String = "SELECT TOP 1 NIT, FECHA_RECEPCION, FECHA_INICIO_INCAPACIDAD, " &
                                   "FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD " &
                                   "FROM RADICACIONES_RESULTADO_CARGA " &
                                   "WHERE NO_RADICACION = @NR AND NUMERO_IDENTIFICACION = @ID"
                Using cmd As New SqlCommand(sqlRad, cn)
                    cmd.Parameters.AddWithValue("@NR", noRadicacion)
                    cmd.Parameters.AddWithValue("@ID", numeroIdent)
                    Using rdr = cmd.ExecuteReader()
                        If rdr.Read() Then
                            nit = rdr("NIT").ToString()
                            If Not IsDBNull(rdr("FECHA_RECEPCION")) Then fechaRecepcion = Convert.ToDateTime(rdr("FECHA_RECEPCION"))
                            If Not IsDBNull(rdr("FECHA_INICIO_INCAPACIDAD")) Then fechaIni = Convert.ToDateTime(rdr("FECHA_INICIO_INCAPACIDAD"))
                            If Not IsDBNull(rdr("FECHA_FIN_INCAPACIDAD")) Then fechaFin = Convert.ToDateTime(rdr("FECHA_FIN_INCAPACIDAD"))
                            If Not IsDBNull(rdr("DIAS_INCAPACIDAD")) Then dias = Convert.ToInt32(rdr("DIAS_INCAPACIDAD"))
                        End If
                    End Using
                End Using
                If String.IsNullOrEmpty(nit) Then
                    reportarError("No se encontró la radicación en RADICACIONES_RESULTADO_CARGA.")
                    Return
                End If
                Dim sqlEmp As String = "SELECT TOP 1 APELLIDOS_NOMBRES, EMAIL FROM EMPLEADO " &
                                   "WHERE NUMERO_IDENTIFICACION = @ID AND NIT_EMPRESA = @NIT"
                Using cmd As New SqlCommand(sqlEmp, cn)
                    cmd.Parameters.AddWithValue("@ID", numeroIdent)
                    cmd.Parameters.AddWithValue("@NIT", nit)
                    Using rdr = cmd.ExecuteReader()
                        If rdr.Read() Then
                            If Not IsDBNull(rdr("APELLIDOS_NOMBRES")) Then nombreTrabajador = rdr("APELLIDOS_NOMBRES").ToString()
                            If Not IsDBNull(rdr("EMAIL")) Then correoColaborador = rdr("EMAIL").ToString()
                        End If
                    End Using
                End Using
                If nit = "860015536" Then
                    correoColaborador = "Auxiliar1@foreroconsultores.com, fyf@foreroconsultores.com"
                Else
                    If correoColaborador = "0" OrElse String.IsNullOrWhiteSpace(correoColaborador) Then
                        correoColaborador = "(sin correo registrado)"
                    End If
                End If
                Dim sqlRadic As String = "SELECT TOP 1 TXTNUMINCEPS, FECINCEPS, TIPO_CONTINGENCIA FROM RADICACIONES " &
                                     "WHERE NUMERO_IDENTIFICACION = @ID AND NIT = @NIT " &
                                     "  AND FECHA_INICIO_INCAPACIDAD = @FI AND FECHA_FIN_INCAPACIDAD = @FF"
                Using cmd As New SqlCommand(sqlRadic, cn)
                    cmd.Parameters.AddWithValue("@ID", numeroIdent)
                    cmd.Parameters.AddWithValue("@NIT", nit)
                    cmd.Parameters.AddWithValue("@FI", fechaIni)
                    cmd.Parameters.AddWithValue("@FF", fechaFin)
                    Using rdr = cmd.ExecuteReader()
                        If rdr.Read() Then
                            If Not IsDBNull(rdr("TXTNUMINCEPS")) Then
                                numRadicacionEps = rdr("TXTNUMINCEPS").ToString()
                                If numRadicacionEps.Contains("_") Then
                                    numRadicacionEps = numRadicacionEps.Split("_"c)(0)
                                End If
                            End If
                            If Not IsDBNull(rdr("FECINCEPS")) Then fechaRadicacionEps = Convert.ToDateTime(rdr("FECINCEPS"))
                            If Not IsDBNull(rdr("TIPO_CONTINGENCIA")) Then tipoContingencia = Convert.ToInt32(rdr("TIPO_CONTINGENCIA"))
                        End If
                    End Using
                End Using
                Dim codeEps As String = ""
                Dim sqlCodeEps As String = "SELECT TOP 1 CODEPS FROM HISTORICO_EPSS " &
                                       "WHERE NUM_IDENTIFICACION_EMPLEADO = @ID AND ESTADO = 1 " &
                                       "  AND @FechaIni >= FECHA_INICIAL AND @FechaIni <= FECHA_FINAL " &
                                       "ORDER BY FECHA_INICIAL DESC"
                Using cmd As New SqlCommand(sqlCodeEps, cn)
                    cmd.Parameters.AddWithValue("@ID", numeroIdent)
                    cmd.Parameters.AddWithValue("@FechaIni", fechaIni)
                    Dim r = cmd.ExecuteScalar()
                    If r IsNot Nothing Then codeEps = r.ToString().Trim()
                End Using
                If String.IsNullOrEmpty(codeEps) Then
                    Dim sqlCodeEps2 As String = "SELECT TOP 1 CODEPS FROM HISTORICO_EPSS " &
                                            "WHERE NUM_IDENTIFICACION_EMPLEADO = @ID AND ESTADO = 1 " &
                                            "  AND @FechaFin >= FECHA_INICIAL AND @FechaFin <= FECHA_FINAL " &
                                            "ORDER BY FECHA_INICIAL DESC"
                    Using cmd As New SqlCommand(sqlCodeEps2, cn)
                        cmd.Parameters.AddWithValue("@ID", numeroIdent)
                        cmd.Parameters.AddWithValue("@FechaFin", fechaFin)
                        Dim r = cmd.ExecuteScalar()
                        If r IsNot Nothing Then codeEps = r.ToString().Trim()
                    End Using
                End If

                If String.IsNullOrEmpty(codeEps) Then
                    Dim sqlCodeEps3 As String = "SELECT TOP 1 CODEPS FROM HISTORICO_EPSS " &
                                            "WHERE NUM_IDENTIFICACION_EMPLEADO = @ID AND ESTADO = 1 " &
                                            "  AND FECHA_INICIAL <= @FechaFin AND FECHA_FINAL >= @FechaIni " &
                                            "ORDER BY FECHA_INICIAL DESC"
                    Using cmd As New SqlCommand(sqlCodeEps3, cn)
                        cmd.Parameters.AddWithValue("@ID", numeroIdent)
                        cmd.Parameters.AddWithValue("@FechaIni", fechaIni)
                        cmd.Parameters.AddWithValue("@FechaFin", fechaFin)
                        Dim r = cmd.ExecuteScalar()
                        If r IsNot Nothing Then codeEps = r.ToString().Trim()
                    End Using
                End If
                If Not String.IsNullOrEmpty(codeEps) Then
                    Dim sqlNombreEps As String = "SELECT TOP 1 NOMBRE_EPS FROM EPSS WHERE EPS = @EPS"
                    Using cmd As New SqlCommand(sqlNombreEps, cn)
                        cmd.Parameters.AddWithValue("@EPS", codeEps)
                        Dim r = cmd.ExecuteScalar()
                        If r IsNot Nothing Then nombreEps = r.ToString().Trim()
                    End Using
                End If
                If String.IsNullOrEmpty(nombreEps) Then
                    nombreEps = "NIT " & nit
                End If
                Dim nombreEmpresaReal As String = ""
                Dim sqlEmpresa As String = "SELECT TOP 1 EMPRESA FROM EMPRESAS WHERE NIT = @NIT"
                Using cmd As New SqlCommand(sqlEmpresa, cn)
                    cmd.Parameters.AddWithValue("@NIT", nit)
                    Dim r = cmd.ExecuteScalar()
                    If r IsNot Nothing Then nombreEmpresaReal = r.ToString().Trim()
                End Using

                If String.IsNullOrEmpty(nombreEmpresaReal) Then
                    nombreEmpresaReal = nombreEps
                End If
                nombreEmpresa = nombreEmpresaReal
            End Using
            Dim tituloAsunto As String = $"{nombreEmpresa} - Alcance a radicación de incapacidad"
            Dim tituloDetalle As String = "A continuación, se detallan la(s) incapacidades objeto de la radicación:"
            Dim tituloTrabajador As String = "incapacidad médica del trabajador"
            Select Case tipoContingencia
                Case 5
                    tituloAsunto = "Alcance a radicación de licencia de maternidad"
                    tituloDetalle = "A continuación, se detalla la licencia de maternidad objeto de la radicación:"
                    tituloTrabajador = "licencia de maternidad de la trabajadora"
                Case 6
                    tituloAsunto = "Alcance a radicación de licencia de paternidad"
                    tituloDetalle = "A continuación, se detalla la licencia de paternidad objeto de la radicación:"
                    tituloTrabajador = "licencia de paternidad del trabajador"
            End Select
            Dim numeroRadicacionMostrar As String = If(Not String.IsNullOrWhiteSpace(numRadicacionEps),
                                                numRadicacionEps, noRadicacion)
            Dim firmaBytes As Byte() = Nothing
            Try
                Dim shareFirma As New ShareClient(connectionStringAzure, shareName)
                Dim dirFirma As ShareDirectoryClient = shareFirma.GetDirectoryClient("FIRMAS/MARCE")
                If dirFirma.Exists().Value Then
                    For Each item As ShareFileItem In dirFirma.GetFilesAndDirectories()
                        If Not item.IsDirectory AndAlso
                       item.Name.EndsWith(".png", StringComparison.OrdinalIgnoreCase) AndAlso
                       item.Name.ToUpper().Contains("FIRMA") Then

                            Dim fileFirma = dirFirma.GetFileClient(item.Name)
                            Using tmp As New MemoryStream()
                                Dim download = fileFirma.Download()
                                Using stream As Stream = download.Value.Content
                                    stream.CopyTo(tmp)
                                End Using
                                firmaBytes = tmp.ToArray()
                            End Using
                            Exit For
                        End If
                    Next
                Else
                    RegistrarLog("No existe la carpeta FIRMAS/MARCE en el File Share", "WARNING", Session("usuario"), "CartaAlcance", noRadicacion)
                End If
            Catch ex As Exception
                RegistrarLog("Error descargando firma: " & ex.Message, "WARNING", Session("usuario"), "CartaAlcance", noRadicacion)
            End Try
            Dim ms As New MemoryStream()
            Dim writer As New PdfWriter(ms)
            writer.SetCloseStream(False)
            Dim pdfDoc As New PdfDocument(writer)
            Dim document As New Document(pdfDoc)
            document.SetMargins(40, 40, 40, 40)
            Dim fontBold As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_BOLD)
            Dim fontNormal As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA)
            Dim cultureEs As New System.Globalization.CultureInfo("es-CO")
            Dim fechaTexto As String = DateTime.Now.ToString("MMMM 'de' yyyy", cultureEs)
            fechaTexto = Char.ToUpper(fechaTexto(0)) & fechaTexto.Substring(1)
            document.Add(New Paragraph("Bogotá, D.C., " & fechaTexto).SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph(" ").SetFontSize(4))
            document.Add(New Paragraph("Señores").SetFont(fontBold).SetFontSize(10))
            document.Add(New Paragraph("EPS " & nombreEps).SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph("Área de Prestaciones Económicas").SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph("Ciudad").SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph(" ").SetFontSize(4))
            document.Add(New Paragraph("Asunto: " & tituloAsunto).SetFont(fontBold).SetFontSize(10))
            document.Add(New Paragraph(" ").SetFontSize(4))
            document.Add(New Paragraph("Trabajador: " & nombreTrabajador & " – C.C. " & numeroIdent).SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph("Empresa: " & nombreEmpresa & " – NIT " & nit).SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph(" ").SetFontSize(4))
            Dim fechaEfectuada As DateTime = If(fechaRadicacionEps <> DateTime.MinValue, fechaRadicacionEps, fechaRecepcion)
            Dim pCuerpo As New Paragraph("Mediante el presente escrito, la empresa " & nombreEmpresa &
                                 ", en calidad de empleador, se permite dar alcance a la radicación efectuada el día " &
                                 fechaEfectuada.ToString("dd/MM/yyyy") &
                                 ", con número de radicación " & numeroRadicacionMostrar &
                                 ", relacionada con la " & tituloTrabajador & " " & nombreTrabajador & ".")
            pCuerpo.SetFont(fontNormal).SetFontSize(10)
            pCuerpo.SetTextAlignment(TextAlignment.JUSTIFIED)
            document.Add(pCuerpo)
            document.Add(New Paragraph(" ").SetFontSize(4))
            document.Add(New Paragraph("Con el fin de completar los requisitos exigidos para el trámite correspondiente, se allegan los siguientes documentos soporte:").SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph(" ").SetFontSize(4))
            For Each desc In docsDescripcion
                document.Add(New Paragraph("• " & desc).SetFont(fontNormal).SetFontSize(10))
            Next
            document.Add(New Paragraph(" ").SetFontSize(4))
            document.Add(New Paragraph(tituloDetalle).SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph(" ").SetFontSize(4))
            Dim anchosColumnas As Single() = New Single() {2.0F, 2.0F, 1.0F, 2.5F, 2.5F}
            Dim tabla As New iText.Layout.Element.Table(UnitValue.CreatePercentArray(anchosColumnas))
            tabla.SetWidth(UnitValue.CreatePercentValue(100))
            Dim headers As String() = {"Fecha Inicio", "Fecha Fin", "Días", "Número Radicación", "Fecha Radicación"}
            For Each h In headers
                Dim cell As New Cell()
                cell.Add(New Paragraph(h).SetFont(fontBold).SetFontSize(9))
                cell.SetBackgroundColor(iText.Kernel.Colors.ColorConstants.LIGHT_GRAY)
                cell.SetTextAlignment(TextAlignment.CENTER)
                tabla.AddHeaderCell(cell)
            Next
            Dim cell1 As New Cell()
            cell1.Add(New Paragraph(fechaIni.ToString("dd/MM/yyyy")).SetFont(fontNormal).SetFontSize(9))
            cell1.SetTextAlignment(TextAlignment.CENTER)
            tabla.AddCell(cell1)
            Dim cell2 As New Cell()
            cell2.Add(New Paragraph(fechaFin.ToString("dd/MM/yyyy")).SetFont(fontNormal).SetFontSize(9))
            cell2.SetTextAlignment(TextAlignment.CENTER)
            tabla.AddCell(cell2)
            Dim cell3 As New Cell()
            cell3.Add(New Paragraph(dias.ToString()).SetFont(fontNormal).SetFontSize(9))
            cell3.SetTextAlignment(TextAlignment.CENTER)
            tabla.AddCell(cell3)
            Dim cell4 As New Cell()
            cell4.Add(New Paragraph(numeroRadicacionMostrar).SetFont(fontNormal).SetFontSize(9))
            cell4.SetTextAlignment(TextAlignment.CENTER)
            tabla.AddCell(cell4)
            Dim cell5 As New Cell()
            Dim textoFechaRadEps As String = If(fechaRadicacionEps = DateTime.MinValue, "N/A", fechaRadicacionEps.ToString("dd/MM/yyyy"))
            cell5.Add(New Paragraph(textoFechaRadEps).SetFont(fontNormal).SetFontSize(9))
            cell5.SetTextAlignment(TextAlignment.CENTER)
            tabla.AddCell(cell5)
            document.Add(tabla)
            document.Add(New Paragraph(" ").SetFontSize(4))
            document.Add(New Paragraph("En consideración a lo anterior, solicitamos:").SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph(" ").SetFontSize(4))
            Dim pSolicitud2 As New Paragraph("Dar continuidad al proceso de reconocimiento económico y efectuar el pago correspondiente a la incapacidad detallada con anterioridad, a favor de la empresa " & nombreEmpresa & ", conforme a la normatividad vigente sobre la materia.")
            pSolicitud2.SetFont(fontNormal).SetFontSize(10)
            pSolicitud2.SetTextAlignment(TextAlignment.JUSTIFIED)
            document.Add(pSolicitud2)
            document.Add(New Paragraph(" ").SetFontSize(4))
            document.Add(New Paragraph("Solicitamos remitir cualquier comunicación o respuesta a los siguientes correos:").SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph(" ").SetFontSize(4))
            document.Add(New Paragraph("Correo electrónico: " & correoColaborador).SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph(" ").SetFontSize(4))
            Dim pCierre As New Paragraph("Agradecemos la atención prestada y quedamos atentos a su pronta gestión y respuesta dentro de los términos legales.")
            pCierre.SetFont(fontNormal).SetFontSize(10)
            pCierre.SetTextAlignment(TextAlignment.JUSTIFIED)
            document.Add(pCierre)
            document.Add(New Paragraph(" ").SetFontSize(4))
            document.Add(New Paragraph("Cordialmente,").SetFont(fontNormal).SetFontSize(10))
            document.Add(New Paragraph(" ").SetFontSize(4))
            If firmaBytes IsNot Nothing AndAlso firmaBytes.Length > 0 Then
                Try
                    Dim firmaImage As New iText.Layout.Element.Image(
                    iText.IO.Image.ImageDataFactory.Create(firmaBytes))
                    firmaImage.SetWidth(100)
                    firmaImage.SetMarginTop(5)
                    document.Add(firmaImage)
                Catch ex As Exception
                    RegistrarLog("Error insertando firma en PDF: " & ex.Message, "WARNING", Session("usuario"), "CartaAlcance", noRadicacion)
                End Try
            Else
                document.Add(New Paragraph(" ").SetFontSize(4))
                document.Add(New Paragraph(" ").SetFontSize(4))
            End If
            document.Add(New Paragraph("INCAPACIDADES").SetFont(fontBold).SetFontSize(10))
            document.Close()
            Dim pdfCartaBytes As Byte() = ms.ToArray()
            Dim pdfFinalBytes As Byte() = pdfCartaBytes
            Try
                Dim pdfAzureBytes As Byte() = ObtenerPdfDesdeAzureFormWeb(nit, numeroIdent, noRadicacion)
                If pdfAzureBytes IsNot Nothing AndAlso pdfAzureBytes.Length > 0 Then
                    Try
                        pdfAzureBytes = DesbloquearPdfParaFusion(pdfAzureBytes, numeroIdent, noRadicacion & ".pdf")
                    Catch ex As Exception
                        RegistrarLog($"No se pudo desbloquear PDF de Azure para fusión: {ex.Message}",
                                 "WARNING", Session("usuario"), "CartaAlcance", noRadicacion)
                    End Try
                    pdfFinalBytes = FusionarPdfs(pdfCartaBytes, pdfAzureBytes)
                    RegistrarLog($"Carta fusionada con PDF de Azure. Tamaño final: {pdfFinalBytes.Length} bytes",
                             "INFO", Session("usuario"), "CartaAlcance", noRadicacion)
                Else
                    RegistrarLog($"No se encontró PDF en Azure para radicación {noRadicacion}. Se envía solo la carta.",
                             "WARNING", Session("usuario"), "CartaAlcance", noRadicacion)
                End If
            Catch ex As Exception
                RegistrarLog($"Error buscando/fusionando PDF de Azure: {ex.Message}",
                         "WARNING", Session("usuario"), "CartaAlcance", noRadicacion)
            End Try
            ' ================== ENVIAR CORREO CON ADJUNTO (PDF FUSIONADO) ==================
            If correosSeleccionados.Count > 0 Then
                Try
                    Await EnviarCorreoConAdjunto(
                    String.Join(";", correosSeleccionados),
                    tituloAsunto & " - " & numeroRadicacionMostrar,
                    pdfFinalBytes,
                    $"Carta_Alcance_{noRadicacion}.pdf")

                    RegistrarLog($"Carta enviada a: {String.Join(", ", correosSeleccionados)}",
                             "INFO", Session("usuario"), "CartaAlcance", noRadicacion)
                Catch ex As Exception
                    RegistrarLog("Error enviando correo de carta: " & ex.Message & " | " & ex.StackTrace,
                             "ERROR", Session("usuario"), "CartaAlcance", noRadicacion)
                End Try
            Else
                RegistrarLog("No se seleccionaron correos para notificar la carta.",
                         "INFO", Session("usuario"), "CartaAlcance", noRadicacion)
            End If
            ' ================== DESCARGAR PDF FUSIONADO ==================
            Response.Clear()
            Response.ContentType = "application/pdf"
            Response.AddHeader("Content-Disposition", $"attachment; filename=Carta_Alcance_{noRadicacion}.pdf")
            Response.BinaryWrite(pdfFinalBytes)
            Response.Flush()
            Response.SuppressContent = True
            HttpContext.Current.ApplicationInstance.CompleteRequest()
        Catch ex As Exception
            reportarError("Error generando carta: " & ex.Message)
            RegistrarLog("Error generando carta: " & ex.Message & " | " & ex.StackTrace, "ERROR", Session("usuario"), "CartaAlcance", "")
        End Try
    End Sub
    Private Function ObtenerPdfDesdeAzureFormWeb(nit As String, numeroIdent As String, numRadicacion As String) As Byte()
        Try
            Dim remoteDir As String = $"{nit}/{numeroIdent}"
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)
            If Not dirClient.Exists().Value Then
                RegistrarLog($"No existe la carpeta en Azure: {remoteDir}",
                         "WARNING", Session("usuario"), "ObtenerPdfDesdeAzureFormWeb", numRadicacion)
                Return Nothing
            End If
            Dim nombreArchivoPdf As String = $"{numRadicacion}.pdf"
            Dim fileClient = dirClient.GetFileClient(nombreArchivoPdf)
            If fileClient.Exists().Value Then
                Using tmp As New MemoryStream()
                    Dim download = fileClient.Download()
                    Using stream As Stream = download.Value.Content
                        stream.CopyTo(tmp)
                    End Using
                    Return tmp.ToArray()
                End Using
            End If
            RegistrarLog($"No se encontró {nombreArchivoPdf} en {remoteDir}. Buscando otros PDFs...",
                     "INFO", Session("usuario"), "ObtenerPdfDesdeAzureFormWeb", numRadicacion)
            For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                If Not item.IsDirectory AndAlso
                   item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then

                    Dim fileAlt = dirClient.GetFileClient(item.Name)
                    Using tmp As New MemoryStream()
                        Dim download = fileAlt.Download()
                        Using stream As Stream = download.Value.Content
                            stream.CopyTo(tmp)
                        End Using
                        RegistrarLog($"Usando PDF alternativo: {item.Name} en {remoteDir}",
                                 "INFO", Session("usuario"), "ObtenerPdfDesdeAzureFormWeb", numRadicacion)
                        Return tmp.ToArray()
                    End Using
                End If
            Next
            Return Nothing
        Catch ex As Exception
            RegistrarLog($"Error obteniendo PDF desde Azure ({nit}/{numeroIdent}/{numRadicacion}): {ex.Message}",
                     "ERROR", Session("usuario"), "ObtenerPdfDesdeAzureFormWeb", numRadicacion)
            Return Nothing
        End Try
    End Function
    Private Function FusionarPdfs(pdfExistente As Byte(), pdfNuevo As Byte()) As Byte()
        Using msSalida As New MemoryStream()
            Using pdfDocSalida As New PdfDocument(New PdfWriter(msSalida))
                Dim merger As New PdfMerger(pdfDocSalida)
                Using msExistente As New MemoryStream(pdfExistente)
                    Using pdfDocExistente As New PdfDocument(New PdfReader(msExistente))
                        merger.Merge(pdfDocExistente, 1, pdfDocExistente.GetNumberOfPages())
                    End Using
                End Using
                Using msNuevo As New MemoryStream(pdfNuevo)
                    Using pdfDocNuevo As New PdfDocument(New PdfReader(msNuevo))
                        merger.Merge(pdfDocNuevo, 1, pdfDocNuevo.GetNumberOfPages())
                    End Using
                End Using
            End Using
            Return msSalida.ToArray()
        End Using
    End Function
    Protected Sub AbrirModalEdicion(noRadicacion As String, numeroIdent As String)
        Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
        Using cn As New SqlConnection(connectionString)
            cn.Open()
            Dim selectQuery As String = "
                SELECT 
                    E.*,
                    R.CODEPS,
                    R.FECHA_CAUSACION,
                    R.OBSERVACIONES_DOCS,
                    R.DOC_INCAP_MEDICA,
                    R.DOC_RESUMEN_ATENCION,
                    R.DOC_FOTO_CEDULA,
                    R.DOC_REG_CIV_NACIMIENTO,
                    R.DOC_FURIPS,
                    R.TOTAL_DOC_ENTREGADOS,
                    R.DOC_INCAP_MEDICA_MADRE,
                    R.FEC_RADICACION_SIST
                FROM RADICACIONES_RESULTADO_CARGA E
                LEFT JOIN RADICACIONES_FORMULARIOS R
                    ON E.NO_RADICACION = R.NUM_RADICACION_WEB 
                   AND E.NIT = R.NIT
                    WHERE E.NO_RADICACION = @NO_RADICACION
                      AND E.NUMERO_IDENTIFICACION = @NUMERO_IDENTIFICACION"
            Using cmd As New SqlCommand(selectQuery, cn)
                cmd.Parameters.AddWithValue("@NO_RADICACION", noRadicacion)
                cmd.Parameters.AddWithValue("@NUMERO_IDENTIFICACION", numeroIdent)
                Using dr As SqlDataReader = cmd.ExecuteReader()
                    If dr.Read() Then
                        hfNoRadicacion.Value = noRadicacion
                        hfNumeroIdent.Value = numeroIdent
                        txtModalNIT.Text = dr("NIT").ToString()
                        txtObservacionfyf.Text = dr("OBSERV").ToString()
                        txtModalOBSERV.Text = dr("OBSERVACIONES_DOCS").ToString()
                        If Not IsDBNull(dr("FECHA_INICIO_INCAPACIDAD")) Then
                            txtModalFechaIni.Text = Convert.ToDateTime(dr("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd")
                        Else
                            txtModalFechaIni.Text = String.Empty
                        End If
                        If Not IsDBNull(dr("FECHA_FIN_INCAPACIDAD")) Then
                            txtModalFechaFin.Text = Convert.ToDateTime(dr("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd")
                        Else
                            txtModalFechaFin.Text = String.Empty
                        End If
                        txtModalDias.Text = dr("DIAS_INCAPACIDAD").ToString()
                        txtModalDiagnostico.Text = dr("DIAGNOSTICO").ToString()
                        txtCODEPS.Text = dr("CODEPS").ToString()
                        txtFECCAU.Text = dr("FECCAU").ToString()
                        txtFECHA_RECEPCION.Text = Convert.ToDateTime(dr("FECHA_RECEPCION")).ToString("yyyy-MM-dd")
                        txtORIGEN_ENFERMEDAD.Text = dr("ORIGEN_ENFERMEDAD").ToString()
                        txtTIPO_CONTINGENCIA.Text = dr("TIPO_CONTINGENCIA").ToString()
                        txtTIPO_ATENCION.Text = dr("TIPO_ATENCION").ToString()
                        txtTRAMITE.Text = dr("TRAMITE").ToString()
                        If Not IsDBNull(dr("FEC_RADICACION_SIST")) Then
                            txtFEC_RADICACION_SIST.Text = Convert.ToDateTime(dr("FEC_RADICACION_SIST")).ToString("yyyy-MM-dd")
                        Else
                            txtFEC_RADICACION_SIST.Text = String.Empty
                        End If
                        txtDOC_INCAP_MEDICA.Text = dr("DOC_INCAP_MEDICA").ToString()
                        txtDOC_RESUMEN_ATENCION.Text = dr("DOC_RESUMEN_ATENCION").ToString()
                        txtDOC_FOTO_CEDULA.Text = dr("DOC_FOTO_CEDULA").ToString()
                        txtDOC_REG_CIV_NACIMIENTO.Text = dr("DOC_REG_CIV_NACIMIENTO").ToString()
                        txtDOC_FURIPS.Text = dr("DOC_FURIPS").ToString()
                        txtTXTMEDRM.Text = dr("TXTMEDRM").ToString()
                        txtNO_RADICACION.Text = dr("NO_RADICACION").ToString()
                        txtIDENTIFICACION.Text = dr("NUMERO_IDENTIFICACION").ToString()
                    End If
                End Using
            End Using
        End Using
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal", "document.getElementById('modalEditar').classList.add('show'); document.getElementById('modalEditar').style.display='flex';", True)
    End Sub
    Protected Sub btnActualizarModal_Click(sender As Object, e As EventArgs)
        Try
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@NO_RADICACION", hfNoRadicacion.Value))
            parametros.Add(New SqlParameter("@NIT", txtModalNIT.Text.Trim()))
            parametros.Add(New SqlParameter("@NUMERO_IDENTIFICACION", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@DIAGNOSTICO", txtModalDiagnostico.Text.Trim()))
            parametros.Add(New SqlParameter("@OBSERV", If(String.IsNullOrWhiteSpace(txtObservacionfyf.Text), "", txtObservacionfyf.Text.Trim())))
            parametros.Add(New SqlParameter("@TXTMEDRM", If(String.IsNullOrWhiteSpace(txtTXTMEDRM.Text), "", txtTXTMEDRM.Text.Trim())))
            parametros.Add(New SqlParameter("@USUARIO_CARGA", Session("usuario").ToString()))
            parametros.Add(New SqlParameter("@FECHA_RECEPCION", SqlDbType.Date) With {.Value = ParseFechaSeguro(txtFECHA_RECEPCION.Text)})
            parametros.Add(New SqlParameter("@FECHA_INICIO_INCAPACIDAD", SqlDbType.Date) With {.Value = ParseFechaSeguro(txtModalFechaIni.Text)})
            parametros.Add(New SqlParameter("@FECHA_FIN_INCAPACIDAD", SqlDbType.Date) With {.Value = ParseFechaSeguro(txtModalFechaFin.Text)})
            parametros.Add(New SqlParameter("@FECCAU", SqlDbType.Date) With {.Value = ParseFechaSeguro(txtFECCAU.Text)})
            Dim diasCalculados As Integer = 0
            Dim fecIniCalc As Date
            Dim fecFinCalc As Date
            If Date.TryParse(txtModalFechaIni.Text, fecIniCalc) AndAlso
               Date.TryParse(txtModalFechaFin.Text, fecFinCalc) AndAlso
               fecFinCalc >= fecIniCalc Then
                diasCalculados = (fecFinCalc - fecIniCalc).Days + 1
                txtModalDias.Text = diasCalculados.ToString()
            Else
                If Not Integer.TryParse(txtModalDias.Text, diasCalculados) Then
                    diasCalculados = 0
                End If
            End If
            parametros.Add(New SqlParameter("@DIAS_INCAPACIDAD", diasCalculados))
            parametros.Add(New SqlParameter("@ORIGEN_ENFERMEDAD", If(String.IsNullOrWhiteSpace(txtORIGEN_ENFERMEDAD.Text), 0, CInt(txtORIGEN_ENFERMEDAD.Text))))
            parametros.Add(New SqlParameter("@TIPO_CONTINGENCIA", If(String.IsNullOrWhiteSpace(txtTIPO_CONTINGENCIA.Text), 0, CInt(txtTIPO_CONTINGENCIA.Text))))
            parametros.Add(New SqlParameter("@TIPO_ATENCION", If(String.IsNullOrWhiteSpace(txtTIPO_ATENCION.Text), 0, CInt(txtTIPO_ATENCION.Text))))
            parametros.Add(New SqlParameter("@TRAMITE", If(String.IsNullOrWhiteSpace(txtTRAMITE.Text), 0, CInt(txtTRAMITE.Text))))
            parametros.Add(New SqlParameter("@CODEPS", If(String.IsNullOrWhiteSpace(txtCODEPS.Text), "", txtCODEPS.Text.Trim())))
            parametros.Add(New SqlParameter("@FECHA_CAUSACION", SqlDbType.DateTime) With {.Value = ParseFechaSeguro(txtFECCAU.Text)})
            parametros.Add(New SqlParameter("@FEC_RADICACION_SIST", SqlDbType.DateTime) With {.Value = ParseFechaSeguro(txtFEC_RADICACION_SIST.Text)})
            parametros.Add(New SqlParameter("@OBSERVACIONES_DOCS", If(String.IsNullOrWhiteSpace(txtModalOBSERV.Text), "", txtModalOBSERV.Text.Trim())))
            parametros.Add(New SqlParameter("@DOC_INCAP_MEDICA", If(String.IsNullOrWhiteSpace(txtDOC_INCAP_MEDICA.Text), "", txtDOC_INCAP_MEDICA.Text.Trim())))
            parametros.Add(New SqlParameter("@DOC_RESUMEN_ATENCION", If(String.IsNullOrWhiteSpace(txtDOC_RESUMEN_ATENCION.Text), "", txtDOC_RESUMEN_ATENCION.Text.Trim())))
            parametros.Add(New SqlParameter("@DOC_FOTO_CEDULA", If(String.IsNullOrWhiteSpace(txtDOC_FOTO_CEDULA.Text), "", txtDOC_FOTO_CEDULA.Text.Trim())))
            parametros.Add(New SqlParameter("@DOC_REG_CIV_NACIMIENTO", If(String.IsNullOrWhiteSpace(txtDOC_REG_CIV_NACIMIENTO.Text), "", txtDOC_REG_CIV_NACIMIENTO.Text.Trim())))
            parametros.Add(New SqlParameter("@DOC_FURIPS", If(String.IsNullOrWhiteSpace(txtDOC_FURIPS.Text), "", txtDOC_FURIPS.Text.Trim())))
            Dim dsResultado = cls.EjecutarSPConResultado("SP_ActualizarRegistroCarga", parametros)
            If dsResultado.Tables.Count > 0 AndAlso dsResultado.Tables(0).Rows.Count > 0 Then
                Dim resultado As DataRow = dsResultado.Tables(0).Rows(0)
                Dim exito As Boolean = CBool(resultado("Exito"))
                Dim mensaje As String = resultado("Mensaje").ToString()
                If exito Then
                    Dim script As String = String.Format(
                    "document.getElementById('modalEditar').classList.remove('show'); " &
                    "alert(' {0}');",
                   mensaje.Replace("'", "\'"))
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaExito", script, True)
                    CargarGridFormularios(CDate(txtFecDesde.Text), CDate(txtFecHasta.Text), txtModalNIT.Text)
                    RegistrarLog($"Registro actualizado exitosamente: {hfNoRadicacion.Value} - {txtIDENTIFICACION.Text}",
                       "INFO",
                       Session("usuario").ToString(),
                       "ActualizarRegistro",
                       hfNoRadicacion.Value)
                Else

                    Dim script As String = String.Format(
                    "alert(' Error: {0}');",
                    mensaje.Replace("'", "\'"))
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaError", script, True)
                    RegistrarLog($"Error al actualizar {hfNoRadicacion.Value}: {mensaje}",
                       "ERROR",
                       Session("usuario").ToString(),
                       "ActualizarRegistro",
                       hfNoRadicacion.Value)
                End If
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaNoRespuesta",
                "alert(' No se obtuvo respuesta del procedimiento almacenado');", True)
            End If
        Catch ex As Exception
            Dim mensajeError As String = ex.Message.Replace("'", "\'").Replace(vbCrLf, " ").Replace(vbLf, " ")
            Dim script As String = String.Format("alert(' Error al actualizar registro: {0}');", mensajeError)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaExcepcion", script, True)
            RegistrarLog($"Error crítico en btnActualizarModal_Click: {ex.Message} | StackTrace: {ex.StackTrace}",
               "ERROR",
               Session("usuario").ToString(),
               "ActualizarRegistro",
               If(hfNoRadicacion.Value IsNot Nothing, hfNoRadicacion.Value, ""))
        End Try
    End Sub
    Protected Sub btnCargar_Click(sender As Object, e As EventArgs)
        Try
            Dim resultadoCargados As New List(Of String)
            Dim resultadoFallidos As New List(Of String)
            Dim nit As String
            For Each fila As GridViewRow In GridView1.Rows
                Dim chk As CheckBox = CType(fila.FindControl("chkSeleccionar"), CheckBox)
                If chk IsNot Nothing AndAlso chk.Checked Then
                    Dim estadoCarga As String = GridView1.DataKeys(fila.RowIndex).Values("ESTADO_CARGA").ToString()
                    Dim numRadicacion As String = GridView1.DataKeys(fila.RowIndex).Values("NO_RADICACION").ToString()
                    nit = GridView1.DataKeys(fila.RowIndex).Values("NIT").ToString()
                    Dim numIdenti As String = GridView1.DataKeys(fila.RowIndex).Values("NUMERO_IDENTIFICACION").ToString()
                    If estadoCarga <> "OK" Then
                        Continue For
                    End If
                    sql = $"SELECT * FROM RADICACIONES_RESULTADO_CARGA 
                        WHERE NO_RADICACION='{numRadicacion}' 
                        AND NIT='{nit}' 
                        AND NUMERO_IDENTIFICACION='{numIdenti}' 
                         ORDER BY NO_RADICACION ASC"
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows.Count = 0 Then
                        resultadoFallidos.Add(numRadicacion & " (" & numIdenti & ") → No existe en ResultadoCarga")
                        Continue For
                    End If
                    Dim row As DataRow = ds.Tables(0).Rows(0)
                    Dim fechaRecepcion, fechaInicio, fechaFin, fechaEmpresa, fechaCausacion, fechaFinProrroga As DateTime
                    If Not DateTime.TryParse(row("FECHA_RECEPCION").ToString(), fechaRecepcion) Then Continue For
                    If Not DateTime.TryParse(row("FECHA_INICIO_INCAPACIDAD").ToString(), fechaInicio) Then Continue For
                    If Not DateTime.TryParse(row("FECHA_FIN_INCAPACIDAD").ToString(), fechaFin) Then Continue For
                    If Not DateTime.TryParse(row("FECRECEMP").ToString(), fechaEmpresa) Then Continue For
                    If Not DateTime.TryParse(row("FECCAU").ToString(), fechaCausacion) Then Continue For
                    Dim prorroga As String = "N"
                    sql = $"SELECT TOP 1 FECHA_FIN_INCAPACIDAD 
                        FROM RADICACIONES 
                        WHERE NUMERO_IDENTIFICACION='{row("NUMERO_IDENTIFICACION")}' 
                        AND NIT='{row("NIT")}' 
                        AND DIAGNOSTICO='{row("DIAGNOSTICO")}' 
                        ORDER BY NO_RADICACION DESC"
                    dsDos = cls.CrearDS(sql)
                    If dsDos.Tables(0).Rows.Count > 0 AndAlso DateTime.TryParse(dsDos.Tables(0).Rows(0)("FECHA_FIN_INCAPACIDAD").ToString(), fechaFinProrroga) Then
                        Dim diferenciaDias = (fechaInicio - fechaFinProrroga).Days
                        If diferenciaDias > 0 AndAlso diferenciaDias + 1 <= 30 Then
                            prorroga = "S"
                        End If
                    End If
                    sql = $"INSERT INTO RADICACIONES 
                        (NO_RADICACION,NIT,NUMERO_IDENTIFICACION,FECHA_RECEPCION,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,
                        DIAS_INCAPACIDAD,DIAGNOSTICO,ORIGEN_ENFERMEDAD,TIPO_CONTINGENCIA,TIPO_ATENCION,TRAMITE,
                        TOTAL_DOCUMENTOS_ENTREGADOS,ESTADO_INCAPACIDAD,FECRECEMP,PRORGA,OBSERV,
                        TXTMEDNUMIDE,TXTMEDNOM,TXTMEDRM,TXTMEDTELCTO,TXTNUMINCEPS,TIPLOT,CAUDEV,FLGREL,FECCAU,VALINC) 
                        VALUES (
                        '{row("NO_RADICACION")}', '{row("NIT")}', '{row("NUMERO_IDENTIFICACION")}', '{fechaRecepcion:yyyy/MM/dd}', 
                        '{fechaInicio:yyyy/MM/dd}', '{fechaFin:yyyy/MM/dd}', '{row("DIAS_INCAPACIDAD")}', '{row("DIAGNOSTICO")}', 
                        '{row("ORIGEN_ENFERMEDAD")}', '{row("TIPO_CONTINGENCIA")}', '{row("TIPO_ATENCION")}', '{row("TRAMITE")}', 
                        '{row("TOTAL_DOCUMENTOS_ENTREGADOS")}', '1', '{fechaEmpresa:yyyy/MM/dd}', '{prorroga}', '{row("OBSERV")}', 
                        '{row("TXTMEDNUMIDE")}', '{row("TXTMEDNOM")}', '{row("TXTMEDRM")}', '{row("TXTMEDTELCTO")}', '{row("TXTNUMINCEPS")}', 
                        '0', '0', '{row("FLGREL")}', '{fechaCausacion:yyyy/MM/dd}', '{row("VALINC")}' )"
                    cls.CrearDS(sql)
                    RegistrarAccionUsuario("REGISTRO_NUEVO")
                    sql = $"SELECT TOP 1 NUMRAD 
                        FROM RADICACIONES 
                        WHERE NO_RADICACION='{row("NO_RADICACION")}' 
                        AND NIT='{row("NIT")}' 
                        AND NUMERO_IDENTIFICACION='{row("NUMERO_IDENTIFICACION")}' 
                        AND FECHA_INICIO_INCAPACIDAD='{fechaInicio:yyyy/MM/dd}' 
                        AND FECHA_FIN_INCAPACIDAD='{fechaFin:yyyy/MM/dd}' 
                        ORDER BY NO_RADICACION DESC"
                    dsDos = cls.CrearDS(sql)
                    Dim numRad As String = dsDos.Tables(0).Rows(0)("NUMRAD").ToString()
                    sql = $"INSERT INTO RADICACIONES_DOCUMENTOS_ANEXOS 
                        (NO_RADICACION,DOCUMENTO_ANEXO) 
                        VALUES ('{numRad}', '{row("TOTAL_DOCUMENTOS_ENTREGADOS")}')"
                    cls.Ejecutar(sql)
                    creaRtaEps(numRad, row("NO_RADICACION"), row("NUMERO_IDENTIFICACION"), row("DIAGNOSTICO"), fechaInicio, fechaFin, row("DIAS_INCAPACIDAD"))
                    mdIncap.ActualizarFecRtaeps(numRad)
                    sql = $"DELETE FROM RADICACIONES_RESULTADO_CARGA 
                        WHERE NO_RADICACION='{numRadicacion}' 
                        AND NUMERO_IDENTIFICACION='{row("NUMERO_IDENTIFICACION")}' 
                        AND ESTADO_CARGA='Ok' 
                        AND DIAGNOSTICO='{row("DIAGNOSTICO")}'"
                    cls.CrearDS(sql)
                    resultadoCargados.Add(numRadicacion & " (" & numIdenti & ")")
                End If
            Next
            Dim fechaIniSelec As Date = CDate(txtFecDesde.Text)
            Dim fechaFinSelec As Date = CDate(txtFecHasta.Text)
            sql = $"SELECT * FROM RADICACIONES_RESULTADO_CARGA WHERE  NIT='{nit}' AND FECHA_RECEPCION BETWEEN '{fechaIniSelec}' AND '{fechaFinSelec}' ORDER BY NO_RADICACION ASC "
            ds = cls.CrearDS(sql)
            GridView1.DataSource = If(ds.Tables(0).Rows.Count > 0, ds, Nothing)
            GridView1.DataBind()
            btnCargar.Visible = (ds.Tables(0).Rows.Count > 0)
            If resultadoCargados.Count > 0 Then
                reportarExito("Se cargaron correctamente: " & String.Join(", ", resultadoCargados))
            End If
            If resultadoFallidos.Count > 0 Then
                reportarError("Fallaron: " & String.Join(", ", resultadoFallidos))
            End If
        Catch ex As Exception
            reportarError("Error inesperado en btnCargar_Click: " & ex.Message)
        End Try
    End Sub
    Private Function ParseFechaSeguro(texto As String) As Object
        If String.IsNullOrWhiteSpace(texto) Then
            Return DBNull.Value
        End If
        Dim fecha As Date
        If Date.TryParseExact(texto.Trim(), "yyyy-MM-dd", Globalization.CultureInfo.InvariantCulture,
                          Globalization.DateTimeStyles.None, fecha) Then
            Return fecha
        End If
        If Date.TryParseExact(texto.Trim(), "dd/MM/yyyy", Globalization.CultureInfo.InvariantCulture,
                          Globalization.DateTimeStyles.None, fecha) Then
            Return fecha
        End If
        If Date.TryParse(texto.Trim(), fecha) Then
            Return fecha
        End If
        Return DBNull.Value
    End Function
    Private Sub UnirYDescargarPdfs(numeroIdent As String, numRadicacion As String)
        Const nit As String = "860015536"
        numeroIdent = numeroIdent.Trim()
        numRadicacion = numRadicacion.Trim()
        Dim remoteDir As String = $"pruebaformdos/{nit}/{numeroIdent}/{numRadicacion}"
        Dim share As New ShareClient(connectionStringAzure, shareName)
        Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)
        If Not dirClient.Exists().Value Then
            lblMensaje.Text = $"No existe la carpeta: {remoteDir} en el File Share."
            lblMensaje.ForeColor = System.Drawing.Color.Red
            Exit Sub
        End If
        Dim pdfStreams As New List(Of MemoryStream)
        Dim archivosProblematicos As New List(Of String)
        For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
            If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                Dim fileClient = dirClient.GetFileClient(item.Name)
                Try
                    Using tmpStream As New MemoryStream()
                        Dim download = fileClient.Download()
                        Using stream As Stream = download.Value.Content
                            stream.CopyTo(tmpStream)
                        End Using
                        tmpStream.Position = 0
                        Dim unlockedBytes As Byte()
                        Try
                            unlockedBytes = DesbloquearPdfParaFusion(tmpStream.ToArray(), numeroIdent, item.Name)
                            pdfStreams.Add(New MemoryStream(unlockedBytes))
                        Catch ex As Exception
                            archivosProblematicos.Add($"{item.Name}: {ex.Message}")
                            RegistrarLog($"Error procesando {item.Name}: {ex.Message}",
                                   "ERROR", Session("usuario"), "UnirPDFs", numRadicacion)
                        End Try
                    End Using
                Catch ex As Exception
                    archivosProblematicos.Add($"{item.Name}: Error descarga")
                    RegistrarLog($"Error descargando {item.Name}: {ex.Message}",
                           "ERROR", Session("usuario"), "UnirPDFs", numRadicacion)
                    Continue For
                End Try
            End If
        Next
        If pdfStreams.Count = 0 Then
            Dim mensaje As String = "No se encontraron archivos PDF válidos para unir."
            If archivosProblematicos.Count > 0 Then
                mensaje &= "<br/>Archivos con problemas:<br/>" & String.Join("<br/>", archivosProblematicos)
            End If
            lblMensaje.Text = mensaje
            lblMensaje.ForeColor = System.Drawing.Color.Red
            Exit Sub
        End If
        Using mergedStream As New MemoryStream()
            Dim pdfWriter As New iText.Kernel.Pdf.PdfWriter(mergedStream)
            pdfWriter.SetCloseStream(False)
            Using mergedDoc As New iText.Kernel.Pdf.PdfDocument(pdfWriter)
                Dim pdfMerger As New iText.Kernel.Utils.PdfMerger(mergedDoc)
                Dim pdfsProcesados As Integer = 0
                For Each msStream In pdfStreams
                    Try
                        msStream.Position = 0
                        Dim reader As New iText.Kernel.Pdf.PdfReader(msStream)
                        Using pdfDoc As New iText.Kernel.Pdf.PdfDocument(reader)
                            pdfMerger.Merge(pdfDoc, 1, pdfDoc.GetNumberOfPages())
                            pdfsProcesados += 1
                        End Using
                    Catch ex As Exception
                        RegistrarLog($"Error fusionando PDF #{pdfsProcesados + 1}: {ex.Message}",
                               "ERROR", Session("usuario"), "UnirPDFs", numRadicacion)
                        Continue For
                    End Try
                Next
                If pdfsProcesados = 0 Then
                    lblMensaje.Text = "Error: No se pudo fusionar ningún PDF."
                    lblMensaje.ForeColor = System.Drawing.Color.Red
                    Exit Sub
                End If
            End Using
            mergedStream.Position = 0
            Dim mergedName = $"{numRadicacion}.pdf"
            Response.Clear()
            Response.ContentType = "application/pdf"
            Response.AddHeader("Content-Disposition", $"attachment; filename={mergedName}")
            mergedStream.CopyTo(Response.OutputStream)
            Response.Flush()
            Response.End()
        End Using
        If archivosProblematicos.Count > 0 Then
            RegistrarLog($"PDFs fusionados con advertencias. Archivos omitidos: {String.Join(", ", archivosProblematicos)}",
                   "WARNING", Session("usuario"), "UnirPDFs", numRadicacion)
        End If
    End Sub
    Private Function DesbloquearPdfParaFusion(pdfBytes As Byte(), password As String, nombreArchivo As String) As Byte()
        Dim usuarioLog As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SYSTEM")

        ' ---------- 1. Verificar si está cifrado ----------
        Dim estaCifrado As Boolean = False
        Try
            Using msTest As New MemoryStream(pdfBytes)
                Using testReader As New iText.Kernel.Pdf.PdfReader(msTest)
                    Using testDoc As New iText.Kernel.Pdf.PdfDocument(testReader)
                        estaCifrado = testDoc.GetReader().IsEncrypted()
                    End Using
                End Using
            End Using

            If Not estaCifrado Then
                RegistrarLog($"PDF {nombreArchivo} no está encriptado. Se devuelve sin cambios.",
                         "INFO", usuarioLog, "DesbloquearPDF", nombreArchivo)
                Return pdfBytes
            End If
        Catch ex As Exception
            ' Si no se puede abrir sin contraseña, normalmente está cifrado con clave de usuario
            estaCifrado = True
            RegistrarLog($"No se pudo abrir {nombreArchivo} sin contraseña ({ex.GetType().Name}). Se intentará desbloquear.",
                     "INFO", usuarioLog, "DesbloquearPDF", nombreArchivo)
        End Try

        ' ---------- 2. Contraseñas candidatas ----------
        Dim candidatas As New List(Of Byte())
        Dim pwd As String = If(password, "").Trim()

        candidatas.Add(System.Text.Encoding.UTF8.GetBytes(pwd))
        candidatas.Add(System.Text.Encoding.GetEncoding("ISO-8859-1").GetBytes(pwd))
        If pwd <> password AndAlso password IsNot Nothing Then
            candidatas.Add(System.Text.Encoding.UTF8.GetBytes(password))
        End If
        ' Sin contraseña (por si solo tiene contraseña de propietario)
        candidatas.Add(New Byte() {})

        Dim ultimoError As String = ""

        ' ---------- 3. Método 1: PdfMerger ----------
        For Each clave As Byte() In candidatas
            Try
                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                If clave.Length > 0 Then readerProps.SetPassword(clave)

                Using msInput As New MemoryStream(pdfBytes)
                    Using pdfReader As New iText.Kernel.Pdf.PdfReader(msInput, readerProps)
                        pdfReader.SetUnethicalReading(True)
                        Using msOutput As New MemoryStream()
                            Dim pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                            pdfWriter.SetCloseStream(False)
                            Dim numPaginas As Integer
                            Using pdfDocSalida As New iText.Kernel.Pdf.PdfDocument(pdfWriter)
                                Dim merger As New iText.Kernel.Utils.PdfMerger(pdfDocSalida)
                                Using pdfDocEntrada As New iText.Kernel.Pdf.PdfDocument(pdfReader)
                                    numPaginas = pdfDocEntrada.GetNumberOfPages()
                                    merger.Merge(pdfDocEntrada, 1, numPaginas)
                                End Using
                            End Using ' aquí se cierra y se escribe el PDF de salida
                            RegistrarLog($"Método 1 OK para {nombreArchivo}: {numPaginas} páginas copiadas.",
                                     "INFO", usuarioLog, "DesbloquearPDF", nombreArchivo)
                            Return msOutput.ToArray()
                        End Using
                    End Using
                End Using
            Catch ex As Exception
                ultimoError = $"{ex.GetType().Name}: {ex.Message}"
            End Try
        Next
        RegistrarLog($"Método 1 (PdfMerger) falló para {nombreArchivo}: {ultimoError}",
                 "WARNING", usuarioLog, "DesbloquearPDF", nombreArchivo)

        ' ---------- 4. Método 2: CopyPagesTo ----------
        For Each clave As Byte() In candidatas
            Try
                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                If clave.Length > 0 Then readerProps.SetPassword(clave)

                Using msInput As New MemoryStream(pdfBytes)
                    Using pdfReader As New iText.Kernel.Pdf.PdfReader(msInput, readerProps)
                        pdfReader.SetUnethicalReading(True)
                        Using pdfDocEntrada As New iText.Kernel.Pdf.PdfDocument(pdfReader)
                            Using msOutput As New MemoryStream()
                                Dim pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                                pdfWriter.SetCloseStream(False)
                                Dim numPaginas As Integer = pdfDocEntrada.GetNumberOfPages()
                                Using pdfDocSalida As New iText.Kernel.Pdf.PdfDocument(pdfWriter)
                                    pdfDocEntrada.CopyPagesTo(1, numPaginas, pdfDocSalida)
                                End Using
                                RegistrarLog($"Método 2 (CopyPagesTo) OK para {nombreArchivo}: {numPaginas} páginas copiadas.",
                                         "INFO", usuarioLog, "DesbloquearPDF", nombreArchivo)
                                Return msOutput.ToArray()
                            End Using
                        End Using
                    End Using
                End Using
            Catch ex As Exception
                ultimoError = $"{ex.GetType().Name}: {ex.Message}"
            End Try
        Next
        RegistrarLog($"Método 2 (CopyPagesTo) falló para {nombreArchivo}: {ultimoError}",
                 "WARNING", usuarioLog, "DesbloquearPDF", nombreArchivo)

        ' ---------- 5. Método 3: reescritura directa (PdfDocument reader+writer) ----------
        For Each clave As Byte() In candidatas
            Try
                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                If clave.Length > 0 Then readerProps.SetPassword(clave)

                Using msInput As New MemoryStream(pdfBytes)
                    Using msOutput As New MemoryStream()
                        Dim pdfReader As New iText.Kernel.Pdf.PdfReader(msInput, readerProps)
                        pdfReader.SetUnethicalReading(True)
                        Dim pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                        pdfWriter.SetCloseStream(False)
                        ' Sin WriterProperties de cifrado => la salida queda sin contraseña
                        Using pdfDoc As New iText.Kernel.Pdf.PdfDocument(pdfReader, pdfWriter)
                        End Using
                        RegistrarLog($"Método 3 (reescritura) OK para {nombreArchivo}.",
                                 "INFO", usuarioLog, "DesbloquearPDF", nombreArchivo)
                        Return msOutput.ToArray()
                    End Using
                End Using
            Catch ex As Exception
                ultimoError = $"{ex.GetType().Name}: {ex.Message}"
            End Try
        Next
        RegistrarLog($"Método 3 (reescritura) falló para {nombreArchivo}: {ultimoError}",
                 "WARNING", usuarioLog, "DesbloquearPDF", nombreArchivo)

        ' ---------- 6. Todos fallaron ----------
        Throw New Exception($"No se pudo desbloquear {nombreArchivo} con ningún método disponible. Último error: {ultimoError}")
    End Function
    Protected Sub btnDescargarExcel_Click(sender As Object, e As EventArgs)
        Try
            Dim sql As String = "SELECT NIT FROM [" & databaseo & "]..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            Dim ds As DataSet = cls.CrearDS(sql)
            Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()
            Dim fechaIniSelec As String = CDate(Me.txtFecDesde.Text).ToString("yyyy-MM-dd")
            sql = $"SELECT 
            R.NO_RADICACION,
            R.NIT,
            R.NUMERO_IDENTIFICACION,
            R.FECRECEMP,
            R.FECHA_RECEPCION,
            R.FECHA_INICIO_INCAPACIDAD,
            R.FECHA_FIN_INCAPACIDAD,
            R.DIAS_INCAPACIDAD,
            R.DIAGNOSTICO,
            O.DESCRIPCION_ORIGEN_ENFERMEDAD,
            T.DESCRIPCION_TIPO_CONTINGENCIA,
            A.DESCRIPCION_TIPO_ATENCION,
            I.DESCRIPCION_TRAMITE,
            R.TOTAL_DOCUMENTOS_ENTREGADOS,
            R.TOTAL_DOCUMENTOS_ENTREGADOS AS DOCUMENTO_ANEXO,
            R.OBSERV,
            R.TXTMEDNUMIDE,
            R.TXTMEDNOM,
            R.TXTMEDRM,
            R.TXTMEDTELCTO,
            R.TXTNUMINCEPS,
            R.FLGREL,
            R.FECCAU,
            R.VALINC
            FROM 
            [{databaseo}]..RADICACIONES R
            LEFT JOIN
            [{databaseo}]..ORIGEN_ENFERMEDADES O ON R.ORIGEN_ENFERMEDAD = O.ORIGEN_ENFERMEDAD
            LEFT JOIN 
            [{databaseo}]..TIPOS_CONTINGENCIAS T ON R.TIPO_CONTINGENCIA = T.TIPO_CONTINGENCIA
            LEFT JOIN 
            [{databaseo}]..TIPOS_ATENCION A ON R.TIPO_ATENCION = A.TIPO_ATENCION
            LEFT JOIN 
            [{databaseo}]..TRAMITES I ON R.TRAMITE = I.TRAMITE
            WHERE
            R.FECHA_RECEPCION = '{fechaIniSelec}' AND R.NIT = '{nit}'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No hay registros para exportar.")
                Return
            End If
            Dim wb As New ClosedXML.Excel.XLWorkbook()
            Dim ws = wb.Worksheets.Add("Incapacidades_gestionadas")
            ws.Cell(1, 1).InsertTable(ds.Tables(0), False)
            Dim fileName = $"Incapacidades_gestionadas_{DateTime.Now:yyyyMMdd}.xlsx"
            Dim filePath = Server.MapPath("~/TempExcel/" & fileName)
            Dim carpetaTemporal = Path.GetDirectoryName(filePath)
            If Not Directory.Exists(carpetaTemporal) Then Directory.CreateDirectory(carpetaTemporal)
            wb.SaveAs(filePath)
            Response.Clear()
            Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            Response.AppendHeader("Content-Disposition", $"attachment; filename={fileName}")
            Response.TransmitFile(filePath)
            Response.Flush()

            Try
                File.Delete(filePath)
            Catch exClean As Exception
                RegistrarLog($"Error limpiando temporal Excel: {exClean.Message}", "WARNING", Session("usuario"), "DescargarExcel", "")
            End Try

            Response.SuppressContent = True
            HttpContext.Current.ApplicationInstance.CompleteRequest()
        Catch ex As Exception
            reportarError("Error al generar Excel: " & ex.Message)
        End Try
    End Sub
    Private Sub creaRtaEps(ByVal numeroRad As String, ByVal noRadicacion As String, ByVal numeroIdentificacion As String, ByVal diagnostico As String, ByVal fecIniNueva As DateTime, ByVal fecFinNueva As DateTime, ByVal diasIncapNueva As String)
        Try
            sql = "INSERT INTO RTAEPS (NUMLOTE,NUMRAD,NUMDIAREC,ULTNUMDIAREC,FECCOB,FECPAG) " &
              " VALUES " &
              " ('" & numeroRad & "', '" & numeroRad & "', '0', '0', NULL, NULL)"
            cls.Ejecutar(sql)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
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
    Private Function UnirPdfsITextBytes(pdfBytesList As List(Of Byte())) As Byte()
        Using salida As New MemoryStream()
            Dim writer As New iText.Kernel.Pdf.PdfWriter(salida)
            writer.SetCloseStream(False)
            Using docDestino As New iText.Kernel.Pdf.PdfDocument(writer)
                Dim merger As New iText.Kernel.Utils.PdfMerger(docDestino)
                For Each bytes As Byte() In pdfBytesList
                    Using msIn As New MemoryStream(bytes)
                        Using docOrigen As New iText.Kernel.Pdf.PdfDocument(New iText.Kernel.Pdf.PdfReader(msIn))
                            merger.Merge(docOrigen, 1, docOrigen.GetNumberOfPages())
                        End Using
                    End Using
                Next
            End Using
            Return salida.ToArray()
        End Using
    End Function

    Private Function ObtenerDirectorioAzure(share As ShareClient, ruta As String) As ShareDirectoryClient
        Dim dir = share.GetRootDirectoryClient()
        For Each parte In ruta.Trim("/"c).Split("/"c)
            If String.IsNullOrEmpty(parte) Then Continue For
            dir = dir.GetSubdirectoryClient(parte)
            dir.CreateIfNotExists()
        Next
        Return dir
    End Function

    Protected Sub btnAzure_Click(sender As Object, e As EventArgs) Handles btnAzure.Click
        ocultarMensajes()
        Dim errores As New List(Of String)
        Dim subidos As Integer = 0

        Try
            Dim share As New ShareClient(connectionStringAzure, shareName)

            For Each row As GridViewRow In GridView1.Rows
                If row.RowType <> DataControlRowType.DataRow Then Continue For

                Dim numRadicacion As String = GridView1.DataKeys(row.RowIndex).Values("NO_RADICACION").ToString().Trim()
                Dim numeroIdent As String = GridView1.DataKeys(row.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim nit As String = GridView1.DataKeys(row.RowIndex).Values("NIT").ToString().Trim()

                Try
                    ' ── Origen: pruebaformdos/{nit}/{cedula}/{radicacion} ──
                    Dim dirOrigen = share.GetDirectoryClient($"pruebaformdos/{nit}/{numeroIdent}/{numRadicacion}")
                    If Not dirOrigen.Exists().Value Then
                        errores.Add($"{numRadicacion}: no existe pruebaformdos/{nit}/{numeroIdent}/{numRadicacion}")
                        Continue For
                    End If

                    ' ── Descargar y desbloquear ──
                    Dim pdfBytesList As New List(Of Byte())
                    For Each item As ShareFileItem In dirOrigen.GetFilesAndDirectories()
                        If item.IsDirectory OrElse Not item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then Continue For
                        Try
                            Dim bytes As Byte()
                            Using tmp As New MemoryStream()
                                Using stream As Stream = dirOrigen.GetFileClient(item.Name).Download().Value.Content
                                    stream.CopyTo(tmp)
                                End Using
                                bytes = tmp.ToArray()
                            End Using
                            pdfBytesList.Add(DesbloquearPdfParaFusion(bytes, numeroIdent, item.Name))
                        Catch ex As Exception
                            errores.Add($"{numRadicacion}: error con '{item.Name}': {ex.Message}")
                        End Try
                    Next

                    If pdfBytesList.Count = 0 Then
                        errores.Add($"{numRadicacion}: no hay PDFs válidos")
                        Continue For
                    End If

                    ' ── Unir con iText (o usar directo si es uno) ──
                    Dim bytesFinal As Byte() = If(pdfBytesList.Count = 1, pdfBytesList(0), UnirPdfsITextBytes(pdfBytesList))

                    ' ── Destino: {nit}/{cedula}/{radicacion}.pdf ──
                    Dim dirDestino = ObtenerDirectorioAzure(share, $"{nit}/{numeroIdent}")
                    Dim fileDestino = dirDestino.GetFileClient($"{numRadicacion}.pdf")
                    fileDestino.Create(bytesFinal.Length)

                    Const blockSize As Integer = 4 * 1024 * 1024
                    Dim offset As Long = 0
                    Do While offset < bytesFinal.Length
                        Dim tam As Integer = CInt(Math.Min(blockSize, bytesFinal.Length - offset))
                        Using chunk As New MemoryStream(bytesFinal, CInt(offset), tam)
                            fileDestino.UploadRange(New HttpRange(offset, tam), chunk)
                        End Using
                        offset += tam
                    Loop

                    subidos += 1

                Catch ex As Exception
                    errores.Add($"{numRadicacion} ({numeroIdent}): {ex.Message} | {ex.GetType().Name}")
                    RegistrarLog(ex.ToString(), "ERROR", Session("usuario").ToString(), "CargarAzure", numRadicacion)
                End Try
            Next

            If errores.Count > 0 Then
                reportarAdvertencia($"Subidos: {subidos}<br/>" & String.Join("<br/>", errores))
            Else
                reportarExito($"Proceso completado. Archivos subidos: {subidos}")
            End If

        Catch ex As Exception
            reportarError("Error general en Cargar Azure: " & ex.Message)
            RegistrarLog(ex.ToString(), "ERROR", Session("usuario").ToString(), "CargarAzure", "")
        End Try
    End Sub
    Protected Sub btnActualizar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles imgbttActualizar_Click.Click
        Try
            Dim numRadicacion As String = ""
            Dim numeroIdentificacion As String = ""
            Dim nitEmpresa As String = ""
            For Each row As GridViewRow In GridView1.Rows
                If row.RowType = DataControlRowType.DataRow Then
                    Dim chk As CheckBox = TryCast(row.FindControl("chkSeleccionar"), CheckBox)
                    If chk IsNot Nothing AndAlso chk.Checked Then
                        numRadicacion = GridView1.DataKeys(row.RowIndex).Values("NO_RADICACION").ToString().Trim()
                        numeroIdentificacion = GridView1.DataKeys(row.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                        nitEmpresa = GridView1.DataKeys(row.RowIndex).Values("NIT").ToString().Trim()
                        Exit For
                    End If
                End If
            Next
            If String.IsNullOrEmpty(numRadicacion) Then
                reportarAdvertencia("Debe seleccionar un registro para actualizar.")
                Exit Sub
            End If
            sql = $"SELECT ESTADO_CARGA, NUMERO_IDENTIFICACION, NIT 
            FROM RADICACIONES_RESULTADO_CARGA 
            WHERE NO_RADICACION = '{numRadicacion}' 
            AND NUMERO_IDENTIFICACION = '{numeroIdentificacion}'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontró la radicación")
                Exit Sub
            End If
            Dim estado As String = ds.Tables(0).Rows(0)("ESTADO_CARGA").ToString()
            If estado = "EMPLEADO NO EXISTE" Then
                sql = $"SELECT * FROM {databaseo}..EMPLEADO 
                WHERE NUMERO_IDENTIFICACION = '{numeroIdentificacion}' 
                AND NIT_EMPRESA = '{nitEmpresa}'"
                dsDos = cls.CrearDS(sql)
                If dsDos.Tables(0).Rows.Count > 0 Then
                    sql = $"UPDATE RADICACIONES_RESULTADO_CARGA 
                    SET ESTADO_CARGA = 'OK' 
                    WHERE NO_RADICACION = '{numRadicacion}' 
                    AND NUMERO_IDENTIFICACION = '{numeroIdentificacion}'"
                    cls.Ejecutar(sql)
                    reportarExito($"Empleado encontrado. Estado actualizado a OK para radicación {numRadicacion}")
                    Dim fechaIniSelec As Date = CDate(txtFecDesde.Text)
                    Dim fechaFinSelec As Date = CDate(txtFecHasta.Text)
                    CargarGridFormularios(fechaIniSelec, fechaFinSelec, nitEmpresa)
                    RegistrarLog($"Estado actualizado de 'EMPLEADO NO EXISTE' a 'OK' para radicación {numRadicacion}",
                    "INFO",
                    Session("usuario").ToString(),
                    "ActualizarEstado",
                    numRadicacion)
                Else
                    reportarAdvertencia($"El empleado con identificación {numeroIdentificacion} aún no existe en el sistema")
                    RegistrarLog($"Empleado {numeroIdentificacion} no encontrado para radicación {numRadicacion}",
                    "WARNING",
                    Session("usuario").ToString(),
                    "ActualizarEstado",
                    numRadicacion)
                End If
                Exit Sub
            End If
            reportarAdvertencia($"El registro tiene estado '{estado}'. Esta función solo actualiza registros con estado 'EMPLEADO NO EXISTE'.")
        Catch ex As Exception
            reportarError("Error al actualizar estado: " & ex.Message)
            RegistrarLog($"Error en btnActualizar_Click: {ex.Message} | StackTrace: {ex.StackTrace}",
            "ERROR",
            Session("usuario").ToString(),
            "ActualizarEstado",
            "")
        End Try
    End Sub
    Protected Sub btnDescargarPdfs_Click(sender As Object, e As EventArgs) Handles btnDescargarPdfs.Click
        Dim rutaBaseLocal As String = ""
        Dim zipPath As String = ""
        Try
            If String.IsNullOrWhiteSpace(txtFecDesde.Text) Then
                reportarAdvertencia("Debe ingresar la fecha desde.")
                Return
            End If

            Dim fechaIni As Date = CDate(txtFecDesde.Text)
            Dim fechaFin As Date = If(String.IsNullOrWhiteSpace(txtFecHasta.Text), fechaIni, CDate(txtFecHasta.Text))
            Dim nombreZip As String = If(fechaIni = fechaFin,
                                     fechaIni.ToString("yyyy-MM-dd"),
                                     fechaIni.ToString("yyyyMMdd") & "_" & fechaFin.ToString("yyyyMMdd"))

            Dim connStr As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

            ' ---------- NIT de la empresa en sesión ----------
            Dim nitEmpresa As String = ""
            Using cn As New SqlConnection(connStr)
                cn.Open()
                Using cmd As New SqlCommand("SELECT NIT FROM EMPRESAS WHERE CODEMP=@CODEMP", cn)
                    cmd.Parameters.Add("@CODEMP", SqlDbType.VarChar, 20).Value = Session("empresa").ToString()
                    Dim r = cmd.ExecuteScalar()
                    If r Is Nothing Then
                        reportarError("No se encontró el NIT de la empresa.")
                        Return
                    End If
                    nitEmpresa = r.ToString().Trim()
                End Using
            End Using

            ' ---------- Carpeta temporal única ----------
            Dim carpetaServidor As String = Server.MapPath("~/TempPdfs/")
            If Not Directory.Exists(carpetaServidor) Then Directory.CreateDirectory(carpetaServidor)
            Dim idTemp As String = Guid.NewGuid().ToString("N")
            rutaBaseLocal = Path.Combine(carpetaServidor, idTemp)
            zipPath = rutaBaseLocal & ".zip"
            Directory.CreateDirectory(rutaBaseLocal)

            ' ---------- Consultar registros (se carga todo en memoria) ----------
            Dim dtRegs As New DataTable()
            Using cn As New SqlConnection(connStr)
                Using cmd As New SqlCommand("
                SELECT NUM_RADICACION_WEB, NUMERO_IDENTIFICACION, NIT
                FROM RADICACIONES_FORMULARIOS
                WHERE CAST(FEC_RADICACION_SIST AS DATE) BETWEEN @FechaIni AND @FechaFin
                  AND NIT = @NIT", cn)
                    cmd.Parameters.Add("@FechaIni", SqlDbType.Date).Value = fechaIni
                    cmd.Parameters.Add("@FechaFin", SqlDbType.Date).Value = fechaFin
                    cmd.Parameters.Add("@NIT", SqlDbType.VarChar, 20).Value = nitEmpresa
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dtRegs)
                    End Using
                End Using
            End Using

            If dtRegs.Rows.Count = 0 Then
                reportarAdvertencia($"No hay radicaciones entre {fechaIni:dd/MM/yyyy} y {fechaFin:dd/MM/yyyy} para el NIT {nitEmpresa}.")
                Return
            End If

            Dim totalUnidos As Integer = 0
            Dim errores As New List(Of String)
            Dim share As New ShareClient(connectionStringAzure, shareName)

            ' ---------- Procesar cada radicación ----------
            For Each reg As DataRow In dtRegs.Rows
                Dim numRadicacion As String = reg("NUM_RADICACION_WEB").ToString().Trim()
                Dim numeroIdent As String = reg("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim nit As String = reg("NIT").ToString().Trim()

                Try
                    If String.IsNullOrWhiteSpace(numRadicacion) OrElse
                   String.IsNullOrWhiteSpace(numeroIdent) OrElse
                   String.IsNullOrWhiteSpace(nit) Then
                        errores.Add($"Faltan datos - Rad:{numRadicacion}, ID:{numeroIdent}, NIT:{nit}")
                        Continue For
                    End If

                    Dim remoteDir As String = $"pruebaformdos/{nit}/{numeroIdent}/{numRadicacion}"
                    Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)
                    If Not dirClient.Exists().Value Then
                        errores.Add($"No existe carpeta en Azure: {remoteDir}")
                        Continue For
                    End If

                    ' ----- Descargar y desbloquear PDFs -----
                    Dim pdfBytesList As New List(Of Byte())
                    Dim archivosProblematicos As New List(Of String)

                    For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                        If item.IsDirectory OrElse
                       Not item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then Continue For

                        Try
                            Dim fileClient = dirClient.GetFileClient(item.Name)
                            Dim pdfBytes As Byte()
                            Using tmp As New MemoryStream()
                                Dim download = fileClient.Download()
                                Using stream As Stream = download.Value.Content
                                    stream.CopyTo(tmp)
                                End Using
                                pdfBytes = tmp.ToArray()
                            End Using

                            Try
                                pdfBytes = DesbloquearPdfParaFusion(pdfBytes, numeroIdent, item.Name)
                                pdfBytesList.Add(pdfBytes)
                            Catch ex As Exception
                                archivosProblematicos.Add($"{item.Name}: {ex.Message}")
                                errores.Add($"Error procesando {item.Name}: {ex.Message}")
                            End Try
                        Catch ex As Exception
                            errores.Add($"Error descargando {item.Name}: {ex.Message}")
                        End Try
                    Next

                    If pdfBytesList.Count = 0 Then
                        errores.Add($"No hay PDFs válidos en {remoteDir}")
                        Continue For
                    End If

                    ' ----- Unir con iText -----
                    Dim rutaIdent As String = Path.Combine(rutaBaseLocal, numeroIdent)
                    If Not Directory.Exists(rutaIdent) Then Directory.CreateDirectory(rutaIdent)
                    Dim rutaPDF As String = Path.Combine(rutaIdent, $"{numRadicacion}.pdf")

                    Dim paginasTotales As Integer = 0
                    Using fs As New FileStream(rutaPDF, FileMode.Create, FileAccess.Write)
                        Using pdfWriter As New iText.Kernel.Pdf.PdfWriter(fs)
                            Using mergedDoc As New iText.Kernel.Pdf.PdfDocument(pdfWriter)
                                Dim merger As New iText.Kernel.Utils.PdfMerger(mergedDoc)
                                For Each bytes In pdfBytesList
                                    Try
                                        Using msIn As New MemoryStream(bytes)
                                            Using pdfDoc As New iText.Kernel.Pdf.PdfDocument(New iText.Kernel.Pdf.PdfReader(msIn))
                                                Dim n As Integer = pdfDoc.GetNumberOfPages()
                                                merger.Merge(pdfDoc, 1, n)
                                                paginasTotales += n
                                            End Using
                                        End Using
                                    Catch ex As Exception
                                        errores.Add($"Error fusionando un PDF de {numRadicacion}: {ex.Message}")
                                    End Try
                                Next
                            End Using
                        End Using
                    End Using

                    If paginasTotales > 0 Then
                        totalUnidos += 1
                        If archivosProblematicos.Count > 0 Then
                            RegistrarLog($"PDF {numRadicacion} unido con advertencias: {String.Join(", ", archivosProblematicos)}",
                                     "WARNING", Session("usuario").ToString(), "DescargarPdfs", numRadicacion)
                        End If
                    Else
                        If File.Exists(rutaPDF) Then File.Delete(rutaPDF)
                        errores.Add($"No se generó ninguna página para {numRadicacion}")
                    End If

                Catch ex As Exception
                    errores.Add($"Error uniendo PDF {numRadicacion}: {ex.Message}")
                End Try
            Next

            ' ---------- Ningún PDF generado ----------
            If totalUnidos = 0 Then
                Dim detalle As String = If(errores.Count > 0,
                                       "<br/>" & String.Join("<br/>", errores.Take(10)),
                                       "")
                reportarError("No se pudo procesar ningún PDF." & detalle)
                If errores.Count > 0 Then
                    RegistrarLog(String.Join(vbCrLf, errores), "ERROR", Session("usuario").ToString(), "DescargarPdfs", "")
                End If
                Return
            End If

            ' ---------- Crear ZIP y leerlo a memoria ----------
            If File.Exists(zipPath) Then File.Delete(zipPath)
            ZipFile.CreateFromDirectory(rutaBaseLocal, zipPath)

            If Not File.Exists(zipPath) OrElse New FileInfo(zipPath).Length = 0 Then
                reportarError("Error: El archivo ZIP está vacío o no se creó correctamente.")
                Return
            End If

            Dim zipBytes As Byte() = File.ReadAllBytes(zipPath)

            ' ---------- Limpiar temporales ANTES de enviar ----------
            Try
                Directory.Delete(rutaBaseLocal, True)
                File.Delete(zipPath)
            Catch exClean As Exception
                RegistrarLog($"Error limpiando temporales: {exClean.Message}", "WARNING",
                         Session("usuario").ToString(), "DescargarPdfs", "")
            End Try

            If errores.Count > 0 Then
                RegistrarLog($"Procesados: {totalUnidos} de {dtRegs.Rows.Count}. Errores: {String.Join("; ", errores)}",
                         "WARNING", Session("usuario").ToString(), "DescargarPdfs", "")
            End If

            ' ---------- Enviar ZIP ----------
            Response.Clear()
            Response.ContentType = "application/zip"
            Response.AddHeader("Content-Disposition", $"attachment; filename={nombreZip}.zip")
            Response.AddHeader("Content-Length", zipBytes.Length.ToString())
            Response.BinaryWrite(zipBytes)
            Response.Flush()
            Response.SuppressContent = True
            HttpContext.Current.ApplicationInstance.CompleteRequest()

        Catch ex As Exception
            reportarError($"Error general: {ex.Message}")
            RegistrarLog(ex.ToString(), "ERROR", Session("usuario").ToString(), "DescargarPdfs", "")
            Try
                If rutaBaseLocal <> "" AndAlso Directory.Exists(rutaBaseLocal) Then Directory.Delete(rutaBaseLocal, True)
                If zipPath <> "" AndAlso File.Exists(zipPath) Then File.Delete(zipPath)
            Catch
            End Try
        End Try
    End Sub
    Private Function DesbloquearPdfConPassword(pdfBytes As Byte(), password As String) As Byte()
        Try
            Using msTest As New MemoryStream(pdfBytes)
                Dim testReader As New iText.Kernel.Pdf.PdfReader(msTest)
                Using testDoc As New iText.Kernel.Pdf.PdfDocument(testReader)
                    testDoc.Close()
                End Using
                Return pdfBytes
            End Using
        Catch
        End Try
        Try
            Using msInput As New MemoryStream(pdfBytes)
                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                readerProps.SetPassword(System.Text.Encoding.UTF8.GetBytes(password))
                Using pdfReader As New iText.Kernel.Pdf.PdfReader(msInput, readerProps)
                    Using msOutput As New MemoryStream()
                        Using pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                            pdfWriter.SetCloseStream(False)
                            Using pdfDoc As New iText.Kernel.Pdf.PdfDocument(pdfReader, pdfWriter)
                            End Using
                        End Using
                        Return msOutput.ToArray()
                    End Using
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Error desbloqueando PDF con password [{password}]: {ex.Message}",
                     "ERROR",
                     If(HttpContext.Current?.Session("usuario"), "SYSTEM"),
                     "DesbloquearPDF",
                     password)
            Throw New Exception($"Contraseña incorrecta o PDF corrupto", ex)
        End Try
    End Function
    Protected Sub chkSelectAll_CheckedChanged(sender As Object, e As EventArgs)
        Dim chkAll As CheckBox = CType(sender, CheckBox)
        For Each row As GridViewRow In GridView1.Rows
            If row.RowType = DataControlRowType.DataRow Then
                Dim chk As CheckBox = CType(row.FindControl("chkSeleccionar"), CheckBox)
                chk.Checked = chkAll.Checked
            End If
        Next
    End Sub
    Protected Async Sub btnEnvairCorreo_Click(sender As Object, e As EventArgs) Handles btnEnvairCorreo.Click
        Try
            For Each row As GridViewRow In GridView1.Rows
                If row.RowType <> DataControlRowType.DataRow Then Continue For
                Dim chk As CheckBox = TryCast(row.FindControl("chkSeleccionar"), CheckBox)
                If chk Is Nothing OrElse Not chk.Checked Then Continue For
                Dim numRadicacion As String = GridView1.DataKeys(row.RowIndex).Values("NO_RADICACION").ToString().Trim()
                Dim numeroIdent As String = GridView1.DataKeys(row.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim nit As String = GridView1.DataKeys(row.RowIndex).Values("NIT").ToString().Trim()
                Dim sql As String = "SELECT * FROM RADICACIONES_FORMULARIOS 
                         WHERE NUM_RADICACION_WEB = @NumRad 
                         AND NUMERO_IDENTIFICACION = @Identificacion 
                         AND NIT = @Nit"
                Dim registro As DataRow = Nothing
                Using conn As New SqlConnection(ObtenerConnectionStringConBase(databaseo))
                    Using cmd As New SqlCommand(sql, conn)
                        cmd.Parameters.AddWithValue("@NumRad", numRadicacion)
                        cmd.Parameters.AddWithValue("@Identificacion", numeroIdent)
                        cmd.Parameters.AddWithValue("@Nit", nit)
                        Dim da As New SqlDataAdapter(cmd)
                        Dim dt As New DataTable()
                        da.Fill(dt)
                        If dt.Rows.Count = 0 Then Continue For
                        registro = dt.Rows(0)
                    End Using
                End Using
                Dim fecRecEmp As Date? = If(IsDBNull(registro("FECHA_RECEP_EMPRESA")), Nothing, registro("FECHA_RECEP_EMPRESA"))
                Dim fecRecepcion As Date? = If(IsDBNull(registro("FECHA_FF")), Nothing, registro("FECHA_FF"))
                Dim fecIniIncap As Date? = If(IsDBNull(registro("FECHA_INICIA_INCAP")), Nothing, registro("FECHA_INICIA_INCAP"))
                Dim fecFinIncap As Date? = If(IsDBNull(registro("FECHA_FINAL_INCAP")), Nothing, registro("FECHA_FINAL_INCAP"))
                Dim fecCausa As Date? = If(IsDBNull(registro("FECHA_CAUSACION")), Nothing, registro("FECHA_CAUSACION"))
                Dim fecRadicSis As Date? = If(IsDBNull(registro("FEC_RADICACION_SIST")), Nothing, registro("FEC_RADICACION_SIST"))
                Dim docIncMed As String = registro("DOC_INCAP_MEDICA").ToString().Trim()
                Dim docResAte As String = registro("DOC_RESUMEN_ATENCION").ToString().Trim()
                Dim docFotCed As String = registro("DOC_FOTO_CEDULA").ToString().Trim()
                Dim docRegCiv As String = registro("DOC_REG_CIV_NACIMIENTO").ToString().Trim()
                Dim docFurips As String = registro("DOC_FURIPS").ToString().Trim()
                Dim docIncMedMad As String = registro("DOC_INCAP_MEDICA_MADRE").ToString().Trim()
                Dim observDocs As String = If(IsDBNull(registro("OBSERVACIONES_DOCS")), "", registro("OBSERVACIONES_DOCS").ToString().Trim())
                Dim tipoConti As Integer = Convert.ToInt32(registro("TIPO_CONTINGENCIA"))
                Dim tipo As String = convertirConting(tipoConti)
                Dim validDocs As Boolean = False
                Select Case tipo
                    Case "GENERAL"
                        validDocs = (docIncMed = "S" AndAlso docFotCed = "S" AndAlso docResAte = "S")
                    Case "MATERNIDAD"
                        validDocs = (docIncMed = "S" AndAlso docResAte = "S" AndAlso docFotCed = "S" AndAlso docRegCiv = "S")
                    Case "PATERNIDAD"
                        validDocs = (docRegCiv = "S" AndAlso docFotCed = "S" AndAlso docIncMedMad = "S" AndAlso docResAte = "S")
                    Case "TRANSITO"
                        validDocs = (docIncMed = "S" AndAlso docResAte = "S" AndAlso docFotCed = "S" AndAlso docFurips = "S")
                    Case "ACCITRABAJO", "ENFERPROF"
                        validDocs = (docIncMed = "S" AndAlso docFotCed = "S" AndAlso docResAte = "S")
                End Select
                Dim correoColaborador As String = ""
                sql = "SELECT TOP 1 EMAIL FROM EMPLEADOS_FORM 
           WHERE NUMERO_IDENTIFICACION = @identificacion AND NIT_EMPRESA = @nit"
                Using conn As New SqlConnection(ObtenerConnectionStringConBase(databaseo))
                    Using cmd As New SqlCommand(sql, conn)
                        cmd.Parameters.AddWithValue("@identificacion", numeroIdent)
                        cmd.Parameters.AddWithValue("@nit", nit)
                        conn.Open()
                        Dim result = cmd.ExecuteScalar()
                        If result IsNot Nothing Then correoColaborador = result.ToString().Trim()
                    End Using
                End Using
                If String.IsNullOrEmpty(correoColaborador) Then Continue For
                If validDocs Then

                    RegistrarLog($"Enviando correo - Rad: {numRadicacion}, Tipo: {(If(validDocs, "completoAnalista", "incompletoAnalista"))}, Destino: {correoColaborador}",
     "INFO", Session("usuario").ToString(), "EnviarCorreos", numRadicacion)
                    Await correo.enviarCorreoHusiOutlook(correoColaborador, "", "", "", "", "completoAnalista",
                                   numRadicacion, fecRadicSis.ToString(), "", "", "", "")
                    ActualizarSeguimientoCumplimiento(nit, numRadicacion, validDocs)
                Else
                    Dim docsFaltan As New List(Of String)
                    Select Case tipo
                        Case "GENERAL"
                            If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                            If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                            If docResAte = "N" Then docsFaltan.Add("Resumen de atención")
                        Case "MATERNIDAD"
                            If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                            If docResAte = "N" Then docsFaltan.Add("Resumen de atención")
                            If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                            If docRegCiv = "N" Then docsFaltan.Add("Registro civil de nacimiento")
                        Case "PATERNIDAD"
                            If docRegCiv = "N" Then docsFaltan.Add("Registro civil de nacimiento")
                            If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                            If docIncMedMad = "N" Then docsFaltan.Add("Incapacidad médica de la madre")
                            If docResAte = "N" Then docsFaltan.Add("Resumen de atención")
                        Case "TRANSITO"
                            If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                            If docResAte = "N" Then docsFaltan.Add("Resumen de atención")
                            If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                            If docFurips = "N" Then docsFaltan.Add("Furips (Accidente de tránsito)")
                        Case "ACCITRABAJO", "ENFERPROF"
                            If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                            If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                            If docResAte = "N" Then docsFaltan.Add("Resumen de atención")
                    End Select
                    Dim notaObservDocs As String = If(String.IsNullOrWhiteSpace(observDocs), "", "Nota: " & observDocs)
                    RegistrarLog($"Enviando correo - Rad: {numRadicacion}, Tipo: {(If(validDocs, "completoAnalista", "incompletoAnalista"))}, Destino: {correoColaborador}",
                           "INFO", Session("usuario").ToString(), "EnviarCorreos", numRadicacion)
                    Await correo.enviarCorreoHusiOutlook(correoColaborador, "", "", "", "", "incompletoAnalista",
                   numRadicacion, fecRadicSis.ToString(), "", "", String.Join(", ", docsFaltan), notaObservDocs)
                    ActualizarSeguimientoCumplimiento(nit, numRadicacion, validDocs)
                End If
            Next
        Catch ex As Exception
            reportarError("Error al enviar correos: " & ex.Message)
        End Try
    End Sub
    Private Sub ActualizarSeguimientoCumplimiento(nit As String, numRadicacion As String, esCompleto As Boolean)
        Try
            Dim nitInt As Integer
            Dim radInt As Integer
            If Not Integer.TryParse(nit, nitInt) OrElse Not Integer.TryParse(numRadicacion, radInt) Then
                RegistrarLog($"No se pudo registrar seguimiento - Nit o radicación no numéricos. Nit: {nit}, Rad: {numRadicacion}",
                     "WARN", Session("usuario").ToString(), "ActualizarSeguimientoCumplimiento", numRadicacion)
                Return
            End If
            Using conn As New SqlConnection(ObtenerConnectionStringConBase(databaseo))
                conn.Open()
                Dim sqlSelect As String = "SELECT Id, FechaSegundoC FROM SeguimientoCumplimiento 
                                    WHERE nit = @Nit AND No_radicacion = @NumRad"
                Dim idExistente As Integer? = Nothing
                Dim tieneSegundoC As Boolean = False
                Using cmd As New SqlCommand(sqlSelect, conn)
                    cmd.Parameters.AddWithValue("@Nit", nitInt)
                    cmd.Parameters.AddWithValue("@NumRad", radInt)
                    Using reader = cmd.ExecuteReader()
                        If reader.Read() Then
                            idExistente = Convert.ToInt32(reader("Id"))
                            tieneSegundoC = Not IsDBNull(reader("FechaSegundoC"))
                        End If
                    End Using
                End Using
                If idExistente Is Nothing Then
                    If Not esCompleto Then
                        Dim sqlInsert As String = "INSERT INTO SeguimientoCumplimiento (nit, FechaPrimerC, No_radicacion) 
                                               VALUES (@Nit, @Fecha, @NumRad)"
                        Using cmd As New SqlCommand(sqlInsert, conn)
                            cmd.Parameters.AddWithValue("@Nit", nitInt)
                            cmd.Parameters.AddWithValue("@Fecha", DateTime.Today)
                            cmd.Parameters.AddWithValue("@NumRad", radInt)
                            cmd.ExecuteNonQuery()
                        End Using
                        RegistrarLog($"Seguimiento creado (primer contacto) - Nit: {nit}, Rad: {numRadicacion}",
                             "INFO", Session("usuario").ToString(), "ActualizarSeguimientoCumplimiento", numRadicacion)
                    Else
                        RegistrarLog($"Seguimiento omitido (completo pero no existe registro) - Nit: {nit}, Rad: {numRadicacion}",
                             "INFO", Session("usuario").ToString(), "ActualizarSeguimientoCumplimiento", numRadicacion)
                    End If
                Else
                    If esCompleto AndAlso Not tieneSegundoC Then
                        Dim sqlUpdate As String = "DELETE FROM SeguimientoCumplimiento 
                                               WHERE Id = @Id"
                        Using cmd As New SqlCommand(sqlUpdate, conn)
                            cmd.Parameters.AddWithValue("@Id", idExistente.Value)
                            cmd.ExecuteNonQuery()
                        End Using
                        RegistrarLog($"Seguimiento Eliminado (FechaSegundoC) - Nit: {nit}, Rad: {numRadicacion}",
                             "INFO", Session("usuario").ToString(), "ActualizarSeguimientoCumplimiento", numRadicacion)
                    Else
                        RegistrarLog($"Seguimiento sin cambios - Nit: {nit}, Rad: {numRadicacion}",
                             "INFO", Session("usuario").ToString(), "ActualizarSeguimientoCumplimiento", numRadicacion)
                    End If
                End If
            End Using
        Catch ex As Exception
            reportarError("Error al registrar seguimiento de cumplimiento: " & ex.Message)
        End Try
    End Sub
    Private Function convertirConting(ByVal dato As String) As String
        Try
            dato = dato.ToString().Trim()
            Dim datoDevuelto As String
            If dato = "1" Then
                datoDevuelto = "GENERAL"
            ElseIf dato = "2" Then
                datoDevuelto = "ENFERPROF"
            ElseIf dato = "3" Then
                datoDevuelto = "ACCITRABAJO"
            ElseIf dato = "4" Then
                datoDevuelto = "TRANSITO"
            ElseIf dato = "5" Then
                datoDevuelto = "MATERNIDAD"
            ElseIf dato = "6" Then
                datoDevuelto = "PATERNIDAD"
            Else
                datoDevuelto = "N/A"
            End If
            Return datoDevuelto
        Catch ex As Exception
            Return "N/A"
        End Try
    End Function
    Private Function ObtenerConnectionStringConBase(nombreBD As String) As String
        Dim baseConn As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
        Dim builder As New SqlClient.SqlConnectionStringBuilder(baseConn)
        builder.InitialCatalog = nombreBD
        Return builder.ToString()
    End Function
    Private Function ConvertirFecha(valor As String) As String
        Dim dt As DateTime
        If DateTime.TryParseExact(valor, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, dt) Then
            Return dt.ToString("yyyy-MM-dd")
        End If
        Return ""
    End Function
    Private Function ObtenerValor(row As GridViewRow, controlId As String) As String
        Dim tb As TextBox = TryCast(row.FindControl(controlId), TextBox)
        Return If(tb IsNot Nothing, tb.Text.Trim().ToUpper(), "")
    End Function
    Private Function ObtenerDocsFaltantes(tipo As String, docIncMed As String, docResAte As String, docFotCed As String, docRegCiv As String, docFurips As String, docIncMad As String) As String
        Dim faltan As New List(Of String)
        If tipo = "GENERAL" Then
            If docIncMed = "N" Then faltan.Add("Incapacidad médica")
            If docFotCed = "N" Then faltan.Add("Fotocopia cédula")
            If docResAte = "N" Then faltan.Add("Resumen de atención")
        ElseIf tipo = "MATERNIDAD" Then
            If docIncMed = "N" Then faltan.Add("Incapacidad médica")
            If docFotCed = "N" Then faltan.Add("Fotocopia cédula")
            If docResAte = "N" Then faltan.Add("Resumen de atención")
            If docRegCiv = "N" Then faltan.Add("Registro civil")
        ElseIf tipo = "PATERNIDAD" Then
            If docFotCed = "N" Then faltan.Add("Fotocopia cédula")
            If docRegCiv = "N" Then faltan.Add("Registro civil")
            If docIncMad = "N" Then faltan.Add("Incapacidad médica de la madre")
        ElseIf tipo = "TRANSITO" Then
            If docIncMed = "N" Then faltan.Add("Incapacidad médica")
            If docResAte = "N" Then faltan.Add("Resumen de atención")
            If docFotCed = "N" Then faltan.Add("Fotocopia cédula")
            If docFurips = "N" Then faltan.Add("FURIPS")
        ElseIf tipo = "ACCITRABAJO" Or tipo = "ENFERPROF" Then
            If docIncMed = "N" Then faltan.Add("Incapacidad médica")
            If docFotCed = "N" Then faltan.Add("Fotocopia cédula")
            If docResAte = "N" Then faltan.Add("Resumen de atención")
        End If
        Return String.Join(", ", faltan)
    End Function
    Protected Sub btnExcelVpn_Click(sender As Object, e As EventArgs) Handles btnExcelVpn.Click
        Try
            Dim fechaIniSelec As String = CDate(Me.txtFecDesde.Text).ToString("yyyy-MM-dd")
            Dim sqlNIT As String = "SELECT NIT FROM " & databaseo & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            Dim dsNIT As DataSet = cls.CrearDS(sqlNIT)
            Dim nit As String = dsNIT.Tables(0).Rows(0)("NIT").ToString()
            Dim rutaBaseLocal As String = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString())
            Directory.CreateDirectory(rutaBaseLocal)
            Dim totalUnidos As Integer = 0
            Dim errores As New List(Of String)
            For Each row As GridViewRow In GridView1.Rows
                If row.RowType = DataControlRowType.DataRow Then
                    If ProcesarFila(row, nit, rutaBaseLocal, errores, fechaIniSelec) Then
                        totalUnidos += 1
                    End If
                End If
            Next
            If totalUnidos = 0 Then
                reportarError("No se generaron PDFs.")
                Return
            End If
            Dim csvFilePath As String = Path.Combine(rutaBaseLocal, $"csv_pdfs_husi_{fechaIniSelec.Replace("-", "")}.csv")
            If Not GenerarExcelRadicaciones(fechaIniSelec, nit, csvFilePath) Then
                reportarError("Error al generar CSV.")
                Return
            End If
            Dim zipPath As String = Path.Combine(Path.GetTempPath(), $"{fechaIniSelec.Replace("-", "")}.zip")
            If File.Exists(zipPath) Then File.Delete(zipPath)
            ZipFile.CreateFromDirectory(rutaBaseLocal, zipPath)
            Response.Clear()
            Response.ContentType = "application/zip"
            Response.AppendHeader("Content-Disposition", $"attachment; filename=Radicaciones_{fechaIniSelec.Replace("-", "")}.zip")
            Response.TransmitFile(zipPath)
            Response.Flush()
            Try
                Directory.Delete(rutaBaseLocal, True)
                If File.Exists(zipPath) Then File.Delete(zipPath)
            Catch exClean As Exception
                RegistrarLog($"Error limpiando temporales: {exClean.Message}", "WARNING", Session("usuario"), "ExcelVpn", "")
            End Try
            Response.SuppressContent = True
            HttpContext.Current.ApplicationInstance.CompleteRequest()
        Catch ex As Exception
            reportarError("Error en la operación: " & ex.Message)
        End Try
    End Sub
    Private Function GenerarExcelRadicaciones(fechaIniSelec As String, nit As String, csvFilePath As String) As Boolean
        Try
            Dim fechaYyyymmdd As String = CDate(fechaIniSelec).ToString("yyyyMMdd")
            Dim sql As String = $"SELECT 
                       R.FECRECEMP,
                       T.DESCRIPCION_TRAMITE,
                       R.NUMERO_IDENTIFICACION,
                       R.NO_RADICACION
                     FROM {databaseo}..RADICACIONES_RESULTADO_CARGA R
                     LEFT JOIN {databaseo}..TRAMITES T ON R.TRAMITE = T.TRAMITE
                     WHERE R.FECRECEMP = '{fechaIniSelec}' AND R.NIT = '{nit}'"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No hay registros para exportar.")
                Return False
            End If
            If Not ds.Tables(0).Columns.Contains("RUTA_PDF") Then
                ds.Tables(0).Columns.Add("RUTA_PDF", GetType(String))
            End If
            If Not ds.Tables(0).Columns.Contains("NOMBRE_PDF") Then
                ds.Tables(0).Columns.Add("NOMBRE_PDF", GetType(String))
            End If
            For Each row As DataRow In ds.Tables(0).Rows
                Dim numeroIdent As String = row("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim noRadicacion As String = row("NO_RADICACION").ToString().Trim()
                Dim nombrePDF As String = $"{numeroIdent}_{noRadicacion}_{fechaYyyymmdd}.pdf"
                row("RUTA_PDF") = $"rutaServidorHusi/{nombrePDF}"
                row("NOMBRE_PDF") = nombrePDF
            Next
            Using writer As New System.IO.StreamWriter(csvFilePath, False, System.Text.Encoding.UTF8)
                For Each row As DataRow In ds.Tables(0).Rows
                    Dim values As New List(Of String)
                    For Each col As DataColumn In ds.Tables(0).Columns
                        Dim value As String = ""
                        If col.DataType Is GetType(DateTime) AndAlso Not IsDBNull(row(col)) Then
                            Dim fecha As DateTime = CDate(row(col))
                            value = fecha.ToString("dd/MM/yyyy")
                        Else
                            value = row(col).ToString()
                        End If
                        If value.Contains(";") OrElse value.Contains("""") OrElse value.Contains(vbCrLf) Then
                            value = """" & value.Replace("""", """""") & """"
                        End If
                        values.Add(value)
                    Next
                    writer.WriteLine(String.Join(";", values))
                Next
            End Using
            Return True
        Catch ex As Exception
            reportarError("Error al generar CSV: " & ex.Message)
            Return False
        End Try
    End Function
    Private Function ObtenerRutaBaseLocal() As String
        Dim fechaActual As String = DateTime.Now.ToString("yyyyMMdd")
        Dim carpetaDescargas As String = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads")
        Dim rutaBaseLocal As String = Path.Combine(carpetaDescargas, fechaActual, "HUSI")
        If Not Directory.Exists(rutaBaseLocal) Then
            Directory.CreateDirectory(rutaBaseLocal)
        End If
        Return rutaBaseLocal
    End Function
    Private Function ProcesarFila(row As GridViewRow, nit As String, rutaBaseLocal As String, ByRef errores As List(Of String), fechaIniSelec As String) As Boolean
        Try
            Dim numeroIdent As String = GridView1.DataKeys(row.RowIndex)("NUMERO_IDENTIFICACION").ToString().Trim()
            Dim numRadicacion As String = GridView1.DataKeys(row.RowIndex)("NO_RADICACION").ToString().Trim()
            Dim fechaYyyymmdd As String = CDate(fechaIniSelec).ToString("yyyyMMdd")
            If String.IsNullOrWhiteSpace(numRadicacion) OrElse String.IsNullOrWhiteSpace(numeroIdent) Then
                errores.Add($"Fila {row.RowIndex + 1}: Faltan datos.")
                Return False
            End If
            Dim remoteDir As String = $"pruebaFormDos/{nit}/{numeroIdent}/{numRadicacion}"
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)
            If Not dirClient.Exists().Value Then
                errores.Add($"No existe carpeta en Azure: {remoteDir}")
                Return False
            End If
            Dim pdfStreams As New List(Of MemoryStream)
            For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                    Dim fileClient = dirClient.GetFileClient(item.Name)
                    Try
                        Using tmp As New MemoryStream()
                            Dim download = fileClient.Download()
                            Using stream As Stream = download.Value.Content
                                stream.CopyTo(tmp)
                            End Using
                            tmp.Position = 0
                            Dim pdfBytes As Byte() = tmp.ToArray()
                            Dim unlockedBytes As Byte()
                            Try
                                unlockedBytes = DesbloquearPdfConPassword(pdfBytes, numeroIdent)
                            Catch
                                unlockedBytes = pdfBytes
                            End Try
                            pdfStreams.Add(New MemoryStream(unlockedBytes))
                        End Using
                    Catch ex As Exception
                        errores.Add($"Error al descargar {item.Name} en {remoteDir}: {ex.Message}")
                    End Try
                End If
            Next
            If pdfStreams.Count = 0 Then
                errores.Add($"No hay PDFs en {remoteDir}")
                Return False
            End If
            Dim rutaPDF As String = Path.Combine(rutaBaseLocal, $"{numeroIdent}_{numRadicacion}_{fechaYyyymmdd}.pdf")
            Using msOutput As New FileStream(rutaPDF, FileMode.Create, FileAccess.Write)
                Using pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                    Using mergedDoc As New iText.Kernel.Pdf.PdfDocument(pdfWriter)
                        Dim pdfMerger As New iText.Kernel.Utils.PdfMerger(mergedDoc)
                        For Each msStream In pdfStreams
                            msStream.Position = 0
                            Dim pdfReader As iText.Kernel.Pdf.PdfReader
                            Try
                                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                                readerProps.SetPassword(System.Text.Encoding.UTF8.GetBytes(numeroIdent))
                                pdfReader = New iText.Kernel.Pdf.PdfReader(msStream, readerProps)
                            Catch
                                pdfReader = New iText.Kernel.Pdf.PdfReader(msStream)
                            End Try
                            Using pdfDoc As New iText.Kernel.Pdf.PdfDocument(pdfReader)
                                pdfMerger.Merge(pdfDoc, 1, pdfDoc.GetNumberOfPages())
                            End Using
                        Next
                    End Using
                End Using
            End Using
            Return True
        Catch ex As Exception
            errores.Add($"Error al procesar fila {row.RowIndex + 1}: {ex.Message}")
            Return False
        End Try
    End Function
    Private Function CrearTablaTemporal() As DataTable
        Dim dt As New DataTable()
        dt.Columns.Add("NUM_RADICACION_WEB")
        dt.Columns.Add("NIT")
        dt.Columns.Add("OBSERVACION")
        dt.Columns.Add("NUMERO_IDENTIFICACION")
        dt.Columns.Add("FECHA_RECEP_EMPRESA")
        dt.Columns.Add("FECHA_INICIA_INCAP")
        dt.Columns.Add("FECHA_FINAL_INCAP")
        dt.Columns.Add("DIAS_INCAPACIDAD")
        dt.Columns.Add("FECHA_FF")
        dt.Columns.Add("DIAGNOSTICO")
        dt.Columns.Add("CODEPS")
        dt.Columns.Add("FECHA_CAUSACION")
        dt.Columns.Add("ORIGEN_ENFERMEDAD")
        dt.Columns.Add("TIPO_CONTINGENCIA")
        dt.Columns.Add("TIPO_ATENCION")
        dt.Columns.Add("TRAMITE")
        dt.Columns.Add("TOTAL_DOC_ENTREGADOS")
        dt.Columns.Add("DOCUMENTO_ANEXO")
        dt.Columns.Add("OBSERVACIONES_DOCS")
        dt.Columns.Add("FEC_RADICACION_SIST")
        dt.Columns.Add("DOC_INCAP_MEDICA")
        dt.Columns.Add("DOC_RESUMEN_ATENCION")
        dt.Columns.Add("DOC_FOTO_CEDULA")
        dt.Columns.Add("DOC_REG_CIV_NACIMIENTO")
        dt.Columns.Add("DOC_FURIPS")
        dt.Columns.Add("DOC_INCAP_MEDICA_MADRE")
        dt.Columns.Add("TIPLOT")
        dt.Columns.Add("CAUDEV")
        dt.Columns.Add("FLGREL")
        dt.Columns.Add("TXTMEDRM")
        Return dt
    End Function
    Protected Sub btnEliminar_Click(sender As Object, e As EventArgs) Handles btnEliminar.Click
        Try
            Dim registrosEliminados As Integer = 0
            Dim registrosMovidos As Integer = 0
            Dim erroresEliminacion As New List(Of String)
            Dim registrosSeleccionados As New List(Of Dictionary(Of String, String))
            For Each row As GridViewRow In GridView1.Rows
                If row.RowType = DataControlRowType.DataRow Then
                    Dim chk As CheckBox = TryCast(row.FindControl("chkSeleccionar"), CheckBox)

                    If chk IsNot Nothing AndAlso chk.Checked Then
                        Dim registro As New Dictionary(Of String, String)()
                        registro("NoRadicacion") = GridView1.DataKeys(row.RowIndex).Values("NO_RADICACION").ToString().Trim()
                        registro("NumeroIdent") = GridView1.DataKeys(row.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                        registro("NIT") = GridView1.DataKeys(row.RowIndex).Values("NIT").ToString().Trim()
                        registrosSeleccionados.Add(registro)
                    End If
                End If
            Next
            If registrosSeleccionados.Count = 0 Then
                reportarAdvertencia("No hay registros seleccionados para eliminar.")
                Exit Sub
            End If
            For Each registro In registrosSeleccionados
                Try
                    Dim parametros As New List(Of SqlParameter)()
                    parametros.Add(New SqlParameter("@NoRadicacion", registro("NoRadicacion")))
                    parametros.Add(New SqlParameter("@NumeroIdentificacion", registro("NumeroIdent")))
                    parametros.Add(New SqlParameter("@NIT", registro("NIT")))
                    parametros.Add(New SqlParameter("@Usuario", Session("usuario").ToString()))
                    Dim dsResultado = cls.EjecutarSPConResultado("SP_EliminarRegistroCarga", parametros)
                    If dsResultado.Tables.Count > 0 AndAlso dsResultado.Tables(0).Rows.Count > 0 Then
                        Dim resultado As DataRow = dsResultado.Tables(0).Rows(0)
                        Dim exito As Boolean = CBool(resultado("Exito"))
                        Dim mensaje As String = resultado("Mensaje").ToString()
                        Dim registroMovido As Boolean = CBool(resultado("RegistroMovido"))
                        Dim registroEliminado As Boolean = CBool(resultado("RegistroEliminado"))
                        Dim estadoVerificado As String = If(resultado.Table.Columns.Contains("EstadoVerificado"),
                                                        resultado("EstadoVerificado").ToString(),
                                                        "N/A")
                        Dim debugInfo As String = If(resultado.Table.Columns.Contains("DebugInfo"),
                                                 resultado("DebugInfo").ToString(),
                                                 "N/A")
                        If exito Then
                            registrosEliminados += 1
                            If registroMovido Then
                                registrosMovidos += 1
                            End If
                            RegistrarLog($"Registro eliminado: {registro("NoRadicacion")} - {registro("NumeroIdent")} | " &
                                   $"Estado: {estadoVerificado} | Movido: {registroMovido} | " &
                                   $"Eliminado: {registroEliminado} | Debug: {debugInfo}",
                               "INFO",
                               Session("usuario").ToString(),
                               "EliminarRegistro",
                               registro("NoRadicacion"))
                        Else
                            erroresEliminacion.Add($"{registro("NoRadicacion")} ({registro("NumeroIdent")}) - {mensaje}")
                            RegistrarLog($"Error al eliminar {registro("NoRadicacion")}: {mensaje} | " &
                                   $"Estado: {estadoVerificado} | Debug: {debugInfo}",
                               "ERROR",
                               Session("usuario").ToString(),
                               "EliminarRegistro",
                               registro("NoRadicacion"))
                        End If
                    Else
                        erroresEliminacion.Add($"{registro("NoRadicacion")} ({registro("NumeroIdent")}) - No se obtuvo respuesta del SP")
                    End If
                Catch ex As Exception
                    erroresEliminacion.Add($"{registro("NoRadicacion")} ({registro("NumeroIdent")}) - Error: {ex.Message}")
                    RegistrarLog($"Error al eliminar {registro("NoRadicacion")}: {ex.Message} | StackTrace: {ex.StackTrace}",
                       "ERROR",
                       Session("usuario").ToString(),
                       "EliminarRegistro",
                       registro("NoRadicacion"))
                End Try
            Next
            If registrosEliminados > 0 Then
                Dim fechaIniSelec As Date = CDate(txtFecDesde.Text)
                Dim fechaFinSelec As Date = CDate(txtFecHasta.Text)
                Dim parametrosNIT As New List(Of SqlParameter)()
                parametrosNIT.Add(New SqlParameter("@CODEMP", Session("empresa")))
                Dim dsNIT = cls.EjecutarSPConResultado("SP_ObtenerNITEmpresa", parametrosNIT)
                Dim nit As String = dsNIT.Tables(0).Rows(0)("NIT").ToString()
                CargarGridFormularios(fechaIniSelec, fechaFinSelec, nit)
            End If
            If registrosEliminados > 0 Then
                Dim mensaje As New System.Text.StringBuilder()
                mensaje.AppendLine($" {registrosEliminados} registro(s) eliminado(s) correctamente.")
                If registrosMovidos > 0 Then
                    mensaje.AppendLine($" {registrosMovidos} registro(s) duplicado(s) movido(s) a RADICACIONES_REPETIDAS.")
                End If
                If erroresEliminacion.Count > 0 Then
                    mensaje.AppendLine("<br/><br/> Errores encontrados:<br/>" & String.Join("<br/>", erroresEliminacion))
                    reportarAdvertencia(mensaje.ToString())
                Else
                    reportarExito(mensaje.ToString())
                End If
            Else
                If erroresEliminacion.Count > 0 Then
                    reportarError(" No se pudo eliminar ningún registro:<br/>" & String.Join("<br/>", erroresEliminacion))
                Else
                    reportarAdvertencia(" No hay registros seleccionados para eliminar.")
                End If
            End If
        Catch ex As Exception
            reportarError("Error al eliminar registros: " & ex.Message)
            RegistrarLog($"Error general en btnEliminar_Click: {ex.Message} | StackTrace: {ex.StackTrace}",
               "ERROR",
               Session("usuario").ToString(),
               "EliminarRegistro",
               "")
        End Try
    End Sub
    Protected Sub btnAgregarFila_Click(sender As Object, e As EventArgs)
        Try
            If GridView1.FooterRow Is Nothing Then
                reportarError("No se puede agregar fila: el GridView no tiene FooterRow.")
                Return
            End If
            Dim dt As DataTable = TryCast(Session("dtDatos"), DataTable)
            If dt Is Nothing Then
                dt = CrearTablaTemporal()
            End If
            Dim f As DataRow = dt.NewRow()
            Dim foot As GridViewRow = GridView1.FooterRow
            Dim GetVal As Func(Of String, String) = Function(id)
                                                        Dim tb = TryCast(foot.FindControl(id), TextBox)
                                                        If tb IsNot Nothing Then Return tb.Text.Trim() Else Return ""
                                                    End Function
            f("NUM_RADICACION_WEB") = GetVal("txtNUMRADICACIONWEBFooter")
            f("NIT") = GetVal("txtNITFooter")
            f("OBSERVACION") = GetVal("txtOBSERVACIONFooter")
            f("NUMERO_IDENTIFICACION") = GetVal("txtNumeroIdentificacionFooter")
            f("FECHA_RECEP_EMPRESA") = GetVal("txtFechaRecepFooter")
            f("FECHA_INICIA_INCAP") = GetVal("txtFechaIniFooter")
            f("FECHA_FINAL_INCAP") = GetVal("txtFechaFinFooter")
            f("DIAS_INCAPACIDAD") = GetVal("txtDiasIncapFooter")
            f("FECHA_FF") = GetVal("txtFechaFFFooter")
            f("DIAGNOSTICO") = GetVal("txtDiagnosticoFooter")
            f("CODEPS") = GetVal("txtCodepsFooter")
            f("FECHA_CAUSACION") = GetVal("txtFechaCausacionFooter")
            f("ORIGEN_ENFERMEDAD") = GetVal("txtOrigenFooter")
            f("TIPO_CONTINGENCIA") = GetVal("txtTipoContingenciaFooter")
            f("TIPO_ATENCION") = GetVal("txtTipoAtencionFooter")
            f("TRAMITE") = GetVal("txtTRAMITEFooter")
            f("TOTAL_DOC_ENTREGADOS") = GetVal("txtTotalDocFooter")
            f("DOCUMENTO_ANEXO") = GetVal("txtDocumentoAnexoFooter")
            f("OBSERVACIONES_DOCS") = GetVal("txtObservacionesDocsFooter")
            f("FEC_RADICACION_SIST") = GetVal("txtFecRadicSFooter")
            f("DOC_INCAP_MEDICA") = GetVal("txtDocIncapFooter")
            f("DOC_RESUMEN_ATENCION") = GetVal("txtDocResumenFooter")
            f("DOC_FOTO_CEDULA") = GetVal("txtDocCedulaFooter")
            f("DOC_REG_CIV_NACIMIENTO") = GetVal("txtRegCivFooter")
            f("DOC_FURIPS") = GetVal("txtFuripsFooter")
            f("DOC_INCAP_MEDICA_MADRE") = GetVal("txtDocIncMadFooter")
            f("TIPLOT") = GetVal("txtTIPLOTFooter")
            f("CAUDEV") = GetVal("txtCAUDEVFooter")
            f("FLGREL") = GetVal("txtFLGRELFooter")
            f("TXTMEDRM") = GetVal("txtTXTMEDRMFooter")
            dt.Rows.Add(f)
            Session("dtDatos") = dt
            GridView1.DataSource = dt
            GridView1.DataBind()
        Catch ex As Exception
            reportarError("Error al agregar fila: " & ex.Message)
        End Try
    End Sub
    Protected Sub GridView1_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs) Handles GridView1.PageIndexChanging
        Try
            GridView1.PageIndex = e.NewPageIndex
            If Session("DatosGrid") IsNot Nothing Then
                GridView1.DataSource = Session("DatosGrid")
                GridView1.DataBind()
            End If
        Catch ex As Exception
            reportarError("Error al cambiar de página: " & ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones empleado"
    Private Sub descargarPdfs()
        Try
        Catch ex As Exception
        End Try
    End Sub
#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim contenedor As System.Web.UI.Control = Me.FindControl("ContentPlaceHolder2")
            If contenedor IsNot Nothing Then
                For Each ctrl As System.Web.UI.Control In contenedor.Controls
                    OcultarControlesRecursivo(ctrl)
                Next
            End If
        Catch ex As Exception
            reportarError("Error general: " & ex.Message)
        End Try
    End Sub
    Private Sub OcultarControlesRecursivo(ctrl As System.Web.UI.Control)
        Try
            If ctrl IsNot Nothing Then
                Dim id As String = If(ctrl.ID, "").ToLower()
                Dim ocultar As Boolean = id.StartsWith("lbl") OrElse
                                   id.StartsWith("txt") OrElse
                                   id.StartsWith("img") OrElse
                                   id.StartsWith("tbl") OrElse
                                   id.StartsWith("btn") OrElse
                                   id.StartsWith("ddl") OrElse
                                   id.StartsWith("gv") OrElse
                                   id.StartsWith("mvi") OrElse
                                   id.StartsWith("check") OrElse
                                   id.StartsWith("scroll")

                If ocultar AndAlso TypeOf ctrl Is WebControl Then
                    CType(ctrl, WebControl).Visible = False
                End If
                For Each child As System.Web.UI.Control In ctrl.Controls
                    OcultarControlesRecursivo(child)
                Next
            End If
        Catch ex As Exception
            reportarError("Error en control '" & ctrl.ID & "': " & ex.Message)
        End Try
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