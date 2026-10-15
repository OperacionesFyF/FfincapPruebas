Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Threading.Tasks
Imports Azure
Imports Azure.Identity
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports iText.Kernel.Pdf
Imports MailKit
Imports MailKit.Net.Imap
Imports MailKit.Search
Imports Microsoft.Graph
Imports Microsoft.Graph.Models
Imports MimeKit
Imports iText.Kernel.Utils
Imports iText.Kernel.Font
Imports iText.IO.Font.Constants
Imports iText.Layout.Properties
Imports iText.Layout
Imports iText.Layout.Element
Imports Microsoft.Graph.Users.Actions
Public Class ProcesoDriveFundacion
    Inherits System.Web.UI.Page
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim databaseO As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"
    Private Const LOG_DETALLADO As Boolean = False
    Private Const RUTA_AZURE_BASE As String = "PROCESOS_RADICACION/"
    Private Const FOLDER_CORREO As String = "GESTIONADOS"
    Private Const CORREO_RESUMEN_DESTINO2 As String = "incapacidades.fs@foreroconsultores.com"
    Private Const CORREO_RESUMEN_DESTINO As String = "mmalagon@foreroconsultores.com"
    Private Const CORREO_RESUMEN_DESTINO1 As String = "mhenao@foreroconsultores.com"
    Private _directoriosCreados As New System.Collections.Concurrent.ConcurrentDictionary(Of String, Boolean)()
    Private pdfDescargado As Integer = 0
    Private pdfSinContra As Integer = 0
    Private pdfConContra As Integer = 0
    Private zipDescargado As Integer = 0
    Private excelLeido As Integer = 0
    Private pdfSoloLeido As Integer = 0
    Private personasExcel As Integer = 0
    Private noPdfsCarpetas As New List(Of String)
    Private noPdfsNoCarpetas As New List(Of String)
    Private ReadOnly diccionarioEmpresas As New Dictionary(Of String, String) From {
        {"BANCO CAJA SOCIAL", "860007335"},
        {"INVERSORA COLMENA", "800070965"},
        {"COLMENA INVERSORA", "800070965"},
        {"DECO CONSTRUCCIONES", "830501720"},
        {"DESARROLLOS Y CONSTRUCCIONES S.A.S", "830501720"},
        {"COLMENA SEGUROS DE VIDA S.A", "901528731"},
        {"COLMENA SEGUROS RIESGOS LABORALES", "800226175"},
        {"COLMENA RIESGOS LABORALES S.A", "800226175"},
        {"FUNDACION PROJUVENTUD", "860013626"},
        {"PROJUVENTUD", "860013626"},
        {"FUNDACION SOCIAL", "860079456"},
        {"FUNDACION GRUPO SOCIAL", "860079456"},
        {"FIDUCIARIA CAJA SOCIAL", "860501448"},
        {"FDILCARIBE", "901043534"},
        {"FUNDACION EMPRENDER REGION", "860502036"},
        {"COLMENA CAPITALIZADORA", "890300383"},
        {"PROMOTORA DE INVERSIONES Y COBRANZAS", "900164089"},
        {"PROMOTORA INVERSIONES Y COBRANZAS", "900164089"},
        {"PROMOTORA INVERSIONES Y COBRANZAS S.A.S", "900164089"},
        {"FUNDACION PARA DESARROLLO INTEGRAL LOCAL", "900716160"},
        {"CORPORACION EMPRENDER PAZ", "900780571"},
        {"FUNDACION EMPRENDER POPULAR", "901040215"},
        {"FUNDACION PARA LA PROMOCION POPULAR", "901040215"},
        {"INVERSORA FUNDACION SOCIAL", "901196014"},
        {"INVERSORA FUNDACION GRUPO SOCIAL", "901196014"},
        {"INVERSORA FUNDACION GRUPO SOCIAL S.A.S", "901196014"},
        {"COLMENA SEGUROS GENERALES", "901521912"},
        {"COLMENA SEGUROS GENERALES S.A", "901521912"},
        {"ENTRE AMIGOS", "901489480"},
        {"GESTORA DE PROYECTOS EMPRESARIALES", "900950187"},
        {"GESTORA DE PROYECTOS EMPRESARIALES S.A.S", "900950187"},
                {"FIDUCIARIA COLMENA FIDEICOMISOS", "830054090"}
    }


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
                Case "CANT_CARGA_INCAP" : columna = "CANT_CARGA_INCAP"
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
            ' Log silencioso
        End Try
    End Sub


    Private ReadOnly diccionarioAusencias As New Dictionary(Of String, (origen As String, contingencia As String, tramite As String)) From {
        {"ENFERMEDAD GENERAL", ("1", "1", "1")},
        {"PRORROGA", ("1", "1", "1")},
        {"LICENCIA DE MATERNIDAD", ("1", "5", "2")},
        {"LICENCIA DE PATERNIDAD", ("1", "6", "3")},
        {"ACCIDENTE DE TRABAJO", ("2", "3", "1")},
        {"PRGA.ACCIDENTE DE TRABAJO", ("2", "3", "1")},
        {"ENFERMEDAD PROFESIONAL", ("2", "2", "1")},
        {"PRGA.ENF.PROFESIONAL", ("2", "2", "1")},
        {"ACCIDENTE DE TRANSITO", ("1", "4", "1")},
        {"PRGA.ACCIDENTE TRANSITO", ("1", "4", "1")},
        {"CASO MÉDICO-INCAPACIDAD MAYOR 180 DIAS", ("1", "1", "1")},
        {"CASO MEDICO-INCAPACIDAD MAYOR 180 DIAS", ("1", "1", "1")}
    }

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not IsPostBack Then
            OcultarMensajes()

            If Request.QueryString("desde") = "RegistrarEmpleados" Then
                If Session("fechaDesde") IsNot Nothing Then
                    txtFecDesde.Text = Session("fechaDesde").ToString()
                End If
                If Session("fechaHasta") IsNot Nothing Then
                    txtFecHasta.Text = Session("fechaHasta").ToString()
                End If
                Dim fechaIni As Date
                Dim fechaFin As Date
                '' btnDescargarBD_Click()
                If Date.TryParse(txtFecDesde.Text, fechaIni) Then
                    If Not Date.TryParse(txtFecHasta.Text, fechaFin) Then
                        fechaFin = fechaIni
                    End If
                    CargarGridFormularios(fechaIni, fechaFin)
                    btnCargar.Visible = True
                    btnDescargarExcel.Visible = True
                    btnAzure.Visible = True
                    btnDescargarPdfs.Visible = True
                    imgbttActualizar_Click.Visible = True
                    btnEliminar.Visible = True
                End If
            End If
        End If
    End Sub
    Protected Async Sub btnDescargarBD_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarBD.Click
        Try
            Dim fechaIniSelec As Date
            Dim fechaFinSelec As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
                MostrarAdvertencia("Debe ingresar una fecha válida para consultar.")
                Return
            End If
            If Not Date.TryParse(txtFecHasta.Text, fechaFinSelec) Then
                fechaFinSelec = fechaIniSelec
            End If
            Dim listaNITs As String = "'860007335','800070965','830501720','901528731'," &
                                  "'800226175','860013626','860079456','860501448'," &
                                  "'901043534','860502036','890300383','900164089'," &
                                  "'900716160','900780571','901040215','901196014'," &
                                  "'901521912','901489480','900950187'"
            Dim fechaFormateada As String = fechaIniSelec.ToString("yyyy-MM-dd")
            Dim sqlCheck As String = "SELECT * FROM RADICACIONES_RESULTADO_CARGA " &
                                           "WHERE CONVERT(DATE, FECHA_RECEPCION) BETWEEN '" & fechaFormateada & "' AND '" & fechaFormateada & " '" &
                                 "AND NIT IN (" & listaNITs & ")" &
"ORDER BY NO_RADICACION ASC"
            ds = cls.CrearDS(sqlCheck)
            Dim existeRegistro As Boolean =
            (ds.Tables(0).Rows.Count > 0 AndAlso CInt(ds.Tables(0).Rows(0)(0)) > 0)
            If existeRegistro Then
                CargarGridFormularios(fechaIniSelec, fechaFinSelec)
                MostrarBotones()
            Else
                Await ProcesoFundacionAsync(fechaIniSelec)
            End If
        Catch ex As Exception
            MostrarAdvertencia("Error al consultar: " & ex.Message)
        End Try
    End Sub

    Protected Async Function ProcesoFundacionAsync(fechaSeleccionada As Date) As Task

        Server.ScriptTimeout = 1800
        OcultarMensajes()
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("Ffincap")

        pdfDescargado = 0
        pdfSinContra = 0
        pdfConContra = 0
        zipDescargado = 0
        excelLeido = 0
        pdfSoloLeido = 0
        personasExcel = 0
        noPdfsCarpetas.Clear()
        noPdfsNoCarpetas.Clear()

        LogProceso($"INICIO DEL PROCESO PARA FECHA: {fechaSeleccionada:dd/MM/yyyy}")

        Try

            ' ── 1. Obtener configuración y cliente Graph ──────────────────────────
            Dim cfg = Await ObtenerConfiguracionFundacion()
            Dim graphClient As GraphServiceClient = cfg.GraphClient
            Dim correo As String = cfg.Correo

            ' ── 2. Buscar carpeta GESTIONADOS ────────────────────────────────────
            Dim carpetas = Await graphClient.Users(correo) _
            .MailFolders _
            .GetAsync(
                Sub(req)
                    req.QueryParameters.Filter = "displayName eq 'GESTIONADOS'"
                End Sub)

            Dim folderId As String = ""
            If carpetas IsNot Nothing AndAlso
           carpetas.Value IsNot Nothing AndAlso
           carpetas.Value.Count > 0 Then
                folderId = carpetas.Value(0).Id
            End If

            If String.IsNullOrEmpty(folderId) Then
                MostrarError("No se encontró la carpeta GESTIONADOS")
                Return
            End If

            ' ── 3. Construir patrón de búsqueda por fecha ────────────────────────
            Dim dia As String = fechaSeleccionada.Day.ToString("00")
            Dim mesTexto As String = ObtenerMesTexto(fechaSeleccionada.Month)
            Dim ano As String = fechaSeleccionada.Year.ToString()
            Dim patronBase As String = $"Incapacidades {dia} de {mesTexto} de {ano}"
            LogInfo($"Buscando correos con patrón: {patronBase}")

            ' ── 4. Buscar mensajes en la carpeta GESTIONADOS ─────────────────────
            Dim mensajes = Await graphClient.Users(correo) _
            .MailFolders(folderId) _
            .Messages _
            .GetAsync(
                Sub(req)
                    req.QueryParameters.Filter = $"contains(subject,'{patronBase}')"
                    req.QueryParameters.Select = New String() {"id", "subject", "hasAttachments"}
                    req.QueryParameters.Top = 50
                End Sub)

            If mensajes Is Nothing OrElse
           mensajes.Value Is Nothing OrElse
           mensajes.Value.Count = 0 Then
                LogWarning($"No se encontraron correos para la fecha: {fechaSeleccionada:dd/MM/yyyy}")
                MostrarAdvertencia($"No se encontraron correos para la fecha: {fechaSeleccionada:dd/MM/yyyy}")
                Return
            End If

            LogInfo($"Se encontraron {mensajes.Value.Count} correos")

            ' ── 5. Clasificar adjuntos por tipo ──────────────────────────────────
            Dim archivosZIP As New List(Of (asunto As String, stream As MemoryStream, nombre As String))()
            Dim archivosExcel As New List(Of (asunto As String, stream As MemoryStream, nombre As String))()
            Dim archivosSoloPDF As New List(Of (asunto As String, stream As MemoryStream, nombre As String))()

            Dim patronCorreoElectronico As String = "-Correo electrónico"
            Dim patronCorrespondenciaFisica As String = "-Correspondencia física"

            For Each mensaje In mensajes.Value

                Dim subject As String = mensaje.Subject
                If String.IsNullOrEmpty(subject) Then Continue For

                Dim esCorreoElectronico As Boolean =
                subject.IndexOf(patronCorreoElectronico, StringComparison.OrdinalIgnoreCase) >= 0
                Dim esCorrespondenciaFisica As Boolean =
                subject.IndexOf(patronCorrespondenciaFisica, StringComparison.OrdinalIgnoreCase) >= 0

                If Not esCorreoElectronico AndAlso Not esCorrespondenciaFisica Then
                    LogInfo($"Ignorando mensaje: {subject}")
                    Continue For
                End If

                LogInfo($"Procesando mensaje: {subject}")

                Dim adjuntos = Await graphClient.Users(correo) _
                .Messages(mensaje.Id) _
                .Attachments _
                .GetAsync()

                If adjuntos Is Nothing OrElse adjuntos.Value Is Nothing Then
                    Continue For
                End If

                For Each adjunto In adjuntos.Value

                    If Not TypeOf adjunto Is FileAttachment Then Continue For

                    Dim fileAtt = CType(adjunto, FileAttachment)
                    Dim nombreArchivo As String = fileAtt.Name
                    Dim ms As New MemoryStream(fileAtt.ContentBytes)
                    ms.Position = 0

                    If nombreArchivo.EndsWith(".zip", StringComparison.OrdinalIgnoreCase) Then
                        archivosZIP.Add((subject, ms, nombreArchivo))
                        zipDescargado += 1

                    ElseIf nombreArchivo.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) OrElse
                       nombreArchivo.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) Then
                        archivosExcel.Add((subject, ms, nombreArchivo))
                        excelLeido += 1

                    ElseIf nombreArchivo.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                        archivosSoloPDF.Add((subject, ms, nombreArchivo))
                        pdfSoloLeido += 1
                    End If

                Next

            Next

            ' ── 6. Validar que exista al menos un Excel ──────────────────────────
            If archivosExcel.Count = 0 Then
                LogWarning("No se encontró archivo Excel en los adjuntos")
                MostrarAdvertencia("No se encontró archivo Excel en los adjuntos del correo.")
                Return
            End If

            ' ── 7. Cargar IBC desde Azure ────────────────────────────────────────
            Dim ibcDatosGlobal As Dictionary(Of String, Integer) = CargarIbcDesdeAzure()

            ' ── 8. Procesar todos los Excels y combinar registros ────────────────
            Dim registrosExcel As New List(Of Dictionary(Of String, String))()

            For Each excelArchivo In archivosExcel
                LogInfo($"Procesando Excel: {excelArchivo.nombre}")
                Dim registrosDelExcel = ProcesarExcelFundacion(
                excelArchivo.stream, fechaSeleccionada, ibcDatosGlobal)
                LogInfo($"Excel '{excelArchivo.nombre}' aportó {registrosDelExcel.Count} registros")
                registrosExcel.AddRange(registrosDelExcel)
            Next

            LogProceso($"Total registros combinados: {registrosExcel.Count}")

            If registrosExcel.Count = 0 Then
                LogWarning("Ningún Excel contenía filas válidas")
                MostrarAdvertencia("Los archivos Excel no contenían filas con datos válidos.")
                Return
            End If

            ' ── 9. Insertar en base de datos ─────────────────────────────────────
            InsertarRegistrosEnBD(registrosExcel)
            RegistrarAccionUsuario("CANT_CARGA_INCAP", registrosExcel.Count)
            ' ── 10. Construir índices para búsqueda rápida de PDFs ───────────────
            Dim idxCedula As New Dictionary(Of String, Dictionary(Of String, String))()
            Dim idxRadicado As New Dictionary(Of String, Dictionary(Of String, String))()

            For Each r In registrosExcel
                Dim ced = LimpiarNumero(r("NUMERO_IDENTIFICACION"))
                Dim rad = LimpiarNumero(r("NO_RADICACION"))

                If Not String.IsNullOrEmpty(ced) AndAlso Not idxCedula.ContainsKey(ced) Then
                    idxCedula(ced) = r
                End If
                If Not String.IsNullOrEmpty(rad) AndAlso Not idxRadicado.ContainsKey(rad) Then
                    idxRadicado(rad) = r
                End If
            Next

            ' ── 11. Procesar ZIPs ────────────────────────────────────────────────
            If archivosZIP.Count > 0 Then
                For Each zip In archivosZIP
                    ProcesarZipFundacion(
                    zip.stream, zip.asunto,
                    registrosExcel, idxCedula, idxRadicado,
                    fechaSeleccionada)
                Next
            End If

            ' ── 12. Procesar PDFs sueltos ────────────────────────────────────────
            If archivosSoloPDF.Count > 0 Then
                For Each pdf In archivosSoloPDF
                    ProcesarPDFSueltoFundacion(
                    pdf.stream, pdf.asunto, pdf.nombre,
                    registrosExcel, idxCedula, idxRadicado,
                    fechaSeleccionada)
                Next
            End If

            ' ── 13. Recargar grilla y mostrar botones ────────────────────────────
            CargarGridFormularios(fechaSeleccionada, fechaSeleccionada)
            MostrarBotones()

            ' ── 14. Enviar correo de feedback ────────────────────────────────────
            EnviarCorreoFeedback(fechaSeleccionada)

            ' ── 15. Log final ────────────────────────────────────────────────────
            LogProceso("PROCESO COMPLETADO")
            LogInfo($"PDFs descargados     : {pdfDescargado}")
            LogInfo($"PDFs desbloqueados   : {pdfSinContra}")
            LogInfo($"PDFs con contraseña  : {pdfConContra}")
            LogInfo($"ZIPs descargados     : {zipDescargado}")
            LogInfo($"PDFs sueltos         : {pdfSoloLeido}")
            LogInfo($"Excels leídos        : {excelLeido}")
            LogInfo($"Personas en Excel    : {personasExcel}")

            If noPdfsNoCarpetas.Count > 0 Then
                LogWarning($"PDFs sin coincidencia: {noPdfsNoCarpetas.Count}")
                For Each item In noPdfsNoCarpetas
                    LogInfo($" - {item}")
                Next
            End If

            MostrarExito($"Proceso de Fundación completado para la fecha: {fechaSeleccionada:dd/MM/yyyy}")

        Catch ex As Exception
            LogError("Error en el proceso de Fundación", ex)
            MostrarError("Error en el proceso de Fundación: " & ex.Message)
            RegistrarLog(ex.ToString(), "ERROR", Session("usuario"), "ProcesoFundacion", "")
        End Try

    End Function

    Private Async Function ObtenerConfiguracionFundacion() As Task(Of (GraphClient As GraphServiceClient, Correo As String))
        Try
            Dim sql As String = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo WHERE METODO=@metodo"
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@metodo", "FUNDACION"))
            Dim ds As DataSet = cls.CrearDSParametros(sql, parametros)

            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                Throw New Exception("No se encontró configuración para fundacion")
            End If

            Dim row As DataRow = ds.Tables(0).Rows(0)
            Dim tenantId As String = row("tenantId").ToString()
            Dim clientId As String = row("clientId").ToString()
            Dim clientSecret As String = row("clientSecret").ToString()
            Dim correoSai As String = row("correo").ToString().Trim()

            If String.IsNullOrEmpty(tenantId) OrElse String.IsNullOrEmpty(clientId) OrElse String.IsNullOrEmpty(clientSecret) Then
                Throw New Exception("Credenciales de Graph API incompletas para SAI")
            End If

            Dim clientSecretCredential As New ClientSecretCredential(tenantId, clientId, clientSecret)
            Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})

            Return (graphClient, correoSai)
        Catch ex As Exception
            RegistrarLog($"Error obteniendo configuración SAI: {ex.Message}", "ERROR", "SISTEMA", "ObtenerConfiguracionSAI", "")
            Throw
        End Try
    End Function

    Private Async Function VerificarYEnviarResumenSiFinalizado(fechaIni As Date, fechaFin As Date) As Task
        Try
            Dim listaNITs As String() = {
            "860007335", "800070965", "830501720", "901528731",
            "800226175", "860013626", "860079456", "860501448",
            "901043534", "860502036", "890300383", "900164089",
            "900716160", "900780571", "901040215", "901196014",
            "901521912", "901489480", "900950187"
        }
            Dim nitSet As New HashSet(Of String)(listaNITs)
            Dim nitUnicos As String() = nitSet.ToArray()
            Dim nitPlaceholders As String = String.Join(",", nitUnicos.Select(Function(n, index) "@NIT" & index))

            Dim quedanPendientes As Boolean = True
            Dim dtResumen As New DataTable()

            Using conn As New SqlConnection(databaseO)
                conn.Open()

                ' 1. Verificar si quedan registros pendientes en RADICACIONES_RESULTADO_CARGA
                Dim sqlCheck As String =
                "SELECT COUNT(*) FROM RADICACIONES_RESULTADO_CARGA " &
                "WHERE CONVERT(DATE, FECHA_RECEPCION) BETWEEN @FechaIni AND @FechaFin " &
                "AND NIT IN (" & nitPlaceholders & ")"

                Using cmdCheck As New SqlCommand(sqlCheck, conn)
                    cmdCheck.Parameters.AddWithValue("@FechaIni", fechaIni)
                    cmdCheck.Parameters.AddWithValue("@FechaFin", fechaFin)
                    For i As Integer = 0 To nitUnicos.Length - 1
                        cmdCheck.Parameters.AddWithValue("@NIT" & i, nitUnicos(i))
                    Next
                    Dim count As Integer = Convert.ToInt32(cmdCheck.ExecuteScalar())
                    quedanPendientes = (count > 0)
                End Using

                If quedanPendientes Then
                    LogInfo("Aún quedan registros pendientes en RADICACIONES_RESULTADO_CARGA. No se envía correo resumen todavía.")
                    Return
                End If

                ' 2. Ya no quedan registros pendientes -> construir el resumen consultando RADICACIONES
                Dim sqlResumen As String =
                "SELECT R.NIT, ISNULL(E.EMPRESA, R.NIT) AS NOMBRE_EMPRESA, COUNT(*) AS TOTAL " &
                "FROM RADICACIONES R " &
                "LEFT JOIN EMPRESAS E ON E.NIT = R.NIT " &
                "WHERE CONVERT(DATE, R.FECHA_RECEPCION) BETWEEN @FechaIni AND @FechaFin " &
                "AND R.NIT IN (" & nitPlaceholders & ") " &
                "GROUP BY R.NIT, E.EMPRESA " &
                "ORDER BY NOMBRE_EMPRESA"

                Using cmdResumen As New SqlCommand(sqlResumen, conn)
                    cmdResumen.Parameters.AddWithValue("@FechaIni", fechaIni)
                    cmdResumen.Parameters.AddWithValue("@FechaFin", fechaFin)
                    For i As Integer = 0 To nitUnicos.Length - 1
                        cmdResumen.Parameters.AddWithValue("@NIT" & i, nitUnicos(i))
                    Next
                    Using da As New SqlDataAdapter(cmdResumen)
                        da.Fill(dtResumen)
                    End Using
                End Using
            End Using

            Await EnviarCorreoResumenFinalizacionGraph(fechaIni, fechaFin, dtResumen)

        Catch ex As Exception
            LogError("Error al verificar/enviar resumen de finalización", ex)
            RegistrarLog($"Error al verificar/enviar resumen de finalización: {ex.Message}",
            "ERROR", Session("usuario"), "VerificarYEnviarResumenSiFinalizado", "")
        End Try
    End Function

    Private Async Function EnviarCorreoResumenFinalizacionGraph(fechaIni As Date, fechaFin As Date, dtResumen As DataTable) As Task
        Try
            Dim totalCargados As Integer = 0
            For Each fila As DataRow In dtResumen.Rows
                totalCargados += Convert.ToInt32(fila("TOTAL"))
            Next

            Dim htmlBody As New System.Text.StringBuilder()
            htmlBody.AppendLine("<html><body style='font-family: Arial;'>")
            htmlBody.AppendLine($"<h2 style='color:#217aad;'>Resumen final de carga - Fundación</h2>")
            htmlBody.AppendLine($"<p>Se ha finalizado el procesamiento de todos los registros pendientes para el rango " &
            $"<strong>{fechaIni:dd/MM/yyyy}</strong> a <strong>{fechaFin:dd/MM/yyyy}</strong>.</p>")
            htmlBody.AppendLine($"<p><strong>Total de radicaciones cargadas exitosamente:</strong> {totalCargados}</p>")

            If dtResumen.Rows.Count > 0 Then
                htmlBody.AppendLine("<table border='1' style='border-collapse: collapse; width: 100%;'>")
                htmlBody.AppendLine("<tr><th style='background-color:#217aad; color:white; padding:8px;'>EMPRESA</th>" &
                "<th style='background-color:#217aad; color:white; padding:8px;'>NIT</th>" &
                "<th style='background-color:#217aad; color:white; padding:8px;'>RADICACIONES CARGADAS</th></tr>")
                For Each fila As DataRow In dtResumen.Rows
                    htmlBody.AppendLine($"<tr><td style='padding:6px;'>{fila("NOMBRE_EMPRESA")}</td>" &
                    $"<td style='padding:6px;'>{fila("NIT")}</td>" &
                    $"<td style='padding:6px; text-align:center;'>{fila("TOTAL")}</td></tr>")
                Next
                htmlBody.AppendLine("</table>")
            Else
                htmlBody.AppendLine("<p><em>No se encontraron radicaciones cargadas en este rango.</em></p>")
            End If

            htmlBody.AppendLine("<br><p style='color:#777; font-size:12px;'>Correo generado automáticamente por el módulo de Incapacidades.</p>")
            htmlBody.AppendLine("</body></html>")

            ' Reutiliza la misma configuración/credenciales de Graph que el proceso de Fundación
            Dim cfg = Await ObtenerConfiguracionFundacion()
            Dim graphClient As GraphServiceClient = cfg.GraphClient
            Dim correoRemitente As String = cfg.Correo

            Dim mensaje As New Message With {
    .Subject = $"Resumen final de carga Fundación - {fechaIni:dd/MM/yyyy} a {fechaFin:dd/MM/yyyy}",
    .Body = New ItemBody With {
        .ContentType = BodyType.Html,
        .Content = htmlBody.ToString()
    },
    .ToRecipients = New List(Of Recipient) From {
        New Recipient With {
            .EmailAddress = New EmailAddress With {.Address = CORREO_RESUMEN_DESTINO}
        },
        New Recipient With {
            .EmailAddress = New EmailAddress With {.Address = CORREO_RESUMEN_DESTINO1}
        },
         New Recipient With {
            .EmailAddress = New EmailAddress With {.Address = CORREO_RESUMEN_DESTINO2}
        }
    }
}

            Dim requestBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
            .Message = mensaje,
            .SaveToSentItems = True
        }

            Await graphClient.Users(correoRemitente).SendMail.PostAsync(requestBody)

            LogProceso($"Correo resumen final enviado a {CORREO_RESUMEN_DESTINO} vía Graph")
            RegistrarLog($"Correo resumen final enviado a {CORREO_RESUMEN_DESTINO} vía Graph. Total cargados: {totalCargados}",
            "INFO", Session("usuario"), "EnviarCorreoResumenFinalizacionGraph", "")

        Catch ex As Exception
            LogError("Error enviando correo resumen final vía Graph", ex)
            RegistrarLog($"Error enviando correo resumen final vía Graph: {ex.Message}", "ERROR", Session("usuario"), "EnviarCorreoResumenFinalizacionGraph", "")
        End Try
    End Function
    Private Sub ExtraerAdjuntosRecursivo(
    entidad As MimeEntity,
    asuntoCorreo As String,
    archivosZIP As List(Of (asunto As String, stream As MemoryStream, nombre As String)),
    archivosExcel As List(Of (asunto As String, stream As MemoryStream, nombre As String)),
    archivosSoloPDF As List(Of (asunto As String, stream As MemoryStream, nombre As String)))
        If TypeOf entidad Is Multipart Then
            Dim multipart = DirectCast(entidad, Multipart)
            For Each parte In multipart
                ExtraerAdjuntosRecursivo(parte, asuntoCorreo, archivosZIP, archivosExcel, archivosSoloPDF)
            Next
            Return
        End If
        If Not TypeOf entidad Is MimeKit.MimePart Then Return
        Dim mimePart = DirectCast(entidad, MimeKit.MimePart)
        Dim fileName As String = Nothing
        If mimePart.ContentDisposition IsNot Nothing AndAlso
       Not String.IsNullOrEmpty(mimePart.ContentDisposition.FileName) Then
            fileName = mimePart.ContentDisposition.FileName
        ElseIf mimePart.ContentType IsNot Nothing AndAlso
           Not String.IsNullOrEmpty(mimePart.ContentType.Name) Then
            fileName = mimePart.ContentType.Name
        End If
        If String.IsNullOrEmpty(fileName) Then Return
        Dim ms As New MemoryStream()
        mimePart.Content.DecodeTo(ms)
        ms.Position = 0
        If fileName.EndsWith(".zip", StringComparison.OrdinalIgnoreCase) Then
            archivosZIP.Add((asuntoCorreo, ms, fileName))
            zipDescargado += 1
            LogArchivo("ZIP", fileName, asuntoCorreo, "ENCONTRADO")
        ElseIf fileName.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) OrElse
           fileName.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) OrElse
           fileName.EndsWith(".xls", StringComparison.OrdinalIgnoreCase) Then
            archivosExcel.Add((asuntoCorreo, ms, fileName))
            excelLeido += 1
            LogArchivo("EXCEL", fileName, asuntoCorreo, "ENCONTRADO")

        ElseIf fileName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
            archivosSoloPDF.Add((asuntoCorreo, ms, fileName))
            pdfSoloLeido += 1
            LogArchivo("PDF", fileName, asuntoCorreo, "ENCONTRADO")
        End If
    End Sub
    Private Function ProcesarExcelFundacion(excelStream As MemoryStream, fechaSeleccionada As Date, ibcDatos As Dictionary(Of String, Integer)) As List(Of Dictionary(Of String, String))
        Dim registros As New List(Of Dictionary(Of String, String))()
        LogProceso("INICIANDO PROCESAMIENTO DE EXCEL")
        Try
            excelStream.Position = 0
            Using package As New OfficeOpenXml.ExcelPackage(excelStream)
                Dim worksheet = package.Workbook.Worksheets(0)
                LogInfo($"Nombre de la hoja: {worksheet.Name}")
                If worksheet.Dimension Is Nothing Then
                    LogError("El Excel no tiene dimensiones definidas - está vacío")
                    Return registros
                End If
                Dim rowCount = worksheet.Dimension.End.Row
                Dim colCount = worksheet.Dimension.End.Column
                LogInfo($"Excel tiene {rowCount} filas y {colCount} columnas")
                Dim startRow As Integer = 0
                For row As Integer = 1 To Math.Min(rowCount, 20)
                    Dim testCedula = GetCell(worksheet, row, 13)
                    If Not String.IsNullOrWhiteSpace(testCedula) AndAlso IsNumeric(testCedula) Then
                        startRow = row
                        LogInfo($"Encontrada primera fila con cédula en fila {row}: '{testCedula}'")
                        Exit For
                    End If
                Next
                If startRow = 0 Then
                    LogError("No se encontró ninguna fila con cédula válida en las primeras 20 filas")
                    Return registros
                End If
                For row As Integer = startRow To rowCount
                    Dim cellNumRadicado As String = GetCell(worksheet, row, 8)
                    Dim cellCedula As String = GetCell(worksheet, row, 13)
                    Dim cellEmpresa As String = GetCell(worksheet, row, 15)
                    Dim cellFecRecEmp As String = GetCell(worksheet, row, 12)
                    Dim cellFecIni As String = GetCell(worksheet, row, 21)
                    Dim cellFecFin As String = GetCell(worksheet, row, 22)
                    Dim cellDias As String = GetCell(worksheet, row, 17)
                    Dim cellDiagnostico As String = GetCell(worksheet, row, 24)
                    Dim cellAusencia As String = GetCell(worksheet, row, 23)
                    Dim cellObservaciones As String = GetCell(worksheet, row, 29)
                    If String.IsNullOrWhiteSpace(cellCedula) Then
                        LogInfo($"Fila {row}: Saltada - Sin cédula")
                        Continue For
                    End If
                    Dim radicadoLimpio As String = ""
                    If Not String.IsNullOrEmpty(cellNumRadicado) Then
                        If cellNumRadicado.Contains("_") Then
                            radicadoLimpio = cellNumRadicado.Split("_"c)(1)
                        Else
                            radicadoLimpio = cellNumRadicado
                        End If
                        radicadoLimpio = LimpiarNumero(radicadoLimpio)
                    End If
                    Dim cedulaLimpia As String = LimpiarNumero(cellCedula)
                    Dim diasLimpio As String = LimpiarNumero(cellDias)
                    Dim nitEmpresa As String = ObtenerNitEmpresa(cellEmpresa)
                    Dim origen As String = "1"
                    Dim contingencia As String = "1"
                    Dim tramite As String = "1"
                    If Not String.IsNullOrEmpty(cellAusencia) AndAlso diccionarioAusencias.ContainsKey(cellAusencia.ToUpper()) Then
                        Dim codigos = diccionarioAusencias(cellAusencia.ToUpper())
                        origen = codigos.origen
                        contingencia = codigos.contingencia
                        tramite = codigos.tramite
                    End If
                    Dim fechaInicio As String = CambiarFechaFormatoFundacion(cellFecIni)
                    Dim fechaFin As String = CambiarFechaFormatoFundacion(cellFecFin)
                    Dim fechaRecEmp As String = CambiarFechaFormatoFundacion(cellFecRecEmp)
                    Dim feccau As Date
                    If fechaSeleccionada.Month = 2 Then
                        feccau = New Date(fechaSeleccionada.Year, fechaSeleccionada.Month, Date.DaysInMonth(fechaSeleccionada.Year, fechaSeleccionada.Month))
                    Else
                        feccau = New Date(fechaSeleccionada.Year, fechaSeleccionada.Month, 30)
                    End If
                    Dim registro As New Dictionary(Of String, String)()
                    registro("NO_RADICACION") = radicadoLimpio
                    registro("NIT") = nitEmpresa
                    registro("NUMERO_IDENTIFICACION") = cedulaLimpia
                    registro("FECRECEMP") = fechaRecEmp
                    registro("FECHA_RECEPCION") = fechaSeleccionada.ToString("yyyy-MM-dd")
                    registro("FECHA_INICIO_INCAPACIDAD") = fechaInicio
                    registro("FECHA_FIN_INCAPACIDAD") = fechaFin
                    registro("DIAS_INCAPACIDAD") = diasLimpio
                    registro("DIAGNOSTICO") = AjustarDiagnostico(cellDiagnostico)
                    registro("ORIGEN_ENFERMEDAD") = origen
                    registro("TIPO_CONTINGENCIA") = contingencia
                    registro("TIPO_ATENCION") = "1"
                    registro("TRAMITE") = tramite
                    registro("DOCUMENTO_ANEXO") = "1"
                    registro("TOTAL_DOCUMENTOS_ENTREGADOS") = "1"
                    registro("PRORGA") = "1"
                    registro("OBSERV") = cellObservaciones
                    registro("FLGREL") = "S"
                    registro("FECCAU") = feccau.ToString("yyyy-MM-dd")
                    registro("VALINC") = CalcularValorIbc(cedulaLimpia, cellAusencia, diasLimpio, ibcDatos)
                    registro("ESTADO_CARGA") = "PENDIENTE"
                    registro("USUARIO_CARGA") = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SISTEMA")
                    registros.Add(registro)
                Next
            End Using
            LogProceso($"EXCEL PROCESADO - {registros.Count} registros válidos encontrados")
        Catch ex As Exception
            LogError("Error procesando Excel", ex)
            RegistrarLog($"Error procesando Excel: {ex.Message}", "ERROR", Session("usuario"), "ProcesarExcel", "")
        End Try
        Return registros
    End Function
    Private Sub ProcesarZipFundacion(zipStream As MemoryStream, asuntoCorreo As String,
    registrosExcel As List(Of Dictionary(Of String, String)),
    idxCedula As Dictionary(Of String, Dictionary(Of String, String)),
    idxRadicado As Dictionary(Of String, Dictionary(Of String, String)),
    fechaSeleccionada As Date)
        Try
            Dim nombreEmpresa As String = ObtenerNombreEmpresaDesdeAsunto(asuntoCorreo)
            zipStream.Position = 0
            Using zip As New ZipArchive(zipStream, ZipArchiveMode.Read)
                Dim totalPDFs As Integer = 0
                Dim pdfEntries = zip.Entries.Where(Function(e) e.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)).ToList()
                Dim pdfsEnMemoria As New System.Collections.Concurrent.ConcurrentBag(Of (nombre As String, bytes As Byte()))()
                ' Leer secuencial (ZipArchive no es thread-safe al leer)
                For Each entry In pdfEntries
                    pdfDescargado += 1
                    Dim ms As New MemoryStream()
                    Using s = entry.Open() : s.CopyTo(ms) : End Using
                    pdfsEnMemoria.Add((entry.Name, ms.ToArray()))
                Next
                Dim opcionesParalelo As New ParallelOptions() With {.MaxDegreeOfParallelism = 3}
                Parallel.ForEach(pdfsEnMemoria, opcionesParalelo, Sub(item)
                                                                      Dim ms As New MemoryStream(item.bytes)
                                                                      ProcesarPDFIndividual(ms, item.nombre, asuntoCorreo, nombreEmpresa, registrosExcel, idxCedula, idxRadicado, fechaSeleccionada)
                                                                  End Sub)
                LogInfo($"ZIP procesado - {totalPDFs} PDFs encontrados")
            End Using
        Catch ex As Exception
            LogError($"Error procesando ZIP", ex)
            RegistrarLog($"Error procesando ZIP: {ex.Message}", "ERROR", Session("usuario"), "ProcesarZip", "")
        End Try
    End Sub
    Private Sub ProcesarPDFSueltoFundacion(pdfStream As MemoryStream, asuntoCorreo As String, nombreArchivo As String,
        registrosExcel As List(Of Dictionary(Of String, String)),
        idxCedula As Dictionary(Of String, Dictionary(Of String, String)),
        idxRadicado As Dictionary(Of String, Dictionary(Of String, String)),
        fechaSeleccionada As Date)
        Try
            pdfDescargado += 1
            Dim nombreEmpresa As String = ObtenerNombreEmpresaDesdeAsunto(asuntoCorreo)
            LogArchivo("PDF SUELTO", nombreArchivo, asuntoCorreo, "PROCESANDO")
            ProcesarPDFIndividual(pdfStream, nombreArchivo, asuntoCorreo, nombreEmpresa, registrosExcel, idxCedula, idxRadicado, fechaSeleccionada)
        Catch ex As Exception
            LogError($"Error procesando PDF suelto {nombreArchivo}", ex)
            RegistrarLog($"Error procesando PDF suelto: {ex.Message}", "ERROR", Session("usuario"), "ProcesarPDFSuelto", "")
        End Try
    End Sub
    Private Sub ProcesarPDFIndividual(pdfStream As MemoryStream, nombreArchivo As String, asuntoCorreo As String,
    nombreEmpresa As String,
    registrosExcel As List(Of Dictionary(Of String, String)),
    idxCedula As Dictionary(Of String, Dictionary(Of String, String)),
    idxRadicado As Dictionary(Of String, Dictionary(Of String, String)),
    fechaSeleccionada As Date)
        Try
            Dim nombreSinExt As String = Path.GetFileNameWithoutExtension(nombreArchivo)
            Dim partesNombre = nombreSinExt.Split("_"c)
            Dim cedulaPdf As String = ""
            Dim numeroRadicado As String = ""
            If partesNombre.Length >= 2 Then
                cedulaPdf = LimpiarNumero(partesNombre(0))
                numeroRadicado = LimpiarNumero(partesNombre(1))
            ElseIf partesNombre.Length = 1 Then
                numeroRadicado = LimpiarNumero(partesNombre(0))
            End If
            Dim registroEncontrado As Dictionary(Of String, String) = Nothing
            If Not String.IsNullOrEmpty(cedulaPdf) Then
                idxCedula.TryGetValue(cedulaPdf, registroEncontrado)
            End If
            If registroEncontrado Is Nothing AndAlso Not String.IsNullOrEmpty(numeroRadicado) Then
                idxRadicado.TryGetValue(numeroRadicado, registroEncontrado)
            End If
            pdfStream.Position = 0
            Dim pdfBytes As Byte() = pdfStream.ToArray()
            Dim tieneContrasena As Boolean = VerificarPdfContra(pdfBytes)
            If registroEncontrado Is Nothing AndAlso Not tieneContrasena Then
                pdfStream.Position = 0
                Dim cedulasEncontradas = ExtraerCedulasDesdePdfLimitado(pdfStream, nombreArchivo, 2)
                For Each ced In cedulasEncontradas
                    Dim encontrado As Dictionary(Of String, String) = Nothing
                    If idxCedula.TryGetValue(ced, encontrado) Then
                        registroEncontrado = encontrado
                        Exit For
                    End If
                Next
            End If
            Dim desbloqueado As Boolean = False
            If tieneContrasena Then
                If Not String.IsNullOrEmpty(cedulaPdf) Then
                    Try
                        pdfBytes = QuitarContrasenaPdf(pdfBytes, cedulaPdf)
                        pdfSinContra += 1
                        tieneContrasena = False
                        desbloqueado = True
                    Catch ex As Exception
                        Try
                            pdfBytes = QuitarContrasenaPdf(pdfBytes, numeroRadicado)
                            pdfSinContra += 1
                            tieneContrasena = False
                            desbloqueado = True
                        Catch ex2 As Exception
                            pdfConContra += 1
                            LogWarning($"No se pudo quitar contraseña de {nombreArchivo}", nombreArchivo)
                        End Try
                    End Try
                Else
                    pdfConContra += 1
                    LogWarning($"PDF {nombreArchivo} tiene contraseña pero no se pudo determinar la clave", nombreArchivo)
                End If
            End If
            If registroEncontrado IsNot Nothing Then
                Dim nit As String = registroEncontrado("NIT")
                Dim cedulaRegistro As String = LimpiarNumero(registroEncontrado("NUMERO_IDENTIFICACION"))
                Dim nombrePdfFinal As String = $"{numeroRadicado}.pdf"
                Dim rutaBlob As String = $"{RUTA_AZURE_BASE}{nit}/{cedulaRegistro}/{nombrePdfFinal}"
                Using ms As New MemoryStream(pdfBytes)
                    SubirArchivoAzure(ms, rutaBlob)
                End Using
                LogPDF(nombreArchivo, numeroRadicado, cedulaRegistro, tieneContrasena, desbloqueado, rutaBlob)
            ElseIf Not String.IsNullOrEmpty(cedulaPdf) Then
                Dim posibleRegistro = registrosExcel.FirstOrDefault(Function(r)
                                                                        Return LimpiarNumero(r("NUMERO_IDENTIFICACION")) = cedulaPdf
                                                                    End Function)
                If posibleRegistro IsNot Nothing Then
                    Dim nit As String = posibleRegistro("NIT")
                    Dim nombrePdfFinal As String = $"{numeroRadicado}.pdf"
                    Dim rutaBlob As String = $"{RUTA_AZURE_BASE}{nit}/{cedulaPdf}/{nombrePdfFinal}"
                    Using ms As New MemoryStream(pdfBytes)
                        SubirArchivoAzure(ms, rutaBlob)
                    End Using
                    LogPDF(nombreArchivo, numeroRadicado, cedulaPdf, tieneContrasena, desbloqueado, rutaBlob)
                Else
                    Dim rutaPendiente As String = $"{RUTA_AZURE_BASE}PENDIENTES/{fechaSeleccionada:yyyyMMdd}/{cedulaPdf}/{numeroRadicado}.pdf"
                    Using ms As New MemoryStream(pdfBytes)
                        SubirArchivoAzure(ms, rutaPendiente)
                    End Using
                    noPdfsNoCarpetas.Add($"PDF con cédula {cedulaPdf} no encontrada en Excel: {nombreArchivo}")
                    LogPDF(nombreArchivo, numeroRadicado, cedulaPdf, tieneContrasena, desbloqueado, rutaPendiente)
                    LogWarning($"PDF {nombreArchivo} - Cédula {cedulaPdf} no encontrada en Excel - Movido a PENDIENTES")
                End If
            Else
                Dim rutaPendiente As String = $"{RUTA_AZURE_BASE}PENDIENTES/{fechaSeleccionada:yyyyMMdd}/{nombreArchivo}"
                Using ms As New MemoryStream(pdfBytes)
                    SubirArchivoAzure(ms, rutaPendiente)
                End Using
                noPdfsNoCarpetas.Add($"PDF sin identificación: {nombreArchivo}")
                LogPDF(nombreArchivo, "SIN RADICADO", "SIN CÉDULA", tieneContrasena, desbloqueado, rutaPendiente)
                LogWarning($"PDF {nombreArchivo} - SIN IDENTIFICACIÓN - Movido a PENDIENTES")
            End If

        Catch ex As Exception
            LogError($"Error procesando PDF individual {nombreArchivo}", ex, nombreArchivo)
            RegistrarLog($"Error procesando PDF individual {nombreArchivo}: {ex.Message}", "ERROR", Session("usuario"), "ProcesarPDFIndividual", nombreArchivo)
        End Try
    End Sub
    Private Function ExtraerCedulasDesdePdfLimitado(pdfStream As Stream, nombreArchivo As String, maxPaginas As Integer) As List(Of String)
        Dim cedulas As New List(Of String)
        Try
            pdfStream.Position = 0
            Dim bytes(CInt(pdfStream.Length) - 1) As Byte
            pdfStream.Read(bytes, 0, bytes.Length)
            Using pdf As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(bytes)
                Dim paginas = pdf.GetPages().Take(maxPaginas)
                For Each pagina In paginas
                    Dim texto As String = pagina.Text
                    If Not String.IsNullOrWhiteSpace(texto) Then
                        For Each m As Match In Regex.Matches(texto, "\b\d{6,12}\b")
                            cedulas.Add(m.Value)
                        Next
                    End If
                Next
            End Using
        Catch
        End Try
        Return cedulas.Distinct().ToList()
    End Function
    Private Function ObtenerNombreEmpresaDesdeAsunto(asunto As String) As String
        Dim indiceGuionBajo = asunto.LastIndexOf("_"c)
        If indiceGuionBajo >= 0 AndAlso indiceGuionBajo < asunto.Length - 1 Then
            Return asunto.Substring(indiceGuionBajo + 1).Trim()
        End If
        Return ""
    End Function
    Private Sub InsertarRegistrosEnBD(registros As List(Of Dictionary(Of String, String)))
        If registros.Count = 0 Then Return
        Try
            Using conn As New SqlConnection(databaseO)
                conn.Open()
                Dim radicadosExistentes As New HashSet(Of String)()
                Dim rads = String.Join(",", registros.Select(Function(r) "'" & r("NO_RADICACION") & "'"))
                Using cmd As New SqlCommand($"SELECT NO_RADICACION FROM RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION IN ({rads})", conn)
                    Using rdr = cmd.ExecuteReader()
                        While rdr.Read()
                            radicadosExistentes.Add(rdr(0).ToString())
                        End While
                    End Using
                End Using
                Dim nuevos = registros.Where(Function(r) Not radicadosExistentes.Contains(r("NO_RADICACION"))).ToList()
                If nuevos.Count = 0 Then Return
                Dim dt As New DataTable()
                dt.Columns.Add("NO_RADICACION") : dt.Columns.Add("NIT") : dt.Columns.Add("NUMERO_IDENTIFICACION")
                dt.Columns.Add("FECRECEMP", GetType(Object)) : dt.Columns.Add("FECHA_RECEPCION", GetType(Object))
                dt.Columns.Add("FECHA_INICIO_INCAPACIDAD", GetType(Object)) : dt.Columns.Add("FECHA_FIN_INCAPACIDAD", GetType(Object))
                dt.Columns.Add("DIAS_INCAPACIDAD", GetType(Integer)) : dt.Columns.Add("DIAGNOSTICO")
                dt.Columns.Add("ORIGEN_ENFERMEDAD") : dt.Columns.Add("TIPO_CONTINGENCIA") : dt.Columns.Add("TIPO_ATENCION")
                dt.Columns.Add("TRAMITE") : dt.Columns.Add("DOCUMENTO_ANEXO") : dt.Columns.Add("TOTAL_DOCUMENTOS_ENTREGADOS")
                dt.Columns.Add("PRORGA") : dt.Columns.Add("OBSERV") : dt.Columns.Add("FLGREL")
                dt.Columns.Add("FECCAU", GetType(Object)) : dt.Columns.Add("VALINC", GetType(Decimal))
                dt.Columns.Add("ESTADO_CARGA") : dt.Columns.Add("USUARIO_CARGA") : dt.Columns.Add("FECUSUARIOCARGA", GetType(DateTime))
                For Each reg In nuevos
                    dt.Rows.Add(
                    reg("NO_RADICACION"), reg("NIT"), reg("NUMERO_IDENTIFICACION"),
                    ConvertirAFechaSQL(reg("FECRECEMP")), ConvertirAFechaSQL(reg("FECHA_RECEPCION")),
                    ConvertirAFechaSQL(reg("FECHA_INICIO_INCAPACIDAD")), ConvertirAFechaSQL(reg("FECHA_FIN_INCAPACIDAD")),
                    Convert.ToInt32(If(String.IsNullOrEmpty(reg("DIAS_INCAPACIDAD")), "0", reg("DIAS_INCAPACIDAD"))),
                    reg("DIAGNOSTICO"), reg("ORIGEN_ENFERMEDAD"), reg("TIPO_CONTINGENCIA"), reg("TIPO_ATENCION"),
                    reg("TRAMITE"), reg("DOCUMENTO_ANEXO"), reg("TOTAL_DOCUMENTOS_ENTREGADOS"),
                    reg("PRORGA"), reg("OBSERV"), reg("FLGREL"),
                    ConvertirAFechaSQL(reg("FECCAU")),
                    Convert.ToDecimal(If(String.IsNullOrEmpty(reg("VALINC")), "0", reg("VALINC"))),
                    "PENDIENTE", If(reg("USUARIO_CARGA"), "SISTEMA"), Date.Today
                )
                Next
                Using bulk As New SqlBulkCopy(conn)
                    bulk.DestinationTableName = "RADICACIONES_RESULTADO_CARGA"
                    bulk.ColumnMappings.Add("NO_RADICACION", "NO_RADICACION")
                    bulk.ColumnMappings.Add("NIT", "NIT")
                    bulk.ColumnMappings.Add("NUMERO_IDENTIFICACION", "NUMERO_IDENTIFICACION")
                    bulk.ColumnMappings.Add("FECRECEMP", "FECRECEMP")
                    bulk.ColumnMappings.Add("FECHA_RECEPCION", "FECHA_RECEPCION")
                    bulk.ColumnMappings.Add("FECHA_INICIO_INCAPACIDAD", "FECHA_INICIO_INCAPACIDAD")
                    bulk.ColumnMappings.Add("FECHA_FIN_INCAPACIDAD", "FECHA_FIN_INCAPACIDAD")
                    bulk.ColumnMappings.Add("DIAS_INCAPACIDAD", "DIAS_INCAPACIDAD")
                    bulk.ColumnMappings.Add("DIAGNOSTICO", "DIAGNOSTICO")
                    bulk.ColumnMappings.Add("ORIGEN_ENFERMEDAD", "ORIGEN_ENFERMEDAD")
                    bulk.ColumnMappings.Add("TIPO_CONTINGENCIA", "TIPO_CONTINGENCIA")
                    bulk.ColumnMappings.Add("TIPO_ATENCION", "TIPO_ATENCION")
                    bulk.ColumnMappings.Add("TRAMITE", "TRAMITE")
                    bulk.ColumnMappings.Add("DOCUMENTO_ANEXO", "DOCUMENTO_ANEXO")
                    bulk.ColumnMappings.Add("TOTAL_DOCUMENTOS_ENTREGADOS", "TOTAL_DOCUMENTOS_ENTREGADOS")
                    bulk.ColumnMappings.Add("PRORGA", "PRORGA")
                    bulk.ColumnMappings.Add("OBSERV", "OBSERV")
                    bulk.ColumnMappings.Add("FLGREL", "FLGREL")
                    bulk.ColumnMappings.Add("FECCAU", "FECCAU")
                    bulk.ColumnMappings.Add("VALINC", "VALINC")
                    bulk.ColumnMappings.Add("ESTADO_CARGA", "ESTADO_CARGA")
                    bulk.ColumnMappings.Add("USUARIO_CARGA", "USUARIO_CARGA")
                    bulk.ColumnMappings.Add("FECUSUARIOCARGA", "FECUSUARIOCARGA")
                    bulk.WriteToServer(dt)
                End Using
                Dim fechaRec As Date = DateTime.Today
                If nuevos.Count > 0 Then
                    DateTime.TryParse(nuevos(0)("FECHA_RECEPCION"), fechaRec)
                End If
                ActualizarEstadosCarga(nuevos, conn, fechaRec, fechaRec)
            End Using
        Catch ex As Exception
            RegistrarLog($"Error en bulk insert: {ex.Message}", "ERROR", Session("usuario"), "InsertarBD", "")
            Throw
        End Try
    End Sub
    Private Function DeterminarTipoTramite(origen As String, contingencia As String,
                                        atencion As String, tramite As String) As String
        Select Case origen
            Case "1"
                Select Case contingencia
                    Case "1", "4"
                        If atencion = "1" OrElse atencion = "2" Then
                            Return If(tramite = "1", "ok", "tramiteIncon")
                        Else
                            Return "atencionIncon"
                        End If
                    Case "5"
                        If atencion = "1" OrElse atencion = "2" Then
                            Return If(tramite = "2", "ok", "tramiteIncon")
                        Else
                            Return "atencionIncon"
                        End If
                    Case "6"
                        If atencion = "1" Then
                            Return If(tramite = "3", "ok", "tramiteIncon")
                        Else
                            Return "atencionIncon"
                        End If
                    Case Else
                        Return "contingenciaIncon"
                End Select
            Case "2"
                Select Case contingencia
                    Case "3", "2"
                        If atencion = "1" OrElse atencion = "2" Then
                            Return If(tramite = "1", "ok", "tramiteIncon")
                        Else
                            Return "atencionIncon"
                        End If
                    Case Else
                        Return "contingenciaIncon"
                End Select

            Case Else
                Return "origenIncon"
        End Select
    End Function
    Protected Sub imgbttValidaPosibleExiste_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = DirectCast(sender, ImageButton)
            Dim celda As TableCell = DirectCast(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = DirectCast(celda.Parent, GridViewRow)
            Dim estadoCarga As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("ESTADO_CARGA").ToString().Trim()
            If estadoCarga.Equals("Posible existe", StringComparison.OrdinalIgnoreCase) Then
                Dim cc As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim ID As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NO_RADICACION").ToString().Trim()
                Dim diasInc As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("DIAS_INCAPACIDAD").ToString().Trim()
                Dim diagnos As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("DIAGNOSTICO").ToString().Trim()
                Dim nit As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NIT").ToString().Trim()
                Dim fecIniRaw As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("FECHA_INICIO_INCAPACIDAD").ToString().Trim()
                Dim fecIni As String = fecIniRaw
                Dim fechaParsed As DateTime
                If DateTime.TryParse(fecIniRaw, fechaParsed) Then
                    fecIni = fechaParsed.ToString("dd/MM/yyyy")
                End If
                sql = $"SELECT CODEMP FROM EMPRESAS WHERE NIT='{nit}'"
                Dim dt As DataTable = cls.CargarDT(sql)
                Dim codemp As String = ""
                If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
                    codemp = dt.Rows(0)("CODEMP").ToString().Trim()
                End If
                Session("empresa") = codemp
                Session("id") = ID
                Session("cc") = cc
                Session("fecIni") = fecIni
                Session("diasInc") = diasInc
                Session("diagnos") = diagnos
                Session("origenPosibleExiste") = "ProcesoDriveFundacion"
                Session("fechaDesde") = txtFecDesde.Text
                Session("fechaHasta") = txtFecHasta.Text
                Response.Redirect("~/RegistrarValPosibleExiste.aspx", False)
            Else
                reportarAdvertencia($"El registro tiene estado '{estadoCarga}'. Esta acción solo aplica para 'posible existe'.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCrearFechas_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = DirectCast(sender, ImageButton)
            Dim celda As TableCell = DirectCast(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = DirectCast(celda.Parent, GridViewRow)
            Dim estadoCarga As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("ESTADO_CARGA").ToString().Trim()
            Dim ID As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("ID").ToString().Trim()
            Dim NO_RADICACION As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NO_RADICACION").ToString().Trim()
            Dim nit As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NIT").ToString().Trim()
            sql = $"SELECT CODEMP FROM EMPRESAS WHERE NIT='{nit}'"
            Dim dt As DataTable = cls.CargarDT(sql)
            Dim codemp As String = ""
            If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
                codemp = dt.Rows(0)("CODEMP").ToString().Trim()
            End If
            Session("empresa") = codemp
            Session("id") = ID
            Session("noRadicado") = NO_RADICACION
            Session("origen") = "ProcesoDriveFundacion"
            Session("fechaDesde") = txtFecDesde.Text
            Session("fechaHasta") = txtFecHasta.Text
            If estadoCarga = "Dias incorrectos" Then
                Response.Redirect("~/RegistrarCorrecFechas.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCrearDiagnostico_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = DirectCast(sender, ImageButton)
            Dim celda As TableCell = DirectCast(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = DirectCast(celda.Parent, GridViewRow)
            Dim estadoCarga As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("ESTADO_CARGA").ToString().Trim()
            Dim NO_RADICACION As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NO_RADICACION").ToString().Trim()
            Dim nit As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NIT").ToString().Trim()
            sql = $"SELECT CODEMP FROM EMPRESAS WHERE NIT='{nit}'"
            Dim dt As DataTable = cls.CargarDT(sql)
            Dim codemp As String = ""
            If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
                codemp = dt.Rows(0)("CODEMP").ToString().Trim()
            End If
            Session("empresa") = codemp
            Session("origen") = "ProcesoDriveFundacion"
            Session("fechaDesde") = txtFecDesde.Text
            Session("fechaHasta") = txtFecHasta.Text
            If estadoCarga = "Diagnostico no existe" Then
                Session("numeroRadicado") = NO_RADICACION
                Response.Redirect("~/RegistrarAjusteDiagnostico.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Async Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.GridView1.PageIndex = e.NewPageIndex

            Dim fechaIniSelec As Date
            If Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
                Dim fechaFinSelec As Date
                If Not Date.TryParse(txtFecHasta.Text, fechaFinSelec) Then
                    fechaFinSelec = fechaIniSelec
                End If
                CargarGridFormularios(fechaIniSelec, fechaFinSelec)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCrearUsuario_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = DirectCast(sender, ImageButton)
            Dim celda As TableCell = DirectCast(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = DirectCast(celda.Parent, GridViewRow)
            Dim estadoCarga As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("ESTADO_CARGA").ToString().Trim()
            If estadoCarga.ToUpper() = "EMPLEADO NO EXISTE" Then
                Dim cc As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim nit As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NIT").ToString().Trim()
                sql = $"SELECT CODEMP FROM EMPRESAS WHERE NIT='{nit}'"
                Dim dt As DataTable = cls.CargarDT(sql)
                Dim codemp As String = ""
                If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
                    codemp = dt.Rows(0)("CODEMP").ToString().Trim()
                End If
                Session("cc") = cc
                Session("nit") = nit
                Session("empresa") = codemp
                Session("fechaDesde") = txtFecDesde.Text
                Session("fechaHasta") = txtFecHasta.Text
                Response.Redirect("~/RegistrarEmpleados.aspx?cargaIncap=DesdeGestor", False)
            Else
                reportarAdvertencia($"El registro tiene estado '{estadoCarga}'. Esta acción solo aplica para 'Empleado no existe'.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCrearAusencia_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = DirectCast(sender, ImageButton)
            Dim celda As TableCell = DirectCast(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = DirectCast(celda.Parent, GridViewRow)
            Dim estadoCarga As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("ESTADO_CARGA").ToString().Trim()
            Dim cc As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
            Dim numRadicado As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NO_RADICACION").ToString().Trim()
            Dim nit As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NIT").ToString().Trim()
            sql = $"SELECT CODEMP FROM EMPRESAS WHERE NIT='{nit}'"
            Dim dt As DataTable = cls.CargarDT(sql)
            Dim codemp As String = ""
            If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
                codemp = dt.Rows(0)("CODEMP").ToString().Trim()
            End If
            Session("empresa") = codemp
            Session("estadoCarga") = estadoCarga
            Session("numRadicado") = numRadicado
            Session("numIdent") = cc
            Session("origen") = "ProcesoDriveFundacion"
            Session("fechaDesde") = txtFecDesde.Text
            Session("fechaHasta") = txtFecHasta.Text
            If String.Equals(estadoCarga, "origenIncon", StringComparison.OrdinalIgnoreCase) Or
               String.Equals(estadoCarga, "contingenciaIncon", StringComparison.OrdinalIgnoreCase) Or
               String.Equals(estadoCarga, "atencionIncon", StringComparison.OrdinalIgnoreCase) Or
               String.Equals(estadoCarga, "tramiteIncon", StringComparison.OrdinalIgnoreCase) Then
                Response.Redirect("~/RegistrarTipoAusencia.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub


    Private Sub ActualizarEstadosCarga(registros As List(Of Dictionary(Of String, String)), conn As SqlConnection, fechaIni As Date, fechaFin As Date)
        If registros.Count = 0 Then Return

        Dim dtRadicados As New DataTable()
        dtRadicados.Columns.Add("NO_RADICACION", GetType(String))

        Dim radicadosUnicos As New HashSet(Of String)()
        For Each reg In registros
            Dim noRad = reg("NO_RADICACION")
            If Not String.IsNullOrEmpty(noRad) AndAlso radicadosUnicos.Add(noRad) Then
                dtRadicados.Rows.Add(noRad)
            End If
        Next
        If dtRadicados.Rows.Count = 0 Then Return
        Using cmd As New SqlCommand("dbo.SP_ActualizarEstadosCarga", conn)
            cmd.CommandType = CommandType.StoredProcedure
            cmd.Parameters.AddWithValue("@FechaIni", fechaIni.Date)
            cmd.Parameters.AddWithValue("@FechaFin", fechaFin.Date)
            Dim paramRadicados As SqlParameter = cmd.Parameters.AddWithValue("@Radicados", dtRadicados)
            paramRadicados.SqlDbType = SqlDbType.Structured
            paramRadicados.TypeName = "dbo.TipoRadicados"

            cmd.ExecuteNonQuery()
        End Using
    End Sub

    Private Sub SubirArchivoAzure(contenido As Stream, rutaBlob As String)
        Try
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim partes = rutaBlob.Split("/"c)
            Dim dirActual = shareClient.GetRootDirectoryClient()
            For i = 0 To partes.Length - 2
                dirActual = dirActual.GetSubdirectoryClient(partes(i))
                Dim rutaActual = String.Join("/", partes.Take(i + 1))
                If _directoriosCreados.TryAdd(rutaActual, True) Then
                    dirActual.CreateIfNotExists()
                End If
            Next
            contenido.Position = 0
            Dim datos(CInt(contenido.Length) - 1) As Byte
            contenido.Read(datos, 0, datos.Length)
            Dim fileClient = dirActual.GetFileClient(partes(partes.Length - 1))
            fileClient.Create(datos.Length)
            Using ms As New MemoryStream(datos)
                fileClient.UploadRange(New HttpRange(0, datos.Length), ms)
            End Using
        Catch ex As Exception
            RegistrarLog($"Error subiendo a Azure: {rutaBlob} - {ex.Message}", "ERROR", Session("usuario"), "SubirAzure", rutaBlob)
        End Try
    End Sub
    Private Sub EnviarCorreoFeedback(fechaProceso As Date)
        Try
            Dim htmlBody As New System.Text.StringBuilder()
            htmlBody.AppendLine("<html><body>")
            htmlBody.AppendLine("<center><h1 style='font-family: Arial; color: #4CAF50;'>Feedback del proceso de Fundación</h1></center><br>")
            htmlBody.AppendLine("<table border='1' style='border-collapse: collapse; width: 100%;'>")
            htmlBody.AppendLine("<tr><th style='background-color: #4CAF50; color: white; padding: 8px;'>DESCRIPCIÓN</th><th style='background-color: #4CAF50; color: white; padding: 8px;'>VALOR</th></tr>")
            htmlBody.AppendLine($"<tr><td>Número de PDFs descargados:</td><td>{pdfDescargado}</td></tr>")
            htmlBody.AppendLine($"<tr><td>Número de PDFs desbloqueados:</td><td>{pdfSinContra}</td></tr>")
            htmlBody.AppendLine($"<tr><td>Número de PDFs no desbloqueados:</td><td>{pdfConContra}</td></tr>")
            htmlBody.AppendLine($"<tr><td>Número de ZIPs descargados:</td><td>{zipDescargado}</td></tr>")
            htmlBody.AppendLine($"<tr><td>Número de PDFs solos en correo:</td><td>{pdfSoloLeido}</td></tr>")
            htmlBody.AppendLine($"<tr><td>Número de Excels leídos:</td><td>{excelLeido}</td></tr>")
            htmlBody.AppendLine($"<tr><td>Número de colaboradores leídos del Excel:</td><td>{personasExcel}</td></tr>")
            If noPdfsNoCarpetas.Count > 0 Then
                htmlBody.AppendLine("<tr><td colspan='2'><strong>PDFs sin coincidencia:</strong><br>")
                For Each item In noPdfsNoCarpetas
                    htmlBody.AppendLine($"{item}<br>")
                Next
                htmlBody.AppendLine("</td></tr>")
            End If
            htmlBody.AppendLine("</table></body></html>")
            RegistrarLog("Feedback generado", "INFO", Session("usuario"), "Feedback", fechaProceso.ToString())
            LogInfo("Feedback generado para envío de correo")
        Catch ex As Exception
            LogError("Error enviando feedback", ex)
            RegistrarLog($"Error enviando feedback: {ex.Message}", "ERROR", Session("usuario"), "Feedback", "")
        End Try
    End Sub
    Private Sub LogInfo(mensaje As String, Optional identificador As String = "")
        Dim msg = $"[INFO] {DateTime.Now:yyyy-MM-dd HH:mm:ss} - {mensaje}"
        Console.WriteLine(msg)
        If LOG_DETALLADO Then
            RegistrarLog(mensaje, "INFO", Session("usuario"), "PROCESO", identificador)
        End If
    End Sub
    Private Sub LogWarning(mensaje As String, Optional identificador As String = "")
        Dim msg = $"[WARNING] {DateTime.Now:yyyy-MM-dd HH:mm:ss} - {mensaje}"
        Console.WriteLine(msg)
        If LOG_DETALLADO Then
            RegistrarLog(mensaje, "INFO", Session("usuario"), "PROCESO", identificador)
        End If
    End Sub
    Private Sub LogError(mensaje As String, Optional ex As Exception = Nothing, Optional identificador As String = "")
        Dim msg = $"[ERROR] {DateTime.Now:yyyy-MM-dd HH:mm:ss} - {mensaje}"
        If ex IsNot Nothing Then
            msg &= $" | Excepción: {ex.Message}"
        End If
        Console.WriteLine(msg)
        RegistrarLog(mensaje & If(ex IsNot Nothing, " | " & ex.Message, ""), "ERROR", Session("usuario"), "PROCESO", identificador)
    End Sub
    Private Sub LogProceso(mensaje As String, Optional identificador As String = "")
        Dim msg = $"[PROCESO] {DateTime.Now:yyyy-MM-dd HH:mm:ss} - {mensaje}"
        Console.WriteLine(msg)
        RegistrarLog(mensaje, "PROCESO", Session("usuario"), "PROCESO", identificador)
    End Sub
    Private Sub LogArchivo(tipo As String, nombre As String, asunto As String, Optional accion As String = "")
        Dim msg = $"[ARCHIVO] {tipo} - {nombre} | Asunto: {asunto} | Acción: {accion}"
        Console.WriteLine(msg)
        If LOG_DETALLADO Then
            RegistrarLog($"{tipo}|{nombre}|{asunto}|{accion}", "ARCHIVO", Session("usuario"), "ARCHIVO", nombre)
        End If
    End Sub
    Private Sub LogBD(accion As String, tabla As String, noRadicacion As String, cedula As String, resultado As String)
        Dim msg = $"[BD] {accion} en {tabla} | Rad: {noRadicacion} | Ced: {cedula} | Resultado: {resultado}"
        Console.WriteLine(msg)
        RegistrarLog($"{accion}|{tabla}|{noRadicacion}|{cedula}|{resultado}", "BD", Session("usuario"), "BD", noRadicacion)
    End Sub
    Private Sub LogAzure(accion As String, ruta As String, tamaño As Long, resultado As String)
        Dim msg = $"[AZURE] {accion} | Ruta: {ruta} | Tamaño: {tamaño} bytes | Resultado: {resultado}"
        Console.WriteLine(msg)
        RegistrarLog($"{accion}|{ruta}|{tamaño}|{resultado}", "AZURE", Session("usuario"), "AZURE", ruta)
    End Sub
    Private Sub LogPDF(nombre As String, radicado As String, cedula As String, tienePass As Boolean, desbloqueado As Boolean, destino As String)
        Dim estadoPass = If(tienePass, "CON CONTRASEÑA", "SIN CONTRASEÑA")
        Dim estadoDesbloqueo = If(desbloqueado, "DESBLOQUEADO", "NO DESBLOQUEADO")
        Dim msg = $"[PDF] {nombre} | Rad: {radicado} | Ced: {cedula} | {estadoPass} | {estadoDesbloqueo} | Destino: {destino}"
        Console.WriteLine(msg)
        RegistrarLog($"{nombre}|{radicado}|{cedula}|{estadoPass}|{estadoDesbloqueo}|{destino}", "PDF", Session("usuario"), "PDF", nombre)
    End Sub

    Private Function LimpiarNumero(valor As String) As String
        If String.IsNullOrWhiteSpace(valor) Then Return ""
        Dim valorSinDecimal As String = valor.Trim()
        Dim puntoDecimal As Integer = valorSinDecimal.IndexOf(".")
        If puntoDecimal > 0 Then
            valorSinDecimal = valorSinDecimal.Substring(0, puntoDecimal)
        End If
        Dim limpio = Regex.Replace(valorSinDecimal, "[^0-9]", "")
        If String.IsNullOrEmpty(limpio) Then
            Dim match = Regex.Match(valor, "\d+")
            If match.Success Then
                Return match.Value
            End If
            Return ""
        End If
        Return limpio
    End Function
    Private Function CambiarFechaFormatoFundacion(fechaStr As String) As String
        If String.IsNullOrWhiteSpace(fechaStr) OrElse fechaStr = "0" Then Return "1900-01-01"
        Dim culturaES As New CultureInfo("es-CO")
        Dim culturaInv As CultureInfo = CultureInfo.InvariantCulture
        Dim formatosES = {"dd/MM/yyyy", "d/M/yyyy", "dd/M/yyyy", "d/MM/yyyy",
                      "dd-MM-yyyy", "d-M-yyyy", "dd/MM/yy", "d/M/yy"}
        For Each formato In formatosES
            Dim fecha As DateTime
            If DateTime.TryParseExact(fechaStr.Trim(), formato, culturaES,
                                  DateTimeStyles.None, fecha) Then
                Return fecha.ToString("yyyy-MM-dd")
            End If
        Next
        Dim formatosInv = {"dd-MMM-yyyy", "yyyy-MM-dd", "yyyy/MM/dd"}
        For Each formato In formatosInv
            Dim fecha As DateTime
            If DateTime.TryParseExact(fechaStr.Trim(), formato, culturaInv,
                                  DateTimeStyles.None, fecha) Then
                Return fecha.ToString("yyyy-MM-dd")
            End If
        Next
        Dim fechaFinal As DateTime
        If DateTime.TryParse(fechaStr, culturaES, DateTimeStyles.None, fechaFinal) Then
            Return fechaFinal.ToString("yyyy-MM-dd")
        End If
        Return "1900-01-01"
    End Function
    Private Function ConvertirAFechaSQL(fechaStr As String) As Object
        If String.IsNullOrWhiteSpace(fechaStr) OrElse fechaStr = "0" OrElse fechaStr = "1900-01-01" Then
            Return DBNull.Value
        End If
        Try
            Return DateTime.Parse(fechaStr)
        Catch
            Return DBNull.Value
        End Try
    End Function
    Private Function AjustarDiagnostico(diagnostico As String) As String
        If String.IsNullOrWhiteSpace(diagnostico) Then Return ""
        Dim limpio = Regex.Replace(diagnostico.ToUpper(), "[^A-Z0-9]", "")
        If limpio.Length = 4 Then Return limpio
        If limpio.Length = 3 Then Return limpio + "X"
        If limpio.Length = 2 Then Return limpio + "XX"
        If limpio.Length = 1 Then Return limpio + "XXX"
        Return limpio
    End Function
    Private Function ObtenerNitEmpresa(nombreEmpresa As String) As String
        If String.IsNullOrEmpty(nombreEmpresa) Then Return "860079456"
        Dim clave = nombreEmpresa.ToUpper().Trim()
        If diccionarioEmpresas.ContainsKey(clave) Then
            Return diccionarioEmpresas(clave)
        End If
        For Each kv In diccionarioEmpresas
            If clave.Contains(kv.Key.ToUpper()) Or kv.Key.ToUpper().Contains(clave) Then
                Return kv.Value
            End If
        Next
        Return "860079456"
    End Function
    Private Function ObtenerMesTexto(mes As Integer) As String
        Select Case mes
            Case 1 : Return "enero"
            Case 2 : Return "febrero"
            Case 3 : Return "marzo"
            Case 4 : Return "abril"
            Case 5 : Return "mayo"
            Case 6 : Return "junio"
            Case 7 : Return "julio"
            Case 8 : Return "agosto"
            Case 9 : Return "septiembre"
            Case 10 : Return "octubre"
            Case 11 : Return "noviembre"
            Case 12 : Return "diciembre"
            Case Else : Return ""
        End Select
    End Function
    Private Function VerificarPdfContra(pdfBytes As Byte()) As Boolean
        Try
            Using ms As New MemoryStream(pdfBytes)
                Using pdfDoc As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(ms)
                    Return False
                End Using
            End Using
        Catch ex As Exception
            Return True
        End Try
    End Function
    Private Function QuitarContrasenaPdf(pdfBytes As Byte(), contrasena As String) As Byte()
        Try
            Using msInput As New MemoryStream(pdfBytes)
                Dim inputDoc = PdfSharp.Pdf.IO.PdfReader.Open(
                msInput, contrasena, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                Using msOutput As New MemoryStream()
                    Dim outputDoc As New PdfSharp.Pdf.PdfDocument()
                    For i = 0 To inputDoc.PageCount - 1
                        outputDoc.AddPage(inputDoc.Pages(i))
                    Next
                    outputDoc.Save(msOutput, False)
                    Return msOutput.ToArray()
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"PdfSharp falló en QuitarContrasenaPdf: {ex.Message}",
                     "WARNING", Session("usuario"), "QuitarContrasena", "")
        End Try
        Try
            Using msInput As New MemoryStream(pdfBytes)
                Dim inputDoc = PdfSharp.Pdf.IO.PdfReader.Open(
                msInput, "", PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                Using msOutput As New MemoryStream()
                    Dim outputDoc As New PdfSharp.Pdf.PdfDocument()
                    For i = 0 To inputDoc.PageCount - 1
                        outputDoc.AddPage(inputDoc.Pages(i))
                    Next
                    outputDoc.Save(msOutput, False)
                    Return msOutput.ToArray()
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"PdfSharp contraseña vacía falló: {ex.Message}",
                     "WARNING", Session("usuario"), "QuitarContrasena", "")
        End Try
        Throw New Exception($"No se pudo quitar la contraseña del PDF")
    End Function
    Private Function ExtraerCedulasDesdePdf(pdfStream As Stream, nombreArchivo As String) As List(Of String)
        Dim cedulas As New List(Of String)
        Try
            pdfStream.Position = 0
            Dim bytes(CInt(pdfStream.Length) - 1) As Byte
            pdfStream.Read(bytes, 0, bytes.Length)

            Using pdf As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(bytes)
                For Each pagina In pdf.GetPages()
                    Dim texto As String = pagina.Text
                    If Not String.IsNullOrWhiteSpace(texto) Then
                        Dim matches = Regex.Matches(texto, "\b\d{6,12}\b")
                        For Each m As Match In matches
                            cedulas.Add(m.Value)
                        Next
                    End If
                Next
            End Using
        Catch ex As Exception
            RegistrarLog($"Error extrayendo cédulas de {nombreArchivo}: {ex.Message}", "WARNING", Session("usuario"), "ExtraerCedulas", nombreArchivo)
        End Try
        Return cedulas.Distinct().ToList()
    End Function
    Private Sub RegistrarLog(mensaje As String, nivel As String, usuario As String, proceso As String, identificador As String)
        Try
            Dim sqlLog As String = "INSERT INTO logs (log_message, Nivel, USUARIO, PROCESO, IDENTIFICADOR, Fecha) VALUES (@mensaje, @nivel, @usuario, @proceso, @identificador, GETDATE())"
            Dim parametros As New List(Of SqlParameter) From {
                New SqlParameter("@mensaje", mensaje),
                New SqlParameter("@nivel", nivel),
                New SqlParameter("@usuario", If(usuario Is Nothing, "SISTEMA", usuario)),
                New SqlParameter("@proceso", proceso),
                New SqlParameter("@identificador", identificador)
            }
            cls.EjecutarConParametros(sqlLog, parametros)
        Catch
        End Try
    End Sub
    Private Sub CargarGridFormularios(ByVal fechaIni As Date, ByVal fechaFin As Date)
        Try
            Dim connectionString As String = System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
            Dim dtResultado As New DataTable()
            Dim listaNITs As String() = {
            "860007335", "800070965", "800070965", "830501720", "830501720",
            "901528731", "901528731", "800226175", "800226175", "860013626",
            "860013626", "860079456", "860079456", "860501448", "901043534",
            "901043534", "860502036", "890300383", "900164089", "900164089",
            "900164089", "900716160", "900780571", "901040215", "901040215",
            "901196014", "901196014", "901196014", "901521912", "901521912",
            "901489480", "900950187", "900950187"
        }
            Dim nitSet As New HashSet(Of String)(listaNITs)
            Dim nitUnicos As String() = nitSet.ToArray()
            Dim nitPlaceholders As String = String.Join(",", nitUnicos.Select(Function(n, index) "@NIT" & index))
            Using cn As New SqlConnection(connectionString)
                Dim selectResultado As String = "SELECT * FROM RADICACIONES_RESULTADO_CARGA " &
                                           "WHERE CONVERT(DATE, FECHA_RECEPCION) BETWEEN @FechaIni AND @FechaFin " &
                                           "AND nit IN (" & nitPlaceholders & ") " &
                                           "ORDER BY NO_RADICACION ASC"
                Using cmd As New SqlCommand(selectResultado, cn)
                    cmd.Parameters.AddWithValue("@FechaIni", fechaIni)
                    cmd.Parameters.AddWithValue("@FechaFin", fechaFin)
                    For i As Integer = 0 To nitUnicos.Length - 1
                        cmd.Parameters.AddWithValue("@NIT" & i, nitUnicos(i))
                    Next
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dtResultado)
                    End Using
                End Using
            End Using
            GridView1.DataSource = dtResultado
            GridView1.DataBind()
            Session("DatosGrid") = dtResultado
            LogInfo($"GridView cargado con {dtResultado.Rows.Count} registros. Filtro aplicado para {nitUnicos.Length} NITs únicos")
        Catch ex As Exception
            reportarError("Error al cargar el Grid: " & ex.Message)
            LogError("Error al cargar GridView", ex)
        End Try
    End Sub

    Protected Async Sub btnCargar_Click(sender As Object, e As EventArgs)
        Try
            Dim resultadoCargados As New List(Of String)
            Dim resultadoFallidos As New List(Of String)
            Dim contadorCargados As Integer = 0

            For Each fila As GridViewRow In GridView1.Rows
                Dim chk As CheckBox = CType(fila.FindControl("chkSeleccionar"), CheckBox)
                If chk IsNot Nothing AndAlso chk.Checked Then
                    Dim estadoCarga As String = GridView1.DataKeys(fila.RowIndex).Values("ESTADO_CARGA").ToString()
                    Dim numRadicacion As String = GridView1.DataKeys(fila.RowIndex).Values("NO_RADICACION").ToString()
                    Dim nitFila As String = GridView1.DataKeys(fila.RowIndex).Values("NIT").ToString()
                    Dim numIdenti As String = GridView1.DataKeys(fila.RowIndex).Values("NUMERO_IDENTIFICACION").ToString()

                    If estadoCarga <> "Ok" Then Continue For

                    sql = $"SELECT * FROM RADICACIONES_RESULTADO_CARGA 
                       WHERE NO_RADICACION='{numRadicacion}' 
                       AND NIT='{nitFila}' 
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

                    ' === VALIDACIÓN: ¿ya existe EXACTAMENTE el mismo registro en RADICACIONES? ===
                    sql = $"SELECT COUNT(*) FROM RADICACIONES 
                       WHERE NO_RADICACION='{row("NO_RADICACION")}' 
                       AND NIT='{row("NIT")}' 
                       AND NUMERO_IDENTIFICACION='{row("NUMERO_IDENTIFICACION")}' 
                       AND FECHA_INICIO_INCAPACIDAD='{fechaInicio:yyyy/MM/dd}' 
                       AND FECHA_FIN_INCAPACIDAD='{fechaFin:yyyy/MM/dd}' 
                       AND DIAGNOSTICO='{row("DIAGNOSTICO")}'"
                    dsDos = cls.CrearDS(sql)

                    If dsDos.Tables(0).Rows.Count > 0 AndAlso CInt(dsDos.Tables(0).Rows(0)(0)) > 0 Then
                        resultadoFallidos.Add(numRadicacion & " (" & numIdenti & ") → Ya existe el mismo registro en RADICACIONES, no se volvió a insertar")
                        Continue For
                    End If
                    ' === FIN VALIDACIÓN ===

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

                    contadorCargados += 1
                    resultadoCargados.Add(numRadicacion & " (" & numIdenti & ")")
                End If
            Next

            ' ⭐ REGISTRO MASIVO DE TODOS LOS CARGADOS (alternativa al registro individual)
            ' Si prefieres registrar el total de una vez, descomenta esta línea y comenta la de arriba
            ' RegistrarAccionUsuario("REGISTRO_NUEVO", contadorCargados)

            ' ── Recargar grid correctamente ──────────────────────────────────
            Dim fechaIniSelec As Date
            Dim fechaFinSelec As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
                reportarAdvertencia("Fecha Desde inválida.")
                Exit Sub
            End If
            If Not Date.TryParse(txtFecHasta.Text, fechaFinSelec) Then
                fechaFinSelec = fechaIniSelec
            End If

            CargarGridFormularios(fechaIniSelec, fechaFinSelec)

            Dim dtGrid As DataTable = TryCast(Session("DatosGrid"), DataTable)
            If dtGrid IsNot Nothing Then
                btnCargar.Visible = (dtGrid.Select("ESTADO_CARGA = 'Ok'").Length > 0)
            Else
                btnCargar.Visible = True
            End If

            Await VerificarYEnviarResumenSiFinalizado(fechaIniSelec, fechaFinSelec)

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
    Protected Sub btnDescargarExcel_Click(sender As Object, e As EventArgs)
        Try
            Dim listaNITs As String = "'800070965','800226175','830054090','830501720','860007335','860013626','860079456','860501448','860502036','890300383','900164089','900716160','900780571','901040215','901043534','901196014','901489480','901521912','901528731'"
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
            FROM RADICACIONES_RESULTADO_CARGA R
            LEFT JOIN ORIGEN_ENFERMEDADES O ON R.ORIGEN_ENFERMEDAD = O.ORIGEN_ENFERMEDAD
            LEFT JOIN TIPOS_CONTINGENCIAS T ON R.TIPO_CONTINGENCIA = T.TIPO_CONTINGENCIA
            LEFT JOIN TIPOS_ATENCION A ON R.TIPO_ATENCION = A.TIPO_ATENCION
            LEFT JOIN TRAMITES I ON R.TRAMITE = I.TRAMITE
            WHERE CONVERT(DATE, R.FECHA_RECEPCION) = '{fechaIniSelec:yyyy-MM-dd}'
              AND R.NIT IN ({listaNITs})
              AND R.ESTADO_CARGA IN ('DUPLICADA', 'Ya fue ingresada' ,'Posible existe')"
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
            Response.End()
        Catch ex As Exception
            reportarError("Error al generar Excel: " & ex.Message)
        End Try
    End Sub


    Private Function FusionarPdfs(pdfExistente As Byte(), pdfNuevo As Byte()) As Byte()
        Try
            Using msExistente As New MemoryStream(pdfExistente)
                Using msNuevo As New MemoryStream(pdfNuevo)
                    ' Los documentos de ORIGEN se abren primero y se cierran al final
                    Using docExistente As New PdfDocument(New PdfReader(msExistente))
                        Using docNuevo As New PdfDocument(New PdfReader(msNuevo))
                            Using msSalida As New MemoryStream()
                                Dim writer As New PdfWriter(msSalida)
                                writer.SetCloseStream(False)

                                ' El documento de SALIDA se cierra primero (mientras los orígenes siguen abiertos)
                                Using docSalida As New PdfDocument(writer)
                                    Dim merger As New PdfMerger(docSalida)

                                    Dim pagsExistente As Integer = docExistente.GetNumberOfPages()
                                    If pagsExistente > 0 Then
                                        merger.Merge(docExistente, 1, pagsExistente)
                                    End If

                                    Dim pagsNuevo As Integer = docNuevo.GetNumberOfPages()
                                    If pagsNuevo > 0 Then
                                        merger.Merge(docNuevo, 1, pagsNuevo)
                                    End If

                                    merger.Close()
                                End Using

                                Return msSalida.ToArray()
                            End Using
                        End Using
                    End Using
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"FusionarPdfs (iText) falló, se intenta con PdfSharp: {ex.Message}",
                     "WARNING", Session("usuario"), "FusionarPdfs", "")
            Return FusionarPdfsPdfSharp(pdfExistente, pdfNuevo)
        End Try
    End Function

    Private Function FusionarPdfsPdfSharp(pdfExistente As Byte(), pdfNuevo As Byte()) As Byte()
        Using msA As New MemoryStream(pdfExistente)
            Using msB As New MemoryStream(pdfNuevo)
                Dim docA = PdfSharp.Pdf.IO.PdfReader.Open(msA, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                Dim docB = PdfSharp.Pdf.IO.PdfReader.Open(msB, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                Using msSalida As New MemoryStream()
                    Dim salida As New PdfSharp.Pdf.PdfDocument()
                    For i = 0 To docA.PageCount - 1
                        salida.AddPage(docA.Pages(i))
                    Next
                    For i = 0 To docB.PageCount - 1
                        salida.AddPage(docB.Pages(i))
                    Next
                    salida.Save(msSalida, False)
                    Return msSalida.ToArray()
                End Using
            End Using
        End Using
    End Function
    Protected Sub btnAzure_Click(sender As Object, e As EventArgs) Handles btnAzure.Click
        Dim share As New ShareClient(connectionStringAzure, shareName)
        Dim archivosProcesados As Integer = 0
        Dim errores As New List(Of String)

        Dim registrosSeleccionados As New List(Of (numRadicacion As String, numeroIdent As String, nit As String))

        For Each row As GridViewRow In GridView1.Rows
            If row.RowType = DataControlRowType.DataRow Then
                Dim chk As CheckBox = TryCast(row.FindControl("chkSeleccionar"), CheckBox)
                If chk IsNot Nothing AndAlso chk.Checked Then
                    Dim numRad As String = GridView1.DataKeys(row.RowIndex).Values("NO_RADICACION").ToString().Trim()
                    Dim numId As String = GridView1.DataKeys(row.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                    Dim nitVal As String = GridView1.DataKeys(row.RowIndex).Values("NIT").ToString().Trim()
                    registrosSeleccionados.Add((numRad, numId, nitVal))
                End If
            End If
        Next

        If registrosSeleccionados.Count = 0 Then
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
            "alert('Debe seleccionar al menos un registro.');", True)
            Return
        End If


        For Each reg In registrosSeleccionados
            Dim numRadicacion As String = reg.numRadicacion
            Dim numeroIdent As String = reg.numeroIdent
            Dim nit As String = reg.nit

            If String.IsNullOrEmpty(numRadicacion) OrElse
           String.IsNullOrEmpty(numeroIdent) OrElse
           String.IsNullOrEmpty(nit) Then
                errores.Add($"Datos incompletos - Rad:{numRadicacion}, ID:{numeroIdent}, NIT:{nit}")
                Continue For
            End If

            Dim remoteDirOrigen As String = $"PROCESOS_RADICACION/{nit}/{numeroIdent}"
            Dim remoteDirDestino As String = $"{nit}/{numeroIdent}"
            Dim pdfNameBuscado As String = $"{numRadicacion}.pdf"

            Try
                Dim dirOrigen = share.GetDirectoryClient(remoteDirOrigen)

                If Not dirOrigen.Exists().Value Then
                    errores.Add($"No existe carpeta origen para radicación {numRadicacion}: {remoteDirOrigen}")
                    Continue For
                End If

                Dim dirDestino = share.GetDirectoryClient(remoteDirDestino)
                If Not dirDestino.Exists().Value Then
                    dirDestino.Create()
                    LogInfo($"Directorio destino creado: {remoteDirDestino}")
                End If

                Dim pdfsEncontrados As Integer = 0

                For Each item As ShareFileItem In dirOrigen.GetFilesAndDirectories()
                    If Not item.IsDirectory AndAlso
                   item.Name.Equals(pdfNameBuscado, StringComparison.OrdinalIgnoreCase) Then

                        pdfsEncontrados += 1
                        Try
                            Dim fileClientOrigen = dirOrigen.GetFileClient(item.Name)
                            Using tmpStream As New MemoryStream()
                                Dim download = fileClientOrigen.Download()
                                Using stream As Stream = download.Value.Content
                                    stream.CopyTo(tmpStream)
                                End Using
                                tmpStream.Position = 0
                                Dim pdfBytes As Byte() = tmpStream.ToArray()

                                Try
                                    Dim tieneContrasena As Boolean = VerificarPdfContra(pdfBytes)
                                    If tieneContrasena Then
                                        Try
                                            pdfBytes = DesbloquearPdfParaFusion(pdfBytes, numeroIdent, item.Name)
                                        Catch ex As Exception
                                            LogWarning($"No se pudo desbloquear {item.Name}: {ex.Message}")
                                        End Try
                                    End If
                                Catch ex As Exception
                                    LogWarning($"No se pudo verificar contraseña {item.Name}: {ex.Message}")
                                End Try

                                Dim fileClientDestino = dirDestino.GetFileClient(item.Name)
                                Dim bytesAEscribir As Byte() = pdfBytes

                                If fileClientDestino.Exists() Then
                                    Try
                                        Using tmpStreamDestino As New MemoryStream()
                                            Dim downloadDestino = fileClientDestino.Download()
                                            Using streamDestino As Stream = downloadDestino.Value.Content
                                                streamDestino.CopyTo(tmpStreamDestino)
                                            End Using
                                            tmpStreamDestino.Position = 0
                                            Dim pdfBytesExistente As Byte() = tmpStreamDestino.ToArray()

                                            bytesAEscribir = FusionarPdfs(pdfBytesExistente, pdfBytes)
                                            LogInfo($"PDF existente encontrado en destino, se fusionó con el nuevo: {remoteDirDestino}/{item.Name}")
                                        End Using
                                    Catch ex As Exception
                                        LogWarning($"No se pudo fusionar PDF existente {item.Name}, se sobrescribirá con el nuevo: {ex.Message}")
                                        bytesAEscribir = pdfBytes
                                    End Try

                                    ' Azure Files requiere tamaño fijo al crear; como cambió el tamaño, se elimina y recrea
                                    fileClientDestino.Delete()
                                    fileClientDestino.Create(bytesAEscribir.Length)
                                Else
                                    fileClientDestino.Create(bytesAEscribir.Length)
                                End If

                                Using uploadStream As New MemoryStream(bytesAEscribir)
                                    Dim httpRange As New HttpRange(0, bytesAEscribir.Length)
                                    fileClientDestino.UploadRange(httpRange, uploadStream)
                                End Using

                                archivosProcesados += 1
                                LogInfo($"PDF copiado: {item.Name} -> {remoteDirDestino}/{item.Name}")
                            End Using
                        Catch ex As Exception
                            errores.Add($"Error procesando {item.Name} (Rad:{numRadicacion}): {ex.Message}")
                            RegistrarLog($"Error copiando {item.Name}: {ex.Message}", "ERROR",
                            Session("usuario"), "btnAzure_Click", numRadicacion)
                        End Try
                    End If
                Next

                If pdfsEncontrados = 0 Then
                    errores.Add($"No se encontró el PDF '{pdfNameBuscado}' en: {remoteDirOrigen}")
                End If

            Catch ex As Exception
                errores.Add($"Error general con radicación {numRadicacion}: {ex.Message}")
                RegistrarLog($"Error en btnAzure_Click para {numRadicacion}: {ex.Message}",
                "ERROR", Session("usuario"), "btnAzure_Click", numRadicacion)
            End Try
        Next

        Dim mensajeFinal As String =
        $"Proceso completado.{vbCrLf}" &
        $"Registros seleccionados: {registrosSeleccionados.Count}{vbCrLf}" &
        $"PDFs copiados exitosamente: {archivosProcesados}"

        If errores.Count > 0 Then
            mensajeFinal &= $"{vbCrLf}Errores ({errores.Count}):{vbCrLf}" &
                        String.Join(vbCrLf, errores)
            RegistrarLog(String.Join(vbCrLf, errores), "WARNING",
            Session("usuario"), "btnAzure_Click", "")
        End If

        mensajeFinal = mensajeFinal.Replace("'", "\'")

        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
        $"alert('{mensajeFinal}');", True)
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
    Protected Sub btnDescargarPdfs_Click(sender As Object, e As EventArgs) Handles btnDescargarPdfs.Click
        Try
            Dim fechaIniSelec As Date = CDate(Me.txtFecDesde.Text)
            Dim fechaStr As String = fechaIniSelec.ToString("yyyy-MM-dd")
            Dim fechaCarpeta As String = fechaIniSelec.ToString("yyyyMMdd")
            Dim carpetaServidor As String = Path.Combine(Path.GetTempPath(), "TempPdfs")
            If Not Directory.Exists(carpetaServidor) Then
                Directory.CreateDirectory(carpetaServidor)
            End If
            Dim rutaBaseLocal As String = Path.Combine(carpetaServidor, fechaStr)
            If Directory.Exists(rutaBaseLocal) Then
                Directory.Delete(rutaBaseLocal, True)
            End If
            Directory.CreateDirectory(rutaBaseLocal)
            Dim totalProcesados As Integer = 0
            Dim errores As New List(Of String)
            Dim query As String = "SELECT R.NO_RADICACION, R.NUMERO_IDENTIFICACION, R.NIT, 
                          ISNULL(E.EMPRESA, R.NIT) AS NOMBRE_EMPRESA
                   FROM RADICACIONES_RESULTADO_CARGA R
                   LEFT JOIN EMPRESAS E ON E.NIT = R.NIT
                   WHERE CAST(R.FECHA_RECEPCION AS DATE) = @fecha"
            Dim shareDescarga As New ShareClient(connectionStringAzure, shareName)
            Using conn As New SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
                Using cmd As New SqlCommand(query, conn)
                    cmd.Parameters.AddWithValue("@fecha", fechaIniSelec)
                    conn.Open()
                    Using rdr As SqlDataReader = cmd.ExecuteReader()
                        While rdr.Read()
                            Dim numRadicacion As String = rdr("NO_RADICACION").ToString().Trim()
                            Dim numeroIdent As String = rdr("NUMERO_IDENTIFICACION").ToString().Trim()
                            Dim nit As String = rdr("NIT").ToString().Trim()
                            Dim nombreEmpresa As String = rdr("NOMBRE_EMPRESA").ToString().Trim()

                            ' ── Sanitizar nombre de empresa ──
                            nombreEmpresa = String.Join("_", nombreEmpresa.Split(Path.GetInvalidFileNameChars()))
                            nombreEmpresa = nombreEmpresa.Replace(" ", "_").Trim("_"c)
                            If String.IsNullOrWhiteSpace(nombreEmpresa) Then nombreEmpresa = "EMPRESA"

                            If String.IsNullOrWhiteSpace(numRadicacion) OrElse
                               String.IsNullOrWhiteSpace(numeroIdent) OrElse
                               String.IsNullOrWhiteSpace(nit) Then
                                errores.Add($"Faltan datos - Rad:{numRadicacion}, ID:{numeroIdent}, NIT:{nit}")
                                Continue While
                            End If

                            Dim remoteDir As String = $"PROCESOS_RADICACION/{nit}/{numeroIdent}"
                            Dim dirClient As ShareDirectoryClient = shareDescarga.GetDirectoryClient(remoteDir)
                            If Not dirClient.Exists().Value Then
                                errores.Add($"No existe carpeta en Azure: {remoteDir}")
                                Continue While
                            End If

                            ' ── Declarar rutas ANTES del Try ──
                            Dim rutaNITLocal As String = Path.Combine(rutaBaseLocal, nombreEmpresa)
                            Dim rutaIdentLocal As String = Path.Combine(rutaNITLocal, numeroIdent)

                            Try
                                If Not Directory.Exists(rutaNITLocal) Then
                                    Directory.CreateDirectory(rutaNITLocal)
                                End If
                                If Not Directory.Exists(rutaIdentLocal) Then
                                    Directory.CreateDirectory(rutaIdentLocal)
                                End If
                            Catch exDir As Exception
                                errores.Add($"Error creando carpeta para {nombreEmpresa}/{numeroIdent}: {exDir.Message}")
                                Continue While
                            End Try

                            Dim nombreArchivoPdf As String = $"{numRadicacion}.pdf"
                            Dim fileClientDirecto = dirClient.GetFileClient(nombreArchivoPdf)

                            If fileClientDirecto.Exists().Value Then
                                Try
                                    Using tmp As New MemoryStream()
                                        Dim download = fileClientDirecto.Download()
                                        Using stream As Stream = download.Value.Content
                                            stream.CopyTo(tmp)
                                        End Using
                                        tmp.Position = 0
                                        Dim pdfBytes As Byte() = tmp.ToArray()
                                        Try
                                            pdfBytes = DesbloquearPdfParaFusion(pdfBytes, numeroIdent, nombreArchivoPdf)
                                            Dim rutaPDF As String = Path.Combine(rutaIdentLocal, nombreArchivoPdf)
                                            File.WriteAllBytes(rutaPDF, pdfBytes)
                                            totalProcesados += 1
                                        Catch ex As Exception
                                            errores.Add($"Error procesando {nombreArchivoPdf}: {ex.Message}")
                                        End Try
                                    End Using
                                Catch ex As Exception
                                    errores.Add($"Error descargando {nombreArchivoPdf}: {ex.Message}")
                                End Try
                            Else
                                For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                                    If Not item.IsDirectory AndAlso
                                   item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                                        Try
                                            Using tmp As New MemoryStream()
                                                Dim download = dirClient.GetFileClient(item.Name).Download()
                                                Using stream As Stream = download.Value.Content
                                                    stream.CopyTo(tmp)
                                                End Using
                                                tmp.Position = 0
                                                Dim pdfBytes As Byte() = tmp.ToArray()
                                                Try
                                                    pdfBytes = DesbloquearPdfParaFusion(pdfBytes, numeroIdent, item.Name)
                                                    Dim rutaPDF As String = Path.Combine(rutaIdentLocal, item.Name)
                                                    File.WriteAllBytes(rutaPDF, pdfBytes)
                                                    totalProcesados += 1
                                                Catch ex As Exception
                                                    errores.Add($"Error procesando {item.Name}: {ex.Message}")
                                                End Try
                                            End Using
                                        Catch ex As Exception
                                            errores.Add($"Error descargando {item.Name}: {ex.Message}")
                                        End Try
                                    End If
                                Next
                            End If
                        End While
                    End Using
                End Using
            End Using

            ' ── Procesar carpeta PENDIENTES ──
            Dim remoteDirPendientes As String = $"PROCESOS_RADICACION/PENDIENTES/{fechaCarpeta}"
            Dim dirPendientes As ShareDirectoryClient = shareDescarga.GetDirectoryClient(remoteDirPendientes)
            If dirPendientes.Exists().Value Then
                LogInfo($"Procesando carpeta PENDIENTES: {remoteDirPendientes}")
                Dim rutaPendientesLocal As String = Path.Combine(rutaBaseLocal, "PENDIENTES")
                If Not Directory.Exists(rutaPendientesLocal) Then
                    Directory.CreateDirectory(rutaPendientesLocal)
                End If
                For Each item As ShareFileItem In dirPendientes.GetFilesAndDirectories()
                    If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                        ProcesarArchivoPendiente(dirPendientes, item.Name, rutaPendientesLocal, "", errores, totalProcesados)
                    ElseIf item.IsDirectory Then
                        Dim subDirName As String = item.Name
                        Dim subDirClient = dirPendientes.GetSubdirectoryClient(subDirName)
                        Dim rutaSubDirLocal As String = Path.Combine(rutaPendientesLocal, subDirName)
                        If Not Directory.Exists(rutaSubDirLocal) Then
                            Directory.CreateDirectory(rutaSubDirLocal)
                        End If
                        For Each pdfItem As ShareFileItem In subDirClient.GetFilesAndDirectories()
                            If Not pdfItem.IsDirectory AndAlso
                           pdfItem.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                                ProcesarArchivoPendiente(subDirClient, pdfItem.Name, rutaSubDirLocal, subDirName, errores, totalProcesados)
                            End If
                        Next
                    End If
                Next
            End If

            If totalProcesados = 0 Then
                Dim msgError As String = "No se pudo procesar ningún PDF. Verifica los datos y la conexión a Azure."
                If errores.Count > 0 Then
                    msgError &= "<br/>" & String.Join("<br/>", errores)
                    RegistrarLog(String.Join(vbCrLf, errores), "ERROR", Session("usuario"), "DescargarPdfs", "")
                End If
                reportarError(msgError)
                Return
            End If

            Dim zipPath As String = rutaBaseLocal & ".zip"
            If File.Exists(zipPath) Then File.Delete(zipPath)
            ZipFile.CreateFromDirectory(rutaBaseLocal, zipPath)
            If Not File.Exists(zipPath) OrElse New FileInfo(zipPath).Length = 0 Then
                reportarError("Error: El archivo ZIP está vacío o no se creó correctamente.")
                Return
            End If

            Response.Clear()
            Response.ContentType = "application/zip"
            Response.AddHeader("Content-Disposition", $"attachment; filename={fechaCarpeta}.zip")
            Response.WriteFile(zipPath)
            Response.Flush()
            Response.End()

            Try
                Directory.Delete(rutaBaseLocal, True)
                File.Delete(zipPath)
            Catch
            End Try

            If errores.Count > 0 Then
                RegistrarLog($"Procesados: {totalProcesados}. Errores: {String.Join("; ", errores)}",
                "WARNING", Session("usuario"), "DescargarPdfs", "")
            End If

        Catch ex As Exception
            reportarError($"Error general: {ex.Message}")
            RegistrarLog(ex.ToString(), "ERROR", Session("usuario"), "DescargarPdfs", "")
        End Try
    End Sub
    Private Sub ProcesarArchivoPendiente(dirClient As ShareDirectoryClient,
                                     nombreArchivo As String,
                                     rutaLocal As String,
                                     cedula As String,
                                     ByRef errores As List(Of String),
                                     ByRef totalProcesados As Integer)
        Try
            Dim fileClient = dirClient.GetFileClient(nombreArchivo)
            Using tmp As New MemoryStream()
                Dim download = fileClient.Download()
                Using stream As Stream = download.Value.Content
                    stream.CopyTo(tmp)
                End Using
                tmp.Position = 0
                Dim pdfBytes As Byte() = tmp.ToArray()
                If Not String.IsNullOrEmpty(cedula) Then
                    Try
                        pdfBytes = DesbloquearPdfParaFusion(pdfBytes, cedula, nombreArchivo)
                    Catch ex As Exception
                        LogWarning($"No se pudo desbloquear PDF en PENDIENTES: {nombreArchivo} con cédula {cedula}")
                    End Try
                End If
                Dim rutaCompleta As String = Path.Combine(rutaLocal, nombreArchivo)
                File.WriteAllBytes(rutaCompleta, pdfBytes)
                totalProcesados += 1
                LogInfo($"PDF de PENDIENTES guardado: {rutaCompleta}")
            End Using
        Catch ex As Exception
            errores.Add($"Error descargando de PENDIENTES {nombreArchivo}: {ex.Message}")
            RegistrarLog($"Error en PENDIENTES {nombreArchivo}: {ex.Message}", "ERROR", Session("usuario"), "DescargarPdfs", "")
        End Try
    End Sub
    Protected Sub btnActualizar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles imgbttActualizar_Click.Click
        Try
            Dim fechaIniSelec As Date
            Dim fechaFinSelec As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
                reportarAdvertencia("Debe ingresar una fecha Desde válida.")
                Exit Sub
            End If
            If Not Date.TryParse(txtFecHasta.Text, fechaFinSelec) Then
                fechaFinSelec = fechaIniSelec
            End If

            ' 1) Tomar TODOS los registros actualmente cargados en el grid (no solo el marcado)
            Dim registrosAValidar As New List(Of Dictionary(Of String, String))()
            For Each row As GridViewRow In GridView1.Rows
                If row.RowType = DataControlRowType.DataRow Then
                    Dim reg As New Dictionary(Of String, String)()
                    reg("NO_RADICACION") = GridView1.DataKeys(row.RowIndex).Values("NO_RADICACION").ToString().Trim()
                    reg("NUMERO_IDENTIFICACION") = GridView1.DataKeys(row.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                    reg("NIT") = GridView1.DataKeys(row.RowIndex).Values("NIT").ToString().Trim()
                    registrosAValidar.Add(reg)
                End If
            Next

            If registrosAValidar.Count = 0 Then
                reportarAdvertencia("No hay registros en la grilla para revisar.")
                Exit Sub
            End If

            ' 2) Capturar el estado ANTES, para poder comparar y armar el resumen
            Dim estadosAntes As New Dictionary(Of String, String)()
            For Each row As GridViewRow In GridView1.Rows
                If row.RowType = DataControlRowType.DataRow Then
                    Dim noRad = GridView1.DataKeys(row.RowIndex).Values("NO_RADICACION").ToString().Trim()
                    Dim estadoActual = GridView1.DataKeys(row.RowIndex).Values("ESTADO_CARGA").ToString().Trim()
                    If Not estadosAntes.ContainsKey(noRad) Then estadosAntes(noRad) = estadoActual
                End If
            Next

            ' 3) Revalidar TODO en un solo lote (empleado, diagnóstico, duplicada, posible existe, tramite, días)
            Using conn As New SqlConnection(databaseO)
                conn.Open()
                ActualizarEstadosCarga(registrosAValidar, conn, fechaIniSelec, fechaFinSelec)
            End Using

            ' 4) Volver a cargar el grid para leer los estados resultantes
            CargarGridFormularios(fechaIniSelec, fechaFinSelec)
            MostrarBotones()

            ' 5) Construir resumen de cambios
            Dim dtGrid As DataTable = TryCast(Session("DatosGrid"), DataTable)
            Dim resumenPorEstado As New Dictionary(Of String, Integer)()
            Dim cambiaron As Integer = 0

            If dtGrid IsNot Nothing Then
                For Each fila As DataRow In dtGrid.Rows
                    Dim noRad = fila("NO_RADICACION").ToString().Trim()
                    Dim estadoNuevo = fila("ESTADO_CARGA").ToString().Trim()

                    If Not resumenPorEstado.ContainsKey(estadoNuevo) Then resumenPorEstado(estadoNuevo) = 0
                    resumenPorEstado(estadoNuevo) += 1

                    Dim estadoPrevio As String = Nothing
                    If estadosAntes.TryGetValue(noRad, estadoPrevio) AndAlso estadoPrevio <> estadoNuevo Then
                        cambiaron += 1
                    End If
                Next
            End If

            Dim msg As New System.Text.StringBuilder()
            msg.AppendLine($"Revisión completada sobre {registrosAValidar.Count} registro(s). {cambiaron} cambiaron de estado.")
            For Each kv In resumenPorEstado
                msg.AppendLine($" - {kv.Key}: {kv.Value}")
            Next

            reportarExito(msg.ToString())
            RegistrarLog($"Revalidación masiva ejecutada. Total: {registrosAValidar.Count}, cambiaron: {cambiaron}. Resumen: " &
                     String.Join(", ", resumenPorEstado.Select(Function(kv) $"{kv.Key}={kv.Value}")),
                     "INFO", Session("usuario").ToString(), "ActualizarEstadoMasivo", "")

        Catch ex As Exception
            reportarError("Error al actualizar estados: " & ex.Message)
            RegistrarLog($"Error en btnActualizar_Click: {ex.Message} | StackTrace: {ex.StackTrace}",
                 "ERROR", Session("usuario").ToString(), "ActualizarEstado", "")
        End Try
    End Sub
    Private Sub ActualizarEstadoCarga(noRadicacion As String, cedula As String, nit As String, conn As SqlConnection, fechaRecepcion As Date)
        Dim lista As New List(Of Dictionary(Of String, String))()
        Dim reg As New Dictionary(Of String, String)()
        reg("NO_RADICACION") = noRadicacion
        reg("NUMERO_IDENTIFICACION") = cedula
        reg("NIT") = nit
        lista.Add(reg)
        ActualizarEstadosCarga(lista, conn, fechaRecepcion, fechaRecepcion)
    End Sub
    Private Sub MostrarBotones()
        btnCargar.Visible = True
        btnDescargarExcel.Visible = True
        btnAzure.Visible = True
        btnDescargarPdfs.Visible = True
        imgbttActualizar_Click.Visible = True
        btnEliminar.Visible = True
    End Sub
    Protected Async Sub btnEliminar_Click(sender As Object, e As EventArgs) Handles btnEliminar.Click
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
                CargarGridFormularios(fechaIniSelec, fechaFinSelec)
                Await VerificarYEnviarResumenSiFinalizado(fechaIniSelec, fechaFinSelec)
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
    Protected Sub GridView1_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs) Handles GridView1.PageIndexChanging
        GridView1.PageIndex = e.NewPageIndex
        If Not String.IsNullOrEmpty(txtFecDesde.Text) AndAlso Not String.IsNullOrEmpty(txtFecHasta.Text) Then
            CargarGridFormularios(CDate(txtFecDesde.Text), CDate(txtFecHasta.Text))
        End If
    End Sub
    Protected Sub GridView1_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles GridView1.RowCommand
        If e.CommandName = "UnirPDF" Then
            Dim args As String() = e.CommandArgument.ToString().Split("|")
            Dim noRadicacion As String = args(0).Trim()
            Dim numIdent As String = If(args.Length > 1, args(1).Trim(), "")
            Dim rowIndex As Integer = CType(CType(e.CommandSource, ImageButton).NamingContainer, GridViewRow).RowIndex
            Dim nit As String = GridView1.DataKeys(rowIndex).Values("NIT").ToString()
            UnirYDescargarPdfs(numIdent, noRadicacion, nit)
        ElseIf e.CommandName = "CartaAlcance" Then
            Dim args As String() = e.CommandArgument.ToString().Split("|"c)
            AbrirModalCarta(args(0), args(1))
        ElseIf e.CommandName = "EditarRegistro" Then
            Dim args As String() = e.CommandArgument.ToString().Split("|")
            Dim noRadicacion As String = args(0).Trim()
            Dim numIdent As String = If(args.Length > 1, args(1).Trim(), "")

            hfNoRadicacion.Value = noRadicacion
            hfNumeroIdent.Value = numIdent
            sql = $"SELECT TOP 1 * FROM RADICACIONES_RESULTADO_CARGA 
                WHERE NO_RADICACION = '{noRadicacion}' 
                AND NUMERO_IDENTIFICACION = '{numIdent}'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = ds.Tables(0).Rows(0)
                txtNO_RADICACION.Text = row("NO_RADICACION").ToString()
                hfID.Value = row("ID").ToString()

                txtIDENTIFICACION.Text = row("NUMERO_IDENTIFICACION").ToString()
                txtModalNIT.Text = row("NIT").ToString()
                txtModalOBSERV.Text = row("OBSERV").ToString()
                txtModalDiagnostico.Text = row("DIAGNOSTICO").ToString()
                txtModalDias.Text = row("DIAS_INCAPACIDAD").ToString()
                Dim FECCAUfecIni As Date
                If Date.TryParse(row("FECCAU").ToString(), FECCAUfecIni) Then
                    txtFECCAU.Text = FECCAUfecIni.ToString("yyyy-MM-dd")
                End If
                Dim fecIni As Date
                If Date.TryParse(row("FECHA_INICIO_INCAPACIDAD").ToString(), fecIni) Then
                    txtModalFechaIni.Text = fecIni.ToString("yyyy-MM-dd")
                End If
                Dim fecFin As Date
                If Date.TryParse(row("FECHA_FIN_INCAPACIDAD").ToString(), fecFin) Then
                    txtModalFechaFin.Text = fecFin.ToString("yyyy-MM-dd")
                End If
                Dim fecRec As Date
                If Date.TryParse(row("FECHA_RECEPCION").ToString(), fecRec) Then
                    txtFECHA_RECEPCION.Text = fecRec.ToString("yyyy-MM-dd")
                End If
                txtORIGEN_ENFERMEDAD.Text = row("ORIGEN_ENFERMEDAD").ToString()
                txtTIPO_CONTINGENCIA.Text = row("TIPO_CONTINGENCIA").ToString()
                txtTIPO_ATENCION.Text = row("TIPO_ATENCION").ToString()
                txtTRAMITE.Text = row("TRAMITE").ToString()
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal",
                "document.getElementById('modalEditar').classList.add('show');", True)
            End If
        End If
    End Sub
    Protected Sub AbrirModalCarta(noRadicacion As String, numeroIdent As String)
        Try
            hfCartaNoRad.Value = noRadicacion
            hfCartaNumIdent.Value = numeroIdent

            ' Documentos anexos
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

            ' Correos de notificación
            Dim dtCorreos As New DataTable()
            Dim sqlCorreos As String = "SELECT email FROM usuarios WHERE idperfil <> '7' AND email IS NOT NULL AND email <> '' ORDER BY email"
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
    Private _correoRemitenteFundacion As String = ""

    Private Function ObtenerRemitenteFundacion() As String
        Try
            Dim sql As String = "SELECT TOP 1 CORREO FROM ConfiguracionCorreo WHERE METODO = 'FUNDACION'"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                Return ds.Tables(0).Rows(0)("CORREO").ToString().Trim()
            End If
        Catch ex As Exception
            RegistrarLog($"Error obteniendo remitente Fundación: {ex.Message}", "ERROR", Session("usuario"), "ObtenerRemitenteFundacion", "")
        End Try
        Return ""
    End Function

    Private Async Function EnviarCorreoConAdjunto(destinatarios As String,
                                              asunto As String,
                                              archivoBytes As Byte(),
                                              nombreArchivo As String) As Task
        Try
            Dim cfg = Await ObtenerConfiguracionFundacion()
            Dim graphClient As GraphServiceClient = cfg.GraphClient
            Dim remitente As String = cfg.Correo

            If String.IsNullOrWhiteSpace(remitente) Then
                Throw New Exception("No se pudo determinar el correo remitente para Fundación.")
            End If

            ' Destinatarios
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

            ' Mensaje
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

            ' Adjunto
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

            Await graphClient.Users(remitente).SendMail.PostAsync(saveRequest)

            RegistrarLog($"Correo enviado a: {destinatarios} | Remitente: {remitente}",
                     "INFO", Session("usuario").ToString(), "EnviarCorreoConAdjunto", "")
        Catch ex As Exception
            RegistrarLog($"Error en EnviarCorreoConAdjunto: {ex.Message} | StackTrace: {ex.StackTrace}",
                     "ERROR", Session("usuario").ToString(), "EnviarCorreoConAdjunto", "")
            Throw
        End Try
    End Function

    Protected Async Sub btnGenerarCarta_Click(sender As Object, e As EventArgs) Handles btnGenerarCarta.Click
        Try
            ' ================== VALIDACIONES INICIALES ==================
            Dim noRadicacion As String = hfCartaNoRad.Value.Trim()
            Dim numeroIdent As String = hfCartaNumIdent.Value.Trim()

            If String.IsNullOrEmpty(noRadicacion) OrElse String.IsNullOrEmpty(numeroIdent) Then
                reportarAdvertencia("No se recibió la radicación o la identificación.")
                Return
            End If

            ' ================== DOCUMENTOS SELECCIONADOS ==================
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

            ' ================== CORREOS SELECCIONADOS ==================
            Dim correosSeleccionados As New List(Of String)
            For Each item As System.Web.UI.WebControls.ListItem In lstCorreosNotificacion.Items
                If item.Selected AndAlso Not String.IsNullOrWhiteSpace(item.Value) Then
                    correosSeleccionados.Add(item.Value.Trim())
                End If
            Next

            ' ================== VARIABLES ==================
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

                ' 1) Datos de la radicación desde RADICACIONES_RESULTADO_CARGA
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

                ' 2) Nombre del trabajador y correo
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

                correoColaborador = "incapacidades.fs@foreroconsultores.com, incapacidades@fgs.co"

                ' 2.c) Número y fecha de radicación desde RADICACIONES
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
                                numRadicacionEps = rdr("TXTNUMINCEPS").ToString().Trim()
                                If numRadicacionEps.Contains("_") Then

                                    Dim partes As String() = numRadicacionEps.Split("_"c) _
                                                             .Where(Function(p) Not String.IsNullOrWhiteSpace(p)) _
                                                             .ToArray()
                                    If partes.Length > 0 Then
                                        numRadicacionEps = partes(0).Trim()
                                    Else
                                        numRadicacionEps = ""
                                    End If
                                End If
                            End If
                            If Not IsDBNull(rdr("FECINCEPS")) Then fechaRadicacionEps = Convert.ToDateTime(rdr("FECINCEPS"))
                            If Not IsDBNull(rdr("TIPO_CONTINGENCIA")) Then tipoContingencia = Convert.ToInt32(rdr("TIPO_CONTINGENCIA"))
                        End If
                    End Using
                End Using

                ' 3) CODEPS vigente para la fecha de la incapacidad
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

                ' 4) Nombre de la EPS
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

                ' 5) Nombre de la EMPRESA (desde EMPRESAS por NIT)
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

            ' ================== TEXTOS SEGÚN TIPO CONTINGENCIA ==================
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

            ' ================== NÚMERO Y FECHA DE RADICACIÓN A MOSTRAR ==================
            Dim numeroRadicacionMostrar As String = If(Not String.IsNullOrWhiteSpace(numRadicacionEps),
                                               numRadicacionEps, noRadicacion)
            Dim fechaEfectuada As DateTime = If(fechaRadicacionEps <> DateTime.MinValue, fechaRadicacionEps, fechaRecepcion)

            ' ================== DESCARGAR FIRMA DESDE AZURE ==================
            Dim firmaBytes As Byte() = Nothing
            Try
                Dim shareFirma As New ShareClient(connectionStringAzure, shareName)
                Dim dirFirma As ShareDirectoryClient = shareFirma.GetDirectoryClient("FIRMAS/FUNDACION")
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
                    RegistrarLog("No existe la carpeta FIRMAS/MARCE en el File Share", "WARNING",
                         Session("usuario"), "CartaAlcance", noRadicacion)
                End If
            Catch ex As Exception
                RegistrarLog("Error descargando firma: " & ex.Message, "WARNING", Session("usuario"), "CartaAlcance", noRadicacion)
            End Try

            ' ================== GENERAR PDF DE LA CARTA ==================
            Dim pdfBytes As Byte()

            Using ms As New MemoryStream()
                Dim writer As New PdfWriter(ms)
                writer.SetCloseStream(False)

                Using pdfDoc As New PdfDocument(writer)
                    Using document As New Document(pdfDoc)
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

                        ' ---- Tabla ----
                        Dim anchosColumnas As Single() = New Single() {2.0F, 2.0F, 1.0F, 2.5F, 2.5F}
                        Dim tabla As New iText.Layout.Element.Table(UnitValue.CreatePercentArray(anchosColumnas))
                        tabla.SetWidth(UnitValue.CreatePercentValue(100))

                        Dim headers As String() = {"Fecha Inicio", "Fecha Fin", "Días", "Número Radicación", "Fecha Radicación"}
                        For Each h In headers
                            Dim cellH As New Cell()
                            cellH.Add(New Paragraph(h).SetFont(fontBold).SetFontSize(9))
                            cellH.SetBackgroundColor(iText.Kernel.Colors.ColorConstants.LIGHT_GRAY)
                            cellH.SetTextAlignment(TextAlignment.CENTER)
                            tabla.AddHeaderCell(cellH)
                        Next

                        Dim valoresFila As String() = {
                    fechaIni.ToString("dd/MM/yyyy"),
                    fechaFin.ToString("dd/MM/yyyy"),
                    dias.ToString(),
                    numeroRadicacionMostrar,
                    fechaEfectuada.ToString("dd/MM/yyyy")
                }
                        For Each v In valoresFila
                            Dim cellV As New Cell()
                            cellV.Add(New Paragraph(v).SetFont(fontNormal).SetFontSize(9))
                            cellV.SetTextAlignment(TextAlignment.CENTER)
                            tabla.AddCell(cellV)
                        Next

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

                        ' ---- Firma PNG ----
                        Dim firmaInsertada As Boolean = False
                        If firmaBytes IsNot Nothing AndAlso firmaBytes.Length > 0 Then
                            Try
                                Dim firmaImage As New iText.Layout.Element.Image(
                            iText.IO.Image.ImageDataFactory.Create(firmaBytes))
                                firmaImage.SetWidth(100)
                                firmaImage.SetMarginTop(5)
                                document.Add(firmaImage)
                                firmaInsertada = True
                            Catch ex As Exception
                                RegistrarLog("Error insertando firma en PDF: " & ex.Message, "WARNING",
                                     Session("usuario"), "CartaAlcance", noRadicacion)
                            End Try
                        End If

                        If Not firmaInsertada Then
                            document.Add(New Paragraph(" ").SetFontSize(4))
                            document.Add(New Paragraph(" ").SetFontSize(4))
                        End If

                        document.Add(New Paragraph("INCAPACIDADES").SetFont(fontBold).SetFontSize(10))
                    End Using ' cierra Document (y el PdfDocument)
                End Using

                pdfBytes = ms.ToArray()
            End Using

            ' ================== UNIR CARTA + PDF SOPORTE DE AZURE ==================
            Dim pdfSoporte As Byte() = ObtenerPdfSoporteAzure(nit, numeroIdent, noRadicacion)
            If pdfSoporte IsNot Nothing AndAlso pdfSoporte.Length > 0 Then
                Try
                    pdfBytes = FusionarPdfs(pdfBytes, pdfSoporte)   ' carta primero, soporte después
                    RegistrarLog("Carta unida con PDF soporte de Azure", "INFO",
                         Session("usuario"), "CartaAlcance", noRadicacion)
                Catch ex As Exception
                    RegistrarLog("Error fusionando carta con soporte: " & ex.Message, "ERROR",
                         Session("usuario"), "CartaAlcance", noRadicacion)
                    ' Se continúa solo con la carta
                End Try
            Else
                RegistrarLog("No se encontró PDF soporte en Azure para unir a la carta.", "WARNING",
                     Session("usuario"), "CartaAlcance", noRadicacion)
            End If

            ' ================== ENVIAR CORREO CON ADJUNTO ==================
            If correosSeleccionados.Count > 0 Then
                Try
                    Await EnviarCorreoConAdjunto(
                String.Join(";", correosSeleccionados),
                tituloAsunto & " - " & numeroRadicacionMostrar,
                pdfBytes,
                $"Carta_Alcance_{noRadicacion}.pdf")

                    RegistrarLog($"Carta enviada a: {String.Join(", ", correosSeleccionados)}",
                         "INFO", Session("usuario"), "CartaAlcance", noRadicacion)
                Catch ex As Exception
                    RegistrarLog("Error enviando correo de carta: " & ex.Message & " | " & ex.StackTrace,
                         "ERROR", Session("usuario"), "CartaAlcance", noRadicacion)
                    ' No detenemos el flujo; igual se descarga el PDF
                End Try
            Else
                RegistrarLog("No se seleccionaron correos para notificar la carta.",
                     "INFO", Session("usuario"), "CartaAlcance", noRadicacion)
            End If

            ' ================== DESCARGAR PDF ==================
            Response.Clear()
            Response.ContentType = "application/pdf"
            Response.AddHeader("Content-Disposition", $"attachment; filename=Carta_Alcance_{noRadicacion}.pdf")
            Response.BinaryWrite(pdfBytes)
            Response.Flush()
            Response.SuppressContent = True
            HttpContext.Current.ApplicationInstance.CompleteRequest()

        Catch ex As Exception
            reportarError("Error generando carta: " & ex.Message)
            RegistrarLog("Error generando carta: " & ex.Message & " | " & ex.StackTrace,
                 "ERROR", Session("usuario"), "CartaAlcance", "")
        End Try
    End Sub

    Private Function ObtenerPdfSoporteAzure(nit As String, numeroIdent As String, noRadicacion As String) As Byte()
        Try
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim nombrePdf As String = $"{noRadicacion}.pdf"

            Dim carpetas As String() = {
            $"{nit}/{numeroIdent}"
        }

            For Each carpeta In carpetas
                Dim dir As ShareDirectoryClient = share.GetDirectoryClient(carpeta)
                If Not dir.Exists().Value Then Continue For

                Dim nombreEncontrado As String = Nothing

                If dir.GetFileClient(nombrePdf).Exists().Value Then
                    nombreEncontrado = nombrePdf
                Else
                    ' Respaldo: primer PDF de la carpeta
                    For Each item As ShareFileItem In dir.GetFilesAndDirectories()
                        If Not item.IsDirectory AndAlso
                       item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                            nombreEncontrado = item.Name
                            Exit For
                        End If
                    Next
                End If

                If nombreEncontrado Is Nothing Then Continue For

                Using tmp As New MemoryStream()
                    Using stream As Stream = dir.GetFileClient(nombreEncontrado).Download().Value.Content
                        stream.CopyTo(tmp)
                    End Using
                    Dim bytes As Byte() = tmp.ToArray()

                    If VerificarPdfContra(bytes) Then
                        Try
                            bytes = DesbloquearPdfParaFusion(bytes, numeroIdent, nombreEncontrado)
                        Catch ex As Exception
                            LogWarning($"No se pudo desbloquear {nombreEncontrado}: {ex.Message}")
                            Return Nothing
                        End Try
                    End If
                    Return bytes
                End Using
            Next
        Catch ex As Exception
            RegistrarLog($"Error obteniendo PDF soporte de Azure: {ex.Message}", "WARNING",
                     Session("usuario"), "CartaAlcance", noRadicacion)
        End Try
        Return Nothing
    End Function
    Private Sub UnirYDescargarPdfs(numeroIdent As String, numRadicacion As String, nit As String)
        numeroIdent = numeroIdent.Trim()
        numRadicacion = numRadicacion.Trim()
        nit = nit.Trim()
        Dim fechaIniSelec As Date
        If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
            lblMensaje.Text = "Fecha inválida. Verifique el campo Fecha Desde."
            lblMensaje.ForeColor = System.Drawing.Color.Red
            Exit Sub
        End If
        Dim remoteDir As String = $"PROCESOS_RADICACION/{nit}/{numeroIdent}"
        Dim share As New ShareClient(connectionStringAzure, shareName)
        Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)
        If Not dirClient.Exists().Value Then
            lblMensaje.Text = $"No existe la carpeta: {remoteDir}"
            lblMensaje.ForeColor = System.Drawing.Color.Red
            Exit Sub
        End If
        Dim nombreArchivoPdf As String = $"{numRadicacion}.pdf"
        Dim fileClient = dirClient.GetFileClient(nombreArchivoPdf)
        If Not fileClient.Exists().Value Then
            Dim primerPdf As String = Nothing
            For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                If Not item.IsDirectory AndAlso
               item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                    primerPdf = item.Name
                    Exit For
                End If
            Next
            If primerPdf Is Nothing Then
                lblMensaje.Text = $"No se encontró ningún PDF en: {remoteDir}"
                lblMensaje.ForeColor = System.Drawing.Color.Red
                Exit Sub
            End If
            fileClient = dirClient.GetFileClient(primerPdf)
            nombreArchivoPdf = primerPdf
        End If
        Try
            Using tmpStream As New MemoryStream()
                Dim download = fileClient.Download()
                Using stream As Stream = download.Value.Content
                    stream.CopyTo(tmpStream)
                End Using
                tmpStream.Position = 0
                Dim pdfBytes As Byte() = tmpStream.ToArray()
                Dim tieneContrasena As Boolean = VerificarPdfContra(pdfBytes)
                If tieneContrasena Then
                    Try
                        pdfBytes = DesbloquearPdfParaFusion(pdfBytes, numeroIdent, nombreArchivoPdf)
                    Catch ex As Exception
                        LogWarning($"No se pudo desbloquear {nombreArchivoPdf}, se copiará con contraseña: {ex.Message}")
                    End Try
                End If
                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", $"attachment; filename={nombreArchivoPdf}")
                Response.BinaryWrite(pdfBytes)
                Response.Flush()
                Response.End()
            End Using
        Catch ex As Exception
            lblMensaje.Text = $"Error descargando PDF: {ex.Message}"
            lblMensaje.ForeColor = System.Drawing.Color.Red
            RegistrarLog(ex.Message, "ERROR", Session("usuario"), "DescargarPDF", numRadicacion)
        End Try
    End Sub

    Private Function DesbloquearPdfParaFusion(pdfBytes As Byte(), password As String, nombreArchivo As String) As Byte()

        Try
            Using msTest As New MemoryStream(pdfBytes)
                Dim testReader As New iText.Kernel.Pdf.PdfReader(msTest)
                Using testDoc As New iText.Kernel.Pdf.PdfDocument(testReader)
                    If Not testDoc.GetReader().IsEncrypted() Then
                        RegistrarLog($"PDF {nombreArchivo} no está encriptado. Se devuelve sin cambios.",
                             "INFO", Session("usuario"), "DesbloquearPDF", nombreArchivo)
                        Return pdfBytes
                    End If
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"No se pudo verificar encriptación de {nombreArchivo}: {ex.Message}. Se intentará desbloquear.",
                 "WARNING", Session("usuario"), "DesbloquearPDF", nombreArchivo)
        End Try

        Try
            Using msInput As New MemoryStream(pdfBytes)
                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                readerProps.SetPassword(System.Text.Encoding.UTF8.GetBytes(password))
                Using pdfReader As New iText.Kernel.Pdf.PdfReader(msInput, readerProps)
                    Using msOutput As New MemoryStream()
                        Using pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                            pdfWriter.SetCloseStream(False)
                            Using pdfDocSalida As New iText.Kernel.Pdf.PdfDocument(pdfWriter)
                                Dim merger As New iText.Kernel.Utils.PdfMerger(pdfDocSalida)
                                Using pdfDocEntrada As New iText.Kernel.Pdf.PdfDocument(pdfReader)
                                    Dim numPaginas As Integer = pdfDocEntrada.GetNumberOfPages()
                                    merger.Merge(pdfDocEntrada, 1, numPaginas)
                                    RegistrarLog($"Método 1 OK para {nombreArchivo}: {numPaginas} páginas copiadas.",
                                         "INFO", Session("usuario"), "DesbloquearPDF", nombreArchivo)
                                End Using
                            End Using
                        End Using
                        Return msOutput.ToArray()
                    End Using
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Método 1 (iText+PdfMerger) falló para {nombreArchivo}: {ex.Message}",
                 "WARNING", Session("usuario"), "DesbloquearPDF", password)
        End Try


        Try
            Using msInput As New MemoryStream(pdfBytes)
                Dim inputDoc = PdfSharp.Pdf.IO.PdfReader.Open(msInput,
                                                          password,
                                                          PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                Using msOutput As New MemoryStream()
                    Dim outputDoc As New PdfSharp.Pdf.PdfDocument()
                    For i = 0 To inputDoc.PageCount - 1
                        outputDoc.AddPage(inputDoc.Pages(i))
                    Next
                    outputDoc.Save(msOutput, False)
                    RegistrarLog($"Método 2 (PdfSharp) OK para {nombreArchivo}: {inputDoc.PageCount} páginas copiadas.",
                         "INFO", Session("usuario"), "DesbloquearPDF", nombreArchivo)
                    Return msOutput.ToArray()
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Método 2 (PdfSharp) falló para {nombreArchivo}: {ex.Message}",
                 "WARNING", Session("usuario"), "DesbloquearPDF", password)
        End Try


        Try
            Using msInput As New MemoryStream(pdfBytes)
                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                readerProps.SetPassword(System.Text.Encoding.UTF8.GetBytes(password))
                Using pdfReader As New iText.Kernel.Pdf.PdfReader(msInput, readerProps)
                    Using pdfDocEntrada As New iText.Kernel.Pdf.PdfDocument(pdfReader)
                        Using msOutput As New MemoryStream()
                            Using pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                                pdfWriter.SetCloseStream(False)
                                Using pdfDocSalida As New iText.Kernel.Pdf.PdfDocument(pdfWriter)
                                    Dim numPaginas As Integer = pdfDocEntrada.GetNumberOfPages()
                                    pdfDocEntrada.CopyPagesTo(1, numPaginas, pdfDocSalida)
                                    RegistrarLog($"Método 3 (CopyPagesTo) OK para {nombreArchivo}: {numPaginas} páginas copiadas.",
                                         "INFO", Session("usuario"), "DesbloquearPDF", nombreArchivo)
                                End Using
                            End Using
                            Return msOutput.ToArray()
                        End Using
                    End Using
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Método 3 (CopyPagesTo) falló para {nombreArchivo}: {ex.Message}",
                 "WARNING", Session("usuario"), "DesbloquearPDF", password)
        End Try


        Try
            Using msInput As New MemoryStream(pdfBytes)
                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                readerProps.SetPassword(System.Text.Encoding.UTF8.GetBytes(""))
                Using pdfReader As New iText.Kernel.Pdf.PdfReader(msInput, readerProps)
                    Using msOutput As New MemoryStream()
                        Using pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                            pdfWriter.SetCloseStream(False)
                            Using pdfDocSalida As New iText.Kernel.Pdf.PdfDocument(pdfWriter)
                                Dim merger As New iText.Kernel.Utils.PdfMerger(pdfDocSalida)
                                Using pdfDocEntrada As New iText.Kernel.Pdf.PdfDocument(pdfReader)
                                    Dim numPaginas As Integer = pdfDocEntrada.GetNumberOfPages()
                                    merger.Merge(pdfDocEntrada, 1, numPaginas)
                                    RegistrarLog($"Método 4 OK para {nombreArchivo}: {numPaginas} páginas copiadas.",
                                         "INFO", Session("usuario"), "DesbloquearPDF", nombreArchivo)
                                End Using
                            End Using
                        End Using
                        Return msOutput.ToArray()
                    End Using
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Método 4 falló para {nombreArchivo}: {ex.Message}",
                 "WARNING", Session("usuario"), "DesbloquearPDF", password)
        End Try


        Throw New Exception($"No se pudo desbloquear {nombreArchivo} con ningún método disponible (contraseña: {password})")
    End Function

    Protected Sub btnActualizarModal_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim noRad As String = hfNoRadicacion.Value
            Dim numIdent As String = hfNumeroIdent.Value
            Dim ID As String = hfID.Value
            Dim nit As String = txtModalNIT.Text.Trim()
            Dim noRadNuevo As String = txtNO_RADICACION.Text.Trim()

            If String.IsNullOrEmpty(ID) Then
                MostrarError("No se encontró el registro a actualizar.")
                Return
            End If

            sql = $"UPDATE RADICACIONES_RESULTADO_CARGA SET " &
                     $"NO_RADICACION = '{noRadNuevo}', " &
                      $"FECHA_INICIO_INCAPACIDAD = '{txtModalFechaIni.Text}', " &
                      $"FECHA_FIN_INCAPACIDAD = '{txtModalFechaFin.Text}', " &
                      $"DIAS_INCAPACIDAD = '{txtModalDias.Text}', " &
                      $"DIAGNOSTICO = '{txtModalDiagnostico.Text}', " &
                      $"OBSERV = '{txtModalOBSERV.Text}' " &
                      $"WHERE ID = '{ID}' AND NUMERO_IDENTIFICACION = '{numIdent}'"
            cls.Ejecutar(sql)

            If noRad <> noRadNuevo Then
                RenombrarPdfEnAzure(nit, numIdent, noRad, noRadNuevo)
            End If

            MostrarExito("Registro actualizado correctamente.")

            Dim fechaIniSelec As Date
            Dim fechaFinSelec As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
                MostrarAdvertencia("Debe ingresar una fecha válida para consultar.")
                Return
            End If
            If Not Date.TryParse(txtFecHasta.Text, fechaFinSelec) Then
                fechaFinSelec = fechaIniSelec
            End If

            CargarGridFormularios(fechaIniSelec, fechaFinSelec)

        Catch ex As Exception
            MostrarError("Error al actualizar: " & ex.Message)
        End Try
    End Sub

    Private Sub RenombrarPdfEnAzure(nit As String, numIdent As String, radicacionAnterior As String, radicacionNueva As String)
        Try
            If String.IsNullOrEmpty(radicacionAnterior) OrElse String.IsNullOrEmpty(radicacionNueva) Then Return
            If radicacionAnterior = radicacionNueva Then Return
            Dim remoteDir As String = $"{RUTA_AZURE_BASE}{nit}/{numIdent}"
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim dirClient As ShareDirectoryClient = shareClient.GetDirectoryClient(remoteDir)

            If Not dirClient.Exists().Value Then
                LogWarning($"No existe la carpeta {remoteDir} para renombrar PDF de {radicacionAnterior} a {radicacionNueva}")
                Return
            End If

            Dim nombreAnterior As String = $"{radicacionAnterior}.pdf"
            Dim nombreNuevo As String = $"{radicacionNueva}.pdf"
            Dim fileClientAnterior = dirClient.GetFileClient(nombreAnterior)

            If Not fileClientAnterior.Exists().Value Then
                LogWarning($"No existe el PDF {nombreAnterior} en {remoteDir} para renombrar")
                Return
            End If

            Dim pdfBytes As Byte()
            Using tmp As New MemoryStream()
                Dim download = fileClientAnterior.Download()
                Using stream As Stream = download.Value.Content
                    stream.CopyTo(tmp)
                End Using
                pdfBytes = tmp.ToArray()
            End Using

            Dim fileClientNuevo = dirClient.GetFileClient(nombreNuevo)
            If fileClientNuevo.Exists().Value Then
                fileClientNuevo.Delete()
            End If
            fileClientNuevo.Create(pdfBytes.Length)
            Using ms As New MemoryStream(pdfBytes)
                fileClientNuevo.UploadRange(New HttpRange(0, pdfBytes.Length), ms)
            End Using

            fileClientAnterior.Delete()

            LogInfo($"PDF renombrado en Azure: {remoteDir}/{nombreAnterior} -> {remoteDir}/{nombreNuevo}")
            RegistrarLog($"PDF renombrado de {nombreAnterior} a {nombreNuevo} en {remoteDir}",
        "INFO", Session("usuario"), "RenombrarPdfEnAzure", radicacionNueva)

        Catch ex As Exception
            LogError($"Error renombrando PDF en Azure de {radicacionAnterior} a {radicacionNueva}", ex)
            RegistrarLog($"Error renombrando PDF en Azure: {ex.Message}", "ERROR", Session("usuario"), "RenombrarPdfEnAzure", radicacionNueva)
        End Try
    End Sub
    Private Function CargarIbcDesdeAzure() As Dictionary(Of String, Integer)
        Dim resultado As New Dictionary(Of String, Integer)()
        Try
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim dirClient = shareClient.GetDirectoryClient("PROCESOS_RADICACION/IBC FUNDACION")
            Dim nombreArchivo As String = Nothing
            For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                If Not item.IsDirectory AndAlso item.Name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) Then
                    nombreArchivo = item.Name
                    Exit For
                End If
            Next
            If String.IsNullOrEmpty(nombreArchivo) Then Return resultado
            Dim ms As New MemoryStream()
            Using stream As Stream = dirClient.GetFileClient(nombreArchivo).Download().Value.Content
                stream.CopyTo(ms)
            End Using
            ms.Position = 0
            OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("Ffincap")
            Using package As New OfficeOpenXml.ExcelPackage(ms)
                Dim ws = package.Workbook.Worksheets(1)
                Dim rowCount As Integer = If(ws.Dimension IsNot Nothing, ws.Dimension.End.Row, 0)
                For row As Integer = 1 To rowCount
                    Dim ced = LimpiarNumero(If(ws.Cells(row, 1).Text, ""))
                    Dim ibcStr = LimpiarNumero(If(ws.Cells(row, 2).Text, ""))
                    If Not String.IsNullOrEmpty(ced) AndAlso Not String.IsNullOrEmpty(ibcStr) Then
                        Dim ibcVal As Integer = 0
                        If Integer.TryParse(ibcStr, ibcVal) Then resultado(ced) = ibcVal
                    End If
                Next
            End Using
        Catch ex As Exception
            LogError("Error cargando IBC desde Azure", ex)
        End Try
        Return resultado
    End Function
    Private Function CalcularValorIbc(cedula As String, causa As String, dias As String,
                                   ibcDatos As Dictionary(Of String, Integer)) As String
        Dim porcentaje As Double = 0.6667
        Dim numeroIbc As Integer = 0
        If Not ibcDatos.TryGetValue(cedula, numeroIbc) Then Return "0"
        Dim numeroDias As Integer = 0
        If Not Integer.TryParse(dias, numeroDias) Then Return "0"
        Dim numeroValor As Double = 0
        Select Case causa.ToUpper()
            Case "ENFERMEDAD GENERAL", "ACCIDENTE DE TRANSITO"
                If numeroDias > 2 Then
                    numeroValor = (numeroDias - 2) * numeroIbc * If(numeroIbc <= 48719, 1.0, porcentaje)
                End If
            Case "PRORROGA", "PRGA.ACCIDENTE TRANSITO",
             "CASO MÉDICO-INCAPACIDAD MAYOR 180 DIAS", "CASO MEDICO-INCAPACIDAD MAYOR 180 DIAS"
                numeroValor = numeroDias * numeroIbc * If(numeroIbc <= 48719, 1.0, porcentaje)
            Case "LICENCIA DE MATERNIDAD"
                numeroValor = numeroDias * numeroIbc
            Case "LICENCIA DE PATERNIDAD"
                numeroValor = Math.Min(numeroDias, 14) * numeroIbc
            Case "ACCIDENTE DE TRABAJO", "PRGA.ACCIDENTE DE TRABAJO",
             "ENFERMEDAD PROFESIONAL", "PRGA.ENF.PROFESIONAL"
                numeroValor = numeroDias * numeroIbc
        End Select
        Return If(numeroValor > 0, Math.Round(numeroValor).ToString(), "0")
    End Function
    Private Function GetCell(ws As OfficeOpenXml.ExcelWorksheet, row As Integer, col As Integer) As String
        Try
            Dim cell = ws.Cells(row, col)
            If cell Is Nothing OrElse cell.Value Is Nothing Then
                Return ""
            End If
            If TypeOf cell.Value Is DateTime Then
                Return DirectCast(cell.Value, DateTime).ToString("dd/MM/yyyy")
            ElseIf TypeOf cell.Value Is Double Then
                Dim dbl = CDbl(cell.Value)
                If dbl > 40000 AndAlso dbl < 50000 Then
                    Return DateTime.FromOADate(dbl).ToString("dd/MM/yyyy")
                End If
                Return dbl.ToString()
            ElseIf TypeOf cell.Value Is Decimal Then
                Return CDec(cell.Value).ToString()
            ElseIf TypeOf cell.Value Is Integer Then
                Return CInt(cell.Value).ToString()
            Else
                Return cell.Text.Trim()
            End If
        Catch ex As Exception
            LogInfo($"Error GetCell(row={row}, col={col}): {ex.Message}")
            Return ""
        End Try
    End Function
    Private Sub reportarError(ByVal pi_sError As String)
        lblError.Text = pi_sError
        lblError.Visible = True
        imgError.Visible = True
    End Sub
    Private Sub OcultarMensajes()
        imgError.Visible = False
        lblError.Visible = False
        imgAdvertencia.Visible = False
        lblAdvertencia.Visible = False
        imgExito.Visible = False
        lblExito.Visible = False
    End Sub
    Private Sub MostrarError(mensaje As String)
        imgError.Visible = True
        lblError.Text = mensaje
        lblError.Visible = True
        LogError($"MOSTRADO EN UI: {mensaje}")
    End Sub
    Private Sub MostrarAdvertencia(mensaje As String)
        imgAdvertencia.Visible = True
        lblAdvertencia.Text = mensaje
        lblAdvertencia.Visible = True
        LogWarning($"MOSTRADO EN UI: {mensaje}")
    End Sub
    Private Sub MostrarExito(mensaje As String)
        imgExito.Visible = True
        lblExito.Text = mensaje
        lblExito.Visible = True
        LogInfo($"MOSTRADO EN UI: {mensaje}")
    End Sub
    Private Sub reportarExito(ByVal pi_sMensaje As String)
        lblExito.Text = pi_sMensaje
        lblExito.Visible = True
        imgExito.Visible = True
        LogInfo($"MOSTRADO EN UI: {pi_sMensaje}")
    End Sub
    Private Sub reportarAdvertencia(ByVal pi_sMensaje As String)
        lblAdvertencia.Text = pi_sMensaje
        lblAdvertencia.Visible = True
        imgAdvertencia.Visible = True
        LogWarning($"MOSTRADO EN UI: {pi_sMensaje}")
    End Sub
End Class