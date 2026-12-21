Imports System.Data.SqlClient
Imports System.IO
Imports System.IO.Compression
Imports System.Net.Http
Imports System.Text.Json
Imports System.Threading
Imports System.Threading.Tasks
Imports Azure
Imports Azure.Identity
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports iText.Kernel.Pdf
Imports Microsoft.Graph
Imports Microsoft.Graph.Models
Imports System.Text.RegularExpressions

Public Class ProcesoDriveQuala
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
    Private Const AZURE_RUTA_BASE As String = "PROCESOS_RADICACION/860074450/"
    Private Shared ReadOnly httpApi As New HttpClient With {.Timeout = TimeSpan.FromMinutes(20)}
    Private Const API_QUALA_URL As String = "http://localhost:8000/incapacidad/procesar-quala"
    Private Const API_QUALA_CORREO_URL As String = "http://localhost:8000/incapacidad/procesar-quala-correo"
    Private Const NIT_QUALA As String = "860074450"


    Private Shared ReadOnly MAX_PARALELO_API As Integer = Math.Max(2, Environment.ProcessorCount \ 2)
    Private Const MAX_PARALELO_DESCARGA As Integer = 8

    Private Class JobQuala
        Public Estado As String = "CORRIENDO"
        Public Total As Integer
        Public Hechos As Integer
        Public Insertados As Integer
        Public Pendientes As Integer
        Public Inicio As DateTime = DateTime.Now
        Public Resumen As String = ""
        Public ErrorMsg As String = ""
        Public Advertencias As New System.Collections.Concurrent.ConcurrentQueue(Of String)()
    End Class


    Private Shared ReadOnly _jobs As New System.Collections.Concurrent.ConcurrentDictionary(Of String, JobQuala)()

    Private Structure ParametrosValorizacion
        Public Anio As Integer
        Public SMLV As Decimal
        Public ValorDiaMinimo As Decimal
        Public Porc66 As Decimal
        Public Porc50 As Decimal
    End Structure

    Private Shared _paramCache As ParametrosValorizacion? = Nothing
    Private Shared ReadOnly _paramLock As New Object()
    Private Shared _paramCacheFecha As DateTime = DateTime.MinValue
    Private Const PARAM_CACHE_MINUTOS As Integer = 60


    Private Class CorreoQuala
        Public Asunto As String
        Public FechaRecepcion As Date
        Public Cuerpo As String
        Public Nombre As String
        Public Archivos As New List(Of KeyValuePair(Of String, Byte()))()
        Public BytesSubir As Byte()
        Public ExtSubir As String = ".pdf"
        Public Registros As New List(Of Dictionary(Of String, String))()
        Public Advertencias As New List(Of String)()
    End Class

    Private Function UsuarioSeguro() As String
        Try
            Dim ctx = HttpContext.Current
            If ctx IsNot Nothing AndAlso ctx.Session IsNot Nothing AndAlso ctx.Session("usuario") IsNot Nothing Then
                Return ctx.Session("usuario").ToString()
            End If
        Catch
        End Try
        Return "SISTEMA"
    End Function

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

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Dim sm As ScriptManager = ScriptManager.GetCurrent(Me.Page)
        If sm IsNot Nothing Then
            sm.RegisterPostBackControl(btnDescargarPdfs)
        End If

        If Not IsPostBack Then
            OcultarMensajes()
        End If
    End Sub



    Protected Sub Page_Init(sender As Object, e As EventArgs) Handles Me.Init
        Server.ScriptTimeout = 900
        Page.AsyncTimeout = TimeSpan.FromMinutes(15)
        Dim sm As ScriptManager = ScriptManager.GetCurrent(Me.Page)
        If sm IsNot Nothing Then sm.AsyncPostBackTimeout = 900
    End Sub

    Private Function AzureTieneArchivosParaFecha(fecha As Date) As Boolean
        Try
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dir As ShareDirectoryClient = share.GetDirectoryClient(AZURE_RUTA_BASE.TrimEnd("/"c) & "/" & fecha.ToString("yyyyMMdd"))
            If Not dir.Exists().Value Then Return False
            For Each item As ShareFileItem In dir.GetFilesAndDirectories()
                Return True
            Next
            Return False
        Catch
            Return False
        End Try
    End Function

    Protected Sub btnDescargarBD_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarBD.Click
        OcultarMensajes()

        Dim fechaIniSelec As Date
        Dim fechaFinSelec As Date

        If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
            MostrarAdvertencia("Debe ingresar una fecha válida para consultar.")
            Return
        End If
        If Not Date.TryParse(txtFecHasta.Text, fechaFinSelec) Then fechaFinSelec = fechaIniSelec
        If fechaFinSelec < fechaIniSelec Then
            MostrarAdvertencia("La fecha hasta no puede ser menor a la fecha desde.")
            Return
        End If
        Dim usuarioActual As String = If(Session("usuario")?.ToString(), "SISTEMA")

        Try
            Dim yaExiste As Boolean = ExistenRegistrosParaFecha(fechaIniSelec) AndAlso AzureTieneArchivosParaFecha(fechaIniSelec)

            If yaExiste Then
                MostrarAdvertencia("Ya existen registros para " & fechaIniSelec.ToString("dd/MM/yyyy") &
                                   ". Se muestran sin volver a procesar los correos.")
                GridView1.PageIndex = 0
                RefrescarGridYBotones(fechaIniSelec, fechaFinSelec)
            Else
                ViewState("JobFechaHasta") = fechaFinSelec.ToString("yyyy-MM-dd")
                ViewState("JobUltIns") = -1
                IniciarJobQuala(fechaIniSelec, usuarioActual)
                tmrProgreso.Enabled = True
                MostrarAdvertencia("Proceso iniciado en segundo plano. El avance se actualiza solo; no cierre la página.")
            End If

        Catch ex As Exception
            RegistrarLog($"Error en btnDescargarBD_Click: {ex.Message}", "ERROR", usuarioActual, "btnDescargarBD_Click", "")
            MostrarError("Ocurrió un error al consultar / descargar la BD: " & ex.Message)
        Finally
            UpdatePanelProceso.Update()
        End Try
    End Sub

    Private Sub RefrescarGridYBotones(fi As Date, ff As Date)
        CargarGridFormularios(fi, ff, NIT_QUALA)
        Dim dt As DataTable = TryCast(Session("DatosGrid"), DataTable)
        If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
            MostrarBotones()
            btnCargar.Visible = (dt.Select("ESTADO_CARGA = 'OK'").Length > 0)
        Else
            btnCargar.Visible = False
            btnAzure.Visible = False
            btnDescargarPdfs.Visible = False
            imgbttActualizar_Click.Visible = False
            btnEliminar.Visible = False
        End If
    End Sub


    Protected Sub tmrProgreso_Tick(sender As Object, e As EventArgs)
        Try
            OcultarMensajes()
            Dim clave As String = TryCast(ViewState("JobClave"), String)
            Dim job As JobQuala = Nothing

            If String.IsNullOrEmpty(clave) OrElse Not _jobs.TryGetValue(clave, job) Then
                tmrProgreso.Enabled = False
                MostrarAdvertencia("No se encontró el proceso en ejecución (¿se reinició el servidor?). Se muestran los registros ya cargados.")
                Return
            End If

            Dim fi As Date = Date.ParseExact(clave, "yyyyMMdd", Globalization.CultureInfo.InvariantCulture)
            Dim ff As Date = fi
            Dim sFin As String = TryCast(ViewState("JobFechaHasta"), String)
            If Not String.IsNullOrEmpty(sFin) Then Date.TryParse(sFin, ff)

            Dim t As TimeSpan = DateTime.Now - job.Inicio
            Dim txtT As String = $"{CInt(Math.Floor(t.TotalMinutes))}:{t.Seconds:00}"

            If job.Estado = "CORRIENDO" Then

                Dim ultimo As Integer = CInt(If(ViewState("JobUltIns"), -1))
                If job.Insertados <> ultimo Then
                    ViewState("JobUltIns") = job.Insertados
                    RefrescarGridYBotones(fi, ff)
                End If
                MostrarAdvertencia($"Procesando en segundo plano: {job.Hechos}/{job.Total} correos, " &
                                   $"{job.Insertados} incapacidad(es) cargada(s), {job.Pendientes} en PENDIENTES. Tiempo: {txtT}")
            Else
                tmrProgreso.Enabled = False
                RefrescarGridYBotones(fi, ff)

                If job.Estado = "ERROR" Then
                    MostrarError("Error en el proceso QUALA: " & job.ErrorMsg)
                Else
                    Dim advs As String() = job.Advertencias.ToArray()
                    Dim resumen As String = job.Resumen & $" Duración: {txtT}."
                    If advs.Length > 0 Then
                        MostrarAdvertencia(resumen & "<br/>" & String.Join("<br/>", advs))
                    Else
                        MostrarExito("Proceso QUALA completado: " & resumen)
                    End If
                End If
                Dim quitado As JobQuala = Nothing
                _jobs.TryRemove(clave, quitado)
            End If

        Catch ex As Exception
            tmrProgreso.Enabled = False
            MostrarError("Error consultando el avance: " & ex.Message)
        Finally
            UpdatePanelProceso.Update()
        End Try
    End Sub



    Private Sub IniciarJobQuala(fecha As Date, usuario As String)
        Dim clave As String = fecha.ToString("yyyyMMdd")
        ViewState("JobClave") = clave

        Dim existente As JobQuala = Nothing
        If _jobs.TryGetValue(clave, existente) AndAlso existente.Estado = "CORRIENDO" Then Return

        Dim job As New JobQuala()
        _jobs(clave) = job


        System.Web.Hosting.HostingEnvironment.QueueBackgroundWorkItem(
            Function(ct As CancellationToken) EjecutarProcesoQuala(fecha, usuario, job))
    End Sub

    Private Async Function EjecutarProcesoQuala(fecha As Date, usuario As String, job As JobQuala) As Task
        Try
            Dim cfg = Await ObtenerConfiguracionSAI()
            Dim graph As GraphServiceClient = cfg.GraphClient
            Dim correo As String = cfg.Correo

            Dim carpetas = Await graph.Users(correo).MailFolders.GetAsync(
            Sub(req) req.QueryParameters.Filter = "displayName eq 'QUALA'")
            If carpetas Is Nothing OrElse carpetas.Value Is Nothing OrElse carpetas.Value.Count = 0 Then
                job.ErrorMsg = "No se encontró la carpeta QUALA en el buzón."
                job.Estado = "ERROR"
                Return
            End If
            Dim folderId As String = carpetas.Value(0).Id

            Dim iniUtc As DateTime = New DateTimeOffset(fecha.Date, TimeSpan.FromHours(-5)).UtcDateTime
            Dim finUtc As DateTime = iniUtc.AddDays(1)
            Dim inv = Globalization.CultureInfo.InvariantCulture
            Dim filtro As String =
            "receivedDateTime ge " & iniUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", inv) &
            " and receivedDateTime lt " & finUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", inv)

            Dim mensajes As New List(Of Message)()
            Dim pagina = Await graph.Users(correo).MailFolders(folderId).Messages.GetAsync(
            Sub(req)
                req.QueryParameters.Filter = filtro
                req.QueryParameters.Select = New String() {"id", "subject", "receivedDateTime", "hasAttachments", "bodyPreview", "from", "body"}
                req.QueryParameters.Top = 100
            End Sub)
            While pagina IsNot Nothing
                If pagina.Value IsNot Nothing Then mensajes.AddRange(pagina.Value)
                If String.IsNullOrEmpty(pagina.OdataNextLink) Then Exit While
                pagina = Await graph.Users(correo).MailFolders(folderId).Messages.WithUrl(pagina.OdataNextLink).GetAsync()
            End While

            If mensajes.Count = 0 Then
                job.Resumen = "No se encontraron correos en QUALA para " & fecha.ToString("dd/MM/yyyy") & "."
                job.Estado = "OK"
                Return
            End If
            job.Total = mensajes.Count

            Dim fechaCarpeta As String = fecha.ToString("yyyyMMdd")
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            shareClient.CreateIfNotExists()
            Dim dirCreados As New System.Collections.Concurrent.ConcurrentDictionary(Of String, Boolean)(StringComparer.OrdinalIgnoreCase)
            Dim rutaPendientes As String = AZURE_RUTA_BASE & fechaCarpeta & "/PENDIENTES"
            CrearDirectorioAzureSeguro(shareClient, rutaPendientes, dirCreados)
            Dim usados As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)

            ' semPipe limita cuántos correos están "en vuelo" (descarga + OCR) para no llenar la memoria
            Dim semDescarga As New SemaphoreSlim(MAX_PARALELO_DESCARGA)
            Dim semApi As New SemaphoreSlim(MAX_PARALELO_API)
            Dim semPipe As New SemaphoreSlim(MAX_PARALELO_API + 2)

            Dim tareas = mensajes.Select(Function(m, i) ProcesarCorreoCompletoAsync(
                graph, correo, m, i + 1, fecha, usuario, semDescarga, semApi, semPipe,
                shareClient, dirCreados, usados, fechaCarpeta, rutaPendientes, job)).ToList()
            Await Task.WhenAll(tareas)

            job.Resumen = $"{job.Total} correo(s), {job.Insertados} incapacidad(es) en BD, {job.Pendientes} correo(s) en PENDIENTES."
            job.Estado = "OK"

        Catch ex As Exception
            job.ErrorMsg = ex.Message
            job.Estado = "ERROR"
            RegistrarLog($"Error procesoQuala (segundo plano): {ex.Message}", "ERROR", usuario, "procesoQuala", "")
        End Try
    End Function


    Private Function ObtenerRemitenteReal(msg As Message) As String
        Dim directo As String = If(msg.From?.EmailAddress?.Address, "").Trim()

        ' Si no lo reenvía Quala, el remitente directo ya es el real
        If directo <> "" AndAlso Not EsReenviador(directo) Then Return directo

        ' Reenvío de Quala: el primer "De:" del cuerpo que no sea @quala, de cualquier dominio
        Dim html As String = If(msg.Body?.Content, "")
        Dim txt As String = System.Web.HttpUtility.HtmlDecode(Regex.Replace(html, "<[^>]+>", " "))
        Dim rx As New Regex("(?:De|From)\s*:[^@\r\n]{0,150}?<?\s*([A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,})", RegexOptions.IgnoreCase)
        For Each m As Match In rx.Matches(txt)
            Dim mail As String = m.Groups(1).Value
            If Not EsReenviador(mail) Then Return mail
        Next

        Return If(directo <> "", directo, "sin_remitente")
    End Function

    Private Function EsReenviador(mail As String) As Boolean
        Return mail.EndsWith("@quala.com.co", StringComparison.OrdinalIgnoreCase) OrElse
           mail.EndsWith("@quala.com", StringComparison.OrdinalIgnoreCase)
    End Function



    Private Function ObtenerFechaRecepcionInterna(msg As Message, fechaDefault As Date) As Date
        Dim directo As String = If(msg.From?.EmailAddress?.Address, "").Trim()
        If directo <> "" AndAlso Not EsReenviador(directo) Then Return fechaDefault

        Dim html As String = If(msg.Body?.Content, "")
        Dim txt As String = System.Web.HttpUtility.HtmlDecode(Regex.Replace(html, "<[^>]+>", " "))
        Dim rx As New Regex("(?:De|From)\s*:[^@\r\n]{0,150}?<?\s*([A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,})", RegexOptions.IgnoreCase)

        For Each m As Match In rx.Matches(txt)
            If EsReenviador(m.Groups(1).Value) Then Continue For
            Dim ini As Integer = m.Index + m.Length
            Dim ventana As String = txt.Substring(ini, Math.Min(400, txt.Length - ini))
            Dim f As Date? = ParsearFechaEnviado(ventana)
            If f.HasValue Then
                If f.Value.Date > fechaDefault.Date Then Return fechaDefault
                Return f.Value.Date
            End If
        Next
        Return fechaDefault
    End Function

    Private Function ParsearFechaEnviado(ventana As String) As Date?
        Dim lbl = Regex.Match(ventana, "(?:Enviado(?:\s+el)?|Sent|Fecha|Date)\s*:\s*", RegexOptions.IgnoreCase)
        If Not lbl.Success Then Return Nothing
        Dim ini As Integer = lbl.Index + lbl.Length
        Dim resto As String = ventana.Substring(ini, Math.Min(80, ventana.Length - ini))


        Return LeerFecha(resto)
    End Function


    Private Function LeerFecha(texto As String) As Date?
        Const MES As String = "(?<m>ene|jan|feb|mar|abr|apr|may|jun|jul|ago|aug|sep|set|oct|nov|dic|dec)[a-z]*\.?"
        Dim patrones As String() = {
        "(?<d>\d{1,2})\s+(?:de\s+)?" & MES & "\s+(?:de\s+|del\s+)?(?<a>\d{4})",
        MES & "\s+(?<d>\d{1,2}),?\s+(?<a>\d{4})",
        "(?<d>\d{1,2})[/\-](?<m>\d{1,2})[/\-](?<a>\d{4})"}
        Dim claves As String() = {"ene|jan", "feb", "mar", "abr|apr", "may", "jun",
                              "jul", "ago|aug", "sep|set", "oct", "nov", "dic|dec"}

        For Each p In patrones
            Dim x As Match = Regex.Match(texto, p, RegexOptions.IgnoreCase)
            If Not x.Success Then Continue For

            Dim numMes As Integer
            If Not Integer.TryParse(x.Groups("m").Value, numMes) Then
                numMes = Array.FindIndex(claves, Function(k) k.Split("|"c).Contains(x.Groups("m").Value.ToLower())) + 1
            End If

            Dim r As Date
            If Date.TryParse($"{x.Groups("a").Value}-{numMes}-{x.Groups("d").Value}",
                         Globalization.CultureInfo.InvariantCulture,
                         Globalization.DateTimeStyles.None, r) Then Return r
        Next
        Return Nothing
    End Function


    Private Async Function ProcesarCorreoCompletoAsync(graph As GraphServiceClient, correo As String, msg As Message,
                                                       idx As Integer, fecha As Date, usuario As String,
                                                       semDescarga As SemaphoreSlim, semApi As SemaphoreSlim, semPipe As SemaphoreSlim,
                                                       shareClient As ShareClient,
                                                       dirCreados As System.Collections.Concurrent.ConcurrentDictionary(Of String, Boolean),
                                                       usados As Dictionary(Of String, Integer),
                                                       fechaCarpeta As String, rutaPendientes As String,
                                                       job As JobQuala) As Task
        Await semPipe.WaitAsync()
        Try
            Dim c As CorreoQuala = Await ObtenerCorreoAsync(graph, correo, msg, semDescarga, idx)
            c.FechaRecepcion = ObtenerFechaRecepcionInterna(msg, fecha)
            Dim fechaCarpetaC As String = c.FechaRecepcion.ToString("yyyyMMdd")
            Dim rutaPendC As String = AZURE_RUTA_BASE & fechaCarpetaC & "/PENDIENTES"

            If c.Archivos.Count = 0 Then
                job.Advertencias.Enqueue($"Correo sin archivos legibles: '{c.Asunto}'")
                For Each adv In c.Advertencias
                    job.Advertencias.Enqueue(adv)
                Next
                Return
            End If

            Await ProcesarCorreoAsync(c, c.FechaRecepcion, usuario, semApi)
            Await Task.Run(Sub() SubirResultadoCorreo(c, shareClient, dirCreados, usados, fechaCarpetaC, rutaPendC, job))

        Catch ex As Exception
            job.Advertencias.Enqueue($"Error en correo #{idx}: {ex.Message}")
            RegistrarLog($"Error correo #{idx}: {ex.Message}", "ERROR", usuario, "procesoQuala", "")
        Finally
            Interlocked.Increment(job.Hechos)
            semPipe.Release()
        End Try
    End Function
    Private Sub SubirResultadoCorreo(a As CorreoQuala, shareClient As ShareClient,
                                 dirCreados As System.Collections.Concurrent.ConcurrentDictionary(Of String, Boolean),
                                 usados As Dictionary(Of String, Integer),
                                 fechaCarpeta As String, rutaPendientes As String, job As JobQuala)
        For Each adv In a.Advertencias
            job.Advertencias.Enqueue(adv)
        Next

        If a.Registros.Count = 0 Then
            Interlocked.Increment(job.Pendientes)

            Dim nombrePend As String = a.Nombre
            SyncLock usados
                Dim n As Integer = 0
                usados.TryGetValue("PEND/" & a.Nombre, n)
                usados("PEND/" & a.Nombre) = n + 1
                If n > 0 Then nombrePend = a.Nombre & "_" & (n + 1)
            End SyncLock

            If a.BytesSubir IsNot Nothing Then
                SubirArchivoAzureConDirLocal(shareClient, a.BytesSubir, rutaPendientes & "/" & nombrePend & ".pdf", dirCreados)
            Else
                Dim k As Integer = 0
                For Each f In a.Archivos
                    k += 1
                    SubirArchivoAzureConDirLocal(shareClient, f.Value,
                    rutaPendientes & "/" & nombrePend & "_" & k & "_" & SanearNombreAzure(f.Key), dirCreados)
                Next
            End If
            Return
        End If

        For Each reg In a.Registros
            Interlocked.Increment(job.Insertados)
            Dim cedula As String = reg("NUMERO_IDENTIFICACION")
            Dim rutaEmp As String = AZURE_RUTA_BASE & fechaCarpeta & "/" & cedula
            CrearDirectorioAzureSeguro(shareClient, rutaEmp, dirCreados)

            Dim baseNombre As String = reg("1")
            Dim llave As String = cedula & "/" & baseNombre
            Dim nombreFinal As String
            SyncLock usados
                Dim n As Integer = 0
                usados.TryGetValue(llave, n)
                usados(llave) = n + 1
                nombreFinal = If(n = 0, baseNombre & ".pdf", $"{baseNombre}_{n + 1}.pdf")
            End SyncLock

            If a.BytesSubir Is Nothing Then
                job.Advertencias.Enqueue($"'{a.Asunto}': la API no devolvió el PDF, no se subió a {rutaEmp}")
            ElseIf Not SubirArchivoAzureConDirLocal(shareClient, a.BytesSubir, rutaEmp & "/" & nombreFinal, dirCreados) Then
                job.Advertencias.Enqueue($"Falló la subida de '{a.Asunto}' a {rutaEmp}")
            End If
        Next
    End Sub
    Private Async Function ObtenerCorreoAsync(graph As GraphServiceClient, correo As String,
                                          msg As Message, sem As SemaphoreSlim, idx As Integer) As Task(Of CorreoQuala)
        Dim asuntoLimpio As String = Regex.Replace(If(msg.Subject, "sin_asunto"),
        "^\s*((re|rv|fw|fwd|enc)\s*:\s*)+", "", RegexOptions.IgnoreCase).Trim()
        If asuntoLimpio = "" Then asuntoLimpio = "sin_asunto"

        Dim c As New CorreoQuala With {
        .Asunto = If(msg.Subject, ""), .Cuerpo = If(msg.BodyPreview, ""),
        .Nombre = SanearNombreAzure(Left(ObtenerRemitenteReal(msg) & "-" & asuntoLimpio, 150))}
        Await sem.WaitAsync()
        Try
            Dim adjuntos = Await graph.Users(correo).Messages(msg.Id).Attachments.GetAsync()
            If adjuntos Is Nothing OrElse adjuntos.Value Is Nothing Then Return c
            For Each adj In adjuntos.Value
                Dim fa = TryCast(adj, FileAttachment)
                If fa Is Nothing Then
                    c.Advertencias.Add($"'{c.Asunto}': el adjunto '{adj.Name}' es un mensaje incrustado y no se procesó")
                    Continue For
                End If
                If fa.ContentBytes Is Nothing Then Continue For
                Dim ext As String = Path.GetExtension(If(fa.Name, "")).ToLowerInvariant()
                Dim ct As String = If(fa.ContentType, "").ToLowerInvariant()
                Dim valido As Boolean = ct.StartsWith("image/") OrElse ct = "application/pdf" OrElse
                {".pdf", ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}.Contains(ext)
                If Not valido Then Continue For
                If If(fa.IsInline, False) AndAlso fa.ContentBytes.Length < 15000 Then Continue For
                c.Archivos.Add(New KeyValuePair(Of String, Byte())(If(fa.Name, "adjunto"), fa.ContentBytes))
            Next
        Finally
            sem.Release()
        End Try
        Return c
    End Function


    Private Async Function ProcesarCorreoAsync(a As CorreoQuala, fechaRecepcion As Date,
                                               usuario As String, sem As SemaphoreSlim) As Task
        Await sem.WaitAsync()
        Try
            Using api As JsonDocument = Await LlamarApiQuala(a, fechaRecepcion)
                Dim root As JsonElement = api.RootElement
                Dim errEl As JsonElement, msgError As String = ""
                If root.TryGetProperty("error", errEl) AndAlso errEl.ValueKind = JsonValueKind.String Then msgError = If(errEl.GetString(), "")
                Dim pdfB64 As JsonElement
                If root.TryGetProperty("pdf_base64", pdfB64) AndAlso pdfB64.ValueKind = JsonValueKind.String Then
                    a.BytesSubir = Convert.FromBase64String(pdfB64.GetString())
                End If
                If root.GetProperty("exito").GetBoolean() AndAlso root.GetProperty("registros").GetArrayLength() > 0 Then
                    For Each r In root.GetProperty("registros").EnumerateArray()
                        Dim reg = ConstruirRegistroQuala(r, fechaRecepcion, usuario)
                        If reg IsNot Nothing Then
                            a.Registros.Add(reg)
                        Else
                            a.Advertencias.Add($"'{a.Asunto}': registro sin cédula o fechas legibles")
                        End If
                        Dim advEl As JsonElement
                        If r.TryGetProperty("advertencias", advEl) AndAlso advEl.ValueKind = JsonValueKind.Array Then
                            For Each adv In advEl.EnumerateArray()
                                a.Advertencias.Add($"'{a.Asunto}': {adv.GetString()}")
                            Next
                        End If
                    Next
                Else
                    a.Advertencias.Add($"'{a.Asunto}' → PENDIENTES ({If(String.IsNullOrWhiteSpace(msgError), "No es una incapacidad / sin datos", msgError)})")
                End If
            End Using
        Catch ex As Exception
            a.Registros.Clear()
            a.Advertencias.Add($"'{a.Asunto}' → PENDIENTES (error API: {ex.Message})")
            RegistrarLog($"Error API QUALA '{a.Asunto}': {ex.Message}", "ERROR", usuario, "procesoQuala", a.Nombre)
        Finally
            sem.Release()
        End Try
    End Function

    Private Async Function LlamarApiQuala(a As CorreoQuala, fechaRecepcion As Date) As Task(Of JsonDocument)
        Using form As New MultipartFormDataContent()
            For Each f In a.Archivos
                Dim fc As New ByteArrayContent(f.Value)
                fc.Headers.ContentType = New System.Net.Http.Headers.MediaTypeHeaderValue("application/octet-stream")
                form.Add(fc, "files", f.Key)
            Next
            form.Add(New StringContent(a.Asunto), "asunto")
            form.Add(New StringContent(a.Cuerpo), "cuerpo")
            form.Add(New StringContent(fechaRecepcion.ToString("yyyy-MM-dd")), "fecha_recepcion")
            Using resp = Await httpApi.PostAsync(API_QUALA_CORREO_URL, form)
                Dim json As String = Await resp.Content.ReadAsStringAsync()
                If Not resp.IsSuccessStatusCode Then
                    Throw New Exception($"HTTP {CInt(resp.StatusCode)}: {json.Substring(0, Math.Min(200, json.Length))}")
                End If
                Return JsonDocument.Parse(json)
            End Using
        End Using
    End Function

    Private Function JStr(el As JsonElement, nombre As String) As String
        Dim v As JsonElement
        If el.TryGetProperty(nombre, v) AndAlso v.ValueKind = JsonValueKind.String Then Return v.GetString()
        Return ""
    End Function

    Private Function ConstruirRegistroQuala(r As JsonElement, fechaRecepcion As Date, usuario As String) As Dictionary(Of String, String)
        Dim cedula As String = JStr(r, "cedula")
        Dim fIni As Date, fFin As Date
        If String.IsNullOrEmpty(cedula) Then Return Nothing
        If Not Date.TryParse(JStr(r, "fecha_inicio"), fIni) Then Return Nothing
        If Not Date.TryParse(JStr(r, "fecha_fin"), fFin) Then Return Nothing

        Dim dias As Integer = 0
        Dim d As JsonElement
        If r.TryGetProperty("dias_incapacidad", d) AndAlso d.ValueKind = JsonValueKind.Number Then dias = d.GetInt32()

        Dim ultimos4 As String = If(cedula.Length >= 4, cedula.Substring(cedula.Length - 4), cedula).TrimStart("0"c)
        If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"

        Dim reg As New Dictionary(Of String, String)()
        reg("1") = ultimos4 & fIni.ToString("ddMMyy")
        reg("NIT") = NIT_QUALA
        reg("NUMERO_IDENTIFICACION") = cedula
        reg("FECRECEMP") = fechaRecepcion.ToString("yyyy-MM-dd")
        reg("FECHA_RECEPCION") = fechaRecepcion.ToString("yyyy-MM-dd")
        reg("FECHA_INICIO_INCAPACIDAD") = fIni.ToString("yyyy-MM-dd")
        reg("FECHA_FIN_INCAPACIDAD") = fFin.ToString("yyyy-MM-dd")
        reg("DIAS_INCAPACIDAD") = dias.ToString()
        reg("DIAGNOSTICO") = JStr(r, "diagnostico")
        reg("ORIGEN_ENFERMEDAD") = JStr(r, "origen_enfermedad")
        reg("TIPO_CONTINGENCIA") = JStr(r, "tipo_contingencia")
        reg("TIPO_ATENCION") = JStr(r, "tipo_atencion")
        reg("TRAMITE") = JStr(r, "tramite")
        reg("TXTMEDNUMIDE") = JStr(r, "txtmednumide")
        reg("TXTMEDNOM") = JStr(r, "txtmednom")
        reg("TXTMEDRM") = JStr(r, "txtmedrm")
        reg("TXTMEDTELCTO") = JStr(r, "txtmedtelcto")
        reg("TXTNUMINCEPS") = JStr(r, "txtnuminceps")
        reg("OBSERV") = JStr(r, "observ")
        reg("FECCAU") = ObtenerFechaFECCAUSai(fechaRecepcion).ToString("yyyy-MM-dd")
        reg("USUARIO_CARGA") = usuario
        Return reg
    End Function

    Private Async Function ObtenerConfiguracionSAI() As Task(Of (GraphClient As GraphServiceClient, Correo As String))
        Try
            Dim sql As String = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo WHERE METODO=@metodo"
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@metodo", "OPERACIONES"))
            Dim ds As DataSet = cls.CrearDSParametros(sql, parametros)

            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                Throw New Exception("No se encontró configuración de correo")
            End If

            Dim row As DataRow = ds.Tables(0).Rows(0)
            Dim tenantId As String = row("tenantId").ToString()
            Dim clientId As String = row("clientId").ToString()
            Dim clientSecret As String = row("clientSecret").ToString()
            Dim correoSai As String = row("correo").ToString().Trim()

            If String.IsNullOrEmpty(tenantId) OrElse String.IsNullOrEmpty(clientId) OrElse String.IsNullOrEmpty(clientSecret) Then
                Throw New Exception("Credenciales de Graph API incompletas")
            End If

            Dim clientSecretCredential As New ClientSecretCredential(tenantId, clientId, clientSecret)
            Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})

            Return (graphClient, correoSai)
        Catch ex As Exception
            RegistrarLog($"Error obteniendo configuración de correo: {ex.Message}", "ERROR", "SISTEMA", "ObtenerConfiguracionSAI", "")
            Throw
        End Try
    End Function

    Private Function SanearNombreAzure(nombre As String) As String
        If String.IsNullOrEmpty(nombre) Then Return "archivo_sin_nombre"
        Dim invalidos As Char() = {""""c, "\"c, "/"c, ":"c, "|"c, "<"c, ">"c, "*"c, "?"c}
        Dim resultado As New System.Text.StringBuilder(nombre)
        For Each c In invalidos
            resultado.Replace(c, "_"c)
        Next
        Dim limpio As String = resultado.ToString()
        limpio = New String(limpio.Where(Function(ch) Not Char.IsControl(ch)).ToArray())
        limpio = limpio.TrimEnd("."c, " "c)
        If String.IsNullOrEmpty(limpio) Then limpio = "archivo_sin_nombre"
        Return limpio
    End Function

    Private Function CrearDirectorioAzureSeguro(shareClient As ShareClient,
                                rutaDir As String,
                                dirCreados As System.Collections.Concurrent.ConcurrentDictionary(Of String, Boolean)) As Boolean
        Try
            Dim partes = rutaDir.TrimStart("/"c).Split("/"c)
            Dim dirActual = shareClient.GetRootDirectoryClient()
            Dim rutaAcumulada As String = ""
            For Each parte In partes
                If String.IsNullOrEmpty(parte) Then Continue For
                rutaAcumulada = If(rutaAcumulada = "", parte, rutaAcumulada & "/" & parte)
                dirActual = dirActual.GetSubdirectoryClient(parte)
                SyncLock dirCreados
                    If dirCreados.TryAdd(rutaAcumulada, True) Then dirActual.CreateIfNotExists()
                End SyncLock
            Next
            Return True
        Catch ex As Exception
            RegistrarLog($"Error creando directorio '{rutaDir}': {ex.Message}",
                 "ERROR", UsuarioSeguro(), "CrearDirectorio", rutaDir)
            Return False
        End Try
    End Function

    Private Function SubirArchivoAzureConDirLocal(shareClient As ShareClient,
                              contenido As Byte(),
                              rutaBlob As String,
                              dirCreados As System.Collections.Concurrent.ConcurrentDictionary(Of String, Boolean)) As Boolean
        Try
            Dim partes = rutaBlob.Split("/"c)
            Dim dirActual = shareClient.GetRootDirectoryClient()
            For i = 0 To partes.Length - 2
                dirActual = dirActual.GetSubdirectoryClient(partes(i))
                Dim rutaActual = String.Join("/", partes.Take(i + 1))
                SyncLock dirCreados
                    If dirCreados.TryAdd(rutaActual, True) Then dirActual.CreateIfNotExists()
                End SyncLock
            Next
            Dim fileClient = dirActual.GetFileClient(partes(partes.Length - 1))
            fileClient.Create(contenido.Length)
            Const blockSize As Integer = 4 * 1024 * 1024
            Dim offset As Long = 0
            Do While offset < contenido.Length
                Dim tamanoBloque As Integer = CInt(Math.Min(blockSize, contenido.Length - offset))
                Using chunkStream As New MemoryStream(contenido, CInt(offset), tamanoBloque)
                    fileClient.UploadRange(New HttpRange(offset, tamanoBloque), chunkStream)
                End Using
                offset += tamanoBloque
            Loop
            Return True
        Catch ex As Exception
            RegistrarLog($"Error subiendo '{rutaBlob}': {ex.Message}",
             "ERROR", UsuarioSeguro(), "SubirAzure", rutaBlob)
            Return False
        End Try
    End Function

    Private Function G(reg As Dictionary(Of String, String), clave As String, Optional def As String = "") As String
        Dim v As String = Nothing
        Return If(reg.TryGetValue(clave, v) AndAlso v IsNot Nothing, v, def)
    End Function

    Private Sub ActualizarEstadoCargaSai(noRadicacion As String, cedula As String,
                                         nit As String, conn As SqlConnection,
                                         fechaRecepcion As Date)
        Try
            Dim sqlTodo As String = "
            SELECT
                r.FECHA_INICIO_INCAPACIDAD, r.FECHA_FIN_INCAPACIDAD, r.DIAS_INCAPACIDAD,
                r.DIAGNOSTICO, r.ORIGEN_ENFERMEDAD, r.TIPO_CONTINGENCIA, r.TIPO_ATENCION, r.TRAMITE,
                CAST(CASE WHEN e.NUMERO_IDENTIFICACION IS NULL THEN 0 ELSE 1 END AS BIT) AS EMP_EXISTE,
                CAST(CASE WHEN d.DIAGNOSTICO IS NULL THEN 0 ELSE 1 END AS BIT) AS DIAG_EXISTE,
                CAST(CASE WHEN rx.NUMRAD IS NULL THEN 0 ELSE 1 END AS BIT) AS RAD_EXACTA,
                CAST(CASE WHEN rp.NUMRAD IS NULL THEN 0 ELSE 1 END AS BIT) AS RAD_PARCIAL
            FROM RADICACIONES_RESULTADO_CARGA r
            LEFT JOIN EMPLEADO e ON e.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION
                AND e.NIT_EMPRESA = r.NIT
            LEFT JOIN DIAGNOSTICOS d ON d.DIAGNOSTICO = r.DIAGNOSTICO
            LEFT JOIN RADICACIONES rx ON rx.NIT = r.NIT
                AND rx.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION
                AND rx.FECHA_INICIO_INCAPACIDAD = r.FECHA_INICIO_INCAPACIDAD
                AND rx.FECHA_FIN_INCAPACIDAD = r.FECHA_FIN_INCAPACIDAD
            LEFT JOIN RADICACIONES rp ON rp.NIT = r.NIT
                AND rp.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION
                AND (rp.FECHA_INICIO_INCAPACIDAD = r.FECHA_INICIO_INCAPACIDAD
                     OR rp.FECHA_FIN_INCAPACIDAD = r.FECHA_FIN_INCAPACIDAD)
            WHERE r.NO_RADICACION = @noRad
              AND r.NIT = @nit
              AND r.NUMERO_IDENTIFICACION = @cedula
              AND CONVERT(DATE, r.FECHA_RECEPCION) = @fechaRec"

            Dim estadoCarga As String = "OK"
            Dim fechaInicio As DateTime = DateTime.MinValue
            Dim fechaFin As DateTime = DateTime.MinValue
            Dim diasIncapacidad As Integer = 0
            Dim origen As String = ""
            Dim contingencia As String = ""
            Dim tipoAtencion As String = ""
            Dim tramite As String = ""

            Using cmd As New SqlCommand(sqlTodo, conn)
                cmd.Parameters.AddWithValue("@noRad", noRadicacion)
                cmd.Parameters.AddWithValue("@nit", nit)
                cmd.Parameters.AddWithValue("@cedula", cedula)
                cmd.Parameters.AddWithValue("@fechaRec", fechaRecepcion.ToString("yyyy-MM-dd"))
                Using rdr = cmd.ExecuteReader()
                    If rdr.Read() Then
                        DateTime.TryParse(rdr("FECHA_INICIO_INCAPACIDAD").ToString(), fechaInicio)
                        DateTime.TryParse(rdr("FECHA_FIN_INCAPACIDAD").ToString(), fechaFin)
                        Integer.TryParse(rdr("DIAS_INCAPACIDAD").ToString(), diasIncapacidad)
                        origen = rdr("ORIGEN_ENFERMEDAD").ToString().Trim()
                        contingencia = rdr("TIPO_CONTINGENCIA").ToString().Trim()
                        tipoAtencion = rdr("TIPO_ATENCION").ToString().Trim()
                        tramite = rdr("TRAMITE").ToString().Trim()

                        If Not CBool(rdr("EMP_EXISTE")) Then
                            estadoCarga = "Empleado no existe"
                        ElseIf Not CBool(rdr("DIAG_EXISTE")) Then
                            estadoCarga = "Diagnostico no existe"
                        Else
                            Dim resTramite = DeterminarTipoTramite(origen, contingencia, tipoAtencion, tramite)
                            If resTramite <> "ok" Then
                                estadoCarga = resTramite
                            ElseIf fechaInicio <> DateTime.MinValue AndAlso fechaFin <> DateTime.MinValue Then
                                Dim diff = (fechaFin - fechaInicio).Days + 1
                                If diff <> diasIncapacidad Then
                                    estadoCarga = "Dias incorrectos"
                                ElseIf CBool(rdr("RAD_EXACTA")) Then
                                    estadoCarga = "DUPLICADA"
                                ElseIf CBool(rdr("RAD_PARCIAL")) Then
                                    estadoCarga = "Posible existe"
                                End If
                            End If
                        End If
                    End If
                End Using
            End Using

            Using cmdUpd As New SqlCommand(
                "UPDATE RADICACIONES_RESULTADO_CARGA SET ESTADO_CARGA = @estado
                 WHERE NO_RADICACION = @noRad AND NIT = @nit
                 AND CONVERT(DATE, FECHA_RECEPCION) = @fechaRec", conn)
                cmdUpd.Parameters.AddWithValue("@estado", estadoCarga)
                cmdUpd.Parameters.AddWithValue("@noRad", noRadicacion)
                cmdUpd.Parameters.AddWithValue("@nit", nit)
                cmdUpd.Parameters.AddWithValue("@fechaRec", fechaRecepcion.ToString("yyyy-MM-dd"))
                cmdUpd.ExecuteNonQuery()
            End Using

        Catch ex As Exception
            RegistrarLog($"Error actualizando estado: {ex.Message}", "ERROR",
                         UsuarioSeguro(), "ActualizarEstado", noRadicacion)
        End Try
    End Sub

    Private Function ConvertirFechaSQL(fechaStr As String) As Object
        If String.IsNullOrWhiteSpace(fechaStr) OrElse fechaStr = "0" Then Return DBNull.Value
        Try
            Return DateTime.Parse(fechaStr)
        Catch
            Return DBNull.Value
        End Try
    End Function

    Private Sub BindGrid()
        Dim dt As DataTable = CType(Session("DatosGrid"), DataTable)
        GridView1.DataSource = dt
        GridView1.DataBind()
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

    Private Function ObtenerFechaFECCAUSai(fecha As Date) As Date
        If fecha.Month = 2 Then
            Return New Date(fecha.Year, fecha.Month, Date.DaysInMonth(fecha.Year, fecha.Month))
        End If
        Return New Date(fecha.Year, fecha.Month, 30)
    End Function

    Protected Sub GridView1_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs) Handles GridView1.PageIndexChanging
        GridView1.PageIndex = e.NewPageIndex
        BindGrid()
    End Sub

    Protected Sub GridView1_RowCreated(sender As Object, e As GridViewRowEventArgs) Handles GridView1.RowCreated
        If e.Row.RowType = DataControlRowType.DataRow Then
            Dim btn As ImageButton = TryCast(e.Row.FindControl("UnirYDescargarPdfs"), ImageButton)
            If btn IsNot Nothing Then
                ScriptManager.GetCurrent(Me.Page).RegisterPostBackControl(btn)
            End If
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

        ElseIf e.CommandName = "EditarRegistro" Then
            Try
                Dim args As String() = e.CommandArgument.ToString().Split("|")
                Dim noRadicacion As String = args(0).Trim()
                Dim numIdent As String = If(args.Length > 1, args(1).Trim(), "")

                hfNoRadicacion.Value = noRadicacion
                hfNumeroIdent.Value = numIdent

                sql = $"SELECT TOP 1 * FROM RADICACIONES_RESULTADO_CARGA 
                       WHERE LTRIM(RTRIM(NO_RADICACION)) = '{noRadicacion}' 
                       AND LTRIM(RTRIM(NUMERO_IDENTIFICACION)) = '{numIdent}'"

                ds = cls.CrearDS(sql)

                If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    Dim row As DataRow = ds.Tables(0).Rows(0)

                    txtNO_RADICACION.Text = row("NO_RADICACION").ToString()
                    txtIDENTIFICACION.Text = row("NUMERO_IDENTIFICACION").ToString()
                    txtModalNIT.Text = row("NIT").ToString()
                    txtModalOBSERV.Text = row("OBSERV").ToString()
                    txtModalDiagnostico.Text = row("DIAGNOSTICO").ToString()
                    txtModalDias.Text = row("DIAS_INCAPACIDAD").ToString()

                    Dim fecCau As Date
                    If Date.TryParse(row("FECCAU").ToString(), fecCau) Then
                        txtFECCAU.Text = fecCau.ToString("yyyy-MM-dd")
                    Else
                        txtFECCAU.Text = ""
                    End If

                    txtrmMedico.Text = row("TXTMEDRM").ToString()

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
                Else
                    MostrarAdvertencia($"No se encontró el registro en la BD. Rad: {noRadicacion} - Ident: {numIdent}")
                End If

            Catch ex As Exception
                MostrarError("Error al cargar el registro para editar: " & ex.Message)
            End Try
        ElseIf e.CommandName = "CalcularIBC" Then
            Try
                Dim args As String() = e.CommandArgument.ToString().Split("|")
                Dim noRad As String = args(0).Trim()
                Dim numIdent As String = args(1).Trim()
                Dim nit As String = args(2).Trim()
                CargarValorizacionIBC(noRad, numIdent, nit)
            Catch ex As Exception
                MostrarError("Error al calcular IBC: " & ex.Message)
            End Try
        End If
    End Sub

    Private Sub CargarValorizacionIBC(noRad As String, numIdent As String, nit As String)
        Try
            Dim sqlRad As String =
            "SELECT TOP 1 DIAS_INCAPACIDAD, DIAGNOSTICO, FECHA_INICIO_INCAPACIDAD, " &
            "FECHA_FIN_INCAPACIDAD, TIPO_CONTINGENCIA, VALINC " &
            "FROM RADICACIONES_RESULTADO_CARGA " &
            "WHERE NO_RADICACION=@noRad AND NUMERO_IDENTIFICACION=@ident AND NIT=@nit"
            Dim pRad As New List(Of SqlParameter) From {
                New SqlParameter("@noRad", noRad),
                New SqlParameter("@ident", numIdent),
                New SqlParameter("@nit", nit)
            }
            Dim dsRad = cls.CrearDSParametros(sqlRad, pRad)

            If dsRad Is Nothing OrElse dsRad.Tables.Count = 0 OrElse dsRad.Tables(0).Rows.Count = 0 Then
                MostrarAdvertencia($"No se encontró el registro {noRad} / {numIdent}")
                Return
            End If
            Dim rowRad As DataRow = dsRad.Tables(0).Rows(0)

            Dim dias As Integer = 0
            Integer.TryParse(rowRad("DIAS_INCAPACIDAD").ToString(), dias)
            Dim diagnostico As String = rowRad("DIAGNOSTICO").ToString().Trim()
            Dim tipoCont As String = rowRad("TIPO_CONTINGENCIA").ToString().Trim()

            Dim fIni As Date = Date.MinValue
            Dim fFin As Date = Date.MinValue
            Date.TryParse(rowRad("FECHA_INICIO_INCAPACIDAD").ToString(), fIni)
            Date.TryParse(rowRad("FECHA_FIN_INCAPACIDAD").ToString(), fFin)

            Dim sqlEmp As String =
            "SELECT IBC FROM EMPLEADO " &
            "WHERE NUMERO_IDENTIFICACION=@ident AND NIT_EMPRESA=@nit"
            Dim pEmp As New List(Of SqlParameter) From {
                New SqlParameter("@ident", numIdent),
                New SqlParameter("@nit", nit)
            }
            Dim dsEmp = cls.CrearDSParametros(sqlEmp, pEmp)

            Dim ibc As Decimal = 0D
            If dsEmp IsNot Nothing AndAlso dsEmp.Tables.Count > 0 AndAlso dsEmp.Tables(0).Rows.Count > 0 Then
                Decimal.TryParse(dsEmp.Tables(0).Rows(0)("IBC").ToString(), ibc)
            End If

            If ibc <= 0D Then
                MostrarAdvertencia($"El empleado {numIdent} no tiene IBC registrado o es cero. No se puede valorizar.")
                Return
            End If

            Dim esProrroga As Boolean = False
            Dim diasAcumulados As Integer = dias

            If fIni <> Date.MinValue AndAlso Not String.IsNullOrEmpty(diagnostico) Then
                Dim sqlPror As String =
                "SELECT TOP 1 FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD FROM RADICACIONES " &
                "WHERE NUMERO_IDENTIFICACION=@ident AND NIT=@nit AND DIAGNOSTICO=@diag " &
                "AND FECHA_FIN_INCAPACIDAD < @fIni " &
                "ORDER BY FECHA_FIN_INCAPACIDAD DESC"
                Dim pPror As New List(Of SqlParameter) From {
                    New SqlParameter("@ident", numIdent),
                    New SqlParameter("@nit", nit),
                    New SqlParameter("@diag", diagnostico),
                    New SqlParameter("@fIni", fIni)
                }
                Dim dsPror = cls.CrearDSParametros(sqlPror, pPror)
                If dsPror IsNot Nothing AndAlso dsPror.Tables.Count > 0 AndAlso dsPror.Tables(0).Rows.Count > 0 Then
                    Dim fFinAnt As Date
                    If Date.TryParse(dsPror.Tables(0).Rows(0)("FECHA_FIN_INCAPACIDAD").ToString(), fFinAnt) Then
                        If (fIni - fFinAnt).Days <= 30 Then
                            esProrroga = True
                            Dim diasAnt As Integer = 0
                            Integer.TryParse(dsPror.Tables(0).Rows(0)("DIAS_INCAPACIDAD").ToString(), diasAnt)
                            diasAcumulados = diasAnt + dias
                        End If
                    End If
                End If
            End If

            Dim resultado = CalcularValorizacionIncapacidad(ibc, dias, tipoCont, esProrroga, diasAcumulados)

            hfIBCNoRad.Value = noRad
            hfIBCNumIdent.Value = numIdent
            hfIBCNit.Value = nit

            lblIBCIdent.Text = numIdent
            lblIBCValor.Text = ibc.ToString("C0", New Globalization.CultureInfo("es-CO"))
            lblIBCValorDia.Text = resultado.ValorDia.ToString("N4", New Globalization.CultureInfo("es-CO"))

            lblIBCDias.Text = dias.ToString()

            lblIBCDiasPago.Text = resultado.DiasPago.ToString()
            lblIBCTipoCont.Text = tipoCont
            lblIBCPorcentaje.Text = resultado.PorcentajeTexto
            lblIBCEsProrroga.Text = If(esProrroga, "Sí", "No")
            lblIBCObservacion.Text = resultado.Observacion

            Dim valorEntero As Decimal = Math.Round(resultado.ValorFinal, 0)
            txtIBCValorCalc.Text = valorEntero.ToString("0", Globalization.CultureInfo.InvariantCulture)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalIBC",
            "document.getElementById('modalIBC').style.display='flex';", True)

        Catch ex As Exception
            MostrarError("Error en CargarValorizacionIBC: " & ex.Message)
            RegistrarLog($"Error CargarValorizacionIBC {noRad}: {ex.Message} | Stack: {ex.StackTrace}",
                     "ERROR", Session("usuario"), "IBC", noRad)
        End Try
    End Sub

    Protected Sub btnAceptarIBC_Click(sender As Object, e As EventArgs)
        Try
            Dim noRad As String = hfIBCNoRad.Value
            Dim numIdent As String = hfIBCNumIdent.Value
            Dim nit As String = hfIBCNit.Value
            Dim valorTxt As String = If(txtIBCValorCalc.Text, "").Trim()

            If String.IsNullOrEmpty(noRad) OrElse String.IsNullOrEmpty(numIdent) Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaIBC",
                "alert('No se pudo identificar el registro.');", True)
                Return
            End If

            valorTxt = valorTxt.Replace(".", "").Replace(",", ".")

            Dim valorFinal As Decimal = 0D
            If Not Decimal.TryParse(valorTxt, Globalization.NumberStyles.Any,
                                Globalization.CultureInfo.InvariantCulture, valorFinal) Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaIBC",
                "alert('El valor ingresado no es válido.');", True)
                Return
            End If

            Dim valorBd As Long = CLng(Math.Round(valorFinal, 0))

            Dim sqlUpd As String =
            "UPDATE RADICACIONES_RESULTADO_CARGA SET VALINC=@val " &
            "WHERE NO_RADICACION=@noRad AND NUMERO_IDENTIFICACION=@ident AND NIT=@nit"

            Dim p As New List(Of SqlParameter) From {
                New SqlParameter("@val", valorBd),
                New SqlParameter("@noRad", noRad),
                New SqlParameter("@ident", numIdent),
                New SqlParameter("@nit", nit)
            }

            cls.EjecutarConParametros(sqlUpd, p)

            RegistrarLog($"VALINC actualizado a {valorBd} para {noRad} / {numIdent}",
                     "INFO", Session("usuario"), "IBC", noRad)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "cerrarIBC",
            "document.getElementById('modalIBC').style.display='none';" &
            "alert('Valor guardado en VALINC correctamente.');", True)

            Dim fIni As Date, fFin As Date
            If Date.TryParse(txtFecDesde.Text, fIni) Then
                If Not Date.TryParse(txtFecHasta.Text, fFin) Then fFin = fIni
                CargarGridFormularios(fIni, fFin, NIT_QUALA)
            End If

        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaIBC",
            $"alert('Error guardando VALINC: {ex.Message.Replace("'", "\'")}');", True)
            RegistrarLog($"Error btnAceptarIBC: {ex.Message}", "ERROR",
                     Session("usuario"), "IBC", "")
        End Try
    End Sub

    Private Function ObtenerParametrosValorizacion() As ParametrosValorizacion
        SyncLock _paramLock
            If _paramCache.HasValue AndAlso
               (DateTime.Now - _paramCacheFecha).TotalMinutes < PARAM_CACHE_MINUTOS Then
                Return _paramCache.Value
            End If

            Try
                Dim anioActual As Integer = Date.Today.Year
                Dim sql As String =
                "SELECT TOP 1 ANIO, SMLV, VALOR_DIA_MINIMO, PORC_66, PORC_50 " &
                "FROM PARAMETROS_VALORIZACION " &
                "WHERE ACTIVO = 1 AND ANIO <= @anio " &
                "ORDER BY ANIO DESC"

                Dim p As New List(Of SqlParameter) From {
                    New SqlParameter("@anio", anioActual)
                }
                Dim ds = cls.CrearDSParametros(sql, p)

                If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                    Dim sqlFallback As String =
                    "SELECT TOP 1 ANIO, SMLV, VALOR_DIA_MINIMO, PORC_66, PORC_50 " &
                    "FROM PARAMETROS_VALORIZACION WHERE ACTIVO = 1 " &
                    "ORDER BY ANIO DESC"
                    ds = cls.CrearDS(sqlFallback)
                End If

                If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                    Throw New Exception("No existen parámetros de valorización activos en PARAMETROS_VALORIZACION. " &
                                    "Debe registrar al menos un año activo.")
                End If

                Dim row As DataRow = ds.Tables(0).Rows(0)
                Dim par As New ParametrosValorizacion With {
                    .Anio = CInt(row("ANIO")),
                    .SMLV = Convert.ToDecimal(row("SMLV")),
                    .ValorDiaMinimo = Convert.ToDecimal(row("VALOR_DIA_MINIMO")),
                    .Porc66 = Convert.ToDecimal(row("PORC_66")),
                    .Porc50 = Convert.ToDecimal(row("PORC_50"))
                }

                _paramCache = par
                _paramCacheFecha = DateTime.Now
                Return par

            Catch ex As Exception
                RegistrarLog($"Error cargando parámetros de valorización: {ex.Message}",
                         "ERROR", "SISTEMA", "ParametrosValorizacion", "")

                If _paramCache.HasValue Then Return _paramCache.Value
                Throw
            End Try
        End SyncLock
    End Function

    Private Function CalcularValorizacionIncapacidad(ibc As Decimal, dias As Integer,
                                                  tipoCont As String, esProrroga As Boolean,
                                                  diasAcumulados As Integer) _
    As (ValorDia As Decimal, DiasPago As Integer, PorcentajeTexto As String,
        ValorFinal As Decimal, Observacion As String)

        Dim par As ParametrosValorizacion = ObtenerParametrosValorizacion()

        Dim valorDiaOriginal As Decimal = ibc / 30D
        Dim valorDia As Decimal = valorDiaOriginal
        Dim aplicoMinimo As Boolean = False

        If valorDia < par.ValorDiaMinimo Then
            valorDia = par.ValorDiaMinimo
            aplicoMinimo = True
        End If

        Dim tc As String = If(tipoCont, "").Trim()
        Dim valorFinal As Decimal = 0D
        Dim porcTxt As String = ""
        Dim obs As String = ""

        If aplicoMinimo Then
            obs = $"El IBC/30 ({valorDiaOriginal:N2}) es menor al mínimo. Se aplica Valor Día Mínimo: {par.ValorDiaMinimo:N0}. "
        Else
            obs = $"Valor día: {valorDia:N2}. "
        End If

        If tc = "2" OrElse tc = "3" OrElse tc = "5" OrElse tc = "6" Then
            valorFinal = valorDia * dias
            porcTxt = "100%"
            obs &= $"Origen profesional/licencia → {valorDia:N2} × {dias} días = {valorFinal:N0} " &
                  $"(Pago del 100% de los días de esta incapacidad)"
            Return (valorDia, dias, porcTxt, Math.Round(valorFinal, 0), obs)
        End If

        Dim diasParaPagarTotal As Integer = Math.Max(0, diasAcumulados - 2)
        Dim diasDeEstaIncapacidadQueSePagan As Integer = Math.Min(dias, diasParaPagarTotal)
        Dim diasEmpleador As Integer = diasAcumulados - diasParaPagarTotal

        obs &= $"Días acumulados: {diasAcumulados}. "
        If diasEmpleador > 0 Then
            obs &= $"Descuento de {diasEmpleador} día(s) de empleador. "
        End If

        If diasAcumulados <= 2 Then
            valorFinal = 0D
            porcTxt = "0%"
            obs &= "Total ≤ 2 días → valor 0"
        ElseIf diasAcumulados <= 90 Then
            valorFinal = valorDia * diasDeEstaIncapacidadQueSePagan * par.Porc66
            porcTxt = "66,67%"
            obs &= $"(Tramo 3-90 días) {valorDia:N2} × {diasDeEstaIncapacidadQueSePagan} día(s) × 66,67% = {valorFinal:N0}"
        ElseIf diasAcumulados <= 180 Then
            valorFinal = valorDia * diasDeEstaIncapacidadQueSePagan * par.Porc50
            porcTxt = "50%"
            obs &= $"(Tramo 91-180 días) {valorDia:N2} × {diasDeEstaIncapacidadQueSePagan} día(s) × 50% = {valorFinal:N0}"
        ElseIf diasAcumulados <= 540 Then
            valorFinal = 0D
            porcTxt = "0%"
            obs &= "(Tramo 181-540 días) → valor 0"
        Else
            valorDia = par.ValorDiaMinimo * (1 + (par.Porc50 - 1))  ' Dummy para que no quede sin cambios
            valorFinal = valorDia * diasDeEstaIncapacidadQueSePagan * par.Porc50
            porcTxt = "50%"
            obs &= $"(Tramo 541+ días) {valorDia:N2} × {diasDeEstaIncapacidadQueSePagan} día(s) × 50% = {valorFinal:N0}"
        End If

        Return (valorDia, diasDeEstaIncapacidadQueSePagan, porcTxt, Math.Round(valorFinal, 0), obs)
    End Function

    Public Shared Sub InvalidarCacheParametros()
        SyncLock _paramLock
            _paramCache = Nothing
            _paramCacheFecha = DateTime.MinValue
        End SyncLock
    End Sub

    Private Sub UnirYDescargarPdfs(numeroIdent As String, numRadicacion As String, nit As String)
        numeroIdent = numeroIdent.Trim()
        numRadicacion = numRadicacion.Trim()
        nit = nit.Trim()

        Dim fechaIniSelec As Date
        If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "errorFecha", "alert('Fecha inválida.');", True)
            Exit Sub
        End If

        Dim fechaCarpeta As String = fechaIniSelec.ToString("yyyyMMdd")
        Dim remoteDir As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{numeroIdent}"

        Dim share As New ShareClient(connectionStringAzure, shareName)
        Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)

        If Not dirClient.Exists().Value Then
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "noCarpeta", $"alert('No existe la carpeta en Azure: {remoteDir}');", True)
            Exit Sub
        End If

        Dim nombreArchivoPdf As String = $"{numRadicacion}.pdf"
        Dim fileClient = dirClient.GetFileClient(nombreArchivoPdf)

        If Not fileClient.Exists().Value Then
            Dim primerPdf As String = Nothing
            For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                    primerPdf = item.Name
                    Exit For
                End If
            Next

            If primerPdf Is Nothing Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "noPdf", $"alert('No se encontró ningún archivo PDF en: {remoteDir}');", True)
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

                If tmpStream.Length = 0 Then
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "vacio", "alert('El archivo en Azure está vacío (0 bytes).');", True)
                    Exit Sub
                End If

                Dim pdfBytes As Byte() = DesbloquearPdfParaFusion(tmpStream.ToArray(), numeroIdent, nombreArchivoPdf)

                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", $"attachment; filename=""{nombreArchivoPdf}""")
                Response.BinaryWrite(pdfBytes)

                Response.Flush()
                HttpContext.Current.ApplicationInstance.CompleteRequest()

            End Using
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "errorDescarga", $"alert('Error descargando el PDF: {ex.Message.Replace("'", "\'")}');", True)
            RegistrarLog(ex.Message, "ERROR", Session("usuario"), "DescargarPDF", numRadicacion)
        End Try
    End Sub

    Protected Sub btnActualizarModal_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim noRad As String = hfNoRadicacion.Value
            Dim numIdent As String = hfNumeroIdent.Value
            Dim nuevaCedula As String = txtIDENTIFICACION.Text.Trim()

            If String.IsNullOrEmpty(noRad) Then
                MostrarError("No se encontró el registro a actualizar.")
                Return
            End If

            Dim diasCalculados As Integer = 0
            Dim fecIniCalc As Date
            Dim fecFinCalc As Date
            If Date.TryParse(txtModalFechaIni.Text, fecIniCalc) AndAlso
           Date.TryParse(txtModalFechaFin.Text, fecFinCalc) AndAlso
           fecFinCalc >= fecIniCalc Then
                diasCalculados = (fecFinCalc - fecIniCalc).Days + 1
                txtModalDias.Text = diasCalculados.ToString()
            Else
                If Not Integer.TryParse(txtModalDias.Text, diasCalculados) Then diasCalculados = 0
            End If


            Dim noRadFinal As String = txtNO_RADICACION.Text.Trim()

            Dim fecIniParaRad As Date
            If Date.TryParse(txtModalFechaIni.Text, fecIniParaRad) AndAlso
           Not String.IsNullOrEmpty(nuevaCedula) Then
                Dim ultimos4 As String = If(nuevaCedula.Length >= 4,
                                        nuevaCedula.Substring(nuevaCedula.Length - 4),
                                        nuevaCedula).TrimStart("0"c)
                If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                noRadFinal = ultimos4 & fecIniParaRad.ToString("ddMMyy")
            End If

            If Not String.IsNullOrEmpty(nuevaCedula) AndAlso nuevaCedula <> numIdent Then
                Try
                    MoverCarpetaAzure(numIdent, nuevaCedula, noRad, NIT_QUALA, noRadNuevo:=noRadFinal)
                Catch exAzure As Exception
                    MostrarAdvertencia("No se pudo mover la carpeta en Azure: " & exAzure.Message)
                End Try
            End If


            sql = "UPDATE RADICACIONES_RESULTADO_CARGA SET " &
              "NO_RADICACION = @noRad, " &
              "NUMERO_IDENTIFICACION = @ced, " &
              "NIT = @nit, " &
              "OBSERV = @obs, " &
              "FECHA_INICIO_INCAPACIDAD = @fi, " &
              "FECHA_FIN_INCAPACIDAD = @ff, " &
              "DIAS_INCAPACIDAD = @dias, " &
              "DIAGNOSTICO = @diag, " &
              "FECHA_RECEPCION = @frec, " &
              "ORIGEN_ENFERMEDAD = @orig, " &
              "TIPO_CONTINGENCIA = @cont, " &
              "TIPO_ATENCION = @aten, " &
              "TRAMITE = @tram, " &
              "FECCAU = @fecau, " &
              "TXTMEDRM = @rm " &
              "WHERE NO_RADICACION = @noRadViejo AND NUMERO_IDENTIFICACION = @cedVieja"

            Dim params As New List(Of SqlParameter) From {
            New SqlParameter("@noRad", noRadFinal),
            New SqlParameter("@ced", nuevaCedula),
            New SqlParameter("@nit", txtModalNIT.Text.Trim()),
            New SqlParameter("@obs", txtModalOBSERV.Text.Trim()),
            New SqlParameter("@fi", txtModalFechaIni.Text.Trim()),
            New SqlParameter("@ff", txtModalFechaFin.Text.Trim()),
            New SqlParameter("@dias", diasCalculados),
            New SqlParameter("@diag", txtModalDiagnostico.Text.Trim()),
            New SqlParameter("@frec", txtFECHA_RECEPCION.Text.Trim()),
            New SqlParameter("@orig", txtORIGEN_ENFERMEDAD.Text.Trim()),
            New SqlParameter("@cont", txtTIPO_CONTINGENCIA.Text.Trim()),
            New SqlParameter("@aten", txtTIPO_ATENCION.Text.Trim()),
            New SqlParameter("@tram", txtTRAMITE.Text.Trim()),
            New SqlParameter("@fecau", txtFECCAU.Text.Trim()),
            New SqlParameter("@rm", txtrmMedico.Text.Trim()),
            New SqlParameter("@noRadViejo", noRad.Trim()),
            New SqlParameter("@cedVieja", numIdent.Trim())
        }
            cls.EjecutarConParametros(sql, params)


            txtNO_RADICACION.Text = noRadFinal


            Dim fechaIniSelec As Date
            Dim fechaFinSelec As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then fechaIniSelec = Date.Today
            If Not Date.TryParse(txtFecHasta.Text, fechaFinSelec) Then fechaFinSelec = fechaIniSelec
            CargarGridFormularios(fechaIniSelec, fechaFinSelec, NIT_QUALA)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "cerrarModal",
            "document.getElementById('modalEditar').classList.remove('show');", True)

            MostrarExito("Registro actualizado correctamente con todos los campos.")

        Catch ex As Exception
            MostrarError("Error al actualizar: " & ex.Message)
            RegistrarLog($"Error btnActualizarModal_Click: {ex.Message}", "ERROR",
                     Session("usuario"), "ActualizarModal", hfNoRadicacion.Value)
        End Try
    End Sub

    Private Sub MoverCarpetaAzure(cedulaVieja As String, cedulaNueva As String,
                              noRadicacion As String, nit As String,
                              Optional noRadNuevo As String = "")
        Try
            Dim fechaIniSelec As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
                RegistrarLog("MoverCarpetaAzure: no hay fecha válida", "WARNING", Session("usuario"), "MoverAzure", "")
                Return
            End If

            Dim fechaCarpeta As String = fechaIniSelec.ToString("yyyyMMdd")
            Dim rutaVieja As String = AZURE_RUTA_BASE & fechaCarpeta & "/" & cedulaVieja
            Dim rutaNueva As String = AZURE_RUTA_BASE & fechaCarpeta & "/" & cedulaNueva

            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dirViejo As ShareDirectoryClient = share.GetDirectoryClient(rutaVieja)
            If Not dirViejo.Exists().Value Then
                RegistrarLog($"MoverCarpetaAzure: no existe {rutaVieja}", "WARNING", Session("usuario"), "MoverAzure", "")
                Return
            End If

            Dim dirNuevo As ShareDirectoryClient = share.GetDirectoryClient(rutaNueva)
            If Not dirNuevo.Exists().Value Then dirNuevo.CreateIfNotExists()

            For Each item As ShareFileItem In dirViejo.GetFilesAndDirectories()
                If item.IsDirectory Then Continue For

                ' Renombrar si el archivo se llamaba como la radicación vieja
                Dim nombreDestino As String = item.Name
                If Not String.IsNullOrEmpty(noRadNuevo) AndAlso
               item.Name.Equals(noRadicacion & ".pdf", StringComparison.OrdinalIgnoreCase) Then
                    nombreDestino = noRadNuevo & ".pdf"
                End If

                Dim origenFile = dirViejo.GetFileClient(item.Name)
                Dim destinoFile = dirNuevo.GetFileClient(nombreDestino)

                Using ms As New MemoryStream()
                    Dim dl = origenFile.Download()
                    Using stream As Stream = dl.Value.Content
                        stream.CopyTo(ms)
                    End Using
                    ms.Position = 0

                    destinoFile.Create(ms.Length)
                    Const blockSize As Integer = 4 * 1024 * 1024
                    Dim offset As Long = 0
                    Do While offset < ms.Length
                        Dim tamano As Integer = CInt(Math.Min(blockSize, ms.Length - offset))
                        Using chunk As New MemoryStream(ms.GetBuffer(), CInt(offset), tamano)
                            destinoFile.UploadRange(New HttpRange(offset, tamano), chunk)
                        End Using
                        offset += tamano
                    Loop
                End Using
            Next

            For Each item As ShareFileItem In dirViejo.GetFilesAndDirectories()
                If Not item.IsDirectory Then
                    Try : dirViejo.GetFileClient(item.Name).DeleteIfExists() : Catch : End Try
                End If
            Next
            Try : dirViejo.DeleteIfExists() : Catch : End Try

            RegistrarLog($"Carpeta Azure movida: {rutaVieja} → {rutaNueva}", "INFO",
                     Session("usuario"), "MoverAzure", noRadicacion)
        Catch ex As Exception
            RegistrarLog($"Error MoverCarpetaAzure {cedulaVieja}→{cedulaNueva}: {ex.Message}", "ERROR",
                     Session("usuario"), "MoverAzure", noRadicacion)
            Throw
        End Try
    End Sub

    Protected Sub btnCargar_Click(sender As Object, e As EventArgs)
        Try
            Dim resultadoCargados As New List(Of String)
            Dim resultadoFallidos As New List(Of String)
            Dim nit As String = ""
            Dim contadorCargados As Integer = 0

            For Each fila As GridViewRow In GridView1.Rows
                Dim chk As CheckBox = CType(fila.FindControl("chkSeleccionar"), CheckBox)
                If chk IsNot Nothing AndAlso chk.Checked Then
                    Dim estadoCarga As String = GridView1.DataKeys(fila.RowIndex).Values("ESTADO_CARGA").ToString()
                    Dim numRadicacion As String = GridView1.DataKeys(fila.RowIndex).Values("NO_RADICACION").ToString()
                    nit = GridView1.DataKeys(fila.RowIndex).Values("NIT").ToString()
                    Dim numIdenti As String = GridView1.DataKeys(fila.RowIndex).Values("NUMERO_IDENTIFICACION").ToString()

                    If estadoCarga <> "OK" Then Continue For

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
                        If diferenciaDias > 0 AndAlso diferenciaDias + 1 <= 30 Then prorroga = "S"
                    End If

                    sql = $"INSERT INTO RADICACIONES
                    (NO_RADICACION,NIT,NUMERO_IDENTIFICACION,FECHA_RECEPCION,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,
                    DIAS_INCAPACIDAD,DIAGNOSTICO,ORIGEN_ENFERMEDAD,TIPO_CONTINGENCIA,TIPO_ATENCION,TRAMITE,
                    TOTAL_DOCUMENTOS_ENTREGADOS,ESTADO_INCAPACIDAD,FECRECEMP,PRORGA,OBSERV,
                    TXTMEDNUMIDE,TXTMEDNOM,TXTMEDRM,TXTMEDTELCTO,TXTNUMINCEPS,TIPLOT,CAUDEV,FLGREL,FECCAU,VALINC)
                    VALUES (
                    '{row("NO_RADICACION")}','{row("NIT")}','{row("NUMERO_IDENTIFICACION")}','{fechaRecepcion:yyyy/MM/dd}',
                    '{fechaInicio:yyyy/MM/dd}','{fechaFin:yyyy/MM/dd}','{row("DIAS_INCAPACIDAD")}','{row("DIAGNOSTICO")}',
                    '{row("ORIGEN_ENFERMEDAD")}','{row("TIPO_CONTINGENCIA")}','{row("TIPO_ATENCION")}','{row("TRAMITE")}',
                    '{row("TOTAL_DOCUMENTOS_ENTREGADOS")}','1','{fechaEmpresa:yyyy/MM/dd}','{prorroga}','{row("OBSERV")}',
                    '{row("TXTMEDNUMIDE")}','{row("TXTMEDNOM")}','{row("TXTMEDRM")}','{row("TXTMEDTELCTO")}','{row("TXTNUMINCEPS")}',
                    '0','0','{row("FLGREL")}','{fechaCausacion:yyyy/MM/dd}','{row("VALINC")}')"
                    cls.CrearDS(sql)

                    RegistrarAccionUsuario("REGISTRO_NUEVO")

                    sql = $"SELECT TOP 1 NUMRAD FROM RADICACIONES
                    WHERE NO_RADICACION='{row("NO_RADICACION")}'
                    AND NIT='{row("NIT")}'
                    AND NUMERO_IDENTIFICACION='{row("NUMERO_IDENTIFICACION")}'
                    AND FECHA_INICIO_INCAPACIDAD='{fechaInicio:yyyy/MM/dd}'
                    AND FECHA_FIN_INCAPACIDAD='{fechaFin:yyyy/MM/dd}'
                    ORDER BY NO_RADICACION DESC"
                    dsDos = cls.CrearDS(sql)
                    Dim numRad As String = dsDos.Tables(0).Rows(0)("NUMRAD").ToString()

                    sql = $"INSERT INTO RADICACIONES_DOCUMENTOS_ANEXOS (NO_RADICACION,DOCUMENTO_ANEXO)
                    VALUES ('{numRad}','{row("TOTAL_DOCUMENTOS_ENTREGADOS")}')"
                    cls.Ejecutar(sql)

                    creaRtaEps(numRad, row("NO_RADICACION"), row("NUMERO_IDENTIFICACION"), row("DIAGNOSTICO"), fechaInicio, fechaFin, row("DIAS_INCAPACIDAD"))
                    mdIncap.ActualizarFecRtaeps(numRad)

                    sql = $"DELETE FROM RADICACIONES_RESULTADO_CARGA
                    WHERE NO_RADICACION='{numRadicacion}'
                    AND NUMERO_IDENTIFICACION='{row("NUMERO_IDENTIFICACION")}'
                    AND ESTADO_CARGA='OK'
                    AND DIAGNOSTICO='{row("DIAGNOSTICO")}'"
                    cls.CrearDS(sql)

                    contadorCargados += 1
                    resultadoCargados.Add(numRadicacion & " (" & numIdenti & ")")
                End If
            Next
            Dim fechaIniSelec As Date = CDate(txtFecDesde.Text)
            Dim fechaFinSelec As Date = CDate(txtFecHasta.Text)
            CargarGridFormularios(fechaIniSelec, fechaFinSelec, If(String.IsNullOrEmpty(nit), NIT_QUALA, nit))

            Dim dtGrid As DataTable = CType(Session("DatosGrid"), DataTable)
            If dtGrid IsNot Nothing Then
                btnCargar.Visible = (dtGrid.Select("ESTADO_CARGA = 'OK'").Length > 0)
            Else
                btnCargar.Visible = False
            End If

            If resultadoCargados.Count > 0 Then reportarExito("Se cargaron correctamente: " & String.Join(", ", resultadoCargados))
            If resultadoFallidos.Count > 0 Then reportarError("Fallaron: " & String.Join(", ", resultadoFallidos))

        Catch ex As Exception
            reportarError("Error inesperado en btnCargar_Click: " & ex.Message)
        End Try
    End Sub

    Private Sub creaRtaEps(ByVal numeroRad As String, ByVal noRadicacion As String, ByVal numeroIdentificacion As String, ByVal diagnostico As String, ByVal fecIniNueva As DateTime, ByVal fecFinNueva As DateTime, ByVal diasIncapNueva As String)
        Try
            sql = "INSERT INTO RTAEPS (NUMLOTE,NUMRAD,NUMDIAREC,ULTNUMDIAREC,FECCOB,FECPAG) VALUES ('" & numeroRad & "','" & numeroRad & "','0','0',NULL,NULL)"
            cls.Ejecutar(sql)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub btnAzure_Click(sender As Object, e As EventArgs) Handles btnAzure.Click
        Dim share As New ShareClient(connectionStringAzure, shareName)
        Dim fechaIniSelec As Date = CDate(Me.txtFecDesde.Text)
        Dim fechaCarpeta As String = fechaIniSelec.ToString("yyyyMMdd")
        For Each row As GridViewRow In GridView1.Rows
            If row.RowType <> DataControlRowType.DataRow Then Continue For
            Dim numRadicacion As String = GridView1.DataKeys(row.RowIndex).Values("NO_RADICACION").ToString().Trim()
            Dim numeroIdent As String = GridView1.DataKeys(row.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
            Dim nit As String = GridView1.DataKeys(row.RowIndex).Values("NIT").ToString().Trim()
            Dim remoteDirOrigen As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{numeroIdent}"
            Dim remoteDirDestino As String = $"{nit}/{numeroIdent}"
            Dim nombreArchivoUnido As String = $"{numRadicacion}.pdf"
            Try
                Dim dirOrigen = share.GetDirectoryClient(remoteDirOrigen)
                If Not dirOrigen.Exists().Value Then Continue For
                Dim pdfStreams As New List(Of MemoryStream)
                For Each item As ShareFileItem In dirOrigen.GetFilesAndDirectories()
                    If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                        Try
                            Dim fileClient = dirOrigen.GetFileClient(item.Name)
                            Using tmp As New MemoryStream()
                                Dim download = fileClient.Download()
                                Using stream As Stream = download.Value.Content
                                    stream.CopyTo(tmp)
                                End Using
                                tmp.Position = 0
                                Dim unlockedBytes As Byte() = DesbloquearPdfConPassword(tmp.ToArray(), numeroIdent)
                                pdfStreams.Add(New MemoryStream(unlockedBytes))
                            End Using
                        Catch ex As Exception
                            Continue For
                        End Try
                    End If
                Next
                If pdfStreams.Count = 0 Then Continue For
                Dim outputDoc As New PdfSharp.Pdf.PdfDocument()
                For Each msStream In pdfStreams
                    Dim input = PdfSharp.Pdf.IO.PdfReader.Open(msStream, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                    For i = 0 To input.PageCount - 1
                        outputDoc.AddPage(input.Pages(i))
                    Next
                Next
                Dim mergedStream As New MemoryStream()
                outputDoc.Save(mergedStream, False)
                mergedStream.Position = 0
                Dim dirDestino = share.GetDirectoryClient(remoteDirDestino)
                If Not dirDestino.Exists().Value Then dirDestino.Create()
                Dim finalFileClient = dirDestino.GetFileClient(nombreArchivoUnido)
                finalFileClient.Create(mergedStream.Length)
                Dim blockSize As Integer = 4 * 1024 * 1024
                Dim buffer(blockSize - 1) As Byte
                Dim bytesRead As Integer
                Dim offset As Long = 0
                Do
                    bytesRead = mergedStream.Read(buffer, 0, blockSize)
                    If bytesRead > 0 Then
                        Using chunkStream As New MemoryStream(buffer, 0, bytesRead)
                            finalFileClient.UploadRange(New HttpRange(offset, bytesRead), chunkStream)
                        End Using
                        offset += bytesRead
                    End If
                Loop While bytesRead > 0
            Catch ex As Exception
                Continue For
            End Try
        Next
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Proceso completado.');", True)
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
                     "ERROR", If(HttpContext.Current?.Session("usuario"), "SYSTEM"), "DesbloquearPDF", password)
            Throw New Exception($"Contraseña incorrecta o PDF corrupto", ex)
        End Try
    End Function


    Protected Sub btnDescargarPdfs_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarPdfs.Click
        Try
            Dim fechaIniSelec As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
                reportarAdvertencia("Debe ingresar una fecha válida.")
                Return
            End If

            Dim fechaCarpeta As String = fechaIniSelec.ToString("yyyyMMdd")
            Dim remoteDir As String = $"PROCESOS_RADICACION/{NIT_QUALA}/{fechaCarpeta}"

            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dirRaiz As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)

            If Not dirRaiz.Exists().Value Then
                reportarAdvertencia($"No existe la carpeta en Azure: {remoteDir}")
                Return
            End If

            ' Carpeta temporal única por descarga
            Dim carpetaServidor As String = Server.MapPath("~/TempPdfs/")
            If Not Directory.Exists(carpetaServidor) Then Directory.CreateDirectory(carpetaServidor)
            Dim rutaBaseLocal As String = Path.Combine(carpetaServidor, fechaCarpeta & "_" & Guid.NewGuid().ToString("N").Substring(0, 8))
            Directory.CreateDirectory(rutaBaseLocal)

            Dim totalArchivos As Integer = 0
            Dim errores As New List(Of String)

            ' 1. Descargar los PDFs de Azure (ya vienen filtrados por NIT en la ruta)
            DescargarCarpetaAzure(dirRaiz, rutaBaseLocal, totalArchivos, errores)

            ' 2. Generar y guardar el CSV de la tabla RADICACIONES_RESULTADO_CARGA (filtrado por fecha + NIT)
            Try
                Dim rutaCsv As String = Path.Combine(rutaBaseLocal, $"Quala_{fechaCarpeta}.csv")

                ' Consulta filtrada por fecha de recepción y NIT
                Dim sqlCsv As String = "SELECT NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECRECEMP, FECHA_RECEPCION, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, TRAMITE, DOCUMENTO_ANEXO, TOTAL_DOCUMENTOS_ENTREGADOS, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, TXTNUMINCEPS, FLGREL, FECCAU, VALINC FROM RADICACIONES_RESULTADO_CARGA WHERE CONVERT(DATE, FECHA_RECEPCION) = @fecha AND NIT = @nit"

                Dim pCsv As New List(Of SqlParameter) From {
                New SqlParameter("@fecha", fechaIniSelec.ToString("yyyy-MM-dd")),
                New SqlParameter("@nit", NIT_QUALA)
            }

                Dim dsCsv As DataSet = cls.CrearDSParametros(sqlCsv, pCsv)

                If dsCsv Is Nothing OrElse dsCsv.Tables.Count = 0 OrElse dsCsv.Tables(0).Rows.Count = 0 Then
                    errores.Add($"No se encontraron registros en RADICACIONES_RESULTADO_CARGA para NIT {NIT_QUALA} en la fecha {fechaIniSelec:yyyy-MM-dd}.")
                Else
                    Dim sbCsv As New System.Text.StringBuilder()

                    ' Encabezados exactos
                    Dim headers As String = "NO_RADICACION;NIT;NUMERO_IDENTIFICACION;FECRECEMP;FECHA_RECEPCION;FECHA_INICIO_INCAPACIDAD;FECHA_FIN_INCAPACIDAD;DIAS_INCAPACIDAD;DIAGNOSTICO;ORIGEN_ENFERMEDAD;TIPO_CONTINGENCIA;TIPO_ATENCION;TRAMITE;DOCUMENTO_ANEXO;TOTAL_DOCUMENTOS_ENTREGADOS;OBSERV;TXTMEDNUMIDE;TXTMEDNOM;TXTMEDRM;TXTMEDTELCTO;TXTNUMINCEPS;FLGREL;FECCAU;VALINC"
                    sbCsv.AppendLine(headers)

                    ' Filas
                    For Each row As DataRow In dsCsv.Tables(0).Rows
                        Dim sbFila As New System.Text.StringBuilder()

                        ' Formatear las fechas a yyyyMMdd
                        Dim fecRec As String = If(row.IsNull("FECRECEMP"), "", Convert.ToDateTime(row("FECRECEMP")).ToString("yyyyMMdd"))
                        Dim fecRecep As String = If(row.IsNull("FECHA_RECEPCION"), "", Convert.ToDateTime(row("FECHA_RECEPCION")).ToString("yyyyMMdd"))
                        Dim fecIni As String = If(row.IsNull("FECHA_INICIO_INCAPACIDAD"), "", Convert.ToDateTime(row("FECHA_INICIO_INCAPACIDAD")).ToString("yyyyMMdd"))
                        Dim fecFin As String = If(row.IsNull("FECHA_FIN_INCAPACIDAD"), "", Convert.ToDateTime(row("FECHA_FIN_INCAPACIDAD")).ToString("yyyyMMdd"))
                        Dim fecCau As String = If(row.IsNull("FECCAU"), "", Convert.ToDateTime(row("FECCAU")).ToString("yyyyMMdd"))

                        ' Armar la línea
                        sbFila.Append(EscapeCsvField(row("NO_RADICACION").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("NIT").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("NUMERO_IDENTIFICACION").ToString())).Append(";")
                        sbFila.Append(fecRec).Append(";")
                        sbFila.Append(fecRecep).Append(";")
                        sbFila.Append(fecIni).Append(";")
                        sbFila.Append(fecFin).Append(";")
                        sbFila.Append(EscapeCsvField(row("DIAS_INCAPACIDAD").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("DIAGNOSTICO").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("ORIGEN_ENFERMEDAD").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("TIPO_CONTINGENCIA").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("TIPO_ATENCION").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("TRAMITE").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("DOCUMENTO_ANEXO").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("TOTAL_DOCUMENTOS_ENTREGADOS").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("OBSERV").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("TXTMEDNUMIDE").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("TXTMEDNOM").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("TXTMEDRM").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("TXTMEDTELCTO").ToString())).Append(";")
                        sbFila.Append(EscapeCsvField(row("TXTNUMINCEPS").ToString())).Append(";")

                        sbFila.Append(EscapeCsvField(row("FLGREL").ToString())).Append(";")
                        sbFila.Append(fecCau).Append(";")
                        sbFila.Append(EscapeCsvField(row("VALINC").ToString()))

                        sbCsv.AppendLine(sbFila.ToString())
                    Next

                    ' Guardar con BOM UTF-8
                    File.WriteAllText(rutaCsv, sbCsv.ToString(), New System.Text.UTF8Encoding(True))
                    totalArchivos += 1
                End If
            Catch exCsv As Exception
                errores.Add($"Error generando CSV: {exCsv.Message}")
            End Try

            If totalArchivos = 0 Then
                Try : Directory.Delete(rutaBaseLocal, True) : Catch : End Try
                reportarAdvertencia("La carpeta existe pero no contiene archivos." &
                            If(errores.Count > 0, "<br/>" & String.Join("<br/>", errores), ""))
                Return
            End If

            If errores.Count > 0 Then
                File.WriteAllLines(Path.Combine(rutaBaseLocal, "errores.txt"), errores, New System.Text.UTF8Encoding(True))
            End If

            ' 3. Comprimir todo en el ZIP
            Dim zipPath As String = rutaBaseLocal & ".zip"
            If File.Exists(zipPath) Then File.Delete(zipPath)
            ZipFile.CreateFromDirectory(rutaBaseLocal, zipPath, CompressionLevel.Fastest, False)

            Dim zipBytes As Byte() = File.ReadAllBytes(zipPath)
            Try
                Directory.Delete(rutaBaseLocal, True)
                File.Delete(zipPath)
            Catch
            End Try
            Response.Clear()
            Response.Buffer = True
            Response.ContentType = "application/zip"
            Response.AddHeader("Content-Disposition", $"attachment; filename={fechaCarpeta}.zip")
            Response.AddHeader("Content-Length", zipBytes.Length.ToString())
            Response.BinaryWrite(zipBytes)
            Response.Flush()
            Response.SuppressContent = True
            HttpContext.Current.ApplicationInstance.CompleteRequest()

        Catch exAbort As System.Threading.ThreadAbortException
            ' Normal al terminar la respuesta
        Catch ex As Exception
            reportarError($"Error general: {ex.Message}")
            RegistrarLog(ex.ToString(), "ERROR", Session("usuario"), "DescargarPdfs", "")
        End Try
    End Sub
    Private Sub DescargarCarpetaAzure(dirAzure As ShareDirectoryClient,
                                  rutaLocal As String,
                                  ByRef totalArchivos As Integer,
                                  errores As List(Of String))
        If Not Directory.Exists(rutaLocal) Then Directory.CreateDirectory(rutaLocal)

        For Each item As ShareFileItem In dirAzure.GetFilesAndDirectories()
            If item.IsDirectory Then
                DescargarCarpetaAzure(dirAzure.GetSubdirectoryClient(item.Name),
                                  Path.Combine(rutaLocal, item.Name),
                                  totalArchivos, errores)
            Else
                Try
                    Dim fileClient = dirAzure.GetFileClient(item.Name)
                    Dim destino As String = Path.Combine(rutaLocal, item.Name)
                    Using fs As New FileStream(destino, FileMode.Create, FileAccess.Write)
                        Using stream As Stream = fileClient.Download().Value.Content
                            stream.CopyTo(fs)
                        End Using
                    End Using
                    totalArchivos += 1
                Catch ex As Exception
                    errores.Add($"Error descargando {item.Name}: {ex.Message}")
                End Try
            End If
        Next
    End Sub

    Private Function EscapeCsvField(campo As String) As String
        If String.IsNullOrEmpty(campo) Then Return ""
        Dim escapado As String = campo.Replace("""", """""")
        If escapado.Contains(";") OrElse escapado.Contains("""") OrElse escapado.Contains(vbCrLf) OrElse escapado.Contains(vbLf) Then
            escapado = """" & escapado & """"
        End If
        Return escapado
    End Function

    Private Function DesbloquearPdfParaFusion(pdfBytes As Byte(), password As String, nombreArchivo As String) As Byte()
        Try
            Using msTest As New MemoryStream(pdfBytes)
                Dim testReader As New iText.Kernel.Pdf.PdfReader(msTest)
                Using testDoc As New iText.Kernel.Pdf.PdfDocument(testReader)
                    If Not testDoc.GetReader().IsEncrypted() Then Return pdfBytes
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Método 1 (test apertura normal) falló para {nombreArchivo}: {ex.Message} | StackTrace: {ex.StackTrace}",
                     "WARNING", Session("usuario"), "DesbloquearPDF", password)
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
                                For i = 1 To pdfDoc.GetNumberOfPages()
                                    pdfDoc.GetPage(i).GetResources()
                                Next
                            End Using
                        End Using
                        Return msOutput.ToArray()
                    End Using
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Método 2 (password={password}) falló para {nombreArchivo}: {ex.Message}",
                     "WARNING", Session("usuario"), "DesbloquearPDF", password)
        End Try
        Try
            Using msInput As New MemoryStream(pdfBytes)
                Dim inputDoc = PdfSharp.Pdf.IO.PdfReader.Open(msInput, password, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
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
            RegistrarLog($"Método 3 (PdfSharp, password={password}) falló para {nombreArchivo}: {ex.Message}",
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
                            Using pdfDoc As New iText.Kernel.Pdf.PdfDocument(pdfReader, pdfWriter)
                            End Using
                        End Using
                        Return msOutput.ToArray()
                    End Using
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Método 4 (password vacío) falló para {nombreArchivo}: {ex.Message}",
                     "WARNING", Session("usuario"), "DesbloquearPDF", password)
        End Try

        Try
            Using msInput As New MemoryStream(pdfBytes)
                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                Dim pdfReader As New iText.Kernel.Pdf.PdfReader(msInput, readerProps)
                pdfReader.SetUnethicalReading(True)
                Using msOutput As New MemoryStream()
                    Using pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                        pdfWriter.SetCloseStream(False)
                        Using pdfDoc As New iText.Kernel.Pdf.PdfDocument(pdfReader, pdfWriter)
                        End Using
                    End Using
                    Return msOutput.ToArray()
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Método 5 (lectura tolerante) falló para {nombreArchivo}: {ex.Message}",
                     "WARNING", Session("usuario"), "DesbloquearPDF", password)
        End Try

        Throw New Exception($"No se pudo desbloquear {nombreArchivo} con ningún método disponible")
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

    Private Sub RecargarGridTrasRevalidacion(fechaIni As Date, fechaFin As Date)
        Try
            CargarGridFormularios(fechaIni, fechaFin, NIT_QUALA)
            Dim dtGrid As DataTable = TryCast(Session("DatosGrid"), DataTable)
            If dtGrid IsNot Nothing Then
                btnCargar.Visible = (dtGrid.Select("ESTADO_CARGA = 'OK'").Length > 0)
            Else
                btnCargar.Visible = False
            End If
            UpdatePanelProceso.Update()
        Catch ex As Exception
            RegistrarLog($"Error RecargarGridTrasRevalidacion: {ex.Message}", "ERROR",
                     If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SISTEMA"),
                     "ActualizarEstado", "")
        End Try
    End Sub

    Protected Sub btnActualizar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles imgbttActualizar_Click.Click
        Try
            Dim numRadicacion As String = ""
            Dim numeroIdentificacion As String = ""
            Dim nitEmpresa As String = ""

            ' 1) Tomar el registro seleccionado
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

            ' 2) Consultar el registro en RADICACIONES_RESULTADO_CARGA
            sql = $"SELECT ESTADO_CARGA, DIAGNOSTICO, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, " &
              $"       DIAS_INCAPACIDAD, FECHA_RECEPCION " &
              $"FROM {database}..RADICACIONES_RESULTADO_CARGA " &
              $"WHERE LTRIM(RTRIM(NO_RADICACION)) = '{numRadicacion}' " &
              $"  AND LTRIM(RTRIM(NUMERO_IDENTIFICACION)) = '{numeroIdentificacion}'"
            ds = cls.CrearDS(sql)

            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontró la radicación.")
                Exit Sub
            End If

            Dim dataRow As DataRow = ds.Tables(0).Rows(0)
            Dim estado As String = dataRow("ESTADO_CARGA").ToString().Trim()
            Dim diagnostico As String = dataRow("DIAGNOSTICO").ToString().Trim()

            ' *** RANGO PARA RECARGAR EL GRID SIN DEPENDER DE LOS TEXTBOX ***
            Dim fechaIniSelec As Date
            Dim fechaFinSelec As Date

            ' Prioridad 1: rango guardado cuando se cargó el grid
            If ViewState("GridFechaDesde") IsNot Nothing AndAlso
           ViewState("GridFechaHasta") IsNot Nothing AndAlso
           Date.TryParse(ViewState("GridFechaDesde").ToString(), fechaIniSelec) AndAlso
           Date.TryParse(ViewState("GridFechaHasta").ToString(), fechaFinSelec) Then
                ' usa el rango del grid
                ' Prioridad 2: los textbox
            ElseIf Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
                If Not Date.TryParse(txtFecHasta.Text, fechaFinSelec) Then fechaFinSelec = fechaIniSelec
                ' Prioridad 3: la fecha de recepción del propio registro
            Else
                If Not Date.TryParse(dataRow("FECHA_RECEPCION").ToString(), fechaIniSelec) Then
                    reportarError("No se pudo determinar la fecha para recargar el grid.")
                    Exit Sub
                End If
                fechaFinSelec = fechaIniSelec
            End If

            ' 3) EMPLEADO NO EXISTE -> revalidar
            If estado = "Empleado no existe" Then

                dsDos = cls.CrearDS(
                $"SELECT * FROM EMPLEADO " &
                $"WHERE LTRIM(RTRIM(CONVERT(VARCHAR(20), NUMERO_IDENTIFICACION))) = '{numeroIdentificacion}' " &
                $"  AND LTRIM(RTRIM(CONVERT(VARCHAR(20), NIT_EMPRESA))) = '{nitEmpresa}'")

                If dsDos IsNot Nothing AndAlso dsDos.Tables.Count > 0 AndAlso dsDos.Tables(0).Rows.Count > 0 Then
                    Using conn As New SqlConnection(databaseO)
                        conn.Open()
                        ActualizarEstadoCargaSai(numRadicacion, numeroIdentificacion, nitEmpresa, conn, fechaIniSelec)
                    End Using
                    reportarExito($"Empleado encontrado. Estado re-validado para radicación {numRadicacion}")
                    RecargarGridTrasRevalidacion(fechaIniSelec, fechaFinSelec)
                    RegistrarLog($"Empleado encontrado, estado re-validado para {numRadicacion}", "INFO",
                             If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SISTEMA"),
                             "ActualizarEstado", numRadicacion)
                Else
                    reportarAdvertencia($"El empleado {numeroIdentificacion} aún no existe en el sistema")
                End If

                ' 4) DIAGNOSTICO NO EXISTE -> revalidar
            ElseIf estado = "Diagnostico no existe" Then

                dsDos = cls.CrearDS(
                $"SELECT * FROM DIAGNOSTICOS " &
                $"WHERE LTRIM(RTRIM(DIAGNOSTICO)) = '{diagnostico}'")

                If dsDos IsNot Nothing AndAlso dsDos.Tables.Count > 0 AndAlso dsDos.Tables(0).Rows.Count > 0 Then
                    Using conn As New SqlConnection(databaseO)
                        conn.Open()
                        ActualizarEstadoCargaSai(numRadicacion, numeroIdentificacion, nitEmpresa, conn, fechaIniSelec)
                    End Using
                    reportarExito($"Diagnóstico {diagnostico} encontrado. Estado re-validado para {numRadicacion}")
                    RecargarGridTrasRevalidacion(fechaIniSelec, fechaFinSelec)
                    RegistrarLog($"Diagnóstico validado para {numRadicacion}", "INFO",
                             If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SISTEMA"),
                             "ActualizarEstado", numRadicacion)
                Else
                    reportarAdvertencia($"El diagnóstico {diagnostico} aún no existe en el sistema")
                End If

                ' 5) DIAS INCORRECTOS -> revalidar
            ElseIf estado = "Dias incorrectos" Then

                Dim fechaInicioValid As Date
                Dim fechaFinalValid As Date

                If Not Date.TryParse(dataRow("FECHA_INICIO_INCAPACIDAD").ToString(), fechaInicioValid) OrElse
               Not Date.TryParse(dataRow("FECHA_FIN_INCAPACIDAD").ToString(), fechaFinalValid) Then
                    reportarError("No se pudieron leer las fechas del registro.")
                    Exit Sub
                End If

                Dim diasRegistrados As Integer = 0
                Integer.TryParse(dataRow("DIAS_INCAPACIDAD").ToString(), diasRegistrados)
                Dim diferenciaEnDias As Integer = (fechaFinalValid - fechaInicioValid).Days + 1

                If diferenciaEnDias = diasRegistrados Then
                    Using conn As New SqlConnection(databaseO)
                        conn.Open()
                        ActualizarEstadoCargaSai(numRadicacion, numeroIdentificacion, nitEmpresa, conn, fechaIniSelec)
                    End Using
                    reportarExito($"Días correctos ({diferenciaEnDias} días). Estado re-validado para {numRadicacion}")
                    RecargarGridTrasRevalidacion(fechaIniSelec, fechaFinSelec)
                    RegistrarLog($"Re-validación días para {numRadicacion}", "INFO",
                             If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SISTEMA"),
                             "ActualizarEstado", numRadicacion)
                Else
                    reportarAdvertencia($"Los días ({diasRegistrados}) aún no coinciden " &
                                    $"({fechaInicioValid:dd/MM/yyyy} → {fechaFinalValid:dd/MM/yyyy} = {diferenciaEnDias} días).")
                End If

            Else
                reportarAdvertencia($"El estado '{estado}' no requiere re-validación.")
            End If

        Catch ex As Exception
            reportarError("Error al actualizar estado: " & ex.Message)
            RegistrarLog($"Error en btnActualizar_Click: {ex.Message}", "ERROR",
                     If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SISTEMA"),
                     "ActualizarEstado", "")
        End Try
    End Sub
    Protected Sub chkSelectAll_CheckedChanged(sender As Object, e As EventArgs)
        Dim chkAll As CheckBox = CType(sender, CheckBox)
        For Each row As GridViewRow In GridView1.Rows
            If row.RowType = DataControlRowType.DataRow Then
                Dim chk As CheckBox = CType(row.FindControl("chkSeleccionar"), CheckBox)
                chk.Checked = chkAll.Checked
            End If
        Next
    End Sub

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
                        If exito Then
                            registrosEliminados += 1
                            If registroMovido Then registrosMovidos += 1
                        Else
                            erroresEliminacion.Add($"{registro("NoRadicacion")} ({registro("NumeroIdent")}) - {mensaje}")
                        End If
                    Else
                        erroresEliminacion.Add($"{registro("NoRadicacion")} - No se obtuvo respuesta del SP")
                    End If
                Catch ex As Exception
                    erroresEliminacion.Add($"{registro("NoRadicacion")} - Error: {ex.Message}")
                End Try
            Next
            If registrosEliminados > 0 Then
                Dim fechaIniSelec As Date = CDate(txtFecDesde.Text)
                Dim fechaFinSelec As Date = CDate(txtFecHasta.Text)
                CargarGridFormularios(fechaIniSelec, fechaFinSelec, NIT_QUALA)
            End If
            If registrosEliminados > 0 Then
                Dim msg As New System.Text.StringBuilder()
                msg.AppendLine($" {registrosEliminados} registro(s) eliminado(s) correctamente.")
                If registrosMovidos > 0 Then msg.AppendLine($" {registrosMovidos} movido(s) a RADICACIONES_REPETIDAS.")
                If erroresEliminacion.Count > 0 Then
                    msg.AppendLine("<br/><br/> Errores:<br/>" & String.Join("<br/>", erroresEliminacion))
                    reportarAdvertencia(msg.ToString())
                Else
                    reportarExito(msg.ToString())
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
                If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then codemp = dt.Rows(0)("CODEMP").ToString().Trim()
                Session("cc") = cc
                Session("nit") = nit
                Session("empresa") = codemp
                Response.Redirect("~/RegistrarEmpleados.aspx?cargaIncap=DesdeGestor", False)
            Else
                reportarAdvertencia($"El registro tiene estado '{estadoCarga}'. Solo aplica para 'Empleado no existe'.")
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
            If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then codemp = dt.Rows(0)("CODEMP").ToString().Trim()
            Session("empresa") = codemp
            Session("estadoCarga") = estadoCarga
            Session("numRadicado") = numRadicado
            Session("numIdent") = cc
            If estadoCarga.ToUpper() = "ORIGININCON" Or estadoCarga = "contingenciaIncon" Or estadoCarga = "atencionIncon" Or estadoCarga = "tramiteIncon" Then
                Response.Redirect("~/RegistrarTipoAusencia.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub imgbttValidaPosibleExiste_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = DirectCast(sender, ImageButton)
            Dim celda As TableCell = DirectCast(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = DirectCast(celda.Parent, GridViewRow)
            Dim estadoCarga As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("ESTADO_CARGA").ToString().Trim()
            If estadoCarga.ToUpper() = "POSIBLE EXISTE" Then
                Dim cc As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim ID As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("ID").ToString().Trim()
                Dim diasInc As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("DIAS_INCAPACIDAD").ToString().Trim()
                Dim diagnos As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("DIAGNOSTICO").ToString().Trim()
                Dim nit As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NIT").ToString().Trim()
                Dim fecIniRaw As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("FECHA_INICIO_INCAPACIDAD").ToString().Trim()
                Dim fecIni As String = fecIniRaw
                Dim fechaParsed As DateTime
                If DateTime.TryParse(fecIniRaw, fechaParsed) Then fecIni = fechaParsed.ToString("dd/MM/yyyy")
                sql = $"SELECT CODEMP FROM EMPRESAS WHERE NIT='{nit}'"
                Dim dt As DataTable = cls.CargarDT(sql)
                Dim codemp As String = ""
                If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then codemp = dt.Rows(0)("CODEMP").ToString().Trim()
                Session("empresa") = codemp
                Session("id") = ID
                Session("cc") = cc
                Session("fecIni") = fecIni
                Session("diasInc") = diasInc
                Session("diagnos") = diagnos
                Response.Redirect("~/RegistrarValPosibleExiste.aspx", False)
            Else
                reportarAdvertencia($"El registro tiene estado '{estadoCarga}'. Solo aplica para 'Posible existe'.")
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
            If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then codemp = dt.Rows(0)("CODEMP").ToString().Trim()
            Session("empresa") = codemp
            Session("id") = ID
            Session("noRadicado") = NO_RADICACION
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
            If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then codemp = dt.Rows(0)("CODEMP").ToString().Trim()
            Session("empresa") = codemp
            If estadoCarga = "Diagnostico no existe" Then
                Session("numeroRadicado") = NO_RADICACION
                Response.Redirect("~/RegistrarAjusteDiagnostico.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub imgbttEnviarCorreo_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = DirectCast(sender, ImageButton)
            Dim celda As TableCell = DirectCast(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = DirectCast(celda.Parent, GridViewRow)

            Dim noRad As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NO_RADICACION").ToString().Trim()
            Dim numIdent As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()

            hfCorreoNoRadicacion.Value = noRad
            hfCorreoNumIdent.Value = numIdent
            ViewState("correoNoRad") = noRad
            ViewState("correoNumIdent") = numIdent
            ddlTipoCorreo.SelectedIndex = 0

            Dim js As String =
            $"document.getElementById('{hfCorreoNoRadicacion.ClientID}').value='{noRad.Replace("'", "\'")}';" &
            $"document.getElementById('{hfCorreoNumIdent.ClientID}').value='{numIdent.Replace("'", "\'")}';" &
            "document.getElementById('modalCorreo').style.display='flex';"

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalCorreo", js, True)
        Catch ex As Exception
            reportarError("Error al abrir el correo: " & ex.Message)
        End Try
    End Sub


    ' Busca en la tabla EMPLEADO el nombre (APELLIDOS_NOMBRES) de una cédula. Devuelve "" si no existe.
    Private Function ObtenerNombreQuala(cedula As String) As String
        Try
            Dim ced As String = cedula.Trim()
            If ced = "" Then Return ""

            Using cn As New SqlConnection(databaseO)
                Using cmd As New SqlCommand(
                "SELECT TOP 1 APELLIDOS_NOMBRES FROM EMPLEADO " &
                "WHERE LTRIM(RTRIM(NUMERO_IDENTIFICACION)) = @ced " &
                "AND LTRIM(RTRIM(NIT_EMPRESA)) = @nit", cn)
                    cmd.Parameters.AddWithValue("@ced", ced)
                    cmd.Parameters.AddWithValue("@nit", NIT_QUALA)
                    cn.Open()
                    Dim r As Object = cmd.ExecuteScalar()
                    If r Is Nothing OrElse IsDBNull(r) Then Return ""
                    Return r.ToString().Trim()
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Error obteniendo nombre en EMPLEADO: {ex.Message}", "ERROR", UsuarioSeguro(), "ObtenerNombreQuala", cedula)
            Return ""
        End Try
    End Function
    ' ============================================================
    ' ENVIAR CORREO DESDE EL MODAL
    ' ============================================================
    Protected Async Sub btnEnviarCorreoConfirmar_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim tipo As String = ddlTipoCorreo.SelectedValue
            Dim numIdent As String = hfCorreoNumIdent.Value
            Dim numRad As String = hfCorreoNoRadicacion.Value

            If String.IsNullOrWhiteSpace(numRad) AndAlso ViewState("correoNoRad") IsNot Nothing Then
                numRad = ViewState("correoNoRad").ToString()
            End If
            If String.IsNullOrWhiteSpace(numIdent) AndAlso ViewState("correoNumIdent") IsNot Nothing Then
                numIdent = ViewState("correoNumIdent").ToString()
            End If

            If String.IsNullOrEmpty(tipo) Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alerta", "alert('Debe seleccionar un tipo de correo.');", True)
                Exit Sub
            End If

            ' Validar checklist si es tipo 2
            Dim docsSeleccionados As New List(Of String)
            If tipo = "2" Then
                For Each item As System.Web.UI.WebControls.ListItem In chkListDocumentos.Items
                    If item.Selected Then
                        docsSeleccionados.Add(item.Value)
                    End If
                Next
                If docsSeleccionados.Count = 0 Then
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alerta", "alert('Debe seleccionar al menos un documento pendiente.');", True)
                    Exit Sub
                End If
            End If

            Dim correoDestino As String = "operaciones@foreroconsultores.com"
            Dim nombrePersona As String = ObtenerNombreQuala(numIdent)
            Dim asunto As String = $"Gestión de Incapacidad - QUALA - CC {numIdent}"
            If Not String.IsNullOrWhiteSpace(nombrePersona) Then asunto &= $" - {nombrePersona}"
            asunto &= $" - Rad: {numRad}"

            Dim datos = ObtenerDatosIncapacidad(numRad, numIdent)

            ' Ajuste: si no hay fechas, no se envían
            Dim cuerpo As String = ConstruirCorreoHtml(tipo, numRad, datos.Ini, datos.Fin, datos.Dias, docsSeleccionados)

            Await EnviarCorreoGraph(correoDestino, asunto, cuerpo)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "cerrarModalCorreo",
            "document.getElementById('modalCorreo').style.display='none'; alert('Correo enviado exitosamente a Operaciones');", True)

        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alerta", $"alert('Error enviando correo: {ex.Message.Replace("'", "\'")}');", True)
        End Try
    End Sub

    ' ============================================================
    ' PLANTILLAS CORREGIDAS
    ' ============================================================
    Private Function ConstruirCorreoHtml(tipo As String, numRad As String,
                                     fIni As Date?, fFin As Date?, dias As Integer,
                                     docsSeleccionados As List(Of String)) As String
        Dim c As New System.Text.StringBuilder()
        Dim saludo As String = "Buen día estimado colaborador,"
        Dim agradece As Boolean = True
        Dim fechaInline As String = ""
        If fIni.HasValue AndAlso fFin.HasValue Then
            fechaInline = $" de fecha <strong>{fIni.Value:dd/MM/yyyy}</strong> al <strong>{fFin.Value:dd/MM/yyyy}</strong> por <strong>{dias} {If(dias = 1, "día", "días")}</strong>"
        End If

        Select Case tipo
            Case "1" ' La incapacidad cumple con los requisitos
                agradece = True
                c.Append(HtmlP("Deseo que tenga un buen día, le confirmo el recibido de su incapacidad" & fechaInline & ", con la documentación para el trámite, se procede a radicar en el sistema y en la entidad de seguridad social correspondiente, en caso de presentar alguna novedad, me comunicare nuevamente con usted."))

            Case "2" ' La incapacidad no cumple con los requisitos
                agradece = True
                c.Append(HtmlP("Deseo que tenga un buen día, le confirmo el recibido de su incapacidad quedando pendiente la siguiente documentación para el trámite:"))

                Dim itemsLista As New List(Of String)
                For Each doc In docsSeleccionados
                    itemsLista.Add(doc)
                Next
                c.Append(HtmlLista(itemsLista))

                If fIni.HasValue AndAlso fFin.HasValue Then
                    c.Append(HtmlP($"Fechas = {fIni.Value:dd.MM.yyyy} al {fFin.Value:dd.MM.yyyy} = {dias} día" & If(dias = 1, "", "s")))
                End If

            Case "3" ' Incapacidad no cumple Decreto 1427
                agradece = True
                c.Append(HtmlP("Deseo que tenga un buen día, le informamos que su incapacidad no cumple con los requisitos establecidos en el <strong>Decreto 1427 de 2022</strong>."))
                c.Append(HtmlP("Por favor, revise la documentación y vuelva a enviarla asegurando que cumpla con todos los requisitos legales."))

            Case Else
                c.Append(HtmlP("Se ha recibido su solicitud."))
        End Select

        Dim cierre As String = ""
        If agradece Then cierre = HtmlP("Agradezco su colaboración,")

        Dim sb As New System.Text.StringBuilder()
        sb.Append("<!DOCTYPE html><html lang=""es""><head><meta charset=""utf-8"">")
        sb.Append("<meta name=""viewport"" content=""width=device-width,initial-scale=1""></head>")
        sb.Append("<body style=""margin:0;padding:0;background:#F3F6FA;font-family:'Segoe UI',Calibri,Arial,sans-serif;"">")
        sb.Append("<table role=""presentation"" width=""100%"" cellpadding=""0"" cellspacing=""0"" border=""0"" style=""background:#F3F6FA;""><tr><td align=""center"" style=""padding:24px 12px;"">")
        sb.Append("<table role=""presentation"" width=""640"" cellpadding=""0"" cellspacing=""0"" border=""0"" style=""width:100%;max-width:640px;background:#FFFFFF;border-radius:8px;overflow:hidden;border:1px solid #DDE6EF;"">")

        sb.Append($"<tr><td style=""background:{COLOR_AZUL};padding:22px 28px;"">")
        sb.Append("<div style=""font-size:22px;font-weight:bold;color:#FFFFFF;"">Incapacidades Quala</div>")
        sb.Append("<div style=""font-size:13px;color:#D6E8F7;margin-top:2px;"">Gestión de incapacidades</div>")
        sb.Append("</td></tr>")
        sb.Append($"<tr><td style=""background:{COLOR_AZUL_OSCURO};height:4px;line-height:4px;font-size:0;"">&nbsp;</td></tr>")

        sb.Append("<tr><td style=""padding:28px 28px 8px 28px;"">")
        sb.Append(HtmlP($"<strong>{H(saludo)}</strong>"))
        sb.Append(c.ToString())
        sb.Append(cierre)
        sb.Append("</td></tr>")

        sb.Append("<tr><td style=""padding:0 28px 28px 28px;"">")
        sb.Append($"<table role=""presentation"" cellpadding=""0"" cellspacing=""0"" border=""0""><tr><td style=""border-top:2px solid {COLOR_AZUL};padding-top:12px;"">")
        sb.Append($"<div style=""font-size:15px;color:{COLOR_TEXTO};"">Cordialmente,</div>")
        sb.Append($"<div style=""font-size:15px;font-weight:bold;color:{COLOR_AZUL_OSCURO};margin-top:2px;"">Incapacidades Quala</div>")
        sb.Append("</td></tr></table></td></tr>")

        sb.Append("<tr><td style=""background:#F7F9FC;padding:14px 28px;border-top:1px solid #E5ECF3;"">")
        sb.Append("<div style=""font-size:11px;line-height:1.5;color:#8A96A3;"">Este correo es exclusivo para la recepción y gestión de incapacidades de los trabajadores de la empresa QUALA.</div>")
        sb.Append("</td></tr>")

        sb.Append("</table></td></tr></table></body></html>")
        Return sb.ToString()
    End Function

    Private Function ExistenRegistrosParaFecha(fecha As Date) As Boolean
        Using cn As New SqlConnection(databaseO)
            Using cmd As New SqlCommand(
            "SELECT COUNT(*) FROM RADICACIONES_RESULTADO_CARGA " &
            "WHERE CONVERT(DATE, FECHA_RECEPCION) = @fecha AND NIT = @nit", cn)
                cmd.Parameters.AddWithValue("@fecha", fecha.Date)
                cmd.Parameters.AddWithValue("@nit", NIT_QUALA)
                cn.Open()
                Return Convert.ToInt32(cmd.ExecuteScalar()) > 0
            End Using
        End Using
    End Function

    ' ============================================================
    ' DATOS DE LA INCAPACIDAD PARA EL CORREO
    ' ============================================================
    Private Function ObtenerDatosIncapacidad(noRad As String, numIdent As String) _
        As (Ini As Date?, Fin As Date?, Dias As Integer)
        Dim ini As Date? = Nothing
        Dim fin As Date? = Nothing
        Dim dias As Integer = 0
        Try
            Using conn As New SqlConnection(databaseO)
                conn.Open()
                Dim q As String =
                "SELECT TOP 1 FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD " &
                "FROM RADICACIONES_RESULTADO_CARGA " &
                "WHERE NO_RADICACION = @noRad AND NUMERO_IDENTIFICACION = @ident AND NIT = @nit"
                Using cmd As New SqlCommand(q, conn)
                    cmd.Parameters.AddWithValue("@noRad", noRad)
                    cmd.Parameters.AddWithValue("@ident", numIdent)
                    cmd.Parameters.AddWithValue("@nit", NIT_QUALA)
                    Using rdr = cmd.ExecuteReader()
                        If rdr.Read() Then
                            Dim d As Date
                            If Date.TryParse(rdr("FECHA_INICIO_INCAPACIDAD").ToString(), d) Then ini = d
                            If Date.TryParse(rdr("FECHA_FIN_INCAPACIDAD").ToString(), d) Then fin = d
                            Integer.TryParse(rdr("DIAS_INCAPACIDAD").ToString(), dias)
                        End If
                    End Using
                End Using
            End Using
            If dias <= 0 AndAlso ini.HasValue AndAlso fin.HasValue Then
                dias = (fin.Value - ini.Value).Days + 1
            End If
        Catch ex As Exception
            RegistrarLog($"Error consultando datos para correo: {ex.Message}", "ERROR",
                     Session("usuario"), "ObtenerDatosIncapacidad", noRad)
        End Try
        Return (ini, fin, dias)
    End Function

    ' ============================================================
    ' HELPERS HTML
    ' ============================================================
    Private Const COLOR_AZUL As String = "#0070C0"
    Private Const COLOR_AZUL_OSCURO As String = "#004E8C"
    Private Const COLOR_TEXTO As String = "#333333"

    Private Function HtmlP(textoHtml As String) As String
        Return $"<p style=""margin:0 0 16px 0;font-size:15px;line-height:1.6;color:{COLOR_TEXTO};"">{textoHtml}</p>"
    End Function

    Private Function HtmlLista(items As IEnumerable(Of String), Optional numerada As Boolean = False) As String
        Dim tag As String = If(numerada, "ol", "ul")
        Dim sb As New System.Text.StringBuilder()
        sb.Append($"<{tag} style=""margin:0 0 16px 0;padding-left:22px;font-size:15px;line-height:1.6;color:{COLOR_TEXTO};"">")
        For Each it In items
            sb.Append($"<li style=""margin-bottom:6px;"">{it}</li>")
        Next
        sb.Append($"</{tag}>")
        Return sb.ToString()
    End Function

    Private Function HtmlCaja(titulo As String, contenidoHtml As String) As String
        Return $"<table role=""presentation"" width=""100%"" cellpadding=""0"" cellspacing=""0"" border=""0"" style=""margin:0 0 18px 0;"">" &
           $"<tr><td style=""background:#EAF3FB;border-left:4px solid {COLOR_AZUL};padding:14px 18px;"">" &
           $"<div style=""font-size:13px;font-weight:bold;color:{COLOR_AZUL_OSCURO};text-transform:uppercase;letter-spacing:.5px;margin-bottom:8px;"">{titulo}</div>" &
           contenidoHtml &
           "</td></tr></table>"
    End Function

    Private Function HtmlTarjetaFechas(numRad As String, fIni As Date?, fFin As Date?, dias As Integer) As String
        If Not fIni.HasValue OrElse Not fFin.HasValue Then Return ""
        Dim lbl As String = "font-size:11px;color:#6B7785;text-transform:uppercase;letter-spacing:.5px;padding-bottom:4px;"
        Dim val As String = $"font-size:16px;font-weight:bold;color:{COLOR_AZUL_OSCURO};"
        Dim diasTxt As String = dias.ToString() & If(dias = 1, " día", " días")

        Return $"<table role=""presentation"" width=""100%"" cellpadding=""0"" cellspacing=""0"" border=""0"" style=""margin:0 0 18px 0;border:1px solid #D5E3F1;border-radius:6px;"">" &
           "<tr>" &
           $"<td style=""padding:12px 16px;border-right:1px solid #D5E3F1;""><div style=""{lbl}"">Radicación</div><div style=""{val}"">{H(numRad)}</div></td>" &
           $"<td style=""padding:12px 16px;border-right:1px solid #D5E3F1;""><div style=""{lbl}"">Fecha inicio</div><div style=""{val}"">{fIni.Value:dd/MM/yyyy}</div></td>" &
           $"<td style=""padding:12px 16px;border-right:1px solid #D5E3F1;""><div style=""{lbl}"">Fecha fin</div><div style=""{val}"">{fFin.Value:dd/MM/yyyy}</div></td>" &
           $"<td style=""padding:12px 16px;""><div style=""{lbl}"">Duración</div><div style=""{val}"">{diasTxt}</div></td>" &
           "</tr></table>"
    End Function

    Private Function H(s As String) As String
        Return System.Web.HttpUtility.HtmlEncode(If(s, ""))
    End Function

    ' ============================================================
    ' MÉTODO DE ENVÍO DE CORREO (GRAPH) ORIGINAL
    ' ============================================================
    Private Async Function EnviarCorreoGraph(destinatario As String, asunto As String, cuerpo As String) As Task
        Try
            Dim cfg = Await ObtenerConfiguracionSAI()
            Dim graph As GraphServiceClient = cfg.GraphClient
            Dim correoEmisor As String = cfg.Correo

            Dim message As New Microsoft.Graph.Models.Message()
            message.Subject = asunto
            message.Body = New Microsoft.Graph.Models.ItemBody With {
                .ContentType = Microsoft.Graph.Models.BodyType.Html,
                .Content = cuerpo
            }
            message.ToRecipients = New List(Of Microsoft.Graph.Models.Recipient) From {
                New Microsoft.Graph.Models.Recipient With {
                    .EmailAddress = New Microsoft.Graph.Models.EmailAddress With {
                        .Address = destinatario
                    }
                }
            }

            Dim requestBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
                .Message = message,
                .SaveToSentItems = True
            }

            Await graph.Users(correoEmisor).SendMail.PostAsync(requestBody)

        Catch ex As Exception
            RegistrarLog($"Error enviando correo a {destinatario}: {ex.Message}", "ERROR", Session("usuario"), "EnviarCorreo", destinatario)
            Throw New Exception("No se pudo enviar el correo. " & ex.Message)
        End Try
    End Function

    Private Sub CargarGridFormularios(ByVal fechaIni As Date, ByVal fechaFin As Date, ByVal nit As String)
        Try
            Dim connectionString As String = System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
            Dim dtResultado As New DataTable()
            Using cn As New SqlConnection(connectionString)
                Dim selectResultado As String =
                    "SELECT * FROM RADICACIONES_RESULTADO_CARGA
                     WHERE CONVERT(DATE, FECHA_RECEPCION) BETWEEN @FechaIni AND @FechaFin
                       AND NIT = @NIT
                     ORDER BY NO_RADICACION ASC"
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

    Private Sub MostrarBotones()
        btnCargar.Visible = True
        btnAzure.Visible = True
        btnDescargarPdfs.Visible = True
        imgbttActualizar_Click.Visible = True
        btnEliminar.Visible = True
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
    End Sub

    Private Sub MostrarAdvertencia(mensaje As String)
        imgAdvertencia.Visible = True
        lblAdvertencia.Text = mensaje
        lblAdvertencia.Visible = True
    End Sub

    Private Sub MostrarExito(mensaje As String)
        imgExito.Visible = True
        lblExito.Text = mensaje.Replace(vbCrLf, "<br/>").Replace(vbLf, "<br/>")
        lblExito.Visible = True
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
End Class