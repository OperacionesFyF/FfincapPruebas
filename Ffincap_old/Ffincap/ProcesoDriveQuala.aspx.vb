Imports System.Data.SqlClient
Imports System.IO
Imports System.IO.Compression
Imports System.Net.Http
Imports System.Text.Json
Imports System.Threading.Tasks
Imports Azure
Imports Azure.Identity
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports iText.Kernel.Pdf
Imports Microsoft.Graph
Imports Microsoft.Graph.Models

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

    ' ---- API QUALA ----
    Private Shared ReadOnly httpApi As New HttpClient With {.Timeout = TimeSpan.FromMinutes(5)}
    Private Const API_QUALA_URL As String = "http://localhost:8000/incapacidad/procesar-quala"
    Private Const NIT_QUALA As String = "860074450"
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


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not IsPostBack Then
            OcultarMensajes()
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

            Dim Nit As String = NIT_QUALA
            Dim fechaFormateada As String = fechaIniSelec.ToString("yyyy-MM-dd")
            Dim sql As String = "SELECT COUNT(*) FROM RADICACIONES_RESULTADO_CARGA " &
                        "WHERE FECHA_RECEPCION = '" & fechaFormateada & "' " &
                        "AND NIT='" & Nit & "'"

            ds = cls.CrearDS(sql)
            Dim existeRegistro As Boolean = (ds.Tables(0).Rows.Count > 0 AndAlso CInt(ds.Tables(0).Rows(0)(0)) > 0)

            If existeRegistro Then
                CargarGridFormularios(fechaIniSelec, fechaFinSelec, Nit)
                MostrarBotones()
            Else
                btnDescargarBD.Enabled = False

                Await procesoQuala()

                ' Volver a habilitar el botón al terminar
                btnDescargarBD.Enabled = True
            End If
        Catch ex As Exception
            MostrarAdvertencia("Error al consultar: " & ex.Message)
        Finally
            ' Asegurarnos de que el botón siempre se vuelva a habilitar
            btnDescargarBD.Enabled = True
        End Try
    End Sub

    ' ============================================================
    ' PROCESO QUALA: correos de la carpeta QUALA -> adjuntos -> API -> BD + Azure
    ' ============================================================
    Protected Async Function procesoQuala() As Task
        OcultarMensajes()

        If String.IsNullOrEmpty(txtFecDesde.Text) Then
            MostrarError("Debe ingresar una fecha antes de buscar.")
            Return
        End If

        Dim fechaSeleccionada As Date
        If Not Date.TryParse(txtFecDesde.Text, fechaSeleccionada) Then
            MostrarError("La fecha ingresada no tiene un formato válido.")
            Return
        End If

        Try
            Dim cfg = Await ObtenerConfiguracionSAI()
            Dim graph As GraphServiceClient = cfg.GraphClient
            Dim correo As String = cfg.Correo

            ' --- Carpeta QUALA ---
            Dim carpetas = Await graph.Users(correo).MailFolders.GetAsync(
                Sub(req) req.QueryParameters.Filter = "displayName eq 'QUALA'")
            If carpetas Is Nothing OrElse carpetas.Value Is Nothing OrElse carpetas.Value.Count = 0 Then
                MostrarError("No se encontró la carpeta QUALA en el buzón.")
                Return
            End If
            Dim folderId As String = carpetas.Value(0).Id

            ' --- Rango del día (hora Colombia UTC-5 -> UTC) ---
            Dim iniUtc As DateTime = New DateTimeOffset(fechaSeleccionada.Date, TimeSpan.FromHours(-5)).UtcDateTime
            Dim finUtc As DateTime = iniUtc.AddDays(1)
            Dim inv = Globalization.CultureInfo.InvariantCulture
            Dim filtro As String =
                "receivedDateTime ge " & iniUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", inv) &
                " and receivedDateTime lt " & finUtc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", inv)

            ' --- Todos los correos del día (con paginación) ---
            Dim mensajes As New List(Of Message)()
            Dim pagina = Await graph.Users(correo).MailFolders(folderId).Messages.GetAsync(
                Sub(req)
                    req.QueryParameters.Filter = filtro
                    req.QueryParameters.Select = New String() {"id", "subject", "receivedDateTime", "hasAttachments"}
                    req.QueryParameters.Top = 100
                End Sub)
            While pagina IsNot Nothing
                If pagina.Value IsNot Nothing Then mensajes.AddRange(pagina.Value)
                If String.IsNullOrEmpty(pagina.OdataNextLink) Then Exit While
                pagina = Await graph.Users(correo).MailFolders(folderId).Messages.WithUrl(pagina.OdataNextLink).GetAsync()
            End While

            If mensajes.Count = 0 Then
                MostrarAdvertencia("No se encontraron correos en QUALA para: " & fechaSeleccionada.ToString("dd/MM/yyyy"))
                Return
            End If

            ' --- Azure ---
            Dim fechaCarpeta As String = fechaSeleccionada.ToString("yyyyMMdd")
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            shareClient.CreateIfNotExists()
            Dim dirCreados As New System.Collections.Concurrent.ConcurrentDictionary(Of String, Boolean)(StringComparer.OrdinalIgnoreCase)
            Dim rutaPendientes As String = AZURE_RUTA_BASE & fechaCarpeta & "/PENDIENTES"
            CrearDirectorioAzureSeguro(shareClient, rutaPendientes, dirCreados)

            Dim registros As New List(Of Dictionary(Of String, String))()
            Dim advertencias As New List(Of String)()
            Dim usados As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            Dim totalAdjuntos As Integer = 0

            For Each msg In mensajes
                If Not If(msg.HasAttachments, False) Then Continue For

                Dim adjuntos = Await graph.Users(correo).Messages(msg.Id).Attachments.GetAsync()
                If adjuntos Is Nothing OrElse adjuntos.Value Is Nothing Then Continue For

                For Each adj In adjuntos.Value
                    Dim fa = TryCast(adj, FileAttachment)
                    If fa Is Nothing OrElse fa.ContentBytes Is Nothing Then Continue For
                    If If(fa.IsInline, False) Then Continue For      ' firmas / logos incrustados
                    totalAdjuntos += 1

                    Dim nombre As String = fa.Name
                    Dim bytesOriginal As Byte() = fa.ContentBytes
                    Dim bytesSubir As Byte() = bytesOriginal
                    Dim extSubir As String = Path.GetExtension(nombre)
                    Dim resultados As List(Of Dictionary(Of String, String)) = Nothing

                    Try
                        Using api As JsonDocument = Await LlamarApiQuala(bytesOriginal, nombre, msg.Subject)
                            Dim root As JsonElement = api.RootElement

                            Dim pdfB64 As JsonElement
                            If root.TryGetProperty("pdf_base64", pdfB64) AndAlso pdfB64.ValueKind = JsonValueKind.String Then
                                bytesSubir = Convert.FromBase64String(pdfB64.GetString())   ' siempre PDF
                                extSubir = ".pdf"
                            End If

                            If root.GetProperty("exito").GetBoolean() AndAlso
                               root.GetProperty("registros").GetArrayLength() > 0 Then
                                resultados = New List(Of Dictionary(Of String, String))()
                                For Each r In root.GetProperty("registros").EnumerateArray()
                                    Dim reg = ConstruirRegistroQuala(r, fechaSeleccionada)
                                    If reg IsNot Nothing Then
                                        resultados.Add(reg)
                                    Else
                                        advertencias.Add($"'{nombre}': registro sin cédula o fechas legibles")
                                    End If
                                    For Each adv In r.GetProperty("advertencias").EnumerateArray()
                                        advertencias.Add($"'{nombre}': {adv.GetString()}")
                                    Next
                                Next
                            Else
                                Dim errEl As JsonElement
                                Dim motivo As String = If(root.TryGetProperty("error", errEl) AndAlso errEl.ValueKind = JsonValueKind.String,
                                                          errEl.GetString(), "No es una incapacidad / sin datos")
                                advertencias.Add($"'{nombre}' → PENDIENTES ({motivo})")
                            End If
                        End Using
                    Catch exApi As Exception
                        advertencias.Add($"'{nombre}' → PENDIENTES (error API: {exApi.Message})")
                        RegistrarLog($"Error API QUALA '{nombre}': {exApi.Message}", "ERROR",
                                     Session("usuario"), "procesoQuala", nombre)
                    End Try

                    If resultados Is Nothing OrElse resultados.Count = 0 Then
                        ' Sin datos: se conserva el adjunto original en PENDIENTES
                        Dim nombreSeguro As String = SanearNombreAzure(nombre)
                        SubirArchivoAzureConDirLocal(shareClient, bytesOriginal, rutaPendientes & "/" & nombreSeguro, dirCreados)
                        Continue For
                    End If

                    ' Con datos: /yyyyMMdd/{cedula}/{ult4}{ddMMyy}.pdf (una copia por incapacidad)
                    For Each reg In resultados
                        registros.Add(reg)
                        Dim cedula As String = reg("NUMERO_IDENTIFICACION")
                        Dim rutaEmp As String = AZURE_RUTA_BASE & fechaCarpeta & "/" & cedula
                        CrearDirectorioAzureSeguro(shareClient, rutaEmp, dirCreados)

                        Dim baseNombre As String = reg("1")                      ' NO_RADICACION
                        Dim llave As String = cedula & "/" & baseNombre
                        Dim n As Integer = 0
                        usados.TryGetValue(llave, n)
                        usados(llave) = n + 1
                        Dim nombreFinal As String = If(n = 0, baseNombre & extSubir, $"{baseNombre}_{n + 1}{extSubir}")

                        If Not SubirArchivoAzureConDirLocal(shareClient, bytesSubir, rutaEmp & "/" & nombreFinal, dirCreados) Then
                            advertencias.Add($"Falló la subida de '{nombre}' a {rutaEmp}")
                        End If
                    Next
                Next
            Next

            If totalAdjuntos = 0 Then
                MostrarAdvertencia("Los correos de QUALA de esa fecha no tienen adjuntos.")
                Return
            End If

            If registros.Count > 0 Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "info",
        $"alert('Insertando {registros.Count} registro(s) en la base de datos...');", True)
                InsertarRegistrosSaiBD(registros, fechaSeleccionada)
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "info",
        "alert('La API procesó los PDFs pero no devolvió registros válidos para insertar.');", True)
            End If
            CargarGridFormularios(fechaSeleccionada, fechaSeleccionada, NIT_QUALA)
            MostrarBotones()

            If advertencias.Count > 0 Then
                MostrarAdvertencia(String.Join("<br/>", advertencias))
            Else
                MostrarExito($"Proceso QUALA completado: {mensajes.Count} correo(s), {totalAdjuntos} adjunto(s), {registros.Count} incapacidad(es).")
            End If

        Catch ex As Exception
            MostrarError("Error en el proceso QUALA: " & ex.Message)
            RegistrarLog($"Error procesoQuala: {ex.Message}", "ERROR", Session("usuario"), "procesoQuala", "")
        End Try
    End Function

    Private Async Function LlamarApiQuala(contenido As Byte(), nombre As String, asunto As String) As Task(Of JsonDocument)
        Using form As New MultipartFormDataContent()
            Dim fileContent As New ByteArrayContent(contenido)
            fileContent.Headers.ContentType = New System.Net.Http.Headers.MediaTypeHeaderValue("application/octet-stream")
            form.Add(fileContent, "file", nombre)
            form.Add(New StringContent(If(asunto, "")), "asunto")
            Using resp = Await httpApi.PostAsync(API_QUALA_URL, form)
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

    ''' <summary>Convierte un registro de la API en el diccionario que consume InsertarRegistrosSaiBD.</summary>
    Private Function ConstruirRegistroQuala(r As JsonElement, fechaRecepcion As Date) As Dictionary(Of String, String)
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
        reg("USUARIO_CARGA") = If(Session("usuario")?.ToString(), "SISTEMA")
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
                If dirCreados.TryAdd(rutaAcumulada, True) Then
                    dirActual.CreateIfNotExists()
                End If
            Next
            Return True
        Catch ex As Exception
            RegistrarLog($"Error creando directorio '{rutaDir}': {ex.Message}",
                 "ERROR", Session("usuario"), "CrearDirectorio", rutaDir)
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
                If dirCreados.TryAdd(rutaActual, True) Then
                    dirActual.CreateIfNotExists()
                End If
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
             "ERROR", Session("usuario"), "SubirAzure", rutaBlob)
            Return False
        End Try
    End Function

    ''' <summary>Devuelve el valor del diccionario o un valor por defecto si no existe.</summary>
    Private Function G(reg As Dictionary(Of String, String), clave As String, Optional def As String = "") As String
        Dim v As String = Nothing
        Return If(reg.TryGetValue(clave, v) AndAlso v IsNot Nothing, v, def)
    End Function

    Private Sub InsertarRegistrosSaiBD(registros As List(Of Dictionary(Of String, String)),
                                    fechaSeleccionada As Date)
        If registros.Count = 0 Then Return
        Try
            Using conn As New SqlConnection(databaseO)
                conn.Open()

                Dim radicadosExistentes As New HashSet(Of String)()
                Dim listaRads = String.Join(",",
                registros.Select(Function(r) "'" & r("1").Replace("'", "''") & "'"))
                Using cmd As New SqlCommand(
                $"SELECT NO_RADICACION FROM RADICACIONES_RESULTADO_CARGA " &
                $"WHERE NO_RADICACION IN ({listaRads}) AND NIT='{NIT_QUALA}'", conn)
                    Using rdr = cmd.ExecuteReader()
                        While rdr.Read()
                            radicadosExistentes.Add(rdr(0).ToString())
                        End While
                    End Using
                End Using

                ' Evita duplicados dentro del mismo lote y contra lo ya existente
                Dim vistos As New HashSet(Of String)()
                Dim nuevos = registros.Where(
                    Function(r) Not radicadosExistentes.Contains(r("1")) AndAlso vistos.Add(r("1"))).ToList()
                If nuevos.Count = 0 Then Return

                Dim dt As New DataTable()
                dt.Columns.Add("NO_RADICACION")
                dt.Columns.Add("NIT")
                dt.Columns.Add("NUMERO_IDENTIFICACION")
                dt.Columns.Add("FECRECEMP", GetType(Object))
                dt.Columns.Add("FECHA_RECEPCION", GetType(Object))
                dt.Columns.Add("FECHA_INICIO_INCAPACIDAD", GetType(Object))
                dt.Columns.Add("FECHA_FIN_INCAPACIDAD", GetType(Object))
                dt.Columns.Add("DIAS_INCAPACIDAD", GetType(Integer))
                dt.Columns.Add("DIAGNOSTICO")
                dt.Columns.Add("ORIGEN_ENFERMEDAD")
                dt.Columns.Add("TIPO_CONTINGENCIA")
                dt.Columns.Add("TIPO_ATENCION")
                dt.Columns.Add("TRAMITE")
                dt.Columns.Add("DOCUMENTO_ANEXO")
                dt.Columns.Add("TOTAL_DOCUMENTOS_ENTREGADOS")
                dt.Columns.Add("PRORGA")
                dt.Columns.Add("OBSERV")
                dt.Columns.Add("TXTMEDNUMIDE")
                dt.Columns.Add("TXTMEDNOM")
                dt.Columns.Add("TXTMEDRM")
                dt.Columns.Add("TXTMEDTELCTO")
                dt.Columns.Add("TXTNUMINCEPS")
                dt.Columns.Add("FLGREL")
                dt.Columns.Add("FECCAU", GetType(Object))
                dt.Columns.Add("VALINC", GetType(Decimal))
                dt.Columns.Add("ESTADO_CARGA")
                dt.Columns.Add("USUARIO_CARGA")
                dt.Columns.Add("FECUSUARIOCARGA", GetType(DateTime))
                For Each reg In nuevos
                    Dim diasVal As Integer = 0
                    Integer.TryParse(reg("DIAS_INCAPACIDAD"), diasVal)
                    dt.Rows.Add(
                        reg("1"), reg("NIT"), reg("NUMERO_IDENTIFICACION"),
                        ConvertirFechaSQL(reg("FECRECEMP")),
                        ConvertirFechaSQL(reg("FECHA_RECEPCION")),
                        ConvertirFechaSQL(reg("FECHA_INICIO_INCAPACIDAD")),
                        ConvertirFechaSQL(reg("FECHA_FIN_INCAPACIDAD")),
                        diasVal, reg("DIAGNOSTICO"),
                        G(reg, "ORIGEN_ENFERMEDAD", "1"), G(reg, "TIPO_CONTINGENCIA", "1"),
                        G(reg, "TIPO_ATENCION", "1"), G(reg, "TRAMITE", "1"),
                        "1", "1", "1",
                        G(reg, "OBSERV"), G(reg, "TXTMEDNUMIDE"), G(reg, "TXTMEDNOM"),
                        G(reg, "TXTMEDRM"), G(reg, "TXTMEDTELCTO"), G(reg, "TXTNUMINCEPS"),
                        "S",
                        ConvertirFechaSQL(reg("FECCAU")),
                        CDec(1), "PENDIENTE",
                        G(reg, "USUARIO_CARGA", "SISTEMA"), Date.Today)
                Next

                Using bulk As New SqlBulkCopy(conn)
                    bulk.DestinationTableName = "RADICACIONES_RESULTADO_CARGA"
                    For Each col As DataColumn In dt.Columns
                        bulk.ColumnMappings.Add(col.ColumnName, col.ColumnName)
                    Next
                    bulk.WriteToServer(dt)
                End Using
                Dim noRads = String.Join(",",
                nuevos.Select(Function(r) "'" & r("1").Replace("'", "''") & "'"))
                Dim fechaRecStr As String = fechaSeleccionada.ToString("yyyy-MM-dd")

                Dim sqlBatch As String = "
                SELECT
                    r.NO_RADICACION,
                    r.FECHA_INICIO_INCAPACIDAD, r.FECHA_FIN_INCAPACIDAD, r.DIAS_INCAPACIDAD,
                    r.ORIGEN_ENFERMEDAD, r.TIPO_CONTINGENCIA, r.TIPO_ATENCION, r.TRAMITE,
                    CAST(CASE WHEN e.NUMERO_IDENTIFICACION IS NULL THEN 0 ELSE 1 END AS BIT) AS EMP_EXISTE,
                    CAST(CASE WHEN d.DIAGNOSTICO         IS NULL THEN 0 ELSE 1 END AS BIT) AS DIAG_EXISTE,
                    CAST(CASE WHEN rx.NUMRAD             IS NULL THEN 0 ELSE 1 END AS BIT) AS RAD_EXACTA,
                    CAST(CASE WHEN rp.NUMRAD             IS NULL THEN 0 ELSE 1 END AS BIT) AS RAD_PARCIAL
                FROM RADICACIONES_RESULTADO_CARGA r
                LEFT JOIN EMPLEADO e
                       ON e.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION
                      AND e.NIT_EMPRESA = r.NIT
                LEFT JOIN DIAGNOSTICOS d ON d.DIAGNOSTICO = r.DIAGNOSTICO
                LEFT JOIN RADICACIONES rx
                       ON rx.NIT = r.NIT
                      AND rx.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION
                      AND rx.FECHA_INICIO_INCAPACIDAD = r.FECHA_INICIO_INCAPACIDAD
                      AND rx.FECHA_FIN_INCAPACIDAD    = r.FECHA_FIN_INCAPACIDAD
                LEFT JOIN RADICACIONES rp
                       ON rp.NIT = r.NIT
                      AND rp.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION
                      AND (rp.FECHA_INICIO_INCAPACIDAD = r.FECHA_INICIO_INCAPACIDAD
                           OR rp.FECHA_FIN_INCAPACIDAD = r.FECHA_FIN_INCAPACIDAD)
                WHERE r.NO_RADICACION IN (" & noRads & ")
                  AND r.NIT = '" & NIT_QUALA & "'
                  AND CONVERT(DATE, r.FECHA_RECEPCION) = '" & fechaRecStr & "'"

                Dim estadosPorRad As New Dictionary(Of String, String)()
                Using cmd As New SqlCommand(sqlBatch, conn)
                    Using rdr = cmd.ExecuteReader()
                        While rdr.Read()
                            Dim noRad As String = rdr("NO_RADICACION").ToString()
                            Dim estado As String = "OK"
                            Dim fIni As DateTime, fFin As DateTime
                            Dim dias As Integer = 0
                            DateTime.TryParse(rdr("FECHA_INICIO_INCAPACIDAD").ToString(), fIni)
                            DateTime.TryParse(rdr("FECHA_FIN_INCAPACIDAD").ToString(), fFin)
                            Integer.TryParse(rdr("DIAS_INCAPACIDAD").ToString(), dias)

                            If Not CBool(rdr("EMP_EXISTE")) Then
                                estado = "Empleado no existe"
                            ElseIf Not CBool(rdr("DIAG_EXISTE")) Then
                                estado = "Diagnostico no existe"
                            Else
                                Dim resTram = DeterminarTipoTramite(
                                rdr("ORIGEN_ENFERMEDAD").ToString().Trim(),
                                rdr("TIPO_CONTINGENCIA").ToString().Trim(),
                                rdr("TIPO_ATENCION").ToString().Trim(),
                                rdr("TRAMITE").ToString().Trim())
                                If resTram <> "ok" Then
                                    estado = resTram
                                ElseIf fIni <> DateTime.MinValue AndAlso fFin <> DateTime.MinValue Then
                                    Dim diff = (fFin - fIni).Days + 1
                                    If diff <> dias Then
                                        estado = "Dias incorrectos"
                                    ElseIf CBool(rdr("RAD_EXACTA")) Then
                                        estado = "DUPLICADA"
                                    ElseIf CBool(rdr("RAD_PARCIAL")) Then
                                        estado = "Posible existe"
                                    End If
                                End If
                            End If
                            estadosPorRad(noRad) = estado
                        End While
                    End Using
                End Using

                If estadosPorRad.Count > 0 Then
                    Dim sbCase As New System.Text.StringBuilder()
                    sbCase.Append("UPDATE RADICACIONES_RESULTADO_CARGA SET ESTADO_CARGA = CASE NO_RADICACION ")
                    For Each kvp In estadosPorRad
                        sbCase.Append($" WHEN '{kvp.Key.Replace("'", "''")}' THEN '{kvp.Value.Replace("'", "''")}'")
                    Next
                    sbCase.Append($" END WHERE NO_RADICACION IN ({noRads})")
                    sbCase.Append($"   AND NIT='{NIT_QUALA}'")
                    sbCase.Append($"   AND CONVERT(DATE,FECHA_RECEPCION)='{fechaRecStr}'")

                    Using cmdUpd As New SqlCommand(sbCase.ToString(), conn)
                        cmdUpd.CommandTimeout = 60
                        cmdUpd.ExecuteNonQuery()
                    End Using
                End If

            End Using

        Catch ex As Exception
            ' AGREGAR ESTO: Mostrar el error exacto en pantalla
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "errorInsert",
                $"alert('ERROR AL INSERTAR: {ex.Message.Replace("'", "\'")}');", True)
            MostrarError("Error en bulk insert: " & ex.Message)
            RegistrarLog($"Error bulk insert QUALA: {ex.Message} | Stack: {ex.StackTrace}", "ERROR",
                     Session("usuario"), "InsertarBD", "")
            Throw
        End Try
    End Sub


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
                         Session("usuario"), "ActualizarEstado", noRadicacion)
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

            ' Ya NO lleva el ChildrenAsTriggers = False
            UnirYDescargarPdfs(numIdent, noRadicacion, nit)

        ElseIf e.CommandName = "EditarRegistro" Then
            Try
                Dim args As String() = e.CommandArgument.ToString().Split("|")
                Dim noRadicacion As String = args(0).Trim()
                Dim numIdent As String = If(args.Length > 1, args(1).Trim(), "")

                hfNoRadicacion.Value = noRadicacion
                hfNumeroIdent.Value = numIdent

                ' Consulta usando parámetros directos
                sql = $"SELECT TOP 1 * FROM RADICACIONES_RESULTADO_CARGA 
                       WHERE LTRIM(RTRIM(NO_RADICACION)) = '{noRadicacion}' 
                       AND LTRIM(RTRIM(NUMERO_IDENTIFICACION)) = '{numIdent}'"

                ds = cls.CrearDS(sql)

                If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    Dim row As DataRow = ds.Tables(0).Rows(0)

                    ' Llenar los campos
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

                    ' Registrar el script para abrir el modal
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

    ' ============================================================
    ' CARGAR VALORIZACIÓN IBC EN EL MODAL
    ' ============================================================

    Private Sub CargarValorizacionIBC(noRad As String, numIdent As String, nit As String)
        Try
            ' 1. Datos de la radicación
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

            ' 2. IBC del empleado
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

            ' 3. ¿Es prórroga? Y si es así, ¿cuántos días acumulados trae?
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

            ' 4. Calcular
            Dim resultado = CalcularValorizacionIncapacidad(ibc, dias, tipoCont, esProrroga, diasAcumulados)

            ' 5. Poblar el modal
            hfIBCNoRad.Value = noRad
            hfIBCNumIdent.Value = numIdent
            hfIBCNit.Value = nit

            lblIBCIdent.Text = numIdent
            lblIBCValor.Text = ibc.ToString("C0", New Globalization.CultureInfo("es-CO"))
            lblIBCValorDia.Text = resultado.ValorDia.ToString("N4", New Globalization.CultureInfo("es-CO"))

            ' CORRECCIÓN: Mostrar los días de ESTA incapacidad, no los acumulados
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

    ' ============================================================
    ' GUARDAR VALINC DESDE EL MODAL IBC
    ' ============================================================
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

            ' Limpieza por si el usuario escribe puntos o comas
            valorTxt = valorTxt.Replace(".", "").Replace(",", ".")

            Dim valorFinal As Decimal = 0D
            If Not Decimal.TryParse(valorTxt, Globalization.NumberStyles.Any,
                                Globalization.CultureInfo.InvariantCulture, valorFinal) Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaIBC",
                "alert('El valor ingresado no es válido.');", True)
                Return
            End If

            ' Como la BD es BIGINT, redondeamos a 0 decimales antes de guardar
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

            ' Cerrar modal y avisar
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "cerrarIBC",
            "document.getElementById('modalIBC').style.display='none';" &
            "alert('Valor guardado en VALINC correctamente.');", True)

            ' Refrescar la grilla con las fechas del filtro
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
            ' Cache válido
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
                    ' Fallback: primer registro activo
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

        ' 1. Calcular el valor del día (IBC / 30)
        Dim valorDiaOriginal As Decimal = ibc / 30D
        Dim valorDia As Decimal = valorDiaOriginal
        Dim aplicoMinimo As Boolean = False

        ' 2. Validar el Valor Día Mínimo
        If valorDia < par.ValorDiaMinimo Then
            valorDia = par.ValorDiaMinimo
            aplicoMinimo = True
        End If

        Dim tc As String = If(tipoCont, "").Trim()
        Dim valorFinal As Decimal = 0D
        Dim porcTxt As String = ""
        Dim obs As String = ""

        ' --- Texto de la observación base ---
        If aplicoMinimo Then
            obs = $"El IBC/30 ({valorDiaOriginal:N2}) es menor al mínimo. Se aplica Valor Día Mínimo: {par.ValorDiaMinimo:N0}. "
        Else
            obs = $"Valor día: {valorDia:N2}. "
        End If

        ' 3. Origen profesional / licencias: TIPO_CONTINGENCIA 2, 3, 5, 6
        If tc = "2" OrElse tc = "3" OrElse tc = "5" OrElse tc = "6" Then
            valorFinal = valorDia * dias
            porcTxt = "100%"
            obs &= $"Origen profesional/licencia → {valorDia:N2} × {dias} días = {valorFinal:N0} " &
                  $"(Pago del 100% de los días de esta incapacidad)"
            Return (valorDia, dias, porcTxt, Math.Round(valorFinal, 0), obs)
        End If

        ' 4. Incapacidad Común (TIPO 1 o 4)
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

                ' AQUÍ EL CAMBIO CLAVE:
                Response.End()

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

            If String.IsNullOrEmpty(noRad) Then
                MostrarError("No se encontró el registro a actualizar.")
                Return
            End If

            Dim diasCalculados As Integer = 0
            Dim fecIniCalc As Date
            Dim fecFinCalc As Date
            Dim NIT As String = NIT_QUALA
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

            sql = $"UPDATE RADICACIONES_RESULTADO_CARGA SET " &
              $"NO_RADICACION = '{txtNO_RADICACION.Text}', " &
              $"NUMERO_IDENTIFICACION = '{txtIDENTIFICACION.Text}', " &
              $"NIT = '{txtModalNIT.Text}', " &
              $"OBSERV = '{txtModalOBSERV.Text}', " &
              $"FECHA_INICIO_INCAPACIDAD = '{txtModalFechaIni.Text}', " &
              $"FECHA_FIN_INCAPACIDAD = '{txtModalFechaFin.Text}', " &
              $"DIAS_INCAPACIDAD = '{diasCalculados}', " &
              $"DIAGNOSTICO = '{txtModalDiagnostico.Text}', " &
              $"FECHA_RECEPCION = '{txtFECHA_RECEPCION.Text}', " &
              $"ORIGEN_ENFERMEDAD = '{txtORIGEN_ENFERMEDAD.Text}', " &
              $"TIPO_CONTINGENCIA = '{txtTIPO_CONTINGENCIA.Text}', " &
              $"TIPO_ATENCION = '{txtTIPO_ATENCION.Text}', " &
              $"TRAMITE = '{txtTRAMITE.Text}', " &
              $"FECCAU = '{txtFECCAU.Text}', " &
               $"TXTMEDRM = '{txtrmMedico.Text}' " &
              $"WHERE NO_RADICACION = '{noRad}' AND NUMERO_IDENTIFICACION = '{numIdent}'"

            cls.Ejecutar(sql)

            Dim fechaIniSelec As Date = CDate(txtFecDesde.Text)
            Dim fechaFinSelec As Date = CDate(txtFecHasta.Text)
            CargarGridFormularios(fechaIniSelec, fechaFinSelec, NIT)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "cerrarModal",
            "document.getElementById('modalEditar').classList.remove('show');", True)

            MostrarExito("Registro actualizado correctamente con todos los campos.")

        Catch ex As Exception
            MostrarError("Error al actualizar: " & ex.Message)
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
            Dim fechaIniSelec As Date = CDate(Me.txtFecDesde.Text)
            Dim fechaStr As String = fechaIniSelec.ToString("yyyy-MM-dd")
            Dim fechaCarpeta As String = fechaIniSelec.ToString("yyyyMMdd")
            Dim carpetaServidor As String = Server.MapPath("~/TempPdfs/")

            If Not Directory.Exists(carpetaServidor) Then Directory.CreateDirectory(carpetaServidor)
            Dim rutaBaseLocal As String = Path.Combine(carpetaServidor, fechaStr)
            If Directory.Exists(rutaBaseLocal) Then Directory.Delete(rutaBaseLocal, True)
            Directory.CreateDirectory(rutaBaseLocal)

            Dim totalUnidos As Integer = 0
            Dim errores As New List(Of String)

            Dim registrosCSV As New List(Of String)()
            Dim delimitador As String = ";"
            registrosCSV.Add(String.Join(delimitador, {
            "NO_RADICACION", "NIT", "NUMERO_IDENTIFICACION", "FECRECEMP", "FECHA_RECEPCION",
            "FECHA_INICIO_INCAPACIDAD", "FECHA_FIN_INCAPACIDAD", "DIAS_INCAPACIDAD", "DIAGNOSTICO",
            "ORIGEN_ENFERMEDAD", "TIPO_CONTINGENCIA", "TIPO_ATENCION", "TRAMITE", "DOCUMENTO_ANEXO",
            "TOTAL_DOCUMENTOS_ENTREGADOS", "OBSERV", "TXTMEDNUMIDE", "TXTMEDNOM", "TXTMEDRM", "TXTMEDTELCTO",
            "TXTNUMINCEPS", "FLGREL", "FECCAU", "VALINC"}))

            Dim query As String = "SELECT NO_RADICACION, NUMERO_IDENTIFICACION, NIT, FECHA_RECEPCION, " &
                          "FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, " &
                          "DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, " &
                          "TRAMITE, TOTAL_DOCUMENTOS_ENTREGADOS, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, " &
                          "TXTMEDRM, TXTMEDTELCTO, TXTNUMINCEPS, FLGREL, FECCAU, VALINC " &
                          "FROM RADICACIONES_RESULTADO_CARGA WHERE CAST(FECHA_RECEPCION AS DATE) = @fecha"

            Using conn As New SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
                Using cmd As New SqlCommand(query, conn)
                    cmd.Parameters.AddWithValue("@fecha", fechaIniSelec)
                    conn.Open()
                    Using rdr As SqlDataReader = cmd.ExecuteReader()
                        While rdr.Read()
                            Dim numRadicacion As String = rdr("NO_RADICACION").ToString().Trim()
                            Dim numeroIdent As String = rdr("NUMERO_IDENTIFICACION").ToString().Trim()
                            Dim nit As String = rdr("NIT").ToString().Trim()

                            If String.IsNullOrWhiteSpace(numRadicacion) OrElse String.IsNullOrWhiteSpace(numeroIdent) OrElse String.IsNullOrWhiteSpace(nit) Then
                                errores.Add($"Faltan datos - Rad:{numRadicacion}")
                                Continue While
                            End If
                            Dim fechaRecepcion As DateTime
                            DateTime.TryParse(rdr("FECHA_RECEPCION").ToString(), fechaRecepcion)
                            Dim fechaInicio As DateTime
                            DateTime.TryParse(rdr("FECHA_INICIO_INCAPACIDAD").ToString(), fechaInicio)
                            Dim fechaFin As DateTime
                            DateTime.TryParse(rdr("FECHA_FIN_INCAPACIDAD").ToString(), fechaFin)
                            Dim fechaCausacion As DateTime = ObtenerFechaFECCAUSai(fechaRecepcion)
                            Dim fechaRadicacion As String = fechaInicio.ToString("ddMMyy")
                            Dim ultimos4 As String = If(numeroIdent.Length >= 4,
                        numeroIdent.Substring(numeroIdent.Length - 4), numeroIdent).TrimStart("0"c)
                            If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                            Dim noRadicacionCalculado As String = $"{ultimos4}{fechaRadicacion}"

                            Dim dias As Integer = 0
                            Integer.TryParse(rdr("DIAS_INCAPACIDAD").ToString(), dias)

                            Dim diagnostico As String = EscapeCsvField(rdr("DIAGNOSTICO").ToString())
                            Dim observ As String = EscapeCsvField(rdr("OBSERV").ToString())
                            Dim txtmednumide As String = EscapeCsvField(rdr("TXTMEDNUMIDE").ToString())
                            Dim txtmednom As String = EscapeCsvField(rdr("TXTMEDNOM").ToString())
                            Dim txtmedrm As String = EscapeCsvField(rdr("TXTMEDRM").ToString())
                            Dim txtmedtelcto As String = EscapeCsvField(rdr("TXTMEDTELCTO").ToString())
                            Dim txtnuminceps As String = EscapeCsvField(rdr("TXTNUMINCEPS").ToString())

                            Dim campos As String() = {
                            noRadicacionCalculado,
                            NIT_QUALA,
                            numeroIdent,
                            fechaRecepcion.ToString("yyyyMMdd"),
                            fechaRecepcion.ToString("yyyyMMdd"),
                            fechaInicio.ToString("yyyyMMdd"),
                            fechaFin.ToString("yyyyMMdd"),
                            dias.ToString(),
                            diagnostico,
                            rdr("ORIGEN_ENFERMEDAD").ToString().Trim(),
                            rdr("TIPO_CONTINGENCIA").ToString().Trim(),
                            rdr("TIPO_ATENCION").ToString().Trim(),
                            rdr("TRAMITE").ToString().Trim(),
                            "1",
                            "1",
                            observ,
                            txtmednumide,
                            txtmednom,
                            txtmedrm,
                            txtmedtelcto,
                            txtnuminceps,
                            "S",
                            fechaCausacion.ToString("yyyyMMdd"),
                            "1"
                        }

                            Dim lineaCSV As String = String.Join(delimitador, campos)
                            registrosCSV.Add(lineaCSV)

                            Dim remoteDir As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{numeroIdent}"
                            Dim share As New ShareClient(connectionStringAzure, shareName)
                            Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)

                            If Not dirClient.Exists().Value Then
                                errores.Add($"No existe carpeta en Azure: {remoteDir}")
                                Continue While
                            End If

                            Dim pdfStreams As New List(Of MemoryStream)
                            Dim nombreArchivoPdf As String = $"{numRadicacion}.pdf"
                            Dim fileClientDirecto = dirClient.GetFileClient(nombreArchivoPdf)

                            If fileClientDirecto.Exists().Value Then
                                Try
                                    Using tmp As New MemoryStream()
                                        Dim download = fileClientDirecto.Download()
                                        Using stream As Stream = download.Value.Content : stream.CopyTo(tmp) : End Using
                                        tmp.Position = 0
                                        Try
                                            Dim pdfBytes As Byte() = DesbloquearPdfParaFusion(tmp.ToArray(), numeroIdent, nombreArchivoPdf)
                                            pdfStreams.Add(New MemoryStream(pdfBytes))
                                        Catch ex As Exception
                                            errores.Add($"Error procesando {nombreArchivoPdf}: {ex.Message}")
                                        End Try
                                    End Using
                                Catch ex As Exception
                                    errores.Add($"Error descargando {nombreArchivoPdf}: {ex.Message}")
                                End Try
                            Else
                                For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                                    If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                                        Try
                                            Using tmp As New MemoryStream()
                                                Dim download = dirClient.GetFileClient(item.Name).Download()
                                                Using stream As Stream = download.Value.Content : stream.CopyTo(tmp) : End Using
                                                tmp.Position = 0
                                                Try
                                                    Dim pdfBytes As Byte() = DesbloquearPdfParaFusion(tmp.ToArray(), numeroIdent, item.Name)
                                                    pdfStreams.Add(New MemoryStream(pdfBytes))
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

                            If pdfStreams.Count = 0 Then
                                errores.Add($"No hay PDFs válidos en {remoteDir}")
                                Continue While
                            End If
                            Try
                                Dim outputDoc As New PdfSharp.Pdf.PdfDocument()
                                For Each msStream In pdfStreams
                                    Try
                                        msStream.Position = 0
                                        Dim input = PdfSharp.Pdf.IO.PdfReader.Open(msStream, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                                        For i = 0 To input.PageCount - 1
                                            outputDoc.AddPage(input.Pages(i))
                                        Next
                                    Catch ex As Exception
                                        errores.Add($"Error procesando PDF en {numRadicacion}: {ex.Message}")
                                    End Try
                                Next
                                If outputDoc.PageCount > 0 Then
                                    Dim rutaIdent As String = Path.Combine(rutaBaseLocal, numeroIdent)
                                    If Not Directory.Exists(rutaIdent) Then Directory.CreateDirectory(rutaIdent)
                                    Dim rutaPDF As String = Path.Combine(rutaIdent, $"{numRadicacion}.pdf")
                                    outputDoc.Save(rutaPDF)
                                    totalUnidos += 1
                                End If
                            Catch ex As Exception
                                errores.Add($"Error uniendo PDF {numRadicacion}: {ex.Message}")
                            End Try
                        End While
                    End Using
                End Using
            End Using
            Try
                Dim remoteDirPendientes As String = $"PROCESOS_RADICACION/{NIT_QUALA}/{fechaCarpeta}/PENDIENTES"
                Dim sharePendientes As New ShareClient(connectionStringAzure, shareName)
                Dim dirPendientes As ShareDirectoryClient = sharePendientes.GetDirectoryClient(remoteDirPendientes)

                If dirPendientes.Exists().Value Then
                    Dim rutaPendientesLocal As String = Path.Combine(rutaBaseLocal, "PENDIENTES")
                    If Not Directory.Exists(rutaPendientesLocal) Then Directory.CreateDirectory(rutaPendientesLocal)

                    ' Ahora se descargan TODOS los archivos de PENDIENTES (pdf, imágenes, etc.)
                    For Each item As ShareFileItem In dirPendientes.GetFilesAndDirectories()
                        If Not item.IsDirectory Then
                            Try
                                Dim fileClientPend = dirPendientes.GetFileClient(item.Name)
                                Using tmp As New MemoryStream()
                                    Dim download = fileClientPend.Download()
                                    Using stream As Stream = download.Value.Content
                                        stream.CopyTo(tmp)
                                    End Using
                                    tmp.Position = 0
                                    Dim rutaDestino As String = Path.Combine(rutaPendientesLocal, item.Name)
                                    File.WriteAllBytes(rutaDestino, tmp.ToArray())
                                    totalUnidos += 1
                                End Using
                            Catch ex As Exception
                                errores.Add($"Error descargando pendiente {item.Name}: {ex.Message}")
                            End Try
                        End If
                    Next
                End If
            Catch ex As Exception
                errores.Add($"Error al procesar carpeta PENDIENTES: {ex.Message}")
            End Try
            If registrosCSV.Count > 1 Then
                Try
                    Dim rutaCSV As String = Path.Combine(rutaBaseLocal, $"Incapacidades_{fechaCarpeta}.csv")
                    Dim utf8WithBom As New System.Text.UTF8Encoding(True)
                    Using writer As New StreamWriter(rutaCSV, False, utf8WithBom)
                        For Each linea As String In registrosCSV
                            writer.WriteLine(linea)
                        Next
                    End Using
                Catch ex As Exception
                    errores.Add($"Error al generar CSV: {ex.Message}")
                End Try
            End If
            If totalUnidos = 0 Then
                Dim msgError As String = "No se pudo procesar ningún PDF."
                If errores.Count > 0 Then msgError &= "<br/>" & String.Join("<br/>", errores)
                reportarError(msgError)
                Return
            End If
            Dim zipPath As String = rutaBaseLocal & ".zip"
            If File.Exists(zipPath) Then File.Delete(zipPath)
            ZipFile.CreateFromDirectory(rutaBaseLocal, zipPath)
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
        Catch ex As Exception
            reportarError($"Error general: {ex.Message}")
            RegistrarLog(ex.ToString(), "ERROR", Session("usuario"), "DescargarPdfs", "")
        End Try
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
            sql = $"SELECT ESTADO_CARGA, DIAGNOSTICO, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD FROM {database}..RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION = '{numRadicacion}' AND NUMERO_IDENTIFICACION = '{numeroIdentificacion}'"
            ds = cls.CrearDS(sql)
            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontró la radicación.")
                Exit Sub
            End If
            Dim dataRow As DataRow = ds.Tables(0).Rows(0)
            Dim estado As String = dataRow("ESTADO_CARGA").ToString()
            Dim diagnostico As String = dataRow("DIAGNOSTICO").ToString()
            Dim fechaIniSelec As Date = CDate(txtFecDesde.Text)
            Dim fechaFinSelec As Date = CDate(txtFecHasta.Text)

            If estado = "Empleado no existe" Then
                dsDos = cls.CrearDS($"SELECT * FROM EMPLEADO WHERE NUMERO_IDENTIFICACION='{numeroIdentificacion}' AND NIT_EMPRESA='{nitEmpresa}'")
                If dsDos IsNot Nothing AndAlso dsDos.Tables(0).Rows.Count > 0 Then
                    Using conn As New SqlConnection(databaseO)
                        conn.Open()
                        ActualizarEstadoCargaSai(numRadicacion, numeroIdentificacion, nitEmpresa, conn, fechaIniSelec)
                    End Using
                    reportarExito($"Empleado encontrado. Estado re-validado para radicación {numRadicacion}")
                    CargarGridFormularios(fechaIniSelec, fechaFinSelec, nitEmpresa)
                    RegistrarLog($"Empleado encontrado, estado re-validado para {numRadicacion}", "INFO", Session("usuario").ToString(), "ActualizarEstado", numRadicacion)
                Else
                    reportarAdvertencia($"El empleado {numeroIdentificacion} aún no existe en el sistema")
                End If

            ElseIf estado = "Diagnostico no existe" Then
                dsDos = cls.CrearDS($"SELECT * FROM DIAGNOSTICOS WHERE DIAGNOSTICO='{diagnostico}'")
                If dsDos IsNot Nothing AndAlso dsDos.Tables(0).Rows.Count > 0 Then
                    Using conn As New SqlConnection(databaseO)
                        conn.Open()
                        ActualizarEstadoCargaSai(numRadicacion, numeroIdentificacion, nitEmpresa, conn, fechaIniSelec)
                    End Using
                    reportarExito($"Diagnóstico {diagnostico} encontrado. Estado re-validado para {numRadicacion}")
                    CargarGridFormularios(fechaIniSelec, fechaFinSelec, nitEmpresa)
                    RegistrarLog($"Diagnóstico validado para {numRadicacion}", "INFO", Session("usuario").ToString(), "ActualizarEstado", numRadicacion)
                Else
                    reportarAdvertencia($"El diagnóstico {diagnostico} aún no existe en el sistema")
                End If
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
                    CargarGridFormularios(fechaIniSelec, fechaFinSelec, NIT_QUALA)
                    RegistrarLog($"Re-validación días para {numRadicacion}", "INFO", Session("usuario").ToString(), "ActualizarEstado", numRadicacion)
                Else
                    reportarAdvertencia($"Los días ({diasRegistrados}) aún no coinciden ({fechaInicioValid:dd/MM/yyyy} → {fechaFinalValid:dd/MM/yyyy} = {diferenciaEnDias} días).")
                End If
            End If
        Catch ex As Exception
            reportarError("Error al actualizar estado: " & ex.Message)
            RegistrarLog($"Error en btnActualizar_Click: {ex.Message}", "ERROR", Session("usuario").ToString(), "ActualizarEstado", "")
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


    ' 1. Evento del botón en la grilla para abrir el modal
    Protected Sub imgbttEnviarCorreo_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = DirectCast(sender, ImageButton)
            Dim celda As TableCell = DirectCast(lbttEditar.Parent, TableCell)
            Dim filaSeleccionar As GridViewRow = DirectCast(celda.Parent, GridViewRow)

            Dim noRad As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NO_RADICACION").ToString().Trim()
            Dim numIdent As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()

            ' Se guarda en los 3 lugares: HiddenField (servidor), ViewState y HiddenField (cliente, por JS)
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

    Protected Async Sub btnEnviarCorreoConfirmar_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim tipo As String = ddlTipoCorreo.SelectedValue
            Dim numIdent As String = hfCorreoNumIdent.Value
            Dim numRad As String = hfCorreoNoRadicacion.Value

            ' Respaldo si el HiddenField llegó vacío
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
            If String.IsNullOrWhiteSpace(numRad) Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alerta", "alert('No se pudo identificar la radicación. Vuelva a abrir el correo desde la grilla.');", True)
                Exit Sub
            End If

            Dim correoDestino As String = "operaciones@foreroconsultores.com"
            Dim asunto As String = $"Gestión de Incapacidad - QUALA - Rad: {numRad}"

            Dim datos = ObtenerDatosIncapacidad(numRad, numIdent)
            Dim cuerpo As String = ConstruirCorreoHtml(tipo, numRad, datos.Ini, datos.Fin, datos.Dias)

            Await EnviarCorreoGraph(correoDestino, asunto, cuerpo)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "cerrarModalCorreo",
            "document.getElementById('modalCorreo').style.display='none'; alert('Correo enviado exitosamente a Operaciones');", True)

        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alerta", $"alert('Error enviando correo: {ex.Message.Replace("'", "\'")}');", True)
        End Try
    End Sub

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
            ' Si los días no vienen, se calculan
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
    ' PLANTILLAS (contenido según el formato Modelo_Rta_Correos_QUALA)
    ' ============================================================
    Private Function ConstruirCorreoHtml(tipo As String, numRad As String,
                                     fIni As Date?, fFin As Date?, dias As Integer) As String
        Dim c As New System.Text.StringBuilder()
        Dim saludo As String = "Buen día estimado colaborador,"
        Dim agradece As Boolean = True
        Dim tarjetaFechas As String = HtmlTarjetaFechas(numRad, fIni, fFin, dias)

        ' Texto "de fecha 01/03/2026 al 01/03/2026 por 1 día" (solo para tipo 2)
        Dim fechaInline As String = ""
        If fIni.HasValue AndAlso fFin.HasValue Then
            fechaInline = $" de fecha <strong>{fIni.Value:dd/MM/yyyy}</strong> al <strong>{fFin.Value:dd/MM/yyyy}</strong> por <strong>{dias} {If(dias = 1, "día", "días")}</strong>"
        End If

        Select Case tipo
            Case "1" ' Confirmación recibido
                saludo = "Cordial saludo,"
                agradece = False
                c.Append(HtmlP("Confirmo recibido."))

            Case "2" ' Cumple requisitos
                c.Append(HtmlP("Deseo que tenga un buen día, le confirmo el recibido de su incapacidad" & fechaInline &
                           ", con la documentación para el trámite. Se procede a radicar en el sistema y en la entidad de seguridad social correspondiente; en caso de presentar alguna novedad, me comunicaré nuevamente con usted."))

            Case "3" ' No cumple requisitos
                c.Append(HtmlP("Deseo que tenga un buen día, le confirmo el recibido de su incapacidad quedando pendiente la siguiente documentación para el trámite:"))
                c.Append(HtmlCaja("Documentación pendiente", HtmlLista({
                "Certificado de incapacidad <strong>LEGIBLE</strong>",
                "Certificado de incapacidad. El documento remitido es Historia clínica",
                "Soporte resumen de la atención (Historia clínica). Conforme al Decreto 1427 de 2022"
            })))
                c.Append(tarjetaFechas)

            Case "4" ' Es Historia Clínica
                c.Append(HtmlP("Deseo que tenga un buen día, el documento solicitado es el <strong>Certificado de incapacidad</strong>, el cual no corresponde al archivo adjunto, puesto que el documento anexo es la Historia clínica."))
                c.Append(HtmlP("Es importante aclarar que el Certificado de incapacidad es un documento indispensable para el respectivo trámite ante la entidad de seguridad social. En caso de <strong>no</strong> contar con esta, favor comunicarse con la IPS que le emitió la incapacidad para que le sea entregada."))
                c.Append(tarjetaFechas)

            Case "5" ' Se niega a remitir HC
                c.Append(HtmlP("Deseo que tenga un buen día, el documento solicitado (Resumen de atención y/o Historia clínica) es un requisito para la transcripción de la incapacidad ante NUEVA EPS. Este mismo lo puede solicitar ante la IPS que le expidió la incapacidad o realizar el trámite de transcripción ante su EPS."))
                c.Append(tarjetaFechas)

            Case "6" ' Menor a 2 días
                c.Append(HtmlP("Deseo que tenga un excelente día, solicito amablemente su colaboración enviando a este correo, y colocando en copia a su jefe inmediato, consultora y digitador si aplica, su incapacidad original en un formato legible, en un tiempo no mayor a <strong>3 días</strong> para poder radicarla en el sistema."))

            Case "7" ' Mayor a 2 días o prórrogas
                c.Append(HtmlP("Deseo que tenga un excelente día, solicito amablemente su colaboración enviando a este correo, y colocando en copia a su jefe inmediato, consultora y digitador si aplica:"))
                c.Append(HtmlCaja("Documentos requeridos", HtmlLista({
                "Incapacidad original en formato legible",
                "Resumen de atención en formato legible",
                "En caso de tener medicina prepagada, copia del carnet"
            })))
                c.Append(HtmlP("Plazo: un tiempo no mayor a <strong>3 días</strong> para poder radicar la incapacidad en el sistema."))

            Case "8" ' Licencia de maternidad / paternidad
                c.Append(HtmlP("Deseo que tenga un excelente día, solicito amablemente su colaboración enviando a este correo, y colocando en copia a su jefe inmediato, consultora y digitador si aplica:"))
                c.Append(HtmlCaja("Documentos requeridos", HtmlLista({
                "Incapacidad original en formato legible",
                "Resumen de atención en formato legible",
                "Registro civil del menor en formato legible",
                "En caso de tener medicina prepagada, copia del carnet"
            })))
                c.Append(HtmlP("Plazo: un tiempo no mayor a <strong>3 días</strong> para poder radicar la incapacidad en el sistema."))

            Case "9" ' Enfermedad laboral / accidente de trabajo
                c.Append(HtmlP("Deseo que tenga un excelente día, solicito amablemente su colaboración enviando a este correo, y colocando en copia a su jefe inmediato y consultora y/o digitador si aplica:"))
                c.Append(HtmlCaja("Documentos requeridos", HtmlLista({
                "Incapacidad original",
                "Resumen de atención"
            })))
                c.Append(HtmlP("Plazo: un tiempo no mayor a <strong>3 días</strong> para poder radicar la incapacidad en el sistema."))

            Case "10" ' FURIPS
                c.Append(HtmlP("Deseo que tenga un buen día, le confirmo el recibido de su incapacidad quedando pendiente la siguiente documentación para el trámite:"))
                c.Append(HtmlCaja("Documentación pendiente", HtmlLista({
                "<strong>Copia del FURIPS</strong> (Formulario Único de Reclamación de las Instituciones Prestadoras de Servicios de Salud). Este mismo lo puede solicitar ante la IPS que le expidió la incapacidad."
            })))
                c.Append(tarjetaFechas)

            Case "11" ' No anexa PDF
                c.Append(HtmlP("Deseo que tenga un buen día, solicitamos nuevamente el envío del PDF de la incapacidad, dado que no llegó adjunto."))

            Case "12" ' Temporal
                c.Append(HtmlP("Deseo que tenga un buen día, le confirmo que su incapacidad debe ser tramitada ante su temporal. Este nuevo proceso solo aplica para incapacidades de los trabajadores de la empresa QUALA. Por favor continúe con el proceso establecido por la temporal."))

            Case "13" ' Decreto 1427
                c.Append(HtmlP("Deseo que tenga un excelente día, agradecemos su interés por realizar el debido trámite de formalización de la ausencia registrada. Sin embargo, es necesario que nos remita la siguiente documentación para completar el proceso ante la EPS y/o ARL:"))
                c.Append(HtmlCaja("Documentación pendiente", HtmlLista({
                "<strong>Certificado de incapacidad corregido.</strong>"
            })))
                c.Append(HtmlP("<strong>Motivo de devolución:</strong> el soporte de incapacidad médica no cumple con los requisitos."))
                c.Append(HtmlP("De acuerdo con el Decreto 1427 de 2022 (Capítulo 3, Art. 2.2.3.3.2), el soporte de incapacidad médica debe contener:"))
                c.Append(HtmlLista({
                "Razón social o apellidos y nombres del prestador de servicios de salud que atendió al paciente",
                "NIT del prestador de servicios de salud",
                "Código del prestador asignado en el Registro Especial de Prestadores de Servicios de Salud (REPS)",
                "Nombre de la entidad promotora de salud o entidad adaptada",
                "Lugar y fecha de expedición",
                "Nombre del afiliado, tipo y número de su documento de identidad",
                "Grupo de servicios: Consulta externa, Apoyo diagnóstico clínico y complementación terapéutica, Internación, Quirúrgico, Atención inmediata",
                "Modalidad de la prestación del servicio: Intramural, Extramural unidad móvil, Extramural domiciliaria, Extramural jornada de salud, Telemedicina interactiva, no interactiva, telexperticia o telemonitoreo",
                "Código de diagnóstico principal (CIE vigente)",
                "Código de diagnóstico relacionado (CIE vigente)",
                "Presunto origen de la incapacidad (común o laboral)",
                "Causa que motiva la atención, de acuerdo con el presunto origen común o laboral",
                "Fecha de inicio y terminación de la incapacidad",
                "Prórroga: Sí o No",
                "Incapacidad retroactiva: urgencias o internación del paciente, trastorno de memoria, confusión mental, desorientación en persona, tiempo y lugar, otras alteraciones de la esfera psíquica, orgánica o funcional según criterio médico u odontólogo, evento catastrófico y terrorista",
                "Nombres y apellidos, tipo y número de identificación y firma del médico u odontólogo que lo expide"
            }, True))
                c.Append(HtmlP("Agradecemos el envío del documento con las correcciones mencionadas por medio de este correo, para así poder gestionar en el menor tiempo posible la incapacidad."))
                c.Append(tarjetaFechas)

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

        ' Encabezado
        sb.Append($"<tr><td style=""background:{COLOR_AZUL};padding:22px 28px;"">")
        sb.Append("<div style=""font-size:22px;font-weight:bold;color:#FFFFFF;"">Incapacidades Quala</div>")
        sb.Append("<div style=""font-size:13px;color:#D6E8F7;margin-top:2px;"">Gestión de incapacidades</div>")
        sb.Append("</td></tr>")
        sb.Append($"<tr><td style=""background:{COLOR_AZUL_OSCURO};height:4px;line-height:4px;font-size:0;"">&nbsp;</td></tr>")

        ' Cuerpo
        sb.Append("<tr><td style=""padding:28px 28px 8px 28px;"">")
        sb.Append(HtmlP($"<strong>{H(saludo)}</strong>"))
        sb.Append(c.ToString())
        sb.Append(cierre)
        sb.Append("</td></tr>")

        ' Firma
        sb.Append("<tr><td style=""padding:0 28px 28px 28px;"">")
        sb.Append($"<table role=""presentation"" cellpadding=""0"" cellspacing=""0"" border=""0""><tr><td style=""border-top:2px solid {COLOR_AZUL};padding-top:12px;"">")
        sb.Append($"<div style=""font-size:15px;color:{COLOR_TEXTO};"">Cordialmente,</div>")
        sb.Append($"<div style=""font-size:15px;font-weight:bold;color:{COLOR_AZUL_OSCURO};margin-top:2px;"">Incapacidades Quala</div>")
        sb.Append("</td></tr></table></td></tr>")

        ' Pie
        sb.Append("<tr><td style=""background:#F7F9FC;padding:14px 28px;border-top:1px solid #E5ECF3;"">")
        sb.Append("<div style=""font-size:11px;line-height:1.5;color:#8A96A3;"">Este correo es exclusivo para la recepción y gestión de incapacidades de los trabajadores de la empresa QUALA.</div>")
        sb.Append("</td></tr>")

        sb.Append("</table></td></tr></table></body></html>")
        Return sb.ToString()
    End Function
    Private Function ObtenerPlantillaCorreo(tipo As String, numIdent As String) As String
        Dim sb As New System.Text.StringBuilder()

        ' Puedes personalizar estas plantillas para que tomen datos dinámicos de la BD (fechas, etc.)
        Select Case tipo
            Case "1" ' Confirmación Recibido
                sb.AppendLine("Cordial saludo.")
                sb.AppendLine("Confirmo recibido.")
                sb.AppendLine("Cordialmente.")
                sb.AppendLine("Incapacidades Quala")
            Case "2" ' Cumple requisitos
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un buen día, le confirmo el recibido de su incapacidad y la documentación para el trámite, se procede a radicar en el sistema y en la entidad de seguridad social correspondiente, en caso de presentar alguna novedad, me comunicare nuevamente con usted.")
                sb.AppendLine("Agradezco su colaboración.")
                sb.AppendLine("Cordialmente. Incapacidades Quala")
            Case "3" ' No cumple requisitos
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un buen día, le confirmo el recibido de su incapacidad quedando pendiente la siguiente documentación para el trámite:")
                sb.AppendLine("- Certificado de incapacidad LEGIBLE")
                sb.AppendLine("- Certificado de incapacidad. El documento remitido es Historia clínica")
                sb.AppendLine("- Soporte resumen de la atención (Historia clínica). Conforme al Decreto 1427 de 2022.")
                sb.AppendLine("Agradezco su colaboración. Cordialmente, Incapacidades Quala")
            Case "4" ' Es Historia Clínica
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un buen día, el documento solicitado es el Certificado de incapacidad el cual no corresponde al archivo adjunto puesto que el documento anexo es la Historia clínica.")
                sb.AppendLine("Es importante aclarar que el Certificado de incapacidad es un documento indispensable para el respectivo trámite ante la entidad de seguridad social.")
                sb.AppendLine("Agradezco su colaboración. Cordialmente, Incapacidades Quala")
            Case "5" ' Se niega HC
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga buen día, el documento solicitado Resumen de atención y/o Historia clínica es un requisito para la trascripción de la incapacidad ante NUEVA EPS, este mismo lo puede solicitar ante la IPS que le expidió la incapacidad.")
                sb.AppendLine("Agradezco su colaboración. Cordialmente, Incapacidades Quala")
            Case "6" ' Menor a 2 días
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un excelente día, solicito amablemente su colaboración enviando a este correo su incapacidad original en un formato legible, en un tiempo no mayor a 3 días para poder radicarla en el sistema.")
                sb.AppendLine("Agradezco su colaboración. Cordialmente, Incapacidades Quala")
            Case "7" ' Mayor a 2 días
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un excelente día, solicito amablemente su colaboración enviando a este correo su incapacidad original, resumen de atención en formatos legibles y en caso de tener medicina prepagada adjuntar una copia del carnet, en un tiempo no mayor a 3 días.")
                sb.AppendLine("Agradezco su colaboración. Cordialmente, Incapacidades Quala")
            Case "8" ' Maternidad/Paternidad
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un excelente día, solicito amablemente su colaboración enviando a este correo su incapacidad original, resumen de atención y registro civil del menor en formatos legibles, en un tiempo no mayor a 3 días.")
                sb.AppendLine("Agradezco su colaboración. Cordialmente, Incapacidades Quala")
            Case "9" ' Enfermedad laboral
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un excelente día, solicito amablemente su colaboración enviando a este correo su incapacidad original y resumen de atención en un tiempo no mayor a 3 días.")
                sb.AppendLine("Agradezco su colaboración. Cordialmente, Incapacidades Quala")
            Case "10" ' FURIPS
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un buen día, le confirmo el recibido de su incapacidad quedando pendiente la siguiente documentación para el trámite:")
                sb.AppendLine("- Copia del FURIPS (Formulario Único de Reclamación de las IPS), este mismo lo puede solicitar ante la IPS que le expidió la incapacidad.")
                sb.AppendLine("Agradezco su colaboración. Cordialmente, Incapacidades Quala")
            Case "11" ' No anexa PDF
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un buen día, solicitamos nuevamente el envío del PDF de la incapacidad, dado que no llegó adjunto.")
                sb.AppendLine("Agradezco su colaboración. Cordialmente, Incapacidades Quala")
            Case "12" ' Temporal
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un buen día, le confirmo que su incapacidad debe ser tramitada ante su temporal. Este nuevo proceso solo aplica para incapacidades de los trabajadores de la empresa QUALA.")
                sb.AppendLine("Agradezco su colaboración. Cordialmente, Incapacidades Quala")
            Case "13" ' Decreto 1427
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Deseo que tenga un excelente día, agradecemos su interés por realizar el debido trámite. Sin embargo, es necesario que nos remita la siguiente documentación:")
                sb.AppendLine("- Certificado de incapacidad corregido.")
                sb.AppendLine("Motivo de devolución: Soporte de Incapacidad médica no cumple con requisitos del Decreto 1427 de 2022.")
                sb.AppendLine("Agradecemos el envío del documento con las correcciones mencionadas.")
                sb.AppendLine("Cordialmente, Incapacidades Quala")
            Case Else
                sb.AppendLine("Buen día estimado colaborador.")
                sb.AppendLine("Se ha recibido su solicitud.")
                sb.AppendLine("Cordialmente, Incapacidades Quala")
        End Select

        Return sb.ToString()
    End Function

    ' 4. Función para enviar el correo usando la config de Graph
    Private Async Function EnviarCorreoGraph(destinatario As String, asunto As String, cuerpo As String) As Task
        Try
            Dim cfg = Await ObtenerConfiguracionSAI()
            Dim graph As GraphServiceClient = cfg.GraphClient
            Dim correoEmisor As String = cfg.Correo

            ' 1. Crear el mensaje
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

            ' 2. Crear el cuerpo de la petición con el nombre completo de la clase
            Dim requestBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
                .Message = message,
                .SaveToSentItems = True
            }

            ' 3. Enviar usando PostAsync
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