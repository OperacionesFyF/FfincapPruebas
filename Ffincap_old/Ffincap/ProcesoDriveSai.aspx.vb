Imports System.Data.SqlClient
Imports System.IO
Imports System.IO.Compression
Imports System.Threading.Tasks
Imports Azure
Imports Azure.Identity
Imports Azure.Storage.Blobs
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports iText.Kernel.Pdf
Imports Microsoft.Graph
Imports Microsoft.Graph.Models
Imports MimeKit
Imports OfficeOpenXml.FormulaParsing.Excel.Functions

Public Class ProcesoDriveSai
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
    Private Const AZURE_CONNECTION_STRING As String =
    "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;" &
    "AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;" &
    "EndpointSuffix=core.windows.net"
    Private Const AZURE_CONTAINER As String = "soportes"
    Private Const AZURE_RUTA_BASE As String = "PROCESOS_RADICACION/892400643/"

    Private _directoriosCreados As New System.Collections.Concurrent.ConcurrentDictionary(Of String, Boolean)()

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
    Protected Sub btnDescargarBD_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarBD.Click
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

            Dim Nit As String = "892400643"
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
                procesoSai()
            End If
        Catch ex As Exception
            MostrarAdvertencia("Error al consultar: " & ex.Message)
        End Try
    End Sub
    Protected Async Sub procesoSai()

        OcultarMensajes()

        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("Ffincap")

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

            ' Obtener configuración SAI y GraphClient
            Dim cfg = Await ObtenerConfiguracionSAI()

            Dim graphClient As GraphServiceClient = cfg.GraphClient
            Dim correoSai As String = cfg.Correo

            Dim fechaFormateada As String =
            fechaSeleccionada.ToString("dd-MM-yyyy")

            Dim asuntoBuscar As String = $"Ausentismo SAI {fechaFormateada}"

            ' Obtener carpetas
            ' Buscar carpeta SAI
            Dim carpetas = Await graphClient.Users(correoSai) _
    .MailFolders _
    .GetAsync(
        Sub(req)

            req.QueryParameters.Filter =
                "displayName eq 'SAI'"

        End Sub)

            Dim folderId As String = ""

            If carpetas IsNot Nothing AndAlso
   carpetas.Value IsNot Nothing AndAlso
   carpetas.Value.Count > 0 Then

                folderId = carpetas.Value(0).Id

            End If

            If String.IsNullOrEmpty(folderId) Then

                Dim todas = Await graphClient.Users(correoSai) _
        .MailFolders _
        .GetAsync()

                Dim nombres As String = ""

                For Each f In todas.Value
                    nombres &= f.DisplayName & " | "
                Next

                MostrarError("No se encontró SAI. Carpetas detectadas: " & nombres)

                Return
            End If
            ' Buscar mensajes
            Dim mensajes = Await graphClient.Users(correoSai) _
            .MailFolders(folderId) _
            .Messages _
            .GetAsync(
                Sub(req)

                    req.QueryParameters.Filter =
                        $"contains(subject,'{asuntoBuscar}')"

                    req.QueryParameters.Select =
                        New String() {
                            "id",
                            "subject",
                            "hasAttachments"
                        }

                End Sub)

            If mensajes Is Nothing OrElse
           mensajes.Value Is Nothing OrElse
           mensajes.Value.Count = 0 Then

                MostrarAdvertencia(
                "No se encontraron correos para la fecha: " &
                fechaFormateada)

                Return

            End If

            Dim archivosZip As New List(Of MemoryStream)()
            Dim archivosExcel As New List(Of MemoryStream)()

            ' Recorrer mensajes
            For Each mensaje In mensajes.Value

                ' Obtener adjuntos
                Dim adjuntos = Await graphClient.Users(correoSai) _
                .Messages(mensaje.Id) _
                .Attachments _
                .GetAsync()

                If adjuntos Is Nothing OrElse adjuntos.Value Is Nothing Then
                    Continue For
                End If

                For Each adjunto In adjuntos.Value

                    If TypeOf adjunto Is FileAttachment Then

                        Dim fileAtt As FileAttachment =
                        CType(adjunto, FileAttachment)

                        Dim nombreArchivo As String = fileAtt.Name

                        Dim ms As New MemoryStream(fileAtt.ContentBytes)

                        ms.Position = 0

                        If nombreArchivo.EndsWith(
                        ".zip",
                        StringComparison.OrdinalIgnoreCase) Then

                            archivosZip.Add(ms)

                        ElseIf nombreArchivo.EndsWith(
                        ".xlsx",
                        StringComparison.OrdinalIgnoreCase) OrElse
                           nombreArchivo.EndsWith(
                        ".xlsm",
                        StringComparison.OrdinalIgnoreCase) Then

                            archivosExcel.Add(ms)

                        End If

                    End If

                Next

            Next

            If archivosExcel.Count = 0 Then

                MostrarAdvertencia(
                "No se encontró archivo Excel en los adjuntos del correo.")

                Return

            End If

            If archivosZip.Count = 0 Then

                MostrarAdvertencia(
                "No se encontró archivo ZIP en los adjuntos del correo.")

                Return

            End If

            Dim excelStream As MemoryStream = archivosExcel(0)

            ' Procesar ZIPs
            For Each zipStream In archivosZip

                Dim archivosEnMemoria As New Dictionary(Of String, MemoryStream)()

                Using zip As New System.IO.Compression.ZipArchive(
                zipStream,
                System.IO.Compression.ZipArchiveMode.Read)

                    For Each entry In zip.Entries

                        If String.IsNullOrEmpty(entry.Name) Then
                            Continue For
                        End If

                        Dim msEntry As New MemoryStream()

                        Using entryStream = entry.Open()

                            entryStream.CopyTo(msEntry)

                        End Using

                        msEntry.Position = 0

                        archivosEnMemoria(entry.FullName) = msEntry

                    Next

                End Using

                excelStream.Position = 0

                MoverArchivosPdfSaiAzure(
                archivosEnMemoria,
                excelStream,
                fechaSeleccionada)

            Next

            MostrarExito(
            "Proceso SAI completado para la fecha: " &
            fechaSeleccionada.ToString("dd/MM/yyyy"))

        Catch ex As Exception

            MostrarError("Error en el proceso SAI: " & ex.Message)

            RegistrarLog(
            $"Error procesoSai: {ex.Message}",
            "ERROR",
            Session("usuario"),
            "procesoSai",
            "")

        End Try

    End Sub
    Private Async Function ObtenerConfiguracionSAI() As Task(Of (GraphClient As GraphServiceClient, Correo As String))
        Try
            Dim sql As String = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo WHERE METODO=@metodo"
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@metodo", "OPERACIONES"))
            Dim ds As DataSet = cls.CrearDSParametros(sql, parametros)

            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                Throw New Exception("No se encontró configuración para SAI")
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

    Private Async Function ObtenerIdCarpetaPorRuta(graphClient As GraphServiceClient, correoUsuario As String, rutaCarpeta As String) As Task(Of String)
        Try
            Dim partes As String() = rutaCarpeta.Split("/"c)
            Dim currentFolderId As String = Nothing
            For i As Integer = 0 To partes.Length - 1
                Dim nombreBuscado As String = partes(i)
                Dim encontrada As Boolean = False
                Dim carpetasResponse As Microsoft.Graph.Models.MailFolderCollectionResponse
                If String.IsNullOrEmpty(currentFolderId) Then
                    carpetasResponse = Await graphClient.Users(correoUsuario).MailFolders.GetAsync()
                Else
                    carpetasResponse = Await graphClient.Users(correoUsuario).MailFolders(currentFolderId).ChildFolders.GetAsync()
                End If
                For Each folder In carpetasResponse.Value
                    If folder.DisplayName.Equals(nombreBuscado, StringComparison.OrdinalIgnoreCase) Then
                        currentFolderId = folder.Id
                        encontrada = True
                        Exit For
                    End If
                Next
                If Not encontrada Then
                    Return String.Empty
                End If
            Next
            Return currentFolderId
        Catch ex As Exception
            RegistrarLog($"Error obteniendo ID de carpeta: {ex.Message}", "ERROR", "SISTEMA", "ObtenerIdCarpetaPorRuta", rutaCarpeta)
            Return String.Empty
        End Try
    End Function
    Private Sub SubirArchivoAzureFast(shareClient As ShareClient,
                                   contenido As Byte(),
                                   rutaBlob As String)
        Try
            Dim partes = rutaBlob.Split("/"c)
            Dim dirActual = shareClient.GetRootDirectoryClient()
            For i = 0 To partes.Length - 2
                dirActual = dirActual.GetSubdirectoryClient(partes(i))
                Dim rutaActual = String.Join("/", partes.Take(i + 1))
                If _directoriosCreados.TryAdd(rutaActual, True) Then
                    dirActual.CreateIfNotExists()
                End If
            Next
            Dim fileClient = dirActual.GetFileClient(partes(partes.Length - 1))
            fileClient.Create(contenido.Length)
            Using ms As New MemoryStream(contenido)
                fileClient.UploadRange(New HttpRange(0, contenido.Length), ms)
            End Using
        Catch ex As Exception
            RegistrarLog($"Error subiendo '{rutaBlob}': {ex.Message}",
                     "ERROR", Session("usuario"), "SubirAzure", rutaBlob)
        End Try
    End Sub
    Private Sub MoverArchivosPdfSaiAzure(archivosEnMemoria As Dictionary(Of String, MemoryStream),
                                      excelStream As MemoryStream,
                                      fechaSeleccionada As Date)
        Try
            excelStream.Position = 0
            Using workbook As New OfficeOpenXml.ExcelPackage(excelStream)
                Dim worksheet = workbook.Workbook.Worksheets(0)
                Dim rowCount As Integer = worksheet.Dimension.End.Row
                Dim fechaCarpeta As String = fechaSeleccionada.ToString("yyyyMMdd")
                Dim registrosExcel As New List(Of (fila As Integer, cedula As String,
                                               nombre As String, apellidos As String))
                For row As Integer = 4 To rowCount
                    Dim motivo As String = If(worksheet.Cells(row, 16).Text?.Trim(), "")
                    If motivo.Equals("INCAPACIDAD ENTREGA DOCUMENTOS FISICOS",
                    StringComparison.OrdinalIgnoreCase) Then Continue For
                    Dim cedula As String = Regex.Replace(
                    If(worksheet.Cells(row, 2).Text?.Trim(), ""), "\D", "")
                    Dim nombre As String = If(worksheet.Cells(row, 3).Text?.Trim(), "").ToUpper()
                    Dim apellidos As String = If(worksheet.Cells(row, 4).Text?.Trim(), "").ToUpper()
                    If Not String.IsNullOrEmpty(cedula) Then
                        registrosExcel.Add((row, cedula, nombre, apellidos))
                    End If
                Next
                Dim fechasInicio As New Dictionary(Of Integer, String)(rowCount)
                For row As Integer = 4 To rowCount
                    Try
                        fechasInicio(row) = DateTime.Parse(worksheet.Cells(row, 8).Text).ToString("ddMMyy")
                    Catch
                        fechasInicio(row) = fechaSeleccionada.ToString("ddMMyy")
                    End Try
                Next

                '' ── 3. Construir índice invertido de tokens ──────────────────
                Dim indiceTokens As New Dictionary(Of String, List(Of Integer))(StringComparer.OrdinalIgnoreCase)
                For i As Integer = 0 To registrosExcel.Count - 1
                    Dim reg = registrosExcel(i)
                    For Each token As String In NormalizarTokens(reg.nombre & " " & reg.apellidos)
                        Dim lista As List(Of Integer) = Nothing
                        If Not indiceTokens.TryGetValue(token, lista) Then
                            lista = New List(Of Integer)()
                            indiceTokens(token) = lista
                        End If
                        lista.Add(i)
                    Next
                Next

                '' ── 4. Filtrar PDFs ──────────────────────────────────────────
                Dim archivosPdf = archivosEnMemoria _
                .Where(Function(kv) kv.Key.ToLower().EndsWith(".pdf")) _
                .ToList()

                If archivosPdf.Count = 0 Then
                    MostrarAdvertencia("No se encontraron PDFs dentro del ZIP.")
                    Return
                End If

                Dim shareClient As New ShareClient(AZURE_CONNECTION_STRING, "soportes")
                shareClient.CreateIfNotExists()


                Dim dirCreados As New System.Collections.Concurrent.ConcurrentDictionary(Of String, Boolean)(StringComparer.OrdinalIgnoreCase)

                Dim rutaPendientes As String = AZURE_RUTA_BASE & fechaCarpeta & "/PENDIENTES"
                CrearDirectorioAzureSeguro(shareClient, rutaPendientes, dirCreados)

                Dim advertencias As New System.Collections.Concurrent.ConcurrentBag(Of String)()

                '' ── 6. Procesar PDFs en paralelo ─────────────────────────────
                Parallel.ForEach(archivosPdf,
                New ParallelOptions() With {.MaxDegreeOfParallelism = 8},
                Sub(kvPdf)
                    Try
                        Dim nombreArchivo As String = Path.GetFileName(kvPdf.Key)
                        Dim nombreArchivoSeguro As String = SanearNombreAzure(nombreArchivo)
                        Dim pdfStream As MemoryStream = kvPdf.Value

                        Dim registroEncontrado = BuscarRegistroPorNombrePdfRapido(
                            nombreArchivo, registrosExcel, indiceTokens)

                        Dim rutaBlob As String
                        Dim esPendiente As Boolean = False
                        If registroEncontrado.cedula IsNot Nothing Then
                            Dim fechaInicioStr As String = Nothing
                            If Not fechasInicio.TryGetValue(registroEncontrado.fila, fechaInicioStr) Then
                                fechaInicioStr = fechaSeleccionada.ToString("ddMMyy")
                            End If
                            Dim ultimos4 As String = If(registroEncontrado.cedula.Length >= 4,
                                registroEncontrado.cedula.Substring(registroEncontrado.cedula.Length - 4),
                                registroEncontrado.cedula).TrimStart("0"c)
                            If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                            Dim nuevoNombre As String = $"{ultimos4}{fechaInicioStr}.pdf"
                            Dim rutaCarpetaEmp As String = AZURE_RUTA_BASE & fechaCarpeta & "/" & registroEncontrado.cedula
                            CrearDirectorioAzureSeguro(shareClient, rutaCarpetaEmp, dirCreados)
                            rutaBlob = rutaCarpetaEmp & "/" & nuevoNombre
                        Else
                            esPendiente = True
                            rutaBlob = rutaPendientes & "/" & nombreArchivoSeguro
                            advertencias.Add($"Sin coincidencia: '{nombreArchivo}' → guardado en PENDIENTES/{fechaCarpeta}/")
                        End If

                        Dim bytes As Byte()
                        SyncLock pdfStream
                            pdfStream.Position = 0
                            bytes = pdfStream.ToArray()
                        End SyncLock

                        Dim subidoOk As Boolean = SubirArchivoAzureConDirLocal(shareClient, bytes, rutaBlob, dirCreados)


                        If Not subidoOk Then
                            advertencias.Add($"Fallo al subir '{nombreArchivo}' a '{rutaBlob}'. Reintentando en PENDIENTES...")

                            If Not esPendiente Then
                                Dim rutaFallback As String = rutaPendientes & "/" & nombreArchivoSeguro
                                Dim reintentoOk As Boolean = SubirArchivoAzureConDirLocal(shareClient, bytes, rutaFallback, dirCreados)
                                If reintentoOk Then
                                    advertencias.Add($"'{nombreArchivo}' guardado en PENDIENTES/{fechaCarpeta}/ tras fallo inicial.")
                                Else
                                    advertencias.Add($"FALLO TOTAL: '{nombreArchivo}' no se pudo subir ni a su carpeta ni a PENDIENTES.")
                                    RegistrarLog($"FALLO TOTAL subiendo '{nombreArchivo}' (ruta original: {rutaBlob}, ruta fallback: {rutaFallback})",
                                             "ERROR", Session("usuario"), "MoverArchivosPdfSaiAzure", nombreArchivo)
                                End If
                            Else
                                advertencias.Add($"FALLO TOTAL: '{nombreArchivo}' no se pudo subir ni siquiera a PENDIENTES (nombre saneado: '{nombreArchivoSeguro}').")
                                RegistrarLog($"FALLO TOTAL subiendo '{nombreArchivo}' a PENDIENTES (ruta: {rutaBlob})",
                                         "ERROR", Session("usuario"), "MoverArchivosPdfSaiAzure", nombreArchivo)
                            End If
                        End If

                    Catch ex As Exception
                        Dim nombreArchivo As String = Path.GetFileName(kvPdf.Key)
                        advertencias.Add($"Error procesando '{nombreArchivo}': {ex.Message}")
                        RegistrarLog($"Excepción procesando PDF '{nombreArchivo}': {ex.Message} | {ex.StackTrace}",
                                 "ERROR", Session("usuario"), "MoverArchivosPdfSaiAzure", nombreArchivo)

                        '' Último intento: aunque haya reventado la lógica de matching,
                        '' intenta al menos preservar el archivo en PENDIENTES
                        Try
                            Dim nombreSeguroFallback As String = SanearNombreAzure(nombreArchivo)
                            Dim bytesFallback As Byte()
                            SyncLock kvPdf.Value
                                kvPdf.Value.Position = 0
                                bytesFallback = kvPdf.Value.ToArray()
                            End SyncLock
                            Dim okFallback As Boolean = SubirArchivoAzureConDirLocal(
                                shareClient, bytesFallback, rutaPendientes & "/" & nombreSeguroFallback, dirCreados)
                            If okFallback Then
                                advertencias.Add($"'{nombreArchivo}' recuperado y guardado en PENDIENTES/{fechaCarpeta}/ tras excepción.")
                            Else
                                advertencias.Add($"No se pudo recuperar '{nombreArchivo}' ni siquiera en PENDIENTES.")
                            End If
                        Catch ex2 As Exception
                            advertencias.Add($"FALLO TOTAL con '{nombreArchivo}': {ex2.Message}")
                            RegistrarLog($"Fallback también falló para '{nombreArchivo}': {ex2.Message}",
                                     "ERROR", Session("usuario"), "MoverArchivosPdfSaiAzure_Fallback", nombreArchivo)
                        End Try
                    End Try
                End Sub)

                '' ── Mostrar TODAS las advertencias juntas, no una sobrescribiendo a otra ──
                If advertencias.Count > 0 Then
                    MostrarAdvertencia(String.Join("<br/>", advertencias))
                End If

                excelStream.Position = 0
                GenerarExcelIncapacidadAzure(excelStream, fechaSeleccionada, fechaCarpeta)
            End Using

        Catch ex As Exception
            MostrarError("Error al procesar PDFs hacia Azure: " & ex.Message)
        End Try
    End Sub


    Private Function SanearNombreAzure(nombre As String) As String
        If String.IsNullOrEmpty(nombre) Then Return "archivo_sin_nombre.pdf"
        Dim invalidos As Char() = {""""c, "\"c, "/"c, ":"c, "|"c, "<"c, ">"c, "*"c, "?"c}
        Dim resultado As New System.Text.StringBuilder(nombre)
        For Each c In invalidos
            resultado.Replace(c, "_"c)
        Next
        Dim limpio As String = resultado.ToString()
        limpio = New String(limpio.Where(Function(ch) Not Char.IsControl(ch)).ToArray())
        limpio = limpio.TrimEnd("."c, " "c)
        If String.IsNullOrEmpty(limpio) Then limpio = "archivo_sin_nombre.pdf"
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

    Private Function NormalizarTokens(texto As String) As IEnumerable(Of String)
        Static stopWords As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {
        "INC", "LIC", "PATER", "MATER", "INCAPACIDAD", "SOPORTE", "DEL", "AL", "DE",
        "LA", "EL", "EN", "Y", "A", "POR", "COMPRESSED", "SCAN", "PDF",
        "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
        "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE",
        "01", "02", "03", "04", "05", "06", "07", "08", "09", "10", "11", "12",
        "13", "14", "15", "16", "17", "18", "19", "20", "21", "22", "23", "24",
        "25", "26", "27", "28", "29", "30", "31",
        "2024", "2025", "2026"
    }

        Dim sinTildes As String = QuitarTildes(texto.ToUpper())
        Dim limpio As String = Regex.Replace(sinTildes, "[-_().]+", " ")
        Return limpio.Split(" "c) _
             .Select(Function(t) t.Trim()) _
             .Where(Function(t) t.Length >= 3 AndAlso Not stopWords.Contains(t)) _
             .Distinct()
    End Function

    Private Function QuitarTildes(texto As String) As String
        Dim normalizado As String = texto.Normalize(System.Text.NormalizationForm.FormD)
        Dim sb As New System.Text.StringBuilder()
        For Each c As Char In normalizado
            Dim cat = System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c)
            If cat <> System.Globalization.UnicodeCategory.NonSpacingMark Then
                sb.Append(c)
            End If
        Next
        Return sb.ToString().Normalize(System.Text.NormalizationForm.FormC)
    End Function


    Private Function BuscarRegistroPorNombrePdfRapido(
    nombrePdf As String,
    registrosExcel As List(Of (fila As Integer, cedula As String, nombre As String, apellidos As String)),
    indiceTokens As Dictionary(Of String, List(Of Integer))
) As (fila As Integer, cedula As String, nombre As String, apellidos As String)

        Dim sinExtension As String = Path.GetFileNameWithoutExtension(nombrePdf)
        Dim tokens As String() = NormalizarTokens(sinExtension).ToArray()
        If tokens.Length = 0 Then Return Nothing

        Dim puntajes As New Dictionary(Of Integer, Integer)()
        For Each token In tokens
            Dim lista As List(Of Integer) = Nothing
            If indiceTokens.TryGetValue(token, lista) Then
                For Each idx In lista
                    Dim v As Integer = 0
                    puntajes.TryGetValue(idx, v)
                    puntajes(idx) = v + 1
                Next
            End If
        Next

        If puntajes.Count = 0 Then Return Nothing

        Dim ordenados = puntajes.OrderByDescending(Function(kv) kv.Value).ToList()
        Dim mejorIdx As Integer = ordenados(0).Key
        Dim mejorPuntaje As Integer = ordenados(0).Value

        Dim ratioCobertura As Double = mejorPuntaje / CDbl(tokens.Length)
        If ratioCobertura < 0.5 Then Return Nothing


        If ordenados.Count > 1 Then
            Dim segundoPuntaje As Integer = ordenados(1).Value
            If mejorPuntaje - segundoPuntaje < 1 Then
                Return Nothing
            End If
        End If

        Return registrosExcel(mejorIdx)
    End Function

    Private Function LeerRegistrosExcelSai(excelStream As MemoryStream,
                                           fechaSeleccionada As Date) As List(Of Dictionary(Of String, String))
        Dim registros As New List(Of Dictionary(Of String, String))()
        Try
            excelStream.Position = 0
            Using workbook As New OfficeOpenXml.ExcelPackage(excelStream)
                Dim worksheet = workbook.Workbook.Worksheets(0)
                Dim rowCount As Integer = worksheet.Dimension.End.Row
                Dim nit As String = "892400643"
                Dim feccau As Date = ObtenerFechaFECCAUSai(fechaSeleccionada)

                For row As Integer = 4 To rowCount
                    Dim motivo As String = If(worksheet.Cells(row, 16).Text?.Trim(), "")
                    If motivo.Equals("INCAPACIDAD ENTREGA DOCUMENTOS FISICOS",
                          StringComparison.OrdinalIgnoreCase) Then Continue For

                    Dim cedula As String = If(worksheet.Cells(row, 2).Text?.Trim(), "")
                    If String.IsNullOrEmpty(cedula) Then Continue For

                    Dim fechaInicio As Date
                    Dim fechaFin As Date
                    If Not Date.TryParse(worksheet.Cells(row, 8).Text, fechaInicio) Then Continue For
                    If Not Date.TryParse(worksheet.Cells(row, 9).Text, fechaFin) Then Continue For

                    Dim dias As Integer = 0
                    Integer.TryParse(If(worksheet.Cells(row, 10).Text?.Trim(), "0"), dias)
                    Dim diagnostico As String = If(worksheet.Cells(row, 14).Text?.Trim(), "")

                    Dim fechaRadicacion As String = fechaInicio.ToString("ddMMyy")
                    Dim ultimos4 As String = If(cedula.Length >= 4,
                        cedula.Substring(cedula.Length - 4), cedula).TrimStart("0"c)
                    If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                    Dim noRadicacion As String = $"{ultimos4}{fechaRadicacion}"

                    Dim registro As New Dictionary(Of String, String)()
                    registro("1") = noRadicacion
                    registro("NIT") = nit
                    registro("NUMERO_IDENTIFICACION") = cedula
                    registro("FECRECEMP") = fechaSeleccionada.ToString("yyyy-MM-dd")
                    registro("FECHA_RECEPCION") = fechaSeleccionada.ToString("yyyy-MM-dd")
                    registro("FECHA_INICIO_INCAPACIDAD") = fechaInicio.ToString("yyyy-MM-dd")
                    registro("FECHA_FIN_INCAPACIDAD") = fechaFin.ToString("yyyy-MM-dd")
                    registro("DIAS_INCAPACIDAD") = dias.ToString()
                    registro("DIAGNOSTICO") = diagnostico
                    registro("ORIGEN_ENFERMEDAD") = "1"
                    registro("TIPO_CONTINGENCIA") = "1"
                    registro("TIPO_ATENCION") = "1"
                    registro("TRAMITE") = "1"
                    registro("DOCUMENTO_ANEXO") = "1"
                    registro("TOTAL_DOCUMENTOS_ENTREGADOS") = "1"
                    registro("PRORGA") = "1"
                    registro("OBSERV") = ""
                    registro("FLGREL") = "S"
                    registro("FECCAU") = feccau.ToString("yyyy-MM-dd")
                    registro("VALINC") = "1"
                    registro("ESTADO_CARGA") = "PENDIENTE"
                    registro("USUARIO_CARGA") = If(Session("usuario")?.ToString(), "SISTEMA")

                    registros.Add(registro)
                Next
            End Using
        Catch ex As Exception
            MostrarError("Error leyendo Excel SAI: " & ex.Message)
        End Try
        Return registros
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
                $"WHERE NO_RADICACION IN ({listaRads}) AND NIT='892400643'", conn)
                    Using rdr = cmd.ExecuteReader()
                        While rdr.Read()
                            radicadosExistentes.Add(rdr(0).ToString())
                        End While
                    End Using
                End Using

                Dim nuevos = registros.Where(
                Function(r) Not radicadosExistentes.Contains(r("1"))).ToList()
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
                    "1", "1", "1", "1", "1", "1", "1",
                    "", "", "", "", "", "", "S",
                    ConvertirFechaSQL(reg("FECCAU")),
                    CDec(1), "PENDIENTE",
                    If(reg("USUARIO_CARGA"), "SISTEMA"), Date.Today)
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
                  AND r.NIT = '892400643'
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
                    sbCase.Append($"   AND NIT='892400643'")
                    sbCase.Append($"   AND CONVERT(DATE,FECHA_RECEPCION)='{fechaRecStr}'")

                    Using cmdUpd As New SqlCommand(sbCase.ToString(), conn)
                        cmdUpd.CommandTimeout = 60
                        cmdUpd.ExecuteNonQuery()
                    End Using
                End If

            End Using

        Catch ex As Exception
            MostrarError("Error en bulk insert SAI: " & ex.Message)
            RegistrarLog($"Error bulk insert SAI: {ex.Message}", "ERROR",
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
            RegistrarLog($"Error actualizando estado SAI: {ex.Message}", "ERROR",
                         Session("usuario"), "ActualizarEstadoSai", noRadicacion)
        End Try
    End Sub

    Private Sub GenerarExcelIncapacidadAzure(excelStream As MemoryStream,
                                              fechaSeleccionada As Date,
                                              fechaCarpeta As String)
        Try
            Dim registros = LeerRegistrosExcelSai(excelStream, fechaSeleccionada)
            If registros.Count = 0 Then
                MostrarAdvertencia("No se encontraron registros válidos en el Excel.")
                Return
            End If
            InsertarRegistrosSaiBD(registros, fechaSeleccionada)
            CargarGridFormularios(fechaSeleccionada, fechaSeleccionada, "892400643")
            MostrarBotones()
        Catch ex As Exception
            MostrarError("Error al insertar radicaciones en BD: " & ex.Message)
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

    Private Function DesambiguarPorNombrePdf(
        nombrePdf As String,
        candidatos As List(Of (fila As Integer, cedula As String, nombre As String, apellidos As String))
    ) As (fila As Integer, cedula As String, nombre As String, apellidos As String)

        Dim stopWords As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {
            "INC", "LIC", "PATER", "MATER", "INCAPACIDAD", "SOPORTE", "DEL", "AL", "DE",
            "LA", "EL", "EN", "Y", "A", "POR", "COMPRESSED", "SCAN", "PDF",
            "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
            "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE",
            "01", "02", "03", "04", "05", "06", "07", "08", "09", "10", "11", "12", "13", "14", "15",
            "16", "17", "18", "19", "20", "21", "22", "23", "24", "25", "26", "27", "28", "29", "30", "31",
            "2024", "2025", "2026"
        }

        Dim sinExtension As String = Path.GetFileNameWithoutExtension(nombrePdf).ToUpper()
        sinExtension = Regex.Replace(sinExtension, "[-_().]+", " ")
        Dim tokens As List(Of String) = sinExtension.Split(" "c) _
            .Select(Function(t) t.Trim()) _
            .Where(Function(t) t.Length >= 3 AndAlso Not stopWords.Contains(t)) _
            .ToList()

        Dim mejorRegistro = candidatos(0)
        Dim mejorPuntaje As Integer = -1

        For Each reg In candidatos
            Dim nombreCompleto As String = (reg.nombre & " " & reg.apellidos).ToUpper()
            Dim puntaje As Integer = tokens.Where(Function(t) nombreCompleto.Contains(t)).Count()
            If puntaje > mejorPuntaje Then
                mejorPuntaje = puntaje
                mejorRegistro = reg
            End If
        Next

        Return mejorRegistro
    End Function

    Private Function BuscarRegistroPorNombrePdf(
        nombrePdf As String,
        registros As List(Of (fila As Integer, cedula As String, nombre As String, apellidos As String))
    ) As (fila As Integer, cedula As String, nombre As String, apellidos As String)

        Dim stopWords As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {
            "INC", "LIC", "PATER", "MATER", "INCAPACIDAD", "SOPORTE", "DEL", "AL", "DE",
            "LA", "EL", "EN", "Y", "A", "POR", "COMPRESSED", "SCAN", "PDF",
            "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
            "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE",
            "01", "02", "03", "04", "05", "06", "07", "08", "09", "10", "11", "12", "13", "14", "15",
            "16", "17", "18", "19", "20", "21", "22", "23", "24", "25", "26", "27", "28", "29", "30", "31",
            "2024", "2025", "2026"
        }

        Dim sinExtension As String = Path.GetFileNameWithoutExtension(nombrePdf).ToUpper()
        sinExtension = Regex.Replace(sinExtension, "[-_().]+", " ")
        Dim tokens As List(Of String) = sinExtension.Split(" "c) _
            .Select(Function(t) t.Trim()) _
            .Where(Function(t) t.Length >= 3 AndAlso Not stopWords.Contains(t)) _
            .ToList()

        If tokens.Count = 0 Then Return Nothing

        Dim mejorRegistro As (fila As Integer, cedula As String, nombre As String, apellidos As String) = Nothing
        Dim mejorPuntaje As Integer = 0

        For Each reg In registros
            Dim nombreCompleto As String = (reg.nombre & " " & reg.apellidos).ToUpper()
            Dim coincidencias As Integer = tokens.Where(Function(t) nombreCompleto.Contains(t)).Count()
            Dim umbral As Integer = If(tokens.Any(Function(t) t.Length >= 6), 1, 2)
            If coincidencias >= umbral AndAlso coincidencias > mejorPuntaje Then
                mejorPuntaje = coincidencias
                mejorRegistro = reg
            End If
        Next

        Return mejorRegistro
    End Function



    Private Sub BindGrid()
        Dim dt As DataTable = CType(Session("dtDatos"), DataTable)
        GridView1.DataSource = dt
        GridView1.DataBind()
    End Sub


    Private Function GenerarRutaBlobUnica(rutaBlob As String) As String
        Dim dir As String = rutaBlob.Substring(0, rutaBlob.LastIndexOf("/"c) + 1)
        Dim nombre As String = Path.GetFileNameWithoutExtension(rutaBlob)
        Dim ext As String = Path.GetExtension(rutaBlob)
        Return dir & nombre & "_" & DateTime.Now.Ticks.ToString() & ext
    End Function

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

    Protected Sub GridView1_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles GridView1.RowCommand
        If e.CommandName = "UnirPDF" Then
            Dim args As String() = e.CommandArgument.ToString().Split("|")
            Dim noRadicacion As String = args(0).Trim()
            Dim numIdent As String = If(args.Length > 1, args(1).Trim(), "")
            Dim rowIndex As Integer = CType(CType(e.CommandSource, ImageButton).NamingContainer, GridViewRow).RowIndex
            Dim nit As String = GridView1.DataKeys(rowIndex).Values("NIT").ToString()
            UnirYDescargarPdfs(numIdent, noRadicacion, nit)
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
                txtIDENTIFICACION.Text = row("NUMERO_IDENTIFICACION").ToString()
                txtModalNIT.Text = row("NIT").ToString()
                txtModalOBSERV.Text = row("OBSERV").ToString()
                txtModalDiagnostico.Text = row("DIAGNOSTICO").ToString()
                txtModalDias.Text = row("DIAS_INCAPACIDAD").ToString()
                txtFECCAU.Text = row("FECCAU").ToString()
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
            End If
        End If
    End Sub

    Private Sub UnirYDescargarPdfs(numeroIdent As String, numRadicacion As String, nit As String)
        numeroIdent = numeroIdent.Trim()
        numRadicacion = numRadicacion.Trim()
        nit = nit.Trim()

        Dim fechaIniSelec As Date
        If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
            lblMensaje.Text = "Fecha inválida."
            lblMensaje.ForeColor = System.Drawing.Color.Red
            Exit Sub
        End If

        Dim fechaCarpeta As String = fechaIniSelec.ToString("yyyyMMdd")
        Dim remoteDir As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{numeroIdent}"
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
                If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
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
                Dim pdfBytes As Byte() = DesbloquearPdfParaFusion(tmpStream.ToArray(), numeroIdent, nombreArchivoPdf)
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
            Dim NIT As String = "892400643"

            ' Calcular días si las fechas son válidas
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
            CargarGridFormularios(fechaIniSelec, fechaFinSelec, nit)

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

    Private Function ObtenerDirectorioAzure(share As ShareClient, ruta As String) As ShareDirectoryClient
        Dim dir = share.GetRootDirectoryClient()
        For Each parte In ruta.Trim("/"c).Split("/"c)
            If String.IsNullOrEmpty(parte) Then Continue For
            dir = dir.GetSubdirectoryClient(parte)
            dir.CreateIfNotExists()          ' crea nivel por nivel
        Next
        Return dir
    End Function

    Private Function UnirPdfsITextBytes(pdfStreams As List(Of MemoryStream)) As Byte()
        Using salida As New MemoryStream()
            Using writer As New iText.Kernel.Pdf.PdfWriter(salida)
                writer.SetCloseStream(False)
                Using docDestino As New iText.Kernel.Pdf.PdfDocument(writer)
                    Dim merger As New iText.Kernel.Utils.PdfMerger(docDestino)
                    For Each pdfMem As MemoryStream In pdfStreams
                        pdfMem.Position = 0
                        Using docOrigen As New iText.Kernel.Pdf.PdfDocument(New iText.Kernel.Pdf.PdfReader(pdfMem))
                            merger.Merge(docOrigen, 1, docOrigen.GetNumberOfPages())
                        End Using
                    Next
                End Using
            End Using
            Return salida.ToArray()
        End Using
    End Function
    Protected Sub btnAzure_Click(sender As Object, e As EventArgs) Handles btnAzure.Click
        OcultarMensajes()
        Dim errores As New List(Of String)
        Dim subidos As Integer = 0

        Try
            Dim fechaIniSelec As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
                reportarAdvertencia("Fecha inválida.")
                Return
            End If

            Dim share As New ShareClient(connectionStringAzure, shareName)
            share.CreateIfNotExists()
            Dim fechaCarpeta As String = fechaIniSelec.ToString("yyyyMMdd")

            For Each row As GridViewRow In GridView1.Rows
                If row.RowType <> DataControlRowType.DataRow Then Continue For

                Dim numRadicacion As String = GridView1.DataKeys(row.RowIndex).Values("NO_RADICACION").ToString().Trim()
                Dim numeroIdent As String = GridView1.DataKeys(row.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim nit As String = GridView1.DataKeys(row.RowIndex).Values("NIT").ToString().Trim()

                Try
                    ' ── 1. Carpeta origen (cédula tal cual o solo dígitos) ──
                    Dim cedulaLimpia As String = Regex.Replace(numeroIdent, "\D", "")
                    Dim dirOrigen = share.GetDirectoryClient($"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{numeroIdent}")
                    If Not dirOrigen.Exists().Value Then
                        dirOrigen = share.GetDirectoryClient($"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{cedulaLimpia}")
                        If Not dirOrigen.Exists().Value Then
                            errores.Add($"{numRadicacion}: no existe carpeta origen para {numeroIdent}")
                            Continue For
                        End If
                    End If

                    ' ── 2. Leer y desbloquear los PDFs ──
                    Dim pdfStreams As New List(Of MemoryStream)
                    For Each item As ShareFileItem In dirOrigen.GetFilesAndDirectories()
                        If item.IsDirectory OrElse Not item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then Continue For
                        Try
                            Using tmp As New MemoryStream()
                                Using stream As Stream = dirOrigen.GetFileClient(item.Name).Download().Value.Content
                                    stream.CopyTo(tmp)
                                End Using
                                Dim bytes = DesbloquearPdfParaFusion(tmp.ToArray(), numeroIdent, item.Name)
                                pdfStreams.Add(New MemoryStream(bytes))
                            End Using
                        Catch ex As Exception
                            errores.Add($"{numRadicacion}: error con '{item.Name}': {ex.Message}")
                        End Try
                    Next

                    If pdfStreams.Count = 0 Then
                        errores.Add($"{numRadicacion}: no hay PDFs válidos")
                        Continue For
                    End If

                    ' ── 3. Unir (o usar directo si hay uno solo) ──
                    Dim bytesFinal As Byte()
                    If pdfStreams.Count = 1 Then
                        bytesFinal = pdfStreams(0).ToArray()
                    Else
                        bytesFinal = UnirPdfsITextBytes(pdfStreams)
                    End If

                    ' ── 4. Subir a {nit}/{cedula}/{numRadicacion}.pdf ──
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
                    Dim origen As String = If(ex.StackTrace, "").Split({vbCrLf, vbLf}, StringSplitOptions.RemoveEmptyEntries).FirstOrDefault()
                    errores.Add($"{numRadicacion} ({numeroIdent}): {ex.Message} | {ex.GetType().Name}")
                    RegistrarLog(ex.ToString(), "ERROR", Session("usuario"), "CargarAzure", numRadicacion)
                End Try
            Next

            If errores.Count > 0 Then
                reportarAdvertencia($"Subidos: {subidos}<br/>" & String.Join("<br/>", errores))
            Else
                reportarExito($"Proceso completado. Archivos subidos: {subidos}")
            End If

        Catch ex As Exception
            reportarError("Error general en Cargar Azure: " & ex.Message)
            RegistrarLog(ex.ToString(), "ERROR", Session("usuario"), "CargarAzure", "")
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
                            "892400643",
                            numeroIdent,
                            fechaRecepcion.ToString("yyyyMMdd"),
                            fechaRecepcion.ToString("yyyyMMdd"),
                            fechaInicio.ToString("yyyyMMdd"),
                            fechaFin.ToString("yyyyMMdd"),
                            dias.ToString(),
                            diagnostico,
                            "1",
                            "1",
                            "1",
                            "1",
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
                Dim remoteDirPendientes As String = $"PROCESOS_RADICACION/892400643/{fechaCarpeta}/PENDIENTES"
                Dim sharePendientes As New ShareClient(connectionStringAzure, shareName)
                Dim dirPendientes As ShareDirectoryClient = sharePendientes.GetDirectoryClient(remoteDirPendientes)

                If dirPendientes.Exists().Value Then
                    Dim rutaPendientesLocal As String = Path.Combine(rutaBaseLocal, "PENDIENTES")
                    If Not Directory.Exists(rutaPendientesLocal) Then Directory.CreateDirectory(rutaPendientesLocal)

                    For Each item As ShareFileItem In dirPendientes.GetFilesAndDirectories()
                        If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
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
                    Dim sb As New System.Text.StringBuilder()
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
                    ' Re-validar usando el método optimizado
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
                    CargarGridFormularios(fechaIniSelec, fechaFinSelec, "892400643")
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
                CargarGridFormularios(fechaIniSelec, fechaFinSelec, "892400643")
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
    Private Sub LogInfo(mensaje As String, Optional identificador As String = "")
        Console.WriteLine($"[INFO] {DateTime.Now:yyyy-MM-dd HH:mm:ss} - {mensaje}")
        RegistrarLog(mensaje, "INFO", Session("usuario"), "PROCESO", identificador)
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