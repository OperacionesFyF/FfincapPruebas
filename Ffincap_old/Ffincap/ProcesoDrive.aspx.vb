Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Net
Imports System.Threading
Imports System.Web.UI
Imports Newtonsoft.Json.Linq
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Imports OpenQA.Selenium
Imports OpenQA.Selenium.Chrome
Imports OpenQA.Selenium.Support.UI
Imports System.Threading.Tasks
Imports Azure.Storage.Blobs
Imports Azure.Storage.Blobs.Models
Imports UglyToad.PdfPig
Imports Azure.Storage.Files.Shares
Imports Azure
Imports Azure.Storage.Files.Shares.Models
Public Class ProcesoDrive
    Inherits System.Web.UI.Page
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

    Private Const SHAREPOINT_URL As String =
        "https://lasacol-my.sharepoint.com/:f:/g/personal/julieth_araque_talma_com_co" &
        "/IgC22t-T0LPcQKb8I3Gkhsb_AZqc1lIq2h-5Eknfaejxkl0?e=5%3aUUhXQz&at=9"
    Private Const CARPETA_DESTINO As String = "\\FILE-SERVER\Operaciones\CAREN"

    Private Const RUTA_RAIZ_SHAREPOINT As String =
        "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026"

    Private Const TIMEOUT_LOGIN_SEGUNDOS As Integer = 800
    Private _driver As ChromeDriver
    Private _archivosDescargados As New List(Of String)
    Private _errores As New List(Of String)


    Private Const AZURE_CONNECTION_STRING As String =
    "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;" &
    "AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;" &
    "EndpointSuffix=core.windows.net"

    Private Const AZURE_CONTAINER As String = "soportes"
    Private Const AZURE_RUTA_BASE As String = "PROCESOS_RADICACION/892400643/"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not IsPostBack Then
            OcultarMensajes()

        End If
    End Sub
    Protected Sub btnDescargarBD_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarBD.Click
        sql = "SELECT NIT FROM " & database & "..empresas " &
                " WHERE CODEMP ='" & Session("empresa") & "'"
        ds = cls.CrearDS(sql)
        Dim nit As String = ds.Tables(0).Rows(0).Item("NIT").ToString
        Select Case nit
            Case "800139545"
                procesoTalma()
            Case "892400643"
                procesoSai()
        End Select
    End Sub

    Protected Sub procesoSai()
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
            Dim host As String = "imap.gmail.com"
            Dim usuario As String = "operaciones.incap@gmail.com"
            Dim contrasena As String = "mdqy dhzq jufr hscb"

            Using client As New MailKit.Net.Imap.ImapClient()
                client.Connect(host, 993, True)
                client.Authenticate(usuario, contrasena)

                Dim fechaFormateada As String = fechaSeleccionada.ToString("dd-MM-yyyy")
                Dim folder = client.GetFolder("INBOX/SAI/1_Recepcion incapacidades")
                folder.Open(MailKit.FolderAccess.ReadOnly)

                Dim query = MailKit.Search.SearchQuery.SubjectContains(
                $"Ausentismo SAI ""{fechaFormateada}""")
                Dim mensajes = folder.Search(query)

                If mensajes.Count = 0 Then
                    MostrarAdvertencia("No se encontraron correos para la fecha: " & fechaFormateada)
                    Return
                End If

                Dim archivosZip As New List(Of MemoryStream)()
                Dim archivosExcel As New List(Of MemoryStream)()

                For Each uid In mensajes
                    Dim mimeMessage = folder.GetMessage(uid)

                    For Each adjunto In mimeMessage.Attachments
                        Dim mimePart = TryCast(adjunto, MimeKit.MimePart)
                        If mimePart Is Nothing Then Continue For

                        Dim nombreArchivo As String = mimePart.FileName
                        Dim ms As New MemoryStream()
                        mimePart.Content.DecodeTo(ms)
                        ms.Position = 0

                        If nombreArchivo.EndsWith(".zip", StringComparison.OrdinalIgnoreCase) Then
                            archivosZip.Add(ms)
                        ElseIf nombreArchivo.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) OrElse
                           nombreArchivo.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) Then
                            archivosExcel.Add(ms)
                        End If
                    Next
                Next

                client.Disconnect(True)

                If archivosExcel.Count = 0 Then
                    MostrarAdvertencia("No se encontró archivo Excel en los adjuntos del correo.")
                    Return
                End If
                If archivosZip.Count = 0 Then
                    MostrarAdvertencia("No se encontró archivo ZIP en los adjuntos del correo.")
                    Return
                End If

                Dim excelStream As MemoryStream = archivosExcel(0)

                For Each zipStream In archivosZip
                    Dim archivosEnMemoria As New Dictionary(Of String, MemoryStream)()

                    Using zip As IO.Compression.ZipArchive = New IO.Compression.ZipArchive(
                    zipStream, IO.Compression.ZipArchiveMode.Read)
                        For Each entry In zip.Entries
                            If String.IsNullOrEmpty(entry.Name) Then Continue For
                            Dim msEntry As New MemoryStream()
                            Using entryStream = entry.Open()
                                entryStream.CopyTo(msEntry)
                            End Using
                            msEntry.Position = 0
                            archivosEnMemoria(entry.FullName) = msEntry
                        Next
                    End Using

                    ' ← Pasar el Excel externo al procesador de PDFs
                    excelStream.Position = 0
                    MoverArchivosPdfSaiAzure(archivosEnMemoria, excelStream, fechaSeleccionada)
                Next

            End Using

            MostrarExito("✔ Proceso SAI completado para la fecha: " & fechaSeleccionada.ToString("dd/MM/yyyy"))

        Catch ex As Exception
            MostrarError("Error en el proceso SAI: " & ex.Message)
        End Try
    End Sub

    Private Sub SubirArchivoAzure(contenido As Stream, rutaBlob As String)
        Try
            Dim shareClient As New ShareClient(AZURE_CONNECTION_STRING, "soportes")
            shareClient.CreateIfNotExists()

            Dim partes = rutaBlob.Split("/"c)
            Dim dirActual = shareClient.GetRootDirectoryClient()

            For i = 0 To partes.Length - 2
                dirActual = dirActual.GetSubdirectoryClient(partes(i))
                dirActual.CreateIfNotExists()
            Next

            ' Leer todo el contenido en un byte array
            contenido.Position = 0
            Dim datos(CInt(contenido.Length) - 1) As Byte
            contenido.Read(datos, 0, datos.Length)

            Dim fileClient = dirActual.GetFileClient(partes(partes.Length - 1))

            ' Crear el archivo con el tamaño exacto
            fileClient.Create(datos.Length)

            ' Subir usando MemoryStream fresco con los bytes
            Using ms As New MemoryStream(datos)
                ' Llamar UploadRange con tipos del SDK sin calificación ambigua
                Dim httpRange As New HttpRange(0, datos.Length)
                fileClient.UploadRange(httpRange, ms)
            End Using

        Catch ex As Exception
            MostrarAdvertencia("Error subiendo a Azure FileShare '" & rutaBlob & "': " & ex.Message)
        End Try
    End Sub
    Private Sub DescomprimirZipSaiAzure(zipStream As Stream, fechaSeleccionada As Date)
        Try
            Dim archivosEnMemoria As New Dictionary(Of String, MemoryStream)()
            Dim archivoExcelNombre As String = Nothing
            Dim archivoExcelStream As MemoryStream = Nothing

            Using zip As IO.Compression.ZipArchive = New IO.Compression.ZipArchive(zipStream, IO.Compression.ZipArchiveMode.Read)
                For Each entry In zip.Entries
                    If String.IsNullOrEmpty(entry.Name) Then Continue For ' es carpeta

                    Dim ms As New MemoryStream()
                    Using entryStream = entry.Open()
                        entryStream.CopyTo(ms)
                    End Using
                    ms.Position = 0
                    archivosEnMemoria(entry.FullName) = ms

                    ' Identificar el Excel dentro del ZIP
                    If entry.Name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) OrElse
                   entry.Name.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) Then
                        archivoExcelNombre = entry.FullName
                        archivoExcelStream = ms
                    End If
                Next
            End Using

            If archivoExcelStream Is Nothing Then
                MostrarAdvertencia("No se encontró archivo Excel dentro del ZIP.")
                Return
            End If

            MoverArchivosPdfSaiAzure(archivosEnMemoria, archivoExcelStream, fechaSeleccionada)

        Catch ex As Exception
            MostrarError("Error al descomprimir ZIP SAI: " & ex.Message)
        End Try
    End Sub


    Private Sub ProcesarExcelSaiAzure(excelStream As Stream, fechaSeleccionada As Date)
        Try
            excelStream.Position = 0
            Using workbook As New OfficeOpenXml.ExcelPackage(excelStream)
                Dim worksheet = workbook.Workbook.Worksheets(0)
                Dim rowCount As Integer = worksheet.Dimension.End.Row
                Dim fechaCarpeta As String = fechaSeleccionada.ToString("yyyyMMdd")

                For row As Integer = 4 To rowCount
                    Dim columna16 As String = If(worksheet.Cells(row, 16).Text?.Trim(), "")
                    If columna16.Equals("INCAPACIDAD ENTREGA DOCUMENTOS FISICOS",
                                    StringComparison.OrdinalIgnoreCase) Then Continue For

                    Dim cedula As String = If(worksheet.Cells(row, 2).Text?.Trim(), "")
                    If Not String.IsNullOrWhiteSpace(cedula) Then
                    End If
                Next
            End Using
        Catch ex As Exception
            MostrarError("Error al procesar Excel SAI Azure: " & ex.Message)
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

                ' PRE-CARGAR cédulas del Excel para comparar eficientemente
                Dim registrosExcel As New List(Of (fila As Integer, cedula As String))
                For row As Integer = 4 To rowCount   ' ← consistente en fila 4
                    Dim motivo As String = If(worksheet.Cells(row, 16).Text?.Trim(), "")
                    If motivo.Equals("INCAPACIDAD ENTREGA DOCUMENTOS FISICOS",
                                StringComparison.OrdinalIgnoreCase) Then Continue For
                    Dim cedula As String = Text.RegularExpressions.Regex.Replace(
                    If(worksheet.Cells(row, 2).Text?.Trim(), ""), "\D", "")
                    If Not String.IsNullOrEmpty(cedula) Then
                        registrosExcel.Add((row, cedula))
                    End If
                Next

                Dim archivosPdf = archivosEnMemoria.Where(
                 Function(kv) kv.Key.ToLower().EndsWith(".pdf")).ToList()

                If archivosPdf.Count = 0 Then
                    MostrarAdvertencia("No se encontraron PDFs dentro del ZIP.")
                    Return
                End If

                For Each kvPdf In archivosPdf
                    Dim nombreArchivo As String = Path.GetFileName(kvPdf.Key)
                    Dim pdfStream As MemoryStream = kvPdf.Value

                    pdfStream.Position = 0
                    Dim cedulasEncontradas = ExtraerCedulasDesdePdfStreamSai(pdfStream, nombreArchivo)

                    ' LOG para diagnóstico
                    System.Diagnostics.Debug.WriteLine($"PDF: {nombreArchivo} → cédulas encontradas: {String.Join(", ", cedulasEncontradas)}")

                    If cedulasEncontradas.Count = 0 Then
                        MostrarAdvertencia($"PDF '{nombreArchivo}': no se extrajeron cédulas (¿PDF escaneado?).")
                        Continue For
                    End If

                    Dim coincidio As Boolean = False
                    For Each reg In registrosExcel
                        If cedulasEncontradas.Any(Function(c) CedulaCoincideSai(reg.cedula, c)) Then
                            Dim row As Integer = reg.fila

                            Dim fechaInicioStr As String = ""
                            Try
                                fechaInicioStr = DateTime.Parse(worksheet.Cells(row, 8).Text).ToString("ddMMyy")
                            Catch
                                fechaInicioStr = fechaSeleccionada.ToString("ddMMyy")
                            End Try

                            Dim ultimos4 As String = If(reg.cedula.Length >= 4,
                            reg.cedula.Substring(reg.cedula.Length - 4), reg.cedula).TrimStart("0"c)
                            If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"

                            Dim nuevoNombre As String = $"{ultimos4}{fechaInicioStr}.pdf"
                            Dim rutaBlob As String = AZURE_RUTA_BASE & fechaCarpeta & "/" &
                                                 reg.cedula & "/" & nuevoNombre
                            rutaBlob = ObtenerRutaBlobDisponible(rutaBlob)

                            pdfStream.Position = 0
                            SubirArchivoAzure(pdfStream, rutaBlob)
                            coincidio = True
                            Exit For
                        End If
                    Next

                    If Not coincidio Then
                        MostrarAdvertencia($"PDF '{nombreArchivo}': ninguna cédula coincidió con el Excel.")
                    End If
                Next

                excelStream.Position = 0
                GenerarExcelIncapacidadAzure(excelStream, fechaSeleccionada, fechaCarpeta)
            End Using

        Catch ex As Exception
            MostrarError("Error al procesar PDFs hacia Azure: " & ex.Message)
        End Try
    End Sub
    Private Function CedulaCoincideSai(cedulaExcel As String, cedulaOCR As String) As Boolean
        If String.IsNullOrWhiteSpace(cedulaExcel) OrElse String.IsNullOrWhiteSpace(cedulaOCR) Then
            Return False
        End If
        Dim cE As String = cedulaExcel.TrimStart("0"c)
        Dim cO As String = cedulaOCR.TrimStart("0"c)
        If cE = cO Then Return True
        If cE.Length >= 7 AndAlso cO.Contains(cE) Then Return True
        If cO.Length >= 7 AndAlso cE.Contains(cO) Then Return True
        Return LevenshteinSai(cE, cO) <= 2
    End Function

    Private Function LevenshteinSai(s As String, t As String) As Integer
        If String.IsNullOrEmpty(s) Then Return If(String.IsNullOrEmpty(t), 0, t.Length)
        If String.IsNullOrEmpty(t) Then Return s.Length
        Dim d(s.Length, t.Length) As Integer
        For i = 0 To s.Length : d(i, 0) = i : Next
        For j = 0 To t.Length : d(0, j) = j : Next
        For i = 1 To s.Length
            For j = 1 To t.Length
                Dim costo As Integer = If(s(i - 1) = t(j - 1), 0, 1)
                d(i, j) = Math.Min(
                Math.Min(d(i - 1, j) + 1, d(i, j - 1) + 1),
                d(i - 1, j - 1) + costo)
            Next
        Next
        Return d(s.Length, t.Length)
    End Function

    Private Function ExtraerCedulasDesdePdfStreamSai(pdfStream As Stream, nombreArchivo As String) As List(Of String)
        Dim cedulas As New List(Of String)
        Try
            pdfStream.Position = 0
            Dim bytes(CInt(pdfStream.Length) - 1) As Byte
            pdfStream.Read(bytes, 0, bytes.Length)

            Dim tieneTexto As Boolean = False

            ' ── 1. PdfPig: texto digital ──────────────────────────────
            Using pdf As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(bytes)
                For Each pagina In pdf.GetPages()
                    Dim texto As String = pagina.Text?.Trim()
                    If Not String.IsNullOrWhiteSpace(texto) Then
                        tieneTexto = True
                        Dim matches = Regex.Matches(texto, "\d{6,13}")
                        For Each m As Match In matches
                            cedulas.Add(m.Value)
                        Next
                    End If
                Next
            End Using

            ' ── 2. Tesseract OCR: PDF escaneado ──────────────────────
            If Not tieneTexto OrElse cedulas.Count = 0 Then
                MostrarAdvertencia($"PDF '{nombreArchivo}': sin texto, aplicando OCR con Tesseract...")

                Try
                    ' Ruta al tessdata (ajusta según tu servidor)
                    Dim tessDataPath As String = Server.MapPath("~/tessdata")

                    ' Convertir PDF a imágenes con PdfiumViewer
                    Using pdfStream2 As New MemoryStream(bytes)
                        Using pdfDoc As PdfiumViewer.PdfDocument = PdfiumViewer.PdfDocument.Load(pdfStream2)

                            For pageIndex As Integer = 0 To pdfDoc.PageCount - 1

                                ' Renderizar página a 300 DPI para mejor OCR
                                Dim dpi As Integer = 300
                                Dim size = pdfDoc.PageSizes(pageIndex)
                                Dim width As Integer = CInt(size.Width * dpi / 72)
                                Dim height As Integer = CInt(size.Height * dpi / 72)

                                Using image As System.Drawing.Image = pdfDoc.Render(
                                pageIndex, width, height, dpi, dpi, False)

                                    Using ms As New MemoryStream()
                                        image.Save(ms, System.Drawing.Imaging.ImageFormat.Png)
                                        ms.Position = 0

                                        ' Tesseract solo números
                                        Using engine As New Tesseract.TesseractEngine(
                                        tessDataPath, "spa",
                                        Tesseract.EngineMode.Default)

                                            engine.SetVariable("tessedit_char_whitelist",
                                                       "0123456789")

                                            Using img As Tesseract.Pix =
                                            Tesseract.Pix.LoadFromMemory(ms.ToArray())
                                                Using page As Tesseract.Page = engine.Process(img)

                                                    Dim textoOcr As String = page.GetText()?.Trim()
                                                    If Not String.IsNullOrWhiteSpace(textoOcr) Then
                                                        Dim matchesOcr = Regex.Matches(textoOcr, "\d{6,13}")
                                                        For Each m As Match In matchesOcr
                                                            cedulas.Add(m.Value)
                                                        Next
                                                    End If

                                                End Using
                                            End Using
                                        End Using
                                    End Using
                                End Using
                            Next

                        End Using
                    End Using

                Catch exOcr As Exception
                    MostrarAdvertencia($"Error OCR Tesseract '{nombreArchivo}': " & exOcr.Message)
                End Try
            End If

        Catch ex As Exception
            MostrarAdvertencia("Error leyendo PDF: " & nombreArchivo & " → " & ex.Message)
        End Try

        Return cedulas _
        .Select(Function(c) Regex.Replace(c, "\D", "")) _
        .Where(Function(c) c.Length >= 6 AndAlso c.Length <= 13) _
        .Distinct() _
        .ToList()
    End Function
    Private Function ObtenerRutaBlobDisponible(rutaBlob As String) As String
        Try
            Dim serviceClient As New BlobServiceClient(AZURE_CONNECTION_STRING)
            Dim containerClient As BlobContainerClient = serviceClient.GetBlobContainerClient(AZURE_CONTAINER)

            If Not containerClient.GetBlobClient(rutaBlob).Exists().Value Then
                Return rutaBlob
            End If

            Dim dir As String = rutaBlob.Substring(0, rutaBlob.LastIndexOf("/"c) + 1)
            Dim nombre As String = Path.GetFileNameWithoutExtension(rutaBlob)
            Dim ext As String = Path.GetExtension(rutaBlob)
            Dim contador As Integer = 1
            Dim nueva As String

            Do
                nueva = dir & nombre & "_" & contador & ext
                contador += 1
            Loop While containerClient.GetBlobClient(nueva).Exists().Value

            Return nueva

        Catch
            Return rutaBlob
        End Try
    End Function
    Private Sub GenerarExcelIncapacidadAzure(excelStream As MemoryStream,
                                          fechaSeleccionada As Date,
                                          fechaCarpeta As String)
        Try
            excelStream.Position = 0
            Using workbookOrigen As New OfficeOpenXml.ExcelPackage(excelStream)
                Using workbookDestino As New OfficeOpenXml.ExcelPackage()
                    Dim wsOrigen = workbookOrigen.Workbook.Worksheets(0)
                    Dim wsDest = workbookDestino.Workbook.Worksheets.Add("Incapacidades")
                    Dim rowCount As Integer = wsOrigen.Dimension.End.Row

                    Dim encabezados() As String = {
                "NO_RADICACION", "NIT", "NUMERO_IDENTIFICACION", "FECRECEMP", "FECHA_RECEPCION",
                "FECHA_INICIO_INCAPACIDAD", "FECHA_FIN_INCAPACIDAD", "DIAS_INCAPACIDAD", "DIAGNOSTICO",
                "ORIGEN_ENFERMEDAD", "TIPO_CONTINGENCIA", "TIPO_ATENCION", "TRAMITE", "DOCUMENTO_ANEXO",
                "TOTAL_DOCUMENTOS_ENTREGADOS", "OBSERV", "TXTMEDNUMIDE", "TXTMEDNOM", "TXTMEDRM",
                "TXTMEDTELCTO", "TXTNUMINCEPS", "FLGREL", "FECCAU", "VALINC"
            }
                    For i = 0 To encabezados.Length - 1
                        wsDest.Cells(1, i + 1).Value = encabezados(i)
                    Next

                    Dim rowDest As Integer = 2
                    For row As Integer = 4 To rowCount
                        Dim motivo As String = If(wsOrigen.Cells(row, 16).Text?.Trim(), "")
                        If motivo.Equals("INCAPACIDAD ENTREGA DOCUMENTOS FISICOS",
                                  StringComparison.OrdinalIgnoreCase) Then Continue For

                        Dim cedula As String = If(wsOrigen.Cells(row, 2).Text?.Trim(), "")
                        Dim fechaInicio As String = DateTime.Parse(wsOrigen.Cells(row, 8).Text).ToString("yyyyMMdd")
                        Dim fechaRadicacion As String = DateTime.Parse(wsOrigen.Cells(row, 8).Text).ToString("ddMMyy")
                        Dim fechaFin As String = DateTime.Parse(wsOrigen.Cells(row, 9).Text).ToString("yyyyMMdd")
                        Dim dias As Integer = Integer.Parse(If(wsOrigen.Cells(row, 10).Text?.Trim(), "0"))
                        Dim diagnostico As String = If(wsOrigen.Cells(row, 14).Text?.Trim(), "")

                        Dim ultimos4 As String = If(cedula.Length >= 4,
                    cedula.Substring(cedula.Length - 4), cedula).TrimStart("0"c)
                        If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"

                        Dim noRadicacion As String = $"{ultimos4}{fechaRadicacion}"

                        wsDest.Cells(rowDest, 1).Value = noRadicacion
                        wsDest.Cells(rowDest, 2).Value = "892400643"
                        wsDest.Cells(rowDest, 3).Value = cedula
                        wsDest.Cells(rowDest, 4).Value = fechaSeleccionada.ToString("yyyyMMdd")
                        wsDest.Cells(rowDest, 5).Value = fechaSeleccionada.ToString("yyyyMMdd")
                        wsDest.Cells(rowDest, 6).Value = fechaInicio
                        wsDest.Cells(rowDest, 7).Value = fechaFin
                        wsDest.Cells(rowDest, 8).Value = dias
                        wsDest.Cells(rowDest, 9).Value = diagnostico
                        wsDest.Cells(rowDest, 10).Value = "1"
                        wsDest.Cells(rowDest, 11).Value = "1"
                        wsDest.Cells(rowDest, 12).Value = "1"
                        wsDest.Cells(rowDest, 13).Value = "1"
                        wsDest.Cells(rowDest, 14).Value = "1"
                        wsDest.Cells(rowDest, 15).Value = "1"
                        wsDest.Cells(rowDest, 16).Value = "1"
                        wsDest.Cells(rowDest, 17).Value = ""
                        wsDest.Cells(rowDest, 18).Value = ""
                        wsDest.Cells(rowDest, 19).Value = ""
                        wsDest.Cells(rowDest, 20).Value = ""
                        wsDest.Cells(rowDest, 21).Value = ""
                        wsDest.Cells(rowDest, 22).Value = "S"
                        wsDest.Cells(rowDest, 23).Value = ObtenerFechaFECCAUSai(fechaSeleccionada).ToString("yyyyMMdd")
                        wsDest.Cells(rowDest, 24).Value = "1"
                        rowDest += 1
                    Next

                    ' Subir Excel generado a Azure
                    Using msExcel As New MemoryStream()
                        workbookDestino.SaveAs(msExcel)
                        msExcel.Position = 0
                        Dim rutaBlobExcel As String = AZURE_RUTA_BASE &
                                              fechaCarpeta & "/" &
                                              $"Incapacidades_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
                        SubirArchivoAzure(msExcel, rutaBlobExcel)
                    End Using
                End Using
            End Using
        Catch ex As Exception
            MostrarError("Error al generar Excel de incapacidades Azure: " & ex.Message)
        End Try
    End Sub

    Private Function ObtenerFechaFECCAUSai(fecha As Date) As Date
        If fecha.Month = 2 Then
            Return New Date(fecha.Year, fecha.Month, Date.DaysInMonth(fecha.Year, fecha.Month))
        End If
        Return New Date(fecha.Year, fecha.Month, 30)
    End Function



    Protected Sub procesoTalma()
        OcultarMensajes()

        If String.IsNullOrEmpty(txtFecDesde.Text) OrElse String.IsNullOrEmpty(txtFecHasta.Text) Then
            MostrarError("Debe ingresar Fecha Desde y Fecha Hasta antes de buscar.")
            Return
        End If

        Dim fechaDesde As Date
        Dim fechaHasta As Date

        If Not Date.TryParse(txtFecDesde.Text, fechaDesde) Then
            MostrarError("La Fecha Desde no tiene un formato válido.")
            Return
        End If

        If Not Date.TryParse(txtFecHasta.Text, fechaHasta) Then
            MostrarError("La Fecha Hasta no tiene un formato válido.")
            Return
        End If

        If fechaDesde > fechaHasta Then
            MostrarError("La Fecha Desde no puede ser mayor que la Fecha Hasta.")
            Return
        End If

        Try
            If Not Directory.Exists(CARPETA_DESTINO) Then
                Directory.CreateDirectory(CARPETA_DESTINO)
            End If
        Catch ex As Exception
            MostrarError("No se pudo crear la carpeta de destino '" & CARPETA_DESTINO & "': " & ex.Message)
            Return
        End Try

        ' --- Iniciar el proceso con Selenium ---
        Try
            EjecutarProcesoSharePoint(fechaDesde, fechaHasta)
        Catch ex As Exception
            MostrarError("Error en el proceso de SharePoint: " & ex.Message)
        Finally
            ' Siempre cerrar el navegador al terminar
            If _driver IsNot Nothing Then
                Try
                    _driver.Quit()
                Catch
                    ' Ignorar errores al cerrar
                End Try
                _driver = Nothing
            End If
        End Try
    End Sub

    Private Sub EjecutarProcesoSharePoint(fechaDesde As Date, fechaHasta As Date)

        ' --- Paso 1: Configurar y abrir Chrome ---
        Dim opciones As New ChromeOptions()
        opciones.AddArgument("--start-maximized")
        opciones.AddArgument("--disable-notifications")
        opciones.AddArgument("--no-sandbox")

        Dim preferencias As New Dictionary(Of String, Object) From {
    {"download.default_directory", CARPETA_DESTINO},
    {"download.prompt_for_download", False},
    {"download.directory_upgrade", True},
    {"plugins.always_open_pdf_externally", True}
}
        opciones.AddUserProfilePreference("prefs", preferencias)

        Dim rutaChromeDriver As String = Server.MapPath("~/WebDrivers/")
        Dim servicio As ChromeDriverService = ChromeDriverService.CreateDefaultService(rutaChromeDriver)
        servicio.HideCommandPromptWindow = True

        ' ✔ Solo UNA instancia del driver, usando el servicio con la ruta correcta
        _driver = New ChromeDriver(servicio, opciones)
        _driver.Navigate().GoToUrl(SHAREPOINT_URL)

        ' --- Paso 2: Esperar que el usuario haga login manualmente ---
        MostrarAdvertencia("✔ Se abrió Chrome con el SharePoint. " &
                           "Por favor complete el login (correo + código) en el navegador. " &
                           "Tiene " & TIMEOUT_LOGIN_SEGUNDOS & " segundos.")

        ' Forzar actualización de la página para que el mensaje se muestre
        Response.Flush()

        Dim loginExitoso As Boolean = EsperarLoginManual(TIMEOUT_LOGIN_SEGUNDOS)

        If Not loginExitoso Then
            MostrarError("Tiempo de espera agotado. No se completó el login a tiempo. " &
                         "Aumente el valor de TIMEOUT_LOGIN_SEGUNDOS si necesita más tiempo.")
            Return
        End If

        ' Pequeña pausa para que SharePoint cargue completamente tras el login
        Thread.Sleep(3000)

        ' --- Paso 3: Obtener el Drive ID del OneDrive ---
        Dim driveId As String = ObtenerDriveId()

        If String.IsNullOrEmpty(driveId) Then
            MostrarError("No se pudo obtener el identificador del Drive. " &
                         "Verifique que el login fue exitoso y que tiene acceso a la carpeta.")
            Return
        End If

        ' --- Paso 4: Recorrer carpetas y subcarpetas recursivamente ---
        _archivosDescargados.Clear()
        _errores.Clear()

        RecorrerCarpetaRecursiva(driveId, RUTA_RAIZ_SHAREPOINT, fechaDesde, fechaHasta)

        ' --- Paso 5: Volver a la página original de SharePoint ---
        _driver.Navigate().GoToUrl(SHAREPOINT_URL)

        ' --- Paso 6: Mostrar resultado final ---
        If _archivosDescargados.Count > 0 Then
            Dim sb As New System.Text.StringBuilder()
            sb.AppendLine("✔ Se descargaron " & _archivosDescargados.Count & " archivo(s) PDF en " & CARPETA_DESTINO)
            sb.AppendLine()
            For Each archivo In _archivosDescargados
                sb.AppendLine("• " & archivo)
            Next
            If _errores.Count > 0 Then
                sb.AppendLine()
                sb.AppendLine("⚠ Advertencias:")
                For Each errorMsg In _errores
                    sb.AppendLine("  - " & errorMsg)
                Next
            End If
            MostrarExito(sb.ToString())
        Else
            Dim mensajeVacio As String = "No se encontraron archivos PDF modificados entre " &
                                         fechaDesde.ToString("dd/MM/yyyy") & " y " &
                                         fechaHasta.ToString("dd/MM/yyyy") & "."
            If _errores.Count > 0 Then
                mensajeVacio &= " Errores: " & String.Join(" | ", _errores)
            End If
            MostrarAdvertencia(mensajeVacio)
        End If
    End Sub
    Private Function EsperarLoginManual(timeoutSegundos As Integer) As Boolean
        Dim espera As New WebDriverWait(_driver, TimeSpan.FromSeconds(timeoutSegundos))
        espera.PollingInterval = TimeSpan.FromSeconds(2)

        Try
            espera.Until(Function(d)
                             Dim urlActual As String = d.Url.ToLower()
                             ' El login fue exitoso cuando la URL ya no contiene las páginas de login de Microsoft
                             Dim noEsLogin As Boolean = Not urlActual.Contains("login.microsoftonline") AndAlso
                                                        Not urlActual.Contains("login.live") AndAlso
                                                        Not urlActual.Contains("login.microsoft")
                             ' Y ya está en SharePoint con la página cargada
                             Dim estaEnSharePoint As Boolean = urlActual.Contains("lasacol-my.sharepoint.com")

                             Return noEsLogin AndAlso estaEnSharePoint
                         End Function)
            Return True
        Catch ex As WebDriverTimeoutException
            Return False
        End Try
    End Function
    Private Function ObtenerDriveId() As String
        Try

            _driver.Navigate().GoToUrl("https://lasacol-my.sharepoint.com")
            Thread.Sleep(3000)
            Dim script As String = "
            return fetch('/_api/v2.0/drives?$select=id,name,driveType', {
                method: 'GET',
                credentials: 'include',
                headers: {
                    'Accept': 'application/json;odata=verbose'
                }
            })
            .then(r => r.text())
            .catch(e => 'ERROR:' + e.message);
        "

            Dim executor As IJavaScriptExecutor = CType(_driver, IJavaScriptExecutor)
            Dim scriptAsync As String = "
            var callback = arguments[arguments.length - 1];
            fetch('/_api/v2.0/drives?$select=id,name,driveType', {
                credentials: 'include',
                headers: { 'Accept': 'application/json' }
            })
            .then(r => r.text())
            .then(t => callback(t))
            .catch(e => callback('ERROR:' + e.message));
        "

            _driver.Manage().Timeouts().AsynchronousJavaScript = TimeSpan.FromSeconds(15)
            Dim resultado As String = CStr(executor.ExecuteAsyncScript(scriptAsync))

            If String.IsNullOrEmpty(resultado) OrElse resultado.StartsWith("ERROR:") Then
                _errores.Add("Fetch error: " & resultado)
                Return String.Empty
            End If

            If resultado.Contains("unauthenticated") Then
                _errores.Add("Sesión no autenticada al llamar API.")
                Return String.Empty
            End If

            Dim json As JObject = JObject.Parse(resultado)
            Dim drives As JArray = TryCast(json("value"), JArray)

            If drives IsNot Nothing Then
                For Each drive As JToken In drives
                    If drive("driveType")?.ToString() = "personal" Then
                        Return drive("id").ToString()
                    End If
                Next
                If drives.Count > 0 Then
                    Return drives(0)("id").ToString()
                End If
            End If

        Catch ex As Exception
            _errores.Add("Error al obtener DriveId: " & ex.Message)
        End Try

        Return String.Empty
    End Function

    Private Function LlamarApiSharePoint(apiUrl As String) As String
        Try
            ' Asegurarse de estar en el dominio de SharePoint
            Dim urlActual As String = _driver.Url
            If Not urlActual.Contains("lasacol-my.sharepoint.com") Then
                _driver.Navigate().GoToUrl("https://lasacol-my.sharepoint.com")
                Thread.Sleep(2000)
            End If

            Dim scriptAsync As String = "
            var callback = arguments[arguments.length - 1];
            fetch('" & apiUrl.Replace("'", "\'") & "', {
                credentials: 'include',
                headers: { 'Accept': 'application/json' }
            })
            .then(r => r.text())
            .then(t => callback(t))
            .catch(e => callback('ERROR:' + e.message));
        "

            _driver.Manage().Timeouts().AsynchronousJavaScript = TimeSpan.FromSeconds(20)
            Dim executor As IJavaScriptExecutor = CType(_driver, IJavaScriptExecutor)
            Return CStr(executor.ExecuteAsyncScript(scriptAsync))

        Catch ex As Exception
            _errores.Add("Error llamando API: " & ex.Message)
            Return String.Empty
        End Try
    End Function
    ' ============================================================
    '  RECORRER CARPETA Y SUBCARPETAS RECURSIVAMENTE
    ' Usa la SharePoint REST API v2 (Microsoft Graph compatible)
    ' ============================================================
    Private Sub RecorrerCarpetaRecursiva(driveId As String,
                                          rutaCarpeta As String,
                                          fechaDesde As Date,
                                          fechaHasta As Date)
        Try
            Dim siteUrl As String = "https://lasacol-my.sharepoint.com"

            ' Construir la URL de la API para listar el contenido de la carpeta
            ' Se usa la ruta relativa codificada
            Dim rutaCodificada As String = Uri.EscapeUriString(rutaCarpeta).Replace("&", "%26")
            Dim apiUrl As String = siteUrl & "/_api/v2.0/drives/" & driveId &
                                   "/root:" & rutaCodificada & ":/children" &
                                   "?$select=name,file,folder,lastModifiedDateTime,@microsoft.graph.downloadUrl" &
                                   "&$top=500"

            Dim cuerpo As String = LlamarApiSharePoint(apiUrl)

            If String.IsNullOrEmpty(cuerpo) Then Return

            ' Parsear respuesta JSON
            Dim json As JObject
            Try
                json = JObject.Parse(cuerpo)
            Catch
                ' Si no es JSON válido, salir
                _errores.Add("Respuesta no válida en carpeta: " & rutaCarpeta)
                Return
            End Try

            Dim items As JArray = TryCast(json("value"), JArray)
            If items Is Nothing Then Return

            ' Iterar por cada elemento (archivo o carpeta)
            For Each item As JToken In items
                Dim nombre As String = item("name")?.ToString()
                If String.IsNullOrEmpty(nombre) Then Continue For
                Dim esArchivo As Boolean = item("file") IsNot Nothing
                Dim esCarpeta As Boolean = item("folder") IsNot Nothing
                If esArchivo Then
                    If nombre.ToLower().EndsWith(".pdf") Then
                        Dim fechaModStr As String = item("lastModifiedDateTime")?.ToString()
                        Dim fechaMod As Date
                        If Date.TryParse(fechaModStr, fechaMod) Then
                            fechaMod = fechaMod.ToLocalTime()
                            If fechaMod.Date >= fechaDesde.Date AndAlso fechaMod.Date <= fechaHasta.Date Then
                                Dim urlDescarga As String = item("@microsoft.graph.downloadUrl")?.ToString()
                                If Not String.IsNullOrEmpty(urlDescarga) Then
                                    DescargarPdf(urlDescarga, nombre, rutaCarpeta, fechaMod)
                                Else
                                    _errores.Add("Sin URL de descarga para: " & nombre)
                                End If
                            End If
                        End If
                    End If

                ElseIf esCarpeta Then
                    Dim subRuta As String = rutaCarpeta.TrimEnd("/"c) & "/" & nombre
                    RecorrerCarpetaRecursiva(driveId, subRuta, fechaDesde, fechaHasta)
                End If
            Next

            Dim nextLink As String = json("@odata.nextLink")?.ToString()
            If Not String.IsNullOrEmpty(nextLink) Then
                ProcesarPaginaSiguiente(driveId, nextLink, rutaCarpeta, fechaDesde, fechaHasta)
            End If

        Catch ex As Exception
            _errores.Add("Error en carpeta '" & rutaCarpeta & "': " & ex.Message)
        End Try
    End Sub
    Private Sub ProcesarPaginaSiguiente(driveId As String,
                                         nextLink As String,
                                         rutaCarpeta As String,
                                         fechaDesde As Date,
                                         fechaHasta As Date)
        Try
            _driver.Navigate().GoToUrl(nextLink)
            Thread.Sleep(2000)

            Dim cuerpo As String = _driver.FindElement(By.TagName("body")).Text.Trim()
            If String.IsNullOrEmpty(cuerpo) Then Return

            Dim json As JObject = JObject.Parse(cuerpo)
            Dim items As JArray = TryCast(json("value"), JArray)
            If items Is Nothing Then Return

            For Each item As JToken In items
                Dim nombre As String = item("name")?.ToString()
                If String.IsNullOrEmpty(nombre) Then Continue For

                Dim esArchivo As Boolean = item("file") IsNot Nothing
                Dim esCarpeta As Boolean = item("folder") IsNot Nothing

                If esArchivo AndAlso nombre.ToLower().EndsWith(".pdf") Then
                    Dim fechaModStr As String = item("lastModifiedDateTime")?.ToString()
                    Dim fechaMod As Date
                    If Date.TryParse(fechaModStr, fechaMod) Then
                        fechaMod = fechaMod.ToLocalTime()
                        If fechaMod.Date >= fechaDesde.Date AndAlso fechaMod.Date <= fechaHasta.Date Then
                            Dim urlDescarga As String = item("@microsoft.graph.downloadUrl")?.ToString()
                            If Not String.IsNullOrEmpty(urlDescarga) Then
                                DescargarPdf(urlDescarga, nombre, rutaCarpeta, fechaMod)
                            End If
                        End If
                    End If
                ElseIf esCarpeta Then
                    Dim subRuta As String = rutaCarpeta.TrimEnd("/"c) & "/" & nombre
                    RecorrerCarpetaRecursiva(driveId, subRuta, fechaDesde, fechaHasta)
                End If
            Next
            Dim siguienteLink As String = json("@odata.nextLink")?.ToString()
            If Not String.IsNullOrEmpty(siguienteLink) Then
                ProcesarPaginaSiguiente(driveId, siguienteLink, rutaCarpeta, fechaDesde, fechaHasta)
            End If

        Catch ex As Exception
            _errores.Add("Error en paginación de '" & rutaCarpeta & "': " & ex.Message)
        End Try
    End Sub

    Private Sub DescargarPdf(urlDescarga As String,
                              nombreArchivo As String,
                              rutaCarpeta As String,
                              fechaModificacion As Date)
        Try
            Dim subcarpeta As String = Path.Combine(CARPETA_DESTINO,
                                                     fechaModificacion.ToString("yyyy-MM-dd"))
            If Not Directory.Exists(subcarpeta) Then
                Directory.CreateDirectory(subcarpeta)
            End If

            Dim rutaDestino As String = Path.Combine(subcarpeta, nombreArchivo)

            If File.Exists(rutaDestino) Then
                Dim nombreSinExt As String = Path.GetFileNameWithoutExtension(nombreArchivo)
                Dim ext As String = Path.GetExtension(nombreArchivo)
                rutaDestino = Path.Combine(subcarpeta,
                                           nombreSinExt & "_" & DateTime.Now.Ticks.ToString() & ext)
            End If

            Using wc As New WebClient()
                Dim cookieStr As String = String.Join("; ",
                    _driver.Manage().Cookies.AllCookies.Select(
                        Function(c) c.Name & "=" & c.Value))

                wc.Headers.Add(HttpRequestHeader.Cookie, cookieStr)
                wc.Headers.Add(HttpRequestHeader.UserAgent,
                               "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")
                wc.Headers.Add(HttpRequestHeader.Accept,
                               "application/pdf,application/octet-stream")

                wc.DownloadFile(urlDescarga, rutaDestino)
            End Using

            _archivosDescargados.Add(nombreArchivo &
                                     " | Modificado: " & fechaModificacion.ToString("dd/MM/yyyy") &
                                     " | Carpeta: " & rutaCarpeta)

        Catch ex As Exception
            _errores.Add("Error descargando '" & nombreArchivo & "': " & ex.Message)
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

End Class