Imports System
Imports System.Collections.Generic
Imports System.Data.SqlClient
Imports System.IO
Imports System.IO.Compression
Imports System.Net
Imports System.Security.Cryptography.X509Certificates
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Web.UI
Imports Azure
Imports Azure.Storage.Blobs
Imports Azure.Storage.Blobs.Models
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports Newtonsoft.Json.Linq
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Imports OpenQA.Selenium
Imports OpenQA.Selenium.Chrome
Imports OpenQA.Selenium.Support.UI
Imports UglyToad.PdfPig
Imports ClosedXML.Excel
Imports iText.Kernel.Pdf
Imports iText.Kernel.Utils

Public Class ProcesoDrive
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


    Private Const SHAREPOINT_URL As String = "https://lasacol-my.sharepoint.com/:f:/g/personal/julieth_araque_talma_com_co/IgC22t-T0LPcQKb8I3Gkhsb_AZqc1lIq2h-5Eknfaejxkl0?e=5%3aUUhXQz&at=9"

    Private Const CARPETA_DESTINO As String = "\\FILE-SERVER\Operaciones\CAREN"

    Private Const RUTA_RAIZ_SHAREPOINT As String =
        "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026"

    Private Const TIMEOUT_LOGIN_SEGUNDOS As Integer = 300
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

            MostrarExito(" Proceso SAI completado para la fecha: " & fechaSeleccionada.ToString("dd/MM/yyyy"))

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
                    If String.IsNullOrEmpty(entry.Name) Then Continue For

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

                ' Fechas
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
            lblMensaje.Text = "Fecha inválida. Verifique el campo Fecha Desde."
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

        ' ── Buscar el PDF directamente por nombre ──
        Dim nombreArchivoPdf As String = $"{numRadicacion}.pdf"
        Dim fileClient = dirClient.GetFileClient(nombreArchivoPdf)

        ' ── Si no existe con ese nombre, tomar el primer PDF de la carpeta ──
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

        ' ── Descargar y enviar al navegador ──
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
            sql = $"UPDATE RADICACIONES_RESULTADO_CARGA SET " &
              $"FECHA_INICIO_INCAPACIDAD = '{txtModalFechaIni.Text}', " &
              $"FECHA_FIN_INCAPACIDAD = '{txtModalFechaFin.Text}', " &
              $"DIAS_INCAPACIDAD = '{txtModalDias.Text}', " &
              $"DIAGNOSTICO = '{txtModalDiagnostico.Text}', " &
              $"OBSERV = '{txtModalOBSERV.Text}' " &
              $"WHERE NO_RADICACION = '{noRad}' AND NUMERO_IDENTIFICACION = '{numIdent}'"
            cls.Ejecutar(sql)
            MostrarExito("Registro actualizado correctamente.")
        Catch ex As Exception
            MostrarError("Error al actualizar: " & ex.Message)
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

                ' ── PRE-CARGAR registros del Excel ──────────────────────────
                ' Columnas: Col2=Cedula | Col3=Nombre | Col4=Apellidos
                Dim registrosExcel As New List(Of (fila As Integer, cedula As String, nombre As String, apellidos As String))

                For row As Integer = 4 To rowCount
                    Dim motivo As String = If(worksheet.Cells(row, 16).Text?.Trim(), "")
                    If motivo.Equals("INCAPACIDAD ENTREGA DOCUMENTOS FISICOS",
                                StringComparison.OrdinalIgnoreCase) Then Continue For

                    Dim cedula As String = Text.RegularExpressions.Regex.Replace(
                        If(worksheet.Cells(row, 2).Text?.Trim(), ""), "\D", "")
                    Dim nombre As String = If(worksheet.Cells(row, 3).Text?.Trim(), "").ToUpper()
                    Dim apellidos As String = If(worksheet.Cells(row, 4).Text?.Trim(), "").ToUpper()

                    If Not String.IsNullOrEmpty(cedula) Then
                        registrosExcel.Add((row, cedula, nombre, apellidos))
                    End If
                Next

                ' ── Filtrar PDFs ─────────────────────────────────────────────
                Dim archivosPdf = archivosEnMemoria.Where(
                    Function(kv) kv.Key.ToLower().EndsWith(".pdf")).ToList()

                If archivosPdf.Count = 0 Then
                    MostrarAdvertencia("No se encontraron PDFs dentro del ZIP.")
                    Return
                End If

                ' ── Procesar cada PDF ─────────────────────────────────────────
                For Each kvPdf In archivosPdf
                    Dim nombreArchivo As String = Path.GetFileName(kvPdf.Key)
                    Dim pdfStream As MemoryStream = kvPdf.Value

                    Dim registroEncontrado As (fila As Integer, cedula As String, nombre As String, apellidos As String) =
                        Nothing
                    Dim metodoUsado As String = ""

                    ' ── MÉTODO 1: Extraer cédulas desde el contenido del PDF ──
                    pdfStream.Position = 0
                    Dim cedulasEncontradas = ExtraerCedulasDesdePdfStreamSai(pdfStream, nombreArchivo)

                    System.Diagnostics.Debug.WriteLine(
                        $"PDF: {nombreArchivo} → cédulas OCR: {String.Join(", ", cedulasEncontradas)}")

                    If cedulasEncontradas.Count > 0 Then

                        ' Recopilar TODOS los registros que coincidan con alguna cédula OCR
                        Dim candidatos As New List(Of (fila As Integer, cedula As String, nombre As String, apellidos As String))
                        For Each reg In registrosExcel
                            If cedulasEncontradas.Any(Function(c) CedulaCoincideSai(reg.cedula, c)) Then
                                candidatos.Add(reg)
                            End If
                        Next

                        If candidatos.Count = 1 Then
                            ' ── Un solo candidato → resultado directo
                            registroEncontrado = candidatos(0)
                            metodoUsado = "CEDULA_PDF"

                        ElseIf candidatos.Count > 1 Then
                            ' ── Varios candidatos → desambiguar usando el nombre del PDF
                            System.Diagnostics.Debug.WriteLine(
                                $"  ⚠ {candidatos.Count} candidatos por cédula. " &
                                "Desambiguando por nombre del PDF...")

                            registroEncontrado = DesambiguarPorNombrePdf(nombreArchivo, candidatos)
                            metodoUsado = "CEDULA_PDF+NOMBRE"

                            System.Diagnostics.Debug.WriteLine(
                                $"  → Seleccionado: {registroEncontrado.nombre} " &
                                $"{registroEncontrado.apellidos} (cédula: {registroEncontrado.cedula})")
                        End If
                    End If

                    ' ── MÉTODO 2 (FALLBACK): Buscar por nombre del PDF en el Excel ──
                    If registroEncontrado.cedula Is Nothing Then
                        System.Diagnostics.Debug.WriteLine(
                            $"PDF: {nombreArchivo} → no encontrado por cédula, intentando por nombre...")
                        registroEncontrado = BuscarRegistroPorNombrePdf(nombreArchivo, registrosExcel)
                        If registroEncontrado.cedula IsNot Nothing Then
                            metodoUsado = "NOMBRE_PDF"
                        End If
                    End If

                    ' ── COINCIDENCIA ENCONTRADA → subir al destino correcto ──
                    If registroEncontrado.cedula IsNot Nothing Then
                        Dim row As Integer = registroEncontrado.fila

                        Dim fechaInicioStr As String = ""
                        Try
                            fechaInicioStr = DateTime.Parse(worksheet.Cells(row, 8).Text).ToString("ddMMyy")
                        Catch
                            fechaInicioStr = fechaSeleccionada.ToString("ddMMyy")
                        End Try

                        Dim ultimos4 As String = If(registroEncontrado.cedula.Length >= 4,
                            registroEncontrado.cedula.Substring(registroEncontrado.cedula.Length - 4),
                            registroEncontrado.cedula).TrimStart("0"c)
                        If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"

                        Dim nuevoNombre As String = $"{ultimos4}{fechaInicioStr}.pdf"
                        Dim rutaBlob As String = AZURE_RUTA_BASE & fechaCarpeta & "/" &
                                                 registroEncontrado.cedula & "/" & nuevoNombre
                        rutaBlob = ObtenerRutaBlobDisponible(rutaBlob)

                        pdfStream.Position = 0
                        SubirArchivoAzure(pdfStream, rutaBlob)

                        System.Diagnostics.Debug.WriteLine(
                            $"PDF '{nombreArchivo}' subido como '{nuevoNombre}' (método: {metodoUsado})")

                    Else
                        ' ── SIN COINCIDENCIA → subir a PENDIENTES y CONTINUAR ──
                        System.Diagnostics.Debug.WriteLine(
                            $"PDF '{nombreArchivo}' → sin coincidencia. Moviendo a PENDIENTES...")

                        Dim rutaPendiente As String = AZURE_RUTA_BASE & fechaCarpeta &
                                                      "/PENDIENTES/" & nombreArchivo
                        rutaPendiente = ObtenerRutaBlobDisponible(rutaPendiente)

                        pdfStream.Position = 0
                        SubirArchivoAzure(pdfStream, rutaPendiente)

                        MostrarAdvertencia(
                            $"PDF '{nombreArchivo}': sin coincidencia por cédula ni por nombre. " &
                            "Guardado en PENDIENTES.")
                    End If
                Next ' ← Continúa con el siguiente PDF sin detener el proceso

                ' ── Generar Excel de radicación ──────────────────────────────
                excelStream.Position = 0
                GenerarExcelIncapacidadAzure(excelStream, fechaSeleccionada, fechaCarpeta)

            End Using

        Catch ex As Exception
            MostrarError("Error al procesar PDFs hacia Azure: " & ex.Message)
        End Try
    End Sub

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

        Dim mejorRegistro = candidatos(0) ' fallback = primer candidato
        Dim mejorPuntaje As Integer = -1

        For Each reg In candidatos
            Dim nombreCompleto As String = (reg.nombre & " " & reg.apellidos).ToUpper()
            Dim puntaje As Integer = tokens.Where(Function(t) nombreCompleto.Contains(t)).Count()
            System.Diagnostics.Debug.WriteLine(
                $"    Candidato: {reg.nombre} {reg.apellidos} (ced:{reg.cedula}) puntaje:{puntaje}")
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

        System.Diagnostics.Debug.WriteLine(
            $"  BuscarPorNombre '{nombrePdf}' → tokens: {String.Join("|", tokens)}")

        If tokens.Count = 0 Then Return Nothing

        Dim mejorRegistro As (fila As Integer, cedula As String, nombre As String, apellidos As String) = Nothing
        Dim mejorPuntaje As Integer = 0

        For Each reg In registros
            Dim nombreCompleto As String = (reg.nombre & " " & reg.apellidos).ToUpper()
            Dim coincidencias As Integer = tokens.Where(
                Function(t) nombreCompleto.Contains(t)).Count()

            ' Umbral: 2 tokens, o 1 si algún token tiene 6+ caracteres
            Dim umbral As Integer = If(tokens.Any(Function(t) t.Length >= 6), 1, 2)

            If coincidencias >= umbral AndAlso coincidencias > mejorPuntaje Then
                mejorPuntaje = coincidencias
                mejorRegistro = reg
            End If
        Next

        If mejorRegistro.cedula IsNot Nothing Then
            System.Diagnostics.Debug.WriteLine(
                $"  → Coincidencia por nombre: {mejorRegistro.nombre} {mejorRegistro.apellidos} " &
                $"(cédula: {mejorRegistro.cedula}, puntaje: {mejorPuntaje})")
        Else
            System.Diagnostics.Debug.WriteLine("  → Sin coincidencia por nombre.")
        End If

        Return mejorRegistro
    End Function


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
    Private Sub BindGrid()
        Dim dt As DataTable = CType(Session("dtDatos"), DataTable)
        GridView1.DataSource = dt
        GridView1.DataBind()
    End Sub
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
                Dim wsOrigen = workbookOrigen.Workbook.Worksheets(0)
                Dim rowCount As Integer = wsOrigen.Dimension.End.Row
                Dim usuarioCarga As String = If(Session("usuario")?.ToString(), "SISTEMA")
                Dim fechaCarga As Date = Date.Today

                Using conn As New SqlClient.SqlConnection(databaseO)
                    conn.Open()

                    For row As Integer = 4 To rowCount
                        ' ── Saltar filas excluidas ──────────────────────────
                        Dim motivo As String = If(wsOrigen.Cells(row, 16).Text?.Trim(), "")
                        If motivo.Equals("INCAPACIDAD ENTREGA DOCUMENTOS FISICOS",
                              StringComparison.OrdinalIgnoreCase) Then Continue For

                        ' ── Leer campos del Excel origen ────────────────────
                        Dim cedula As String = If(wsOrigen.Cells(row, 2).Text?.Trim(), "")
                        If String.IsNullOrEmpty(cedula) Then Continue For

                        Dim fechaInicio As Date
                        Dim fechaFin As Date
                        If Not Date.TryParse(wsOrigen.Cells(row, 8).Text, fechaInicio) Then Continue For
                        If Not Date.TryParse(wsOrigen.Cells(row, 9).Text, fechaFin) Then Continue For

                        Dim fechaRadicacion As String = fechaInicio.ToString("ddMMyy")
                        Dim dias As Integer = 0
                        Integer.TryParse(If(wsOrigen.Cells(row, 10).Text?.Trim(), "0"), dias)
                        Dim diagnostico As String = If(wsOrigen.Cells(row, 14).Text?.Trim(), "")

                        ' ── Calcular NO_RADICACION ───────────────────────────
                        Dim ultimos4 As String = If(cedula.Length >= 4,
                        cedula.Substring(cedula.Length - 4), cedula).TrimStart("0"c)
                        If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                        Dim noRadicacion As String = $"{ultimos4}{fechaRadicacion}"

                        ' ── FECCAU ───────────────────────────────────────────
                        Dim feccau As Date = ObtenerFechaFECCAUSai(fechaSeleccionada)

                        ' ── Verificar si ya existe el NO_RADICACION ──────────
                        Dim sqlCheck As String =
                        "SELECT COUNT(1) FROM RADICACIONES_RESULTADO_CARGA " &
                        "WHERE NO_RADICACION = @noRad AND NIT = '892400643'"
                        Using cmdCheck As New SqlClient.SqlCommand(sqlCheck, conn)
                            cmdCheck.Parameters.AddWithValue("@noRad", noRadicacion)
                            Dim existe As Integer = CInt(cmdCheck.ExecuteScalar())
                            If existe > 0 Then
                                System.Diagnostics.Debug.WriteLine(
                                $"  Fila {row}: NO_RADICACION '{noRadicacion}' ya existe, omitiendo.")
                                Continue For
                            End If
                        End Using

                        ' ── INSERT ───────────────────────────────────────────
                        Dim sqlInsert As String =
                        "INSERT INTO RADICACIONES_RESULTADO_CARGA " &
                        "(NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECRECEMP, FECHA_RECEPCION, " &
                        " FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, " &
                        " DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, " &
                        " TRAMITE, DOCUMENTO_ANEXO, TOTAL_DOCUMENTOS_ENTREGADOS, PRORGA, " &
                        " OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, " &
                        " TXTNUMINCEPS, FLGREL, FECCAU, VALINC, " &
                        " ESTADO_CARGA, FECUSUARIOCARGA, USUARIO_CARGA) " &
                        "VALUES " &
                        "(@noRad, '892400643', @cedula, @fecRecEmp, @fecRecepcion, " &
                        " @fecInicio, @fecFin, @dias, " &
                        " @diagnostico, 1, 1, 1, " &
                        " 1, '1', 1, '1', " &
                        " '', '', '', '', '', " &
                        " '', 'S', @feccau, 1, " &
                        " 'PENDIENTE', @fechaCarga, @usuario)"
                        Using cmd As New SqlClient.SqlCommand(sqlInsert, conn)
                            cmd.Parameters.AddWithValue("@noRad", noRadicacion)
                            cmd.Parameters.AddWithValue("@cedula", cedula)
                            cmd.Parameters.AddWithValue("@fecRecEmp", fechaSeleccionada.Date)
                            cmd.Parameters.AddWithValue("@fecRecepcion", fechaSeleccionada.Date)
                            cmd.Parameters.AddWithValue("@fecInicio", fechaInicio.Date)
                            cmd.Parameters.AddWithValue("@fecFin", fechaFin.Date)
                            cmd.Parameters.AddWithValue("@dias", dias)
                            cmd.Parameters.AddWithValue("@diagnostico", diagnostico)
                            cmd.Parameters.AddWithValue("@feccau", feccau.Date)
                            cmd.Parameters.AddWithValue("@fechaCarga", fechaCarga)
                            cmd.Parameters.AddWithValue("@usuario", usuarioCarga)
                            cmd.ExecuteNonQuery()
                        End Using

                        ' ── VALIDAR ESTADO_CARGA ─────────────────────────────────
                        Dim estadoCarga As String = "OK"

                        ' 1. Verificar si el empleado existe
                        Dim sqlEmp As String =
                            "SELECT COUNT(1) FROM " & databaseO & "..EMPLEADO " &
                            "WHERE NUMERO_IDENTIFICACION = @cedula AND NIT = '892400643'"
                        Using cmdEmp As New SqlClient.SqlCommand(sqlEmp, conn)
                            cmdEmp.Parameters.AddWithValue("@cedula", cedula)
                            Dim existeEmp As Integer = CInt(cmdEmp.ExecuteScalar())
                            If existeEmp = 0 Then
                                estadoCarga = "EMPLEADO NO EXISTE"
                            End If
                        End Using

                        ' 2. Solo si el empleado existe, verificar duplicado en RADICACIONES
                        If estadoCarga = "OK" Then
                            Dim sqlRad As String =
                                "SELECT COUNT(1) FROM " & database & "..RADICACIONES " &
                                "WHERE NO_RADICACION = @noRad AND NIT = '892400643'"
                            Using cmdRad As New SqlClient.SqlCommand(sqlRad, conn)
                                cmdRad.Parameters.AddWithValue("@noRad", noRadicacion)
                                Dim existeRad As Integer = CInt(cmdRad.ExecuteScalar())
                                If existeRad > 0 Then
                                    estadoCarga = "DUPLICADA"
                                End If
                            End Using
                        End If

                        ' 3. Actualizar ESTADO_CARGA en el registro recién insertado
                        Dim sqlUpdate As String =
                            "UPDATE RADICACIONES_RESULTADO_CARGA " &
                            "SET ESTADO_CARGA = @estado " &
                            "WHERE NO_RADICACION = @noRad AND NIT = '892400643'"
                        Using cmdUpd As New SqlClient.SqlCommand(sqlUpdate, conn)
                            cmdUpd.Parameters.AddWithValue("@estado", estadoCarga)
                            cmdUpd.Parameters.AddWithValue("@noRad", noRadicacion)
                            cmdUpd.ExecuteNonQuery()
                        End Using

                        System.Diagnostics.Debug.WriteLine(
                            $"  INSERT OK: {noRadicacion} | cédula: {cedula} | estado: {estadoCarga}")

                    Next
                End Using
                CargarGridFormularios(fechaSeleccionada, fechaSeleccionada, "892400643")
                btnCargar.Visible = True
                btnAzure.Visible = True
                btnDescargarPdfs.Visible = True
                imgbttActualizar_Click.Visible = True
                btnEliminar.Visible = True

            End Using

        Catch ex As Exception
            MostrarError("Error al insertar radicaciones en BD: " & ex.Message)
        End Try
    End Sub
    Private Function ObtenerFechaFECCAUSai(fecha As Date) As Date
        If fecha.Month = 2 Then
            Return New Date(fecha.Year, fecha.Month, Date.DaysInMonth(fecha.Year, fecha.Month))
        End If
        Return New Date(fecha.Year, fecha.Month, 30)
    End Function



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

    Protected Sub btnAzure_Click(sender As Object, e As EventArgs) Handles btnAzure.Click
        Dim share As New ShareClient(connectionStringAzure, shareName)
        For Each row As GridViewRow In GridView1.Rows
            If row.RowType <> DataControlRowType.DataRow Then Continue For
            Dim numRadicacion As String = GridView1.DataKeys(row.RowIndex).Values("NO_RADICACION").ToString().Trim()
            Dim numeroIdent As String = GridView1.DataKeys(row.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
            Dim nit As String = GridView1.DataKeys(row.RowIndex).Values("NIT").ToString().Trim()
            Dim remoteDirOrigen As String = $"PROCESOS_RADICACION/{nit}/{numeroIdent}/{numRadicacion}"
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
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Proceso completado. PDFs desbloqueados, unidos y subidos en bloques.');", True)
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

            Dim carpetaServidor As String = Server.MapPath("~/TempPdfs/")
            If Not Directory.Exists(carpetaServidor) Then
                Directory.CreateDirectory(carpetaServidor)
            End If

            Dim rutaBaseLocal As String = Path.Combine(carpetaServidor, fechaStr)
            If Directory.Exists(rutaBaseLocal) Then
                Directory.Delete(rutaBaseLocal, True)
            End If
            Directory.CreateDirectory(rutaBaseLocal)

            Dim totalUnidos As Integer = 0
            Dim errores As New List(Of String)

            Dim query As String = "SELECT NO_RADICACION, NUMERO_IDENTIFICACION, NIT 
                               FROM RADICACIONES_RESULTADO_CARGA 
                               WHERE CAST(FECHA_RECEPCION AS DATE) = @fecha"

            Using conn As New SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
                Using cmd As New SqlCommand(query, conn)
                    cmd.Parameters.AddWithValue("@fecha", fechaIniSelec)
                    conn.Open()
                    Using rdr As SqlDataReader = cmd.ExecuteReader()
                        While rdr.Read()
                            Dim numRadicacion As String = rdr("NO_RADICACION").ToString().Trim()
                            Dim numeroIdent As String = rdr("NUMERO_IDENTIFICACION").ToString().Trim()
                            Dim nit As String = rdr("NIT").ToString().Trim()

                            If String.IsNullOrWhiteSpace(numRadicacion) OrElse
                           String.IsNullOrWhiteSpace(numeroIdent) OrElse
                           String.IsNullOrWhiteSpace(nit) Then
                                errores.Add($"Faltan datos - Rad:{numRadicacion}, ID:{numeroIdent}, NIT:{nit}")
                                Continue While
                            End If

                            ' ── Ruta correcta: PROCESOS_RADICACION/{nit}/{yyyyMMdd}/{cedula} ──
                            Dim remoteDir As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{numeroIdent}"
                            Dim share As New ShareClient(connectionStringAzure, shareName)
                            Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)

                            System.Diagnostics.Debug.WriteLine($"Buscando en Azure: {remoteDir}")

                            If Not dirClient.Exists().Value Then
                                errores.Add($"No existe carpeta en Azure: {remoteDir}")
                                Continue While
                            End If

                            Dim pdfStreams As New List(Of MemoryStream)
                            Dim archivosProblematicos As New List(Of String)

                            ' ── Buscar primero el archivo directo {numRadicacion}.pdf ──
                            Dim nombreArchivoPdf As String = $"{numRadicacion}.pdf"
                            Dim fileClientDirecto = dirClient.GetFileClient(nombreArchivoPdf)

                            If fileClientDirecto.Exists().Value Then
                                ' ── Archivo encontrado directamente ──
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
                                            pdfStreams.Add(New MemoryStream(pdfBytes))
                                        Catch ex As Exception
                                            archivosProblematicos.Add($"{nombreArchivoPdf}: {ex.Message}")
                                            errores.Add($"Error procesando {nombreArchivoPdf}: {ex.Message}")
                                        End Try
                                    End Using
                                Catch ex As Exception
                                    errores.Add($"Error descargando {nombreArchivoPdf}: {ex.Message}")
                                End Try
                            Else
                                ' ── Fallback: listar todos los PDFs de la carpeta ──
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
                                                    pdfStreams.Add(New MemoryStream(pdfBytes))
                                                Catch ex As Exception
                                                    archivosProblematicos.Add($"{item.Name}: {ex.Message}")
                                                    errores.Add($"Error procesando {item.Name}: {ex.Message}")
                                                End Try
                                            End Using
                                        Catch ex As Exception
                                            errores.Add($"Error descargando {item.Name}: {ex.Message}")
                                            Continue For
                                        End Try
                                    End If
                                Next
                            End If

                            If pdfStreams.Count = 0 Then
                                errores.Add($"No hay PDFs válidos en {remoteDir}")
                                If archivosProblematicos.Count > 0 Then
                                    errores.Add($"Archivos problemáticos: {String.Join(", ", archivosProblematicos)}")
                                End If
                                Continue While
                            End If

                            ' ── Unir PDFs y guardar local ──
                            Try
                                Dim outputDoc As New PdfSharp.Pdf.PdfDocument()
                                For Each msStream In pdfStreams
                                    Try
                                        msStream.Position = 0
                                        Dim input = PdfSharp.Pdf.IO.PdfReader.Open(msStream,
                                        PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                                        For i = 0 To input.PageCount - 1
                                            outputDoc.AddPage(input.Pages(i))
                                        Next
                                    Catch ex As Exception
                                        errores.Add($"Error procesando PDF en {numRadicacion}: {ex.Message}")
                                    End Try
                                Next

                                If outputDoc.PageCount > 0 Then
                                    Dim rutaIdent As String = Path.Combine(rutaBaseLocal, numeroIdent)
                                    If Not Directory.Exists(rutaIdent) Then
                                        Directory.CreateDirectory(rutaIdent)
                                    End If
                                    Dim rutaPDF As String = Path.Combine(rutaIdent, $"{numRadicacion}.pdf")
                                    outputDoc.Save(rutaPDF)
                                    totalUnidos += 1
                                    System.Diagnostics.Debug.WriteLine($"PDF guardado: {rutaPDF}")

                                    If archivosProblematicos.Count > 0 Then
                                        RegistrarLog($"PDF {numRadicacion} unido con advertencias: {String.Join(", ", archivosProblematicos)}",
                                           "WARNING", Session("usuario"), "DescargarPdfs", numRadicacion)
                                    End If
                                End If
                            Catch ex As Exception
                                errores.Add($"Error uniendo PDF {numRadicacion}: {ex.Message}")
                            End Try

                        End While
                    End Using
                End Using
            End Using

            If totalUnidos = 0 Then
                Dim msgError As String = "No se pudo procesar ningún PDF. Verifica los datos y la conexión a Azure."
                If errores.Count > 0 Then
                    msgError &= "<br/>" & String.Join("<br/>", errores)
                    RegistrarLog(String.Join(vbCrLf, errores), "ERROR", Session("usuario"), "DescargarPdfs", "")
                End If
                reportarError(msgError)
                Return
            End If

            ' ── Crear ZIP y enviar al cliente ──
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
                RegistrarLog($"Procesados: {totalUnidos}. Errores: {String.Join("; ", errores)}",
                "WARNING", Session("usuario"), "DescargarPdfs", "")
            End If

        Catch ex As Exception
            reportarError($"Error general: {ex.Message}")
            RegistrarLog(ex.ToString(), "ERROR", Session("usuario"), "DescargarPdfs", "")
        End Try
    End Sub

    Private Function DesbloquearPdfParaFusion(pdfBytes As Byte(), password As String, nombreArchivo As String) As Byte()
        Try
            Using msTest As New MemoryStream(pdfBytes)
                Dim testReader As New iText.Kernel.Pdf.PdfReader(msTest)
                Using testDoc As New iText.Kernel.Pdf.PdfDocument(testReader)
                    If Not testDoc.GetReader().IsEncrypted() Then
                        Return pdfBytes
                    End If
                End Using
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
                                Dim numPages = pdfDoc.GetNumberOfPages()
                                For i = 1 To numPages
                                    Dim page = pdfDoc.GetPage(i)
                                    Dim resources = page.GetResources()
                                Next
                            End Using
                        End Using
                        Return msOutput.ToArray()
                    End Using
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Método 2 falló para {nombreArchivo}: {ex.Message}",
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
                    Return msOutput.ToArray()
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Método 3 (PdfSharp) falló para {nombreArchivo}: {ex.Message}",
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
            RegistrarLog($"Método 4 falló para {nombreArchivo}: {ex.Message}",
                   "WARNING", Session("usuario"), "DesbloquearPDF", password)
        End Try
        Throw New Exception($"No se pudo desbloquear {nombreArchivo} con ningún método disponible")
    End Function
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
                sql = $"SELECT * FROM {databaseO}..EMPLEADO 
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
        opciones.AddArgument("--disable-blink-features=AutomationControlled")

        ' Preferencias de descarga
        Dim preferencias As New Dictionary(Of String, Object) From {
        {"download.default_directory", CARPETA_DESTINO},
        {"download.prompt_for_download", False},
        {"download.directory_upgrade", True},
        {"plugins.always_open_pdf_externally", True},
        {"safebrowsing.enabled", False}
    }
        opciones.AddUserProfilePreference("prefs", preferencias)

        ' Eliminar flag de automatización
        opciones.AddExcludedArgument("enable-automation")
        opciones.AddAdditionalOption("useAutomationExtension", False)

        Dim rutaChromeDriver As String = Server.MapPath("~/WebDrivers/")
        Dim servicio As ChromeDriverService = ChromeDriverService.CreateDefaultService(rutaChromeDriver)
        servicio.HideCommandPromptWindow = True

        _driver = New ChromeDriver(servicio, opciones)

        ' Navegar directamente a la carpeta compartida
        _driver.Navigate().GoToUrl(SHAREPOINT_URL)

        ' --- Paso 2: Esperar que el usuario haga login manualmente ---
        Dim mensajeLogin As String = "✔ Se abrió Chrome con el SharePoint. " &
        "Por favor complete el login en el navegador.<br/><br/>" &
        "<strong>INSTRUCCIONES:</strong><br/>" &
        "1. En la ventana de Chrome, ingrese su correo electrónico: julieth.araque@talma.com.co<br/>" &
        "2. Ingrese su contraseña<br/>" &
        "3. Si solicita código de verificación, ingréselo<br/>" &
        "4. Una vez autenticado, el proceso continuará automáticamente<br/>" &
        "5. <span style='color:red;font-weight:bold;'>NO CIERRE LA VENTANA DEL NAVEGADOR</span><br/>" &
        "<br/><span style='color:blue;'>Tiene 5 minutos para completar el login.</span>"

        MostrarAdvertencia(mensajeLogin)
        Response.Flush()

        ' Esperar login (300 segundos = 5 minutos)
        Dim loginExitoso As Boolean = EsperarLoginManual(300)

        If Not loginExitoso Then
            MostrarError("Tiempo de espera agotado (5 minutos). No se completó el login. " &
                     "Por favor, intente nuevamente.")
            If _driver IsNot Nothing Then
                Try
                    _driver.Quit()
                Catch
                End Try
                _driver = Nothing
            End If
            Return
        End If

        ' Pequeña pausa para que cargue completamente
        Thread.Sleep(5000)

        ' --- Paso 3: Obtener el Drive ID del OneDrive ---
        Dim driveId As String = ObtenerDriveIdCorregido()

        If String.IsNullOrEmpty(driveId) Then
            MostrarError("No se pudo obtener el identificador del Drive. " &
                     "Verifique que el login fue exitoso y que tiene acceso a la carpeta.")

            ' Intentar método alternativo
            driveId = ObtenerDriveIdAlternativo()

            If String.IsNullOrEmpty(driveId) Then
                Return
            End If
        End If

        ' --- Paso 4: Recorrer carpetas y subcarpetas recursivamente ---
        _archivosDescargados.Clear()
        _errores.Clear()

        RecorrerCarpetaRecursivaCorregido(driveId, RUTA_RAIZ_SHAREPOINT, fechaDesde, fechaHasta)

        ' --- Paso 5: Mostrar resultado final ---
        If _archivosDescargados.Count > 0 Then
            Dim sb As New System.Text.StringBuilder()
            sb.AppendLine("✔ Se descargaron " & _archivosDescargados.Count & " archivo(s) PDF")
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

        ' Cerrar el driver al finalizar
        If _driver IsNot Nothing Then
            Try
                Thread.Sleep(2000)
                _driver.Quit()
            Catch
            End Try
            _driver = Nothing
        End If
    End Sub
    Private Function ObtenerDriveIdCorregido() As String
        Try
            ' ✅ Asegurar que estamos en el dominio de SharePoint (no navegar fuera)
            Dim urlActual As String = _driver.Url
            If Not urlActual.Contains("lasacol-my.sharepoint.com") Then
                _driver.Navigate().GoToUrl(
                "https://lasacol-my.sharepoint.com/personal/julieth_araque_talma_com_co/_layouts/15/onedrive.aspx")
                Thread.Sleep(4000)
            End If

            ' ✅ Llamada relativa — usa cookies de sesión automáticamente
            Dim scriptAsync As String = "
            var callback = arguments[arguments.length - 1];
            fetch('/_api/v2.0/me/drive?$select=id', {
                credentials: 'include',
                headers: { 'Accept': 'application/json' }
            })
            .then(r => r.json())
            .then(data => callback(data.id || ''))
            .catch(e => callback('ERROR:' + e.message));
        "
            _driver.Manage().Timeouts().AsynchronousJavaScript = TimeSpan.FromSeconds(20)
            Dim executor As IJavaScriptExecutor = CType(_driver, IJavaScriptExecutor)
            Dim resultado As String = CStr(executor.ExecuteAsyncScript(scriptAsync))

            System.Diagnostics.Debug.WriteLine("DriveId resultado: " & resultado)

            If Not String.IsNullOrEmpty(resultado) AndAlso
           Not resultado.StartsWith("ERROR") Then
                Return resultado
            End If

            _errores.Add("ObtenerDriveId falló: " & resultado)

        Catch ex As Exception
            _errores.Add("Error ObtenerDriveIdCorregido: " & ex.Message)
        End Try
        Return String.Empty
    End Function

    Private Function ObtenerDriveIdAlternativo() As String
        Try
            ' Método alternativo: extraer el drive ID de la URL actual
            Dim urlActual As String = _driver.Url
            Dim match = System.Text.RegularExpressions.Regex.Match(urlActual, "personal/([^/]+)")
            If match.Success Then
                Return match.Groups(1).Value
            End If

            ' Buscar en el HTML algún identificador
            Dim pageSource As String = _driver.PageSource
            match = System.Text.RegularExpressions.Regex.Match(pageSource, "drive[\\s]*:[\\s]*['\""]([^'\""]+)['\""]")
            If match.Success Then
                Return match.Groups(1).Value
            End If

        Catch ex As Exception
            _errores.Add("Error en ObtenerDriveIdAlternativo: " & ex.Message)
        End Try

        Return String.Empty
    End Function

    Private Sub RecorrerCarpetaRecursivaCorregido(driveId As String,
                                               rutaCarpeta As String,
                                               fechaDesde As Date,
                                               fechaHasta As Date)
        Try
            System.Diagnostics.Debug.WriteLine("EXPLORANDO: " & rutaCarpeta)

            ' ✅ Asegurar dominio correcto antes de cada llamada
            Dim urlActual As String = _driver.Url
            If Not urlActual.Contains("lasacol-my.sharepoint.com") Then
                _driver.Navigate().GoToUrl(
                "https://lasacol-my.sharepoint.com/personal/julieth_araque_talma_com_co/_layouts/15/onedrive.aspx")
                Thread.Sleep(3000)
            End If

            ' ✅ Ruta relativa a /_api — mismas cookies, sin Bearer
            Dim rutaCodificada As String = Uri.EscapeDataString(rutaCarpeta)
            Dim apiRelativa As String =
            "/_api/v2.0/drives/" & driveId &
            "/root:" & rutaCodificada & ":/children" &
            "?$select=name,file,folder,lastModifiedDateTime," &
            "%40microsoft.graph.downloadUrl&$top=500"

            Dim scriptAsync As String = "
            var callback = arguments[arguments.length - 1];
            fetch('" & apiRelativa.Replace("'", "\'") & "', {
                credentials: 'include',
                headers: { 'Accept': 'application/json' }
            })
            .then(r => {
                if (!r.ok) return callback('HTTP_ERROR:' + r.status);
                return r.json();
            })
            .then(data => callback(JSON.stringify(data)))
            .catch(e => callback('ERROR:' + e.message));
        "

            _driver.Manage().Timeouts().AsynchronousJavaScript = TimeSpan.FromSeconds(25)
            Dim executor As IJavaScriptExecutor = CType(_driver, IJavaScriptExecutor)
            Dim resultado As String = CStr(executor.ExecuteAsyncScript(scriptAsync))

            System.Diagnostics.Debug.WriteLine("API resultado largo: " & resultado.Length & " chars")

            If String.IsNullOrEmpty(resultado) OrElse
           resultado.StartsWith("ERROR") OrElse
           resultado.StartsWith("HTTP_ERROR") Then
                _errores.Add("API falló en '" & rutaCarpeta & "': " & resultado)
                Return
            End If

            Dim json As JObject = JObject.Parse(resultado)
            Dim items As JArray = TryCast(json("value"), JArray)

            If items Is Nothing OrElse items.Count = 0 Then
                System.Diagnostics.Debug.WriteLine("Carpeta vacía: " & rutaCarpeta)
                Return
            End If

            System.Diagnostics.Debug.WriteLine("Elementos encontrados: " & items.Count)

            For Each item As JToken In items
                Dim nombre As String = item("name")?.ToString()
                If String.IsNullOrEmpty(nombre) Then Continue For

                Dim esCarpeta As Boolean = item("folder") IsNot Nothing

                If Not esCarpeta AndAlso nombre.ToLower().EndsWith(".pdf") Then
                    Dim fechaModStr As String = item("lastModifiedDateTime")?.ToString()
                    Dim fechaMod As Date
                    If Date.TryParse(fechaModStr, fechaMod) Then
                        fechaMod = fechaMod.ToLocalTime()
                        System.Diagnostics.Debug.WriteLine(
                        "PDF: " & nombre & " | " & fechaMod.ToString("dd/MM/yyyy"))

                        If fechaMod.Date >= fechaDesde.Date AndAlso
                       fechaMod.Date <= fechaHasta.Date Then
                            '  El campo viene como @microsoft.graph.downloadUrl
                            Dim urlDescarga As String =
                            item("@microsoft.graph.downloadUrl")?.ToString()
                            If String.IsNullOrEmpty(urlDescarga) Then
                                ' Intentar clave alternativa que retorna la API de SharePoint
                                urlDescarga = item("%40microsoft.graph.downloadUrl")?.ToString()
                            End If
                            If Not String.IsNullOrEmpty(urlDescarga) Then
                                DescargarPdf(urlDescarga, nombre, rutaCarpeta, fechaMod)
                            Else
                                _errores.Add("Sin URL descarga: " & nombre)
                            End If
                        End If
                    End If

                ElseIf esCarpeta Then
                    Dim subRuta As String = rutaCarpeta.TrimEnd("/"c) & "/" & nombre
                    RecorrerCarpetaRecursivaCorregido(driveId, subRuta, fechaDesde, fechaHasta)
                End If
            Next

            Dim nextLink As String = json("@odata.nextLink")?.ToString()
            If Not String.IsNullOrEmpty(nextLink) Then
                ProcesarPaginaSiguienteCorregido(driveId, nextLink,
                                             rutaCarpeta, fechaDesde, fechaHasta)
            End If

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine("ERROR carpeta: " & ex.Message)
            _errores.Add("Error en carpeta '" & rutaCarpeta & "': " & ex.Message)
        End Try
    End Sub
    Private Sub ProcesarPaginaSiguienteNavegando(nextLink As String,
                                              rutaCarpeta As String,
                                              fechaDesde As Date,
                                              fechaHasta As Date,
                                              driveId As String)
        Try
            _driver.Navigate().GoToUrl(nextLink)
            Thread.Sleep(2000)

            Dim cuerpo As String = ""
            Try
                cuerpo = _driver.FindElement(By.TagName("pre")).Text.Trim()
            Catch
                cuerpo = _driver.FindElement(By.TagName("body")).Text.Trim()
            End Try

            If String.IsNullOrEmpty(cuerpo) Then Return

            Dim json As JObject = JObject.Parse(cuerpo)
            Dim items As JArray = TryCast(json("value"), JArray)
            If items Is Nothing Then Return

            For Each item As JToken In items
                Dim nombre As String = item("name")?.ToString()
                If String.IsNullOrEmpty(nombre) Then Continue For

                Dim esCarpeta As Boolean = item("folder") IsNot Nothing

                If Not esCarpeta AndAlso nombre.ToLower().EndsWith(".pdf") Then
                    Dim fechaModStr As String = item("lastModifiedDateTime")?.ToString()
                    Dim fechaMod As Date
                    If Date.TryParse(fechaModStr, fechaMod) Then
                        fechaMod = fechaMod.ToLocalTime()
                        If fechaMod.Date >= fechaDesde.Date AndAlso
                       fechaMod.Date <= fechaHasta.Date Then
                            Dim urlDescarga As String =
                            item("@microsoft.graph.downloadUrl")?.ToString()
                            If Not String.IsNullOrEmpty(urlDescarga) Then
                                DescargarPdf(urlDescarga, nombre, rutaCarpeta, fechaMod)
                            End If
                        End If
                    End If
                ElseIf esCarpeta Then
                    Dim subRuta As String = rutaCarpeta.TrimEnd("/"c) & "/" & nombre
                    RecorrerCarpetaRecursivaCorregido(driveId, subRuta, fechaDesde, fechaHasta)
                End If
            Next

            Dim siguiente As String = json("@odata.nextLink")?.ToString()
            If Not String.IsNullOrEmpty(siguiente) Then
                ProcesarPaginaSiguienteNavegando(siguiente, rutaCarpeta,
                                             fechaDesde, fechaHasta, driveId)
            End If

        Catch ex As Exception
            _errores.Add("Error paginación: " & ex.Message)
        End Try
    End Sub
    Private Sub ProcesarPaginaSiguienteCorregido(driveId As String,
                                              nextLink As String,
                                              rutaCarpeta As String,
                                              fechaDesde As Date,
                                              fechaHasta As Date)
        Try
            ' nextLink ya es URL absoluta — llamar desde el mismo dominio con fetch
            Dim scriptAsync As String = "
            var callback = arguments[arguments.length - 1];
            fetch('" & nextLink.Replace("'", "\'") & "', {
                credentials: 'include',
                headers: { 'Accept': 'application/json' }
            })
            .then(r => r.json())
            .then(data => callback(JSON.stringify(data)))
            .catch(e => callback('ERROR:' + e.message));
        "

            _driver.Manage().Timeouts().AsynchronousJavaScript = TimeSpan.FromSeconds(25)
            Dim executor As IJavaScriptExecutor = CType(_driver, IJavaScriptExecutor)
            Dim resultado As String = CStr(executor.ExecuteAsyncScript(scriptAsync))

            If String.IsNullOrEmpty(resultado) OrElse resultado.StartsWith("ERROR") Then Return

            Dim json As JObject = JObject.Parse(resultado)
            Dim items As JArray = TryCast(json("value"), JArray)
            If items Is Nothing Then Return

            For Each item As JToken In items
                Dim nombre As String = item("name")?.ToString()
                If String.IsNullOrEmpty(nombre) Then Continue For
                Dim esCarpeta As Boolean = item("folder") IsNot Nothing

                If Not esCarpeta AndAlso nombre.ToLower().EndsWith(".pdf") Then
                    Dim fechaModStr As String = item("lastModifiedDateTime")?.ToString()
                    Dim fechaMod As Date
                    If Date.TryParse(fechaModStr, fechaMod) Then
                        fechaMod = fechaMod.ToLocalTime()
                        If fechaMod.Date >= fechaDesde.Date AndAlso
                       fechaMod.Date <= fechaHasta.Date Then
                            Dim urlDescarga As String =
                            item("@microsoft.graph.downloadUrl")?.ToString()
                            If Not String.IsNullOrEmpty(urlDescarga) Then
                                DescargarPdf(urlDescarga, nombre, rutaCarpeta, fechaMod)
                            End If
                        End If
                    End If
                ElseIf esCarpeta Then
                    Dim subRuta As String = rutaCarpeta.TrimEnd("/"c) & "/" & nombre
                    RecorrerCarpetaRecursivaCorregido(driveId, subRuta, fechaDesde, fechaHasta)
                End If
            Next

            Dim siguiente As String = json("@odata.nextLink")?.ToString()
            If Not String.IsNullOrEmpty(siguiente) Then
                ProcesarPaginaSiguienteCorregido(driveId, siguiente,
                                             rutaCarpeta, fechaDesde, fechaHasta)
            End If
        Catch ex As Exception
            _errores.Add("Error paginación: " & ex.Message)
        End Try
    End Sub
    Private Function EsperarLoginManual(timeoutSegundos As Integer) As Boolean
        Dim inicio As DateTime = DateTime.Now
        Dim esperaMaxima As TimeSpan = TimeSpan.FromSeconds(timeoutSegundos)

        Try
            While (DateTime.Now - inicio) < esperaMaxima
                Try
                    Dim urlActual As String = _driver.Url.ToLower()

                    '  La condición clave: La URL debe contener "onedrive.aspx"
                    ' y la página debe estar completamente cargada
                    If urlActual.Contains("onedrive.aspx") Then
                        ' Verificar que la página realmente cargó (presencia de elementos comunes)
                        Try
                            ' Esperar un poco y verificar que no sea una página de error
                            Thread.Sleep(2000)
                            If Not _driver.PageSource.Contains("error") AndAlso
                           Not _driver.PageSource.Contains("iniciar sesión") Then
                                System.Diagnostics.Debug.WriteLine("Login exitoso. URL: " & urlActual)
                                Return True
                            End If
                        Catch
                            ' Si hay error al verificar, asumimos que está bien
                            Return True
                        End Try
                    End If

                    ' Pequeña pausa para no saturar el CPU
                    Thread.Sleep(1000)

                    ' Mantener la página activa (scroll sutil)
                    Try
                        CType(_driver, IJavaScriptExecutor).ExecuteScript("window.scrollBy(0,1)")
                    Catch
                    End Try

                Catch ex As Exception
                    ' Ignorar errores mientras se espera (pueden ser por páginas a medio cargar)
                    System.Diagnostics.Debug.WriteLine("Esperando login... " & ex.Message)
                End Try
            End While

            ' Si llegamos aquí, se agotó el tiempo
            Return False

        Catch ex As Exception
            Return False
        End Try
    End Function
    Private Function ObtenerDriveId() As String
        Try

            _driver.Navigate().GoToUrl("https://lasacol-my.sharepoint.com/:f:/g/personal/julieth_araque_talma_com_co/IgC22t-T0LPcQKb8I3Gkhsb_AZqc1lIq2h-5Eknfaejxkl0?e=5%3aUUhXQz&at=9")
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
                _driver.Navigate().GoToUrl("https://lasacol-my.sharepoint.com/:f:/g/personal/julieth_araque_talma_com_co/IgC22t-T0LPcQKb8I3Gkhsb_AZqc1lIq2h-5Eknfaejxkl0?e=5%3aUUhXQz&at=9")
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

    Private Sub RecorrerCarpetaRecursiva(driveId As String,
                                          rutaCarpeta As String,
                                          fechaDesde As Date,
                                          fechaHasta As Date)
        Try
            Dim siteUrl As String = "https://lasacol-my.sharepoint.com/:f:/g/personal/julieth_araque_talma_com_co/IgC22t-T0LPcQKb8I3Gkhsb_AZqc1lIq2h-5Eknfaejxkl0?e=5%3aUUhXQz&at=9"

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
                System.Diagnostics.Debug.WriteLine("   📁 Creada carpeta local: " & subcarpeta)
            End If

            Dim rutaDestino As String = Path.Combine(subcarpeta, nombreArchivo)

            If File.Exists(rutaDestino) Then
                Dim nombreSinExt As String = Path.GetFileNameWithoutExtension(nombreArchivo)
                Dim ext As String = Path.GetExtension(nombreArchivo)
                rutaDestino = Path.Combine(subcarpeta,
                                       nombreSinExt & "_" & DateTime.Now.Ticks.ToString() & ext)
                System.Diagnostics.Debug.WriteLine("   ⚠️ Archivo existente, renombrado a: " & Path.GetFileName(rutaDestino))
            End If

            System.Diagnostics.Debug.WriteLine("   ⬇️ DESCARGANDO: " & nombreArchivo)
            System.Diagnostics.Debug.WriteLine("      → Destino: " & rutaDestino)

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

            System.Diagnostics.Debug.WriteLine("   ✅ DESCARGA COMPLETADA: " & nombreArchivo)

            _archivosDescargados.Add(nombreArchivo &
                                 " | Modificado: " & fechaModificacion.ToString("dd/MM/yyyy") &
                                 " | Carpeta: " & rutaCarpeta)

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine("   ❌ ERROR DESCARGA: " & ex.Message)
            _errores.Add("Error descargando '" & nombreArchivo & "': " & ex.Message)
        End Try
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