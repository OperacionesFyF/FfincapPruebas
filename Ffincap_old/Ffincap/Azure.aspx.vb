Imports System.IO
Imports System.Net
Imports System.Net.Mail
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports System.Configuration
Imports Azure
Imports System.Threading.Tasks
Imports System.Data.SqlClient
Imports System.Web.Services.Description
Imports iText.Kernel.Pdf
Imports iText.Kernel.Utils


Partial Class Azure
    Inherits System.Web.UI.Page
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not IsPostBack Then
            lblError.Visible = False
            lblSuccess.Visible = False
        End If
    End Sub
    Protected Async Sub btnSubir_Click(sender As Object, e As EventArgs) Handles btnSubir.Click
        Try
            Dim opcion As String = ddlEmpresa.SelectedValue
            Dim fechaSeleccionada As Date = Date.Parse(txtFecha.Text)
            Dim rutaLocal As String = ""
            Dim nit As String = ""
            Try
                Dim resultado = ObtenerRutaYNit(opcion, fechaSeleccionada)
                rutaLocal = resultado.RutaLocal
                nit = resultado.Nit
                If Not Directory.Exists(rutaLocal) Then
                    lblError.Text = "La ruta local no existe: " & rutaLocal
                    lblError.Visible = True
                    lblSuccess.Visible = False
                    Return
                End If
            Catch ex As ArgumentException
                lblError.Text = ex.Message
                lblError.Visible = True
                Return
            End Try
            Dim connectionString As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
            Dim shareName As String = "soportes"
            Dim shareClient As New ShareClient(connectionString, shareName)
            shareClient.CreateIfNotExists()
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit)
            directoryClient.CreateIfNotExists()
            Dim contador As Integer = 0
            Dim totalCarpetasLeidas As Integer = 0
            Dim totalCarpetasCreadas As Integer = 0
            Dim archivosPorCedula As New Dictionary(Of String, Integer)
            Dim archivosRepetidos As New List(Of String)
            Dim bufferSize As Integer = 4 * 1024 * 1024
            If opcion = "Husi" Then
                For Each carpetaCedula As String In Directory.GetDirectories(rutaLocal)
                    totalCarpetasLeidas += 1
                    Dim cedula As String = Path.GetFileName(carpetaCedula)
                    Dim cedulaDirectory As ShareDirectoryClient = directoryClient.GetSubdirectoryClient(cedula)
                    Await cedulaDirectory.CreateIfNotExistsAsync()
                    totalCarpetasCreadas += 1
                    For Each subcarpeta As String In Directory.GetDirectories(carpetaCedula)
                        For Each archivo As String In Directory.GetFiles(subcarpeta).Where(Function(f) f.ToLower().EndsWith(".pdf"))
                            Dim nombreArchivoPDF As String = Path.GetFileName(archivo)
                            Dim fileClient As ShareFileClient = cedulaDirectory.GetFileClient(nombreArchivoPDF)
                            Dim archivoTemporalAzure As String = $"\\FILE-SERVER\Operaciones\SUBIR-PDF-AZURE-TEMP\AZURE_{nombreArchivoPDF}"
                            Dim archivoCombinado As String = $"\\FILE-SERVER\Operaciones\SUBIR-PDF-AZURE-TEMP\COMBINADO_{nombreArchivoPDF}"
                            If Await fileClient.ExistsAsync() Then
                                Dim downloadResponse = Await fileClient.DownloadAsync()
                                Using azureFileStream As FileStream = File.Create(archivoTemporalAzure)
                                    Await downloadResponse.Value.Content.CopyToAsync(azureFileStream)
                                End Using
                                UnirPDFs(New List(Of String) From {archivoTemporalAzure, archivo}, archivoCombinado)
                                archivosRepetidos.Add(cedula & "/" & nombreArchivoPDF)
                                Using fileStream As FileStream = File.OpenRead(archivoCombinado)
                                    Await fileClient.DeleteIfExistsAsync()
                                    Await fileClient.CreateAsync(fileStream.Length)
                                    Dim offset As Long = 0
                                    Dim bytesRead As Integer
                                    Dim buffer As Byte() = New Byte(bufferSize - 1) {}
                                    Do
                                        bytesRead = Await fileStream.ReadAsync(buffer, 0, bufferSize)
                                        If bytesRead > 0 Then
                                            Using memoryStream As New MemoryStream(buffer, 0, bytesRead)
                                                Await fileClient.UploadRangeAsync(New HttpRange(offset, bytesRead), memoryStream)
                                            End Using
                                            offset += bytesRead
                                        End If
                                    Loop While bytesRead > 0
                                End Using
                                Try
                                    If File.Exists(archivoTemporalAzure) Then File.Delete(archivoTemporalAzure)
                                    If File.Exists(archivoCombinado) Then File.Delete(archivoCombinado)
                                Catch ex As IOException
                                    Console.WriteLine(" No se pudieron borrar los archivos temporales: " & ex.Message)
                                End Try
                            Else
                                Using fileStream As FileStream = File.OpenRead(archivo)
                                    Await fileClient.CreateAsync(fileStream.Length)
                                    Dim offset As Long = 0
                                    Dim bytesRead As Integer
                                    Dim buffer As Byte() = New Byte(bufferSize - 1) {}
                                    Do
                                        bytesRead = Await fileStream.ReadAsync(buffer, 0, bufferSize)
                                        If bytesRead > 0 Then
                                            Using memoryStream As New MemoryStream(buffer, 0, bytesRead)
                                                Await fileClient.UploadRangeAsync(New HttpRange(offset, bytesRead), memoryStream)
                                            End Using
                                            offset += bytesRead
                                        End If
                                    Loop While bytesRead > 0
                                End Using
                            End If
                            contador += 1
                            If Not archivosPorCedula.ContainsKey(cedula) Then archivosPorCedula(cedula) = 0
                            archivosPorCedula(cedula) += 1
                        Next
                    Next
                Next
            Else

                For Each carpetaCedula As String In Directory.GetDirectories(rutaLocal)
                    totalCarpetasLeidas += 1
                    Dim cedula As String = Path.GetFileName(carpetaCedula)
                    Dim cedulaDirectory As ShareDirectoryClient = directoryClient.GetSubdirectoryClient(cedula)
                    Await cedulaDirectory.CreateIfNotExistsAsync()
                    totalCarpetasCreadas += 1
                    For Each archivo As String In Directory.GetFiles(carpetaCedula).Where(Function(f) f.ToLower().EndsWith(".pdf"))
                        Dim nombreArchivoPDF As String = Path.GetFileName(archivo)
                        Dim fileClient As ShareFileClient = cedulaDirectory.GetFileClient(nombreArchivoPDF)
                        Dim archivoTemporalAzure As String = $"\\FILE-SERVER\Operaciones\SUBIR-PDF-AZURE-TEMP\AZURE_{nombreArchivoPDF}"
                        Dim archivoCombinado As String = $"\\FILE-SERVER\Operaciones\SUBIR-PDF-AZURE-TEMP\COMBINADO_{nombreArchivoPDF}"
                        If (Await fileClient.ExistsAsync()).Value Then
                            Dim downloadResponse = Await fileClient.DownloadAsync()
                            Using azureFileStream As FileStream = File.Create(archivoTemporalAzure)
                                Await downloadResponse.Value.Content.CopyToAsync(azureFileStream)
                            End Using
                            UnirPDFs(New List(Of String) From {archivoTemporalAzure, archivo}, archivoCombinado)
                            archivosRepetidos.Add(cedula & "/" & nombreArchivoPDF)
                            Using fileStream As FileStream = File.OpenRead(archivoCombinado)
                                Await fileClient.DeleteIfExistsAsync()
                                Await fileClient.CreateAsync(fileStream.Length)
                                Dim offset As Long = 0
                                Dim bytesRead As Integer
                                Dim buffer As Byte() = New Byte(bufferSize - 1) {}
                                Do
                                    bytesRead = Await fileStream.ReadAsync(buffer, 0, bufferSize)
                                    If bytesRead > 0 Then
                                        Using memoryStream As New MemoryStream(buffer, 0, bytesRead)
                                            Await fileClient.UploadRangeAsync(New HttpRange(offset, bytesRead), memoryStream)
                                        End Using
                                        offset += bytesRead
                                    End If
                                Loop While bytesRead > 0
                            End Using
                            Try
                                If File.Exists(archivoTemporalAzure) Then File.Delete(archivoTemporalAzure)
                                If File.Exists(archivoCombinado) Then File.Delete(archivoCombinado)
                            Catch ex As IOException
                            End Try
                        Else
                            Using fileStream As FileStream = File.OpenRead(archivo)
                                Await fileClient.CreateAsync(fileStream.Length)
                                Dim offset As Long = 0
                                Dim bytesRead As Integer
                                Dim buffer As Byte() = New Byte(bufferSize - 1) {}
                                Do
                                    bytesRead = Await fileStream.ReadAsync(buffer, 0, bufferSize)
                                    If bytesRead > 0 Then
                                        Using memoryStream As New MemoryStream(buffer, 0, bytesRead)
                                            Await fileClient.UploadRangeAsync(New HttpRange(offset, bytesRead), memoryStream)
                                        End Using
                                        offset += bytesRead
                                    End If
                                Loop While bytesRead > 0
                            End Using
                        End If

                        contador += 1
                        If Not archivosPorCedula.ContainsKey(cedula) Then archivosPorCedula(cedula) = 0
                        archivosPorCedula(cedula) += 1
                    Next
                Next
            End If
            Dim htmlReporte As String = GenerarReporteHtml(opcion, nit, fechaSeleccionada, contador, totalCarpetasLeidas, totalCarpetasCreadas, archivosPorCedula, archivosRepetidos)
            Await EnviarCorreoReporte(htmlReporte, nit, fechaSeleccionada)
            lblSuccess.Text = "Los archivos se subieron correctamente y el reporte fue enviado."
            lblSuccess.Visible = True
            lblError.Visible = False
        Catch ex As Exception
            lblError.Text = "Error: " & ex.Message
            lblError.Visible = True
            lblSuccess.Visible = False
        End Try
    End Sub
    Private Function ObtenerRutaYNit(opcion As String, fechaSeleccionada As Date) As (RutaLocal As String, Nit As String)
        Select Case opcion
            Case "SAI"
                Return ($"\\FILE-SERVER\Empresas_on_Drive\SAI\PDS_MES_INCAPACIDADES\{fechaSeleccionada:yyyyMMdd}", "892400643")
            Case "Husi"
                Return ($"\\FILE-SERVER\Empresas_on_Drive\HOSPITAL SAN IGNACIO\PDS_MES_INCAPACIDADES\{fechaSeleccionada:yyyyMMdd}", "860015536")
            Case "QUALA"
                Return ($"\\FILE-SERVER\Empresas_on_Drive\QUALA\PDS_MES_INCAPACIDADES\{fechaSeleccionada:yyyyMMdd}", "860074450")
            Case "DAVITA"
                Return ($"\\FILE-SERVER\Empresas_on_Drive\DAVITA\PDS_MES_INCAPACIDADES\{fechaSeleccionada:yyyyMMdd}", "900532504")
            Case "Talma"
                Return ($"\\FILE-SERVER\Empresas_on_Drive\TALMA\PDS_MES_INCAPACIDADES\{fechaSeleccionada:yyyyMMdd}", "800139545")
            Case "COESCO"
                Return ($"\\FILE-SERVER\Empresas_on_Drive\COESCO\PDS_MES_INCAPACIDADES\{fechaSeleccionada:yyyyMMdd}", "901300741")
            Case "TUSCANY"
                Return ($"\\FILE-SERVER\Empresas_on_Drive\TUSCANY\PDS_MES_INCAPACIDADES\{fechaSeleccionada:yyyyMMdd}", "900279810")
            Case "PRIMAX"
                Return ($"\\FILE-SERVER\Empresas_on_Drive\PRIMAX\PDS_MES_INCAPACIDADES\{fechaSeleccionada:yyyyMMdd}", "860002554")
            Case "GM"
                Return ($"\\FILE-SERVER\Empresas_on_Drive\GENERAL MOTORS\PDS_MES_INCAPACIDADES\{fechaSeleccionada:yyyyMMdd}", "8600023043")
            Case "Zoficol"
                Return ($"\\FILE-SERVER\Empresas_on_Drive\GENERAL MOTORS\PDS_MES_INCAPACIDADES\ZOFICOL\{fechaSeleccionada:yyyyMMdd}", "900416386")
            Case "BANCO CAJA SOCIAL"
                Return ($"\\FILE-SERVER\Operaciones\PDF_AZURE\4_FUNDACION\BANCO CAJA SOCIAL\{fechaSeleccionada.Day}", "860007335")
            Case "COLMENA FIDUCIARIA"
                Return ($"\\FILE-SERVER\Operaciones\PDF_AZURE\4_FUNDACION\COLMENA FIDUCIARIA\{fechaSeleccionada.Day}", "860501448")
            Case "COLMENA SEGUROS DE VIDA"
                Return ($"\\FILE-SERVER\Operaciones\PDF_AZURE\4_FUNDACION\COLMENA SEGUROS DE VIDA\{fechaSeleccionada.Day}", "901528731")
            Case "COLMENA SEGUROS RIESGOS LABORALES"
                Return ($"\\FILE-SERVER\Operaciones\PDF_AZURE\4_FUNDACION\COLMENA SEGUROS RIESGOS LABORALES\{fechaSeleccionada.Day}", "800226175")
            Case "FUNDACION SOCIAL"
                Return ($"\\FILE-SERVER\Operaciones\PDF_AZURE\4_FUNDACION\FUNDACION SOCIAL\{fechaSeleccionada.Day}", "860079456")
            Case "INVERSORA COLMENA"
                Return ($"\\FILE-SERVER\Operaciones\PDF_AZURE\4_FUNDACION\INVERSORA COLMENA\{fechaSeleccionada.Day}", "800070965")
            Case "PROMOTORA DE INVERSIONES Y COBRANZAS"
                Return ($"\\FILE-SERVER\Operaciones\PDF_AZURE\4_FUNDACION\PROMOTORA DE INVERSIONES Y COBRANZAS\{fechaSeleccionada.Day}", "900164089")
            Case "FUNDACION PROJUVENTUD"
                Return ($"\\FILE-SERVER\Operaciones\PDF_AZURE\4_FUNDACION\FUNDACION PROJUVENTUD\{fechaSeleccionada.Day}", "860013626")
            Case Else
                Throw New ArgumentException("Seleccione una opción válida.")
        End Select
    End Function
    Private Function GenerarReporteHtml(opcion As String, nit As String, fechaSeleccionada As Date, contador As Integer, totalCarpetasLeidas As Integer, totalCarpetasCreadas As Integer, archivosPorCedula As Dictionary(Of String, Integer), archivosRepetidos As List(Of String)) As String
        Dim report As New StringBuilder()
        report.AppendLine("<html><head><style>")
        report.AppendLine("body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f8f9fa; margin: 0; padding: 20px; color: #333; }")
        report.AppendLine(".container { background-color: #fff; border-radius: 10px; padding: 30px; box-shadow: 0 4px 10px rgba(0,0,0,0.1); }")
        report.AppendLine("h2 { color: #007BFF; border-bottom: 2px solid #007BFF; padding-bottom: 10px; }")
        report.AppendLine("h3 { color: #343a40; margin-top: 30px; }")
        report.AppendLine("table { width: 100%; border-collapse: collapse; margin-top: 20px; }")
        report.AppendLine("th, td { border: 1px solid #dee2e6; padding: 10px; text-align: left; }")
        report.AppendLine("th { background-color: #e9ecef; color: #495057; }")
        report.AppendLine("tr:nth-child(even) { background-color: #f1f3f5; }")
        report.AppendLine("</style></head><body>")
        report.AppendLine("<div class='container'>")
        report.AppendLine("<h2>Reporte de Subida de Archivos a Azure</h2>")
        report.AppendLine("<p><strong>Empresa:</strong> " & opcion & " &nbsp;&nbsp;|&nbsp;&nbsp; <strong>NIT:</strong> " & nit & "</p>")
        report.AppendLine("<p><strong>Fecha:</strong> " & fechaSeleccionada.ToString("dd/MM/yyyy") & "</p>")
        If contador > 0 Then
            report.AppendLine("<table>")
            report.AppendLine("<tr><th>Total de Archivos Subidos</th><td>" & contador & "</td></tr>")
            report.AppendLine("<tr><th>Total de Carpetas Leídas</th><td>" & totalCarpetasLeidas & "</td></tr>")
            report.AppendLine("<tr><th>Total de Carpetas Creadas</th><td>" & totalCarpetasCreadas & "</td></tr>")
            report.AppendLine("</table>")
        Else
            report.AppendLine("<p style='color: red; font-weight: bold;'>No se han subido archivos PDF.</p>")
        End If
        If archivosPorCedula.Count > 0 Then
            report.AppendLine("<h3>Detalle por Cédula</h3>")
            report.AppendLine("<table>")
            report.AppendLine("<tr><th>Cédula</th><th>Archivos Subidos</th><th>Estado Carpeta</th></tr>")
            For Each cedula In archivosPorCedula.Keys
                report.AppendLine("<tr><td>" & cedula & "</td><td>" & archivosPorCedula(cedula) & "</td><td>Creada</td></tr>")
            Next
            report.AppendLine("</table>")
        End If
        If archivosRepetidos.Count > 0 Then
            report.AppendLine("<h3>Archivos Repetidos (Unidos)</h3>")
            report.AppendLine("<table>")
            report.AppendLine("<tr><th>Ruta</th></tr>")
            For Each archivo In archivosRepetidos
                report.AppendLine("<tr><td>" & archivo & "</td></tr>")
            Next
            report.AppendLine("</table>")
        End If

        report.AppendLine("</div></body></html>")
        Return report.ToString()
    End Function
    Private Sub UnirPDFs(rutas As List(Of String), rutaSalida As String)
        Using writer As New PdfWriter(rutaSalida)
            Using pdf As New PdfDocument(writer)
                Dim merger As New PdfMerger(pdf)
                For Each ruta In rutas
                    Using reader As New PdfReader(ruta)
                        Using pdfSrc As New PdfDocument(reader)
                            merger.Merge(pdfSrc, 1, pdfSrc.GetNumberOfPages())
                        End Using
                    End Using
                Next
            End Using
        End Using
    End Sub
    Private Function ObtenerConfiguracionCorreo() As (String, String, String, Integer)
        Dim correo As String = ""
        Dim clave As String = ""
        Dim host As String = ""
        Dim puerto As Integer = 587
        Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
        Using con As New SqlConnection(connectionString)
            Dim query As String = "SELECT TOP 1 Correo, Clave, Host, Puerto FROM ConfiguracionCorreo"
            Using cmd As New SqlCommand(query, con)
                con.Open()
                Using reader = cmd.ExecuteReader()
                    If reader.Read() Then
                        correo = reader("Correo").ToString()
                        clave = reader("Clave").ToString()
                        host = reader("Host").ToString()
                        If Not IsDBNull(reader("Puerto")) Then
                            puerto = Convert.ToInt32(reader("Puerto"))
                        End If
                    End If
                End Using
            End Using
        End Using
        Return (correo, clave, host, puerto)
    End Function
    Private Async Function EnviarCorreoReporte(reporte As String, nit As String, fechaSeleccionada As Date) As Task
        Try
            Dim configuracion = ObtenerConfiguracionCorreo()
            Dim correoOrigen As String = configuracion.Item1
            Dim clave As String = configuracion.Item2
            Dim host As String = configuracion.Item3
            Dim puerto As Integer = configuracion.Item4
            Dim correoDestino = Session("Email")
            If String.IsNullOrWhiteSpace(correoDestino) Then
                lblError.Text = "No se ha definido un correo de destino en la sesión."
                lblError.Visible = True
                Return
            End If
            Using smtp As New SmtpClient(host) With {
                .Port = puerto,
                .Credentials = New NetworkCredential(correoOrigen, clave),
                .EnableSsl = True
            }
                Using mensaje As New MailMessage() With {
                    .From = New MailAddress(correoOrigen, "F Y F Consultores - Notificaciones"),
                    .IsBodyHtml = True,
                    .Subject = $"Reporte de Subida de Archivos a Azure | NIT: {nit} con fecha {fechaSeleccionada:dd/MM/yyyy}",
                    .Body = reporte
                }
                    mensaje.To.Add(correoDestino)
                    Await smtp.SendMailAsync(mensaje)
                End Using
            End Using
        Catch ex As Exception
            lblError.Text = "Error al enviar el correo: " & ex.ToString()
            lblError.Visible = True
            Dim zonaHorariaColombia As TimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")
            Dim fechaActual As String = TimeZoneInfo.ConvertTime(DateTime.Now, zonaHorariaColombia).ToString("yyyy-MM-dd HH:mm:ss")
            Dim mensajeError As String = "Error enviando el correo: " & ex.Message
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "Desconocido")
            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                   "VALUES ('" & mensajeError.Replace("'", "''") & "', '" & fechaActual &
                                   "', 'ERROR', '" & usuario.Replace("'", "''") & "', 'Error Azure reporte', '540')"
            cls.Ejecutar(logSql)
        End Try
    End Function
End Class
