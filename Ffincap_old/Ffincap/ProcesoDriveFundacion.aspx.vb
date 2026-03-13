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
Imports System.Text.RegularExpressions
Imports System.Globalization
Imports MailKit
Imports MailKit.Net.Imap
Imports MimeKit
Imports MailKit.Search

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

    ' Constantes específicas de Fundación
    Private Const RUTA_AZURE_BASE As String = "PROCESOS_RADICACION/"
    Private Const HOST_IMAP As String = "imap.gmail.com"
    Private Const USUARIO_CORREO As String = "operaciones.incap@gmail.com"
    Private Const CONTRASENA_CORREO As String = "mdqy dhzq jufr hscb"
    Private Const FOLDER_CORREO As String = "GESTIONADOS"

    ' Contadores para estadísticas (como en Java)
    Private pdfDescargado As Integer = 0
    Private pdfSinContra As Integer = 0
    Private pdfConContra As Integer = 0
    Private zipDescargado As Integer = 0
    Private excelLeido As Integer = 0
    Private pdfSoloLeido As Integer = 0
    Private personasExcel As Integer = 0
    Private noPdfsCarpetas As New List(Of String)
    Private noPdfsNoCarpetas As New List(Of String)

    ' Mapeo de empresas de Fundación a sus NITs (según el código Java)
    Private ReadOnly diccionarioEmpresas As New Dictionary(Of String, String) From {
        {"BANCO CAJA SOCIAL", "860007335"},
        {"INVERSORA COLMENA", "800070965"},
        {"COLMENA INVERSORA", "800070965"},
        {"DECO CONSTRUCCIONES", "830501720"},
        {"DESARROLLOS Y CONSTRUCCIONES S.A.S", "830501720"},
        {"COLMENA SEGUROS DE VIDA S.A", "901528731"},
        {"COLMENA SEGUROS DE VIDA", "901528731"},
        {"COLMENA SEGUROS RIESGOS LABORALES", "800226175"},
        {"COLMENA RIESGOS LABORALES S.A", "800226175"},
        {"FUNDACION PROJUVENTUD", "860013626"},
        {"PROJUVENTUD", "860013626"},
        {"FUNDACION SOCIAL", "860079456"},
        {"FUNDACION GRUPO SOCIAL", "860079456"},
        {"COLMENA FIDUCIARIA", "860501448"},
        {"FUNDACION FDILCARIBE", "901043534"},
        {"FUNDACION PARA EL DESARROLLO Y LA PROMOCION DEL CARIBE", "901043534"},
        {"FUNDACION EMPRENDER REGION", "860502036"},
        {"COLMENA CAPITALIZADORA", "890300383"},
        {"PROMOTORA DE INVERSIONES Y COBRANZAS", "900164089"},
        {"PROMOTORA INVERSIONES Y COBRANZAS", "900164089"},
        {"PROMOTORA INVERSIONES Y COBRANZAS S.A.S", "900164089"},
        {"FUNDACION PARA EL DESARROLLO INTEGRAL LOCAL", "900716160"},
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
        {"GESTORA DE PROYECTOS EMPRESARIALES S.A.S", "900950187"}
    }

    ' Mapeo de tipos de ausencia a códigos (Origen, Contingencia, Trámite) para Fundación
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
        End If
    End Sub

    Protected Sub btnDescargarBD_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarBD.Click
        ProcesoFundacion()
    End Sub

    Private Sub ProcesoFundacion()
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

        ' Reiniciar contadores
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
            Using client As New ImapClient()
                client.Connect(HOST_IMAP, 993, True)
                client.Authenticate(USUARIO_CORREO, CONTRASENA_CORREO)

                Dim folder = client.GetFolder(FOLDER_CORREO)
                folder.Open(FolderAccess.ReadOnly)

                ' --- Obtener fecha del asunto ---
                Dim dia As String = fechaSeleccionada.Day.ToString()
                Dim mesTexto As String = ObtenerMesTexto(fechaSeleccionada.Month)
                Dim ano As String = fechaSeleccionada.Year.ToString()

                ' Patrón para buscar correos (como en Java)
                Dim patronBase As String = $"Incapacidades {dia} de {mesTexto} de {ano}"

                LogInfo($"Conectado a IMAP - Buscando correos con patrón: {patronBase}")

                ' Buscar todos los correos que contengan el patrón base
                Dim query = SearchQuery.SubjectContains(patronBase)
                Dim mensajes = folder.Search(query)

                If mensajes.Count = 0 Then
                    LogWarning($"No se encontraron correos para la fecha: {fechaSeleccionada:dd/MM/yyyy}")
                    MostrarAdvertencia($"No se encontraron correos para la fecha: {fechaSeleccionada.ToString("dd/MM/yyyy")}")
                    Return
                End If

                LogInfo($"Se encontraron {mensajes.Count} correos con la fecha {fechaSeleccionada:dd/MM/yyyy}")

                ' Listas para almacenar adjuntos (como en Java)
                Dim archivosSoloPDF As New List(Of (asunto As String, stream As MemoryStream, nombre As String))()
                Dim archivosZIP As New List(Of (asunto As String, stream As MemoryStream, nombre As String))()
                Dim archivosExcel As New List(Of (asunto As String, stream As MemoryStream, nombre As String))()

                ' Patrones para filtrar por tipo de correo (como en Java)
                Dim patronCorreoElectronico As String = "-Correo electrónico"
                Dim patronCorrespondenciaFisica As String = "-Correspondencia física"

                ' --- Iterar sobre los mensajes (de atrás hacia adelante, como en Java) ---
                For i As Integer = mensajes.Count - 1 To 0 Step -1
                    Dim uid = mensajes(i)
                    Dim mimeMessage = folder.GetMessage(uid)
                    Dim subject = mimeMessage.Subject

                    If String.IsNullOrEmpty(subject) Then Continue For

                    ' Verificar si el asunto contiene la fecha y es del tipo correcto (Correo electrónico o Correspondencia física)
                    If subject.IndexOf(patronCorreoElectronico, StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                       subject.IndexOf(patronCorrespondenciaFisica, StringComparison.OrdinalIgnoreCase) >= 0 Then

                        ' Procesar el contenido del mensaje
                        If TypeOf mimeMessage.Body Is Multipart Then
                            Dim multipart = DirectCast(mimeMessage.Body, Multipart)

                            For j As Integer = 0 To multipart.Count - 1
                                Dim part = multipart(j)
                                Dim fileName As String = Nothing

                                ' Obtener nombre del archivo (manejo seguro para VB.NET)
                                If part.ContentDisposition IsNot Nothing AndAlso
                                   Not String.IsNullOrEmpty(part.ContentDisposition.FileName) Then
                                    fileName = part.ContentDisposition.FileName
                                ElseIf part.ContentType IsNot Nothing AndAlso
                                       Not String.IsNullOrEmpty(part.ContentType.Name) Then
                                    fileName = part.ContentType.Name
                                End If

                                If String.IsNullOrEmpty(fileName) Then Continue For

                                Dim ms As New MemoryStream()
                                If TypeOf part Is MimeKit.MimePart Then
                                    Dim mimePart = DirectCast(part, MimeKit.MimePart)
                                    mimePart.Content.DecodeTo(ms)
                                    ms.Position = 0
                                End If

                                ' Clasificar por tipo de archivo (como en Java)
                                If fileName.EndsWith(".zip", StringComparison.OrdinalIgnoreCase) Then
                                    archivosZIP.Add((subject, ms, fileName))
                                    zipDescargado += 1
                                    LogArchivo("ZIP", fileName, subject, "ENCONTRADO")
                                ElseIf fileName.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) OrElse
                                       fileName.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) OrElse
                                       fileName.EndsWith(".xls", StringComparison.OrdinalIgnoreCase) Then
                                    archivosExcel.Add((subject, ms, fileName))
                                    excelLeido += 1
                                    LogArchivo("EXCEL", fileName, subject, "ENCONTRADO")
                                ElseIf fileName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                                    archivosSoloPDF.Add((subject, ms, fileName))
                                    pdfSoloLeido += 1
                                    LogArchivo("PDF", fileName, subject, "ENCONTRADO")
                                End If
                            Next
                        End If
                    End If
                Next

                client.Disconnect(True)

                If archivosExcel.Count = 0 Then
                    LogWarning("No se encontró archivo Excel en los adjuntos del correo")
                    MostrarAdvertencia("No se encontró archivo Excel en los adjuntos del correo.")
                    Return
                End If

                ' --- Procesar el Excel (tomar el primero, como en Java) ---
                Dim excelPrincipal = archivosExcel(0)
                LogInfo($"Procesando Excel principal: {excelPrincipal.nombre}")
                Dim registrosExcel = ProcesarExcelFundacion(excelPrincipal.stream, fechaSeleccionada)

                If registrosExcel.Count = 0 Then
                    LogWarning("El Excel no contenía filas con datos válidos")
                    MostrarAdvertencia("El Excel no contenía filas con datos válidos.")
                    Return
                End If

                ' --- Insertar registros en BD ---
                InsertarRegistrosEnBD(registrosExcel)

                ' --- Procesar archivos ZIP ---
                If archivosZIP.Count > 0 Then
                    LogProceso($"PROCESANDO {archivosZIP.Count} ARCHIVOS ZIP")
                    For Each zip In archivosZIP
                        ProcesarZipFundacion(zip.stream, zip.asunto, registrosExcel, fechaSeleccionada)
                    Next
                Else
                    LogInfo("No se encontraron archivos ZIP para procesar")
                End If

                ' --- Procesar PDFs sueltos (si los hay) ---
                If archivosSoloPDF.Count > 0 Then
                    LogProceso($"PROCESANDO {archivosSoloPDF.Count} PDFS SUELTOS")
                    For Each pdf In archivosSoloPDF
                        ProcesarPDFSueltoFundacion(pdf.stream, pdf.asunto, pdf.nombre, registrosExcel, fechaSeleccionada)
                    Next
                Else
                    LogInfo("No se encontraron PDFs sueltos para procesar")
                End If

                ' --- Recargar GridView ---
                CargarGridFormularios(fechaSeleccionada, fechaSeleccionada)
                btnCargar.Visible = True
                btnAzure.Visible = True
                btnDescargarPdfs.Visible = True
                imgbttActualizar_Click.Visible = True
                btnEliminar.Visible = True

                ' --- Enviar correo de feedback (como en Java) ---
                EnviarCorreoFeedback(fechaSeleccionada)

                ' --- ESTADÍSTICAS FINALES ---
                LogProceso("PROCESO COMPLETADO - ESTADÍSTICAS FINALES:")
                LogInfo($"PDFs descargados: {pdfDescargado}")
                LogInfo($"PDFs desbloqueados: {pdfSinContra}")
                LogInfo($"PDFs con contraseña no desbloqueados: {pdfConContra}")
                LogInfo($"ZIPs descargados: {zipDescargado}")
                LogInfo($"PDFs sueltos: {pdfSoloLeido}")
                LogInfo($"Excels leídos: {excelLeido}")
                LogInfo($"Personas en Excel: {personasExcel}")

                If noPdfsNoCarpetas.Count > 0 Then
                    LogWarning($"PDFs sin coincidencia: {noPdfsNoCarpetas.Count}")
                    For Each item In noPdfsNoCarpetas
                        LogInfo($"  - {item}")
                    Next
                End If

                MostrarExito($"Proceso de Fundación completado para la fecha: {fechaSeleccionada.ToString("dd/MM/yyyy")}")

            End Using

        Catch ex As Exception
            LogError("Error en el proceso de Fundación", ex)
            MostrarError("Error en el proceso de Fundación: " & ex.Message)
            RegistrarLog(ex.ToString(), "ERROR", Session("usuario"), "ProcesoFundacion", "")
        End Try
    End Sub

    Private Function ProcesarExcelFundacion(excelStream As MemoryStream, fechaSeleccionada As Date) As List(Of Dictionary(Of String, String))
        Dim registros As New List(Of Dictionary(Of String, String))()
        LogProceso("INICIANDO PROCESAMIENTO DE EXCEL")

        Try
            excelStream.Position = 0

            Using package As New OfficeOpenXml.ExcelPackage(excelStream)
                Dim worksheet = package.Workbook.Worksheets(0)
                Dim rowCount As Integer = 0
                If worksheet.Dimension IsNot Nothing Then
                    rowCount = worksheet.Dimension.End.Row
                End If

                LogInfo($"Excel tiene {rowCount} filas totales")

                For row As Integer = 4 To rowCount ' Empieza en fila 4 como en Java
                    ' Leer celdas según las posiciones del código Java
                    Dim cellEmpresa As String = ""
                    Dim cellCedula As String = ""
                    Dim cellNumRadicado As String = ""
                    Dim cellFecRecEmp As String = ""
                    Dim cellFecIni As String = ""
                    Dim cellFecFin As String = ""
                    Dim cellDias As String = ""
                    Dim cellDiagnostico As String = ""
                    Dim cellAusencia As String = ""
                    Dim cellObservaciones As String = ""

                    Try
                        cellEmpresa = If(worksheet.Cells(row, 15).Text, "").ToString().Trim()   ' Columna 15: Empresa
                    Catch
                    End Try
                    Try
                        cellCedula = If(worksheet.Cells(row, 13).Text, "").ToString().Trim()   ' Columna 13: Cédula
                    Catch
                    End Try
                    Try
                        cellNumRadicado = If(worksheet.Cells(row, 9).Text, "").ToString().Trim() ' Columna 9: Número Radicado
                    Catch
                    End Try
                    Try
                        cellFecRecEmp = If(worksheet.Cells(row, 12).Text, "").ToString().Trim() ' Columna 12: Fecha Recepción Empresa
                    Catch
                    End Try
                    Try
                        cellFecIni = If(worksheet.Cells(row, 21).Text, "").ToString().Trim()   ' Columna 11: Fecha Inicio
                    Catch
                    End Try
                    Try
                        cellFecFin = If(worksheet.Cells(row, 22).Text, "").ToString().Trim()   ' Columna 21: Fecha Fin
                    Catch
                    End Try
                    Try
                        cellDias = If(worksheet.Cells(row, 17).Text, "").ToString().Trim()     ' Columna 17: Días
                    Catch
                    End Try
                    Try
                        cellDiagnostico = If(worksheet.Cells(row, 24).Text, "").ToString().Trim() ' Columna 24: Diagnóstico
                    Catch
                    End Try
                    Try
                        cellAusencia = If(worksheet.Cells(row, 23).Text, "").ToString().Trim() ' Columna 23: Ausencia
                    Catch
                    End Try
                    Try
                        cellObservaciones = If(worksheet.Cells(row, 29).Text, "").ToString().Trim() ' Columna 29: Observaciones
                    Catch
                    End Try

                    ' Validar que la fila tenga cédula (como en Java: if row.getCell(12) == null)
                    If String.IsNullOrWhiteSpace(cellCedula) Then
                        LogInfo($"Fila {row}: Saltada - Sin cédula")
                        Continue For
                    End If

                    personasExcel += 1
                    LogInfo($"Fila {row}: Procesando - Cédula: {cellCedula}, Radicado: {cellNumRadicado}, Empresa: {cellEmpresa}")

                    ' Limpiar números (como en Java: Double.parseDouble y cast a long)
                    Dim cedulaLimpia As String = LimpiarNumero(cellCedula)
                    Dim numRadicadoLimpio As String = LimpiarNumero(cellNumRadicado)
                    Dim diasLimpio As String = LimpiarNumero(cellDias)

                    ' Obtener NIT de la empresa
                    Dim nitEmpresa As String = ObtenerNitEmpresa(cellEmpresa)

                    ' Obtener códigos de ausencia
                    Dim origen As String = "1"
                    Dim contingencia As String = "1"
                    Dim tramite As String = "1"

                    If Not String.IsNullOrEmpty(cellAusencia) AndAlso diccionarioAusencias.ContainsKey(cellAusencia.ToUpper()) Then
                        Dim codigos = diccionarioAusencias(cellAusencia.ToUpper())
                        origen = codigos.origen
                        contingencia = codigos.contingencia
                        tramite = codigos.tramite
                        LogInfo($"Fila {row}: Ausencia '{cellAusencia}' mapeada a Origen:{origen}, Contingencia:{contingencia}, Trámite:{tramite}")
                    End If

                    ' Convertir fechas
                    Dim fechaInicio As String = CambiarFechaFormatoFundacion(cellFecIni)
                    Dim fechaFin As String = CambiarFechaFormatoFundacion(cellFecFin)
                    Dim fechaRecEmp As String = CambiarFechaFormatoFundacion(cellFecRecEmp)

                    ' Calcular FECCAU (último día del mes o 30)
                    Dim feccau As Date
                    If fechaSeleccionada.Month = 2 Then
                        feccau = New Date(fechaSeleccionada.Year, fechaSeleccionada.Month, Date.DaysInMonth(fechaSeleccionada.Year, fechaSeleccionada.Month))
                    Else
                        feccau = New Date(fechaSeleccionada.Year, fechaSeleccionada.Month, 30)
                    End If

                    ' Construir registro
                    Dim registro As New Dictionary(Of String, String)()
                    registro("NO_RADICACION") = numRadicadoLimpio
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
                    registro("VALINC") = "0" ' Por ahora, luego se calculará
                    registro("ESTADO_CARGA") = "PENDIENTE"
                    registro("USUARIO_CARGA") = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SISTEMA")

                    registros.Add(registro)
                    LogInfo($"Fila {row}: Registro creado - NIT: {nitEmpresa}, Radicado: {numRadicadoLimpio}")
                Next
            End Using

            LogProceso($"EXCEL PROCESADO - {registros.Count} registros válidos encontrados")

        Catch ex As Exception
            LogError("Error procesando Excel", ex)
            RegistrarLog($"Error procesando Excel: {ex.Message}", "ERROR", Session("usuario"), "ProcesarExcel", "")
        End Try

        Return registros
    End Function

    Private Sub ProcesarZipFundacion(zipStream As MemoryStream, asuntoCorreo As String, registrosExcel As List(Of Dictionary(Of String, String)), fechaSeleccionada As Date)
        Dim nombreEmpresa As String = ObtenerNombreEmpresaDesdeAsunto(asuntoCorreo)
        LogProceso($"PROCESANDO ZIP - Empresa: {nombreEmpresa}, Asunto: {asuntoCorreo}")

        Try
            zipStream.Position = 0
            Using zip As New ZipArchive(zipStream, ZipArchiveMode.Read)
                Dim totalPDFs As Integer = 0

                For Each entry In zip.Entries
                    If String.IsNullOrEmpty(entry.Name) OrElse Not entry.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                        Continue For
                    End If

                    totalPDFs += 1
                    pdfDescargado += 1
                    LogArchivo("PDF", entry.Name, asuntoCorreo, "EXTRAÍDO DE ZIP")

                    Dim ms As New MemoryStream()
                    Using entryStream = entry.Open()
                        entryStream.CopyTo(ms)
                    End Using
                    ms.Position = 0

                    ' Procesar el PDF
                    ProcesarPDFIndividual(ms, entry.Name, asuntoCorreo, nombreEmpresa, registrosExcel, fechaSeleccionada)
                Next

                LogInfo($"ZIP procesado - {totalPDFs} PDFs encontrados")
            End Using

        Catch ex As Exception
            LogError($"Error procesando ZIP", ex)
            RegistrarLog($"Error procesando ZIP: {ex.Message}", "ERROR", Session("usuario"), "ProcesarZip", "")
        End Try
    End Sub

    Private Sub ProcesarPDFSueltoFundacion(pdfStream As MemoryStream, asuntoCorreo As String, nombreArchivo As String, registrosExcel As List(Of Dictionary(Of String, String)), fechaSeleccionada As Date)
        Try
            pdfDescargado += 1
            Dim nombreEmpresa As String = ObtenerNombreEmpresaDesdeAsunto(asuntoCorreo)
            LogArchivo("PDF SUELTO", nombreArchivo, asuntoCorreo, "PROCESANDO")
            ProcesarPDFIndividual(pdfStream, nombreArchivo, asuntoCorreo, nombreEmpresa, registrosExcel, fechaSeleccionada)
        Catch ex As Exception
            LogError($"Error procesando PDF suelto {nombreArchivo}", ex)
            RegistrarLog($"Error procesando PDF suelto: {ex.Message}", "ERROR", Session("usuario"), "ProcesarPDFSuelto", "")
        End Try
    End Sub

    Private Sub ProcesarPDFIndividual(pdfStream As MemoryStream, nombreArchivo As String, asuntoCorreo As String, nombreEmpresa As String, registrosExcel As List(Of Dictionary(Of String, String)), fechaSeleccionada As Date)
        LogInfo($"PROCESANDO PDF: {nombreArchivo}")

        Try
            Dim nombreSinExt As String = Path.GetFileNameWithoutExtension(nombreArchivo)
            Dim partesNombre = nombreSinExt.Split("_"c)

            Dim cedulaPdf As String = ""
            Dim numeroRadicado As String = ""

            ' --- EXTRACCIÓN DE CÉDULA Y RADICADO DEL NOMBRE DEL PDF ---
            ' Formato esperado: [CEDULA]_[RADICADO].pdf  (ejemplo: 52349936_510009326.pdf)
            If partesNombre.Length >= 2 Then
                cedulaPdf = LimpiarNumero(partesNombre(0))      ' Primera parte = CÉDULA
                numeroRadicado = LimpiarNumero(partesNombre(1)) ' Segunda parte = RADICADO
                LogInfo($"PDF {nombreArchivo} - Extraído del nombre: Cédula: {cedulaPdf}, Radicado: {numeroRadicado}")
            ElseIf partesNombre.Length = 1 Then
                ' Si solo tiene una parte, asumimos que es el radicado
                numeroRadicado = LimpiarNumero(partesNombre(0))
                LogInfo($"PDF {nombreArchivo} - Formato simple: Radicado: {numeroRadicado}")
            End If

            ' --- BUSCAR EL REGISTRO CORRESPONDIENTE EN EL EXCEL ---
            Dim registroEncontrado As Dictionary(Of String, String) = Nothing

            ' MÉTODO 1: Buscar por cédula extraída del nombre del PDF
            If Not String.IsNullOrEmpty(cedulaPdf) Then
                registroEncontrado = registrosExcel.FirstOrDefault(Function(r)
                                                                       LimpiarNumero(r("NUMERO_IDENTIFICACION")) = cedulaPdf)
            
            If registroEncontrado IsNot Nothing Then
                                                                           LogInfo($"PDF {nombreArchivo} - Coincidencia por CÉDULA del nombre: {cedulaPdf}")
                                                                       End If
        End If

            ' MÉTODO 2: Si no se encuentra por cédula, buscar por radicado
            If registroEncontrado Is Nothing AndAlso Not String.IsNullOrEmpty(numeroRadicado) Then
                registroEncontrado = registrosExcel.FirstOrDefault(Function(r)
                                                                       LimpiarNumero(r("NO_RADICACION")) = numeroRadicado)
            
            If registroEncontrado IsNot Nothing Then
                                                                           LogInfo($"PDF {nombreArchivo} - Coincidencia por RADICADO del nombre: {numeroRadicado}")
                                                                       End If
        End If

            ' MÉTODO 3: Si aún no se encuentra, buscar en el contenido del PDF (OCR)
            If registroEncontrado Is Nothing Then
                LogInfo($"PDF {nombreArchivo} - Buscando por cédula en contenido OCR...")
                pdfStream.Position = 0
                Dim cedulasEncontradas = ExtraerCedulasDesdePdf(pdfStream, nombreArchivo)

                If cedulasEncontradas.Count > 0 Then
                    LogInfo($"PDF {nombreArchivo} - Cédulas encontradas en OCR: {String.Join(", ", cedulasEncontradas)}")

                    For Each ced In cedulasEncontradas
                        registroEncontrado = registrosExcel.FirstOrDefault(Function(r)
                                                                               Dim rCedula As String = LimpiarNumero(r("NUMERO_IDENTIFICACION"))
                                                                               Return rCedula = ced
                                                                           End Function)

                        If registroEncontrado IsNot Nothing Then
                            LogInfo($"PDF {nombreArchivo} - Coincidencia por CÉDULA OCR: {ced}")
                            Exit For
                        End If
                    Next
                Else
                    LogInfo($"PDF {nombreArchivo} - No se encontraron cédulas en OCR")
                End If
            End If

            ' --- VERIFICAR CONTRASEÑA DEL PDF ---
            pdfStream.Position = 0
            Dim pdfBytes As Byte() = pdfStream.ToArray()
            Dim tieneContrasena As Boolean = VerificarPdfContra(pdfBytes)

            If tieneContrasena Then
                LogInfo($"PDF {nombreArchivo} - TIENE CONTRASEÑA")
            Else
                LogInfo($"PDF {nombreArchivo} - SIN CONTRASEÑA")
            End If

            Dim desbloqueado As Boolean = False
            If tieneContrasena Then
                ' Intentar quitar contraseña usando la cédula como posible contraseña
                If Not String.IsNullOrEmpty(cedulaPdf) Then
                    Try
                        pdfBytes = QuitarContrasenaPdf(pdfBytes, cedulaPdf)
                        pdfSinContra += 1
                        tieneContrasena = False
                        desbloqueado = True
                        LogInfo($"PDF {nombreArchivo} - CONTRASEÑA QUITADA usando cédula: {cedulaPdf}")
                    Catch ex As Exception
                        ' Si falla con la cédula, intentar con el radicado
                        Try
                            pdfBytes = QuitarContrasenaPdf(pdfBytes, numeroRadicado)
                            pdfSinContra += 1
                            tieneContrasena = False
                            desbloqueado = True
                            LogInfo($"PDF {nombreArchivo} - CONTRASEÑA QUITADA usando radicado: {numeroRadicado}")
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

            ' --- DETERMINAR RUTA DE DESTINO EN AZURE ---
            If registroEncontrado IsNot Nothing Then
                ' Usar los datos del registro encontrado
                Dim nit As String = registroEncontrado("NIT")
                Dim cedulaRegistro As String = LimpiarNumero(registroEncontrado("NUMERO_IDENTIFICACION"))

                ' El nombre del PDF debe ser el RADICADO (segunda parte)
                Dim nombrePdfFinal As String = $"{numeroRadicado}.pdf"

                ' Ruta: PROCESOS_RADICACION/[NIT]/[CEDULA]/[RADICADO].pdf
                Dim rutaBlob As String = $"{RUTA_AZURE_BASE}{nit}/{cedulaRegistro}/{nombrePdfFinal}"

                Using ms As New MemoryStream(pdfBytes)
                    SubirArchivoAzure(ms, rutaBlob)
                End Using

                LogPDF(nombreArchivo, numeroRadicado, cedulaRegistro, tieneContrasena, desbloqueado, rutaBlob)

            ElseIf Not String.IsNullOrEmpty(cedulaPdf) Then
                ' Si encontramos cédula en el nombre pero no en el Excel, crear carpeta con esa cédula
                ' Buscar en el Excel por si hay algún registro con esa cédula (aunque no haya coincidido antes)
                Dim posibleRegistro = registrosExcel.FirstOrDefault(Function(r)
                                                                        LimpiarNumero(r("NUMERO_IDENTIFICACION")) = cedulaPdf)
            
            If posibleRegistro IsNot Nothing Then
                                                                            ' Sí existe en Excel, usar ese registro
                                                                            Dim nit As String = posibleRegistro("NIT")
                                                                            Dim nombrePdfFinal As String = $"{numeroRadicado}.pdf"
                                                                            Dim rutaBlob As String = $"{RUTA_AZURE_BASE}{nit}/{cedulaPdf}/{nombrePdfFinal}"

                                                                            Using ms As New MemoryStream(pdfBytes)
                                                                                SubirArchivoAzure(ms, rutaBlob)
                                                                            End Using

                                                                            LogPDF(nombreArchivo, numeroRadicado, cedulaPdf, tieneContrasena, desbloqueado, rutaBlob)
                                                                            LogInfo($"PDF {nombreArchivo} - Usando cédula del nombre: {cedulaPdf}")
                                                                        Else
                                                                            ' No existe en Excel, crear carpeta con la cédula pero subir a PENDIENTES? 
                                                                            ' O mejor crear la carpeta con la cédula aunque no esté en Excel
                                                                            Dim rutaPendiente As String = $"{RUTA_AZURE_BASE}PENDIENTES/{fechaSeleccionada:yyyyMMdd}/{cedulaPdf}/{numeroRadicado}.pdf"

                                                                            Using ms As New MemoryStream(pdfBytes)
                                                                                SubirArchivoAzure(ms, rutaPendiente)
                                                                            End Using

                                                                            noPdfsNoCarpetas.Add($"PDF con cédula {cedulaPdf} no encontrada en Excel: {nombreArchivo}")
                                                                            LogPDF(nombreArchivo, numeroRadicado, cedulaPdf, tieneContrasena, desbloqueado, rutaPendiente)
                                                                            LogWarning($"PDF {nombreArchivo} - Cédula {cedulaPdf} no encontrada en Excel - Movido a PENDIENTES con estructura de carpeta")
                                                                        End If

        Else
                ' No se encontró ninguna coincidencia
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
    Private Function ObtenerNombreEmpresaDesdeAsunto(asunto As String) As String
        ' Extraer el nombre de la empresa después del último guion bajo (como en Java)
        Dim indiceGuionBajo = asunto.LastIndexOf("_"c)
        If indiceGuionBajo >= 0 AndAlso indiceGuionBajo < asunto.Length - 1 Then
            Return asunto.Substring(indiceGuionBajo + 1).Trim()
        End If
        Return ""
    End Function

    Private Sub InsertarRegistrosEnBD(registros As List(Of Dictionary(Of String, String)))
        LogProceso($"INICIANDO INSERCIÓN EN BD - {registros.Count} registros a procesar")

        If registros.Count = 0 Then
            LogWarning("No hay registros para insertar en BD")
            Return
        End If

        Try
            Using conn As New SqlConnection(databaseO)
                conn.Open()
                LogInfo("Conexión a BD establecida")

                Dim insertados As Integer = 0
                Dim duplicados As Integer = 0

                For Each reg In registros
                    ' Verificar si ya existe
                    Dim sqlCheck As String = "SELECT COUNT(1) FROM RADICACIONES_RESULTADO_CARGA " &
                                             "WHERE NO_RADICACION = @noRad AND NUMERO_IDENTIFICACION = @cedula AND NIT = @nit"
                    Using cmdCheck As New SqlCommand(sqlCheck, conn)
                        cmdCheck.Parameters.AddWithValue("@noRad", reg("NO_RADICACION"))
                        cmdCheck.Parameters.AddWithValue("@cedula", reg("NUMERO_IDENTIFICACION"))
                        cmdCheck.Parameters.AddWithValue("@nit", reg("NIT"))
                        Dim existe As Integer = CInt(cmdCheck.ExecuteScalar())
                        If existe > 0 Then
                            duplicados += 1
                            LogBD("VERIFICAR", "RADICACIONES_RESULTADO_CARGA", reg("NO_RADICACION"), reg("NUMERO_IDENTIFICACION"), "DUPLICADO - Omitido")
                            Continue For
                        End If
                    End Using

                    ' Insertar nuevo registro
                    Dim sqlInsert As String = "
                        INSERT INTO RADICACIONES_RESULTADO_CARGA (
                            NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECRECEMP, FECHA_RECEPCION,
                            FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD,
                            DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION,
                            TRAMITE, DOCUMENTO_ANEXO, TOTAL_DOCUMENTOS_ENTREGADOS, PRORGA,
                            OBSERV, FLGREL, FECCAU, VALINC,
                            ESTADO_CARGA, USUARIO_CARGA, FECUSUARIOCARGA
                        ) VALUES (
                            @noRad, @nit, @cedula, @fecRecEmp, @fecRecepcion,
                            @fecInicio, @fecFin, @dias,
                            @diagnostico, @origen, @contingencia, @tipoAtencion,
                            @tramite, @docAnexo, @totalDocs, @prorga,
                            @observ, @flgRel, @feccau, @valInc,
                            @estadoCarga, @usuario, @fechaCarga
                        )"

                    Using cmd As New SqlCommand(sqlInsert, conn)
                        cmd.Parameters.AddWithValue("@noRad", reg("NO_RADICACION"))
                        cmd.Parameters.AddWithValue("@nit", reg("NIT"))
                        cmd.Parameters.AddWithValue("@cedula", reg("NUMERO_IDENTIFICACION"))
                        cmd.Parameters.AddWithValue("@fecRecEmp", ConvertirAFechaSQL(reg("FECRECEMP")))
                        cmd.Parameters.AddWithValue("@fecRecepcion", ConvertirAFechaSQL(reg("FECHA_RECEPCION")))
                        cmd.Parameters.AddWithValue("@fecInicio", ConvertirAFechaSQL(reg("FECHA_INICIO_INCAPACIDAD")))
                        cmd.Parameters.AddWithValue("@fecFin", ConvertirAFechaSQL(reg("FECHA_FIN_INCAPACIDAD")))
                        cmd.Parameters.AddWithValue("@dias", Convert.ToInt32(If(String.IsNullOrEmpty(reg("DIAS_INCAPACIDAD")), "0", reg("DIAS_INCAPACIDAD"))))
                        cmd.Parameters.AddWithValue("@diagnostico", If(reg("DIAGNOSTICO") Is Nothing, "", reg("DIAGNOSTICO")))
                        cmd.Parameters.AddWithValue("@origen", If(reg("ORIGEN_ENFERMEDAD") Is Nothing, "1", reg("ORIGEN_ENFERMEDAD")))
                        cmd.Parameters.AddWithValue("@contingencia", If(reg("TIPO_CONTINGENCIA") Is Nothing, "1", reg("TIPO_CONTINGENCIA")))
                        cmd.Parameters.AddWithValue("@tipoAtencion", If(reg("TIPO_ATENCION") Is Nothing, "1", reg("TIPO_ATENCION")))
                        cmd.Parameters.AddWithValue("@tramite", If(reg("TRAMITE") Is Nothing, "1", reg("TRAMITE")))
                        cmd.Parameters.AddWithValue("@docAnexo", If(reg("DOCUMENTO_ANEXO") Is Nothing, "1", reg("DOCUMENTO_ANEXO")))
                        cmd.Parameters.AddWithValue("@totalDocs", If(reg("TOTAL_DOCUMENTOS_ENTREGADOS") Is Nothing, "1", reg("TOTAL_DOCUMENTOS_ENTREGADOS")))
                        cmd.Parameters.AddWithValue("@prorga", If(reg("PRORGA") Is Nothing, "1", reg("PRORGA")))
                        cmd.Parameters.AddWithValue("@observ", If(reg("OBSERV") Is Nothing, "", reg("OBSERV")))
                        cmd.Parameters.AddWithValue("@flgRel", If(reg("FLGREL") Is Nothing, "S", reg("FLGREL")))
                        cmd.Parameters.AddWithValue("@feccau", ConvertirAFechaSQL(reg("FECCAU")))
                        cmd.Parameters.AddWithValue("@valInc", Convert.ToDecimal(If(String.IsNullOrEmpty(reg("VALINC")), "0", reg("VALINC"))))
                        cmd.Parameters.AddWithValue("@estadoCarga", If(reg("ESTADO_CARGA") Is Nothing, "PENDIENTE", reg("ESTADO_CARGA")))
                        cmd.Parameters.AddWithValue("@usuario", If(reg("USUARIO_CARGA") Is Nothing, "SISTEMA", reg("USUARIO_CARGA")))
                        cmd.Parameters.AddWithValue("@fechaCarga", Date.Today)

                        cmd.ExecuteNonQuery()
                        insertados += 1
                        LogBD("INSERT", "RADICACIONES_RESULTADO_CARGA", reg("NO_RADICACION"), reg("NUMERO_IDENTIFICACION"), "OK")
                    End Using

                    ' Actualizar estado de carga
                    ActualizarEstadoCarga(reg("NO_RADICACION"), reg("NUMERO_IDENTIFICACION"), reg("NIT"), conn)
                Next

                LogProceso($"INSERCIÓN EN BD COMPLETADA - Insertados: {insertados}, Duplicados: {duplicados}, Total: {registros.Count}")
            End Using

        Catch ex As Exception
            LogError("Error insertando en BD", ex)
            RegistrarLog($"Error insertando en BD: {ex.Message}", "ERROR", Session("usuario"), "InsertarBD", "")
            Throw
        End Try
    End Sub

    Private Sub ActualizarEstadoCarga(noRadicacion As String, cedula As String, nit As String, conn As SqlConnection)
        LogInfo($"Actualizando estado para Rad: {noRadicacion}, Ced: {cedula}")

        Try
            Dim estadoCarga As String = "OK"

            ' Verificar si el empleado existe
            Dim sqlEmp As String = "SELECT COUNT(1) FROM EMPLEADO WHERE NUMERO_IDENTIFICACION = @cedula AND NIT_EMPRESA = @nit"
            Using cmdEmp As New SqlCommand(sqlEmp, conn)
                cmdEmp.Parameters.AddWithValue("@cedula", cedula)
                cmdEmp.Parameters.AddWithValue("@nit", nit)
                Dim existeEmp As Integer = CInt(cmdEmp.ExecuteScalar())
                If existeEmp = 0 Then
                    estadoCarga = "EMPLEADO NO EXISTE"
                    LogInfo($"Empleado {cedula} NO EXISTE en sistema")
                Else
                    LogInfo($"Empleado {cedula} EXISTE en sistema")
                End If
            End Using

            ' Si el empleado existe, verificar duplicado
            If estadoCarga = "OK" Then
                Dim sqlRad As String = "SELECT COUNT(1) FROM RADICACIONES WHERE NO_RADICACION = @noRad AND NIT = @nit"
                Using cmdRad As New SqlCommand(sqlRad, conn)
                    cmdRad.Parameters.AddWithValue("@noRad", noRadicacion)
                    cmdRad.Parameters.AddWithValue("@nit", nit)
                    Dim existeRad As Integer = CInt(cmdRad.ExecuteScalar())
                    If existeRad > 0 Then
                        estadoCarga = "DUPLICADA"
                        LogInfo($"Radicación {noRadicacion} ya existe en RADICACIONES - DUPLICADA")
                    End If
                End Using
            End If

            ' Actualizar estado
            Dim sqlUpdate As String = "UPDATE RADICACIONES_RESULTADO_CARGA SET ESTADO_CARGA = @estado WHERE NO_RADICACION = @noRad AND NIT = @nit"
            Using cmdUpd As New SqlCommand(sqlUpdate, conn)
                cmdUpd.Parameters.AddWithValue("@estado", estadoCarga)
                cmdUpd.Parameters.AddWithValue("@noRad", noRadicacion)
                cmdUpd.Parameters.AddWithValue("@nit", nit)
                cmdUpd.ExecuteNonQuery()
            End Using

            LogInfo($"Estado actualizado a: {estadoCarga} para Rad: {noRadicacion}")

        Catch ex As Exception
            LogError($"Error actualizando estado para {noRadicacion}", ex)
            RegistrarLog($"Error actualizando estado: {ex.Message}", "ERROR", Session("usuario"), "ActualizarEstado", noRadicacion)
        End Try
    End Sub

    Private Sub SubirArchivoAzure(contenido As Stream, rutaBlob As String)
        Dim tamaño = contenido.Length
        LogInfo($"Subiendo a Azure: {rutaBlob} - Tamaño: {tamaño} bytes")

        Try
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            shareClient.CreateIfNotExists()

            Dim partes = rutaBlob.Split("/"c)
            Dim dirActual = shareClient.GetRootDirectoryClient()

            ' Crear estructura de directorios
            For i = 0 To partes.Length - 2
                dirActual = dirActual.GetSubdirectoryClient(partes(i))
                dirActual.CreateIfNotExists()
                LogInfo($"Directorio creado/verificado: {partes(i)}")
            Next

            contenido.Position = 0
            Dim datos(CInt(contenido.Length) - 1) As Byte
            contenido.Read(datos, 0, datos.Length)

            Dim fileClient = dirActual.GetFileClient(partes(partes.Length - 1))
            fileClient.Create(datos.Length)

            Using ms As New MemoryStream(datos)
                Dim httpRange As New HttpRange(0, datos.Length)
                fileClient.UploadRange(httpRange, ms)
            End Using

            LogAzure("SUBIR", rutaBlob, tamaño, "OK")

        Catch ex As Exception
            LogAzure("SUBIR", rutaBlob, tamaño, $"ERROR: {ex.Message}")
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

    ' =====================================================
    ' SISTEMA DE LOGS MEJORADO - REGISTRA TODO EL PROCESO
    ' =====================================================

    Private Sub LogInfo(mensaje As String, Optional identificador As String = "")
        Dim msg = $"[INFO] {DateTime.Now:yyyy-MM-dd HH:mm:ss} - {mensaje}"
        Console.WriteLine(msg)
        RegistrarLog(mensaje, "INFO", Session("usuario"), "PROCESO", identificador)
    End Sub

    Private Sub LogWarning(mensaje As String, Optional identificador As String = "")
        Dim msg = $"[WARNING] {DateTime.Now:yyyy-MM-dd HH:mm:ss} - {mensaje}"
        Console.WriteLine(msg)
        RegistrarLog(mensaje, "WARNING", Session("usuario"), "PROCESO", identificador)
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
        RegistrarLog($"{tipo}|{nombre}|{asunto}|{accion}", "ARCHIVO", Session("usuario"), "ARCHIVO", nombre)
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

    ' --- Funciones de ayuda ---

    Private Function LimpiarNumero(valor As String) As String
        If String.IsNullOrWhiteSpace(valor) Then Return ""
        ' Eliminar caracteres no numéricos
        Dim limpio = Regex.Replace(valor, "[^0-9]", "")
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

        Dim formatosPosibles = {"dd/MM/yyyy", "d/M/yyyy", "dd/M/yyyy", "d/MM/yyyy", "dd-MMM-yyyy", "yyyy-MM-dd"}

        For Each formato In formatosPosibles
            Try
                Dim fecha = DateTime.ParseExact(fechaStr.Trim(), formato, CultureInfo.InvariantCulture)
                Return fecha.ToString("yyyy-MM-dd")
            Catch
            End Try
        Next

        Try
            Dim fecha = DateTime.Parse(fechaStr)
            Return fecha.ToString("yyyy-MM-dd")
        Catch
            Return "1900-01-01"
        End Try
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
                    Return False ' Se pudo abrir sin contraseña
                End Using
            End Using
        Catch ex As Exception
            Return True ' No se pudo abrir, probablemente tiene contraseña
        End Try
    End Function

    Private Function QuitarContrasenaPdf(pdfBytes As Byte(), contrasena As String) As Byte()
        Try
            Using msInput As New MemoryStream(pdfBytes)
                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                readerProps.SetPassword(System.Text.Encoding.UTF8.GetBytes(contrasena))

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
            RegistrarLog($"Error quitando contraseña: {ex.Message}", "ERROR", Session("usuario"), "QuitarContrasena", "")
            Return pdfBytes
        End Try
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

            Using cn As New SqlConnection(connectionString)
                Dim selectResultado As String = "SELECT * FROM RADICACIONES_RESULTADO_CARGA WHERE CONVERT(DATE, FECHA_RECEPCION) BETWEEN @FechaIni AND @FechaFin ORDER BY NO_RADICACION ASC"
                Using cmd As New SqlCommand(selectResultado, cn)
                    cmd.Parameters.AddWithValue("@FechaIni", fechaIni)
                    cmd.Parameters.AddWithValue("@FechaFin", fechaFin)
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dtResultado)
                    End Using
                End Using
            End Using

            GridView1.DataSource = dtResultado
            GridView1.DataBind()
            Session("DatosGrid") = dtResultado
            LogInfo($"GridView cargado con {dtResultado.Rows.Count} registros")
        Catch ex As Exception
            reportarError("Error al cargar el Grid: " & ex.Message)
            LogError("Error al cargar GridView", ex)
        End Try
    End Sub

    ' --- Eventos del GridView (placeholder) ---
    Protected Sub btnCargar_Click(sender As Object, e As EventArgs) Handles btnCargar.Click
        MostrarAdvertencia("Funcionalidad en desarrollo")
    End Sub

    Protected Sub btnAzure_Click(sender As Object, e As EventArgs) Handles btnAzure.Click
        MostrarAdvertencia("Funcionalidad en desarrollo")
    End Sub

    Protected Sub btnDescargarPdfs_Click(sender As Object, e As EventArgs) Handles btnDescargarPdfs.Click
        MostrarAdvertencia("Funcionalidad en desarrollo")
    End Sub

    Protected Sub btnActualizar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles imgbttActualizar_Click.Click
        MostrarAdvertencia("Funcionalidad en desarrollo")
    End Sub

    Protected Sub btnEliminar_Click(sender As Object, e As EventArgs) Handles btnEliminar.Click
        MostrarAdvertencia("Funcionalidad en desarrollo")
    End Sub

    Protected Sub GridView1_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs) Handles GridView1.PageIndexChanging
        GridView1.PageIndex = e.NewPageIndex
        If Not String.IsNullOrEmpty(txtFecDesde.Text) AndAlso Not String.IsNullOrEmpty(txtFecHasta.Text) Then
            CargarGridFormularios(CDate(txtFecDesde.Text), CDate(txtFecHasta.Text))
        End If
    End Sub

    Protected Sub GridView1_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles GridView1.RowCommand
        ' Implementar según necesidad
    End Sub

    Protected Sub btnActualizarModal_Click(ByVal sender As Object, ByVal e As EventArgs)
        MostrarAdvertencia("Funcionalidad en desarrollo")
    End Sub

    ' --- Funciones de mensajes ---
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