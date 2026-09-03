Imports System.Data.SqlClient
Imports System.Drawing
Imports System.IO
Imports System.IO.Compression
Imports System.Net
Imports System.Threading
Imports System.Threading.Tasks
Imports Azure
Imports Azure.Storage.Blobs
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports iText.Kernel.Pdf
Imports Newtonsoft.Json.Linq
Imports OpenQA.Selenium
Imports OpenQA.Selenium.Chrome
Imports OpenQA.Selenium.Support.UI
Imports PdfSharp.Pdf
Imports Tesseract
Imports UglyToad.PdfPig
Imports UglyToad.PdfPig.Content
Imports WebDriverManager
Imports WebDriverManager.DriverConfigs.Impl
Public Class ProcesoDriveTalma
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
    Private Const MAX_NIVEL As Integer = 10
    Private _cookieHeader As String = ""
    Private _httpClient As Net.Http.HttpClient = Nothing
    Private _registrosPendientes As New List(Of String)

    Private ReadOnly SHAREPOINT_URL As String = "https://talmamail-my.sharepoint.com/personal/julieth_araque_talma_com_co/Documents/SOPORTES%20INCAPACIDADES%202026?e=5%3a7Ovc4P&at=9"
    Private Const AZURE_CONTAINER As String = "soportes"
    Private Const TIMEOUT_LOGIN_SEGUNDOS As Integer = 300
    Private _driver As ChromeDriver
    Private _archivosDescargados As New List(Of String)
    Private _errores As New List(Of String)
    Private Const AZURE_CONNECTION_STRING As String =
    "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;" &
    "AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;" &
    "EndpointSuffix=core.windows.net"
    Private Const SP_BASE As String = "https://talmamail-my.sharepoint.com/personal/julieth_araque_talma_com_co"





Private Const SP_API As String =
    "https://talmamail-my.sharepoint.com/personal/julieth_araque_talma_com_co" &
    "/_api/web/GetFolderByServerRelativeUrl('{0}')/Files" &
    "?$select=Name,TimeLastModified,ServerRelativeUrl" &
    "&$filter=Name+ne+''" &
    "&$top=1000"

    Private Const SP_FOLDERS_API As String =
        "https://talmamail-my.sharepoint.com/personal/julieth_araque_talma_com_co" &
        "/_api/web/GetFolderByServerRelativeUrl('{0}')/Folders" &
        "?$select=Name,ServerRelativeUrl" &
        "&$top=500"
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
                If Date.TryParse(txtFecDesde.Text, fechaIni) Then
                    If Not Date.TryParse(txtFecHasta.Text, fechaFin) Then
                        fechaFin = fechaIni
                    End If
                    CargarGridFormularios(fechaIni, fechaFin, "800139545")
                    btnCargar.Visible = True
                    btnAzure.Visible = True
                    btnDescargarPendientes.Visible = True
                    btnDescargarCarpetaAzure.Visible = True
                    imgbttActualizar_Click.Visible = True
                    btnEliminar.Visible = True
                End If
            End If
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
            Dim fechaFormateada As String = fechaIniSelec.ToString("yyyy-MM-dd")
            Dim sql As String = "SELECT COUNT(*) FROM RADICACIONES_RESULTADO_CARGA " &
                            "WHERE FECHA_RECEPCION = '" & fechaFormateada & "' " &
                            "AND NIT ='800139545'"
            ds = cls.CrearDS(sql)
            Dim existeRegistro As Boolean = (ds.Tables(0).Rows.Count > 0 AndAlso CInt(ds.Tables(0).Rows(0)(0)) > 0)
            If existeRegistro Then
                CargarGridFormularios(fechaIniSelec, fechaFinSelec, "800139545")
                btnCargar.Visible = True
                btnAzure.Visible = True
                btnDescargarPendientes.Visible = True
                btnDescargarCarpetaAzure.Visible = True
                imgbttActualizar_Click.Visible = True
                btnEliminar.Visible = True
            Else
                procesoTalma()
            End If
        Catch ex As Exception
            MostrarAdvertencia("Error al consultar: " & ex.Message)
        End Try
    End Sub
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
    Private Sub BindGrid()
        Dim dt As DataTable = CType(Session("DatosGrid"), DataTable)
        GridView1.DataSource = dt
        GridView1.DataBind()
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
            Dim noRadActual As String = hfNoRadicacion.Value
            Dim numIdent As String = hfNumeroIdent.Value
            Dim nit As String = txtModalNIT.Text.Trim()
            Dim idRegistro As Integer = 0
            Dim sqlId As String = "SELECT ID FROM RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION = @noRad AND NUMERO_IDENTIFICACION = @numIdent"
            Using connTemp As New SqlClient.SqlConnection(databaseO)
                connTemp.Open()
                Using cmdTemp As New SqlClient.SqlCommand(sqlId, connTemp)
                    cmdTemp.Parameters.AddWithValue("@noRad", noRadActual)
                    cmdTemp.Parameters.AddWithValue("@numIdent", numIdent)
                    Dim result = cmdTemp.ExecuteScalar()
                    If result IsNot Nothing Then
                        idRegistro = CInt(result)
                    End If
                End Using
            End Using
            If idRegistro = 0 Then
                MostrarError("No se encontró el registro a actualizar.")
                Return
            End If
            Dim cedulaCompleta As String = numIdent.Trim()
            Dim nuevaFechaInicio As Date
            If Not Date.TryParse(txtModalFechaIni.Text, nuevaFechaInicio) Then
                MostrarError("La fecha de inicio no es válida.")
                Return
            End If
            Dim fechaRadicacion As String = nuevaFechaInicio.ToString("ddMMyy")
            Dim ultimos4 As String = If(cedulaCompleta.Length >= 4,
            cedulaCompleta.Substring(cedulaCompleta.Length - 4),
            cedulaCompleta).TrimStart("0"c)
            If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
            Dim nuevoNoRadicacion As String = $"{ultimos4}{fechaRadicacion}"
            System.Diagnostics.Debug.WriteLine($"Actualizando: {noRadActual} → {nuevoNoRadicacion}")
            Dim fechaRecepcion As Date
            If Not Date.TryParse(txtFECHA_RECEPCION.Text, fechaRecepcion) Then
                fechaRecepcion = Date.Today
            End If
            Try
                If noRadActual.Trim().ToLower() <> nuevoNoRadicacion.Trim().ToLower() Then
                    Dim fechaCarpeta As String = fechaRecepcion.ToString("yyyyMMdd")
                    Dim rutaAzure As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{cedulaCompleta}"
                    Dim share As New ShareClient(connectionStringAzure, shareName)
                    Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(rutaAzure)
                    If dirClient.Exists().Value Then
                        Dim nuevoNombrePDF As String = $"{nuevoNoRadicacion}.pdf"
                        Dim nombreActualPDF As String = $"{noRadActual}.pdf"
                        Dim fileClientActual = dirClient.GetFileClient(nombreActualPDF)

                        If fileClientActual.Exists().Value Then
                            ' PDF encontrado con nombre exacto
                            Dim pdfBytes As Byte() = DescargarPDFAzure(fileClientActual)
                            Dim nuevoFileClient = dirClient.GetFileClient(nuevoNombrePDF)
                            Using ms As New MemoryStream(pdfBytes)
                                nuevoFileClient.Create(ms.Length)
                                ms.Position = 0
                                Dim blockSize As Integer = 4 * 1024 * 1024
                                Dim buffer(blockSize - 1) As Byte
                                Dim bytesRead As Integer
                                Dim offset As Long = 0
                                Do
                                    bytesRead = ms.Read(buffer, 0, blockSize)
                                    If bytesRead > 0 Then
                                        Using chunkStream As New MemoryStream(buffer, 0, bytesRead)
                                            nuevoFileClient.UploadRange(New HttpRange(offset, bytesRead), chunkStream)
                                        End Using
                                        offset += bytesRead
                                    End If
                                Loop While bytesRead > 0
                            End Using
                            Dim verificacion = dirClient.GetFileClient(nuevoNombrePDF)
                            If verificacion.Exists().Value Then
                                fileClientActual.Delete()
                                System.Diagnostics.Debug.WriteLine($"PDF renombrado: {nombreActualPDF} → {nuevoNombrePDF}")
                            Else
                                System.Diagnostics.Debug.WriteLine($"No se eliminó el original: el nuevo archivo no se creó correctamente.")
                            End If

                        Else
                            Dim pdfs = dirClient.GetFilesAndDirectories() _
                            .Where(Function(f) Not f.IsDirectory AndAlso
                                   f.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) _
                            .ToList()

                            If pdfs.Count > 0 Then
                                Dim pdfExistente = pdfs(0).Name
                                Dim fileClientExistente = dirClient.GetFileClient(pdfExistente)
                                Dim pdfBytes As Byte() = DescargarPDFAzure(fileClientExistente)
                                Dim nuevoFileClient = dirClient.GetFileClient(nuevoNombrePDF)

                                Using ms As New MemoryStream(pdfBytes)
                                    nuevoFileClient.Create(ms.Length)
                                    ms.Position = 0
                                    Dim blockSize As Integer = 4 * 1024 * 1024
                                    Dim buffer(blockSize - 1) As Byte
                                    Dim bytesRead As Integer
                                    Dim offset As Long = 0
                                    Do
                                        bytesRead = ms.Read(buffer, 0, blockSize)
                                        If bytesRead > 0 Then
                                            Using chunkStream As New MemoryStream(buffer, 0, bytesRead)
                                                nuevoFileClient.UploadRange(New HttpRange(offset, bytesRead), chunkStream)
                                            End Using
                                            offset += bytesRead
                                        End If
                                    Loop While bytesRead > 0
                                End Using

                                Dim verificacion = dirClient.GetFileClient(nuevoNombrePDF)
                                If verificacion.Exists().Value Then
                                    fileClientExistente.Delete()
                                    System.Diagnostics.Debug.WriteLine($"PDF renombrado: {pdfExistente} → {nuevoNombrePDF}")
                                Else
                                    System.Diagnostics.Debug.WriteLine($"No se eliminó el original: el nuevo archivo no se creó correctamente.")
                                End If
                            Else
                                System.Diagnostics.Debug.WriteLine($"No se encontró ningún PDF en la carpeta: {rutaAzure}")
                            End If
                        End If
                    Else
                        System.Diagnostics.Debug.WriteLine($"La carpeta no existe en Azure: {rutaAzure}")
                    End If
                Else
                    System.Diagnostics.Debug.WriteLine("El nombre del PDF no cambió, se omite el renombrado.")
                End If
            Catch ex As Exception
                System.Diagnostics.Debug.WriteLine($"Error renombrando PDF: {ex.Message}")
            End Try
            Dim nuevaFechaFin As Date
            If Not Date.TryParse(txtModalFechaFin.Text, nuevaFechaFin) Then
                nuevaFechaFin = nuevaFechaInicio
            End If
            Dim nuevosDias As Integer = (nuevaFechaFin - nuevaFechaInicio).Days + 1
            If nuevosDias <= 0 Then nuevosDias = 1
            Dim diagnostico As String = txtModalDiagnostico.Text.Trim()
            If String.IsNullOrEmpty(diagnostico) Then diagnostico = "9999"
            If diagnostico.Length > 10 Then diagnostico = diagnostico.Substring(0, 10)
            Dim feccau As Date = ObtenerFechaFECCAUSai(fechaRecepcion)
            Dim sqlUpdate As String = "
            UPDATE RADICACIONES_RESULTADO_CARGA SET 
                NO_RADICACION = @nuevoNoRad,
                FECHA_INICIO_INCAPACIDAD = @fecInicio,
                FECHA_FIN_INCAPACIDAD = @fecFin,
                DIAS_INCAPACIDAD = @dias,
                DIAGNOSTICO = @diagnostico,
                OBSERV = @observ,
                FECRECEMP = @fecRecEmp,
                FECHA_RECEPCION = @fecRecepcion,
                FECCAU = @feccau,
                ESTADO_CARGA = 'PENDIENTE'
            WHERE ID = @id"
            Using conn As New SqlClient.SqlConnection(databaseO)
                conn.Open()
                Using cmd As New SqlClient.SqlCommand(sqlUpdate, conn)
                    cmd.Parameters.AddWithValue("@nuevoNoRad", nuevoNoRadicacion)
                    cmd.Parameters.AddWithValue("@fecInicio", nuevaFechaInicio)
                    cmd.Parameters.AddWithValue("@fecFin", nuevaFechaFin)
                    cmd.Parameters.AddWithValue("@dias", nuevosDias)
                    cmd.Parameters.AddWithValue("@diagnostico", diagnostico)
                    cmd.Parameters.AddWithValue("@observ", txtModalOBSERV.Text)
                    cmd.Parameters.AddWithValue("@fecRecEmp", fechaRecepcion)
                    cmd.Parameters.AddWithValue("@fecRecepcion", fechaRecepcion)
                    cmd.Parameters.AddWithValue("@feccau", feccau)
                    cmd.Parameters.AddWithValue("@id", idRegistro)
                    Dim rowsAffected As Integer = cmd.ExecuteNonQuery()
                    System.Diagnostics.Debug.WriteLine($"Filas actualizadas: {rowsAffected}")
                End Using
            End Using
            Dim fechaDesde As Date
            Dim fechaHasta As Date
            If Date.TryParse(txtFecDesde.Text, fechaDesde) AndAlso Date.TryParse(txtFecHasta.Text, fechaHasta) Then
                CargarGridFormularios(fechaDesde, fechaHasta, nit)
                MostrarBotones()
            End If
            MostrarExito($"Registro actualizado. NO_RADICACION: {noRadActual} → {nuevoNoRadicacion}")
            RegistrarLog($"Registro actualizado: ID={idRegistro}, {noRadActual} → {nuevoNoRadicacion} | Fecha inicio: {nuevaFechaInicio:dd/MM/yyyy}",
           "INFO", Session("usuario")?.ToString(), "ActualizarRegistro", nuevoNoRadicacion)
        Catch ex As Exception
            MostrarError("Error al actualizar: " & ex.Message)
            RegistrarLog($"Error actualizando registro: {ex.Message}", "ERROR", Session("usuario"), "ActualizarRegistro", "")
        End Try
    End Sub
    Private Sub GenerarExcelIncapacidadAzure(excelStream As MemoryStream,
                                          fechaSeleccionada As Date,
                                          fechaCarpeta As String)
        Try
            ProcesarPDFsDesdeAzureParalelo(fechaSeleccionada, fechaCarpeta)
        Catch ex As Exception
            MostrarError("Error al procesar radicaciones desde PDFs: " & ex.Message)
            RegistrarLog(ex.Message, "ERROR", Session("usuario"), "GenerarExcelIncapacidadAzure", "")
        End Try
    End Sub
    Private Sub ProcesarPDFsDesdeAzure(fechaSeleccionada As Date, fechaCarpeta As String)
        Try
            Dim nit As String = "800139545"
            Dim rutaAzure As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}"
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(rutaAzure)
            System.Diagnostics.Debug.WriteLine($"=== PROCESANDO: {rutaAzure} ===")
            If Not dirClient.Exists().Value Then
                System.Diagnostics.Debug.WriteLine($" Carpeta no existe: {rutaAzure}")
                MostrarError($"No existe la carpeta en Azure: {rutaAzure}")
                Return
            End If
            Dim usuarioCarga As String = If(Session("usuario")?.ToString(), "SISTEMA")
            Dim fechaCarga As Date = Date.Today
            Dim registrosInsertados As Integer = 0
            Dim errores As New List(Of String)
            Using conn As New SqlClient.SqlConnection(databaseO)
                conn.Open()
                System.Diagnostics.Debug.WriteLine(" Conexión BD abierta")
                Dim itemsList = dirClient.GetFilesAndDirectories().ToList()
                For Each item As ShareFileItem In itemsList
                    If item.IsDirectory Then
                        Dim numeroIdent As String = item.Name
                        System.Diagnostics.Debug.WriteLine($" Procesando carpeta: {numeroIdent}")
                        Dim subDirClient = dirClient.GetSubdirectoryClient(numeroIdent)
                        Dim pdfs = subDirClient.GetFilesAndDirectories().Where(Function(f) Not f.IsDirectory AndAlso f.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)).ToList()
                        For Each pdfItem As ShareFileItem In pdfs
                            Try
                                System.Diagnostics.Debug.WriteLine($"    Procesando: {pdfItem.Name}")
                                Dim fileClient = subDirClient.GetFileClient(pdfItem.Name)
                                Dim pdfBytes As Byte() = DescargarPDFAzure(fileClient)
                                ' Extraer datos del PDF y del nombre
                                Dim datosPDF As DatosPDF = ExtraerDatosDelPDFRapido(pdfBytes, pdfItem.Name, fechaSeleccionada)
                                If datosPDF Is Nothing Then
                                    errores.Add($"No se pudieron extraer datos de: {pdfItem.Name}")
                                    Continue For
                                End If
                                ' Validar datos
                                If String.IsNullOrEmpty(datosPDF.NumeroIdentificacion) Then
                                    errores.Add($"No se pudo extraer identificación de: {pdfItem.Name}")
                                    Continue For
                                End If

                                If datosPDF.FechaInicio = Date.MinValue OrElse datosPDF.FechaFin = Date.MinValue Then
                                    errores.Add($"Fechas incompletas en: {pdfItem.Name}")
                                    Continue For
                                End If

                                ' ========== GENERAR NÚMERO DE RADICACIÓN ==========
                                Dim fechaRadicacion As String = datosPDF.FechaInicio.ToString("ddMMyy")
                                Dim ultimos4 As String = If(datosPDF.NumeroIdentificacion.Length >= 4,
                                datosPDF.NumeroIdentificacion.Substring(datosPDF.NumeroIdentificacion.Length - 4),
                                datosPDF.NumeroIdentificacion).TrimStart("0"c)
                                If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                                Dim noRadicacion As String = $"{ultimos4}{fechaRadicacion}"
                                System.Diagnostics.Debug.WriteLine($"      NO_RADICACION generado: {noRadicacion}")

                                ' ========== RENOMBRAR EL PDF EN AZURE ==========
                                Dim nuevoNombrePDF As String = $"{noRadicacion}.pdf"
                                If pdfItem.Name.ToLower() <> nuevoNombrePDF.ToLower() Then
                                    Try
                                        System.Diagnostics.Debug.WriteLine($"      Renombrando: {pdfItem.Name} → {nuevoNombrePDF}")

                                        ' Descargar el PDF actual
                                        Dim pdfBytesOriginal As Byte() = DescargarPDFAzure(fileClient)

                                        ' Crear el nuevo archivo con el nombre de radicación
                                        Dim nuevoFileClient = subDirClient.GetFileClient(nuevoNombrePDF)
                                        Using ms As New MemoryStream(pdfBytesOriginal)
                                            nuevoFileClient.Create(ms.Length)
                                            ms.Position = 0

                                            Dim blockSize As Integer = 4 * 1024 * 1024
                                            Dim buffer(blockSize - 1) As Byte
                                            Dim bytesRead As Integer
                                            Dim offset As Long = 0

                                            Do
                                                bytesRead = ms.Read(buffer, 0, blockSize)
                                                If bytesRead > 0 Then
                                                    Using chunkStream As New MemoryStream(buffer, 0, bytesRead)
                                                        nuevoFileClient.UploadRange(New HttpRange(offset, bytesRead), chunkStream)
                                                    End Using
                                                    offset += bytesRead
                                                End If
                                            Loop While bytesRead > 0
                                        End Using

                                        ' Eliminar el archivo original
                                        fileClient.Delete()

                                        ' Actualizar fileClient para apuntar al nuevo nombre
                                        fileClient = nuevoFileClient
                                        System.Diagnostics.Debug.WriteLine($" PDF renombrado a: {nuevoNombrePDF}")

                                    Catch ex As Exception
                                        errores.Add($"Error renombrando PDF {pdfItem.Name}: {ex.Message}")
                                        System.Diagnostics.Debug.WriteLine($"  Error renombrando: {ex.Message}")
                                        ' Continuar con el nombre original si falla el renombrado
                                    End Try
                                End If

                                ' ========== VERIFICAR SI YA EXISTE EL REGISTRO ==========
                                Dim sqlCheck As String =
                                "SELECT COUNT(1) FROM RADICACIONES_RESULTADO_CARGA " &
                                "WHERE NO_RADICACION = @noRad AND NIT = @nit " &
                                "AND NUMERO_IDENTIFICACION = @numeroIdent " &
                                "AND FECHA_INICIO_INCAPACIDAD = @fechaInicio " &
                                "AND FECHA_FIN_INCAPACIDAD = @fechaFin"

                                Using cmdCheck As New SqlClient.SqlCommand(sqlCheck, conn)
                                    cmdCheck.Parameters.AddWithValue("@noRad", noRadicacion)
                                    cmdCheck.Parameters.AddWithValue("@nit", nit)
                                    cmdCheck.Parameters.AddWithValue("@numeroIdent", datosPDF.NumeroIdentificacion)
                                    cmdCheck.Parameters.AddWithValue("@fechaInicio", datosPDF.FechaInicio.Date)
                                    cmdCheck.Parameters.AddWithValue("@fechaFin", datosPDF.FechaFin.Date)
                                    Dim existe As Integer = CInt(cmdCheck.ExecuteScalar())
                                    If existe > 0 Then
                                        System.Diagnostics.Debug.WriteLine($"   Ya existe: {noRadicacion}")
                                        Continue For
                                    End If
                                End Using


                                ' ========== INSERTAR REGISTRO EN LA TABLA (VERSIÓN CORREGIDA) ==========
                                Dim feccau As Date = ObtenerFechaFECCAUSai(fechaSeleccionada)

                                ' Limpiar diagnóstico
                                Dim diagnostico As String = datosPDF.Diagnostico
                                If String.IsNullOrEmpty(diagnostico) Then diagnostico = "9999"
                                If diagnostico.Length > 10 Then diagnostico = diagnostico.Substring(0, 10)

                                ' ========== SQL INSERT CORREGIDO - SIN COMA EXTRA ==========
                                Dim sqlInsert As String = "
INSERT INTO RADICACIONES_RESULTADO_CARGA 
(NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECRECEMP, FECHA_RECEPCION, 
 FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, 
 DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, 
 TRAMITE, DOCUMENTO_ANEXO, TOTAL_DOCUMENTOS_ENTREGADOS, PRORGA, 
 OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, 
 TXTNUMINCEPS, FLGREL, FECCAU, VALINC, 
 ESTADO_CARGA, FECUSUARIOCARGA, USUARIO_CARGA) 
VALUES 
(@noRad, '800139545', @cedula, @fecRecEmp, @fecRecepcion, 
 @fecInicio, @fecFin, @dias, 
 @diagnostico, 1, 1, 1, 
 1, '1', 1, '1', 
 '', '', '', '', '', 
 '', 'S', @feccau, 1, 
 'PENDIENTE', @fechaCarga, @usuario)"

                                Using cmd As New SqlClient.SqlCommand(sqlInsert, conn)
                                    cmd.Parameters.AddWithValue("@noRad", noRadicacion)
                                    cmd.Parameters.AddWithValue("@cedula", datosPDF.NumeroIdentificacion)
                                    cmd.Parameters.AddWithValue("@fecRecEmp", fechaSeleccionada.Date)
                                    cmd.Parameters.AddWithValue("@fecRecepcion", fechaSeleccionada.Date)
                                    cmd.Parameters.AddWithValue("@fecInicio", datosPDF.FechaInicio.Date)
                                    cmd.Parameters.AddWithValue("@fecFin", datosPDF.FechaFin.Date)
                                    cmd.Parameters.AddWithValue("@dias", datosPDF.Dias)
                                    cmd.Parameters.AddWithValue("@diagnostico", diagnostico)
                                    cmd.Parameters.AddWithValue("@feccau", feccau.Date)
                                    cmd.Parameters.AddWithValue("@fechaCarga", fechaCarga)
                                    cmd.Parameters.AddWithValue("@usuario", usuarioCarga)

                                    Dim rowsAffected As Integer = cmd.ExecuteNonQuery()
                                    System.Diagnostics.Debug.WriteLine($"      Filas afectadas: {rowsAffected}")
                                End Using

                                System.Diagnostics.Debug.WriteLine($"    INSERTADO: {noRadicacion} | Fechas: {datosPDF.FechaInicio:dd/MM/yyyy} - {datosPDF.FechaFin:dd/MM/yyyy} | Días: {datosPDF.Dias}")
                                registrosInsertados += 1
                                ' ========== ACTUALIZAR ESTADO DE CARGA ==========
                                Dim estadoCarga As String = "OK"

                                ' Verificar si el empleado existe
                                Dim sqlEmp As String = "SELECT COUNT(1) FROM " & databaseO & "..EMPLEADO WHERE NUMERO_IDENTIFICACION = @cedula AND NIT = @nit"
                                Using cmdEmp As New SqlClient.SqlCommand(sqlEmp, conn)
                                    cmdEmp.Parameters.AddWithValue("@cedula", datosPDF.NumeroIdentificacion)
                                    cmdEmp.Parameters.AddWithValue("@nit", nit)
                                    Dim existeEmp As Integer = CInt(cmdEmp.ExecuteScalar())
                                    If existeEmp = 0 Then estadoCarga = "EMPLEADO NO EXISTE"
                                End Using

                                ' Verificar duplicado en RADICACIONES
                                If estadoCarga = "OK" Then
                                    Dim sqlRad As String =
                                    "SELECT COUNT(1) FROM " & database & "..RADICACIONES " &
                                    "WHERE NO_RADICACION = @noRad AND NIT = @nit " &
                                    "AND NUMERO_IDENTIFICACION = @numeroIdent " &
                                    "AND FECHA_INICIO_INCAPACIDAD = @fechaInicio " &
                                    "AND FECHA_FIN_INCAPACIDAD = @fechaFin"
                                    Using cmdRad As New SqlClient.SqlCommand(sqlRad, conn)
                                        cmdRad.Parameters.AddWithValue("@noRad", noRadicacion)
                                        cmdRad.Parameters.AddWithValue("@nit", nit)
                                        cmdRad.Parameters.AddWithValue("@numeroIdent", datosPDF.NumeroIdentificacion)
                                        cmdRad.Parameters.AddWithValue("@fechaInicio", datosPDF.FechaInicio.Date)
                                        cmdRad.Parameters.AddWithValue("@fechaFin", datosPDF.FechaFin.Date)
                                        Dim existeRad As Integer = CInt(cmdRad.ExecuteScalar())
                                        If existeRad > 0 Then estadoCarga = "DUPLICADA"
                                    End Using
                                End If

                                ' Actualizar estado
                                Dim sqlUpdate As String = "UPDATE RADICACIONES_RESULTADO_CARGA SET ESTADO_CARGA = @estado WHERE NO_RADICACION = @noRad AND NIT = @nit"
                                Using cmdUpd As New SqlClient.SqlCommand(sqlUpdate, conn)
                                    cmdUpd.Parameters.AddWithValue("@estado", estadoCarga)
                                    cmdUpd.Parameters.AddWithValue("@noRad", noRadicacion)
                                    cmdUpd.Parameters.AddWithValue("@nit", nit)
                                    cmdUpd.ExecuteNonQuery()
                                End Using

                            Catch ex As Exception
                                System.Diagnostics.Debug.WriteLine($"       ERROR: {ex.Message}")
                                errores.Add($"Error procesando {pdfItem.Name}: {ex.Message}")
                                RegistrarLog(ex.Message, "ERROR", Session("usuario"), "ProcesarPDFsAzure", pdfItem.Name)
                            End Try
                        Next
                    End If
                Next
            End Using

            ' Actualizar UI
            CargarGridFormularios(fechaSeleccionada, fechaSeleccionada, nit)
            btnCargar.Visible = True
            btnAzure.Visible = True
            btnDescargarPendientes.Visible = True
            btnDescargarCarpetaAzure.Visible = True

            imgbttActualizar_Click.Visible = True
            btnEliminar.Visible = True

            Dim mensaje As String = $"Se procesaron {registrosInsertados} registros correctamente."
            If errores.Count > 0 Then
                mensaje &= $"<br/><br/>Errores: {String.Join("<br/>", errores.Take(10))}"
                MostrarAdvertencia(mensaje)
            Else
                MostrarExito(mensaje)
            End If

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($" ERROR GENERAL: {ex.Message}")
            MostrarError($"Error procesando PDFs: {ex.Message}")
        End Try
    End Sub

    Private Function DescargarPDFAzure(fileClient As ShareFileClient) As Byte()
        Using ms As New MemoryStream()
            Dim download = fileClient.Download()
            Using stream As Stream = download.Value.Content
                stream.CopyTo(ms)
            End Using
            Return ms.ToArray()
        End Using
    End Function

    Private Function ExtraerDatosDelPDFRapido(pdfBytes As Byte(), nombreArchivo As String, fechaPorDefecto As Date) As DatosPDF
        Dim resultado As New DatosPDF()

        Try
            ' ========== 1. EXTRAER TEXTO DEL PDF (PdfPig - Más confiable) ==========
            Dim texto As String = ExtraerTextoCompletoPDF(pdfBytes)

            System.Diagnostics.Debug.WriteLine($"=== TEXTO EXTRAÍDO (primeros 1000 chars) ===")
            If Not String.IsNullOrEmpty(texto) Then
                System.Diagnostics.Debug.WriteLine(texto.Substring(0, Math.Min(1000, texto.Length)))
            End If

            ' ========== 2. EXTRAER CÉDULA (Más flexible) ==========
            resultado.NumeroIdentificacion = BuscarCedulaFlexible(texto, nombreArchivo)
            System.Diagnostics.Debug.WriteLine($"Cédula encontrada: {resultado.NumeroIdentificacion}")

            ' ========== 3. EXTRAER FECHAS ==========
            ExtraerFechasFlexibles(texto, resultado)
            System.Diagnostics.Debug.WriteLine($"Fecha Inicio: {resultado.FechaInicio:dd/MM/yyyy}")
            System.Diagnostics.Debug.WriteLine($"Fecha Fin: {resultado.FechaFin:dd/MM/yyyy}")

            ' ========== 4. EXTRAER DÍAS ==========
            resultado.Dias = ExtraerDiasFlexible(texto, resultado.FechaInicio, resultado.FechaFin)
            System.Diagnostics.Debug.WriteLine($"Días: {resultado.Dias}")

            ' ========== 5. EXTRAER DIAGNÓSTICO ==========
            resultado.Diagnostico = ExtraerDiagnosticoFlexible(texto)
            System.Diagnostics.Debug.WriteLine($"Diagnóstico: {resultado.Diagnostico}")

            ' ========== 6. VALIDACIONES FINALES ==========
            If String.IsNullOrEmpty(resultado.NumeroIdentificacion) Then
                resultado.NumeroIdentificacion = ExtraerNumeroDesdeNombreArchivo(nombreArchivo)
            End If

            If resultado.FechaInicio = Date.MinValue Then
                resultado.FechaInicio = fechaPorDefecto
                resultado.FechaFin = fechaPorDefecto
                resultado.Dias = 1
            ElseIf resultado.FechaFin = Date.MinValue Then
                resultado.FechaFin = resultado.FechaInicio
                resultado.Dias = 1
            End If

            If resultado.Dias <= 0 Then
                resultado.Dias = 1
            End If

            If String.IsNullOrEmpty(resultado.Diagnostico) Then
                resultado.Diagnostico = "9999"
            End If

            System.Diagnostics.Debug.WriteLine("=== RESUMEN EXTRACCIÓN ===")
            System.Diagnostics.Debug.WriteLine($"ID: {resultado.NumeroIdentificacion}")
            System.Diagnostics.Debug.WriteLine($"Fechas: {resultado.FechaInicio:dd/MM/yyyy} - {resultado.FechaFin:dd/MM/yyyy}")
            System.Diagnostics.Debug.WriteLine($"Días: {resultado.Dias}")
            System.Diagnostics.Debug.WriteLine($"Diagnóstico: {resultado.Diagnostico}")

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error en ExtraerDatosDelPDFRapido: {ex.Message}")
            RegistrarLog($"Error extrayendo datos: {ex.Message}", "ERROR", Session("usuario"), "ExtraerDatosPDF", nombreArchivo)
            Return Nothing
        End Try

        Return resultado
    End Function

    ' ============================================================
    ' MÉTODOS AUXILIARES NUEVOS (MÁS FLEXIBLES)
    ' ============================================================

    Private Function ExtraerTextoCompletoPDF(pdfBytes As Byte()) As String
        Dim textoCompleto As New System.Text.StringBuilder()

        Try
            Using ms As New MemoryStream(pdfBytes)
                Using pdfDoc As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(ms)
                    For Each page As UglyToad.PdfPig.Content.Page In pdfDoc.GetPages()
                        Dim pageText As String = page.Text
                        If Not String.IsNullOrWhiteSpace(pageText) Then
                            textoCompleto.AppendLine(pageText)
                        End If
                    Next
                End Using
            End Using
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error leyendo PDF: {ex.Message}")
        End Try

        Return textoCompleto.ToString()
    End Function

    Private Function BuscarCedulaFlexible(texto As String, nombreArchivo As String) As String
        If String.IsNullOrEmpty(texto) Then Return ""

        ' Patrón 1: Buscar después de "Identificación" o "Cedula"
        Dim patrones As String() = {
        "Identificaci[oó]n\s*[:.]?\s*([A-Z]?\s*\d{8,12})",
        "C[ée]dula\s*[:.]?\s*([A-Z]?\s*\d{8,12})",
        "C\.C\.?\s*[:.]?\s*([A-Z]?\s*\d{8,12})",
        "CC\s*[:.]?\s*([A-Z]?\s*\d{8,12})",
        "([A-Z]?\s*\d{8,12})",
        "C\s*(\d{8,12})",
        "(\d{8,12})"
    }

        For Each patron In patrones
            Dim match = System.Text.RegularExpressions.Regex.Match(texto, patron,
            System.Text.RegularExpressions.RegexOptions.IgnoreCase Or
            System.Text.RegularExpressions.RegexOptions.Multiline)

            If match.Success Then
                Dim numero As String = match.Groups(1).Value.Replace(" ", "")
                ' Limpiar letras al inicio si existen
                numero = System.Text.RegularExpressions.Regex.Replace(numero, "^[A-Za-z]+", "")

                If EsCedulaValida(numero) Then
                    Return numero
                End If
            End If
        Next

        ' Si no se encuentra en el texto, intentar desde el nombre del archivo
        If Not String.IsNullOrEmpty(nombreArchivo) Then
            Dim numeroNombre As String = ExtraerNumeroDesdeNombreArchivo(nombreArchivo)
            If EsCedulaValida(numeroNombre) Then
                Return numeroNombre
            End If
        End If

        Return ""
    End Function

    Private Sub ExtraerFechasFlexibles(texto As String, resultado As DatosPDF)
        If String.IsNullOrEmpty(texto) Then Return

        ' Buscar todas las fechas en formato dd/mm/yyyy o dd-mm-yyyy
        Dim fechas As New List(Of Date)()

        ' Patrón 1: dd/mm/yyyy
        Dim patrones As String() = {
        "\b(\d{1,2})/(\d{1,2})/(\d{4})\b",
        "\b(\d{1,2})-(\d{1,2})-(\d{4})\b",
        "\b(\d{1,2})\.(\d{1,2})\.(\d{4})\b"
    }

        For Each patron In patrones
            Dim matches = System.Text.RegularExpressions.Regex.Matches(texto, patron)
            For Each match As System.Text.RegularExpressions.Match In matches
                If match.Groups.Count >= 4 Then
                    Dim dia As Integer = CInt(match.Groups(1).Value)
                    Dim mes As Integer = CInt(match.Groups(2).Value)
                    Dim anio As Integer = CInt(match.Groups(3).Value)

                    If dia >= 1 AndAlso dia <= 31 AndAlso mes >= 1 AndAlso mes <= 12 AndAlso anio >= 1900 AndAlso anio <= 2100 Then
                        Try
                            Dim fecha As Date = New Date(anio, mes, dia)
                            If Not fechas.Contains(fecha) Then
                                fechas.Add(fecha)
                            End If
                        Catch
                        End Try
                    End If
                End If
            Next
        Next

        ' También buscar con formato de mes texto (ej: 06 de Junio de 2026)
        Dim patronMesTexto As String = "\b(\d{1,2})\s+de\s+([A-Za-záéíóúñ]+)\s+de\s+(\d{4})\b"
        Dim matchesMes = System.Text.RegularExpressions.Regex.Matches(texto, patronMesTexto,
        System.Text.RegularExpressions.RegexOptions.IgnoreCase)

        For Each match As System.Text.RegularExpressions.Match In matchesMes
            Dim dia As Integer = CInt(match.Groups(1).Value)
            Dim mesTexto As String = match.Groups(2).Value.ToUpper()
            Dim anio As Integer = CInt(match.Groups(3).Value)
            Dim mes As Integer = ConvertirMesTextoANumero(mesTexto)

            If mes > 0 Then
                Try
                    Dim fecha As Date = New Date(anio, mes, dia)
                    If Not fechas.Contains(fecha) Then
                        fechas.Add(fecha)
                    End If
                Catch
                End Try
            End If
        Next

        ' Si hay al menos 3 fechas, la primera suele ser expedición, segunda inicio, tercera fin
        If fechas.Count >= 3 Then
            resultado.FechaInicio = fechas(1)
            resultado.FechaFin = fechas(2)
        ElseIf fechas.Count = 2 Then
            resultado.FechaInicio = fechas(0)
            resultado.FechaFin = fechas(1)
        ElseIf fechas.Count = 1 Then
            resultado.FechaInicio = fechas(0)
            resultado.FechaFin = fechas(0)
        End If
    End Sub

    Private Function ExtraerDiasFlexible(texto As String, fechaInicio As Date, fechaFin As Date) As Integer
        If String.IsNullOrEmpty(texto) Then Return 0

        ' Buscar días totales
        Dim patronDias As String() = {
        "D[ií]as\s+Totales\s*[:.]?\s*(\d+)",
        "D[ií]as\s+a\s+Pagar\s*[:.]?\s*(\d+)",
        "TOTAL\s+D[ií]as\s*[:.]?\s*(\d+)",
        "D[ií]as\s*[:.]?\s*(\d+)"
    }

        For Each patron In patronDias
            Dim match = System.Text.RegularExpressions.Regex.Match(texto, patron,
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            If match.Success Then
                Return CInt(match.Groups(1).Value)
            End If
        Next

        ' Si no se encuentra, calcular desde fechas
        If fechaInicio <> Date.MinValue AndAlso fechaFin <> Date.MinValue Then
            Return (fechaFin - fechaInicio).Days + 1
        End If

        Return 0
    End Function

    Private Function ExtraerDiagnosticoFlexible(texto As String) As String
        If String.IsNullOrEmpty(texto) Then Return ""

        Dim patrones As String() = {
        "Diagn[oó]stico\s+principal\s*[:.]?\s*([A-Z0-9]{3,5})",
        "D[ií]agn[oó]stico\s+relacionado\s*[:.]?\s*([A-Z0-9]{3,5})",
        "DIAG\s*[:.]?\s*([A-Z0-9]{3,5})",
        "CIE[- ]?\s*[:.]?\s*([A-Z0-9]{3,5})",
        "C[oó]digo\s*[:.]?\s*([A-Z0-9]{3,5})",
        "([A-Z][0-9]{2,3})"
    }

        For Each patron In patrones
            Dim match = System.Text.RegularExpressions.Regex.Match(texto, patron,
            System.Text.RegularExpressions.RegexOptions.IgnoreCase Or
            System.Text.RegularExpressions.RegexOptions.Multiline)

            If match.Success Then
                Dim codigo As String = match.Groups(1).Value.Trim().ToUpper()
                ' Validar formato CIE
                If System.Text.RegularExpressions.Regex.IsMatch(codigo, "^[A-Z][0-9]{2,3}$") Then
                    Return codigo
                End If
            End If
        Next

        Return ""
    End Function



    ''' <summary>
    ''' Extrae fecha del texto con patrones mejorados
    ''' </summary>
    Private Function ExtraerFechaDelTexto(texto As String, esInicio As Boolean) As Date
        If String.IsNullOrEmpty(texto) Then Return Date.MinValue

        ' Buscar patrones de fecha comunes
        Dim patrones As String() = {
        "FECHA\s+INICIO\s*:?\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})",
        "FECHA\s+FIN\s*:?\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})",
        "FECHA\s+INICIAL\s*:?\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})",
        "FECHA\s+FINAL\s*:?\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})",
        "Fecha\s+de\s+inicio\s*:?\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})",
        "Vigencia:\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})\s*-\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})",
        "DESDE:\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})\s*HASTA:\s*(\d{1,2})[/-](\d{1,2})[/-](\d{4})"
    }

        For Each patron In patrones
            Dim match = System.Text.RegularExpressions.Regex.Match(texto, patron, System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            If match.Success Then
                If patron.Contains("Vigencia:") OrElse patron.Contains("DESDE:") Then
                    ' Formato con rango
                    Dim diaIni = CInt(match.Groups(1).Value)
                    Dim mesIni = CInt(match.Groups(2).Value)
                    Dim anioIni = CInt(match.Groups(3).Value)
                    Dim diaFin = CInt(match.Groups(4).Value)
                    Dim mesFin = CInt(match.Groups(5).Value)
                    Dim anioFin = CInt(match.Groups(6).Value)

                    If esInicio Then
                        Return New Date(anioIni, mesIni, diaIni)
                    Else
                        Return New Date(anioFin, mesFin, diaFin)
                    End If
                Else
                    ' Formato de fecha única
                    Dim dia = CInt(match.Groups(1).Value)
                    Dim mes = CInt(match.Groups(2).Value)
                    Dim anio = CInt(match.Groups(3).Value)
                    Return New Date(anio, mes, dia)
                End If
            End If
        Next

        Return Date.MinValue
    End Function


    ''' <summary>
    ''' Busca cédula en texto - MÁS RÁPIDO (sin Regex)
    ''' </summary>
    Private Function BuscarCedulaEnTextoRapido(texto As String) As String
        If String.IsNullOrEmpty(texto) Then Return ""

        ' Palabras clave en orden de prioridad
        Dim palabrasClave As String() = {"CÉDULA", "CEDULA", "IDENTIFICACIÓN", "IDENTIFICACION", "CC", "C.C.", "No."}

        Dim mejorNumero As String = ""
        Dim minDistancia As Integer = Integer.MaxValue

        For Each palabra In palabrasClave
            Dim idx = texto.IndexOf(palabra, StringComparison.OrdinalIgnoreCase)
            If idx >= 0 Then
                ' Buscar números después de la palabra
                Dim inicio = idx + palabra.Length
                Dim fin = Math.Min(inicio + 40, texto.Length)

                Dim numStr As String = ""
                For i As Integer = inicio To fin - 1
                    If Char.IsDigit(texto(i)) Then
                        numStr &= texto(i)
                    ElseIf numStr.Length > 0 Then
                        Exit For
                    End If
                Next

                ' Validar que sea una cédula válida
                If EsCedulaValida(numStr) Then
                    If mejorNumero = "" OrElse idx < minDistancia Then
                        mejorNumero = numStr
                        minDistancia = idx
                    End If
                End If
            End If
        Next

        ' Si no se encontró con palabras clave, buscar cualquier número
        If String.IsNullOrEmpty(mejorNumero) Then
            mejorNumero = BuscarNumeroEnTextoRapido(texto)
            ' Validar el número encontrado
            If Not EsCedulaValida(mejorNumero) Then
                mejorNumero = ""
            End If
        End If

        Return mejorNumero
    End Function
    ''' <summary>
    ''' Busca cualquier número de 7-12 dígitos en texto - SIN REGEX
    ''' </summary>
    Private Function BuscarNumeroEnTextoRapido(texto As String) As String
        Dim numActual As String = ""
        Dim mejorNumero As String = ""

        For Each c As Char In texto
            If Char.IsDigit(c) Then
                numActual &= c
            Else
                If numActual.Length >= 7 AndAlso numActual.Length <= 12 Then
                    ' Verificar que no sea una fecha
                    If Not EsFechaEvidente(numActual) Then
                        If mejorNumero = "" OrElse numActual.Length >= 8 Then
                            mejorNumero = numActual
                        End If
                    End If
                End If
                numActual = ""
            End If
        Next

        ' Verificar al final
        If numActual.Length >= 7 AndAlso numActual.Length <= 12 Then
            If Not EsFechaEvidente(numActual) Then
                If mejorNumero = "" OrElse numActual.Length >= 8 Then
                    mejorNumero = numActual
                End If
            End If
        End If

        Return mejorNumero
    End Function
    ''' <summary>
    ''' Extrae fecha del texto - RÁPIDO (solo patrones comunes)
    ''' </summary>
    Private Function ExtraerFechaRapida(texto As String, esInicio As Boolean) As Date
        If String.IsNullOrEmpty(texto) Then Return Date.MinValue

        Dim palabraClave As String = If(esInicio, "INICIO", "FIN")
        Dim idx = texto.IndexOf(palabraClave, StringComparison.OrdinalIgnoreCase)

        If idx < 0 Then
            palabraClave = If(esInicio, "DESDE", "HASTA")
            idx = texto.IndexOf(palabraClave, StringComparison.OrdinalIgnoreCase)
        End If

        If idx >= 0 Then
            ' Buscar fecha en los siguientes 60 caracteres
            Dim inicio = idx + palabraClave.Length
            Dim fin = Math.Min(inicio + 60, texto.Length)
            Dim subTexto = texto.Substring(inicio, fin - inicio)

            ' Buscar fecha en formato dd/mm/yyyy o dd-mm-yyyy
            Dim fecha As Date = ExtraerFechaFormatoRapido(subTexto)
            If fecha <> Date.MinValue Then Return fecha

            ' Buscar fecha en formato "dd de MES de yyyy"
            fecha = ExtraerFechaTextoRapido(subTexto)
            If fecha <> Date.MinValue Then Return fecha
        End If

        Return Date.MinValue
    End Function


    Private Function ExtraerFechaFormatoRapido(texto As String) As Date
        Dim numeros As New List(Of String)()
        Dim numActual As String = ""

        For Each c As Char In texto
            If Char.IsDigit(c) Then
                numActual &= c
            ElseIf numActual.Length > 0 Then
                numeros.Add(numActual)
                numActual = ""
            End If
        Next
        If numActual.Length > 0 Then numeros.Add(numActual)

        For i = 0 To numeros.Count - 3
            Dim d1 = numeros(i)
            Dim d2 = numeros(i + 1)
            Dim d3 = numeros(i + 2)

            ' dd/mm/yyyy
            If d1.Length <= 2 AndAlso d2.Length <= 2 AndAlso d3.Length = 4 Then
                Dim fecha As Date
                If Date.TryParseExact($"{d1}/{d2}/{d3}", "dd/MM/yyyy", Nothing, Globalization.DateTimeStyles.None, fecha) Then
                    Return fecha
                End If
                If Date.TryParseExact($"{d1}/{d2}/{d3}", "d/M/yyyy", Nothing, Globalization.DateTimeStyles.None, fecha) Then
                    Return fecha
                End If
            End If

            ' yyyy/mm/dd
            If d1.Length = 4 AndAlso d2.Length <= 2 AndAlso d3.Length <= 2 Then
                Dim fecha As Date
                If Date.TryParseExact($"{d1}/{d2}/{d3}", "yyyy/MM/dd", Nothing, Globalization.DateTimeStyles.None, fecha) Then
                    Return fecha
                End If
            End If
        Next

        Return Date.MinValue
    End Function


    Private Function ExtraerFechaTextoRapido(texto As String) As Date
        Dim meses As String() = {"ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
                              "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"}

        For i = 0 To meses.Length - 1
            Dim idx = texto.IndexOf(meses(i), StringComparison.OrdinalIgnoreCase)
            If idx >= 0 Then
                Dim dia As Integer = 0
                Dim pos = idx - 1
                Dim numStr As String = ""
                While pos >= 0 AndAlso Char.IsDigit(texto(pos))
                    numStr = texto(pos) & numStr
                    pos -= 1
                End While
                Integer.TryParse(numStr, dia)

                Dim anio As Integer = 0
                Dim despues = texto.Substring(idx + meses(i).Length)
                For Each c As Char In despues
                    If Char.IsDigit(c) Then
                        anio = anio * 10 + Val(c)
                    ElseIf anio > 0 Then
                        Exit For
                    End If
                Next

                If dia > 0 AndAlso anio > 0 Then
                    Try
                        Return New Date(anio, i + 1, dia)
                    Catch
                    End Try
                End If
            End If
        Next

        Return Date.MinValue
    End Function

    Private Function ExtraerTextoPrimeraPagina(pdfBytes As Byte()) As String
        Try
            Using ms As New MemoryStream(pdfBytes)
                Using pdfDoc As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(ms)
                    If pdfDoc.GetPages().Count > 0 Then
                        Return pdfDoc.GetPages()(0).Text
                    End If
                End Using
            End Using
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error extrayendo primera página: {ex.Message}")
            Return ""
        End Try
    End Function


    Private Function ExtraerTextoPDFRapido(pdfBytes As Byte(), maxPages As Integer) As String
        Dim textoCompleto As New System.Text.StringBuilder()

        Try
            Using ms As New MemoryStream(pdfBytes)
                Using pdfDoc As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(ms)
                    Dim totalPages = Math.Min(maxPages, pdfDoc.GetPages().Count)

                    ' Procesar páginas en paralelo
                    Dim pageTexts(totalPages - 1) As String
                    Parallel.For(0, totalPages, Sub(i)
                                                    Try
                                                        pageTexts(i) = pdfDoc.GetPages()(i).Text
                                                    Catch
                                                        pageTexts(i) = ""
                                                    End Try
                                                End Sub)

                    For i = 0 To totalPages - 1
                        If Not String.IsNullOrEmpty(pageTexts(i)) Then
                            textoCompleto.AppendLine(pageTexts(i))
                        End If
                    Next
                End Using
            End Using
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error extraiendo texto: {ex.Message}")
        End Try

        Return textoCompleto.ToString()
    End Function

    Private Function ExtraerTextoDeImagenPDF(pdfBytes As Byte()) As String
        Return ""
    End Function

    Private Function ExtraerTextoCompletoPDFConOCR(pdfBytes As Byte()) As String
        Return ExtraerTextoPDFRapido(pdfBytes, 3)
    End Function


    Private Function ExtraerTextoConOCRTotal(pdfBytes As Byte()) As String
        Dim textoTotal As New System.Text.StringBuilder()

        Try
            Using ms As New MemoryStream(pdfBytes)
                Using pdfDoc As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(ms)
                    Dim maxPages = Math.Min(2, pdfDoc.GetPages().Count)

                    For i = 0 To maxPages - 1
                        Try
                            Dim page = pdfDoc.GetPages()(i)
                            Dim textoOCR = ExtraerTextoConOCR(page)
                            If Not String.IsNullOrWhiteSpace(textoOCR) Then
                                textoTotal.AppendLine(textoOCR)
                            End If
                        Catch ex As Exception
                            System.Diagnostics.Debug.WriteLine($"Error OCR en página {i}: {ex.Message}")
                        End Try
                    Next
                End Using
            End Using
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error en OCR total: {ex.Message}")
        End Try

        Return textoTotal.ToString()
    End Function


    Private Function ExtraerNumeroDelTextoPDF(pdfBytes As Byte()) As String
        Try
            Dim texto As String = ExtraerTextoPDFRapido(pdfBytes, 3)
            Return BuscarNumeroIdentificacionEnTexto(texto)
        Catch
            Return ""
        End Try
    End Function

    Private Function BuscarNumeroIdentificacionEnTexto(texto As String) As String
        If String.IsNullOrEmpty(texto) Then Return ""

        Dim palabrasClave As String() = {"CÉDULA", "CEDULA", "IDENTIFICACIÓN", "IDENTIFICACION", "CC", "C.C.", "No."}
        For Each palabra In palabrasClave
            Dim idx = texto.IndexOf(palabra, StringComparison.OrdinalIgnoreCase)
            If idx >= 0 Then
                Dim inicio = idx + palabra.Length
                Dim fin = Math.Min(inicio + 30, texto.Length)
                Dim subTexto = texto.Substring(inicio, fin - inicio)
                Dim numStr As String = ""
                For Each c As Char In subTexto
                    If Char.IsDigit(c) Then
                        numStr &= c
                    ElseIf numStr.Length > 0 Then
                        Exit For
                    End If
                Next

                If numStr.Length >= 8 AndAlso numStr.Length <= 12 Then
                    Return numStr
                End If
            End If
        Next
        Dim numActual As String = ""
        For Each c As Char In texto
            If Char.IsDigit(c) Then
                numActual &= c
            Else
                If numActual.Length >= 8 AndAlso numActual.Length <= 12 Then
                    Return numActual
                End If
                numActual = ""
            End If
        Next
        Return ""
    End Function
    Private Function ExtraerFechaInicioDelTexto(texto As String) As Date
        Return ExtraerFechaDelTextoGenerico(texto, True)
    End Function

    Private Function ExtraerFechaFinDelTexto(texto As String) As Date
        Return ExtraerFechaDelTextoGenerico(texto, False)
    End Function

    Private Function ExtraerFechaDelTextoGenerico(texto As String, esInicio As Boolean) As Date
        If String.IsNullOrEmpty(texto) Then Return Date.MinValue

        Dim palabraClave As String = If(esInicio, "INICIO", "FIN")
        Dim idx = texto.IndexOf(palabraClave, StringComparison.OrdinalIgnoreCase)

        If idx < 0 Then
            palabraClave = If(esInicio, "DESDE", "HASTA")
            idx = texto.IndexOf(palabraClave, StringComparison.OrdinalIgnoreCase)
        End If

        If idx >= 0 Then
            Dim inicio = idx + palabraClave.Length
            Dim fin = Math.Min(inicio + 50, texto.Length)
            Dim subTexto = texto.Substring(inicio, fin - inicio)

            ' Buscar fecha en formato dd/mm/yyyy
            Dim fecha As Date = ExtraerFechaDeSubtexto(subTexto)
            If fecha <> Date.MinValue Then Return fecha
        End If

        Return Date.MinValue
    End Function

    Private Function ProcesarImagenConOCR(image As Bitmap) As String
        Return ""
    End Function


    Private Sub RenombrarPDFEnAzure(fileClient As ShareFileClient, dirClient As ShareDirectoryClient, nombreOriginal As String, nuevoNombre As String)
        Try
            ' Descargar el PDF actual
            Dim pdfBytes As Byte() = DescargarPDFAzure(fileClient)

            ' Crear el nuevo archivo
            Dim nuevoFileClient = dirClient.GetFileClient(nuevoNombre)
            Using ms As New MemoryStream(pdfBytes)
                nuevoFileClient.Create(ms.Length)
                ms.Position = 0

                ' Subir en bloques de 4MB
                Dim blockSize As Integer = 4 * 1024 * 1024
                Dim buffer(blockSize - 1) As Byte
                Dim bytesRead As Integer
                Dim offset As Long = 0

                Do
                    bytesRead = ms.Read(buffer, 0, blockSize)
                    If bytesRead > 0 Then
                        Using chunkStream As New MemoryStream(buffer, 0, bytesRead)
                            nuevoFileClient.UploadRange(New HttpRange(offset, bytesRead), chunkStream)
                        End Using
                        offset += bytesRead
                    End If
                Loop While bytesRead > 0
            End Using
            fileClient.Delete()

            System.Diagnostics.Debug.WriteLine($"    Renombrado: {nombreOriginal} → {nuevoNombre}")

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"    Error renombrando: {ex.Message}")
        End Try
    End Sub


    Private Sub MoverAPendientes(fileClient As ShareFileClient, nombreArchivo As String, fechaMod As Date)
        Try
            Dim fechaCarpeta As String = fechaMod.ToString("yyyyMMdd")
            Dim rutaPendientes As String = $"PROCESOS_RADICACION/800139545/{fechaCarpeta}/PENDIENTES"
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dirPendientes As ShareDirectoryClient = share.GetDirectoryClient(rutaPendientes)
            If Not dirPendientes.Exists().Value Then
                dirPendientes.Create()
            End If
            Dim pdfBytes As Byte() = DescargarPDFAzure(fileClient)
            Dim timestamp As String = DateTime.Now.ToString("yyyyMMddHHmmssfff")
            Dim nombreBase As String = Path.GetFileNameWithoutExtension(nombreArchivo)
            Dim nuevoNombre As String = $"PEND_{timestamp}_{nombreBase}.pdf"

            Dim nuevoFileClient = dirPendientes.GetFileClient(nuevoNombre)
            Using ms As New MemoryStream(pdfBytes)
                nuevoFileClient.Create(ms.Length)
                ms.Position = 0

                Dim blockSize As Integer = 4 * 1024 * 1024
                Dim buffer(blockSize - 1) As Byte
                Dim bytesRead As Integer
                Dim offset As Long = 0

                Do
                    bytesRead = ms.Read(buffer, 0, blockSize)
                    If bytesRead > 0 Then
                        Using chunkStream As New MemoryStream(buffer, 0, bytesRead)
                            nuevoFileClient.UploadRange(New HttpRange(offset, bytesRead), chunkStream)
                        End Using
                        offset += bytesRead
                    End If
                Loop While bytesRead > 0
            End Using
            fileClient.Delete()

            System.Diagnostics.Debug.WriteLine($"    Movido a PENDIENTES: {nombreArchivo} → {nuevoNombre}")
            RegistrarLog($"PDF sin identificación movido a PENDIENTES: {nombreArchivo}", "WARNING", Session("usuario")?.ToString(), "MoverAPendientes", nombreArchivo)

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"    Error moviendo a pendientes: {ex.Message}")
        End Try
    End Sub
    Private Function ExtraerNumerosDelTexto(texto As String) As String
        Dim sb As New System.Text.StringBuilder()
        For Each c As Char In texto
            If Char.IsDigit(c) Then
                sb.Append(c)
            ElseIf sb.Length > 0 Then
                Exit For
            End If
        Next
        Return sb.ToString()
    End Function


    Private Function BuscarNumeroGenericoRapido(texto As String) As String
        Dim numeroActual As New System.Text.StringBuilder()
        Dim mejorNumero As String = ""

        For Each c As Char In texto
            If Char.IsDigit(c) Then
                numeroActual.Append(c)
            Else
                If numeroActual.Length >= 8 AndAlso numeroActual.Length <= 12 Then
                    Dim num = numeroActual.ToString()
                    If Not EsFechaEvidente(num) Then
                        Return num
                    End If
                End If
                numeroActual.Clear()
            End If
        Next
        If numeroActual.Length >= 8 AndAlso numeroActual.Length <= 12 Then
            Dim num = numeroActual.ToString()
            If Not EsFechaEvidente(num) Then
                Return num
            End If
        End If
        Return ""
    End Function

    Private Function ExtraerFechaDelTextoRapido(texto As String, esFechaInicio As Boolean) As Date
        If String.IsNullOrEmpty(texto) Then Return Date.MinValue
        Dim etiqueta As String = If(esFechaInicio, "INICIO", "FIN")
        Dim idx = texto.IndexOf(etiqueta, StringComparison.OrdinalIgnoreCase)
        If idx < 0 Then
            etiqueta = If(esFechaInicio, "DESDE", "HASTA")
            idx = texto.IndexOf(etiqueta, StringComparison.OrdinalIgnoreCase)
        End If
        If idx >= 0 Then
            Dim inicio = idx + etiqueta.Length
            Dim fin = Math.Min(inicio + 50, texto.Length)
            Dim subTexto = texto.Substring(inicio, fin - inicio)
            Dim fecha As Date = ExtraerFechaDeSubtexto(subTexto)
            If fecha <> Date.MinValue Then Return fecha

            fecha = ExtraerFechaTexto(subTexto)
            If fecha <> Date.MinValue Then Return fecha
        End If

        Return ExtraerFechaGenerica(texto)
    End Function


    Private Function ExtraerFechaDeSubtexto(texto As String) As Date
        Dim numeros As New List(Of String)()
        Dim sb As New System.Text.StringBuilder()

        For Each c As Char In texto
            If Char.IsDigit(c) Then
                sb.Append(c)
            ElseIf sb.Length > 0 Then
                numeros.Add(sb.ToString())
                sb.Clear()
            End If
        Next
        If sb.Length > 0 Then numeros.Add(sb.ToString())

        ' Buscar 3 números consecutivos que parezcan una fecha
        For i = 0 To numeros.Count - 3
            Dim d1 = numeros(i)
            Dim d2 = numeros(i + 1)
            Dim d3 = numeros(i + 2)

            Dim fecha As Date

            If d1.Length <= 2 AndAlso d2.Length <= 2 AndAlso d3.Length = 4 Then
                If Date.TryParseExact($"{d1}/{d2}/{d3}", "dd/MM/yyyy", Nothing, Globalization.DateTimeStyles.None, fecha) Then
                    Return fecha
                End If
                If Date.TryParseExact($"{d1}/{d2}/{d3}", "d/M/yyyy", Nothing, Globalization.DateTimeStyles.None, fecha) Then
                    Return fecha
                End If
            End If

            If d1.Length = 4 AndAlso d2.Length <= 2 AndAlso d3.Length <= 2 Then
                If Date.TryParseExact($"{d1}/{d2}/{d3}", "yyyy/MM/dd", Nothing, Globalization.DateTimeStyles.None, fecha) Then
                    Return fecha
                End If
            End If
        Next

        Return Date.MinValue
    End Function
    Private Function ExtraerFechaTexto(texto As String) As Date
        Dim meses As String() = {"ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
                              "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"}

        For i = 0 To meses.Length - 1
            Dim idx = texto.IndexOf(meses(i), StringComparison.OrdinalIgnoreCase)
            If idx >= 0 Then
                ' Buscar números antes y después
                Dim antes = texto.Substring(0, idx).TrimEnd()
                Dim despues = texto.Substring(idx + meses(i).Length).TrimStart()

                ' Extraer el día (número antes del mes)
                Dim dia As Integer = 0
                Dim pos = antes.LastIndexOfAny(New Char() {"0"c, "1"c, "2"c, "3"c, "4"c, "5"c, "6"c, "7"c, "8"c, "9"c})
                If pos >= 0 Then
                    Dim numStr = ""
                    While pos >= 0 AndAlso Char.IsDigit(antes(pos))
                        numStr = antes(pos) & numStr
                        pos -= 1
                    End While
                    Integer.TryParse(numStr, dia)
                End If

                ' Extraer el año (número después del mes)
                Dim anio As Integer = 0
                Dim nums = System.Text.RegularExpressions.Regex.Match(despues, "\d{4}")
                If nums.Success Then Integer.TryParse(nums.Value, anio)

                If dia > 0 AndAlso anio > 0 Then
                    Return New Date(anio, i + 1, dia)
                End If
            End If
        Next

        Return Date.MinValue
    End Function
    Private Function ExtraerDatosDelPDFConNombre(pdfBytes As Byte(), nombreArchivo As String, fechaPorDefecto As Date) As DatosPDF
        Dim resultado As New DatosPDF()

        Try
            ' ========== 1. EXTRAER NÚMERO DE IDENTIFICACIÓN (SOLO DEL NOMBRE) ==========
            resultado.NumeroIdentificacion = ExtraerNumeroIdentificacionDelPDF(pdfBytes, nombreArchivo)

            ' Si no se pudo extraer del nombre, intentar del PDF (solo texto, sin OCR)
            If String.IsNullOrEmpty(resultado.NumeroIdentificacion) Then
                resultado.NumeroIdentificacion = ExtraerNumeroDelTextoPDF(pdfBytes)
            End If

            ' ========== 2. EXTRAER FECHAS SOLO DEL NOMBRE DEL ARCHIVO ==========
            ExtraerFechasDelNombreArchivo(nombreArchivo, resultado)

            ' ========== 3. SI NO HAY FECHAS, USAR LA FECHA POR DEFECTO ==========
            If resultado.FechaInicio = Date.MinValue Then
                resultado.FechaInicio = fechaPorDefecto
                resultado.FechaFin = fechaPorDefecto
                resultado.Dias = 1
            ElseIf resultado.FechaFin = Date.MinValue Then
                resultado.FechaFin = resultado.FechaInicio
                resultado.Dias = 1
            Else
                resultado.Dias = (resultado.FechaFin - resultado.FechaInicio).Days + 1
                If resultado.Dias <= 0 Then resultado.Dias = 1
            End If

            ' ========== 4. DIAGNÓSTICO POR DEFECTO ==========
            resultado.Diagnostico = "9999"

            System.Diagnostics.Debug.WriteLine($"PDF procesado: {nombreArchivo}")
            System.Diagnostics.Debug.WriteLine($"  ID: {resultado.NumeroIdentificacion}")
            System.Diagnostics.Debug.WriteLine($"  Fechas: {resultado.FechaInicio:dd/MM/yyyy} - {resultado.FechaFin:dd/MM/yyyy}")
            System.Diagnostics.Debug.WriteLine($"  Días: {resultado.Dias}")

        Catch ex As Exception
            RegistrarLog($"Error extrayendo datos del PDF: {ex.Message}", "ERROR",
           Session("usuario"), "ExtraerDatosPDF", nombreArchivo)
            Return Nothing
        End Try

        Return resultado
    End Function
    Private Sub AcumularRegistro(noRadicacion As String, cedula As String, fechaSeleccionada As Date, fechaInicio As Date, fechaFin As Date, dias As Integer, diagnostico As String, feccau As Date, fechaCarga As Date, usuarioCarga As String)
        SyncLock _registrosPendientes
            _registrosPendientes.Add($"{noRadicacion}|{cedula}|{fechaSeleccionada:yyyy-MM-dd}|{fechaInicio:yyyy-MM-dd}|{fechaFin:yyyy-MM-dd}|{dias}|{diagnostico}|{feccau:yyyy-MM-dd}|{fechaCarga:yyyy-MM-dd}|{usuarioCarga}")
            If _registrosPendientes.Count >= 20 Then
                InsertarRegistrosBatch()
            End If
        End SyncLock
    End Sub
    Private Sub InsertarRegistrosBatch()
        If _registrosPendientes.Count = 0 Then Return

        Dim registros As List(Of String) = Nothing
        SyncLock _registrosPendientes
            registros = New List(Of String)(_registrosPendientes)
            _registrosPendientes.Clear()
        End SyncLock

        Try
            Using conn As New SqlClient.SqlConnection(databaseO)
                conn.Open()
                Using tran = conn.BeginTransaction()
                    Try
                        For Each registro In registros
                            Dim partes = registro.Split("|"c)
                            If partes.Length = 10 Then
                                Dim sql As String = "
                            INSERT INTO RADICACIONES_RESULTADO_CARGA 
                            (NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECRECEMP, FECHA_RECEPCION, 
                             FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, 
                             DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, 
                             TRAMITE, DOCUMENTO_ANEXO, TOTAL_DOCUMENTOS_ENTREGADOS, PRORGA, 
                             OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, 
                             TXTNUMINCEPS, FLGREL, FECCAU, VALINC, 
                             ESTADO_CARGA, FECUSUARIOCARGA, USUARIO_CARGA) 
                            VALUES 
                            (@noRad, '800139545', @cedula, @fecRecEmp, @fecRecepcion, 
                             @fecInicio, @fecFin, @dias, 
                             @diagnostico, 1, 1, 1, 
                             1, '1', 1, '1', 
                             '', '', '', '', '', 
                             '', 'S', @feccau, 1, 
                             'PENDIENTE', @fechaCarga, @usuario)"

                                Using cmd As New SqlClient.SqlCommand(sql, conn, tran)
                                    cmd.Parameters.AddWithValue("@noRad", partes(0))
                                    cmd.Parameters.AddWithValue("@cedula", partes(1))
                                    cmd.Parameters.AddWithValue("@fecRecEmp", DateTime.Parse(partes(2)))
                                    cmd.Parameters.AddWithValue("@fecRecepcion", DateTime.Parse(partes(2)))
                                    cmd.Parameters.AddWithValue("@fecInicio", DateTime.Parse(partes(3)))
                                    cmd.Parameters.AddWithValue("@fecFin", DateTime.Parse(partes(4)))
                                    cmd.Parameters.AddWithValue("@dias", CInt(partes(5)))
                                    cmd.Parameters.AddWithValue("@diagnostico", partes(6))
                                    cmd.Parameters.AddWithValue("@feccau", DateTime.Parse(partes(7)))
                                    cmd.Parameters.AddWithValue("@fechaCarga", DateTime.Parse(partes(8)))
                                    cmd.Parameters.AddWithValue("@usuario", partes(9))
                                    cmd.ExecuteNonQuery()
                                End Using
                            End If
                        Next
                        tran.Commit()
                        System.Diagnostics.Debug.WriteLine($" Insertados {registros.Count} registros en lote")
                    Catch
                        tran.Rollback()
                        Throw
                    End Try
                End Using
            End Using
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($" Error batch insert: {ex.Message}")
        End Try
    End Sub
    Private Sub InsertarRegistrosRestantes()
        InsertarRegistrosBatch()
    End Sub

    Private Class DatosPDF
        Public Property NumeroIdentificacion As String = ""
        Public Property FechaInicio As Date = Date.MinValue
        Public Property FechaFin As Date = Date.MinValue
        Public Property Dias As Integer = 0
        Public Property Diagnostico As String = ""
    End Class
    Private Function ExtraerDatosDelPDF(pdfBytes As Byte(), nombreArchivo As String, fechaPorDefecto As Date) As DatosPDF
        Dim resultado As New DatosPDF()

        Try
            ' 1. Extraer número de identificación del nombre del archivo
            resultado.NumeroIdentificacion = ExtraerNumeroIdentificacionDelPDF(pdfBytes, nombreArchivo)

            ' 2. Extraer texto completo del PDF (con OCR mejorado)
            Dim textoCompleto As String = ExtraerTextoCompletoPDFConOCR(pdfBytes)

            ' Si el texto es muy corto, intentar con método alternativo de imágenes
            If String.IsNullOrWhiteSpace(textoCompleto) OrElse textoCompleto.Length < 50 Then
                textoCompleto = ExtraerTextoDeImagenPDF(pdfBytes)
            End If

            If Not String.IsNullOrEmpty(textoCompleto) Then
                ' 3. Extraer fechas del texto con todos los patrones
                resultado.FechaInicio = ExtraerFechaInicioDelTexto(textoCompleto)
                resultado.FechaFin = ExtraerFechaFinDelTexto(textoCompleto)

                ' 4. Extraer diagnóstico
                resultado.Diagnostico = ExtraerDiagnosticoDelTexto(textoCompleto)
            End If

            ' 5. Si las fechas no se encontraron, intentar extraer del nombre del archivo
            If resultado.FechaInicio = Date.MinValue OrElse resultado.FechaFin = Date.MinValue Then
                ExtraerFechasDelNombreArchivo(nombreArchivo, resultado)
            End If
            ' 6. Si aún no hay fechas, usar la fecha por defecto
            If resultado.FechaInicio = Date.MinValue Then
                resultado.FechaInicio = fechaPorDefecto
                resultado.FechaFin = fechaPorDefecto
                resultado.Dias = 1
            ElseIf resultado.FechaFin = Date.MinValue Then
                resultado.FechaFin = resultado.FechaInicio
                resultado.Dias = 1
            Else
                resultado.Dias = (resultado.FechaFin - resultado.FechaInicio).Days + 1
            End If
            If String.IsNullOrEmpty(resultado.Diagnostico) Then
                resultado.Diagnostico = "9999"
            End If
            System.Diagnostics.Debug.WriteLine($"PDF procesado: {nombreArchivo}")
            System.Diagnostics.Debug.WriteLine($"  ID: {resultado.NumeroIdentificacion}")
            System.Diagnostics.Debug.WriteLine($"  Fechas: {resultado.FechaInicio:dd/MM/yyyy} - {resultado.FechaFin:dd/MM/yyyy}")
            System.Diagnostics.Debug.WriteLine($"  Días: {resultado.Dias}")
            System.Diagnostics.Debug.WriteLine($"  Diagnóstico: {resultado.Diagnostico}")
        Catch ex As Exception
            RegistrarLog($"Error extrayendo datos del PDF: {ex.Message}", "ERROR",
           Session("usuario"), "ExtraerDatosPDF", nombreArchivo)
            Return Nothing
        End Try
        Return resultado
    End Function
    Private Function ExtraerDiagnosticoDelTexto(texto As String) As String
        Dim patrones As String() = {
        "DIAGNOSTICO\s+PRINCIPAL\s*:?\s*([A-Z0-9]{3,5})",
        "DIAGN[ÓO]STICO\s+PRINCIPAL\s*:?\s*([A-Z0-9]{3,5})",
        "DIAGNOSTICO\s*:?\s*([A-Z0-9]{3,5})",
        "DIAG\s*:?\s*([A-Z0-9]{3,5})",
        "C[ÓO]DIGO\s*CIE\s*:?\s*([A-Z0-9]{3,5})",
        "CIE-?\s*:?\s*([A-Z0-9]{3,5})",
        "([A-Z]\d{2,3})(?=\s|$|\n|\.)"
    }
        For Each patron In patrones
            Dim match = System.Text.RegularExpressions.Regex.Match(texto, patron,
                    System.Text.RegularExpressions.RegexOptions.IgnoreCase Or
                    System.Text.RegularExpressions.RegexOptions.Multiline)
            If match.Success Then
                Dim diagnostico As String = match.Groups(1).Value.Trim().ToUpper()
                ' Validar que sea un código CIE válido (letra + 2-3 dígitos)
                If System.Text.RegularExpressions.Regex.IsMatch(diagnostico, "^[A-Z]\d{2,3}$") Then
                    System.Diagnostics.Debug.WriteLine($" Diagnóstico encontrado: {diagnostico}")
                    Return diagnostico
                End If
            End If
        Next
        System.Diagnostics.Debug.WriteLine(" No se encontró diagnóstico válido, usando 9999")
        Return "9999"
    End Function

    Private Function ExtraerDatosDelPDFUltraRapido(pdfBytes As Byte(), nombreArchivo As String, fechaPorDefecto As Date) As DatosPDF
        Dim resultado As New DatosPDF()
        Try
            resultado.NumeroIdentificacion = ExtraerNumeroDesdeNombreArchivo(nombreArchivo)
            ExtraerFechasDelNombreArchivo(nombreArchivo, resultado)
            If String.IsNullOrEmpty(resultado.NumeroIdentificacion) Then
                resultado.NumeroIdentificacion = "0"
            End If
            If resultado.FechaInicio = Date.MinValue Then
                resultado.FechaInicio = fechaPorDefecto
                resultado.FechaFin = fechaPorDefecto
                resultado.Dias = 1
            End If
            resultado.Diagnostico = "9999"
            System.Diagnostics.Debug.WriteLine($"⚡ PDF procesado (solo nombre): {nombreArchivo} - ID: {resultado.NumeroIdentificacion}")
            Return resultado
        Catch ex As Exception
            RegistrarLog($"Error: {ex.Message}", "ERROR", Session("usuario"), "ExtraerDatosPDF", nombreArchivo)
            Return Nothing
        End Try
    End Function
    Private Sub ProcesarPDFsDesdeAzureParalelo(fechaSeleccionada As Date, fechaCarpeta As String)
        Try
            Dim nit As String = "800139545"
            Dim rutaAzure As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}"
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(rutaAzure)
            If Not dirClient.Exists().Value Then
                MostrarError($"No existe la carpeta en Azure: {rutaAzure}")
                Return
            End If
            Dim todosLosPdfs As New List(Of (carpeta As String, archivo As ShareFileItem))
            For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                If item.IsDirectory Then
                    Dim subDirClient = dirClient.GetSubdirectoryClient(item.Name)
                    For Each pdfItem As ShareFileItem In subDirClient.GetFilesAndDirectories()
                        If Not pdfItem.IsDirectory AndAlso pdfItem.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                            todosLosPdfs.Add((item.Name, pdfItem))
                        End If
                    Next
                End If
            Next
            If todosLosPdfs.Count = 0 Then
                MostrarAdvertencia("No se encontraron PDFs para procesar.")
                Return
            End If
            System.Diagnostics.Debug.WriteLine($" Total PDFs a procesar: {todosLosPdfs.Count}")
            Dim registrosInsertados As Integer = 0
            Dim errores As New Concurrent.ConcurrentBag(Of String)
            Dim lockObj As New Object()
            Parallel.ForEach(todosLosPdfs, New ParallelOptions() With {.MaxDegreeOfParallelism = 10},
            Sub(pdfInfo)
                Try
                    Dim numeroIdent As String = pdfInfo.carpeta
                    Dim pdfItem = pdfInfo.archivo
                    Dim subDirClient = dirClient.GetSubdirectoryClient(numeroIdent)
                    Dim fileClient = subDirClient.GetFileClient(pdfItem.Name)
                    Dim pdfBytes As Byte() = DescargarPDFAzure(fileClient)
                    Dim datosPDF As DatosPDF = ExtraerDatosDelPDFUltraRapido(pdfBytes, pdfItem.Name, fechaSeleccionada)
                    If datosPDF Is Nothing Then
                        errores.Add($"No se pudieron extraer datos de: {pdfItem.Name}")
                        Return
                    End If
                    If datosPDF.NumeroIdentificacion = "0" Then
                        MoverAPendientes(fileClient, pdfItem.Name, fechaSeleccionada)
                        Return
                    End If
                    Dim fechaRadicacion As String = datosPDF.FechaInicio.ToString("ddMMyy")
                    Dim ultimos4 As String = If(datosPDF.NumeroIdentificacion.Length >= 4,
                        datosPDF.NumeroIdentificacion.Substring(datosPDF.NumeroIdentificacion.Length - 4),
                        datosPDF.NumeroIdentificacion).TrimStart("0"c)
                    If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                    Dim noRadicacion As String = $"{ultimos4}{fechaRadicacion}"
                    Dim nuevoNombrePDF As String = $"{noRadicacion}.pdf"
                    If pdfItem.Name.ToLower() <> nuevoNombrePDF.ToLower() Then
                        RenombrarPDFEnAzure(fileClient, subDirClient, pdfItem.Name, nuevoNombrePDF)
                    End If
                    Dim feccau As Date = ObtenerFechaFECCAUSai(fechaSeleccionada)
                    Dim diagnostico As String = If(String.IsNullOrEmpty(datosPDF.Diagnostico), "9999", datosPDF.Diagnostico)
                    AcumularRegistro(noRadicacion, datosPDF.NumeroIdentificacion, fechaSeleccionada,
                                    datosPDF.FechaInicio, datosPDF.FechaFin, datosPDF.Dias,
                                    diagnostico, feccau, Date.Today, Session("usuario")?.ToString())

                    Interlocked.Increment(registrosInsertados)
                Catch ex As Exception
                    errores.Add($"Error procesando {pdfInfo.archivo.Name}: {ex.Message}")
                End Try
            End Sub)
            InsertarRegistrosRestantes()
            CargarGridFormularios(fechaSeleccionada, fechaSeleccionada, nit)
            MostrarBotones()
            Dim mensaje As String = $" PROCESADO EN PARALELO: {registrosInsertados} registros en {todosLosPdfs.Count} PDFs"
            If errores.Count > 0 Then
                mensaje &= $"<br/>Errores: {String.Join("<br/>", errores.Take(5))}"
                MostrarAdvertencia(mensaje)
            Else
                MostrarExito(mensaje)
            End If
        Catch ex As Exception
            MostrarError($"Error procesando PDFs: {ex.Message}")
        End Try
    End Sub
    Private Sub SubirBytesAzureDirecto(pdfBytes As Byte(), nombreArchivo As String, azurePath As String)
        Try
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim partes As String() = azurePath.Split("/"c)
            Dim rutaAcum As String = ""
            For Each parte In partes
                If String.IsNullOrEmpty(parte) Then Continue For
                rutaAcum = If(String.IsNullOrEmpty(rutaAcum), parte, rutaAcum & "/" & parte)
                Dim dir = share.GetDirectoryClient(rutaAcum)
                If Not dir.Exists().Value Then dir.Create()
            Next
            Dim dirClient = share.GetDirectoryClient(azurePath)
            Dim fileClient = dirClient.GetFileClient(nombreArchivo)
            Using ms As New MemoryStream(pdfBytes)
                fileClient.Create(ms.Length)
                ms.Position = 0
                fileClient.UploadRange(New HttpRange(0, ms.Length), ms)
            End Using
        Catch ex As Exception
            RegistrarLog($"Error subiendo a Azure: {ex.Message}", "ERROR", Session("usuario"), "SubirAzure", nombreArchivo)
        End Try
    End Sub
    Private Function ConvertirMesAbreviaturaANumero(mesAbrev As String) As Integer
        Dim meses As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase) From {
        {"ENE", 1}, {"FEB", 2}, {"MAR", 3}, {"ABR", 4},
        {"MAY", 5}, {"JUN", 6}, {"JUL", 7}, {"AGO", 8},
        {"SEP", 9}, {"OCT", 10}, {"NOV", 11}, {"DIC", 12},
        {"ENERO", 1}, {"FEBRERO", 2}, {"MARZO", 3}, {"ABRIL", 4},
        {"MAYO", 5}, {"JUNIO", 6}, {"JULIO", 7}, {"AGOSTO", 8},
        {"SEPTIEMBRE", 9}, {"OCTUBRE", 10}, {"NOVIEMBRE", 11}, {"DICIEMBRE", 12}
    }
        If meses.ContainsKey(mesAbrev) Then
            Return meses(mesAbrev)
        End If
        Return 0
    End Function

    Private Function ConvertirMesTextoANumero(mesTexto As String) As Integer
        Dim meses As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase) From {
        {"ENERO", 1}, {"FEBRERO", 2}, {"MARZO", 3}, {"ABRIL", 4},
        {"MAYO", 5}, {"JUNIO", 6}, {"JULIO", 7}, {"AGOSTO", 8},
        {"SEPTIEMBRE", 9}, {"OCTUBRE", 10}, {"NOVIEMBRE", 11}, {"DICIEMBRE", 12}
    }
        Dim abreviaturas As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase) From {
        {"ENE", 1}, {"FEB", 2}, {"MAR", 3}, {"ABR", 4},
        {"MAY", 5}, {"JUN", 6}, {"JUL", 7}, {"AGO", 8},
        {"SEP", 9}, {"OCT", 10}, {"NOV", 11}, {"DIC", 12}
    }
        If meses.ContainsKey(mesTexto) Then
            Return meses(mesTexto)
        End If
        If abreviaturas.ContainsKey(mesTexto) Then
            Return abreviaturas(mesTexto)
        End If
        Return 0
    End Function
    Private Sub ExtraerFechasDelNombreArchivo(nombreArchivo As String, datos As DatosPDF)
        Try
            Dim nombreSinExt As String = Path.GetFileNameWithoutExtension(nombreArchivo)
            Dim anioActual As Integer = DateTime.Now.Year

            Dim idxIni = nombreSinExt.IndexOf("(")
            Dim idxFin = nombreSinExt.IndexOf(")")
            If idxIni >= 0 AndAlso idxFin > idxIni Then
                Dim fechaStr = nombreSinExt.Substring(idxIni + 1, idxFin - idxIni - 1)
                Dim partes = fechaStr.Split("-"c, "/"c)
                If partes.Length = 3 Then
                    Dim dia = CInt(partes(0))
                    Dim mes = CInt(partes(1))
                    Dim anio = CInt(partes(2))
                    If anio >= 1900 AndAlso anio <= 2100 Then
                        datos.FechaInicio = New Date(anio, mes, dia)
                        datos.FechaFin = datos.FechaInicio
                        System.Diagnostics.Debug.WriteLine($"    Fecha encontrada (formato parentesis): {datos.FechaInicio:dd/MM/yyyy}")
                        Return
                    End If
                End If
            End If

            Dim patron6Digitos = System.Text.RegularExpressions.Regex.Match(nombreSinExt, "(\d{2})(\d{2})(\d{2})-(\d{2})(\d{2})(\d{2})")
            If patron6Digitos.Success Then
                Dim diaIni = CInt(patron6Digitos.Groups(1).Value)
                Dim mesIni = CInt(patron6Digitos.Groups(2).Value)
                Dim anioIni = CInt(patron6Digitos.Groups(3).Value)
                Dim diaFin = CInt(patron6Digitos.Groups(4).Value)
                Dim mesFin = CInt(patron6Digitos.Groups(5).Value)
                Dim anioFin = CInt(patron6Digitos.Groups(6).Value)

                Dim anioCompletoIni = If(anioIni >= 50, 1900 + anioIni, 2000 + anioIni)
                Dim anioCompletoFin = If(anioFin >= 50, 1900 + anioFin, 2000 + anioFin)

                datos.FechaInicio = New Date(anioCompletoIni, mesIni, diaIni)
                datos.FechaFin = New Date(anioCompletoFin, mesFin, diaFin)
                System.Diagnostics.Debug.WriteLine($"   Fechas encontradas (formato ddMMyy-ddMMyy): {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                Return
            End If

            Dim patronRango As New System.Text.RegularExpressions.Regex(
            "(\d+)-(\d+)\s*([A-Za-z]{3,4})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim matchRango = patronRango.Match(nombreSinExt)
            If matchRango.Success Then
                Dim diaIni = CInt(matchRango.Groups(1).Value)
                Dim diaFin = CInt(matchRango.Groups(2).Value)
                Dim mesTexto = matchRango.Groups(3).Value.ToUpper()
                Dim mesNumero = ConvertirMesAbreviaturaANumero(mesTexto)

                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anioActual, mesNumero, diaIni)
                    datos.FechaFin = New Date(anioActual, mesNumero, diaFin)
                    System.Diagnostics.Debug.WriteLine($"    Fechas encontradas (formato d-dMes): {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                    Return
                End If
            End If

            Dim patronY As New System.Text.RegularExpressions.Regex(
            "(\d{1,2})\s+Y\s+(\d{1,2})\s+([A-Za-z]{3,4})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim matchY = patronY.Match(nombreSinExt)
            If matchY.Success Then
                Dim diaIni = CInt(matchY.Groups(1).Value)
                Dim diaFin = CInt(matchY.Groups(2).Value)
                Dim mesTexto = matchY.Groups(3).Value.ToUpper()
                Dim mesNumero = ConvertirMesAbreviaturaANumero(mesTexto)

                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anioActual, mesNumero, diaIni)
                    datos.FechaFin = New Date(anioActual, mesNumero, diaFin)
                    System.Diagnostics.Debug.WriteLine($"    Fechas encontradas (formato d Y d Mes): {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                    Return
                End If
            End If
            Dim patronGuionEspacio As New System.Text.RegularExpressions.Regex(
            "(\d{1,2})-(\d{1,2})\s+([A-Za-z]{3,4})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim matchGuionEspacio = patronGuionEspacio.Match(nombreSinExt)
            If matchGuionEspacio.Success Then
                Dim diaIni = CInt(matchGuionEspacio.Groups(1).Value)
                Dim diaFin = CInt(matchGuionEspacio.Groups(2).Value)
                Dim mesTexto = matchGuionEspacio.Groups(3).Value.ToUpper()
                Dim mesNumero = ConvertirMesAbreviaturaANumero(mesTexto)

                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anioActual, mesNumero, diaIni)
                    datos.FechaFin = New Date(anioActual, mesNumero, diaFin)
                    System.Diagnostics.Debug.WriteLine($"    Fechas encontradas (formato d-d Mes): {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                    Return
                End If
            End If
            Dim patronISO = System.Text.RegularExpressions.Regex.Match(nombreSinExt, "(\d{2})-(\d{2})-(\d{4})")
            If patronISO.Success Then
                Dim dia = CInt(patronISO.Groups(1).Value)
                Dim mes = CInt(patronISO.Groups(2).Value)
                Dim anio = CInt(patronISO.Groups(3).Value)
                If anio >= 1900 AndAlso anio <= 2100 AndAlso mes >= 1 AndAlso mes <= 12 Then
                    datos.FechaInicio = New Date(anio, mes, dia)
                    datos.FechaFin = datos.FechaInicio
                    System.Diagnostics.Debug.WriteLine($"   Fecha encontrada (formato dd-mm-aaaa): {datos.FechaInicio:dd/MM/yyyy}")
                    Return
                End If
            End If
            Dim patronBarra = System.Text.RegularExpressions.Regex.Match(nombreSinExt, "(\d{2})/(\d{2})/(\d{4})")
            If patronBarra.Success Then
                Dim dia = CInt(patronBarra.Groups(1).Value)
                Dim mes = CInt(patronBarra.Groups(2).Value)
                Dim anio = CInt(patronBarra.Groups(3).Value)
                If anio >= 1900 AndAlso anio <= 2100 AndAlso mes >= 1 AndAlso mes <= 12 Then
                    datos.FechaInicio = New Date(anio, mes, dia)
                    datos.FechaFin = datos.FechaInicio
                    System.Diagnostics.Debug.WriteLine($"    Fecha encontrada (formato dd/mm/aaaa): {datos.FechaInicio:dd/MM/yyyy}")
                    Return
                End If
            End If
            Dim patronDel As New System.Text.RegularExpressions.Regex(
            "DEL\s+(\d{1,2})\s+(\d{1,2})\s+DE\s+([A-Za-záéíóúñ]+)\s+DE\s+(\d{4})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim matchDel = patronDel.Match(nombreSinExt)
            If matchDel.Success Then
                Dim diaIni = CInt(matchDel.Groups(1).Value)
                Dim diaFin = CInt(matchDel.Groups(2).Value)
                Dim mesTexto = matchDel.Groups(3).Value.ToUpper()
                Dim anio = CInt(matchDel.Groups(4).Value)
                Dim mesNumero = ConvertirMesTextoANumero(mesTexto)
                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anio, mesNumero, diaIni)
                    datos.FechaFin = New Date(anio, mesNumero, diaFin)
                    System.Diagnostics.Debug.WriteLine($"    Fechas encontradas (formato DEL): {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                    Return
                End If
            End If
            Dim patronAl As New System.Text.RegularExpressions.Regex(
            "(\d{1,2})\s+AL\s+(\d{1,2})\s+([A-Za-z]{3,4})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim matchAl = patronAl.Match(nombreSinExt)
            If matchAl.Success Then
                Dim diaIni = CInt(matchAl.Groups(1).Value)
                Dim diaFin = CInt(matchAl.Groups(2).Value)
                Dim mesTexto = matchAl.Groups(3).Value.ToUpper()
                Dim mesNumero = ConvertirMesAbreviaturaANumero(mesTexto)
                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anioActual, mesNumero, diaIni)
                    datos.FechaFin = New Date(anioActual, mesNumero, diaFin)
                    System.Diagnostics.Debug.WriteLine($"    Fechas encontradas (formato AL): {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                    Return
                End If
            End If
            Dim patronMesJunto As New System.Text.RegularExpressions.Regex(
            "(\d{1,2})-(\d{1,2})([A-Za-z]{3,4})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim matchMesJunto = patronMesJunto.Match(nombreSinExt)
            If matchMesJunto.Success Then
                Dim diaIni = CInt(matchMesJunto.Groups(1).Value)
                Dim diaFin = CInt(matchMesJunto.Groups(2).Value)
                Dim mesTexto = matchMesJunto.Groups(3).Value.ToUpper()
                Dim mesNumero = ConvertirMesAbreviaturaANumero(mesTexto)
                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anioActual, mesNumero, diaIni)
                    datos.FechaFin = New Date(anioActual, mesNumero, diaFin)
                    System.Diagnostics.Debug.WriteLine($"  Fechas encontradas (formato 18-19MAR): {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                    Return
                End If
            End If
            Dim patronDiaSuelto As New System.Text.RegularExpressions.Regex(
            "(\d{1,2})\s+([A-Za-z]{3,4})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim matchDiaSuelto = patronDiaSuelto.Match(nombreSinExt)
            If matchDiaSuelto.Success Then
                Dim dia = CInt(matchDiaSuelto.Groups(1).Value)
                Dim mesTexto = matchDiaSuelto.Groups(2).Value.ToUpper()
                Dim mesNumero = ConvertirMesAbreviaturaANumero(mesTexto)

                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anioActual, mesNumero, dia)
                    datos.FechaFin = datos.FechaInicio
                    System.Diagnostics.Debug.WriteLine($"    Fecha encontrada (día suelto): {datos.FechaInicio:dd/MM/yyyy}")
                    Return
                End If
            End If
            Dim patronYSimple As New System.Text.RegularExpressions.Regex(
            "(\d{1,2})\s+Y\s+(\d{1,2})\s+([A-Za-z]{3,4})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim matchYSimple = patronYSimple.Match(nombreSinExt)
            If matchYSimple.Success Then
                Dim diaIni = CInt(matchYSimple.Groups(1).Value)
                Dim diaFin = CInt(matchYSimple.Groups(2).Value)
                Dim mesTexto = matchYSimple.Groups(3).Value.ToUpper()
                Dim mesNumero = ConvertirMesAbreviaturaANumero(mesTexto)

                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anioActual, mesNumero, diaIni)
                    datos.FechaFin = New Date(anioActual, mesNumero, diaFin)
                    System.Diagnostics.Debug.WriteLine($"    Fechas encontradas (formato Y): {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                    Return
                End If
            End If
            Dim patronDelAl As New System.Text.RegularExpressions.Regex(
            "DEL\s+(\d{1,2})\s+AL\s+(\d{1,2})\s+DE\s+([A-Za-záéíóúñ]+)\s+DE\s+(\d{4})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim matchDelAl = patronDelAl.Match(nombreSinExt)
            If matchDelAl.Success Then
                Dim diaIni = CInt(matchDelAl.Groups(1).Value)
                Dim diaFin = CInt(matchDelAl.Groups(2).Value)
                Dim mesTexto = matchDelAl.Groups(3).Value.ToUpper()
                Dim anio = CInt(matchDelAl.Groups(4).Value)
                Dim mesNumero = ConvertirMesTextoANumero(mesTexto)

                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anio, mesNumero, diaIni)
                    datos.FechaFin = New Date(anio, mesNumero, diaFin)
                    System.Diagnostics.Debug.WriteLine($"    Fechas encontradas (formato DEL ... AL): {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                    Return
                End If
            End If
            Dim patronNumerico As New System.Text.RegularExpressions.Regex(
            "(\d{1,2})[-/](\d{1,2})[-/](\d{1,2})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim matchNumerico = patronNumerico.Match(nombreSinExt)
            If matchNumerico.Success Then
                Dim d1 = CInt(matchNumerico.Groups(1).Value)
                Dim d2 = CInt(matchNumerico.Groups(2).Value)
                Dim d3 = CInt(matchNumerico.Groups(3).Value)

                If d1 <= 31 AndAlso d2 <= 12 Then
                    Dim anio = If(d3 >= 50, 1900 + d3, 2000 + d3)
                    datos.FechaInicio = New Date(anio, d2, d1)
                    datos.FechaFin = datos.FechaInicio
                    System.Diagnostics.Debug.WriteLine($"   Fecha encontrada (formato numérico): {datos.FechaInicio:dd/MM/yyyy}")
                    Return
                End If
            End If
            datos.FechaInicio = DateTime.Now.Date
            datos.FechaFin = DateTime.Now.Date
            System.Diagnostics.Debug.WriteLine($"    No se encontró fecha, usando hoy: {datos.FechaInicio:dd/MM/yyyy}")
        Catch ex As Exception
            datos.FechaInicio = DateTime.Now.Date
            datos.FechaFin = DateTime.Now.Date
            System.Diagnostics.Debug.WriteLine($"    Error extrayendo fecha: {ex.Message}")
        End Try
    End Sub
    Private Function ParsearFecha(fechaStr As String) As Date
        Dim formatos As String() = {
        "dd/MM/yyyy", "dd-MM-yyyy", "dd/MM/yy", "dd-MM-yy",
        "dd.MM.yyyy", "dd.MM.yy", "yyyy/MM/dd", "yyyy-MM-dd"
    }

        Dim fecha As Date
        For Each formato In formatos
            If Date.TryParseExact(fechaStr, formato,
           System.Globalization.CultureInfo.InvariantCulture,
           System.Globalization.DateTimeStyles.None, fecha) Then
                Return fecha
            End If
        Next
        If Date.TryParse(fechaStr, fecha) Then
            Return fecha
        End If
        Return Date.MinValue
    End Function
    Private Function ExtraerDiagnosticoAvanzado(texto As String) As String
        Dim patrones As String() = {
        "DIAGN[ÓO]STICO\s*:?\s*([A-Z0-9\s\-\.]{3,20})",
        "CIE\s*:?\s*([A-Z0-9]{3,10})",
        "C[ÓO]DIGO\s*:?\s*([A-Z0-9]{3,10})",
        "DX\s*:?\s*([A-Z0-9]{3,10})"
    }
        For Each patron In patrones
            Dim match = System.Text.RegularExpressions.Regex.Match(texto, patron,
                    System.Text.RegularExpressions.RegexOptions.IgnoreCase Or
                    System.Text.RegularExpressions.RegexOptions.Multiline)
            If match.Success Then
                Return match.Groups(1).Value.Trim()
            End If
        Next

        Return ""
    End Function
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
            Dim nit As String = ""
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
                    Dim query As String = "SELECT * FROM RADICACIONES_RESULTADO_CARGA 
                                       WHERE NO_RADICACION = @noRad 
                                       AND NIT = @nit 
                                       AND NUMERO_IDENTIFICACION = @numIdent 
                                       ORDER BY NO_RADICACION ASC"
                    Using conn As New SqlClient.SqlConnection(databaseO)
                        conn.Open()
                        Using cmd As New SqlClient.SqlCommand(query, conn)
                            cmd.Parameters.AddWithValue("@noRad", numRadicacion)
                            cmd.Parameters.AddWithValue("@nit", nit)
                            cmd.Parameters.AddWithValue("@numIdent", numIdenti)
                            Using da As New SqlClient.SqlDataAdapter(cmd)
                                Dim dt As New DataTable()
                                da.Fill(dt)
                                ds = New DataSet()
                                ds.Tables.Add(dt)
                            End Using
                        End Using
                    End Using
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
                    Dim sqlProrroga As String = "SELECT TOP 1 FECHA_FIN_INCAPACIDAD 
                                            FROM RADICACIONES 
                                            WHERE NUMERO_IDENTIFICACION = @numIdent 
                                            AND NIT = @nit 
                                            AND DIAGNOSTICO = @diagnostico 
                                            ORDER BY NO_RADICACION DESC"

                    Using conn As New SqlClient.SqlConnection(databaseO)
                        conn.Open()
                        Using cmd As New SqlClient.SqlCommand(sqlProrroga, conn)
                            cmd.Parameters.AddWithValue("@numIdent", row("NUMERO_IDENTIFICACION").ToString())
                            cmd.Parameters.AddWithValue("@nit", row("NIT").ToString())
                            cmd.Parameters.AddWithValue("@diagnostico", row("DIAGNOSTICO").ToString())
                            Using da As New SqlClient.SqlDataAdapter(cmd)
                                Dim dt As New DataTable()
                                da.Fill(dt)
                                dsDos = New DataSet()
                                dsDos.Tables.Add(dt)
                            End Using
                        End Using
                    End Using
                    If dsDos.Tables(0).Rows.Count > 0 AndAlso DateTime.TryParse(dsDos.Tables(0).Rows(0)("FECHA_FIN_INCAPACIDAD").ToString(), fechaFinProrroga) Then
                        Dim diferenciaDias = (fechaInicio - fechaFinProrroga).Days
                        If diferenciaDias > 0 AndAlso diferenciaDias + 1 <= 30 Then
                            prorroga = "S"
                        End If
                    End If
                    Dim sqlInsert As String = "
                            INSERT INTO RADICACIONES 
                            (NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECHA_RECEPCION, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD,
                             DIAS_INCAPACIDAD, DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, TRAMITE,
                             TOTAL_DOCUMENTOS_ENTREGADOS, ESTADO_INCAPACIDAD, FECRECEMP, PRORGA, OBSERV,
                             TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, TXTNUMINCEPS, TIPLOT, CAUDEV, FLGREL, FECCAU, VALINC) 
                            VALUES 
                            (@noRad, @nit, @numIdent, @fecRecepcion, @fecInicio, @fecFin, 
                             @dias, @diagnostico, @origen, @contingencia, @atencion, @tramite,
                             @totalDocs, '1', @fecEmpresa, @prorroga, @observ,
                             @txtMedNumIde, @txtMedNom, @txtMedRm, @txtMedTel, @txtNumIncEps, 
                             '0', '0', @flgrel, @feccau, @valinc)"
                    Using conn As New SqlClient.SqlConnection(databaseO)
                        conn.Open()
                        Using cmd As New SqlClient.SqlCommand(sqlInsert, conn)
                            cmd.Parameters.AddWithValue("@noRad", row("NO_RADICACION").ToString())
                            cmd.Parameters.AddWithValue("@nit", row("NIT").ToString())
                            cmd.Parameters.AddWithValue("@numIdent", row("NUMERO_IDENTIFICACION").ToString())
                            cmd.Parameters.AddWithValue("@fecRecepcion", fechaRecepcion)
                            cmd.Parameters.AddWithValue("@fecInicio", fechaInicio)
                            cmd.Parameters.AddWithValue("@fecFin", fechaFin)
                            cmd.Parameters.AddWithValue("@dias", row("DIAS_INCAPACIDAD").ToString())
                            cmd.Parameters.AddWithValue("@diagnostico", row("DIAGNOSTICO").ToString())
                            cmd.Parameters.AddWithValue("@origen", row("ORIGEN_ENFERMEDAD").ToString())
                            cmd.Parameters.AddWithValue("@contingencia", row("TIPO_CONTINGENCIA").ToString())
                            cmd.Parameters.AddWithValue("@atencion", row("TIPO_ATENCION").ToString())
                            cmd.Parameters.AddWithValue("@tramite", row("TRAMITE").ToString())
                            cmd.Parameters.AddWithValue("@totalDocs", row("TOTAL_DOCUMENTOS_ENTREGADOS").ToString())
                            cmd.Parameters.AddWithValue("@fecEmpresa", fechaEmpresa)
                            cmd.Parameters.AddWithValue("@prorroga", prorroga)
                            cmd.Parameters.AddWithValue("@observ", If(row("OBSERV") Is DBNull.Value, "", row("OBSERV").ToString()))
                            cmd.Parameters.AddWithValue("@txtMedNumIde", If(row("TXTMEDNUMIDE") Is DBNull.Value, "", row("TXTMEDNUMIDE").ToString()))
                            cmd.Parameters.AddWithValue("@txtMedNom", If(row("TXTMEDNOM") Is DBNull.Value, "", row("TXTMEDNOM").ToString()))
                            cmd.Parameters.AddWithValue("@txtMedRm", If(row("TXTMEDRM") Is DBNull.Value, "", row("TXTMEDRM").ToString()))
                            cmd.Parameters.AddWithValue("@txtMedTel", If(row("TXTMEDTELCTO") Is DBNull.Value, "", row("TXTMEDTELCTO").ToString()))
                            cmd.Parameters.AddWithValue("@txtNumIncEps", If(row("TXTNUMINCEPS") Is DBNull.Value, "", row("TXTNUMINCEPS").ToString()))
                            cmd.Parameters.AddWithValue("@flgrel", row("FLGREL").ToString())
                            cmd.Parameters.AddWithValue("@feccau", fechaCausacion)
                            cmd.Parameters.AddWithValue("@valinc", row("VALINC").ToString())
                            cmd.ExecuteNonQuery()
                        End Using
                    End Using
                    Dim sqlNumRad As String = "SELECT TOP 1 NUMRAD FROM RADICACIONES 
                                          WHERE NO_RADICACION = @noRad 
                                          AND NIT = @nit 
                                          AND NUMERO_IDENTIFICACION = @numIdent 
                                          AND FECHA_INICIO_INCAPACIDAD = @fecInicio 
                                          AND FECHA_FIN_INCAPACIDAD = @fecFin 
                                         ORDER BY NUMRAD DESC"
                    Dim numRad As String = ""
                    Using conn As New SqlClient.SqlConnection(databaseO)
                        conn.Open()
                        Using cmd As New SqlClient.SqlCommand(sqlNumRad, conn)
                            cmd.Parameters.AddWithValue("@noRad", row("NO_RADICACION").ToString())
                            cmd.Parameters.AddWithValue("@nit", row("NIT").ToString())
                            cmd.Parameters.AddWithValue("@numIdent", row("NUMERO_IDENTIFICACION").ToString())
                            cmd.Parameters.AddWithValue("@fecInicio", fechaInicio)
                            cmd.Parameters.AddWithValue("@fecFin", fechaFin)
                            Dim result = cmd.ExecuteScalar()
                            If result IsNot Nothing Then
                                numRad = result.ToString()
                            End If
                        End Using
                    End Using
                    If Not String.IsNullOrEmpty(numRad) Then
                        Dim sqlAnexos As String = "INSERT INTO RADICACIONES_DOCUMENTOS_ANEXOS 
                                              (NO_RADICACION, DOCUMENTO_ANEXO) 
                                              VALUES (@numRad, @docAnexo)"
                        Using conn As New SqlClient.SqlConnection(databaseO)
                            conn.Open()
                            Using cmd As New SqlClient.SqlCommand(sqlAnexos, conn)
                                cmd.Parameters.AddWithValue("@numRad", numRad)
                                cmd.Parameters.AddWithValue("@docAnexo", row("TOTAL_DOCUMENTOS_ENTREGADOS").ToString())
                                cmd.ExecuteNonQuery()
                            End Using
                        End Using
                    End If
                    creaRtaEps(numRad, row("NO_RADICACION").ToString(), row("NUMERO_IDENTIFICACION").ToString(),
                          row("DIAGNOSTICO").ToString(), fechaInicio, fechaFin, row("DIAS_INCAPACIDAD").ToString())
                    mdIncap.ActualizarFecRtaeps(numRad)
                    Dim sqlDelete As String = "DELETE FROM RADICACIONES_RESULTADO_CARGA 
                                          WHERE NO_RADICACION = @noRad 
                                          AND NUMERO_IDENTIFICACION = @numIdent 
                                          AND ESTADO_CARGA = 'Ok' 
                                          AND DIAGNOSTICO = @diagnostico"
                    Using conn As New SqlClient.SqlConnection(databaseO)
                        conn.Open()
                        Using cmd As New SqlClient.SqlCommand(sqlDelete, conn)
                            cmd.Parameters.AddWithValue("@noRad", numRadicacion)
                            cmd.Parameters.AddWithValue("@numIdent", row("NUMERO_IDENTIFICACION").ToString())
                            cmd.Parameters.AddWithValue("@diagnostico", row("DIAGNOSTICO").ToString())
                            cmd.ExecuteNonQuery()
                        End Using
                    End Using
                    resultadoCargados.Add(numRadicacion & " (" & numIdenti & ")")
                End If
            Next
            Dim fechaIniSelec As Date = CDate(txtFecDesde.Text)
            Dim fechaFinSelec As Date = CDate(txtFecHasta.Text)
            Using conn As New SqlClient.SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
                Dim sqlGrid As String = "SELECT * FROM RADICACIONES_RESULTADO_CARGA 
                                    WHERE NIT = @nit 
                                    AND FECHA_RECEPCION BETWEEN @fechaIni AND @fechaFin 
                                    ORDER BY NO_RADICACION ASC"
                Using cmd As New SqlClient.SqlCommand(sqlGrid, conn)
                    cmd.Parameters.AddWithValue("@nit", nit)
                    cmd.Parameters.AddWithValue("@fechaIni", fechaIniSelec.Date)
                    cmd.Parameters.AddWithValue("@fechaFin", fechaFinSelec.Date)
                    Using da As New SqlClient.SqlDataAdapter(cmd)
                        Dim dt As New DataTable()
                        da.Fill(dt)
                        ds = New DataSet()
                        ds.Tables.Add(dt)
                    End Using
                End Using
            End Using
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
            RegistrarLog(ex.Message, "ERROR", Session("usuario"), "btnCargar_Click", "")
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
            sql = $"SELECT ESTADO_CARGA, DIAGNOSTICO, FECHA_INICIO_INCAPACIDAD, " &
              $"FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD " &
              $"FROM {database}..RADICACIONES_RESULTADO_CARGA " &
              $"WHERE NO_RADICACION = '{numRadicacion}' AND NUMERO_IDENTIFICACION = '{numeroIdentificacion}'"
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
                sql = $"SELECT * FROM EMPLEADO " &
                  $"WHERE NUMERO_IDENTIFICACION = '{numeroIdentificacion}' AND NIT_EMPRESA = '{nitEmpresa}'"
                dsDos = cls.CrearDS(sql)

                If dsDos IsNot Nothing AndAlso dsDos.Tables(0).Rows.Count > 0 Then
                    sql = $"UPDATE RADICACIONES_RESULTADO_CARGA SET ESTADO_CARGA = 'Ok' " &
                      $"WHERE NO_RADICACION = '{numRadicacion}' AND NUMERO_IDENTIFICACION = '{numeroIdentificacion}'"
                    cls.Ejecutar(sql)
                    reportarExito($"Empleado encontrado. Estado actualizado a Ok para radicación {numRadicacion}")
                    CargarGridFormularios(fechaIniSelec, fechaFinSelec, "800139545")
                    MostrarBotones()

                    RegistrarLog($"Estado actualizado de 'Empleado no existe' a 'Ok' para radicación {numRadicacion}",
                             "INFO", Session("usuario").ToString(), "ActualizarEstado", numRadicacion)
                Else
                    reportarAdvertencia($"El empleado con identificación {numeroIdentificacion} aún no existe en el sistema")
                    RegistrarLog($"Empleado {numeroIdentificacion} no encontrado para radicación {numRadicacion}",
                             "WARNING", Session("usuario").ToString(), "ActualizarEstado", numRadicacion)
                End If
            ElseIf estado = "DIAGNOSTICO NO EXISTE" Then
                sql = $"SELECT COUNT(1) FROM DIAGNOSTICOS WHERE DIAGNOSTICO = '{diagnostico}'"
                dsDos = cls.CrearDS(sql)
                If dsDos IsNot Nothing AndAlso dsDos.Tables(0).Rows.Count > 0 AndAlso CInt(dsDos.Tables(0).Rows(0)(0)) > 0 Then
                    Using conn As New SqlClient.SqlConnection(databaseO)
                        conn.Open()
                        Dim fechaSeleccionada As Date = CDate(txtFecDesde.Text)
                        ActualizarEstadoCarga(numRadicacion, numeroIdentificacion, nitEmpresa, conn, fechaSeleccionada)
                    End Using
                    CargarGridFormularios(fechaIniSelec, fechaFinSelec, "800139545")
                    MostrarBotones()
                    reportarExito($"Diagnóstico {diagnostico} encontrado. Estado re-validado para radicación {numRadicacion}")
                    RegistrarLog($"Diagnóstico {diagnostico} validado para radicación {numRadicacion}",
                             "INFO", Session("usuario").ToString(), "ActualizarEstado", numRadicacion)
                Else
                    reportarAdvertencia($"El diagnóstico {diagnostico} aún no existe en el sistema. Por favor, regístrelo primero.")
                    RegistrarLog($"Diagnóstico {diagnostico} no encontrado para radicación {numRadicacion}",
                             "WARNING", Session("usuario").ToString(), "ActualizarEstado", numRadicacion)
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
                        Dim fechaSelec As Date = CDate(txtFecDesde.Text)
                        ActualizarEstadoCarga(numRadicacion, numeroIdentificacion, nitEmpresa, conn, fechaSelec)
                    End Using
                    sql = $"UPDATE RADICACIONES_RESULTADO_CARGA SET ESTADO_CARGA = 'Ok' " &
                      $"WHERE NO_RADICACION = '{numRadicacion}' AND NUMERO_IDENTIFICACION = '{numeroIdentificacion}'"
                    cls.Ejecutar(sql)
                    reportarExito($"Días correctos ({diferenciaEnDias} días). Estado re-validado para radicación {numRadicacion}")
                    CargarGridFormularios(fechaIniSelec, fechaFinSelec, "800139545")
                    MostrarBotones()

                    RegistrarLog($"Re-validación por días corregidos para radicación {numRadicacion}",
                             "INFO", Session("usuario").ToString(), "ActualizarEstado", numRadicacion)
                Else
                    reportarAdvertencia($"Los días registrados ({diasRegistrados}) aún no coinciden con las fechas " &
                                    $"({fechaInicioValid:dd/MM/yyyy} → {fechaFinalValid:dd/MM/yyyy} = {diferenciaEnDias} días). " &
                                    $"Corrija desde 'Registrar Corrección de Fechas'.")
                End If
            Else
                reportarAdvertencia($"El registro tiene estado '{estado}' y no requiere actualización.")
            End If
        Catch ex As Exception
            reportarError("Error al actualizar estado: " & ex.Message)
            RegistrarLog($"Error en btnActualizar_Click: {ex.Message} | StackTrace: {ex.StackTrace}",
                     "ERROR", Session("usuario").ToString(), "ActualizarEstado", "")
        End Try
    End Sub
    Private Sub ActualizarEstadoCarga(noRadicacion As String, cedula As String, nit As String, conn As SqlConnection, fechaRecepcion As Date)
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
            LEFT JOIN EMPLEADO e ON e.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION AND e.NIT_EMPRESA = r.NIT
            LEFT JOIN DIAGNOSTICOS d ON d.DIAGNOSTICO = r.DIAGNOSTICO
            LEFT JOIN RADICACIONES rx ON rx.NIT = r.NIT 
                AND rx.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION
                AND rx.FECHA_INICIO_INCAPACIDAD = r.FECHA_INICIO_INCAPACIDAD
                AND rx.FECHA_FIN_INCAPACIDAD = r.FECHA_FIN_INCAPACIDAD
                AND rx.DIAGNOSTICO = r.DIAGNOSTICO   ' ← EXACTA CON MISMO DIAGNÓSTICO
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
            Dim diagnostico As String = ""
            Dim radExacta As Boolean = False
            Dim radParcial As Boolean = False
            Dim empExiste As Boolean = False
            Dim diagExiste As Boolean = False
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
                        diagnostico = rdr("DIAGNOSTICO").ToString().Trim()
                        radExacta = CBool(rdr("RAD_EXACTA"))
                        radParcial = CBool(rdr("RAD_PARCIAL"))
                        empExiste = CBool(rdr("EMP_EXISTE"))
                        diagExiste = CBool(rdr("DIAG_EXISTE"))
                    End If
                End Using
            End Using

            If radExacta Then
                estadoCarga = "DUPLICADA"
            ElseIf radParcial Then
                estadoCarga = "POSIBLE DUPLICADA"
            Else
                If Not empExiste Then
                    estadoCarga = "EMPLEADO NO EXISTE"
                Else
                    If Not diagExiste Then
                        estadoCarga = "DIAGNOSTICO NO EXISTE"
                    Else
                        Dim resTramite = DeterminarTipoTramite(origen, contingencia, tipoAtencion, tramite)
                        If resTramite <> "ok" Then
                            estadoCarga = resTramite
                        Else
                            If fechaInicio <> DateTime.MinValue AndAlso fechaFin <> DateTime.MinValue Then
                                Dim diff = (fechaFin - fechaInicio).Days + 1
                                If diff <> diasIncapacidad Then
                                    estadoCarga = "DIAS INCORRECTOS"
                                Else
                                    estadoCarga = "OK"
                                End If
                            Else
                                estadoCarga = "OK"
                            End If
                        End If
                    End If
                End If
            End If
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
            System.Diagnostics.Debug.WriteLine($"Estado actualizado a: {estadoCarga} para {noRadicacion}")
        Catch ex As Exception
            RegistrarLog($"Error actualizando estado: {ex.Message}", "ERROR", Session("usuario"), "ActualizarEstado", noRadicacion)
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
    Private Sub MostrarBotones()
        btnCargar.Visible = True
        btnAzure.Visible = True
        btnDescargarPendientes.Visible = True
        btnDescargarCarpetaAzure.Visible = True
        imgbttActualizar_Click.Visible = True
        btnEliminar.Visible = True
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
                        registro("ID") = GridView1.DataKeys(row.RowIndex).Values("ID").ToString().Trim()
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
                    Dim nit As String = registro("NIT")
                    Dim numeroIdent As String = registro("NumeroIdent")
                    Dim noRadicacion As String = registro("NoRadicacion")
                    Dim ID As String = registro("ID")
                    Dim parametros As New List(Of SqlParameter)()
                    parametros.Add(New SqlParameter("@NoRadicacion", noRadicacion))
                    parametros.Add(New SqlParameter("@NumeroIdentificacion", numeroIdent))
                    parametros.Add(New SqlParameter("@NIT", nit))
                    parametros.Add(New SqlParameter("@Usuario", Session("usuario").ToString()))

                    Dim dsResultado = cls.EjecutarSPConResultado("SP_EliminarRegistroCarga", parametros)

                    If dsResultado.Tables.Count > 0 AndAlso dsResultado.Tables(0).Rows.Count > 0 Then
                        Dim resultado As DataRow = dsResultado.Tables(0).Rows(0)
                        Dim exito As Boolean = CBool(resultado("Exito"))
                        Dim mensaje As String = resultado("Mensaje").ToString()
                        Dim registroMovido As Boolean = CBool(resultado("RegistroMovido"))
                        Dim registroEliminado As Boolean = CBool(resultado("RegistroEliminado"))
                        Dim estadoVerificado As String = If(resultado.Table.Columns.Contains("EstadoVerificado"),
                                                resultado("EstadoVerificado").ToString(), "N/A")
                        Dim debugInfo As String = If(resultado.Table.Columns.Contains("DebugInfo"),
                                         resultado("DebugInfo").ToString(), "N/A")

                        If exito Then
                            registrosEliminados += 1
                            If registroMovido Then registrosMovidos += 1
                            RegistrarLog($"Registro eliminado: {noRadicacion} - {numeroIdent} | " &
                           $"Estado: {estadoVerificado} | Movido: {registroMovido} | " &
                           $"Eliminado: {registroEliminado} | Debug: {debugInfo}",
                           "INFO", Session("usuario").ToString(), "EliminarRegistro", noRadicacion)
                        Else
                            erroresEliminacion.Add($"{noRadicacion} ({numeroIdent}) - {mensaje}")
                            RegistrarLog($"Error al eliminar {noRadicacion}: {mensaje} | " &
                           $"Estado: {estadoVerificado} | Debug: {debugInfo}",
                           "ERROR", Session("usuario").ToString(), "EliminarRegistro", noRadicacion)
                        End If
                    Else
                        erroresEliminacion.Add($"{noRadicacion} ({numeroIdent}) - No se obtuvo respuesta del SP")
                    End If

                Catch ex As Exception
                    erroresEliminacion.Add($"{registro("NoRadicacion")} ({registro("NumeroIdent")}) - Error: {ex.Message}")
                    RegistrarLog($"Error al eliminar {registro("NoRadicacion")}: {ex.Message} | StackTrace: {ex.StackTrace}",
                   "ERROR", Session("usuario").ToString(), "EliminarRegistro", registro("NoRadicacion"))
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
                btnCargar.Visible = True
                btnAzure.Visible = True
                btnDescargarPendientes.Visible = True
                btnDescargarCarpetaAzure.Visible = True
                imgbttActualizar_Click.Visible = True
                btnEliminar.Visible = True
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
           "ERROR", Session("usuario").ToString(), "EliminarRegistro", "")
        End Try
    End Sub
    Private Sub CargarGridFormularios(ByVal fechaIni As Date, ByVal fechaFin As Date, ByVal nit As String)
        Try
            Dim connectionString As String = System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
            Dim dtResultado As New DataTable()
            Using cn As New SqlConnection(connectionString)
                Dim selectResultado As String = "
                      SELECT ID, NO_RADICACION, NIT, NUMERO_IDENTIFICACION, ESTADO_CARGA,
                             FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD,
                             DIAGNOSTICO, OBSERV, FECCAU, FECHA_RECEPCION,
                             ORIGEN_ENFERMEDAD, FECRECEMP, TIPO_CONTINGENCIA, TIPO_ATENCION, TRAMITE
                      FROM RADICACIONES_RESULTADO_CARGA 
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
            If GridView1.DataKeys.Count = 0 Then
                GridView1.DataKeyNames = New String() {"ID", "NO_RADICACION", "NUMERO_IDENTIFICACION", "NIT", "ESTADO_CARGA"}
            End If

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
            Dim loginOk As Boolean = HacerLoginYCapturarCookies()
            If Not loginOk Then
                MostrarError("No se pudo autenticar en SharePoint.")
                Return
            End If

            ' Procesar la única URL
            System.Diagnostics.Debug.WriteLine($"=== PROCESANDO URL: {SHAREPOINT_URL} ===")
            EjecutarProcesoParaUrl(SHAREPOINT_URL, fechaDesde, fechaHasta)

        Catch ex As Exception
            MostrarError("Error en el proceso de SharePoint: " & ex.Message)
        Finally
            If _driver IsNot Nothing Then
                Try
                    _driver.Quit()
                Catch
                End Try
                _driver = Nothing
            End If
        End Try
    End Sub
    Private Sub EjecutarProcesoParaUrl(url As String, fechaDesde As Date, fechaHasta As Date)
        _driver.Navigate().GoToUrl(url)
        Thread.Sleep(5000)
        Dim wait As New WebDriverWait(_driver, TimeSpan.FromSeconds(30))
        Try
            wait.Until(Function(d) d.FindElements(By.CssSelector("[data-automationid]")).Count > 0)
        Catch
        End Try
        Dim rutaCarpeta As String = ExtraerRutaCarpetaDesdeUrl(url)
        _archivosDescargados.Clear()
        _errores.Clear()
        Dim sw As New Diagnostics.Stopwatch()
        sw.Start()
        RecorrerApiRecursivo(rutaCarpeta, fechaDesde, fechaHasta, 0)
        sw.Stop()
        System.Diagnostics.Debug.WriteLine($"⏱ Proceso completado para URL: {sw.Elapsed.TotalSeconds:F1}s")
        MostrarResultadoParcial(fechaDesde, fechaHasta, url)
        System.Diagnostics.Debug.WriteLine("✅ Proceso completado (descarga, procesamiento e inserción en BD)")
    End Sub
    Private Function ExtraerRutaCarpetaDesdeUrl(url As String) As String
        Try
            If url.Contains("IgC22t") Then
                Return "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026"
            ElseIf url.Contains("EqOdWIJ") Then
                Return "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026 - COPIA 1"
            ElseIf url.Contains("EpPeshd") Then
                Return "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026 - COPIA 2"
            Else
                Return "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026"
            End If
        Catch
            Return "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026"
        End Try
    End Function
    Private Sub MostrarResultadoParcial(fechaDesde As Date, fechaHasta As Date, url As String)
        If _archivosDescargados.Count > 0 Then
            System.Diagnostics.Debug.WriteLine($"   URL procesada: {_archivosDescargados.Count} archivos")
        Else
            System.Diagnostics.Debug.WriteLine($"   URL sin archivos en el rango")
        End If
    End Sub
    Private Sub RecorrerApiRecursivo(rutaCarpeta As String,
                                  fechaDesde As Date,
                                  fechaHasta As Date,
                                  nivel As Integer)
        If nivel > MAX_NIVEL Then Return

        Try
            Dim urlFiles As String = String.Format(SP_API, Uri.EscapeDataString(rutaCarpeta))
            Dim urlFolders As String = String.Format(SP_FOLDERS_API, Uri.EscapeDataString(rutaCarpeta))
            Dim taskFiles = _httpClient.GetStringAsync(urlFiles)
            Dim taskFolders = _httpClient.GetStringAsync(urlFolders)
            Task.WaitAll(taskFiles, taskFolders)

            If taskFiles.IsCompleted AndAlso Not taskFiles.IsFaulted Then
                ProcesarArchivosDesdJson(taskFiles.Result, rutaCarpeta,
                                     fechaDesde, fechaHasta)
            End If

            If taskFolders.IsCompleted AndAlso Not taskFolders.IsFaulted Then
                Dim subcarpetas As New List(Of String)()
                Try
                    Dim jObj As JObject = JObject.Parse(taskFolders.Result)
                    Dim results As JArray = TryCast(jObj("d")?("results"), JArray)
                    If results IsNot Nothing Then
                        For Each f As JToken In results
                            Dim nombre As String = f("Name")?.ToString()
                            If Not String.IsNullOrEmpty(nombre) AndAlso
                           Not nombre.StartsWith("_") AndAlso
                           nombre <> "Forms" Then
                                subcarpetas.Add(f("ServerRelativeUrl")?.ToString())
                            End If
                        Next
                    End If
                Catch ex As Exception
                    _errores.Add($"Error parseando carpetas en {rutaCarpeta}: {ex.Message}")
                End Try
                If subcarpetas.Count > 0 Then
                    Dim opciones As New ParallelOptions()
                    opciones.MaxDegreeOfParallelism = 4

                    Parallel.ForEach(subcarpetas, opciones,
                    Sub(subRuta As String)
                        RecorrerApiRecursivo(subRuta, fechaDesde, fechaHasta, nivel + 1)
                    End Sub)
                End If
            End If
        Catch ex As Exception
            _errores.Add($"Error API en '{rutaCarpeta}': {ex.Message}")
        End Try
    End Sub
    Private Sub ProcesarArchivosDesdJson(json As String,
                              rutaCarpeta As String,
                              fechaDesde As Date,
                              fechaHasta As Date)
        Try
            Dim jObj As JObject = JObject.Parse(json)
            Dim results As JArray = TryCast(jObj("d")?("results"), JArray)
            If results Is Nothing OrElse results.Count = 0 Then Return

            For Each f As JToken In results
                Dim nombre As String = f("Name")?.ToString()
                If String.IsNullOrEmpty(nombre) Then Continue For
                Dim fechaStr As String = f("TimeLastModified")?.ToString()
                Dim fechaMod As Date = Date.Today
                DateTime.TryParse(fechaStr, fechaMod)
                If fechaMod.Date < fechaDesde.Date OrElse
           fechaMod.Date > fechaHasta.Date Then
                    Continue For
                End If
                Dim serverUrl As String = f("ServerRelativeUrl")?.ToString()
                Dim urlDescarga As String = SP_BASE & "/_layouts/15/download.aspx" &
                                "?SourceUrl=" & Uri.EscapeDataString(serverUrl)
                Dim extension As String = Path.GetExtension(nombre).ToLower()
                DescargarYSubirArchivo(urlDescarga, nombre, rutaCarpeta, fechaMod, extension)
            Next
        Catch ex As Exception
            _errores.Add($"Error procesando archivos en {rutaCarpeta}: {ex.Message}")
        End Try
    End Sub

    Private Sub DescargarYSubirArchivo(urlDescarga As String,
                             nombreArchivo As String,
                             rutaCarpeta As String,
                             fechaMod As Date,
                             extension As String)
        Try
            Dim fileBytes As Byte() = _httpClient.GetByteArrayAsync(urlDescarga).Result
            If fileBytes Is Nothing OrElse fileBytes.Length < 10 Then
                _errores.Add($"Archivo vacío o muy pequeño: {nombreArchivo}")
                Return
            End If
            System.Diagnostics.Debug.WriteLine($" Descargado: {nombreArchivo} ({fileBytes.Length} bytes) - Tipo: {extension}")
            Dim esPdf As Boolean = (extension = ".pdf")
            Dim esImagen As Boolean = (extension = ".jpg" OrElse extension = ".jpeg" OrElse
                               extension = ".png" OrElse extension = ".bmp" OrElse
                               extension = ".gif" OrElse extension = ".tiff")
            Dim fechaCarpeta As String = fechaMod.ToString("yyyyMMdd")
            Dim nit As String = "800139545"
            Dim numeroIdent As String = ""
            Dim datosExtraidos As DatosPDF = Nothing
            If esPdf Then
                datosExtraidos = ExtraerDatosDelPDFConNombre(fileBytes, nombreArchivo, fechaMod.Date)
                If datosExtraidos IsNot Nothing AndAlso Not String.IsNullOrEmpty(datosExtraidos.NumeroIdentificacion) Then
                    numeroIdent = datosExtraidos.NumeroIdentificacion
                End If
            ElseIf esImagen Then
                numeroIdent = ExtraerNumeroDeImagenConOCR(fileBytes, nombreArchivo)
            End If
            Dim esPendiente As Boolean = String.IsNullOrEmpty(numeroIdent)
            Dim carpetaDestino As String
            Dim nombreArchivoDestino As String
            Dim noRadicacion As String = ""
            If esPendiente Then
                System.Diagnostics.Debug.WriteLine($" SIN IDENTIFICACIÓN - Archivo pendiente: {nombreArchivo}")
                Dim timestamp As String = DateTime.Now.ToString("yyyyMMddHHmmssfff")
                Dim nombreBase As String = Path.GetFileNameWithoutExtension(nombreArchivo)
                nombreBase = SanitizarNombreArchivo(nombreBase)
                If nombreBase.Length > 50 Then nombreBase = nombreBase.Substring(0, 50)
                noRadicacion = $"PEND_{timestamp}_{nombreBase}"
                nombreArchivoDestino = $"{noRadicacion}{extension}"
                carpetaDestino = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/PENDIENTES"
            Else
                System.Diagnostics.Debug.WriteLine($" Datos extraídos - ID: {numeroIdent}")
                If esPdf AndAlso datosExtraidos IsNot Nothing Then
                    Dim fechaRadicacion As String = datosExtraidos.FechaInicio.ToString("ddMMyy")
                    Dim ultimos4 As String = If(numeroIdent.Length >= 4,
                    numeroIdent.Substring(numeroIdent.Length - 4),
                    numeroIdent).TrimStart("0"c)
                    If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                    noRadicacion = $"{ultimos4}{fechaRadicacion}"
                    nombreArchivoDestino = $"{noRadicacion}{extension}"
                Else
                    Dim timestamp As String = DateTime.Now.ToString("HHmmss")
                    nombreArchivoDestino = $"{numeroIdent}_{timestamp}{extension}"
                    noRadicacion = nombreArchivoDestino
                End If
                carpetaDestino = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{numeroIdent}"
            End If
            System.Diagnostics.Debug.WriteLine($"    Destino: {carpetaDestino}/{nombreArchivoDestino}")
            SubirArchivoAzure(fileBytes, nombreArchivoDestino, carpetaDestino)
            Dim archivoConfirmado As Boolean = False
            Try
                Dim shareVerif As New ShareClient(connectionStringAzure, shareName)
                Dim dirVerif = shareVerif.GetDirectoryClient(carpetaDestino)
                If dirVerif.Exists().Value Then
                    For Each item As ShareFileItem In dirVerif.GetFilesAndDirectories()
                        If Not item.IsDirectory AndAlso
                       item.Name.EndsWith(extension, StringComparison.OrdinalIgnoreCase) Then
                            archivoConfirmado = True
                            Exit For
                        End If
                    Next
                End If
            Catch ex As Exception
                System.Diagnostics.Debug.WriteLine($"    Error verificando Azure post-subida: {ex.Message}")
                archivoConfirmado = False
            End Try
            If Not archivoConfirmado Then
                System.Diagnostics.Debug.WriteLine($"    BLOQUEADO: PDF no confirmado en Azure tras subida. No se insertará en BD: {nombreArchivoDestino}")
                _errores.Add($"PDF no confirmado en Azure, inserción BD bloqueada: {nombreArchivoDestino}")
                RegistrarLog($"Inserción bloqueada: PDF no confirmado en Azure tras subida para {noRadicacion} - {nombreArchivoDestino}",
                     "WARNING", Session("usuario")?.ToString(), "DescargarYSubirArchivo", nombreArchivo)
                Return
            End If
            If Not esPendiente AndAlso esPdf AndAlso datosExtraidos IsNot Nothing Then
                Dim usuarioCarga As String = If(Session("usuario")?.ToString(), "SISTEMA")
                Dim fechaCarga As Date = Date.Today
                Dim feccau As Date = ObtenerFechaFECCAUSai(fechaMod)
                If datosExtraidos.FechaInicio = Date.MinValue Then datosExtraidos.FechaInicio = fechaMod.Date
                If datosExtraidos.FechaFin = Date.MinValue Then datosExtraidos.FechaFin = fechaMod.Date
                If datosExtraidos.Dias <= 0 Then
                    datosExtraidos.Dias = (datosExtraidos.FechaFin - datosExtraidos.FechaInicio).Days + 1
                    If datosExtraidos.Dias <= 0 Then datosExtraidos.Dias = 1
                End If
                If String.IsNullOrEmpty(datosExtraidos.Diagnostico) Then datosExtraidos.Diagnostico = "9999"
                InsertarRegistroDirecto(noRadicacion,
                        numeroIdent,
                        fechaMod.Date,
                        datosExtraidos.FechaInicio,
                        datosExtraidos.FechaFin,
                        datosExtraidos.Dias,
                        datosExtraidos.Diagnostico,
                        feccau,
                        fechaCarga,
                        usuarioCarga)
            ElseIf Not esPendiente AndAlso esImagen Then
                RegistrarLog($"Imagen procesada: {nombreArchivo} → {nombreArchivoDestino} | Cédula: {numeroIdent}",
                "INFO", Session("usuario")?.ToString(), "ProcesarImagen", nombreArchivo)
            End If
            SyncLock _archivosDescargados
                Dim estado As String = If(esPendiente, " PENDIENTE", "")
                Dim tipo As String = If(esPdf, "PDF", If(esImagen, "IMAGEN", "OTRO"))
                _archivosDescargados.Add(
            $"{estado} [{tipo}] {nombreArchivo} → {nombreArchivoDestino} | {fechaMod:dd/MM/yyyy} | " &
            $"Carpeta: {carpetaDestino}")
            End SyncLock
        Catch ex As Exception
            _errores.Add($"Error procesando '{nombreArchivo}': {ex.Message}")
            RegistrarLog($"Error: {ex.Message}", "ERROR", Session("usuario"), "DescargarYSubirArchivo", nombreArchivo)
        End Try
    End Sub
    Private Function ExtraerNumeroDeImagenConOCR(imageBytes As Byte(), nombreArchivo As String) As String
        Try
            If Not TesseractDisponible() Then
                System.Diagnostics.Debug.WriteLine("OCR no disponible para imagen")
                Return ""
            End If
            Using ms As New MemoryStream(imageBytes)
                Using bmp As New Bitmap(ms)
                    Dim bmpProcesada As Bitmap = PreprocesarImagenParaOCRMejorado(bmp)
                    Using engine As New TesseractEngine(Server.MapPath("~/tessdata"), "spa", EngineMode.Default)
                        engine.SetVariable("tessedit_char_whitelist", "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789")
                        engine.SetVariable("preserve_interword_spaces", "1")
                        Using pixImg As Pix = Pix.LoadFromMemory(BitmapToBytes(bmpProcesada))
                            Using ocrPage As Tesseract.Page = engine.Process(pixImg)
                                Dim texto As String = ocrPage.GetText()
                                System.Diagnostics.Debug.WriteLine($"OCR extraído: {texto.Substring(0, Math.Min(500, texto.Length))}")
                                Dim numero As String = BuscarNumeroIdentificacionEnTexto(texto)
                                If Not String.IsNullOrEmpty(numero) Then
                                    System.Diagnostics.Debug.WriteLine($" Número encontrado en imagen OCR: {numero}")
                                    Return numero
                                End If
                                numero = BuscarNumeroGenerico(texto)
                                If Not String.IsNullOrEmpty(numero) Then
                                    System.Diagnostics.Debug.WriteLine($" Número genérico en imagen OCR: {numero}")
                                    Return numero
                                End If
                            End Using
                        End Using
                    End Using
                    bmpProcesada.Dispose()
                End Using
            End Using
            Return ""
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error en OCR de imagen: {ex.Message}")
            Return ""
        End Try
    End Function
    Private Sub DescargarPdfYSubirAzure(urlDescarga As String,
                                 nombreArchivo As String,
                                 rutaCarpeta As String,
                                 fechaMod As Date)
        Try
            Dim pdfBytes As Byte() = _httpClient.GetByteArrayAsync(urlDescarga).Result
            If pdfBytes Is Nothing OrElse pdfBytes.Length < 100 Then
                _errores.Add($"PDF vacío: {nombreArchivo}")
                Return
            End If
            System.Diagnostics.Debug.WriteLine($" Descargado: {nombreArchivo} ({pdfBytes.Length} bytes)")
            Dim datosPDF As DatosPDF = ExtraerDatosDelPDFConNombre(pdfBytes, nombreArchivo, fechaMod.Date)
            If datosPDF Is Nothing Then
                _errores.Add($"No se pudieron extraer datos de: {nombreArchivo}")
                Return
            End If
            Dim esPendiente As Boolean = String.IsNullOrEmpty(datosPDF.NumeroIdentificacion)
            Dim carpetaDestino As String
            Dim nombreArchivoDestino As String
            Dim noRadicacion As String = ""
            If esPendiente Then
                System.Diagnostics.Debug.WriteLine($" SIN IDENTIFICACIÓN - Archivo pendiente: {nombreArchivo}")
                datosPDF.FechaInicio = fechaMod.Date
                datosPDF.FechaFin = fechaMod.Date
                datosPDF.Dias = 1
                datosPDF.Diagnostico = "9999"
                Dim timestamp As String = DateTime.Now.ToString("yyyyMMddHHmmssfff")
                Dim nombreBase As String = Path.GetFileNameWithoutExtension(nombreArchivo)
                nombreBase = SanitizarNombreArchivo(nombreBase)
                If nombreBase.Length > 50 Then nombreBase = nombreBase.Substring(0, 50)
                noRadicacion = $"PEND_{timestamp}_{nombreBase}"
                nombreArchivoDestino = $"{noRadicacion}.pdf"
                Dim fechaCarpeta As String = fechaMod.ToString("yyyyMMdd")
                carpetaDestino = $"PROCESOS_RADICACION/800139545/{fechaCarpeta}/PENDIENTES"
                System.Diagnostics.Debug.WriteLine($"   Archivo pendiente: {noRadicacion}")
            Else
                If datosPDF.FechaInicio = Date.MinValue OrElse datosPDF.FechaFin = Date.MinValue Then
                    datosPDF.FechaInicio = fechaMod.Date
                    datosPDF.FechaFin = fechaMod.Date
                    datosPDF.Dias = 1
                Else
                    datosPDF.Dias = (datosPDF.FechaFin - datosPDF.FechaInicio).Days + 1
                    If datosPDF.Dias <= 0 Then datosPDF.Dias = 1
                End If
                If String.IsNullOrEmpty(datosPDF.Diagnostico) Then datosPDF.Diagnostico = "9999"
                System.Diagnostics.Debug.WriteLine($"    Datos extraídos:")
                System.Diagnostics.Debug.WriteLine($"      ID: {datosPDF.NumeroIdentificacion}")
                System.Diagnostics.Debug.WriteLine($"      Fechas: {datosPDF.FechaInicio:dd/MM/yyyy} - {datosPDF.FechaFin:dd/MM/yyyy}")
                System.Diagnostics.Debug.WriteLine($"      Días: {datosPDF.Dias}")
                Dim fechaRadicacion As String = datosPDF.FechaInicio.ToString("ddMMyy")
                Dim ultimos4 As String = If(datosPDF.NumeroIdentificacion.Length >= 4,
                datosPDF.NumeroIdentificacion.Substring(datosPDF.NumeroIdentificacion.Length - 4),
                datosPDF.NumeroIdentificacion).TrimStart("0"c)
                If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                noRadicacion = $"{ultimos4}{fechaRadicacion}"
                nombreArchivoDestino = $"{noRadicacion}.pdf"
                Dim fechaCarpeta As String = fechaMod.ToString("yyyyMMdd")
                carpetaDestino = $"PROCESOS_RADICACION/800139545/{fechaCarpeta}/{datosPDF.NumeroIdentificacion}"
            End If
            System.Diagnostics.Debug.WriteLine($"    NO_RADICACION generado: {noRadicacion}")
            System.Diagnostics.Debug.WriteLine($"    Renombrando: {nombreArchivo} → {nombreArchivoDestino}")
            SubirBytesAzureConNombre(pdfBytes, nombreArchivoDestino, carpetaDestino)
            If Not esPendiente Then
                Dim usuarioCarga As String = If(Session("usuario")?.ToString(), "SISTEMA")
                Dim fechaCarga As Date = Date.Today
                Dim feccau As Date = ObtenerFechaFECCAUSai(fechaMod)
                InsertarRegistroDirecto(noRadicacion,
                               datosPDF.NumeroIdentificacion,
                               fechaMod.Date,
                               datosPDF.FechaInicio,
                               datosPDF.FechaFin,
                               datosPDF.Dias,
                               datosPDF.Diagnostico,
                               feccau,
                               fechaCarga,
                               usuarioCarga)
            Else
                RegistrarLog($"PDF pendiente sin identificación: {nombreArchivo} → {nombreArchivoDestino} en {carpetaDestino}",
                        "WARNING", Session("usuario")?.ToString(), "PDFPendiente", nombreArchivo)
            End If
            SyncLock _archivosDescargados
                Dim estado As String = If(esPendiente, " PENDIENTE", "")
                _archivosDescargados.Add(
            $"{estado} {nombreArchivo} → {nombreArchivoDestino} | {fechaMod:dd/MM/yyyy} | " &
            $"Carpeta: {carpetaDestino}")
            End SyncLock
        Catch ex As Exception
            _errores.Add($"Error procesando '{nombreArchivo}': {ex.Message}")
            RegistrarLog($"Error: {ex.Message}", "ERROR", Session("usuario"), "DescargarYSubirAzure", nombreArchivo)
        End Try
    End Sub
    Private Sub SubirArchivoAzure(fileBytes As Byte(), nombreArchivo As String, azurePath As String)
        Try
            Dim nombreSanitizado As String = SanitizarNombreArchivo(nombreArchivo)
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim partes As String() = azurePath.Split("/"c)
            Dim rutaAcum As String = ""
            For Each parte In partes
                If String.IsNullOrEmpty(parte) Then Continue For
                rutaAcum = If(String.IsNullOrEmpty(rutaAcum), parte, rutaAcum & "/" & parte)

                Dim dir = share.GetDirectoryClient(rutaAcum)
                If Not dir.Exists().Value Then
                    dir.Create()
                    System.Diagnostics.Debug.WriteLine($"    Carpeta creada: {rutaAcum}")
                End If
            Next
            Dim dirClient = share.GetDirectoryClient(azurePath)
            Dim nombreFinal As String = nombreSanitizado
            Dim fileClient = dirClient.GetFileClient(nombreFinal)
            If fileClient.Exists().Value Then
                Dim baseName As String = Path.GetFileNameWithoutExtension(nombreSanitizado)
                Dim ext As String = Path.GetExtension(nombreSanitizado)
                Dim contador As Integer = 1
                Do
                    nombreFinal = $"{baseName}_{contador}{ext}"
                    fileClient = dirClient.GetFileClient(nombreFinal)
                    contador += 1
                Loop While fileClient.Exists().Value
                System.Diagnostics.Debug.WriteLine($"    Archivo ya existía, usando: {nombreFinal}")
            End If
            Using ms As New MemoryStream(fileBytes)
                fileClient.Create(ms.Length)
                ms.Position = 0
                Dim blockSize As Integer = 4 * 1024 * 1024
                Dim buffer(blockSize - 1) As Byte
                Dim bytesRead As Integer
                Dim offset As Long = 0
                Do
                    bytesRead = ms.Read(buffer, 0, blockSize)
                    If bytesRead > 0 Then
                        Using chunkStream As New MemoryStream(buffer, 0, bytesRead)
                            fileClient.UploadRange(New HttpRange(offset, bytesRead), chunkStream)
                        End Using
                        offset += bytesRead
                    End If
                Loop While bytesRead > 0
            End Using
            System.Diagnostics.Debug.WriteLine($"    Azure OK: {azurePath}/{nombreFinal}")
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"    Error subiendo a Azure: {ex.Message}")
            RegistrarLog($"Error subiendo a Azure: {ex.Message}", "ERROR", Session("usuario"), "SubirArchivoAzure", nombreArchivo)
        End Try
    End Sub
    Private Sub SubirBytesAzureConNombre(pdfBytes As Byte(), nombreArchivo As String, azurePath As String)
        Try
            Dim nombreSanitizado As String = SanitizarNombreArchivo(nombreArchivo)
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim partes As String() = azurePath.Split("/"c)
            Dim rutaAcum As String = ""
            For Each parte In partes
                If String.IsNullOrEmpty(parte) Then Continue For
                rutaAcum = If(String.IsNullOrEmpty(rutaAcum), parte, rutaAcum & "/" & parte)

                Dim dir = share.GetDirectoryClient(rutaAcum)
                If Not dir.Exists().Value Then
                    dir.Create()
                    System.Diagnostics.Debug.WriteLine($"    Carpeta creada: {rutaAcum}")
                End If
            Next
            Dim dirClient = share.GetDirectoryClient(azurePath)
            Dim nombreFinal As String = nombreSanitizado
            Dim fileClient = dirClient.GetFileClient(nombreFinal)
            If fileClient.Exists().Value Then
                Dim base$ = Path.GetFileNameWithoutExtension(nombreSanitizado)
                Dim ext$ = Path.GetExtension(nombreSanitizado)
                Dim n As Integer = 1
                Do
                    nombreFinal = $"{base}_{n}{ext}"
                    fileClient = dirClient.GetFileClient(nombreFinal)
                    n += 1
                Loop While fileClient.Exists().Value
                System.Diagnostics.Debug.WriteLine($"   Archivo ya existía, usando: {nombreFinal}")
            End If
            Using ms As New MemoryStream(pdfBytes)
                fileClient.Create(ms.Length)
                ms.Position = 0
                Dim blockSize As Integer = 4 * 1024 * 1024
                Dim buffer(blockSize - 1) As Byte
                Dim bytesRead As Integer
                Dim offset As Long = 0
                Do
                    bytesRead = ms.Read(buffer, 0, blockSize)
                    If bytesRead > 0 Then
                        Using chunkStream As New MemoryStream(buffer, 0, bytesRead)
                            fileClient.UploadRange(New HttpRange(offset, bytesRead), chunkStream)
                        End Using
                        offset += bytesRead
                    End If
                Loop While bytesRead > 0
            End Using
            System.Diagnostics.Debug.WriteLine($"    Azure OK: {azurePath}/{nombreFinal}")
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"    Error subiendo a Azure: {ex.Message}")
            RegistrarLog($"Error subiendo a Azure: {ex.Message}", "ERROR", Session("usuario"), "SubirBytesAzureConNombre", nombreArchivo)
        End Try
    End Sub
    Private Sub InsertarRegistroDirecto(noRadicacion As String,
                          cedula As String,
                          fechaSeleccionada As Date,
                          fechaInicio As Date,
                          fechaFin As Date,
                          dias As Integer,
                          diagnostico As String,
                          feccau As Date,
                          fechaCarga As Date,
                          usuarioCarga As String)
        Try
            Dim fechaCarpeta As String = fechaSeleccionada.ToString("yyyyMMdd")
            Dim nit As String = "800139545"
            Dim rutaNormal As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{cedula}"
            Dim rutaPendiente As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/PENDIENTES"
            Dim pdfExiste As Boolean = False
            Try
                Dim share As New ShareClient(connectionStringAzure, shareName)
                Dim dirNormal = share.GetDirectoryClient(rutaNormal)
                If dirNormal.Exists().Value Then
                    For Each item As ShareFileItem In dirNormal.GetFilesAndDirectories()
                        If Not item.IsDirectory AndAlso
                       item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                            pdfExiste = True
                            Exit For
                        End If
                    Next
                End If
                If Not pdfExiste Then
                    Dim dirPendiente = share.GetDirectoryClient(rutaPendiente)
                    If dirPendiente.Exists().Value Then
                        For Each item As ShareFileItem In dirPendiente.GetFilesAndDirectories()
                            If Not item.IsDirectory AndAlso
                           item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                                pdfExiste = True
                                Exit For
                            End If
                        Next
                    End If
                End If
            Catch ex As Exception
                System.Diagnostics.Debug.WriteLine($"Error verificando PDF en Azure: {ex.Message}")
                pdfExiste = False
            End Try
            If Not pdfExiste Then
                System.Diagnostics.Debug.WriteLine($"BLOQUEADO: No existe PDF en Azure para {noRadicacion} - Cédula: {cedula} - Ruta: {rutaNormal}")
                RegistrarLog($"Inserción bloqueada: no existe PDF en Azure para {noRadicacion} - Cédula: {cedula}",
                     "WARNING", usuarioCarga, "InsertarRegistro", noRadicacion)
                Return
            End If
            If String.IsNullOrEmpty(diagnostico) Then diagnostico = "9999"
            If diagnostico.Length > 8 Then diagnostico = diagnostico.Substring(0, 8)
            Dim prorga As String = "N"
            Dim flgrel As String = "S"
            Dim documentoAnexo As String = "1"
            Dim totalDocumentos As Integer = 1
            Dim origenEnfermedad As Integer = 1
            Dim tipoContingencia As Integer = 1
            Dim tipoAtencion As Integer = 1
            Dim tramite As Integer = 1
            Dim valinc As Integer = 1
            If fechaInicio = Date.MinValue Then fechaInicio = fechaSeleccionada
            If fechaFin = Date.MinValue Then fechaFin = fechaInicio
            If feccau = Date.MinValue Then feccau = fechaSeleccionada
            Dim diasCalculados As Integer = (fechaFin - fechaInicio).Days + 1
            If diasCalculados <= 0 Then diasCalculados = 1
            Using conn As New SqlClient.SqlConnection(databaseO)
                conn.Open()
                Dim sqlRadExacto As String = "SELECT COUNT(1) FROM RADICACIONES " &
                                     "WHERE NIT = @nit " &
                                     "AND NUMERO_IDENTIFICACION = @cedula " &
                                     "AND FECHA_INICIO_INCAPACIDAD = @fecInicio " &
                                     "AND FECHA_FIN_INCAPACIDAD = @fecFin"
                Using cmdRad As New SqlClient.SqlCommand(sqlRadExacto, conn)
                    cmdRad.Parameters.AddWithValue("@nit", nit)
                    cmdRad.Parameters.AddWithValue("@cedula", cedula)
                    cmdRad.Parameters.AddWithValue("@fecInicio", fechaInicio.Date)
                    cmdRad.Parameters.AddWithValue("@fecFin", fechaFin.Date)
                    Dim existeRad As Integer = CInt(cmdRad.ExecuteScalar())
                    If existeRad > 0 Then
                        System.Diagnostics.Debug.WriteLine($"    REGISTRO DUPLICADO EXACTO: {noRadicacion} (ya existe en RADICACIONES con mismas fechas)")
                        Dim sqlInsertDuplicado As String = "
                    INSERT INTO RADICACIONES_RESULTADO_CARGA 
                    (NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECRECEMP, FECHA_RECEPCION, 
                     FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, 
                     DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, 
                     TRAMITE, DOCUMENTO_ANEXO, TOTAL_DOCUMENTOS_ENTREGADOS, PRORGA, 
                     OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, 
                     TXTNUMINCEPS, FLGREL, FECCAU, VALINC, 
                     ESTADO_CARGA, FECUSUARIOCARGA, USUARIO_CARGA) 
                    VALUES 
                    (@noRad, @nit, @cedula, @fecRecEmp, @fecRecepcion, 
                     @fecInicio, @fecFin, @dias, 
                     @diagnostico, @origenEnfermedad, @tipoContingencia, @tipoAtencion, 
                     @tramite, @documentoAnexo, @totalDocumentos, @prorga, 
                     @observ, '', '', '', '', 
                     '', @flgrel, @feccau, @valinc, 
                     'DUPLICADA', @fechaCarga, @usuario)"
                        Using cmdInsert As New SqlClient.SqlCommand(sqlInsertDuplicado, conn)
                            cmdInsert.Parameters.AddWithValue("@noRad", noRadicacion)
                            cmdInsert.Parameters.AddWithValue("@nit", nit)
                            cmdInsert.Parameters.AddWithValue("@cedula", cedula)
                            cmdInsert.Parameters.AddWithValue("@fecRecEmp", fechaSeleccionada.Date)
                            cmdInsert.Parameters.AddWithValue("@fecRecepcion", fechaSeleccionada.Date)
                            cmdInsert.Parameters.AddWithValue("@fecInicio", fechaInicio.Date)
                            cmdInsert.Parameters.AddWithValue("@fecFin", fechaFin.Date)
                            cmdInsert.Parameters.AddWithValue("@dias", diasCalculados)
                            cmdInsert.Parameters.AddWithValue("@diagnostico", diagnostico)
                            cmdInsert.Parameters.AddWithValue("@origenEnfermedad", origenEnfermedad)
                            cmdInsert.Parameters.AddWithValue("@tipoContingencia", tipoContingencia)
                            cmdInsert.Parameters.AddWithValue("@tipoAtencion", tipoAtencion)
                            cmdInsert.Parameters.AddWithValue("@tramite", tramite)
                            cmdInsert.Parameters.AddWithValue("@documentoAnexo", documentoAnexo)
                            cmdInsert.Parameters.AddWithValue("@totalDocumentos", totalDocumentos)
                            cmdInsert.Parameters.AddWithValue("@prorga", prorga)
                            cmdInsert.Parameters.AddWithValue("@observ", "")
                            cmdInsert.Parameters.AddWithValue("@flgrel", flgrel)
                            cmdInsert.Parameters.AddWithValue("@feccau", feccau.Date)
                            cmdInsert.Parameters.AddWithValue("@valinc", valinc)
                            cmdInsert.Parameters.AddWithValue("@fechaCarga", fechaCarga)
                            cmdInsert.Parameters.AddWithValue("@usuario", usuarioCarga)
                            cmdInsert.ExecuteNonQuery()
                        End Using
                        RegistrarLog($"Registro duplicado detectado: {noRadicacion} - Cédula: {cedula}, Fechas: {fechaInicio:dd/MM/yyyy} - {fechaFin:dd/MM/yyyy}",
                             "WARNING", usuarioCarga, "InsertarRegistro", noRadicacion)
                        Return
                    End If
                End Using
                Dim sqlInsert As String = "
            INSERT INTO RADICACIONES_RESULTADO_CARGA 
            (NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECRECEMP, FECHA_RECEPCION, 
             FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, 
             DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, 
             TRAMITE, DOCUMENTO_ANEXO, TOTAL_DOCUMENTOS_ENTREGADOS, PRORGA, 
             OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, 
             TXTNUMINCEPS, FLGREL, FECCAU, VALINC, 
             ESTADO_CARGA, FECUSUARIOCARGA, USUARIO_CARGA) 
            VALUES 
            (@noRad, @nit, @cedula, @fecRecEmp, @fecRecepcion, 
             @fecInicio, @fecFin, @dias, 
             @diagnostico, @origenEnfermedad, @tipoContingencia, @tipoAtencion, 
             @tramite, @documentoAnexo, @totalDocumentos, @prorga, 
             @observ, '', '', '', '', 
             '', @flgrel, @feccau, @valinc, 
             @estadoCarga, @fechaCarga, @usuario)"
                Using cmd As New SqlClient.SqlCommand(sqlInsert, conn)
                    cmd.Parameters.AddWithValue("@noRad", noRadicacion)
                    cmd.Parameters.AddWithValue("@nit", nit)
                    cmd.Parameters.AddWithValue("@cedula", cedula)
                    cmd.Parameters.AddWithValue("@fecRecEmp", fechaSeleccionada.Date)
                    cmd.Parameters.AddWithValue("@fecRecepcion", fechaSeleccionada.Date)
                    cmd.Parameters.AddWithValue("@fecInicio", fechaInicio.Date)
                    cmd.Parameters.AddWithValue("@fecFin", fechaFin.Date)
                    cmd.Parameters.AddWithValue("@dias", diasCalculados)
                    cmd.Parameters.AddWithValue("@diagnostico", diagnostico)
                    cmd.Parameters.AddWithValue("@origenEnfermedad", origenEnfermedad)
                    cmd.Parameters.AddWithValue("@tipoContingencia", tipoContingencia)
                    cmd.Parameters.AddWithValue("@tipoAtencion", tipoAtencion)
                    cmd.Parameters.AddWithValue("@tramite", tramite)
                    cmd.Parameters.AddWithValue("@documentoAnexo", documentoAnexo)
                    cmd.Parameters.AddWithValue("@totalDocumentos", totalDocumentos)
                    cmd.Parameters.AddWithValue("@prorga", prorga)
                    cmd.Parameters.AddWithValue("@observ", "")
                    cmd.Parameters.AddWithValue("@flgrel", flgrel)
                    cmd.Parameters.AddWithValue("@feccau", feccau.Date)
                    cmd.Parameters.AddWithValue("@valinc", valinc)
                    cmd.Parameters.AddWithValue("@estadoCarga", "PENDIENTE")
                    cmd.Parameters.AddWithValue("@fechaCarga", fechaCarga)
                    cmd.Parameters.AddWithValue("@usuario", usuarioCarga)
                    cmd.ExecuteNonQuery()
                    System.Diagnostics.Debug.WriteLine($"    INSERTADO BD: {noRadicacion}")
                End Using
                Dim idRegistro As Integer = 0
                Dim sqlId As String = "SELECT TOP 1 ID FROM RADICACIONES_RESULTADO_CARGA " &
                               "WHERE NO_RADICACION = @noRad AND NUMERO_IDENTIFICACION = @cedula " &
                               "ORDER BY ID DESC"
                Using cmdId As New SqlClient.SqlCommand(sqlId, conn)
                    cmdId.Parameters.AddWithValue("@noRad", noRadicacion)
                    cmdId.Parameters.AddWithValue("@cedula", cedula)
                    Dim result = cmdId.ExecuteScalar()
                    If result IsNot Nothing Then idRegistro = CInt(result)
                End Using
                If idRegistro = 0 Then
                    System.Diagnostics.Debug.WriteLine($"    No se pudo obtener ID para {noRadicacion}")
                    Return
                End If
                Dim estadoCarga As String = "OK"
                Dim mensajes As New List(Of String)
                Dim sqlEmp As String = "SELECT COUNT(1) FROM EMPLEADO " &
                                "WHERE NUMERO_IDENTIFICACION = @cedula AND NIT_EMPRESA = @nit"
                Using cmdEmp As New SqlClient.SqlCommand(sqlEmp, conn)
                    cmdEmp.Parameters.AddWithValue("@cedula", cedula)
                    cmdEmp.Parameters.AddWithValue("@nit", nit)
                    Dim existeEmp As Integer = CInt(cmdEmp.ExecuteScalar())
                    If existeEmp = 0 Then
                        estadoCarga = "EMPLEADO NO EXISTE"
                        mensajes.Add("Empleado no existe en el sistema")
                    End If
                End Using
                If estadoCarga = "OK" AndAlso diagnostico = "9999" Then
                    estadoCarga = "DIAGNOSTICO NO EXISTE"
                    mensajes.Add("Diagnóstico no encontrado en el PDF")
                End If
                If estadoCarga = "OK" Then
                    Dim diasValidos As Integer = (fechaFin - fechaInicio).Days + 1
                    If diasValidos <> diasCalculados Then
                        estadoCarga = "DIAS INCORRECTOS"
                        mensajes.Add($"Días calculados: {diasValidos}, Días recibidos: {diasCalculados}")
                    End If
                End If
                Dim sqlUpdate As String = "UPDATE RADICACIONES_RESULTADO_CARGA " &
                                   "SET ESTADO_CARGA = @estado WHERE ID = @id"
                Using cmdUpd As New SqlClient.SqlCommand(sqlUpdate, conn)
                    cmdUpd.Parameters.AddWithValue("@estado", estadoCarga)
                    cmdUpd.Parameters.AddWithValue("@id", idRegistro)
                    cmdUpd.ExecuteNonQuery()
                End Using
                System.Diagnostics.Debug.WriteLine($"    ESTADO ACTUALIZADO: {estadoCarga} para {noRadicacion}")
                If mensajes.Count > 0 Then
                    System.Diagnostics.Debug.WriteLine($"      Motivos: {String.Join(", ", mensajes)}")
                End If
            End Using
            Dim fechaDesde As Date = fechaSeleccionada.Date
            Dim fechaHasta As Date = fechaSeleccionada.Date
            If Not String.IsNullOrEmpty(txtFecDesde.Text) AndAlso Not String.IsNullOrEmpty(txtFecHasta.Text) Then
                If Date.TryParse(txtFecDesde.Text, fechaDesde) AndAlso Date.TryParse(txtFecHasta.Text, fechaHasta) Then
                    CargarGridFormularios(fechaDesde, fechaHasta, nit)
                    MostrarBotones()
                End If
            End If
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"    Error en BD: {ex.Message}")
            RegistrarLog($"Error insertando {noRadicacion}: {ex.Message}", "ERROR", usuarioCarga, "InsertarRegistro", noRadicacion)
            Throw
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
            Session("origen") = "ProcesoDriveTalma"
            Session("fechaDesde") = txtFecDesde.Text
            Session("fechaHasta") = txtFecHasta.Text
            If estadoCarga = "DIAGNOSTICO NO EXISTE" Then
                Session("numeroRadicado") = NO_RADICACION
                Response.Redirect("~/RegistrarAjusteDiagnostico.aspx", False)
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
            If estadoCarga.ToUpper() = "Posible existe" Then
                Dim cc As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim ID As String = GridView1.DataKeys(filaSeleccionar.RowIndex).Values("ID").ToString().Trim()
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
                Session("origenPosibleExiste") = "ProcesoDriveTalma"
                Session("fechaDesde") = txtFecDesde.Text
                Session("fechaHasta") = txtFecHasta.Text
                Response.Redirect("~/RegistrarValPosibleExiste.aspx", False)
            Else
                reportarAdvertencia($"El registro tiene estado '{estadoCarga}'. Esta acción solo aplica para 'Empleado no existe'.")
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
                Response.Redirect("~/RegistrarEmpleados.aspx?cargaIncap=DesdeGestorT", False)
            Else
                reportarAdvertencia($"El registro tiene estado '{estadoCarga}'. Esta acción solo aplica para 'Empleado no existe'.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function SanitizarNombreArchivo(nombreOriginal As String) As String
        Dim caracteresInvalidos As Char() = {
        "/", "\", ":", "*", "?", """", "<", ">", "|",
        "á", "é", "í", "ó", "ú", "ñ", "Á", "É", "Í", "Ó", "Ú", "Ñ"
    }
        Dim nombreSanitizado As String = nombreOriginal
        For Each c In caracteresInvalidos
            nombreSanitizado = nombreSanitizado.Replace(c, "_")
        Next
        While nombreSanitizado.Contains("  ")
            nombreSanitizado = nombreSanitizado.Replace("  ", " ")
        End While
        If nombreSanitizado.Length > 200 Then
            nombreSanitizado = nombreSanitizado.Substring(0, 200)
        End If
        Return nombreSanitizado
    End Function
    Private Sub SubirBytesAzure(pdfBytes As Byte(),
                              nombreArchivo As String,
                              azurePath As String)
        Try
            Dim share As New ShareClient(connectionStringAzure, shareName)

            Dim partes As String() = azurePath.Split("/"c)
            Dim rutaAcum As String = ""
            For Each parte In partes
                If String.IsNullOrEmpty(parte) Then Continue For
                rutaAcum = If(String.IsNullOrEmpty(rutaAcum),
                          parte, rutaAcum & "/" & parte)
                Dim dir = share.GetDirectoryClient(rutaAcum)
                If Not dir.Exists().Value Then dir.Create()
            Next

            Dim dirClient = share.GetDirectoryClient(azurePath)
            Dim fileClient = dirClient.GetFileClient(nombreArchivo)

            If fileClient.Exists().Value Then
                Dim base$ = Path.GetFileNameWithoutExtension(nombreArchivo)
                Dim ext$ = Path.GetExtension(nombreArchivo)
                Dim n As Integer = 1
                Do
                    fileClient = dirClient.GetFileClient($"{base}_{n}{ext}")
                    n += 1
                Loop While fileClient.Exists().Value
            End If

            Using ms As New MemoryStream(pdfBytes)
                fileClient.Create(ms.Length)
                Dim blockSize As Integer = 4 * 1024 * 1024
                Dim buf(blockSize - 1) As Byte
                Dim read As Integer
                Dim offset As Long = 0
                Do
                    read = ms.Read(buf, 0, blockSize)
                    If read > 0 Then
                        Using chunk As New MemoryStream(buf, 0, read)
                            fileClient.UploadRange(New HttpRange(offset, read), chunk)
                        End Using
                        offset += read
                    End If
                Loop While read > 0
            End Using

            System.Diagnostics.Debug.WriteLine($" Azure OK: {azurePath}/{nombreArchivo}")

        Catch ex As Exception
            SyncLock _errores
                _errores.Add($"Error Azure '{nombreArchivo}': {ex.Message}")
            End SyncLock
        End Try
    End Sub
    Private Function HacerLoginYCapturarCookies() As Boolean
        Try
            Dim opciones As New ChromeOptions()
            opciones.AddArgument("--start-maximized")
            opciones.AddArgument("--disable-gpu")
            opciones.AddArgument("--no-sandbox")
            opciones.AddArgument("--disable-dev-shm-usage")
            opciones.AddArgument("--disable-blink-features=AutomationControlled")
            opciones.AddExcludedArgument("enable-automation")

            Try
                Dim rutaBase As String = Server.MapPath("~/WebDrivers/")
                If Not System.IO.Directory.Exists(rutaBase) Then
                    System.IO.Directory.CreateDirectory(rutaBase)
                    System.Diagnostics.Debug.WriteLine($"Carpeta creada: {rutaBase}")
                End If

                Dim driverManager As New WebDriverManager.DriverManager()
                Dim chromeVersion As String = ObtenerVersionChrome()
                If String.IsNullOrEmpty(chromeVersion) Then
                    chromeVersion = "150.0.7871.115"
                End If
                System.Diagnostics.Debug.WriteLine($"Versión de Chrome: {chromeVersion}")

                Dim driverPath As String = DescargarChromeDriverManual(rutaBase, chromeVersion)
                If String.IsNullOrEmpty(driverPath) OrElse Not System.IO.File.Exists(driverPath) Then
                    _errores.Add("No se pudo descargar/instalar ChromeDriver")
                    Return False
                End If
                System.Diagnostics.Debug.WriteLine($"ChromeDriver en: {driverPath}")

                Dim servicio As ChromeDriverService = ChromeDriverService.CreateDefaultService(rutaBase)
                servicio.HideCommandPromptWindow = False
                servicio.SuppressInitialDiagnosticInformation = False
                _driver = New ChromeDriver(servicio, opciones)
                _driver.Manage().Timeouts().PageLoad = TimeSpan.FromSeconds(60)
                System.Diagnostics.Debug.WriteLine("ChromeDriver cargado correctamente")

            Catch exDriver As Exception
                System.Diagnostics.Debug.WriteLine($"Error configurando ChromeDriver: {exDriver.Message}")
                _errores.Add($"Error configurando ChromeDriver: {exDriver.Message}")

                Try
                    Dim rutaBase As String = Server.MapPath("~/WebDrivers/")
                    If Not System.IO.Directory.Exists(rutaBase) Then
                        System.IO.Directory.CreateDirectory(rutaBase)
                    End If

                    Dim servicio As ChromeDriverService = ChromeDriverService.CreateDefaultService(rutaBase)
                    servicio.HideCommandPromptWindow = False
                    servicio.SuppressInitialDiagnosticInformation = False
                    _driver = New ChromeDriver(servicio, opciones)
                    System.Diagnostics.Debug.WriteLine("Usando ChromeDriver existente como fallback")
                Catch exFallback As Exception
                    _errores.Add($"Error en fallback: {exFallback.Message}")
                    Return False
                End Try
            End Try

            ' ========== NAVEGAR A LA NUEVA URL DE SHAREPOINT ==========
            _driver.Navigate().GoToUrl(SHAREPOINT_URL)
            System.Threading.Thread.Sleep(3000)

            Dim loginOk As Boolean = EsperarLoginManualMejorado(TIMEOUT_LOGIN_SEGUNDOS)
            If Not loginOk Then
                _errores.Add("Tiempo de espera de login agotado")
                Return False
            End If

            ' ========== VERIFICAR QUE ESTAMOS EN EL DOMINIO CORRECTO ==========
            Dim urlActual As String = _driver.Url.ToLower()
            If Not urlActual.Contains("talmamail-my.sharepoint.com") Then
                _errores.Add($"No se pudo autenticar en el dominio correcto. URL actual: {_driver.Url}")
                Return False
            End If

            ' ========== CAPTURAR COOKIES ==========
            Dim cookies = _driver.Manage().Cookies.AllCookies
            If cookies Is Nothing OrElse cookies.Count = 0 Then
                _errores.Add("No se capturaron cookies después del login")
                Return False
            End If

            _cookieHeader = String.Join("; ", cookies.Select(Function(c) c.Name & "=" & c.Value))
            System.Diagnostics.Debug.WriteLine($"Cookies capturadas: {cookies.Count}")

            ' ========== CONFIGURAR HTTPCLIENT ==========
            Dim handler As New Net.Http.HttpClientHandler()
            handler.UseCookies = False
            handler.AllowAutoRedirect = True
            _httpClient = New Net.Http.HttpClient(handler)
            _httpClient.Timeout = TimeSpan.FromSeconds(120)
            _httpClient.DefaultRequestHeaders.Add("Cookie", _cookieHeader)
            _httpClient.DefaultRequestHeaders.Add("Accept", "application/json;odata=verbose")
            _httpClient.DefaultRequestHeaders.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36")

            System.Diagnostics.Debug.WriteLine("Login exitoso en talmamail-my.sharepoint.com")
            Return True

        Catch ex As Exception
            _errores.Add($"Error en login: {ex.Message}")
            System.Diagnostics.Debug.WriteLine($"Error detallado: {ex.ToString()}")
            Return False
        End Try
    End Function
    Private Function DescargarChromeDriverManual(rutaDestino As String, chromeVersion As String) As String
        Try
            Dim versionMayor As String = chromeVersion.Split("."c)(0)
            Dim urlDescarga As String = $"https://edgedl.me.gvt1.com/edgedl/chrome/chrome-for-testing/{chromeVersion}/win64/chromedriver-win64.zip"
            System.Diagnostics.Debug.WriteLine($"Descargando ChromeDriver desde: {urlDescarga}")
            Dim nombreZip As String = "chromedriver-win64.zip"
            Dim rutaZip As String = Path.Combine(rutaDestino, nombreZip)
            Dim rutaDriver As String = Path.Combine(rutaDestino, "chromedriver.exe")
            If System.IO.File.Exists(rutaDriver) Then
                System.Diagnostics.Debug.WriteLine("ChromeDriver ya existe, verificando...")
                Try
                    Dim servicio = ChromeDriverService.CreateDefaultService(rutaDestino)
                    Using driver As New ChromeDriver(servicio)
                        Dim driverVersion = driver.Capabilities.GetCapability("browserVersion")?.ToString()
                        If Not String.IsNullOrEmpty(driverVersion) AndAlso driverVersion.StartsWith(versionMayor) Then
                            System.Diagnostics.Debug.WriteLine("ChromeDriver existente es compatible")
                            Return rutaDriver
                        End If
                    End Using
                Catch
                    System.Diagnostics.Debug.WriteLine("ChromeDriver existente no es compatible o está corrupto")
                    Try
                        System.IO.File.Delete(rutaDriver)
                    Catch
                    End Try
                End Try
            End If
            Using client As New Net.WebClient()
                client.DownloadFile(urlDescarga, rutaZip)
            End Using
            System.Diagnostics.Debug.WriteLine("Descarga completada, extrayendo...")
            Using archive As System.IO.Compression.ZipArchive = System.IO.Compression.ZipFile.OpenRead(rutaZip)
                For Each entry As System.IO.Compression.ZipArchiveEntry In archive.Entries
                    If entry.Name = "chromedriver.exe" Then
                        Dim rutaExtraida As String = Path.Combine(rutaDestino, entry.Name)
                        entry.ExtractToFile(rutaExtraida, True)
                        System.Diagnostics.Debug.WriteLine($"Driver extraído: {rutaExtraida}")
                        Exit For
                    End If
                Next
            End Using
            Try
                System.IO.File.Delete(rutaZip)
            Catch
            End Try
            If System.IO.File.Exists(rutaDriver) Then
                System.Diagnostics.Debug.WriteLine("ChromeDriver instalado correctamente")
                Return rutaDriver
            Else
                System.Diagnostics.Debug.WriteLine("No se encontró chromedriver.exe en el ZIP")
                Return ""
            End If

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error descargando ChromeDriver: {ex.Message}")
            Return ""
        End Try
    End Function

    Private Function ObtenerVersionChrome() As String
        Try
            Dim key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(
            "SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe")

            If key IsNot Nothing Then
                Dim chromePath As String = key.GetValue("").ToString()
                If Not String.IsNullOrEmpty(chromePath) AndAlso System.IO.File.Exists(chromePath) Then
                    Dim fileVersion = System.Diagnostics.FileVersionInfo.GetVersionInfo(chromePath)
                    If fileVersion IsNot Nothing AndAlso Not String.IsNullOrEmpty(fileVersion.FileVersion) Then
                        System.Diagnostics.Debug.WriteLine($"Chrome version from registry: {fileVersion.FileVersion}")
                        Return fileVersion.FileVersion
                    End If
                End If
            End If
            Dim rutasPosibles As String() = {
            "C:\Program Files\Google\Chrome\Application\chrome.exe",
            "C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
        }
            For Each ruta In rutasPosibles
                If System.IO.File.Exists(ruta) Then
                    Dim fileVersion = System.Diagnostics.FileVersionInfo.GetVersionInfo(ruta)
                    If fileVersion IsNot Nothing AndAlso Not String.IsNullOrEmpty(fileVersion.FileVersion) Then
                        System.Diagnostics.Debug.WriteLine($"Chrome version from path: {fileVersion.FileVersion}")
                        Return fileVersion.FileVersion
                    End If
                End If
            Next
            System.Diagnostics.Debug.WriteLine("No se pudo detectar versión de Chrome, usando versión por defecto")
            Return "150.0.7871.115"
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error obteniendo versión de Chrome: {ex.Message}")
            Return "150.0.7871.115"
        End Try
    End Function
    Private Function ExtraerNumeroIdentificacionDelPDF(pdfBytes As Byte(), Optional nombreArchivo As String = "") As String
        Try
            If Not String.IsNullOrEmpty(nombreArchivo) Then
                Dim numeroDesdeNombre As String = ExtraerNumeroDesdeNombreArchivo(nombreArchivo)
                If Not String.IsNullOrEmpty(numeroDesdeNombre) Then
                    System.Diagnostics.Debug.WriteLine($" [NIVEL 1] Número extraído del nombre: {numeroDesdeNombre}")
                    Return numeroDesdeNombre
                End If
            End If
            Dim textoCompleto As New System.Text.StringBuilder()
            Dim pdfTieneTexto As Boolean = False
            Using ms As New MemoryStream(pdfBytes)
                Try
                    Using pdfDoc As UglyToad.PdfPig.PdfDocument = UglyToad.PdfPig.PdfDocument.Open(ms)
                        For Each page As UglyToad.PdfPig.Content.Page In pdfDoc.GetPages()
                            Dim pageText As String = page.Text
                            If Not String.IsNullOrWhiteSpace(pageText) Then
                                textoCompleto.AppendLine(pageText)
                                pdfTieneTexto = True
                            End If
                        Next
                    End Using
                Catch ex As Exception
                    System.Diagnostics.Debug.WriteLine($"[NIVEL 2] Error leyendo texto PDF: {ex.Message}")
                End Try
            End Using
            If pdfTieneTexto Then
                Dim texto As String = textoCompleto.ToString()
                System.Diagnostics.Debug.WriteLine($"[NIVEL 2] Texto extraído (500 chars): {texto.Substring(0, Math.Min(500, texto.Length))}")
                Dim numeroDesdeTexto As String = BuscarNumeroIdentificacionEnTexto(texto)
                If Not String.IsNullOrEmpty(numeroDesdeTexto) Then
                    System.Diagnostics.Debug.WriteLine($" [NIVEL 2] Número encontrado en texto: {numeroDesdeTexto}")
                    Return numeroDesdeTexto
                End If
                Dim numeroGenerico As String = BuscarNumeroGenerico(texto)
                If Not String.IsNullOrEmpty(numeroGenerico) Then
                    System.Diagnostics.Debug.WriteLine($" [NIVEL 2] Número genérico encontrado: {numeroGenerico}")
                    Return numeroGenerico
                End If
            End If
            If TesseractDisponible() Then
                System.Diagnostics.Debug.WriteLine("[NIVEL 3] Intentando OCR sobre imágenes del PDF...")
                Dim textoOCR As String = ExtraerTextoConOCRTotal(pdfBytes)
                If Not String.IsNullOrWhiteSpace(textoOCR) Then
                    System.Diagnostics.Debug.WriteLine($"[NIVEL 3] Texto OCR (500 chars): {textoOCR.Substring(0, Math.Min(500, textoOCR.Length))}")
                    Dim numeroDesdeOCR As String = BuscarNumeroIdentificacionEnTexto(textoOCR)
                    If Not String.IsNullOrEmpty(numeroDesdeOCR) Then
                        System.Diagnostics.Debug.WriteLine($" [NIVEL 3] Número encontrado con OCR: {numeroDesdeOCR}")
                        Return numeroDesdeOCR
                    End If
                    Dim numeroGenericoOCR As String = BuscarNumeroGenerico(textoOCR)
                    If Not String.IsNullOrEmpty(numeroGenericoOCR) Then
                        System.Diagnostics.Debug.WriteLine($"[NIVEL 3] Número genérico OCR: {numeroGenericoOCR}")
                        Return numeroGenericoOCR
                    End If
                End If
            Else
                System.Diagnostics.Debug.WriteLine("[NIVEL 3] Tesseract no disponible, saltando OCR.")
            End If
            If Not String.IsNullOrEmpty(nombreArchivo) Then
                Dim patronFallback As New System.Text.RegularExpressions.Regex("\b(\d{8,12})\b")
                Dim matchFallback = patronFallback.Match(Path.GetFileNameWithoutExtension(nombreArchivo))
                If matchFallback.Success Then
                    System.Diagnostics.Debug.WriteLine($" [NIVEL 4] Número fallback del nombre: {matchFallback.Groups(1).Value}")
                    Return matchFallback.Groups(1).Value
                End If
            End If
            System.Diagnostics.Debug.WriteLine("No se encontró número de identificación por ningún método.")
            Return String.Empty
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error general extrayendo número: {ex.Message}")
            RegistrarLog($"Error extrayendo número de identificación: {ex.Message}", "ERROR",
                     Session("usuario"), "ExtraerNumeroPDF", nombreArchivo)
            Return String.Empty
        End Try
    End Function
    Private Function ExtraerTextoConOCR(page As UglyToad.PdfPig.Content.Page) As String
        Try
            Dim imagenes = page.GetImages()
            Dim textoTotal As New System.Text.StringBuilder()
            For Each imgData In imagenes
                Try
                    Dim rawBytes As Byte() = imgData.RawBytes.ToArray()
                    If rawBytes Is Nothing OrElse rawBytes.Length < 500 Then
                        Continue For
                    End If
                    Dim bmp As Bitmap = Nothing
                    Try
                        Using ms As New MemoryStream(rawBytes)
                            bmp = New Bitmap(ms)
                        End Using
                    Catch
                        Dim tempFile = Path.GetTempFileName() & ".jpg"
                        Try
                            File.WriteAllBytes(tempFile, rawBytes)
                            bmp = New Bitmap(tempFile)
                            File.Delete(tempFile)
                        Catch
                            Continue For
                        End Try
                    End Try
                    If bmp IsNot Nothing AndAlso bmp.Width > 0 AndAlso bmp.Height > 0 Then
                        Dim bmpProcesada As Bitmap = PreprocesarImagenParaOCR(bmp)
                        Using engine As New TesseractEngine(Server.MapPath("~/tessdata"), "spa", EngineMode.Default)
                            engine.SetVariable("tessedit_char_whitelist", "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789.,-:áéíóúñÁÉÍÓÚÑ/()")
                            engine.SetVariable("preserve_interword_spaces", "1")
                            engine.SetVariable("tessedit_pageseg_mode", "3")

                            Using pixImg As Pix = Pix.LoadFromMemory(BitmapToBytes(bmpProcesada))
                                Using ocrPage As Tesseract.Page = engine.Process(pixImg)
                                    Dim texto As String = ocrPage.GetText()
                                    If Not String.IsNullOrWhiteSpace(texto) Then
                                        textoTotal.AppendLine(texto)
                                    End If
                                End Using
                            End Using
                        End Using
                        bmpProcesada.Dispose()
                        bmp.Dispose()
                    End If
                Catch ex As Exception
                    System.Diagnostics.Debug.WriteLine($"Error procesando imagen en OCR: {ex.Message}")
                    Continue For
                End Try
            Next
            Return textoTotal.ToString()
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error en ExtraerTextoConOCR: {ex.Message}")
            Return String.Empty
        End Try
    End Function

    Private Function EsCedulaValida(numero As String) As Boolean
        If String.IsNullOrEmpty(numero) Then Return False

        numero = New String(numero.Where(Function(c) Char.IsDigit(c)).ToArray())

        If numero.Length < 7 OrElse numero.Length > 12 Then Return False
        If numero.All(Function(c) c = "0"c) Then Return False

        ' Validar que no sea un número de teléfono o fecha
        Dim prefijosInvalidos As String() = {"300", "301", "302", "310", "311", "312", "313", "314", "315", "316", "317", "318", "319", "320", "321", "322", "323", "324", "325", "326", "327", "328", "329", "601", "602", "604", "605", "606", "607", "608", "609", "800", "900", "860", "830", "890"}

        For Each prefijo In prefijosInvalidos
            If numero.StartsWith(prefijo) AndAlso numero.Length >= 9 Then
                Return False
            End If
        Next

        ' Validar que no sea una fecha
        If EsFechaEvidente(numero) Then Return False

        Return True
    End Function

    Private Function ExtraerFechaGenerica(texto As String) As Date
        Try
            Dim formatos As String() = {
            "\b(\d{1,2})[/-](\d{1,2})[/-](\d{4})\b",
            "\b(\d{4})[/-](\d{1,2})[/-](\d{1,2})\b",
            "\b(\d{1,2})\s+de\s+([A-Za-záéíóúñ]+)\s+de\s+(\d{4})\b"
        }
            For Each formato In formatos
                Dim match = System.Text.RegularExpressions.Regex.Match(texto, formato, System.Text.RegularExpressions.RegexOptions.IgnoreCase)
                If match.Success Then
                    Dim dia, mes, anio As Integer
                    If match.Groups.Count = 4 Then
                        If formato.Contains("de") Then
                            Integer.TryParse(match.Groups(1).Value, dia)
                            mes = ConvertirMesTextoANumero(match.Groups(2).Value)
                            Integer.TryParse(match.Groups(3).Value, anio)
                        ElseIf match.Groups(1).Value.Length = 4 Then
                            Integer.TryParse(match.Groups(1).Value, anio)
                            Integer.TryParse(match.Groups(2).Value, mes)
                            Integer.TryParse(match.Groups(3).Value, dia)
                        Else
                            Integer.TryParse(match.Groups(1).Value, dia)
                            Integer.TryParse(match.Groups(2).Value, mes)
                            Integer.TryParse(match.Groups(3).Value, anio)
                        End If
                        If dia > 0 AndAlso mes > 0 AndAlso mes <= 12 AndAlso anio > 0 Then
                            Try
                                Return New Date(anio, mes, dia)
                            Catch
                            End Try
                        End If
                    End If
                End If
            Next
            Return Date.MinValue
        Catch ex As Exception
            Return Date.MinValue
        End Try
    End Function

    ''' <summary>
    ''' Descarga toda la carpeta de Azure para una fecha específica
    ''' </summary>
    ''' <param name="fecha">Fecha a descargar</param>
    ''' <param name="rutaDestinoLocal">Ruta local donde guardar los archivos</param>
    ''' <returns>Lista de archivos descargados</returns>
    Private Function DescargarCarpetaAzureCompleta(fecha As Date, rutaDestinoLocal As String) As List(Of String)
        Dim archivosDescargados As New List(Of String)

        Try
            ' Formatear fecha para la carpeta en Azure
            Dim fechaCarpeta As String = fecha.ToString("yyyyMMdd")
            Dim nit As String = "800139545"

            ' Ruta base en Azure
            Dim rutaBaseAzure As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}"

            ' Crear carpeta local si no existe
            If Not Directory.Exists(rutaDestinoLocal) Then
                Directory.CreateDirectory(rutaDestinoLocal)
            End If

            ' Conectar a Azure
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dirBase As ShareDirectoryClient = share.GetDirectoryClient(rutaBaseAzure)

            If Not dirBase.Exists().Value Then
                Throw New Exception($"La carpeta '{rutaBaseAzure}' no existe en Azure")
            End If

            System.Diagnostics.Debug.WriteLine($"=== DESCARGANDO CARPETA: {rutaBaseAzure} ===")

            ' Recorrer todas las subcarpetas y archivos
            Dim totalArchivos As Integer = 0
            Dim totalPdfs As Integer = 0

            ' Procesar recursivamente
            ProcesarDirectorioAzureRecursivo(dirBase, rutaDestinoLocal, archivosDescargados, totalArchivos, totalPdfs)

            System.Diagnostics.Debug.WriteLine($"=== DESCARGA COMPLETADA ===")
            System.Diagnostics.Debug.WriteLine($"  Total archivos: {totalArchivos}")
            System.Diagnostics.Debug.WriteLine($"  Total PDFs: {totalPdfs}")
            System.Diagnostics.Debug.WriteLine($"  Ruta local: {rutaDestinoLocal}")

            Return archivosDescargados

        Catch ex As Exception
            RegistrarLog($"Error descargando carpeta Azure: {ex.Message}", "ERROR",
                     Session("usuario")?.ToString(), "DescargarCarpetaAzure", fecha.ToString("yyyyMMdd"))
            Throw
        End Try
    End Function

    ''' <summary>
    ''' Procesa recursivamente un directorio de Azure
    ''' </summary>
    Private Sub ProcesarDirectorioAzureRecursivo(
    dirClient As ShareDirectoryClient,
    rutaLocalBase As String,
    ByRef archivosDescargados As List(Of String),
    ByRef totalArchivos As Integer,
    ByRef totalPdfs As Integer)

        Try
            ' Obtener el nombre de la carpeta actual
            Dim nombreCarpeta As String = dirClient.Name
            If String.IsNullOrEmpty(nombreCarpeta) Then
                nombreCarpeta = Path.GetFileName(dirClient.Path)
            End If

            ' Crear carpeta local correspondiente
            Dim rutaLocalCarpeta As String = Path.Combine(rutaLocalBase, nombreCarpeta)
            If Not Directory.Exists(rutaLocalCarpeta) Then
                Directory.CreateDirectory(rutaLocalCarpeta)
            End If

            ' Procesar archivos de la carpeta actual
            For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                If item.IsDirectory Then
                    ' Procesar subcarpeta recursivamente
                    Dim subDirClient = dirClient.GetSubdirectoryClient(item.Name)
                    ProcesarDirectorioAzureRecursivo(subDirClient, rutaLocalCarpeta, archivosDescargados, totalArchivos, totalPdfs)
                Else
                    ' Descargar archivo
                    Try
                        Dim fileClient = dirClient.GetFileClient(item.Name)
                        Dim rutaLocalArchivo As String = Path.Combine(rutaLocalCarpeta, item.Name)

                        ' Descargar archivo
                        Using tmpStream As New MemoryStream()
                            Dim download = fileClient.Download()
                            Using stream As Stream = download.Value.Content
                                stream.CopyTo(tmpStream)
                            End Using

                            tmpStream.Position = 0
                            Dim fileBytes As Byte() = tmpStream.ToArray()

                            ' Si es PDF, intentar desbloquearlo
                            If item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                                Try
                                    ' Intentar desbloquear con diferentes passwords
                                    Dim password As String = ""

                                    ' Buscar password desde el nombre de la carpeta padre
                                    Dim dirPadre As String = Path.GetFileName(Path.GetDirectoryName(dirClient.Path))
                                    If IsNumeric(dirPadre) AndAlso dirPadre.Length >= 7 Then
                                        password = dirPadre
                                    End If

                                    fileBytes = DesbloquearPdfParaFusion(fileBytes, password, item.Name)
                                    totalPdfs += 1
                                Catch ex As Exception
                                    System.Diagnostics.Debug.WriteLine($"  No se pudo desbloquear {item.Name}: {ex.Message}")
                                    ' Guardar el PDF bloqueado igualmente
                                End Try
                            End If

                            ' Guardar archivo localmente
                            File.WriteAllBytes(rutaLocalArchivo, fileBytes)
                            archivosDescargados.Add($"{item.Name} → {rutaLocalArchivo}")
                            totalArchivos += 1

                            System.Diagnostics.Debug.WriteLine($"  Descargado: {item.Name} ({fileBytes.Length} bytes)")

                        End Using

                    Catch ex As Exception
                        RegistrarLog($"Error descargando {item.Name}: {ex.Message}", "WARNING",
                                 Session("usuario")?.ToString(), "DescargarCarpetaAzure", item.Name)
                    End Try
                End If
            Next

        Catch ex As Exception
            RegistrarLog($"Error procesando directorio {dirClient.Path}: {ex.Message}", "ERROR",
                     Session("usuario")?.ToString(), "DescargarCarpetaAzure", dirClient.Path)
        End Try
    End Sub

    Protected Sub btnDescargarCarpetaAzure_Click(sender As Object, e As EventArgs) Handles btnDescargarCarpetaAzure.Click
        Try
            ' Validar fecha
            If String.IsNullOrEmpty(txtFecDesde.Text) Then
                reportarAdvertencia("Debe seleccionar una fecha para descargar.")
                Return
            End If

            Dim fechaSeleccionada As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaSeleccionada) Then
                reportarError("Fecha inválida.")
                Return
            End If

            ' Crear carpeta local
            Dim fechaCarpeta As String = fechaSeleccionada.ToString("yyyyMMdd")
            Dim carpetaLocal As String = Server.MapPath($"~/TempPdfs/DescargaCompleta_{fechaCarpeta}/")

            If Directory.Exists(carpetaLocal) Then
                Directory.Delete(carpetaLocal, True)
            End If
            Directory.CreateDirectory(carpetaLocal)

            ' Descargar toda la carpeta
            Dim archivosDescargados As List(Of String) = DescargarCarpetaAzureCompleta(fechaSeleccionada, carpetaLocal)

            If archivosDescargados.Count = 0 Then
                reportarAdvertencia("No se encontraron archivos para descargar.")
                Return
            End If

            ' Crear ZIP
            Dim zipPath As String = Server.MapPath($"~/TempPdfs/Descarga_{fechaCarpeta}.zip")
            If File.Exists(zipPath) Then File.Delete(zipPath)

            ZipFile.CreateFromDirectory(carpetaLocal, zipPath)

            ' Descargar ZIP
            Response.Clear()
            Response.ContentType = "application/zip"
            Response.AddHeader("Content-Disposition", $"attachment; filename=Descarga_{fechaCarpeta}.zip")
            Response.WriteFile(zipPath)
            Response.Flush()
            Response.End()

            ' Limpiar archivos temporales
            Try
                Directory.Delete(carpetaLocal, True)
                File.Delete(zipPath)
            Catch
            End Try

            reportarExito($"Se descargaron {archivosDescargados.Count} archivos correctamente.")

        Catch ex As Exception
            reportarError($"Error al descargar carpeta Azure: {ex.Message}")
            RegistrarLog(ex.ToString(), "ERROR", Session("usuario")?.ToString(), "DescargarCarpetaAzure", "")
        End Try
    End Sub

    ''' <summary>
    ''' Descarga solo la carpeta PENDIENTES de Azure
    ''' </summary>
    Private Function DescargarCarpetaPendientesAzure(fecha As Date, rutaDestinoLocal As String) As List(Of String)
        Dim archivosDescargados As New List(Of String)

        Try
            Dim fechaCarpeta As String = fecha.ToString("yyyyMMdd")
            Dim nit As String = "800139545"
            Dim rutaAzure As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/PENDIENTES"

            If Not Directory.Exists(rutaDestinoLocal) Then
                Directory.CreateDirectory(rutaDestinoLocal)
            End If

            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(rutaAzure)

            If Not dirClient.Exists().Value Then
                Throw New Exception($"La carpeta '{rutaAzure}' no existe en Azure")
            End If

            System.Diagnostics.Debug.WriteLine($"=== DESCARGANDO PENDIENTES: {rutaAzure} ===")

            For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                    Try
                        Dim fileClient = dirClient.GetFileClient(item.Name)
                        Dim rutaLocalArchivo As String = Path.Combine(rutaDestinoLocal, item.Name)

                        Using tmpStream As New MemoryStream()
                            Dim download = fileClient.Download()
                            Using stream As Stream = download.Value.Content
                                stream.CopyTo(tmpStream)
                            End Using

                            tmpStream.Position = 0
                            Dim pdfBytes As Byte() = tmpStream.ToArray()

                            ' Desbloquear PDF (pendientes no tienen password)
                            pdfBytes = DesbloquearPdfParaFusion(pdfBytes, "", item.Name)

                            File.WriteAllBytes(rutaLocalArchivo, pdfBytes)
                            archivosDescargados.Add(item.Name)

                            System.Diagnostics.Debug.WriteLine($"  Descargado pendiente: {item.Name}")
                        End Using

                    Catch ex As Exception
                        RegistrarLog($"Error descargando pendiente {item.Name}: {ex.Message}", "WARNING",
                                 Session("usuario")?.ToString(), "DescargarPendientes", item.Name)
                    End Try
                End If
            Next

            Return archivosDescargados

        Catch ex As Exception
            RegistrarLog($"Error descargando carpeta PENDIENTES: {ex.Message}", "ERROR",
                     Session("usuario")?.ToString(), "DescargarPendientes", fecha.ToString("yyyyMMdd"))
            Throw
        End Try
    End Function

    Protected Sub btnDescargarPendientes_Click(sender As Object, e As EventArgs) Handles btnDescargarPendientes.Click
        Try
            If String.IsNullOrEmpty(txtFecDesde.Text) Then
                reportarAdvertencia("Debe seleccionar una fecha.")
                Return
            End If

            Dim fechaSeleccionada As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaSeleccionada) Then
                reportarError("Fecha inválida.")
                Return
            End If

            Dim fechaCarpeta As String = fechaSeleccionada.ToString("yyyyMMdd")
            Dim carpetaLocal As String = Server.MapPath($"~/TempPdfs/Pendientes_{fechaCarpeta}/")

            If Directory.Exists(carpetaLocal) Then
                Directory.Delete(carpetaLocal, True)
            End If
            Directory.CreateDirectory(carpetaLocal)

            Dim archivos As List(Of String) = DescargarCarpetaPendientesAzure(fechaSeleccionada, carpetaLocal)

            If archivos.Count = 0 Then
                reportarAdvertencia("No hay archivos pendientes para esta fecha.")
                Return
            End If

            Dim zipPath As String = Server.MapPath($"~/TempPdfs/Pendientes_{fechaCarpeta}.zip")
            If File.Exists(zipPath) Then File.Delete(zipPath)

            ZipFile.CreateFromDirectory(carpetaLocal, zipPath)

            Response.Clear()
            Response.ContentType = "application/zip"
            Response.AddHeader("Content-Disposition", $"attachment; filename=Pendientes_{fechaCarpeta}.zip")
            Response.WriteFile(zipPath)
            Response.Flush()
            Response.End()

            Try
                Directory.Delete(carpetaLocal, True)
                File.Delete(zipPath)
            Catch
            End Try

            reportarExito($"Se descargaron {archivos.Count} archivos pendientes.")

        Catch ex As Exception
            reportarError($"Error: {ex.Message}")
        End Try
    End Sub

    Private Function ExtraerNumeroDesdeNombreArchivo(nombreArchivo As String) As String
        Try
            Dim nombre As String = Path.GetFileNameWithoutExtension(nombreArchivo).Trim()
            Dim m = System.Text.RegularExpressions.Regex.Match(nombre, "^(\d{8,12})[-_ ]")
            If m.Success Then Return m.Groups(1).Value
            m = System.Text.RegularExpressions.Regex.Match(nombre,
            "(?:CC|C\.C\.?)(\d{8,12})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            If m.Success Then Return m.Groups(1).Value
            m = System.Text.RegularExpressions.Regex.Match(nombre, "[-_ ](\d{8,12})(?:[-_ ]|$)")
            If m.Success Then Return m.Groups(1).Value
            m = System.Text.RegularExpressions.Regex.Match(nombre, "^(\d{8,12})$")
            If m.Success Then Return m.Groups(1).Value
            Return String.Empty
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error extrayendo número del nombre: {ex.Message}")
            Return String.Empty
        End Try
    End Function
    Private Function BuscarNumeroGenerico(texto As String) As String
        Try
            Dim patron As New System.Text.RegularExpressions.Regex("\b(\d{8,10})\b")
            For Each m As System.Text.RegularExpressions.Match In patron.Matches(texto)
                Dim num As String = m.Groups(1).Value
                If Not num.All(Function(c) c = "0"c) AndAlso
               Not EsFechaEvidente(num) Then
                    Return num
                End If
            Next
            Return String.Empty
        Catch ex As Exception
            Return String.Empty
        End Try
    End Function
    Private Function EsFechaEvidente(numero As String) As Boolean
        Try
            If numero.Length = 8 Then
                Dim d1 As Date
                If Date.TryParseExact(numero, "yyyyMMdd",
                System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None, d1) Then Return True
                If Date.TryParseExact(numero, "ddMMyyyy",
                System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None, d1) Then Return True
            End If
            Return False
        Catch
            Return False
        End Try
    End Function
    Private Function TesseractDisponible() As Boolean
        Try
            Dim tessDataPath As String = Server.MapPath("~/tessdata")
            If Not Directory.Exists(tessDataPath) Then
                System.Diagnostics.Debug.WriteLine($"tessdata no encontrado: {tessDataPath}")
                Return False
            End If
            If Not File.Exists(Path.Combine(tessDataPath, "spa.traineddata")) Then
                System.Diagnostics.Debug.WriteLine("spa.traineddata no encontrado")
                Return False
            End If
            Return True
        Catch
            Return False
        End Try
    End Function
    Private Function PreprocesarImagenParaOCRMejorado(image As Image) As Bitmap
        Dim bmp As New Bitmap(image)
        If bmp.Width < 800 Then
            Dim newWidth As Integer = bmp.Width * 2
            Dim newHeight As Integer = bmp.Height * 2
            Dim resized As New Bitmap(bmp, New Size(newWidth, newHeight))
            bmp.Dispose()
            bmp = resized
        End If
        For y As Integer = 0 To bmp.Height - 1
            For x As Integer = 0 To bmp.Width - 1
                Dim pixel As Color = bmp.GetPixel(x, y)
                Dim gray As Integer = CInt(pixel.R * 0.299 + pixel.G * 0.587 + pixel.B * 0.114)
                Dim contrast As Double = 1.5
                Dim newGray As Integer = CInt(128 + contrast * (gray - 128))
                newGray = Math.Max(0, Math.Min(255, newGray))
                bmp.SetPixel(x, y, Color.FromArgb(newGray, newGray, newGray))
            Next
        Next
        Dim threshold As Integer = 180
        For y As Integer = 0 To bmp.Height - 1
            For x As Integer = 0 To bmp.Width - 1
                Dim pixel As Color = bmp.GetPixel(x, y)
                Dim binaryValue As Integer = If(pixel.R > threshold, 255, 0)
                bmp.SetPixel(x, y, Color.FromArgb(binaryValue, binaryValue, binaryValue))
            Next
        Next
        Return bmp
    End Function
    Private Function PreprocesarImagenParaOCR(image As Image) As Bitmap
        Dim bmp As New Bitmap(image)
        For y As Integer = 0 To bmp.Height - 1
            For x As Integer = 0 To bmp.Width - 1
                Dim pixel As Color = bmp.GetPixel(x, y)
                Dim gray As Integer = CInt(pixel.R * 0.3 + pixel.G * 0.59 + pixel.B * 0.11)
                bmp.SetPixel(x, y, Color.FromArgb(gray, gray, gray))
            Next
        Next
        Dim umbral As Integer = 128
        For y As Integer = 0 To bmp.Height - 1
            For x As Integer = 0 To bmp.Width - 1
                Dim pixel As Color = bmp.GetPixel(x, y)
                Dim valor As Integer = If(pixel.R > umbral, 255, 0)
                bmp.SetPixel(x, y, Color.FromArgb(valor, valor, valor))
            Next
        Next
        Return bmp
    End Function
    Private Function BitmapToBytes(bmp As Bitmap) As Byte()
        Using ms As New MemoryStream()
            bmp.Save(ms, System.Drawing.Imaging.ImageFormat.Png)
            Return ms.ToArray()
        End Using
    End Function
    Private Function EsperarLoginManualMejorado(timeoutSegundos As Integer) As Boolean
        Dim inicio As DateTime = DateTime.Now
        Dim esperaMaxima As TimeSpan = TimeSpan.FromSeconds(timeoutSegundos)
        Dim urlAnterior As String = ""
        Dim intentosSinCambio As Integer = 0

        Try
            While (DateTime.Now - inicio) < esperaMaxima
                Try
                    Dim urlActual As String = _driver.Url.ToLower()
                    Dim tituloActual As String = _driver.Title.ToLower()
                    Dim pageSource As String = _driver.PageSource.ToLower()

                    ' ========== VERIFICAR DOMINIO CORRECTO ==========
                    Dim esDominioCorrecto As Boolean = urlActual.Contains("talmamail-my.sharepoint.com")

                    ' ========== VERIFICAR QUE ESTAMOS EN LA CARPETA CORRECTA ==========
                    Dim estaEnCarpetaCorrecta As Boolean = False
                    If esDominioCorrecto Then
                        estaEnCarpetaCorrecta = urlActual.Contains("onedrive.aspx") AndAlso
                                       (urlActual.Contains("soportes%20incapacidades%202026") OrElse
                                        urlActual.Contains("SOPORTES%20INCAPACIDADES%202026") OrElse
                                        urlActual.Contains("soportes incapacidades 2026"))
                    End If

                    ' ========== VERIFICAR TÍTULO ==========
                    Dim tituloCorrecto As Boolean = tituloActual.Contains("onedrive") OrElse
                                            tituloActual.Contains("soportes") OrElse
                                            tituloActual.Contains("incapacidades") OrElse
                                            tituloActual.Contains("microsoft") OrElse
                                            tituloActual.Contains("sharepoint")

                    ' ========== DETECTAR PÁGINA DE LOGIN ==========
                    Dim esPaginaLogin As Boolean = pageSource.Contains("iniciar sesión") OrElse
                                           pageSource.Contains("sign in") OrElse
                                           pageSource.Contains("password") OrElse
                                           pageSource.Contains("contraseña") OrElse
                                           pageSource.Contains("código de verificación") OrElse
                                           pageSource.Contains("verification code") OrElse
                                           urlActual.Contains("login") OrElse
                                           urlActual.Contains("signin") OrElse
                                           urlActual.Contains("guestaccess") OrElse
                                           urlActual.Contains("microsoftonline") OrElse
                                           urlActual.Contains("login.microsoftonline")

                    ' ========== VERIFICAR CONTENIDO ==========
                    Dim tieneContenido As Boolean = pageSource.Length > 2000

                    ' ========== VERIFICAR ELEMENTOS DE LA PÁGINA ==========
                    Dim tieneElementos As Boolean = False
                    Try
                        tieneElementos = _driver.FindElements(By.CssSelector("[data-automationid]")).Count > 0
                    Catch
                    End Try

                    ' ========== VERIFICAR ELEMENTOS DE ONEDRIVE ==========
                    Dim tieneElementosOneDrive As Boolean = False
                    Try
                        tieneElementosOneDrive = _driver.FindElements(By.CssSelector("[data-automationid='FilePicker']")).Count > 0 OrElse
                                         _driver.FindElements(By.CssSelector("[data-automationid='CommandBar']")).Count > 0
                    Catch
                    End Try

                    ' ========== LOG PARA DEPURACIÓN ==========
                    If urlActual <> urlAnterior Then
                        System.Diagnostics.Debug.WriteLine($"URL actual: {_driver.Url}")
                        System.Diagnostics.Debug.WriteLine($"Título actual: {_driver.Title}")
                        System.Diagnostics.Debug.WriteLine($"Dominio correcto: {esDominioCorrecto}")
                        System.Diagnostics.Debug.WriteLine($"En carpeta correcta: {estaEnCarpetaCorrecta}")
                        System.Diagnostics.Debug.WriteLine($"Es página login: {esPaginaLogin}")
                        System.Diagnostics.Debug.WriteLine($"Tiene contenido: {tieneContenido}")
                        System.Diagnostics.Debug.WriteLine($"Tiene elementos: {tieneElementos}")
                        urlAnterior = urlActual
                        intentosSinCambio = 0
                    Else
                        intentosSinCambio += 1
                    End If

                    ' ========== CONDICIONES DE LOGIN EXITOSO ==========
                    Dim loginExitoso As Boolean = False

                    ' Condición 1: Estamos en la carpeta correcta con el dominio correcto
                    If estaEnCarpetaCorrecta AndAlso esDominioCorrecto Then
                        System.Diagnostics.Debug.WriteLine("✅ LOGIN EXITOSO - En carpeta correcta")
                        loginExitoso = True
                    End If

                    ' Condición 2: Título correcto, contenido y no es página de login
                    If (tituloCorrecto AndAlso tieneContenido AndAlso Not esPaginaLogin AndAlso esDominioCorrecto) Then
                        System.Diagnostics.Debug.WriteLine("✅ LOGIN EXITOSO - Título y contenido correctos")
                        loginExitoso = True
                    End If

                    ' Condición 3: Tiene elementos de OneDrive
                    If tieneElementosOneDrive AndAlso esDominioCorrecto AndAlso Not esPaginaLogin Then
                        System.Diagnostics.Debug.WriteLine("✅ LOGIN EXITOSO - Elementos de OneDrive detectados")
                        loginExitoso = True
                    End If

                    ' Condición 4: URL contiene la estructura correcta de OneDrive
                    If urlActual.Contains("/_layouts/15/onedrive.aspx") AndAlso
                   urlActual.Contains("SOPORTES%20INCAPACIDADES%202026") AndAlso
                   esDominioCorrecto Then
                        System.Diagnostics.Debug.WriteLine("✅ LOGIN EXITOSO - Estructura de URL correcta")
                        loginExitoso = True
                    End If

                    If loginExitoso Then
                        System.Diagnostics.Debug.WriteLine("=== LOGIN EXITOSO DETECTADO ===")
                        System.Diagnostics.Debug.WriteLine($"   URL: {_driver.Url}")
                        System.Diagnostics.Debug.WriteLine($"   Título: {_driver.Title}")
                        Return True
                    End If

                    ' ========== DETECTAR ERROR DE AUTENTICACIÓN ==========
                    If esPaginaLogin AndAlso intentosSinCambio > 30 Then
                        System.Diagnostics.Debug.WriteLine("❌ Posible error de autenticación - No se detecta progreso")
                    End If

                    ' ========== ESPERA PROGRESIVA ==========
                    If intentosSinCambio > 10 Then
                        Thread.Sleep(2000)
                    Else
                        Thread.Sleep(1000)
                    End If

                Catch ex As Exception
                    System.Diagnostics.Debug.WriteLine($"Esperando... {ex.Message}")
                    Thread.Sleep(2000)
                End Try
            End While

            ' ========== TIEMPO AGOTADO ==========
            System.Diagnostics.Debug.WriteLine("❌ TIEMPO DE LOGIN AGOTADO")
            System.Diagnostics.Debug.WriteLine($"   Última URL: {_driver.Url}")
            System.Diagnostics.Debug.WriteLine($"   Último título: {_driver.Title}")
            Return False

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error en espera de login: {ex.Message}")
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