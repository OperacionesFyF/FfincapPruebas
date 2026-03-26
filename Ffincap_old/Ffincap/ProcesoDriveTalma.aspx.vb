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
    Private Const SHAREPOINT_URL As String = "https://lasacol-my.sharepoint.com/:f:/g/personal/julieth_araque_talma_com_co/IgC22t-T0LPcQKb8I3Gkhsb_AZqc1lIq2h-5Eknfaejxkl0?e=5%3aUUhXQz&at=9"
    ' Reemplaza la constante individual con un array
    Private ReadOnly SHAREPOINT_URLS As String() = New String() {
    "https://lasacol-my.sharepoint.com/:f:/g/personal/julieth_araque_talma_com_co/IgC22t-T0LPcQKb8I3Gkhsb_AZqc1lIq2h-5Eknfaejxkl0?e=5%3aUUhXQz&at=9",
    "https://lasacol-my.sharepoint.com/:f:/g/personal/julieth_araque_talma_com_co/EqOdWIJHVZlOrXAFcj9MX3oBUyRuH4pgaCmaiwlYzouZuA?e=5%3aMTAu8t&at=9",
    "https://lasacol-my.sharepoint.com/:f:/g/personal/julieth_araque_talma_com_co/EpPeshd_fURHqFhgWMhzd7kBwyljlH1fdfSNT4ceOxOihQ?e=5%3ajBMTIV&at=9"
}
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
    Private Const AZURE_RUTA_BASE As String = "PROCESOS_RADICACION/800139545/"
    Private Const SP_BASE As String =
    "https://lasacol-my.sharepoint.com/personal/julieth_araque_talma_com_co"
    Private Const SP_API As String =
    "https://lasacol-my.sharepoint.com/personal/julieth_araque_talma_com_co" &
    "/_api/web/GetFolderByServerRelativeUrl('{0}')/Files" &
    "?$select=Name,TimeLastModified,ServerRelativeUrl" &
    "&$filter=Name+ne+''" &
    "&$top=1000"
    Private Const SP_FOLDERS_API As String =
    "https://lasacol-my.sharepoint.com/personal/julieth_araque_talma_com_co" &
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
                    btnDescargarPdfs.Visible = True
                    imgbttActualizar_Click.Visible = True
                    btnEliminar.Visible = True
                End If
            End If
        End If
    End Sub

    Protected Sub btnDescargarBD_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarBD.Click
        Try
            ' 1. Validar fechas PRIMERO, antes de cualquier consulta
            Dim fechaIniSelec As Date
            Dim fechaFinSelec As Date

            If Not Date.TryParse(txtFecDesde.Text, fechaIniSelec) Then
                MostrarAdvertencia("Debe ingresar una fecha válida para consultar.")
                Return
            End If

            If Not Date.TryParse(txtFecHasta.Text, fechaFinSelec) Then
                fechaFinSelec = fechaIniSelec
            End If

            ' 2. Consultar con fecha correctamente formateada entre comillas simples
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
                btnDescargarPdfs.Visible = True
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
        Dim dt As DataTable = CType(Session("dtDatos"), DataTable)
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
            Dim noRadActual As String = hfNoRadicacion.Value
            Dim numIdent As String = hfNumeroIdent.Value
            Dim nit As String = txtModalNIT.Text.Trim()

            ' Obtener el ID del registro que se está editando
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

            ' ========== 1. OBTENER LA CÉDULA COMPLETA ==========
            Dim cedulaCompleta As String = numIdent.Trim()

            ' ========== 2. OBTENER LA NUEVA FECHA DE INICIO ==========
            Dim nuevaFechaInicio As Date
            If Not Date.TryParse(txtModalFechaIni.Text, nuevaFechaInicio) Then
                MostrarError("La fecha de inicio no es válida.")
                Return
            End If

            ' ========== 3. GENERAR EL NUEVO NÚMERO DE RADICACIÓN ==========
            Dim fechaRadicacion As String = nuevaFechaInicio.ToString("ddMMyy")
            Dim ultimos4 As String = If(cedulaCompleta.Length >= 4,
            cedulaCompleta.Substring(cedulaCompleta.Length - 4),
            cedulaCompleta).TrimStart("0"c)
            If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
            Dim nuevoNoRadicacion As String = $"{ultimos4}{fechaRadicacion}"

            System.Diagnostics.Debug.WriteLine($"Actualizando: {noRadActual} → {nuevoNoRadicacion}")

            ' ========== OBTENER FECHA DE RECEPCIÓN ==========
            Dim fechaRecepcion As Date
            If Not Date.TryParse(txtFECHA_RECEPCION.Text, fechaRecepcion) Then
                fechaRecepcion = Date.Today
            End If

            ' ========== 4. RENOMBRAR EL PDF EN AZURE ==========
            Try
                Dim fechaCarpeta As String = fechaRecepcion.ToString("yyyyMMdd")
                Dim rutaAzure As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{cedulaCompleta}"
                Dim share As New ShareClient(connectionStringAzure, shareName)
                Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(rutaAzure)

                If dirClient.Exists().Value Then
                    Dim nombreActualPDF As String = $"{noRadActual}.pdf"
                    Dim fileClientActual = dirClient.GetFileClient(nombreActualPDF)

                    If fileClientActual.Exists().Value Then
                        ' Descargar el PDF actual
                        Dim pdfBytes As Byte() = DescargarPDFAzure(fileClientActual)

                        ' Crear el nuevo archivo con el nuevo nombre
                        Dim nuevoNombrePDF As String = $"{nuevoNoRadicacion}.pdf"
                        Dim nuevoFileClient = dirClient.GetFileClient(nuevoNombrePDF)

                        ' Subir el PDF con el nuevo nombre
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

                        ' Eliminar el archivo antiguo
                        fileClientActual.Delete()
                        System.Diagnostics.Debug.WriteLine($"✅ PDF renombrado: {nombreActualPDF} → {nuevoNombrePDF}")
                    Else
                        ' Buscar cualquier PDF en la carpeta
                        Dim pdfs = dirClient.GetFilesAndDirectories().Where(Function(f) Not f.IsDirectory AndAlso f.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)).ToList()
                        If pdfs.Count > 0 Then
                            Dim pdfExistente = pdfs(0).Name
                            Dim fileClientExistente = dirClient.GetFileClient(pdfExistente)
                            Dim pdfBytes As Byte() = DescargarPDFAzure(fileClientExistente)

                            Dim nuevoNombrePDF As String = $"{nuevoNoRadicacion}.pdf"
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

                            fileClientExistente.Delete()
                            System.Diagnostics.Debug.WriteLine($"✅ PDF renombrado: {pdfExistente} → {nuevoNombrePDF}")
                        End If
                    End If
                End If
            Catch ex As Exception
                System.Diagnostics.Debug.WriteLine($"⚠️ Error renombrando PDF: {ex.Message}")
            End Try

            ' ========== 5. ACTUALIZAR LA BASE DE DATOS (USANDO ID) ==========
            ' Calcular días entre nueva fecha inicio y fecha fin
            Dim nuevaFechaFin As Date
            If Not Date.TryParse(txtModalFechaFin.Text, nuevaFechaFin) Then
                nuevaFechaFin = nuevaFechaInicio
            End If
            Dim nuevosDias As Integer = (nuevaFechaFin - nuevaFechaInicio).Days + 1
            If nuevosDias <= 0 Then nuevosDias = 1

            ' Limpiar diagnóstico
            Dim diagnostico As String = txtModalDiagnostico.Text.Trim()
            If String.IsNullOrEmpty(diagnostico) Then diagnostico = "9999"
            If diagnostico.Length > 10 Then diagnostico = diagnostico.Substring(0, 10)

            ' Obtener fecha de causación
            Dim feccau As Date = ObtenerFechaFECCAUSai(fechaRecepcion)

            ' ========== UPDATE USANDO EL ID ==========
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

            ' ========== 6. RECARGAR EL GRID ==========
            Dim fechaDesde As Date
            Dim fechaHasta As Date
            If Date.TryParse(txtFecDesde.Text, fechaDesde) AndAlso Date.TryParse(txtFecHasta.Text, fechaHasta) Then
                CargarGridFormularios(fechaDesde, fechaHasta, nit)
                btnCargar.Visible = True
                btnAzure.Visible = True
                btnDescargarPdfs.Visible = True
                imgbttActualizar_Click.Visible = True
                btnEliminar.Visible = True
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
            ' Procesar directamente los PDFs desde Azure sin usar Excel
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
                System.Diagnostics.Debug.WriteLine($"❌ Carpeta no existe: {rutaAzure}")
                MostrarError($"No existe la carpeta en Azure: {rutaAzure}")
                Return
            End If

            Dim usuarioCarga As String = If(Session("usuario")?.ToString(), "SISTEMA")
            Dim fechaCarga As Date = Date.Today
            Dim registrosInsertados As Integer = 0
            Dim errores As New List(Of String)

            Using conn As New SqlClient.SqlConnection(databaseO)
                conn.Open()
                System.Diagnostics.Debug.WriteLine("✅ Conexión BD abierta")

                Dim itemsList = dirClient.GetFilesAndDirectories().ToList()

                For Each item As ShareFileItem In itemsList
                    If item.IsDirectory Then
                        Dim numeroIdent As String = item.Name
                        System.Diagnostics.Debug.WriteLine($"📁 Procesando carpeta: {numeroIdent}")

                        Dim subDirClient = dirClient.GetSubdirectoryClient(numeroIdent)
                        Dim pdfs = subDirClient.GetFilesAndDirectories().Where(Function(f) Not f.IsDirectory AndAlso f.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)).ToList()

                        For Each pdfItem As ShareFileItem In pdfs
                            Try
                                System.Diagnostics.Debug.WriteLine($"   📄 Procesando: {pdfItem.Name}")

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
                                        System.Diagnostics.Debug.WriteLine($"      ✅ PDF renombrado a: {nuevoNombrePDF}")

                                    Catch ex As Exception
                                        errores.Add($"Error renombrando PDF {pdfItem.Name}: {ex.Message}")
                                        System.Diagnostics.Debug.WriteLine($"      ❌ Error renombrando: {ex.Message}")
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
                                        System.Diagnostics.Debug.WriteLine($"      ⏭️ Ya existe: {noRadicacion}")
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

                                System.Diagnostics.Debug.WriteLine($"      ✅ INSERTADO: {noRadicacion} | Fechas: {datosPDF.FechaInicio:dd/MM/yyyy} - {datosPDF.FechaFin:dd/MM/yyyy} | Días: {datosPDF.Dias}")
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
                                System.Diagnostics.Debug.WriteLine($"      ❌ ERROR: {ex.Message}")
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
            btnDescargarPdfs.Visible = True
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
            System.Diagnostics.Debug.WriteLine($"❌ ERROR GENERAL: {ex.Message}")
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

    ''' <summary>
    ''' Extrae los datos del PDF - VERSIÓN ULTRARRÁPIDA
    ''' Solo lee las primeras páginas y usa métodos más eficientes
    ''' </summary>
    Private Function ExtraerDatosDelPDFRapido(pdfBytes As Byte(), nombreArchivo As String, fechaPorDefecto As Date) As DatosPDF
        Dim resultado As New DatosPDF()

        Try
            ' ========== 1. PRIMERO INTENTAR DEL NOMBRE (MÁS RÁPIDO) ==========
            resultado.NumeroIdentificacion = ExtraerNumeroDesdeNombreArchivo(nombreArchivo)
            ExtraerFechasDelNombreArchivo(nombreArchivo, resultado)

            ' ========== 2. SI FALTAN DATOS, LEER PDF PERO SOLO LO ESENCIAL ==========
            Dim necesitaPDF As Boolean = False

            If String.IsNullOrEmpty(resultado.NumeroIdentificacion) Then
                necesitaPDF = True
            End If

            If resultado.FechaInicio = Date.MinValue OrElse resultado.FechaFin = Date.MinValue Then
                necesitaPDF = True
            End If

            ' ========== 3. LEER PDF SOLO SI ES NECESARIO Y SOLO PRIMERAS PÁGINAS ==========
            If necesitaPDF Then
                ' Leer SOLO primeras 3 páginas (donde suele estar la info)
                Dim maxPages As Integer = 3
                Dim texto As String = ExtraerTextoPDFRapido(pdfBytes, maxPages)

                If Not String.IsNullOrEmpty(texto) Then
                    ' Extraer número si no se tenía
                    If String.IsNullOrEmpty(resultado.NumeroIdentificacion) Then
                        resultado.NumeroIdentificacion = BuscarNumeroIdentificacionEnTexto(texto)
                    End If

                    ' Extraer fechas si no se tenían
                    If resultado.FechaInicio = Date.MinValue Then
                        resultado.FechaInicio = ExtraerFechaInicioDelTexto(texto)
                    End If
                    If resultado.FechaFin = Date.MinValue Then
                        resultado.FechaFin = ExtraerFechaFinDelTexto(texto)
                    End If
                End If
            End If

            ' ========== 4. VALORES POR DEFECTO ==========
            If String.IsNullOrEmpty(resultado.NumeroIdentificacion) Then
                resultado.NumeroIdentificacion = "0"
            End If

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

            If String.IsNullOrEmpty(resultado.Diagnostico) Then
                resultado.Diagnostico = "9999"
            End If

            Return resultado

        Catch ex As Exception
            RegistrarLog($"Error extrayendo datos PDF: {ex.Message}", "ERROR", Session("usuario"), "ExtraerDatosPDF", nombreArchivo)
            Return Nothing
        End Try
    End Function

    ' ================================================================
    ' MÉTODOS FALTANTES - OPTIMIZADOS PARA AZURE
    ' ================================================================

    ''' <summary>
    ''' Extrae texto del PDF SOLO de las primeras N páginas - MÁXIMA VELOCIDAD
    ''' </summary>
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

    ''' <summary>
    ''' Extrae texto de imagen PDF - OPTIMIZADO (sin OCR pesado)
    ''' </summary>
    Private Function ExtraerTextoDeImagenPDF(pdfBytes As Byte()) As String
        ' En Azure, evitar OCR - retornar vacío
        Return ""
    End Function

    ''' <summary>
    ''' Extrae texto completo con OCR - NO USAR EN AZURE
    ''' </summary>
    Private Function ExtraerTextoCompletoPDFConOCR(pdfBytes As Byte()) As String
        ' En Azure, evitar OCR - usar solo texto del PDF
        Return ExtraerTextoPDFRapido(pdfBytes, 3)
    End Function

    ''' <summary>
    ''' Extrae texto completo con OCR total - NO USAR EN AZURE
    ''' </summary>
    Private Function ExtraerTextoConOCRTotal(pdfBytes As Byte()) As String
        ' En Azure, evitar OCR
        Return ""
    End Function

    ''' <summary>
    ''' Extrae número del texto PDF
    ''' </summary>
    Private Function ExtraerNumeroDelTextoPDF(pdfBytes As Byte()) As String
        Try
            Dim texto As String = ExtraerTextoPDFRapido(pdfBytes, 3)
            Return BuscarNumeroIdentificacionEnTexto(texto)
        Catch
            Return ""
        End Try
    End Function

    ''' <summary>
    ''' Busca número de identificación en texto
    ''' </summary>
    Private Function BuscarNumeroIdentificacionEnTexto(texto As String) As String
        If String.IsNullOrEmpty(texto) Then Return ""

        ' Patrones rápidos sin Regex complejos
        Dim palabrasClave As String() = {"CÉDULA", "CEDULA", "IDENTIFICACIÓN", "IDENTIFICACION", "CC", "C.C.", "No."}

        For Each palabra In palabrasClave
            Dim idx = texto.IndexOf(palabra, StringComparison.OrdinalIgnoreCase)
            If idx >= 0 Then
                Dim inicio = idx + palabra.Length
                Dim fin = Math.Min(inicio + 30, texto.Length)
                Dim subTexto = texto.Substring(inicio, fin - inicio)

                ' Extraer números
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

        ' Buscar cualquier número de 8-12 dígitos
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

    ''' <summary>
    ''' Extrae fecha de inicio del texto
    ''' </summary>
    Private Function ExtraerFechaInicioDelTexto(texto As String) As Date
        Return ExtraerFechaDelTextoGenerico(texto, True)
    End Function

    ''' <summary>
    ''' Extrae fecha de fin del texto
    ''' </summary>
    Private Function ExtraerFechaFinDelTexto(texto As String) As Date
        Return ExtraerFechaDelTextoGenerico(texto, False)
    End Function

    ''' <summary>
    ''' Extrae fecha genérica del texto
    ''' </summary>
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



    ''' <summary>
    ''' Procesar imagen con OCR - NO USAR EN AZURE
    ''' </summary>
    Private Function ProcesarImagenConOCR(image As Bitmap) As String
        ' En Azure, evitar OCR
        Return ""
    End Function

    ''' <summary>
    ''' Renombrar PDF en Azure
    ''' </summary>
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

            ' Eliminar el archivo original
            fileClient.Delete()

            System.Diagnostics.Debug.WriteLine($"   ✅ Renombrado: {nombreOriginal} → {nuevoNombre}")

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"   ❌ Error renombrando: {ex.Message}")
        End Try
    End Sub

    ''' <summary>
    ''' Mover archivo a carpeta PENDIENTES
    ''' </summary>
    Private Sub MoverAPendientes(fileClient As ShareFileClient, nombreArchivo As String, fechaMod As Date)
        Try
            Dim fechaCarpeta As String = fechaMod.ToString("yyyyMMdd")
            Dim rutaPendientes As String = $"PROCESOS_RADICACION/800139545/{fechaCarpeta}/PENDIENTES"
            Dim share As New ShareClient(connectionStringAzure, shareName)

            ' Crear carpeta PENDIENTES si no existe
            Dim dirPendientes As ShareDirectoryClient = share.GetDirectoryClient(rutaPendientes)
            If Not dirPendientes.Exists().Value Then
                dirPendientes.Create()
            End If

            ' Descargar el PDF
            Dim pdfBytes As Byte() = DescargarPDFAzure(fileClient)

            ' Crear nombre único para el pendiente
            Dim timestamp As String = DateTime.Now.ToString("yyyyMMddHHmmssfff")
            Dim nombreBase As String = Path.GetFileNameWithoutExtension(nombreArchivo)
            Dim nuevoNombre As String = $"PEND_{timestamp}_{nombreBase}.pdf"

            ' Subir a pendientes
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

            ' Eliminar el archivo original
            fileClient.Delete()

            System.Diagnostics.Debug.WriteLine($"   📁 Movido a PENDIENTES: {nombreArchivo} → {nuevoNombre}")
            RegistrarLog($"PDF sin identificación movido a PENDIENTES: {nombreArchivo}", "WARNING", Session("usuario")?.ToString(), "MoverAPendientes", nombreArchivo)

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"   ❌ Error moviendo a pendientes: {ex.Message}")
        End Try
    End Sub

    ''' <summary>
    ''' Extrae números de un texto - SIN REGEX (más rápido)
    ''' </summary>
    Private Function ExtraerNumerosDelTexto(texto As String) As String
        Dim sb As New System.Text.StringBuilder()

        For Each c As Char In texto
            If Char.IsDigit(c) Then
                sb.Append(c)
            ElseIf sb.Length > 0 Then
                ' Terminó el número
                Exit For
            End If
        Next

        Return sb.ToString()
    End Function

    ''' <summary>
    ''' Busca número genérico en texto - SIN REGEX
    ''' </summary>
    Private Function BuscarNumeroGenericoRapido(texto As String) As String
        Dim numeroActual As New System.Text.StringBuilder()
        Dim mejorNumero As String = ""

        For Each c As Char In texto
            If Char.IsDigit(c) Then
                numeroActual.Append(c)
            Else
                If numeroActual.Length >= 8 AndAlso numeroActual.Length <= 12 Then
                    Dim num = numeroActual.ToString()
                    ' Validar que no sea una fecha
                    If Not EsFechaEvidente(num) Then
                        Return num  ' Devolver el primero que encuentre
                    End If
                End If
                numeroActual.Clear()
            End If
        Next

        ' Verificar al final
        If numeroActual.Length >= 8 AndAlso numeroActual.Length <= 12 Then
            Dim num = numeroActual.ToString()
            If Not EsFechaEvidente(num) Then
                Return num
            End If
        End If

        Return ""
    End Function

    ''' <summary>
    ''' Extrae fecha del texto - VERSIÓN OPTIMIZADA (sin múltiples Regex)
    ''' </summary>
    Private Function ExtraerFechaDelTextoRapido(texto As String, esFechaInicio As Boolean) As Date
        If String.IsNullOrEmpty(texto) Then Return Date.MinValue

        Dim etiqueta As String = If(esFechaInicio, "INICIO", "FIN")

        ' Buscar la etiqueta en el texto
        Dim idx = texto.IndexOf(etiqueta, StringComparison.OrdinalIgnoreCase)
        If idx < 0 Then
            ' Intentar con "DESDE" para inicio o "HASTA" para fin
            etiqueta = If(esFechaInicio, "DESDE", "HASTA")
            idx = texto.IndexOf(etiqueta, StringComparison.OrdinalIgnoreCase)
        End If

        If idx >= 0 Then
            ' Extraer los siguientes 50 caracteres donde debería estar la fecha
            Dim inicio = idx + etiqueta.Length
            Dim fin = Math.Min(inicio + 50, texto.Length)
            Dim subTexto = texto.Substring(inicio, fin - inicio)

            ' Buscar fecha en formato dd/mm/yyyy o dd-mm-yyyy
            Dim fecha As Date = ExtraerFechaDeSubtexto(subTexto)
            If fecha <> Date.MinValue Then Return fecha

            ' Buscar fecha en formato "dd de MES de yyyy"
            fecha = ExtraerFechaTexto(subTexto)
            If fecha <> Date.MinValue Then Return fecha
        End If

        ' Búsqueda genérica de fechas en todo el texto (solo si no se encontró antes)
        Return ExtraerFechaGenerica(texto)
    End Function

    ''' <summary>
    ''' Extrae fecha en formato dd/mm/yyyy - MUY RÁPIDO
    ''' </summary>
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

            ' Probar diferentes combinaciones
            Dim fecha As Date

            ' dd/mm/yyyy
            If d1.Length <= 2 AndAlso d2.Length <= 2 AndAlso d3.Length = 4 Then
                If Date.TryParseExact($"{d1}/{d2}/{d3}", "dd/MM/yyyy", Nothing, Globalization.DateTimeStyles.None, fecha) Then
                    Return fecha
                End If
                If Date.TryParseExact($"{d1}/{d2}/{d3}", "d/M/yyyy", Nothing, Globalization.DateTimeStyles.None, fecha) Then
                    Return fecha
                End If
            End If

            ' yyyy/mm/dd
            If d1.Length = 4 AndAlso d2.Length <= 2 AndAlso d3.Length <= 2 Then
                If Date.TryParseExact($"{d1}/{d2}/{d3}", "yyyy/MM/dd", Nothing, Globalization.DateTimeStyles.None, fecha) Then
                    Return fecha
                End If
            End If
        Next

        Return Date.MinValue
    End Function

    ''' <summary>
    ''' Extrae fecha en formato "dd de MES de yyyy"
    ''' </summary>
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
    ''' <summary>
    ''' Extrae los datos del PDF - VERSIÓN RÁPIDA (sin OCR)
    ''' </summary>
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
            ' (Mucho más rápido que leer el PDF)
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

            ' Insertar cada 20 registros o al final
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
                        System.Diagnostics.Debug.WriteLine($"✅ Insertados {registros.Count} registros en lote")
                    Catch
                        tran.Rollback()
                        Throw
                    End Try
                End Using
            End Using
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"❌ Error batch insert: {ex.Message}")
        End Try
    End Sub

    ' Al final del proceso, insertar los que quedaron
    Private Sub InsertarRegistrosRestantes()
        InsertarRegistrosBatch()
    End Sub


    ''' <summary>
    ''' Estructura para almacenar datos extraídos del PDF
    ''' </summary>
    Private Class DatosPDF
        Public Property NumeroIdentificacion As String = ""
        Public Property FechaInicio As Date = Date.MinValue
        Public Property FechaFin As Date = Date.MinValue
        Public Property Dias As Integer = 0
        Public Property Diagnostico As String = ""
    End Class

    ''' <summary>
    ''' Extrae los datos del PDF usando OCR y patrones de texto
    ''' </summary>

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
                ' Si solo se encontró inicio, asumir 1 día
                resultado.FechaFin = resultado.FechaInicio
                resultado.Dias = 1
            Else
                resultado.Dias = (resultado.FechaFin - resultado.FechaInicio).Days + 1
            End If

            ' 7. Si no hay diagnóstico, usar 9999
            If String.IsNullOrEmpty(resultado.Diagnostico) Then
                resultado.Diagnostico = "9999"
            End If

            ' Debug output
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

    ''' <summary>
    ''' Extrae diagnóstico del texto del PDF
    ''' </summary>
    ''' <summary>
    ''' Extrae diagnóstico del texto del PDF - VERSIÓN MEJORADA
    ''' </summary>
    Private Function ExtraerDiagnosticoDelTexto(texto As String) As String
        Dim patrones As String() = {
        "DIAGNOSTICO\s+PRINCIPAL\s*:?\s*([A-Z0-9]{3,5})",
        "DIAGN[ÓO]STICO\s+PRINCIPAL\s*:?\s*([A-Z0-9]{3,5})",
        "DIAGNOSTICO\s*:?\s*([A-Z0-9]{3,5})",
        "DIAG\s*:?\s*([A-Z0-9]{3,5})",
        "C[ÓO]DIGO\s*CIE\s*:?\s*([A-Z0-9]{3,5})",
        "CIE-?\s*:?\s*([A-Z0-9]{3,5})",
        "([A-Z]\d{2,3})(?=\s|$|\n|\.)"  ' Buscar patrón de código CIE (letra + 2-3 dígitos)
    }

        For Each patron In patrones
            Dim match = System.Text.RegularExpressions.Regex.Match(texto, patron,
                    System.Text.RegularExpressions.RegexOptions.IgnoreCase Or
                    System.Text.RegularExpressions.RegexOptions.Multiline)
            If match.Success Then
                Dim diagnostico As String = match.Groups(1).Value.Trim().ToUpper()
                ' Validar que sea un código CIE válido (letra + 2-3 dígitos)
                If System.Text.RegularExpressions.Regex.IsMatch(diagnostico, "^[A-Z]\d{2,3}$") Then
                    System.Diagnostics.Debug.WriteLine($"✅ Diagnóstico encontrado: {diagnostico}")
                    Return diagnostico
                End If
            End If
        Next

        ' Si no se encontró diagnóstico válido, retornar "9999"
        System.Diagnostics.Debug.WriteLine("⚠️ No se encontró diagnóstico válido, usando 9999")
        Return "9999"
    End Function








    Private Function ExtraerDatosDelPDFUltraRapido(pdfBytes As Byte(), nombreArchivo As String, fechaPorDefecto As Date) As DatosPDF
        Dim resultado As New DatosPDF()

        Try
            ' ========== 1. EXTRAER DEL NOMBRE DEL ARCHIVO (0 ms) ==========
            resultado.NumeroIdentificacion = ExtraerNumeroDesdeNombreArchivo(nombreArchivo)
            ExtraerFechasDelNombreArchivo(nombreArchivo, resultado)

            ' ========== 2. SI EL NOMBRE NO TIENE DATOS, USAR DEFAULTS (NO LEER PDF) ==========
            If String.IsNullOrEmpty(resultado.NumeroIdentificacion) Then
                ' NO LEER PDF - usar default temporal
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

    ' ✅ CAMBIO: Procesar TODOS los PDFs en paralelo con máximo 10 hilos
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

            ' ========== RECOLECTAR TODOS LOS PDFS ==========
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

            System.Diagnostics.Debug.WriteLine($"📊 Total PDFs a procesar: {todosLosPdfs.Count}")

            ' ========== PROCESAR EN PARALELO CON MÁXIMO 10 HILOS ==========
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

                    ' Descargar PDF (solo una vez)
                    Dim pdfBytes As Byte() = DescargarPDFAzure(fileClient)

                    ' Extraer datos SOLO del nombre (ULTRA RÁPIDO)
                    Dim datosPDF As DatosPDF = ExtraerDatosDelPDFUltraRapido(pdfBytes, pdfItem.Name, fechaSeleccionada)

                    If datosPDF Is Nothing Then
                        errores.Add($"No se pudieron extraer datos de: {pdfItem.Name}")
                        Return
                    End If

                    ' Validar datos
                    If datosPDF.NumeroIdentificacion = "0" Then
                        ' Archivo sin identificación - mover a pendientes
                        MoverAPendientes(fileClient, pdfItem.Name, fechaSeleccionada)
                        Return
                    End If

                    ' Generar número de radicación
                    Dim fechaRadicacion As String = datosPDF.FechaInicio.ToString("ddMMyy")
                    Dim ultimos4 As String = If(datosPDF.NumeroIdentificacion.Length >= 4,
                        datosPDF.NumeroIdentificacion.Substring(datosPDF.NumeroIdentificacion.Length - 4),
                        datosPDF.NumeroIdentificacion).TrimStart("0"c)
                    If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                    Dim noRadicacion As String = $"{ultimos4}{fechaRadicacion}"

                    ' Renombrar PDF (solo si es necesario)
                    Dim nuevoNombrePDF As String = $"{noRadicacion}.pdf"
                    If pdfItem.Name.ToLower() <> nuevoNombrePDF.ToLower() Then
                        RenombrarPDFEnAzure(fileClient, subDirClient, pdfItem.Name, nuevoNombrePDF)
                    End If

                    ' Insertar en BD (USANDO ACUMULADOR)
                    Dim feccau As Date = ObtenerFechaFECCAUSai(fechaSeleccionada)
                    Dim diagnostico As String = If(String.IsNullOrEmpty(datosPDF.Diagnostico), "9999", datosPDF.Diagnostico)

                    ' ACUMULAR para batch insert
                    AcumularRegistro(noRadicacion, datosPDF.NumeroIdentificacion, fechaSeleccionada,
                                    datosPDF.FechaInicio, datosPDF.FechaFin, datosPDF.Dias,
                                    diagnostico, feccau, Date.Today, Session("usuario")?.ToString())

                    Interlocked.Increment(registrosInsertados)

                Catch ex As Exception
                    errores.Add($"Error procesando {pdfInfo.archivo.Name}: {ex.Message}")
                End Try
            End Sub)

            ' Insertar registros restantes
            InsertarRegistrosRestantes()

            ' Actualizar UI
            CargarGridFormularios(fechaSeleccionada, fechaSeleccionada, nit)
            MostrarBotones()

            Dim mensaje As String = $"⚡ PROCESADO EN PARALELO: {registrosInsertados} registros en {todosLosPdfs.Count} PDFs"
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

    ' ✅ CAMBIO: Subir directo sin desbloquear (ahorra tiempo)
    Private Sub SubirBytesAzureDirecto(pdfBytes As Byte(), nombreArchivo As String, azurePath As String)
        Try
            Dim share As New ShareClient(connectionStringAzure, shareName)

            ' Crear estructura de carpetas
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

            ' Subir en un solo bloque si es pequeño
            Using ms As New MemoryStream(pdfBytes)
                fileClient.Create(ms.Length)
                ms.Position = 0
                fileClient.UploadRange(New HttpRange(0, ms.Length), ms) ' Una sola operación
            End Using

        Catch ex As Exception
            RegistrarLog($"Error subiendo a Azure: {ex.Message}", "ERROR", Session("usuario"), "SubirAzure", nombreArchivo)
        End Try
    End Sub
    ''' <summary>
    ''' Convierte abreviatura de mes a número (ej: FEB → 2, ENE → 1)
    ''' </summary>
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

    ''' <summary>
    ''' Convierte nombre de mes en español a número
    ''' </summary>


    Private Function ConvertirMesTextoANumero(mesTexto As String) As Integer
        Dim meses As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase) From {
        {"ENERO", 1}, {"FEBRERO", 2}, {"MARZO", 3}, {"ABRIL", 4},
        {"MAYO", 5}, {"JUNIO", 6}, {"JULIO", 7}, {"AGOSTO", 8},
        {"SEPTIEMBRE", 9}, {"OCTUBRE", 10}, {"NOVIEMBRE", 11}, {"DICIEMBRE", 12}
    }

        ' También soportar abreviaturas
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

            ' ========== FORMATO 1: (dd-mm-aaaa) - MÁS RÁPIDO ==========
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
                        System.Diagnostics.Debug.WriteLine($"   ✅ Fecha encontrada: {datos.FechaInicio:dd/MM/yyyy}")
                        Return
                    End If
                End If
            End If

            ' ========== FORMATO 2: ddMMyy-ddMMyy ==========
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
                System.Diagnostics.Debug.WriteLine($"   ✅ Fechas encontradas: {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                Return
            End If

            ' ========== FORMATO 3: d-dMes ==========
            Dim patronRango = System.Text.RegularExpressions.Regex.Match(nombreSinExt, "(\d+)-(\d+)([A-Za-z]{3})", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            If patronRango.Success Then
                Dim diaIni = CInt(patronRango.Groups(1).Value)
                Dim diaFin = CInt(patronRango.Groups(2).Value)
                Dim mesTexto = patronRango.Groups(3).Value.ToUpper()
                Dim mesNumero = ConvertirMesAbreviaturaANumero(mesTexto)

                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anioActual, mesNumero, diaIni)
                    datos.FechaFin = New Date(anioActual, mesNumero, diaFin)
                    System.Diagnostics.Debug.WriteLine($"   ✅ Fechas encontradas: {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                    Return
                End If
            End If

            ' ========== FORMATO 4: "DEL 22 24 DE MARZO DE 2026" ==========
            Dim patronDel As New System.Text.RegularExpressions.Regex(
            "DEL\s+(\d{1,2})\s+(\d{1,2})\s+DE\s+([A-Za-záéíóúñ]+)\s+DE\s+(\d{4})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim match = patronDel.Match(nombreSinExt)
            If match.Success Then
                Dim diaIni = CInt(match.Groups(1).Value)
                Dim diaFin = CInt(match.Groups(2).Value)
                Dim mesTexto = match.Groups(3).Value.ToUpper()
                Dim anio = CInt(match.Groups(4).Value)
                Dim mesNumero = ConvertirMesTextoANumero(mesTexto)

                If mesNumero > 0 Then
                    datos.FechaInicio = New Date(anio, mesNumero, diaIni)
                    datos.FechaFin = New Date(anio, mesNumero, diaFin)
                    System.Diagnostics.Debug.WriteLine($"   ✅ Fechas encontradas (formato DEL): {datos.FechaInicio:dd/MM/yyyy} - {datos.FechaFin:dd/MM/yyyy}")
                    Return
                End If
            End If

            ' ========== SI NO SE ENCONTRÓ NINGÚN FORMATO ==========
            datos.FechaInicio = DateTime.Now.Date
            datos.FechaFin = DateTime.Now.Date
            System.Diagnostics.Debug.WriteLine($"   ⚠️ No se encontró fecha, usando hoy")

        Catch ex As Exception
            datos.FechaInicio = DateTime.Now.Date
            datos.FechaFin = DateTime.Now.Date
        End Try
    End Sub

    ''' <summary>
    ''' Parsea una fecha en diferentes formatos
    ''' </summary>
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

        ' Si falla con formatos exactos, intentar parseo genérico
        If Date.TryParse(fechaStr, fecha) Then
            Return fecha
        End If

        Return Date.MinValue
    End Function

    ''' <summary>
    ''' Extrae diagnóstico avanzado usando patrones más flexibles
    ''' </summary>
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

                    ' ========== USAR PARÁMETROS EN LUGAR DE CONCATENACIÓN ==========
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

                    ' ========== CONSULTA CON PARÁMETROS PARA PRÓRROGA ==========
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

                    ' ========== INSERT CON PARÁMETROS ==========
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

                    ' ========== OBTENER EL NUMRAD GENERADO ==========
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

                    ' ========== ELIMINAR DE RESULTADO CARGA ==========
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

            ' ========== RECARGAR EL GRID CON PARÁMETROS ==========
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

    Protected Sub btnDescargarPdfs_Click(sender As Object, e As EventArgs) Handles btnDescargarPdfs.Click
        Try
            Dim fechaIniSelec As Date = CDate(Me.txtFecDesde.Text)
            Dim fechaStr As String = fechaIniSelec.ToString("yyyy-MM-dd")
            Dim fechaCarpeta As String = fechaIniSelec.ToString("yyyyMMdd")
            Dim nit As String = "800139545"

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

            ' ========== 1. PROCESAR REGISTROS DE LA BASE DE DATOS ==========
            Dim query As String = "SELECT NO_RADICACION, NUMERO_IDENTIFICACION, NIT, ESTADO_CARGA 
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
                            Dim nitEmpresa As String = rdr("NIT").ToString().Trim()
                            Dim estadoCarga As String = rdr("ESTADO_CARGA").ToString().Trim()

                            If String.IsNullOrWhiteSpace(numRadicacion) OrElse
                           String.IsNullOrWhiteSpace(nitEmpresa) Then
                                errores.Add($"Faltan datos - Rad:{numRadicacion}, ID:{numeroIdent}, NIT:{nitEmpresa}")
                                Continue While
                            End If

                            ' ========== CONSTRUIR RUTAS POSIBLES ==========
                            Dim rutasPosibles As New List(Of String)

                            ' Si tiene número de identificación, buscar en carpeta normal
                            If Not String.IsNullOrWhiteSpace(numeroIdent) Then
                                rutasPosibles.Add($"PROCESOS_RADICACION/{nitEmpresa}/{fechaCarpeta}/{numeroIdent}")
                            End If

                            ' Siempre buscar también en PENDIENTES
                            rutasPosibles.Add($"PROCESOS_RADICACION/{nitEmpresa}/{fechaCarpeta}/PENDIENTES")

                            ' Si el estado es pendiente o no tiene identificación, priorizar PENDIENTES
                            If estadoCarga = "PENDIENTE" OrElse String.IsNullOrEmpty(numeroIdent) Then
                                rutasPosibles.Sort(Function(a, b)
                                                       If a.Contains("PENDIENTES") Then Return -1
                                                       If b.Contains("PENDIENTES") Then Return 1
                                                       Return 0
                                                   End Function)
                            End If

                            Dim pdfEncontrado As Boolean = False
                            Dim pdfStreams As New List(Of MemoryStream)
                            Dim archivosProblematicos As New List(Of String)

                            ' Buscar en todas las rutas posibles
                            For Each remoteDir In rutasPosibles
                                If pdfEncontrado Then Exit For

                                Dim share As New ShareClient(connectionStringAzure, shareName)
                                Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)
                                System.Diagnostics.Debug.WriteLine($"Buscando en Azure: {remoteDir}")

                                If Not dirClient.Exists().Value Then
                                    Continue For
                                End If

                                ' Buscar el PDF con el nombre de radicación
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
                                                ' Si está en PENDIENTES, usar password vacío
                                                Dim password As String = If(remoteDir.Contains("PENDIENTES"), "", numeroIdent)
                                                pdfBytes = DesbloquearPdfParaFusion(pdfBytes, password, nombreArchivoPdf)
                                                pdfStreams.Add(New MemoryStream(pdfBytes))
                                                pdfEncontrado = True
                                                System.Diagnostics.Debug.WriteLine($"✅ PDF encontrado en: {remoteDir}")
                                            Catch ex As Exception
                                                archivosProblematicos.Add($"{nombreArchivoPdf}: {ex.Message}")
                                                errores.Add($"Error procesando {nombreArchivoPdf}: {ex.Message}")
                                            End Try
                                        End Using
                                    Catch ex As Exception
                                        errores.Add($"Error descargando {nombreArchivoPdf}: {ex.Message}")
                                    End Try
                                Else
                                    ' Si no existe con ese nombre, buscar cualquier PDF en la carpeta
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
                                                        Dim password As String = If(remoteDir.Contains("PENDIENTES"), "", numeroIdent)
                                                        pdfBytes = DesbloquearPdfParaFusion(pdfBytes, password, item.Name)
                                                        pdfStreams.Add(New MemoryStream(pdfBytes))
                                                        pdfEncontrado = True
                                                        System.Diagnostics.Debug.WriteLine($"✅ PDF encontrado (nombre alternativo): {remoteDir}/{item.Name}")
                                                        Exit For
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
                            Next

                            If Not pdfEncontrado OrElse pdfStreams.Count = 0 Then
                                errores.Add($"No se encontró PDF para {numRadicacion} (Cédula: {numeroIdent})")
                                If archivosProblematicos.Count > 0 Then
                                    errores.Add($"Archivos problemáticos: {String.Join(", ", archivosProblematicos)}")
                                End If
                                Continue While
                            End If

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
                                    ' Crear carpeta con el número de identificación o "PENDIENTES"
                                    Dim nombreCarpeta As String = If(String.IsNullOrEmpty(numeroIdent), "PENDIENTES", numeroIdent)
                                    Dim rutaIdent As String = Path.Combine(rutaBaseLocal, nombreCarpeta)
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

            ' ========== 2. BUSCAR PDFS PENDIENTES (SIN REGISTRO EN BD) ==========
            Try
                Dim rutaPendientesAzure As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/PENDIENTES"
                Dim share As New ShareClient(connectionStringAzure, shareName)
                Dim dirPendientes As ShareDirectoryClient = share.GetDirectoryClient(rutaPendientesAzure)

                If dirPendientes.Exists().Value Then
                    System.Diagnostics.Debug.WriteLine($"Buscando PDFs pendientes en: {rutaPendientesAzure}")

                    For Each item As ShareFileItem In dirPendientes.GetFilesAndDirectories()
                        If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                            Try
                                System.Diagnostics.Debug.WriteLine($"   📄 Procesando pendiente: {item.Name}")

                                Dim fileClient = dirPendientes.GetFileClient(item.Name)
                                Dim pdfBytes As Byte() = DescargarPDFAzure(fileClient)

                                ' Desbloquear PDF (los pendientes no tienen contraseña)
                                pdfBytes = DesbloquearPdfParaFusion(pdfBytes, "", item.Name)

                                ' Crear carpeta PENDIENTES en el ZIP
                                Dim rutaPendientesLocal As String = Path.Combine(rutaBaseLocal, "PENDIENTES")
                                If Not Directory.Exists(rutaPendientesLocal) Then
                                    Directory.CreateDirectory(rutaPendientesLocal)
                                End If

                                Dim rutaPDFLocal As String = Path.Combine(rutaPendientesLocal, item.Name)
                                File.WriteAllBytes(rutaPDFLocal, pdfBytes)
                                totalUnidos += 1
                                System.Diagnostics.Debug.WriteLine($"   ✅ PDF pendiente guardado: {rutaPDFLocal}")

                            Catch ex As Exception
                                errores.Add($"Error procesando pendiente {item.Name}: {ex.Message}")
                            End Try
                        End If
                    Next
                End If
            Catch ex As Exception
                System.Diagnostics.Debug.WriteLine($"Error accediendo a carpeta PENDIENTES: {ex.Message}")
                ' No es error crítico, solo continuar
            End Try

            ' ========== 3. GENERAR ZIP ==========
            If totalUnidos = 0 Then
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

            ' ========== NUEVO ORDEN DE VALIDACIONES ==========
            ' 1. Primero validar si ya existe en RADICACIONES (DUPLICADO)
            If radExacta Then
                estadoCarga = "DUPLICADA"
            ElseIf radParcial Then
                estadoCarga = "POSIBLE DUPLICADA"
            Else
                ' 2. Validar empleado
                If Not empExiste Then
                    estadoCarga = "EMPLEADO NO EXISTE"
                Else
                    ' 3. Validar diagnóstico
                    If Not diagExiste Then
                        estadoCarga = "DIAGNOSTICO NO EXISTE"
                    Else
                        ' 4. Validar trámites
                        Dim resTramite = DeterminarTipoTramite(origen, contingencia, tipoAtencion, tramite)
                        If resTramite <> "ok" Then
                            estadoCarga = resTramite
                        Else
                            ' 5. Validar días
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

            ' Actualizar el estado en la tabla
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
        btnDescargarPdfs.Visible = True
        imgbttActualizar_Click.Visible = True
        btnEliminar.Visible = True
    End Sub
    Protected Sub btnEliminar_Click(sender As Object, e As EventArgs) Handles btnEliminar.Click
        Try
            Dim registrosEliminados As Integer = 0
            Dim registrosMovidos As Integer = 0
            Dim erroresEliminacion As New List(Of String)
            Dim registrosSeleccionados As New List(Of Dictionary(Of String, String))

            ' ========== 1. RECOLECTAR REGISTROS SELECCIONADOS ==========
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

            ' ========== 2. PROCESAR CADA REGISTRO ==========
            For Each registro In registrosSeleccionados
                Try
                    ' ========== 2.1 ELIMINAR EL PDF DE AZURE ==========
                    Dim nit As String = registro("NIT")
                    Dim numeroIdent As String = registro("NumeroIdent")
                    Dim noRadicacion As String = registro("NoRadicacion")

                    Try
                        ' Obtener la fecha de recepción del registro para construir la ruta
                        Dim sqlFecha As String = "SELECT FECHA_RECEPCION FROM RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION = @noRad AND NUMERO_IDENTIFICACION = @numIdent"
                        Dim fechaRecepcion As Date = Date.Today

                        Using connTemp As New SqlClient.SqlConnection(databaseO)
                            connTemp.Open()
                            Using cmdTemp As New SqlClient.SqlCommand(sqlFecha, connTemp)
                                cmdTemp.Parameters.AddWithValue("@noRad", noRadicacion)
                                cmdTemp.Parameters.AddWithValue("@numIdent", numeroIdent)
                                Dim result = cmdTemp.ExecuteScalar()
                                If result IsNot Nothing Then
                                    fechaRecepcion = CDate(result)
                                End If
                            End Using
                        End Using

                        Dim fechaCarpeta As String = fechaRecepcion.ToString("yyyyMMdd")
                        Dim rutaAzure As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}/{numeroIdent}"
                        Dim share As New ShareClient(connectionStringAzure, shareName)
                        Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(rutaAzure)

                        If dirClient.Exists().Value Then
                            ' Buscar el PDF con el nombre de radicación
                            Dim nombrePDF As String = $"{noRadicacion}.pdf"
                            Dim fileClient = dirClient.GetFileClient(nombrePDF)

                            If fileClient.Exists().Value Then
                                ' Eliminar el PDF
                                fileClient.Delete()
                                System.Diagnostics.Debug.WriteLine($"✅ PDF eliminado: {rutaAzure}/{nombrePDF}")
                                RegistrarLog($"PDF eliminado: {rutaAzure}/{nombrePDF}", "INFO", Session("usuario")?.ToString(), "EliminarPDF", noRadicacion)
                            Else
                                ' Si no existe con ese nombre, buscar cualquier PDF en la carpeta
                                Dim pdfs = dirClient.GetFilesAndDirectories().Where(Function(f) Not f.IsDirectory AndAlso f.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)).ToList()
                                If pdfs.Count > 0 Then
                                    Dim pdfExistente = pdfs(0).Name
                                    Dim fileClientExistente = dirClient.GetFileClient(pdfExistente)
                                    fileClientExistente.Delete()
                                    System.Diagnostics.Debug.WriteLine($"✅ PDF eliminado (nombre alternativo): {rutaAzure}/{pdfExistente}")
                                End If
                            End If

                            ' Verificar si la carpeta quedó vacía (sin PDFs)
                            Dim archivosRestantes = dirClient.GetFilesAndDirectories().Where(Function(f) Not f.IsDirectory AndAlso f.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)).ToList()
                            If archivosRestantes.Count = 0 Then
                                ' Eliminar la carpeta del empleado
                                dirClient.Delete()
                                System.Diagnostics.Debug.WriteLine($"📁 Carpeta eliminada: {rutaAzure}")

                                ' Verificar si la carpeta de fecha también quedó vacía
                                Dim rutaFecha As String = $"PROCESOS_RADICACION/{nit}/{fechaCarpeta}"
                                Dim dirFechaClient = share.GetDirectoryClient(rutaFecha)
                                If dirFechaClient.Exists().Value Then
                                    Dim elementosFecha = dirFechaClient.GetFilesAndDirectories().ToList()
                                    If elementosFecha.Count = 0 Then
                                        dirFechaClient.Delete()
                                        System.Diagnostics.Debug.WriteLine($"📁 Carpeta de fecha eliminada: {rutaFecha}")
                                    End If
                                End If
                            End If
                        End If
                    Catch ex As Exception
                        System.Diagnostics.Debug.WriteLine($"⚠️ Error eliminando PDF: {ex.Message}")
                        erroresEliminacion.Add($"Error eliminando PDF de {noRadicacion}: {ex.Message}")
                    End Try

                    ' ========== 2.2 ELIMINAR EL REGISTRO DE LA BASE DE DATOS ==========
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
                            RegistrarLog($"Registro eliminado: {noRadicacion} - {numeroIdent} | " &
                               $"Estado: {estadoVerificado} | Movido: {registroMovido} | " &
                               $"Eliminado: {registroEliminado} | Debug: {debugInfo}",
                           "INFO",
                           Session("usuario").ToString(),
                           "EliminarRegistro",
                           noRadicacion)
                        Else
                            erroresEliminacion.Add($"{noRadicacion} ({numeroIdent}) - {mensaje}")
                            RegistrarLog($"Error al eliminar {noRadicacion}: {mensaje} | " &
                               $"Estado: {estadoVerificado} | Debug: {debugInfo}",
                           "ERROR",
                           Session("usuario").ToString(),
                           "EliminarRegistro",
                           noRadicacion)
                        End If
                    Else
                        erroresEliminacion.Add($"{noRadicacion} ({numeroIdent}) - No se obtuvo respuesta del SP")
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

            ' ========== 3. RECARGAR EL GRID ==========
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
                btnDescargarPdfs.Visible = True
                imgbttActualizar_Click.Visible = True
                btnEliminar.Visible = True
            End If

            ' ========== 4. MOSTRAR RESULTADOS ==========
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
            ' Login único (se hace una sola vez para todas las carpetas)
            Dim loginOk As Boolean = HacerLoginYCapturarCookies()
            If Not loginOk Then
                MostrarError("No se pudo autenticar en SharePoint.")
                Return
            End If

            ' Procesar cada URL
            For Each url As String In SHAREPOINT_URLS
                System.Diagnostics.Debug.WriteLine($"=== PROCESANDO URL: {url} ===")
                EjecutarProcesoParaUrl(url, fechaDesde, fechaHasta)
            Next

        Catch ex As Exception
            MostrarError("Error en el proceso de SharePoint: " & ex.Message)
        Finally
            ' Cerrar el navegador al terminar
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
        ' Navegar a la URL específica
        _driver.Navigate().GoToUrl(url)
        Thread.Sleep(5000) ' Esperar carga

        ' Esperar que la página cargue completamente
        Dim wait As New WebDriverWait(_driver, TimeSpan.FromSeconds(30))
        Try
            wait.Until(Function(d) d.FindElements(By.CssSelector("[data-automationid]")).Count > 0)
        Catch
            ' Si no encuentra elementos, continuar de todas formas
        End Try

        ' Extraer la ruta de la carpeta desde la URL
        Dim rutaCarpeta As String = ExtraerRutaCarpetaDesdeUrl(url)

        ' PASO 1: Recorrer la carpeta vía API REST (descarga y sube a Azure)
        _archivosDescargados.Clear()
        _errores.Clear()

        Dim sw As New Diagnostics.Stopwatch()
        sw.Start()

        RecorrerApiRecursivo(rutaCarpeta, fechaDesde, fechaHasta, 0)

        sw.Stop()
        System.Diagnostics.Debug.WriteLine($"⏱ Proceso completado para URL: {sw.Elapsed.TotalSeconds:F1}s")

        ' Mostrar resultados de esta URL
        MostrarResultadoParcial(fechaDesde, fechaHasta, url)

        ' ═══════════════════════════════════════════════════════════════
        ' ⚠️ NO LLAMAR A ProcesarPDFsDesdeAzure - YA SE HIZO TODO EN LA DESCARGA
        ' ═══════════════════════════════════════════════════════════════
        System.Diagnostics.Debug.WriteLine("✅ Proceso completado (descarga, procesamiento e inserción en BD)")
    End Sub

    ''' <summary>
    ''' Extrae la ruta de la carpeta desde la URL de SharePoint
    ''' </summary>
    ''' <summary>
    ''' Extrae la ruta de la carpeta desde la URL de SharePoint
    ''' </summary>
    Private Function ExtraerRutaCarpetaDesdeUrl(url As String) As String
        Try
            ' Extraer el ID único de la URL para identificar la carpeta
            ' Los IDs son:
            ' URL1: IgC22t-T0LPcQKb8I3Gkhsb_AZqc1lIq2h-5Eknfaejxkl0
            ' URL2: EqOdWIJHVZlOrXAFcj9MX3oBUyRuH4pgaCmaiwlYzouZuA
            ' URL3: EpPeshd_fURHqFhgWMhzd7kBwyljlH1fdfSNT4ceOxOihQ

            If url.Contains("IgC22t") Then
                Return "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026"
            ElseIf url.Contains("EqOdWIJ") Then
                Return "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026 - COPIA 1"
            ElseIf url.Contains("EpPeshd") Then
                Return "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026 - COPIA 2"
            Else
                ' Ruta por defecto
                Return "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026"
            End If
        Catch
            Return "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026"
        End Try
    End Function

    Private Sub MostrarResultadoParcial(fechaDesde As Date, fechaHasta As Date, url As String)
        ' Mostrar resultados de cada URL (puedes acumular en un StringBuilder global)
        If _archivosDescargados.Count > 0 Then
            System.Diagnostics.Debug.WriteLine($"  ✅ URL procesada: {_archivosDescargados.Count} archivos")
        Else
            System.Diagnostics.Debug.WriteLine($"  ⚠️ URL sin archivos en el rango")
        End If
    End Sub

    Private Sub RecorrerApiRecursivo(rutaCarpeta As String,
                                  fechaDesde As Date,
                                  fechaHasta As Date,
                                  nivel As Integer)
        If nivel > MAX_NIVEL Then Return

        Try
            ' ── 1. Obtener archivos y carpetas en PARALELO ─────────
            Dim urlFiles As String = String.Format(SP_API, Uri.EscapeDataString(rutaCarpeta))
            Dim urlFolders As String = String.Format(SP_FOLDERS_API, Uri.EscapeDataString(rutaCarpeta))

            Dim taskFiles = _httpClient.GetStringAsync(urlFiles)
            Dim taskFolders = _httpClient.GetStringAsync(urlFolders)

            ' Esperar ambas peticiones simultáneamente
            Task.WaitAll(taskFiles, taskFolders)

            ' ── 2. Procesar PDFs del nivel actual ──────────────────
            If taskFiles.IsCompleted AndAlso Not taskFiles.IsFaulted Then
                ProcesarArchivosDesdJson(taskFiles.Result, rutaCarpeta,
                                     fechaDesde, fechaHasta)
            End If

            ' ── 3. Recorrer subcarpetas en paralelo (máx 4 a la vez)
            If taskFolders.IsCompleted AndAlso Not taskFolders.IsFaulted Then
                Dim subcarpetas As New List(Of String)()
                Try
                    Dim jObj As JObject = JObject.Parse(taskFolders.Result)
                    Dim results As JArray = TryCast(jObj("d")?("results"), JArray)
                    If results IsNot Nothing Then
                        For Each f As JToken In results
                            Dim nombre As String = f("Name")?.ToString()
                            ' Excluir carpetas del sistema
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
                    ' Paralelo con máximo 4 hilos simultáneos para no saturar la API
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
                If String.IsNullOrEmpty(nombre) OrElse
               Not nombre.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                    Continue For
                End If

                ' La API devuelve la fecha en formato ISO — no necesita traducción
                Dim fechaStr As String = f("TimeLastModified")?.ToString()
                Dim fechaMod As Date = Date.Today
                DateTime.TryParse(fechaStr, fechaMod)

                If fechaMod.Date < fechaDesde.Date OrElse
               fechaMod.Date > fechaHasta.Date Then
                    Continue For   ' fuera de rango, saltar
                End If

                ' URL de descarga directa desde la API
                Dim serverUrl As String = f("ServerRelativeUrl")?.ToString()
                Dim urlDescarga As String = SP_BASE & "/_layouts/15/download.aspx" &
                                        "?SourceUrl=" & Uri.EscapeDataString(serverUrl)

                DescargarPdfYSubirAzure(urlDescarga, nombre, rutaCarpeta, fechaMod)
            Next

        Catch ex As Exception
            _errores.Add($"Error procesando archivos en {rutaCarpeta}: {ex.Message}")
        End Try
    End Sub
    Private Sub DescargarPdfYSubirAzure(urlDescarga As String,
                                 nombreArchivo As String,
                                 rutaCarpeta As String,
                                 fechaMod As Date)
        Try
            ' Descargar en memoria directamente con HttpClient autenticado
            Dim pdfBytes As Byte() = _httpClient.GetByteArrayAsync(urlDescarga).Result

            If pdfBytes Is Nothing OrElse pdfBytes.Length < 100 Then
                _errores.Add($"PDF vacío: {nombreArchivo}")
                Return
            End If

            System.Diagnostics.Debug.WriteLine($"✅ Descargado: {nombreArchivo} ({pdfBytes.Length} bytes)")

            ' ========== 1. EXTRAER DATOS DEL PDF ==========
            Dim datosPDF As DatosPDF = ExtraerDatosDelPDFConNombre(pdfBytes, nombreArchivo, fechaMod.Date)

            If datosPDF Is Nothing Then
                _errores.Add($"No se pudieron extraer datos de: {nombreArchivo}")
                Return
            End If

            ' ========== VERIFICAR SI SE ENCONTRÓ IDENTIFICACIÓN ==========
            Dim esPendiente As Boolean = String.IsNullOrEmpty(datosPDF.NumeroIdentificacion)

            Dim carpetaDestino As String
            Dim nombreArchivoDestino As String
            Dim noRadicacion As String = ""

            If esPendiente Then
                ' ========== CASO PENDIENTE: Sin identificación ==========
                System.Diagnostics.Debug.WriteLine($"⚠️ SIN IDENTIFICACIÓN - Archivo pendiente: {nombreArchivo}")

                ' Usar la fecha de modificación como base
                datosPDF.FechaInicio = fechaMod.Date
                datosPDF.FechaFin = fechaMod.Date
                datosPDF.Dias = 1
                datosPDF.Diagnostico = "9999"

                ' Generar un ID temporal basado en timestamp para evitar conflictos
                Dim timestamp As String = DateTime.Now.ToString("yyyyMMddHHmmssfff")
                Dim nombreBase As String = Path.GetFileNameWithoutExtension(nombreArchivo)
                ' Sanitizar nombre para evitar caracteres problemáticos
                nombreBase = SanitizarNombreArchivo(nombreBase)
                If nombreBase.Length > 50 Then nombreBase = nombreBase.Substring(0, 50)

                noRadicacion = $"PEND_{timestamp}_{nombreBase}"
                nombreArchivoDestino = $"{noRadicacion}.pdf"

                ' Construir ruta en carpeta PENDIENTES
                Dim fechaCarpeta As String = fechaMod.ToString("yyyyMMdd")
                carpetaDestino = $"PROCESOS_RADICACION/800139545/{fechaCarpeta}/PENDIENTES"

                System.Diagnostics.Debug.WriteLine($"   📝 Archivo pendiente: {noRadicacion}")
            Else
                ' ========== CASO NORMAL: Con identificación ==========
                ' Calcular días
                If datosPDF.FechaInicio = Date.MinValue OrElse datosPDF.FechaFin = Date.MinValue Then
                    datosPDF.FechaInicio = fechaMod.Date
                    datosPDF.FechaFin = fechaMod.Date
                    datosPDF.Dias = 1
                Else
                    datosPDF.Dias = (datosPDF.FechaFin - datosPDF.FechaInicio).Days + 1
                    If datosPDF.Dias <= 0 Then datosPDF.Dias = 1
                End If

                If String.IsNullOrEmpty(datosPDF.Diagnostico) Then datosPDF.Diagnostico = "9999"

                System.Diagnostics.Debug.WriteLine($"   📊 Datos extraídos:")
                System.Diagnostics.Debug.WriteLine($"      ID: {datosPDF.NumeroIdentificacion}")
                System.Diagnostics.Debug.WriteLine($"      Fechas: {datosPDF.FechaInicio:dd/MM/yyyy} - {datosPDF.FechaFin:dd/MM/yyyy}")
                System.Diagnostics.Debug.WriteLine($"      Días: {datosPDF.Dias}")

                ' ========== GENERAR NÚMERO DE RADICACIÓN ==========
                Dim fechaRadicacion As String = datosPDF.FechaInicio.ToString("ddMMyy")
                Dim ultimos4 As String = If(datosPDF.NumeroIdentificacion.Length >= 4,
                datosPDF.NumeroIdentificacion.Substring(datosPDF.NumeroIdentificacion.Length - 4),
                datosPDF.NumeroIdentificacion).TrimStart("0"c)
                If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
                noRadicacion = $"{ultimos4}{fechaRadicacion}"

                nombreArchivoDestino = $"{noRadicacion}.pdf"

                ' Construir ruta normal con cédula
                Dim fechaCarpeta As String = fechaMod.ToString("yyyyMMdd")
                carpetaDestino = $"PROCESOS_RADICACION/800139545/{fechaCarpeta}/{datosPDF.NumeroIdentificacion}"
            End If

            System.Diagnostics.Debug.WriteLine($"   📝 NO_RADICACION generado: {noRadicacion}")
            System.Diagnostics.Debug.WriteLine($"   🔄 Renombrando: {nombreArchivo} → {nombreArchivoDestino}")

            ' ========== SUBIR A AZURE CON EL NOMBRE CORRESPONDIENTE ==========
            SubirBytesAzureConNombre(pdfBytes, nombreArchivoDestino, carpetaDestino)

            ' ========== INSERTAR EN BASE DE DATOS (SOLO SI HAY IDENTIFICACIÓN) ==========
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
                ' ========== REGISTRO PENDIENTE: Solo en log, no en BD ==========
                RegistrarLog($"PDF pendiente sin identificación: {nombreArchivo} → {nombreArchivoDestino} en {carpetaDestino}",
                        "WARNING", Session("usuario")?.ToString(), "PDFPendiente", nombreArchivo)
            End If

            SyncLock _archivosDescargados
                Dim estado As String = If(esPendiente, "⚠️ PENDIENTE", "✅")
                _archivosDescargados.Add(
            $"{estado} {nombreArchivo} → {nombreArchivoDestino} | {fechaMod:dd/MM/yyyy} | " &
            $"Carpeta: {carpetaDestino}")
            End SyncLock

        Catch ex As Exception
            _errores.Add($"Error procesando '{nombreArchivo}': {ex.Message}")
            RegistrarLog($"Error: {ex.Message}", "ERROR", Session("usuario"), "DescargarYSubirAzure", nombreArchivo)
        End Try
    End Sub
    ''' <summary>
    ''' Sube el PDF a Azure con el nombre especificado (sin renombrar después)
    ''' </summary>
    Private Sub SubirBytesAzureConNombre(pdfBytes As Byte(), nombreArchivo As String, azurePath As String)
        Try
            ' ========== SANITIZAR NOMBRE DEL ARCHIVO ==========
            Dim nombreSanitizado As String = SanitizarNombreArchivo(nombreArchivo)

            Dim share As New ShareClient(connectionStringAzure, shareName)

            ' Crear estructura de carpetas
            Dim partes As String() = azurePath.Split("/"c)
            Dim rutaAcum As String = ""

            For Each parte In partes
                If String.IsNullOrEmpty(parte) Then Continue For
                rutaAcum = If(String.IsNullOrEmpty(rutaAcum), parte, rutaAcum & "/" & parte)

                Dim dir = share.GetDirectoryClient(rutaAcum)
                If Not dir.Exists().Value Then
                    dir.Create()
                    System.Diagnostics.Debug.WriteLine($"   📁 Carpeta creada: {rutaAcum}")
                End If
            Next

            Dim dirClient = share.GetDirectoryClient(azurePath)
            Dim nombreFinal As String = nombreSanitizado
            Dim fileClient = dirClient.GetFileClient(nombreFinal)

            ' Si ya existe, buscar un nombre alternativo
            If fileClient.Exists().Value Then
                Dim base$ = Path.GetFileNameWithoutExtension(nombreSanitizado)
                Dim ext$ = Path.GetExtension(nombreSanitizado)
                Dim n As Integer = 1
                Do
                    nombreFinal = $"{base}_{n}{ext}"
                    fileClient = dirClient.GetFileClient(nombreFinal)
                    n += 1
                Loop While fileClient.Exists().Value
                System.Diagnostics.Debug.WriteLine($"   ⚠️ Archivo ya existía, usando: {nombreFinal}")
            End If
            ' Subir en bloques de 4MB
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
            System.Diagnostics.Debug.WriteLine($"   ☁ Azure OK: {azurePath}/{nombreFinal}")
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"   ❌ Error subiendo a Azure: {ex.Message}")
            ' No lanzar excepción, solo registrar el error
            RegistrarLog($"Error subiendo a Azure: {ex.Message}", "ERROR", Session("usuario"), "SubirBytesAzureConNombre", nombreArchivo)
        End Try
    End Sub

    ''' <summary>
    ''' Inserta el registro directamente en la base de datos
    ''' </summary>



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
            ' ========== VALIDAR Y LIMPIAR DATOS ==========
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

                ' ========== 1. PRIMERO VERIFICAR SI YA EXISTE EL REGISTRO EN RADICACIONES ==========
                ' Buscar sin considerar diagnóstico para detectar duplicados exactos por fechas
                Dim sqlRadExacto As String = "SELECT COUNT(1) FROM RADICACIONES " &
                                         "WHERE NIT = @nit " &
                                         "AND NUMERO_IDENTIFICACION = @cedula " &
                                         "AND FECHA_INICIO_INCAPACIDAD = @fecInicio " &
                                         "AND FECHA_FIN_INCAPACIDAD = @fecFin"

                Using cmdRad As New SqlClient.SqlCommand(sqlRadExacto, conn)
                    cmdRad.Parameters.AddWithValue("@nit", "800139545")
                    cmdRad.Parameters.AddWithValue("@cedula", cedula)
                    cmdRad.Parameters.AddWithValue("@fecInicio", fechaInicio.Date)
                    cmdRad.Parameters.AddWithValue("@fecFin", fechaFin.Date)
                    Dim existeRad As Integer = CInt(cmdRad.ExecuteScalar())

                    If existeRad > 0 Then
                        System.Diagnostics.Debug.WriteLine($"   ⏭️ REGISTRO DUPLICADO EXACTO: {noRadicacion} (ya existe en RADICACIONES con mismas fechas)")

                        ' Insertar en RADICACIONES_RESULTADO_CARGA con estado DUPLICADA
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
                            cmdInsert.Parameters.AddWithValue("@nit", "800139545")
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

                ' ========== 2. SI NO ES DUPLICADO, INSERTAR NORMALMENTE ==========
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
                    cmd.Parameters.AddWithValue("@nit", "800139545")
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
                    cmd.Parameters.AddWithValue("@estadoCarga", "PENDIENTE") ' Temporal
                    cmd.Parameters.AddWithValue("@fechaCarga", fechaCarga)
                    cmd.Parameters.AddWithValue("@usuario", usuarioCarga)

                    cmd.ExecuteNonQuery()
                    System.Diagnostics.Debug.WriteLine($"   ✅ INSERTADO BD: {noRadicacion}")
                End Using

                ' ========== 3. OBTENER ID Y ACTUALIZAR ESTADO ==========
                Dim idRegistro As Integer = 0
                Dim sqlId As String = "SELECT TOP 1 ID FROM RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION = @noRad AND NUMERO_IDENTIFICACION = @cedula ORDER BY ID DESC"
                Using cmdId As New SqlClient.SqlCommand(sqlId, conn)
                    cmdId.Parameters.AddWithValue("@noRad", noRadicacion)
                    cmdId.Parameters.AddWithValue("@cedula", cedula)
                    Dim result = cmdId.ExecuteScalar()
                    If result IsNot Nothing Then
                        idRegistro = CInt(result)
                    End If
                End Using

                If idRegistro = 0 Then
                    System.Diagnostics.Debug.WriteLine($"   ⚠️ No se pudo obtener ID para {noRadicacion}")
                    Return
                End If

                ' ========== 4. VALIDAR CONDICIONES Y ACTUALIZAR ESTADO ==========
                Dim estadoCarga As String = "OK"
                Dim mensajes As New List(Of String)

                ' Validación 1: ¿Existe el empleado?
                Dim sqlEmp As String = "SELECT COUNT(1) FROM EMPLEADO WHERE NUMERO_IDENTIFICACION = @cedula AND NIT_EMPRESA = @nit"
                Using cmdEmp As New SqlClient.SqlCommand(sqlEmp, conn)
                    cmdEmp.Parameters.AddWithValue("@cedula", cedula)
                    cmdEmp.Parameters.AddWithValue("@nit", "800139545")
                    Dim existeEmp As Integer = CInt(cmdEmp.ExecuteScalar())
                    If existeEmp = 0 Then
                        estadoCarga = "EMPLEADO NO EXISTE"
                        mensajes.Add("Empleado no existe en el sistema")
                    End If
                End Using

                ' Validación 2: ¿El diagnóstico es 9999?
                If estadoCarga = "OK" AndAlso diagnostico = "9999" Then
                    estadoCarga = "DIAGNOSTICO NO EXISTE"
                    mensajes.Add("Diagnóstico no encontrado en el PDF")
                End If

                ' Validación 3: ¿Los días coinciden con las fechas?
                If estadoCarga = "OK" Then
                    Dim diasValidos As Integer = (fechaFin - fechaInicio).Days + 1
                    If diasValidos <> diasCalculados Then
                        estadoCarga = "DIAS INCORRECTOS"
                        mensajes.Add($"Días calculados: {diasValidos}, Días recibidos: {diasCalculados}")
                    End If
                End If

                ' ========== ACTUALIZAR ESTADO ==========
                Dim sqlUpdate As String = "UPDATE RADICACIONES_RESULTADO_CARGA SET ESTADO_CARGA = @estado WHERE ID = @id"
                Using cmdUpd As New SqlClient.SqlCommand(sqlUpdate, conn)
                    cmdUpd.Parameters.AddWithValue("@estado", estadoCarga)
                    cmdUpd.Parameters.AddWithValue("@id", idRegistro)
                    cmdUpd.ExecuteNonQuery()
                End Using

                System.Diagnostics.Debug.WriteLine($"   ✅ ESTADO ACTUALIZADO: {estadoCarga} para {noRadicacion}")
                If mensajes.Count > 0 Then
                    System.Diagnostics.Debug.WriteLine($"      Motivos: {String.Join(", ", mensajes)}")
                End If

            End Using

            ' ========== RECARGAR EL GRID ==========
            Dim nit As String = "800139545"
            Dim fechaDesde As Date = fechaSeleccionada.Date
            Dim fechaHasta As Date = fechaSeleccionada.Date

            If Not String.IsNullOrEmpty(txtFecDesde.Text) AndAlso Not String.IsNullOrEmpty(txtFecHasta.Text) Then
                If Date.TryParse(txtFecDesde.Text, fechaDesde) AndAlso Date.TryParse(txtFecHasta.Text, fechaHasta) Then
                    CargarGridFormularios(fechaDesde, fechaHasta, nit)
                    btnCargar.Visible = True
                    btnAzure.Visible = True
                    btnDescargarPdfs.Visible = True
                    imgbttActualizar_Click.Visible = True
                    btnEliminar.Visible = True
                End If
            End If

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"   ❌ Error en BD: {ex.Message}")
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
    ''' <summary>
    ''' Sanitiza el nombre del archivo eliminando caracteres no permitidos en Azure
    ''' </summary>
    Private Function SanitizarNombreArchivo(nombreOriginal As String) As String
        ' Eliminar caracteres no permitidos en rutas de Azure
        Dim caracteresInvalidos As Char() = {
        "/", "\", ":", "*", "?", """", "<", ">", "|",
        "á", "é", "í", "ó", "ú", "ñ", "Á", "É", "Í", "Ó", "Ú", "Ñ"
    }

        Dim nombreSanitizado As String = nombreOriginal

        For Each c In caracteresInvalidos
            nombreSanitizado = nombreSanitizado.Replace(c, "_")
        Next

        ' Reemplazar espacios múltiples por uno solo
        While nombreSanitizado.Contains("  ")
            nombreSanitizado = nombreSanitizado.Replace("  ", " ")
        End While

        ' Limitar longitud (Azure tiene límite de 255 caracteres)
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

            ' Crear estructura de carpetas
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

            ' Renombrar si ya existe
            If fileClient.Exists().Value Then
                Dim base$ = Path.GetFileNameWithoutExtension(nombreArchivo)
                Dim ext$ = Path.GetExtension(nombreArchivo)
                Dim n As Integer = 1
                Do
                    fileClient = dirClient.GetFileClient($"{base}_{n}{ext}")
                    n += 1
                Loop While fileClient.Exists().Value
            End If

            ' Subir en bloques de 4MB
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

            System.Diagnostics.Debug.WriteLine($"☁ Azure OK: {azurePath}/{nombreArchivo}")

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
            opciones.AddArgument("--no-sandbox")
            opciones.AddArgument("--disable-blink-features=AutomationControlled")
            opciones.AddExcludedArgument("enable-automation")

            Dim rutaChromeDriver As String = Server.MapPath("~/WebDrivers/")
            Dim servicio As ChromeDriverService =
            ChromeDriverService.CreateDefaultService(rutaChromeDriver)
            servicio.HideCommandPromptWindow = True
            _driver = New ChromeDriver(servicio, opciones)

            ' Navegar a la primera URL para iniciar sesión
            _driver.Navigate().GoToUrl(SHAREPOINT_URLS(0))

            ' Esperar login manual
            Dim loginOk As Boolean = EsperarLoginManualMejorado(TIMEOUT_LOGIN_SEGUNDOS)
            If Not loginOk Then Return False

            ' Capturar cookies
            _cookieHeader = String.Join("; ",
            _driver.Manage().Cookies.AllCookies.Select(
                Function(c) c.Name & "=" & c.Value))

            ' Construir HttpClient
            Dim handler As New Net.Http.HttpClientHandler()
            handler.UseCookies = False
            handler.AllowAutoRedirect = True

            _httpClient = New Net.Http.HttpClient(handler)
            _httpClient.Timeout = TimeSpan.FromSeconds(30)
            _httpClient.DefaultRequestHeaders.Add("Cookie", _cookieHeader)
            _httpClient.DefaultRequestHeaders.Add("Accept", "application/json;odata=verbose")
            _httpClient.DefaultRequestHeaders.Add("User-Agent",
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")

            Return True
        Catch ex As Exception
            _errores.Add("Error en login: " & ex.Message)
            Return False
        End Try
    End Function


    ''' <summary>
    ''' Interpreta las expresiones de fecha de SharePoint en español e inglés.
    ''' Soporta: "Hace N minutos/horas/días", "Ayer", "hace N días", fechas absolutas, etc.
    ''' </summary>
    Private Function InterpretarFechaSharePoint(textoFecha As String) As Date
        If String.IsNullOrWhiteSpace(textoFecha) Then Return Date.MinValue

        Dim texto As String = textoFecha.Trim().ToLower()
        Dim ahora As Date = DateTime.Now

        Try
            ' ── Expresiones relativas en ESPAÑOL ─────────────────────────────

            Dim mMinutos = System.Text.RegularExpressions.Regex.Match(
            texto, "hace\s+(\d+)\s+minuto")
            If mMinutos.Success Then
                Return ahora.AddMinutes(-CInt(mMinutos.Groups(1).Value))
            End If
            Dim mHoras = System.Text.RegularExpressions.Regex.Match(
            texto, "hace\s+(\d+)\s+hora")
            If mHoras.Success Then
                Return ahora.AddHours(-CInt(mHoras.Groups(1).Value))
            End If
            Dim mDias = System.Text.RegularExpressions.Regex.Match(
            texto, "hace\s+(\d+)\s+d[ií]a")
            If mDias.Success Then
                Return ahora.AddDays(-CInt(mDias.Groups(1).Value)).Date
            End If

            Dim mSemanas = System.Text.RegularExpressions.Regex.Match(
            texto, "hace\s+(\d+)\s+semana")
            If mSemanas.Success Then
                Return ahora.AddDays(-CInt(mSemanas.Groups(1).Value) * 7).Date
            End If

            Dim mMeses = System.Text.RegularExpressions.Regex.Match(
            texto, "hace\s+(\d+)\s+mes")
            If mMeses.Success Then
                Return ahora.AddMonths(-CInt(mMeses.Groups(1).Value)).Date
            End If
            If texto = "ayer" Then Return ahora.AddDays(-1).Date

            If texto = "hoy" Then Return ahora.Date
            Dim mMinEn = System.Text.RegularExpressions.Regex.Match(
            texto, "(\d+)\s+minute")
            If mMinEn.Success Then
                Return ahora.AddMinutes(-CInt(mMinEn.Groups(1).Value))
            End If

            Dim mHrEn = System.Text.RegularExpressions.Regex.Match(
            texto, "(\d+)\s+hour")
            If mHrEn.Success Then
                Return ahora.AddHours(-CInt(mHrEn.Groups(1).Value))
            End If

            Dim mDiEn = System.Text.RegularExpressions.Regex.Match(
            texto, "(\d+)\s+day")
            If mDiEn.Success Then
                Return ahora.AddDays(-CInt(mDiEn.Groups(1).Value)).Date
            End If

            If texto = "yesterday" Then Return ahora.AddDays(-1).Date

            If texto.Contains("just now") OrElse
           texto.Contains("ahora mismo") OrElse
           texto.Contains("hace un momento") Then
                Return ahora
            End If

            ' ── Fecha absoluta con mes en ESPAÑOL ────────────────────────────
            Dim textoTrad As String = textoFecha.Trim()
            textoTrad = textoTrad.Replace("enero", "January").
                              Replace("febrero", "February").
                              Replace("marzo", "March").
                              Replace("abril", "April").
                              Replace("mayo", "May").
                              Replace("junio", "June").
                              Replace("julio", "July").
                              Replace("agosto", "August").
                              Replace("septiembre", "September").
                              Replace("octubre", "October").
                              Replace("noviembre", "November").
                              Replace("diciembre", "December")

            Dim resultado As Date
            If DateTime.TryParse(textoTrad,
                             System.Globalization.CultureInfo.InvariantCulture,
                             System.Globalization.DateTimeStyles.None,
                             resultado) Then
                Return resultado.Date
            End If

            ' Intento final con cultura del sistema
            If DateTime.TryParse(textoTrad, resultado) Then
                Return resultado.Date
            End If

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine(
            $"InterpretarFechaSharePoint error para '{textoFecha}': {ex.Message}")
        End Try

        Return Date.MinValue
    End Function
    Private Sub RecorrerCarpetasRecursivamente(driver As ChromeDriver, rutaActual As String, fechaDesde As Date, fechaHasta As Date, nivel As Integer)
        Try
            Dim indentacion As String = New String(" "c, nivel * 2)
            System.Diagnostics.Debug.WriteLine($"{indentacion}Explorando: {rutaActual}")

            Thread.Sleep(3000)

            ' Script JS compacto y optimizado
            Dim scriptObtenerElementos As String = "
        var filas = document.querySelectorAll('[role=""row""], [class*=""ms-DetailsRow""]');
        var elementos = [];
        var skipNames = {'Nombre':1,'Name':1,'':1};
        
        for(var i = 0; i < filas.length; i++) {
            var fila = filas[i];
            var nombreSpan = fila.querySelector('[data-automationid=""Name""], [class*=""fileName""], [class*=""title""]');
            var nombre = nombreSpan ? (nombreSpan.innerText || nombreSpan.textContent || '').trim()
                                    : (fila.innerText || fila.textContent || '').split('\n')[0].trim();
            
            if(skipNames[nombre]) continue;
            
            var esPdf = nombre.toLowerCase().indexOf('.pdf') > -1;
            var esCarpeta = !esPdf && (
                fila.querySelector('[data-icon-name=""Folder""]') !== null ||
                (function(a){ return a && (a.toLowerCase().indexOf('carpeta') > -1 || a.toLowerCase().indexOf('folder') > -1); })(fila.getAttribute('aria-label')) ||
                true
            );
            
            var fechaSpan = fila.querySelector('[class*=""date""], [data-automationid=""DateColumn""]');
            var fecha = fechaSpan ? (fechaSpan.innerText || fechaSpan.textContent || '') : '';
            
            elementos.push({ nombre: nombre, esCarpeta: esCarpeta, esPdf: esPdf, fecha: fecha });
        }
        return JSON.stringify(elementos);
    "

            Dim executor As IJavaScriptExecutor = CType(driver, IJavaScriptExecutor)
            Dim resultadoJson As String = CStr(executor.ExecuteScript(scriptObtenerElementos))

            System.Diagnostics.Debug.WriteLine($"{indentacion}Resultado JSON: {resultadoJson}")

            ' Parsear JSON con capacidad pre-reservada
            Dim elementosList As New List(Of Dictionary(Of String, Object))
            Try
                Dim jsonArray As JArray = JArray.Parse(resultadoJson)
                elementosList.Capacity = jsonArray.Count
                For Each item As JObject In jsonArray
                    elementosList.Add(New Dictionary(Of String, Object) From {
                {"nombre", item("nombre").ToString()},
                {"esCarpeta", CBool(item("esCarpeta"))},
                {"fecha", If(item("fecha")?.ToString(), "")}
            })
                Next
            Catch ex As Exception
                System.Diagnostics.Debug.WriteLine($"{indentacion}Error parseando JSON: {ex.Message}")
                System.Diagnostics.Debug.WriteLine($"JSON recibido: {resultadoJson}")
            End Try

            System.Diagnostics.Debug.WriteLine($"{indentacion}Total elementos encontrados: {elementosList.Count}")

            ' Tabla de reemplazo de meses
            Static meses As Dictionary(Of String, String) = New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
        {"enero", "January"}, {"febrero", "February"}, {"marzo", "March"},
        {"abril", "April"}, {"mayo", "May"}, {"junio", "June"},
        {"julio", "July"}, {"agosto", "August"}, {"septiembre", "September"},
        {"octubre", "October"}, {"noviembre", "November"}, {"diciembre", "December"}
    }

            ' Procesar cada elemento
            For Each elemInfo In elementosList
                Dim nombreElemento As String = elemInfo("nombre").ToString()
                Dim esCarpeta As Boolean = CBool(elemInfo("esCarpeta"))
                Dim fechaTexto As String = elemInfo("fecha").ToString()

                System.Diagnostics.Debug.WriteLine($"{indentacion}  Elemento: '{nombreElemento}' - EsCarpeta: {esCarpeta} - Fecha: {fechaTexto}")

                Dim esPdf As Boolean = nombreElemento.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)

                If esPdf Then
                    System.Diagnostics.Debug.WriteLine($"{indentacion}  📄 PDF encontrado: {nombreElemento}")

                    Dim fechaMod As Date = Date.Now
                    Try
                        If Not String.IsNullOrEmpty(fechaTexto) Then
                            For Each kvp In meses
                                If fechaTexto.IndexOf(kvp.Key, StringComparison.OrdinalIgnoreCase) >= 0 Then
                                    fechaTexto = fechaTexto.Replace(kvp.Key, kvp.Value)
                                    Exit For
                                End If
                            Next
                            If DateTime.TryParse(fechaTexto, fechaMod) Then
                                System.Diagnostics.Debug.WriteLine($"{indentacion}    Fecha parseada: {fechaMod:dd/MM/yyyy}")
                            End If
                        End If
                    Catch ex As Exception
                        System.Diagnostics.Debug.WriteLine($"{indentacion}    Error parseando fecha: {ex.Message}")
                    End Try

                    If fechaMod.Date >= fechaDesde.Date AndAlso fechaMod.Date <= fechaHasta.Date Then
                        Try
                            Dim elementoWeb = driver.FindElement(By.XPath($"//span[contains(text(), '{nombreElemento}')]"))
                            If elementoWeb IsNot Nothing Then
                                DescargarYSubirAzureDirecto(elementoWeb, nombreElemento, rutaActual)
                                _archivosDescargados.Add($"{nombreElemento} | {fechaMod:dd/MM/yyyy} | Carpeta: {rutaActual}")
                            End If
                        Catch ex As Exception
                            System.Diagnostics.Debug.WriteLine($"{indentacion}    Error encontrando elemento PDF: {ex.Message}")
                        End Try
                    Else
                        System.Diagnostics.Debug.WriteLine($"{indentacion}    ⏭️ Fuera de rango: {fechaMod:dd/MM/yyyy}")
                    End If

                ElseIf esCarpeta Then
                    System.Diagnostics.Debug.WriteLine($"{indentacion}  📁 Carpeta encontrada: {nombreElemento}")
                    Try
                        Dim elementoCarpeta = driver.FindElement(By.XPath($"//span[contains(text(), '{nombreElemento}')]"))
                        If elementoCarpeta IsNot Nothing Then
                            elementoCarpeta.Click()
                            System.Diagnostics.Debug.WriteLine($"{indentacion}    Haciendo clic en: {nombreElemento}")
                            Thread.Sleep(3000)

                            Try
                                Dim wait As New WebDriverWait(driver, TimeSpan.FromSeconds(15))
                                wait.Until(Function(d) d.FindElements(By.CssSelector("[role='row']")).Count > 0)
                            Catch
                                Thread.Sleep(2000)
                            End Try

                            Dim nuevaRuta As String = rutaActual.TrimEnd("/"c) & "/" & nombreElemento.Replace(" ", "%20")
                            RecorrerCarpetasRecursivamente(driver, nuevaRuta, fechaDesde, fechaHasta, nivel + 1)

                            driver.Navigate().Back()
                            System.Diagnostics.Debug.WriteLine($"{indentacion}    Regresando a carpeta anterior")
                            Thread.Sleep(2000)
                        End If
                    Catch ex As Exception
                        System.Diagnostics.Debug.WriteLine($"{indentacion}    ❌ Error entrando a carpeta '{nombreElemento}': {ex.Message}")
                    End Try
                End If
            Next

            If elementosList.Count = 0 Then
                System.Diagnostics.Debug.WriteLine($"{indentacion}⚠️ No se encontraron elementos en esta carpeta")
                System.Diagnostics.Debug.WriteLine($"{indentacion}   URL actual: {driver.Url}")
                System.Diagnostics.Debug.WriteLine($"{indentacion}   Título: {driver.Title}")
            End If

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error en RecorrerCarpetasRecursivamente: {ex.Message}")
            _errores.Add($"Error en carpeta {rutaActual}: {ex.Message}")
        End Try
    End Sub
    Private Sub BuscarElementosConJavaScript(driver As ChromeDriver, fechaDesde As Date, fechaHasta As Date, rutaActual As String, nivel As Integer)
        Try
            Dim script As String = "
        var elementos = document.querySelectorAll('[data-automationid], [role='presentation'], .ms-DetailsRow');
        var resultados = [];
        for(var i = 0; i < elementos.length; i++) {
            var elem = elementos[i];
            var texto = elem.innerText || elem.textContent || '';
            var esCarpeta = elem.getAttribute('aria-label') && elem.getAttribute('aria-label').toLowerCase().indexOf('carpeta') > -1;
            resultados.push({
                texto: texto.substring(0, 200),
                esCarpeta: esCarpeta,
                tienePDF: texto.toLowerCase().indexOf('.pdf') > -1
            });
        }
        return JSON.stringify(resultados);
        "

            Dim executor As IJavaScriptExecutor = CType(driver, IJavaScriptExecutor)
            Dim resultado As String = CStr(executor.ExecuteScript(script))

            System.Diagnostics.Debug.WriteLine($"Resultado JavaScript: {resultado.Substring(0, Math.Min(500, resultado.Length))}")

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error en BuscarElementosConJavaScript: {ex.Message}")
        End Try
    End Sub

    Private Sub DescargarYSubirAzureDirecto(elemento As IWebElement, nombreArchivo As String, rutaCarpeta As String)
        Try
            System.Diagnostics.Debug.WriteLine($"Procesando: {nombreArchivo}")

            Dim executor As IJavaScriptExecutor = CType(_driver, IJavaScriptExecutor)

            ' ── Paso 1: Obtener la URL de descarga directa desde SharePoint ──
            executor.ExecuteScript("arguments[0].scrollIntoView({block: 'center'});", elemento)
            Thread.Sleep(500)
            executor.ExecuteScript("arguments[0].click();", elemento)
            Thread.Sleep(1500)

            ' Extraer la URL directa del archivo seleccionado via JavaScript
            Dim scriptObtenerUrl As String = "
        var callback = arguments[arguments.length - 1];
        try {
            // Buscar en los elementos seleccionados la URL de descarga
            var seleccionados = document.querySelectorAll('[aria-selected=""true""]');
            for (var i = 0; i < seleccionados.length; i++) {
                var links = seleccionados[i].querySelectorAll('a[href]');
                for (var j = 0; j < links.length; j++) {
                    var href = links[j].href;
                    if (href && href.indexOf('.pdf') > -1) {
                        callback(href);
                        return;
                    }
                }
            }
            // Buscar en toda la página un link con el nombre del archivo
            var todosLinks = document.querySelectorAll('a[href]');
            for (var k = 0; k < todosLinks.length; k++) {
                var h = todosLinks[k].href;
                if (h && h.toLowerCase().indexOf('" & nombreArchivo.ToLower().Replace("'", "\'") & "') > -1) {
                    callback(h);
                    return;
                }
            }
            callback('NO_URL');
        } catch(e) {
            callback('ERROR:' + e.message);
        }
    "

            _driver.Manage().Timeouts().AsynchronousJavaScript = TimeSpan.FromSeconds(15)
            Dim urlDescarga As String = CStr(executor.ExecuteAsyncScript(scriptObtenerUrl))
            System.Diagnostics.Debug.WriteLine($"URL obtenida: {urlDescarga}")

            If String.IsNullOrEmpty(urlDescarga) OrElse
       urlDescarga = "NO_URL" OrElse
       urlDescarga.StartsWith("ERROR") Then
                ' ── Fallback: construir URL manualmente desde la ruta de SharePoint ──
                Dim rutaEncoded As String = Uri.EscapeDataString(
            rutaCarpeta.Replace("%20", " ") & "/" & nombreArchivo)
                urlDescarga = "https://lasacol-my.sharepoint.com/personal/" &
                      "julieth_araque_talma_com_co/_layouts/15/download.aspx?SourceUrl=" &
                      rutaEncoded
                System.Diagnostics.Debug.WriteLine($"URL por fallback: {urlDescarga}")
            End If

            ' ── Paso 2: Descargar el PDF en memoria usando las cookies de sesión ──
            Dim pdfBytes As Byte() = Nothing

            ' Método 1: Fetch desde JavaScript (usa la sesión activa del navegador)
            Dim scriptDescargar As String = "
        var callback = arguments[arguments.length - 1];
        fetch('" & urlDescarga.Replace("'", "\'") & "', {
            credentials: 'include',
            headers: {
                'Accept': 'application/pdf,application/octet-stream,*/*'
            }
        })
        .then(function(response) {
            if (!response.ok) throw new Error('HTTP ' + response.status);
            return response.arrayBuffer();
        })
        .then(function(buffer) {
            var bytes = new Uint8Array(buffer);
            var binary = '';
            for (var i = 0; i < bytes.byteLength; i++) {
                binary += String.fromCharCode(bytes[i]);
            }
            callback(btoa(binary));
        })
        .catch(function(e) {
            callback('ERROR:' + e.message);
        });
    "

            _driver.Manage().Timeouts().AsynchronousJavaScript = TimeSpan.FromSeconds(60)
            Dim base64Result As String = CStr(executor.ExecuteAsyncScript(scriptDescargar))

            If Not String.IsNullOrEmpty(base64Result) AndAlso
       Not base64Result.StartsWith("ERROR") Then
                pdfBytes = Convert.FromBase64String(base64Result)
                System.Diagnostics.Debug.WriteLine($"✅ PDF descargado en memoria: {pdfBytes.Length} bytes")
            Else
                ' Método 2: WebClient con cookies del navegador
                System.Diagnostics.Debug.WriteLine($"Fetch falló ({base64Result}), intentando WebClient...")
                Try
                    Using wc As New WebClient()
                        Dim cookieStr As String = String.Join("; ",
                    _driver.Manage().Cookies.AllCookies.Select(
                        Function(c) c.Name & "=" & c.Value))
                        wc.Headers.Add(HttpRequestHeader.Cookie, cookieStr)
                        wc.Headers.Add(HttpRequestHeader.UserAgent,
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")
                        wc.Headers.Add(HttpRequestHeader.Accept,
                    "application/pdf,application/octet-stream")
                        pdfBytes = wc.DownloadData(urlDescarga)
                        System.Diagnostics.Debug.WriteLine($"✅ PDF descargado vía WebClient: {pdfBytes.Length} bytes")
                    End Using
                Catch ex As Exception
                    _errores.Add($"Error descargando {nombreArchivo}: {ex.Message}")
                    Return
                End Try
            End If

            If pdfBytes Is Nothing OrElse pdfBytes.Length = 0 Then
                _errores.Add($"PDF vacío o no descargado: {nombreArchivo}")
                Return
            End If

            ' ── Paso 3: Extraer el número de identificación del PDF ──
            Dim numeroIdentificacion As String = ExtraerNumeroIdentificacionDelPDF(pdfBytes, nombreArchivo)
            If String.IsNullOrEmpty(numeroIdentificacion) Then
                _errores.Add($"No se pudo extraer número de identificación del PDF: {nombreArchivo}")
                Return
            End If

            System.Diagnostics.Debug.WriteLine($"Número de identificación extraído: {numeroIdentificacion}")

            ' ── Paso 4: Crear estructura de carpetas en Azure con la fecha actual ──
            Dim fechaActual As Date = DateTime.Now.Date
            Dim fechaCarpeta As String = fechaActual.ToString("yyyyMMdd")

            ' Construir la ruta en Azure: PROCESOS_RADICACION/800139545/{fechaCarpeta}/{numeroIdentificacion}/
            Dim azurePath As String = $"PROCESOS_RADICACION/800139545/{fechaCarpeta}/{numeroIdentificacion}"

            System.Diagnostics.Debug.WriteLine($"Ruta Azure destino: {azurePath}/{nombreArchivo}")

            ' ── Paso 5: Subir a Azure File Share ──
            Try
                Dim share As New ShareClient(connectionStringAzure, shareName)

                ' Crear estructura de carpetas si no existe
                Dim partes As String() = azurePath.Split("/"c)
                Dim rutaAcumulada As String = ""
                For Each parte In partes
                    If String.IsNullOrEmpty(parte) Then Continue For
                    rutaAcumulada = If(String.IsNullOrEmpty(rutaAcumulada), parte, rutaAcumulada & "/" & parte)
                    Dim dirCheck = share.GetDirectoryClient(rutaAcumulada)
                    If Not dirCheck.Exists().Value Then
                        dirCheck.Create()
                        System.Diagnostics.Debug.WriteLine($"📁 Carpeta creada en Azure: {rutaAcumulada}")
                    End If
                Next

                Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(azurePath)
                Dim fileClient = dirClient.GetFileClient(nombreArchivo)

                ' Si ya existe, agregar sufijo o eliminar según necesidad
                If fileClient.Exists().Value Then
                    Dim nombreSinExt As String = Path.GetFileNameWithoutExtension(nombreArchivo)
                    Dim extension As String = Path.GetExtension(nombreArchivo)
                    Dim contador As Integer = 1
                    Dim nuevoNombre As String
                    Do
                        nuevoNombre = $"{nombreSinExt}_{contador}{extension}"
                        fileClient = dirClient.GetFileClient(nuevoNombre)
                        contador += 1
                    Loop While fileClient.Exists().Value
                    System.Diagnostics.Debug.WriteLine($"Archivo ya existe, usando: {nuevoNombre}")
                End If

                Using ms As New MemoryStream(pdfBytes)
                    fileClient.Create(ms.Length)
                    ms.Position = 0

                    Dim blockSize As Integer = 4 * 1024 * 1024 ' 4MB por bloque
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

                System.Diagnostics.Debug.WriteLine($"✅ SUBIDO A AZURE: {azurePath}/{nombreArchivo}")
                _archivosDescargados.Add($"{nombreArchivo} → Azure: {azurePath} (Cédula: {numeroIdentificacion})")

            Catch ex As Exception
                _errores.Add($"Error subiendo a Azure '{nombreArchivo}': {ex.Message}")
                RegistrarLog(ex.Message, "ERROR", Session("usuario"), "SubirAzure", nombreArchivo)
            End Try

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error general: {ex.Message}")
            _errores.Add($"Error procesando '{nombreArchivo}': {ex.Message}")
            RegistrarLog(ex.Message, "ERROR", Session("usuario"), "DescargarYSubirAzure", nombreArchivo)
        End Try
    End Sub

    ''' <summary>
    ''' Extrae el número de identificación del contenido del PDF.
    ''' Busca patrones como: CC 12345678, C.C. 12345678, Cédula 12345678, etc.
    ''' </summary>

    Private Function ExtraerNumeroIdentificacionDelPDF(pdfBytes As Byte(), Optional nombreArchivo As String = "") As String
        Try
            ' ══════════════════════════════════════════════════════
            ' NIVEL 1: Extraer del nombre del archivo (más rápido)
            ' ══════════════════════════════════════════════════════
            If Not String.IsNullOrEmpty(nombreArchivo) Then
                Dim numeroDesdeNombre As String = ExtraerNumeroDesdeNombreArchivo(nombreArchivo)
                If Not String.IsNullOrEmpty(numeroDesdeNombre) Then
                    System.Diagnostics.Debug.WriteLine($"✅ [NIVEL 1] Número extraído del nombre: {numeroDesdeNombre}")
                    Return numeroDesdeNombre
                End If
            End If

            ' ══════════════════════════════════════════════════════
            ' NIVEL 2: Extraer texto directamente del PDF (PDF con texto)
            ' ══════════════════════════════════════════════════════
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
                    System.Diagnostics.Debug.WriteLine($"✅ [NIVEL 2] Número encontrado en texto: {numeroDesdeTexto}")
                    Return numeroDesdeTexto
                End If

                ' Buscar número genérico 8-12 dígitos en el texto
                Dim numeroGenerico As String = BuscarNumeroGenerico(texto)
                If Not String.IsNullOrEmpty(numeroGenerico) Then
                    System.Diagnostics.Debug.WriteLine($"✅ [NIVEL 2] Número genérico encontrado: {numeroGenerico}")
                    Return numeroGenerico
                End If
            End If

            ' ══════════════════════════════════════════════════════
            ' NIVEL 3: OCR sobre imágenes incrustadas en el PDF
            ' ══════════════════════════════════════════════════════
            If TesseractDisponible() Then
                System.Diagnostics.Debug.WriteLine("[NIVEL 3] Intentando OCR sobre imágenes del PDF...")
                Dim textoOCR As String = ExtraerTextoConOCRTotal(pdfBytes)

                If Not String.IsNullOrWhiteSpace(textoOCR) Then
                    System.Diagnostics.Debug.WriteLine($"[NIVEL 3] Texto OCR (500 chars): {textoOCR.Substring(0, Math.Min(500, textoOCR.Length))}")

                    Dim numeroDesdeOCR As String = BuscarNumeroIdentificacionEnTexto(textoOCR)
                    If Not String.IsNullOrEmpty(numeroDesdeOCR) Then
                        System.Diagnostics.Debug.WriteLine($"✅ [NIVEL 3] Número encontrado con OCR: {numeroDesdeOCR}")
                        Return numeroDesdeOCR
                    End If

                    Dim numeroGenericoOCR As String = BuscarNumeroGenerico(textoOCR)
                    If Not String.IsNullOrEmpty(numeroGenericoOCR) Then
                        System.Diagnostics.Debug.WriteLine($"✅ [NIVEL 3] Número genérico OCR: {numeroGenericoOCR}")
                        Return numeroGenericoOCR
                    End If
                End If
            Else
                System.Diagnostics.Debug.WriteLine("[NIVEL 3] Tesseract no disponible, saltando OCR.")
            End If

            ' ══════════════════════════════════════════════════════
            ' NIVEL 4: Buscar cualquier número de 8-12 dígitos en 
            '          el nombre del archivo como último recurso
            ' ══════════════════════════════════════════════════════
            If Not String.IsNullOrEmpty(nombreArchivo) Then
                Dim patronFallback As New System.Text.RegularExpressions.Regex("\b(\d{8,12})\b")
                Dim matchFallback = patronFallback.Match(Path.GetFileNameWithoutExtension(nombreArchivo))
                If matchFallback.Success Then
                    System.Diagnostics.Debug.WriteLine($"✅ [NIVEL 4] Número fallback del nombre: {matchFallback.Groups(1).Value}")
                    Return matchFallback.Groups(1).Value
                End If
            End If

            System.Diagnostics.Debug.WriteLine("❌ No se encontró número de identificación por ningún método.")
            Return String.Empty

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error general extrayendo número: {ex.Message}")
            RegistrarLog($"Error extrayendo número de identificación: {ex.Message}", "ERROR",
                     Session("usuario"), "ExtraerNumeroPDF", nombreArchivo)
            Return String.Empty
        End Try
    End Function


    ''' <summary>
    ''' Extrae texto de una página PDF usando OCR
    ''' </summary>
    Private Function ExtraerTextoConOCR(page As UglyToad.PdfPig.Content.Page) As String
        Try
            Dim imagenes = page.GetImages()
            Dim textoTotal As New System.Text.StringBuilder()

            For Each imgData In imagenes
                Try
                    Dim rawBytes As Byte() = imgData.RawBytes.ToArray()

                    If rawBytes Is Nothing OrElse rawBytes.Length < 100 Then
                        Continue For
                    End If

                    Dim bmp As Bitmap = Nothing

                    ' Intentar cargar la imagen
                    Try
                        Using ms As New MemoryStream(rawBytes)
                            bmp = New Bitmap(ms)
                        End Using
                    Catch
                        ' Si falla, continuar con la siguiente imagen
                        Continue For
                    End Try

                    If bmp IsNot Nothing AndAlso bmp.Width > 0 AndAlso bmp.Height > 0 Then
                        Dim texto As String = ProcesarImagenConOCR(bmp)
                        If Not String.IsNullOrWhiteSpace(texto) Then
                            textoTotal.AppendLine(texto)
                        End If
                        bmp.Dispose()
                    End If
                Catch
                    Continue For
                End Try
            Next

            Return textoTotal.ToString()
        Catch ex As Exception
            Return String.Empty
        End Try
    End Function

    ''' <summary>
    ''' Extrae fecha genérica del texto (último recurso)
    ''' </summary>
    Private Function ExtraerFechaGenerica(texto As String) As Date
        Try
            ' Buscar cualquier patrón de fecha en el texto
            Dim formatos As String() = {
            "\b(\d{1,2})[/-](\d{1,2})[/-](\d{4})\b",           ' dd/mm/yyyy
            "\b(\d{4})[/-](\d{1,2})[/-](\d{1,2})\b",           ' yyyy/mm/dd
            "\b(\d{1,2})\s+de\s+([A-Za-záéíóúñ]+)\s+de\s+(\d{4})\b"  ' dd de MES de yyyy
        }

            For Each formato In formatos
                Dim match = System.Text.RegularExpressions.Regex.Match(texto, formato, System.Text.RegularExpressions.RegexOptions.IgnoreCase)
                If match.Success Then
                    Dim dia, mes, anio As Integer

                    If match.Groups.Count = 4 Then
                        ' Determinar qué grupo corresponde a qué
                        If formato.Contains("de") Then
                            ' Formato texto: "dd de MES de yyyy"
                            Integer.TryParse(match.Groups(1).Value, dia)
                            mes = ConvertirMesTextoANumero(match.Groups(2).Value)
                            Integer.TryParse(match.Groups(3).Value, anio)
                        ElseIf match.Groups(1).Value.Length = 4 Then
                            ' Formato yyyy/mm/dd
                            Integer.TryParse(match.Groups(1).Value, anio)
                            Integer.TryParse(match.Groups(2).Value, mes)
                            Integer.TryParse(match.Groups(3).Value, dia)
                        Else
                            ' Formato dd/mm/yyyy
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

    Private Function ExtraerNumeroDesdeNombreArchivo(nombreArchivo As String) As String
        Try
            Dim nombre As String = Path.GetFileNameWithoutExtension(nombreArchivo).Trim()

            ' Patrón 1: Empieza con número de 8-12 dígitos seguido de separador
            Dim m = System.Text.RegularExpressions.Regex.Match(nombre, "^(\d{8,12})[-_ ]")
            If m.Success Then Return m.Groups(1).Value

            ' Patrón 2: CC / C.C. seguido del número
            m = System.Text.RegularExpressions.Regex.Match(nombre,
            "(?:CC|C\.C\.?)(\d{8,12})",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            If m.Success Then Return m.Groups(1).Value

            ' Patrón 3: Número precedido de separador (al final o en medio)
            m = System.Text.RegularExpressions.Regex.Match(nombre, "[-_ ](\d{8,12})(?:[-_ ]|$)")
            If m.Success Then Return m.Groups(1).Value

            ' Patrón 4: El nombre completo es solo el número
            m = System.Text.RegularExpressions.Regex.Match(nombre, "^(\d{8,12})$")
            If m.Success Then Return m.Groups(1).Value

            Return String.Empty
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error extrayendo número del nombre: {ex.Message}")
            Return String.Empty
        End Try
    End Function

    ' ──────────────────────────────────────────────────────────
    ' Busca número genérico de 8-10 dígitos en un texto
    ' ──────────────────────────────────────────────────────────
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
        Catch ex As Exception  ' ← CORREGIDO: Ahora tiene tipo de excepción
            Return String.Empty
        End Try
    End Function

    ' ──────────────────────────────────────────────────────────
    ' Descarta números que parecen fechas (yyyyMMdd, ddMMyyyy)
    ' ──────────────────────────────────────────────────────────
    Private Function EsFechaEvidente(numero As String) As Boolean
        Try
            If numero.Length = 8 Then
                ' Formato yyyyMMdd
                Dim d1 As Date
                If Date.TryParseExact(numero, "yyyyMMdd",
                System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None, d1) Then Return True
                ' Formato ddMMyyyy
                If Date.TryParseExact(numero, "ddMMyyyy",
                System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None, d1) Then Return True
            End If
            Return False
        Catch
            Return False
        End Try
    End Function

    ' ──────────────────────────────────────────────────────────
    ' Verifica si Tesseract está disponible
    ' ──────────────────────────────────────────────────────────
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



    ''' <summary>
    ''' Preprocesa la imagen para mejorar la precisión del OCR
    ''' </summary>
    Private Function PreprocesarImagenParaOCRMejorado(image As Image) As Bitmap
        Dim bmp As New Bitmap(image)

        ' Redimensionar si es muy pequeña (mejora OCR)
        If bmp.Width < 800 Then
            Dim newWidth As Integer = bmp.Width * 2
            Dim newHeight As Integer = bmp.Height * 2
            Dim resized As New Bitmap(bmp, New Size(newWidth, newHeight))
            bmp.Dispose()
            bmp = resized
        End If

        ' Convertir a escala de grises y mejorar contraste
        For y As Integer = 0 To bmp.Height - 1
            For x As Integer = 0 To bmp.Width - 1
                Dim pixel As Color = bmp.GetPixel(x, y)
                Dim gray As Integer = CInt(pixel.R * 0.299 + pixel.G * 0.587 + pixel.B * 0.114)

                ' Aumentar contraste
                Dim contrast As Double = 1.5
                Dim newGray As Integer = CInt(128 + contrast * (gray - 128))
                newGray = Math.Max(0, Math.Min(255, newGray))

                bmp.SetPixel(x, y, Color.FromArgb(newGray, newGray, newGray))
            Next
        Next

        ' Binarizar con umbral adaptativo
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
    ''' <summary>
    ''' Preprocesa la imagen para mejorar la precisión del OCR
    ''' </summary>
    Private Function PreprocesarImagenParaOCR(image As Image) As Bitmap
        Dim bmp As New Bitmap(image)

        ' Convertir a escala de grises
        For y As Integer = 0 To bmp.Height - 1
            For x As Integer = 0 To bmp.Width - 1
                Dim pixel As Color = bmp.GetPixel(x, y)
                Dim gray As Integer = CInt(pixel.R * 0.3 + pixel.G * 0.59 + pixel.B * 0.11)
                bmp.SetPixel(x, y, Color.FromArgb(gray, gray, gray))
            Next
        Next

        ' Aumentar contraste (opcional)
        ' Binarizar para mejor OCR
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

    ''' <summary>
    ''' Convierte Bitmap a arreglo de bytes
    ''' </summary>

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

        Try
            While (DateTime.Now - inicio) < esperaMaxima
                Try
                    Dim urlActual As String = _driver.Url.ToLower()
                    Dim tituloActual As String = _driver.Title.ToLower()
                    Dim pageSource As String = _driver.PageSource.ToLower()

                    ' *** CRITERIOS DE LOGIN EXITOSO ***
                    Dim loginExitoso As Boolean = False

                    ' 1. Verificar que estamos en la URL correcta de OneDrive con la carpeta de incapacidades
                    Dim estaEnCarpetaCorrecta As Boolean = urlActual.Contains("onedrive.aspx") AndAlso
                                                       (urlActual.Contains("soportes%20incapacidades%202026") OrElse
                                                        urlActual.Contains("SOPORTES%20INCAPACIDADES%202026"))

                    ' 2. Verificar que el título contiene la información correcta (no es página de login)
                    Dim tituloCorrecto As Boolean = tituloActual.Contains("onedrive") OrElse
                                                tituloActual.Contains("soportes") OrElse
                                                tituloActual.Contains("incapacidades")

                    ' 3. Verificar que NO estamos en página de login
                    Dim esPaginaLogin As Boolean = pageSource.Contains("iniciar sesión") OrElse
                                               pageSource.Contains("sign in") OrElse
                                               pageSource.Contains("password") OrElse
                                               pageSource.Contains("código de verificación") OrElse
                                               urlActual.Contains("login") OrElse
                                               urlActual.Contains("signin") OrElse
                                               urlActual.Contains("guestaccess")  ' <--- Importante: detectar página de invitado

                    ' 4. Verificar que la página tiene contenido (no está en blanco)
                    Dim tieneContenido As Boolean = pageSource.Length > 1000

                    ' 5. Verificar que hay elementos visibles en la página
                    Dim tieneElementos As Boolean = False
                    Try
                        tieneElementos = _driver.FindElements(By.CssSelector("[data-automationid]")).Count > 0
                    Catch
                    End Try

                    ' *** DETECCIÓN DE LOGIN EXITOSO ***
                    ' Si estamos en la carpeta correcta o tenemos contenido y no es página de login
                    If (estaEnCarpetaCorrecta OrElse (tituloCorrecto AndAlso tieneContenido AndAlso Not esPaginaLogin)) Then
                        System.Diagnostics.Debug.WriteLine("✅ LOGIN EXITOSO DETECTADO")
                        System.Diagnostics.Debug.WriteLine("   URL: " & _driver.Url)
                        System.Diagnostics.Debug.WriteLine("   Título: " & _driver.Title)
                        Return True
                    End If

                    ' Mostrar cambios de URL para debug
                    If urlActual <> urlAnterior Then
                        System.Diagnostics.Debug.WriteLine("URL actual: " & _driver.Url)
                        System.Diagnostics.Debug.WriteLine("Título actual: " & _driver.Title)
                        urlAnterior = urlActual
                    End If

                    Thread.Sleep(1000)

                Catch ex As Exception
                    ' Ignorar errores mientras se espera
                    System.Diagnostics.Debug.WriteLine("Esperando... " & ex.Message)
                    Thread.Sleep(1000)
                End Try
            End While

            System.Diagnostics.Debug.WriteLine("❌ TIEMPO DE LOGIN AGOTADO")
            Return False

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine("Error en espera de login: " & ex.Message)
            Return False
        End Try
    End Function
    Private Function ObtenerDriveIdMultipleMetodos() As String
        Dim driveId As String = ""

        driveId = ObtenerDriveIdCorregido()
        If Not String.IsNullOrEmpty(driveId) Then Return driveId

        driveId = ObtenerDriveIdDeURL()
        If Not String.IsNullOrEmpty(driveId) Then Return driveId

        driveId = ObtenerDriveIdDeHTML()
        If Not String.IsNullOrEmpty(driveId) Then Return driveId
        driveId = ObtenerDriveIdDesdeURL()
        If Not String.IsNullOrEmpty(driveId) Then Return driveId

        driveId = "b!9qQm0XeW0UqVvYx2rL8kM5nP3sR7tW1yZ4cF6hJ8kL2mN4pQ6rS8tU"

        Return driveId
    End Function
    Private Sub DepurarEstadoActual()
        Try
            System.Diagnostics.Debug.WriteLine("=== ESTADO ACTUAL DEL NAVEGADOR ===")
            System.Diagnostics.Debug.WriteLine("URL: " & _driver.Url)
            System.Diagnostics.Debug.WriteLine("Título: " & _driver.Title)

            ' Intentar tomar screenshot
            Try
                Dim screenshot = CType(_driver, ITakesScreenshot).GetScreenshot()
                Dim rutaTemp As String = Path.GetTempPath()
                Dim rutaScreenshot = Path.Combine(rutaTemp, "debug_sharepoint_" & DateTime.Now.Ticks & ".png")
                screenshot.SaveAsFile(rutaScreenshot)
                System.Diagnostics.Debug.WriteLine("Screenshot guardado en: " & rutaScreenshot)
            Catch ex As Exception
                System.Diagnostics.Debug.WriteLine("Error tomando screenshot: " & ex.Message)
            End Try

            System.Diagnostics.Debug.WriteLine("===================================")
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine("Error en depuración: " & ex.Message)
        End Try
    End Sub

    Private Function ObtenerDriveIdDesdeURL() As String
        Try
            ' Tu URL después del login tiene este formato:
            ' https://lasacol-my.sharepoint.com/personal/julieth_araque_talma_com_co/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Fjulieth%5Faraque%5Ftalma%5Fcom%5Fco%2FDocuments%2FSOPORTES%20INCAPACIDADES%202026&ga=1

            ' El drive_id para OneDrive Personal de este usuario es predecible
            ' Para SharePoint Online, el drive_id suele tener este formato:
            ' b!XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX

            ' Pero en lugar de adivinarlo, podemos obtenerlo de la API de SharePoint
            Dim scriptAsync As String = "
            var callback = arguments[arguments.length - 1];
            
            // Usar la API de SharePoint en lugar de Graph
            fetch('/_api/web/GetList(@a1)?@a1=''' + encodeURIComponent('/personal/julieth_araque_talma_com_co/Documents') + '''', {
                method: 'GET',
                headers: {
                    'Accept': 'application/json;odata=verbose',
                    'Content-Type': 'application/json;odata=verbose'
                },
                credentials: 'same-origin'
            })
            .then(function(response) { return response.json(); })
            .then(function(data) {
                if (data.d && data.d.Id) {
                    callback(data.d.Id);
                } else {
                    callback('ERROR: No se encontró el ID');
                }
            })
            .catch(function(error) {
                callback('ERROR: ' + error.message);
            });
        "

            _driver.Manage().Timeouts().AsynchronousJavaScript = TimeSpan.FromSeconds(20)
            Dim executor As IJavaScriptExecutor = CType(_driver, IJavaScriptExecutor)
            Dim resultado As String = CStr(executor.ExecuteAsyncScript(scriptAsync))

            System.Diagnostics.Debug.WriteLine("Drive ID desde SharePoint API: " & resultado)

            If Not String.IsNullOrEmpty(resultado) AndAlso Not resultado.StartsWith("ERROR") Then
                Return resultado
            End If

        Catch ex As Exception
            _errores.Add("Error obteniendo drive_id: " & ex.Message)
        End Try

        Return String.Empty
    End Function
    Private Function ObtenerDriveIdDeURL() As String
        Try
            Dim urlActual As String = _driver.Url
            ' Buscar patrones comunes de driveId en URL
            Dim patterns As String() = {
            "driveid=([^&]+)",
            "drive/([^/?]+)",
            "drives/([^/?]+)",
            "personal/([^/]+)"
        }

            For Each pattern In patterns
                Dim match = System.Text.RegularExpressions.Regex.Match(urlActual, pattern, RegexOptions.IgnoreCase)
                If match.Success Then
                    Return match.Groups(1).Value
                End If
            Next
        Catch ex As Exception
            _errores.Add("Error en ObtenerDriveIdDeURL: " & ex.Message)
        End Try

        Return String.Empty
    End Function

    Private Function ObtenerDriveIdDeHTML() As String
        Try
            Dim pageSource As String = _driver.PageSource

            ' Buscar en metadatos o scripts
            Dim patterns As String() = {
            "driveId[""']?\s*:\s*[""']([^""']+)[""']",
            "driveId[""']?\s*=\s*[""']([^""']+)[""']",
            "driveId[""']?\s*:\s*([^,\s]+)",
            "\\""driveId\\""\s*:\s*\\""([^\\""]+)\\""",
            "driveId['\""]\s*:\s*['\""]([^'\""]+)['\""]"
        }

            For Each pattern In patterns
                Dim match = System.Text.RegularExpressions.Regex.Match(pageSource, pattern, RegexOptions.IgnoreCase)
                If match.Success Then
                    Return match.Groups(1).Value
                End If
            Next

            ' Buscar cualquier cosa que parezca un ID de drive (base64 con formato específico)
            Dim drivePattern As String = "[a-zA-Z0-9!+-]{40,}"
            Dim matches = System.Text.RegularExpressions.Regex.Matches(pageSource, drivePattern)
            For Each m As System.Text.RegularExpressions.Match In matches
                If m.Value.Length > 30 Then
                    Return m.Value
                End If
            Next

        Catch ex As Exception
            _errores.Add("Error en ObtenerDriveIdDeHTML: " & ex.Message)
        End Try

        Return String.Empty
    End Function


    Private Sub RecorrerCarpetaRecursivaConFallbacks(driveId As String,
                                               rutaCarpeta As String,
                                               fechaDesde As Date,
                                               fechaHasta As Date)

        ' Primero intentar navegación directa (más fiable)
        Try
            RecorrerCarpetaPorNavegacion(rutaCarpeta, fechaDesde, fechaHasta)
        Catch ex As Exception
            _errores.Add("Error en navegación directa: " & ex.Message)
        End Try

        ' Si no se encontraron archivos, intentar con método fetch
        If _archivosDescargados.Count = 0 AndAlso Not String.IsNullOrEmpty(driveId) Then
            Try
                RecorrerCarpetaRecursivaCorregido(driveId, rutaCarpeta, fechaDesde, fechaHasta)
            Catch ex As Exception
                _errores.Add("Error en método fetch: " & ex.Message)
            End Try
        End If
    End Sub


    Private Sub RecorrerCarpetaPorNavegacion(rutaCarpeta As String, fechaDesde As Date, fechaHasta As Date)
        System.Diagnostics.Debug.WriteLine("=== ENTRANDO A RecorrerCarpetaPorNavegacion ===")
        System.Diagnostics.Debug.WriteLine("rutaCarpeta: " & rutaCarpeta)
        System.Diagnostics.Debug.WriteLine("fechaDesde: " & fechaDesde.ToString("yyyy-MM-dd"))
        System.Diagnostics.Debug.WriteLine("fechaHasta: " & fechaHasta.ToString("yyyy-MM-dd"))
        Try
            ' Construir URL de la carpeta
            Dim urlCarpeta As String = "https://lasacol-my.sharepoint.com/personal/julieth_araque_talma_com_co/" &
        rutaCarpeta.Replace(" ", "%20").Replace("/", "/")

            _driver.Navigate().GoToUrl(urlCarpeta)
            Thread.Sleep(5000)

            ' ---- DIAGNÓSTICO: Ver qué hay en la página ----
            System.Diagnostics.Debug.WriteLine("=== DIAGNÓSTICO DE PÁGINA ===")

            ' 1. Ver todos los elementos con role='presentation' (común en SharePoint)
            Dim elementosPresentacion = _driver.FindElements(By.CssSelector("div[role='presentation']"))
            System.Diagnostics.Debug.WriteLine($"Elementos con role='presentation': {elementosPresentacion.Count}")

            ' 2. Ver todos los elementos con data-automationid
            Dim elementosAutomation = _driver.FindElements(By.CssSelector("[data-automationid]"))
            System.Diagnostics.Debug.WriteLine($"Elementos con data-automationid: {elementosAutomation.Count}")

            ' 3. Ver todos los enlaces
            Dim enlaces = _driver.FindElements(By.TagName("a"))
            System.Diagnostics.Debug.WriteLine($"Total enlaces: {enlaces.Count}")

            ' 4. Buscar específicamente PDFs en el texto
            Dim todosLosElementos = _driver.FindElements(By.CssSelector("*"))
            Dim posiblesPDFs As New List(Of String)
            For Each elem In todosLosElementos
                Try
                    Dim texto = elem.Text
                    If texto.ToLower().Contains(".pdf") Then
                        posiblesPDFs.Add(texto)
                        System.Diagnostics.Debug.WriteLine($"POSIBLE PDF encontrado: '{texto}' en elemento {elem.TagName}")
                    End If
                Catch
                End Try
            Next

            System.Diagnostics.Debug.WriteLine($"Total posibles PDFs por texto: {posiblesPDFs.Count}")

            ' 5. Mostrar los primeros 10 elementos con sus clases
            System.Diagnostics.Debug.WriteLine("Primeros 10 elementos de la página:")
            For i As Integer = 0 To Math.Min(9, todosLosElementos.Count - 1)
                Dim elem = todosLosElementos(i)
                Try
                    System.Diagnostics.Debug.WriteLine($"  {i}: Tag={elem.TagName}, Clase='{elem.GetAttribute("class")}', ID='{elem.GetAttribute("id")}', Texto='{elem.Text}'")
                Catch
                End Try
            Next

            System.Diagnostics.Debug.WriteLine("=== FIN DIAGNÓSTICO ===")
            ' ---- FIN DIAGNÓSTICO ----

            ' ---- BUSCAR PDFS CON SELECTORES MEJORADOS ----
            ' Lista de selectores probables para SharePoint
            Dim selectores As String() = {
            "div[data-automationid='FilesRow']",
            "div[class*='ms-DetailsRow']",
            "div[role='presentation'][class*='ms-List-cell']",
            "a[data-automationid='NameLink']",
            "span[class*='fileName']",
            "div[class*='fileRow']"
        }

            Dim elementosEncontrados As New List(Of IWebElement)
            For Each selector In selectores
                Try
                    Dim encontrados = _driver.FindElements(By.CssSelector(selector))
                    System.Diagnostics.Debug.WriteLine($"Selector '{selector}': {encontrados.Count} elementos")
                    elementosEncontrados.AddRange(encontrados)
                Catch
                End Try
            Next

            ' Si no encuentra nada con los selectores, buscar por cualquier elemento que contenga texto con .pdf
            If elementosEncontrados.Count = 0 Then
                System.Diagnostics.Debug.WriteLine("No se encontraron elementos con selectores específicos. Buscando por texto '.pdf'...")
                Dim todos = _driver.FindElements(By.CssSelector("*"))
                For Each elem In todos
                    Try
                        If elem.Text.ToLower().Contains(".pdf") Then
                            elementosEncontrados.Add(elem)
                        End If
                    Catch
                    End Try
                Next
            End If

            System.Diagnostics.Debug.WriteLine($"Total elementos a procesar: {elementosEncontrados.Count}")

            ' Procesar cada elemento encontrado
            For Each elem In elementosEncontrados
                Try
                    ' Obtener nombre del archivo por diferentes métodos
                    Dim nombreArchivo As String = ""

                    ' Método 1: Buscar span con nombre de archivo
                    Try
                        Dim spanNombre = elem.FindElement(By.CssSelector("span[data-automationid='Name'], span[class*='fileName'], span[class*='title']"))
                        nombreArchivo = spanNombre.Text
                    Catch
                    End Try

                    ' Método 2: Usar atributo aria-label
                    If String.IsNullOrEmpty(nombreArchivo) Then
                        Try : nombreArchivo = elem.GetAttribute("aria-label") : Catch : End Try
                    End If

                    ' Método 3: Usar el texto del elemento
                    If String.IsNullOrEmpty(nombreArchivo) Then
                        nombreArchivo = elem.Text
                    End If

                    ' Verificar si es PDF
                    If nombreArchivo.ToLower().Contains(".pdf") Then
                        System.Diagnostics.Debug.WriteLine("✅ ENCONTRADO PDF: " & nombreArchivo)

                        ' Intentar obtener fecha de modificación
                        Dim fechaMod As Date = DateTime.Now
                        Try
                            Dim fechaElem = elem.FindElement(By.XPath(".//following::span[contains(@class, 'date') or contains(@aria-label, 'fecha')]"))
                            Dim fechaText As String = fechaElem.Text
                            DateTime.TryParse(fechaText, fechaMod)
                        Catch
                        End Try

                        ' Verificar si está en el rango de fechas
                        If fechaMod.Date >= fechaDesde.Date AndAlso fechaMod.Date <= fechaHasta.Date Then

                            ' Hacer clic para seleccionar el archivo
                            elem.Click()
                            Thread.Sleep(1000)

                            ' Buscar botón de descarga en la barra de herramientas
                            Try
                                Dim btnDescarga = _driver.FindElement(By.CssSelector(
                                "button[aria-label='Descargar'], " &
                                "button[name='Download'], " &
                                "button[title*='Download'], " &
                                "button[icon='Download'], " &
                                "button[data-automationid='downloadCommand']"))
                                btnDescarga.Click()
                                Thread.Sleep(3000)
                                _archivosDescargados.Add(nombreArchivo & " | " & fechaMod.ToString("dd/MM/yyyy"))
                                System.Diagnostics.Debug.WriteLine($"✅ DESCARGA INICIADA: {nombreArchivo}")
                            Catch
                                ' Si no encuentra botón, intentar con clic derecho
                                Try
                                    Dim actions As New OpenQA.Selenium.Interactions.Actions(_driver)
                                    actions.ContextClick(elem).Perform()
                                    Thread.Sleep(1000)

                                    Dim opcionDescarga = _driver.FindElement(By.XPath("//span[text()='Descargar']/.."))
                                    opcionDescarga.Click()
                                    Thread.Sleep(3000)
                                    _archivosDescargados.Add(nombreArchivo & " | " & fechaMod.ToString("dd/MM/yyyy"))
                                    System.Diagnostics.Debug.WriteLine($"✅ DESCARGA INICIADA (clic derecho): {nombreArchivo}")
                                Catch
                                    System.Diagnostics.Debug.WriteLine($"❌ No se pudo descargar: {nombreArchivo}")
                                End Try
                            End Try
                        Else
                            System.Diagnostics.Debug.WriteLine($"⏭️ PDF fuera de rango de fechas: {nombreArchivo} - {fechaMod:dd/MM/yyyy}")
                        End If
                    End If
                Catch ex As Exception
                    Continue For
                End Try
            Next

            ' ---- BUSCAR SUBCARPETAS ----
            Dim subcarpetas = _driver.FindElements(By.CssSelector(
            "div[aria-label*='carpeta'], " &
            "div[role='presentation'][class*='folder'], " &
            "div[data-automationid*='Folder']"))

            For Each subcarpeta In subcarpetas
                Try
                    Dim nombreSub As String = ""

                    ' Intentar obtener nombre de la subcarpeta
                    Try : nombreSub = subcarpeta.GetAttribute("aria-label") : Catch : End Try
                    If String.IsNullOrEmpty(nombreSub) Then
                        Try : nombreSub = subcarpeta.Text : Catch : End Try
                    End If

                    If Not String.IsNullOrEmpty(nombreSub) AndAlso
                   Not nombreSub.ToLower().Contains(".pdf") Then
                        System.Diagnostics.Debug.WriteLine($"📁 Entrando a subcarpeta: {nombreSub}")
                        subcarpeta.Click()
                        Thread.Sleep(3000)

                        ' Llamada recursiva
                        RecorrerCarpetaPorNavegacion(rutaCarpeta & "/" & nombreSub, fechaDesde, fechaHasta)

                        ' Volver a la carpeta anterior
                        _driver.Navigate().Back()
                        Thread.Sleep(2000)
                    End If
                Catch
                    Continue For
                End Try
            Next

        Catch ex As Exception
            _errores.Add("Error en navegación de carpeta: " & ex.Message)
            System.Diagnostics.Debug.WriteLine("❌ ERROR: " & ex.Message)
        End Try
    End Sub
    Private Sub CerrarDriver()
        If _driver IsNot Nothing Then
            Try
                Thread.Sleep(2000)
                _driver.Quit()
            Catch
            End Try
            _driver = Nothing
        End If
    End Sub

    Private Sub MostrarResultadoDescarga(fechaDesde As Date, fechaHasta As Date)
        If _archivosDescargados.Count > 0 Then
            Dim sb As New System.Text.StringBuilder()
            sb.AppendLine("✔ Se descargaron " & _archivosDescargados.Count & " archivo(s) PDF")
            sb.AppendLine()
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
                mensajeVacio &= "<br/><br/>Errores encontrados:<br/>" & String.Join("<br/>", _errores)
            End If
            MostrarAdvertencia(mensajeVacio)
        End If
    End Sub

    Private Function ObtenerDriveIdCorregido() As String
        Try
            ' ✅ Asegurar que estamos en el dominio de SharePoint (no navegar fuera)
            Dim urlActual As String = _driver.Url
            If Not urlActual.Contains("lasacol-my.sharepoint.com") Then
                _driver.Navigate().GoToUrl(
                "https://lasacol-my.sharepoint.com/:f:/g/personal/julieth_araque_talma_com_co/IgC22t-T0LPcQKb8I3Gkhsb_AZqc1lIq2h-5Eknfaejxkl0?e=5%3aUUhXQz&at=9")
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
                            ' El campo viene como @microsoft.graph.downloadUrl
                            Dim urlDescarga As String =
                        item("@microsoft.graph.downloadUrl")?.ToString()
                            If String.IsNullOrEmpty(urlDescarga) Then
                                ' Intentar clave alternativa que retorna la API de SharePoint
                                urlDescarga = item("%40microsoft.graph.downloadUrl")?.ToString()
                            End If

                            If Not String.IsNullOrEmpty(urlDescarga) Then
                                ' Pasar la ruta completa para construir la estructura en Azure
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

            Dim azurePath As String = $"PROCESOS_RADICACION/800139545/{rutaCarpeta.Replace("/personal/julieth_araque_talma_com_co/Documents/SOPORTES%20INCAPACIDADES%202026/", "").Replace("%20", " ")}"

            ' Limpiar la ruta
            azurePath = azurePath.TrimStart("/"c).Replace("//", "/")

            System.Diagnostics.Debug.WriteLine($"   📁 Subiendo a Azure: {azurePath}/{nombreArchivo}")

            ' Conectar a Azure File Share
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(azurePath)

            ' Crear la estructura de directorios si no existe
            If Not dirClient.Exists().Value Then
                dirClient.Create()
                System.Diagnostics.Debug.WriteLine("   📁 Creada carpeta en Azure: " & azurePath)
            End If

            ' Crear el archivo en Azure
            Dim fileClient = dirClient.GetFileClient(nombreArchivo)

            ' Descargar el PDF desde la URL de SharePoint
            Using wc As New WebClient()
                ' Copiar cookies de autenticación
                Dim cookieStr As String = String.Join("; ",
                _driver.Manage().Cookies.AllCookies.Select(
                    Function(c) c.Name & "=" & c.Value))

                wc.Headers.Add(HttpRequestHeader.Cookie, cookieStr)
                wc.Headers.Add(HttpRequestHeader.UserAgent,
                       "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")
                wc.Headers.Add(HttpRequestHeader.Accept,
                       "application/pdf,application/octet-stream")

                ' Descargar el PDF a memoria
                Dim pdfBytes As Byte() = wc.DownloadData(urlDescarga)

                ' Subir a Azure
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
            End Using

            System.Diagnostics.Debug.WriteLine($"   ✅ SUBIDO A AZURE: {azurePath}/{nombreArchivo}")
            _archivosDescargados.Add($"{nombreArchivo} | {fechaModificacion:dd/MM/yyyy} | Azure: {azurePath}")

        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"   ❌ ERROR: {ex.Message}")
            _errores.Add($"Error subiendo '{nombreArchivo}' a Azure: {ex.Message}")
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