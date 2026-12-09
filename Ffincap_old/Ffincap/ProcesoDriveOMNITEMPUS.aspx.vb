Imports System.Data.SqlClient
Imports System.IO
Imports System.IO.Compression
Imports System.Text.RegularExpressions
Imports System.Threading.Tasks
Imports Azure
Imports Azure.Identity
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports Microsoft.Graph
Imports Microsoft.Graph.Models

Public Class ProcesoDriveOMNITEMPUS
    Inherits System.Web.UI.Page

    Private ReadOnly cls As New clsDatos
    Private ReadOnly mdIncap As New ModelIncapacidad

    ' ── Configuración (todo viene de Web.config / base de datos, nada quemado en el código) ──
    Private ReadOnly database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Private ReadOnly connSql As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
    Private ReadOnly connAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString

    Private Const NIT As String = "800106962"
    Private Const SHARE_NAME As String = "soportes"
    Private Const RUTA_BASE As String = "PROCESOS_RADICACION/" & NIT & "/"
    Private Const CARPETA_CORREO As String = "OMNITEMPUS"

    ' Columnas del Excel (1 = A)
    Private Const COL_CEDULA As Integer = 1
    Private Const COL_FEC_INI As Integer = 3
    Private Const COL_FEC_FIN As Integer = 4
    Private Const COL_DIAS As Integer = 5
    Private Const COL_DIAGNOSTICO As Integer = 9

#Region "Carga de página y consulta"

    Protected Sub Page_Load(sender As Object, e As EventArgs) Handles Me.Load
        If Not IsPostBack Then OcultarMensajes()
    End Sub

    Protected Async Sub btnDescargarBD_Click(sender As Object, e As EventArgs) Handles btnDescargarBD.Click
        Try
            OcultarMensajes()
            Dim fechaIni As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaIni) Then
                reportarAdvertencia("Debe ingresar una fecha válida para consultar.")
                Return
            End If
            Dim fechaFin As Date
            If Not Date.TryParse(txtFecHasta.Text, fechaFin) Then fechaFin = fechaIni

            Dim cantidad As Integer
            Using cn As New SqlConnection(connSql)
                Using cmd As New SqlCommand(
                    "SELECT COUNT(*) FROM RADICACIONES_RESULTADO_CARGA " &
                    "WHERE CONVERT(DATE, FECHA_RECEPCION) = @fecha AND NIT = @nit", cn)
                    cmd.Parameters.AddWithValue("@fecha", fechaIni.Date)
                    cmd.Parameters.AddWithValue("@nit", NIT)
                    cn.Open()
                    cantidad = CInt(cmd.ExecuteScalar())
                End Using
            End Using

            If cantidad > 0 Then
                CargarGrid(fechaIni, fechaFin)
            Else
                Await ProcesarCorreoOmnitempus(fechaIni)
            End If
        Catch ex As Exception
            reportarError("Error al consultar: " & ex.Message)
        End Try
    End Sub

#End Region

#Region "Lectura de correo (Microsoft Graph) → ZIP + Excel"

    ' Misma configuración que el proceso SAI: credenciales Graph en la tabla ConfiguracionCorreo (METODO = 'OPERACIONES').
    Private Async Function ObtenerConfiguracionCorreo() As Task(Of (GraphClient As GraphServiceClient, Correo As String))
        Try
            Dim sqlCfg As String = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo WHERE METODO=@metodo"
            Dim parametros As New List(Of SqlParameter) From {New SqlParameter("@metodo", "OPERACIONES")}
            Dim dsCfg As DataSet = cls.CrearDSParametros(sqlCfg, parametros)

            If dsCfg Is Nothing OrElse dsCfg.Tables.Count = 0 OrElse dsCfg.Tables(0).Rows.Count = 0 Then
                Throw New Exception("No se encontró configuración de correo (METODO = OPERACIONES)")
            End If

            Dim row As DataRow = dsCfg.Tables(0).Rows(0)
            Dim tenantId As String = row("tenantId").ToString()
            Dim clientId As String = row("clientId").ToString()
            Dim clientSecret As String = row("clientSecret").ToString()
            Dim correo As String = row("correo").ToString().Trim()

            If String.IsNullOrEmpty(tenantId) OrElse String.IsNullOrEmpty(clientId) OrElse String.IsNullOrEmpty(clientSecret) Then
                Throw New Exception("Credenciales de Graph API incompletas")
            End If

            Dim credencial As New ClientSecretCredential(tenantId, clientId, clientSecret)
            Dim graph As New GraphServiceClient(credencial, {"https://graph.microsoft.com/.default"})
            Return (graph, correo)
        Catch ex As Exception
            RegistrarLog($"Error obteniendo configuración de correo: {ex.Message}", "ERROR", "SISTEMA", "ObtenerConfiguracionCorreo", "")
            Throw
        End Try
    End Function

    Private Async Function ProcesarCorreoOmnitempus(fecha As Date) As Task
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("Ffincap")
        Try
            Dim zips As New List(Of MemoryStream)
            Dim excels As New List(Of MemoryStream)
            Dim fechaAsunto As String = fecha.ToString("dd-MM-yyyy")
            Dim asuntoBuscar As String = $"Ausentismo OMNITEMPUS {fechaAsunto}"

            Dim cfg = Await ObtenerConfiguracionCorreo()
            Dim graph As GraphServiceClient = cfg.GraphClient
            Dim correo As String = cfg.Correo

            ' 1) Buscar la carpeta OMNITEMPUS del buzón
            Dim carpetas = Await graph.Users(correo).MailFolders.GetAsync(
                Sub(req)
                    req.QueryParameters.Filter = $"displayName eq '{CARPETA_CORREO}'"
                End Sub)

            If carpetas Is Nothing OrElse carpetas.Value Is Nothing OrElse carpetas.Value.Count = 0 Then
                Dim todas = Await graph.Users(correo).MailFolders.GetAsync()
                Dim nombres As String = String.Join(" | ", todas.Value.Select(Function(f) f.DisplayName))
                reportarError($"No se encontró la carpeta {CARPETA_CORREO}. Carpetas detectadas: {nombres}")
                Return
            End If
            Dim folderId As String = carpetas.Value(0).Id

            ' 2) Buscar los correos con el asunto de la fecha
            Dim mensajes = Await graph.Users(correo).MailFolders(folderId).Messages.GetAsync(
                Sub(req)
                    req.QueryParameters.Filter = $"contains(subject,'{asuntoBuscar}')"
                    req.QueryParameters.Select = New String() {"id", "subject", "hasAttachments"}
                End Sub)

            If mensajes Is Nothing OrElse mensajes.Value Is Nothing OrElse mensajes.Value.Count = 0 Then
                reportarAdvertencia("No se encontraron correos para la fecha: " & fechaAsunto)
                Return
            End If

            ' 3) Separar adjuntos: ZIP y Excel
            For Each mensaje In mensajes.Value
                Dim adjuntos = Await graph.Users(correo).Messages(mensaje.Id).Attachments.GetAsync()
                If adjuntos Is Nothing OrElse adjuntos.Value Is Nothing Then Continue For

                For Each adjunto In adjuntos.Value
                    Dim fileAtt = TryCast(adjunto, FileAttachment)
                    If fileAtt Is Nothing OrElse fileAtt.ContentBytes Is Nothing Then Continue For

                    Dim ms As New MemoryStream(fileAtt.ContentBytes)
                    If fileAtt.Name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase) Then
                        zips.Add(ms)
                    ElseIf fileAtt.Name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) OrElse
                           fileAtt.Name.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase) Then
                        excels.Add(ms)
                    End If
                Next
            Next

            If excels.Count = 0 Then
                reportarAdvertencia("No se encontró archivo Excel en los adjuntos del correo.")
                Return
            End If
            If zips.Count = 0 Then
                reportarAdvertencia("No se encontró archivo ZIP en los adjuntos del correo.")
                Return
            End If

            ' 1) Subir los PDFs del ZIP a Azure
            Dim cedulasExcel = LeerCedulasExcel(excels(0))
            For Each zipStream In zips
                Dim pdfs As New Dictionary(Of String, MemoryStream)
                Using zip As New ZipArchive(zipStream, ZipArchiveMode.Read)
                    For Each entry In zip.Entries
                        If String.IsNullOrEmpty(entry.Name) OrElse
                           Not entry.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then Continue For
                        Dim msEntry As New MemoryStream()
                        Using s = entry.Open()
                            s.CopyTo(msEntry)
                        End Using
                        msEntry.Position = 0
                        pdfs(entry.FullName) = msEntry
                    Next
                End Using
                SubirPdfsAzure(pdfs, cedulasExcel, fecha)
            Next

            ' 2) Insertar registros en RADICACIONES_RESULTADO_CARGA
            excels(0).Position = 0
            InsertarRegistrosCarga(excels(0), fecha)

            CargarGrid(fecha, fecha)
            reportarExito("Proceso OMNITEMPUS completado para la fecha: " & fecha.ToString("dd/MM/yyyy"))
        Catch ex As Exception
            reportarError("Error en el proceso OMNITEMPUS: " & ex.Message)
            RegistrarLog($"Error procesoOMNITEMPUS: {ex.Message}", "ERROR", UsuarioActual(), "procesoOMNITEMPUS", "")
        End Try
    End Function

    Private Function LeerCedulasExcel(excelStream As MemoryStream) As List(Of (fila As Integer, cedula As String))
        Dim lista As New List(Of (fila As Integer, cedula As String))
        excelStream.Position = 0
        Using pkg As New OfficeOpenXml.ExcelPackage(excelStream)
            Dim ws = pkg.Workbook.Worksheets(0)
            If ws.Dimension Is Nothing Then Return lista
            For row As Integer = 2 To ws.Dimension.End.Row
                Dim ced As String = Regex.Replace(If(ws.Cells(row, COL_CEDULA).Text, "").Trim(), "\D", "")
                If ced <> "" Then lista.Add((row, ced))
            Next
        End Using
        Return lista
    End Function

#End Region

#Region "PDFs → Azure"

    Private Sub SubirPdfsAzure(pdfs As Dictionary(Of String, MemoryStream),
                               registros As List(Of (fila As Integer, cedula As String)),
                               fecha As Date)
        Dim fechaCarpeta As String = fecha.ToString("yyyyMMdd")
        Dim fechaDdMMyy As String = fecha.ToString("ddMMyy")

        For Each kv In pdfs
            Dim nombreArchivo As String = Path.GetFileName(kv.Key)
            Dim cedula As String = Nothing

            Dim m = Regex.Match(nombreArchivo, "^(\d+)\s*-\s*\d{1,2}-\d{2}-\d{4}\.pdf$", RegexOptions.IgnoreCase)
            If m.Success Then
                Dim c = registros.FirstOrDefault(Function(r) CedulaCoincide(r.cedula, m.Groups(1).Value))
                If c.cedula IsNot Nothing Then cedula = c.cedula
            End If
            If cedula Is Nothing Then
                kv.Value.Position = 0
                Dim halladas = ExtraerCedulasPdf(kv.Value, nombreArchivo)
                Dim c = registros.FirstOrDefault(Function(r) halladas.Any(Function(h) CedulaCoincide(r.cedula, h)))
                If c.cedula IsNot Nothing Then cedula = c.cedula
            End If
            Dim ruta As String
            If cedula IsNot Nothing Then
                Dim ult4 As String = If(cedula.Length >= 4, cedula.Substring(cedula.Length - 4), cedula).TrimStart("0"c)
                If ult4 = "" Then ult4 = "0"
                ruta = RUTA_BASE & fechaCarpeta & "/" & cedula & "/" & ult4 & fechaDdMMyy & ".pdf"
            Else
                ruta = RUTA_BASE & fechaCarpeta & "/PENDIENTES/" & nombreArchivo
                reportarAdvertencia($"PDF '{nombreArchivo}': sin coincidencia por cédula. Guardado en PENDIENTES.")
            End If
            ruta = ObtenerRutaDisponible(ruta)
            kv.Value.Position = 0
            SubirArchivoAzure(kv.Value, ruta)
        Next
    End Sub
    Private Sub SubirArchivoAzure(contenido As Stream, ruta As String)
        Try
            Dim share As New ShareClient(connAzure, SHARE_NAME)
            share.CreateIfNotExists()
            Dim partes = ruta.Split("/"c)
            Dim dir = share.GetRootDirectoryClient()
            For i = 0 To partes.Length - 2
                dir = dir.GetSubdirectoryClient(partes(i))
                dir.CreateIfNotExists()
            Next
            contenido.Position = 0
            Dim fileClient = dir.GetFileClient(partes(partes.Length - 1))
            fileClient.Create(contenido.Length)
            fileClient.UploadRange(New HttpRange(0, contenido.Length), contenido)
        Catch ex As Exception
            reportarAdvertencia($"Error subiendo a Azure '{ruta}': {ex.Message}")
        End Try
    End Sub

    Private Function ObtenerRutaDisponible(ruta As String) As String
        Try
            Dim share As New ShareClient(connAzure, SHARE_NAME)
            Dim dirRuta As String = ruta.Substring(0, ruta.LastIndexOf("/"c))
            Dim dir = share.GetDirectoryClient(dirRuta)
            Dim nombre As String = Path.GetFileNameWithoutExtension(ruta)
            Dim ext As String = Path.GetExtension(ruta)
            Dim candidato As String = ruta
            Dim n As Integer = 1
            Do While dir.Exists().Value AndAlso dir.GetFileClient(Path.GetFileName(candidato)).Exists().Value
                candidato = dirRuta & "/" & nombre & "_" & n & ext
                n += 1
            Loop
            Return candidato
        Catch
            Return ruta
        End Try
    End Function

    Private Function CedulaCoincide(cedulaExcel As String, cedulaPdf As String) As Boolean
        If String.IsNullOrWhiteSpace(cedulaExcel) OrElse String.IsNullOrWhiteSpace(cedulaPdf) Then Return False
        Dim a As String = cedulaExcel.TrimStart("0"c)
        Dim b As String = cedulaPdf.TrimStart("0"c)
        If a = b Then Return True
        If a.Length >= 7 AndAlso b.Contains(a) Then Return True
        If b.Length >= 7 AndAlso a.Contains(b) Then Return True
        Return Levenshtein(a, b) <= 2
    End Function

    Private Function Levenshtein(s As String, t As String) As Integer
        If String.IsNullOrEmpty(s) Then Return If(t, "").Length
        If String.IsNullOrEmpty(t) Then Return s.Length
        Dim d(s.Length, t.Length) As Integer
        For i = 0 To s.Length : d(i, 0) = i : Next
        For j = 0 To t.Length : d(0, j) = j : Next
        For i = 1 To s.Length
            For j = 1 To t.Length
                Dim costo As Integer = If(s(i - 1) = t(j - 1), 0, 1)
                d(i, j) = Math.Min(Math.Min(d(i - 1, j) + 1, d(i, j - 1) + 1), d(i - 1, j - 1) + costo)
            Next
        Next
        Return d(s.Length, t.Length)
    End Function

    Private Function ExtraerCedulasPdf(pdfStream As Stream, nombreArchivo As String) As List(Of String)
        Dim cedulas As New List(Of String)
        Try
            pdfStream.Position = 0
            Dim bytes(CInt(pdfStream.Length) - 1) As Byte
            pdfStream.Read(bytes, 0, bytes.Length)

            ' Texto nativo
            Using pdf = UglyToad.PdfPig.PdfDocument.Open(bytes)
                For Each pagina In pdf.GetPages()
                    For Each mt As Match In Regex.Matches(If(pagina.Text, ""), "\d{6,13}")
                        cedulas.Add(mt.Value)
                    Next
                Next
            End Using

            ' OCR solo si no se encontró nada
            If cedulas.Count = 0 Then
                Dim tessData As String = Server.MapPath("~/tessdata")
                Using ms As New MemoryStream(bytes)
                    Using doc = PdfiumViewer.PdfDocument.Load(ms)
                        Using engine As New Tesseract.TesseractEngine(tessData, "spa", Tesseract.EngineMode.Default)
                            engine.SetVariable("tessedit_char_whitelist", "0123456789")
                            For p As Integer = 0 To doc.PageCount - 1
                                Dim size = doc.PageSizes(p)
                                Dim w As Integer = CInt(size.Width * 300 / 72)
                                Dim h As Integer = CInt(size.Height * 300 / 72)
                                Using img = doc.Render(p, w, h, 300, 300, False)
                                    Using msImg As New MemoryStream()
                                        img.Save(msImg, System.Drawing.Imaging.ImageFormat.Png)
                                        Using pix = Tesseract.Pix.LoadFromMemory(msImg.ToArray())
                                            Using page = engine.Process(pix)
                                                For Each mt As Match In Regex.Matches(If(page.GetText(), ""), "\d{6,13}")
                                                    cedulas.Add(mt.Value)
                                                Next
                                            End Using
                                        End Using
                                    End Using
                                End Using
                            Next
                        End Using
                    End Using
                End Using
            End If
        Catch ex As Exception
            reportarAdvertencia($"Error leyendo PDF '{nombreArchivo}': {ex.Message}")
        End Try
        Return cedulas.Distinct().ToList()
    End Function

#End Region

#Region "Excel → RADICACIONES_RESULTADO_CARGA (con validaciones)"

    Private Sub InsertarRegistrosCarga(excelStream As MemoryStream, fechaSel As Date)
        Dim usuario As String = If(Session("usuario") Is Nothing, "SISTEMA", Session("usuario").ToString())

        Using pkg As New OfficeOpenXml.ExcelPackage(excelStream)
            Dim ws = pkg.Workbook.Worksheets(0)
            Using conn As New SqlConnection(connSql)
                conn.Open()

                For row As Integer = 2 To ws.Dimension.End.Row
                    Dim cedula As String = If(ws.Cells(row, COL_CEDULA).Text, "").Trim()
                    If cedula = "" Then Continue For

                    Dim fechaIni, fechaFin As Date
                    If Not Date.TryParse(ws.Cells(row, COL_FEC_INI).Text, fechaIni) Then Continue For
                    If Not Date.TryParse(ws.Cells(row, COL_FEC_FIN).Text, fechaFin) Then Continue For

                    Dim dias As Integer = 0
                    Integer.TryParse(If(ws.Cells(row, COL_DIAS).Text, "0").Trim(), dias)

                    Dim diagnostico As String = If(ws.Cells(row, COL_DIAGNOSTICO).Text, "").Trim()
                    If diagnostico.Length > 8 Then diagnostico = diagnostico.Substring(0, 8)

                    Dim ult4 As String = If(cedula.Length >= 4, cedula.Substring(cedula.Length - 4), cedula).TrimStart("0"c)
                    If ult4 = "" Then ult4 = "0"
                    Dim noRad As String = ult4 & fechaIni.ToString("ddMMyy")

                    ' Evitar insertar dos veces el mismo radicado
                    If Existe(conn, "SELECT COUNT(1) FROM RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION=@r AND NIT=@n",
                              {("@r", noRad), ("@n", NIT)}) Then Continue For

                    Dim estado As String = CalcularEstado(conn, cedula, diagnostico, fechaIni, fechaFin, dias, noRad)

                    Using cmd As New SqlCommand(
                        "INSERT INTO RADICACIONES_RESULTADO_CARGA " &
                        "(NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECRECEMP, FECHA_RECEPCION, " &
                        " FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, DIAGNOSTICO, " &
                        " ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, TRAMITE, DOCUMENTO_ANEXO, " &
                        " TOTAL_DOCUMENTOS_ENTREGADOS, PRORGA, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, " &
                        " TXTMEDTELCTO, TXTNUMINCEPS, FLGREL, FECCAU, VALINC, ESTADO_CARGA, FECUSUARIOCARGA, USUARIO_CARGA) " &
                        "VALUES (@noRad, @nit, @cedula, @fecRec, @fecRec, @fecIni, @fecFin, @dias, @diag, " &
                        " 1, 1, 1, 1, '1', 1, '1', '', '', '', '', '', '', 'S', @feccau, 1, " &
                        " @estado, @fechaCarga, @usuario)", conn)
                        cmd.Parameters.AddWithValue("@noRad", noRad)
                        cmd.Parameters.AddWithValue("@nit", NIT)
                        cmd.Parameters.AddWithValue("@cedula", cedula)
                        cmd.Parameters.AddWithValue("@fecRec", fechaSel.Date)
                        cmd.Parameters.AddWithValue("@fecIni", fechaIni.Date)
                        cmd.Parameters.AddWithValue("@fecFin", fechaFin.Date)
                        cmd.Parameters.AddWithValue("@dias", dias)
                        cmd.Parameters.AddWithValue("@diag", diagnostico)
                        cmd.Parameters.AddWithValue("@feccau", FechaCausacion(fechaSel))
                        cmd.Parameters.AddWithValue("@estado", estado)
                        cmd.Parameters.AddWithValue("@fechaCarga", Date.Today)
                        cmd.Parameters.AddWithValue("@usuario", usuario)
                        cmd.ExecuteNonQuery()
                    End Using
                Next
            End Using
        End Using
    End Sub

    ' Devuelve el estado de la fila: OK o el motivo por el que no se puede cargar.
    Private Function CalcularEstado(conn As SqlConnection, cedula As String, diagnostico As String,
                                    fechaIni As Date, fechaFin As Date, dias As Integer, noRad As String) As String
        If Not Existe(conn, "SELECT COUNT(1) FROM EMPLEADO WHERE NUMERO_IDENTIFICACION=@c AND NIT_EMPRESA=@n",
                      {("@c", cedula), ("@n", NIT)}) Then Return "Empleado no existe"

        If Not Existe(conn, "SELECT COUNT(1) FROM DIAGNOSTICOS WHERE DIAGNOSTICO LIKE @d",
                      {("@d", diagnostico & "%")}) Then Return "Diagnostico no existe"

        If (fechaFin - fechaIni).Days + 1 <> dias Then Return "Dias incorrectos"

        Dim ini As String = fechaIni.ToString("yyyy-MM-dd")
        Dim fin As String = fechaFin.ToString("yyyy-MM-dd")

        If Existe(conn, "SELECT COUNT(1) FROM RADICACIONES WHERE NIT=@n AND NUMERO_IDENTIFICACION=@c " &
                        "AND FECHA_INICIO_INCAPACIDAD=@i AND FECHA_FIN_INCAPACIDAD=@f",
                  {("@n", NIT), ("@c", cedula), ("@i", ini), ("@f", fin)}) Then Return "DUPLICADA"

        If Existe(conn, "SELECT COUNT(1) FROM RADICACIONES WHERE NIT=@n AND NUMERO_IDENTIFICACION=@c " &
                        "AND (FECHA_INICIO_INCAPACIDAD=@i OR FECHA_FIN_INCAPACIDAD=@f)",
                  {("@n", NIT), ("@c", cedula), ("@i", ini), ("@f", fin)}) Then Return "Posible existe"

        If Existe(conn, "SELECT COUNT(1) FROM RADICACIONES WHERE NO_RADICACION=@r AND NIT=@n",
                  {("@r", noRad), ("@n", NIT)}) Then Return "DUPLICADA"

        Return "OK"
    End Function

    Private Function Existe(conn As SqlConnection, sql As String, parametros() As (nombre As String, valor As String)) As Boolean
        Using cmd As New SqlCommand(sql, conn)
            For Each p In parametros
                cmd.Parameters.AddWithValue(p.nombre, p.valor)
            Next
            Return CInt(cmd.ExecuteScalar()) > 0
        End Using
    End Function

    Private Function FechaCausacion(fecha As Date) As Date
        If fecha.Month = 2 Then Return New Date(fecha.Year, 2, Date.DaysInMonth(fecha.Year, 2))
        Return New Date(fecha.Year, fecha.Month, 30)
    End Function

#End Region

#Region "Grid"

    Private Sub CargarGrid(fechaIni As Date, fechaFin As Date)
        Try
            Dim dt As New DataTable()
            Using cn As New SqlConnection(connSql)
                Using cmd As New SqlCommand(
                    "SELECT * FROM RADICACIONES_RESULTADO_CARGA " &
                    "WHERE CONVERT(DATE, FECHA_RECEPCION) BETWEEN @ini AND @fin AND NIT = @nit " &
                    "ORDER BY NO_RADICACION ASC", cn)
                    cmd.Parameters.AddWithValue("@ini", fechaIni.Date)
                    cmd.Parameters.AddWithValue("@fin", fechaFin.Date)
                    cmd.Parameters.AddWithValue("@nit", NIT)
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            GridView1.DataSource = dt
            GridView1.DataBind()
            Session("DatosGrid") = dt

            Dim hayDatos As Boolean = dt.Rows.Count > 0
            btnCargar.Visible = hayDatos AndAlso dt.Select("ESTADO_CARGA = 'OK'").Length > 0
            btnDescargarPdfs.Visible = hayDatos
            btnEliminar.Visible = hayDatos
            imgbttActualizar_Click.Visible = hayDatos
        Catch ex As Exception
            reportarError("Error al cargar el grid: " & ex.Message)
        End Try
    End Sub

    Protected Sub GridView1_PageIndexChanging(sender As Object, e As GridViewPageEventArgs) Handles GridView1.PageIndexChanging
        GridView1.PageIndex = e.NewPageIndex
        GridView1.DataSource = CType(Session("DatosGrid"), DataTable)
        GridView1.DataBind()
    End Sub

    Protected Sub GridView1_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView1.RowCommand
        Dim args As String() = e.CommandArgument.ToString().Split("|"c)
        Dim noRad As String = args(0).Trim()
        Dim numIdent As String = If(args.Length > 1, args(1).Trim(), "")

        If e.CommandName = "UnirPDF" Then
            Dim rowIndex As Integer = CType(CType(e.CommandSource, ImageButton).NamingContainer, GridViewRow).RowIndex
            Dim nitFila As String = GridView1.DataKeys(rowIndex).Values("NIT").ToString()
            DescargarPdf(numIdent, noRad, nitFila)

        ElseIf e.CommandName = "EditarRegistro" Then
            hfNoRadicacion.Value = noRad
            hfNumeroIdent.Value = numIdent

            Dim dt As New DataTable()
            Using cn As New SqlConnection(connSql)
                Using cmd As New SqlCommand(
                    "SELECT TOP 1 * FROM RADICACIONES_RESULTADO_CARGA " &
                    "WHERE NO_RADICACION=@r AND NUMERO_IDENTIFICACION=@i", cn)
                    cmd.Parameters.AddWithValue("@r", noRad)
                    cmd.Parameters.AddWithValue("@i", numIdent)
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using
            If dt.Rows.Count = 0 Then Return

            Dim row As DataRow = dt.Rows(0)
            txtNO_RADICACION.Text = row("NO_RADICACION").ToString()
            txtIDENTIFICACION.Text = row("NUMERO_IDENTIFICACION").ToString()
            txtModalNIT.Text = row("NIT").ToString()
            txtModalOBSERV.Text = row("OBSERV").ToString()
            txtModalDiagnostico.Text = row("DIAGNOSTICO").ToString()
            txtModalDias.Text = row("DIAS_INCAPACIDAD").ToString()
            txtFECCAU.Text = FormatoFecha(row("FECCAU"))
            txtModalFechaIni.Text = FormatoFecha(row("FECHA_INICIO_INCAPACIDAD"))
            txtModalFechaFin.Text = FormatoFecha(row("FECHA_FIN_INCAPACIDAD"))
            txtFECHA_RECEPCION.Text = FormatoFecha(row("FECHA_RECEPCION"))
            txtORIGEN_ENFERMEDAD.Text = row("ORIGEN_ENFERMEDAD").ToString()
            txtTIPO_CONTINGENCIA.Text = row("TIPO_CONTINGENCIA").ToString()
            txtTIPO_ATENCION.Text = row("TIPO_ATENCION").ToString()
            txtTRAMITE.Text = row("TRAMITE").ToString()

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal",
                "document.getElementById('modalEditar').classList.add('show');", True)
        End If
    End Sub

    Private Function FormatoFecha(valor As Object) As String
        Dim f As Date
        Return If(Date.TryParse(valor.ToString(), f), f.ToString("yyyy-MM-dd"), "")
    End Function

    Protected Sub btnActualizarModal_Click(sender As Object, e As EventArgs)
        Try
            If String.IsNullOrEmpty(hfNoRadicacion.Value) Then
                reportarError("No se encontró el registro a actualizar.")
                Return
            End If
            Using cn As New SqlConnection(connSql)
                Using cmd As New SqlCommand(
                    "UPDATE RADICACIONES_RESULTADO_CARGA SET " &
                    "FECHA_INICIO_INCAPACIDAD=@ini, FECHA_FIN_INCAPACIDAD=@fin, DIAS_INCAPACIDAD=@dias, " &
                    "DIAGNOSTICO=@diag, OBSERV=@obs " &
                    "WHERE NO_RADICACION=@r AND NUMERO_IDENTIFICACION=@i", cn)
                    cmd.Parameters.AddWithValue("@ini", txtModalFechaIni.Text)
                    cmd.Parameters.AddWithValue("@fin", txtModalFechaFin.Text)
                    cmd.Parameters.AddWithValue("@dias", txtModalDias.Text)
                    cmd.Parameters.AddWithValue("@diag", txtModalDiagnostico.Text)
                    cmd.Parameters.AddWithValue("@obs", txtModalOBSERV.Text)
                    cmd.Parameters.AddWithValue("@r", hfNoRadicacion.Value)
                    cmd.Parameters.AddWithValue("@i", hfNumeroIdent.Value)
                    cn.Open()
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            reportarExito("Registro actualizado correctamente.")
        Catch ex As Exception
            reportarError("Error al actualizar: " & ex.Message)
        End Try
    End Sub

#End Region

#Region "Cargar a RADICACIONES"

    Protected Sub btnCargar_Click(sender As Object, e As EventArgs)
        Try
            Dim cargados As New List(Of String)
            Dim fallidos As New List(Of String)

            For Each fila As GridViewRow In GridView1.Rows
                Dim chk = TryCast(fila.FindControl("chkSeleccionar"), CheckBox)
                If chk Is Nothing OrElse Not chk.Checked Then Continue For

                Dim keys = GridView1.DataKeys(fila.RowIndex).Values
                If keys("ESTADO_CARGA").ToString() <> "OK" Then Continue For

                Dim noRad As String = keys("NO_RADICACION").ToString()
                Dim nitFila As String = keys("NIT").ToString()
                Dim ident As String = keys("NUMERO_IDENTIFICACION").ToString()

                Try
                    CargarRadicacion(noRad, nitFila, ident)
                    cargados.Add($"{noRad} ({ident})")
                Catch ex As Exception
                    fallidos.Add($"{noRad} ({ident}) → {ex.Message}")
                    RegistrarLog(ex.Message, "ERROR", UsuarioActual(), "CargarRadicacion", noRad)
                End Try
            Next

            Dim fIni As Date
            If Not Date.TryParse(txtFecDesde.Text, fIni) Then
                reportarAdvertencia("Fecha Desde inválida.")
                Return
            End If
            Dim fFin As Date
            If Not Date.TryParse(txtFecHasta.Text, fFin) Then fFin = fIni
            CargarGrid(fIni, fFin)

            If cargados.Count > 0 Then reportarExito("Se cargaron correctamente: " & String.Join(", ", cargados))
            If fallidos.Count > 0 Then reportarError("Fallaron: " & String.Join("<br/>", fallidos))
        Catch ex As Exception
            reportarError("Error inesperado en btnCargar_Click: " & ex.Message)
        End Try
    End Sub

    ' Pasa un registro de RADICACIONES_RESULTADO_CARGA a RADICACIONES, todo en una sola transacción.
    Private Sub CargarRadicacion(noRad As String, nitFila As String, ident As String)
        Using cn As New SqlConnection(connSql)
            cn.Open()
            Using tx = cn.BeginTransaction()
                Try
                    Dim dt As New DataTable()
                    Using cmd As New SqlCommand(
                        "SELECT * FROM RADICACIONES_RESULTADO_CARGA " &
                        "WHERE NO_RADICACION=@r AND NIT=@n AND NUMERO_IDENTIFICACION=@i", cn, tx)
                        cmd.Parameters.AddWithValue("@r", noRad)
                        cmd.Parameters.AddWithValue("@n", nitFila)
                        cmd.Parameters.AddWithValue("@i", ident)
                        Using da As New SqlDataAdapter(cmd)
                            da.Fill(dt)
                        End Using
                    End Using
                    If dt.Rows.Count = 0 Then Throw New Exception("No existe en RESULTADO_CARGA")
                    Dim row As DataRow = dt.Rows(0)

                    Dim fRecep, fIni, fFin, fEmp, fCau As Date
                    If Not Date.TryParse(row("FECHA_RECEPCION").ToString(), fRecep) OrElse
                       Not Date.TryParse(row("FECHA_INICIO_INCAPACIDAD").ToString(), fIni) OrElse
                       Not Date.TryParse(row("FECHA_FIN_INCAPACIDAD").ToString(), fFin) OrElse
                       Not Date.TryParse(row("FECRECEMP").ToString(), fEmp) OrElse
                       Not Date.TryParse(row("FECCAU").ToString(), fCau) Then
                        Throw New Exception("Fechas inválidas")
                    End If

                    ' ¿Es prórroga? (incapacidad anterior con el mismo diagnóstico terminando ≤ 30 días antes)
                    Dim prorroga As String = "N"
                    Using cmd As New SqlCommand(
                        "SELECT TOP 1 FECHA_FIN_INCAPACIDAD FROM RADICACIONES " &
                        "WHERE NUMERO_IDENTIFICACION=@i AND NIT=@n AND DIAGNOSTICO=@d ORDER BY NO_RADICACION DESC", cn, tx)
                        cmd.Parameters.AddWithValue("@i", ident)
                        cmd.Parameters.AddWithValue("@n", nitFila)
                        cmd.Parameters.AddWithValue("@d", row("DIAGNOSTICO").ToString())
                        Dim o = cmd.ExecuteScalar()
                        Dim fPrev As Date
                        If o IsNot Nothing AndAlso Date.TryParse(o.ToString(), fPrev) Then
                            Dim dif As Integer = (fIni - fPrev).Days
                            If dif > 0 AndAlso dif + 1 <= 30 Then prorroga = "S"
                        End If
                    End Using

                    Dim numRad As String
                    Using cmd As New SqlCommand(
                        "INSERT INTO RADICACIONES " &
                        "(NO_RADICACION,NIT,NUMERO_IDENTIFICACION,FECHA_RECEPCION,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD," &
                        " DIAS_INCAPACIDAD,DIAGNOSTICO,ORIGEN_ENFERMEDAD,TIPO_CONTINGENCIA,TIPO_ATENCION,TRAMITE," &
                        " TOTAL_DOCUMENTOS_ENTREGADOS,ESTADO_INCAPACIDAD,FECRECEMP,PRORGA,OBSERV,TXTMEDNUMIDE,TXTMEDNOM," &
                        " TXTMEDRM,TXTMEDTELCTO,TXTNUMINCEPS,TIPLOT,CAUDEV,FLGREL,FECCAU,VALINC) " &
                        "VALUES (@noRad,@nit,@ident,@fRecep,@fIni,@fFin,@dias,@diag,@origen,@conting,@atenc,@tramite," &
                        " @totDocs,'1',@fEmp,@prorroga,@obs,@medId,@medNom,@medRm,@medTel,@numInc,'0','0',@flgrel,@fCau,@valinc); " &
                        "SELECT CAST(SCOPE_IDENTITY() AS VARCHAR(50));", cn, tx)
                        cmd.Parameters.AddWithValue("@noRad", noRad)
                        cmd.Parameters.AddWithValue("@nit", nitFila)
                        cmd.Parameters.AddWithValue("@ident", ident)
                        cmd.Parameters.AddWithValue("@fRecep", fRecep)
                        cmd.Parameters.AddWithValue("@fIni", fIni)
                        cmd.Parameters.AddWithValue("@fFin", fFin)
                        cmd.Parameters.AddWithValue("@dias", row("DIAS_INCAPACIDAD").ToString())
                        cmd.Parameters.AddWithValue("@diag", row("DIAGNOSTICO").ToString())
                        cmd.Parameters.AddWithValue("@origen", row("ORIGEN_ENFERMEDAD").ToString())
                        cmd.Parameters.AddWithValue("@conting", row("TIPO_CONTINGENCIA").ToString())
                        cmd.Parameters.AddWithValue("@atenc", row("TIPO_ATENCION").ToString())
                        cmd.Parameters.AddWithValue("@tramite", row("TRAMITE").ToString())
                        cmd.Parameters.AddWithValue("@totDocs", row("TOTAL_DOCUMENTOS_ENTREGADOS").ToString())
                        cmd.Parameters.AddWithValue("@fEmp", fEmp)
                        cmd.Parameters.AddWithValue("@prorroga", prorroga)
                        cmd.Parameters.AddWithValue("@obs", row("OBSERV").ToString())
                        cmd.Parameters.AddWithValue("@medId", row("TXTMEDNUMIDE").ToString())
                        cmd.Parameters.AddWithValue("@medNom", row("TXTMEDNOM").ToString())
                        cmd.Parameters.AddWithValue("@medRm", row("TXTMEDRM").ToString())
                        cmd.Parameters.AddWithValue("@medTel", row("TXTMEDTELCTO").ToString())
                        cmd.Parameters.AddWithValue("@numInc", row("TXTNUMINCEPS").ToString())
                        cmd.Parameters.AddWithValue("@flgrel", row("FLGREL").ToString())
                        cmd.Parameters.AddWithValue("@fCau", fCau)
                        cmd.Parameters.AddWithValue("@valinc", row("VALINC").ToString())
                        numRad = cmd.ExecuteScalar().ToString()
                    End Using

                    Using cmd As New SqlCommand(
                        "INSERT INTO RADICACIONES_DOCUMENTOS_ANEXOS (NO_RADICACION, DOCUMENTO_ANEXO) VALUES (@n, @d)", cn, tx)
                        cmd.Parameters.AddWithValue("@n", numRad)
                        cmd.Parameters.AddWithValue("@d", row("TOTAL_DOCUMENTOS_ENTREGADOS").ToString())
                        cmd.ExecuteNonQuery()
                    End Using

                    Using cmd As New SqlCommand(
                        "INSERT INTO RTAEPS (NUMLOTE,NUMRAD,NUMDIAREC,ULTNUMDIAREC,FECCOB,FECPAG) " &
                        "VALUES (@n, @n, '0', '0', NULL, NULL)", cn, tx)
                        cmd.Parameters.AddWithValue("@n", numRad)
                        cmd.ExecuteNonQuery()
                    End Using

                    Using cmd As New SqlCommand(
                        "DELETE FROM RADICACIONES_RESULTADO_CARGA " &
                        "WHERE NO_RADICACION=@r AND NUMERO_IDENTIFICACION=@i AND ESTADO_CARGA='OK' AND DIAGNOSTICO=@d", cn, tx)
                        cmd.Parameters.AddWithValue("@r", noRad)
                        cmd.Parameters.AddWithValue("@i", ident)
                        cmd.Parameters.AddWithValue("@d", row("DIAGNOSTICO").ToString())
                        cmd.ExecuteNonQuery()
                    End Using

                    tx.Commit()

                    ' Fuera de la transacción: usa su propia conexión
                    mdIncap.ActualizarFecRtaeps(numRad)
                Catch
                    tx.Rollback()
                    Throw
                End Try
            End Using
        End Using
    End Sub

#End Region

#Region "Eliminar / Actualizar estado"

    Protected Sub btnEliminar_Click(sender As Object, e As EventArgs) Handles btnEliminar.Click
        Try
            Dim eliminados As Integer = 0
            Dim errores As New List(Of String)

            For Each fila As GridViewRow In GridView1.Rows
                Dim chk = TryCast(fila.FindControl("chkSeleccionar"), CheckBox)
                If chk Is Nothing OrElse Not chk.Checked Then Continue For

                Dim keys = GridView1.DataKeys(fila.RowIndex).Values
                Dim noRad As String = keys("NO_RADICACION").ToString().Trim()
                Dim ident As String = keys("NUMERO_IDENTIFICACION").ToString().Trim()
                Try
                    Dim ps As New List(Of SqlParameter) From {
                        New SqlParameter("@NoRadicacion", noRad),
                        New SqlParameter("@NumeroIdentificacion", ident),
                        New SqlParameter("@NIT", keys("NIT").ToString().Trim()),
                        New SqlParameter("@Usuario", UsuarioActual())
                    }
                    Dim ds = cls.EjecutarSPConResultado("SP_EliminarRegistroCarga", ps)
                    If ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 AndAlso CBool(ds.Tables(0).Rows(0)("Exito")) Then
                        eliminados += 1
                    Else
                        errores.Add($"{noRad} ({ident}) - {If(ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0, ds.Tables(0).Rows(0)("Mensaje").ToString(), "Sin respuesta del SP")}")
                    End If
                Catch ex As Exception
                    errores.Add($"{noRad} ({ident}) - {ex.Message}")
                    RegistrarLog(ex.Message, "ERROR", UsuarioActual(), "EliminarRegistro", noRad)
                End Try
            Next

            If eliminados = 0 AndAlso errores.Count = 0 Then
                reportarAdvertencia("No hay registros seleccionados para eliminar.")
                Return
            End If

            Dim fIni As Date
            If Date.TryParse(txtFecDesde.Text, fIni) Then
                Dim fFin As Date
                If Not Date.TryParse(txtFecHasta.Text, fFin) Then fFin = fIni
                CargarGrid(fIni, fFin)
            End If

            If errores.Count > 0 Then
                reportarAdvertencia($"{eliminados} eliminado(s).<br/>Errores:<br/>" & String.Join("<br/>", errores))
            Else
                reportarExito($"{eliminados} registro(s) eliminado(s) correctamente.")
            End If
        Catch ex As Exception
            reportarError("Error al eliminar registros: " & ex.Message)
        End Try
    End Sub

    ' Revalida un registro "Empleado no existe": si el empleado ya fue creado, pasa a OK.
    Protected Sub btnActualizar_Click(sender As Object, e As EventArgs) Handles imgbttActualizar_Click.Click
        Try
            Dim noRad As String = "", ident As String = "", nitFila As String = ""
            For Each fila As GridViewRow In GridView1.Rows
                Dim chk = TryCast(fila.FindControl("chkSeleccionar"), CheckBox)
                If chk IsNot Nothing AndAlso chk.Checked Then
                    Dim keys = GridView1.DataKeys(fila.RowIndex).Values
                    noRad = keys("NO_RADICACION").ToString().Trim()
                    ident = keys("NUMERO_IDENTIFICACION").ToString().Trim()
                    nitFila = keys("NIT").ToString().Trim()
                    Exit For
                End If
            Next
            If noRad = "" Then
                reportarAdvertencia("Debe seleccionar un registro para actualizar.")
                Return
            End If

            Using cn As New SqlConnection(connSql)
                cn.Open()
                Dim estado As String
                Using cmd As New SqlCommand(
                    "SELECT ESTADO_CARGA FROM RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION=@r AND NUMERO_IDENTIFICACION=@i", cn)
                    cmd.Parameters.AddWithValue("@r", noRad)
                    cmd.Parameters.AddWithValue("@i", ident)
                    Dim o = cmd.ExecuteScalar()
                    If o Is Nothing Then
                        reportarError("No se encontró la radicación.")
                        Return
                    End If
                    estado = o.ToString()
                End Using

                If Not estado.Equals("Empleado no existe", StringComparison.OrdinalIgnoreCase) Then
                    reportarAdvertencia($"El registro tiene estado '{estado}'. Solo se actualizan los 'Empleado no existe'.")
                    Return
                End If

                If Not Existe(cn, "SELECT COUNT(1) FROM EMPLEADO WHERE NUMERO_IDENTIFICACION=@c AND NIT_EMPRESA=@n",
                              {("@c", ident), ("@n", nitFila)}) Then
                    reportarAdvertencia($"El empleado {ident} aún no existe en el sistema.")
                    Return
                End If

                Using cmd As New SqlCommand(
                    "UPDATE RADICACIONES_RESULTADO_CARGA SET ESTADO_CARGA='OK' " &
                    "WHERE NO_RADICACION=@r AND NUMERO_IDENTIFICACION=@i", cn)
                    cmd.Parameters.AddWithValue("@r", noRad)
                    cmd.Parameters.AddWithValue("@i", ident)
                    cmd.ExecuteNonQuery()
                End Using
            End Using

            reportarExito($"Empleado encontrado. Estado actualizado a OK para la radicación {noRad}.")
            Dim fIni As Date
            If Date.TryParse(txtFecDesde.Text, fIni) Then
                Dim fFin As Date
                If Not Date.TryParse(txtFecHasta.Text, fFin) Then fFin = fIni
                CargarGrid(fIni, fFin)
            End If
        Catch ex As Exception
            reportarError("Error al actualizar estado: " & ex.Message)
            RegistrarLog(ex.Message, "ERROR", UsuarioActual(), "ActualizarEstado", "")
        End Try
    End Sub

#End Region

#Region "Botones de corrección (redirigen a otras pantallas)"

    Private Function CodigoEmpresa(nitFila As String) As String
        Using cn As New SqlConnection(connSql)
            Using cmd As New SqlCommand("SELECT CODEMP FROM EMPRESAS WHERE NIT=@n", cn)
                cmd.Parameters.AddWithValue("@n", nitFila)
                cn.Open()
                Dim o = cmd.ExecuteScalar()
                Return If(o Is Nothing, "", o.ToString().Trim())
            End Using
        End Using
    End Function

    Private Function FilaDelBoton(sender As Object) As GridViewRow
        Return DirectCast(DirectCast(DirectCast(sender, ImageButton).Parent, TableCell).Parent, GridViewRow)
    End Function

    Protected Sub imgbttCrearUsuario_Click(sender As Object, e As ImageClickEventArgs)
        Try
            Dim keys = GridView1.DataKeys(FilaDelBoton(sender).RowIndex).Values
            Dim estado As String = keys("ESTADO_CARGA").ToString().Trim()
            If Not estado.Equals("Empleado no existe", StringComparison.OrdinalIgnoreCase) Then
                reportarAdvertencia($"El registro tiene estado '{estado}'. Solo aplica para 'Empleado no existe'.")
                Return
            End If
            Dim nitFila As String = keys("NIT").ToString().Trim()
            Session("cc") = keys("NUMERO_IDENTIFICACION").ToString().Trim()
            Session("nit") = nitFila
            Session("empresa") = CodigoEmpresa(nitFila)
            Response.Redirect("~/RegistrarEmpleados.aspx?cargaIncap=DesdeGestor", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub imgbttValidaPosibleExiste_Click(sender As Object, e As ImageClickEventArgs)
        Try
            Dim keys = GridView1.DataKeys(FilaDelBoton(sender).RowIndex).Values
            Dim estado As String = keys("ESTADO_CARGA").ToString().Trim()
            If Not estado.Equals("Posible existe", StringComparison.OrdinalIgnoreCase) Then
                reportarAdvertencia($"El registro tiene estado '{estado}'. Solo aplica para 'Posible existe'.")
                Return
            End If
            Dim fIni As Date
            Dim fecIni As String = keys("FECHA_INICIO_INCAPACIDAD").ToString().Trim()
            If Date.TryParse(fecIni, fIni) Then fecIni = fIni.ToString("dd/MM/yyyy")

            Session("empresa") = CodigoEmpresa(keys("NIT").ToString().Trim())
            Session("id") = keys("ID").ToString().Trim()
            Session("cc") = keys("NUMERO_IDENTIFICACION").ToString().Trim()
            Session("fecIni") = fecIni
            Session("diasInc") = keys("DIAS_INCAPACIDAD").ToString().Trim()
            Session("diagnos") = keys("DIAGNOSTICO").ToString().Trim()
            Response.Redirect("~/RegistrarValPosibleExiste.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub imgbttCrearFechas_Click(sender As Object, e As ImageClickEventArgs)
        Try
            Dim keys = GridView1.DataKeys(FilaDelBoton(sender).RowIndex).Values
            If keys("ESTADO_CARGA").ToString().Trim() <> "Dias incorrectos" Then Return
            Session("empresa") = CodigoEmpresa(keys("NIT").ToString().Trim())
            Session("id") = keys("ID").ToString().Trim()
            Session("noRadicado") = keys("NO_RADICACION").ToString().Trim()
            Response.Redirect("~/RegistrarCorrecFechas.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub imgbttCrearDiagnostico_Click(sender As Object, e As ImageClickEventArgs)
        Try
            Dim keys = GridView1.DataKeys(FilaDelBoton(sender).RowIndex).Values
            If keys("ESTADO_CARGA").ToString().Trim() <> "Diagnostico no existe" Then Return
            Session("empresa") = CodigoEmpresa(keys("NIT").ToString().Trim())
            Session("numeroRadicado") = keys("NO_RADICACION").ToString().Trim()
            Response.Redirect("~/RegistrarAjusteDiagnostico.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub imgbttCrearAusencia_Click(sender As Object, e As ImageClickEventArgs)
        Try
            Dim keys = GridView1.DataKeys(FilaDelBoton(sender).RowIndex).Values
            Dim estado As String = keys("ESTADO_CARGA").ToString().Trim()
            Session("empresa") = CodigoEmpresa(keys("NIT").ToString().Trim())
            Session("estadoCarga") = estado
            Session("numRadicado") = keys("NO_RADICACION").ToString().Trim()
            Session("numIdent") = keys("NUMERO_IDENTIFICACION").ToString().Trim()
            If estado = "origenIncon" OrElse estado = "contingenciaIncon" OrElse
               estado = "atencionIncon" OrElse estado = "tramiteIncon" Then
                Response.Redirect("~/RegistrarTipoAusencia.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region

#Region "Descarga de PDFs"

    ' Descarga un PDF individual (desbloqueado) desde Azure.
    Private Sub DescargarPdf(numeroIdent As String, numRadicacion As String, nitFila As String)
        Dim fecha As Date
        If Not Date.TryParse(txtFecDesde.Text, fecha) Then
            reportarError("Fecha inválida. Verifique el campo Fecha Desde.")
            Return
        End If

        Dim bytes As Byte() = Nothing
        Dim nombre As String = Nothing
        Try
            bytes = ObtenerPdfAzure(nitFila, fecha.ToString("yyyyMMdd"), numeroIdent.Trim(), numRadicacion.Trim(), nombre)
        Catch ex As Exception
            reportarError("Error descargando PDF: " & ex.Message)
            RegistrarLog(ex.Message, "ERROR", UsuarioActual(), "DescargarPDF", numRadicacion)
            Return
        End Try
        If bytes Is Nothing Then
            reportarError($"No se encontró ningún PDF para {numeroIdent} / {numRadicacion}.")
            Return
        End If

        Response.Clear()
        Response.ContentType = "application/pdf"
        Response.AddHeader("Content-Disposition", $"attachment; filename={nombre}")
        Response.BinaryWrite(bytes)
        Response.Flush()
        Response.End()
    End Sub

    ' Busca {numRadicacion}.pdf; si no existe, toma el primer PDF de la carpeta. Devuelve el PDF desbloqueado.
    Private Function ObtenerPdfAzure(nitFila As String, fechaCarpeta As String, numeroIdent As String,
                                     numRadicacion As String, ByRef nombreArchivo As String) As Byte()
        Dim share As New ShareClient(connAzure, SHARE_NAME)
        Dim dir = share.GetDirectoryClient($"PROCESOS_RADICACION/{nitFila}/{fechaCarpeta}/{numeroIdent}")
        If Not dir.Exists().Value Then Return Nothing

        nombreArchivo = $"{numRadicacion}.pdf"
        If Not dir.GetFileClient(nombreArchivo).Exists().Value Then
            nombreArchivo = Nothing
            For Each item As ShareFileItem In dir.GetFilesAndDirectories()
                If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                    nombreArchivo = item.Name
                    Exit For
                End If
            Next
            If nombreArchivo Is Nothing Then Return Nothing
        End If

        Using ms As New MemoryStream()
            dir.GetFileClient(nombreArchivo).Download().Value.Content.CopyTo(ms)
            Return DesbloquearPdf(ms.ToArray(), numeroIdent, nombreArchivo)
        End Using
    End Function

    ' Descarga un ZIP con todos los PDFs de la fecha seleccionada, uno por radicado.
    Protected Sub btnDescargarPdfs_Click(sender As Object, e As EventArgs) Handles btnDescargarPdfs.Click
        Dim carpetaBase As String = Nothing
        Dim zipPath As String = Nothing
        Try
            Dim fecha As Date
            If Not Date.TryParse(txtFecDesde.Text, fecha) Then
                reportarAdvertencia("Fecha Desde inválida.")
                Return
            End If
            Dim fechaCarpeta As String = fecha.ToString("yyyyMMdd")

            Dim temp As String = Server.MapPath("~/TempPdfs/")
            Directory.CreateDirectory(temp)
            carpetaBase = Path.Combine(temp, fecha.ToString("yyyy-MM-dd"))
            If Directory.Exists(carpetaBase) Then Directory.Delete(carpetaBase, True)
            Directory.CreateDirectory(carpetaBase)

            Dim registros As New List(Of (rad As String, ident As String, nit As String))
            Using cn As New SqlConnection(connSql)
                Using cmd As New SqlCommand(
                    "SELECT NO_RADICACION, NUMERO_IDENTIFICACION, NIT FROM RADICACIONES_RESULTADO_CARGA " &
                    "WHERE CAST(FECHA_RECEPCION AS DATE) = @fecha", cn)
                    cmd.Parameters.AddWithValue("@fecha", fecha.Date)
                    cn.Open()
                    Using rdr = cmd.ExecuteReader()
                        While rdr.Read()
                            registros.Add((rdr("NO_RADICACION").ToString().Trim(),
                                           rdr("NUMERO_IDENTIFICACION").ToString().Trim(),
                                           rdr("NIT").ToString().Trim()))
                        End While
                    End Using
                End Using
            End Using

            Dim total As Integer = 0
            Dim errores As New List(Of String)
            For Each r In registros
                Try
                    Dim nombre As String = Nothing
                    Dim bytes = ObtenerPdfAzure(r.nit, fechaCarpeta, r.ident, r.rad, nombre)
                    If bytes Is Nothing Then
                        errores.Add($"Sin PDF para {r.rad} ({r.ident})")
                        Continue For
                    End If
                    Dim carpetaIdent As String = Path.Combine(carpetaBase, r.ident)
                    Directory.CreateDirectory(carpetaIdent)
                    File.WriteAllBytes(Path.Combine(carpetaIdent, $"{r.rad}.pdf"), bytes)
                    total += 1
                Catch ex As Exception
                    errores.Add($"{r.rad} ({r.ident}): {ex.Message}")
                End Try
            Next

            If errores.Count > 0 Then
                RegistrarLog(String.Join("; ", errores), "WARNING", UsuarioActual(), "DescargarPdfs", "")
            End If
            If total = 0 Then
                reportarError("No se pudo procesar ningún PDF.<br/>" & String.Join("<br/>", errores))
                Return
            End If

            zipPath = carpetaBase & ".zip"
            If File.Exists(zipPath) Then File.Delete(zipPath)
            ZipFile.CreateFromDirectory(carpetaBase, zipPath)

            ' Se lee a memoria para poder limpiar los temporales ANTES de Response.End
            Dim zipBytes As Byte() = File.ReadAllBytes(zipPath)
            Try
                Directory.Delete(carpetaBase, True)
                File.Delete(zipPath)
            Catch
            End Try

            Response.Clear()
            Response.ContentType = "application/zip"
            Response.AddHeader("Content-Disposition", $"attachment; filename={fechaCarpeta}.zip")
            Response.BinaryWrite(zipBytes)
            Response.Flush()
            Response.End()
        Catch ex As Threading.ThreadAbortException
            ' Normal tras Response.End
        Catch ex As Exception
            reportarError("Error general: " & ex.Message)
            RegistrarLog(ex.ToString(), "ERROR", UsuarioActual(), "DescargarPdfs", "")
        End Try
    End Sub

    ' Intenta abrir el PDF tal cual; si está cifrado lo descifra usando la cédula como contraseña.
    Private Function DesbloquearPdf(pdfBytes As Byte(), password As String, nombreArchivo As String) As Byte()
        ' 1) ¿Ya está abierto?
        Try
            Using ms As New MemoryStream(pdfBytes)
                Using doc As New iText.Kernel.Pdf.PdfDocument(New iText.Kernel.Pdf.PdfReader(ms))
                    If Not doc.GetReader().IsEncrypted() Then Return pdfBytes
                End Using
            End Using
        Catch
        End Try

        ' 2) iText con contraseña
        Try
            Using msIn As New MemoryStream(pdfBytes)
                Dim props As New iText.Kernel.Pdf.ReaderProperties()
                props.SetPassword(System.Text.Encoding.UTF8.GetBytes(password))
                Using msOut As New MemoryStream()
                    Dim writer As New iText.Kernel.Pdf.PdfWriter(msOut)
                    writer.SetCloseStream(False)
                    Using doc As New iText.Kernel.Pdf.PdfDocument(New iText.Kernel.Pdf.PdfReader(msIn, props), writer)
                    End Using
                    Return msOut.ToArray()
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"iText falló para {nombreArchivo}: {ex.Message}", "WARNING", UsuarioActual(), "DesbloquearPDF", password)
        End Try

        ' 3) PdfSharp con contraseña
        Try
            Using msIn As New MemoryStream(pdfBytes)
                Dim input = PdfSharp.Pdf.IO.PdfReader.Open(msIn, password, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                Dim output As New PdfSharp.Pdf.PdfDocument()
                For i = 0 To input.PageCount - 1
                    output.AddPage(input.Pages(i))
                Next
                Using msOut As New MemoryStream()
                    output.Save(msOut, False)
                    Return msOut.ToArray()
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"PdfSharp falló para {nombreArchivo}: {ex.Message}", "WARNING", UsuarioActual(), "DesbloquearPDF", password)
        End Try

        Throw New Exception($"No se pudo desbloquear {nombreArchivo}: contraseña incorrecta o PDF corrupto")
    End Function

#End Region

#Region "Log y mensajes"

    Private Function UsuarioActual() As String
        Return If(Session("usuario") Is Nothing, "SISTEMA", Session("usuario").ToString())
    End Function

    Private Sub RegistrarLog(mensaje As String, nivel As String, usuario As String, proceso As String, identificador As String)
        Try
            Dim ps As New List(Of SqlParameter) From {
                New SqlParameter("@mensaje", mensaje),
                New SqlParameter("@nivel", nivel),
                New SqlParameter("@usuario", usuario),
                New SqlParameter("@proceso", proceso),
                New SqlParameter("@identificador", identificador)
            }
            cls.EjecutarConParametros(
                "INSERT INTO logs (log_message, Nivel, USUARIO, PROCESO, IDENTIFICADOR, Fecha) " &
                "VALUES (@mensaje, @nivel, @usuario, @proceso, @identificador, GETDATE())", ps)
        Catch
        End Try
    End Sub

    Private Sub OcultarMensajes()
        imgError.Visible = False : lblError.Visible = False
        imgAdvertencia.Visible = False : lblAdvertencia.Visible = False
        imgExito.Visible = False : lblExito.Visible = False
    End Sub

    Private Sub reportarError(mensaje As String)
        lblError.Text = mensaje : lblError.Visible = True : imgError.Visible = True
    End Sub

    Private Sub reportarAdvertencia(mensaje As String)
        lblAdvertencia.Text = mensaje : lblAdvertencia.Visible = True : imgAdvertencia.Visible = True
    End Sub

    Private Sub reportarExito(mensaje As String)
        lblExito.Text = mensaje.Replace(vbCrLf, "<br/>").Replace(vbLf, "<br/>")
        lblExito.Visible = True : imgExito.Visible = True
    End Sub

#End Region

End Class