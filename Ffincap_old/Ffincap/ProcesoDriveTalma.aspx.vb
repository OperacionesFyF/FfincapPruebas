Imports System.Data.SqlClient
Imports System.Diagnostics
Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.IO
Imports System.IO.Compression
Imports System.Net
Imports System.Text.RegularExpressions
Imports System.Threading
Imports System.Threading.Tasks
Imports Azure
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports Newtonsoft.Json.Linq
Imports OpenQA.Selenium
Imports OpenQA.Selenium.Chrome
Imports OpenQA.Selenium.Support.UI
Imports PdfSharp.Drawing

Public Class ProcesoDriveTalma
    Inherits System.Web.UI.Page

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim mdIncap As New ModelIncapacidad

    Private ReadOnly databaseO As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
    Private ReadOnly connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private Const shareName As String = "soportes"

    ' ───────────────────────── CONSTANTES ─────────────────────────
    Private Const NIT_TALMA As String = "800139545"
    Private Const MAX_NIVEL As Integer = 10
    Private Const TIMEOUT_LOGIN_SEGUNDOS As Integer = 300

    Private Const API_URL_LOCAL As String = "http://localhost:8000/incapacidad/procesar-talma"

    Private ReadOnly SHAREPOINT_URL As String = "https://talmamail-my.sharepoint.com/personal/julieth_araque_talma_com_co/Documents/SOPORTES%20INCAPACIDADES%202026?e=5%3a7Ovc4P&at=9"
    Private Const SP_BASE As String = "https://talmamail-my.sharepoint.com/personal/julieth_araque_talma_com_co"
    Private Const SP_API As String =
        "https://talmamail-my.sharepoint.com/personal/julieth_araque_talma_com_co" &
        "/_api/web/GetFolderByServerRelativeUrl('{0}')/Files?$select=Name,TimeLastModified,ServerRelativeUrl&$filter=Name+ne+''&$top=1000"
    Private Const SP_FOLDERS_API As String =
        "https://talmamail-my.sharepoint.com/personal/julieth_araque_talma_com_co" &
        "/_api/web/GetFolderByServerRelativeUrl('{0}')/Folders?$select=Name,ServerRelativeUrl&$top=500"

    ' ───────────────────────── ESTADO ─────────────────────────
    Private _cookieHeader As String = ""
    Private _httpClient As Net.Http.HttpClient = Nothing
    Private _driver As ChromeDriver
    Private _usuario As String = "SISTEMA"
    Private ReadOnly _archivosDescargados As New List(Of String)
    Private ReadOnly _errores As New List(Of String)

    Private Shared ReadOnly _apiClient As New Net.Http.HttpClient() With {.Timeout = TimeSpan.FromSeconds(330)}
    Private Shared ReadOnly _apiSemaforo As New SemaphoreSlim(3)

    Private Shared ReadOnly EXT_IMAGEN As String() = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff"}
    Private Shared ReadOnly EXT_TEXTO As String() = {".txt", ".csv", ".html", ".htm"}
    Private Shared ReadOnly EXT_OFFICE As String() = {".doc", ".xls", ".xlsx", ".ppt", ".pptx", ".odt", ".ods", ".rtf"}

    Private Shared ReadOnly RX_EXCLUIR_TALMA As New Regex(
        "LICENCIA\s+REMUNERADA|" &
        "\bLUTO\b|" &
        "FALLECIMIENTO|" &
        "PERMISO\s+(?:DE\s+)?ACOMPA[ÑN]AMIENTO",
        RegexOptions.IgnoreCase Or RegexOptions.CultureInvariant)


    Private Function Q(s As String) As String
        Return If(s, "").Replace("'", "''")
    End Function

    Private Function EsEstado(actual As String, esperado As String) As Boolean
        Return String.Equals((If(actual, "")).Trim(), esperado, StringComparison.OrdinalIgnoreCase)
    End Function

    Private Function ApiUrl() As String
        Dim u As String = ConfigurationManager.AppSettings("ApiIncapacidadUrl")
        If String.IsNullOrWhiteSpace(u) Then Return API_URL_LOCAL
        If u.Trim().EndsWith("/procesar-quala", StringComparison.OrdinalIgnoreCase) Then
            Return u.Trim().Substring(0, u.Trim().Length - "/procesar-quala".Length) & "/procesar-talma"
        End If
        Return u.Trim()
    End Function

    Private Sub AddError(msg As String)
        SyncLock _errores
            _errores.Add(msg)
        End SyncLock
    End Sub

    Private Function NoRadicacion(cedula As String, fechaInicio As Date) As String
        Dim ultimos4 As String = If(cedula.Length >= 4, cedula.Substring(cedula.Length - 4), cedula).TrimStart("0"c)
        If String.IsNullOrEmpty(ultimos4) Then ultimos4 = "0"
        Return ultimos4 & fechaInicio.ToString("ddMMyy")
    End Function

    Private Function ObtenerFechaFECCAUSai(fecha As Date) As Date
        If fecha.Month = 2 Then Return New Date(fecha.Year, 2, Date.DaysInMonth(fecha.Year, 2))
        Return New Date(fecha.Year, fecha.Month, 30)
    End Function

    Private Function SanitizarNombreArchivo(nombreOriginal As String) As String
        Dim invalidos As Char() = {"/"c, "\"c, ":"c, "*"c, "?"c, """"c, "<"c, ">"c, "|"c,
                                   "á"c, "é"c, "í"c, "ó"c, "ú"c, "ñ"c, "Á"c, "É"c, "Í"c, "Ó"c, "Ú"c, "Ñ"c}
        Dim r As String = nombreOriginal
        For Each c In invalidos
            r = r.Replace(c, "_"c)
        Next
        While r.Contains("  ")
            r = r.Replace("  ", " ")
        End While
        If r.Length > 200 Then r = r.Substring(0, 200)
        Return r
    End Function

    Private Sub MostrarBotones()
        btnCargar.Visible = True
        btnAzure.Visible = True
        btnDescargarPendientes.Visible = True
        btnDescargarCarpetaAzure.Visible = True
        imgbttActualizar_Click.Visible = True
        btnEliminar.Visible = True
    End Sub

    Private Sub RegistrarLog(mensaje As String, nivel As String, usuario As String, proceso As String, identificador As String)
        Try
            Dim sqlLog As String = "INSERT INTO logs (log_message, Nivel, USUARIO, PROCESO, IDENTIFICADOR, Fecha) VALUES (@mensaje, @nivel, @usuario, @proceso, @identificador, GETDATE())"
            Dim p As New List(Of SqlParameter) From {
                New SqlParameter("@mensaje", If(mensaje, "")),
                New SqlParameter("@nivel", nivel),
                New SqlParameter("@usuario", If(usuario, "")),
                New SqlParameter("@proceso", proceso),
                New SqlParameter("@identificador", If(identificador, ""))
            }
            cls.EjecutarConParametros(sqlLog, p)
        Catch
        End Try
    End Sub

    Private Function EsDocumentoExcluidoTalma(nombreArchivo As String, bytes As Byte()) As Boolean

        If RX_EXCLUIR_TALMA.IsMatch(nombreArchivo) Then Return True


        Try
            If EsPdf(bytes) Then
                Using ms As New MemoryStream(bytes)
                    Using doc As New iText.Kernel.Pdf.PdfDocument(New iText.Kernel.Pdf.PdfReader(ms))
                        Dim sb As New System.Text.StringBuilder()
                        For i As Integer = 1 To doc.GetNumberOfPages()
                            sb.AppendLine(iText.Kernel.Pdf.Canvas.Parser.PdfTextExtractor.GetTextFromPage(doc.GetPage(i)))
                        Next
                        If RX_EXCLUIR_TALMA.IsMatch(sb.ToString()) Then Return True
                    End Using
                End Using
            ElseIf EXT_TEXTO.Contains(Path.GetExtension(nombreArchivo).ToLowerInvariant()) Then
                Dim txt As String = System.Text.Encoding.UTF8.GetString(bytes)
                If RX_EXCLUIR_TALMA.IsMatch(txt) Then Return True
            End If
        Catch

        End Try
        Return False
    End Function


    Private Sub OcultarMensajes()
        imgError.Visible = False : lblError.Visible = False
        imgAdvertencia.Visible = False : lblAdvertencia.Visible = False
        imgExito.Visible = False : lblExito.Visible = False
    End Sub
    Private Sub MostrarError(mensaje As String)
        imgError.Visible = True : lblError.Text = mensaje : lblError.Visible = True
    End Sub
    Private Sub MostrarAdvertencia(mensaje As String)
        imgAdvertencia.Visible = True : lblAdvertencia.Text = mensaje : lblAdvertencia.Visible = True
    End Sub
    Private Sub MostrarExito(mensaje As String)
        imgExito.Visible = True
        lblExito.Text = mensaje.Replace(vbCrLf, "<br/>").Replace(vbLf, "<br/>")
        lblExito.Visible = True
    End Sub
    Private Sub reportarError(m As String)
        MostrarError(m)
    End Sub
    Private Sub reportarExito(m As String)
        MostrarExito(m)
    End Sub
    Private Sub reportarAdvertencia(m As String)
        MostrarAdvertencia(m)
    End Sub


    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Session("usuario") IsNot Nothing Then _usuario = Session("usuario").ToString()
        If Not IsPostBack Then
            OcultarMensajes()
            If Request.QueryString("desde") = "RegistrarEmpleados" Then
                If Session("fechaDesde") IsNot Nothing Then txtFecDesde.Text = Session("fechaDesde").ToString()
                If Session("fechaHasta") IsNot Nothing Then txtFecHasta.Text = Session("fechaHasta").ToString()
                Dim fechaIni As Date, fechaFin As Date
                If Date.TryParse(txtFecDesde.Text, fechaIni) Then
                    If Not Date.TryParse(txtFecHasta.Text, fechaFin) Then fechaFin = fechaIni
                    CargarGridFormularios(fechaIni, fechaFin, NIT_TALMA)
                    MostrarBotones()
                End If
            End If
        End If
    End Sub

    Protected Sub btnDescargarBD_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarBD.Click
        Try
            Dim fechaIni As Date, fechaFin As Date
            If Not Date.TryParse(txtFecDesde.Text, fechaIni) Then
                MostrarAdvertencia("Debe ingresar una fecha válida para consultar.")
                Return
            End If
            If Not Date.TryParse(txtFecHasta.Text, fechaFin) Then fechaFin = fechaIni

            Dim existe As Integer = 0
            Using conn As New SqlConnection(databaseO)
                conn.Open()
                Using cmd As New SqlCommand("SELECT COUNT(*) FROM RADICACIONES_RESULTADO_CARGA WHERE CONVERT(DATE, FECHA_RECEPCION) = @f AND NIT = @nit", conn)
                    cmd.Parameters.AddWithValue("@f", fechaIni.Date)
                    cmd.Parameters.AddWithValue("@nit", NIT_TALMA)
                    existe = CInt(cmd.ExecuteScalar())
                End Using
            End Using

            If existe > 0 Then
                CargarGridFormularios(fechaIni, fechaFin, NIT_TALMA)
                MostrarBotones()
            Else
                procesoTalma()
            End If
        Catch ex As Exception
            MostrarAdvertencia("Error al consultar: " & ex.Message)
        End Try
    End Sub

    Private Sub BindGrid()
        GridView1.DataSource = CType(Session("DatosGrid"), DataTable)
        GridView1.DataBind()
    End Sub

    Protected Sub GridView1_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs) Handles GridView1.PageIndexChanging
        GridView1.PageIndex = e.NewPageIndex
        BindGrid()
    End Sub

    Private Sub CargarGridFormularios(ByVal fechaIni As Date, ByVal fechaFin As Date, ByVal nit As String)
        Try
            Dim dt As New DataTable()
            Using cn As New SqlConnection(databaseO)
                Dim q As String = "
                    SELECT ID, NO_RADICACION, NIT, NUMERO_IDENTIFICACION, ESTADO_CARGA,
                           FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD,
                           DIAGNOSTICO, OBSERV, FECCAU, FECHA_RECEPCION,
                           ORIGEN_ENFERMEDAD, FECRECEMP, TIPO_CONTINGENCIA, TIPO_ATENCION, TRAMITE
                    FROM RADICACIONES_RESULTADO_CARGA
                    WHERE CONVERT(DATE, FECHA_RECEPCION) BETWEEN @FechaIni AND @FechaFin AND NIT = @NIT
                    ORDER BY NO_RADICACION ASC"
                Using cmd As New SqlCommand(q, cn)
                    cmd.Parameters.AddWithValue("@FechaIni", fechaIni.Date)
                    cmd.Parameters.AddWithValue("@FechaFin", fechaFin.Date)
                    cmd.Parameters.AddWithValue("@NIT", nit)
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using
            If GridView1.DataKeyNames Is Nothing OrElse GridView1.DataKeyNames.Length = 0 Then
                GridView1.DataKeyNames = New String() {"ID", "NO_RADICACION", "NUMERO_IDENTIFICACION", "NIT", "ESTADO_CARGA"}
            End If
            GridView1.DataSource = dt
            GridView1.DataBind()
            Session("DatosGrid") = dt
        Catch ex As Exception
            reportarError("Error al cargar el Grid de formularios: " & ex.Message)
        End Try
    End Sub

    Protected Sub GridView1_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles GridView1.RowCommand
        If e.CommandName <> "UnirPDF" AndAlso e.CommandName <> "EditarRegistro" Then Return

        Dim rowIndex As Integer = CType(CType(e.CommandSource, Control).NamingContainer, GridViewRow).RowIndex
        Dim id As Integer = CInt(GridView1.DataKeys(rowIndex).Values("ID"))

        If e.CommandName = "UnirPDF" Then
            Dim row As DataRow = LeerRegistro("ID = @id", New SqlParameter("@id", id))
            If row Is Nothing Then
                MostrarError("No se encontró el registro.")
                Return
            End If
            UnirYDescargarPdfs(Val(row, "NUMERO_IDENTIFICACION"), Val(row, "NO_RADICACION"), Val(row, "NIT"), CDate(row("FECHA_RECEPCION")))
        Else
            OcultarMensajes()
            CargarModalEdicion(id)
        End If
    End Sub

    ' ───────────────────────── DESCARGA DE UN PDF ─────────────────────────
    Private Sub UnirYDescargarPdfs(numeroIdent As String, numRadicacion As String, nit As String, fechaRecepcion As Date)
        numeroIdent = numeroIdent.Trim() : numRadicacion = numRadicacion.Trim() : nit = nit.Trim()
        Dim remoteDir As String = $"PROCESOS_RADICACION/{nit}/{fechaRecepcion:yyyyMMdd}/{numeroIdent}"
        Dim dirClient As ShareDirectoryClient = New ShareClient(connectionStringAzure, shareName).GetDirectoryClient(remoteDir)
        If Not dirClient.Exists().Value Then
            lblMensaje.Text = $"No existe la carpeta: {remoteDir}"
            lblMensaje.ForeColor = System.Drawing.Color.Red
            Return
        End If

        Dim nombrePdf As String = $"{numRadicacion}.pdf"
        Dim fileClient = dirClient.GetFileClient(nombrePdf)
        If Not fileClient.Exists().Value Then
            Dim primero = dirClient.GetFilesAndDirectories().FirstOrDefault(Function(i) Not i.IsDirectory AndAlso i.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
            If primero Is Nothing Then
                lblMensaje.Text = $"No se encontró ningún PDF en: {remoteDir}"
                lblMensaje.ForeColor = System.Drawing.Color.Red
                Return
            End If
            nombrePdf = primero.Name
            fileClient = dirClient.GetFileClient(nombrePdf)
        End If

        Try
            Dim bytes As Byte() = DesbloquearPdfParaFusion(DescargarPDFAzure(fileClient), numeroIdent, nombrePdf)
            Response.Clear()
            Response.ContentType = "application/pdf"
            Response.AddHeader("Content-Disposition", $"attachment; filename={nombrePdf}")
            Response.BinaryWrite(bytes)
            Response.Flush()
            Response.End()
        Catch ex As Threading.ThreadAbortException

        Catch ex As Exception
            lblMensaje.Text = $"Error descargando PDF: {ex.Message}"
            lblMensaje.ForeColor = System.Drawing.Color.Red
            RegistrarLog(ex.Message, "ERROR", _usuario, "DescargarPDF", numRadicacion)
        End Try
    End Sub

    Private Function DescargarPDFAzure(fileClient As ShareFileClient) As Byte()
        Using ms As New MemoryStream()
            Using stream As Stream = fileClient.Download().Value.Content
                stream.CopyTo(ms)
            End Using
            Return ms.ToArray()
        End Using
    End Function

    ' ───────────────────────── EDITAR REGISTRO (MODAL) ─────────────────────────
    Private Function RutaCarpetaRegistro(nit As String, fechaRec As Date, cedula As String) As String
        Return $"PROCESOS_RADICACION/{nit}/{fechaRec:yyyyMMdd}/{cedula}"
    End Function

    Private Function FechaModal(row As DataRow, col As String) As String
        Dim f As Date
        Return If(Date.TryParse(Val(row, col), f), f.ToString("yyyy-MM-dd"), "")
    End Function

    Private Sub AbrirModalEditar()
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal",
            "document.getElementById('modalEditar').classList.add('show');", True)
    End Sub

    Private Sub ErrorEnModal(mensaje As String)
        MostrarError(mensaje)
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "errorModal",
            "alert('" & HttpUtility.JavaScriptStringEncode(mensaje) & "');", True)
        AbrirModalEditar()
    End Sub

    Private Function LeerRegistro(filtro As String, ParamArray parametros As SqlParameter()) As DataRow
        Dim dt As New DataTable()
        Using cn As New SqlConnection(databaseO)
            Using cmd As New SqlCommand("SELECT TOP 1 * FROM RADICACIONES_RESULTADO_CARGA WHERE " & filtro, cn)
                cmd.Parameters.AddRange(parametros)
                Using da As New SqlDataAdapter(cmd)
                    da.Fill(dt)
                End Using
            End Using
        End Using
        Return If(dt.Rows.Count > 0, dt.Rows(0), Nothing)
    End Function

    Private Function Contar(consulta As String, ParamArray parametros As SqlParameter()) As Integer
        Using cn As New SqlConnection(databaseO)
            cn.Open()
            Using cmd As New SqlCommand(consulta, cn)
                cmd.Parameters.AddRange(parametros)
                Return CInt(cmd.ExecuteScalar())
            End Using
        End Using
    End Function

    Private Sub CargarModalEdicion(id As Integer)
        Dim row As DataRow = LeerRegistro("ID = @id", New SqlParameter("@id", id))
        If row Is Nothing Then
            MostrarError("No se encontró el registro a editar.")
            Return
        End If

        ViewState("IdEditar") = id
        hfNoRadicacion.Value = Val(row, "NO_RADICACION").Trim()
        hfNumeroIdent.Value = Val(row, "NUMERO_IDENTIFICACION").Trim()

        txtNO_RADICACION.Text = Val(row, "NO_RADICACION").Trim()
        txtIDENTIFICACION.Text = Val(row, "NUMERO_IDENTIFICACION").Trim()
        txtModalNIT.Text = Val(row, "NIT").Trim()
        txtModalOBSERV.Text = Val(row, "OBSERV")
        txtModalDiagnostico.Text = Val(row, "DIAGNOSTICO").Trim()
        txtModalDias.Text = Val(row, "DIAS_INCAPACIDAD").Trim()
        txtModalFechaIni.Text = FechaModal(row, "FECHA_INICIO_INCAPACIDAD")
        txtModalFechaFin.Text = FechaModal(row, "FECHA_FIN_INCAPACIDAD")
        txtFECHA_RECEPCION.Text = FechaModal(row, "FECHA_RECEPCION")
        txtFECCAU.Text = FechaModal(row, "FECCAU")
        txtORIGEN_ENFERMEDAD.Text = Val(row, "ORIGEN_ENFERMEDAD").Trim()
        txtTIPO_CONTINGENCIA.Text = Val(row, "TIPO_CONTINGENCIA").Trim()
        txtTIPO_ATENCION.Text = Val(row, "TIPO_ATENCION").Trim()
        txtTRAMITE.Text = Val(row, "TRAMITE").Trim()
        AbrirModalEditar()
    End Sub

    ' Copia un PDF sin sobrescribir. El original se borra solo después de guardar en BD.
    Private Sub CopiarPdfAzure(share As ShareClient, origen As ShareFileClient, rutaDestino As String,
                               nombreDestino As String, copias As List(Of ShareFileClient))
        Dim bytes As Byte() = DescargarPDFAzure(origen)
        AsegurarRutaAzure(share, rutaDestino)
        Dim dirDestino = share.GetDirectoryClient(rutaDestino)
        copias.Add(dirDestino.GetFileClient(nombreDestino))
        SubirBytesDir(dirDestino, nombreDestino, bytes)
    End Sub

    Private Sub BorrarCarpetaSiVacia(share As ShareClient, ruta As String)
        Try
            Dim d = share.GetDirectoryClient(ruta)
            If d.Exists().Value AndAlso Not d.GetFilesAndDirectories().Any() Then d.Delete()
        Catch ex As Exception
            RegistrarLog($"No se pudo borrar la carpeta vacía {ruta}: {ex.Message}", "WARNING", _usuario, "ActualizarRegistro", "")
        End Try
    End Sub

    Protected Sub btnActualizarModal_Click(ByVal sender As Object, ByVal e As EventArgs)
        OcultarMensajes()
        Try
            If ViewState("IdEditar") Is Nothing Then
                MostrarError("No hay un registro en edición. Ábralo de nuevo.")
                Return
            End If
            Dim idRegistro As Integer = CInt(ViewState("IdEditar"))
            Dim row As DataRow = LeerRegistro("ID = @id", New SqlParameter("@id", idRegistro))
            If row Is Nothing Then
                MostrarError("No se encontró el registro a actualizar.")
                Return
            End If

            ' ── Valores anteriores ──
            Dim noRadAnt As String = Val(row, "NO_RADICACION").Trim()
            Dim cedAnt As String = Val(row, "NUMERO_IDENTIFICACION").Trim()
            Dim nitAnt As String = Val(row, "NIT").Trim()
            Dim recAnt As Date
            If Not Date.TryParse(Val(row, "FECHA_RECEPCION"), recAnt) Then
                ErrorEnModal("El registro no tiene una fecha de recepción válida en la base de datos.")
                Return
            End If

            ' ── Valores nuevos ──
            Dim cedNueva As String = txtIDENTIFICACION.Text.Trim()
            Dim nitNuevo As String = txtModalNIT.Text.Trim()
            Dim noRadEscrito As String = txtNO_RADICACION.Text.Trim()

            If Not Regex.IsMatch(cedNueva, "^[A-Za-z0-9\-]+$") Then
                ErrorEnModal("El número de identificación está vacío o tiene caracteres no permitidos.")
                Return
            End If
            If Not Regex.IsMatch(nitNuevo, "^[A-Za-z0-9\-]+$") Then
                ErrorEnModal("El NIT está vacío o tiene caracteres no permitidos.")
                Return
            End If

            Dim fecIni, fecFin, fecRec As Date
            If Not Date.TryParse(txtModalFechaIni.Text, fecIni) OrElse
               Not Date.TryParse(txtModalFechaFin.Text, fecFin) OrElse
               Not Date.TryParse(txtFECHA_RECEPCION.Text, fecRec) Then
                ErrorEnModal("Revise las fechas de inicio, fin y recepción.")
                Return
            End If
            If fecFin < fecIni Then
                ErrorEnModal("La fecha fin no puede ser menor que la fecha inicio.")
                Return
            End If
            Dim cambioRec As Boolean = fecRec.Date <> recAnt.Date
            If Not cambioRec Then fecRec = recAnt

            Dim cambioCed As Boolean = Not String.Equals(cedNueva, cedAnt, StringComparison.OrdinalIgnoreCase)
            Dim cambioNit As Boolean = Not String.Equals(nitNuevo, nitAnt, StringComparison.OrdinalIgnoreCase)
            Dim cambioIni As Boolean = txtModalFechaIni.Text <> FechaModal(row, "FECHA_INICIO_INCAPACIDAD")
            Dim cambioFin As Boolean = txtModalFechaFin.Text <> FechaModal(row, "FECHA_FIN_INCAPACIDAD")

            ' No. radicación: manda lo que escriba el usuario. Si no lo tocó pero cambió
            ' la cédula o la fecha de inicio, se recalcula.
            Dim noRadNuevo As String = noRadEscrito
            If noRadEscrito = "" OrElse String.Equals(noRadEscrito, noRadAnt, StringComparison.OrdinalIgnoreCase) Then
                noRadNuevo = If(cambioCed OrElse cambioIni, NoRadicacion(cedNueva, fecIni), noRadAnt)
            End If
            If Not Regex.IsMatch(noRadNuevo, "^[A-Za-z0-9_\-]+$") Then
                ErrorEnModal("El No. de radicación tiene caracteres no permitidos.")
                Return
            End If
            Dim cambioNoRad As Boolean = Not String.Equals(noRadNuevo, noRadAnt, StringComparison.OrdinalIgnoreCase)

            ' Días: se respeta lo escrito. Si no lo tocó y cambió las fechas, se recalcula.
            Dim dias As Integer
            Dim diasSinTocar As Boolean = txtModalDias.Text.Trim() = Val(row, "DIAS_INCAPACIDAD").Trim()
            If (diasSinTocar AndAlso (cambioIni OrElse cambioFin)) OrElse
               Not Integer.TryParse(txtModalDias.Text.Trim(), dias) OrElse dias <= 0 Then
                dias = (fecFin.Date - fecIni.Date).Days + 1
            End If

            ' Fecha de causación: se respeta lo escrito. Si no la tocó y cambió la recepción, se recalcula.
            Dim fecCau As Date
            Dim cauSinTocar As Boolean = txtFECCAU.Text = FechaModal(row, "FECCAU")
            If Not Date.TryParse(txtFECCAU.Text, fecCau) OrElse (cauSinTocar AndAlso cambioRec) Then
                fecCau = ObtenerFechaFECCAUSai(fecRec)
            End If

            Dim diagnostico As String = txtModalDiagnostico.Text.Trim().ToUpper()
            If diagnostico = "" Then diagnostico = "9999"
            If diagnostico.Length > 10 Then diagnostico = diagnostico.Substring(0, 10)

            If cambioNoRad OrElse cambioCed OrElse cambioNit Then
                If Contar("SELECT COUNT(*) FROM RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION = @r AND NUMERO_IDENTIFICACION = @c AND NIT = @n AND ID <> @id",
                          New SqlParameter("@r", noRadNuevo), New SqlParameter("@c", cedNueva),
                          New SqlParameter("@n", nitNuevo), New SqlParameter("@id", idRegistro)) > 0 Then
                    ErrorEnModal($"Ya existe otro registro con radicación {noRadNuevo} e identificación {cedNueva}.")
                    Return
                End If
            End If

            ' ── PDF en Azure + base de datos ──
            Dim share As New ShareClient(connectionStringAzure, shareName)
            Dim rutaAnt As String = RutaCarpetaRegistro(nitAnt, recAnt, cedAnt)
            Dim rutaNueva As String = RutaCarpetaRegistro(nitNuevo, fecRec, cedNueva)
            Dim nombreNuevo As String = $"{noRadNuevo}.pdf"
            Dim copias As New List(Of ShareFileClient)
            Dim originales As New List(Of ShareFileClient)
            Dim carpetasAnt As New List(Of String)
            Dim avisos As New List(Of String)

            Try
                If cambioNoRad OrElse Not String.Equals(rutaAnt, rutaNueva, StringComparison.OrdinalIgnoreCase) Then
                    Dim otrosEnCarpeta As Integer = Contar(
                        "SELECT COUNT(*) FROM RADICACIONES_RESULTADO_CARGA WHERE NIT = @n AND NUMERO_IDENTIFICACION = @c AND CONVERT(DATE, FECHA_RECEPCION) = @f AND ID <> @id",
                        New SqlParameter("@n", nitAnt), New SqlParameter("@c", cedAnt),
                        New SqlParameter("@f", recAnt.Date), New SqlParameter("@id", idRegistro))
                    Dim compartido As Boolean = Contar(
                        "SELECT COUNT(*) FROM RADICACIONES_RESULTADO_CARGA WHERE NIT = @n AND NUMERO_IDENTIFICACION = @c AND CONVERT(DATE, FECHA_RECEPCION) = @f AND NO_RADICACION = @r AND ID <> @id",
                        New SqlParameter("@n", nitAnt), New SqlParameter("@c", cedAnt),
                        New SqlParameter("@f", recAnt.Date), New SqlParameter("@r", noRadAnt),
                        New SqlParameter("@id", idRegistro)) > 0

                    Dim origen As ShareFileClient = Nothing
                    Dim dirAnt = share.GetDirectoryClient(rutaAnt)
                    If dirAnt.Exists().Value Then
                        If dirAnt.GetFileClient($"{noRadAnt}.pdf").Exists().Value Then
                            origen = dirAnt.GetFileClient($"{noRadAnt}.pdf")
                        ElseIf otrosEnCarpeta = 0 Then
                            ' Solo se toma otro nombre si no hay duda de que es de este registro
                            Dim pdfs = dirAnt.GetFilesAndDirectories().Where(Function(i) Not i.IsDirectory AndAlso i.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)).ToList()
                            If pdfs.Count = 1 Then origen = dirAnt.GetFileClient(pdfs(0).Name)
                        End If
                    End If

                    Dim dirNuevo = share.GetDirectoryClient(rutaNueva)
                    Dim existeDestino As Boolean = dirNuevo.Exists().Value AndAlso dirNuevo.GetFileClient(nombreNuevo).Exists().Value

                    If origen Is Nothing Then
                        avisos.Add(If(existeDestino,
                            $"El PDF ya estaba en {rutaNueva}/{nombreNuevo}.",
                            $"No se encontró el PDF en {rutaAnt}; solo se guardaron los datos."))
                    ElseIf Not String.Equals(origen.Path, $"{rutaNueva}/{nombreNuevo}", StringComparison.OrdinalIgnoreCase) Then
                        If existeDestino Then
                            ErrorEnModal($"Ya existe un PDF en {rutaNueva}/{nombreNuevo}. No se hizo ningún cambio.")
                            Return
                        End If
                        CopiarPdfAzure(share, origen, rutaNueva, nombreNuevo, copias)
                        If Not compartido Then
                            originales.Add(origen)
                            carpetasAnt.Add(rutaAnt)
                        End If
                    End If
                End If

                ' Carpeta final {nit}/{cedula} (solo si el PDF no pertenece a una radicación ya cargada)
                If cambioNoRad OrElse cambioCed OrElse cambioNit Then
                    Dim finalAnt = share.GetDirectoryClient($"{nitAnt}/{cedAnt}")
                    If finalAnt.Exists().Value AndAlso finalAnt.GetFileClient($"{noRadAnt}.pdf").Exists().Value AndAlso
                       Contar("SELECT COUNT(*) FROM RADICACIONES WHERE NO_RADICACION = @r AND NUMERO_IDENTIFICACION = @c AND NIT = @n",
                              New SqlParameter("@r", noRadAnt), New SqlParameter("@c", cedAnt), New SqlParameter("@n", nitAnt)) = 0 Then
                        Dim rutaFinal As String = $"{nitNuevo}/{cedNueva}"
                        Dim finalNuevo = share.GetDirectoryClient(rutaFinal)
                        If finalNuevo.Exists().Value AndAlso finalNuevo.GetFileClient(nombreNuevo).Exists().Value Then
                            avisos.Add($"Ya existía {rutaFinal}/{nombreNuevo}; no se sobrescribió.")
                        Else
                            Dim origenFinal = finalAnt.GetFileClient($"{noRadAnt}.pdf")
                            CopiarPdfAzure(share, origenFinal, rutaFinal, nombreNuevo, copias)
                            originales.Add(origenFinal)
                            carpetasAnt.Add($"{nitAnt}/{cedAnt}")
                        End If
                    End If
                End If

                Using conn As New SqlConnection(databaseO)
                    conn.Open()
                    Dim sqlUpdate As String = "
                        UPDATE RADICACIONES_RESULTADO_CARGA SET
                            NO_RADICACION = @noRad, NIT = @nit, NUMERO_IDENTIFICACION = @ced, OBSERV = @observ,
                            FECHA_INICIO_INCAPACIDAD = @fecIni, FECHA_FIN_INCAPACIDAD = @fecFin,
                            DIAS_INCAPACIDAD = @dias, DIAGNOSTICO = @diag,
                            FECRECEMP = CASE WHEN @cambioRec = 1 OR FECRECEMP IS NULL THEN @fecRec ELSE FECRECEMP END,
                            FECHA_RECEPCION = @fecRec, FECCAU = @fecCau,
                            ORIGEN_ENFERMEDAD = @origen, TIPO_CONTINGENCIA = @contingencia,
                            TIPO_ATENCION = @atencion, TRAMITE = @tramite, ESTADO_CARGA = 'PENDIENTE'
                        WHERE ID = @id"
                    Using cmd As New SqlCommand(sqlUpdate, conn)
                        cmd.Parameters.AddWithValue("@noRad", noRadNuevo)
                        cmd.Parameters.AddWithValue("@nit", nitNuevo)
                        cmd.Parameters.AddWithValue("@ced", cedNueva)
                        cmd.Parameters.AddWithValue("@observ", txtModalOBSERV.Text.Trim())
                        cmd.Parameters.AddWithValue("@fecIni", fecIni)
                        cmd.Parameters.AddWithValue("@fecFin", fecFin)
                        cmd.Parameters.AddWithValue("@dias", dias)
                        cmd.Parameters.AddWithValue("@diag", diagnostico)
                        cmd.Parameters.AddWithValue("@cambioRec", If(cambioRec, 1, 0))
                        cmd.Parameters.AddWithValue("@fecRec", fecRec)
                        cmd.Parameters.AddWithValue("@fecCau", fecCau)
                        cmd.Parameters.AddWithValue("@origen", txtORIGEN_ENFERMEDAD.Text.Trim())
                        cmd.Parameters.AddWithValue("@contingencia", txtTIPO_CONTINGENCIA.Text.Trim())
                        cmd.Parameters.AddWithValue("@atencion", txtTIPO_ATENCION.Text.Trim())
                        cmd.Parameters.AddWithValue("@tramite", txtTRAMITE.Text.Trim())
                        cmd.Parameters.AddWithValue("@id", idRegistro)
                        If cmd.ExecuteNonQuery() = 0 Then Throw New Exception("La base de datos no actualizó ningún registro.")
                    End Using
                End Using
            Catch
                ' Si algo falla antes de guardar, se eliminan las copias y los originales quedan intactos
                For Each copia In copias
                    Try
                        copia.DeleteIfExists()
                    Catch exCopia As Exception
                        RegistrarLog($"No se pudo revertir {copia.Path}: {exCopia.Message}", "WARNING", _usuario, "ActualizarRegistro", noRadAnt)
                    End Try
                Next
                Throw
            End Try

            For Each original In originales
                Try
                    original.DeleteIfExists()
                Catch ex As Exception
                    avisos.Add($"Se copió el PDF, pero no se pudo borrar el anterior: {original.Path}")
                    RegistrarLog(ex.Message, "WARNING", _usuario, "ActualizarRegistro", noRadAnt)
                End Try
            Next
            For Each ruta In carpetasAnt
                BorrarCarpetaSiVacia(share, ruta)
            Next

            ' ── Revalidar estado ──
            Using conn As New SqlConnection(databaseO)
                conn.Open()
                ActualizarEstadoCarga(noRadNuevo, cedNueva, nitNuevo, conn, fecRec)
            End Using
            Dim actualizado As DataRow = LeerRegistro("ID = @id", New SqlParameter("@id", idRegistro))
            Dim estado As String = If(actualizado Is Nothing, "", Val(actualizado, "ESTADO_CARGA"))

            ViewState.Remove("IdEditar")
            Dim fd, fh As Date
            If Date.TryParse(txtFecDesde.Text, fd) Then
                If Not Date.TryParse(txtFecHasta.Text, fh) Then fh = fd
                CargarGridFormularios(fd, fh, NIT_TALMA)
                MostrarBotones()
            End If

            Dim msg As String = $"Registro actualizado. Radicación: {noRadAnt} → {noRadNuevo} | Identificación: {cedAnt} → {cedNueva} | Estado: {estado}"
            If avisos.Count > 0 Then
                MostrarAdvertencia(msg & "<br/>" & String.Join("<br/>", avisos))
            Else
                MostrarExito(msg)
            End If
            RegistrarLog($"ID={idRegistro}. {msg}", "INFO", _usuario, "ActualizarRegistro", noRadNuevo)
        Catch ex As Exception
            RegistrarLog($"Error actualizando registro: {ex}", "ERROR", _usuario, "ActualizarRegistro", "")
            ErrorEnModal("Error al actualizar: " & ex.Message)
        End Try
    End Sub

    ' ───────────────────────── CARGAR A RADICACIONES ─────────────────────────
    Private Function Val(row As DataRow, col As String) As String
        Return If(row(col) Is DBNull.Value, "", row(col).ToString())
    End Function

    Protected Sub btnCargar_Click(sender As Object, e As EventArgs)
        Try
            Dim cargados As New List(Of String)
            Dim fallidos As New List(Of String)
            Dim nit As String = ""

            Using conn As New SqlConnection(databaseO)
                conn.Open()
                For Each fila As GridViewRow In GridView1.Rows
                    Dim chk As CheckBox = TryCast(fila.FindControl("chkSeleccionar"), CheckBox)
                    If chk Is Nothing OrElse Not chk.Checked Then Continue For

                    Dim keys = GridView1.DataKeys(fila.RowIndex).Values
                    Dim estadoCarga As String = keys("ESTADO_CARGA").ToString()
                    Dim numRadicacion As String = keys("NO_RADICACION").ToString()
                    nit = keys("NIT").ToString()
                    Dim numIdenti As String = keys("NUMERO_IDENTIFICACION").ToString()
                    If Not EsEstado(estadoCarga, "OK") Then Continue For

                    Dim dt As New DataTable()
                    Using cmd As New SqlCommand("SELECT * FROM RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION = @noRad AND NIT = @nit AND NUMERO_IDENTIFICACION = @numIdent ORDER BY NO_RADICACION", conn)
                        cmd.Parameters.AddWithValue("@noRad", numRadicacion)
                        cmd.Parameters.AddWithValue("@nit", nit)
                        cmd.Parameters.AddWithValue("@numIdent", numIdenti)
                        Using da As New SqlDataAdapter(cmd)
                            da.Fill(dt)
                        End Using
                    End Using
                    If dt.Rows.Count = 0 Then
                        fallidos.Add(numRadicacion & " (" & numIdenti & ") → No existe en ResultadoCarga")
                        Continue For
                    End If

                    Dim row As DataRow = dt.Rows(0)
                    Dim fRecep, fIni, fFin, fEmp, fCau, fProrroga As DateTime
                    If Not DateTime.TryParse(row("FECHA_RECEPCION").ToString(), fRecep) Then Continue For
                    If Not DateTime.TryParse(row("FECHA_INICIO_INCAPACIDAD").ToString(), fIni) Then Continue For
                    If Not DateTime.TryParse(row("FECHA_FIN_INCAPACIDAD").ToString(), fFin) Then Continue For
                    If Not DateTime.TryParse(row("FECRECEMP").ToString(), fEmp) Then Continue For
                    If Not DateTime.TryParse(row("FECCAU").ToString(), fCau) Then Continue For

                    Dim prorroga As String = "N"
                    Using cmd As New SqlCommand("SELECT TOP 1 FECHA_FIN_INCAPACIDAD FROM RADICACIONES WHERE NUMERO_IDENTIFICACION = @n AND NIT = @nit AND DIAGNOSTICO = @d ORDER BY NO_RADICACION DESC", conn)
                        cmd.Parameters.AddWithValue("@n", row("NUMERO_IDENTIFICACION").ToString())
                        cmd.Parameters.AddWithValue("@nit", row("NIT").ToString())
                        cmd.Parameters.AddWithValue("@d", row("DIAGNOSTICO").ToString())
                        Dim r = cmd.ExecuteScalar()
                        If r IsNot Nothing AndAlso r IsNot DBNull.Value AndAlso DateTime.TryParse(r.ToString(), fProrroga) Then
                            Dim dif = (fIni - fProrroga).Days
                            If dif > 0 AndAlso dif + 1 <= 30 Then prorroga = "S"
                        End If
                    End Using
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
                         @medNumIde, @medNom, @medRm, @medTel, @numIncEps, '0', '0', @flgrel, @feccau, @valinc)"
                    Using cmd As New SqlCommand(sqlInsert, conn)
                        cmd.Parameters.AddWithValue("@noRad", row("NO_RADICACION").ToString())
                        cmd.Parameters.AddWithValue("@nit", row("NIT").ToString())
                        cmd.Parameters.AddWithValue("@numIdent", row("NUMERO_IDENTIFICACION").ToString())
                        cmd.Parameters.AddWithValue("@fecRecepcion", fRecep)
                        cmd.Parameters.AddWithValue("@fecInicio", fIni)
                        cmd.Parameters.AddWithValue("@fecFin", fFin)
                        cmd.Parameters.AddWithValue("@dias", row("DIAS_INCAPACIDAD").ToString())
                        cmd.Parameters.AddWithValue("@diagnostico", row("DIAGNOSTICO").ToString())
                        cmd.Parameters.AddWithValue("@origen", row("ORIGEN_ENFERMEDAD").ToString())
                        cmd.Parameters.AddWithValue("@contingencia", row("TIPO_CONTINGENCIA").ToString())
                        cmd.Parameters.AddWithValue("@atencion", row("TIPO_ATENCION").ToString())
                        cmd.Parameters.AddWithValue("@tramite", row("TRAMITE").ToString())
                        cmd.Parameters.AddWithValue("@totalDocs", row("TOTAL_DOCUMENTOS_ENTREGADOS").ToString())
                        cmd.Parameters.AddWithValue("@fecEmpresa", fEmp)
                        cmd.Parameters.AddWithValue("@prorroga", prorroga)
                        cmd.Parameters.AddWithValue("@observ", Val(row, "OBSERV"))
                        cmd.Parameters.AddWithValue("@medNumIde", Val(row, "TXTMEDNUMIDE"))
                        cmd.Parameters.AddWithValue("@medNom", Val(row, "TXTMEDNOM"))
                        cmd.Parameters.AddWithValue("@medRm", Val(row, "TXTMEDRM"))
                        cmd.Parameters.AddWithValue("@medTel", Val(row, "TXTMEDTELCTO"))
                        cmd.Parameters.AddWithValue("@numIncEps", Val(row, "TXTNUMINCEPS"))
                        cmd.Parameters.AddWithValue("@flgrel", row("FLGREL").ToString())
                        cmd.Parameters.AddWithValue("@feccau", fCau)
                        cmd.Parameters.AddWithValue("@valinc", row("VALINC").ToString())
                        cmd.ExecuteNonQuery()
                    End Using

                    Dim numRad As String = ""
                    Using cmd As New SqlCommand("SELECT TOP 1 NUMRAD FROM RADICACIONES WHERE NO_RADICACION = @noRad AND NIT = @nit AND NUMERO_IDENTIFICACION = @numIdent AND FECHA_INICIO_INCAPACIDAD = @fi AND FECHA_FIN_INCAPACIDAD = @ff ORDER BY NUMRAD DESC", conn)
                        cmd.Parameters.AddWithValue("@noRad", row("NO_RADICACION").ToString())
                        cmd.Parameters.AddWithValue("@nit", row("NIT").ToString())
                        cmd.Parameters.AddWithValue("@numIdent", row("NUMERO_IDENTIFICACION").ToString())
                        cmd.Parameters.AddWithValue("@fi", fIni)
                        cmd.Parameters.AddWithValue("@ff", fFin)
                        Dim r = cmd.ExecuteScalar()
                        If r IsNot Nothing Then numRad = r.ToString()
                    End Using

                    If Not String.IsNullOrEmpty(numRad) Then
                        Using cmd As New SqlCommand("INSERT INTO RADICACIONES_DOCUMENTOS_ANEXOS (NO_RADICACION, DOCUMENTO_ANEXO) VALUES (@numRad, @doc)", conn)
                            cmd.Parameters.AddWithValue("@numRad", numRad)
                            cmd.Parameters.AddWithValue("@doc", row("TOTAL_DOCUMENTOS_ENTREGADOS").ToString())
                            cmd.ExecuteNonQuery()
                        End Using
                    End If

                    creaRtaEps(numRad)
                    mdIncap.ActualizarFecRtaeps(numRad)

                    Using cmd As New SqlCommand("DELETE FROM RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION = @noRad AND NUMERO_IDENTIFICACION = @numIdent AND ESTADO_CARGA = 'Ok' AND DIAGNOSTICO = @d", conn)
                        cmd.Parameters.AddWithValue("@noRad", numRadicacion)
                        cmd.Parameters.AddWithValue("@numIdent", row("NUMERO_IDENTIFICACION").ToString())
                        cmd.Parameters.AddWithValue("@d", row("DIAGNOSTICO").ToString())
                        cmd.ExecuteNonQuery()
                    End Using
                    cargados.Add(numRadicacion & " (" & numIdenti & ")")
                Next
            End Using

            Dim fd As Date, fh As Date
            If Not Date.TryParse(txtFecDesde.Text, fd) Then fd = Date.Today
            If Not Date.TryParse(txtFecHasta.Text, fh) Then fh = fd
            CargarGridFormularios(fd, fh, If(String.IsNullOrEmpty(nit), NIT_TALMA, nit))
            MostrarBotones()

            If cargados.Count > 0 Then reportarExito("Se cargaron correctamente: " & String.Join(", ", cargados))
            If fallidos.Count > 0 Then reportarError("Fallaron: " & String.Join("<br/>", fallidos))
        Catch ex As Exception
            reportarError("Error inesperado en btnCargar_Click: " & ex.Message)
            RegistrarLog(ex.Message, "ERROR", _usuario, "btnCargar_Click", "")
        End Try
    End Sub

    Private Sub creaRtaEps(ByVal numeroRad As String)
        Try
            cls.Ejecutar($"INSERT INTO RTAEPS (NUMLOTE,NUMRAD,NUMDIAREC,ULTNUMDIAREC,FECCOB,FECPAG) VALUES ('{Q(numeroRad)}', '{Q(numeroRad)}', '0', '0', NULL, NULL)")
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    ' ───────────────────────── UNIR / SUBIR PDFs ─────────────────────────
    Protected Sub btnAzure_Click(sender As Object, e As EventArgs) Handles btnAzure.Click
        Dim share As New ShareClient(connectionStringAzure, shareName)
        For Each row As GridViewRow In GridView1.Rows
            If row.RowType <> DataControlRowType.DataRow Then Continue For
            Dim keys = GridView1.DataKeys(row.RowIndex).Values
            Dim numRad As String = keys("NO_RADICACION").ToString().Trim()
            Dim numIdent As String = keys("NUMERO_IDENTIFICACION").ToString().Trim()
            Dim nit As String = keys("NIT").ToString().Trim()
            Try
                Dim dirOrigen = share.GetDirectoryClient($"PROCESOS_RADICACION/{nit}/{numIdent}/{numRad}")
                If Not dirOrigen.Exists().Value Then Continue For
                Dim outputDoc As New PdfSharp.Pdf.PdfDocument()
                Dim hay As Boolean = False
                For Each item As ShareFileItem In dirOrigen.GetFilesAndDirectories()
                    If item.IsDirectory OrElse Not item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then Continue For
                    Try
                        Dim bytes = DesbloquearPdfConPassword(DescargarPDFAzure(dirOrigen.GetFileClient(item.Name)), numIdent)
                        Using ms As New MemoryStream(bytes)
                            Dim input = PdfSharp.Pdf.IO.PdfReader.Open(ms, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                            For i = 0 To input.PageCount - 1
                                outputDoc.AddPage(input.Pages(i))
                            Next
                        End Using
                        hay = True
                    Catch
                    End Try
                Next
                If Not hay Then Continue For

                Using merged As New MemoryStream()
                    outputDoc.Save(merged, False)
                    Dim dirDestino = share.GetDirectoryClient($"{nit}/{numIdent}")
                    SubirBytesDir(dirDestino, $"{numRad}.pdf", merged.ToArray())
                End Using
            Catch
            End Try
        Next
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Proceso completado. PDFs desbloqueados, unidos y subidos.');", True)
    End Sub

    Private Function DesbloquearPdfConPassword(pdfBytes As Byte(), password As String) As Byte()
        Try
            Using ms As New MemoryStream(pdfBytes)
                Using doc As New iText.Kernel.Pdf.PdfDocument(New iText.Kernel.Pdf.PdfReader(ms))
                End Using
            End Using
            Return pdfBytes
        Catch
        End Try
        Try
            Using msIn As New MemoryStream(pdfBytes)
                Dim props As New iText.Kernel.Pdf.ReaderProperties()
                props.SetPassword(System.Text.Encoding.UTF8.GetBytes(password))
                Using reader As New iText.Kernel.Pdf.PdfReader(msIn, props)
                    Using msOut As New MemoryStream()
                        Using writer As New iText.Kernel.Pdf.PdfWriter(msOut)
                            writer.SetCloseStream(False)
                            Using doc As New iText.Kernel.Pdf.PdfDocument(reader, writer)
                            End Using
                        End Using
                        Return msOut.ToArray()
                    End Using
                End Using
            End Using
        Catch ex As Exception
            RegistrarLog($"Error desbloqueando PDF [{password}]: {ex.Message}", "ERROR", _usuario, "DesbloquearPDF", password)
            Throw New Exception("Contraseña incorrecta o PDF corrupto", ex)
        End Try
    End Function

    Private Function DesbloquearPdfParaFusion(pdfBytes As Byte(), password As String, nombreArchivo As String) As Byte()

        Try
            Using ms As New MemoryStream(pdfBytes)
                Using doc As New iText.Kernel.Pdf.PdfDocument(New iText.Kernel.Pdf.PdfReader(ms))
                    If Not doc.GetReader().IsEncrypted() Then Return pdfBytes
                End Using
            End Using
        Catch
        End Try

        For Each pwd In New String() {password, ""}
            Try
                Using msIn As New MemoryStream(pdfBytes)
                    Dim props As New iText.Kernel.Pdf.ReaderProperties()
                    props.SetPassword(System.Text.Encoding.UTF8.GetBytes(pwd))
                    Using reader As New iText.Kernel.Pdf.PdfReader(msIn, props)
                        Using msOut As New MemoryStream()
                            Using writer As New iText.Kernel.Pdf.PdfWriter(msOut)
                                writer.SetCloseStream(False)
                                Using doc As New iText.Kernel.Pdf.PdfDocument(reader, writer)
                                End Using
                            End Using
                            Return msOut.ToArray()
                        End Using
                    End Using
                End Using
            Catch ex As Exception
                RegistrarLog($"iText falló para {nombreArchivo}: {ex.Message}", "WARNING", _usuario, "DesbloquearPDF", password)
            End Try
        Next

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
            RegistrarLog($"PdfSharp falló para {nombreArchivo}: {ex.Message}", "WARNING", _usuario, "DesbloquearPDF", password)
        End Try
        Throw New Exception($"No se pudo desbloquear {nombreArchivo} con ningún método disponible")
    End Function

    Protected Sub btnActualizar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles imgbttActualizar_Click.Click
        Try
            Dim numRad As String = "", numIdent As String = "", nitEmpresa As String = ""
            For Each row As GridViewRow In GridView1.Rows
                If row.RowType <> DataControlRowType.DataRow Then Continue For
                Dim chk As CheckBox = TryCast(row.FindControl("chkSeleccionar"), CheckBox)
                If chk IsNot Nothing AndAlso chk.Checked Then
                    Dim k = GridView1.DataKeys(row.RowIndex).Values
                    numRad = k("NO_RADICACION").ToString().Trim()
                    numIdent = k("NUMERO_IDENTIFICACION").ToString().Trim()
                    nitEmpresa = k("NIT").ToString().Trim()
                    Exit For
                End If
            Next
            If String.IsNullOrEmpty(numRad) Then
                reportarAdvertencia("Debe seleccionar un registro para actualizar.")
                Return
            End If

            sql = $"SELECT ESTADO_CARGA, DIAGNOSTICO, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD " &
                  $"FROM RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION = '{Q(numRad)}' AND NUMERO_IDENTIFICACION = '{Q(numIdent)}'"
            ds = cls.CrearDS(sql)
            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontró la radicación.")
                Return
            End If

            Dim dr As DataRow = ds.Tables(0).Rows(0)
            Dim estado As String = dr("ESTADO_CARGA").ToString()
            Dim diagnostico As String = dr("DIAGNOSTICO").ToString()
            Dim fd As Date = CDate(txtFecDesde.Text)
            Dim fh As Date
            If Not Date.TryParse(txtFecHasta.Text, fh) Then fh = fd
            Dim usr As String = _usuario

            If EsEstado(estado, "Empleado no existe") Then
                sql = $"SELECT * FROM EMPLEADO WHERE NUMERO_IDENTIFICACION = '{Q(numIdent)}' AND NIT_EMPRESA = '{Q(nitEmpresa)}'"
                dsDos = cls.CrearDS(sql)
                If dsDos IsNot Nothing AndAlso dsDos.Tables(0).Rows.Count > 0 Then
                    cls.Ejecutar($"UPDATE RADICACIONES_RESULTADO_CARGA SET ESTADO_CARGA = 'Ok' WHERE NO_RADICACION = '{Q(numRad)}' AND NUMERO_IDENTIFICACION = '{Q(numIdent)}'")
                    reportarExito($"Empleado encontrado. Estado actualizado a Ok para radicación {numRad}")
                    CargarGridFormularios(fd, fh, NIT_TALMA)
                    MostrarBotones()
                    RegistrarLog($"Estado actualizado de 'Empleado no existe' a 'Ok' para radicación {numRad}", "INFO", usr, "ActualizarEstado", numRad)
                Else
                    reportarAdvertencia($"El empleado con identificación {numIdent} aún no existe en el sistema")
                End If

            ElseIf EsEstado(estado, "DIAGNOSTICO NO EXISTE") Then
                sql = $"SELECT COUNT(1) FROM DIAGNOSTICOS WHERE DIAGNOSTICO = '{Q(diagnostico)}'"
                dsDos = cls.CrearDS(sql)
                If dsDos IsNot Nothing AndAlso dsDos.Tables(0).Rows.Count > 0 AndAlso CInt(dsDos.Tables(0).Rows(0)(0)) > 0 Then
                    Using conn As New SqlConnection(databaseO)
                        conn.Open()
                        ActualizarEstadoCarga(numRad, numIdent, nitEmpresa, conn, fd)
                    End Using
                    CargarGridFormularios(fd, fh, NIT_TALMA)
                    MostrarBotones()
                    reportarExito($"Diagnóstico {diagnostico} encontrado. Estado re-validado para radicación {numRad}")
                Else
                    reportarAdvertencia($"El diagnóstico {diagnostico} aún no existe en el sistema. Por favor, regístrelo primero.")
                End If

            ElseIf EsEstado(estado, "Dias incorrectos") Then
                Dim fi As Date, ff As Date
                If Not Date.TryParse(dr("FECHA_INICIO_INCAPACIDAD").ToString(), fi) OrElse Not Date.TryParse(dr("FECHA_FIN_INCAPACIDAD").ToString(), ff) Then
                    reportarError("No se pudieron leer las fechas del registro.")
                    Return
                End If
                Dim diasReg As Integer = 0
                Integer.TryParse(dr("DIAS_INCAPACIDAD").ToString(), diasReg)
                Dim calc As Integer = (ff - fi).Days + 1
                If calc = diasReg Then
                    Using conn As New SqlConnection(databaseO)
                        conn.Open()
                        ActualizarEstadoCarga(numRad, numIdent, nitEmpresa, conn, fd)
                    End Using
                    reportarExito($"Días correctos ({calc} días). Estado re-validado para radicación {numRad}")
                    CargarGridFormularios(fd, fh, NIT_TALMA)
                    MostrarBotones()
                Else
                    reportarAdvertencia($"Los días registrados ({diasReg}) aún no coinciden con las fechas ({fi:dd/MM/yyyy} → {ff:dd/MM/yyyy} = {calc} días). Corrija desde 'Registrar Corrección de Fechas'.")
                End If
            Else
                reportarAdvertencia($"El registro tiene estado '{estado}' y no requiere actualización.")
            End If
        Catch ex As Exception
            reportarError("Error al actualizar estado: " & ex.Message)
            RegistrarLog($"Error en btnActualizar_Click: {ex.Message} | {ex.StackTrace}", "ERROR", _usuario, "ActualizarEstado", "")
        End Try
    End Sub

    Private Sub ActualizarEstadoCarga(noRadicacion As String, cedula As String, nit As String, conn As SqlConnection, fechaRecepcion As Date)
        Try
            Dim sqlTodo As String = "
                SELECT r.FECHA_INICIO_INCAPACIDAD, r.FECHA_FIN_INCAPACIDAD, r.DIAS_INCAPACIDAD,
                       r.DIAGNOSTICO, r.ORIGEN_ENFERMEDAD, r.TIPO_CONTINGENCIA, r.TIPO_ATENCION, r.TRAMITE,
                       CAST(CASE WHEN e.NUMERO_IDENTIFICACION IS NULL THEN 0 ELSE 1 END AS BIT) AS EMP_EXISTE,
                       CAST(CASE WHEN d.DIAGNOSTICO IS NULL THEN 0 ELSE 1 END AS BIT) AS DIAG_EXISTE,
                       CAST(CASE WHEN EXISTS (SELECT 1 FROM RADICACIONES rx WHERE rx.NIT = r.NIT
                            AND rx.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION
                            AND rx.FECHA_INICIO_INCAPACIDAD = r.FECHA_INICIO_INCAPACIDAD
                            AND rx.FECHA_FIN_INCAPACIDAD = r.FECHA_FIN_INCAPACIDAD
                            AND rx.DIAGNOSTICO = r.DIAGNOSTICO) THEN 1 ELSE 0 END AS BIT) AS RAD_EXACTA,
                       CAST(CASE WHEN EXISTS (SELECT 1 FROM RADICACIONES rp WHERE rp.NIT = r.NIT
                            AND rp.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION
                            AND (rp.FECHA_INICIO_INCAPACIDAD = r.FECHA_INICIO_INCAPACIDAD
                                 OR rp.FECHA_FIN_INCAPACIDAD = r.FECHA_FIN_INCAPACIDAD)) THEN 1 ELSE 0 END AS BIT) AS RAD_PARCIAL
                FROM RADICACIONES_RESULTADO_CARGA r
                LEFT JOIN EMPLEADO e ON e.NUMERO_IDENTIFICACION = r.NUMERO_IDENTIFICACION AND e.NIT_EMPRESA = r.NIT
                LEFT JOIN DIAGNOSTICOS d ON d.DIAGNOSTICO = r.DIAGNOSTICO
                WHERE r.NO_RADICACION = @noRad AND r.NIT = @nit AND r.NUMERO_IDENTIFICACION = @cedula
                  AND CONVERT(DATE, r.FECHA_RECEPCION) = @fechaRec"

            Dim fi As DateTime = DateTime.MinValue, ff As DateTime = DateTime.MinValue
            Dim dias As Integer = 0
            Dim origen = "", contingencia = "", atencion = "", tramite = ""
            Dim radExacta, radParcial, empExiste, diagExiste As Boolean

            Using cmd As New SqlCommand(sqlTodo, conn)
                cmd.Parameters.AddWithValue("@noRad", noRadicacion)
                cmd.Parameters.AddWithValue("@nit", nit)
                cmd.Parameters.AddWithValue("@cedula", cedula)
                cmd.Parameters.AddWithValue("@fechaRec", fechaRecepcion.Date)
                Using rdr = cmd.ExecuteReader()
                    If rdr.Read() Then
                        DateTime.TryParse(rdr("FECHA_INICIO_INCAPACIDAD").ToString(), fi)
                        DateTime.TryParse(rdr("FECHA_FIN_INCAPACIDAD").ToString(), ff)
                        Integer.TryParse(rdr("DIAS_INCAPACIDAD").ToString(), dias)
                        origen = rdr("ORIGEN_ENFERMEDAD").ToString().Trim()
                        contingencia = rdr("TIPO_CONTINGENCIA").ToString().Trim()
                        atencion = rdr("TIPO_ATENCION").ToString().Trim()
                        tramite = rdr("TRAMITE").ToString().Trim()
                        radExacta = CBool(rdr("RAD_EXACTA"))
                        radParcial = CBool(rdr("RAD_PARCIAL"))
                        empExiste = CBool(rdr("EMP_EXISTE"))
                        diagExiste = CBool(rdr("DIAG_EXISTE"))
                    End If
                End Using
            End Using

            Dim estado As String = "OK"
            If radExacta Then
                estado = "DUPLICADA"
            ElseIf radParcial Then
                estado = "Posible existe"
            ElseIf Not empExiste Then
                estado = "Empleado no existe"
            ElseIf Not diagExiste Then
                estado = "Diagnostico no existe"
            Else
                Dim t = DeterminarTipoTramite(origen, contingencia, atencion, tramite)
                If t <> "ok" Then
                    estado = t
                ElseIf fi <> DateTime.MinValue AndAlso ff <> DateTime.MinValue AndAlso (ff - fi).Days + 1 <> dias Then
                    estado = "Dias incorrectos"
                End If
            End If
            Using cmd As New SqlCommand("UPDATE RADICACIONES_RESULTADO_CARGA SET ESTADO_CARGA = @estado WHERE NO_RADICACION = @noRad AND NIT = @nit AND CONVERT(DATE, FECHA_RECEPCION) = @fechaRec", conn)
                cmd.Parameters.AddWithValue("@estado", estado)
                cmd.Parameters.AddWithValue("@noRad", noRadicacion)
                cmd.Parameters.AddWithValue("@nit", nit)
                cmd.Parameters.AddWithValue("@fechaRec", fechaRecepcion.Date)
                cmd.ExecuteNonQuery()
            End Using
        Catch ex As Exception
            RegistrarLog($"Error actualizando estado: {ex.Message}", "ERROR", _usuario, "ActualizarEstado", noRadicacion)
        End Try
    End Sub

    Private Function DeterminarTipoTramite(origen As String, contingencia As String, atencion As String, tramite As String) As String
        Dim atencion12 As Boolean = (atencion = "1" OrElse atencion = "2")
        Select Case origen
            Case "1"
                Select Case contingencia
                    Case "1", "4"
                        If Not atencion12 Then Return "atencionIncon"
                        Return If(tramite = "1", "ok", "tramiteIncon")
                    Case "5"
                        If Not atencion12 Then Return "atencionIncon"
                        Return If(tramite = "2", "ok", "tramiteIncon")
                    Case "6"
                        If atencion <> "1" Then Return "atencionIncon"
                        Return If(tramite = "3", "ok", "tramiteIncon")
                    Case Else
                        Return "contingenciaIncon"
                End Select
            Case "2"
                If contingencia <> "2" AndAlso contingencia <> "3" Then Return "contingenciaIncon"
                If Not atencion12 Then Return "atencionIncon"
                Return If(tramite = "1", "ok", "tramiteIncon")
            Case Else
                Return "origenIncon"
        End Select
    End Function

    Protected Sub btnEliminar_Click(sender As Object, e As EventArgs) Handles btnEliminar.Click
        Try
            Dim seleccionados As New List(Of Dictionary(Of String, String))
            For Each row As GridViewRow In GridView1.Rows
                If row.RowType <> DataControlRowType.DataRow Then Continue For
                Dim chk As CheckBox = TryCast(row.FindControl("chkSeleccionar"), CheckBox)
                If chk IsNot Nothing AndAlso chk.Checked Then
                    Dim k = GridView1.DataKeys(row.RowIndex).Values
                    seleccionados.Add(New Dictionary(Of String, String) From {
                        {"NoRadicacion", k("NO_RADICACION").ToString().Trim()},
                        {"NumeroIdent", k("NUMERO_IDENTIFICACION").ToString().Trim()},
                        {"NIT", k("NIT").ToString().Trim()}})
                End If
            Next
            If seleccionados.Count = 0 Then
                reportarAdvertencia("No hay registros seleccionados para eliminar.")
                Return
            End If
            Dim eliminados As Integer = 0, movidos As Integer = 0
            Dim errores As New List(Of String)
            For Each reg In seleccionados
                Dim noRad As String = reg("NoRadicacion")
                Dim numIdent As String = reg("NumeroIdent")
                Try
                    Dim p As New List(Of SqlParameter) From {
                        New SqlParameter("@NoRadicacion", noRad),
                        New SqlParameter("@NumeroIdentificacion", numIdent),
                        New SqlParameter("@NIT", reg("NIT")),
                        New SqlParameter("@Usuario", _usuario)
                    }
                    Dim dsRes = cls.EjecutarSPConResultado("SP_EliminarRegistroCarga", p)
                    If dsRes.Tables.Count > 0 AndAlso dsRes.Tables(0).Rows.Count > 0 Then
                        Dim r As DataRow = dsRes.Tables(0).Rows(0)
                        If CBool(r("Exito")) Then
                            eliminados += 1
                            If CBool(r("RegistroMovido")) Then movidos += 1
                            RegistrarLog($"Registro eliminado: {noRad} - {numIdent}", "INFO", _usuario, "EliminarRegistro", noRad)
                        Else
                            errores.Add($"{noRad} ({numIdent}) - {r("Mensaje")}")
                        End If
                    Else
                        errores.Add($"{noRad} ({numIdent}) - No se obtuvo respuesta del SP")
                    End If
                Catch ex As Exception
                    errores.Add($"{noRad} ({numIdent}) - Error: {ex.Message}")
                    RegistrarLog($"Error al eliminar {noRad}: {ex.Message}", "ERROR", _usuario, "EliminarRegistro", noRad)
                End Try
            Next

            If eliminados > 0 Then
                Dim fd As Date = CDate(txtFecDesde.Text)
                Dim fh As Date
                If Not Date.TryParse(txtFecHasta.Text, fh) Then fh = fd
                CargarGridFormularios(fd, fh, NIT_TALMA)
                MostrarBotones()

                Dim sb As New System.Text.StringBuilder()
                sb.AppendLine($"{eliminados} registro(s) eliminado(s) correctamente.")
                If movidos > 0 Then sb.AppendLine($"{movidos} registro(s) duplicado(s) movido(s) a RADICACIONES_REPETIDAS.")
                If errores.Count > 0 Then
                    sb.AppendLine("<br/><br/>Errores encontrados:<br/>" & String.Join("<br/>", errores))
                    reportarAdvertencia(sb.ToString())
                Else
                    reportarExito(sb.ToString())
                End If
            ElseIf errores.Count > 0 Then
                reportarError("No se pudo eliminar ningún registro:<br/>" & String.Join("<br/>", errores))
            End If
        Catch ex As Exception
            reportarError("Error al eliminar registros: " & ex.Message)
            RegistrarLog($"Error general en btnEliminar_Click: {ex.Message}", "ERROR", _usuario, "EliminarRegistro", "")
        End Try
    End Sub
    Protected Sub procesoTalma()
        OcultarMensajes()
        Dim fechaDesde As Date, fechaHasta As Date
        If String.IsNullOrEmpty(txtFecDesde.Text) OrElse String.IsNullOrEmpty(txtFecHasta.Text) Then
            MostrarError("Debe ingresar Fecha Desde y Fecha Hasta antes de buscar.")
            Return
        End If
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
            If Not HacerLoginYCapturarCookies() Then
                MostrarError("No se pudo autenticar en SharePoint. " & String.Join(" | ", _errores.Take(3)))
                Return
            End If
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
        Try
            Dim wait As New WebDriverWait(_driver, TimeSpan.FromSeconds(30))
            wait.Until(Function(d) d.FindElements(By.CssSelector("[data-automationid]")).Count > 0)
        Catch
        End Try

        _archivosDescargados.Clear()
        _errores.Clear()
        Dim sw As Stopwatch = Stopwatch.StartNew()
        RecorrerApiRecursivo(ExtraerRutaCarpetaDesdeUrl(url), fechaDesde, fechaHasta, 0)
        sw.Stop()

        CargarGridFormularios(fechaDesde, fechaHasta, NIT_TALMA)
        MostrarBotones()

        Dim msg As String = $"Procesados {_archivosDescargados.Count} archivo(s) en {sw.Elapsed.TotalSeconds:F0}s."
        If _errores.Count > 0 Then
            MostrarAdvertencia(msg & "<br/>Revisar:<br/>" & String.Join("<br/>", _errores.Take(10)))
        Else
            MostrarExito(msg)
        End If
    End Sub

    Private Function ExtraerRutaCarpetaDesdeUrl(url As String) As String
        Const baseRuta As String = "/personal/julieth_araque_talma_com_co/Documents/SOPORTES INCAPACIDADES 2026"
        If url.Contains("EqOdWIJ") Then Return baseRuta & " - COPIA 1"
        If url.Contains("EpPeshd") Then Return baseRuta & " - COPIA 2"
        Return baseRuta
    End Function

    Private Sub RecorrerApiRecursivo(rutaCarpeta As String, fechaDesde As Date, fechaHasta As Date, nivel As Integer)
        If nivel > MAX_NIVEL Then Return
        Try
            Dim taskFiles = _httpClient.GetStringAsync(String.Format(SP_API, Uri.EscapeDataString(rutaCarpeta)))
            Dim taskFolders = _httpClient.GetStringAsync(String.Format(SP_FOLDERS_API, Uri.EscapeDataString(rutaCarpeta)))
            Try
                Task.WaitAll(taskFiles, taskFolders)
            Catch
            End Try

            If taskFiles.Status = TaskStatus.RanToCompletion Then
                ProcesarArchivosDesdJson(taskFiles.Result, rutaCarpeta, fechaDesde, fechaHasta)
            Else
                AddError($"No se pudieron listar archivos de '{rutaCarpeta}'")
            End If

            If taskFolders.Status = TaskStatus.RanToCompletion Then
                Dim subcarpetas As New List(Of String)()
                Try
                    Dim results As JArray = TryCast(JObject.Parse(taskFolders.Result)("d")?("results"), JArray)
                    If results IsNot Nothing Then
                        For Each f As JToken In results
                            Dim nombre As String = f("Name")?.ToString()
                            If Not String.IsNullOrEmpty(nombre) AndAlso Not nombre.StartsWith("_") AndAlso nombre <> "Forms" Then
                                subcarpetas.Add(f("ServerRelativeUrl")?.ToString())
                            End If
                        Next
                    End If
                Catch ex As Exception
                    AddError($"Error parseando carpetas en {rutaCarpeta}: {ex.Message}")
                End Try
                If subcarpetas.Count > 0 Then
                    Parallel.ForEach(subcarpetas, New ParallelOptions With {.MaxDegreeOfParallelism = 4},
                        Sub(subRuta As String)
                            RecorrerApiRecursivo(subRuta, fechaDesde, fechaHasta, nivel + 1)
                        End Sub)
                End If
            End If
        Catch ex As Exception
            AddError($"Error API en '{rutaCarpeta}': {ex.Message}")
        End Try
    End Sub

    Private Sub ProcesarArchivosDesdJson(json As String, rutaCarpeta As String, fechaDesde As Date, fechaHasta As Date)
        Try
            Dim results As JArray = TryCast(JObject.Parse(json)("d")?("results"), JArray)
            If results Is Nothing OrElse results.Count = 0 Then Return

            For Each f As JToken In results
                Dim nombre As String = f("Name")?.ToString()
                If String.IsNullOrEmpty(nombre) OrElse nombre.StartsWith("~$") Then Continue For

                Dim fechaMod As Date = Date.Today
                DateTime.TryParse(f("TimeLastModified")?.ToString(), fechaMod)
                If fechaMod.Date < fechaDesde.Date OrElse fechaMod.Date > fechaHasta.Date Then Continue For

                Dim extension As String = Path.GetExtension(nombre).ToLower()
                If String.IsNullOrEmpty(extension) Then Continue For

                Dim urlDescarga As String = SP_BASE & "/_layouts/15/download.aspx?SourceUrl=" & Uri.EscapeDataString(f("ServerRelativeUrl")?.ToString())
                DescargarYSubirArchivo(urlDescarga, nombre, rutaCarpeta, fechaMod, extension)
            Next
        Catch ex As Exception
            AddError($"Error procesando archivos en {rutaCarpeta}: {ex.Message}")
        End Try
    End Sub


    Private Sub DescargarYSubirArchivo(urlDescarga As String, nombreArchivo As String, rutaCarpeta As String, fechaMod As Date, extension As String)
        Try
            Dim fileBytes As Byte() = _httpClient.GetByteArrayAsync(urlDescarga).GetAwaiter().GetResult()
            If fileBytes Is Nothing OrElse fileBytes.Length < 10 Then
                AddError($"Archivo vacío o muy pequeño: {nombreArchivo}")
                Return
            End If

            Dim carpetaDestino As String = $"PROCESOS_RADICACION/{NIT_TALMA}/{fechaMod:yyyyMMdd}"
            Dim carpetaPend As String = $"{carpetaDestino}/PENDIENTES"
            Dim nombreDestino As String = SanitizarNombreArchivo(nombreArchivo)
            Dim nombrePend As String = $"PEND_{DateTime.Now:yyyyMMddHHmmssfff}_{nombreDestino}"

            ' 1) Documentos excluidos -> solo PENDIENTES (nada queda afuera)
            If EsDocumentoExcluidoTalma(nombreArchivo, fileBytes) Then
                If Not SubirBytesAzure(fileBytes, nombrePend, carpetaPend, False) Then
                    AddError($"No se pudo guardar en PENDIENTES: {nombreArchivo}")
                End If
                SyncLock _archivosDescargados
                    _archivosDescargados.Add($"[PEND] {nombreArchivo} | documento excluido (licencia remunerada/luto/fallecimiento/permiso acompañamiento)")
                End SyncLock
                RegistrarLog($"Documento excluido en TALMA: {nombreArchivo}", "INFO", _usuario, "DescargarYSubirArchivo", nombreArchivo)
                Return
            End If

            ' 2) API
            Dim nombreApi As String = nombreDestino
            Dim bytesApi As Byte() = PrepararParaApi(fileBytes, nombreDestino, nombreApi)
            Dim resp As JObject = LlamarApiTalma(bytesApi, nombreApi, fechaMod)
            Dim exito As Boolean = resp.Value(Of Boolean?)("exito").GetValueOrDefault(False)
            Dim registros As JArray = TryCast(resp("registros"), JArray)

            Dim subidos As Integer = 0
            Dim yaCargadas As Integer = 0

            If exito AndAlso registros IsNot Nothing AndAlso registros.Count > 0 Then
                For Each r As JToken In registros
                    Dim ced As String = r.Value(Of String)("cedula")
                    Dim fi As Date
                    If String.IsNullOrEmpty(ced) OrElse Not Date.TryParseExact(r.Value(Of String)("fecha_inicio"), "yyyy-MM-dd",
                    Globalization.CultureInfo.InvariantCulture, Globalization.DateTimeStyles.None, fi) Then Continue For

                    If r("advertencias") IsNot Nothing AndAlso r("advertencias").ToString().Contains("Ya estaba cargada") Then
                        yaCargadas += 1
                        Continue For
                    End If

                    Dim b64 As String = r.Value(Of String)("pdf_base64")
                    If String.IsNullOrEmpty(b64) Then b64 = resp.Value(Of String)("pdf_base64")
                    If String.IsNullOrEmpty(b64) Then Continue For

                    If SubirBytesAzure(Convert.FromBase64String(b64), $"{NoRadicacion(ced, fi)}.pdf", $"{carpetaDestino}/{ced}", True) Then
                        subidos += 1
                    End If
                Next
            End If

            If subidos > 0 Then
                SyncLock _archivosDescargados
                    _archivosDescargados.Add($"[OK] {nombreArchivo} | {subidos} registro(s) | {fechaMod:dd/MM/yyyy}")
                End SyncLock
            ElseIf yaCargadas > 0 Then

                SyncLock _archivosDescargados
                    _archivosDescargados.Add($"[DUP] {nombreArchivo} | ya estaba cargada")
                End SyncLock
            Else

                Dim motivo As String = resp.Value(Of String)("error")
                If Not SubirBytesAzure(fileBytes, nombrePend, carpetaPend, False) Then
                    AddError($"{nombreArchivo}: no se pudo guardar ni en PENDIENTES")
                End If
                AddError($"{nombreArchivo}: {If(String.IsNullOrEmpty(motivo), "sin registros", motivo)}")
                RegistrarLog($"API sin registros para {nombreArchivo}: {motivo}", "WARNING", _usuario, "DescargarYSubirArchivo", nombreArchivo)
            End If

        Catch ex As Exception
            Try
                Dim fb As Byte() = _httpClient.GetByteArrayAsync(urlDescarga).GetAwaiter().GetResult()
                Dim cd As String = $"PROCESOS_RADICACION/{NIT_TALMA}/{fechaMod:yyyyMMdd}/PENDIENTES"
                SubirBytesAzure(fb, $"PEND_{DateTime.Now:yyyyMMddHHmmssfff}_{SanitizarNombreArchivo(nombreArchivo)}", cd, False)
            Catch
            End Try
            AddError($"Error procesando '{nombreArchivo}': {ex.Message}")
            RegistrarLog($"Error: {ex.Message}", "ERROR", _usuario, "DescargarYSubirArchivo", nombreArchivo)
        End Try
    End Sub

    Private Function CsvCampo(v As Object) As String
        If v Is Nothing OrElse v Is DBNull.Value Then Return ""
        Dim s As String = v.ToString().Replace(vbCr, " ").Replace(vbLf, " ").Replace("""", """""")
        If s.Contains(";") OrElse s.Contains("""") Then s = """" & s & """"
        Return s
    End Function

    Private Function CsvFecha(v As Object) As String
        If v Is Nothing OrElse v Is DBNull.Value Then Return ""
        Dim d As Date
        Return If(Date.TryParse(v.ToString(), d), d.ToString("yyyyMMdd"), "")
    End Function

    Private Function GenerarCsvTalma(fecha As Date, rutaCsv As String) As Integer
        Const cols As String = "NO_RADICACION;NIT;NUMERO_IDENTIFICACION;FECRECEMP;FECHA_RECEPCION;FECHA_INICIO_INCAPACIDAD;FECHA_FIN_INCAPACIDAD;DIAS_INCAPACIDAD;DIAGNOSTICO;ORIGEN_ENFERMEDAD;TIPO_CONTINGENCIA;TIPO_ATENCION;TRAMITE;DOCUMENTO_ANEXO;TOTAL_DOCUMENTOS_ENTREGADOS;OBSERV;TXTMEDNUMIDE;TXTMEDNOM;TXTMEDRM;TXTMEDTELCTO;TXTNUMINCEPS;FLGREL;FECCAU;VALINC"
        Dim fechas As New HashSet(Of String) From {"FECRECEMP", "FECHA_RECEPCION", "FECHA_INICIO_INCAPACIDAD", "FECHA_FIN_INCAPACIDAD", "FECCAU"}
        Dim nombres As String() = cols.Split(";"c)
        Dim sb As New System.Text.StringBuilder()
        sb.AppendLine(cols)
        Dim n As Integer = 0

        Using cn As New SqlConnection(databaseO)
            cn.Open()
            Using cmd As New SqlCommand($"SELECT {cols.Replace(";", ", ")} FROM RADICACIONES_RESULTADO_CARGA WHERE CONVERT(DATE, FECHA_RECEPCION) = @f AND NIT = @nit ORDER BY NO_RADICACION", cn)
                cmd.Parameters.AddWithValue("@f", fecha.Date)
                cmd.Parameters.AddWithValue("@nit", NIT_TALMA)
                Using rd = cmd.ExecuteReader()
                    While rd.Read()
                        Dim campos As New List(Of String)
                        For Each c In nombres
                            Dim v As Object = rd(c)
                            campos.Add(If(fechas.Contains(c), CsvFecha(v), CsvCampo(v)))
                        Next
                        sb.AppendLine(String.Join(";", campos))
                        n += 1
                    End While
                End Using
            End Using
        End Using

        File.WriteAllText(rutaCsv, sb.ToString(), New System.Text.UTF8Encoding(True))
        Return n
    End Function
    Private Function LlamarApiTalma(fileBytes As Byte(), nombreArchivo As String, fechaMod As Date) As JObject
        Dim nombreSeguro As String = SanitizarNombreArchivo(nombreArchivo)
        _apiSemaforo.Wait()
        Try
            Using content As New Net.Http.MultipartFormDataContent()
                Dim filePart As New Net.Http.ByteArrayContent(fileBytes)
                filePart.Headers.ContentType = New Net.Http.Headers.MediaTypeHeaderValue("application/pdf")
                content.Add(filePart, "file", nombreSeguro)
                content.Add(New Net.Http.StringContent(nombreSeguro), "asunto")
                content.Add(New Net.Http.StringContent(""), "password")
                content.Add(New Net.Http.StringContent("true"), "incluir_pdf")
                content.Add(New Net.Http.StringContent(fechaMod.ToString("yyyy-MM-dd")), "fecha_recepcion")
                content.Add(New Net.Http.StringContent(NIT_TALMA), "nit")
                Using resp = _apiClient.PostAsync(ApiUrl(), content).GetAwaiter().GetResult()
                    Dim body As String = resp.Content.ReadAsStringAsync().GetAwaiter().GetResult()
                    If Not resp.IsSuccessStatusCode Then
                        Throw New Exception($"API {CInt(resp.StatusCode)}: {body.Substring(0, Math.Min(300, body.Length))}")
                    End If
                    Return JObject.Parse(body)
                End Using
            End Using
        Finally
            _apiSemaforo.Release()
        End Try
    End Function
    Private Function EsPdf(b As Byte()) As Boolean
        Dim n As Integer = Math.Min(1024, b.Length)
        Return System.Text.Encoding.ASCII.GetString(b, 0, n).Contains("%PDF-")
    End Function
    Private Function PrepararParaApi(bytes As Byte(), nombre As String, ByRef nombreApi As String) As Byte()
        nombreApi = nombre
        Dim ext As String = Path.GetExtension(nombre).ToLowerInvariant()
        Dim pdfNombre As String = Path.GetFileNameWithoutExtension(nombre) & ".pdf"
        Try
            If EsPdf(bytes) Then
                nombreApi = If(ext = ".pdf", nombre, pdfNombre)
                Return bytes
            End If
            Dim resultado As Byte() = Nothing
            If EXT_IMAGEN.Contains(ext) Then
                resultado = ImagenAPdf(bytes)
            ElseIf ext = ".docx" Then
                resultado = DocxAPdf(bytes)
            ElseIf EXT_TEXTO.Contains(ext) Then
                Dim txt As String = System.Text.Encoding.UTF8.GetString(bytes)
                If ext = ".html" OrElse ext = ".htm" Then txt = HtmlATexto(txt)
                resultado = TextoAPdf(txt)
            ElseIf EXT_OFFICE.Contains(ext) Then
                resultado = LibreOfficeAPdf(bytes, ext)
            End If
            If resultado IsNot Nothing AndAlso resultado.Length > 0 Then
                nombreApi = pdfNombre
                Return resultado
            End If
        Catch ex As Exception
            RegistrarLog($"No se pudo convertir '{nombre}' a PDF: {ex.Message}", "WARNING", _usuario, "ConvertirPDF", nombre)
        End Try
        Return bytes
    End Function
    Private Function ImagenAPdf(bytes As Byte()) As Byte()
        Dim doc As New PdfSharp.Pdf.PdfDocument()
        Dim keep As New List(Of IDisposable)
        Try
            AgregarImagenAPdf(doc, bytes, keep)
            If doc.PageCount = 0 Then Return Nothing
            Using ms As New MemoryStream()
                doc.Save(ms, False)
                Return ms.ToArray()
            End Using
        Finally
            For Each d In keep
                d.Dispose()
            Next
        End Try
    End Function
    Private Sub AgregarImagenAPdf(doc As PdfSharp.Pdf.PdfDocument, bytes As Byte(), keep As List(Of IDisposable))
        Using ms As New MemoryStream(bytes)
            Using img As System.Drawing.Image = System.Drawing.Image.FromStream(ms)
                Dim frames As Integer = 1
                Try
                    frames = img.GetFrameCount(FrameDimension.Page)
                Catch
                End Try
                Dim exif As Integer = 1
                Try
                    If img.PropertyIdList.Contains(&H112) Then exif = img.GetPropertyItem(&H112).Value(0)
                Catch
                End Try
                For i As Integer = 0 To Math.Min(frames, 20) - 1
                    If frames > 1 Then img.SelectActiveFrame(FrameDimension.Page, i)
                    Dim frame As New Bitmap(img.Width, img.Height, PixelFormat.Format24bppRgb)
                    frame.SetResolution(img.HorizontalResolution, img.VerticalResolution)
                    Using g As Graphics = Graphics.FromImage(frame)
                        g.Clear(System.Drawing.Color.White)
                        g.DrawImage(img, 0, 0, img.Width, img.Height)
                    End Using
                    Select Case exif
                        Case 3 : frame.RotateFlip(RotateFlipType.Rotate180FlipNone)
                        Case 6 : frame.RotateFlip(RotateFlipType.Rotate90FlipNone)
                        Case 8 : frame.RotateFlip(RotateFlipType.Rotate270FlipNone)
                    End Select
                    If Math.Min(frame.Width, frame.Height) < 100 Then
                        frame.Dispose()
                        Continue For
                    End If
                    Dim jpg As New MemoryStream()
                    frame.Save(jpg, ImageFormat.Jpeg)
                    keep.Add(jpg)
                    Dim maxW As Double = 595, maxH As Double = 842
                    If frame.Width > frame.Height Then
                        maxW = 842 : maxH = 595
                    End If
                    Dim esc As Double = Math.Min(maxW / frame.Width, maxH / frame.Height)
                    Dim page = doc.AddPage()
                    page.Width = XUnit.FromPoint(frame.Width * esc)
                    page.Height = XUnit.FromPoint(frame.Height * esc)
                    Using gfx As XGraphics = XGraphics.FromPdfPage(page)
                        Dim xi As XImage = XImage.FromStream(jpg)
                        keep.Add(xi)
                        gfx.DrawImage(xi, 0, 0, page.Width.Point, page.Height.Point)
                    End Using
                    frame.Dispose()
                Next
            End Using
        End Using
    End Sub

    Private Sub AgregarTextoAPdf(doc As PdfSharp.Pdf.PdfDocument, texto As String)
        Dim lineas As New List(Of String)
        For Each ln In texto.Replace(vbCr, "").Split(vbLf(0))
            Dim s As String = ln.Replace(vbTab, "    ")
            If s.Length = 0 Then
                lineas.Add("")
            Else
                While s.Length > 100
                    Dim corte As Integer = s.LastIndexOf(" "c, 99)
                    If corte < 40 Then corte = 100
                    lineas.Add(s.Substring(0, corte))
                    s = s.Substring(corte).TrimStart()
                End While
                lineas.Add(s)
            End If
        Next
        Dim font As New XFont("Arial", 9, XFontStyleEx.Regular)

        Const porPagina As Integer = 62
        For k As Integer = 0 To lineas.Count - 1 Step porPagina
            Dim page = doc.AddPage()
            page.Size = PdfSharp.PageSize.A4
            Using gfx As XGraphics = XGraphics.FromPdfPage(page)
                Dim y As Double = 40
                For j As Integer = k To Math.Min(k + porPagina, lineas.Count) - 1
                    gfx.DrawString(lineas(j), font, XBrushes.Black, New XPoint(40, y))
                    y += 12
                Next
            End Using
        Next
    End Sub

    Private Function TextoAPdf(texto As String) As Byte()
        If String.IsNullOrWhiteSpace(texto) Then Return Nothing
        Dim doc As New PdfSharp.Pdf.PdfDocument()
        AgregarTextoAPdf(doc, texto)
        Using ms As New MemoryStream()
            doc.Save(ms, False)
            Return ms.ToArray()
        End Using
    End Function

    Private Function HtmlATexto(h As String) As String
        h = Regex.Replace(h, "(?is)<(script|style).*?</\1>", " ")
        h = Regex.Replace(h, "(?i)<br\s*/?>|</p>|</div>|</tr>", vbLf)
        Return WebUtility.HtmlDecode(Regex.Replace(h, "<[^>]+>", " "))
    End Function

    Private Function DocxAPdf(bytes As Byte()) As Byte()
        Dim doc As New PdfSharp.Pdf.PdfDocument()
        Dim keep As New List(Of IDisposable)
        Try
            Using zip As New ZipArchive(New MemoryStream(bytes), ZipArchiveMode.Read)
                Dim entrada = zip.GetEntry("word/document.xml")
                If entrada Is Nothing Then Return Nothing
                Dim xml As String
                Using sr As New StreamReader(entrada.Open(), System.Text.Encoding.UTF8)
                    xml = sr.ReadToEnd()
                End Using
                xml = xml.Replace("</w:p>", vbLf).Replace("<w:tab/>", vbTab).Replace("<w:br/>", vbLf)
                Dim txt As String = WebUtility.HtmlDecode(Regex.Replace(xml, "<[^>]+>", "")).Trim()
                If txt.Length > 0 Then AgregarTextoAPdf(doc, txt)

                Dim n As Integer = 0
                For Each en In zip.Entries
                    If n >= 12 Then Exit For
                    If Not en.FullName.StartsWith("word/media/", StringComparison.OrdinalIgnoreCase) Then Continue For
                    If Not EXT_IMAGEN.Contains(Path.GetExtension(en.Name).ToLowerInvariant()) Then Continue For
                    Using s = en.Open()
                        Using ms As New MemoryStream()
                            s.CopyTo(ms)
                            Try
                                AgregarImagenAPdf(doc, ms.ToArray(), keep)
                                n += 1
                            Catch
                            End Try
                        End Using
                    End Using
                Next
            End Using
            If doc.PageCount = 0 Then Return Nothing
            Using ms As New MemoryStream()
                doc.Save(ms, False)
                Return ms.ToArray()
            End Using
        Finally
            For Each d In keep
                d.Dispose()
            Next
        End Try
    End Function
    Private Function LibreOfficeAPdf(bytes As Byte(), ext As String) As Byte()
        Dim soffice As String = ConfigurationManager.AppSettings("LibreOfficePath")
        If String.IsNullOrWhiteSpace(soffice) Then soffice = "C:\Program Files\LibreOffice\program\soffice.exe"
        If Not File.Exists(soffice) Then Return Nothing

        Dim dir As String = Path.Combine(Path.GetTempPath(), "lo_" & Guid.NewGuid().ToString("N"))
        Directory.CreateDirectory(dir)
        Try
            Dim entrada As String = Path.Combine(dir, "entrada" & ext)
            File.WriteAllBytes(entrada, bytes)
            Dim perfil As String = New Uri(Path.Combine(dir, "perfil")).AbsoluteUri
            Dim psi As New ProcessStartInfo(soffice, $"--headless --norestore -env:UserInstallation={perfil} --convert-to pdf --outdir ""{dir}"" ""{entrada}""") With {
                .UseShellExecute = False, .CreateNoWindow = True}
            Using p As Process = Process.Start(psi)
                If Not p.WaitForExit(90000) Then
                    Try
                        p.Kill()
                    Catch
                    End Try
                    Return Nothing
                End If
            End Using
            Dim salida As String = Path.Combine(dir, "entrada.pdf")
            Return If(File.Exists(salida), File.ReadAllBytes(salida), Nothing)
        Finally
            Try
                Directory.Delete(dir, True)
            Catch
            End Try
        End Try
    End Function
    Private Sub AsegurarRutaAzure(share As ShareClient, azurePath As String)
        Dim acum As String = ""
        For Each parte In azurePath.Split("/"c)
            If String.IsNullOrEmpty(parte) Then Continue For
            acum = If(acum = "", parte, acum & "/" & parte)
            Dim d = share.GetDirectoryClient(acum)
            If Not d.Exists().Value Then
                Try
                    d.Create()
                Catch ex As RequestFailedException When ex.ErrorCode = "ResourceAlreadyExists"
                End Try
            End If
        Next
    End Sub
    Private Sub SubirBytesDir(dirClient As ShareDirectoryClient, nombre As String, bytes As Byte())
        Dim fc = dirClient.GetFileClient(nombre)
        If fc.Exists().Value Then fc.Delete()
        fc.Create(bytes.Length)
        Dim bloque As Integer = 4 * 1024 * 1024
        Dim offset As Long = 0
        While offset < bytes.Length
            Dim n As Integer = CInt(Math.Min(bloque, bytes.Length - offset))
            Using chunk As New MemoryStream(bytes, CInt(offset), n)
                fc.UploadRange(New HttpRange(offset, n), chunk)
            End Using
            offset += n
        End While
    End Sub
    Private Function SubirBytesAzure(bytes As Byte(), nombreArchivo As String, azurePath As String, sobrescribir As Boolean) As Boolean
        Try
            Dim nombre As String = SanitizarNombreArchivo(nombreArchivo)
            Dim share As New ShareClient(connectionStringAzure, shareName)
            AsegurarRutaAzure(share, azurePath)
            Dim dir = share.GetDirectoryClient(azurePath)
            If Not sobrescribir AndAlso dir.GetFileClient(nombre).Exists().Value Then
                Dim base As String = Path.GetFileNameWithoutExtension(nombre)
                Dim ext As String = Path.GetExtension(nombre)
                Dim n As Integer = 1
                Do
                    nombre = $"{base}_{n}{ext}"
                    n += 1
                Loop While dir.GetFileClient(nombre).Exists().Value
            End If
            SubirBytesDir(dir, nombre, bytes)
            Return dir.GetFileClient(nombre).Exists().Value
        Catch ex As Exception
            RegistrarLog($"Error subiendo a Azure: {ex.Message}", "ERROR", _usuario, "SubirBytesAzure", nombreArchivo)
            Return False
        End Try
    End Function
    Private Sub EnviarZip(carpetaLocal As String, nombreZip As String)
        Dim zipPath As String = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") & ".zip")
        Dim zipBytes As Byte()
        Try
            ZipFile.CreateFromDirectory(carpetaLocal, zipPath)
            zipBytes = File.ReadAllBytes(zipPath)
        Finally
            Try
                If File.Exists(zipPath) Then File.Delete(zipPath)
                Directory.Delete(carpetaLocal, True)
            Catch
            End Try
        End Try
        Response.Clear()
        Response.ContentType = "application/zip"
        Response.AddHeader("Content-Disposition", $"attachment; filename={nombreZip}")
        Response.BinaryWrite(zipBytes)
        Response.Flush()
        Response.End()
    End Sub
    Private Sub ProcesarDirectorioAzureRecursivo(dirClient As ShareDirectoryClient, rutaLocalBase As String, archivos As List(Of String))
        Dim nombreCarpeta As String = dirClient.Name
        If String.IsNullOrEmpty(nombreCarpeta) Then nombreCarpeta = Path.GetFileName(dirClient.Path)
        Dim rutaLocal As String = Path.Combine(rutaLocalBase, nombreCarpeta)
        Directory.CreateDirectory(rutaLocal)
        For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
            If item.IsDirectory Then
                ProcesarDirectorioAzureRecursivo(dirClient.GetSubdirectoryClient(item.Name), rutaLocal, archivos)
            Else
                Try
                    Dim bytes As Byte() = DescargarPDFAzure(dirClient.GetFileClient(item.Name))
                    If item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                        Try
                            Dim pwd As String = If(Regex.IsMatch(nombreCarpeta, "^\d{7,}$"), nombreCarpeta, "")
                            bytes = DesbloquearPdfParaFusion(bytes, pwd, item.Name)
                        Catch
                        End Try
                    End If
                    File.WriteAllBytes(Path.Combine(rutaLocal, item.Name), bytes)
                    archivos.Add(item.Name)
                Catch ex As Exception
                    RegistrarLog($"Error descargando {item.Name}: {ex.Message}", "WARNING", _usuario, "DescargarCarpetaAzure", item.Name)
                End Try
            End If
        Next
    End Sub
    Protected Sub btnDescargarCarpetaAzure_Click(sender As Object, e As EventArgs) Handles btnDescargarCarpetaAzure.Click
        Try
            Dim fecha As Date
            If Not Date.TryParse(txtFecDesde.Text, fecha) Then
                reportarAdvertencia("Debe seleccionar una fecha válida para descargar.")
                Return
            End If
            Dim fc As String = fecha.ToString("yyyyMMdd")
            Dim carpetaLocal As String = Server.MapPath($"~/TempPdfs/DescargaCompleta_{fc}/")
            If Directory.Exists(carpetaLocal) Then Directory.Delete(carpetaLocal, True)
            Directory.CreateDirectory(carpetaLocal)
            Dim dirBase = New ShareClient(connectionStringAzure, shareName).GetDirectoryClient($"PROCESOS_RADICACION/{NIT_TALMA}/{fc}")
            If Not dirBase.Exists().Value Then
                reportarAdvertencia("No existe la carpeta de esa fecha en Azure.")
                Return
            End If
            Dim archivos As New List(Of String)
            ProcesarDirectorioAzureRecursivo(dirBase, carpetaLocal, archivos)

            Dim filasCsv As Integer = 0
            Try
                filasCsv = GenerarCsvTalma(fecha, Path.Combine(carpetaLocal, $"Talma_{fc}.csv"))
            Catch exCsv As Exception
                RegistrarLog($"Error generando CSV: {exCsv.Message}", "ERROR", _usuario, "DescargarCarpetaAzure", "")
            End Try

            If archivos.Count = 0 AndAlso filasCsv = 0 Then
                reportarAdvertencia("No se encontraron archivos para descargar.")
                Return
            End If
            EnviarZip(carpetaLocal, $"Descarga_{fc}.zip")
        Catch ex As Threading.ThreadAbortException
        Catch ex As Exception
            reportarError($"Error al descargar carpeta Azure: {ex.Message}")
            RegistrarLog(ex.ToString(), "ERROR", _usuario, "DescargarCarpetaAzure", "")
        End Try
    End Sub
    Protected Sub btnDescargarPendientes_Click(sender As Object, e As EventArgs) Handles btnDescargarPendientes.Click
        Try
            Dim fecha As Date
            If Not Date.TryParse(txtFecDesde.Text, fecha) Then
                reportarAdvertencia("Debe seleccionar una fecha válida.")
                Return
            End If
            Dim fc As String = fecha.ToString("yyyyMMdd")
            Dim dir = New ShareClient(connectionStringAzure, shareName).GetDirectoryClient($"PROCESOS_RADICACION/{NIT_TALMA}/{fc}/PENDIENTES")
            If Not dir.Exists().Value Then
                reportarAdvertencia("No hay archivos pendientes para esta fecha.")
                Return
            End If
            Dim carpetaLocal As String = Server.MapPath($"~/TempPdfs/Pendientes_{fc}/")
            If Directory.Exists(carpetaLocal) Then Directory.Delete(carpetaLocal, True)
            Directory.CreateDirectory(carpetaLocal)
            Dim n As Integer = 0
            For Each item As ShareFileItem In dir.GetFilesAndDirectories()
                If item.IsDirectory Then Continue For
                Try
                    Dim bytes As Byte() = DescargarPDFAzure(dir.GetFileClient(item.Name))
                    If item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                        Try
                            bytes = DesbloquearPdfParaFusion(bytes, "", item.Name)
                        Catch
                        End Try
                    End If
                    File.WriteAllBytes(Path.Combine(carpetaLocal, item.Name), bytes)
                    n += 1
                Catch ex As Exception
                    RegistrarLog($"Error descargando pendiente {item.Name}: {ex.Message}", "WARNING", _usuario, "DescargarPendientes", item.Name)
                End Try
            Next
            If n = 0 Then
                reportarAdvertencia("No hay archivos pendientes para esta fecha.")
                Return
            End If
            EnviarZip(carpetaLocal, $"Pendientes_{fc}.zip")
        Catch ex As Threading.ThreadAbortException
        Catch ex As Exception
            reportarError($"Error: {ex.Message}")
        End Try
    End Sub
    Private Function CodEmpresaPorNit(nit As String) As String
        Dim dt As DataTable = cls.CargarDT($"SELECT CODEMP FROM EMPRESAS WHERE NIT='{Q(nit)}'")
        Return If(dt IsNot Nothing AndAlso dt.Rows.Count > 0, dt.Rows(0)("CODEMP").ToString().Trim(), "")
    End Function
    Private Function FilaDeBoton(sender As Object) As GridViewRow
        Dim btn As ImageButton = DirectCast(sender, ImageButton)
        Return DirectCast(DirectCast(btn.Parent, TableCell).Parent, GridViewRow)
    End Function
    Protected Sub imgbttCrearDiagnostico_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila = FilaDeBoton(sender)
            Dim k = GridView1.DataKeys(fila.RowIndex).Values
            Dim estado As String = k("ESTADO_CARGA").ToString().Trim()
            Session("empresa") = CodEmpresaPorNit(k("NIT").ToString().Trim())
            Session("origen") = "ProcesoDriveTalma"
            Session("fechaDesde") = txtFecDesde.Text
            Session("fechaHasta") = txtFecHasta.Text
            If EsEstado(estado, "DIAGNOSTICO NO EXISTE") Then
                Session("numeroRadicado") = k("NO_RADICACION").ToString().Trim()
                Response.Redirect("~/RegistrarAjusteDiagnostico.aspx", False)
            Else
                reportarAdvertencia($"El registro tiene estado '{estado}'. Esta acción solo aplica para 'Diagnostico no existe'.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttValidaPosibleExiste_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila = FilaDeBoton(sender)
            Dim k = GridView1.DataKeys(fila.RowIndex).Values
            Dim estado As String = k("ESTADO_CARGA").ToString().Trim()
            If EsEstado(estado, "Posible existe") Then
                Dim fecIni As String = k("FECHA_INICIO_INCAPACIDAD").ToString().Trim()
                Dim fp As DateTime
                If DateTime.TryParse(fecIni, fp) Then fecIni = fp.ToString("dd/MM/yyyy")
                Session("empresa") = CodEmpresaPorNit(k("NIT").ToString().Trim())
                Session("id") = k("ID").ToString().Trim()
                Session("cc") = k("NUMERO_IDENTIFICACION").ToString().Trim()
                Session("fecIni") = fecIni
                Session("diasInc") = k("DIAS_INCAPACIDAD").ToString().Trim()
                Session("diagnos") = k("DIAGNOSTICO").ToString().Trim()
                Session("origenPosibleExiste") = "ProcesoDriveTalma"
                Session("fechaDesde") = txtFecDesde.Text
                Session("fechaHasta") = txtFecHasta.Text
                Response.Redirect("~/RegistrarValPosibleExiste.aspx", False)
            Else
                reportarAdvertencia($"El registro tiene estado '{estado}'. Esta acción solo aplica para 'Posible existe'.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCrearUsuario_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila = FilaDeBoton(sender)
            Dim k = GridView1.DataKeys(fila.RowIndex).Values
            Dim estado As String = k("ESTADO_CARGA").ToString().Trim()
            If EsEstado(estado, "Empleado no existe") Then
                Dim nit As String = k("NIT").ToString().Trim()
                Session("cc") = k("NUMERO_IDENTIFICACION").ToString().Trim()
                Session("nit") = nit
                Session("empresa") = CodEmpresaPorNit(nit)
                Session("fechaDesde") = txtFecDesde.Text
                Session("fechaHasta") = txtFecHasta.Text
                Response.Redirect("~/RegistrarEmpleados.aspx?cargaIncap=DesdeGestorT", False)
            Else
                reportarAdvertencia($"El registro tiene estado '{estado}'. Esta acción solo aplica para 'Empleado no existe'.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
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
            Dim rutaBase As String = Server.MapPath("~/WebDrivers/")
            Directory.CreateDirectory(rutaBase)
            Try
                Dim driverPath As String = DescargarChromeDriverManual(rutaBase, ObtenerVersionChrome())
                If String.IsNullOrEmpty(driverPath) OrElse Not File.Exists(driverPath) Then
                    AddError("No se pudo descargar/instalar ChromeDriver")
                    Return False
                End If
            Catch ex As Exception
                AddError($"Error configurando ChromeDriver: {ex.Message}")
            End Try
            Try
                Dim servicio As ChromeDriverService = ChromeDriverService.CreateDefaultService(rutaBase)
                _driver = New ChromeDriver(servicio, opciones)
                _driver.Manage().Timeouts().PageLoad = TimeSpan.FromSeconds(60)
            Catch ex As Exception
                AddError($"No se pudo iniciar Chrome: {ex.Message}")
                Return False
            End Try
            _driver.Navigate().GoToUrl(SHAREPOINT_URL)
            If Not EsperarLoginManualMejorado(TIMEOUT_LOGIN_SEGUNDOS) Then
                AddError("Tiempo de espera de login agotado")
                Return False
            End If
            If Not _driver.Url.ToLower().Contains("talmamail-my.sharepoint.com") Then
                AddError($"No se pudo autenticar en el dominio correcto. URL actual: {_driver.Url}")
                Return False
            End If
            Dim cookies = _driver.Manage().Cookies.AllCookies
            If cookies Is Nothing OrElse cookies.Count = 0 Then
                AddError("No se capturaron cookies después del login")
                Return False
            End If
            _cookieHeader = String.Join("; ", cookies.Select(Function(c) c.Name & "=" & c.Value))
            Dim handler As New Net.Http.HttpClientHandler() With {.UseCookies = False, .AllowAutoRedirect = True}
            _httpClient = New Net.Http.HttpClient(handler) With {.Timeout = TimeSpan.FromSeconds(120)}
            _httpClient.DefaultRequestHeaders.Add("Cookie", _cookieHeader)
            _httpClient.DefaultRequestHeaders.Add("Accept", "application/json;odata=verbose")
            _httpClient.DefaultRequestHeaders.Add("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36")
            Return True
        Catch ex As Exception
            AddError($"Error en login: {ex.Message}")
            Return False
        End Try
    End Function
    Private Function DescargarChromeDriverManual(rutaDestino As String, chromeVersion As String) As String
        Try
            Dim versionMayor As String = chromeVersion.Split("."c)(0)
            Dim rutaZip As String = Path.Combine(rutaDestino, "chromedriver-win64.zip")
            Dim rutaDriver As String = Path.Combine(rutaDestino, "chromedriver.exe")
            If File.Exists(rutaDriver) Then
                Try
                    Dim vi = FileVersionInfo.GetVersionInfo(rutaDriver)
                    If vi.FileMajorPart.ToString() = versionMayor Then Return rutaDriver
                Catch
                End Try
                Try
                    File.Delete(rutaDriver)
                Catch
                End Try
            End If
            Dim url As String = $"https://edgedl.me.gvt1.com/edgedl/chrome/chrome-for-testing/{chromeVersion}/win64/chromedriver-win64.zip"
            Using client As New WebClient()
                client.DownloadFile(url, rutaZip)
            End Using
            Using archive As ZipArchive = ZipFile.OpenRead(rutaZip)
                For Each entry In archive.Entries
                    If entry.Name = "chromedriver.exe" Then
                        entry.ExtractToFile(rutaDriver, True)
                        Exit For
                    End If
                Next
            End Using
            Try
                File.Delete(rutaZip)
            Catch
            End Try
            Return If(File.Exists(rutaDriver), rutaDriver, "")
        Catch ex As Exception
            Debug.WriteLine($"Error descargando ChromeDriver: {ex.Message}")
            Return ""
        End Try
    End Function
    Private Function ObtenerVersionChrome() As String
        Const porDefecto As String = "150.0.7871.115"
        Try
            Dim rutas As New List(Of String)
            Dim key = Microsoft.Win32.Registry.LocalMachine.OpenSubKey("SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe")
            If key IsNot Nothing Then rutas.Add(key.GetValue("")?.ToString())
            rutas.Add("C:\Program Files\Google\Chrome\Application\chrome.exe")
            rutas.Add("C:\Program Files (x86)\Google\Chrome\Application\chrome.exe")
            For Each r In rutas
                If Not String.IsNullOrEmpty(r) AndAlso File.Exists(r) Then
                    Dim v = FileVersionInfo.GetVersionInfo(r).FileVersion
                    If Not String.IsNullOrEmpty(v) Then Return v
                End If
            Next
        Catch
        End Try
        Return porDefecto
    End Function
    Private Function EsperarLoginManualMejorado(timeoutSegundos As Integer) As Boolean
        Dim inicio As DateTime = DateTime.Now
        Dim espera As TimeSpan = TimeSpan.FromSeconds(timeoutSegundos)
        Dim urlAnterior As String = ""
        Dim sinCambio As Integer = 0
        While (DateTime.Now - inicio) < espera
            Try
                Dim url As String = _driver.Url.ToLower()
                Dim titulo As String = _driver.Title.ToLower()
                Dim dominioOk As Boolean = url.Contains("talmamail-my.sharepoint.com")
                If url <> urlAnterior Then
                    urlAnterior = url
                    sinCambio = 0
                Else
                    sinCambio += 1
                End If
                If dominioOk Then
                    Dim enCarpeta As Boolean = url.Contains("onedrive.aspx") AndAlso url.Contains("soportes%20incapacidades%202026")
                    If enCarpeta Then Return True
                    Dim src As String = _driver.PageSource.ToLower()
                    Dim esLogin As Boolean = url.Contains("login") OrElse url.Contains("signin") OrElse url.Contains("microsoftonline") OrElse
                        src.Contains("iniciar sesión") OrElse src.Contains("sign in") OrElse src.Contains("verification code") OrElse src.Contains("código de verificación")
                    Dim tituloOk As Boolean = titulo.Contains("onedrive") OrElse titulo.Contains("soportes") OrElse titulo.Contains("incapacidades") OrElse
                        titulo.Contains("microsoft") OrElse titulo.Contains("sharepoint")
                    If tituloOk AndAlso src.Length > 2000 AndAlso Not esLogin Then Return True
                    If Not esLogin Then
                        Try
                            If _driver.FindElements(By.CssSelector("[data-automationid='FilePicker'], [data-automationid='CommandBar']")).Count > 0 Then Return True
                        Catch
                        End Try
                    End If
                End If
                Thread.Sleep(If(sinCambio > 10, 2000, 1000))
            Catch
                Thread.Sleep(2000)
            End Try
        End While
        Return False
    End Function
End Class