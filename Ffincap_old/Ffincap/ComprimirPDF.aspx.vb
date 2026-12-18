Imports System.Collections.Generic
Imports System.Configuration
Imports System.Diagnostics
Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Runtime.InteropServices
Imports System.Text
Imports System.Text.RegularExpressions
Imports Dib = System.Drawing
Imports Img = System.Drawing.Imaging

Public Class ComprimirPDF
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Private ReadOnly carpetaTemp As String = Path.Combine(Path.GetTempPath(), "ComprimirPDF")

    Private Const GhostscriptPath As String = "C:\Program Files (x86)\gs\gs10.08.0\bin\gswin32c.exe"
    Private ReadOnly Property RutaGhostscript As String
        Get
            Return GhostscriptPath
        End Get
    End Property

    Private Const PERFIL_CALIDAD As String = "/printer"
    Private Const TIMEOUT_MS As Integer = 180000
    Private Const MAX_SEGMENTOS As Integer = 300

    ' Comprimir = reduce tamaño (perfil /printer); SinReducir = conserva la resolución de las imágenes
    Private Enum ModoGs
        Comprimir
        SinReducir
    End Enum

    Private Class ImagenPdf
        Public Ancho As Integer
        Public Alto As Integer
        Public Dpi As Double
        Public Filtro As String
        Public Espacio As String
        Public Datos As Byte()
    End Class
#End Region

#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        LimpiarTemporalesAntiguos()
        If IsPostBack Then
            Dim accion As String = If(Request.Form("accion"), String.Empty)
            If accion <> String.Empty Then
                ProcesarAccion(accion)
            End If
        End If
    End Sub
#End Region

#Region "Acciones objetos"
    Private Sub ProcesarAccion(ByVal accion As String)
        inicializarError()
        inicializarAdvertencia()
        inicializarExito()
        btnDescargarExcel.Visible = False

        ' Borrar el resultado anterior si no se descargó
        TryDelete(TryCast(ViewState("rutaPdf"), String))
        ViewState("rutaPdf") = Nothing

        Dim temporales As New List(Of String)()
        Dim rutaSalida As String = String.Empty
        Dim nombreDescarga As String = String.Empty
        Dim ok As Boolean = False

        Try
            Directory.CreateDirectory(carpetaTemp)
            rutaSalida = Path.Combine(carpetaTemp, Guid.NewGuid().ToString("N") & "_out.pdf")

            If accion <> "imagenes" AndAlso Not File.Exists(RutaGhostscript) Then
                reportarError("No se encontró Ghostscript en el servidor: " & RutaGhostscript)
            Else
                Select Case accion
                    Case "comprimir", "quitar", "quitarcomprimir"
                        ok = ProcesarUnPdf(accion, rutaSalida, nombreDescarga, temporales)
                    Case "unir"
                        ok = UnirPdfs(rutaSalida, nombreDescarga, temporales)
                    Case "organizar"
                        ok = OrganizarPdf(rutaSalida, nombreDescarga, temporales)
                    Case "imagenes"
                        ok = ImagenesAPdf(rutaSalida, nombreDescarga)
                End Select
            End If

            If ok Then
                ViewState("rutaPdf") = rutaSalida
                ViewState("nombreDescarga") = nombreDescarga
                btnDescargarExcel.Visible = True
            End If
        Catch ex As Exception
            ok = False
            reportarError(ex.Message)
        Finally
            If Not ok Then TryDelete(rutaSalida)
            For Each f As String In temporales
                TryDelete(f)
            Next
            MostrarTab(accion)
        End Try
    End Sub

    Private Sub MostrarTab(ByVal accion As String)
        Dim tab As String = "pdf"
        Select Case accion
            Case "unir" : tab = "unir"
            Case "organizar" : tab = "organizar"
            Case "imagenes" : tab = "imagenes"
        End Select
        ClientScript.RegisterStartupScript(Me.GetType(), "mostrarTabInicial", "mostrarTab('" & tab & "');", True)
    End Sub

    Protected Sub btnDescargarExcel_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarExcel.Click
        Try
            Dim ruta As String = TryCast(ViewState("rutaPdf"), String)
            Dim nombre As String = TryCast(ViewState("nombreDescarga"), String)

            If String.IsNullOrEmpty(ruta) OrElse Not File.Exists(ruta) Then
                reportarAdvertencia("El archivo ya no está disponible. Vuelva a procesarlo.")
                Return
            End If
            If String.IsNullOrEmpty(nombre) Then nombre = "resultado.pdf"

            Dim bytes As Byte() = File.ReadAllBytes(ruta)
            TryDelete(ruta)
            ViewState("rutaPdf") = Nothing

            Response.Clear()
            Response.ContentType = "application/pdf"
            Response.AddHeader("Content-Disposition", "attachment; filename=""" & nombre.Replace("""", "") & """; filename*=UTF-8''" & Uri.EscapeDataString(nombre))
            Response.AddHeader("Content-Length", bytes.Length.ToString())
            Response.BinaryWrite(bytes)
            Response.Flush()
            Response.SuppressContent = True
            HttpContext.Current.ApplicationInstance.CompleteRequest()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region

#Region "Operaciones"
    ' ---------- Comprimir / Quitar contraseña / ambas ----------
    Private Function ProcesarUnPdf(ByVal accion As String, ByVal rutaSalida As String, ByRef nombreDescarga As String, ByVal temporales As List(Of String)) As Boolean
        If Not FileUploader.HasFile Then
            reportarAdvertencia("El archivo PDF es obligatorio.")
            Return False
        End If
        If Not ExtensionValida(FileUploader.FileName, ".pdf") Then
            reportarAdvertencia("Solo se permiten archivos PDF (.pdf).")
            Return False
        End If
        If Not EsPdfArchivo(FileUploader.PostedFile) Then
            reportarAdvertencia("El archivo no es un PDF válido.")
            Return False
        End If

        Dim clave As String = If(Request.Form("txtClavePdf"), String.Empty)
        If accion = "comprimir" Then clave = String.Empty
        If accion <> "comprimir" AndAlso clave = String.Empty Then
            reportarAdvertencia("Escriba la contraseña del PDF.")
            Return False
        End If

        Dim nivel As String = If(Request.Form("nivelCompresion"), "normal")
        If nivel <> "alta" AndAlso nivel <> "maxima" Then nivel = "normal"

        Dim rutaOrigen As String = Path.Combine(carpetaTemp, Guid.NewGuid().ToString("N") & "_in.pdf")
        temporales.Add(rutaOrigen)
        FileUploader.SaveAs(rutaOrigen)
        Dim tamOriginal As Long = New FileInfo(rutaOrigen).Length

        Dim modo As ModoGs = If(accion = "quitar", ModoGs.SinReducir, ModoGs.Comprimir)
        Dim args As String = ArgsBase(clave, modo, nivel) & ArgsSalida(rutaSalida, New List(Of String) From {rutaOrigen})
        Dim msgErr As String = EjecutarGs(args, rutaSalida)
        If msgErr <> String.Empty Then
            reportarError("No fue posible procesar el PDF. " & msgErr)
            Return False
        End If

        Dim tamFinal As Long = New FileInfo(rutaSalida).Length
        Dim baseNombre As String = Path.GetFileNameWithoutExtension(Path.GetFileName(FileUploader.FileName))

        Dim sugerencia As String = String.Empty
        If nivel = "normal" Then
            sugerencia = " Pruebe con el nivel de compresión ""Alta"" o ""Máxima""."
        ElseIf nivel = "alta" Then
            sugerencia = " Pruebe con el nivel de compresión ""Máxima""."
        End If

        Select Case accion
            Case "quitar"
                reportarExito("Contraseña removida correctamente. Tamaño: " & FormatearTamano(tamFinal))
                nombreDescarga = baseNombre & "_sin_clave.pdf"
            Case "comprimir"
                nombreDescarga = baseNombre & "_comprimido.pdf"
                If tamFinal >= tamOriginal Then
                    File.Copy(rutaOrigen, rutaSalida, True)
                    If nivel = "maxima" Then
                        reportarAdvertencia("El PDF ya está en su tamaño mínimo; no se pudo reducir más. Se conserva el original.")
                    Else
                        reportarAdvertencia("Con este nivel no se pudo reducir el PDF; se conserva el original." & sugerencia)
                    End If
                Else
                    reportarExito(MensajeReduccion("PDF comprimido correctamente.", tamOriginal, tamFinal) & sugerencia)
                End If
            Case Else
                nombreDescarga = baseNombre & "_sin_clave_comprimido.pdf"
                If tamFinal >= tamOriginal Then
                    reportarExito("Contraseña removida correctamente. Con este nivel no se pudo reducir el tamaño." & sugerencia)
                Else
                    reportarExito(MensajeReduccion("Contraseña removida y PDF comprimido correctamente.", tamOriginal, tamFinal) & sugerencia)
                End If
        End Select
        Return True
    End Function
    Private Function MensajeReduccion(ByVal prefijo As String, ByVal tamOriginal As Long, ByVal tamFinal As Long) As String
        Dim ahorro As Double = (1 - (tamFinal / tamOriginal)) * 100
        Return String.Format("{0} Tamaño original: {1} | Tamaño final: {2} | Reducción: {3:0.0}%",
                             prefijo, FormatearTamano(tamOriginal), FormatearTamano(tamFinal), ahorro)
    End Function

    ' ---------- Unir PDFs ----------
    Private Function UnirPdfs(ByVal rutaSalida As String, ByRef nombreDescarga As String, ByVal temporales As List(Of String)) As Boolean
        Dim archivos As List(Of HttpPostedFile) = ObtenerArchivos("fileUnir")
        If archivos.Count < 2 Then
            reportarAdvertencia("Seleccione al menos 2 archivos PDF para unir.")
            Return False
        End If

        Dim id As String = Guid.NewGuid().ToString("N")
        Dim rutas As New List(Of String)()
        For i As Integer = 0 To archivos.Count - 1
            Dim f As HttpPostedFile = archivos(i)
            If Not ExtensionValida(f.FileName, ".pdf") OrElse Not EsPdfArchivo(f) Then
                reportarAdvertencia("El archivo """ & Path.GetFileName(f.FileName) & """ no es un PDF válido.")
                Return False
            End If
            Dim ruta As String = Path.Combine(carpetaTemp, id & "_" & i.ToString("000") & ".pdf")
            f.SaveAs(ruta)
            temporales.Add(ruta)
            rutas.Add(ruta)
        Next

        Dim args As String = ArgsBase(String.Empty, ModoGs.SinReducir) & ArgsSalida(rutaSalida, rutas)
        Dim msgErr As String = EjecutarGs(args, rutaSalida)
        If msgErr <> String.Empty Then
            If msgErr.StartsWith("El PDF está protegido") Then
                msgErr = "Uno de los PDFs tiene contraseña. Quítela primero con la opción ""Quitar contraseña""."
            End If
            reportarError("No fue posible unir los PDFs. " & msgErr)
            Return False
        End If

        nombreDescarga = "documento_unido.pdf"
        reportarExito("Se unieron " & archivos.Count & " PDFs correctamente. Tamaño: " & FormatearTamano(New FileInfo(rutaSalida).Length))
        Return True
    End Function

    ' ---------- Organizar páginas ----------
    Private Function OrganizarPdf(ByVal rutaSalida As String, ByRef nombreDescarga As String, ByVal temporales As List(Of String)) As Boolean
        Dim archivos As List(Of HttpPostedFile) = ObtenerArchivos("fileOrg")
        If archivos.Count = 0 Then
            reportarAdvertencia("Seleccione el PDF a reorganizar.")
            Return False
        End If
        Dim f As HttpPostedFile = archivos(0)
        If Not ExtensionValida(f.FileName, ".pdf") OrElse Not EsPdfArchivo(f) Then
            reportarAdvertencia("El archivo no es un PDF válido.")
            Return False
        End If

        Dim msgOrden As String = String.Empty
        Dim paginas As List(Of Integer) = ParsearOrden(If(Request.Form("txtOrden"), String.Empty), msgOrden)
        If paginas Is Nothing Then
            reportarAdvertencia(msgOrden)
            Return False
        End If

        Dim clave As String = If(Request.Form("txtClaveOrg"), String.Empty)
        Dim id As String = Guid.NewGuid().ToString("N")
        Dim rutaOrigen As String = Path.Combine(carpetaTemp, id & "_in.pdf")
        temporales.Add(rutaOrigen)
        f.SaveAs(rutaOrigen)

        ' Validar contra el total de páginas (si Ghostscript pudo contarlas)
        Dim total As Integer = ContarPaginas(rutaOrigen, clave)
        If total > 0 Then
            For Each p As Integer In paginas
                If p > total Then
                    reportarAdvertencia("El PDF tiene " & total & " páginas; la página " & p & " no existe.")
                    Return False
                End If
            Next
        End If

        ' Agrupar páginas consecutivas ascendentes en segmentos (menos ejecuciones de Ghostscript)
        Dim segmentos As New List(Of Integer())()
        Dim ini As Integer = paginas(0)
        Dim fin As Integer = paginas(0)
        For i As Integer = 1 To paginas.Count - 1
            If paginas(i) = fin + 1 Then
                fin = paginas(i)
            Else
                segmentos.Add(New Integer() {ini, fin})
                ini = paginas(i)
                fin = paginas(i)
            End If
        Next
        segmentos.Add(New Integer() {ini, fin})

        If segmentos.Count > MAX_SEGMENTOS Then
            reportarAdvertencia("El orden indicado es demasiado fragmentado. Use rangos (por ejemplo 1-10) para agrupar páginas.")
            Return False
        End If

        Dim msgErr As String
        If segmentos.Count = 1 Then
            Dim args As String = ArgsBase(clave, ModoGs.SinReducir) & "-dFirstPage=" & segmentos(0)(0) & " -dLastPage=" & segmentos(0)(1) & " " &
                                 ArgsSalida(rutaSalida, New List(Of String) From {rutaOrigen})
            msgErr = EjecutarGs(args, rutaSalida)
        Else
            Dim partes As New List(Of String)()
            msgErr = String.Empty
            For i As Integer = 0 To segmentos.Count - 1
                Dim rutaParte As String = Path.Combine(carpetaTemp, id & "_p" & i.ToString("000") & ".pdf")
                temporales.Add(rutaParte)
                Dim args As String = ArgsBase(clave, ModoGs.SinReducir) & "-dFirstPage=" & segmentos(i)(0) & " -dLastPage=" & segmentos(i)(1) & " " &
                                     ArgsSalida(rutaParte, New List(Of String) From {rutaOrigen})
                msgErr = EjecutarGs(args, rutaParte)
                If msgErr <> String.Empty Then Exit For
                partes.Add(rutaParte)
            Next
            If msgErr = String.Empty Then
                msgErr = EjecutarGs(ArgsBase(String.Empty, ModoGs.SinReducir) & ArgsSalida(rutaSalida, partes), rutaSalida)
            End If
        End If

        If msgErr <> String.Empty Then
            reportarError("No fue posible reorganizar el PDF. " & msgErr)
            Return False
        End If

        nombreDescarga = Path.GetFileNameWithoutExtension(Path.GetFileName(f.FileName)) & "_organizado.pdf"
        reportarExito("PDF reorganizado correctamente. El nuevo documento tiene " & paginas.Count & " página(s).")
        Return True
    End Function

    Private Function ParsearOrden(ByVal texto As String, ByRef mensaje As String) As List(Of Integer)
        Dim paginas As New List(Of Integer)()
        Dim tokens As String() = texto.Split(New Char() {","c, ";"c, " "c}, StringSplitOptions.RemoveEmptyEntries)
        If tokens.Length = 0 Then
            mensaje = "Escriba el orden de las páginas. Ejemplo: 3,1,2,5-8"
            Return Nothing
        End If

        For Each t As String In tokens
            Dim m As Match = Regex.Match(t, "^(\d+)(?:-(\d+))?$")
            Dim a As Integer
            Dim b As Integer
            If Not m.Success OrElse Not Integer.TryParse(m.Groups(1).Value, a) OrElse a < 1 Then
                mensaje = "Orden no válido cerca de """ & t & """. Ejemplo: 3,1,2,5-8 (las páginas empiezan en 1)."
                Return Nothing
            End If
            If m.Groups(2).Success Then
                If Not Integer.TryParse(m.Groups(2).Value, b) OrElse b < 1 Then
                    mensaje = "Orden no válido cerca de """ & t & """. Ejemplo: 3,1,2,5-8 (las páginas empiezan en 1)."
                    Return Nothing
                End If
                Dim paso As Integer = If(b >= a, 1, -1)
                For p As Integer = a To b Step paso
                    paginas.Add(p)
                    If paginas.Count > 2000 Then
                        mensaje = "Demasiadas páginas en el orden indicado (máximo 2000)."
                        Return Nothing
                    End If
                Next
            Else
                paginas.Add(a)
            End If
            If paginas.Count > 2000 Then
                mensaje = "Demasiadas páginas en el orden indicado (máximo 2000)."
                Return Nothing
            End If
        Next
        Return paginas
    End Function

    ' Devuelve el total de páginas, o -1 si no se pudo determinar
    Private Function ContarPaginas(ByVal ruta As String, ByVal clave As String) As Integer
        Try
            Dim ps As String = ruta.Replace("\", "/").Replace("(", "\(").Replace(")", "\)")
            Dim sb As New StringBuilder("-q -dNODISPLAY -dNOSAFER -dNOPAUSE -dBATCH ")
            If clave <> String.Empty Then
                sb.Append("-sPDFPassword=" & EscaparArgumento(clave) & " ")
            End If
            sb.Append("-c ""(" & ps & ") (r) file runpdfbegin pdfpagecount = quit""")

            Dim salida As String = String.Empty
            Dim codigo As Integer = EjecutarGsCore(sb.ToString(), salida)
            If codigo <> 0 Then Return -1

            Dim resultado As Integer = -1
            For Each linea As String In salida.Split(New Char() {ControlChars.Cr, ControlChars.Lf}, StringSplitOptions.RemoveEmptyEntries)
                Dim n As Integer
                If Integer.TryParse(linea.Trim(), n) Then resultado = n
            Next
            Return resultado
        Catch
            Return -1
        End Try
    End Function

    ' ---------- Imagen(es) a PDF ----------
    Private Function ImagenesAPdf(ByVal rutaSalida As String, ByRef nombreDescarga As String) As Boolean
        Dim archivos As List(Of HttpPostedFile) = ObtenerArchivos("fileImg")
        If archivos.Count = 0 Then
            reportarAdvertencia("Seleccione al menos una imagen.")
            Return False
        End If

        Dim extPermitidas As String() = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff"}
        For Each f As HttpPostedFile In archivos
            If Array.IndexOf(extPermitidas, Path.GetExtension(f.FileName).ToLowerInvariant()) < 0 Then
                reportarAdvertencia("El archivo """ & Path.GetFileName(f.FileName) & """ no es una imagen permitida (JPG, PNG, BMP, GIF, TIFF).")
                Return False
            End If
        Next

        Dim tam As String = If(Request.Form("tamPagina"), "a4")
        Dim msgErr As String = CrearPdfDesdeImagenes(archivos, rutaSalida, tam)
        If msgErr <> String.Empty Then
            reportarError(msgErr)
            Return False
        End If

        If archivos.Count = 1 Then
            nombreDescarga = Path.GetFileNameWithoutExtension(Path.GetFileName(archivos(0).FileName)) & ".pdf"
        Else
            nombreDescarga = "imagenes.pdf"
        End If
        reportarExito("PDF creado con " & archivos.Count & " imagen(es). Tamaño: " & FormatearTamano(New FileInfo(rutaSalida).Length))
        Return True
    End Function
#End Region

#Region "Ghostscript"
    Private Function ArgsBase(ByVal clave As String, ByVal modo As ModoGs, Optional ByVal nivel As String = "normal") As String
        Dim a As New StringBuilder()
        If clave <> String.Empty Then
            a.Append("-sPDFPassword=" & EscaparArgumento(clave) & " ")
        End If
        a.Append("-sDEVICE=pdfwrite -dCompatibilityLevel=1.5 ")
        a.Append("-dNOPAUSE -dBATCH -dQUIET -dSAFER ")
        If modo = ModoGs.Comprimir Then
            Select Case nivel
                Case "maxima"
                    ' Tamaño mínimo: imágenes a 72 dpi, recomprime también los JPG
                    a.Append("-dPDFSETTINGS=/screen ")
                    a.Append("-dPassThroughJPEGImages=false ")
                    a.Append("-dColorImageDownsampleType=/Bicubic -dColorImageResolution=72 -dColorImageDownsampleThreshold=1.0 ")
                    a.Append("-dGrayImageDownsampleType=/Bicubic -dGrayImageResolution=72 -dGrayImageDownsampleThreshold=1.0 ")
                    a.Append("-dMonoImageDownsampleType=/Subsample -dMonoImageResolution=150 -dMonoImageDownsampleThreshold=1.0 ")
                Case "alta"
                    ' Compresión alta: imágenes a 150 dpi, recomprime también los JPG
                    a.Append("-dPDFSETTINGS=/ebook ")
                    a.Append("-dPassThroughJPEGImages=false ")
                    a.Append("-dColorImageDownsampleType=/Bicubic -dColorImageResolution=150 -dColorImageDownsampleThreshold=1.0 ")
                    a.Append("-dGrayImageDownsampleType=/Bicubic -dGrayImageResolution=150 -dGrayImageDownsampleThreshold=1.0 ")
                    a.Append("-dMonoImageDownsampleType=/Subsample -dMonoImageResolution=300 -dMonoImageDownsampleThreshold=1.0 ")
                Case Else
                    ' Normal: solo reduce imágenes que superen los 300 dpi
                    a.Append("-dPDFSETTINGS=" & PERFIL_CALIDAD & " ")
                    a.Append("-dColorImageDownsampleType=/Bicubic -dColorImageResolution=300 -dColorImageDownsampleThreshold=1.5 ")
                    a.Append("-dGrayImageDownsampleType=/Bicubic -dGrayImageResolution=300 -dGrayImageDownsampleThreshold=1.5 ")
                    a.Append("-dMonoImageDownsampleType=/Subsample -dMonoImageResolution=600 -dMonoImageDownsampleThreshold=1.5 ")
            End Select
            a.Append("-dDetectDuplicateImages=true ")
            a.Append("-dCompressFonts=true -dSubsetFonts=true ")
            a.Append("-dCompressPages=true ")
        Else
            a.Append("-dPDFSETTINGS=/prepress ")
            a.Append("-dDownsampleColorImages=false -dDownsampleGrayImages=false -dDownsampleMonoImages=false ")
            a.Append("-dDetectDuplicateImages=true -dCompressFonts=true -dSubsetFonts=true -dCompressPages=true ")
        End If
        Return a.ToString()
    End Function

    Private Function ArgsSalida(ByVal rutaSalida As String, ByVal entradas As List(Of String)) As String
        Dim sb As New StringBuilder("-sOutputFile=""" & rutaSalida & """")
        For Each r As String In entradas
            sb.Append(" """ & r & """")
        Next
        Return sb.ToString()
    End Function

    ' Ejecuta Ghostscript. Devuelve el código de salida (-999 si se agotó el tiempo)
    Private Function EjecutarGsCore(ByVal argumentos As String, ByRef salida As String) As Integer
        Dim sb As New StringBuilder()
        Dim psi As New ProcessStartInfo(RutaGhostscript, argumentos) With {
            .UseShellExecute = False,
            .CreateNoWindow = True,
            .RedirectStandardError = True,
            .RedirectStandardOutput = True
        }

        Dim codigo As Integer
        Using p As New Process()
            p.StartInfo = psi
            AddHandler p.ErrorDataReceived, Sub(s, ev) If ev.Data IsNot Nothing Then sb.AppendLine(ev.Data)
            AddHandler p.OutputDataReceived, Sub(s, ev) If ev.Data IsNot Nothing Then sb.AppendLine(ev.Data)
            p.Start()
            p.BeginErrorReadLine()
            p.BeginOutputReadLine()

            If Not p.WaitForExit(TIMEOUT_MS) Then
                Try
                    p.Kill()
                Catch
                End Try
                salida = String.Empty
                Return -999
            End If
            p.WaitForExit()
            codigo = p.ExitCode
        End Using
        salida = sb.ToString()
        Return codigo
    End Function

    ' Devuelve "" si todo OK, o el mensaje de error
    Private Function EjecutarGs(ByVal argumentos As String, ByVal rutaSalida As String) As String
        Dim salida As String = String.Empty
        Dim codigo As Integer = EjecutarGsCore(argumentos, salida)
        If codigo = -999 Then
            Return "Se agotó el tiempo de espera al procesar el archivo."
        End If
        If codigo <> 0 OrElse Not File.Exists(rutaSalida) Then
            If salida.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0 Then
                Return "El PDF está protegido: la contraseña es incorrecta o falta indicarla."
            End If
            Return "Ghostscript devolvió un error: " & salida.Trim()
        End If
        Return String.Empty
    End Function

    Private Function EscaparArgumento(ByVal valor As String) As String
        Dim sb As New StringBuilder("""")
        Dim barras As Integer = 0
        For Each c As Char In valor
            If c = "\"c Then
                barras += 1
            ElseIf c = """"c Then
                sb.Append("\"c, barras * 2 + 1)
                sb.Append(""""c)
                barras = 0
            Else
                sb.Append("\"c, barras)
                sb.Append(c)
                barras = 0
            End If
        Next
        sb.Append("\"c, barras * 2)
        sb.Append(""""c)
        Return sb.ToString()
    End Function
#End Region

#Region "Imagen a PDF (escritor PDF propio, sin librerías externas)"
    Private Function CrearPdfDesdeImagenes(ByVal archivos As List(Of HttpPostedFile), ByVal rutaSalida As String, ByVal tamPagina As String) As String
        Dim n As Integer = archivos.Count
        Dim offsets(2 + 3 * n) As Long

        Using fs As New FileStream(rutaSalida, FileMode.Create, FileAccess.Write)
            EscribirBytes(fs, New Byte() {&H25, &H50, &H44, &H46, &H2D, &H31, &H2E, &H34, &HA, &H25, &HE2, &HE3, &HCF, &HD3, &HA})

            offsets(1) = fs.Position
            EscribirTexto(fs, "1 0 obj" & vbLf & "<< /Type /Catalog /Pages 2 0 R >>" & vbLf & "endobj" & vbLf)

            Dim kids As New StringBuilder()
            For i As Integer = 0 To n - 1
                kids.Append((3 + 3 * i).ToString() & " 0 R ")
            Next
            offsets(2) = fs.Position
            EscribirTexto(fs, "2 0 obj" & vbLf & "<< /Type /Pages /Kids [" & kids.ToString() & "] /Count " & n.ToString() & " >>" & vbLf & "endobj" & vbLf)

            For i As Integer = 0 To n - 1
                Dim imagen As ImagenPdf
                Try
                    imagen = PrepararImagen(archivos(i))
                Catch ex As Exception
                    Return "No se pudo leer la imagen """ & Path.GetFileName(archivos(i).FileName) & """: " & ex.Message
                End Try

                ' Dimensiones de página y posición de la imagen (en puntos)
                Dim pw As Double
                Dim ph As Double
                Dim x As Double = 0
                Dim y As Double = 0
                Dim w As Double
                Dim h As Double
                If tamPagina = "original" Then
                    w = imagen.Ancho * 72.0 / imagen.Dpi
                    h = imagen.Alto * 72.0 / imagen.Dpi
                    If w > 14000 OrElse h > 14000 Then
                        Dim red As Double = 14000.0 / Math.Max(w, h)
                        w *= red
                        h *= red
                    End If
                    pw = w
                    ph = h
                Else
                    pw = 595.28
                    ph = 841.89
                    If imagen.Ancho > imagen.Alto Then
                        pw = 841.89
                        ph = 595.28
                    End If
                    Dim margen As Double = 28.35
                    Dim esc As Double = Math.Min((pw - 2 * margen) / imagen.Ancho, (ph - 2 * margen) / imagen.Alto)
                    w = imagen.Ancho * esc
                    h = imagen.Alto * esc
                    x = (pw - w) / 2
                    y = (ph - h) / 2
                End If

                Dim pg As Integer = 3 + 3 * i
                Dim ct As Integer = pg + 1
                Dim im As Integer = pg + 2

                offsets(pg) = fs.Position
                EscribirTexto(fs, pg.ToString() & " 0 obj" & vbLf &
                              "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " & Num(pw) & " " & Num(ph) & "] " &
                              "/Resources << /XObject << /Im0 " & im.ToString() & " 0 R >> >> /Contents " & ct.ToString() & " 0 R >>" & vbLf & "endobj" & vbLf)

                Dim contenido As String = "q " & Num(w) & " 0 0 " & Num(h) & " " & Num(x) & " " & Num(y) & " cm /Im0 Do Q"
                offsets(ct) = fs.Position
                EscribirTexto(fs, ct.ToString() & " 0 obj" & vbLf & "<< /Length " & contenido.Length.ToString() & " >>" & vbLf & "stream" & vbLf & contenido & vbLf & "endstream" & vbLf & "endobj" & vbLf)

                offsets(im) = fs.Position
                EscribirTexto(fs, im.ToString() & " 0 obj" & vbLf &
                              "<< /Type /XObject /Subtype /Image /Width " & imagen.Ancho.ToString() & " /Height " & imagen.Alto.ToString() &
                              " /ColorSpace " & imagen.Espacio & " /BitsPerComponent 8 /Filter " & imagen.Filtro &
                              " /Length " & imagen.Datos.Length.ToString() & " >>" & vbLf & "stream" & vbLf)
                EscribirBytes(fs, imagen.Datos)
                EscribirTexto(fs, vbLf & "endstream" & vbLf & "endobj" & vbLf)
                imagen = Nothing
            Next

            Dim posXref As Long = fs.Position
            Dim xref As New StringBuilder()
            xref.Append("xref" & vbLf & "0 " & (3 + 3 * n - 1 + 1).ToString() & vbLf)
            xref.Append("0000000000 65535 f " & vbLf)
            For o As Integer = 1 To 2 + 3 * n
                xref.Append(offsets(o).ToString("0000000000", CultureInfo.InvariantCulture) & " 00000 n " & vbLf)
            Next
            xref.Append("trailer" & vbLf & "<< /Size " & (3 + 3 * n).ToString() & " /Root 1 0 R >>" & vbLf & "startxref" & vbLf & posXref.ToString() & vbLf & "%%EOF" & vbLf)
            EscribirTexto(fs, xref.ToString())
        End Using
        Return String.Empty
    End Function

    Private Function PrepararImagen(ByVal archivo As HttpPostedFile) As ImagenPdf
        archivo.InputStream.Position = 0
        Dim bytes As Byte() = New BinaryReader(archivo.InputStream).ReadBytes(archivo.ContentLength)

        Using ms As New MemoryStream(bytes)
            Using origen As Dib.Image = Dib.Image.FromStream(ms, True, True)
                Dim res As New ImagenPdf()
                Dim dpi As Double = origen.HorizontalResolution
                If dpi < 10 OrElse dpi > 2400 Then dpi = 96
                res.Dpi = dpi

                Dim orient As Integer = 1
                If Array.IndexOf(origen.PropertyIdList, &H112) >= 0 Then
                    orient = CInt(BitConverter.ToUInt16(origen.GetPropertyItem(&H112).Value, 0))
                End If
                Dim esJpeg As Boolean = origen.RawFormat.Equals(Img.ImageFormat.Jpeg)

                ' JPG normal: se incrusta tal cual (sin recompresión, sin pérdida)
                If esJpeg AndAlso orient = 1 AndAlso origen.PixelFormat = Img.PixelFormat.Format24bppRgb Then
                    res.Ancho = origen.Width
                    res.Alto = origen.Height
                    res.Filtro = "/DCTDecode"
                    res.Espacio = "/DeviceRGB"
                    res.Datos = bytes
                    Return res
                End If

                ' Resto de casos: se convierte a RGB (fondo blanco para transparencias) y se aplica la orientación EXIF
                Using bmp As New Dib.Bitmap(origen.Width, origen.Height, Img.PixelFormat.Format24bppRgb)
                    Using g As Dib.Graphics = Dib.Graphics.FromImage(bmp)
                        g.Clear(Dib.Color.White)
                        g.DrawImage(origen, 0, 0, origen.Width, origen.Height)
                    End Using

                    Select Case orient
                        Case 2 : bmp.RotateFlip(Dib.RotateFlipType.RotateNoneFlipX)
                        Case 3 : bmp.RotateFlip(Dib.RotateFlipType.Rotate180FlipNone)
                        Case 4 : bmp.RotateFlip(Dib.RotateFlipType.RotateNoneFlipY)
                        Case 5 : bmp.RotateFlip(Dib.RotateFlipType.Rotate90FlipX)
                        Case 6 : bmp.RotateFlip(Dib.RotateFlipType.Rotate90FlipNone)
                        Case 7 : bmp.RotateFlip(Dib.RotateFlipType.Rotate270FlipX)
                        Case 8 : bmp.RotateFlip(Dib.RotateFlipType.Rotate270FlipNone)
                    End Select

                    res.Ancho = bmp.Width
                    res.Alto = bmp.Height
                    res.Espacio = "/DeviceRGB"

                    If esJpeg Then
                        ' JPG con rotación EXIF: se vuelve a codificar con calidad 95
                        res.Filtro = "/DCTDecode"
                        res.Datos = CodificarJpeg(bmp, 95L)
                    Else
                        res.Filtro = "/FlateDecode"
                        res.Datos = ComprimirZlib(ObtenerRgb(bmp))
                    End If
                End Using
                Return res
            End Using
        End Using
    End Function

    Private Function ObtenerRgb(ByVal bmp As Dib.Bitmap) As Byte()
        Dim w As Integer = bmp.Width
        Dim h As Integer = bmp.Height
        Dim bd As Img.BitmapData = bmp.LockBits(New Dib.Rectangle(0, 0, w, h), Img.ImageLockMode.ReadOnly, Img.PixelFormat.Format24bppRgb)
        Try
            Dim stride As Integer = bd.Stride
            Dim buf(Math.Abs(stride) * h - 1) As Byte
            Marshal.Copy(bd.Scan0, buf, 0, buf.Length)
            Dim salida(w * h * 3 - 1) As Byte
            Dim o As Integer = 0
            For y As Integer = 0 To h - 1
                Dim r As Integer = y * Math.Abs(stride)
                For x As Integer = 0 To w - 1
                    salida(o) = buf(r + 2)
                    salida(o + 1) = buf(r + 1)
                    salida(o + 2) = buf(r)
                    o += 3
                    r += 3
                Next
            Next
            Return salida
        Finally
            bmp.UnlockBits(bd)
        End Try
    End Function

    Private Function CodificarJpeg(ByVal bmp As Dib.Bitmap, ByVal calidad As Long) As Byte()
        Dim codec As Img.ImageCodecInfo = Nothing
        For Each c As Img.ImageCodecInfo In Img.ImageCodecInfo.GetImageEncoders()
            If c.FormatID = Img.ImageFormat.Jpeg.Guid Then
                codec = c
                Exit For
            End If
        Next
        Using ps As New Img.EncoderParameters(1)
            ps.Param(0) = New Img.EncoderParameter(Img.Encoder.Quality, calidad)
            Using ms As New MemoryStream()
                bmp.Save(ms, codec, ps)
                Return ms.ToArray()
            End Using
        End Using
    End Function

    Private Function ComprimirZlib(ByVal datos As Byte()) As Byte()
        Using ms As New MemoryStream()
            ms.WriteByte(&H78)
            ms.WriteByte(&H9C)
            Using ds As New DeflateStream(ms, CompressionLevel.Optimal, True)
                ds.Write(datos, 0, datos.Length)
            End Using
            Dim ad As UInteger = Adler32(datos)
            ms.WriteByte(CByte((ad >> 24) And &HFFUI))
            ms.WriteByte(CByte((ad >> 16) And &HFFUI))
            ms.WriteByte(CByte((ad >> 8) And &HFFUI))
            ms.WriteByte(CByte(ad And &HFFUI))
            Return ms.ToArray()
        End Using
    End Function

    Private Function Adler32(ByVal datos As Byte()) As UInteger
        Dim a As UInteger = 1UI
        Dim b As UInteger = 0UI
        For i As Integer = 0 To datos.Length - 1
            a = (a + datos(i)) Mod 65521UI
            b = (b + a) Mod 65521UI
        Next
        Return (b << 16) Or a
    End Function

    Private Sub EscribirTexto(ByVal fs As Stream, ByVal texto As String)
        EscribirBytes(fs, Encoding.ASCII.GetBytes(texto))
    End Sub

    Private Sub EscribirBytes(ByVal fs As Stream, ByVal datos As Byte())
        fs.Write(datos, 0, datos.Length)
    End Sub

    Private Function Num(ByVal valor As Double) As String
        Return valor.ToString("0.####", CultureInfo.InvariantCulture)
    End Function
#End Region

#Region "Funciones usuario"
    Private Function ObtenerArchivos(ByVal nombreCampo As String) As List(Of HttpPostedFile)
        Dim lista As New List(Of HttpPostedFile)()
        For i As Integer = 0 To Request.Files.Count - 1
            If String.Equals(Request.Files.AllKeys(i), nombreCampo, StringComparison.OrdinalIgnoreCase) Then
                Dim f As HttpPostedFile = Request.Files(i)
                If f IsNot Nothing AndAlso f.ContentLength > 0 Then lista.Add(f)
            End If
        Next
        Return lista
    End Function

    Private Function ExtensionValida(ByVal nombre As String, ByVal ext As String) As Boolean
        Return Path.GetExtension(nombre).Equals(ext, StringComparison.OrdinalIgnoreCase)
    End Function

    Private Function EsPdfArchivo(ByVal f As HttpPostedFile) As Boolean
        Dim cab(4) As Byte
        f.InputStream.Position = 0
        Dim leidos As Integer = f.InputStream.Read(cab, 0, 5)
        f.InputStream.Position = 0
        Return leidos = 5 AndAlso EsPdfValido(cab)
    End Function

    Private Function EsPdfValido(ByVal bytes As Byte()) As Boolean
        ' Todo PDF inicia con "%PDF-"
        If bytes Is Nothing OrElse bytes.Length < 5 Then Return False
        Return bytes(0) = &H25 AndAlso bytes(1) = &H50 AndAlso bytes(2) = &H44 AndAlso bytes(3) = &H46 AndAlso bytes(4) = &H2D
    End Function

    Private Function FormatearTamano(ByVal bytes As Long) As String
        Dim unidades As String() = {"B", "KB", "MB", "GB"}
        Dim valor As Double = bytes
        Dim i As Integer = 0
        While valor >= 1024 AndAlso i < unidades.Length - 1
            valor /= 1024
            i += 1
        End While
        Return String.Format("{0:0.##} {1}", valor, unidades(i))
    End Function

    Private Sub TryDelete(ByVal ruta As String)
        Try
            If Not String.IsNullOrEmpty(ruta) AndAlso File.Exists(ruta) Then File.Delete(ruta)
        Catch
        End Try
    End Sub

    Private Sub LimpiarTemporalesAntiguos()
        Try
            If Not Directory.Exists(carpetaTemp) Then Return
            For Each f As String In Directory.GetFiles(carpetaTemp, "*.pdf")
                If File.GetCreationTime(f) < DateTime.Now.AddHours(-1) Then
                    TryDelete(f)
                End If
            Next
        Catch
        End Try
    End Sub
#End Region

#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim prefijos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "gv", "mvi", "check"}
            Dim content As Control = Page.FindControl("ContentPlaceHolder2")
            If content IsNot Nothing Then
                OcultarControles(content.Controls, prefijos)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub OcultarControles(ByVal controls As ControlCollection, ByVal prefijos As String())
        For Each ctrl As Control In controls
            If ctrl.ID IsNot Nothing Then
                For Each prefijo As String In prefijos
                    If ctrl.ID.StartsWith(prefijo, StringComparison.OrdinalIgnoreCase) Then
                        ctrl.Visible = False
                        Exit For
                    End If
                Next
            End If
            If ctrl.HasControls() Then
                OcultarControles(ctrl.Controls, prefijos)
            End If
        Next
    End Sub
#End Region

#Region "Control Error - Advertencia"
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
    Private Sub inicializarError()
        Try
            Me.lblError.Visible = False
            Me.imgError.Visible = False
        Catch ex As Exception
            Me.lblError.Text = ex.Message
            Me.lblError.Visible = True
            Me.imgError.Visible = True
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
    Private Sub inicializarAdvertencia()
        Try
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
        Catch ex As Exception
            Me.lblAdvertencia.Text = ex.Message
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        End Try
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
    Private Sub inicializarExito()
        Try
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
        Catch ex As Exception
            Me.lblExito.Text = ex.Message
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        End Try
    End Sub
#End Region

#Region "Control Log"
#End Region
End Class