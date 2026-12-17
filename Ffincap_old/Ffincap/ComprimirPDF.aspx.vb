Imports System.Configuration
Imports System.Diagnostics
Imports System.IO
Imports System.Text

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
#End Region

#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not IsPostBack Then
            LimpiarTemporalesAntiguos()
        End If
    End Sub
#End Region

#Region "Acciones objetos"
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        inicializarError()
        inicializarAdvertencia()
        inicializarExito()
        btnDescargarExcel.Visible = False

        Dim rutaOrigen As String = String.Empty
        Dim rutaDestino As String = String.Empty

        Try
            If Not FileUploader.HasFile Then
                reportarAdvertencia("El archivo PDF es obligatorio.")
                Return
            End If

            If Not Path.GetExtension(FileUploader.FileName).Equals(".pdf", StringComparison.OrdinalIgnoreCase) Then
                reportarAdvertencia("Solo se permiten archivos PDF (.pdf).")
                Return
            End If

            If Not EsPdfValido(FileUploader.FileBytes) Then
                reportarAdvertencia("El archivo no es un PDF válido.")
                Return
            End If

            If Not File.Exists(RutaGhostscript) Then
                reportarError("No se encontró Ghostscript en el servidor: " & RutaGhostscript)
                Return
            End If

            Directory.CreateDirectory(carpetaTemp)
            Dim id As String = Guid.NewGuid().ToString("N")
            rutaOrigen = Path.Combine(carpetaTemp, id & "_in.pdf")
            rutaDestino = Path.Combine(carpetaTemp, id & "_out.pdf")

            FileUploader.SaveAs(rutaOrigen)
            Dim tamOriginal As Long = New FileInfo(rutaOrigen).Length


            Dim clave As String = If(Request.Form("txtClavePdf"), String.Empty)
            Dim errorGs As String = EjecutarGhostscript(rutaOrigen, rutaDestino, clave)
            If errorGs <> String.Empty Then
                reportarError("No fue posible comprimir el PDF. " & errorGs)
                Return
            End If

            Dim tamFinal As Long = New FileInfo(rutaDestino).Length


            If tamFinal >= tamOriginal AndAlso clave = String.Empty Then
                File.Copy(rutaOrigen, rutaDestino, True)
                tamFinal = tamOriginal
                reportarAdvertencia("El PDF ya estaba optimizado; no se pudo reducir más sin perder calidad. Se conserva el original.")
            Else
                If tamFinal >= tamOriginal Then
                    reportarExito("Contraseña removida correctamente. El PDF ya estaba optimizado, su tamaño no cambió.")
                Else
                    Dim ahorro As Double = (1 - (tamFinal / tamOriginal)) * 100
                    Dim prefijoMsg As String = If(clave <> String.Empty, "Contraseña removida y PDF comprimido correctamente.", "PDF comprimido correctamente.")
                    reportarExito(String.Format("{0} Tamaño original: {1} | Tamaño final: {2} | Reducción: {3:0.0}%",
                                                prefijoMsg, FormatearTamano(tamOriginal), FormatearTamano(tamFinal), ahorro))
                End If
            End If


            ViewState("rutaPdf") = rutaDestino
            ViewState("nombreDescarga") = Path.GetFileNameWithoutExtension(FileUploader.FileName) & "_comprimido.pdf"
            btnDescargarExcel.Visible = True

        Catch ex As Exception
            reportarError(ex.Message)
        Finally
            Try
                If rutaOrigen <> String.Empty AndAlso File.Exists(rutaOrigen) Then File.Delete(rutaOrigen)
            Catch
            End Try
        End Try
    End Sub

    Protected Sub btnDescargarExcel_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarExcel.Click
        Try
            Dim ruta As String = TryCast(ViewState("rutaPdf"), String)
            Dim nombre As String = TryCast(ViewState("nombreDescarga"), String)

            If String.IsNullOrEmpty(ruta) OrElse Not File.Exists(ruta) Then
                reportarAdvertencia("El archivo ya no está disponible. Vuelva a comprimirlo.")
                Return
            End If

            Dim bytes As Byte() = File.ReadAllBytes(ruta)
            Try
                File.Delete(ruta)
            Catch
            End Try
            ViewState("rutaPdf") = Nothing

            Response.Clear()
            Response.ContentType = "application/pdf"
            Response.AddHeader("Content-Disposition", "attachment; filename=""" & nombre & """")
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

#Region "Funciones usuario"

    Private Function EjecutarGhostscript(ByVal rutaEntrada As String, ByVal rutaSalida As String, ByVal clave As String) As String
        Dim args As New StringBuilder()

        If clave <> String.Empty Then
            args.Append("-sPDFPassword=" & EscaparArgumento(clave) & " ")
        End If
        args.Append("-sDEVICE=pdfwrite ")
        args.Append("-dCompatibilityLevel=1.5 ")
        args.Append("-dPDFSETTINGS=" & PERFIL_CALIDAD & " ")
        args.Append("-dNOPAUSE -dBATCH -dQUIET -dSAFER ")

        args.Append("-dDetectDuplicateImages=true ")
        args.Append("-dCompressFonts=true -dSubsetFonts=true ")
        args.Append("-dCompressPages=true ")

        args.Append("-dColorImageDownsampleType=/Bicubic -dColorImageResolution=300 -dColorImageDownsampleThreshold=1.5 ")
        args.Append("-dGrayImageDownsampleType=/Bicubic -dGrayImageResolution=300 -dGrayImageDownsampleThreshold=1.5 ")
        args.Append("-dMonoImageDownsampleType=/Subsample -dMonoImageResolution=600 -dMonoImageDownsampleThreshold=1.5 ")
        args.Append("-sOutputFile=""" & rutaSalida & """ ")
        args.Append("""" & rutaEntrada & """")

        Dim psi As New ProcessStartInfo(RutaGhostscript, args.ToString()) With {
            .UseShellExecute = False,
            .CreateNoWindow = True,
            .RedirectStandardError = True,
            .RedirectStandardOutput = True
        }

        Dim salidaError As New StringBuilder()
        Using p As New Process()
            p.StartInfo = psi
            AddHandler p.ErrorDataReceived, Sub(s, ev) If ev.Data IsNot Nothing Then salidaError.AppendLine(ev.Data)
            AddHandler p.OutputDataReceived, Sub(s, ev) If ev.Data IsNot Nothing Then salidaError.AppendLine(ev.Data)
            p.Start()
            p.BeginErrorReadLine()
            p.BeginOutputReadLine()

            If Not p.WaitForExit(TIMEOUT_MS) Then
                Try
                    p.Kill()
                Catch
                End Try
                Return "Se agotó el tiempo de espera al comprimir el archivo."
            End If
            p.WaitForExit()

            If p.ExitCode <> 0 OrElse Not File.Exists(rutaSalida) Then
                If salidaError.ToString().IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    Return "El PDF está protegido: la contraseña es incorrecta o falta indicarla."
                End If
                Return "Ghostscript devolvió un error: " & salidaError.ToString().Trim()
            End If
        End Using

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

    Private Function EsPdfValido(ByVal bytes As Byte()) As Boolean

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

    Private Sub LimpiarTemporalesAntiguos()
        Try
            If Not Directory.Exists(carpetaTemp) Then Return
            For Each f As String In Directory.GetFiles(carpetaTemp, "*.pdf")
                If File.GetCreationTime(f) < DateTime.Now.AddHours(-1) Then
                    Try
                        File.Delete(f)
                    Catch
                    End Try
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