Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Public Class CargarValorIncap
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            CargarArchivo()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub CargarArchivo()
        Try
            If Not FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Exit Sub
            End If

            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then
                Directory.CreateDirectory(uploadFolderPath)
            End If

            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)

            Dim formatoFecha As String = "yyyy-MM-dd"
            Dim totalIncapLeidas As Integer = 0
            Dim erroresLectura As New List(Of String)

            ' ── Construir XML con todos los registros ──────────────────────
            Dim sb As New System.Text.StringBuilder()
            sb.Append("<R>")

            Using reader As New StreamReader(csvFilePath)
                Dim encabezadoLeido As Boolean = False
                While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine()
                    If String.IsNullOrWhiteSpace(line) Then Exit While
                    If Not encabezadoLeido Then
                        encabezadoLeido = True
                        Continue While
                    End If

                    Dim p As String() = line.Split(";"c)
                    totalIncapLeidas += 1

                    Dim fechaInicio As DateTime
                    Dim fechaFinal As DateTime

                    If Not DateTime.TryParseExact(p(2).Trim(), formatoFecha,
                        CultureInfo.InvariantCulture, DateTimeStyles.None, fechaInicio) Then
                        erroresLectura.Add($"Fila {totalIncapLeidas}: fecha inicio inválida '{p(2).Trim()}'")
                        Continue While
                    End If
                    If Not DateTime.TryParseExact(p(3).Trim(), formatoFecha,
                        CultureInfo.InvariantCulture, DateTimeStyles.None, fechaFinal) Then
                        erroresLectura.Add($"Fila {totalIncapLeidas}: fecha fin inválida '{p(3).Trim()}'")
                        Continue While
                    End If

                    Dim txtMed As String = If(p.Length > 5, p(5).Trim(), "")

                    ' Escapar caracteres especiales XML
                    Dim nit As String = System.Security.SecurityElement.Escape(p(0).Trim())
                    Dim iden As String = System.Security.SecurityElement.Escape(p(1).Trim())
                    Dim val As String = System.Security.SecurityElement.Escape(p(4).Trim())
                    Dim med As String = System.Security.SecurityElement.Escape(txtMed)

                    sb.Append("<I>")
                    sb.Append($"<NIT>{nit}</NIT>")
                    sb.Append($"<ID>{iden}</ID>")
                    sb.Append($"<FI>{fechaInicio:yyyy-MM-dd}</FI>")
                    sb.Append($"<FF>{fechaFinal:yyyy-MM-dd}</FF>")
                    sb.Append($"<VAL>{val}</VAL>")
                    sb.Append($"<MED>{med}</MED>")
                    sb.Append("</I>")
                End While
            End Using

            sb.Append("</R>")
            File.Delete(csvFilePath)

            If totalIncapLeidas = 0 OrElse (totalIncapLeidas = erroresLectura.Count) Then
                reportarAdvertencia("Deben existir datos válidos en el archivo a cargar.")
                Exit Sub
            End If

            ' ── Una sola llamada al SP ─────────────────────────────────────
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@DatosXML", SqlDbType.Xml) With {
            .Value = sb.ToString()
        })

            Dim dsResultado As DataSet = cls.EjecutarSPConResultado(
            "SP_CargarValorIncapacidad", parametros)

            ' ── Conteo de resultados ───────────────────────────────────────
            Dim incapCargaExitosas As Integer = 0
            Dim incapNoCargas As Integer = 0
            Dim numRadIncapNoCargas As New List(Of String)

            For Each row As DataRow In dsResultado.Tables(0).Rows
                If Convert.ToInt32(row("RESULTADO")) = 1 Then
                    incapCargaExitosas += 1
                Else
                    incapNoCargas += 1
                    numRadIncapNoCargas.Add(
                    $"{row("Identificacion")} - {Convert.ToDateTime(row("FechaInicio")):yyyy-MM-dd} - no encontrado en BD")
                End If
            Next

            ' Sumar errores de lectura del CSV
            numRadIncapNoCargas.AddRange(erroresLectura)
            incapNoCargas += erroresLectura.Count

            ' ── Mostrar resultados ─────────────────────────────────────────
            ocultarProcesamientoOk()
            reportarExito("Archivo: " & csvFileName & " fue cargado exitosamente.")
            txtTotalLeidas.Text = totalIncapLeidas.ToString()
            txtNumCargaExitosa.Text = incapCargaExitosas.ToString()
            txtNumCargaError.Text = incapNoCargas.ToString()
            txtNumRadCargaError.Text = String.Join(" | ", numRadIncapNoCargas)

            lblTotalLeidas.Visible = True : txtTotalLeidas.Visible = True
            lblNumCargaExitosa.Visible = True : txtNumCargaExitosa.Visible = True
            lblNumCargaError.Visible = True : txtNumCargaError.Visible = True
            lblNumRadCargaError.Visible = True : txtNumRadCargaError.Visible = True

        Catch ex As Exception
            reportarError(ex.Message)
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
End Class