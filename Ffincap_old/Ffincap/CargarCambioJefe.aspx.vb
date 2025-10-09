Imports System.Globalization
Imports System.IO
Imports Microsoft.ReportingServices.Diagnostics.Internal
Public Class CargarCambioJefe
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("databaseAzure").ConnectionString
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
            cargarArchivo()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarArchivo()
        Try
            Dim nombre As String = Convert.ToString(Session("nombre"))
            If Not FileUploader.HasFile Then Exit Sub
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then
                Directory.CreateDirectory(uploadFolderPath)
            End If
            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)
            Using reader As New StreamReader(csvFilePath)
                Dim isFirstLine As Boolean = True
                While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine()
                    If isFirstLine Then
                        isFirstLine = False
                        Continue While
                    End If
                    Dim parts As String() = line.Split(";"c)
                    If parts.Length < 8 Then
                        Continue While
                    End If
                    Dim identificacion = parts(0).Trim()
                    Dim email = parts(3).Trim()
                    Dim identificacionJefe = parts(4).Trim()
                    Dim emailJefe = parts(7).Trim()
                    Dim updateSql As String = $"UPDATE {database}..EMPLEADOS_FORM SET EMAIL='{email}', EMAIL_JEFE='{emailJefe}', IDENTIFICACION_JEFE='{identificacionJefe}' WHERE NUMERO_IDENTIFICACION='{identificacion}';"
                    cls.EjecutarFormWeb(updateSql)
                    Dim logMessage As String = $"Se modifico el jefe inmediato para el empleado con numero de identificacion: Identificación: {identificacion} y con un Email: {email} el nuevo jefe tiene el suigiente email: {emailJefe}, y su identificacion es {identificacionJefe}"
                    Dim logSql As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES ('{logMessage.Replace("'", "''")}', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '{nombre}', 'CambioJefeFormulario', '{identificacion}')"
                    cls.Ejecutar(logSql)
                End While
                ocultarProcesamientoOk()
                reportarExito($"Archivo: {csvFileName} fue cargado exitosamente.")
            End Using
        Catch ex As Exception
            reportarError($"Error al procesar archivo: {ex.Message}")
        End Try
    End Sub
#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim contentPlaceholder As Control = FindControlRecursive(Page, "ContentPlaceHolder2")
            If contentPlaceholder IsNot Nothing Then
                OcultarControles(contentPlaceholder)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub OcultarControles(parent As Control)
        Dim prefijosOcultos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "gv", "mvi", "File"}
        For Each ctrl As Control In parent.Controls
            If ctrl.ID IsNot Nothing Then
                For Each prefijo In prefijosOcultos
                    If ctrl.ID.StartsWith(prefijo, StringComparison.OrdinalIgnoreCase) Then
                        ctrl.Visible = False
                        Exit For
                    End If
                Next
            End If
            If ctrl.HasControls() Then
                OcultarControles(ctrl)
            End If
        Next
    End Sub
    Private Function FindControlRecursive(root As Control, id As String) As Control
        If root.ID = id Then Return root
        For Each ctrl As Control In root.Controls
            Dim found As Control = FindControlRecursive(ctrl, id)
            If found IsNot Nothing Then Return found
        Next
        Return Nothing
    End Function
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