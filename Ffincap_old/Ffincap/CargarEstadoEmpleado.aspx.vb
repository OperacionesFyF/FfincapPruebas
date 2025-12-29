Imports System.Data
Imports System.IO
Imports System.Data.OleDb
Imports iText.Layout.Element
Public Class CargarEstadoEmpleado
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim mdIncap As New ModelIncapacidad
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
            Dim nombre As String = Session("nombre")
            If Not Me.FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Return
            End If
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then
                Directory.CreateDirectory(uploadFolderPath)
            End If
            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)
            Dim existioDato As Boolean = False
            Using reader As New StreamReader(csvFilePath)
                Dim leeCsvEncabezado As Boolean = False
                Do While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine().Trim()
                    If String.IsNullOrEmpty(line) Then
                        Continue Do
                    End If
                    If Not leeCsvEncabezado Then
                        leeCsvEncabezado = True
                        Continue Do
                    End If
                    Dim dataParts As String() = line.Split(";"c)
                    If dataParts.Length < 4 Then
                        Continue Do
                    End If
                    Dim sql As String = "UPDATE RADICACIONES SET ESTADO_INCAPACIDAD='12' " &
                                    "WHERE NUMRAD='" & dataParts(0).Trim() & "' AND NO_RADICACION='" & dataParts(1).Trim() &
                                    "' AND NIT='" & dataParts(2).Trim() & "' AND NUMERO_IDENTIFICACION='" & dataParts(3).Trim() &
                                    "' AND ESTADO_INCAPACIDAD IN ('3','9');"
                    cls.Ejecutar(sql)
                    Dim logMessage As String = String.Format($"Se actualizó el estado de la incapacidad a '12' para la incapacidad con numero de radicacion: {dataParts(1).Trim()} de la empresa con nit {dataParts(2).Trim()} para el empleado con numero de identificacion {dataParts(3).Trim()}",
                                                          dataParts(3).Trim(), dataParts(1).Trim(), dataParts(2).Trim())
                    Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                       "('" & logMessage.Replace("'", "''") & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & nombre & "', 'CAMBIO ESTADO 12', '" & dataParts(1).Trim() & "')"
                    cls.Ejecutar(logSql)
                    mdIncap.ActualizarFecRtaeps(dataParts(0).Trim())
                    existioDato = True
                Loop
            End Using
            If Not existioDato Then
                reportarAdvertencia("Deben existir datos en el archivo a cargar.")
            Else
                ocultarProcesamientoOk()
                reportarExito("Archivo: " & FileUploader.FileName & " fue cargado exitosamente.")
            End If
            File.Delete(csvFilePath)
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
#Region "Control Log"
#End Region
End Class