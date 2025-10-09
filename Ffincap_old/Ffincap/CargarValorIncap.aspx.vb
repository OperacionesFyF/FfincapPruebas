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
        Dim totalIncapLeidas As Integer = 0
        Dim incapCargaExitosas As Integer = 0
        Dim incapNoCargas As Integer = 0
        Dim numRadIncapNoCargas As New List(Of String)
        Dim formatoFecha As String = "yyyyMMdd"
        Dim existioDato As Boolean = False

        ' Declarar estas variables al inicio
        Dim identificacion As String = ""
        Dim nit As String = ""
        Dim fechaInicio As DateTime = DateTime.MinValue
        Dim fechaFinal As DateTime = DateTime.MinValue
        Dim valinc As String = ""
        Dim txtMedTelcto As String = ""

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

            Using reader As New StreamReader(csvFilePath)
                Dim encabezadoLeido As Boolean = False
                While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine()
                    If String.IsNullOrWhiteSpace(line) Then Exit While
                    If Not encabezadoLeido Then
                        encabezadoLeido = True
                        Continue While
                    End If
                    Dim dataParts As String() = line.Split(";"c)

                    totalIncapLeidas += 1
                    nit = dataParts(0).Trim()
                    identificacion = dataParts(1).Trim()
                    valinc = dataParts(4).Trim()
                    txtMedTelcto = If(dataParts.Length > 5, dataParts(5).Trim(), "")

                    If Not DateTime.TryParseExact(dataParts(2).Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaInicio) Then
                        reportarError("No se logró convertir la fecha inicio: " & dataParts(2).Trim())
                        Continue While
                    End If
                    If Not DateTime.TryParseExact(dataParts(3).Trim(), formatoFecha, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaFinal) Then
                        reportarError("No se logró convertir la fecha fin: " & dataParts(3).Trim())
                        Continue While
                    End If

                    Using con As New SqlConnection(database)
                        con.Open()
                        Dim sqlConsulta As String = $"SELECT COUNT(*) FROM {database}..RADICACIONES 
                                                 WHERE NIT = @NIT 
                                                   AND NUMERO_IDENTIFICACION = @Identificacion 
                                                   AND FECHA_INICIO_INCAPACIDAD = @FechaInicio 
                                                   AND FECHA_FIN_INCAPACIDAD = @FechaFin 
                                                   AND ESTADO_INCAPACIDAD NOT IN ('6','8')"
                        Using cmd As New SqlCommand(sqlConsulta, con)
                            cmd.Parameters.AddWithValue("@NIT", nit)
                            cmd.Parameters.AddWithValue("@Identificacion", identificacion)
                            cmd.Parameters.AddWithValue("@FechaInicio", fechaInicio)
                            cmd.Parameters.AddWithValue("@FechaFin", fechaFinal)

                            Dim cantidad As Integer = Convert.ToInt32(cmd.ExecuteScalar())

                            If cantidad > 0 Then
                                Try
                                    Dim sqlUpdate As String = $"UPDATE {database}..RADICACIONES 
                                                           SET VALINC = @Valinc 
                                                           {If(nit = "860015536", ", TXTMEDTELCTO = @TxtMedTelcto", "")}
                                                           WHERE NIT = @NIT 
                                                             AND NUMERO_IDENTIFICACION = @Identificacion 
                                                             AND FECHA_INICIO_INCAPACIDAD = @FechaInicio 
                                                             AND FECHA_FIN_INCAPACIDAD = @FechaFin 
                                                             AND ESTADO_INCAPACIDAD NOT IN ('6','8')"
                                    Using cmdUpd As New SqlCommand(sqlUpdate, con)
                                        cmdUpd.Parameters.AddWithValue("@Valinc", valinc)
                                        cmdUpd.Parameters.AddWithValue("@NIT", nit)
                                        cmdUpd.Parameters.AddWithValue("@Identificacion", identificacion)
                                        cmdUpd.Parameters.AddWithValue("@FechaInicio", fechaInicio)
                                        cmdUpd.Parameters.AddWithValue("@FechaFin", fechaFinal)
                                        If nit = "860015536" Then
                                            cmdUpd.Parameters.AddWithValue("@TxtMedTelcto", txtMedTelcto)
                                        End If
                                        cmdUpd.ExecuteNonQuery()
                                    End Using

                                    RegistrarLog($"Se actualizó el valor incapacidad del empleado con numero de identificacion {identificacion} de la empresa con  nit {nit} con fecha de inicio {fechaInicio} y fin {fechaFinal} de la incapacidad por un valor de {valinc} ", "INFO", Session("usuario"), "CargarArchivo", CLng(identificacion))
                                    incapCargaExitosas += 1
                                    existioDato = True
                                Catch ex As Exception
                                    incapNoCargas += 1
                                    numRadIncapNoCargas.Add($"{identificacion} - {fechaInicio:yyyy-MM-dd} - error inserción")
                                    RegistrarLog($"Error al actualizar VALINC para {identificacion} del NIT {nit}: {ex.Message}", "ERROR", Session("usuario"), "CargarArchivo", CLng(identificacion))
                                End Try
                            Else
                                incapNoCargas += 1
                                numRadIncapNoCargas.Add($"{identificacion} - {fechaInicio:yyyy-MM-dd} - no encontrado en BD")
                            End If
                        End Using
                    End Using
                End While
            End Using

            File.Delete(csvFilePath)

            If Not existioDato Then
                reportarAdvertencia("Deben existir datos en el archivo a cargar.")
            Else
                ocultarProcesamientoOk()
                reportarExito("Archivo: " & csvFileName & " fue cargado exitosamente.")
                txtTotalLeidas.Text = totalIncapLeidas.ToString()
                txtNumCargaExitosa.Text = incapCargaExitosas.ToString()
                txtNumCargaError.Text = incapNoCargas.ToString()
                txtNumRadCargaError.Text = String.Join(" | ", numRadIncapNoCargas)
                lblTotalLeidas.Visible = True
                lblNumCargaExitosa.Visible = True
                lblNumCargaError.Visible = True
                lblNumRadCargaError.Visible = True
                txtTotalLeidas.Visible = True
                txtNumCargaExitosa.Visible = True
                txtNumCargaError.Visible = True
                txtNumRadCargaError.Visible = True
            End If

        Catch ex As Exception

            incapNoCargas += 1
            numRadIncapNoCargas.Add($"{identificacion} - {fechaInicio:yyyy-MM-dd} - error inserción")
            RegistrarLog($"Error crítico al procesar archivo para {identificacion} del NIT {nit}: {ex.Message}", "ERROR", User.Identity.Name, "CargarArchivo", If(identificacion <> "", CLng(identificacion), Nothing))
        End Try
    End Sub


    Private Sub RegistrarLog(mensaje As String, nivel As String, usuario As String, proceso As String, identificador As Long?)
        Try
            Using con As New SqlConnection(database)
                con.Open()
                Dim sqlLog As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                   "VALUES (@Mensaje, GETDATE(), @Nivel, @Usuario, @Proceso, @Identificador)"
                Using cmd As New SqlCommand(sqlLog, con)
                    cmd.Parameters.AddWithValue("@Mensaje", mensaje)
                    cmd.Parameters.AddWithValue("@Nivel", nivel)
                    cmd.Parameters.AddWithValue("@Usuario", usuario)
                    cmd.Parameters.AddWithValue("@Proceso", proceso)
                    If identificador.HasValue Then
                        cmd.Parameters.AddWithValue("@Identificador", identificador.Value)
                    Else
                        cmd.Parameters.AddWithValue("@Identificador", DBNull.Value)
                    End If
                    cmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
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