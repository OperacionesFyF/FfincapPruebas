Imports System.IO
Public Class CargaCambioEstado3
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
            Dim totalLeidas As Integer = 0
            Dim exitosas As Integer = 0
            Dim errores As Integer = 0
            Dim noCargados As Integer = 0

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

                    If dataParts.Length < 6 Then
                        errores += 1
                        totalLeidas += 1
                        Continue Do
                    End If

                    totalLeidas += 1

                    Try
                        ' 0) Verificar si el registro está en estado 2, 12 o 3 ANTES de actualizar
                        Dim sqlVerifica As String = "SELECT COUNT(*) AS CANT FROM RADICACIONES " &
                                                    "WHERE NUMRAD='" & dataParts(0).Trim() & "' " &
                                                    "AND NO_RADICACION='" & dataParts(1).Trim() & "' " &
                                                    "AND NIT='" & dataParts(2).Trim() & "' " &
                                                    "AND NUMERO_IDENTIFICACION='" & dataParts(3).Trim() & "' " &
                                                    "AND ESTADO_INCAPACIDAD IN ('2','12','3')"

                        Dim dsVerifica As DataSet = cls.CrearDS(sqlVerifica)
                        Dim existeEnEstado As Boolean = False
                        If dsVerifica IsNot Nothing AndAlso dsVerifica.Tables(0).Rows.Count > 0 Then
                            existeEnEstado = Convert.ToInt32(dsVerifica.Tables(0).Rows(0)("CANT")) > 0
                        End If

                        If Not existeEnEstado Then
                            ' No se puede cargar: no está en estado 2, 12 o 3
                            errores += 1
                            noCargados += 1

                            Try
                                Dim logNoCarga As String = $"No se pudo cambiar el estado: la incapacidad con NO_RADICACION={dataParts(1).Trim()} NIT={dataParts(2).Trim()} ID={dataParts(3).Trim()} no se encuentra en estado 2, 12 o 3."
                                Dim logSqlNoCarga As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                                              "('" & logNoCarga.Replace("'", "''") & "', " &
                                                              "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), " &
                                                              "'WARN', '" & nombre & "', 'CAMBIO ESTADO 12', '" & dataParts(1).Trim() & "')"
                                cls.Ejecutar(logSqlNoCarga)
                            Catch
                            End Try

                            Continue Do
                        End If


                        Dim sql As String = "UPDATE RADICACIONES SET ESTADO_INCAPACIDAD='3' " &
                                        "WHERE NUMRAD='" & dataParts(0).Trim() & "' " &
                                        "AND NO_RADICACION='" & dataParts(1).Trim() & "' " &
                                        "AND NIT='" & dataParts(2).Trim() & "' " &
                                        "AND NUMERO_IDENTIFICACION='" & dataParts(3).Trim() & "' " &
                                        "AND ESTADO_INCAPACIDAD IN ('2','12','3');"
                        cls.Ejecutar(sql)


                        Dim sqlr As String = "UPDATE rtaeps SET CAUDEV='" & dataParts(4).Trim() & "', " &
                                         "OBSERV='" & dataParts(5).Trim() & "' " &
                                         "WHERE NUMRAD='" & dataParts(0).Trim() & "'"
                        cls.Ejecutar(sqlr)

                        ' 3) INSERT log INFO
                        Dim logMessage As String = $"Se actualizó el estado de la incapacidad a '3' para la incapacidad con numero de radicacion: {dataParts(1).Trim()} de la empresa con nit {dataParts(2).Trim()} para el empleado con numero de identificacion {dataParts(3).Trim()}"
                        Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                           "('" & logMessage.Replace("'", "''") & "', " &
                                           "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), " &
                                           "'INFO', '" & nombre & "', 'CAMBIO ESTADO 12', '" & dataParts(1).Trim() & "')"
                        cls.Ejecutar(logSql)

                        ' 4) Actualizar fecha rtaeps
                        mdIncap.ActualizarFecRtaeps(dataParts(0).Trim())

                        exitosas += 1
                        existioDato = True
                    Catch exLinea As Exception
                        errores += 1

                        ' Log del error real (opcional, para diagnóstico)
                        Try
                            Dim logErrMsg As String = "Error al procesar linea NUMRAD=" & dataParts(0).Trim() & ": " & exLinea.Message
                            Dim logErr As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                               "('" & logErrMsg.Replace("'", "''") & "', " &
                                               "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), " &
                                               "'ERROR', '" & nombre & "', 'CAMBIO ESTADO 12', '" & dataParts(1).Trim() & "')"
                            cls.Ejecutar(logErr)
                        Catch

                        End Try
                    End Try
                Loop
            End Using

            If Not existioDato Then
                reportarAdvertencia("Deben existir datos en el archivo a cargar.")
            Else
                ocultarProcesamientoOk()
                ActualizarInterfaz(totalLeidas, exitosas, errores, noCargados)
                reportarExito("Archivo: " & FileUploader.FileName & " fue cargado exitosamente. " &
                          $"Registros procesados: {totalLeidas} | Exitosos: {exitosas} | No cargados: {noCargados} | Errores: {errores}")
            End If

            If File.Exists(csvFilePath) Then
                File.Delete(csvFilePath)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub ActualizarInterfaz(totalLeidas As Integer, exitosas As Integer, errores As Integer, noCargados As Integer)
        Try
            txtTotalLeidas.Text = totalLeidas.ToString()
            txtNumCargaExitosa.Text = exitosas.ToString()
            txtNumCargaError.Text = errores.ToString()
            txtNumNoCargados.Text = noCargados.ToString()

            lblTotalLeidas.Visible = True
            lblNumCargaExitosa.Visible = True
            lblNumCargaError.Visible = True
            lblNumNoCargados.Visible = True

            txtTotalLeidas.Visible = True
            txtNumCargaExitosa.Visible = True
            txtNumCargaError.Visible = True
            txtNumNoCargados.Visible = True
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