Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports System.Security.Cryptography.X509Certificates
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports ClosedXML.Excel
Public Class CargarAutSinPago
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim azureFile As New AzureFile
    Dim gestionarError As New GestionarError
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"

    ' ============================================================
    ' MÉTODO DE AUDITORÍA PARA REGISTRAR ACCIONES
    ' ============================================================
    Private Sub RegistrarAccionUsuario(accion As String, Optional cantidad As Integer = 1)
        Try
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "ANONIMO")
            Dim fechaHoy As Date = Date.Today

            Dim columna As String = ""

            Select Case accion
                ' === CARGAS DE ARCHIVOS ===
                Case "AUT_SIN_PAGO_CARGADOS_TOTAL" : columna = "CANT_AUT_SIN_PAGO_CARGADOS_TOTAL"

                ' === CAMBIOS DE ESTADO ===
                Case "ESTADO_1" : columna = "CANT_ESTADO_1"
                Case "ESTADO_2" : columna = "CANT_ESTADO_2"
                Case "ESTADO_3" : columna = "CANT_ESTADO_3"
                Case "ESTADO_4" : columna = "CANT_ESTADO_4"
                Case "ESTADO_5" : columna = "CANT_ESTADO_5"
                Case "ESTADO_6" : columna = "CANT_ESTADO_6"
                Case "ESTADO_7" : columna = "CANT_ESTADO_7"
                Case "ESTADO_9" : columna = "CANT_ESTADO_9"
                Case "ESTADO_10" : columna = "CANT_ESTADO_10"
                Case "ESTADO_11" : columna = "CANT_ESTADO_11"
                Case "ESTADO_12" : columna = "CANT_ESTADO_12"
                Case "ESTADO_14" : columna = "CANT_ESTADO_14"

                ' === OTRAS ===
                Case "REGISTRO_NUEVO" : columna = "CANT_REGISTROS_NUEVOS"
                Case "ACTUALIZACION" : columna = "CANT_ACTUALIZACIONES"
                Case "PDF_SUBIDO" : columna = "CANT_PDF_SUBIDOS"
                Case "PDF_DESCARGADO" : columna = "CANT_PDF_DESCARGADOS"

                Case Else : Return
            End Select

            Dim sqlAud As String = $"
                IF EXISTS (SELECT 1 FROM AUDITORIA_ACCIONES_USUARIO 
                           WHERE USUARIO = @usuario AND FECHA = @fecha)
                BEGIN
                    UPDATE AUDITORIA_ACCIONES_USUARIO 
                    SET 
                        {columna} = {columna} + @cantidad,
                        TOTAL_ACCIONES = TOTAL_ACCIONES + @cantidad,
                        ULTIMA_ACTUALIZACION = SWITCHOFFSET(GETDATE(), '-05:00')
                    WHERE USUARIO = @usuario AND FECHA = @fecha
                END
                ELSE
                BEGIN
                    INSERT INTO AUDITORIA_ACCIONES_USUARIO (
                        USUARIO, FECHA, {columna}, TOTAL_ACCIONES, ULTIMA_ACTUALIZACION
                    )
                    VALUES (@usuario, @fecha, @cantidad, @cantidad, SWITCHOFFSET(GETDATE(), '-05:00'))
                END
            "

            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@usuario", usuario))
            parametros.Add(New SqlParameter("@fecha", fechaHoy))
            parametros.Add(New SqlParameter("@cantidad", cantidad))
            cls.EjecutarConParametros(sqlAud, parametros)

        Catch ex As Exception
            ' Log silencioso
        End Try
    End Sub
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Not IsPostBack Then
                CargarEPS()
                CargarMeses()
                CargarARL()
            End If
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
    Protected Sub btnResultado_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnResultado.Click
        Try
            Response.Redirect("~/ListadoCargaAutSinPago.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"

    Private Sub CargarMeses()
        Try
            ddlMES.Items.Clear()
            ddlMES.Items.Add(New ListItem("--Seleccionar Mes--", ""))
            ddlMES.Items.Add(New ListItem("ENERO", "ENERO"))
            ddlMES.Items.Add(New ListItem("FEBRERO", "FEBRERO"))
            ddlMES.Items.Add(New ListItem("MARZO", "MARZO"))
            ddlMES.Items.Add(New ListItem("ABRIL", "ABRIL"))
            ddlMES.Items.Add(New ListItem("MAYO", "MAYO"))
            ddlMES.Items.Add(New ListItem("JUNIO", "JUNIO"))
            ddlMES.Items.Add(New ListItem("JULIO", "JULIO"))
            ddlMES.Items.Add(New ListItem("AGOSTO", "AGOSTO"))
            ddlMES.Items.Add(New ListItem("SEPTIEMBRE", "SEPTIEMBRE"))
            ddlMES.Items.Add(New ListItem("OCTUBRE", "OCTUBRE"))
            ddlMES.Items.Add(New ListItem("NOVIEMBRE", "NOVIEMBRE"))
            ddlMES.Items.Add(New ListItem("DICIEMBRE", "DICIEMBRE"))
        Catch ex As Exception
            reportarError("Error al cargar meses: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarEPS()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT UPPER(NOMBRE_EPS) AS NOMBRE_EPS FROM EPSS ORDER BY NOMBRE_EPS"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEPS.DataSource = reader
                ddlEPS.DataTextField = "NOMBRE_EPS"
                ddlEPS.DataValueField = "NOMBRE_EPS"
                ddlEPS.DataBind()
                reader.Close()
            End Using
            ddlEPS.Items.Insert(0, New ListItem("--Seleccionar EPS--", ""))
        Catch ex As Exception
            reportarError("Error al cargar EPS: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarARL()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT UPPER(NOMBRE_ARL) AS NOMBRE_ARL FROM ARLS ORDER BY NOMBRE_ARL"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlARL.DataSource = reader
                ddlARL.DataTextField = "NOMBRE_ARL"
                ddlARL.DataValueField = "NOMBRE_ARL"
                ddlARL.DataBind()
                reader.Close()
            End Using
            ddlARL.Items.Insert(0, New ListItem("--Seleccionar ARL--", ""))
        Catch ex As Exception
            reportarError("Error al cargar ARL: " & ex.Message)
        End Try
    End Sub

    Private Sub CargarArchivo()
        Try
            Dim epsSeleccionada As Boolean = Not String.IsNullOrWhiteSpace(ddlEPS.SelectedValue)
            Dim arlSeleccionada As Boolean = Not String.IsNullOrWhiteSpace(ddlARL.SelectedValue)

            If Not epsSeleccionada AndAlso Not arlSeleccionada Then
                reportarError("Debe seleccionar una EPS o ARL.")
                Return
            End If
            If epsSeleccionada AndAlso arlSeleccionada Then
                reportarError("Solo puede seleccionar EPS o ARL, no ambos.")
                Return
            End If
            If String.IsNullOrWhiteSpace(ddlMES.SelectedValue) Then
                reportarError("Debe seleccionar un mes.")
                Return
            End If

            Dim mesSeleccionado As String = ddlMES.SelectedValue.Trim().ToUpper()
            Dim usuario As String = Session("usuario")
            Dim rutaAzure As String = ""
            Dim entidadSeleccionada As String = ""
            Dim entidadParaSP As String = ""

            If epsSeleccionada Then
                entidadSeleccionada = ddlEPS.SelectedValue.Trim().ToUpper()
                entidadParaSP = entidadSeleccionada
                rutaAzure = $"AUTORIZADO_SIN_PAGO/{mesSeleccionado}/{entidadSeleccionada}"
            Else
                entidadSeleccionada = ddlARL.SelectedValue.Trim().ToUpper()
                If entidadSeleccionada = "SEGUROS BOLIVAR" Then
                    entidadParaSP = "ARL BOLIVAR"
                ElseIf entidadSeleccionada = "COLMENA SEGUROS" Then
                    entidadParaSP = "ARL COLMENA"
                ElseIf entidadSeleccionada = "SURA ARL" Then
                    entidadParaSP = "ARL SURA"
                ElseIf entidadSeleccionada = "POSITIVA" Then
                    entidadParaSP = "ARL POSITIVA"
                End If
                rutaAzure = $"AUTORIZADO_SIN_PAGO/{mesSeleccionado}/{entidadSeleccionada}"
            End If

            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(rutaAzure)
            Dim existeDirectorio As Boolean = directoryClient.Exists().Value

            If Not existeDirectorio Then
                reportarError($"La ruta {rutaAzure} no existe en Azure Storage.")
                Return
            End If

            Dim archivosXlsx As New List(Of ShareFileItem)
            For Each item In directoryClient.GetFilesAndDirectories()
                If Not item.IsDirectory AndAlso item.Name.ToLower().EndsWith(".xlsx") Then
                    archivosXlsx.Add(item)
                End If
            Next

            If archivosXlsx.Count = 0 Then
                reportarAdvertencia($"No se encontraron archivos .xlsx en la ruta {rutaAzure}.")
                Return
            End If

            Dim datosJSON As New List(Of Object)
            Dim totalArchivos As Integer = 0
            Dim archivosExitosos As Integer = 0
            Dim totalLeidos As Integer = 0   ' ← Acumula todos los registros leídos

            For Each archivoItem In archivosXlsx
                Try
                    totalArchivos += 1
                    Dim fileClient As ShareFileClient = directoryClient.GetFileClient(archivoItem.Name)
                    Dim nit As String = ExtraerNitDeNombreArchivo(archivoItem.Name)

                    If String.IsNullOrWhiteSpace(nit) Then
                        If entidadSeleccionada <> "SIN DEFINIR" Then
                            InsertarLog("WARNING", $"No se pudo extraer NIT del archivo: {archivoItem.Name}", usuario, "CargarPagos")
                            Continue For
                        End If
                        InsertarLog("INFO", $"SIN DEFINIR: NIT no encontrado en nombre '{archivoItem.Name}', se leerá del Excel", usuario, "CargarPagos")
                        nit = ""
                    End If

                    Dim tempPath As String = Path.Combine(Path.GetTempPath(), archivoItem.Name)
                    Dim downloadInfo As ShareFileDownloadInfo = fileClient.Download()

                    Using fileStream As New FileStream(tempPath, FileMode.Create)
                        downloadInfo.Content.CopyTo(fileStream)
                    End Using

                    Dim datosArchivo As List(Of Object) = ProcesarArchivoExcel(tempPath, nit, entidadSeleccionada)

                    If datosArchivo IsNot Nothing AndAlso datosArchivo.Count > 0 Then
                        datosJSON.AddRange(datosArchivo)
                        archivosExitosos += 1
                        totalLeidos += datosArchivo.Count
                    End If

                    If File.Exists(tempPath) Then
                        File.Delete(tempPath)
                    End If
                Catch exArchivo As Exception
                    InsertarLog("ERROR", $"Error al procesar archivo {archivoItem.Name}: {exArchivo.Message}", usuario, "CargarPagos")
                End Try
            Next

            If datosJSON.Count = 0 Then
                reportarAdvertencia($"No se procesaron datos de los {totalArchivos} archivos encontrados.")
                Return
            End If

            If totalLeidos > 0 Then
                RegistrarAccionUsuario("AUT_SIN_PAGO_CARGADOS_TOTAL", totalLeidos)
            End If

            Dim jsonSerializer As New System.Web.Script.Serialization.JavaScriptSerializer()
            jsonSerializer.MaxJsonLength = Integer.MaxValue
            Dim jsonString As String = jsonSerializer.Serialize(datosJSON)

            Dim parametros As New List(Of SqlParameter)
            parametros.Add(New SqlParameter("@Usuario", SqlDbType.VarChar, 100) With {.Value = usuario})
            parametros.Add(New SqlParameter("@FechaActual", SqlDbType.DateTime) With {.Value = Date.Now})
            parametros.Add(New SqlParameter("@DatosCSV", SqlDbType.NVarChar, -1) With {.Value = jsonString})
            parametros.Add(New SqlParameter("@EPS", SqlDbType.VarChar, 100) With {.Value = entidadParaSP})

            Dim ds As DataSet = cls.EjecutarSPConResultado("sp_CargaAutorizadaSinPago", parametros)

            If ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = ds.Tables(0).Rows(0)
                Dim totalLeidosSP As Integer = CInt(row("TotalLeidos"))
                Dim cargaExitosos As Integer = CInt(row("CargaExitosos"))
                Dim noCargados As Integer = CInt(row("NoCargados"))
                Dim pagosNoCargados As String = row("PagosNoCargados").ToString()
                Dim existioDato As Boolean = CBool(row("ExistioDato"))
                Dim valorTotalPagado As Decimal = 0
                Dim registrosConsolidados As Integer = 0
                Dim detalleConsolidados As String = "Ninguno"

                Try
                    If row.Table.Columns.Contains("ValorTotalPagado") Then
                        valorTotalPagado = CDec(row("ValorTotalPagado"))
                    End If
                    If row.Table.Columns.Contains("RegistrosConsolidados") Then
                        registrosConsolidados = CInt(row("RegistrosConsolidados"))
                    End If
                    If row.Table.Columns.Contains("DetalleConsolidados") Then
                        detalleConsolidados = row("DetalleConsolidados").ToString()
                    End If
                Catch ex As Exception
                    InsertarLog("WARNING", "No se pudieron leer campos adicionales del resumen: " & ex.Message, Session("usuario"), "CargarPagos")
                End Try

                If existioDato Then
                    ocultarProcesamientoOk()
                    reportarExito($"Se procesaron {archivosExitosos} de {totalArchivos} archivos para {If(epsSeleccionada, "EPS", "ARL")}: {entidadSeleccionada}.")

                    Me.txtTotalLeidos.Text = totalLeidos.ToString()
                    Me.txtNumCargaExitosa.Text = cargaExitosos.ToString()
                    Me.txtNumCargaError.Text = noCargados.ToString()
                    Me.txtNumPagCargaError.Text = pagosNoCargados

                    Me.lblTotalLeidos.Visible = True
                    Me.lblNumCargaExitosa.Visible = True
                    Me.lblNumCargaError.Visible = True
                    Me.lblNumPagCargaError.Visible = True
                    Me.txtTotalLeidos.Visible = True
                    Me.txtNumCargaExitosa.Visible = True
                    Me.txtNumCargaError.Visible = True
                    Me.txtNumPagCargaError.Visible = True
                    Me.btnResultado.Visible = True
                Else
                    reportarAdvertencia("No se procesaron datos de los archivos.")
                End If
            Else
                reportarError("No se obtuvieron resultados del procedimiento almacenado.")
            End If
        Catch ex As Exception
            reportarError("Error al cargar archivos desde Azure: " & ex.Message)
            InsertarLog("ERROR", "Error en CargarArchivosDesdeAzure: " & ex.Message, Session("usuario"), "CargarPagos")
        End Try
    End Sub

    Private Function ProcesarArchivoExcel(rutaArchivo As String, nit As String, eps As String) As List(Of Object)
        Dim datos As New List(Of Object)
        Try
            Using workbook As New XLWorkbook(rutaArchivo)
                Dim worksheet As IXLWorksheet = workbook.Worksheet(1)
                Dim epsUpper = eps.ToUpper()
                Dim filaInicio As Integer = 1
                Select Case epsUpper
                    Case "COMPENSAR"
                        filaInicio = 7
                    Case "EPS SURA"
                        filaInicio = 8
                    Case "SANITAS"
                        filaInicio = 2
                    Case "FAMISANAR"
                        filaInicio = 2
                    Case "POSITIVA"
                        filaInicio = 2
                    Case "SIN DEFINIR"
                        filaInicio = 2
                    Case "NUEVA EPS"
                        filaInicio = 2
                    Case "SEGUROS BOLIVAR"
                        filaInicio = 4
                    Case "SURA ARL"
                        filaInicio = 11
                    Case "SALUD TOTAL"
                        filaInicio = 11
                    Case "COLMENA SEGUROS"
                        filaInicio = 5
                        Dim contenidoCol1 As String = worksheet.Cell(5, 1).GetString().Trim().ToUpper()
                        If contenidoCol1.Contains("INCAPACIDAD") OrElse
                       contenidoCol1.Contains("ATEP") OrElse
                       contenidoCol1.Contains("IDENTIFICACION") OrElse
                       contenidoCol1.Contains("NOMBRE") Then
                            filaInicio = 6
                            InsertarLog("INFO", "COLMENA: Fila 5 detectada como encabezado, iniciando en fila 6", Session("usuario"), "ProcesarExcel")
                        End If
                    Case Else
                        filaInicio = 1
                End Select
                Dim filaActual As Integer = filaInicio
                Dim columnaControl As Integer =
                    If(epsUpper = "COLMENA SEGUROS", 2, 1)
                While Not worksheet.Cell(filaActual, columnaControl).IsEmpty()
                    Try
                        If epsUpper = "COLMENA SEGUROS" Then
                            Dim valorColumna As String = worksheet.Cell(filaActual, columnaControl).GetString().Trim().ToUpper()
                            If valorColumna.Contains("IDENTIFICACION") OrElse
                           valorColumna.Contains("CEDULA") OrElse
                           valorColumna.Contains("NOMBRE") OrElse
                           valorColumna.Contains("DIAS PAGAD") OrElse
                           valorColumna.Contains("DIAS RECONOC") OrElse
                           valorColumna.Contains("INCAPACIDAD") OrElse
                           valorColumna.Contains("FECHA INICIO") OrElse
                           valorColumna = "NO" OrElse
                           valorColumna = "NRO" Then
                                InsertarLog("INFO", $"Fila {filaActual} omitida: encabezado detectado '{valorColumna}'", Session("usuario"), "ProcesarExcel")
                                filaActual += 1
                                Continue While
                            End If
                            Dim valorColumna2 As String = worksheet.Cell(filaActual, 2).GetString().Trim()
                            If Not String.IsNullOrWhiteSpace(valorColumna2) AndAlso
                           (valorColumna2.IndexOf("Subtotales", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                            valorColumna2.IndexOf("Subtotal", StringComparison.OrdinalIgnoreCase) >= 0) Then
                                InsertarLog("INFO", $"Lectura detenida en fila {filaActual}: Encontrado '{valorColumna2}' en columna 2", Session("usuario"), "ProcesarExcel")
                                Exit While
                            End If
                        End If
                        Dim registro As Object = Nothing
                        Select Case epsUpper
                            Case "SANITAS"
                                registro = ProcesarFilaSANITAS(worksheet, filaActual, nit, eps)
                            Case "COMPENSAR"
                                registro = ProcesarFilaCOMPENSAR(worksheet, filaActual, nit, eps)
                            Case "SALUD TOTAL"
                                registro = ProcesarFilaSALUDTOTAL(worksheet, filaActual, nit, eps)
                            Case "SIN DEFINIR"
                                registro = ProcesarFilaGenerica(worksheet, filaActual, nit, eps)
                            Case "FAMISANAR"
                                registro = ProcesarFilaFAMISANAR(worksheet, filaActual, nit, eps)
                        End Select
                        If registro IsNot Nothing Then
                            datos.Add(registro)
                        End If
                    Catch exFila As Exception
                        InsertarLog("WARNING", $"Error en fila {filaActual}: {exFila.Message}", Session("usuario"), "ProcesarExcel")
                    End Try
                    filaActual += 1
                End While
            End Using
        Catch ex As Exception
            InsertarLog("ERROR", $"Error al procesar Excel {rutaArchivo}: {ex.Message}", Session("usuario"), "ProcesarExcel")
        End Try
        Return datos
    End Function
    Private Function ProcesarFilaFAMISANAR(worksheet As IXLWorksheet, fila As Integer, nit As String, eps As String) As Object
        Try
            Dim columna12 As String = worksheet.Cell(fila, 12).GetString().Trim()
            Dim textoEsperado As String = "Los dos (2) primeros días de Incapacidad son a cargo del empleador  no genera reconocimiento por parte de la EPS. Decreto 2943 de 2013."

            If columna12 <> textoEsperado Then
                Return Nothing
            End If

            Dim numId As String = LimpiarNumeroIdentificacion(worksheet.Cell(fila, 2).GetString())
            Dim fecInicio As String = ParseFechaExcel(worksheet.Cell(fila, 5))
            Dim fecFin As String = ParseFechaExcel(worksheet.Cell(fila, 6))
            Dim diasIncap As String = worksheet.Cell(fila, 7).GetString().Trim()

            Return New With {
            .NIT = nit,
            .NumeroIdentificacion = numId,
            .FechaInicio = fecInicio,
            .FechaFin = fecFin,
            .DiasIncap = diasIncap
        }
        Catch ex As Exception
            InsertarLog("ERROR", $"Error en ProcesarFilaFAMISANAR fila {fila}: {ex.Message}", Session("usuario"), "ProcesarExcel")
            Return Nothing
        End Try
    End Function


    Private Function ProcesarFilaSANITAS(worksheet As IXLWorksheet, fila As Integer, nit As String, eps As String) As Object
        Try
            Dim columna12 As String = worksheet.Cell(fila, 26).GetString().Trim()
            Dim textoEsperado As String = "LIQUIDADA"
            Dim DiasPagados As String = worksheet.Cell(fila, 20).GetString().Trim()
            Dim diasIncap As String = worksheet.Cell(fila, 16).GetString().Trim()
            Dim diasAcum As String = worksheet.Cell(fila, 17).GetString().Trim()
            Dim Prorroga As String = worksheet.Cell(fila, 18).GetString().Trim()
            Dim validacion As String = worksheet.Cell(fila, 27).GetString().Trim()
            Dim textoEsperadoP As String = "NO"

            If columna12 <> textoEsperado OrElse DiasPagados <> "0" OrElse diasIncap > 2 OrElse Prorroga <> textoEsperadoP OrElse diasAcum > 2 OrElse validacion = "" Then
                Return Nothing
            End If
            Dim numId As String = LimpiarNumeroIdentificacion(worksheet.Cell(fila, 2).GetString())
            Dim fecInicio As String = ParseFechaExcel(worksheet.Cell(fila, 13))
            Dim fecFin As String = ParseFechaExcel(worksheet.Cell(fila, 14))
            Return New With {
            .NIT = nit,
            .NumeroIdentificacion = numId,
            .FechaInicio = fecInicio,
            .FechaFin = fecFin,
            .DiasIncap = diasIncap
        }
        Catch ex As Exception
            InsertarLog("ERROR", $"Error en ProcesarFilaSANITAS fila {fila}: {ex.Message}", Session("usuario"), "ProcesarExcel")
            Return Nothing
        End Try
    End Function
    Private Function ProcesarFilaGenerica(worksheet As IXLWorksheet, fila As Integer, nit As String, eps As String) As Object
        Try
            Dim NitE As String = worksheet.Cell(fila, 1).GetString().Trim()
            Dim numId As String = LimpiarNumeroIdentificacion(worksheet.Cell(fila, 2).GetString())
            Dim fecInicio As String = ParseFechaExcel(worksheet.Cell(fila, 3))
            Dim fecFin As String = ParseFechaExcel(worksheet.Cell(fila, 4))
            Dim diasIncap As String = worksheet.Cell(fila, 5).GetString().Trim()
            Return New With {
            .NIT = NitE,
            .NumeroIdentificacion = numId,
            .FechaInicio = fecInicio,
            .FechaFin = fecFin,
            .DiasIncap = diasIncap
            }
        Catch ex As Exception
            InsertarLog("ERROR", $"Error fila {fila}: {ex.Message}", Session("usuario"), "ProcesarExcel")
            Return Nothing
        End Try
    End Function
    Private Function ProcesarFilaSALUDTOTAL(worksheet As IXLWorksheet, fila As Integer, nit As String, eps As String) As Object
        Try

            Dim columna12 As String = worksheet.Cell(fila, 19).GetString().Trim()
            Dim textoEsperado As String = "1 y 2 días iniciales no reconocidos por EPS"

            If columna12 <> textoEsperado Then
                Return Nothing
            End If
            Dim numId As String = LimpiarNumeroIdentificacion(worksheet.Cell(fila, 2).GetString())
            Dim fecFin As String = ParseFechaExcel(worksheet.Cell(fila, 9))
            Dim diasIncap As String = worksheet.Cell(fila, 10).GetString().Trim()
            Dim fecInicio As String = ParseFechaExcel(worksheet.Cell(fila, 8))


            Return New With {
                    .NIT = nit,
                    .NumeroIdentificacion = numId,
                    .FechaInicio = fecInicio,
                    .FechaFin = fecFin,
                    .DiasIncap = diasIncap
        }
        Catch ex As Exception
            InsertarLog("ERROR", $"Error en ProcesarCompensar fila {fila}: {ex.Message}", Session("usuario"), "ProcesarExcel")
            Return Nothing
        End Try
    End Function
    Private Function ProcesarFilaCOMPENSAR(worksheet As IXLWorksheet, fila As Integer, nit As String, eps As String) As Object
        Try
            Dim columna16 As String = worksheet.Cell(fila, 17).GetString().Trim()
            If Not columna16.ToUpper().Contains("INCAPACIDAD INICIAL DE 1 Y 2 DIAS QUE DEBE SE RECONOCIDA POR PARTE DEL EMPLEADOR Y/O TRABAJADOR INDEPENDIENTE") Then
                Return Nothing
            End If
            Dim numId As String = LimpiarNumeroIdentificacion(worksheet.Cell(fila, 3).GetString())
            Dim fecInicio As String = ParseFechaExcel(worksheet.Cell(fila, 11))
            Dim fecFin As String = ParseFechaExcel(worksheet.Cell(fila, 13))
            Dim dias As String = worksheet.Cell(fila, 10).GetString().Trim()
            Dim diasInt As Integer
            If Not Integer.TryParse(dias, diasInt) Then
                InsertarLog("WARNING", $"COMPENSAR fila {fila}: días inválido '{dias}' — fila omitida", Session("usuario"), "ProcesarExcel")
                Return Nothing
            End If
            Return New With {
            .NIT = nit,
            .NumeroIdentificacion = numId,
            .FechaInicio = fecInicio,
            .FechaFin = fecFin,
            .DiasReconocidos = diasInt.ToString()
        }
        Catch ex As Exception
            InsertarLog("ERROR", $"Error en ProcesarFilaCOMPENSAR fila {fila}: {ex.Message}", Session("usuario"), "ProcesarExcel")
            Return Nothing
        End Try
    End Function
    Private Function LimpiarNumeroIdentificacion(valor As String) As String
        If String.IsNullOrWhiteSpace(valor) Then Return String.Empty
        Dim limpio As String = Regex.Replace(valor.Trim(), "^(CC|TI|CE|PA)\s*-?\s*", "", RegexOptions.IgnoreCase)
        Dim match As Match = Regex.Match(limpio, "\d+")
        If match.Success Then
            Return match.Value
        End If
        Return String.Empty
    End Function
    Private Function ParseFechaExcel(cell As IXLCell) As String
        Try
            If cell.IsEmpty() Then Return String.Empty
            Dim fecha As DateTime
            If cell.DataType = XLDataType.DateTime Then
                Return cell.GetDateTime().ToString("yyyy-MM-dd")
            End If
            If cell.DataType = XLDataType.Number Then
                Dim numValue As Double = cell.GetDouble()
                If numValue > 10000000 AndAlso numValue < 99999999 Then
                    Dim strFecha As String = numValue.ToString("00000000")
                    If DateTime.TryParseExact(strFecha, "yyyyMMdd",
                                 CultureInfo.InvariantCulture,
                                 DateTimeStyles.None, fecha) Then
                        Return fecha.ToString("yyyy-MM-dd")
                    End If
                End If
                If numValue > 30000 AndAlso numValue < 200000 Then
                    Return DateTime.FromOADate(numValue).ToString("yyyy-MM-dd")
                End If
            End If
            Dim valor As String = cell.GetString().Trim()
            If String.IsNullOrWhiteSpace(valor) Then Return String.Empty
            valor = Regex.Replace(valor, "\s+\d{1,2}:\d{2}:\d{2}.*$", "")
            Dim formatos As String() = {
            "MM/dd/yyyy",
            "dd/MM/yyyy",
            "d/M/yyyy",
            "dd-MM-yyyy",
            "d-M-yyyy",
            "yyyyMMdd",
            "yyyy-MM-dd",
            "yyyy/MM/dd"
        }
            If DateTime.TryParseExact(valor, formatos,
                     CultureInfo.InvariantCulture,
                     DateTimeStyles.None, fecha) Then
                Return fecha.ToString("yyyy-MM-dd")
            End If
            If DateTime.TryParse(valor, CultureInfo.GetCultureInfo("es-CO"),
                DateTimeStyles.None, fecha) Then
                Return fecha.ToString("yyyy-MM-dd")
            End If
            Return String.Empty
        Catch ex As Exception
            Try
                InsertarLog("ERROR", $"Error parseando fecha '{cell.GetString()}': {ex.Message}",
                   Session("usuario"), "ParseFechaExcel")
            Catch
            End Try
            Return String.Empty
        End Try
    End Function
    Private Function ExtraerNitDeNombreArchivo(nombreArchivo As String) As String
        Try
            Dim patron As String = "^(\d+)_"
            Dim match As Match = Regex.Match(nombreArchivo, patron)
            If match.Success Then
                Return match.Groups(1).Value
            End If
            Return String.Empty
        Catch ex As Exception
            Return String.Empty
        End Try
    End Function
    Private Sub InsertarLog(nivel As String, mensaje As String, usuario As String, proceso As String, Optional identificador As Long? = Nothing)
        Try
            Dim idValue As String = If(identificador.HasValue, identificador.Value.ToString(), "NULL")
            Dim sqlLog As String = $"INSERT INTO {database}..logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES (N'{mensaje.Replace("'", "''")}', GETDATE(), N'{nivel}', '{usuario}', '{proceso}', {idValue})"
            cls.Ejecutar(sqlLog)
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
End Class