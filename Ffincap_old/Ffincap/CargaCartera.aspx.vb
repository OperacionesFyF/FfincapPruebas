Imports System.Data.SqlClient
Imports System.IO
Imports System.Threading.Tasks
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports Azure.Identity
Imports ClosedXML.Excel
Imports Microsoft.Graph

Public Class CargaCartera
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
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs)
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
            If Not FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Exit Sub
            End If
            Dim fechaActual As String = TimeZoneInfo.ConvertTime(DateTime.Now,
                TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")
            ).ToString("yyyy-MM-dd HH:mm:ss")
            Dim totalIncapLeidas, empleadosCargaExitosas, numEmpleadosNoCargas As Integer
            Dim listaNoCargados As New List(Of String)
            Dim resumenDiferencias As New System.Text.StringBuilder()
            Dim dtResumen As DataTable = CrearTablaResumen()
            Dim dtCoincidencias As DataTable = CrearTablaCoincidencias()
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            Directory.CreateDirectory(uploadFolderPath)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, Path.GetFileName(FileUploader.FileName))
            FileUploader.SaveAs(csvFilePath)
            RegistrarLog(fechaActual, $" Archivo cargado: {FileUploader.FileName}", "INFO", "10000")
            Using reader As New StreamReader(csvFilePath)
                Dim headersLeidos As Boolean = False
                While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine()?.Trim()
                    If String.IsNullOrWhiteSpace(line) Then Continue While
                    If Not headersLeidos Then
                        headersLeidos = True
                        Continue While
                    End If
                    totalIncapLeidas += 1
                    ProcesarLineaCSV(line, fechaActual, dtResumen, dtCoincidencias,
                             empleadosCargaExitosas, numEmpleadosNoCargas,
                             listaNoCargados, resumenDiferencias)
                End While
            End Using
            RegistrarLog(fechaActual, $" Procesamiento CSV completado. Total: {totalIncapLeidas}, Exitosos: {empleadosCargaExitosas}, Errores: {numEmpleadosNoCargas}", "INFO", "10001")
            Dim rutaResumenExcel = GenerarExcel(dtResumen, "ResumenCartera.xlsx", "Resumen")
            Dim rutaCoincidenciasExcel = GenerarExcel(dtCoincidencias, "DetalleCoincidencias.xlsx", "Coincidencias")
            RegistrarLog(fechaActual, $" Archivos Excel generados: {Path.GetFileName(rutaResumenExcel)}, {Path.GetFileName(rutaCoincidenciasExcel)}", "INFO", "10002")
            Try
                RegistrarLog(fechaActual, " Iniciando envío de correo...", "INFO", "10003")
                Dim tareaCorreo = EnviarCorreoOAuth2(totalIncapLeidas, empleadosCargaExitosas, numEmpleadosNoCargas,
                               String.Join(",", listaNoCargados),
                               resumenDiferencias.ToString(),
                               rutaResumenExcel, rutaCoincidenciasExcel)

                RegistrarLog(fechaActual, " Esperando respuesta del servidor de correo (máximo 60 segundos)...", "INFO", "10004")
                Dim indiceCompletado As Integer = Task.WaitAny(tareaCorreo, Task.Delay(6))
                If indiceCompletado = 0 Then
                    If tareaCorreo.Exception Is Nothing Then
                        RegistrarLog(fechaActual, " Correo enviado exitosamente.", "SUCCESS", "10005")
                    Else
                        RegistrarLog(fechaActual, " Error en tarea de correo:", "ERROR", "10006")
                        For Each innerEx In tareaCorreo.Exception.InnerExceptions
                            RegistrarLog(fechaActual, $"  ?? {innerEx.GetType().Name}: {innerEx.Message}", "ERROR", "10007")
                        Next
                    End If
                Else
                    RegistrarLog(fechaActual, " TIMEOUT: El envío de correo tardó más de 60 segundos. El proceso continuará.", "WARNING", "10008")
                End If
            Catch aggEx As AggregateException
                RegistrarLog(fechaActual, " Error agregado al enviar correo:", "ERROR", "10009")
                For Each innerEx In aggEx.InnerExceptions
                    RegistrarLog(fechaActual, $"   {innerEx.GetType().Name}: {innerEx.Message}", "ERROR", "10010")
                Next
            Catch mailEx As Exception
                RegistrarLog(fechaActual, $" Error al enviar correo: {mailEx.GetType().Name} - {mailEx.Message}", "ERROR", "10012")
            Finally
                RegistrarLog(fechaActual, " Continuando con el proceso de finalización...", "INFO", "10014")
            End Try
            Try
                If File.Exists(csvFilePath) Then
                    File.Delete(csvFilePath)
                    RegistrarLog(fechaActual, " Archivo CSV temporal eliminado", "INFO", "10015")
                End If
            Catch deleteEx As Exception
                RegistrarLog(fechaActual, $" Error eliminando archivos temporales: {deleteEx.Message}", "WARNING", "10016")
            End Try
            ActualizarInterfaz(totalIncapLeidas, empleadosCargaExitosas, numEmpleadosNoCargas)
            ocultarProcesamientoOk()
            RegistrarLog(fechaActual, "Proceso de carga completado exitosamente", "SUCCESS", "10017")
            reportarExito($"Archivo {FileUploader.FileName} cargado exitosamente. " &
                     $"Registros procesados: {totalIncapLeidas} | Exitosos: {empleadosCargaExitosas} | Errores: {numEmpleadosNoCargas}")
        Catch ex As Exception
            Dim fechaError As String = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
            RegistrarLog(fechaError, $" ERROR CRÍTICO en cargarArchivo: {ex.GetType().Name}", "CRITICAL", "10018")
            RegistrarLog(fechaError, $"   Mensaje: {ex.Message}", "CRITICAL", "10019")
            reportarError($" Error crítico durante la carga: {ex.Message}")
        End Try
    End Sub
    Private Sub ProcesarLineaCSV(line As String, fechaActual As String,
                             dtResumen As DataTable, dtCoincidencias As DataTable,
                             ByRef empleadosCargaExitosas As Integer,
                             ByRef numEmpleadosNoCargas As Integer,
                             listaNoCargados As List(Of String),
                             resumenDiferencias As System.Text.StringBuilder)

        Dim partes As String() = line.Split(";"c)
        If partes.Length < 5 Then
            numEmpleadosNoCargas += 1
            listaNoCargados.Add(If(partes.Length > 0, partes(0), "SIN_RECIBO"))
            RegistrarLog(fechaActual, $" Línea incompleta: {line}", "ERROR", partes(0))
            Exit Sub
        End If
        Dim reciboCaja = partes(0).Trim()
        Dim nit = partes(1).Trim()
        Dim fechaPago = partes(2).Trim()
        Dim nombreEntidad = partes(3).Trim()
        Dim valorReportadoStr = partes(4).Trim()
        Dim fechaAcumula As DateTime
        If Not DateTime.TryParse(fechaPago, fechaAcumula) Then
            numEmpleadosNoCargas += 1
            listaNoCargados.Add(reciboCaja)
            RegistrarLog(fechaActual, $" Fecha inválida para recibo {reciboCaja}: {fechaPago}", "ERROR", reciboCaja)
            Exit Sub
        End If
        Dim valorReportado As Decimal = ParsearValorMonetario(valorReportadoStr)
        Dim resultado As String = ""
        Dim mensaje As String = ""
        Try
            Dim connectionString As String = System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
            Using conn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand("sp_CargaCarteraCompleto", conn)
                    cmd.CommandType = CommandType.StoredProcedure
                    cmd.CommandTimeout = 120
                    cmd.Parameters.AddWithValue("@ReciboCaja", reciboCaja)
                    cmd.Parameters.AddWithValue("@NIT", nit)
                    cmd.Parameters.AddWithValue("@FechaPago", fechaAcumula)
                    cmd.Parameters.AddWithValue("@NombreEntidad", nombreEntidad)
                    cmd.Parameters.AddWithValue("@ValorReportado", valorReportado)
                    cmd.Parameters.AddWithValue("@Usuario", If(Session("usuario"), "SISTEMA"))
                    conn.Open()

                    Using reader As SqlDataReader = cmd.ExecuteReader()
                        If reader.Read() Then
                            resultado = reader("Resultado").ToString()
                            mensaje = reader("Mensaje").ToString()
                        End If
                    End Using
                End Using
            End Using
            If resultado = "EXITOSO" Then
                empleadosCargaExitosas += 1
                Dim valorHUSI As Decimal = CalcularValorHUSI(reciboCaja)
                Dim diferencia As Decimal = Math.Abs(valorHUSI - valorReportado)
                dtResumen.Rows.Add(reciboCaja, valorHUSI.ToString("C0"),
                               valorReportado.ToString("C0"),
                               diferencia.ToString("C0"))
                resumenDiferencias.AppendLine($"<tr><td>{reciboCaja}</td><td>{valorHUSI}</td><td>{valorReportado}</td><td>{valorHUSI}</td><td>{diferencia}</td></tr>")
                AgregarCoincidenciasDesdeRecibo(reciboCaja, dtCoincidencias)
                RegistrarLog(fechaActual, $"{mensaje}", "SUCCESS", reciboCaja)
            Else
                numEmpleadosNoCargas += 1
                listaNoCargados.Add(reciboCaja)
                RegistrarLog(fechaActual, $" {mensaje}", "ERROR", reciboCaja)
            End If
        Catch sqlEx As SqlException
            numEmpleadosNoCargas += 1
            listaNoCargados.Add(reciboCaja)
            RegistrarLog(fechaActual, $"Error SQL en recibo {reciboCaja}: {sqlEx.Message}", "ERROR", reciboCaja)
        Catch ex As Exception
            numEmpleadosNoCargas += 1
            listaNoCargados.Add(reciboCaja)
            RegistrarLog(fechaActual, $"Error procesando recibo {reciboCaja}: {ex.Message}", "ERROR", reciboCaja)
        End Try
    End Sub
    Private Function CrearTablaResumen() As DataTable
        Dim dt As New DataTable()
        dt.Columns.AddRange({
            New DataColumn("RECIBO CAJA"),
            New DataColumn("VALOR FYF HISTORIAL"),
            New DataColumn("VALOR REPORTADA CARTERA"),
            New DataColumn("VALOR APLICADO"),
            New DataColumn("DIFERENCIA")
        })
        Return dt
    End Function
    Private Function CrearTablaCoincidencias() As DataTable
        Dim dt As New DataTable()
        dt.Columns.AddRange({
            New DataColumn("NUMERO_IDENTIFICACION"),
            New DataColumn("NO_RADICACION"),
            New DataColumn("FECHA_INICIO"),
            New DataColumn("FECHA_FIN"),
            New DataColumn("VALOR_APROBADO"),
            New DataColumn("VALAPR"),
            New DataColumn("RC_HUSI")
        })
        Return dt
    End Function
    Private Sub RegistrarLog(fechaActual As String, mensaje As String, nivel As String, identificador As String)
        Try
            Dim mensajeEscapado As String = mensaje.Replace("'", "''")
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SISTEMA")
            cls.Ejecutar($"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
                VALUES ('{mensajeEscapado}', '{fechaActual}', '{nivel}', '{usuario}', 'Carga cartera', '{identificador}')")
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Error en log: {ex.Message}")
        End Try
    End Sub
    Private Sub AgregarCoincidenciasDesdeRecibo(reciboCaja As String, dtCoincidencias As DataTable)
        Try
            Dim sql As String = $"
                SELECT DISTINCT HP.NUMRAD
                FROM {database}..HISPAGOS HP
               WHERE HP.NUMCOMPAG = '{reciboCaja}'"
            Dim ds = cls.CrearDS(sql)
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                For Each row As DataRow In ds.Tables(0).Rows
                    Dim numrad As String = row("NUMRAD").ToString()
                    AgregarCoincidencias(numrad, dtCoincidencias)
                Next
            End If
        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error agregando coincidencias desde recibo: {reciboCaja}, Error: {ex.Message}",
                "ERROR", reciboCaja)
        End Try
    End Sub
    Private Sub AgregarCoincidencias(numrad As String, dtCoincidencias As DataTable)
        Try
            Dim sql As String = $"
                WITH Coincidencias AS (
                    SELECT R.NUMERO_IDENTIFICACION, R.NO_RADICACION,
                           R.FECHA_INICIO_INCAPACIDAD, R.FECHA_FIN_INCAPACIDAD,
                           ISNULL(H.VALOR_APROBADO, 0) AS VALOR_APROBADO,
                           ISNULL(E.VALAPR, 0) AS VALAPR, H.RC_HUSI,
                           ROW_NUMBER() OVER (PARTITION BY R.NO_RADICACION ORDER BY R.NO_RADICACION) AS rn
                    FROM {database}..RADICACIONES R
                    LEFT JOIN {database}..
                    H 
                        ON R.NUMERO_IDENTIFICACION = H.NO_IDENTIFICACION 
                        AND R.FECHA_INICIO_INCAPACIDAD = H.FECHA_INICIO_INCAPACIDAD 
                        AND R.FECHA_FIN_INCAPACIDAD = H.FECHA_FIN_INCAPACIDAD
                    LEFT JOIN {database}..RTAEPS E ON R.NUMRAD = E.NUMRAD
                    WHERE R.NUMRAD = '{numrad}'
                )
                SELECT * FROM Coincidencias WHERE rn = 1"
            Dim ds = cls.CrearDS(sql)
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                For Each row As DataRow In ds.Tables(0).Rows
                    Dim valAprobado As Decimal = ParsearValorMonetario(row("VALOR_APROBADO").ToString())
                    Dim valValapr As Decimal = ParsearValorMonetario(row("VALAPR").ToString())
                    dtCoincidencias.Rows.Add(
                        row("NUMERO_IDENTIFICACION").ToString(),
                        row("NO_RADICACION").ToString(),
                        CDate(row("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd"),
                        CDate(row("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd"),
                        valAprobado.ToString("C0"),
                        valValapr.ToString("C0"),
                        If(row("RC_HUSI") IsNot Nothing, row("RC_HUSI").ToString(), "")
                    )
                Next
            End If
        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error agregando coincidencias - NUMRAD: {numrad}, Error: {ex.Message}",
                "ERROR", numrad)
        End Try
    End Sub
    Private Function CalcularValorHUSI(reciboCaja As String) As Decimal
        Try
            Dim sql As String = $"
                SELECT SUM(VALOR_APROBADO) AS TOTAL_VALOR_HUSI
                FROM (
                    SELECT R.NO_RADICACION, 
                           MAX(TRY_CAST(RT.VALAPR AS DECIMAL(18,2))) AS VALOR_APROBADO
                    FROM {database}..HISTORIAL_HUSI H
                    LEFT JOIN {database}..RADICACIONES R 
                        ON ((H.SECUENCIAL_KACTUS = 'SRK' AND H.NO_RADICACION = R.NO_RADICACION)
                            OR (H.SECUENCIAL_KACTUS <> 'SRK' AND H.SECUENCIAL_KACTUS = R.TXTMEDTELCTO))
                    LEFT JOIN {database}..HISPAGOS RT ON R.NUMRAD = RT.NUMRAD
                    WHERE RT.NUMCOMPAG = '{reciboCaja}'
                    GROUP BY R.NO_RADICACION
                ) AS Unicos"
            Dim resultado = cls.EjecutarScalar(sql)
            Return If(IsDBNull(resultado) OrElse resultado Is Nothing, 0D, Convert.ToDecimal(resultado))
        Catch ex As Exception
            Return 0D
        End Try
    End Function
    Private Function ParsearValorMonetario(valor As String) As Decimal
        Try
            If String.IsNullOrWhiteSpace(valor) Then Return 0D
            Dim resultado As Decimal = 0D
            Dim valorLimpio As String = valor.Replace(".", "").Replace(",", "").Replace("$", "").Replace(" ", "").Trim()
            Decimal.TryParse(valorLimpio, resultado)
            Return resultado
        Catch ex As Exception
            Return 0D
        End Try
    End Function
    Private Function DeterminarMayor(valorHUSI As Decimal, valorReportado As Decimal) As String
        If valorHUSI > valorReportado Then Return "VALOR EN FYF"
        If valorReportado > valorHUSI Then Return "VALOR REPORTADO"
        Return "IGUALES"
    End Function

    Private Function GenerarExcel(dt As DataTable, nombreArchivo As String, nombreHoja As String) As String
        Try
            Dim rutaExcel As String = Server.MapPath($"~/Upload/{nombreArchivo}")
            If File.Exists(rutaExcel) Then File.Delete(rutaExcel)
            Using wb As New XLWorkbook()
                wb.Worksheets.Add(dt, nombreHoja)
                wb.SaveAs(rutaExcel)
            End Using
            Return rutaExcel
        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error generando Excel {nombreArchivo}: {ex.Message}",
                "ERROR", "SISTEMA")
            Return ""
        End Try
    End Function
    Private Sub ActualizarInterfaz(totalLeidas As Integer, exitosas As Integer, errores As Integer)
        Try
            txtTotalLeidas.Text = totalLeidas.ToString()
            txtNumCargaExitosa.Text = exitosas.ToString()
            txtNumCargaError.Text = errores.ToString()
            txtNumRadCargaError.Text = errores.ToString()
            lblTotalLeidas.Visible = True
            lblNumCargaExitosa.Visible = True
            lblNumCargaError.Visible = True
            lblNumRadCargaError.Visible = True
            txtTotalLeidas.Visible = True
            txtNumCargaExitosa.Visible = True
            txtNumCargaError.Visible = True
            txtNumRadCargaError.Visible = True
        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error actualizando interfaz: {ex.Message}", "ERROR", "SISTEMA")
        End Try
    End Sub
    ' ============= MÉTODOS DE CORREO (SIN CAMBIOS) =============
    Private Async Function GetGraphClient() As Task(Of GraphServiceClient)
        Try
            sql = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo"
            Dim ds As DataSet = cls.CrearDS(sql)

            Dim tenantId As String = ""
            Dim clientId As String = ""
            Dim clientSecret As String = ""
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = ds.Tables(0).Rows(0)
                tenantId = row("tenantId").ToString()
                clientId = row("clientId").ToString()
                clientSecret = row("clientSecret").ToString()
            Else
                Throw New Exception("No se encontró configuración de correo")
            End If
            Dim clientSecretCredential As New ClientSecretCredential(tenantId, clientId, clientSecret)
            Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})
            Return graphClient
        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error obteniendo GraphClient: {ex.Message}", "ERROR", "SISTEMA")
            Throw
        End Try
    End Function

    Private Async Function EnviarCorreoOAuth2(total As Integer, exitosos As Integer, errores As Integer,
        radicacionesError As String, diferenciasHtml As String, rutaExcel As String,
        rutaCoincidenciasExcel As String) As Task

        Dim fechaLog As String = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")

        Try
            RegistrarLog(fechaLog, "?? Paso 1: Obteniendo GraphClient...", "INFO", "12001")
            Dim graphClient = Await GetGraphClient().ConfigureAwait(False)

            RegistrarLog(fechaLog, "?? Paso 2: Obteniendo correos...", "INFO", "12002")

            Dim correoRemitente As String = ""
            Dim correoDestinatario As String = ""

            sql = "SELECT TOP 1 Correo FROM " & database & "..ConfiguracionCorreo"
            Dim dsConfig = cls.CrearDS(sql)

            If dsConfig IsNot Nothing AndAlso dsConfig.Tables.Count > 0 AndAlso dsConfig.Tables(0).Rows.Count > 0 Then
                correoRemitente = dsConfig.Tables(0).Rows(0)("Correo").ToString().Trim()
                RegistrarLog(fechaLog, $"? Correo remitente (M365): {correoRemitente}", "INFO", "12003")
            End If

            If Session("Email") IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(Session("Email").ToString()) Then
                correoDestinatario = Session("Email").ToString().Trim()
                RegistrarLog(fechaLog, $"? Destinatario desde sesión: {correoDestinatario}", "INFO", "12005")
            Else
                Dim sqlUsuario As String = $"SELECT TOP 1 Email FROM {database}..Usuarios WHERE Usuario = '{If(Session("usuario"), "ADMIN")}'"
                Dim dsUsuario = cls.CrearDS(sqlUsuario)

                If dsUsuario IsNot Nothing AndAlso dsUsuario.Tables.Count > 0 AndAlso dsUsuario.Tables(0).Rows.Count > 0 Then
                    correoDestinatario = dsUsuario.Tables(0).Rows(0)("Email").ToString()
                    RegistrarLog(fechaLog, $"? Destinatario desde BD: {correoDestinatario}", "INFO", "12007")
                End If
            End If

            If String.IsNullOrWhiteSpace(correoDestinatario) Then
                RegistrarLog(fechaLog, "? ERROR: No se pudo determinar destinatario", "ERROR", "12008")
                Return
            End If

            RegistrarLog(fechaLog, "?? Paso 3: Construyendo mensaje...", "INFO", "12009")

            Dim mensaje As New Microsoft.Graph.Models.Message With {
                .Subject = "Servicio de Alertas y Notificaciones F & F Consultores - Carga de Cartera",
                .Body = New Microsoft.Graph.Models.ItemBody With {
                    .ContentType = Microsoft.Graph.Models.BodyType.Html,
                    .Content = $"<html>
                <head>
                    <style>
                        body {{ font-family: 'Segoe UI', sans-serif; color: #333; }}
                        .container {{ background-color: #f9f9f9; padding: 20px; border-radius: 10px; max-width: 700px; margin: auto; box-shadow: 0 2px 8px rgba(0,0,0,0.1); }}
                        table {{ width: 100%; border-collapse: collapse; margin-top: 20px; }}
                        th, td {{ padding: 10px; border: 1px solid #ccc; text-align: center; }}
                        th {{ background-color: #4CAF50; color: white; }}
                        .success {{ color: #4CAF50; font-weight: bold; }}
                        .error {{ color: #f44336; font-weight: bold; }}
                    </style>
                </head>
                <body>
                    <div class='container'>
                        <h2>?? Resumen de Carga de Cartera</h2>
                        <p><strong>Total registros leídos:</strong> {total}</p>
                        <p class='success'><strong>Registros cargados exitosamente:</strong> {exitosos}</p>
                        <p class='error'><strong>Registros con error:</strong> {errores}</p>
                        <p><strong>Recibos no cargados:</strong> {If(String.IsNullOrWhiteSpace(radicacionesError), "Ninguno", radicacionesError)}</p>
                        <h3>?? Diferencias de Valores</h3>
                        <table>
                            <tr>
                                <th>Recibo Caja</th>
                                <th>VALOR FYF HISTORIAL</th>
                                <th>VALOR REPORTADO CARTERA</th>
                                <th>Diferencia</th>
                                <th>Mayor</th>
                            </tr>
                            {diferenciasHtml}
                        </table>
                        <p style='margin-top: 20px; font-size: 0.9em; color: #777;'>
                            ?? Fecha: {DateTime.Now:dd/MM/yyyy HH:mm:ss}
                        </p>
                    </div>
                </body>
                </html>"
                },
                .ToRecipients = New List(Of Microsoft.Graph.Models.Recipient) From {
                    New Microsoft.Graph.Models.Recipient With {
                        .EmailAddress = New Microsoft.Graph.Models.EmailAddress With {
                            .Address = correoDestinatario
                        }
                    }
                }
            }

            RegistrarLog(fechaLog, "? Mensaje construido correctamente", "INFO", "12010")

            RegistrarLog(fechaLog, "?? Paso 4: Adjuntando archivos Excel...", "INFO", "12011")
            mensaje.Attachments = New List(Of Microsoft.Graph.Models.Attachment)()

            If Not String.IsNullOrEmpty(rutaExcel) AndAlso File.Exists(rutaExcel) Then
                Try
                    Dim bytes = File.ReadAllBytes(rutaExcel)
                    mensaje.Attachments.Add(New Microsoft.Graph.Models.FileAttachment With {
                        .Name = Path.GetFileName(rutaExcel),
                        .ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        .ContentBytes = bytes
                    })
                    RegistrarLog(fechaLog, $"? Adjunto 1: {Path.GetFileName(rutaExcel)} ({bytes.Length} bytes)", "INFO", "12012")
                Catch attachEx As Exception
                    RegistrarLog(fechaLog, $"?? Error adjuntando {rutaExcel}: {attachEx.Message}", "WARNING", "12013")
                End Try
            End If

            If Not String.IsNullOrEmpty(rutaCoincidenciasExcel) AndAlso File.Exists(rutaCoincidenciasExcel) Then
                Try
                    Dim bytes = File.ReadAllBytes(rutaCoincidenciasExcel)
                    mensaje.Attachments.Add(New Microsoft.Graph.Models.FileAttachment With {
                        .Name = Path.GetFileName(rutaCoincidenciasExcel),
                        .ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        .ContentBytes = bytes
                    })
                    RegistrarLog(fechaLog, $"? Adjunto 2: {Path.GetFileName(rutaCoincidenciasExcel)} ({bytes.Length} bytes)", "INFO", "12014")
                Catch attachEx As Exception
                    RegistrarLog(fechaLog, $"?? Error adjuntando {rutaCoincidenciasExcel}: {attachEx.Message}", "WARNING", "12015")
                End Try
            End If

            RegistrarLog(fechaLog, $"?? Paso 5: Enviando correo DESDE {correoRemitente} PARA {correoDestinatario}...", "INFO", "12016")

            Try
                Dim sendMailBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
                    .Message = mensaje,
                    .SaveToSentItems = True
                }

                RegistrarLog(fechaLog, "?? Ejecutando PostAsync...", "INFO", "12017")

                Await graphClient.Users(correoRemitente).SendMail.PostAsync(sendMailBody).ConfigureAwait(False)

                RegistrarLog(fechaLog, $"? ¡CORREO ENVIADO! De: {correoRemitente} ? Para: {correoDestinatario}", "SUCCESS", "12018")

            Catch postEx As Exception
                RegistrarLog(fechaLog, $"? Error en PostAsync: {postEx.GetType().Name} - {postEx.Message}", "ERROR", "12019")
                If postEx.InnerException IsNot Nothing Then
                    RegistrarLog(fechaLog, $"?? InnerException: {postEx.InnerException.Message}", "ERROR", "12020")
                End If
                Throw
            End Try

        Catch graphEx As Microsoft.Graph.Models.ODataErrors.ODataError
            RegistrarLog(fechaLog, $"? ERROR GRAPH API: {graphEx.Message}", "ERROR", "12021")
            If graphEx.Error IsNot Nothing Then
                RegistrarLog(fechaLog, $"?? Error Code: {graphEx.Error.Code} - Message: {graphEx.Error.Message}", "ERROR", "12022")
            End If
            Throw
        Catch ex As Exception
            RegistrarLog(fechaLog, $"? ERROR GENERAL: {ex.GetType().Name} - {ex.Message}", "ERROR", "12023")
            If ex.InnerException IsNot Nothing Then
                RegistrarLog(fechaLog, $"?? InnerException: {ex.InnerException.GetType().Name} - {ex.InnerException.Message}", "ERROR", "12024")
            End If
            Throw
        End Try
    End Function

#End Region

#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim prefijos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "gv", "mvi", "check"}
            Dim content As System.Web.UI.Control = Page.FindControl("ContentPlaceHolder2")

            If content IsNot Nothing Then
                OcultarControles(content.Controls, prefijos)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub OcultarControles(ByVal controls As System.Web.UI.ControlCollection, ByVal prefijos As String())
        For Each ctrl As System.Web.UI.Control In controls
            If ctrl.ID IsNot Nothing Then
                For Each prefijo As String In prefijos
                    If ctrl.ID.StartsWith(prefijo, StringComparison.OrdinalIgnoreCase) Then
                        If TypeOf ctrl Is WebControl Then
                            CType(ctrl, WebControl).Visible = False
                        End If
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