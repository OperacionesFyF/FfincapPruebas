Imports System.Data.SqlClient
Imports System.IO
Imports System.Net
Imports System.Net.Mail
Imports System.Threading.Tasks
Imports Azure.Identity
Imports Microsoft.Graph
Imports SixLabors.Fonts.Tables.General
Imports System.Data
Imports System.Globalization
Imports Azure.Storage.Queues
Imports Azure.Storage.Queues.Models
Imports System.Text
Public Class CargaRecursosHumanos
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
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
            cargarArchivo()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Async Sub cargarArchivo()
        Try
            If Not FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Return
            End If

            Dim uploadFolderPath = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then Directory.CreateDirectory(uploadFolderPath)

            Dim localCsvFile = Path.Combine(uploadFolderPath, Path.GetFileName(FileUploader.FileName))
            FileUploader.SaveAs(localCsvFile)

            Dim sqlConnectionString = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
            Dim queueConnectionString = ConfigurationManager.AppSettings("AzureQueueConnectionString")
            Dim queueName = "cola-procesos-rrhh"

            Dim fechaInicioRango As Date, fechaFinRango As Date
            If Not Date.TryParseExact(txtFechaInicio.Text, "dd/MM/yyyy", CultureInfo.InvariantCulture, Globalization.DateTimeStyles.None, fechaInicioRango) OrElse
           Not Date.TryParseExact(txtFechaFin.Text, "dd/MM/yyyy", CultureInfo.InvariantCulture, Globalization.DateTimeStyles.None, fechaFinRango) Then
                Throw New Exception("Formato de fecha incorrecto. Use dd/mm/aaaa")
            End If

            Dim dt As New DataTable()
            dt.Columns.Add("Secuencial", GetType(String))
            dt.Columns.Add("Nit", GetType(String))
            dt.Columns.Add("Entidad", GetType(String))
            dt.Columns.Add("Valor", GetType(Decimal))
            dt.Columns.Add("Identificacion", GetType(String))
            dt.Columns.Add("Nombres", GetType(String))
            dt.Columns.Add("FechaInicio", GetType(Date))
            dt.Columns.Add("FechaFin", GetType(Date))
            dt.Columns.Add("Dias", GetType(Integer))
            dt.Columns.Add("Observaciones", GetType(String))
            dt.Columns.Add("Concepto", GetType(String))
            dt.Columns.Add("TipoIncap", GetType(String))
            dt.Columns.Add("NombreConcepto", GetType(String))
            dt.Columns.Add("NumeroIncapacidad", GetType(String))
            dt.Columns.Add("FechaRadicacion", GetType(Date))

            ' **VARIABLES PARA CONTROL DE REGISTROS**
            Dim totalLineas As Integer = 0
            Dim registrosOmitidos As Integer = 0
            Dim registrosInvalidos As New List(Of String)()

            Using sr As New StreamReader(localCsvFile, Encoding.Default)
                Dim header = sr.ReadLine()
                dt.BeginLoadData()

                While Not sr.EndOfStream
                    totalLineas += 1
                    Dim line = sr.ReadLine()

                    If String.IsNullOrWhiteSpace(line) Then
                        registrosOmitidos += 1
                        Continue While
                    End If

                    Dim parts = line.Split(";"c)

                    If parts.Length < 15 Then
                        registrosOmitidos += 1
                        registrosInvalidos.Add($"Línea {totalLineas}: Cantidad de columnas insuficiente ({parts.Length})")
                        Continue While
                    End If

                    ' **VALIDACIÓN DE SECUENCIAL**
                    Dim secuencial As String = parts(0).Trim()
                    If String.IsNullOrWhiteSpace(secuencial) OrElse secuencial = "0" Then
                        registrosOmitidos += 1
                        registrosInvalidos.Add($"Línea {totalLineas}: Secuencial inválido ('{parts(0)}')")
                        Continue While
                    End If

                    ' **VALIDACIÓN DE VALOR**
                    Dim valorDec As Decimal = 0
                    If Not String.IsNullOrWhiteSpace(parts(3)) Then
                        If Not Decimal.TryParse(parts(3).Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, valorDec) Then
                            registrosOmitidos += 1
                            registrosInvalidos.Add($"Línea {totalLineas}: Valor inválido ('{parts(3)}')")
                            Continue While
                        End If
                    End If

                    ' **VALIDACIÓN DE FECHAS**
                    Dim fi As Date = Date.MinValue
                    Dim ff As Date = Date.MinValue
                    Date.TryParse(parts(6), fi)
                    Date.TryParse(parts(7), ff)

                    ' **VALIDACIÓN DE DÍAS**
                    Dim diasInt As Integer = 0
                    If Not String.IsNullOrWhiteSpace(parts(8)) Then
                        If Not Integer.TryParse(parts(8), diasInt) Then
                            ' Si no es numérico, intentar dejarlo en 0 pero registrar
                            diasInt = 0
                        End If
                    End If

                    ' **VALIDACIÓN DE FECHA RADICACIÓN**
                    Dim fechaRad As Date = Date.MinValue
                    Date.TryParse(parts(14), fechaRad)

                    ' **AGREGAR REGISTRO VÁLIDO**
                    dt.Rows.Add(
                    secuencial,
                    parts(1),
                    parts(2),
                    valorDec,
                    parts(4),
                    parts(5),
                    If(fi = Date.MinValue, DBNull.Value, CType(fi, Object)),
                    If(ff = Date.MinValue, DBNull.Value, CType(ff, Object)),
                    diasInt,
                    parts(9),
                    parts(10),
                    parts(11),
                    parts(12),
                    parts(13),
                    If(fechaRad = Date.MinValue, DBNull.Value, CType(fechaRad, Object))
                )
                End While
                dt.EndLoadData()
            End Using

            ' **MOSTRAR ADVERTENCIA SI HAY REGISTROS OMITIDOS**
            If registrosOmitidos > 0 Then
                Dim mensajeAdvertencia As String = $"Se omitieron {registrosOmitidos} registros de {totalLineas} líneas leídas."

                If registrosInvalidos.Count > 0 AndAlso registrosInvalidos.Count <= 10 Then
                    mensajeAdvertencia &= "<br/><strong>Detalles:</strong><br/>" & String.Join("<br/>", registrosInvalidos)
                ElseIf registrosInvalidos.Count > 10 Then
                    mensajeAdvertencia &= "<br/><strong>Primeros 10 errores:</strong><br/>" & String.Join("<br/>", registrosInvalidos.Take(10))
                End If

                reportarAdvertencia(mensajeAdvertencia)
            End If

            ' **VALIDAR QUE HAYA REGISTROS PARA PROCESAR**
            If dt.Rows.Count = 0 Then
                reportarError("No hay registros válidos para procesar en el archivo.")
                Return
            End If

            Using con As New SqlConnection(sqlConnectionString)
                con.Open()

                Using cmdTrunc As New SqlCommand("TRUNCATE TABLE dbo.TempCargaRH", con)
                    cmdTrunc.CommandTimeout = 60
                    cmdTrunc.ExecuteNonQuery()
                End Using

                Using bulk As New SqlBulkCopy(con, SqlBulkCopyOptions.TableLock Or SqlBulkCopyOptions.FireTriggers, Nothing)
                    bulk.DestinationTableName = "dbo.TempCargaRH"
                    bulk.BatchSize = 5000
                    bulk.BulkCopyTimeout = 600

                    For Each col As DataColumn In dt.Columns
                        bulk.ColumnMappings.Add(col.ColumnName, col.ColumnName)
                    Next

                    bulk.WriteToServer(dt)
                End Using

                Using cmd As New SqlCommand("usp_ProcesarCargaRRHH", con)
                    cmd.CommandType = CommandType.StoredProcedure
                    cmd.Parameters.Add(New SqlParameter("@fechaInicio", SqlDbType.Date) With {.Value = fechaInicioRango})
                    cmd.Parameters.Add(New SqlParameter("@fechaFin", SqlDbType.Date) With {.Value = fechaFinRango})

                    Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "Sistema")
                    cmd.Parameters.Add(New SqlParameter("@usuario", SqlDbType.VarChar, 100) With {.Value = usuario})

                    cmd.CommandTimeout = 160

                    Try
                        Using reader = cmd.ExecuteReader()
                            If reader.Read() Then
                                Dim exitosos As Integer = reader("Exitosos")
                                Dim repetidos As Integer = reader("Repetidos")
                                Dim errores As Integer = reader("Errores")

                                Dim mensajeExito As String = $"Archivo procesado correctamente.<br/>" &
                                                        $"<strong>Registros cargados:</strong> {exitosos}<br/>" &
                                                        $"<strong>Registros duplicados:</strong> {repetidos}<br/>" &
                                                        $"<strong>Registros con error:</strong> {errores}"

                                If registrosOmitidos > 0 Then
                                    mensajeExito &= $"<br/><strong>Registros omitidos por validación:</strong> {registrosOmitidos}"
                                End If

                                reportarExito(mensajeExito)

                                lblNumCargaExitosa.Visible = True
                                txtNumCargaExitosa.Visible = True
                                txtNumCargaExitosa.Text = exitosos.ToString()

                                lblNumCargaError.Visible = True
                                txtNumCargaError.Visible = True
                                txtNumCargaError.Text = errores.ToString()

                                lblNumRadCargaError.Visible = True
                                txtNumRadCargaError.Visible = True
                                txtNumRadCargaError.Text = repetidos.ToString()

                                Await EnviarCorreoOAuth2(dt.Rows.Count, exitosos, errores, repetidos)
                            End If
                        End Using

                        btnDescargarExcel.Visible = True

                    Catch exSql As SqlException
                        If exSql.Number = -2 OrElse exSql.Message.ToLower().Contains("timeout") Then
                            If Not String.IsNullOrEmpty(queueConnectionString) Then
                                Dim queueClient = New QueueClient(queueConnectionString, queueName)
                                queueClient.CreateIfNotExists()

                                Dim payload = New With {
                                Key .FilePath = localCsvFile,
                                Key .Usuario = usuario,
                                Key .FechaInicio = fechaInicioRango.ToString("yyyy-MM-dd"),
                                Key .FechaFin = fechaFinRango.ToString("yyyy-MM-dd")
                            }

                                Dim json = Newtonsoft.Json.JsonConvert.SerializeObject(payload)
                                queueClient.SendMessage(Convert.ToBase64String(Encoding.UTF8.GetBytes(json)))

                                reportarExito("Archivo cargado correctamente. El procesamiento se ha encolado y se ejecutará en segundo plano.")
                            Else
                                reportarError("El procesamiento excedió el tiempo y no está configurada la cola para procesamiento en segundo plano.")
                            End If
                        Else
                            Throw
                        End If
                    End Try
                End Using
            End Using

        Catch ex As Exception
            reportarError("Error al cargar archivo: " & ex.Message)
        End Try
    End Sub
    Private Async Function GetGraphClient() As Task(Of (GraphServiceClient, String))
        sql = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo"
        Dim ds As DataSet = cls.CrearDS(sql)
        Dim tenantId As String = ""
        Dim clientId As String = ""
        Dim clientSecret As String = ""
        Dim Correo As String = ""
        If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
            Dim row As DataRow = ds.Tables(0).Rows(0)
            tenantId = row("tenantId").ToString()
            clientId = row("clientId").ToString()
            clientSecret = row("clientSecret").ToString()
            Correo = row("Correo").ToString()
        End If
        Dim clientSecretCredential As New ClientSecretCredential(
        tenantId,
        clientId,
        clientSecret
    )
        Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})
        Return (graphClient, Correo)
    End Function
    Private Async Function EnviarCorreoOAuth2(totalLeidos As Integer,
                                          exitosos As Integer,
                                          fallidos As Integer,
                                          repetidos As Integer) As Task
        Try
            Dim result = Await GetGraphClient()
            Dim graphClient As GraphServiceClient = result.Item1
            Dim correoConfigurado As String = result.Item2
            Dim correoDestino As String = If(Session("Email"), "").ToString()
            If String.IsNullOrWhiteSpace(correoDestino) Then Exit Function
            Dim textoFallidos As String = ""

            Dim htmlContent As String =
                $"<html>
                  <body style='font-family:Segoe UI, sans-serif; color:#333; background-color:#f9f9f9; padding:20px;'>
                    <div style='background-color:#ffffff; padding:20px; border-radius:10px; max-width:600px; margin:auto; box-shadow:0 2px 8px rgba(0,0,0,0.1);'>
                        <h2 style='color:#2C3E50; margin-top:0;'>Resultado de la carga de Registros</h2>
                        <p>Se realizó la carga de datos con los siguientes resultados:</p>
                        <table style='width:100%; border-collapse:collapse; margin-top:20px;'>
                            <tr>
                                <th style='padding:10px; border-bottom:1px solid #ccc; text-align:left;'>Total leídos</th>
                                <td style='padding:10px; border-bottom:1px solid #ccc; text-align:left;'>{totalLeidos}</td>
                            </tr>
                            <tr>
                                <th style='padding:10px; border-bottom:1px solid #ccc; text-align:left;'>Registros exitosos</th>
                                <td style='padding:10px; border-bottom:1px solid #ccc; text-align:left;'>{exitosos}</td>
                            </tr>
                            <tr>
                                <th style='padding:10px; border-bottom:1px solid #ccc; text-align:left;'>Error de datos</th>
                                <td style='padding:10px; border-bottom:1px solid #ccc; text-align:left;'>{fallidos}</td>
                            </tr>
                            <tr>
                                <th style='padding:10px; border-bottom:1px solid #ccc; text-align:left;'>duplicados</th>
                                <td style='padding:10px; border-bottom:1px solid #ccc; text-align:left;'>{repetidos}</td>
                            </tr>
                        </table>
                        <div style='font-size:12px; color:#999; text-align:center; margin-top:30px;'>
                            Este correo fue generado automáticamente. Por favor, no responder.
                        </div>
                    </div>
                  </body>
                </html>"
            Dim mensaje As New Microsoft.Graph.Models.Message With {
            .Subject = "Servicio de Alertas y Notificaciones F & F Consultores",
            .Body = New Microsoft.Graph.Models.ItemBody With {
                .ContentType = Microsoft.Graph.Models.BodyType.Html,
                .Content = htmlContent
            },
            .ToRecipients = New List(Of Microsoft.Graph.Models.Recipient) From {
                New Microsoft.Graph.Models.Recipient With {
                    .EmailAddress = New Microsoft.Graph.Models.EmailAddress With {.Address = correoDestino}
                }
            }
        }
            Dim sendMailBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
            .Message = mensaje,
            .SaveToSentItems = True
        }
            Await graphClient.Users(correoConfigurado).SendMail.PostAsync(sendMailBody)
        Catch ex As Exception
            reportarError("Error enviando correo: " & ex.Message)
        End Try
    End Function
    Protected Sub btnDescargarExcel_Click(sender As Object, e As EventArgs)
        descargarExcelRecursosHumanos()
    End Sub
    Private Sub descargarExcelRecursosHumanos()
        Try
            Dim sql As String = $"SELECT * FROM {database}..Recursos_Humanos ORDER BY SECUENCIAL_INCAPACIDAD DESC"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No hay registros en Recursos_Humanos para exportar.")
                Return
            End If
            Dim wb As New ClosedXML.Excel.XLWorkbook()
            Dim ws = wb.Worksheets.Add("Recursos Humanos")
            ws.Cell(1, 1).InsertTable(ds.Tables(0))
            Dim fileName = $"RecursosHumanos_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
            Dim filePath = Server.MapPath("~/TempExcel/" & fileName)
            Dim carpetaTemporal = Path.GetDirectoryName(filePath)
            If Not Directory.Exists(carpetaTemporal) Then Directory.CreateDirectory(carpetaTemporal)
            wb.SaveAs(filePath)
            Response.Clear()
            Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            Response.AppendHeader("Content-Disposition", $"attachment; filename={fileName}")
            Response.TransmitFile(filePath)
            Response.End()
        Catch ex As Exception
            reportarError("Error al generar Excel: " & ex.Message)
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
