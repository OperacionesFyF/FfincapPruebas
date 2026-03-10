Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports System.Threading.Tasks
Imports Azure.Identity
Imports Microsoft.Graph
Public Class CargaContabilidad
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
            If Session("empresa") Is Nothing OrElse Session("empresa").ToString() <> "9" Then
                pnlContenido.Visible = False
                reportarAdvertencia(" MÓDULO NO CONTRATADO — Esta funcionalidad no está disponible para su empresa. Para más información, contacte al administrador del sistema.")
                Return
            End If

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
            btnCargar.Enabled = False
            If Not Me.FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                btnCargar.Enabled = True
                Return
            End If
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then Directory.CreateDirectory(uploadFolderPath)
            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)
            Dim totalEmpleadosLeidos As Integer = 0
            Dim empleadosCargaExitosas As Integer = 0
            Dim numEmpleadosNoCargas As Integer = 0
            Dim empleadosNoCargas As String = ""
            Dim registrosNoEncontrados As New List(Of String)()
            registrosNoEncontrados.Add("LINEA_ORIGINAL;ERROR_CARGA")
            Using reader As New StreamReader(csvFilePath)
                Dim leeCsvEncabezado As Boolean = False
                Do While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine()
                    If String.IsNullOrWhiteSpace(line) Then Continue Do
                    If Not leeCsvEncabezado Then
                        leeCsvEncabezado = True
                        Continue Do
                    End If
                    Try
                        Dim dataParts As String() = line.Split(";"c)
                        totalEmpleadosLeidos += 1
                        If dataParts.Length < 11 Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & dataParts(0).Trim()
                            registrosNoEncontrados.Add(line & ";Cantidad de campos insuficiente")
                            Continue Do
                        End If
                        Dim Secuencial As String = dataParts(0).Trim()
                        Dim nit As String = dataParts(1).Trim()
                        Dim numIdentificacion As String = dataParts(2).Trim()
                        Dim apellidosNombres As String = dataParts(3).Trim()
                        Dim concepto As String = dataParts(4).Trim()
                        Dim nombreConcepto As String = dataParts(5).Trim()
                        Dim cantidad As Decimal = 0
                        Dim valor As Decimal = 0
                        Dim fechaAcumula As DateTime
                        Dim observaciones As String = dataParts(9).Trim()
                        Dim numeroIncapacidad As String = dataParts(10).Trim()
                        If Not DateTime.TryParseExact(dataParts(8).Trim(), {"dd/MM/yyyy", "yyyy-MM-dd"},
                                                 CultureInfo.InvariantCulture, DateTimeStyles.None, fechaAcumula) Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";Fecha inválida: " & dataParts(8).Trim())
                            Continue Do
                        End If
                        If Not Decimal.TryParse(dataParts(6).Trim().Replace(",", "."), NumberStyles.Any,
                                          CultureInfo.InvariantCulture, cantidad) Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";Cantidad inválida: " & dataParts(6).Trim())
                            Continue Do
                        End If
                        If Not Decimal.TryParse(dataParts(7).Trim().Replace(",", "."), NumberStyles.Any,
                                          CultureInfo.InvariantCulture, valor) Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";Valor inválido: " & dataParts(7).Trim())
                            Continue Do
                        End If
                        ' ====== LLAMAR AL PROCEDIMIENTO ALMACENADO ======
                        Dim resultado As Integer = 0
                        Dim mensajeError As String = ""
                        Dim parametros As New List(Of SqlParameter) From {
                        New SqlParameter("@Secuencial", SqlDbType.VarChar, 50) With {.Value = Secuencial},
                        New SqlParameter("@NIT", SqlDbType.VarChar, 50) With {.Value = nit},
                        New SqlParameter("@NumIdentificacion", SqlDbType.VarChar, 50) With {.Value = numIdentificacion},
                        New SqlParameter("@ApellidosNombres", SqlDbType.NVarChar, 200) With {.Value = apellidosNombres},
                        New SqlParameter("@Concepto", SqlDbType.VarChar, 20) With {.Value = concepto},
                        New SqlParameter("@NombreConcepto", SqlDbType.NVarChar, 200) With {.Value = nombreConcepto},
                        New SqlParameter("@Cantidad", SqlDbType.Decimal) With {.Value = cantidad, .Precision = 18, .Scale = 2},
                        New SqlParameter("@Valor", SqlDbType.Decimal) With {.Value = valor, .Precision = 18, .Scale = 2},
                        New SqlParameter("@FechaAcumula", SqlDbType.Date) With {.Value = fechaAcumula},
                        New SqlParameter("@Observaciones", SqlDbType.NVarChar, -1) With {.Value = observaciones},
                        New SqlParameter("@NumeroIncapacidad", SqlDbType.VarChar, 50) With {.Value = numeroIncapacidad},
                        New SqlParameter("@Usuario", SqlDbType.VarChar, 100) With {.Value = Session("usuario").ToString()},
                        New SqlParameter("@Resultado", SqlDbType.Int) With {.Direction = ParameterDirection.Output},
                        New SqlParameter("@MensajeError", SqlDbType.NVarChar, 500) With {.Direction = ParameterDirection.Output}
                    }
                        cls.EjecutarSP($"{database}..sp_ProcesarRegistroContabilidad", parametros)
                        resultado = CInt(parametros(12).Value)
                        mensajeError = If(parametros(13).Value IsNot DBNull.Value, parametros(13).Value.ToString(), "")
                        If resultado = 1 Then
                            empleadosCargaExitosas += 1
                        ElseIf resultado = 2 Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";" & mensajeError)
                        Else
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";" & mensajeError)
                        End If
                    Catch exLinea As Exception
                        numEmpleadosNoCargas += 1
                        Dim secuencialError As String = "N/A"
                        Try
                            Dim parts As String() = line.Split(";"c)
                            If parts.Length > 0 Then secuencialError = parts(0).Trim()
                        Catch
                        End Try
                        empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & secuencialError
                        registrosNoEncontrados.Add(line & ";Error: " & exLinea.Message)
                    End Try
                Loop
            End Using

            ' Generar archivo de no encontrados
            If numEmpleadosNoCargas > 0 AndAlso registrosNoEncontrados.Count > 1 Then
                Dim rutaArchivoNoEncontrados As String = Server.MapPath("~/Upload/NoEncontrados.csv")
                File.WriteAllLines(rutaArchivoNoEncontrados, registrosNoEncontrados)
                Session("archivoNoEncontrados") = rutaArchivoNoEncontrados
                btnDescargarExcel.Visible = True
            End If

            ' Enviar correo asíncrono
            Task.Run(Async Function()
                         Try
                             Await EnviarCorreoOAuth2(totalEmpleadosLeidos, empleadosCargaExitosas,
                                                numEmpleadosNoCargas, empleadosNoCargas)
                         Catch
                         End Try
                     End Function)

            ocultarProcesamientoOk()
            reportarExito($"Archivo: {FileUploader.PostedFile.FileName}<br>Cargado exitosamente.")

            ' Mostrar resultados
            Me.txtTotalLeidas.Text = totalEmpleadosLeidos
            Me.txtNumCargaExitosa.Text = empleadosCargaExitosas
            Me.txtNumCargaError.Text = numEmpleadosNoCargas
            Me.txtNumRadCargaError.Text = empleadosNoCargas

            For Each ctrl As Control In {lblTotalLeidas, lblNumCargaExitosa, lblNumCargaError, lblNumRadCargaError,
                         txtTotalLeidas, txtNumCargaExitosa, txtNumCargaError, txtNumRadCargaError}
                ctrl.Visible = True
            Next

            ' Eliminar archivo temporal
            Try
                File.Delete(csvFilePath)
            Catch
            End Try

        Catch ex As Exception
            reportarError("Error durante la carga: " & ex.Message)
        Finally
            ' Rehabilitar botón
            btnCargar.Enabled = True
        End Try
    End Sub

    Protected Sub btnDescargarExcel_Click(sender As Object, e As EventArgs)
        Try
            Dim rutaArchivo As String = Session("archivoNoEncontrados")
            If Not String.IsNullOrEmpty(rutaArchivo) AndAlso File.Exists(rutaArchivo) Then
                Response.Clear()
                Response.ContentType = "text/csv"
                Response.AppendHeader("Content-Disposition", "attachment; filename=NoEncontrados.csv")
                Response.WriteFile(rutaArchivo)
                Response.End()
            Else
                reportarError("No se encontró el archivo para descargar.")
            End If
        Catch ex As Exception
            reportarError("Error al intentar descargar el archivo: " & ex.Message)
        End Try
    End Sub
    Private Async Function GetGraphClient() As Task(Of (GraphServiceClient, String))
        Try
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
            Else
                Throw New Exception("No se encontró configuración de correo en la base de datos")
            End If

            If String.IsNullOrEmpty(tenantId) OrElse String.IsNullOrEmpty(clientId) OrElse
           String.IsNullOrEmpty(clientSecret) OrElse String.IsNullOrEmpty(Correo) Then
                Throw New Exception("Configuración de correo incompleta")
            End If
            Dim clientSecretCredential As New ClientSecretCredential(tenantId, clientId, clientSecret)
            Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})
            Return (graphClient, Correo)
        Catch ex As Exception
            Dim fechaHoraColombia As DateTime = TimeZoneInfo.ConvertTime(DateTime.Now,
            TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time"))
            Dim fechaActual As String = fechaHoraColombia.ToString("yyyy-MM-dd HH:mm:ss")
            Dim sqlLog As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) 
            VALUES ('Error al obtener GraphClient: {ex.Message.Replace("'", "''")}', '{fechaActual}', 
            'ERROR', '{Session("usuario")}', 'Carga Contabilidad - GetGraphClient')"
            cls.Ejecutar(sqlLog)
            Throw
        End Try
    End Function

    Private Async Function EnviarCorreoOAuth2(total As Integer,
                                          exitosos As Integer,
                                          errores As Integer,
                                          radicacionesError As String) As Task
        Try
            Dim resultado = Await GetGraphClient()
            Dim graphClient = resultado.Item1
            Dim correoRemitente = resultado.Item2
            Dim correoDestino As String = If(Session("Email"), "").ToString()
            If String.IsNullOrWhiteSpace(correoDestino) Then
                Throw New Exception("No se encontró correo de destino en la sesión")
            End If
            Dim erroresHtml As String = ""
            If Not String.IsNullOrWhiteSpace(radicacionesError) Then
                erroresHtml = "<ul>" &
                      String.Join("", radicacionesError.Split(","c).
                        Select(Function(r) $"<li>{r.Trim()}</li>")) &
                      "</ul>"
            Else
                erroresHtml = "<p>No hubo registros con error.</p>"
            End If
            Dim mensaje As New Microsoft.Graph.Models.Message With {
            .Subject = "Servicio de Alertas y Notificaciones F & F Consultores",
            .Body = New Microsoft.Graph.Models.ItemBody With {
                .ContentType = Microsoft.Graph.Models.BodyType.Html,
                .Content = $"<html>
                        <head>
                            <style>
                                body {{ font-family: 'Segoe UI', sans-serif; color: #333; }}
                                .container {{
                                    background-color: #f9f9f9;
                                    padding: 20px;
                                    border-radius: 10px;
                                    max-width: 600px;
                                    margin: auto;
                                    box-shadow: 0 2px 8px rgba(0,0,0,0.1);
                                }}
                                h2 {{ color: #2C3E50; }}
                                table {{
                                    width: 100%;
                                    border-collapse: collapse;
                                    margin-top: 20px;
                                }}
                                th, td {{
                                    padding: 10px;
                                    border-bottom: 1px solid #ccc;
                                    text-align: left;
                                    vertical-align: top;
                                }}
                                .footer {{ font-size: 12px; color: #999; text-align: center; margin-top: 30px; }}
                            </style>
                        </head>
                        <body>
                            <div class='container'>
                                <h2>Resultado de la carga de Registros</h2>
                                <p>Se realizó la carga de datos con los siguientes resultados:</p>
                                <table>
                                    <tr><th>Total leídos</th><td>{total}</td></tr>
                                    <tr><th>Registros exitosos</th><td>{exitosos}</td></tr>
                                    <tr><th>Errores</th><td>{errores}</td></tr>
                                    <tr><th>Registros no cargados</th><td>{erroresHtml}</td></tr>
                                </table>
                                <div class='footer'>
                                    Este correo fue generado automáticamente. Por favor, no responder.
                                </div>
                            </div>
                        </body>
                        </html>"
            },
            .ToRecipients = New List(Of Microsoft.Graph.Models.Recipient) From {
                New Microsoft.Graph.Models.Recipient With {
                    .EmailAddress = New Microsoft.Graph.Models.EmailAddress With {
                        .Address = correoDestino
                    }
                }
            }
        }
            Dim sendMailBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
            .Message = mensaje,
            .SaveToSentItems = True
        }
            Await graphClient.Users(correoRemitente).SendMail.PostAsync(sendMailBody)
            Dim fechaHoraColombia As DateTime = TimeZoneInfo.ConvertTime(DateTime.Now,
            TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time"))
            Dim fechaActual As String = fechaHoraColombia.ToString("yyyy-MM-dd HH:mm:ss")
            Dim sqlLog As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) 
            VALUES ('Correo enviado exitosamente a {correoDestino}', '{fechaActual}', 
            'INFO', '{Session("usuario")}', 'Carga Contabilidad - Envío Correo')"
            cls.Ejecutar(sqlLog)
        Catch ex As Exception
            Dim fechaHoraColombia As DateTime = TimeZoneInfo.ConvertTime(DateTime.Now,
            TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time"))
            Dim fechaActual As String = fechaHoraColombia.ToString("yyyy-MM-dd HH:mm:ss")

            Dim sqlLog As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) 
            VALUES ('Error al enviar correo: {ex.Message.Replace("'", "''")} - StackTrace: {ex.StackTrace.Replace("'", "''")}', 
            '{fechaActual}', 'ERROR', '{Session("usuario")}', 'Carga Contabilidad - Envío Correo')"
            cls.Ejecutar(sqlLog)
        End Try
    End Function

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