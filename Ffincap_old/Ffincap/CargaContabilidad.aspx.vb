Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports System.Net
Imports System.Net.Mail
Imports System.Threading.Tasks
Imports Azure.Identity
Imports Microsoft.Graph
Imports SixLabors.Fonts.Tables.General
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
            If Not Me.FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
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
            Dim fechaHoraColombia As DateTime = TimeZoneInfo.ConvertTime(DateTime.Now, TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time"))
            Dim fechaActual As String = fechaHoraColombia.ToString("yyyy-MM-dd HH:mm:ss")
            Using reader As New StreamReader(csvFilePath)
                Dim leeCsvEncabezado As Boolean = False
                Do While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine()
                    If String.IsNullOrWhiteSpace(line) Then Exit Do
                    If Not leeCsvEncabezado Then
                        leeCsvEncabezado = True
                        Continue Do
                    End If
                    Dim dataParts As String() = line.Split(";"c)
                    totalEmpleadosLeidos += 1
                    If dataParts.Length < 11 Then
                        numEmpleadosNoCargas += 1
                        empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & dataParts(0).Trim()
                        registrosNoEncontrados.Add(line)
                        Continue Do
                    End If
                    Dim Secuencial As String = dataParts(0).Trim()
                    Dim nit As String = dataParts(1).Trim()
                    Dim concepto As String = dataParts(4).Trim()
                    Dim sql As String = $"SELECT COUNT(*) AS CANTIDAD FROM {database}..EMPRESAS WHERE NIT = '{nit}'"
                    ds = cls.CrearDS(sql)
                    Dim cantidadStr As String = ds.Tables(0).Rows(0)("CANTIDAD").ToString()
                    Dim nitExiste As Integer = 0
                    Integer.TryParse(cantidadStr, nitExiste)
                    If nitExiste > 0 Then
                        Dim fechaAcumula As DateTime
                        If Not DateTime.TryParse(dataParts(8).Trim(), fechaAcumula) Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line)
                            Dim logFechaInvalida As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
                            VALUES ('Fecha inválida para secuencial {Secuencial}. Valor: {dataParts(8).Trim()}', '{fechaActual}', 'ERROR', '{Session("usuario")}', 'Carga Contabilidad', '{Secuencial}')"
                            cls.Ejecutar(logFechaInvalida)
                            Continue Do
                        End If
                        sql = $"INSERT INTO {database}..CONTABILIDAD 
                        (SECUENCIAL_INCAPACIDAD, NIT, NUMERO_IDENTIFICACION, APELLIDOS_NOMBRES, CONCEPTO, NOMBRE_CONCEPTO, CANTIDAD, VALOR, FECHA_ACUMULA ,OBSERVACIONES, NUMERO_INCAPACIDAD) 
                        VALUES 
                        ('{dataParts(0).Trim()}', '{dataParts(1).Trim()}', '{dataParts(2).Trim()}', '{dataParts(3).Trim()}', '{dataParts(4).Trim()}', '{dataParts(5).Trim()}', 
                         '{dataParts(6).Trim()}', '{dataParts(7).Trim()}', '{fechaAcumula:yyyy-MM-dd}', '{dataParts(9).Trim()}', '{dataParts(10).Trim()}')"
                        cls.Ejecutar(sql)
                        Dim sqlLog As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
                        VALUES ('Registro exitoso - Secuencial: {Secuencial}, NIT: {nit}', '{fechaActual}', 'INFO', '{Session("usuario")}', 'Carga Contabilidad', '{Secuencial}')"
                        cls.Ejecutar(sqlLog)
                        Dim secuencialKactus As String = Secuencial
                        Dim valorArchivo As Decimal
                        Decimal.TryParse(dataParts(7).Trim(), valorArchivo)
                        Dim noIdentificacion As String = dataParts(2).Trim()
                        secuencialKactus = dataParts(0).Trim()
                        Dim sqlBuscaHistorial As String = $"SELECT VALOR_APROBADO,VALOR_HUSI FROM {database}..HISTORIAL_HUSI WHERE SECUENCIAL_KACTUS = '{secuencialKactus}' AND NO_IDENTIFICACION = '{noIdentificacion}'"

                        ds = cls.CrearDS(sqlBuscaHistorial)
                        If ds.Tables(0).Rows.Count > 0 Then
                            Dim valorHusi As Decimal
                            Dim valorHusiR As Decimal = 0
                            Decimal.TryParse(ds.Tables(0).Rows(0)("VALOR_APROBADO").ToString().Replace(",", "."), Globalization.NumberStyles.Any, CultureInfo.InvariantCulture, valorHusi)
                            Decimal.TryParse(ds.Tables(0).Rows(0)("VALOR_HUSI").ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, valorHusiR)

                            Dim sqlValor As String = $"SELECT SUM(VALOR) AS TOTAL_VALOR, SUM(CANTIDAD) AS TOTAL_CANTIDAD 
                           FROM {database}..CONTABILIDAD 
                           WHERE SECUENCIAL_INCAPACIDAD = '{secuencialKactus}' 
                           AND NUMERO_IDENTIFICACION = '{noIdentificacion}'"

                            Dim dsValor As DataSet = cls.CrearDS(sqlValor)

                            Dim totalValor As Decimal = 0
                            Dim totalCantidad As Integer = 0

                            If dsValor IsNot Nothing AndAlso dsValor.Tables(0).Rows.Count > 0 Then
                                Dim row = dsValor.Tables(0).Rows(0)

                                If Not IsDBNull(row("TOTAL_VALOR")) Then
                                    totalValor = Convert.ToDecimal(row("TOTAL_VALOR"))
                                End If

                                If Not IsDBNull(row("TOTAL_CANTIDAD")) Then
                                    totalCantidad = Convert.ToInt32(row("TOTAL_CANTIDAD"))
                                End If
                            End If

                            Dim diferencia As Decimal = valorHusi - totalValor
                            Dim difHusiCon As Decimal = valorHusiR - totalValor
                            Dim sqlActualiza As String = $"UPDATE {database}..HISTORIAL_HUSI 
                                SET VALOR_DIFERENCIA_EPS_CONTABILIDAD = {diferencia.ToString().Replace(",", ".")}, 
                                    VALOR_CONTABILIDAD = {totalValor},
                                    DIAS_CONTABILIDAD = {totalCantidad}
                                WHERE SECUENCIAL_KACTUS = '{secuencialKactus}' 
                                  AND NO_IDENTIFICACION = '{noIdentificacion}'"
                            cls.Ejecutar(sqlActualiza)
                            empleadosCargaExitosas += 1
                        Else
                            Dim sqlBuscaRH As String = $"SELECT * FROM {database}..Recursos_Humanos WHERE SECUENCIAL_INCAPACIDAD = '{secuencialKactus}' AND NUMERO_IDENTIFICACION = '{noIdentificacion}'"
                            Dim dsRH As DataSet = cls.CrearDS(sqlBuscaRH)
                            Dim motivo As String
                            Dim errorCarga As String = ""
                            If dsRH.Tables(0).Rows.Count > 0 Then
                                motivo = "Encontrado en Recursos_Humanos"
                                errorCarga = "Pendiente verificacion"
                            Else
                                motivo = "No encontrado en HISTORIAL_HUSI ni Recursos_Humanos"
                                errorCarga = "No encontrado"
                            End If
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & secuencialKactus
                            registrosNoEncontrados.Add(line & ";" & errorCarga)
                            Dim sqlLogFail As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
                                VALUES ('Registro no cargado - {motivo}', '{fechaActual}', 'WARN', '{Session("usuario")}', 'Carga Contabilidad', '{secuencialKactus}')"
                            cls.Ejecutar(sqlLogFail)
                        End If
                    Else
                        numEmpleadosNoCargas += 1
                        empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                        registrosNoEncontrados.Add(line & ";No encontrado")
                        Dim motivo As String = $"NIT inexistente: {nit}"
                        Dim sqlLogFail As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
                        VALUES ('Registro no cargado - {motivo}', '{fechaActual}', 'WARN', '{Session("usuario")}', 'Carga Contabilidad', '{Secuencial}')"
                        cls.Ejecutar(sqlLogFail)
                    End If
                Loop
            End Using
            If numEmpleadosNoCargas > 0 AndAlso registrosNoEncontrados.Count > 1 Then
                Dim rutaArchivoNoEncontrados As String = Server.MapPath("~/Upload/NoEncontrados.csv")
                File.WriteAllLines(rutaArchivoNoEncontrados, registrosNoEncontrados)
                Session("archivoNoEncontrados") = rutaArchivoNoEncontrados
                btnDescargarExcel.Visible = True
            End If

            Task.Run(Function() EnviarCorreoOAuth2(totalEmpleadosLeidos, empleadosCargaExitosas, numEmpleadosNoCargas, empleadosNoCargas))
            ocultarProcesamientoOk()
            reportarExito($"Archivo: {FileUploader.PostedFile.FileName}<br>Cargado exitosamente.")
            Me.txtTotalLeidas.Text = totalEmpleadosLeidos
            Me.txtNumCargaExitosa.Text = empleadosCargaExitosas
            Me.txtNumCargaError.Text = numEmpleadosNoCargas
            Me.txtNumRadCargaError.Text = empleadosNoCargas
            For Each ctrl As Control In {lblTotalLeidas, lblNumCargaExitosa, lblNumCargaError, lblNumRadCargaError, txtTotalLeidas, txtNumCargaExitosa, txtNumCargaError, txtNumRadCargaError}
                ctrl.Visible = True
            Next
            File.Delete(csvFilePath)
        Catch ex As Exception
            reportarError("Error durante la carga: " & ex.Message)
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
    Private Async Function GetGraphClient() As Task(Of GraphServiceClient)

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

        End If

        Dim clientSecretCredential As New ClientSecretCredential(
        tenantId,
        clientId,
        clientSecret
    )

        Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})

        Return graphClient
    End Function


    Private Async Function EnviarCorreoOAuth2(total As Integer,
                                          exitosos As Integer,
                                          errores As Integer,
                                          radicacionesError As String) As Task
        Try
            Dim graphClient = Await GetGraphClient()

            Dim correoDestino As String = If(Session("Email"), "").ToString()
            If String.IsNullOrWhiteSpace(correoDestino) Then
                Exit Function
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

            ' Crear mensaje
            Dim mensaje As New Microsoft.Graph.Models.Message With {
            .Subject = "Servicio de Alertas y Notificaciones F & F Consultores",
            .Body = New Microsoft.Graph.Models.ItemBody With {
                .ContentType = Microsoft.Graph.Models.BodyType.Html,
                .Content =
$"<html>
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
                    .EmailAddress = New Microsoft.Graph.Models.EmailAddress With {.Address = correoDestino}
                }
            }
        }

            ' Enviar correo
            Dim sendMailBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
            .Message = mensaje,
            .SaveToSentItems = True
        }

            Await graphClient.Users(correoDestino).SendMail.PostAsync(sendMailBody)

        Catch ex As Exception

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