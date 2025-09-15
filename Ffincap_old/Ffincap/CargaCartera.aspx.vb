
Imports System.Data.SqlClient
Imports System.Diagnostics.Eventing.Reader
Imports System.Globalization
Imports System.IO
Imports System.Net
Imports System.Net.Mail
Imports System.Threading.Tasks
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports Azure.Identity
Imports ClosedXML.Excel
Imports DocumentFormat.OpenXml.Wordprocessing
Imports Microsoft.Graph
Imports SixLabors.Fonts.Tables.General
Public Class CargaCartera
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
            Dim totalIncapLeidas As Integer = 0
            Dim empleadosCargaExitosas As Integer = 0
            Dim numEmpleadosNoCargas As Integer = 0
            Dim listaNoCargados As New List(Of String)
            Dim resumenDiferencias As New System.Text.StringBuilder()
            If Not Me.FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Return
            End If
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then Directory.CreateDirectory(uploadFolderPath)
            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)
            Dim fechaHoraColombia As DateTime = TimeZoneInfo.ConvertTime(DateTime.Now, TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time"))
            Dim fechaActual As String = fechaHoraColombia.ToString("yyyy-MM-dd HH:mm:ss")
            Dim dtResumen As New DataTable()
            dtResumen.Columns.AddRange({
            New DataColumn("Recibo Caja"),
            New DataColumn("VALOR FYF HISTORIAL"),
            New DataColumn("VALOR REPORTADA CARTERA"),
            New DataColumn("Diferencia"),
            New DataColumn("Mayor")
        })

            Dim dtCoincidencias As New DataTable()
            dtCoincidencias.Columns.AddRange({
            New DataColumn("NUMERO_IDENTIFICACION"),
            New DataColumn("NO_RADICACION"),
            New DataColumn("FECHA_INICIO"),
            New DataColumn("FECHA_FIN"),
            New DataColumn("VALOR_APROBADO"),
            New DataColumn("VALAPR"),
            New DataColumn("RC_HUSI")
        })
            Using reader As New StreamReader(csvFilePath)
                Dim leeCsvEncabezado As Boolean = False
                While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine()
                    If String.IsNullOrWhiteSpace(line) Then Exit While
                    If Not leeCsvEncabezado Then
                        leeCsvEncabezado = True
                        Continue While
                    End If
                    Dim dataParts As String() = line.Split(";"c)
                    totalIncapLeidas += 1
                    If dataParts.Length < 5 Then
                        numEmpleadosNoCargas += 1
                        listaNoCargados.Add(dataParts(0).Trim())
                        Continue While
                    End If
                    Dim ReciboCaja As String = dataParts(0).Trim()
                    Dim nit As String = dataParts(1).Trim()
                    Dim FechaPago As String = dataParts(2).Trim()
                    Dim ValorReportado As String = dataParts(4).Trim()
                    Dim sql As String = $"SELECT 
                                        (SELECT COUNT(*) FROM {database}..EMPRESAS WHERE NIT='{nit}') AS NIT_EXISTE,
                                        (SELECT COUNT(*) FROM {database}..CARTERA WHERE RECIBO_CAJA='{ReciboCaja}' AND NIT='{nit}') AS RECIBO_EXISTE"
                    Dim dsVal = cls.CrearDS(sql)
                    Dim nitExiste As Integer = Convert.ToInt32(dsVal.Tables(0).Rows(0)("NIT_EXISTE"))
                    Dim reciboExiste As Integer = Convert.ToInt32(dsVal.Tables(0).Rows(0)("RECIBO_EXISTE"))
                    If reciboExiste = 0 AndAlso nitExiste > 0 Then
                        Dim fechaAcumula As DateTime
                        If Not DateTime.TryParse(FechaPago, fechaAcumula) Then
                            numEmpleadosNoCargas += 1
                            listaNoCargados.Add(ReciboCaja)
                            cls.Ejecutar($"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
                                     VALUES ('Fecha inválida para secuencial {ReciboCaja}. Valor: {FechaPago}', '{fechaActual}', 'ERROR', '{Session("usuario")}', 'Carga cartera', '{ReciboCaja}')")
                            Continue While
                        End If
                        Dim sqlNumrads As String = $"SELECT * FROM {database}..HISPAGOS WHERE NUMCOMPAG = '{ReciboCaja}'"
                        Dim dsRad = cls.CrearDS(sqlNumrads)
                        For Each fila In dsRad.Tables(0).Rows
                            Dim numrad As String = fila("NUMRAD").ToString()
                            Dim NUMDIAREC As String = fila("NUMDIAREC").ToString()
                            Dim VALOR_APROBADO As String = fila("VALAPR").ToString()
                            Dim FECCOB As String = fila("FECCOB").ToString()
                            Dim sqlInfoRadicacion As String = $"SELECT * FROM {database}..RADICACIONES WHERE NUMRAD = '{numrad}'"
                            Dim dsInfo = cls.CrearDS(sqlInfoRadicacion)
                            If dsInfo.Tables(0).Rows.Count > 0 Then
                                Dim cedula As String = dsInfo.Tables(0).Rows(0)("NUMERO_IDENTIFICACION").ToString()
                                Dim fechaInicio As String = CDate(dsInfo.Tables(0).Rows(0)("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd")
                                Dim fechaFin As String = CDate(dsInfo.Tables(0).Rows(0)("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd")
                                Dim noRad As String = dsInfo.Tables(0).Rows(0)("NO_RADICACION").ToString()
                                Dim valor As String = dsInfo.Tables(0).Rows(0)("VALINC").ToString()
                                Dim dias As String = dsInfo.Tables(0).Rows(0)("DIAS_INCAPACIDAD").ToString()
                                Dim observaciones As String = dsInfo.Tables(0).Rows(0)("OBSERV").ToString()
                                Dim tipoContingencia As String = dsInfo.Tables(0).Rows(0)("TIPO_CONTINGENCIA").ToString()
                                Dim ano As String = CDate(dsInfo.Tables(0).Rows(0)("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy")
                                Dim Secuencial As String = dsInfo.Tables(0).Rows(0)("TXTMEDTELCTO").ToString()
                                Dim sqlInfoEMPLEADO As String = $"SELECT * FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = '{cedula}'"
                                Dim dsInfoEMPLEADO = cls.CrearDS(sqlInfoEMPLEADO)
                                Dim nombres As String = dsInfoEMPLEADO.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
                                Dim descripcionContingencia As String = ""
                                If tipoContingencia <> "" Then
                                    Dim dsCont = cls.CrearDS($"SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA = '{tipoContingencia}'")
                                    If dsCont.Tables(0).Rows.Count > 0 Then
                                        descripcionContingencia = dsCont.Tables(0).Rows(0)("DESCRIPCION_TIPO_CONTINGENCIA").ToString()
                                    End If
                                End If
                                Dim nombreConcepto
                                Dim prorroga As String = dsInfo.Tables(0).Rows(0)("PRORGA").ToString()
                                Dim estadoIncapacidad As String = dsInfo.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString()
                                Dim estadoCargueInicial = ObtenerEstadoInicial(estadoIncapacidad, prorroga, dias)
                                Dim SqlEps As String = $" select * from  {database}.. empleado where numero_identificacion='{cedula}'"
                                Dim dsInfoeps = cls.CrearDS(SqlEps)
                                Dim codigoEps As String = dsInfoeps.Tables(0).Rows(0)("CODEPS").ToString()
                                Dim codepss As String = $"select * from epss where eps='{codigoEps}'"
                                Dim dscodepss = cls.CrearDS(codepss)
                                Dim entidad As String = dscodepss.Tables(0).Rows(0)("NOMBRE_EPS").ToString()
                                Dim sqlExisteHistorial As String = $"SELECT COUNT(*) AS Coincidencias FROM {database}..HISTORIAL_HUSI 
                                WHERE NO_IDENTIFICACION = '{cedula}' AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' AND FECHA_FIN_INCAPACIDAD = '{fechaFin}' AND NO_RADICACION='{noRad}'"
                                Dim dsHist = cls.CrearDS(sqlExisteHistorial)
                                If Integer.Parse(dsHist.Tables(0).Rows(0)("Coincidencias").ToString()) > 0 Then
                                    Dim sqlValinc As String = $"SELECT VALINC FROM {database}..RADICACIONES WHERE NUMRAD = '{numrad}'"
                                    Dim valinc As Double = Convert.ToDouble(cls.EjecutarScalar(sqlValinc))
                                    Dim sqlPagos As String = $"SELECT COALESCE(SUM(VALAPR), 0) FROM {database}..HISPAGOS WHERE NUMRAD = '{numrad}'"
                                    Dim valapr As Double = Convert.ToDouble(cls.EjecutarScalar(sqlPagos))
                                    Dim sqldIAS As String = $"SELECT COALESCE(SUM(NUMDIAREC), 0) FROM {database}..HISPAGOS WHERE NUMRAD = '{numrad}'"
                                    Dim numdiarecT As Double = Convert.ToDouble(cls.EjecutarScalar(sqldIAS))
                                    Dim variacionCincoPorcT As Double = valinc * 0.05
                                    Dim nuevoEstado As String = If(valapr >= (valinc - variacionCincoPorcT), "7", "11")
                                    Dim descripcionEstado As String = If(nuevoEstado = "7", "PAGADA", "CXC PAGO PARCIAL")
                                    Dim diferenciaEpsHusi As String = valinc - valapr
                                    Dim sqlUpdateHistorial As String = $"
                                    UPDATE {database}..HISTORIAL_HUSI 
                                    SET 
                                        RC_HUSI = '{ReciboCaja}', 
                                        FECHA_PAGO_CONTABILIZACIÓN = '{FechaPago}',
                                        VALOR_APROBADO = '{valapr}', 
                                        ESTADO_CARGUE_INICIAL = '{descripcionEstado}',
                                        DIAS_RECONOCIDOS = '{numdiarecT}',
                                        DIF_VALOR_EPS_HUSI ='{diferenciaEpsHusi}',
                                        VALOR_HUSI ='{valinc}'
                                    WHERE 
                                        NO_IDENTIFICACION = '{cedula}' 
                                        AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' 
                                        AND FECHA_FIN_INCAPACIDAD = '{fechaFin}' 
                                        AND NO_RADICACION='{noRad}'
                                        AND SECUENCIAL_KACTUS='{Secuencial}'"
                                    cls.Ejecutar(sqlUpdateHistorial)
                                    Dim sqlUpdaterteps As String = $"UPDATE {database}..HISPAGOS SET FECPAG = '{FechaPago}' WHERE NUMRAD = '{numrad}' AND NUMDIAREC ='{numdiarecT}'"
                                    cls.Ejecutar(sqlUpdaterteps)
                                    Dim sqlUpdateRadic As String = $"UPDATE {database}..RADICACIONES SET TXTMEDTELCTO = '{Secuencial}' WHERE NUMRAD = '{numrad}'"
                                    cls.Ejecutar(sqlUpdateRadic)
                                    Dim sqlValCoin = $"
                                            WITH Coincidencias AS (
                                                SELECT 
                                                    R.NUMERO_IDENTIFICACION,
                                                    R.NO_RADICACION,
                                                    R.FECHA_INICIO_INCAPACIDAD,
                                                    R.FECHA_FIN_INCAPACIDAD,
                                                    ISNULL(H.VALOR_APROBADO, 0) AS VALOR_APROBADO,
                                                    ISNULL(E.VALAPR, 0) AS VALAPR,
                                                    H.RC_HUSI,
                                                    ROW_NUMBER() OVER (PARTITION BY R.NO_RADICACION ORDER BY R.NO_RADICACION) AS rn
                                                FROM {database}..RADICACIONES R
                                                LEFT JOIN {database}..HISTORIAL_HUSI H 
                                                    ON R.NUMERO_IDENTIFICACION = H.NO_IDENTIFICACION 
                                                    AND R.FECHA_INICIO_INCAPACIDAD = H.FECHA_INICIO_INCAPACIDAD 
                                                    AND R.FECHA_FIN_INCAPACIDAD = H.FECHA_FIN_INCAPACIDAD
                                                LEFT JOIN {database}..RTAEPS E ON R.NUMRAD = E.NUMRAD
                                                WHERE R.NUMRAD = '{numrad}'
                                            )
                                            SELECT * FROM Coincidencias WHERE rn = 1"
                                    Dim dsCoin = cls.CrearDS(sqlValCoin)
                                    For Each row As DataRow In dsCoin.Tables(0).Rows
                                        Dim valAprobadoCoinc As Decimal = 0D
                                        Dim valValaprCoinc As Decimal = 0D
                                        Decimal.TryParse(row("VALOR_APROBADO").ToString().Replace(".", "").Replace(",", ""), valAprobadoCoinc)
                                        Decimal.TryParse(row("VALAPR").ToString().Replace(".", "").Replace(",", ""), valValaprCoinc)
                                        dtCoincidencias.Rows.Add(
                                        row("NUMERO_IDENTIFICACION").ToString(),
                                        row("NO_RADICACION").ToString(),
                                        CDate(row("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd"),
                                        CDate(row("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd"),
                                        valAprobadoCoinc.ToString("C0"),
                                        valValaprCoinc.ToString("C0"),
                                        row("RC_HUSI").ToString()
                                    )
                                    Next
                                Else
                                    Dim ValorDiferenciaP = CDbl(valor) - CDbl(VALOR_APROBADO)
                                    cls.Ejecutar($"
                                            INSERT INTO {database}..HISTORIAL_HUSI 
                                            (NO_RADICACION, SECUENCIAL_KACTUS, NIT, EPS, VALOR_HUSI, NO_IDENTIFICACION, APELLIDOS_NOMBRES, 
                                             FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_RECONOCIDOS, OBSERVACIONES, ANO_RECEPCION, 
                                             TIPO_INCAPACIDAD, CONTINGENCIA, ESTADO_CARGUE_INICIAL, DIAS_INCAPACIDAD, VALOR_APROBADO,
                                             PERIODO_PLANTILLA, DIF_VALOR_EPS_HUSI, ESTADO_FINAL_PROCESO,RC_HUSI,FECHA_PAGO_CONTABILIZACIÓN,NO_INCAPACIDAD) 
                                            VALUES 
                                            ('{noRad}', 'SRK', '{nit}', '{entidad}', '{valor}', '{cedula}', '{nombres}', 
                                             '{fechaInicio}', '{fechaFin}', '{dias}', '{observaciones}', '{ano}',  
                                             '{nombreConcepto}', '{descripcionContingencia}', '{estadoCargueInicial}', '{NUMDIAREC}', 
                                             '{VALOR_APROBADO}', 'Plantilla del {fechaInicio:dd/MM/yyyy} al {fechaFin:dd/MM/yyyy}', 
                                             '{ValorDiferenciaP}', '{estadoCargueInicial}','{ReciboCaja}','{FECCOB}','')")
                                End If
                            End If
                        Next
                        Dim sqlSuma = $"
                            SELECT 
                                SUM(VALOR_APROBADO) AS TOTAL_VALOR_HUSI
                            FROM (
                                SELECT 
                                    R.NO_RADICACION, 
                                    MAX(TRY_CAST(RT.VALAPR AS DECIMAL(18,2))) AS VALOR_APROBADO
                                FROM {database}..HISTORIAL_HUSI H
                                LEFT JOIN {database}..RADICACIONES R 
                                    ON (
                                        (H.SECUENCIAL_KACTUS = 'SRK' AND H.NO_RADICACION = R.NO_RADICACION)
                                        OR
                                        (H.SECUENCIAL_KACTUS <> 'SRK' AND H.SECUENCIAL_KACTUS = R.TXTMEDTELCTO)
                                    )
                                LEFT JOIN {database}..HISPAGOS RT ON R.NUMRAD = RT.NUMRAD
                                WHERE RT.NUMCOMPAG = '{ReciboCaja}'
                                GROUP BY R.NO_RADICACION
                            ) AS Unicos"
                        Dim valorHUSI As Decimal = If(IsDBNull(cls.EjecutarScalar(sqlSuma)), 0D, Convert.ToDecimal(cls.EjecutarScalar(sqlSuma)))
                        Dim valorReportadoDecimal As Decimal
                        Decimal.TryParse(ValorReportado.Replace(".", "").Replace(",", ""), valorReportadoDecimal)
                        Dim diferencia As Decimal = Math.Abs(valorHUSI - valorReportadoDecimal)
                        Dim mayor As String = If(valorHUSI > valorReportadoDecimal, "VALOR EN FYF", If(valorReportadoDecimal > valorHUSI, "VALOR REPORTADO", "IGUALES"))
                        resumenDiferencias.Append($"<tr><td>{ReciboCaja}</td><td>{valorHUSI:C0}</td><td>{valorReportadoDecimal:C0}</td><td>{diferencia:C0}</td><td>{mayor}</td></tr>")
                        dtResumen.Rows.Add(ReciboCaja, valorHUSI.ToString("C0"), valorReportadoDecimal.ToString("C0"), diferencia.ToString("C0"), mayor)
                        sql = $"INSERT INTO {database}..CARTERA (RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO) 
                        VALUES ('{ReciboCaja}', '{nit}', '{fechaAcumula:yyyy-MM-dd}', '{dataParts(3).Trim()}', '{dataParts(4).Trim()}')"
                        cls.Ejecutar(sql)
                        empleadosCargaExitosas += 1
                    Else
                        numEmpleadosNoCargas += 1
                        listaNoCargados.Add(ReciboCaja)
                    End If
                End While
            End Using
            Dim rutaResumenExcel As String = Server.MapPath("~/Upload/ResumenCartera.xlsx")
            If File.Exists(rutaResumenExcel) Then File.Delete(rutaResumenExcel)
            Using wb As New XLWorkbook()
                wb.Worksheets.Add(dtResumen, "Resumen")
                wb.SaveAs(rutaResumenExcel)
            End Using
            Dim rutaCoincidenciasExcel As String = Server.MapPath("~/Upload/DetalleCoincidencias.xlsx")
            If File.Exists(rutaCoincidenciasExcel) Then File.Delete(rutaCoincidenciasExcel)
            Using wb As New XLWorkbook()
                wb.Worksheets.Add(dtCoincidencias, "Coincidencias")
                wb.SaveAs(rutaCoincidenciasExcel)
            End Using
            Task.Run(Function() EnviarCorreoOAuth2(totalIncapLeidas,
            empleadosCargaExitosas,
            numEmpleadosNoCargas,
            String.Join(",", listaNoCargados),
            resumenDiferencias.ToString(),
            rutaResumenExcel,
            rutaCoincidenciasExcel))
            File.Delete(csvFilePath)
            ocultarProcesamientoOk()
            reportarExito($"Archivo: {FileUploader.FileName} fue cargado exitosamente.")
            txtTotalLeidas.Text = totalIncapLeidas.ToString()
            txtNumCargaExitosa.Text = empleadosCargaExitosas.ToString()
            txtNumCargaError.Text = numEmpleadosNoCargas.ToString()
            txtNumRadCargaError.Text = numEmpleadosNoCargas.ToString()
            lblTotalLeidas.Visible = True
            lblNumCargaExitosa.Visible = True
            lblNumCargaError.Visible = True
            lblNumRadCargaError.Visible = True
            txtTotalLeidas.Visible = True
            txtNumCargaExitosa.Visible = True
            txtNumCargaError.Visible = True
            txtNumRadCargaError.Visible = True
        Catch ex As Exception
            reportarError("Error durante la carga: " & ex.Message)
        End Try
    End Sub
    Private Function ObtenerEstadoInicial(estadoIncapacidad As String, prorroga As String, dias As String) As String
        Dim diasInt As Integer
        Integer.TryParse(dias, diasInt)
        Select Case estadoIncapacidad
            Case "7" : Return "PAGADA"
            Case "11" : Return "CXC PAGO PARCIAL"
            Case "9" : Return "GASTO"
            Case "2", "12" : Return "CXC"
            Case Else
                If prorroga = "S" Then
                    Return "CXC"
                ElseIf diasInt <= 2 Then
                    Return "GASTO"
                Else
                    Return "CXC"
                End If
        End Select
    End Function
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
                                         radicacionesError As String,
                                         diferenciasHtml As String,
                                         rutaExcel As String,
                                         rutaCoincidenciasExcel As String) As Task
        Try
            Dim graphClient = Await GetGraphClient()
            Dim correoDestino = Session("Email").ToString()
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
                        max-width: 700px;
                        margin: auto;
                        box-shadow: 0 2px 8px rgba(0,0,0,0.1);
                    }}
                    table {{
                        width: 100%;
                        border-collapse: collapse;
                        margin-top: 20px;
                    }}
                    th, td {{
                        padding: 10px;
                        border: 1px solid #ccc;
                        text-align: center;
                    }}
                    th {{ background-color: #eee; }}
                </style>
            </head>
            <body>
                <div class='container'>
                    <h2>Resumen de carga de cartera</h2>
                    <p><strong>Total registros leídos:</strong> {total}</p>
                    <p><strong>Registros cargados exitosamente:</strong> {exitosos}</p>
                    <p><strong>Registros con error:</strong> {errores}</p>
                    <p><strong>Recibo de caja no cargado:</strong> {radicacionesError}</p>
                    <h3>Diferencias de valores</h3>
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
            mensaje.Attachments = New List(Of Microsoft.Graph.Models.Attachment)()
            If Not String.IsNullOrEmpty(rutaExcel) AndAlso File.Exists(rutaExcel) Then
                Dim bytes = File.ReadAllBytes(rutaExcel)
                mensaje.Attachments.Add(New Microsoft.Graph.Models.FileAttachment With {
                .Name = Path.GetFileName(rutaExcel),
                .ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                .ContentBytes = bytes
            })
            End If
            If Not String.IsNullOrEmpty(rutaCoincidenciasExcel) AndAlso File.Exists(rutaCoincidenciasExcel) Then
                Dim bytes = File.ReadAllBytes(rutaCoincidenciasExcel)
                mensaje.Attachments.Add(New Microsoft.Graph.Models.FileAttachment With {
                .Name = Path.GetFileName(rutaCoincidenciasExcel),
                .ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                .ContentBytes = bytes
            })
            End If
            Dim sendMailBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
            .Message = mensaje,
            .SaveToSentItems = True
        }
            Await graphClient.Users(correoDestino).SendMail.PostAsync(sendMailBody)
        Catch ex As Exception
            reportarError("Error al enviar correo: " & ex.ToString())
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
#Region "Control Log"
#End Region
End Class