Imports System.Data.SqlClient
Imports System.IO
Imports System.Net
Imports System.Net.Mail
Imports System.Threading.Tasks
Imports Azure.Identity
Imports Microsoft.Graph
Imports SixLabors.Fonts.Tables.General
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
    Private Sub cargarArchivo()
        Try
            If Not FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Return
            End If
            Dim uploadFolderPath = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then Directory.CreateDirectory(uploadFolderPath)
            Dim csvFilePath = Path.Combine(uploadFolderPath, Path.GetFileName(FileUploader.FileName))
            FileUploader.SaveAs(csvFilePath)
            Dim fechaInicioRango As Date, fechaFinRango As Date
            If Not Date.TryParseExact(txtFechaInicio.Text, "dd/MM/yyyy", Nothing, Globalization.DateTimeStyles.None, fechaInicioRango) OrElse
            Not Date.TryParseExact(txtFechaFin.Text, "dd/MM/yyyy", Nothing, Globalization.DateTimeStyles.None, fechaFinRango) Then
                Throw New Exception("Formato de fecha incorrecto. Use dd/mm/aaaa")
            End If
            Dim fechaInicioRangoM = fechaInicioRango.AddMonths(-1)
            Dim fechaFinRangoM = fechaFinRango.AddMonths(1)
            Dim fechaActual = TimeZoneInfo.ConvertTime(DateTime.Now, TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")).ToString("yyyy-MM-dd HH:mm:ss")
            Dim totalLeidos As Integer = 0, exitosos As Integer = 0, fallidos As Integer = 0
            Dim listaFallidos As New List(Of String)
            btnDescargarExcel.Visible = False
            Using reader As New StreamReader(csvFilePath)
                Dim encabezadoLeido As Boolean = False
                While Not reader.EndOfStream
                    Dim line = reader.ReadLine()
                    If String.IsNullOrWhiteSpace(line) Then Exit While
                    If Not encabezadoLeido Then encabezadoLeido = True : Continue While
                    Dim parts = line.Split(";"c)
                    If parts.Length < 15 Then Continue While
                    totalLeidos += 1
                    Dim campos = parts.Select(Function(p) p.Trim()).ToArray()
                    Dim secuencial = campos(0), nit = campos(1), entidad = campos(2), valor = campos(3), identificacion = campos(4)
                    Dim nombres = campos(5), fechaInicio = campos(6), fechaFin = campos(7), dias = campos(8), observaciones = campos(9)
                    Dim concepto = campos(10), tipoIncap = campos(11), nombreConcepto = campos(12), numeroIncapacidad = campos(13), fechaRadicacion = campos(14)
                    Dim ds = cls.CrearDS($"
                    SELECT COUNT(*) AS CANT, MAX(NO_RADICACION) AS NO_RAD, MAX(TXTNUMINCEPS) AS NUM_INCAP,
                           MAX(FECINCEPS) AS FEC_RAD, MAX(TIPO_CONTINGENCIA) AS TIPO_CONT, MAX(PRORGA) AS PRORROGA,
                           MAX(ESTADO_INCAPACIDAD) AS ESTADO, MAX(NUMRAD) AS NUMRAD
                    FROM {database}..RADICACIONES
                    WHERE NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{identificacion}' 
                      AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' AND FECHA_FIN_INCAPACIDAD = '{fechaFin}'
                      AND VALINC = '{valor}'
                      AND FECHA_RECEPCION BETWEEN '{fechaInicioRangoM:yyyy-MM-dd}' AND '{fechaFinRangoM:yyyy-MM-dd}'
                      AND (TXTMEDTELCTO = '{secuencial}' OR TXTMEDTELCTO IS NULL OR TXTMEDTELCTO = '')")
                    Dim row = ds.Tables(0).Rows(0)
                    Dim existeRad = CInt(row("CANT"))
                    Dim noRad = row("NO_RAD"), numrad = row("NUMRAD")
                    Dim numIncap = If(IsDBNull(row("NUM_INCAP")), "", row("NUM_INCAP").ToString())
                    Dim fechaRad = If(IsDBNull(row("FEC_RAD")), "", Convert.ToDateTime(row("FEC_RAD")).ToString("yyyy-MM-dd"))
                    Dim tipoContingencia = If(IsDBNull(row("TIPO_CONT")), "", row("TIPO_CONT").ToString())
                    Dim prorroga = If(IsDBNull(row("PRORROGA")), "", row("PRORROGA").ToString())
                    Dim estadoIncapacidad = If(IsDBNull(row("ESTADO")), "", row("ESTADO").ToString())
                    Dim ano = If(String.IsNullOrEmpty(fechaRad), "", Convert.ToDateTime(fechaRad).Year.ToString())
                    Dim descripcionContingencia As String = ""
                    If tipoContingencia <> "" Then
                        Dim dsCont = cls.CrearDS($"SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA = '{tipoContingencia}'")
                        If dsCont.Tables(0).Rows.Count > 0 Then
                            descripcionContingencia = dsCont.Tables(0).Rows(0)("DESCRIPCION_TIPO_CONTINGENCIA").ToString()
                        End If
                    End If
                    Dim SQLP = cls.CrearDS($"SELECT MAX(NUMDIAREC) AS NUMDIAREC ,MAX(VALAPR) AS VALAPR, MAX(NUMCOMPAG) AS NUMCOMPAG ,MAX(FECPAG) AS FECPAG FROM {database}..RTAEPS WHERE NUMRAD='{numrad}'")
                    Dim DiasReconocidos = If(SQLP.Tables(0).Rows.Count > 0 AndAlso Not IsDBNull(SQLP.Tables(0).Rows(0)("NUMDIAREC")), SQLP.Tables(0).Rows(0)("NUMDIAREC").ToString(), "")
                    Dim valorPagado = If(SQLP.Tables(0).Rows.Count > 0 AndAlso Not IsDBNull(SQLP.Tables(0).Rows(0)("VALAPR")), SQLP.Tables(0).Rows(0)("VALAPR").ToString(), "")
                    Dim NUMCOMPAG = If(SQLP.Tables(0).Rows.Count > 0 AndAlso Not IsDBNull(SQLP.Tables(0).Rows(0)("NUMCOMPAG")), SQLP.Tables(0).Rows(0)("NUMCOMPAG").ToString(), "")
                    Dim FECCOB = ""
                    If SQLP.Tables(0).Rows.Count > 0 AndAlso Not IsDBNull(SQLP.Tables(0).Rows(0)("FECPAG")) Then
                        FECCOB = Convert.ToDateTime(SQLP.Tables(0).Rows(0)("FECPAG")).ToString("yyyy-MM-dd")
                    End If
                    Dim noRadProcesados As New HashSet(Of String)

                    Dim estadoCargueInicial = ObtenerEstadoInicial(estadoIncapacidad, prorroga, dias, concepto)
                    Dim dsH = cls.CrearDS($"SELECT * FROM {database}..HISPAGOS WHERE NUMRAD='{numrad}'")
                    If existeRad > 0 AndAlso Not IsDBNull(noRad) Then

                        Dim REV = cls.CrearDS($"SELECT SECUENCIAL_KACTUS FROM {database}..HISTORIAL_HUSI WHERE NO_RADICACION='{noRad}'")

                        If REV IsNot Nothing AndAlso REV.Tables.Count > 0 AndAlso REV.Tables(0).Rows.Count > 0 Then

                            fallidos += 1
                            listaFallidos.Add(secuencial)
                            cls.Ejecutar($"INSERT INTO {database}..Recursos_Humanos (SECUENCIAL_INCAPACIDAD, NIT, NOMBRE_ENTIDAD, VALOR_INCAP, NUMERO_IDENTIFICACION, APELLIDOS_NOMBRES, FECHA_INICIO, FECHA_FIN, NUMERO_DIAS, OBSERVACIONES, CONCEPTO, TIPO_INCAP, NUMERO_INCAPACIDAD, FECHA_RADICACION, NOMBRE_CONCEPTO, ERROR_CARGA, RANGO) VALUES ('{secuencial}', '{nit}', '{entidad}', '{valor}', '{identificacion}', '{nombres}', '{fechaInicio}', '{fechaFin}', '{dias}', '{observaciones}', '{concepto}', '{tipoIncap}', '{numeroIncapacidad}', '{fechaRadicacion}', '{nombreConcepto}', 'REPETIDA', 'Plantilla del {fechaInicioRango:dd/MM/yyyy} al {fechaFinRango:dd/MM/yyyy}')")

                            Dim secuencialBD As String = If(IsDBNull(REV.Tables(0).Rows(0)("SECUENCIAL_KACTUS")), "", REV.Tables(0).Rows(0)("SECUENCIAL_KACTUS").ToString())


                            If Not String.IsNullOrWhiteSpace(secuencial) AndAlso secuencial <> secuencialBD Then
                                Dim sqlUpdateHistorial As String = $"
                                        UPDATE {database}..HISTORIAL_HUSI 
                                        SET SECUENCIAL_KACTUS = '{secuencial}'
                                        WHERE NO_IDENTIFICACION = '{identificacion}' 
                                          AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' 
                                          AND FECHA_FIN_INCAPACIDAD = '{fechaFin}' 
                                          AND NO_RADICACION='{noRad}'"
                                cls.Ejecutar(sqlUpdateHistorial)

                            End If
                        Else
                            RegistrarHistorialFinal(noRad, secuencial, nit, entidad, valor, identificacion, nombres, fechaInicio,
                                            fechaFin, dias, observaciones, ano, numIncap, nombreConcepto, descripcionContingencia,
                                            estadoCargueInicial, DiasReconocidos, valorPagado, fechaInicioRango, fechaFinRango, fechaActual, NUMCOMPAG, FECCOB)
                            exitosos += 1
                        End If
                    Else
                        Dim estadoRH = determinarEstadoRH(nit, identificacion, fechaInicio, fechaFin, secuencial, fechaInicioRango, fechaFinRango, valor)
                        Dim dsSimilar = cls.CrearDS($"SELECT COUNT(*) AS CANT FROM {database}..RADICACIONES WHERE NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{identificacion}' AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' AND FECHA_FIN_INCAPACIDAD = '{fechaFin}' AND FECHA_RECEPCION BETWEEN '{fechaInicioRangoM:yyyy-MM-dd}' AND '{fechaFinRangoM:yyyy-MM-dd}' AND (TXTMEDTELCTO = '{secuencial}' OR TXTMEDTELCTO IS NULL OR TXTMEDTELCTO = '')")
                        If CInt(dsSimilar.Tables(0).Rows(0)("CANT")) > 0 Then estadoRH = "Valores diferentes"
                        cls.Ejecutar($"INSERT INTO {database}..Recursos_Humanos (SECUENCIAL_INCAPACIDAD, NIT, NOMBRE_ENTIDAD, VALOR_INCAP, NUMERO_IDENTIFICACION, APELLIDOS_NOMBRES, FECHA_INICIO, FECHA_FIN, NUMERO_DIAS, OBSERVACIONES, CONCEPTO, TIPO_INCAP, NUMERO_INCAPACIDAD, FECHA_RADICACION, NOMBRE_CONCEPTO, ERROR_CARGA, RANGO) VALUES ('{secuencial}', '{nit}', '{entidad}', '{valor}', '{identificacion}', '{nombres}', '{fechaInicio}', '{fechaFin}', '{dias}', '{observaciones}', '{concepto}', '{tipoIncap}', '{numeroIncapacidad}', '{fechaRadicacion}', '{nombreConcepto}', '{estadoRH}', 'Plantilla del {fechaInicioRango:dd/MM/yyyy} al {fechaFinRango:dd/MM/yyyy}')")
                        fallidos += 1
                        listaFallidos.Add(secuencial)
                    End If
                End While
            End Using

            Task.Run(Function() EnviarCorreoOAuth2(totalLeidos, exitosos, fallidos, listaFallidos))
            MostrarResultados(totalLeidos, exitosos, fallidos, listaFallidos)
        Catch ex As Exception
            reportarError("Error al cargar archivo: " & ex.Message)
        End Try
    End Sub
    Private Function ObtenerEstadoInicial(estadoIncapacidad As String, prorroga As String, dias As String, concepto As String) As String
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
                ElseIf concepto = 540 Then
                    Return "PAGADA"
                Else
                    Return "CXC"
                End If
        End Select
    End Function
    Private Sub RegistrarHistorial(pagoRow As DataRow, noRad As String, secuencial As String, nit As String, entidad As String,
                               valor As String, identificacion As String, nombres As String, fechaInicio As String,
                               fechaFin As String, observaciones As String, ano As String, numIncap As String,
                               nombreConcepto As String, descripcionContingencia As String, estadoCargueInicial As String,
                               fechaInicioRango As Date, fechaFinRango As Date, fechaActual As String,
                               NUMCOMPAG As String, FECCOB As String, noRadProcesados As HashSet(Of String))

        Dim diasIncapacidad = pagoRow("NUMDIAREC").ToString()
        Dim valorAprobado = pagoRow("VALAPR").ToString()
        Dim valorHUSI As String = "0"

        ' Validar si ya se registró el valor para este noRad
        Dim claveUnica = $"{noRad}|{secuencial}|{numIncap}"

        If noRadProcesados.Contains(claveUnica) Then
            valorHUSI = "0"
        Else
            noRadProcesados.Add(claveUnica)
        End If


        Dim ValorDiferenciaP = CDbl(valorHUSI) - CDbl(valorAprobado)

        cls.Ejecutar($"
    INSERT INTO {database}..HISTORIAL_HUSI 
    (NO_RADICACION, SECUENCIAL_KACTUS, NIT, EPS, VALOR_HUSI, NO_IDENTIFICACION, APELLIDOS_NOMBRES, 
     FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_RECONOCIDOS, OBSERVACIONES, ANO_RECEPCION, 
     NO_INCAPACIDAD, TIPO_INCAPACIDAD, CONTINGENCIA, ESTADO_CARGUE_INICIAL, DIAS_INCAPACIDAD, VALOR_APROBADO,
     PERIODO_PLANTILLA, DIF_VALOR_EPS_HUSI, ESTADO_FINAL_PROCESO, RC_HUSI, FECHA_PAGO_CONTABILIZACIÓN) 
    VALUES 
    ('{noRad}', '{secuencial}', '{nit}', '{entidad}', '{valorHUSI}', '{identificacion}', '{nombres}', 
     '{fechaInicio}', '{fechaFin}', '{diasIncapacidad}', '{observaciones}', '{ano}', '{numIncap}', 
     '{nombreConcepto}', '{descripcionContingencia}', '{estadoCargueInicial}', '{diasIncapacidad}', '{valorAprobado}',
     'Plantilla del {fechaInicioRango:dd/MM/yyyy} al {fechaFinRango:dd/MM/yyyy}', '{ValorDiferenciaP}', '{estadoCargueInicial}', '{NUMCOMPAG}', '{FECCOB}')")

        cls.Ejecutar($"
    INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
    VALUES 
    ('(Doble pago) Secuencial: {secuencial} para la empresa con NIT {nit}', '{fechaActual}', 
     'INFO', '{Session("usuario")}', 'Carga Contabilidad HUSI', '{secuencial}')")
    End Sub

    Private Sub RegistrarHistorialFinal(noRad As String, secuencial As String, nit As String, entidad As String, valor As String,
                                    identificacion As String, nombres As String, fechaInicio As String, fechaFin As String,
                                    dias As String, observaciones As String, ano As String, numIncap As String,
                                    nombreConcepto As String, descripcionContingencia As String, estadoCargueInicial As String,
                                    diasReconocidos As String, valorPagado As String, fechaInicioRango As Date,
                                    fechaFinRango As Date, fechaActual As String, NUMCOMPAG As String, FECCOB As String)
        Dim ValorDiferencia = CDbl(valor) - CDbl(valorPagado)
        cls.Ejecutar($"
        INSERT INTO {database}..HISTORIAL_HUSI 
        (NO_RADICACION, SECUENCIAL_KACTUS, NIT, EPS, VALOR_HUSI, NO_IDENTIFICACION, APELLIDOS_NOMBRES, 
         FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_RECONOCIDOS, OBSERVACIONES, ANO_RECEPCION, 
         NO_INCAPACIDAD, TIPO_INCAPACIDAD, CONTINGENCIA, ESTADO_CARGUE_INICIAL, DIAS_INCAPACIDAD, VALOR_APROBADO,
         PERIODO_PLANTILLA, DIF_VALOR_EPS_HUSI, ESTADO_FINAL_PROCESO,RC_HUSI,FECHA_PAGO_CONTABILIZACIÓN) 
        VALUES 
        ('{noRad}', '{secuencial}', '{nit}', '{entidad}', '{valor}', '{identificacion}', '{nombres}', 
         '{fechaInicio}', '{fechaFin}', '{dias}', '{observaciones}', '{ano}', '{numIncap}', 
         '{nombreConcepto}', '{descripcionContingencia}', '{estadoCargueInicial}', '{diasReconocidos}', 
         '{valorPagado}', 'Plantilla del {fechaInicioRango:dd/MM/yyyy} al {fechaFinRango:dd/MM/yyyy}', 
         '{ValorDiferencia}', '{estadoCargueInicial}','{NUMCOMPAG}','{FECCOB}')")
        cls.Ejecutar($"
        INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
        VALUES 
        ('(HUSI) Secuencial: {secuencial} para la empresa con NIT {nit}', '{fechaActual}', 
         'INFO', '{Session("usuario")}', 'Carga Contabilidad HUSI', '{secuencial}')")
    End Sub
    Private Sub MostrarResultados(totalLeidos As Integer, exitosos As Integer, fallidos As Integer, listaFallidos As List(Of String))
        ocultarProcesamientoOk()
        reportarExito($"Archivo: {FileUploader.PostedFile.FileName}<br>Cargado exitosamente.")
        txtTotalLeidas.Text = totalLeidos.ToString()
        txtNumCargaExitosa.Text = exitosos.ToString()
        txtNumCargaError.Text = fallidos.ToString()
        txtNumRadCargaError.Text = String.Join(Environment.NewLine, listaFallidos)
        btnDescargarExcel.Visible = True
        For Each ctrl As Control In New Control() {
        lblTotalLeidas, lblNumCargaExitosa, lblNumCargaError, lblNumRadCargaError,
        txtTotalLeidas, txtNumCargaExitosa, txtNumCargaError, txtNumRadCargaError}
            ctrl.Visible = True
        Next
        lblExito.Text = $"Registros leídos: {totalLeidos}, exitosos: {exitosos}, No encontrados: {fallidos}"
        If fallidos > 0 Then
            lblError.Text = String.Join("<br>", listaFallidos)
        Else
            lblError.Text = ""
        End If
    End Sub
    Private Function determinarEstadoRH(nit As String, identificacion As String, fechaInicio As String, fechaFin As String, secuencial As String, fechaRango As Date, fechaRangoFin As Date, valincEsperado As Decimal) As String
        Dim f1 = fechaRango.ToString("yyyy-MM-dd")
        Dim f2 = fechaRangoFin.ToString("yyyy-MM-dd")
        Dim sql = $"SELECT FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, TXTMEDTELCTO, VALINC
                FROM {database}..RADICACIONES 
                WHERE NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{identificacion}' 
                AND FECHA_RECEPCION BETWEEN '{f1}' AND '{f2}'"
        Dim ds = cls.CrearDS(sql)
        If ds.Tables(0).Rows.Count = 0 Then
            Return "No se encontró"
        End If
        Dim coincideFechas As Boolean = False
        Dim coincideSecuencial As Boolean = False
        Dim coincideValor As Boolean = False
        Dim secuencialDiferente As Boolean = False
        Dim valorDiferente As Boolean = False
        Dim secuencialSinFechas As Boolean = False

        For Each row As DataRow In ds.Tables(0).Rows
            Dim fi = row("FECHA_INICIO_INCAPACIDAD").ToString()
            Dim ff = row("FECHA_FIN_INCAPACIDAD").ToString()
            Dim sec = row("TXTMEDTELCTO").ToString()
            Dim valincBD As Decimal = 0

            If Not IsDBNull(row("VALINC")) Then
                Decimal.TryParse(row("VALINC").ToString(), valincBD)
            End If

            Dim fechasIguales = (fi = fechaInicio AndAlso ff = fechaFin)
            Dim secIgual = (sec = secuencial)
            Dim valorIgual = (valincBD = valincEsperado)

            If fechasIguales Then
                coincideFechas = True
                If secIgual Then coincideSecuencial = True
                If valorIgual Then coincideValor = True

                If sec <> secuencial Then secuencialDiferente = True
                If valincBD <> valincEsperado Then valorDiferente = True
            End If

            If secIgual AndAlso Not fechasIguales Then
                secuencialSinFechas = True
            End If
        Next

        If coincideFechas AndAlso coincideSecuencial AndAlso coincideValor Then
            Return "Coinciden fechas, secuencial y valor"
        End If

        If coincideFechas AndAlso coincideSecuencial AndAlso Not coincideValor Then
            Return "Fechas y secuencial coinciden pero valor diferente"
        End If

        If coincideFechas AndAlso Not coincideSecuencial AndAlso coincideValor Then
            Return "Fechas y valor coinciden pero secuencial diferente"
        End If

        If coincideFechas AndAlso Not coincideSecuencial AndAlso Not coincideValor Then
            Return "Coinciden fechas pero secuencial y valor son diferentes"
        End If

        If secuencialSinFechas Then
            Return "Con secuencial pero fechas sin coincidir"
        End If

        If coincideSecuencial Then
            Return "Con secuencial"
        End If

        If coincideFechas Then
            Return "Fechas coinciden pero valor diferente"
        End If

        Return "No se encontró"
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
    Private Async Function EnviarCorreoOAuth2(totalLeidos As Integer,
                                          exitosos As Integer,
                                          fallidos As Integer,
                                          listaFallidos As List(Of String)) As Task
        Try
            Dim graphClient = Await GetGraphClient()


            Dim correoDestino As String = If(Session("Email"), "").ToString()
            If String.IsNullOrWhiteSpace(correoDestino) Then Exit Function


            Dim remitente As String = ObtenerCorreoConfigurado()


            Dim textoFallidos As String = ""
            If listaFallidos IsNot Nothing AndAlso listaFallidos.Count > 0 Then
                textoFallidos = "<ul>" &
                            String.Join("", listaFallidos.Select(Function(f) $"<li>{f}</li>")) &
                            "</ul>"
            Else
                textoFallidos = "<p>No hubo registros con error.</p>"
            End If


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
        }}
        .footer {{ font-size: 12px; color: #999; text-align: center; margin-top: 30px; }}
    </style>
</head>
<body>
    <div class='container'>
        <h2>Resultado de la carga de Registros</h2>
        <p>Se realizó la carga de datos con los siguientes resultados:</p>
        <table>
            <tr><th>Total leídos</th><td>{totalLeidos}</td></tr>
            <tr><th>Registros exitosos</th><td>{exitosos}</td></tr>
            <tr><th>Fallidos</th><td>{fallidos}</td></tr>
            <tr><th>Listado de registros no encontrados</th><td>{textoFallidos}</td></tr>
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


            Dim sendMailBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
            .Message = mensaje,
            .SaveToSentItems = True
        }

            Await graphClient.Users(remitente).SendMail.PostAsync(sendMailBody)

        Catch ex As Exception
            reportarError("Error enviando correo: " & ex.Message)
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
End Class
