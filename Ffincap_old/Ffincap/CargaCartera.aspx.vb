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

            Dim fechaHoraColombia As DateTime = TimeZoneInfo.ConvertTime(DateTime.Now,
            TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time"))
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
                        RegistrarLog(fechaActual, $"Línea incompleta: {line}", "ERROR", dataParts(0).Trim())
                        Continue While
                    End If
                    Dim ReciboCaja As String = dataParts(0).Trim()
                    Dim nit As String = dataParts(1).Trim()
                    Dim FechaPago As String = dataParts(2).Trim()
                    Dim nombreEntidad As String = dataParts(3).Trim()
                    Dim ValorReportado As String = dataParts(4).Trim()
                    Dim fechaAcumula As DateTime
                    If Not DateTime.TryParse(FechaPago, fechaAcumula) Then
                        numEmpleadosNoCargas += 1
                        listaNoCargados.Add(ReciboCaja)
                        RegistrarLog(fechaActual, $"Fecha inválida para recibo {ReciboCaja}. Valor: {FechaPago}",
                        "ERROR", ReciboCaja)
                        Continue While
                    End If

                    Dim validacion = ValidarNitYRecibo(nit, ReciboCaja)
                    If Not validacion.nitExiste Then
                        numEmpleadosNoCargas += 1
                        listaNoCargados.Add(ReciboCaja)
                        RegistrarLog(fechaActual, $"NIT {nit} no existe en EMPRESAS", "ERROR", ReciboCaja)
                        Continue While
                    End If

                    If validacion.reciboExiste Then
                        numEmpleadosNoCargas += 1
                        listaNoCargados.Add(ReciboCaja)
                        RegistrarLog(fechaActual, $"Recibo {ReciboCaja} ya existe en CARTERA", "WARNING", ReciboCaja)
                        Continue While
                    End If

                    ProcesarPagosRecibo(ReciboCaja, nit, fechaAcumula, nombreEntidad, dtCoincidencias)
                    Dim valorHUSI As Decimal = CalcularValorHUSI(ReciboCaja)
                    Dim valorReportadoDecimal As Decimal = ParsearValorMonetario(ValorReportado)
                    Dim diferencia As Decimal = Math.Abs(valorHUSI - valorReportadoDecimal)
                    Dim mayor As String = DeterminarMayor(valorHUSI, valorReportadoDecimal)
                    dtResumen.Rows.Add(ReciboCaja, valorHUSI.ToString("C0"),
                    valorReportadoDecimal.ToString("C0"), diferencia.ToString("C0"), mayor)
                    resumenDiferencias.Append($"<tr><td>{ReciboCaja}</td><td>{valorHUSI:C0}</td>" &
                    $"<td>{valorReportadoDecimal:C0}</td><td>{diferencia:C0}</td><td>{mayor}</td></tr>")

                    ' Insertar en cartera
                    InsertarCartera(ReciboCaja, nit, fechaAcumula, nombreEntidad, ValorReportado)
                    empleadosCargaExitosas += 1
                End While
            End Using

            ' Generar archivos Excel
            Dim rutaResumenExcel As String = GenerarExcel(dtResumen, "ResumenCartera.xlsx", "Resumen")
            Dim rutaCoincidenciasExcel As String = GenerarExcel(dtCoincidencias, "DetalleCoincidencias.xlsx", "Coincidencias")

            ' ? CORRECCIÓN: Enviar correo de forma SÍNCRONA y con await
            Try
                RegistrarLog(fechaActual, "?? Iniciando envío de correo...", "INFO", "SISTEMA")

                ' Ejecutar la tarea asíncrona de forma síncrona
                EnviarCorreoOAuth2(totalIncapLeidas, empleadosCargaExitosas,
                numEmpleadosNoCargas, String.Join(",", listaNoCargados),
                resumenDiferencias.ToString(), rutaResumenExcel, rutaCoincidenciasExcel).Wait()

                RegistrarLog(fechaActual, "? Correo enviado exitosamente", "SUCCESS", "SISTEMA")
            Catch mailEx As Exception
                RegistrarLog(fechaActual, $"? ERROR AL ENVIAR CORREO: {mailEx.Message} | InnerException: {If(mailEx.InnerException IsNot Nothing, mailEx.InnerException.Message, "N/A")}", "ERROR", "SISTEMA")
                ' No detener el proceso si falla el correo
            End Try

            ' Limpieza
            Try
                File.Delete(csvFilePath)
            Catch deleteEx As Exception
                RegistrarLog(fechaActual, $"Error eliminando archivo temporal: {deleteEx.Message}", "WARNING", "SISTEMA")
            End Try

            ' Actualizar UI
            ActualizarInterfaz(totalIncapLeidas, empleadosCargaExitosas, numEmpleadosNoCargas)
            ocultarProcesamientoOk()
            reportarExito($"Archivo: {FileUploader.FileName} fue cargado exitosamente.")

        Catch ex As Exception
            reportarError($"Error durante la carga: {ex.Message}")
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
            $"Error crítico: {ex.Message} - {ex.StackTrace}", "CRITICAL", "SISTEMA")
        End Try
    End Sub

    ' ============= MÉTODOS DE LOGGING =============

    Private Sub RegistrarLog(fechaActual As String, mensaje As String, nivel As String, identificador As String)
        Try
            Dim mensajeEscapado As String = mensaje.Replace("'", "''")
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SISTEMA")

            cls.Ejecutar($"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
                VALUES ('{mensajeEscapado}', '{fechaActual}', '{nivel}', '{usuario}', 'Carga cartera', '{identificador}')")
        Catch ex As Exception
            ' Log fallback - no detener el proceso
            System.Diagnostics.Debug.WriteLine($"Error en log: {ex.Message}")
        End Try
    End Sub

    ' ============= MÉTODOS DE VALIDACIÓN =============

    Private Function ValidarNitYRecibo(nit As String, reciboCaja As String) As (nitExiste As Boolean, reciboExiste As Boolean)
        Try
            Dim sql As String = $"SELECT 
                (SELECT COUNT(*) FROM {database}..EMPRESAS WHERE NIT='{nit}') AS NIT_EXISTE,
                (SELECT COUNT(*) FROM {database}..CARTERA WHERE RECIBO_CAJA='{reciboCaja}' AND NIT='{nit}') AS RECIBO_EXISTE"

            Dim ds = cls.CrearDS(sql)
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                Return (Convert.ToInt32(ds.Tables(0).Rows(0)("NIT_EXISTE")) > 0,
                    Convert.ToInt32(ds.Tables(0).Rows(0)("RECIBO_EXISTE")) > 0)
            End If
            Return (False, False)
        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error validando NIT/Recibo: {ex.Message}", "ERROR", reciboCaja)
            Return (False, False)
        End Try
    End Function

    ' ============= MÉTODOS DE PROCESAMIENTO =============

    Private Sub ProcesarPagosRecibo(reciboCaja As String, nit As String, fechaPago As DateTime,
        nombreEntidad As String, dtCoincidencias As DataTable)
        Try
            ' Obtener todos los pagos del recibo
            Dim sqlPagos As String = $"SELECT HP.*, R.* 
                FROM {database}..HISPAGOS HP
                INNER JOIN {database}..RADICACIONES R ON HP.NUMRAD = R.NUMRAD
                WHERE HP.NUMCOMPAG = '{reciboCaja}'"

            Dim dsPagos = cls.CrearDS(sqlPagos)

            If dsPagos IsNot Nothing AndAlso dsPagos.Tables.Count > 0 Then
                For Each fila As DataRow In dsPagos.Tables(0).Rows
                    ProcesarRadicacion(fila, reciboCaja, nit, fechaPago, dtCoincidencias)
                Next
            Else
                RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    $"No se encontraron pagos para el recibo {reciboCaja}", "WARNING", reciboCaja)
            End If
        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error procesando pagos del recibo {reciboCaja}: {ex.Message}", "ERROR", reciboCaja)
        End Try
    End Sub

    Private Sub ProcesarRadicacion(fila As DataRow, reciboCaja As String, nit As String,
        fechaPago As DateTime, dtCoincidencias As DataTable)
        Try
            ' Validar que la fila tenga datos
            If fila Is Nothing Then
                RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    "Fila nula en ProcesarRadicacion", "ERROR", reciboCaja)
                Return
            End If

            ' Extracción segura de datos
            Dim numrad As String = If(fila("NUMRAD") IsNot Nothing, fila("NUMRAD").ToString(), "")
            Dim cedula As String = If(fila("NUMERO_IDENTIFICACION") IsNot Nothing, fila("NUMERO_IDENTIFICACION").ToString(), "")

            If String.IsNullOrWhiteSpace(numrad) OrElse String.IsNullOrWhiteSpace(cedula) Then
                RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    $"Datos incompletos en radicación - Recibo: {reciboCaja}", "ERROR", reciboCaja)
                Return
            End If

            Dim NUMDIAREC As String = If(fila("NUMDIAREC") IsNot Nothing, fila("NUMDIAREC").ToString(), "0")
            Dim VALOR_APROBADO As Decimal = ParsearValorMonetario(If(fila("VALAPR") IsNot Nothing, fila("VALAPR").ToString(), "0"))
            Dim FECCOB As String = FormatearFecha(fila("FECCOB"), fechaPago)

            ' Obtener información del empleado
            Dim empleadoInfo = ObtenerInfoEmpleado(cedula)

            If empleadoInfo Is Nothing Then
                RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    $"Empleado con cédula {cedula} no encontrado para radicación {numrad} - Recibo: {reciboCaja}",
                    "WARNING", reciboCaja)
                Return
            End If

            ' Datos de la radicación
            Dim fechaInicio As String = CDate(fila("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd")
            Dim fechaFin As String = CDate(fila("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd")
            Dim noRad As String = If(fila("NO_RADICACION") IsNot Nothing, fila("NO_RADICACION").ToString(), "")
            Dim valinc As Decimal = ParsearValorMonetario(If(fila("VALINC") IsNot Nothing, fila("VALINC").ToString(), "0"))
            Dim dias As String = If(fila("DIAS_INCAPACIDAD") IsNot Nothing, fila("DIAS_INCAPACIDAD").ToString(), "0")
            Dim secuencial As String = If(fila("TXTMEDTELCTO") IsNot Nothing, fila("TXTMEDTELCTO").ToString(), "")

            ' ? DECISIÓN: Actualizar o Insertar
            If ExisteEnHistorial(cedula, fechaInicio, fechaFin, noRad) Then
                ActualizarHistorial(numrad, reciboCaja, cedula, fechaInicio, fechaFin, noRad,
                    secuencial, fechaPago, valinc, dtCoincidencias)

                RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    $"? ACTUALIZADO - Recibo: {reciboCaja}, Radicación: {noRad}, Cédula: {cedula}",
                    "INFO", reciboCaja)
            Else
                InsertarNuevoHistorial(fila, reciboCaja, nit, cedula, empleadoInfo,
                    VALOR_APROBADO, NUMDIAREC, FECCOB, valinc)

                RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    $"? INSERTADO - Recibo: {reciboCaja}, Radicación: {noRad}, Cédula: {cedula}, Valor: {valinc:C0}",
                    "SUCCESS", reciboCaja)
            End If

        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error en ProcesarRadicacion - Recibo: {reciboCaja}, Error: {ex.Message}",
                "ERROR", reciboCaja)
        End Try
    End Sub

    ' ============= MÉTODOS DE CONSULTA =============

    Private Function ObtenerInfoEmpleado(cedula As String) As DataRow
        Try
            Dim sql As String = $"SELECT E.*, EP.NOMBRE_EPS 
                FROM {database}..EMPLEADO E
                LEFT JOIN {database}..EPSS EP ON E.CODEPS = EP.EPS
                WHERE E.NUMERO_IDENTIFICACION = '{cedula}'"

            Dim ds = cls.CrearDS(sql)
            Return If(ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0,
                ds.Tables(0).Rows(0), Nothing)
        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error obteniendo info empleado {cedula}: {ex.Message}", "ERROR", cedula)
            Return Nothing
        End Try
    End Function

    Private Function ExisteEnHistorial(cedula As String, fechaInicio As String,
        fechaFin As String, noRad As String) As Boolean
        Try
            Dim sql As String = $"SELECT COUNT(*) FROM {database}..HISTORIAL_HUSI 
                WHERE NO_IDENTIFICACION = '{cedula}' 
                AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' 
                AND FECHA_FIN_INCAPACIDAD = '{fechaFin}' 
                AND NO_RADICACION = '{noRad}'"

            Dim resultado = cls.EjecutarScalar(sql)

            If resultado Is Nothing OrElse IsDBNull(resultado) Then
                Return False
            End If

            Return Convert.ToInt32(resultado) > 0

        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error verificando existencia: {ex.Message} - Cédula: {cedula}, Radicación: {noRad}",
                "ERROR", cedula)
            Return False
        End Try
    End Function

    Private Sub ActualizarHistorial(numrad As String, reciboCaja As String, cedula As String,
    fechaInicio As String, fechaFin As String, noRad As String, secuencial As String,
    fechaPago As DateTime, valinc As Decimal, dtCoincidencias As DataTable)
        Try
            ' Calcular totales
            Dim valapr As Decimal = ObtenerSumaPagos(numrad)
            Dim numdiarecT As Decimal = ObtenerSumaDias(numrad)

            ' Determinar estado
            Dim variacionCincoPorcT As Decimal = valinc * 0.05D
            Dim nuevoEstado As String = If(valapr >= (valinc - variacionCincoPorcT), "7", "11")
            Dim descripcionEstado As String = If(nuevoEstado = "7", "PAGADA", "CXC PAGO PARCIAL")
            Dim diferenciaEpsHusi As Decimal = valinc - valapr

            ' ? CORRECCIÓN: Formato decimal con InvariantCulture para SQL Server
            Dim valaprStr As String = valapr.ToString(System.Globalization.CultureInfo.InvariantCulture)
            Dim numdiarecTStr As String = numdiarecT.ToString(System.Globalization.CultureInfo.InvariantCulture)
            Dim diferenciaEpsHusiStr As String = diferenciaEpsHusi.ToString(System.Globalization.CultureInfo.InvariantCulture)

            Dim sqlBatch As String = $"
            UPDATE {database}..HISTORIAL_HUSI 
            SET RC_HUSI = '{reciboCaja}', 
                FECHA_PAGO_CONTABILIZACIÓN = '{fechaPago:yyyy-MM-dd}',
                VALOR_APROBADO = {valaprStr}, 
                ESTADO_FINAL_PROCESO = '{descripcionEstado}',
                DIAS_RECONOCIDOS = {numdiarecTStr},
                DIF_VALOR_EPS_HUSI = {diferenciaEpsHusiStr},
                ESTADO_FINAL_PROCESO = '{descripcionEstado}'
            WHERE NO_IDENTIFICACION = '{cedula}' 
                AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' 
                AND FECHA_FIN_INCAPACIDAD = '{fechaFin}' 
                AND NO_RADICACION = '{noRad}';          
            UPDATE {database}..HISPAGOS 
            SET FECPAG = '{fechaPago:yyyy-MM-dd}' 
            WHERE NUMRAD = '{numrad}';
            
            UPDATE {database}..RADICACIONES 
            SET TXTMEDTELCTO = '{secuencial}' 
            WHERE NUMRAD = '{numrad}';"

            ' Ejecutar y obtener filas afectadas
            Dim resultado As Integer = cls.Ejecutar(sqlBatch)

            ' ? LOG MEJORADO: Verificar si actualizó
            If resultado = 0 Then
                RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"?? UPDATE HISTORIAL no afectó filas - Recibo: {reciboCaja}, Radicación: {noRad}, Cédula: {cedula}, " &
                $"Fechas: {fechaInicio} a {fechaFin}",
                "WARNING", reciboCaja)
            Else
                RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"? HISTORIAL ACTUALIZADO - RC_HUSI: {reciboCaja}, Radicación: {noRad}, Valor: {valapr:C0}, Estado: {descripcionEstado}",
                "INFO", reciboCaja)
            End If

            ' Agregar coincidencias
            AgregarCoincidencias(numrad, dtCoincidencias)

        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
            $"? ERROR actualizando historial - Radicación: {numrad}, Error: {ex.Message}, StackTrace: {ex.StackTrace}",
            "ERROR", reciboCaja)
            Throw
        End Try
    End Sub

    ' ============= MÉTODO ALTERNATIVO (Por si acaso) =============
    ' Si aún no funciona, usa este método de respaldo que actualiza por partes

    Private Sub ActualizarHistorialAlternativo(numrad As String, reciboCaja As String, cedula As String,
    fechaInicio As String, fechaFin As String, noRad As String, secuencial As String,
    fechaPago As DateTime, valinc As Decimal, dtCoincidencias As DataTable)
        Try
            ' Calcular totales
            Dim valapr As Decimal = ObtenerSumaPagos(numrad)
            Dim numdiarecT As Decimal = ObtenerSumaDias(numrad)

            ' Determinar estado
            Dim variacionCincoPorcT As Decimal = valinc * 0.05D
            Dim nuevoEstado As String = If(valapr >= (valinc - variacionCincoPorcT), "7", "11")
            Dim descripcionEstado As String = If(nuevoEstado = "7", "PAGADA", "CXC PAGO PARCIAL")
            Dim diferenciaEpsHusi As Decimal = valinc - valapr

            ' ? MÉTODO ALTERNATIVO: Actualizar en queries separadas para mejor control

            ' Convertir decimales a formato SQL (punto como separador)
            Dim valaprStr As String = valapr.ToString(System.Globalization.CultureInfo.InvariantCulture)
            Dim numdiarecTStr As String = numdiarecT.ToString(System.Globalization.CultureInfo.InvariantCulture)
            Dim diferenciaEpsHusiStr As String = diferenciaEpsHusi.ToString(System.Globalization.CultureInfo.InvariantCulture)

            ' 1. Actualizar HISTORIAL_HUSI
            Dim sqlHistorial As String = $"
            UPDATE {database}..HISTORIAL_HUSI 
            SET RC_HUSI = '{reciboCaja}', 
                FECHA_PAGO_CONTABILIZACIÓN = '{fechaPago:yyyy-MM-dd}',
                VALOR_APROBADO = {valaprStr}, 
                ESTADO_FINAL_PROCESO = '{descripcionEstado}',
                DIAS_RECONOCIDOS = {numdiarecTStr},
                DIF_VALOR_EPS_HUSI = {diferenciaEpsHusiStr},
                ESTADO_FINAL_PROCESO = '{descripcionEstado}'
            WHERE NO_IDENTIFICACION = '{cedula}' 
                AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' 
                AND FECHA_FIN_INCAPACIDAD = '{fechaFin}' 
                AND NO_RADICACION = '{noRad}'"

            Dim filasHistorial As Integer = cls.Ejecutar(sqlHistorial)

            If filasHistorial = 0 Then
                Dim sqlVerificar As String = $"
                SELECT NO_RADICACION, NO_IDENTIFICACION, SECUENCIAL_KACTUS, RC_HUSI
                FROM {database}..HISTORIAL_HUSI
                WHERE NO_IDENTIFICACION = '{cedula}' 
                    AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio}' 
                    AND FECHA_FIN_INCAPACIDAD = '{fechaFin}'"
                Dim dsVerif = cls.CrearDS(sqlVerificar)
                If dsVerif IsNot Nothing AndAlso dsVerif.Tables(0).Rows.Count > 0 Then
                    Dim existeRad As String = dsVerif.Tables(0).Rows(0)("NO_RADICACION").ToString()
                    Dim secKactus As String = dsVerif.Tables(0).Rows(0)("SECUENCIAL_KACTUS").ToString()
                    Dim rcActual As String = If(IsDBNull(dsVerif.Tables(0).Rows(0)("RC_HUSI")),
                    "NULL", dsVerif.Tables(0).Rows(0)("RC_HUSI").ToString())

                    RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    $"?? REGISTRO EXISTE pero NO ACTUALIZÓ - Radicación Buscada: {noRad}, " &
                    $"Radicación Encontrada: {existeRad}, SECUENCIAL_KACTUS: {secKactus}, RC_HUSI actual: {rcActual}",
                    "WARNING", reciboCaja)
                Else
                    RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                    $"? REGISTRO NO EXISTE - Cédula: {cedula}, Radicación: {noRad}, " &
                    $"Fechas: {fechaInicio} a {fechaFin}",
                    "ERROR", reciboCaja)
                End If
            Else
                RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"? HISTORIAL ACTUALIZADO ({filasHistorial} fila) - RC_HUSI: {reciboCaja}, Radicación: {noRad}",
                "SUCCESS", reciboCaja)
            End If
            Dim sqlHispagos As String = $"
            UPDATE {database}..HISPAGOS 
            SET FECPAG = '{fechaPago:yyyy-MM-dd}' 
            WHERE NUMRAD = '{numrad}'"
            cls.Ejecutar(sqlHispagos)
            If Not String.IsNullOrWhiteSpace(secuencial) Then
                Dim sqlRadicaciones As String = $"
                UPDATE {database}..RADICACIONES 
                SET TXTMEDTELCTO = '{secuencial}' 
                WHERE NUMRAD = '{numrad}'"
                cls.Ejecutar(sqlRadicaciones)
            End If
            AgregarCoincidencias(numrad, dtCoincidencias)

        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
            $"? ERROR en ActualizarHistorialAlternativo - Radicación: {numrad}, Error: {ex.Message}",
            "ERROR", reciboCaja)
            Throw
        End Try
    End Sub

    Private Sub InsertarNuevoHistorial(fila As DataRow, reciboCaja As String, nit As String,
        cedula As String, empleadoInfo As DataRow, valorAprobado As Decimal,
        NUMDIAREC As String, FECCOB As String, valinc As Decimal)
        Try
            ' Validación de empleadoInfo
            If empleadoInfo Is Nothing Then
                Throw New Exception($"Información del empleado {cedula} no disponible")
            End If

            ' Extracción segura de datos del empleado
            Dim nombres As String = If(empleadoInfo("APELLIDOS_NOMBRES") IsNot Nothing AndAlso Not IsDBNull(empleadoInfo("APELLIDOS_NOMBRES")),
                empleadoInfo("APELLIDOS_NOMBRES").ToString(), "DESCONOCIDO")

            Dim entidad As String = If(empleadoInfo("NOMBRE_EPS") IsNot Nothing AndAlso Not IsDBNull(empleadoInfo("NOMBRE_EPS")),
                empleadoInfo("NOMBRE_EPS").ToString(), "SIN EPS")

            ' Datos de la radicación
            Dim noRad As String = If(fila("NO_RADICACION") IsNot Nothing, fila("NO_RADICACION").ToString(), "")
            Dim fechaInicio As String = CDate(fila("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd")
            Dim fechaFin As String = CDate(fila("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd")
            Dim dias As String = If(fila("DIAS_INCAPACIDAD") IsNot Nothing, fila("DIAS_INCAPACIDAD").ToString(), "0")

            Dim observaciones As String = If(fila("OBSERV") IsNot Nothing AndAlso Not IsDBNull(fila("OBSERV")),
                fila("OBSERV").ToString().Replace("'", "''"), "")

            Dim tipoContingencia As String = If(fila("TIPO_CONTINGENCIA") IsNot Nothing AndAlso Not IsDBNull(fila("TIPO_CONTINGENCIA")),
                fila("TIPO_CONTINGENCIA").ToString(), "")

            Dim ano As String = CDate(fila("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy")

            Dim prorroga As String = If(fila("PRORGA") IsNot Nothing AndAlso Not IsDBNull(fila("PRORGA")),
                fila("PRORGA").ToString(), "N")

            Dim estadoIncapacidad As String = If(fila("ESTADO_INCAPACIDAD") IsNot Nothing AndAlso Not IsDBNull(fila("ESTADO_INCAPACIDAD")),
                fila("ESTADO_INCAPACIDAD").ToString(), "")

            Dim descripcionContingencia As String = ObtenerDescripcionContingencia(tipoContingencia)
            Dim estadoCargueInicial As String = ObtenerEstadoInicial(estadoIncapacidad, prorroga, dias)
            Dim valorDiferencia As Decimal = valinc - valorAprobado

            ' ? SQL de inserción
            Dim sql As String = $"INSERT INTO {database}..HISTORIAL_HUSI_NOENCONTRADAS 
                (NO_RADICACION, SECUENCIAL_KACTUS, NIT, EPS, VALOR_HUSI, NO_IDENTIFICACION, 
                 APELLIDOS_NOMBRES, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_RECONOCIDOS, 
                 OBSERVACIONES, ANO_RECEPCION, TIPO_INCAPACIDAD, CONTINGENCIA, ESTADO_CARGUE_INICIAL, 
                 DIAS_INCAPACIDAD, VALOR_APROBADO, PERIODO_PLANTILLA, DIF_VALOR_EPS_HUSI, 
                 ESTADO_FINAL_PROCESO, RC_HUSI, FECHA_PAGO_CONTABILIZACIÓN, NO_INCAPACIDAD) 
                VALUES ('{noRad}', 'SRK', '{nit}', '{entidad}', {valinc}, '{cedula}', 
                 '{nombres.Replace("'", "''")}', '{fechaInicio}', '{fechaFin}', '{dias}', 
                 '{observaciones}', '{ano}', '', '{descripcionContingencia}', '{estadoCargueInicial}', 
                 '{NUMDIAREC}', {valorAprobado}, '2025', {valorDiferencia}, '{estadoCargueInicial}', 
                 '{reciboCaja}', '{FECCOB}', '')"

            cls.Ejecutar(sql)

        Catch ex As Exception
            ' Log detallado del error
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"? ERROR AL INSERTAR - Radicación: {If(fila("NO_RADICACION") IsNot Nothing, fila("NO_RADICACION").ToString(), "N/A")}, " &
                $"Cédula: {cedula}, Error: {ex.Message}",
                "ERROR", reciboCaja)

            ' Re-lanzar para que se capture en el nivel superior
            Throw
        End Try
    End Sub

    ' ============= MÉTODOS AUXILIARES =============

    Private Function FormatearFecha(fechaObj As Object, fechaFallback As DateTime) As String
        If IsDBNull(fechaObj) OrElse fechaObj Is Nothing Then
            Return fechaFallback.ToString("yyyy-MM-dd")
        End If

        Dim fechaTemp As DateTime
        If DateTime.TryParse(fechaObj.ToString(), fechaTemp) Then
            Return fechaTemp.ToString("yyyy-MM-dd")
        End If

        Return fechaFallback.ToString("yyyy-MM-dd")
    End Function

    Private Function ObtenerDescripcionContingencia(tipoContingencia As String) As String
        Try
            If String.IsNullOrEmpty(tipoContingencia) Then Return ""

            Dim sql As String = $"SELECT DESCRIPCION_TIPO_CONTINGENCIA 
                FROM {database}..TIPOS_CONTINGENCIAS 
                WHERE TIPO_CONTINGENCIA = '{tipoContingencia}'"

            Dim resultado = cls.EjecutarScalar(sql)
            Return If(resultado IsNot Nothing AndAlso Not IsDBNull(resultado), resultado.ToString(), "")
        Catch ex As Exception
            Return ""
        End Try
    End Function

    Private Function ObtenerSumaPagos(numrad As String) As Decimal
        Try
            Dim sql As String = $"SELECT COALESCE(SUM(TRY_CAST(VALAPR AS DECIMAL(18,2))), 0) 
                FROM {database}..HISPAGOS 
                WHERE NUMRAD = '{numrad}'"
            Dim resultado = cls.EjecutarScalar(sql)
            Return If(resultado IsNot Nothing AndAlso Not IsDBNull(resultado), Convert.ToDecimal(resultado), 0D)
        Catch ex As Exception
            Return 0D
        End Try
    End Function

    Private Function ObtenerSumaDias(numrad As String) As Decimal
        Try
            Dim sql As String = $"SELECT COALESCE(SUM(TRY_CAST(NUMDIAREC AS DECIMAL(18,2))), 0) 
                FROM {database}..HISPAGOS 
                WHERE NUMRAD = '{numrad}'"
            Dim resultado = cls.EjecutarScalar(sql)
            Return If(resultado IsNot Nothing AndAlso Not IsDBNull(resultado), Convert.ToDecimal(resultado), 0D)
        Catch ex As Exception
            Return 0D
        End Try
    End Function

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
                    LEFT JOIN {database}..HISTORIAL_HUSI H 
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
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error calculando valor HUSI - Recibo: {reciboCaja}, Error: {ex.Message}",
                "ERROR", reciboCaja)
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

    Private Sub InsertarCartera(reciboCaja As String, nit As String, fechaPago As DateTime,
        nombreEntidad As String, valorPagado As String)
        Try
            Dim sql As String = $"INSERT INTO {database}..CARTERA 
                (RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO) 
                VALUES ('{reciboCaja}', '{nit}', '{fechaPago:yyyy-MM-dd}', 
                        '{nombreEntidad.Replace("'", "''")}', '{valorPagado}')"
            cls.Ejecutar(sql)
        Catch ex As Exception
            RegistrarLog(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                $"Error insertando cartera - Recibo: {reciboCaja}, Error: {ex.Message}",
                "ERROR", reciboCaja)
            Throw
        End Try
    End Sub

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

    ' ============= MÉTODOS DE CORREO =============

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
            RegistrarLog(fechaLog, "?? Paso 1: Obteniendo GraphClient...", "INFO", "CORREO")
            Dim graphClient = Await GetGraphClient()

            RegistrarLog(fechaLog, "?? Paso 2: Obteniendo correo de destino...", "INFO", "CORREO")
            Dim correoDestino As String = ""

            ' ? VERIFICACIÓN MEJORADA del correo
            If Session("Email") IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(Session("Email").ToString()) Then
                correoDestino = Session("Email").ToString().Trim()
                RegistrarLog(fechaLog, $"? Correo encontrado en sesión: {correoDestino}", "INFO", "CORREO")
            Else
                ' ?? OPCIÓN ALTERNATIVA: Buscar en base de datos o usar correo por defecto
                RegistrarLog(fechaLog, "?? No hay correo en sesión. Verificando alternativas...", "WARNING", "CORREO")

                ' Intenta obtener correo del usuario logueado desde BD
                Dim sqlUsuario As String = $"SELECT TOP 1 Email FROM {database}..Usuarios WHERE Usuario = '{If(Session("usuario"), "ADMIN")}'"
                Dim dsUsuario = cls.CrearDS(sqlUsuario)

                If dsUsuario IsNot Nothing AndAlso dsUsuario.Tables.Count > 0 AndAlso dsUsuario.Tables(0).Rows.Count > 0 Then
                    correoDestino = dsUsuario.Tables(0).Rows(0)("Email").ToString()
                    RegistrarLog(fechaLog, $"? Correo obtenido de BD: {correoDestino}", "INFO", "CORREO")
                End If
            End If

            If String.IsNullOrWhiteSpace(correoDestino) Then
                RegistrarLog(fechaLog, "? ERROR: No se pudo determinar correo de destino", "ERROR", "CORREO")
                Return
            End If

            RegistrarLog(fechaLog, "?? Paso 3: Construyendo mensaje...", "INFO", "CORREO")

            Dim mensaje As New Microsoft.Graph.Models.Message With {
            .Subject = "Servicio de Alertas y Notificaciones F & F Consultores - Carga de Cartera",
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
                    .EmailAddress = New Microsoft.Graph.Models.EmailAddress With {.Address = correoDestino}
                }
            }
        }

            ' ?? Paso 4: Adjuntar archivos Excel
            RegistrarLog(fechaLog, "?? Paso 4: Adjuntando archivos Excel...", "INFO", "CORREO")
            mensaje.Attachments = New List(Of Microsoft.Graph.Models.Attachment)()

            If Not String.IsNullOrEmpty(rutaExcel) AndAlso File.Exists(rutaExcel) Then
                Try
                    Dim bytes = File.ReadAllBytes(rutaExcel)
                    mensaje.Attachments.Add(New Microsoft.Graph.Models.FileAttachment With {
                    .Name = Path.GetFileName(rutaExcel),
                    .ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    .ContentBytes = bytes
                })
                    RegistrarLog(fechaLog, $"? Adjunto 1: {Path.GetFileName(rutaExcel)} ({bytes.Length} bytes)", "INFO", "CORREO")
                Catch attachEx As Exception
                    RegistrarLog(fechaLog, $"?? Error adjuntando {rutaExcel}: {attachEx.Message}", "WARNING", "CORREO")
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
                    RegistrarLog(fechaLog, $"? Adjunto 2: {Path.GetFileName(rutaCoincidenciasExcel)} ({bytes.Length} bytes)", "INFO", "CORREO")
                Catch attachEx As Exception
                    RegistrarLog(fechaLog, $"?? Error adjuntando {rutaCoincidenciasExcel}: {attachEx.Message}", "WARNING", "CORREO")
                End Try
            End If

            ' ?? Paso 5: Enviar correo
            RegistrarLog(fechaLog, $"?? Paso 5: Enviando correo a {correoDestino}...", "INFO", "CORREO")

            Dim sendMailBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
            .Message = mensaje,
            .SaveToSentItems = True
        }

            Await graphClient.Users(correoDestino).SendMail.PostAsync(sendMailBody)

            RegistrarLog(fechaLog, $"? ¡CORREO ENVIADO EXITOSAMENTE! Destinatario: {correoDestino}", "SUCCESS", "CORREO")

        Catch graphEx As Microsoft.Graph.Models.ODataErrors.ODataError
            RegistrarLog(fechaLog, $"? ERROR GRAPH API: {graphEx.Message} | Error: {graphEx.Error?.Message} | Code: {graphEx.Error?.Code}", "ERROR", "CORREO")
        Catch ex As Exception
            ' Detectar tipo de error por el mensaje
            Dim tipoError As String = "GENERAL"
            If ex.Message.Contains("authentication") OrElse ex.Message.Contains("credentials") OrElse
           ex.Message.Contains("AADSTS") OrElse ex.GetType().Name.Contains("Authentication") Then
                tipoError = "AUTENTICACIÓN"
            ElseIf ex.Message.Contains("403") OrElse ex.Message.Contains("Forbidden") Then
                tipoError = "PERMISOS (403)"
            ElseIf ex.Message.Contains("404") OrElse ex.Message.Contains("Not Found") Then
                tipoError = "USUARIO NO ENCONTRADO (404)"
            End If

            RegistrarLog(fechaLog, $"? ERROR {tipoError}: {ex.Message} | Tipo: {ex.GetType().FullName}", "ERROR", "CORREO")
            RegistrarLog(fechaLog, $"?? StackTrace: {ex.StackTrace}", "ERROR", "CORREO")

            If ex.InnerException IsNot Nothing Then
                RegistrarLog(fechaLog, $"? InnerException: {ex.InnerException.Message} | Tipo: {ex.InnerException.GetType().FullName}", "ERROR", "CORREO")
            End If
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