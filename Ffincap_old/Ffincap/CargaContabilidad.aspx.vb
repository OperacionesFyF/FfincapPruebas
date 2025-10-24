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
            ' Deshabilitar botón para evitar doble clic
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

            Dim fechaHoraColombia As DateTime = TimeZoneInfo.ConvertTime(DateTime.Now, TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time"))
            Dim fechaActual As String = fechaHoraColombia.ToString("yyyy-MM-dd HH:mm:ss")

            Dim RegistrarLog = Sub(mensaje As String, nivel As String, proceso As String, identificador As String)
                                   Try
                                       Dim sqlLog As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR)
                           VALUES ('{mensaje.Replace("'", "''")}', '{fechaActual}', '{nivel}', '{Session("usuario")}', '{proceso}', '{identificador}')"
                                       cls.Ejecutar(sqlLog)
                                   Catch
                                   End Try
                               End Sub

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

                        Dim Secuencial As String = dataParts(0).Trim().Replace("'", "''")
                        Dim nit As String = dataParts(1).Trim().Replace("'", "''")
                        Dim numIdentificacion As String = dataParts(2).Trim().Replace("'", "''")
                        Dim apellidosNombres As String = dataParts(3).Trim().Replace("'", "''")
                        Dim concepto As String = dataParts(4).Trim().Replace("'", "''")
                        Dim nombreConcepto As String = dataParts(5).Trim().Replace("'", "''")
                        Dim cantidad As Decimal = 0
                        Dim valor As Decimal = 0
                        Dim fechaAcumula As DateTime
                        Dim observaciones As String = dataParts(9).Trim().Replace("'", "''")
                        Dim numeroIncapacidad As String = dataParts(10).Trim().Replace("'", "''")

                        ' Validar NIT
                        Dim sqlNit As String = $"SELECT COUNT(*) AS CANTIDAD FROM {database}..EMPRESAS WHERE NIT = '{nit}'"
                        ds = cls.CrearDS(sqlNit)
                        Dim nitExiste As Integer = Convert.ToInt32(ds.Tables(0).Rows(0)("CANTIDAD"))

                        If nitExiste = 0 Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";NIT inexistente: " & nit)
                            RegistrarLog($"Registro no cargado - NIT inexistente: {nit}", "WARN", "Carga Contabilidad", Secuencial)
                            Continue Do
                        End If

                        ' Validar Fecha
                        If Not DateTime.TryParseExact(dataParts(8).Trim(), {"dd/MM/yyyy", "yyyy-MM-dd"}, CultureInfo.InvariantCulture, DateTimeStyles.None, fechaAcumula) Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";Fecha inválida: " & dataParts(8).Trim())
                            RegistrarLog($"Fecha inválida para secuencial {Secuencial}. Valor: {dataParts(8).Trim()}", "ERROR", "Carga Contabilidad", Secuencial)
                            Continue Do
                        End If

                        ' Validar Cantidad
                        If Not Decimal.TryParse(dataParts(6).Trim().Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, cantidad) Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";Cantidad inválida: " & dataParts(6).Trim())
                            RegistrarLog($"Cantidad inválida para secuencial {Secuencial}. Valor: {dataParts(6).Trim()}", "ERROR", "Carga Contabilidad", Secuencial)
                            Continue Do
                        End If

                        ' Validar Valor
                        If Not Decimal.TryParse(dataParts(7).Trim().Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, valor) Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";Valor inválido: " & dataParts(7).Trim())
                            RegistrarLog($"Valor inválido para secuencial {Secuencial}. Valor: {dataParts(7).Trim()}", "ERROR", "Carga Contabilidad", Secuencial)
                            Continue Do
                        End If

                        ' ====== VALIDAR DUPLICADOS ANTES DE INSERTAR ======
                        Dim sqlExiste As String = $"SELECT COUNT(*) AS CANTIDAD 
                    FROM {database}..CONTABILIDAD 
                    WHERE SECUENCIAL_INCAPACIDAD = '{Secuencial}' 
                    AND NUMERO_IDENTIFICACION = '{numIdentificacion}'
                    AND CONCEPTO = '{concepto}'
                    AND ABS(VALOR - {valor.ToString(CultureInfo.InvariantCulture)}) < 0.01
                    AND FECHA_ACUMULA = '{fechaAcumula:yyyy-MM-dd}'"

                        Dim dsExiste As DataSet = cls.CrearDS(sqlExiste)
                        Dim registroExiste As Integer = Convert.ToInt32(dsExiste.Tables(0).Rows(0)("CANTIDAD"))

                        If registroExiste > 0 Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";Registro DUPLICADO - Ya existe en CONTABILIDAD")
                            RegistrarLog($"Registro DUPLICADO - Sec: {Secuencial}, Concepto: {concepto}, Valor: {valor}, Fecha: {fechaAcumula:yyyy-MM-dd}", "WARN", "Carga Contabilidad", Secuencial)
                            Continue Do
                        End If

                        ' ====== INSERTAR EN CONTABILIDAD ======
                        Dim sqlInsert As String = $"
                INSERT INTO {database}..CONTABILIDAD 
                (SECUENCIAL_INCAPACIDAD, NIT, NUMERO_IDENTIFICACION, APELLIDOS_NOMBRES, CONCEPTO, NOMBRE_CONCEPTO, 
                 CANTIDAD, VALOR, FECHA_ACUMULA, OBSERVACIONES, NUMERO_INCAPACIDAD, ORIGEN)
                VALUES 
                ('{Secuencial}', '{nit}', '{numIdentificacion}', '{apellidosNombres}', '{concepto}', '{nombreConcepto}',
                 {cantidad.ToString(CultureInfo.InvariantCulture)}, {valor.ToString(CultureInfo.InvariantCulture)}, 
                 '{fechaAcumula:yyyy-MM-dd}', '{observaciones}', '{numeroIncapacidad}', 'NUEVO')"
                        cls.Ejecutar(sqlInsert)
                        RegistrarLog($"Registro exitoso - Secuencial: {Secuencial}, NIT: {nit}, Concepto: {concepto}", "INFO", "Carga Contabilidad", Secuencial)

                        ' ====== ACTUALIZAR ESTADO_PROCESO_INICIAL, ANTICIPO Y FALTANTE ======
                        Try
                            Dim sqlActualizarEstados As String = $"
                        ;WITH HUSI_VALIDO AS (
                            SELECT 
                                TRY_CAST(SECUENCIAL_KACTUS AS INT) AS SECUENCIAL,
                                TRY_CAST(VALOR_APROBADO AS DECIMAL(18)) AS VALOR_APROBADO
                            FROM {database}..HISTORIAL_HUSI
                            WHERE TRY_CAST(SECUENCIAL_KACTUS AS INT) IS NOT NULL
                        ),
                        ORDENADO AS (
                            SELECT 
                                C.SECUENCIAL_INCAPACIDAD,
                                C.CONCEPTO,
                                CAST(C.VALOR AS DECIMAL(18)) AS VALOR,
                                H.VALOR_APROBADO,
                                ROW_NUMBER() OVER (PARTITION BY C.SECUENCIAL_INCAPACIDAD ORDER BY C.CONCEPTO) AS POSICION,
                                SUM(CAST(C.VALOR AS DECIMAL(18))) OVER (
                                    PARTITION BY C.SECUENCIAL_INCAPACIDAD 
                                    ORDER BY C.CONCEPTO 
                                    ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
                                ) AS ACUMULADO,
                                SUM(CAST(C.VALOR AS DECIMAL(18))) OVER (PARTITION BY C.SECUENCIAL_INCAPACIDAD) AS TOTAL_CONTABILIDAD
                            FROM {database}..CONTABILIDAD C
                            INNER JOIN HUSI_VALIDO H 
                                ON H.SECUENCIAL = C.SECUENCIAL_INCAPACIDAD
                            WHERE  C.SECUENCIAL_INCAPACIDAD = '{Secuencial}'
                        ),
                        CALCULADO AS (
                            SELECT 
                                O.SECUENCIAL_INCAPACIDAD,
                                O.CONCEPTO,
                                O.VALOR,
                                O.VALOR_APROBADO,
                                O.TOTAL_CONTABILIDAD,
                                O.ACUMULADO,
                                LAG(O.ACUMULADO, 1, 0) OVER (PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO) AS ACUMULADO_ANTERIOR,
                                CASE 
                                    WHEN O.VALOR_APROBADO IS NULL OR O.VALOR_APROBADO = 0 THEN 0
                                    WHEN O.VALOR_APROBADO <= LAG(O.ACUMULADO, 1, 0) OVER (PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO) THEN 0
                                    WHEN O.VALOR_APROBADO >= O.ACUMULADO THEN O.VALOR
                                    ELSE O.VALOR_APROBADO - LAG(O.ACUMULADO, 1, 0) OVER (PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO)
                                END AS VALOR_APLICADO
                            FROM ORDENADO O
                        )
                        UPDATE C
                        SET 
                            C.ESTADO_PROCESO_INICIAL = 
                                CASE 
                                    WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN 'CXC'
                                    WHEN X.VALOR_APLICADO >= (X.VALOR * 0.95) THEN 'PAGADA'
                                    WHEN X.VALOR_APLICADO < (X.VALOR * 0.95) THEN 'CXC PARCIAL'
                                    ELSE 'CXC'
                                END,
                            C.ANTICIPO = 
                                CASE 
                                    WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN 0
                                    WHEN X.VALOR_APLICADO >= (X.VALOR * 0.95) THEN 
                                        CASE 
                                            WHEN X.VALOR_APROBADO > X.ACUMULADO THEN X.VALOR_APROBADO - X.ACUMULADO
                                            ELSE 0
                                        END
                                    ELSE 0
                                END,
                            C.FALTANTE = 
                                CASE 
                                    WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN CAST(X.VALOR AS VARCHAR(50))
                                    WHEN X.VALOR_APLICADO < (X.VALOR * 0.95) THEN CAST((X.VALOR - X.VALOR_APLICADO) AS VARCHAR(50))
                                    ELSE '0'
                                END
                        FROM {database}..CONTABILIDAD C
                        INNER JOIN CALCULADO X 
                            ON C.SECUENCIAL_INCAPACIDAD = X.SECUENCIAL_INCAPACIDAD 
                           AND C.CONCEPTO = X.CONCEPTO
                        WHERE  C.SECUENCIAL_INCAPACIDAD = '{Secuencial}'"

                            cls.Ejecutar(sqlActualizarEstados)
                            RegistrarLog($"Estados actualizados correctamente para Secuencial: {Secuencial}", "INFO", "Carga Contabilidad", Secuencial)
                        Catch exEstados As Exception
                            RegistrarLog($"Error al actualizar estados en CONTABILIDAD: {exEstados.Message}", "ERROR", "Carga Contabilidad", Secuencial)
                        End Try

                        ' Validar existencia en HISTORIAL_HUSI
                        Dim sqlBuscaHistorial As String = $"SELECT VALOR_APROBADO, VALOR_HUSI 
                FROM {database}..HISTORIAL_HUSI 
                WHERE SECUENCIAL_KACTUS = '{Secuencial}' AND NO_IDENTIFICACION = '{numIdentificacion}'"
                        ds = cls.CrearDS(sqlBuscaHistorial)

                        If ds.Tables(0).Rows.Count = 0 Then
                            numEmpleadosNoCargas += 1
                            empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & Secuencial
                            registrosNoEncontrados.Add(line & ";NO ENCONTRADA EN HISTORIAL_HUSI")
                            RegistrarLog("Registro no cargado - NO ENCONTRADA EN HISTORIAL_HUSI", "WARN", "Carga Contabilidad", Secuencial)
                            Continue Do
                        End If

                        ' Eliminar de HISTORIAL_HUSI_NOENCONTRADAS si existe
                        Dim sqlBuscaNoEncontradas As String = $"SELECT COUNT(*) AS CNT 
                               FROM {database}..HISTORIAL_HUSI_NOENCONTRADAS 
                               WHERE SECUENCIAL_KACTUS = '{Secuencial}'"
                        Dim dsNoEnc As DataSet = cls.CrearDS(sqlBuscaNoEncontradas)
                        Dim existeEnNoEnc As Integer = Convert.ToInt32(dsNoEnc.Tables(0).Rows(0)("CNT"))

                        If existeEnNoEnc > 0 Then
                            Dim sqlDeleteNoEnc As String = $"DELETE FROM {database}..HISTORIAL_HUSI_NOENCONTRADAS 
                            WHERE SECUENCIAL_KACTUS = '{Secuencial}'"
                            cls.Ejecutar(sqlDeleteNoEnc)
                            RegistrarLog($"Registro eliminado de HISTORIAL_HUSI_NOENCONTRADAS - Secuencial: {Secuencial}",
         "INFO", "Carga Contabilidad", Secuencial)
                        End If

                        ' Obtener valores de HISTORIAL_HUSI
                        Dim valorAprobado As Decimal = 0
                        Dim valorHusi As Decimal = 0
                        Decimal.TryParse(ds.Tables(0).Rows(0)("VALOR_APROBADO").ToString().Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, valorAprobado)
                        Decimal.TryParse(ds.Tables(0).Rows(0)("VALOR_HUSI").ToString().Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, valorHusi)

                        ' Calcular totales de CONTABILIDAD
                        Dim sqlContabilidad As String = $"SELECT CONCEPTO, VALOR, FECHA_ACUMULA 
                                FROM {database}..CONTABILIDAD 
                                WHERE SECUENCIAL_INCAPACIDAD = '{Secuencial}' AND NUMERO_IDENTIFICACION = '{numIdentificacion}'"
                        Dim dsCont As DataSet = cls.CrearDS(sqlContabilidad)

                        Dim totalValorCont As Decimal = 0
                        Dim totalValorAjuste As Decimal = 0
                        Dim fechaAjusteMax As DateTime = Date.MinValue
                        Dim fechaContabilidadMax As DateTime = Date.MinValue
                        Dim tieneOtrosConceptos As Boolean = False

                        For Each row As DataRow In dsCont.Tables(0).Rows
                            Dim conceptoReg As String = row("CONCEPTO").ToString().Trim()
                            Dim valorReg As Decimal = 0
                            Dim fechaReg As DateTime
                            Decimal.TryParse(row("VALOR").ToString(), valorReg)
                            DateTime.TryParse(row("FECHA_ACUMULA").ToString(), fechaReg)

                            totalValorCont += valorReg

                            If conceptoReg = "223" OrElse conceptoReg = "224" OrElse conceptoReg = "225" Then
                                totalValorAjuste += valorReg
                                If fechaReg > fechaAjusteMax Then fechaAjusteMax = fechaReg
                            Else
                                tieneOtrosConceptos = True
                                If fechaReg > fechaContabilidadMax Then fechaContabilidadMax = fechaReg
                            End If
                        Next

                        If Not tieneOtrosConceptos AndAlso fechaAjusteMax <> Date.MinValue Then
                            fechaContabilidadMax = fechaAjusteMax
                        End If

                        Dim diferenciaEPSCont As Decimal = valorAprobado - totalValorCont
                        Dim diferenciaHusiCont As Decimal = valorHusi - totalValorCont

                        ' Obtener ORIGEN del registro
                        Dim sqlOrigen As String = $"SELECT ORIGEN FROM {database}..HISTORIAL_HUSI 
                   WHERE SECUENCIAL_KACTUS = '{Secuencial}' 
                     AND NO_IDENTIFICACION = '{numIdentificacion}'"
                        Dim dsOrigen As DataSet = cls.CrearDS(sqlOrigen)
                        Dim origenRegistro As String = ""
                        If dsOrigen.Tables(0).Rows.Count > 0 Then
                            origenRegistro = dsOrigen.Tables(0).Rows(0)("ORIGEN").ToString().Trim().ToUpper()
                        End If

                        ' Actualizar HISTORIAL_HUSI
                        Dim sqlUpdateHistorial As New StringBuilder()
                        sqlUpdateHistorial.AppendLine($"UPDATE {database}..HISTORIAL_HUSI SET")

                        If String.Equals(origenRegistro, "EXCEL", StringComparison.OrdinalIgnoreCase) Then
                            ' ORIGEN = "EXCEL": Suma SOLO el valor nuevo del CSV
                            sqlUpdateHistorial.AppendLine($"    VALOR_CONTABILIDAD = ISNULL(VALOR_CONTABILIDAD,0) +  {valor.ToString(CultureInfo.InvariantCulture)},")
                        Else
                            ' ORIGEN = NULL u otro: Reemplaza con el total de CONTABILIDAD
                            sqlUpdateHistorial.AppendLine($"    VALOR_CONTABILIDAD = {totalValorCont.ToString(CultureInfo.InvariantCulture)},")
                            sqlUpdateHistorial.AppendLine($"    VALOR_AJUSTE = {totalValorAjuste.ToString(CultureInfo.InvariantCulture)},")

                        End If

                        sqlUpdateHistorial.AppendLine($"    DIAS_CONTABILIDAD = {cantidad.ToString(CultureInfo.InvariantCulture)},")
                        If fechaAjusteMax <> Date.MinValue Then sqlUpdateHistorial.AppendLine($"    FECHA_AJUSTE_CONTABILIDAD = '{fechaAjusteMax:yyyy-MM-dd}',")
                        If fechaContabilidadMax <> Date.MinValue Then sqlUpdateHistorial.AppendLine($"    FECHA_ACUMULA = '{fechaContabilidadMax:yyyy-MM-dd}',")
                        sqlUpdateHistorial.AppendLine($"    VALOR_DIFERENCIA_EPS_CONTABILIDAD = {diferenciaEPSCont.ToString(CultureInfo.InvariantCulture)},")
                        sqlUpdateHistorial.AppendLine($"    DIF_VALOR_EPS_HUSI = {diferenciaHusiCont.ToString(CultureInfo.InvariantCulture)},")
                        sqlUpdateHistorial.AppendLine($"    DIFERENCIA_HUSI_CONTABILIDAD = {diferenciaHusiCont.ToString(CultureInfo.InvariantCulture)}")
                        sqlUpdateHistorial.AppendLine($"WHERE SECUENCIAL_KACTUS = '{Secuencial}' AND NO_IDENTIFICACION = '{numIdentificacion}'")
                        cls.Ejecutar(sqlUpdateHistorial.ToString())

                        ' Actualizar estado de pago
                        Try
                            Dim sqlNoRad As String = $"SELECT NO_RADICACION, VALOR_CONTABILIDAD 
                      FROM {database}..HISTORIAL_HUSI 
                      WHERE SECUENCIAL_KACTUS = '{Secuencial}' 
                        AND NO_IDENTIFICACION = '{numIdentificacion}'"
                            Dim dsNoRad As DataSet = cls.CrearDS(sqlNoRad)

                            If dsNoRad.Tables(0).Rows.Count > 0 Then
                                Dim noRadicacion As String = dsNoRad.Tables(0).Rows(0)("NO_RADICACION").ToString().Trim()
                                Dim valorContabilidad As Decimal = 0
                                Decimal.TryParse(dsNoRad.Tables(0).Rows(0)("VALOR_CONTABILIDAD").ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, valorContabilidad)

                                Dim sqlNumRad As String = $"SELECT NUMRAD FROM {database}..RADICACIONES WHERE NO_RADICACION = '{noRadicacion}'"
                                Dim dsRad As DataSet = cls.CrearDS(sqlNumRad)

                                If dsRad.Tables(0).Rows.Count > 0 Then
                                    Dim numrad As String = dsRad.Tables(0).Rows(0)("NUMRAD").ToString().Trim()
                                    Dim sqlHisPag As String = $"SELECT NUMCOMPAG, VALAPR, NUMDIAREC 
                               FROM {database}..HISPAGOS 
                               WHERE NUMRAD = '{numrad}'"
                                    Dim dsHisPag As DataSet = cls.CrearDS(sqlHisPag)

                                    If dsHisPag.Tables(0).Rows.Count > 0 Then
                                        Dim numcompag As String = dsHisPag.Tables(0).Rows(0)("NUMCOMPAG").ToString().Trim()
                                        Dim valapr As Decimal = 0
                                        Dim numdiarec As Integer = 0
                                        Decimal.TryParse(dsHisPag.Tables(0).Rows(0)("VALAPR").ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, valapr)
                                        Integer.TryParse(dsHisPag.Tables(0).Rows(0)("NUMDIAREC").ToString(), numdiarec)

                                        Dim sqlExisteCartera As String = $"SELECT FECHA_PAGO 
                                          FROM {database}..CARTERA 
                                          WHERE RECIBO_CAJA = '{numcompag}'"
                                        Dim dsCart As DataSet = cls.CrearDS(sqlExisteCartera)

                                        If dsCart.Tables(0).Rows.Count > 0 Then
                                            Dim fechaPagoStr As String = "NULL"
                                            Dim fechaPago As DateTime
                                            If DateTime.TryParse(dsCart.Tables(0).Rows(0)("FECHA_PAGO").ToString(), fechaPago) Then
                                                fechaPagoStr = $"'{fechaPago:yyyy-MM-dd}'"
                                            End If

                                            Dim estadoFinal As String = "CXC PAGO PARCIAL"
                                            If valorContabilidad > 0 Then
                                                Dim porcentaje As Decimal = (valapr / valorContabilidad) * 100
                                                If porcentaje >= 95 Then estadoFinal = "PAGADO"
                                            End If

                                            Dim sqlUpdatePago As String = $"
                                        UPDATE {database}..HISTORIAL_HUSI
                                        SET 
                                            VALOR_APROBADO = {valapr.ToString(CultureInfo.InvariantCulture)},
                                            DIAS_RECONOCIDOS = {numdiarec.ToString(CultureInfo.InvariantCulture)},
                                            RC_HUSI = '{numcompag}',
                                            FECHA_PAGO_CONTABILIZACIÓN = {fechaPagoStr},
                                            ESTADO_FINAL_PROCESO = '{estadoFinal}'
                                        WHERE SECUENCIAL_KACTUS = '{Secuencial}' 
                                          AND NO_IDENTIFICACION = '{numIdentificacion}'"
                                            cls.Ejecutar(sqlUpdatePago)

                                            ' ====== ACTUALIZAR ESTADOS EN CONTABILIDAD DESPUÉS DE ACTUALIZAR PAGO ======
                                            Try
                                                Dim sqlActualizarEstadosPago As String = $"
                                            ;WITH HUSI_VALIDO AS (
                                                SELECT 
                                                    TRY_CAST(SECUENCIAL_KACTUS AS INT) AS SECUENCIAL,
                                                    TRY_CAST(VALOR_APROBADO AS DECIMAL(18)) AS VALOR_APROBADO
                                                FROM {database}..HISTORIAL_HUSI
                                                WHERE TRY_CAST(SECUENCIAL_KACTUS AS INT) IS NOT NULL
                                            ),
                                            ORDENADO AS (
                                                SELECT 
                                                    C.SECUENCIAL_INCAPACIDAD,
                                                    C.CONCEPTO,
                                                    CAST(C.VALOR AS DECIMAL(18)) AS VALOR,
                                                    H.VALOR_APROBADO,
                                                    ROW_NUMBER() OVER (PARTITION BY C.SECUENCIAL_INCAPACIDAD ORDER BY C.CONCEPTO) AS POSICION,
                                                    SUM(CAST(C.VALOR AS DECIMAL(18))) OVER (
                                                        PARTITION BY C.SECUENCIAL_INCAPACIDAD 
                                                        ORDER BY C.CONCEPTO 
                                                        ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
                                                    ) AS ACUMULADO,
                                                    SUM(CAST(C.VALOR AS DECIMAL(18))) OVER (PARTITION BY C.SECUENCIAL_INCAPACIDAD) AS TOTAL_CONTABILIDAD
                                                FROM {database}..CONTABILIDAD C
                                                INNER JOIN HUSI_VALIDO H 
                                                    ON H.SECUENCIAL = C.SECUENCIAL_INCAPACIDAD
                                                WHERE C.SECUENCIAL_INCAPACIDAD = '{Secuencial}'
                                            ),
                                            CALCULADO AS (
                                                SELECT 
                                                    O.SECUENCIAL_INCAPACIDAD,
                                                    O.CONCEPTO,
                                                    O.VALOR,
                                                    O.VALOR_APROBADO,
                                                    O.TOTAL_CONTABILIDAD,
                                                    O.ACUMULADO,
                                                    LAG(O.ACUMULADO, 1, 0) OVER (PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO) AS ACUMULADO_ANTERIOR,
                                                    CASE 
                                                        WHEN O.VALOR_APROBADO IS NULL OR O.VALOR_APROBADO = 0 THEN 0
                                                        WHEN O.VALOR_APROBADO <= LAG(O.ACUMULADO, 1, 0) OVER (PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO) THEN 0
                                                        WHEN O.VALOR_APROBADO >= O.ACUMULADO THEN O.VALOR
                                                        ELSE O.VALOR_APROBADO - LAG(O.ACUMULADO, 1, 0) OVER (PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO)
                                                    END AS VALOR_APLICADO
                                                FROM ORDENADO O
                                            )
                                            UPDATE C
                                            SET 
                                                C.ESTADO_PROCESO_INICIAL = 
                                                    CASE 
                                                        WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN 'CXC'
                                                        WHEN X.VALOR_APLICADO >= (X.VALOR * 0.95) THEN 'PAGADA'
                                                        WHEN X.VALOR_APLICADO < (X.VALOR * 0.95) THEN 'CXC PARCIAL'
                                                        ELSE 'CXC'
                                                    END,
                                                C.ANTICIPO = 
                                                    CASE 
                                                        WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN 0
                                                        WHEN X.VALOR_APLICADO >= (X.VALOR * 0.95) THEN 
                                                            CASE 
                                                                WHEN X.VALOR_APROBADO > X.ACUMULADO THEN X.VALOR_APROBADO - X.ACUMULADO
                                                                ELSE 0
                                                            END
                                                        ELSE 0
                                                    END,
                                                C.FALTANTE = 
                                                    CASE 
                                                        WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN CAST(X.VALOR AS VARCHAR(50))
                                                        WHEN X.VALOR_APLICADO < (X.VALOR * 0.95) THEN CAST((X.VALOR - X.VALOR_APLICADO) AS VARCHAR(50))
                                                        ELSE '0'
                                                    END
                                            FROM {database}..CONTABILIDAD C
                                            INNER JOIN CALCULADO X 
                                                ON C.SECUENCIAL_INCAPACIDAD = X.SECUENCIAL_INCAPACIDAD 
                                               AND C.CONCEPTO = X.CONCEPTO
                                            WHERE  C.SECUENCIAL_INCAPACIDAD = '{Secuencial}'"

                                                cls.Ejecutar(sqlActualizarEstadosPago)
                                                RegistrarLog($"Estados actualizados en CONTABILIDAD después de actualizar pago - Secuencial: {Secuencial}", "INFO", "Carga Contabilidad", Secuencial)
                                            Catch exEstadosPago As Exception
                                                RegistrarLog($"Error al actualizar estados después de pago: {exEstadosPago.Message}", "ERROR", "Carga Contabilidad", Secuencial)
                                            End Try

                                        Else
                                            RegistrarLog($"NUMCOMPAG {numcompag} no existe en CARTERA. No se actualiza HISTORIAL_HUSI.",
                                                "WARN", "Carga Contabilidad", Secuencial)
                                        End If
                                    End If
                                End If
                            End If

                        Catch exPago As Exception
                            RegistrarLog($"Error al actualizar estado de pago: {exPago.Message}", "ERROR", "Carga Contabilidad", Secuencial)
                        End Try

                        empleadosCargaExitosas += 1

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
                        RegistrarLog($"Error en registro - {exLinea.Message}", "ERROR", "Carga Contabilidad", secuencialError)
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
                             Await EnviarCorreoOAuth2(totalEmpleadosLeidos, empleadosCargaExitosas, numEmpleadosNoCargas, empleadosNoCargas)
                         Catch
                         End Try
                     End Function)

            ocultarProcesamientoOk()
            reportarExito($"Archivo: {FileUploader.PostedFile.FileName}<br>Cargado exitosamente.")

            Me.txtTotalLeidas.Text = totalEmpleadosLeidos
            Me.txtNumCargaExitosa.Text = empleadosCargaExitosas
            Me.txtNumCargaError.Text = numEmpleadosNoCargas
            Me.txtNumRadCargaError.Text = empleadosNoCargas

            For Each ctrl As Control In {lblTotalLeidas, lblNumCargaExitosa, lblNumCargaError, lblNumRadCargaError,
                             txtTotalLeidas, txtNumCargaExitosa, txtNumCargaError, txtNumRadCargaError}
                ctrl.Visible = True
            Next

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