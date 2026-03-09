Imports System.IO
Public Class ListadoRecursosHumanos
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
            If Session("empresa") Is Nothing OrElse Session("empresa").ToString() <> "9" Then
                pnlContenido.Visible = False
                reportarAdvertencia(" MÓDULO NO CONTRATADO — Esta funcionalidad no está disponible para su empresa. Para más información, contacte al administrador del sistema.")
                Return
            End If
            If Not IsPostBack Then
                cargarListado()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnBusqueda_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBusqueda.Click
        Try
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            Dim fechaActual As String = TimeZoneInfo.ConvertTime(DateTime.Now, TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")).ToString("yyyy-MM-dd HH:mm:ss")
            sql = $"SELECT * FROM {database}..Recursos_Humanos"
            ds = cls.CrearDS(sql)
            Dim dsOriginalRecursos As DataSet = ds.Copy()
            cls.Ejecutar($"DELETE FROM {database}..Recursos_Humanos WHERE ERROR_CARGA LIKE '%REPETIDA%'")

            For Each row As DataRow In ds.Tables(0).Rows
                Dim numRadicacion = If(row("SECUENCIAL_INCAPACIDAD") Is Nothing, "", row("SECUENCIAL_INCAPACIDAD").ToString().Trim())
                Dim nit = If(row("NIT") Is Nothing, "", row("NIT").ToString().Trim())
                Dim cedula = If(row("NUMERO_IDENTIFICACION") Is Nothing, "", row("NUMERO_IDENTIFICACION").ToString().Trim())
                Dim valorStr = If(row("VALOR_INCAP") Is Nothing, "", row("VALOR_INCAP").ToString().Trim())
                Dim diasStr = If(row("NUMERO_DIAS") Is Nothing, "", row("NUMERO_DIAS").ToString().Trim())
                Dim entidad = If(row("NOMBRE_ENTIDAD") Is Nothing, "", row("NOMBRE_ENTIDAD").ToString().Trim())
                Dim nombres = If(row("APELLIDOS_NOMBRES") Is Nothing, "", row("APELLIDOS_NOMBRES").ToString().Trim())
                Dim observaciones = If(row("OBSERVACIONES") Is Nothing, "", row("OBSERVACIONES").ToString().Trim())
                Dim numIncap = If(row("NUMERO_INCAPACIDAD") Is Nothing, "", row("NUMERO_INCAPACIDAD").ToString().Trim())
                Dim nombreConcepto = If(row("NOMBRE_CONCEPTO") Is Nothing, "", row("NOMBRE_CONCEPTO").ToString().Trim())
                Dim rango = If(row("RANGO") Is Nothing, "", row("RANGO").ToString().Trim())
                Dim errorCarga = If(row("ERROR_CARGA") Is Nothing, "", row("ERROR_CARGA").ToString().Trim())

                Dim fechaInicioIncapDate As DateTime
                Dim fechaFinalDate As DateTime
                If Not DateTime.TryParse(row("FECHA_INICIO").ToString(), fechaInicioIncapDate) Then Continue For
                If Not DateTime.TryParse(row("FECHA_FIN").ToString(), fechaFinalDate) Then Continue For
                Dim fechaInicioStr = fechaInicioIncapDate.ToString("yyyy-MM-dd")
                Dim fechaFinStr = fechaFinalDate.ToString("yyyy-MM-dd")

                If errorCarga.Trim().ToUpper() <> "OK" Then
                    Continue For
                End If

                ' Búsqueda en RADICACIONES
                sql = $"SELECT TOP 1 * FROM {database}..RADICACIONES 
                WHERE NIT='{SafeSql(nit)}' 
                AND NUMERO_IDENTIFICACION='{SafeSql(cedula)}' 
                AND TXTMEDTELCTO='{SafeSql(numRadicacion)}'"
                ds = cls.CrearDS(sql)
                Dim dt As DataTable = ds.Tables(0)

                If dt.Rows.Count = 0 Then
                    Dim fechaInicioMin As String = fechaInicioIncapDate.AddDays(-1).ToString("yyyy-MM-dd")
                    Dim fechaInicioMax As String = fechaInicioIncapDate.AddDays(1).ToString("yyyy-MM-dd")
                    Dim fechaFinMin As String = fechaFinalDate.AddDays(-1).ToString("yyyy-MM-dd")
                    Dim fechaFinMax As String = fechaFinalDate.AddDays(1).ToString("yyyy-MM-dd")
                    sql = $"SELECT TOP 1 * FROM {database}..RADICACIONES 
                    WHERE NUMERO_IDENTIFICACION = '{SafeSql(cedula)}' 
                    AND NIT = '{SafeSql(nit)}' 
                    AND FECHA_INICIO_INCAPACIDAD BETWEEN '{fechaInicioMin}' AND '{fechaInicioMax}'
                    AND FECHA_FIN_INCAPACIDAD BETWEEN '{fechaFinMin}' AND '{fechaFinMax}'
                    ORDER BY FECHA_RECEPCION DESC"
                    ds = cls.CrearDS(sql)
                    dt = ds.Tables(0)
                End If

                Dim noRad As String = ""
                Dim fechaRad As String = ""
                Dim ano As String = ""
                Dim tipoContingencia As String = ""
                Dim estadoIncapacidad As String = ""
                Dim descripcionContingencia As String = ""

                If dt.Rows.Count > 0 Then
                    Dim reg As DataRow = dt.Rows(0)
                    noRad = If(IsDBNull(reg("NO_RADICACION")), "", reg("NO_RADICACION").ToString().Trim())

                    If Not IsDBNull(reg("FECHA_RECEPCION")) Then
                        Dim dtRec As DateTime
                        If DateTime.TryParse(reg("FECHA_RECEPCION").ToString(), dtRec) Then
                            fechaRad = dtRec.ToString("yyyy-MM-dd")
                            ano = dtRec.Year.ToString()
                        End If
                    End If

                    tipoContingencia = If(IsDBNull(reg("TIPO_CONTINGENCIA")), "", reg("TIPO_CONTINGENCIA").ToString().Trim())
                    estadoIncapacidad = If(IsDBNull(reg("ESTADO_INCAPACIDAD")), "", reg("ESTADO_INCAPACIDAD").ToString().Trim())

                    If tipoContingencia <> "" Then
                        Dim dsCont = cls.CrearDS($"SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA='{SafeSql(tipoContingencia)}'")
                        If dsCont.Tables(0).Rows.Count > 0 Then
                            descripcionContingencia = dsCont.Tables(0).Rows(0)("DESCRIPCION_TIPO_CONTINGENCIA").ToString()
                        End If
                    End If
                Else
                    ano = fechaInicioIncapDate.Year.ToString()
                    descripcionContingencia = nombreConcepto
                End If

                Dim valorDouble As Double = 0
                Double.TryParse(valorStr, valorDouble)
                Dim diasInt As Integer = 0
                Integer.TryParse(diasStr, diasInt)

                Dim estadoCargueFinal As String = "CXC"
                Select Case diasStr
                    Case "1", "2", "0"
                        estadoCargueFinal = "GASTO"
                End Select

                Dim estadoCargueInicial As String = "CXC"
                Select Case estadoIncapacidad
                    Case "7" : estadoCargueInicial = "PAGADA"
                    Case "11" : estadoCargueInicial = "CXC PAGO PARCIAL"
                    Case "9" : estadoCargueInicial = "GASTO"
                    Case "2", "12" : estadoCargueInicial = "CXC"
                End Select

                ' Lógica CONTABILIDAD
                Dim sqlCont As String = $"SELECT CONCEPTO, VALOR, FECHA_ACUMULA FROM {database}..CONTABILIDAD WHERE SECUENCIAL_INCAPACIDAD = '{SafeSql(numRadicacion)}'"
                Dim dsContab As DataSet = cls.CrearDS(sqlCont)
                Dim dtContab As DataTable = dsContab.Tables(0)
                Dim valorAjuste As Decimal = 0
                Dim valorContabilidad As Decimal = 0
                Dim fechaAjusteCont As String = ""
                Dim fechaAcumula As String = ""

                If dtContab.Rows.Count > 0 Then
                    For Each r As DataRow In dtContab.Rows
                        If Not IsDBNull(r("VALOR")) Then
                            valorContabilidad += Convert.ToDecimal(r("VALOR"))
                        End If
                    Next

                    Dim dtAjuste As New List(Of DataRow)
                    Dim dtOtros As New List(Of DataRow)

                    For Each r As DataRow In dtContab.Rows
                        If Not IsDBNull(r("CONCEPTO")) Then
                            Dim c As String = r("CONCEPTO").ToString()
                            If c = "223" OrElse c = "224" OrElse c = "225" Then
                                dtAjuste.Add(r)
                            Else
                                dtOtros.Add(r)
                            End If
                        End If
                    Next

                    If dtOtros.Count > 0 Then
                        For Each r As DataRow In dtAjuste
                            If Not IsDBNull(r("VALOR")) Then valorAjuste += Convert.ToDecimal(r("VALOR"))
                        Next

                        Dim maxFechaAjuste As DateTime = Date.MinValue
                        Dim maxFechaOtros As DateTime = Date.MinValue

                        For Each r As DataRow In dtAjuste
                            If Not IsDBNull(r("FECHA_ACUMULA")) Then
                                Dim f As DateTime
                                If DateTime.TryParse(r("FECHA_ACUMULA").ToString(), f) AndAlso f > maxFechaAjuste Then maxFechaAjuste = f
                            End If
                        Next

                        For Each r As DataRow In dtOtros
                            If Not IsDBNull(r("FECHA_ACUMULA")) Then
                                Dim f As DateTime
                                If DateTime.TryParse(r("FECHA_ACUMULA").ToString(), f) AndAlso f > maxFechaOtros Then maxFechaOtros = f
                            End If
                        Next

                        fechaAjusteCont = If(maxFechaAjuste <> Date.MinValue, maxFechaAjuste.ToString("yyyy-MM-dd"), "")
                        fechaAcumula = If(maxFechaOtros <> Date.MinValue, maxFechaOtros.ToString("yyyy-MM-dd"), "")
                    Else
                        valorAjuste = valorContabilidad
                        Dim maxFechaAjuste As DateTime = Date.MinValue

                        For Each r As DataRow In dtAjuste
                            If Not IsDBNull(r("FECHA_ACUMULA")) Then
                                Dim f As DateTime
                                If DateTime.TryParse(r("FECHA_ACUMULA").ToString(), f) AndAlso f > maxFechaAjuste Then maxFechaAjuste = f
                            End If
                        Next

                        fechaAjusteCont = If(maxFechaAjuste <> Date.MinValue, maxFechaAjuste.ToString("yyyy-MM-dd"), "")
                        fechaAcumula = fechaAjusteCont
                    End If
                End If

                ' INSERT en HISTORIAL_HUSI
                Dim insertSql As String = $"
                INSERT INTO {database}..HISTORIAL_HUSI (
                    NO_RADICACION, SECUENCIAL_KACTUS, NIT, EPS, VALOR_HUSI, NO_IDENTIFICACION, APELLIDOS_NOMBRES,
                    FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, OBSERVACIONES, ANO_RECEPCION,
                    NO_INCAPACIDAD, TIPO_INCAPACIDAD, CONTINGENCIA, ESTADO_CARGUE_INICIAL,
                    PERIODO_PLANTILLA, VALOR_CONTABILIDAD, FECHA_ACUMULA,
                    VALOR_AJUSTE, FECHA_AJUSTE_CONTABILIDAD, ESTADO_FINAL_PROCESO, ORIGEN
                )
                VALUES (
                    '{SafeSql(noRad)}', '{SafeSql(numRadicacion)}', '{SafeSql(nit)}', '{SafeSql(entidad)}', {valorDouble.ToString().Replace(",", ".")}, '{SafeSql(cedula)}', '{SafeSql(nombres)}',
                    '{SafeSql(fechaInicioStr)}', '{SafeSql(fechaFinStr)}', '{diasInt}', '{SafeSql(observaciones)}', '{SafeSql(ano)}', '{SafeSql(numIncap)}',
                    '{SafeSql(nombreConcepto)}', '{SafeSql(descripcionContingencia)}', '{SafeSql(estadoCargueInicial)}',
                    '{SafeSql(rango)}', {valorContabilidad.ToString().Replace(",", ".")},
                    {If(String.IsNullOrEmpty(fechaAcumula), "NULL", $"'{SafeSql(fechaAcumula)}'")},
                    {valorAjuste.ToString().Replace(",", ".")},
                    {If(String.IsNullOrEmpty(fechaAjusteCont), "NULL", $"'{SafeSql(fechaAjusteCont)}'")},
                    '{SafeSql(estadoCargueFinal)}', 'NUEVO'
                );"
                cls.Ejecutar(insertSql)

                ' Verificar CONTABILIDAD
                Dim sqlVerificarContab As String = $"SELECT COUNT(*) FROM {database}..CONTABILIDAD WHERE SECUENCIAL_INCAPACIDAD = '{SafeSql(numRadicacion)}'"
                Dim dsVerifContab As DataSet = cls.CrearDS(sqlVerificarContab)

                If dsVerifContab.Tables(0).Rows.Count > 0 AndAlso Convert.ToInt32(dsVerifContab.Tables(0).Rows(0)(0)) > 0 Then
                    ' Buscar pago que SÍ exista en CARTERA
                    Dim sqlPagos As String = $"
                    SELECT TOP 1 
                        CAST(HP.NUMCOMPAG AS VARCHAR(50)) AS NUMCOMPAG, 
                        ISNULL(HP.VALAPR, 0) AS VALAPR, 
                        ISNULL(HP.NUMDIAREC, 0) AS NUMDIAREC,
                        C.FECHA_PAGO
                    FROM {database}..RADICACIONES R
                    LEFT JOIN {database}..HISPAGOS HP ON R.NUMRAD = HP.NUMRAD
                    LEFT JOIN {database}..CARTERA C ON CAST(HP.NUMCOMPAG AS VARCHAR(50)) = CAST(C.RECIBO_CAJA AS VARCHAR(50))
                    WHERE R.NO_RADICACION = '{SafeSql(noRad)}'
                      AND HP.NUMCOMPAG IS NOT NULL
                      AND C.RECIBO_CAJA IS NOT NULL"
                    Dim dsPagos As DataSet = cls.CrearDS(sqlPagos)
                    If dsPagos.Tables(0).Rows.Count > 0 Then
                        ' Solo si EXISTE en CARTERA se aplica como pago
                        Dim regPago As DataRow = dsPagos.Tables(0).Rows(0)
                        Dim numcompag As String = If(IsDBNull(regPago("NUMCOMPAG")), "", regPago("NUMCOMPAG").ToString())
                        Dim valapr As Decimal = Convert.ToDecimal(regPago("VALAPR"))
                        Dim numdiarec As Integer = Convert.ToInt32(regPago("NUMDIAREC"))
                        Dim fechaPago As String = If(IsDBNull(regPago("FECHA_PAGO")), "", Convert.ToDateTime(regPago("FECHA_PAGO")).ToString("yyyy-MM-dd"))
                        cls.Ejecutar($"
                        UPDATE {database}..HISTORIAL_HUSI
                        SET 
                            VALOR_APROBADO = {valapr.ToString().Replace(",", ".")},
                            DIAS_RECONOCIDOS = {numdiarec},
                            RC_HUSI = '{SafeSql(numcompag)}',
                            FECHA_PAGO_CONTABILIZACIÓN = {If(String.IsNullOrEmpty(fechaPago), "NULL", $"'{SafeSql(fechaPago)}'")},
                            ESTADO_FINAL_PROCESO = 'PAGADA',
                            VALOR_DIFERENCIA_EPS_CONTABILIDAD = {valapr.ToString().Replace(",", ".")} - {valorContabilidad.ToString().Replace(",", ".")},
                            DIF_VALOR_EPS_HUSI = {valorDouble.ToString().Replace(",", ".")} - {valorContabilidad.ToString().Replace(",", ".")},
                            DIFERENCIA_HUSI_CONTABILIDAD = {valorDouble.ToString().Replace(",", ".")} - {valorContabilidad.ToString().Replace(",", ".")},
                            ORIGEN = 'NUEVO'
                        WHERE SECUENCIAL_KACTUS = '{SafeSql(numRadicacion)}' 
                          AND NO_IDENTIFICACION = '{SafeSql(cedula)}'")

                        cls.Ejecutar($"
        DELETE FROM {database}..HISTORIAL_HUSI_NOENCONTRADAS 
        WHERE SECUENCIAL_KACTUS = '{SafeSql(numRadicacion)}' 
          AND NO_IDENTIFICACION = '{SafeSql(cedula)}' AND NO_RADICACION='{SafeSql(noRad)}'")

                    Else
                        cls.Ejecutar($"
UPDATE {database}..HISTORIAL_HUSI
SET 
    VALOR_DIFERENCIA_EPS_CONTABILIDAD = 0 - {valorContabilidad.ToString().Replace(",", ".")}, -- Diferencia con 0 (no hay pago)
    DIF_VALOR_EPS_HUSI = {valorDouble.ToString().Replace(",", ".")} - {valorContabilidad.ToString().Replace(",", ".")},
    DIFERENCIA_HUSI_CONTABILIDAD = {valorDouble.ToString().Replace(",", ".")} - {valorContabilidad.ToString().Replace(",", ".")},
    ORIGEN = 'NUEVO'
WHERE SECUENCIAL_KACTUS = '{SafeSql(numRadicacion)}' 
  AND NO_IDENTIFICACION = '{SafeSql(cedula)}'")
                    End If
                    cls.Ejecutar($"
                      ;WITH HUSI_VALIDO AS (
                          SELECT 
                              TRY_CAST(SECUENCIAL_KACTUS AS INT) AS SECUENCIAL,
                              TRY_CAST(VALOR_APROBADO AS DECIMAL(18)) AS VALOR_APROBADO,
                              TRY_CAST(DIAS_RECONOCIDOS AS INT) AS DIAS_RECONOCIDOS,
                              TIPO_INCAPACIDAD
                          FROM {database}..HISTORIAL_HUSI
                          WHERE SECUENCIAL_KACTUS = '{SafeSql(numRadicacion)}'
                            AND TRY_CAST(SECUENCIAL_KACTUS AS INT) IS NOT NULL
                      ),
                      TOTALES_GRUPO AS (
                          SELECT 
                              C.SECUENCIAL_INCAPACIDAD,
                              SUM(CAST(C.VALOR AS DECIMAL(18))) AS TOTAL_CONTABILIDAD_GRUPO,
                              SUM(TRY_CAST(C.CANTIDAD AS INT)) AS TOTAL_DIAS_GRUPO
                          FROM {database}..CONTABILIDAD C
                          WHERE C.SECUENCIAL_INCAPACIDAD = '{SafeSql(numRadicacion)}'
                          GROUP BY C.SECUENCIAL_INCAPACIDAD
                      ),
                      ORDENADO AS (
                          SELECT 
                              C.SECUENCIAL_INCAPACIDAD,
                              C.CONCEPTO,
                              CAST(C.VALOR AS DECIMAL(18)) AS VALOR,
                              H.VALOR_APROBADO,
                              H.DIAS_RECONOCIDOS,
                              H.TIPO_INCAPACIDAD,
                              T.TOTAL_CONTABILIDAD_GRUPO,
                              T.TOTAL_DIAS_GRUPO,
                              SUM(CAST(C.VALOR AS DECIMAL(18))) OVER (
                                  PARTITION BY C.SECUENCIAL_INCAPACIDAD 
                                  ORDER BY C.CONCEPTO 
                                  ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
                              ) AS ACUMULADO
                          FROM {database}..CONTABILIDAD C
                          INNER JOIN HUSI_VALIDO H ON H.SECUENCIAL = C.SECUENCIAL_INCAPACIDAD
                          INNER JOIN TOTALES_GRUPO T ON T.SECUENCIAL_INCAPACIDAD = C.SECUENCIAL_INCAPACIDAD
                          WHERE C.SECUENCIAL_INCAPACIDAD = '{SafeSql(numRadicacion)}'
                      ),
                      CALCULADO AS (
                          SELECT 
                              O.SECUENCIAL_INCAPACIDAD,
                              O.CONCEPTO,
                              O.VALOR,
                              O.VALOR_APROBADO,
                              O.DIAS_RECONOCIDOS,
                              O.TIPO_INCAPACIDAD,
                              O.TOTAL_CONTABILIDAD_GRUPO,
                              O.TOTAL_DIAS_GRUPO,
                              O.ACUMULADO,
                              CASE 
                                  WHEN O.VALOR_APROBADO IS NULL OR O.VALOR_APROBADO = 0 THEN 0
                                  WHEN O.VALOR_APROBADO <= LAG(O.ACUMULADO, 1, 0) OVER (
                                      PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO
                                  ) THEN 0
                                  WHEN O.VALOR_APROBADO >= O.ACUMULADO THEN O.VALOR
                                  ELSE O.VALOR_APROBADO - LAG(O.ACUMULADO, 1, 0) OVER (
                                      PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO
                                  )
                              END AS VALOR_APLICADO
                          FROM ORDENADO O
                      )
                      UPDATE C
                      SET 
                          C.ESTADO_PROCESO_INICIAL = 
                              CASE 
                                  -- Maternidad con días faltantes = PAGADA
                                  WHEN X.TIPO_INCAPACIDAD LIKE '%MATERNIDAD%'
                                      AND X.TOTAL_DIAS_GRUPO < X.DIAS_RECONOCIDOS
                                      AND X.VALOR_APROBADO > X.TOTAL_CONTABILIDAD_GRUPO
                                      AND X.ACUMULADO = X.TOTAL_CONTABILIDAD_GRUPO
                                  THEN 'PAGADA'
                                  -- Sin valor aprobado = CXC
                                  WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN 'CXC'
                                  -- Valor del concepto es 0 = CXC
                                  WHEN X.VALOR = 0 THEN 'CXC'
                                  -- Diferencia entre -100000 y 0 = PAGADA (tolerancia)
                                  WHEN (X.VALOR_APROBADO - X.TOTAL_CONTABILIDAD_GRUPO) >= -100000 
                                      AND (X.VALOR_APROBADO - X.TOTAL_CONTABILIDAD_GRUPO) < 0 
                                  THEN 'PAGADA'
                                  -- Diferencia menor a -100000 = CXC PARCIAL
                                  WHEN (X.VALOR_APROBADO - X.TOTAL_CONTABILIDAD_GRUPO) < -100000 
                                  THEN 'CXC PARCIAL'
                                  -- Por defecto = CXC
                                  ELSE 'CXC'
                              END,
                          C.ANTICIPO = 
                              CASE 
                                  WHEN X.TIPO_INCAPACIDAD LIKE '%MATERNIDAD%'
                                      AND X.TOTAL_DIAS_GRUPO < X.DIAS_RECONOCIDOS
                                      AND X.VALOR_APROBADO > X.TOTAL_CONTABILIDAD_GRUPO
                                      AND X.ACUMULADO = X.TOTAL_CONTABILIDAD_GRUPO
                                  THEN (X.VALOR_APROBADO - X.TOTAL_CONTABILIDAD_GRUPO)
                                  ELSE 0
                              END,
                          C.FALTANTE = 
                              CASE 
                                  -- Maternidad con anticipo no tiene faltante
                                  WHEN X.TIPO_INCAPACIDAD LIKE '%MATERNIDAD%'
                                      AND X.TOTAL_DIAS_GRUPO < X.DIAS_RECONOCIDOS
                                      AND X.VALOR_APROBADO > X.TOTAL_CONTABILIDAD_GRUPO
                                  THEN '0'
                                  -- Sin valor aprobado = valor completo es faltante
                                  WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 
                                  THEN CAST(X.VALOR AS VARCHAR(50))
                                  -- Dentro del margen de tolerancia = sin faltante
                                  WHEN (X.VALOR_APROBADO - X.ACUMULADO) >= -100000 
                                  THEN '0'
                                  -- Fuera del margen = calcular faltante
                                  WHEN (X.VALOR_APROBADO - X.ACUMULADO) < -100000 
                                  THEN CAST((X.ACUMULADO - X.VALOR_APROBADO) AS VARCHAR(50))
                                  ELSE '0'
                              END,
                          C.MAYOR = 
                              CASE 
                                  -- Maternidad: solo MAYOR si días completos Y pagó más
                                  WHEN X.TIPO_INCAPACIDAD LIKE '%MATERNIDAD%'
                                      AND X.TOTAL_DIAS_GRUPO >= X.DIAS_RECONOCIDOS
                                      AND X.VALOR_APROBADO > X.TOTAL_CONTABILIDAD_GRUPO
                                      AND X.ACUMULADO = X.TOTAL_CONTABILIDAD_GRUPO
                                  THEN (X.VALOR_APROBADO - X.TOTAL_CONTABILIDAD_GRUPO)
                                  -- No Maternidad: MAYOR si pagó más del total
                                  WHEN X.TIPO_INCAPACIDAD NOT LIKE '%MATERNIDAD%'
                                      AND X.VALOR_APROBADO > X.TOTAL_CONTABILIDAD_GRUPO
                                      AND X.ACUMULADO = X.TOTAL_CONTABILIDAD_GRUPO
                                  THEN (X.VALOR_APROBADO - X.TOTAL_CONTABILIDAD_GRUPO)
                                  ELSE 0
                              END
                      FROM {database}..CONTABILIDAD C
                      INNER JOIN CALCULADO X 
                          ON C.SECUENCIAL_INCAPACIDAD = X.SECUENCIAL_INCAPACIDAD 
                          AND C.CONCEPTO = X.CONCEPTO;")


                    Dim sqlLog As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR)
                    VALUES ('Actualización automática de HISTORIAL_HUSI y CONTABILIDAD para SECUENCIAL {SafeSql(numRadicacion)} - ORIGEN: NUEVO', '{SafeSql(fechaActual)}', 'INFO', '{SafeSql(Session("usuario") & "")}', 'Carga Recursos Humanos', '{SafeSql(numRadicacion)}')"
                    cls.Ejecutar(sqlLog)
                End If

                cls.Ejecutar($"DELETE FROM {database}..Recursos_Humanos WHERE SECUENCIAL_INCAPACIDAD='{SafeSql(numRadicacion)}' AND NUMERO_IDENTIFICACION='{SafeSql(cedula)}' AND NIT='{SafeSql(nit)}' AND ERROR_CARGA LIKE '%OK%'")
            Next

            grdConfi.DataSource = If(dsOriginalRecursos.Tables(0).Rows.Count > 0, dsOriginalRecursos, Nothing)
            grdConfi.DataBind()
            btnCargar.Visible = (dsOriginalRecursos.Tables(0).Rows.Count > 0)
            reportarExito("Se cargaron correctamente las incapacidades.")
        Catch ex As Exception
            reportarError("Error al cargar datos: " & ex.Message)
        End Try
    End Sub
    Private Function SafeSql(value As String) As String
        If value Is Nothing Then Return ""
        Return value.Replace("'", "''")
    End Function
    Private Function ObtenerDescripcion(tabla As String, campoDescripcion As String, campoClave As String, valor As Object) As String
        Try
            Dim sql = $"SELECT {campoDescripcion} FROM {database}..{tabla} WHERE {campoClave} = '{valor}'"
            Dim ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Return ds.Tables(0).Rows(0)(campoDescripcion).ToString()
            End If
        Catch
        End Try
        Return ""
    End Function
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try

            sql = "SELECT  * " &
            " FROM " & database & "..Recursos_Humanos"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones registradas.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Dim ERROR_CARGA As String = DataBinder.Eval(e.Row.DataItem, "ERROR_CARGA").ToString()
            Dim imgbtt As ImageButton = CType(e.Row.FindControl("imgbttCargar"), ImageButton)
            If imgbtt IsNot Nothing Then
                imgbtt.Visible = (ERROR_CARGA <> "REPETIDA")
            End If
        End If
    End Sub

    Protected Sub btnActualizar_Click(sender As Object, e As EventArgs)
        Try
            cargarListado()
        Catch ex As Exception
            reportarError("Error al actualizar los datos: " & ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim nit As String
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            Dim queryFinalBase As String

            Dim sql As String = "SELECT NIT FROM " & database & "..Recursos_Humanos"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                nit = ds.Tables(0).Rows(0)("NIT").ToString()
            Else
                nit = String.Empty
            End If
            queryInicio = "SELECT * FROM " & database & "..Recursos_Humanos WHERE NIT = '" & nit & "' "
            queryInicioBase = "SELECT FROM " & database & "..Recursos_Humanos WHERE NIT = '" & nit & "' "
            queryFinalBase = " ORDER BY FECHA_INICIO DESC"
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " SECUENCIAL_INCAPACIDAD = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_INICIO = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_RADICACION = '" & Me.txtBusFecFF.Text.Trim() & "' "
            End If

            If queryInicio <> queryInicioBase Then
                ds = cls.CrearDS(queryInicio & queryFinalBase)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            Else
                ds = cls.CrearDS(queryInicioBase)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCargar_Click(sender As Object, e As ImageClickEventArgs)
        Dim imgBtn As ImageButton = CType(sender, ImageButton)
        Dim row As GridViewRow = CType(imgBtn.NamingContainer, GridViewRow)
        Dim rowIndex As Integer = row.RowIndex

        If grdConfi.DataKeys.Count > rowIndex Then
            Dim secuencialObj = grdConfi.DataKeys(rowIndex).Value
            If secuencialObj IsNot Nothing AndAlso IsNumeric(secuencialObj) Then
                Dim secuencial As Integer = Convert.ToInt32(secuencialObj)
                Session("secuencial") = secuencial
                Response.Redirect("CargarManualRecursosHumanos.aspx")
            Else
                lblError.Text = "No se pudo recuperar el valor del secuencial."
            End If
        Else
            lblError.Text = "Índice de fila inválido."
        End If
    End Sub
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
            Dim content As ContentPlaceHolder = DirectCast(Page.FindControl("ContentPlaceHolder2"), ContentPlaceHolder)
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
                    If ctrl.ID.ToLower().StartsWith(prefijo.ToLower()) Then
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