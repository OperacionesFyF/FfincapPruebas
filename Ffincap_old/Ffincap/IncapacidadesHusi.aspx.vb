Imports Azure.Storage.Files.Shares
Public Class IncapacidadesHusi
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"

#End Region
    Private Sub ResetearTotalesContabilidad()
        totalCantidad = 0
        totalValor = 0
        totalValorCastigado = 0
        totalOtrosIngresos = 0
    End Sub

    Private totalCantidad As Integer = 0
    Private totalValor As Decimal = 0
    Private totalValorCastigado As Decimal = 0
    Private totalOtrosIngresos As Decimal = 0
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Not IsPostBack Then
                Dim numeroRadicado As String = Request.QueryString("numRadicado")
                Dim secKactus As String = Request.QueryString("secKactus")
                If String.IsNullOrEmpty(numeroRadicado) Then
                    numeroRadicado = Convert.ToString(Session("numRadicado"))
                End If
                If String.IsNullOrEmpty(secKactus) Then
                    secKactus = Convert.ToString(Session("SecKactus"))
                End If
                Session("numRadicado") = numeroRadicado
                Session("SecKactus") = secKactus
                If String.IsNullOrEmpty(numeroRadicado) AndAlso String.IsNullOrEmpty(secKactus) Then
                    reportarError("No se ha recibido el número de radicación ni el secuencial.")
                    Exit Sub
                End If
                sql = "SELECT NIT FROM empresas WHERE CODEMP ='" & Session("empresa") & "'"
                ds = cls.CrearDS(sql)
                If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    Me.hdfNitSesion.Value = ds.Tables(0).Rows(0).Item("NIT").ToString
                End If
                cargarDetalle()
                CargarContabilidad()
                VerificarValorAprobado()
                CargarHispagos()
                Dim totalAprobado As Decimal = 0
                Dim valorContabilidad As Decimal = 0
                Decimal.TryParse(txtValAprobado.Text.Replace(",", ""), totalAprobado)
                Decimal.TryParse(txtValorContabilida.Text.Replace(",", ""), valorContabilidad)
                panelPagosEps.Visible = (totalAprobado > 0 AndAlso valorContabilidad > 0)
            End If
        Catch ex As Exception
            Response.Write("Error en Page_Load: " & ex.Message)
        End Try
    End Sub


#Region "Acciones objetos"
#End Region
#Region "Funciones empleado"
    Private Sub cargarDetalle()
        Try
            Dim secKactus As String = Session("SecKactus")
            Dim numeroRadicado As String = Request.QueryString("numRadicado")
            If String.IsNullOrEmpty(secKactus) Then
                reportarError("No se recibió el secuencial de Kactus.")
                Exit Sub
            End If

            Dim sql As String = "
                SELECT 
                    MAX(h.EPS) AS EPS,
                    MAX(h.ANO_RECEPCION) AS ANO_RECEPCION,
                    MAX(h.NO_RADICACION) AS NO_RADICACION,
                    LEFT(h.SECUENCIAL_KACTUS, CHARINDEX('-', h.SECUENCIAL_KACTUS + '-') - 1) AS SECUENCIAL_KACTUS,
                    MAX(h.NO_IDENTIFICACION) AS NO_IDENTIFICACION,
                    MAX(h.APELLIDOS_NOMBRES) AS APELLIDOS_NOMBRES,
                    MIN(h.FECHA_INICIO_INCAPACIDAD) AS FECHA_INICIO_INCAPACIDAD,
                    MAX(h.FECHA_FIN_INCAPACIDAD) AS FECHA_FIN_INCAPACIDAD,
                    SUM(TRY_CAST(h.DIAS_INCAPACIDAD AS FLOAT)) AS DIAS_INCAPACIDAD,
                    SUM(TRY_CAST(h.VALOR_HUSI AS FLOAT)) AS VALOR_HUSI,
                    SUM(TRY_CAST(h.VALOR_AJUSTE AS FLOAT)) AS VALOR_AJUSTE,
                    SUM(TRY_CAST(h.DIAS_RECONOCIDOS AS FLOAT)) AS DIAS_RECONOCIDOS,
                    SUM(TRY_CAST(h.VALOR_APROBADO AS FLOAT)) AS VALOR_APROBADO,
                    MAX(h.RC_HUSI) AS RC_HUSI,
                    SUM(TRY_CAST(h.DIF_VALOR_EPS_HUSI AS FLOAT)) AS DIF_VALOR_EPS_HUSI,
                    SUM(TRY_CAST(h.VALOR_CONTABILIDAD AS FLOAT)) AS VALOR_CONTABILIDAD,
                    SUM(TRY_CAST(h.DIAS_CONTABILIDAD AS FLOAT)) AS DIAS_CONTABILIDAD,
                    MAX(h.ESTADO_FINAL_PROCESO) AS ESTADO_FINAL_PROCESO,
                    MAX(h.ESTADO_CARGUE_INICIAL) AS ESTADO_CARGUE_INICIAL,
                    MAX(h.FECHA_PAGO_CONTABILIZACIÓN) AS FECHA_PAGO_CONTABILIZACIÓN,
                    MAX(h.FECHA_ACUMULA) AS FECHA_ACUMULA,
                    MAX(h.ORIGEN) AS ORIGEN,
                    MAX(h.CONTINGENCIA) AS CONTINGENCIA,
                    MAX(h.OBSERVACIONES) AS OBSERVACIONES,
                    -- 🔹 TXTNUMINCEPS: prioridad TXTMEDTELCTO -> NO_RADICACION
                    COALESCE(
                        MAX(CASE WHEN r1.TXTMEDTELCTO = LEFT(h.SECUENCIAL_KACTUS, CHARINDEX('-', h.SECUENCIAL_KACTUS + '-') - 1) THEN r1.TXTNUMINCEPS END),
                        MAX(CASE WHEN r2.NO_RADICACION = h.NO_RADICACION THEN r2.TXTNUMINCEPS END)
                    ) AS TXTNUMINCEPS,
                    -- 🔹 ESTADO_INCAPACIDAD: prioridad TXTMEDTELCTO -> NO_RADICACION
                    COALESCE(
                        MAX(CASE WHEN r1.TXTMEDTELCTO = LEFT(h.SECUENCIAL_KACTUS, CHARINDEX('-', h.SECUENCIAL_KACTUS + '-') - 1) THEN r1.ESTADO_INCAPACIDAD END),
                        MAX(CASE WHEN r2.NO_RADICACION = h.NO_RADICACION THEN r2.ESTADO_INCAPACIDAD END)
                    ) AS ESTADO_INCAPACIDAD,
                    -- 🔹 PRORGA
                    COALESCE(
                        MAX(CASE WHEN r1.TXTMEDTELCTO = LEFT(h.SECUENCIAL_KACTUS, CHARINDEX('-', h.SECUENCIAL_KACTUS + '-') - 1) THEN r1.PRORGA END),
                        MAX(CASE WHEN r2.NO_RADICACION = h.NO_RADICACION THEN r2.PRORGA END)
                    ) AS PRORGA
                FROM " & database & "..HISTORIAL_HUSI h
                LEFT JOIN " & database & "..RADICACIONES r1
                    ON r1.TXTMEDTELCTO = LEFT(h.SECUENCIAL_KACTUS, CHARINDEX('-', h.SECUENCIAL_KACTUS + '-') - 1)
                    AND CAST(h.NO_IDENTIFICACION AS VARCHAR(50)) = CAST(r1.NUMERO_IDENTIFICACION AS VARCHAR(50))
                LEFT JOIN " & database & "..RADICACIONES r2
                    ON r2.NO_RADICACION = h.NO_RADICACION
                    AND CAST(h.NO_IDENTIFICACION AS VARCHAR(50)) = CAST(r2.NUMERO_IDENTIFICACION AS VARCHAR(50))
                WHERE h.SECUENCIAL_KACTUS LIKE '" & secKactus & "%'
                  AND h.NO_RADICACION LIKE '" & numeroRadicado & "'
                  AND COALESCE(
                        CASE WHEN r1.TXTMEDTELCTO IS NOT NULL THEN r1.ESTADO_INCAPACIDAD ELSE r2.ESTADO_INCAPACIDAD END,
                        0
                      ) NOT IN (6,8)
                GROUP BY LEFT(h.SECUENCIAL_KACTUS, CHARINDEX('-', h.SECUENCIAL_KACTUS + '-') - 1)
                ORDER BY 
                    CASE WHEN TRY_CAST(LEFT(h.SECUENCIAL_KACTUS, CHARINDEX('-', h.SECUENCIAL_KACTUS + '-') - 1) AS INT) IS NOT NULL THEN 0 ELSE 1 END,
                    SUM(TRY_CAST(h.DIAS_RECONOCIDOS AS FLOAT)) DESC"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontraron datos para el secuencial: " & secKactus)
                Exit Sub
            End If
            Dim firstRow As DataRow = ds.Tables(0).Rows(0)
            ' ======= Verificar si ESTADO_FINAL_PROCESO es "DP" =======
            Dim estadoFinalProceso As String = GetSafeString(firstRow("ESTADO_FINAL_PROCESO")).Trim().ToUpper()
            Dim esEstadoDP As Boolean = (estadoFinalProceso = "DP")
            ' ======= Asignar valores a los campos =======
            txtNumRadicado.Text = GetSafeString(firstRow("NO_RADICACION"))
            txtNumKactus.Text = GetSafeString(firstRow("SECUENCIAL_KACTUS"))
            txtEps.Text = GetSafeString(firstRow("EPS"))
            txtNumIdentificacion.Text = GetSafeString(firstRow("NO_IDENTIFICACION"))
            txtNombre.Text = GetSafeString(firstRow("APELLIDOS_NOMBRES"))
            txtAnoRecepcion.Text = GetSafeString(firstRow("ANO_RECEPCION"))
            txtFecInicia.Text = GetSafeDate(firstRow("FECHA_INICIO_INCAPACIDAD"))
            txtFecFinal.Text = GetSafeDate(firstRow("FECHA_FIN_INCAPACIDAD"))
            txtDiasInc.Text = GetSafeString(firstRow("DIAS_INCAPACIDAD"))
            txtNoIncapacidad.Text = GetSafeString(firstRow("TXTNUMINCEPS"))
            txtTipoIncapacidad.Text = GetSafeString(firstRow("PRORGA"))
            txtContingencia.Text = GetSafeString(firstRow("CONTINGENCIA"))
            txtValorContabilida.Text = GetSafeString(firstRow("VALOR_CONTABILIDAD"))
            Dim valorContabilidad As Integer = GetSafeInt(firstRow("VALOR_CONTABILIDAD"))
            Dim valorIncap As Integer = GetSafeInt(firstRow("VALOR_HUSI"))
            Dim valorAjuste As Integer = GetSafeInt(firstRow("VALOR_AJUSTE"))
            txtValorContab.Text = GetSafeString(firstRow("VALOR_CONTABILIDAD"))
            txtValIncap.Text = String.Format("{0:n0}", valorIncap)
            txtValAjuste.Text = String.Format("{0:n0}", valorAjuste)
            txtDiasRec.Text = GetSafeInt(firstRow("DIAS_RECONOCIDOS")).ToString()
            ' ======= Calcular total aprobado =======
            Dim totalAprobado As Integer = 0
            For Each row As DataRow In ds.Tables(0).Rows
                totalAprobado += GetSafeInt(row("VALOR_APROBADO"))
            Next
            txtValAprobado.Text = String.Format("{0:n0}", totalAprobado)
            txtTramiteHusi.Text = GetSafeString(firstRow("ESTADO_FINAL_PROCESO"))
            ' ======= Valor aplicar =======
            Dim valorAplicar As Integer = totalAprobado - valorContabilidad
            If valorAplicar < 0 Then
                valorAplicar = 0
            End If
            txtValorAplicar.Text = String.Format("{0:n0}", valorAplicar)
            If valorAplicar > 0 Then
                txtValorAplicar.BackColor = Drawing.Color.LightGreen
            ElseIf valorAplicar = 0 Then
                txtValorAplicar.BackColor = Drawing.Color.White
            End If
            Dim valorDiferenci As Integer = totalAprobado - valorContabilidad
            txtDifContabilidad.Text = String.Format("{0:n0}", valorDiferenci)
            txtObservacion.Text = GetSafeString(firstRow("OBSERVACIONES"))
            txtNumRadicado.Enabled = False
            txtNumIdentificacion.Enabled = False
            If (totalAprobado <= 0 OrElse valorContabilidad <= 0) Then
                panelPagosEps.Visible = False
            Else
                panelPagosEps.Visible = True
            End If
            ' ======= Otros radicados relacionados =======
            If ds.Tables(0).Rows.Count > 1 Then
                Dim otherRows As New DataTable()
                otherRows.Columns.Add("EPS", GetType(String))
                otherRows.Columns.Add("ANO_RECEPCION", GetType(String))
                otherRows.Columns.Add("NO_RADICACION", GetType(String))
                otherRows.Columns.Add("SECUENCIAL_KACTUS", GetType(String))
                otherRows.Columns.Add("DIAS_RECONOCIDOS", GetType(Integer))
                otherRows.Columns.Add("VALOR_APROBADO", GetType(Decimal))
                otherRows.Columns.Add("FECHA_PAGO_CONTABILIZACIÓN", GetType(String))
                otherRows.Columns.Add("RC_HUSI", GetType(String))
                otherRows.Columns.Add("DIF_VALOR_EPS_HUSI", GetType(Decimal))
                Dim totalDias As Integer = 0
                Dim totalAprobadoOtros As Decimal = 0
                Dim totalDif As Decimal = 0
                For Each row As DataRow In ds.Tables(0).Rows
                    Dim newRow As DataRow = otherRows.NewRow()
                    newRow("EPS") = GetSafeString(row("EPS"))
                    newRow("ANO_RECEPCION") = GetSafeString(row("ANO_RECEPCION"))
                    newRow("NO_RADICACION") = GetSafeString(row("NO_RADICACION"))
                    newRow("SECUENCIAL_KACTUS") = GetSafeString(row("SECUENCIAL_KACTUS"))
                    newRow("DIAS_RECONOCIDOS") = GetSafeInt(row("DIAS_RECONOCIDOS"))
                    newRow("VALOR_APROBADO") = GetSafeInt(row("VALOR_APROBADO"))
                    newRow("FECHA_PAGO_CONTABILIZACIÓN") = GetSafeString(row("FECHA_PAGO_CONTABILIZACIÓN"))
                    newRow("RC_HUSI") = GetSafeString(row("RC_HUSI"))
                    newRow("DIF_VALOR_EPS_HUSI") = GetSafeInt(row("DIF_VALOR_EPS_HUSI"))
                    totalDias += GetSafeInt(row("DIAS_RECONOCIDOS"))
                    totalAprobadoOtros += GetSafeInt(row("VALOR_APROBADO"))
                    totalDif += GetSafeInt(row("DIF_VALOR_EPS_HUSI"))
                    otherRows.Rows.Add(newRow)
                Next
                ViewState("TotalDias") = totalDias
                ViewState("TotalAprobado") = totalAprobadoOtros
                ViewState("TotalDif") = totalDif
                GridView1.DataSource = otherRows
                GridView1.DataBind()
                otrosRadicadosContainer.Visible = True
            Else
                GridView1.DataSource = Nothing
                GridView1.DataBind()
                otrosRadicadosContainer.Visible = False
            End If
            Dim origen As String = GetSafeString(firstRow("ORIGEN")).Trim().ToUpper()
            ' ======= SI ESTADO_FINAL_PROCESO = "DP", NO consultar CONTABILIDAD =======
            ' Cuando es DP, mantener valores de HISTORIAL_HUSI (ya están asignados arriba)
            If Not esEstadoDP Then
                If origen = "EXCEL" Then
                    txtValIncap.Text = 0
                Else
                    Dim sqlAjuste As String =
                        "SELECT SUM(CAST(VALOR AS FLOAT)) AS Total_Excel " &
                        "FROM CONTABILIDAD " &
                        "WHERE SECUENCIAL_INCAPACIDAD = '" & secKactus & "' OR NUMERO_INCAPACIDAD ='" & secKactus & "'" &
                        "AND (CONCEPTO = '223' OR CONCEPTO = '224' OR CONCEPTO = '225')"
                    Dim dsAjuste As DataSet = cls.CrearDS(sqlAjuste)
                    Dim totalAjuste As Decimal = 0
                    If dsAjuste IsNot Nothing AndAlso dsAjuste.Tables.Count > 0 AndAlso dsAjuste.Tables(0).Rows.Count > 0 Then
                        totalAjuste = GetSafeDecimal(dsAjuste.Tables(0).Rows(0)("Total_Excel"))
                    End If
                    txtValAjuste.Text = String.Format("{0:n0}", totalAjuste)
                    Dim sqlContab As String =
                            "SELECT SUM(CAST(VALOR AS FLOAT)) AS Total_Excel " &
                            "FROM CONTABILIDAD " &
                            "WHERE SECUENCIAL_INCAPACIDAD = '" & secKactus & "' OR NUMERO_INCAPACIDAD ='" & secKactus & "'" &
                            "AND (CONCEPTO = '23' OR CONCEPTO = '24' OR CONCEPTO = '25')"
                    Dim dsContab As DataSet = cls.CrearDS(sqlContab)
                    Dim totalContab As Decimal = 0
                    If dsContab IsNot Nothing AndAlso dsContab.Tables.Count > 0 AndAlso dsContab.Tables(0).Rows.Count > 0 Then
                        totalContab = GetSafeDecimal(dsContab.Tables(0).Rows(0)("Total_Excel"))
                    End If
                    txtValorContab.Text = String.Format("{0:n0}", totalContab)
                End If
            End If
        Catch ex As Exception
            reportarError("Error en cargarDetalle: " & ex.Message)
        End Try
    End Sub
    Private Function GetSafeDecimal(value As Object) As Decimal
        If value Is Nothing OrElse IsDBNull(value) Then
            Return 0D
        End If
        Dim result As Decimal
        If Decimal.TryParse(value.ToString(), result) Then
            Return result
        End If
        Return 0D
    End Function
    Protected Sub GridView1_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles GridView1.RowDataBound
        If e.Row.RowType = DataControlRowType.Footer Then
            e.Row.Cells(3).Text = "TOTALES:"
            e.Row.Cells(4).Text = ViewState("TotalDias").ToString()
            e.Row.Cells(5).Text = String.Format("{0:n0}", ViewState("TotalAprobado"))
            e.Row.Cells(8).Text = String.Format("{0:n0}", ViewState("TotalDif"))
        End If
    End Sub
    Private Sub LimpiarControles()
        txtNumRadicado.Text = ""
        txtNumKactus.Text = ""
        txtEps.Text = ""
        txtNumIdentificacion.Text = ""
        txtNombre.Text = ""
        txtAnoRecepcion.Text = ""
        txtFecInicia.Text = ""
        txtFecFinal.Text = ""
        txtDiasInc.Text = ""
        txtNoIncapacidad.Text = ""
        txtTipoIncapacidad.Text = ""
        txtContingencia.Text = ""
        txtValIncap.Text = ""
        txtValAjuste.Text = ""
        txtDiasRec.Text = ""
        txtValAprobado.Text = ""
        txtTramiteHusi.Text = ""
        txtObservacion.Text = ""
    End Sub
    Private Sub CargarContabilidad()
        Try
            Dim secKactus As String = Session("SecKactus")
            Dim sql As String = "SELECT * FROM CONTABILIDAD " &
                        "WHERE SECUENCIAL_INCAPACIDAD = '" & secKactus & "' " &
                        "   OR NUMERO_INCAPACIDAD = '" & secKactus & "' " &
                        "ORDER BY FECHA_ACUMULA ASC"
            Dim ds As DataSet = cls.CrearDS(sql)

            ResetearTotalesContabilidad()

            gvContabilidad.DataSource = ds
            gvContabilidad.DataBind()
        Catch ex As Exception
            reportarError("Error en CargarContabilidad: " & ex.Message)
        End Try
    End Sub
    Protected Sub gvContabilidad_RowCommand(sender As Object, e As GridViewCommandEventArgs)
        If e.CommandName <> "Cerrar" AndAlso
       e.CommandName <> "Cierre2024" AndAlso
       e.CommandName <> "CXCParcial" AndAlso
       e.CommandName <> "OtrosIngresos" Then Exit Sub

        Try
            Dim rowIndex As Integer = Convert.ToInt32(e.CommandArgument)
            Dim gv As GridView = CType(sender, GridView)

            ' ===== Leer DataKeys de la fila =====
            Dim secuencial As String = gv.DataKeys(rowIndex).Values("SECUENCIAL_INCAPACIDAD").ToString().Trim()
            Dim concepto As String = gv.DataKeys(rowIndex).Values("CONCEPTO").ToString().Trim()
            Dim origen As String = gv.DataKeys(rowIndex).Values("ORIGEN").ToString().Trim()
            Dim faltante As Decimal = GetSafeDecimal(gv.DataKeys(rowIndex).Values("FALTANTE"))
            Dim valorContab As Decimal = GetSafeDecimal(gv.DataKeys(rowIndex).Values("VALOR"))
            Dim estadoActual As String = gv.DataKeys(rowIndex).Values("ESTADO_PROCESO_INICIAL").ToString().Trim().ToUpper()
            Dim otrosIngresosActual As Decimal = GetSafeDecimal(gv.DataKeys(rowIndex).Values("OTROS_INGRESOS"))
            Dim numRadicado As String = Convert.ToString(Session("numRadicado")).Trim()

            ' ===== Leer FECHA_ACUMULA =====
            Dim fechaAcumula As DateTime
            DateTime.TryParse(gv.DataKeys(rowIndex).Values("FECHA_ACUMULA").ToString(), fechaAcumula)
            Dim fechaAcumulaStr As String = fechaAcumula.ToString("yyyy-MM-dd")

            ' ===== Validación solo para Cierre 2024: debe ser ORIGEN = "EXCEL" =====
            If e.CommandName = "Cierre2024" AndAlso origen.Trim().ToUpper() <> "EXCEL" Then
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
            "alert('La acción Cierre periodo 2024 solo aplica a registros con ORIGEN = EXCEL.');", True)
                Exit Sub
            End If

            ' ===== Validación previa para Otros Ingresos =====
            If e.CommandName = "OtrosIngresos" Then
                If otrosIngresosActual > 0 OrElse
               (estadoActual = "PAGADA" AndAlso faltante = 0) Then
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                "alert('Este registro ya tiene aplicado OTROS INGRESOS o ya está PAGADA sin CXC pendiente.');", True)
                    Exit Sub
                End If
            End If

            ' ===== Definir nuevo estado según el botón presionado =====
            Dim nuevoEstado As String = ""
            Dim guardarEnValorCerrado As Boolean = False
            Dim guardarEnFaltante As Boolean = False
            Dim esOtrosIngresos As Boolean = (e.CommandName = "OtrosIngresos")

            Select Case e.CommandName
                Case "Cerrar"          ' CASTIGAR
                    nuevoEstado = "CASTIGADA"
                    guardarEnValorCerrado = True
                Case "Cierre2024"      ' CIERRE PERIODO 2024 (solo EXCEL)
                    nuevoEstado = "Cierre periodo 2024"
                    guardarEnValorCerrado = True
                Case "CXCParcial"      ' CXC PARCIAL
                    nuevoEstado = "CXC PARCIAL"
                    guardarEnFaltante = True
                Case "OtrosIngresos"   ' OTROS INGRESOS
                    nuevoEstado = ""   ' se calcula abajo
            End Select
            ' ===== VALOR A CERRAR =====
            ' Castigar   = VALOR completo (comportamiento actual)
            ' Cierre2024 = VALOR_APROBADO (pagado EPS) - VALOR, con signo
            Dim valorACerrar As Decimal = valorContab

            If e.CommandName = "Cierre2024" Then
                Dim sqlApr As String =
        "SELECT ISNULL(SUM(TRY_CAST(VALOR_APROBADO AS FLOAT)), 0) AS Aprobado " &
        "FROM HISTORIAL_HUSI " &
        "WHERE LEFT(SECUENCIAL_KACTUS, CHARINDEX('-', SECUENCIAL_KACTUS + '-') - 1) = '" & secuencial & "' " &
        "  AND NO_RADICACION = '" & numRadicado & "'"
                Dim dsApr As DataSet = cls.CrearDS(sqlApr)
                Dim aprobado As Decimal = 0
                If dsApr IsNot Nothing AndAlso dsApr.Tables.Count > 0 AndAlso dsApr.Tables(0).Rows.Count > 0 Then
                    aprobado = GetSafeDecimal(dsApr.Tables(0).Rows(0)("Aprobado"))
                End If
                valorACerrar = aprobado - valorContab
            End If

            ' ============================================================
            ' ===== LÓGICA ESPECIAL PARA OTROS INGRESOS ==================
            ' ============================================================
            Dim valorPagoAplicado As Decimal = 0
            Dim nuevoCXC As Decimal = faltante
            Dim nuevoOtrosIngresos As Decimal = otrosIngresosActual

            If esOtrosIngresos Then
                ' 1. Obtener el numrad de la radicación
                Dim sqlNumrad As String =
                "SELECT TOP 1 numrad FROM RADICACIONES " &
                "WHERE no_radicacion = '" & numRadicado & "' " &
                "  AND nit = '" & hdfNitSesion.Value & "'"
                Dim dsNumrad As DataSet = cls.CrearDS(sqlNumrad)
                Dim numrad As Long = 0
                If dsNumrad IsNot Nothing AndAlso dsNumrad.Tables.Count > 0 AndAlso dsNumrad.Tables(0).Rows.Count > 0 Then
                    numrad = Convert.ToInt64(dsNumrad.Tables(0).Rows(0)("numrad"))
                End If

                If numrad = 0 Then
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                "alert('No se encontró la radicación en la tabla RADICACIONES.');", True)
                    Exit Sub
                End If

                ' 2. Buscar el pago en HISPAGOS cuyo NUMCOMPAG esté en CARTERA.RECIBO_CAJA
                Dim sqlPago As String =
                "SELECT TOP 1 h.VALAPR, h.NUMCOMPAG, h.FECPAG " &
                "FROM HISPAGOS h " &
                "INNER JOIN CARTERA c ON c.RECIBO_CAJA = TRY_CAST(h.NUMCOMPAG AS INT) " &
                "WHERE h.NUMRAD = " & numrad & " " &
                "  AND h.VALAPR > 0 " &
                "ORDER BY h.FECPAG ASC"

                Dim dsPago As DataSet = cls.CrearDS(sqlPago)
                If dsPago Is Nothing OrElse dsPago.Tables.Count = 0 OrElse dsPago.Tables(0).Rows.Count = 0 Then
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
                "alert('No se encontró un pago en CARTERA para aplicar OTROS INGRESOS.');", True)
                    Exit Sub
                End If

                valorPagoAplicado = GetSafeDecimal(dsPago.Tables(0).Rows(0)("VALAPR"))

                ' 3. Calcular resultado
                Dim resultado As Decimal = valorPagoAplicado - faltante

                ' 4. Aplicar reglas
                If resultado > 0 Then
                    nuevoEstado = "PAGADA"
                    nuevoCXC = 0
                    nuevoOtrosIngresos = resultado
                ElseIf resultado = 0 Then
                    nuevoEstado = "PAGADA"
                    nuevoCXC = 0
                    nuevoOtrosIngresos = 0
                Else
                    Dim valorAbs As Decimal = Math.Abs(resultado)
                    If valorAbs < 100000 Then
                        nuevoEstado = "PAGADA"
                        nuevoCXC = 0
                        nuevoOtrosIngresos = 0
                    Else
                        nuevoEstado = "CXC PARCIAL"
                        nuevoCXC = valorAbs
                        nuevoOtrosIngresos = 0
                    End If
                End If
            End If

            ' ===== Construir la parte del SET según la acción =====
            Dim setValorCerrado As String = ""
            Dim setFaltante As String = ""
            Dim setOtrosIngresos As String = ""

            If guardarEnValorCerrado Then
                setValorCerrado = ", VALOR_CERRADO = " & valorACerrar.ToString(System.Globalization.CultureInfo.InvariantCulture) & " "
                setFaltante = ", FALTANTE = 0 "
            End If

            If guardarEnFaltante Then
                setFaltante = ", FALTANTE = " & valorContab.ToString(System.Globalization.CultureInfo.InvariantCulture) & " "
                setValorCerrado = ", VALOR_CERRADO = 0 "
            End If

            If esOtrosIngresos Then
                setValorCerrado = ", VALOR_CERRADO = 0 "
                setFaltante = ", FALTANTE = " & nuevoCXC.ToString(System.Globalization.CultureInfo.InvariantCulture) & " "
                setOtrosIngresos = ", OTROS_INGRESOS = " & nuevoOtrosIngresos.ToString(System.Globalization.CultureInfo.InvariantCulture) & " "
            End If

            ' ===== 1. Actualizar CONTABILIDAD =====
            Dim sqlUpdateContab As String =
        "UPDATE CONTABILIDAD SET " &
        "   ESTADO_PROCESO_INICIAL = '" & nuevoEstado.Replace("'", "''") & "', " &
        "   ANTICIPO = 0, " &
        "   MAYOR = 0 " &
        setValorCerrado &
        setFaltante &
        setOtrosIngresos &
        "WHERE SECUENCIAL_INCAPACIDAD = '" & secuencial & "' " &
        "  AND CONCEPTO = '" & concepto & "' " &
        "  AND ORIGEN = '" & origen & "' " &
        "  AND CAST(FECHA_ACUMULA AS DATE) = '" & fechaAcumulaStr & "'"

            Dim filasContab As Short = cls.Ejecutar(sqlUpdateContab)

            If filasContab = 0 Then
                reportarError("No se actualizó ningún registro en CONTABILIDAD. " &
              "Sec=" & secuencial & " Concepto=" & concepto &
              " Origen=" & origen & " Fecha=" & fechaAcumulaStr)
                Exit Sub
            End If

            ' ===== 2. Actualizar HISTORIAL_HUSI si aplica =====
            Dim filasHistorial As Short = 0
            Dim totalCXC As Decimal = 0

            If guardarEnValorCerrado OrElse esOtrosIngresos Then

                ' Suma de faltantes restantes (solo CXC activos)
                Dim sqlSumaCXC As String =
            "SELECT ISNULL(SUM(ISNULL(FALTANTE, 0)), 0) AS TotalCXC " &
            "FROM CONTABILIDAD " &
            "WHERE SECUENCIAL_INCAPACIDAD = '" & secuencial & "' " &
            "  AND (ESTADO_PROCESO_INICIAL IS NULL " &
            "       OR ESTADO_PROCESO_INICIAL NOT IN ('CASTIGADA','Cierre periodo 2024','Registró contemplado cierre 2024','CXC PARCIAL'))"

                Dim dsSuma As DataSet = cls.CrearDS(sqlSumaCXC)
                If dsSuma IsNot Nothing AndAlso dsSuma.Tables.Count > 0 AndAlso dsSuma.Tables(0).Rows.Count > 0 Then
                    totalCXC = GetSafeDecimal(dsSuma.Tables(0).Rows(0)("TotalCXC"))
                End If

                ' Si la suma de CXC restante < 100.000 → marcar los pendientes como PAGADA
                If totalCXC < 100000 Then
                    Dim sqlUpdatePagada As String =
                "UPDATE CONTABILIDAD SET ESTADO_PROCESO_INICIAL = 'PAGADA' " &
                "WHERE SECUENCIAL_INCAPACIDAD = '" & secuencial & "' " &
                "  AND (ESTADO_PROCESO_INICIAL IS NULL " &
                "       OR ESTADO_PROCESO_INICIAL NOT IN ('CASTIGADA','Cierre periodo 2024','Registró contemplado cierre 2024','CXC PARCIAL'))"
                    cls.Ejecutar(sqlUpdatePagada)
                End If

                ' Actualizar HISTORIAL_HUSI (DIF_VALOR_EPS_HUSI)
                Dim sqlHistorial As String =
            "SELECT TOP 1 DIF_VALOR_EPS_HUSI " &
            "FROM HISTORIAL_HUSI " &
            "WHERE LEFT(SECUENCIAL_KACTUS, CHARINDEX('-', SECUENCIAL_KACTUS + '-') - 1) = '" & secuencial & "' " &
            "  AND NO_RADICACION = '" & numRadicado & "'"

                Dim dsHistorial As DataSet = cls.CrearDS(sqlHistorial)
                Dim difValorEpsHusi As Decimal = 0
                If dsHistorial IsNot Nothing AndAlso dsHistorial.Tables.Count > 0 AndAlso dsHistorial.Tables(0).Rows.Count > 0 Then
                    difValorEpsHusi = GetSafeDecimal(dsHistorial.Tables(0).Rows(0)("DIF_VALOR_EPS_HUSI"))
                End If

                ' Determinar el incremento según la acción
                ' OJO: revisar según lo que esperes en DIF_VALOR_EPS_HUSI tras el Cierre 2024
                Dim incremento As Decimal = 0
                If esOtrosIngresos Then
                    incremento = valorPagoAplicado
                Else
                    incremento = faltante
                End If

                Dim nuevoDifValorEpsHusi As Decimal = difValorEpsHusi + incremento

                Dim sqlUpdateHistorial As String =
            "UPDATE HISTORIAL_HUSI SET " &
            "   DIF_VALOR_EPS_HUSI = " & nuevoDifValorEpsHusi.ToString(System.Globalization.CultureInfo.InvariantCulture) & ", " &
            "   VALOR_DIFERENCIA_EPS_CONTABILIDAD = " & nuevoDifValorEpsHusi.ToString(System.Globalization.CultureInfo.InvariantCulture) & ", " &
            "   FECHA_CASTIGO = GETDATE() " &
            "WHERE LEFT(SECUENCIAL_KACTUS, CHARINDEX('-', SECUENCIAL_KACTUS + '-') - 1) = '" & secuencial & "' " &
            "  AND NO_RADICACION = '" & numRadicado & "'"

                filasHistorial = cls.Ejecutar(sqlUpdateHistorial)

            End If

            ' ===== 3. Recargar datos =====
            CargarContabilidad()
            cargarDetalle()

            ' ===== 4. Mensaje final =====
            Dim mensaje As String = ""

            If esOtrosIngresos Then
                mensaje = "OTROS INGRESOS aplicados. " &
                      "Pago aplicado: " & valorPagoAplicado.ToString("N0") & ". " &
                      "Estado: " & nuevoEstado & ". " &
                      "CXC: " & nuevoCXC.ToString("N0") & "."
                If nuevoOtrosIngresos > 0 Then
                    mensaje &= " Sobrante registrado en OTROS INGRESOS: " & nuevoOtrosIngresos.ToString("N0") & "."
                End If
            Else
                mensaje = "Registro procesado como '" & nuevoEstado & "'." &
                      " Filas CONTABILIDAD: " & filasContab & "."
                If guardarEnValorCerrado Then
                    mensaje &= " VALOR_CERRADO = " & valorACerrar.ToString("N0") & "."
                    If totalCXC < 100000 Then
                        mensaje &= " Los registros restantes pasaron a PAGADA (CXC restante: " & totalCXC.ToString("N0") & ")."
                    End If
                End If
                If guardarEnFaltante Then
                    mensaje &= " FALTANTE = " & valorContab.ToString("N0") & "."
                End If
            End If

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert",
        "alert('" & mensaje.Replace("'", "\'") & "');", True)

        Catch ex As Exception
            reportarError("Error al cerrar el registro: " & ex.Message)
        End Try
    End Sub
    Protected Function EsOrigenExcel(origen As Object) As Boolean
        If origen Is Nothing OrElse IsDBNull(origen) Then Return False
        Return origen.ToString().Trim().ToUpper() = "EXCEL"
    End Function
    Private Sub CargarHispagos()
        Try
            Dim secuencialKactus As String = Session("numRadicado")
            Dim noRadicacion As String = txtNumRadicado.Text
            Dim sqlRadicaciones As String = ""
            If Not String.IsNullOrEmpty(noRadicacion) Then
                sqlRadicaciones = "SELECT numrad FROM RADICACIONES WHERE no_radicacion = '" & noRadicacion & "' AND ESTADO_INCAPACIDAD NOT IN (6, 8) AND nit='" & hdfNitSesion.Value & "'"
            ElseIf Not String.IsNullOrEmpty(secuencialKactus) Then
                sqlRadicaciones = "SELECT numrad FROM RADICACIONES WHERE txtmedtelcto = '" & secuencialKactus & "' AND ESTADO_INCAPACIDAD NOT IN (6, 8) AND nit='" & hdfNitSesion.Value & "'"
            Else
                reportarError("No se ha recibido el número de radicación ni el secuencial.")
                Exit Sub
            End If
            Dim dsRadicaciones As DataSet = cls.CrearDS(sqlRadicaciones)
            If dsRadicaciones IsNot Nothing AndAlso dsRadicaciones.Tables.Count > 0 AndAlso dsRadicaciones.Tables(0).Rows.Count > 0 Then
                Dim numrad As String = dsRadicaciones.Tables(0).Rows(0)("numrad").ToString()
                Dim sqlRtaEps As String = "SELECT * FROM HISPAGOS WHERE numrad = '" & numrad & "'"
                Dim dsRtaEps As DataSet = cls.CrearDS(sqlRtaEps)
                ' Si no hay datos en HISPAGOS o valapr = 0, buscar en RTAEPS
                If dsRtaEps IsNot Nothing AndAlso dsRtaEps.Tables.Count > 0 AndAlso dsRtaEps.Tables(0).Rows.Count > 0 Then
                    Dim valAprobado As Decimal = 0
                    If Not IsDBNull(dsRtaEps.Tables(0).Rows(0)("valapr")) Then
                        valAprobado = Convert.ToDecimal(dsRtaEps.Tables(0).Rows(0)("valapr"))
                    End If
                    If valAprobado = 0 Then
                        sqlRtaEps = "SELECT * FROM RTAEPS WHERE numrad = '" & numrad & "'"
                        dsRtaEps = cls.CrearDS(sqlRtaEps)
                    End If
                Else
                    ' Si no hay registros en HISPAGOS, buscar en RTAEPS
                    sqlRtaEps = "SELECT * FROM RTAEPS WHERE numrad = '" & numrad & "'"
                    dsRtaEps = cls.CrearDS(sqlRtaEps)
                End If

                ' Vincular datos al GridView
                If dsRtaEps IsNot Nothing AndAlso dsRtaEps.Tables.Count > 0 Then
                    gvhispagos.DataSource = dsRtaEps.Tables(0)
                    gvhispagos.DataBind()
                End If
            Else
                ' Si no encuentra por NO_RADICACION ni por txtmedtelcto, intentar buscar por ambos
                If Not String.IsNullOrEmpty(secuencialKactus) Then
                    sqlRadicaciones = "SELECT numrad FROM RADICACIONES WHERE (no_radicacion = '" & secuencialKactus & "' OR txtmedtelcto = '" & secuencialKactus & "') AND ESTADO_INCAPACIDAD NOT IN (6, 8)"
                    dsRadicaciones = cls.CrearDS(sqlRadicaciones)

                    If dsRadicaciones IsNot Nothing AndAlso dsRadicaciones.Tables.Count > 0 AndAlso dsRadicaciones.Tables(0).Rows.Count > 0 Then
                        Dim numrad As String = dsRadicaciones.Tables(0).Rows(0)("numrad").ToString()

                        Dim sqlRtaEps As String = "SELECT * FROM HISPAGOS WHERE numrad = '" & numrad & "'"
                        Dim dsRtaEps As DataSet = cls.CrearDS(sqlRtaEps)

                        If dsRtaEps IsNot Nothing AndAlso dsRtaEps.Tables.Count > 0 AndAlso dsRtaEps.Tables(0).Rows.Count > 0 Then
                            Dim valAprobado As Decimal = 0
                            If Not IsDBNull(dsRtaEps.Tables(0).Rows(0)("valapr")) Then
                                valAprobado = Convert.ToDecimal(dsRtaEps.Tables(0).Rows(0)("valapr"))
                            End If

                            If valAprobado = 0 Then
                                sqlRtaEps = "SELECT * FROM RTAEPS WHERE numrad = '" & numrad & "'"
                                dsRtaEps = cls.CrearDS(sqlRtaEps)
                            End If
                        Else
                            sqlRtaEps = "SELECT * FROM RTAEPS WHERE numrad = '" & numrad & "'"
                            dsRtaEps = cls.CrearDS(sqlRtaEps)
                        End If

                        If dsRtaEps IsNot Nothing AndAlso dsRtaEps.Tables.Count > 0 Then
                            gvhispagos.DataSource = dsRtaEps.Tables(0)
                            gvhispagos.DataBind()
                        End If
                    Else
                        reportarError("No se encontró el registro en RADICACIONES con el identificador: " & secuencialKactus)
                    End If
                End If
            End If

        Catch ex As Exception
            reportarError("Error al cargar datos de pagos: " & ex.Message)
        End Try
    End Sub
    Private Sub VerificarValorAprobado()
        Dim valorIncapacidad As Decimal
        Dim valorAprobado As Decimal

        Dim textoIncapacidad = txtValIncap.Text.Replace("$", "").Trim()
        Dim textoAprobado = txtValAprobado.Text.Replace("$", "").Trim()

        If Decimal.TryParse(textoIncapacidad, valorIncapacidad) AndAlso
       Decimal.TryParse(textoAprobado, valorAprobado) Then

            If valorAprobado < (valorIncapacidad / 2) Then
                txtValAprobado.ForeColor = Drawing.Color.Red
            Else
                txtValAprobado.ForeColor = Drawing.Color.Black
            End If
        End If
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Response.Redirect(Request.UrlReferrer.ToString())
        Catch ex As Exception
            reportarError("No se pudo regresar a la página anterior: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnDescargarPDF_Click(sender As Object, e As EventArgs)
        Try
            Dim nit As String = Me.hdfNitSesion.Value
            Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
            Dim numRadicado As String = Me.txtNumRadicado.Text & ".pdf"
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)
            If fileClient.Exists() Then
                Dim downloadResponse = fileClient.Download()
                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", "attachment; filename=" & numRadicado)
                Using stream As IO.Stream = downloadResponse.Value.Content
                    stream.CopyTo(Response.OutputStream)
                End Using
                Response.Flush()
                Response.End()
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('El archivo PDF no se encontró en Azure0');", True)
            End If
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Ocurrió un error al descargar el PDF: " & ex.Message.Replace("'", "\'") & "');", True)
        End Try
    End Sub



    Protected Sub gvContabilidad_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles gvContabilidad.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            ' ===== Acumuladores para el footer =====
            totalCantidad += Convert.ToInt32(DataBinder.Eval(e.Row.DataItem, "CANTIDAD"))
            totalValor += Convert.ToDecimal(DataBinder.Eval(e.Row.DataItem, "VALOR"))
            totalValorCastigado += GetSafeDecimal(DataBinder.Eval(e.Row.DataItem, "VALOR_CERRADO"))
            totalOtrosIngresos += GetSafeDecimal(DataBinder.Eval(e.Row.DataItem, "OTROS_INGRESOS"))

            ' ===== Datos de la fila =====
            Dim estado As String = DataBinder.Eval(e.Row.DataItem, "ESTADO_PROCESO_INICIAL").ToString().Trim().ToUpper()
            Dim origen As String = DataBinder.Eval(e.Row.DataItem, "ORIGEN").ToString().Trim().ToUpper()
            Dim esOrigenExcel As Boolean = (origen = "EXCEL")

            ' ===== Saber si es un estado de cierre/procesado =====
            Dim esCerrado As Boolean = (estado = "CASTIGADA" OrElse
                                estado = "CIERRE PERIODO 2024" OrElse
                                estado = "REGISTRÓ CONTEMPLADO CIERRE 2024" OrElse
                                estado = "CXC PARCIAL")

            ' ===== Colorear la celda del estado =====
            Dim indexEstado As Integer = -1
            For i As Integer = 0 To gvContabilidad.Columns.Count - 1
                If gvContabilidad.Columns(i).HeaderText.ToUpper() = "ESTADO" Then
                    indexEstado = i
                    Exit For
                End If
            Next

            If indexEstado >= 0 Then
                Dim colorFondo As String = ""
                Select Case estado
                    Case "PAGADA"
                        colorFondo = "#90EE90"
                    Case "CXC"
                        colorFondo = "#F08080"
                    Case "CXC PARCIAL"
                        colorFondo = "#87CEFA"
                    Case "CASTIGADA", "CIERRE PERIODO 2024", "REGISTRÓ CONTEMPLADO CIERRE 2024"
                        colorFondo = "#F0E68C"
                    Case Else
                        colorFondo = "#DCDCDC"
                End Select
                e.Row.Cells(indexEstado).Attributes("style") =
            $"background-color:{colorFondo}; color:black; font-weight:bold; text-align:center; border-radius:20px; padding:4px 8px; border:1px solid #ccc;"
            End If

            ' ===== Mostrar VALOR_CERRADO solo si está en estado de cierre (excluye CXC PARCIAL) =====
            Dim indexValorCastigado As Integer = -1
            For i As Integer = 0 To gvContabilidad.Columns.Count - 1
                If gvContabilidad.Columns(i).HeaderText.ToUpper() = "VALOR CERRADO" Then
                    indexValorCastigado = i
                    Exit For
                End If
            Next

            If indexValorCastigado >= 0 Then
                If esCerrado AndAlso estado <> "CXC PARCIAL" Then
                    Dim valorCastigado As Decimal = GetSafeDecimal(DataBinder.Eval(e.Row.DataItem, "VALOR_CERRADO"))
                    e.Row.Cells(indexValorCastigado).Text = String.Format("{0:N0}", valorCastigado)
                    e.Row.Cells(indexValorCastigado).Attributes("style") =
                "background-color:#F0E68C; color:#000; font-weight:bold; text-align:center;"
                Else
                    e.Row.Cells(indexValorCastigado).Text = ""
                End If
            End If

            ' ===== Mostrar OTROS_INGRESOS =====
            Dim indexOtrosIngresos As Integer = -1
            For i As Integer = 0 To gvContabilidad.Columns.Count - 1
                If gvContabilidad.Columns(i).HeaderText.ToUpper() = "OTROS INGRESOS" Then
                    indexOtrosIngresos = i
                    Exit For
                End If
            Next

            If indexOtrosIngresos >= 0 Then
                Dim valOtros As Decimal = GetSafeDecimal(DataBinder.Eval(e.Row.DataItem, "OTROS_INGRESOS"))
                If valOtros > 0 Then
                    e.Row.Cells(indexOtrosIngresos).Text = String.Format("{0:N0}", valOtros)
                    e.Row.Cells(indexOtrosIngresos).Attributes("style") =
                "background-color:#27ae60; color:white; font-weight:bold; text-align:center;"
                Else
                    e.Row.Cells(indexOtrosIngresos).Text = ""
                End If
            End If

            ' ===== Mostrar/Ocultar botón Cierre 2024 =====
            Dim btnCierre2024 As LinkButton = TryCast(e.Row.FindControl("btnCierre2024"), LinkButton)
            If btnCierre2024 IsNot Nothing Then
                btnCierre2024.Visible = esOrigenExcel
            End If

        ElseIf e.Row.RowType = DataControlRowType.Footer Then
            e.Row.Cells(2).Text = "TOTALES:"
            e.Row.Cells(3).Text = totalCantidad.ToString()
            e.Row.Cells(4).Text = String.Format("{0:N0}", totalValor)

            ' Sumar el total de VALOR_CERRADO en el footer
            Dim indexValorCastigado As Integer = -1
            For i As Integer = 0 To gvContabilidad.Columns.Count - 1
                If gvContabilidad.Columns(i).HeaderText.ToUpper() = "VALOR CERRADO" Then
                    indexValorCastigado = i
                    Exit For
                End If
            Next

            If indexValorCastigado >= 0 Then
                e.Row.Cells(indexValorCastigado).Text = String.Format("{0:N0}", totalValorCastigado)
            End If

            ' Sumar el total de OTROS_INGRESOS en el footer
            Dim indexOtrosIngresos As Integer = -1
            For i As Integer = 0 To gvContabilidad.Columns.Count - 1
                If gvContabilidad.Columns(i).HeaderText.ToUpper() = "OTROS INGRESOS" Then
                    indexOtrosIngresos = i
                    Exit For
                End If
            Next

            If indexOtrosIngresos >= 0 Then
                e.Row.Cells(indexOtrosIngresos).Text = String.Format("{0:N0}", totalOtrosIngresos)
            End If

            e.Row.Font.Bold = True
        End If
    End Sub

    Private Function GetSafeString(obj As Object) As String
        If obj Is Nothing OrElse IsDBNull(obj) Then Return String.Empty
        Return obj.ToString()
    End Function
    Private Function GetSafeInt(value As Object) As Integer
        Try
            If value Is Nothing OrElse IsDBNull(value) Then
                Return 0
            End If
            Dim strValue As String = value.ToString().Trim()
            If strValue.Contains(".") OrElse strValue.Contains(",") Then
                Dim decValue As Decimal
                Decimal.TryParse(strValue, Globalization.NumberStyles.Any, Globalization.CultureInfo.InvariantCulture, decValue)
                Return CInt(Math.Truncate(decValue))
            End If
            Return Convert.ToInt32(strValue)
        Catch
            Return 0
        End Try
    End Function




    Private Function GetSafeDate(obj As Object) As String
        If obj Is Nothing OrElse IsDBNull(obj) Then Return ""
        Dim dt As Date
        If Date.TryParse(obj.ToString(), dt) Then
            Return dt.ToString("yyyy-MM-dd")
        Else
            Return ""
        End If
    End Function
#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim content As Control = Page.FindControl("ContentPlaceHolder2")
            If content IsNot Nothing Then
                ProcesarControles(content)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub ProcesarControles(parent As Control)
        For Each ctrl As Control In parent.Controls
            If TypeOf ctrl Is GridView Then
                Dim gv As GridView = CType(ctrl, GridView)
                For Each fila As GridViewRow In gv.Rows
                    For Each cell As TableCell In fila.Cells
                        ProcesarControles(cell)
                    Next
                Next
            Else
                OcultarSiCorresponde(ctrl)
                If ctrl.HasControls() Then
                    ProcesarControles(ctrl)
                End If
            End If
        Next
    End Sub

    Private Sub OcultarSiCorresponde(objetos As Control)
        Dim ocultar As Boolean = False
        If Not objetos.ID Is Nothing Then
            Dim prefix As String = objetos.ID.ToString()
            If prefix.Length >= 3 Then
                prefix = prefix.Substring(0, 3)
            ElseIf prefix.Length >= 2 Then
                prefix = prefix.Substring(0, 2)
            Else
                prefix = ""
            End If
            If prefix = "lbl" OrElse prefix = "txt" OrElse prefix = "img" OrElse prefix = "tbl" OrElse prefix = "btn" OrElse prefix = "ddl" OrElse prefix = "mvi" Then
                ocultar = True
            ElseIf prefix.Length >= 2 AndAlso prefix = "gv" Then
                ocultar = True
            ElseIf objetos.ID.ToString().StartsWith("check") OrElse objetos.ID.ToString().StartsWith("scroll") Then
                ocultar = True
            End If

            If ocultar Then objetos.Visible = False
        End If
    End Sub
    Private Sub ocultarMensajes()
        Try
            Me.lblError.Text = ""
            Me.lblError.Visible = False
            Me.imgError.Visible = False
            Me.lblAdvertencia.Text = ""
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
            Me.lblExito.Text = ""
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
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