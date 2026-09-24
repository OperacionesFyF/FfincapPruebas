Imports System.Data.SqlClient
Imports System.IO
Imports DocumentFormat.OpenXml.Spreadsheet
Imports iText.IO.Font.Constants
Imports iText.Kernel.Colors
Imports iText.Kernel.Font
Imports iText.Kernel.Pdf
Imports iText.Layout
Imports iText.Layout.Element
Public Class ListadoHistoricoHusi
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

        If Not IsPostBack Then
            btnExportarExcel.Visible = False
            btnExportarPdf.Visible = False
        End If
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
    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim btn As ImageButton = CType(sender, ImageButton)
            Dim fila As GridViewRow = CType(btn.NamingContainer, GridViewRow)
            If fila IsNot Nothing AndAlso grdConfi.DataKeys(fila.RowIndex) IsNot Nothing Then
                Dim numRadicado As String = grdConfi.DataKeys(fila.RowIndex).Values("NO_RADICACION").ToString()
                Dim secKactus As String = grdConfi.DataKeys(fila.RowIndex).Values("SECUENCIAL_KACTUS").ToString()
                Session("numRadicado") = numRadicado
                Session("SecKactus") = secKactus
                If String.IsNullOrEmpty(numRadicado) Then
                    Response.Redirect("~/IncapacidadesHusi.aspx?secKactus=" & secKactus, False)
                Else
                    Response.Redirect("~/IncapacidadesHusi.aspx?numRadicado=" & numRadicado, False)
                End If
            Else
                reportarError("No se pudo obtener el número de radicación.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Function ValorInc() As Integer
        Dim total As Decimal = 0
        For Each row As GridViewRow In grdConfi.Rows
            If row.RowType = DataControlRowType.DataRow Then
                Dim cellValue As String = row.Cells(11).Text
                If Not String.IsNullOrEmpty(cellValue) AndAlso IsNumeric(cellValue) Then
                    total += Convert.ToDecimal(cellValue)
                End If
            End If
        Next
        Return total
    End Function
#End Region
#Region "Funciones usuario"
    Private sqlFinal As String = ""
    Private Sub cargarListado()
        Try
            inicializarError()
            inicializarAdvertencia()
            inicializarExito()
            Dim nit As String = ObtenerNitEmpresa(Session("empresa"))
            If String.IsNullOrEmpty(nit) Then Return
            Dim dtPrincipal As DataTable = ObtenerHistorialHusi(nit)
            If dtPrincipal Is Nothing OrElse dtPrincipal.Rows.Count = 0 Then
                reportarAdvertencia("No existe historial para este NIT.")
            End If
            grdConfi.DataSource = dtPrincipal
            grdConfi.DataBind()
            Dim rowCartera As DataRow = ObtenerValoresCarteraHusi()
            lblValor.Text = FormatearDecimal(rowCartera("ValorCartera"))
            lblValord.Text = FormatearDecimal(rowCartera("ValorAprobado"))
            lblValorAprob.Text = FormatearDecimal(rowCartera("Diferencia"))
            Dim rowRelacion As DataRow = ObtenerValoresRelacionContabilidad()
            lblValorCC.Text = FormatearDecimal(rowRelacion("ValorConRelacion"))
            lblTotalRR.Text = FormatearDecimal(rowRelacion("TotalConRelacion"), True)
            lblValNN.Text = FormatearDecimal(rowRelacion("ValorSinRelacion"))
            lblTotalRNN.Text = FormatearDecimal(rowRelacion("TotalSinRelacion"), True)
        Catch ex As Exception
            reportarError("Error en cargarListado: " & ex.Message & " | StackTrace: " & ex.StackTrace)
        End Try
    End Sub
    Private Function ObtenerNitEmpresa(codeMP As String) As String
        sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = @CodeMP"
        Dim parametros As New List(Of SqlParameter) From {New SqlParameter("@CodeMP", codeMP)}
        Dim ds As DataSet = cls.CrearDSParametros(sql, parametros)
        If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
            reportarAdvertencia("No se encontró NIT para la empresa seleccionada.")
            Return ""
        End If
        Return ds.Tables(0).Rows(0)("NIT").ToString().Trim()
    End Function
    Private Function ObtenerHistorialHusi(nit As String) As DataTable
        sql = "EXEC sp_ObtenerHistorialHusi @Nit"
        Dim parametros As New List(Of SqlParameter) From {
        New SqlParameter("@Nit", nit)
    }
        Dim ds As DataSet = cls.CrearDSParametros(sql, parametros)
        Return If(ds IsNot Nothing AndAlso ds.Tables.Count > 0, ds.Tables(0), Nothing)
    End Function
    Private Function ObtenerValoresCarteraHusi() As DataRow
        sql = "EXEC sp_ObtenerValoresCarteraHusi"
        Dim ds As DataSet = cls.CrearDS(sql)
        Return If(ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0, ds.Tables(0).Rows(0), Nothing)
    End Function
    Private Function ObtenerValoresRelacionContabilidad() As DataRow
        sql = "EXEC sp_ObtenerValoresRelacionContabilidad"
        Dim ds As DataSet = cls.CrearDS(sql)
        Return If(ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0, ds.Tables(0).Rows(0), Nothing)
    End Function
    Private Function FormatearDecimal(valor As Object, Optional esEntero As Boolean = False) As String
        Dim numero As Decimal = If(IsDBNull(valor), 0, Convert.ToDecimal(valor))
        Return If(esEntero, String.Format("{0:n0}", numero), String.Format("{0:n0}", numero))
    End Function
    Protected Sub btnLimpiar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnLimpiar.Click
        Try
            txtBusNumRad.Text = ""
            txtBusNumIdent.Text = ""
            txtBusFecIni.Text = ""
            txtBusFecFin.Text = ""
            txtBusFecFF.Text = ""
            txtContingencia.SelectedIndex = 0
            txtRchusi.Text = ""
            txtidenti.Text = ""
            txtSecua.Text = ""
            txtBusFecIniRango.Text = ""
            txtBusFecFFRango.Text = ""
            lblValor.Text = "0"
            lblValord.Text = "0"
            lblValorAprob.Text = "0"
            txtBusNumIc.Text = ""
            txtSecuanK.Text = ""
            txtContingenciaC.SelectedIndex = 0
            txtBusFecIniRangoA.Text = ""
            txtBusFecFFRangoA.Text = ""
            lblValorCC.Text = "0"
            lblTotalRR.Text = "0"
            lblValNN.Text = "0"
            lblTotalRNN.Text = "0"
            If txtEstados IsNot Nothing Then
                txtEstados.SelectedIndex = 0
            End If
            If DropDownList1 IsNot Nothing Then
                DropDownList1.SelectedIndex = 0
            End If
            txtFecRangoI.Text = ""
            txtFecRangoF.Text = ""
            chkConAnticipo.Checked = False
            lblCXC.Text = "0"
            lblTTcxc.Text = "0"
            lblSumc.Text = "0"
            If divCXC IsNot Nothing Then
                divCXC.Visible = False
            End If
            If ddlEstado IsNot Nothing Then ddlEstado.SelectedIndex = 0
            If ddlInforme IsNot Nothing Then ddlInforme.SelectedIndex = 0
            txtidentiH.Text = ""
            txtSecuaH.Text = ""
            txtFecI.Text = ""
            txtFecF.Text = ""
            lblCXCCH.Visible = False
            lblCXTCH.Visible = False
            lblPagadoH.Visible = False
            lblPagadoTH.Visible = False
            lblTotalHR.Visible = False
            lblTotalHRR.Visible = False
            lblaValorTH.Visible = False
            lblaValorTTH.Visible = False
            lblMayores.Visible = False
            lblMayoresM.Visible = False
            lblMenores.Visible = False
            lblMenoresM.Visible = False
            Session("whereClause") = Nothing
            Session("resultadoBusqueda") = Nothing
            Session("numRadicado") = Nothing
            Session("SecKactus") = Nothing
            btnExportarExcel.Visible = False
            btnExportarPdf.Visible = False
            inicializarError()
            inicializarAdvertencia()
            inicializarExito()
            cargarListado()
            reportarExito("Filtros limpiados correctamente. Mostrando listado inicial.")
        Catch ex As Exception
            reportarError("Error al limpiar: " & ex.Message)
        End Try
    End Sub
    Protected Sub GridView1_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        Try
            If e.Row.RowType = DataControlRowType.DataRow Then
                If e.Row.Cells.Count < 11 Then
                    Return
                End If
                Dim estado As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "ESTADO_FINAL_PROCESO")).ToUpper()
                Dim valIncapObj = DataBinder.Eval(e.Row.DataItem, "VALOR_CONTABILIDAD")
                Dim valAprobadoObj = DataBinder.Eval(e.Row.DataItem, "VALOR_APROBADO")
                Dim valIncap As Double = 0
                Dim valAprobado As Double = 0
                If valIncapObj IsNot Nothing AndAlso Not IsDBNull(valIncapObj) Then
                    Double.TryParse(valIncapObj.ToString(), valIncap)
                End If
                If valAprobadoObj IsNot Nothing AndAlso Not IsDBNull(valAprobadoObj) Then
                    Double.TryParse(valAprobadoObj.ToString(), valAprobado)
                End If
                Dim celdaValContabilidad As TableCell = e.Row.Cells(10)
                Dim celdaValAprobado As TableCell = e.Row.Cells(12)
                Dim celdaEstado As TableCell = e.Row.Cells(8)
                celdaValContabilidad.ForeColor = System.Drawing.Color.Coral
                celdaValAprobado.ForeColor = System.Drawing.Color.Green
                Select Case estado
                    Case "CXC"
                        celdaEstado.BackColor = System.Drawing.Color.LightBlue
                        celdaEstado.ForeColor = System.Drawing.Color.Black
                    Case "PAGADA"
                        celdaEstado.BackColor = System.Drawing.Color.LightCoral
                        celdaEstado.ForeColor = System.Drawing.Color.Black
                    Case "CASTIGADA"
                        celdaEstado.BackColor = System.Drawing.Color.DarkGray
                        celdaEstado.ForeColor = System.Drawing.Color.Black
                    Case "CXC  PARCIAL"
                        celdaEstado.BackColor = System.Drawing.Color.LightGreen
                        celdaEstado.ForeColor = System.Drawing.Color.Black
                    Case "DP"
                        celdaEstado.BackColor = System.Drawing.Color.Orange
                        celdaEstado.ForeColor = System.Drawing.Color.Black
                    Case Else
                        celdaEstado.BackColor = System.Drawing.Color.White
                        celdaEstado.ForeColor = System.Drawing.Color.Black
                End Select
            End If
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine("Error en GridView1_RowDataBound: " & ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim ValorHusi As Decimal = 0
            Dim ValAprob As Decimal = 0
            Dim Diferencia As Decimal = 0
            Dim TotalRegistros As Integer = 0
            Dim TotalPositivos As Decimal = 0
            Dim TotalNegativos As Decimal = 0
            Dim nit As String
            Dim filtrosComunes As New List(Of String)
            Dim filtrosRadicaciones As New List(Of String)
            sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            nit = ds.Tables(0).Rows(0)("NIT").ToString()
            filtrosComunes.Add("H.NIT = '" & nit & "'")
            If Me.txtBusNumRad.Text.Trim() <> "" Then filtrosComunes.Add("H.NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "'")
            If Me.txtBusNumIdent.Text.Trim() <> "" Then filtrosComunes.Add("H.NO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "'")
            If Me.txtBusFecIni.Text.Trim() <> "" AndAlso Me.txtBusFecFin.Text.Trim() <> "" Then
                filtrosRadicaciones.Add("R.FECHA_RECEPCION BETWEEN '" & Me.txtBusFecIni.Text.Trim() & "' AND '" & Me.txtBusFecFin.Text.Trim() & "'")
            ElseIf Me.txtBusFecIni.Text.Trim() <> "" Then
                filtrosRadicaciones.Add("R.FECHA_RECEPCION >= '" & Me.txtBusFecIni.Text.Trim() & "'")
            ElseIf Me.txtBusFecFin.Text.Trim() <> "" Then
                filtrosRadicaciones.Add("R.FECHA_RECEPCION <= '" & Me.txtBusFecFin.Text.Trim() & "'")
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then filtrosComunes.Add("H.SECUENCIAL_KACTUS LIKE '%" & Me.txtBusFecFF.Text.Trim() & "%'")
            If Me.txtContingencia.SelectedIndex <> -1 AndAlso Me.txtContingencia.SelectedValue <> "" Then
                filtrosComunes.Add("H.CONTINGENCIA LIKE '%" & txtContingencia.SelectedValue & "%'")
            End If
            Dim tabActivo As String = Request.Form("activeTab")
            If String.IsNullOrEmpty(tabActivo) Then
                tabActivo = "general"
            End If
            Dim sqlFinal As String = ""
            Dim filtrosCompletos As New List(Of String)(filtrosComunes)
            Select Case tabActivo.ToLower()
                Case "general"
                    Dim filtroFechaRecepcion As String = ""
                    If Me.txtBusFecIni.Text.Trim() <> "" AndAlso Me.txtBusFecFin.Text.Trim() <> "" Then
                        filtroFechaRecepcion = "R.FECHA_RECEPCION BETWEEN '" & Me.txtBusFecIni.Text.Trim() & "' AND '" & Me.txtBusFecFin.Text.Trim() & "'"
                    ElseIf Me.txtBusFecIni.Text.Trim() <> "" Then
                        filtroFechaRecepcion = "R.FECHA_RECEPCION >= '" & Me.txtBusFecIni.Text.Trim() & "'"
                    ElseIf Me.txtBusFecFin.Text.Trim() <> "" Then
                        filtroFechaRecepcion = "R.FECHA_RECEPCION <= '" & Me.txtBusFecFin.Text.Trim() & "'"
                    End If
                    Dim condiciones As New List(Of String)(filtrosComunes)
                    If filtroFechaRecepcion <> "" Then condiciones.Add(filtroFechaRecepcion)
                    sqlFinal = "
                        WITH H AS (
                            SELECT *,
                                CASE 
                                    WHEN CHARINDEX('-', SECUENCIAL_KACTUS) > 0 
                                        THEN LTRIM(RTRIM(SUBSTRING(SECUENCIAL_KACTUS, 1, CHARINDEX('-', SECUENCIAL_KACTUS) - 1)))
                                    ELSE LTRIM(RTRIM(SECUENCIAL_KACTUS))
                                END AS SECUENCIAL_BASE
                            FROM " & database & "..HISTORIAL_HUSI
                        ),
                        R_UNICA AS (
                            SELECT 
                                NO_RADICACION,
                                MAX(FECHA_RECEPCION) AS FECHA_RECEPCION
                            FROM " & database & "..RADICACIONES
                            WHERE ISNULL(ESTADO_INCAPACIDAD, 0) NOT IN (6, 8)
                            " & If(filtroFechaRecepcion <> "", " AND " & filtroFechaRecepcion, "") & "
                            GROUP BY NO_RADICACION
                        ),
                        C_AGRUPADO AS (
                            SELECT 
                                CASE 
                                    WHEN CHARINDEX('-', CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))) > 0 
                                        THEN LTRIM(RTRIM(SUBSTRING(CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50)), 1, CHARINDEX('-', CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))) - 1)))
                                    ELSE LTRIM(RTRIM(CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))))
                                END AS SECUENCIAL_BASE,
                                SUM(ISNULL(CAST(CANTIDAD AS INT), 0)) AS CANTIDAD_TOTAL
                            FROM " & database & "..CONTABILIDAD
                            GROUP BY 
                                CASE 
                                    WHEN CHARINDEX('-', CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))) > 0 
                                        THEN LTRIM(RTRIM(SUBSTRING(CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50)), 1, CHARINDEX('-', CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))) - 1)))
                                    ELSE LTRIM(RTRIM(CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))))
                                END
                        )
                        SELECT 
                            H.*,
                            ISNULL(C_AGRUPADO.CANTIDAD_TOTAL, 0) AS CANTIDAD,
                            R.FECHA_RECEPCION  -- Agregar la fecha de recepción al resultado
                        FROM H
                        LEFT JOIN R_UNICA R  -- Cambiado de INNER JOIN a LEFT JOIN
                            ON LTRIM(RTRIM(CAST(H.NO_RADICACION AS VARCHAR(50)))) = LTRIM(RTRIM(CAST(R.NO_RADICACION AS VARCHAR(50))))
                        LEFT JOIN C_AGRUPADO 
                            ON LTRIM(RTRIM(CAST(H.SECUENCIAL_BASE AS VARCHAR(50)))) = LTRIM(RTRIM(CAST(C_AGRUPADO.SECUENCIAL_BASE AS VARCHAR(50))))
                        " & If(condiciones.Count > 0, "WHERE " & String.Join(" AND ", condiciones), "") & "
                        ORDER BY 
                            ISNULL(R.FECHA_RECEPCION, '1900-01-01') DESC, 
                            H.ANO_RECEPCION DESC"
                Case "estados"
                    Dim condicionesEstados As New List(Of String)
                    condicionesEstados.Add("H.NIT = '" & nit & "'")
                    Dim estado As String = ""
                    Dim campoFecha As String = "H.FECHA_ACUMULA"
                    Dim estadoSeleccionado As String = ""
                    If txtEstados.SelectedIndex <> -1 AndAlso txtEstados.SelectedValue <> "" Then
                        estadoSeleccionado = txtEstados.SelectedValue
                        Select Case txtEstados.SelectedValue
                            Case "1"
                                estado = "PAGADA"
                                campoFecha = "H.FECHA_PAGO_CONTABILIZACIÓN"
                            Case "2"
                                estado = "CXC"
                                campoFecha = "H.FECHA_ACUMULA"
                            Case "3"
                                estado = "CASTIGADA"
                                campoFecha = "H.FECHA_CASTIGO"
                            Case "5"
                                estado = "CXC PAGO PARCIAL"
                                campoFecha = "H.FECHA_ACUMULA"
                            Case "6"
                                estado = "DP"
                                campoFecha = "H.FECHA_PAGO_CONTABILIZACIÓN"
                        End Select
                        If estado <> "" Then
                            If estadoSeleccionado = "5" Then
                                condicionesEstados.Add("C.ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'")
                            Else
                                condicionesEstados.Add("H.ESTADO_FINAL_PROCESO = '" & estado & "'")
                            End If
                        End If
                    End If
                    If DropDownList1.SelectedIndex <> -1 AndAlso DropDownList1.SelectedValue <> "" Then
                        condicionesEstados.Add("C.ESTADO_PROCESO_INICIAL = '" & DropDownList1.SelectedValue.Replace("'", "''") & "'")
                    End If
                    If chkConAnticipo.Checked AndAlso estadoSeleccionado = "1" Then
                        condicionesEstados.Add("H.CONTINGENCIA LIKE '%maternidad%'")
                        condicionesEstados.Add("C.ANTICIPO > 0")
                        condicionesEstados.Add("TRY_CAST(H.VALOR_APROBADO AS BIGINT) > ISNULL(H.VALOR_CONTABILIDAD, 0)")
                        condicionesEstados.Add("ISNULL(H.DIAS_CONTABILIDAD, 0) < TRY_CAST(H.DIAS_RECONOCIDOS AS BIGINT)")
                    End If
                    If Me.txtFecRangoI.Text.Trim() <> "" AndAlso Me.txtFecRangoF.Text.Trim() <> "" Then
                        condicionesEstados.Add(campoFecha & " BETWEEN '" & Me.txtFecRangoI.Text.Trim() & "' AND '" & Me.txtFecRangoF.Text.Trim() & "'")
                    ElseIf Me.txtFecRangoI.Text.Trim() <> "" Then
                        condicionesEstados.Add(campoFecha & " >= '" & Me.txtFecRangoI.Text.Trim() & "'")
                    ElseIf Me.txtFecRangoF.Text.Trim() <> "" Then
                        condicionesEstados.Add(campoFecha & " <= '" & Me.txtFecRangoF.Text.Trim() & "'")
                    End If
                    Dim whereClause As String = ""
                    If condicionesEstados.Count > 0 Then
                        whereClause = "WHERE " & String.Join(" AND ", condicionesEstados)
                    End If
                    sqlFinal = "
                    SELECT H.*,
                           H.DIAS_CONTABILIDAD AS CANTIDAD,
                           C.ESTADO_PROCESO_INICIAL,
                           C.ANTICIPO,
                           C.VALOR AS VALOR_APROBADO_CONTABILIDAD
                    FROM " & database & "..HISTORIAL_HUSI H
                    LEFT JOIN " & database & "..CONTABILIDAD C 
                        ON TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C.SECUENCIAL_INCAPACIDAD
                        AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                    " & whereClause & "
                    ORDER BY " & campoFecha & " DESC, H.ANO_RECEPCION DESC"
                Case "pagos"
                    Dim filtrosH As New List(Of String)()
                    filtrosH.Add("H.NIT = '" & nit & "'")
                    filtrosH.Add("H.FECHA_ACUMULA IS NOT NULL")
                    filtrosH.Add("(H.ESTADO_FINAL_PROCESO = 'PAGADA' OR H.ESTADO_FINAL_PROCESO = 'DP')")
                    If Me.txtidenti.Text.Trim() <> "" Then
                        filtrosH.Add("H.NO_IDENTIFICACION = '" & Me.txtidenti.Text.Trim() & "'")
                    End If
                    If Me.txtSecua.Text.Trim() <> "" Then
                        filtrosH.Add("H.SECUENCIAL_KACTUS = '" & Me.txtSecua.Text.Trim() & "'")
                    End If
                    If Me.txtRchusi.Text.Trim() <> "" Then
                        filtrosH.Add("HI.NUMCOMPAG = '" & Me.txtRchusi.Text.Trim() & "'")
                    End If
                    If Me.txtBusFecIniRango.Text.Trim() <> "" AndAlso Me.txtBusFecFFRango.Text.Trim() <> "" Then
                        filtrosH.Add("HI.FECPAG BETWEEN '" & Me.txtBusFecIniRango.Text.Trim() & "' AND '" & Me.txtBusFecFFRango.Text.Trim() & "'")
                    ElseIf Me.txtBusFecIniRango.Text.Trim() <> "" Then
                        filtrosH.Add("HI.FECPAG >= '" & Me.txtBusFecIniRango.Text.Trim() & "'")
                    ElseIf Me.txtBusFecFFRango.Text.Trim() <> "" Then
                        filtrosH.Add("HI.FECPAG <= '" & Me.txtBusFecFFRango.Text.Trim() & "'")
                    End If
                    Dim whereClause As String = If(filtrosH.Count > 0, "WHERE " & String.Join(" AND ", filtrosH), "")
                    sqlFinal = "
                        SELECT TOP 1000
                            CA.RECIBO_CAJA,
                            HI.NUMCOMPAG AS RC_HUSI,
                            HI.NUMRAD,
                            H.NO_RADICACION,
                            H.SECUENCIAL_KACTUS,
                            H.NO_IDENTIFICACION,
                            H.APELLIDOS_NOMBRES,
                            H.FECHA_INICIO_INCAPACIDAD,
                            H.FECHA_FIN_INCAPACIDAD,
                            H.DIAS_INCAPACIDAD,
                            H.ESTADO_FINAL_PROCESO,
                            TRY_CAST(CA.VALOR_PAGADO AS FLOAT) AS VALOR_PAGADO,
                            TRY_CAST(HI.VALAPR AS FLOAT) AS VALOR_APROBADO,
                            (TRY_CAST(CA.VALOR_PAGADO AS FLOAT) - TRY_CAST(HI.VALAPR AS FLOAT)) AS DIFERENCIA,
                            HI.NUMDIAREC AS CANTIDAD,
                            HI.FECPAG AS FECHA_PAGO,
                            H.FECHA_PAGO_CONTABILIZACIÓN,
                            H.VALOR_CONTABILIDAD,
                            H.FECHA_ACUMULA,
                            H.ESTADO_CARGUE_INICIAL
                        FROM " & database & "..HISPAGOS HI WITH (NOLOCK)
                        INNER JOIN " & database & "..CARTERA CA WITH (NOLOCK)
                            ON CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = HI.NUMCOMPAG
                        LEFT JOIN " & database & "..RADICACIONES R WITH (NOLOCK)
                            ON R.NUMRAD = HI.NUMRAD
                        LEFT JOIN " & database & "..HISTORIAL_HUSI H WITH (NOLOCK)
                            ON (
                                (R.NO_RADICACION IS NOT NULL AND R.NO_RADICACION <> '' 
                                 AND H.NO_RADICACION = R.NO_RADICACION)
                                OR
                                (R.TXTMEDTELCTO IS NOT NULL AND R.TXTMEDTELCTO <> ''
                                 AND H.SECUENCIAL_KACTUS = R.TXTMEDTELCTO)
                            )
                        " & whereClause & "
                        ORDER BY HI.FECPAG DESC
                        OPTION (MAXDOP 1)"
                Case "historia"
                    Dim filtrosHistoria As New List(Of String)()
                    filtrosHistoria.Add("H.NIT = '" & nit & "'")
                    filtrosHistoria.Add("H.ORIGEN LIKE '%EXCEL%'")
                    If Me.txtSecuaH.Text.Trim() <> "" Then
                        filtrosHistoria.Add("LEFT(H.SECUENCIAL_KACTUS, CHARINDEX('-', H.SECUENCIAL_KACTUS + '-') - 1) LIKE '%" & Me.txtSecuaH.Text.Trim() & "%'")
                    End If
                    If Me.ddlInforme.SelectedValue.Trim() <> "" Then
                        filtrosHistoria.Add("H.OBSERVACIONES = '" & Me.ddlInforme.SelectedValue.Trim().Replace("'", "''") & "'")
                    End If
                    If Me.txtidentiH.Text.Trim() <> "" Then
                        filtrosHistoria.Add("H.NO_IDENTIFICACION LIKE '%" & Me.txtidentiH.Text.Trim() & "%'")
                    End If
                    Dim estadoValor As String = ""
                    If Me.ddlEstado.SelectedValue <> "" Then
                        Select Case Me.ddlEstado.SelectedValue
                            Case "1" : estadoValor = "PAGADA"
                            Case "2" : estadoValor = "CXC"
                            Case "3" : estadoValor = "CASTIGADA"
                            Case "5" : estadoValor = "CXC PARCIAL"
                            Case "6" : estadoValor = "DP"
                        End Select
                        If estadoValor <> "" Then
                            If estadoValor = "CXC PARCIAL" Then
                                filtrosHistoria.Add("C.ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'")
                            Else
                                filtrosHistoria.Add("H.ESTADO_FINAL_PROCESO = '" & estadoValor & "'")
                            End If
                        End If
                    End If
                    ' 🔹 Campo de fecha según estado
                    Dim campoFecha As String = "H.FECHA_PAGO_CONTABILIZACIÓN"
                    If estadoValor = "CXC" OrElse estadoValor = "CXC PARCIAL" Then
                        campoFecha = "H.FECHA_ACUMULA"
                    End If
                    ' 🔹 Rango de fechas
                    If Me.txtFecI.Text.Trim() <> "" AndAlso Me.txtFecF.Text.Trim() <> "" Then
                        filtrosHistoria.Add(campoFecha & " BETWEEN '" & Me.txtFecI.Text.Trim() & "' AND '" & Me.txtFecF.Text.Trim() & "'")
                    ElseIf Me.txtFecI.Text.Trim() <> "" Then
                        filtrosHistoria.Add(campoFecha & " >= '" & Me.txtFecI.Text.Trim() & "'")
                    ElseIf Me.txtFecF.Text.Trim() <> "" Then
                        filtrosHistoria.Add(campoFecha & " <= '" & Me.txtFecF.Text.Trim() & "'")
                    End If
                    ' 🔹 Construcción final del WHERE
                    Dim whereHistoria As String = "WHERE " & String.Join(" AND ", filtrosHistoria)
                    sqlFinal = "
                            SELECT 
                                H.NO_RADICACION,
                                H.SECUENCIAL_KACTUS,
                                LEFT(H.SECUENCIAL_KACTUS, CHARINDEX('-', H.SECUENCIAL_KACTUS + '-') - 1) AS SECUENCIAL_BASE,
                                H.NO_IDENTIFICACION,
                                H.APELLIDOS_NOMBRES,
                                H.FECHA_INICIO_INCAPACIDAD,
                                H.FECHA_FIN_INCAPACIDAD,
                                H.DIAS_INCAPACIDAD,
                                H.ESTADO_FINAL_PROCESO,
                                H.RC_HUSI,
                                H.VALOR_CONTABILIDAD,
                                H.ESTADO_CARGUE_INICIAL,
                                H.FECHA_PAGO_CONTABILIZACIÓN,
                                H.VALOR_APROBADO,
                                H.DIAS_CONTABILIDAD AS CANTIDAD,
                                H.FECHA_ACUMULA
                            FROM " & database & "..HISTORIAL_HUSI H
                            LEFT JOIN " & database & "..CONTABILIDAD C 
                                ON TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C.SECUENCIAL_INCAPACIDAD
                                AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                            " & whereHistoria & "
                            ORDER BY " & campoFecha & " DESC "
                Case "contabilidad"
                    If Me.txtBusFecIniRangoA.Text.Trim() <> "" AndAlso Me.txtBusFecFFRangoA.Text.Trim() <> "" Then
                        filtrosCompletos.Add("C.FECHA_ACUMULA BETWEEN '" & Me.txtBusFecIniRangoA.Text.Trim() & "' AND '" & Me.txtBusFecFFRangoA.Text.Trim() & "'")
                    End If
                    If Me.txtBusNumIc.Text.Trim() <> "" Then
                        filtrosCompletos.Add("H.NO_IDENTIFICACION = '" & Me.txtBusNumIc.Text.Trim() & "'")
                    End If
                    If Me.txtSecuanK.Text.Trim() <> "" Then
                        filtrosCompletos.Add("H.SECUENCIAL_KACTUS = '" & Me.txtSecuanK.Text.Trim() & "'")
                    End If
                    If Me.txtContingenciaC.SelectedIndex <> -1 AndAlso Me.txtContingenciaC.SelectedValue <> "" Then
                        filtrosCompletos.Add("C.NOMBRE_CONCEPTO LIKE '%" & txtContingenciaC.SelectedValue & "%'")
                    End If
                    filtrosCompletos.Add("C.ORIGEN = 'NUEVO'")
                    sqlFinal = "
                       SELECT 
                            C.SECUENCIAL_INCAPACIDAD,
                            H.NO_RADICACION,
                            H.SECUENCIAL_KACTUS,
                            H.NO_IDENTIFICACION,
                            H.FECHA_INICIO_INCAPACIDAD,
                            H.FECHA_FIN_INCAPACIDAD,
                            C.CANTIDAD,
                            H.DIAS_INCAPACIDAD,
                            H.FECHA_PAGO_CONTABILIZACIÓN,
                            H.ESTADO_FINAL_PROCESO,
                            H.RC_HUSI,
                            COALESCE(C.VALOR, H.VALOR_CONTABILIDAD) AS VALOR_CONTABILIDAD,
                            H.VALOR_APROBADO, 
                            H.ESTADO_CARGUE_INICIAL,
                            C.FECHA_ACUMULA
                        FROM " & database & "..CONTABILIDAD C
                        LEFT JOIN " & database & "..HISTORIAL_HUSI H 
                            ON (
                                   CAST(C.SECUENCIAL_INCAPACIDAD AS VARCHAR) = H.SECUENCIAL_KACTUS
                                OR CAST(C.NUMERO_INCAPACIDAD AS VARCHAR) = H.SECUENCIAL_KACTUS
                            )
                        " & If(filtrosCompletos.Count > 0, "WHERE " & String.Join(" AND ", filtrosCompletos), "") & "
                        ORDER BY C.FECHA_ACUMULA DESC "
            End Select
            If String.IsNullOrWhiteSpace(sqlFinal) Then
                reportarError("No se pudo determinar el tab activo o la consulta está vacía.")
                Exit Sub
            End If
            ds = cls.CrearDS(sqlFinal)
            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
                grdConfi.DataSource = Nothing
                grdConfi.DataBind()
                Me.lblValor.Text = "0"
                Me.lblValord.Text = "0"
                Me.lblValorAprob.Text = "0"
                btnExportarExcel.Visible = False
                btnExportarPdf.Visible = False
                Exit Sub
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
            If tabActivo.ToLower() = "contabilidad" Then
                OcultarColumnaValorAprobado()
            Else
                MostrarColumnaValorAprobado()
            End If
            Select Case tabActivo.ToLower()
                Case "estados"
                    Dim conAnticipo As Boolean = chkConAnticipo.Checked
                    Dim estadoSel As String = txtEstados.SelectedValue
                    Dim subestadoSel As String = If(DropDownList1.SelectedIndex <> -1 AndAlso DropDownList1.SelectedValue <> "", DropDownList1.SelectedValue, "")
                    divCXC.Visible = False
                    lblCXC.Text = "0"
                    lblTTcxc.Text = "0"
                    lblSumc.Text = "0"
                    lblValPagaDD.Text = "0"
                    Dim sqlSum As String = ""
                    Dim fecI As String = Me.txtFecRangoI.Text.Trim()
                    Dim fecF As String = Me.txtFecRangoF.Text.Trim()

                    Select Case estadoSel
    '====================== CXC ======================


                        Case "2" ' CXC
                            divCXC.Visible = True
                            lblCxcc.Visible = True
                            lblCXC.Visible = True
                            lblValPagaD.Visible = False
                            lblValPagaDD.Visible = False

                            sqlSum = "
                                SELECT 
                                    SUM(total_valor) AS TOTAL,
                                    SUM(total_registros) AS TotalRegistros
                                FROM (
                                    SELECT 
                                        SUM(TRY_CAST(VALOR_CONTABILIDAD AS DECIMAL(18,2))) AS total_valor,
                                        COUNT(*) AS total_registros
                                    FROM " & database & "..HISTORIAL_HUSI
                                    WHERE ESTADO_FINAL_PROCESO = 'CXC'
                                      AND NIT = '" & nit.Replace("'", "''") & "'"
                            If fecI <> "" AndAlso fecF <> "" Then
                                sqlSum &= $" AND FECHA_ACUMULA BETWEEN '{fecI}' AND '{fecF}'"
                            End If

                            sqlSum &= "
                                UNION ALL
                                SELECT 
                                    SUM(TRY_CAST(FALTANTE AS DECIMAL(18,2))) AS total_valor,
                                    COUNT(*) AS total_registros
                                FROM " & database & "..CONTABILIDAD WHERE 1=1 "
                            If subestadoSel <> "" Then
                                sqlSum &= " AND ESTADO_PROCESO_INICIAL = '" & subestadoSel.Replace("'", "''") & "'"
                            Else
                                sqlSum &= " AND ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'"
                            End If
                            If fecI <> "" AndAlso fecF <> "" Then
                                sqlSum &= $" AND FECHA_ACUMULA BETWEEN '{fecI}' AND '{fecF}'"
                            End If
                            sqlSum &= " ) AS combined_totals "
                            ds = cls.CrearDS(sqlSum)
                            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                                Dim row = ds.Tables(0).Rows(0)
                                Dim sumaValor As Decimal = If(IsDBNull(row("TOTAL")), 0, Convert.ToDecimal(row("TOTAL")))
                                Dim totalRegistrosE As Integer = If(IsDBNull(row("TotalRegistros")), 0, Convert.ToInt32(row("TotalRegistros")))
                                lblTTcxc.Text = totalRegistrosE.ToString()
                                lblCXC.Text = String.Format("{0:n0}", sumaValor)
                                lblSumc.Text = String.Format("{0:n0}", sumaValor)
                            Else
                                lblCXC.Text = "0"
                                lblTTcxc.Text = "0"
                                lblSumc.Text = "0"
                            End If

                        '====================== CXC PARCIAL ======================
                        Case "5" ' CXC PARCIAL
                            divCXC.Visible = True
                            lblCxcc.Visible = True
                            lblCXC.Visible = True
                            lblValPagaD.Visible = False
                            lblValPagaDD.Visible = False
                            lblCastigadoD.Visible = False
                            lblCastigadoDD.Visible = False

                            sqlSum = "
                SELECT 
                    SUM(TRY_CAST(C.FALTANTE AS DECIMAL(18,2))) AS TOTAL,
                    COUNT(*) AS TotalRegistros
                FROM " & database & "..HISTORIAL_HUSI H
                LEFT JOIN " & database & "..CONTABILIDAD C 
                    ON TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C.SECUENCIAL_INCAPACIDAD
                    AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                WHERE H.NIT = '" & nit.Replace("'", "''") & "'
                  AND C.ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'"
                            If fecI <> "" AndAlso fecF <> "" Then
                                sqlSum &= $" AND H.FECHA_ACUMULA BETWEEN '{fecI}' AND '{fecF}'"
                            End If
                            ds = cls.CrearDS(sqlSum)
                            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                                Dim row = ds.Tables(0).Rows(0)
                                Dim sumaValor As Decimal = If(IsDBNull(row("TOTAL")), 0, Convert.ToDecimal(row("TOTAL")))
                                Dim totalRegistrosE As Integer = If(IsDBNull(row("TotalRegistros")), 0, Convert.ToInt32(row("TotalRegistros")))
                                lblTTcxc.Text = totalRegistrosE.ToString()
                                lblCXC.Text = String.Format("{0:n0}", sumaValor)
                                lblSumc.Text = String.Format("{0:n0}", sumaValor)
                            Else
                                lblCXC.Text = "0"
                                lblTTcxc.Text = "0"
                                lblSumc.Text = "0"
                            End If


                        '====================== PAGADA ======================
                        Case "1" ' PAGADA
                            divCXC.Visible = True
                            lblCxcc.Visible = False
                            lblCXC.Visible = False
                            lblValPagaD.Visible = True
                            lblValPagaDD.Visible = True
                            lblCastigadoD.Visible = False
                            lblCastigadoDD.Visible = False

                            If subestadoSel <> "" AndAlso subestadoSel.ToUpper() = "CASTIGADA" Then
                                ' ============ CASO ESPECIAL CASTIGADA ============
                                sqlSum = "
                                SELECT 
                                    SUM(CAST(H.VALOR_APROBADO AS FLOAT)) AS TOTAL_APROBADO,
                                    SUM(CAST(H.VALOR_CONTABILIDAD AS FLOAT)) AS TOTAL_CONTABILIDAD,
                                    SUM(ISNULL(CASTIGADOS.TOTAL_FALTANTE, 0)) AS TOTAL_CASTIGADO,
                                    COUNT(DISTINCT H.SECUENCIAL_KACTUS) AS TotalRegistros
                                FROM " & database & "..HISTORIAL_HUSI H
                                LEFT JOIN (
                                    SELECT 
                                        C.SECUENCIAL_INCAPACIDAD,
                                        SUM(TRY_CAST(C.FALTANTE AS DECIMAL(18,2))) AS TOTAL_FALTANTE
                                    FROM " & database & "..CONTABILIDAD C
                                    WHERE C.ESTADO_PROCESO_INICIAL = 'CASTIGADA'
                                    GROUP BY C.SECUENCIAL_INCAPACIDAD
                                ) CASTIGADOS 
                                    ON TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = CASTIGADOS.SECUENCIAL_INCAPACIDAD
                                    AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                                WHERE H.ESTADO_FINAL_PROCESO = 'PAGADA'
                                  AND H.NIT = '" & nit.Replace("'", "''") & "'
                                  AND EXISTS (
                                      SELECT 1 
                                      FROM " & database & "..CONTABILIDAD C2
                                      WHERE TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C2.SECUENCIAL_INCAPACIDAD
                                        AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                                        AND C2.ESTADO_PROCESO_INICIAL = 'CASTIGADA' )"
                                If fecI <> "" AndAlso fecF <> "" Then
                                    sqlSum &= $" AND EXISTS (
                                        SELECT 1 
                                        FROM " & database & "..CONTABILIDAD C3
                                        WHERE TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C3.SECUENCIAL_INCAPACIDAD
                                          AND C3.ESTADO_PROCESO_INICIAL = 'CASTIGADA'
                                          AND C3.FECHA_ACUMULA BETWEEN '{fecI}' AND '{fecF}')"
                                End If

                            Else
                                sqlSum = "
                                SELECT 
                                    SUM(CAST(H.VALOR_APROBADO AS FLOAT)) AS TOTAL_APROBADO,
                                    SUM(CAST(H.VALOR_CONTABILIDAD AS FLOAT)) AS TOTAL_CONTABILIDAD,
                                    COUNT(DISTINCT H.SECUENCIAL_KACTUS) AS TotalRegistros
                                FROM " & database & "..HISTORIAL_HUSI H
                                WHERE H.ESTADO_FINAL_PROCESO = 'PAGADA'
                                  AND H.NIT = '" & nit.Replace("'", "''") & "'"

                                If conAnticipo OrElse subestadoSel <> "" Then
                                    sqlSum &= "
                                      AND EXISTS (
                                          SELECT 1 
                                          FROM " & database & "..CONTABILIDAD C
                                          WHERE TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C.SECUENCIAL_INCAPACIDAD
                                            AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'"
                                    If conAnticipo Then
                                        sqlSum &= "
                                        AND H.CONTINGENCIA LIKE '%maternidad%'
                                        AND C.ANTICIPO > 0
                                        AND TRY_CAST(H.VALOR_APROBADO AS BIGINT) > ISNULL(H.VALOR_CONTABILIDAD, 0)
                                        AND ISNULL(H.DIAS_CONTABILIDAD, 0) < TRY_CAST(H.DIAS_RECONOCIDOS AS BIGINT)"
                                    End If

                                    If subestadoSel <> "" Then
                                        sqlSum &= " AND C.ESTADO_PROCESO_INICIAL = '" & subestadoSel.Replace("'", "''") & "'"
                                    End If

                                    sqlSum &= "
  )
"
                                End If

                                ' Filtro de fechas
                                If fecI <> "" AndAlso fecF <> "" Then
                                    sqlSum &= $" AND H.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fecI}' AND '{fecF}'"
                                End If
                            End If

                      '====================== CASTIGADA ======================
                        Case "3" ' CASTIGADA
                            divCXC.Visible = True
                            lblCxcc.Visible = False
                            lblCXC.Visible = True
                            lblValPagaD.Visible = False
                            lblValPagaDD.Visible = False
                            lblCastigadoD.Visible = False
                            lblCastigadoDD.Visible = False

                            sqlSum = "
                            SELECT 
                                SUM(TRY_CAST(H.VALOR_CONTABILIDAD AS DECIMAL(18,2))) AS TOTAL,
                                COUNT(DISTINCT H.SECUENCIAL_KACTUS) AS TotalRegistros
                            FROM " & database & "..HISTORIAL_HUSI H"

                            If subestadoSel <> "" Then
                                sqlSum &= "
                                    WHERE H.ESTADO_FINAL_PROCESO = 'CASTIGADA'
                                      AND H.NIT = '" & nit.Replace("'", "''") & "'
                                      AND EXISTS (
                                          SELECT 1 
                                          FROM " & database & "..CONTABILIDAD C
                                          WHERE TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C.SECUENCIAL_INCAPACIDAD
                                            AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                                            AND C.ESTADO_PROCESO_INICIAL = '" & subestadoSel.Replace("'", "''") & "'
                                      )"
                            Else
                                sqlSum &= "
                                    WHERE H.ESTADO_FINAL_PROCESO = 'CASTIGADA'
                                      AND H.NIT = '" & nit.Replace("'", "''") & "'"
                            End If

                            If fecI <> "" AndAlso fecF <> "" Then
                                sqlSum &= $" AND H.FECHA_CASTIGO BETWEEN '{fecI}' AND '{fecF}'"
                            End If

        '====================== DP ======================
                        Case "6" ' DP
                            divCXC.Visible = True
                            lblCxcc.Visible = False
                            lblCXC.Visible = False
                            lblValPagaD.Visible = True
                            lblValPagaDD.Visible = True

                            sqlSum = "
                                SELECT 
                                    SUM(CAST(H.VALOR_APROBADO AS FLOAT)) AS TOTAL_APROBADO,
                                    COUNT(*) AS TotalRegistros
                                FROM " & database & "..HISTORIAL_HUSI H
                            "
                            If subestadoSel <> "" Then
                                sqlSum &= "
                                LEFT JOIN " & database & "..CONTABILIDAD C 
                                    ON TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C.SECUENCIAL_INCAPACIDAD
                                    AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                                "
                            End If
                            sqlSum &= "
                                WHERE H.ESTADO_FINAL_PROCESO = 'DP'
                                  AND H.NIT = '" & nit.Replace("'", "''") & "'
                            "

                            If subestadoSel <> "" Then
                                sqlSum &= " AND C.ESTADO_PROCESO_INICIAL = '" & subestadoSel.Replace("'", "''") & "'"
                            End If

                            If fecI <> "" AndAlso fecF <> "" Then
                                sqlSum &= $" AND H.FECHA_ACUMULA BETWEEN '{fecI}' AND '{fecF}'"
                            End If
                    End Select
                    If String.IsNullOrEmpty(sqlSum) Then
                        lblCXC.Text = "0"
                        lblTTcxc.Text = "0"
                        lblSumc.Text = "0"
                        lblValPagaDD.Text = "0"
                        Exit Select
                    End If

                    Dim dsSum As DataSet = cls.CrearDS(sqlSum)
                    If dsSum IsNot Nothing AndAlso dsSum.Tables.Count > 0 AndAlso dsSum.Tables(0).Rows.Count > 0 Then
                        Dim row = dsSum.Tables(0).Rows(0)

                        If estadoSel = "1" Then ' PAGADA
                            Dim sumaValorAprobado As Decimal = If(IsDBNull(row("TOTAL_APROBADO")), 0, Convert.ToDecimal(row("TOTAL_APROBADO")))
                            Dim sumaValorContabilidad As Decimal = If(IsDBNull(row("TOTAL_CONTABILIDAD")), 0, Convert.ToDecimal(row("TOTAL_CONTABILIDAD")))
                            Dim totalRegistrosE As Integer = If(IsDBNull(row("TotalRegistros")), 0, Convert.ToInt32(row("TotalRegistros")))

                            lblTTcxc.Text = totalRegistrosE.ToString()
                            lblSumc.Text = String.Format("{0:n0}", sumaValorContabilidad)
                            lblValPagaDD.Text = String.Format("{0:n0}", sumaValorAprobado)

                            If subestadoSel.ToUpper() = "CASTIGADA" Then
                                If Not IsDBNull(row("TOTAL_CASTIGADO")) Then
                                    Dim sumaValorCastigado As Decimal = Convert.ToDecimal(row("TOTAL_CASTIGADO"))
                                    lblCastigadoD.Visible = True
                                    lblCastigadoDD.Visible = True
                                    lblCastigadoDD.Text = String.Format("{0:n0}", sumaValorCastigado)
                                Else
                                    lblCastigadoD.Visible = False
                                    lblCastigadoDD.Visible = False
                                End If
                            Else
                                lblCastigadoD.Visible = False
                                lblCastigadoDD.Visible = False
                            End If

                        ElseIf estadoSel = "3" Then
                            Dim sumaValor As Decimal = If(IsDBNull(row("TOTAL")), 0, Convert.ToDecimal(row("TOTAL")))
                            Dim totalRegistrosE As Integer = If(IsDBNull(row("TotalRegistros")), 0, Convert.ToInt32(row("TotalRegistros")))

                            lblTTcxc.Text = totalRegistrosE.ToString()
                            lblCXC.Text = String.Format("{0:n0}", sumaValor)
                            lblSumc.Text = String.Format("{0:n0}", sumaValor)

                        ElseIf estadoSel = "6" Then
                            Dim sumaValorAprobado As Decimal = If(IsDBNull(row("TOTAL_APROBADO")), 0, Convert.ToDecimal(row("TOTAL_APROBADO")))
                            Dim totalRegistrosE As Integer = If(IsDBNull(row("TotalRegistros")), 0, Convert.ToInt32(row("TotalRegistros")))

                            lblTTcxc.Text = totalRegistrosE.ToString()
                            lblValPagaDD.Text = String.Format("{0:n0}", sumaValorAprobado)
                            lblSumc.Text = String.Format("{0:n0}", sumaValorAprobado)
                        End If
                    Else
                        lblCXC.Text = "0"
                        lblTTcxc.Text = "0"
                        lblSumc.Text = "0"
                        lblValPagaDD.Text = "0"
                        lblCastigadoD.Visible = False
                        lblCastigadoDD.Visible = False
                        lblCastigadoDD.Text = "0"
                    End If

                Case "pagos"
                    Dim rcFiltro As String = Me.txtRchusi.Text.Trim()
                    Dim fechaIni As String = Me.txtBusFecIniRango.Text.Trim()
                    Dim fechaFin As String = Me.txtBusFecFFRango.Text.Trim()
                    Dim filtrosCartera As New List(Of String)()
                    Dim filtrosHistorial As New List(Of String)()
                    ' Filtro RC
                    If rcFiltro <> "" Then
                        filtrosCartera.Add("CAST(RECIBO_CAJA AS VARCHAR(50)) = '" & rcFiltro & "'")
                        filtrosHistorial.Add("RCP.NUMCOMPAG = '" & rcFiltro & "'")
                    End If
                    ' Filtro fecha
                    If fechaIni <> "" AndAlso fechaFin <> "" Then
                        filtrosCartera.Add("FECHA_PAGO BETWEEN '" & fechaIni & "' AND '" & fechaFin & "'")
                        filtrosHistorial.Add("RCP.FECPAG BETWEEN '" & fechaIni & "' AND '" & fechaFin & "'")
                    ElseIf fechaIni <> "" Then
                        filtrosCartera.Add("FECHA_PAGO >= '" & fechaIni & "'")
                        filtrosHistorial.Add("RCP.FECPAG >= '" & fechaIni & "'")
                    ElseIf fechaFin <> "" Then
                        filtrosCartera.Add("FECHA_PAGO <= '" & fechaFin & "'")
                        filtrosHistorial.Add("RCP.FECPAG <= '" & fechaFin & "'")
                    End If
                    'filtro por numero de identificacion'
                    If Me.txtidenti.Text.Trim() <> "" Then
                        filtrosHistorial.Add("H.NO_IDENTIFICACION = '" & Me.txtidenti.Text.Trim() & "'")
                    End If

                    'filtro por secuencial kactus'
                    If Me.txtSecua.Text.Trim() <> "" Then
                        filtrosHistorial.Add("H.SECUENCIAL_KACTUS = '" & Me.txtSecua.Text.Trim() & "'")
                    End If
                    If fechaIni <> "" AndAlso fechaFin <> "" Then
                        filtrosHistorial.Add("H.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '" & fechaIni & "' AND '" & fechaFin & "'")
                    ElseIf fechaIni <> "" Then
                        filtrosHistorial.Add("H.FECHA_PAGO_CONTABILIZACIÓN >= '" & fechaIni & "'")
                    ElseIf fechaFin <> "" Then
                        filtrosHistorial.Add("H.FECHA_PAGO_CONTABILIZACIÓN <= '" & fechaFin & "'")
                    End If
                    Dim whereCartera As String = If(filtrosCartera.Count > 0, "WHERE " & String.Join(" AND ", filtrosCartera), "")
                    Dim whereHistorial As String = If(filtrosHistorial.Count > 0, "WHERE " & String.Join(" AND ", filtrosHistorial), "")

                    sql = "
WITH CarteraFiltrada AS (
    SELECT 
        CAST(RECIBO_CAJA AS VARCHAR(50)) AS ReciboCaja,
        TRY_CAST(VALOR_PAGADO AS FLOAT) AS ValorPagado
    FROM " & database & "..CARTERA
    " & whereCartera & "
),
RadicacionConPrioridad AS (
    SELECT 
        HI.NUMCOMPAG,
        HI.NUMRAD,
        TRY_CAST(HI.VALAPR AS FLOAT) AS VALAPR,
        HI.FECPAG,
        R.NO_RADICACION,
        R.TXTMEDTELCTO,
        ROW_NUMBER() OVER (
            PARTITION BY HI.NUMCOMPAG, HI.NUMRAD 
            ORDER BY R.NUMRAD
        ) AS rn
    FROM " & database & "..HISPAGOS HI
    INNER JOIN CarteraFiltrada C
        ON C.ReciboCaja = HI.NUMCOMPAG
    LEFT JOIN " & database & "..RADICACIONES R
        ON R.NUMRAD = HI.NUMRAD
),
HistorialFinal AS (
    -- CASO 1: match por NO_RADICACION
    SELECT 
        RCP.NUMCOMPAG,
        RCP.VALAPR,
        CA.ValorPagado
    FROM RadicacionConPrioridad RCP
    INNER JOIN CarteraFiltrada CA
        ON CA.ReciboCaja = RCP.NUMCOMPAG
    INNER JOIN " & database & "..HISTORIAL_HUSI H
        ON RCP.NO_RADICACION = H.NO_RADICACION
    WHERE
        RCP.rn = 1
        AND H.NO_RADICACION IS NOT NULL
        AND H.NO_RADICACION <> ''
        AND H.ESTADO_FINAL_PROCESO IN ('PAGADA', 'DP')
        AND (
            (H.ESTADO_FINAL_PROCESO = 'PAGADA'
             AND H.SECUENCIAL_KACTUS NOT LIKE '%-%')
            OR H.ESTADO_FINAL_PROCESO = 'DP'
        )
    
    UNION ALL
    
    -- CASO 2: match por SECUENCIAL_KACTUS
    SELECT 
        RCP.NUMCOMPAG,
        RCP.VALAPR,
        CA.ValorPagado
    FROM RadicacionConPrioridad RCP
    INNER JOIN CarteraFiltrada CA
        ON CA.ReciboCaja = RCP.NUMCOMPAG
    INNER JOIN " & database & "..HISTORIAL_HUSI H
        ON RCP.TXTMEDTELCTO = H.SECUENCIAL_KACTUS
    WHERE
        RCP.rn = 1
        AND (H.NO_RADICACION IS NULL OR H.NO_RADICACION = '')
        AND H.SECUENCIAL_KACTUS IS NOT NULL
        AND H.SECUENCIAL_KACTUS <> ''
        AND H.ESTADO_FINAL_PROCESO IN ('PAGADA', 'DP')
        AND (
            (H.ESTADO_FINAL_PROCESO = 'PAGADA'
             AND H.SECUENCIAL_KACTUS NOT LIKE '%-%')
            OR H.ESTADO_FINAL_PROCESO = 'DP'
        )
)
SELECT
    SUM(HF.VALAPR) AS ValorAprobado,
    (SELECT SUM(ValorPagado) FROM CarteraFiltrada) AS ValorCartera,
    (SELECT SUM(ValorPagado) FROM CarteraFiltrada) - SUM(HF.VALAPR) AS Diferencia
FROM HistorialFinal HF;
"

                    ds = cls.CrearDS(sql)
                    If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                        Dim row = ds.Tables(0).Rows(0)
                        Dim valorCartera As Decimal = If(IsDBNull(row("ValorCartera")), 0, row("ValorCartera"))
                        Dim valorAprobado As Decimal = If(IsDBNull(row("ValorAprobado")), 0, row("ValorAprobado"))
                        Diferencia = If(IsDBNull(row("Diferencia")), 0, row("Diferencia"))
                        Me.lblValor.Text = String.Format("{0:n0}", valorCartera)
                        Me.lblValord.Text = String.Format("{0:n0}", valorAprobado)
                        Me.lblValorAprob.Text = String.Format("{0:n0}", Diferencia)
                    Else
                        Me.lblValor.Text = "0"
                        Me.lblValord.Text = "0"
                        Me.lblValorAprob.Text = "0"
                    End If

                Case "historia"
                    Dim fechaIniH As String = Me.txtFecI.Text.Trim()
                    Dim fechaFinH As String = Me.txtFecF.Text.Trim()
                    ' --- Filtros base ---
                    Dim filtrosHistorialH As New List(Of String)()
                    filtrosHistorialH.Add("H.ORIGEN LIKE '%EXCEL%'")
                    filtrosHistorialH.Add("H.NIT = '" & nit & "'")
                    ' --- Filtros adicionales ---
                    If Me.txtidentiH.Text.Trim() <> "" Then filtrosHistorialH.Add("H.NO_IDENTIFICACION = '" & Me.txtidentiH.Text.Trim() & "'")
                    If Me.txtSecuaH.Text.Trim() <> "" Then filtrosHistorialH.Add("H.SECUENCIAL_KACTUS = '" & Me.txtSecuaH.Text.Trim() & "'")
                    If Me.ddlInforme.SelectedValue.Trim() <> "" Then filtrosHistorialH.Add("H.OBSERVACIONES = '" & Me.ddlInforme.SelectedValue.Trim().Replace("'", "''") & "'")
                    ' --- Filtro estado ---
                    Dim estadoSeleccionado As String = Me.ddlEstado.SelectedValue
                    Dim estadoTexto As String = ""
                    Select Case estadoSeleccionado
                        Case "1" : estadoTexto = "PAGADA"
                        Case "2" : estadoTexto = "CXC"
                        Case "3" : estadoTexto = "CASTIGADA"
                        Case "5" : estadoTexto = "CXC PARCIAL"
                        Case "6" : estadoTexto = "DP"
                    End Select
                    If estadoTexto <> "" Then
                        If estadoTexto = "CXC PARCIAL" Then
                            filtrosHistorialH.Add("C.ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'")
                        Else
                            filtrosHistorialH.Add("H.ESTADO_FINAL_PROCESO = '" & estadoTexto & "'")
                        End If
                    End If
                    ' 🔹 Campo de fecha según estado
                    Dim campoFecha As String = "H.FECHA_PAGO_CONTABILIZACIÓN"
                    If estadoTexto = "CXC" OrElse estadoTexto = "CXC PARCIAL" Then
                        campoFecha = "H.FECHA_ACUMULA"
                    End If
                    ' --- Filtro por fechas ---
                    If fechaIniH <> "" AndAlso fechaFinH <> "" Then
                        filtrosHistorialH.Add(campoFecha & " BETWEEN '" & fechaIniH & "' AND '" & fechaFinH & "'")
                    ElseIf fechaIniH <> "" Then
                        filtrosHistorialH.Add(campoFecha & " >= '" & fechaIniH & "'")
                    ElseIf fechaFinH <> "" Then
                        filtrosHistorialH.Add(campoFecha & " <= '" & fechaFinH & "'")
                    End If
                    Dim whereHistorialH As String = If(filtrosHistorialH.Count > 0, "WHERE " & String.Join(" AND ", filtrosHistorialH), "")
                    ' --- Campo de valor y label ---
                    Dim campoValor As String
                    Dim labelTipo As String
                    Select Case estadoTexto
                        Case "PAGADA", "DP"
                            campoValor = "H.VALOR_APROBADO"
                            labelTipo = "PAGADA"
                        Case "CXC PARCIAL"
                            campoValor = "C.FALTANTE"
                            labelTipo = "CXC"
                        Case Else
                            campoValor = "H.VALOR_CONTABILIDAD"
                            labelTipo = "CXC"
                    End Select
                    ' --- Consulta SQL con condición especial para PAGADAS ---
                    If estadoTexto = "PAGADA" Then
                        sql = "
                        WITH VALORES_HISPAGOS AS (
                            SELECT 
                                R.NO_RADICACION,
                                SUM(HP.VALAPR) AS VALOR_HISPAGOS
                            FROM " & database & "..RADICACIONES R
                            INNER JOIN " & database & "..HISPAGOS HP ON HP.NUMRAD = R.NUMRAD
                            WHERE HP.FECPAG <= '2024-12-31'
                            GROUP BY R.NO_RADICACION
                        )
                        SELECT 
                            SUM(
                                CASE 
                                    WHEN H.FECHA_PAGO_CONTABILIZACIÓN > '2024-12-31' THEN ISNULL(VH.VALOR_HISPAGOS, 0)
                                    ELSE TRY_CAST(H.VALOR_APROBADO AS FLOAT)
                                END
                            ) AS ValorTotal,
                            COUNT(*) AS TotalRegistros,
                            SUM(
                                CASE 
                                    WHEN (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT)) > 0 
                                    THEN (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT))
                                    ELSE 0
                                END
                            ) AS MayoresValores,
                            SUM(
                                CASE 
                                    WHEN (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT)) < 0 
                                    THEN (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT))
                                    ELSE 0
                                END
                            ) AS MenoresValores
                        FROM " & database & "..HISTORIAL_HUSI H
                        LEFT JOIN VALORES_HISPAGOS VH ON VH.NO_RADICACION = H.NO_RADICACION
                        " & whereHistorialH & "
                        "
                    Else
                        sql = "
                        SELECT 
                            SUM(TRY_CAST(" & campoValor & " AS FLOAT)) AS ValorTotal,
                            COUNT(*) AS TotalRegistros
                        FROM " & database & "..HISTORIAL_HUSI H
                        LEFT JOIN " & database & "..CONTABILIDAD C 
                            ON TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C.SECUENCIAL_INCAPACIDAD
                            AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                        " & whereHistorialH & " "
                    End If
                    ' --- Ejecutar consulta ---
                    ds = cls.CrearDS(sql)
                    If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                        Dim row = ds.Tables(0).Rows(0)
                        Dim valorTotal As Decimal = If(IsDBNull(row("ValorTotal")), 0, row("ValorTotal"))
                        Dim totalRegistrosH As Integer = If(IsDBNull(row("TotalRegistros")), 0, row("TotalRegistros"))
                        ' --- Ocultar todos los labels primero ---
                        lblCXCCH.Visible = False
                        lblCXTCH.Visible = False
                        lblPagadoH.Visible = False
                        lblPagadoTH.Visible = False
                        lblMayores.Visible = False
                        lblMayoresM.Visible = False
                        lblMenores.Visible = False
                        lblMenoresM.Visible = False
                        lblTotalHR.Visible = False
                        lblTotalHRR.Visible = False
                        lblaValorTH.Visible = False
                        lblaValorTTH.Visible = False
                        If labelTipo = "PAGADO" Then
                            lblPagadoH.Visible = True
                            lblPagadoTH.Visible = True
                            lblPagadoTH.Text = valorTotal.ToString("N0")
                            If estadoTexto = "PAGADA" Then
                                Dim mayoresValores As Decimal = If(IsDBNull(row("MayoresValores")), 0, row("MayoresValores"))
                                Dim menoresValores As Decimal = If(IsDBNull(row("MenoresValores")), 0, row("MenoresValores"))
                                lblMayores.Visible = True
                                lblMayoresM.Visible = True
                                lblMayoresM.Text = mayoresValores.ToString("N0")
                                lblMenores.Visible = True
                                lblMenoresM.Visible = True
                                lblMenoresM.Text = menoresValores.ToString("N0")
                            End If
                            lblTotalHR.Visible = True
                            lblTotalHRR.Visible = True
                            lblTotalHRR.Text = totalRegistrosH.ToString()
                            lblaValorTH.Visible = True
                            lblaValorTTH.Visible = True
                            lblaValorTTH.Text = valorTotal.ToString("N0")
                        Else
                            lblCXCCH.Visible = True
                            lblCXTCH.Visible = True
                            lblCXTCH.Text = valorTotal.ToString("N0")
                            lblTotalHR.Visible = True
                            lblTotalHRR.Visible = True
                            lblTotalHRR.Text = totalRegistrosH.ToString()
                            lblaValorTH.Visible = True
                            lblaValorTTH.Visible = True
                            lblaValorTTH.Text = valorTotal.ToString("N0")
                        End If
                    End If
                Case "contabilidad"
                    ' --- Listas para filtros ---
                    Dim filtrosContabH As New List(Of String)()
                    Dim filtrosContabC As New List(Of String)()
                    ' --- Filtros de fechas ---
                    If Me.txtBusFecIniRangoA.Text.Trim() <> "" AndAlso Me.txtBusFecFFRangoA.Text.Trim() <> "" Then
                        filtrosContabC.Add("C.FECHA_ACUMULA BETWEEN '" & Me.txtBusFecIniRangoA.Text.Trim() & "' AND '" & Me.txtBusFecFFRangoA.Text.Trim() & "'")
                    ElseIf Me.txtBusFecIniRangoA.Text.Trim() <> "" Then
                        filtrosContabC.Add("C.FECHA_ACUMULA >= '" & Me.txtBusFecIniRangoA.Text.Trim() & "'")
                    ElseIf Me.txtBusFecFFRangoA.Text.Trim() <> "" Then
                        filtrosContabC.Add("C.FECHA_ACUMULA <= '" & Me.txtBusFecFFRangoA.Text.Trim() & "'")
                    End If
                    ' --- Filtro por No. Identificación ---
                    If Me.txtBusNumIc.Text.Trim() <> "" Then
                        filtrosContabC.Add("C.NUMERO_IDENTIFICACION = '" & Me.txtBusNumIc.Text.Trim() & "'")
                        filtrosContabH.Add("H.NO_IDENTIFICACION = '" & Me.txtBusNumIc.Text.Trim() & "'")
                    End If
                    ' --- Filtro por Secuencial Kactus ---
                    If Me.txtSecuanK.Text.Trim() <> "" Then
                        filtrosContabH.Add("H.SECUENCIAL_KACTUS = '" & Me.txtSecuanK.Text.Trim() & "'")
                    End If
                    ' --- Filtro por Contingencia ---
                    If Me.txtContingenciaC.SelectedIndex <> -1 AndAlso Me.txtContingenciaC.SelectedValue <> "" Then
                        filtrosContabH.Add("H.CONTINGENCIA LIKE '%" & txtContingenciaC.SelectedValue & "%'")
                        filtrosContabC.Add("C.NOMBRE_CONCEPTO LIKE '%" & txtContingenciaC.SelectedValue & "%'")
                    End If
                    ' --- Preparar filtros para el subquery ---
                    Dim whereHExist As String = If(filtrosContabH.Count > 0, " AND " & String.Join(" AND ", filtrosContabH), "")
                    Dim whereC As String = If(filtrosContabC.Count > 0, " AND " & String.Join(" AND ", filtrosContabC), "")
                    ' --- Consulta SQL ---
                    sql = "
                        WITH ValoresConRelacion AS (
                            SELECT 
                                SUM(TRY_CAST(C.VALOR AS FLOAT)) AS ValorContable,
                                COUNT(*) AS RegistrosRelacionados
                            FROM " & database & "..CONTABILIDAD C
                            WHERE EXISTS (
                                SELECT 1 
                                FROM " & database & "..HISTORIAL_HUSI H
                                WHERE 
                                    (
                                        CAST(C.SECUENCIAL_INCAPACIDAD AS VARCHAR) = H.SECUENCIAL_KACTUS
                                        OR CAST(C.NUMERO_INCAPACIDAD AS VARCHAR) = H.SECUENCIAL_KACTUS
                                    )
                                    " & whereHExist & "
                            )
                            " & whereC & "
                        ),
                        ValoresSinRelacion AS (
                            SELECT 
                                SUM(TRY_CAST(C.VALOR AS FLOAT)) AS ValorContabilidad,
                                COUNT(*) AS RegistrosNoRelacionados
                            FROM " & database & "..CONTABILIDAD C
                            WHERE NOT EXISTS (
                                SELECT 1 
                                FROM " & database & "..HISTORIAL_HUSI H
                                WHERE 
                                    (
                                        CAST(C.SECUENCIAL_INCAPACIDAD AS VARCHAR) = H.SECUENCIAL_KACTUS
                                        OR CAST(C.NUMERO_INCAPACIDAD AS VARCHAR) = H.SECUENCIAL_KACTUS
                                    )
                            )
                            AND ISNULL(C.ORIGEN, '') <> 'EXCEL'
                            " & whereC & "
                        )
                        SELECT 
                            ISNULL(VR.ValorContable,0) AS ValorConRelacion,
                            ISNULL(VR.RegistrosRelacionados,0) AS TotalConRelacion,
                            ISNULL(VS.ValorContabilidad,0) AS ValorSinRelacion,
                            ISNULL(VS.RegistrosNoRelacionados,0) AS TotalSinRelacion
                        FROM ValoresConRelacion VR
                        CROSS JOIN ValoresSinRelacion VS; "
                    ds = cls.CrearDS(sql)
                    If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                        Dim row = ds.Tables(0).Rows(0)
                        Dim valorConRelacion As Decimal = If(IsDBNull(row("ValorConRelacion")), 0, row("ValorConRelacion"))
                        Dim totalConRelacion As Integer = If(IsDBNull(row("TotalConRelacion")), 0, row("TotalConRelacion"))
                        Dim valorSinRelacion As Decimal = If(IsDBNull(row("ValorSinRelacion")), 0, row("ValorSinRelacion"))
                        Dim totalSinRelacion As Integer = If(IsDBNull(row("TotalSinRelacion")), 0, row("TotalSinRelacion"))
                        Me.lblValorCC.Text = String.Format("{0:n0}", valorConRelacion)
                        Me.lblTotalRR.Text = String.Format("{0:n0}", totalConRelacion)
                        Me.lblValNN.Text = String.Format("{0:n0}", valorSinRelacion)
                        Me.lblTotalRNN.Text = String.Format("{0:n0}", totalSinRelacion)
                    Else
                        Me.lblValorCC.Text = "0"
                        Me.lblTotalRR.Text = "0"
                        Me.lblValNN.Text = "0"
                        Me.lblTotalRNN.Text = "0"
                    End If
            End Select
            btnExportarExcel.Visible = True
            btnExportarPdf.Visible = True
        Catch ex As Exception
            reportarError("Error en búsqueda: " & ex.Message)
        End Try
    End Sub
    Protected Sub ddlEstado_SelectedIndexChanged(sender As Object, e As EventArgs) Handles ddlEstado.SelectedIndexChanged
        CargarInforme()
    End Sub
    Private Sub CargarInforme()
        Try
            Dim estadoSeleccionado As String = Me.ddlEstado.SelectedValue.Trim()

            If String.IsNullOrEmpty(estadoSeleccionado) Then
                ddlInforme.Items.Clear()
                ddlInforme.Items.Add(New System.Web.UI.WebControls.ListItem("Seleccione...", ""))
                Exit Sub
            End If
            Dim estadoTexto As String = ""
            Select Case estadoSeleccionado
                Case "1" : estadoTexto = "PAGADA"
                Case "2" : estadoTexto = "CXC"
                Case "3" : estadoTexto = "CASTIGADA"
                Case "5" : estadoTexto = "CXC PARCIAL"
                Case "6" : estadoTexto = "DP"
            End Select
            Dim sql As String
            If estadoTexto = "CXC PARCIAL" Then
                sql = "
                SELECT DISTINCT H.OBSERVACIONES
                FROM " & database & "..HISTORIAL_HUSI H
                LEFT JOIN " & database & "..CONTABILIDAD C
                    ON TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C.SECUENCIAL_INCAPACIDAD
                    AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                WHERE C.ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'
                  AND H.ORIGEN LIKE '%EXCEL%'
                  AND H.OBSERVACIONES IS NOT NULL
                ORDER BY H.OBSERVACIONES"
            Else
                sql = "
                SELECT DISTINCT OBSERVACIONES
                FROM " & database & "..HISTORIAL_HUSI
                WHERE ESTADO_FINAL_PROCESO = '" & estadoTexto & "'
                  AND ORIGEN LIKE '%EXCEL%'
                  AND OBSERVACIONES IS NOT NULL
                ORDER BY OBSERVACIONES"
            End If
            Dim ds As DataSet = cls.CrearDS(sql)
            ddlInforme.Items.Clear()
            ddlInforme.Items.Add(New System.Web.UI.WebControls.ListItem("Seleccione...", ""))
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                For Each fila As DataRow In ds.Tables(0).Rows
                    Dim obs As String = fila("OBSERVACIONES").ToString().Trim()
                    ddlInforme.Items.Add(New System.Web.UI.WebControls.ListItem(obs, obs))
                Next
            End If
        Catch ex As Exception
            Me.lblError.Text = "Error cargando el filtro de Informe: " & ex.Message
        End Try
    End Sub
    Protected Sub txtEstados_SelectedIndexChanged(sender As Object, e As EventArgs)
        Try
            DropDownList1.Items.Clear()
            Dim itemDefault As New System.Web.UI.WebControls.ListItem()
            itemDefault.Text = "Seleccione..."
            itemDefault.Value = ""
            DropDownList1.Items.Add(itemDefault)
            If String.IsNullOrEmpty(txtEstados.SelectedValue) Then
                Return
            End If
            Dim estadoSeleccionado As String = txtEstados.SelectedItem.Text
            Dim query As String = "SELECT DISTINCT c.ESTADO_PROCESO_INICIAL " &
                          "FROM " & database & "..HISTORIAL_HUSI h " &
                          "INNER JOIN " & database & "..CONTABILIDAD c " &
                          "    ON TRY_CAST(h.SECUENCIAL_KACTUS AS INT) = c.SECUENCIAL_INCAPACIDAD " &
                          "WHERE h.ESTADO_FINAL_PROCESO = @EstadoFinal " &
                          "    AND c.ESTADO_PROCESO_INICIAL IS NOT NULL " &
                          "    AND TRY_CAST(h.SECUENCIAL_KACTUS AS INT) IS NOT NULL " &
                          "    AND h.SECUENCIAL_KACTUS NOT LIKE '%.%' " &
                          "ORDER BY c.ESTADO_PROCESO_INICIAL"
            Dim conn As New SqlConnection(ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
            Dim cmd As New SqlCommand(query, conn)
            Dim reader As SqlDataReader = Nothing
            Try
                cmd.Parameters.AddWithValue("@EstadoFinal", estadoSeleccionado)
                conn.Open()
                reader = cmd.ExecuteReader()
                While reader.Read()
                    If Not IsDBNull(reader("ESTADO_PROCESO_INICIAL")) Then
                        Dim subestado As String = reader("ESTADO_PROCESO_INICIAL").ToString()
                        Dim item As New System.Web.UI.WebControls.ListItem()
                        item.Text = subestado
                        item.Value = subestado
                        DropDownList1.Items.Add(item)
                    End If
                End While
            Finally
                If reader IsNot Nothing Then reader.Close()
                If conn IsNot Nothing Then conn.Close()
            End Try
        Catch ex As Exception
            lblError.Text = "Error al cargar subestados: " & ex.Message
            lblError.Visible = True
            imgError.Visible = True
        End Try
    End Sub
    Private Sub OcultarColumnaValorAprobado()
        Try
            For Each column As DataControlField In grdConfi.Columns
                If column.HeaderText IsNot Nothing AndAlso column.HeaderText.Contains("Valor Aprobado") Then
                    column.Visible = False
                    Exit For
                End If
            Next
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine("Error ocultando columna: " & ex.Message)
        End Try
    End Sub
    Private Sub MostrarColumnaValorAprobado()
        Try
            For Each column As DataControlField In grdConfi.Columns
                If column.HeaderText IsNot Nothing AndAlso column.HeaderText.Contains("Valor Aprobado") Then
                    column.Visible = True
                    Exit For
                End If
            Next
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine("Error mostrando columna: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnExportarExcel_Click(sender As Object, e As EventArgs) Handles btnExportarExcel.Click
        Try
            Dim tabActivo As String = Request.Form("activeTab")
            If String.IsNullOrEmpty(tabActivo) Then
                tabActivo = "general"
            End If
            Dim dsExportar As DataSet = ObtenerDatosCompletos()
            If dsExportar Is Nothing OrElse dsExportar.Tables.Count = 0 OrElse dsExportar.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No hay datos para exportar.")
                Exit Sub
            End If
            Dim dt As DataTable = dsExportar.Tables(0)
            Response.Clear()
            Response.Buffer = True
            Response.ContentType = "application/vnd.ms-excel"
            Response.Charset = "UTF-8"
            Response.ContentEncoding = System.Text.Encoding.UTF8
            Response.AddHeader("content-disposition", "attachment;filename=Reporte_" & tabActivo & "_" & DateTime.Now.ToString("yyyyMMdd_HHmmss") & ".xls")
            Using sw As New System.IO.StringWriter()
                Using hw As New HtmlTextWriter(sw)
                    hw.WriteLine("<style>td, th { border:1px solid #000; padding:4px; } th { background-color:#DCE6F1; }</style>")
                    hw.WriteLine("<table border='1'>")
                    hw.WriteLine("<tr>")
                    For Each col As DataColumn In dt.Columns
                        hw.WriteLine("<th>" & col.ColumnName & "</th>")
                    Next
                    hw.WriteLine("</tr>")
                    For Each row As DataRow In dt.Rows
                        hw.WriteLine("<tr>")
                        For Each col As DataColumn In dt.Columns
                            Dim valor As String = ""
                            If Not IsDBNull(row(col)) Then
                                Dim tipo As Type = col.DataType
                                If tipo Is GetType(DateTime) Then
                                    Dim fecha As DateTime = Convert.ToDateTime(row(col))
                                    valor = fecha.ToString("dd/MM/yyyy")
                                Else
                                    valor = row(col).ToString().Trim()
                                End If
                            End If
                            hw.WriteLine("<td>" & valor & "</td>")
                        Next
                        hw.WriteLine("</tr>")
                    Next
                    hw.WriteLine("</table>")
                End Using
                Response.Write(sw.ToString())
                Response.End()
            End Using
        Catch ex As Exception
            reportarError("Error al exportar a Excel: " & ex.Message)
        End Try
    End Sub
    Private Function ObtenerDatosCompletos() As DataSet
        Try
            Dim nit As String
            Dim filtrosComunes As New List(Of String)
            sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            nit = ds.Tables(0).Rows(0)("NIT").ToString()
            filtrosComunes.Add("H.NIT = '" & nit & "'")
            If Me.txtBusNumRad.Text.Trim() <> "" Then filtrosComunes.Add("H.NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "'")
            If Me.txtBusNumIdent.Text.Trim() <> "" Then filtrosComunes.Add("H.NO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "'")
            If Me.txtBusFecFF.Text.Trim() <> "" Then filtrosComunes.Add("H.SECUENCIAL_KACTUS LIKE '%" & Me.txtBusFecFF.Text.Trim() & "%'")
            If Me.txtContingencia.SelectedIndex <> -1 AndAlso Me.txtContingencia.SelectedValue <> "" Then
                filtrosComunes.Add("H.CONTINGENCIA LIKE '%" & txtContingencia.SelectedValue & "%'")
            End If
            Dim tabActivo As String = Request.Form("activeTab")
            If String.IsNullOrEmpty(tabActivo) Then
                tabActivo = "general"
            End If
            Dim sqlFinal As String = ""
            Select Case tabActivo.ToLower()
                Case "general"
                    Dim filtroFechaRecepcion As String = ""
                    If Me.txtBusFecIni.Text.Trim() <> "" AndAlso Me.txtBusFecFin.Text.Trim() <> "" Then
                        filtroFechaRecepcion = "R.FECHA_RECEPCION BETWEEN '" & Me.txtBusFecIni.Text.Trim() & "' AND '" & Me.txtBusFecFin.Text.Trim() & "'"
                    ElseIf Me.txtBusFecIni.Text.Trim() <> "" Then
                        filtroFechaRecepcion = "R.FECHA_RECEPCION >= '" & Me.txtBusFecIni.Text.Trim() & "'"
                    ElseIf Me.txtBusFecFin.Text.Trim() <> "" Then
                        filtroFechaRecepcion = "R.FECHA_RECEPCION <= '" & Me.txtBusFecFin.Text.Trim() & "'"
                    End If
                    Dim condiciones As New List(Of String)(filtrosComunes)
                    If filtroFechaRecepcion <> "" Then condiciones.Add(filtroFechaRecepcion)
                    sqlFinal = "
                WITH H AS (
                    SELECT *,
                        CASE 
                            WHEN CHARINDEX('-', SECUENCIAL_KACTUS) > 0 
                                THEN LTRIM(RTRIM(SUBSTRING(SECUENCIAL_KACTUS, 1, CHARINDEX('-', SECUENCIAL_KACTUS) - 1)))
                            ELSE LTRIM(RTRIM(SECUENCIAL_KACTUS))
                        END AS SECUENCIAL_BASE
                    FROM " & database & "..HISTORIAL_HUSI
                ),
                R_UNICA AS (
                    SELECT 
                        NO_RADICACION,
                        MAX(FECHA_RECEPCION) AS FECHA_RECEPCION
                    FROM " & database & "..RADICACIONES
                    WHERE ISNULL(ESTADO_INCAPACIDAD, 0) NOT IN (6, 8)
                    " & If(filtroFechaRecepcion <> "", " AND " & filtroFechaRecepcion, "") & "
                    GROUP BY NO_RADICACION
                ),
                C_AGRUPADO AS (
                    SELECT 
                        CASE 
                            WHEN CHARINDEX('-', CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))) > 0 
                                THEN LTRIM(RTRIM(SUBSTRING(CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50)), 1, CHARINDEX('-', CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))) - 1)))
                            ELSE LTRIM(RTRIM(CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))))
                        END AS SECUENCIAL_BASE,
                        SUM(ISNULL(CAST(CANTIDAD AS INT), 0)) AS CANTIDAD_TOTAL
                    FROM " & database & "..CONTABILIDAD
                    GROUP BY 
                        CASE 
                            WHEN CHARINDEX('-', CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))) > 0 
                                THEN LTRIM(RTRIM(SUBSTRING(CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50)), 1, CHARINDEX('-', CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))) - 1)))
                            ELSE LTRIM(RTRIM(CAST(SECUENCIAL_INCAPACIDAD AS VARCHAR(50))))
                        END
                )
                SELECT 
                    H.*,
                    ISNULL(C_AGRUPADO.CANTIDAD_TOTAL, 0) AS CANTIDAD
                FROM H
                INNER JOIN R_UNICA R 
                    ON LTRIM(RTRIM(CAST(H.NO_RADICACION AS VARCHAR(50)))) = LTRIM(RTRIM(CAST(R.NO_RADICACION AS VARCHAR(50))))
                LEFT JOIN C_AGRUPADO 
                    ON LTRIM(RTRIM(CAST(H.SECUENCIAL_BASE AS VARCHAR(50)))) = LTRIM(RTRIM(CAST(C_AGRUPADO.SECUENCIAL_BASE AS VARCHAR(50))))
                " & If(condiciones.Count > 0 AndAlso condiciones.Any(Function(c) c <> filtroFechaRecepcion),
                    "WHERE " & String.Join(" AND ", condiciones.Where(Function(c) c <> filtroFechaRecepcion)),
                    "") & "
                ORDER BY R.FECHA_RECEPCION DESC, H.ANO_RECEPCION DESC"
                Case "estados"
                    Dim condicionesEstados As New List(Of String)
                    condicionesEstados.Add("H.NIT = '" & nit & "'")
                    Dim estado As String = ""
                    Dim campoFecha As String = "H.FECHA_ACUMULA"
                    Dim estadoSeleccionado As String = ""
                    If txtEstados.SelectedIndex <> -1 AndAlso txtEstados.SelectedValue <> "" Then
                        estadoSeleccionado = txtEstados.SelectedValue
                        Select Case txtEstados.SelectedValue
                            Case "1"
                                estado = "PAGADA"
                                campoFecha = "H.FECHA_PAGO_CONTABILIZACIÓN"
                            Case "2"
                                estado = "CXC"
                                campoFecha = "H.FECHA_ACUMULA"
                            Case "3"
                                estado = "CASTIGADA"
                                campoFecha = "H.FECHA_ACUMULA"
                            Case "5"
                                estado = "CXC PAGO PARCIAL"
                                campoFecha = "H.FECHA_ACUMULA"
                            Case "6"
                                estado = "DP"
                                campoFecha = "H.FECHA_PAGO_CONTABILIZACIÓN"
                        End Select
                        If estado <> "" Then
                            If estadoSeleccionado = "5" Then
                                condicionesEstados.Add("C.ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'")
                            Else
                                condicionesEstados.Add("H.ESTADO_FINAL_PROCESO = '" & estado & "'")
                            End If
                        End If
                    End If
                    If DropDownList1.SelectedIndex <> -1 AndAlso DropDownList1.SelectedValue <> "" Then
                        condicionesEstados.Add("C.ESTADO_PROCESO_INICIAL = '" & DropDownList1.SelectedValue.Replace("'", "''") & "'")
                    End If
                    If chkConAnticipo.Checked AndAlso estadoSeleccionado = "1" Then
                        condicionesEstados.Add("H.CONTINGENCIA LIKE '%maternidad%'")
                        condicionesEstados.Add("C.ANTICIPO > 0")
                        condicionesEstados.Add("TRY_CAST(H.VALOR_APROBADO AS BIGINT) > ISNULL(H.VALOR_CONTABILIDAD, 0)")
                        condicionesEstados.Add("ISNULL(H.DIAS_CONTABILIDAD, 0) < TRY_CAST(H.DIAS_RECONOCIDOS AS BIGINT)")
                    End If
                    If Me.txtFecRangoI.Text.Trim() <> "" AndAlso Me.txtFecRangoF.Text.Trim() <> "" Then
                        condicionesEstados.Add(campoFecha & " BETWEEN '" & Me.txtFecRangoI.Text.Trim() & "' AND '" & Me.txtFecRangoF.Text.Trim() & "'")
                    ElseIf Me.txtFecRangoI.Text.Trim() <> "" Then
                        condicionesEstados.Add(campoFecha & " >= '" & Me.txtFecRangoI.Text.Trim() & "'")
                    ElseIf Me.txtFecRangoF.Text.Trim() <> "" Then
                        condicionesEstados.Add(campoFecha & " <= '" & Me.txtFecRangoF.Text.Trim() & "'")
                    End If
                    Dim whereClause As String = ""
                    If condicionesEstados.Count > 0 Then
                        whereClause = "WHERE " & String.Join(" AND ", condicionesEstados)
                    End If
                    sqlFinal = "
                SELECT H.*,
                       H.DIAS_CONTABILIDAD AS CANTIDAD,
                       C.ESTADO_PROCESO_INICIAL,
                       C.ANTICIPO,
                       C.VALOR AS VALOR_APROBADO_CONTABILIDAD
                FROM " & database & "..HISTORIAL_HUSI H
                LEFT JOIN " & database & "..CONTABILIDAD C 
                    ON TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C.SECUENCIAL_INCAPACIDAD
                    AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                " & whereClause & "
                ORDER BY " & campoFecha & " DESC, H.ANO_RECEPCION DESC"

                Case "pagos"
                    Dim filtrosCartera As String = ""
                    Dim filtrosWhere As New List(Of String)()

                    ' Filtro de fechas para CARTERA
                    If Me.txtBusFecIniRango.Text.Trim() <> "" AndAlso Me.txtBusFecFFRango.Text.Trim() <> "" Then
                        filtrosCartera = "WHERE FECHA_PAGO BETWEEN '" & Me.txtBusFecIniRango.Text.Trim() & "' AND '" & Me.txtBusFecFFRango.Text.Trim() & "'"
                    End If

                    ' Filtros obligatorios en WHERE
                    filtrosWhere.Add("RCP.rn = 1")
                    filtrosWhere.Add("H.NIT = '" & nit & "'")
                    filtrosWhere.Add("H.FECHA_ACUMULA IS NOT NULL")
                    filtrosWhere.Add("H.ESTADO_FINAL_PROCESO IN ('PAGADA', 'DP')")

                    ' Filtro de fechas para HISTORIAL_HUSI (FECHA_PAGO_CONTABILIZACIÓN)
                    If Me.txtBusFecIniRango.Text.Trim() <> "" AndAlso Me.txtBusFecFFRango.Text.Trim() <> "" Then
                        filtrosWhere.Add("H.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '" & Me.txtBusFecIniRango.Text.Trim() & "' AND '" & Me.txtBusFecFFRango.Text.Trim() & "'")
                    End If

                    ' Filtros opcionales (solo si tienen valor)
                    If Me.txtidenti.Text.Trim() <> "" Then
                        filtrosWhere.Add("H.NO_IDENTIFICACION = '" & Me.txtidenti.Text.Trim() & "'")
                    End If

                    If Me.txtSecua.Text.Trim() <> "" Then
                        filtrosWhere.Add("H.SECUENCIAL_KACTUS = '" & Me.txtSecua.Text.Trim() & "'")
                    End If

                    If Me.txtRchusi.Text.Trim() <> "" Then
                        filtrosWhere.Add("RCP.NUMCOMPAG = '" & Me.txtRchusi.Text.Trim() & "'")
                    End If

                    Dim whereClause As String = "WHERE " & String.Join(" AND ", filtrosWhere)

                    sqlFinal = "
WITH CarteraFiltrada AS (
    SELECT 
        CAST(RECIBO_CAJA AS VARCHAR(50)) AS ReciboCaja,
        TRY_CAST(VALOR_PAGADO AS FLOAT) AS ValorPagado
    FROM " & database & "..CARTERA
    " & filtrosCartera & "
),
RadicacionConPrioridad AS (
    SELECT 
        HI.NUMCOMPAG,
        HI.NUMRAD,
        TRY_CAST(HI.VALAPR AS FLOAT) AS VALAPR,
        HI.NUMDIAREC,
        HI.FECPAG,
        R.NO_RADICACION,
        R.TXTMEDTELCTO,
        ROW_NUMBER() OVER (
            PARTITION BY HI.NUMCOMPAG, HI.NUMRAD 
            ORDER BY R.NUMRAD
        ) AS rn
    FROM " & database & "..HISPAGOS HI
    INNER JOIN CarteraFiltrada C ON C.ReciboCaja = HI.NUMCOMPAG
    LEFT JOIN " & database & "..RADICACIONES R ON R.NUMRAD = HI.NUMRAD
)
SELECT 
    CA.ReciboCaja AS RECIBO_CAJA,
    RCP.NUMCOMPAG AS RC_HUSI,
    RCP.NUMRAD,
    H.NO_RADICACION,
    H.SECUENCIAL_KACTUS,
    H.NO_IDENTIFICACION,
    H.APELLIDOS_NOMBRES,
    H.FECHA_INICIO_INCAPACIDAD,
    H.FECHA_FIN_INCAPACIDAD,
    H.DIAS_INCAPACIDAD,
    H.ESTADO_FINAL_PROCESO,
    CA.ValorPagado AS VALOR_PAGADO,
    RCP.VALAPR AS VALOR_APROBADO,
    (CA.ValorPagado - RCP.VALAPR) AS DIFERENCIA,
    RCP.NUMDIAREC AS CANTIDAD,
    RCP.FECPAG AS FECHA_PAGO,
    H.FECHA_PAGO_CONTABILIZACIÓN,
    H.VALOR_CONTABILIDAD,
    H.FECHA_ACUMULA,
    H.ESTADO_CARGUE_INICIAL
FROM RadicacionConPrioridad RCP
INNER JOIN CarteraFiltrada CA ON CA.ReciboCaja = RCP.NUMCOMPAG
LEFT JOIN " & database & "..HISTORIAL_HUSI H ON (
    -- CONDICIÓN 1: Match por NO_RADICACION cuando ambos tienen valor
    (H.NO_RADICACION <> '' AND RCP.NO_RADICACION = H.NO_RADICACION)
    OR 
    -- CONDICIÓN 2: Match por SECUENCIAL_KACTUS cuando NO_RADICACION está vacío
    (
        (H.NO_RADICACION IS NULL OR H.NO_RADICACION = '')
        AND RCP.TXTMEDTELCTO <> ''
        AND H.SECUENCIAL_KACTUS <> ''
        AND RCP.TXTMEDTELCTO = H.SECUENCIAL_KACTUS
        AND H.SECUENCIAL_KACTUS NOT LIKE '%-%'
    )
)
" & whereClause & "
ORDER BY CA.ReciboCaja"

                Case "historia"
                    Dim filtrosHistoria As New List(Of String)()
                    filtrosHistoria.Add("H.NIT = '" & nit & "'")
                    filtrosHistoria.Add("H.ORIGEN LIKE '%EXCEL%'")
                    If Me.txtSecuaH.Text.Trim() <> "" Then
                        filtrosHistoria.Add("LEFT(H.SECUENCIAL_KACTUS, CHARINDEX('-', H.SECUENCIAL_KACTUS + '-') - 1) LIKE '%" & Me.txtSecuaH.Text.Trim() & "%'")
                    End If
                    If Me.ddlInforme.SelectedValue.Trim() <> "" Then
                        filtrosHistoria.Add("H.OBSERVACIONES = '" & Me.ddlInforme.SelectedValue.Trim().Replace("'", "''") & "'")
                    End If
                    If Me.txtidentiH.Text.Trim() <> "" Then
                        filtrosHistoria.Add("H.NO_IDENTIFICACION LIKE '%" & Me.txtidentiH.Text.Trim() & "%'")
                    End If
                    Dim estadoValor As String = ""
                    If Me.ddlEstado.SelectedValue <> "" Then
                        Select Case Me.ddlEstado.SelectedValue
                            Case "1" : estadoValor = "PAGADA"
                            Case "2" : estadoValor = "CXC"
                            Case "3" : estadoValor = "CASTIGADA"
                            Case "5" : estadoValor = "CXC PARCIAL"
                            Case "6" : estadoValor = "DP"
                        End Select
                        If estadoValor <> "" Then
                            If estadoValor = "CXC PARCIAL" Then
                                filtrosHistoria.Add("C.ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'")
                            Else
                                filtrosHistoria.Add("H.ESTADO_FINAL_PROCESO = '" & estadoValor & "'")
                            End If
                        End If
                    End If
                    Dim campoFecha As String = "H.FECHA_PAGO_CONTABILIZACIÓN"
                    If estadoValor = "CXC" OrElse estadoValor = "CXC PARCIAL" Then
                        campoFecha = "H.FECHA_ACUMULA"
                    End If
                    If Me.txtFecI.Text.Trim() <> "" AndAlso Me.txtFecF.Text.Trim() <> "" Then
                        filtrosHistoria.Add(campoFecha & " BETWEEN '" & Me.txtFecI.Text.Trim() & "' AND '" & Me.txtFecF.Text.Trim() & "'")
                    ElseIf Me.txtFecI.Text.Trim() <> "" Then
                        filtrosHistoria.Add(campoFecha & " >= '" & Me.txtFecI.Text.Trim() & "'")
                    ElseIf Me.txtFecF.Text.Trim() <> "" Then
                        filtrosHistoria.Add(campoFecha & " <= '" & Me.txtFecF.Text.Trim() & "'")
                    End If
                    Dim whereHistoria As String = "WHERE " & String.Join(" AND ", filtrosHistoria)
                    sqlFinal = "
                    SELECT 
                        H.NO_RADICACION,
                        H.SECUENCIAL_KACTUS,
                        LEFT(H.SECUENCIAL_KACTUS, CHARINDEX('-', H.SECUENCIAL_KACTUS + '-') - 1) AS SECUENCIAL_BASE,
                        H.NO_IDENTIFICACION,
                        H.APELLIDOS_NOMBRES,
                        H.FECHA_INICIO_INCAPACIDAD,
                        H.FECHA_FIN_INCAPACIDAD,
                        H.DIAS_INCAPACIDAD,
                        H.ESTADO_FINAL_PROCESO,
                        H.RC_HUSI,
                        H.VALOR_CONTABILIDAD,
                        H.ESTADO_CARGUE_INICIAL,
                        H.FECHA_PAGO_CONTABILIZACIÓN,
                        H.VALOR_APROBADO,
                        H.DIAS_CONTABILIDAD AS CANTIDAD,
                        H.FECHA_ACUMULA
                    FROM " & database & "..HISTORIAL_HUSI H
                    LEFT JOIN " & database & "..CONTABILIDAD C 
                        ON TRY_CAST(H.SECUENCIAL_KACTUS AS INT) = C.SECUENCIAL_INCAPACIDAD
                        AND H.SECUENCIAL_KACTUS NOT LIKE '%.%'
                    " & whereHistoria & "
                    ORDER BY " & campoFecha & " DESC"
                Case "contabilidad"
                    Dim filtrosCompletos As New List(Of String)(filtrosComunes)
                    If Me.txtBusFecIniRangoA.Text.Trim() <> "" AndAlso Me.txtBusFecFFRangoA.Text.Trim() <> "" Then
                        filtrosCompletos.Add("C.FECHA_ACUMULA BETWEEN '" & Me.txtBusFecIniRangoA.Text.Trim() & "' AND '" & Me.txtBusFecFFRangoA.Text.Trim() & "'")
                    End If
                    If Me.txtBusNumIc.Text.Trim() <> "" Then
                        filtrosCompletos.Add("H.NO_IDENTIFICACION = '" & Me.txtBusNumIc.Text.Trim() & "'")
                    End If
                    If Me.txtSecuanK.Text.Trim() <> "" Then
                        filtrosCompletos.Add("H.SECUENCIAL_KACTUS = '" & Me.txtSecuanK.Text.Trim() & "'")
                    End If
                    If Me.txtContingenciaC.SelectedIndex <> -1 AndAlso Me.txtContingenciaC.SelectedValue <> "" Then
                        filtrosCompletos.Add("C.NOMBRE_CONCEPTO LIKE '%" & txtContingenciaC.SelectedValue & "%'")
                    End If
                    filtrosCompletos.Add("C.ORIGEN = 'NUEVO'")
                    sqlFinal = "
                SELECT 
                    C.SECUENCIAL_INCAPACIDAD,
                    H.NO_RADICACION,
                    H.SECUENCIAL_KACTUS,
                    H.NO_IDENTIFICACION,
                    H.FECHA_INICIO_INCAPACIDAD,
                    H.FECHA_FIN_INCAPACIDAD,
                    C.CANTIDAD,
                    H.DIAS_INCAPACIDAD,
                    H.FECHA_PAGO_CONTABILIZACIÓN,
                    H.ESTADO_FINAL_PROCESO,
                    H.RC_HUSI,
                    COALESCE(C.VALOR, H.VALOR_CONTABILIDAD) AS VALOR_CONTABILIDAD,
                    H.VALOR_APROBADO, 
                    H.ESTADO_CARGUE_INICIAL,
                    C.FECHA_ACUMULA
                FROM " & database & "..CONTABILIDAD C
                LEFT JOIN " & database & "..HISTORIAL_HUSI H ON CAST(C.SECUENCIAL_INCAPACIDAD AS VARCHAR) = H.SECUENCIAL_KACTUS 
                " & If(filtrosCompletos.Count > 0, "WHERE " & String.Join(" AND ", filtrosCompletos), "") & "
                ORDER BY C.FECHA_ACUMULA DESC"
            End Select
            If String.IsNullOrWhiteSpace(sqlFinal) Then
                reportarError("No se pudo construir la consulta para el tab: " & tabActivo)
                Return Nothing
            End If
            Return cls.CrearDS(sqlFinal)
        Catch ex As Exception
            reportarError("Error al obtener datos completos: " & ex.Message & " | Tab: " & Request.Form("activeTab"))
            Return Nothing
        End Try
    End Function
    Protected Sub btnExportarPdf_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnExportarPdf.Click
        Try
            Dim dt As DataTable = TryCast(Session("resultadoBusqueda"), DataTable)
            If dt Is Nothing OrElse dt.Rows.Count = 0 Then
                reportarAdvertencia("No hay datos para exportar.")
                Return
            End If
            sql = "SELECT EMPRESA FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            Dim empresa = ds.Tables(0).Rows(0)("EMPRESA").ToString()
            Dim fechaReporte As String = DateTime.Now.ToString("dd/MM/yyyy HH:mm")
            Dim totalRegistros As Integer = dt.Rows.Count
            Dim totalHusi As Long = dt.AsEnumerable().Sum(Function(r) ToSafeInt64(r("VALOR_HUSI")))
            Dim totalAprobado As Long = dt.AsEnumerable().Sum(Function(r) ToSafeInt64(r("VALOR_APROBADO")))
            Dim ms As New MemoryStream()
            Dim pdfWriter As New PdfWriter(ms)
            Dim pdfDoc As New PdfDocument(pdfWriter)
            Dim document As New Document(pdfDoc)
            Dim titleFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_BOLD)
            Dim normalFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA)
            Dim italicFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_OBLIQUE)
            Dim azulOscuro = New DeviceRgb(0, 70, 127)
            document.Add(New Paragraph("REPORTE GERENCIAL - HISTÓRICO HUSI").SetFont(titleFont).SetFontSize(16))
            document.Add(New Paragraph("Fecha de generación: " & fechaReporte).SetFont(normalFont))
            document.Add(New Paragraph("Empresa: " & empresa).SetFont(normalFont))
            document.Add(New Paragraph(" "))
            document.Add(New Paragraph("Resumen general:").SetFont(titleFont).SetFontSize(12).SetFontColor(azulOscuro))
            document.Add(New Paragraph("• Registros procesados: " & totalRegistros).SetFont(normalFont))
            document.Add(New Paragraph("• Valor total HUSI: $" & String.Format("{0:n0}", totalHusi)).SetFont(normalFont))
            document.Add(New Paragraph("• Valor total aprobado: $" & String.Format("{0:n0}", totalAprobado)).SetFont(normalFont))
            document.Add(New Paragraph(" "))
            Dim tablaEstado = CrearTablaGerencial(3, {"Estado", "Cantidad", "Valor HUSI"})
            For Each group In dt.AsEnumerable().GroupBy(Function(r) If(IsDBNull(r("ESTADO_CARGUE_INICIAL")), "SIN ESTADO", r("ESTADO_CARGUE_INICIAL").ToString()))
                Dim count = group.Count()
                Dim suma = group.Sum(Function(r) ToSafeInt64(r("VALOR_HUSI")))
                AgregarFila(tablaEstado, {group.Key, count.ToString(), "$" & String.Format("{0:n0}", suma)})
            Next
            document.Add(New Paragraph("Totales por Estado:").SetFont(titleFont).SetFontSize(12).SetFontColor(azulOscuro))
            document.Add(tablaEstado)
            document.Add(New Paragraph(" "))
            Dim tablaPersona = CrearTablaGerencial(3, {"Identificación", "Cantidad", "Valor HUSI"})
            For Each group In dt.AsEnumerable().GroupBy(Function(r) r("NO_IDENTIFICACION").ToString()).OrderByDescending(Function(g) g.Count()).Take(10)
                Dim suma = group.Sum(Function(r) ToSafeInt64(r("VALOR_HUSI")))

                AgregarFila(tablaPersona, {group.Key, group.Count.ToString(), "$" & String.Format("{0:n0}", suma)})
            Next
            document.Add(New Paragraph("Totales por Persona (Top 10):").SetFont(titleFont).SetFontSize(12).SetFontColor(azulOscuro))
            document.Add(tablaPersona)
            document.Add(New Paragraph("(Solo se muestran las 10 primeras personas)").SetFont(italicFont).SetFontSize(8))
            document.Add(New Paragraph(" "))
            Dim tablaMes = CrearTablaGerencial(3, {"Mes", "Cantidad", "Valor HUSI"})
            For Each group In dt.AsEnumerable().GroupBy(Function(r)
                                                            If IsDBNull(r("FECHA_INICIO_INCAPACIDAD")) Then Return "SIN FECHA"
                                                            Return Convert.ToDateTime(r("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM")
                                                        End Function).OrderBy(Function(g) g.Key)
                Dim suma = group.Sum(Function(r) ToSafeInt64(r("VALOR_HUSI")))
                AgregarFila(tablaMes, {group.Key, group.Count.ToString(), "$" & String.Format("{0:n0}", suma)})
            Next
            document.Add(New Paragraph("Totales por Mes:").SetFont(titleFont).SetFontSize(12).SetFontColor(azulOscuro))
            document.Add(tablaMes)
            document.Add(New Paragraph(" "))
            Dim tablaCont = CrearTablaGerencial(3, {"Contingencia", "Cantidad", "Valor HUSI"})
            For Each group In dt.AsEnumerable().GroupBy(Function(r) If(IsDBNull(r("CONTINGENCIA")), "SIN CONTINGENCIA", r("CONTINGENCIA").ToString()))
                Dim suma = group.Sum(Function(r) ToSafeInt64(r("VALOR_HUSI")))
                AgregarFila(tablaCont, {group.Key, group.Count.ToString(), "$" & String.Format("{0:n0}", suma)})
            Next
            document.Add(New Paragraph("Totales por Tipo de Contingencia:").SetFont(titleFont).SetFontSize(12).SetFontColor(azulOscuro))
            document.Add(tablaCont)
            document.Add(New Paragraph(" "))
            document.Add(New Paragraph("Reporte generado automáticamente por el sistema FFincap.").SetFont(italicFont).SetFontSize(8))
            document.Close()
            Dim bytes As Byte() = ms.ToArray()
            Response.Clear()
            Response.ContentType = "application/pdf"
            Response.AddHeader("Content-Disposition", "attachment; filename=ReporteGerencial_HUSI.pdf")
            Response.OutputStream.Write(bytes, 0, bytes.Length)
            Response.Flush()
            Response.End()
        Catch ex As Exception
            reportarError("Error al generar el PDF: " & ex.Message)
        End Try
    End Sub
    Private Function CrearTablaGerencial(ByVal numCols As Integer, ByVal headers As String()) As iText.Layout.Element.Table
        Dim tabla As New iText.Layout.Element.Table(iText.Layout.Properties.UnitValue.CreatePercentArray(numCols))
        tabla.UseAllAvailableWidth()
        Dim encabezadoColor As iText.Kernel.Colors.Color = New iText.Kernel.Colors.DeviceRgb(230, 230, 250)
        Dim fontHeader As iText.Kernel.Font.PdfFont = iText.Kernel.Font.PdfFontFactory.CreateFont(iText.IO.Font.Constants.StandardFonts.HELVETICA_BOLD)
        For Each h In headers
            Dim celdaEncabezado As New iText.Layout.Element.Cell()
            celdaEncabezado.Add(New iText.Layout.Element.Paragraph(h).SetFont(fontHeader).SetFontSize(11).SetFontColor(iText.Kernel.Colors.ColorConstants.BLACK))
            celdaEncabezado.SetBackgroundColor(encabezadoColor)
            celdaEncabezado.SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER)
            celdaEncabezado.SetPadding(6)
            tabla.AddHeaderCell(celdaEncabezado)
        Next
        Return tabla
    End Function
    Private Function ToSafeInt64(value As Object) As Long
        Try
            If IsDBNull(value) OrElse value Is Nothing Then Return 0
            Dim str = value.ToString().Replace(".", "").Replace(",", "").Trim()
            If Long.TryParse(str, Nothing) Then
                Return Convert.ToInt64(str)
            End If
            Return 0
        Catch
            Return 0
        End Try
    End Function
    Private Sub AgregarFila(ByRef tabla As iText.Layout.Element.Table, ByVal campos As String())
        Dim fontCell As iText.Kernel.Font.PdfFont = iText.Kernel.Font.PdfFontFactory.CreateFont(iText.IO.Font.Constants.StandardFonts.HELVETICA)
        For Each c In campos
            Dim celda As New iText.Layout.Element.Cell()
            celda.Add(New iText.Layout.Element.Paragraph(c).SetFont(fontCell).SetFontSize(10))
            celda.SetPadding(5)
            celda.SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER)
            tabla.AddCell(celda)
        Next
    End Sub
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
    Private Sub OcultarControles(ByVal controls As ControlCollection, ByVal prefijos As String())
        For Each ctrl As System.Web.UI.Control In controls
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
