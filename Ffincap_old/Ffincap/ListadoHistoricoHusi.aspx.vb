Imports System.IO
Imports System.Numerics
Imports iText.Kernel.Pdf
Imports iText.Layout
Imports iText.Layout.Element
Imports iText.Layout.Properties
Imports iText.Kernel.Colors
Imports iText.IO.Font.Constants
Imports iText.Kernel.Font
Imports iText.Layout.Borders
Imports System.Linq
Imports DocumentFormat.OpenXml.Spreadsheet
Imports System.Data
Imports System.Web.UI
Imports System.Web.UI.Control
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
                Response.Redirect("~/IncapacidadesHusi.aspx?numRadicado=" & numRadicado, False)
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
    Private Sub cargarListado()
        Try
            sql = "SELECT NIT 
               FROM " & database & "..EMPRESAS 
               WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            Dim nit = ds.Tables(0).Rows(0)("NIT").ToString()
            sql = "
WITH CTE AS (
    SELECT *,
           ROW_NUMBER() OVER (
               PARTITION BY SECUENCIAL_KACTUS 
               ORDER BY DIAS_RECONOCIDOS DESC
           ) AS rn
    FROM " & database & "..HISTORIAL_HUSI
    WHERE NIT = '" & nit & "'
)
SELECT TOP 100 *,
       CASE 
           WHEN TRY_CAST(REPLACE(PERIODO_PLANTILLA, '.', '') AS INT) < 2025 THEN
               COALESCE(
                   TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_HUSI, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)), 0
               ) +
               COALESCE(
                   TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_AJUSTE, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)), 0
               )
           ELSE
               COALESCE(
                   TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_CONTABILIDAD, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)), 0
               )
       END AS VALOR_TOTAL
FROM CTE
WHERE rn = 1
ORDER BY ANO_RECEPCION DESC"

            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe historial")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
            sql = "   SELECT
    -- ValorInc: VALOR_HUSI (CXC) + VALOR_AJUSTE (excepto 2025-01-31) + VALOR_HUSI de periodo 2025
    ISNULL((
        SELECT SUM(
            TRY_CAST(
                NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_HUSI, '.', ''), ',', '.'))), '') 
                AS DECIMAL(18,2)
            )
        )
        FROM HISTORIAL_HUSI
        WHERE OBSERVACIONES IN (
            'CXC Informe 1','CXC Informe 2','CXC Informe 3',
            'CXC Informe 4','CXC Informe 5','CXC Informe 6','CXC Informe 7'
        )
    ), 0)
    +
    ISNULL((
        SELECT SUM(
            CASE 
                WHEN (FECHA_ACUMULA <> '2025-01-31' OR FECHA_ACUMULA IS NULL) 
                THEN TRY_CAST(
                    NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_AJUSTE, '.', ''), ',', '.'))), '') 
                    AS DECIMAL(18,2)
                )
                ELSE 0
            END
        )
        FROM HISTORIAL_HUSI
        WHERE OBSERVACIONES IN (
            'CXC Informe 1','CXC Informe 2','CXC Informe 3',
            'CXC Informe 4','CXC Informe 5','CXC Informe 6','CXC Informe 7'
        )
    ), 0)
    +
    ISNULL((
        SELECT SUM(ISNULL(VALOR, 0))
        FROM CONTABILIDAD
    ), 0) AS ValorInc,


    -- RECIBO_CAJA sumando desde HISPAGOS
    ISNULL((
        SELECT SUM(
            TRY_CAST(
                NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(HP.VALAPR, '.', ''), ',', '.'))), '') 
                AS DECIMAL(18,2)
            )
        )
        FROM HISPAGOS HP
        WHERE CAST(HP.NUMCOMPAG AS VARCHAR(50)) IN (
            SELECT CAST(C.RECIBO_CAJA AS VARCHAR(50))
            FROM CARTERA C
            WHERE C.RECIBO_CAJA IS NOT NULL
        )
    ), 0) AS ValAprob,


    -- Total de registros
    (SELECT COUNT(*) FROM HISTORIAL_HUSI) AS TotalRegistros,

    -- Total de positivos
    ISNULL((
        SELECT SUM(CASE WHEN Valor >= 0 THEN Valor ELSE 0 END)
        FROM (
            SELECT TRY_CAST(
                NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(DIF_VALOR_EPS_HUSI, '.', ''), ',', '.'))), '') 
                AS DECIMAL(18,2)
            ) AS Valor
            FROM HISTORIAL_HUSI
            WHERE PERIODO_PLANTILLA = (
                SELECT MAX(PERIODO_PLANTILLA)
                FROM HISTORIAL_HUSI
            )
        ) t
    ), 0) AS TotalPositivos,

    -- Total de negativos
    ISNULL((
        SELECT SUM(CASE WHEN Valor < 0 THEN Valor ELSE 0 END)
        FROM (
            SELECT TRY_CAST(
                NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(DIF_VALOR_EPS_HUSI, '.', ''), ',', '.'))), '') 
                AS DECIMAL(18,2)
            ) AS Valor
            FROM HISTORIAL_HUSI
            WHERE PERIODO_PLANTILLA = (
                SELECT MAX(PERIODO_PLANTILLA)
                FROM HISTORIAL_HUSI
            )
        ) t
    ), 0) AS TotalNegativos,

    -- Valor doble (DP)
    (
        ISNULL((
            SELECT SUM(
                TRY_CAST(
                    NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(valor_aprobado, '.', ''), ',', '.'))), '') 
                    AS DECIMAL(18,2)
                )
            )
            FROM HISTORIAL_HUSI
            WHERE OBSERVACIONES LIKE '%DP%'
        ), 0)
        +
        ISNULL((
            SELECT SUM(
                TRY_CAST(
                    NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(HH2.VALOR_APROBADO, '.', ''), ',', '.'))), '') 
                    AS DECIMAL(18,2)
                )
            )
            FROM HISTORIAL_HUSI HH2
            WHERE 
                HH2.PERIODO_PLANTILLA >= '2025'
                AND HH2.FECHA_ACUMULA IS NOT NULL
                AND LTRIM(RTRIM(HH2.FECHA_ACUMULA)) <> ''
                AND EXISTS (
                    SELECT 1
                    FROM HISTORIAL_HUSI HBASE
                    WHERE 
                        CAST(HBASE.NO_IDENTIFICACION AS VARCHAR(50)) = CAST(HH2.NO_IDENTIFICACION AS VARCHAR(50))
                        AND CAST(HBASE.FECHA_INICIO_INCAPACIDAD AS VARCHAR(50)) = CAST(HH2.FECHA_INICIO_INCAPACIDAD AS VARCHAR(50))
                        AND CAST(HBASE.FECHA_FIN_INCAPACIDAD AS VARCHAR(50)) = CAST(HH2.FECHA_FIN_INCAPACIDAD AS VARCHAR(50))
                        AND CAST(HBASE.NO_RADICACION AS VARCHAR(50)) + '1' = CAST(HH2.NO_RADICACION AS VARCHAR(50))
                )
        ), 0)
    ) AS VALORDOBLE
            "
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count > 0 Then
                Dim row = ds.Tables(0).Rows(0)

                Me.lblValor.Text = String.Format("{0:n0}", If(IsDBNull(row("ValorInc")), 0, row("ValorInc")))
                Me.lblValorAprob.Text = String.Format("{0:n0}", If(IsDBNull(row("ValAprob")), 0, row("ValAprob")))
                Me.lblCantidad.Text = If(IsDBNull(row("TotalRegistros")), 0, row("TotalRegistros")).ToString()
                Me.lblMayoresC.Text = String.Format("{0:n0}", If(IsDBNull(row("TotalPositivos")), 0, row("TotalPositivos")))
                Me.lblMenoresC.Text = String.Format("{0:n0}", If(IsDBNull(row("TotalNegativos")), 0, row("TotalNegativos")))
                Me.lblDoblesP.Text = String.Format("{0:n0}", If(IsDBNull(row("VALORDOBLE")), 0, row("VALORDOBLE")))
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub GridView1_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Dim estado As String = Convert.ToString(DataBinder.Eval(e.Row.DataItem, "ESTADO_FINAL_PROCESO")).ToUpper()
            Dim valIncapObj = DataBinder.Eval(e.Row.DataItem, "VALOR_HUSI")
            Dim valAprobadoObj = DataBinder.Eval(e.Row.DataItem, "VALOR_APROBADO")
            Dim valIncap As Double = 0
            Dim valAprobado As Double = 0
            Double.TryParse(valIncapObj.ToString(), valIncap)
            Double.TryParse(valAprobadoObj.ToString(), valAprobado)
            Dim celdaValIncap As TableCell = e.Row.Cells(11)
            Dim celdaValAprobado As TableCell = e.Row.Cells(12)
            celdaValIncap.ForeColor = System.Drawing.Color.Coral
            celdaValAprobado.ForeColor = System.Drawing.Color.Green
            Dim celdaEstado As TableCell = e.Row.Cells(9)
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
                Case "CXC PAGO PARCIAL"
                    celdaEstado.BackColor = System.Drawing.Color.LightGreen
                    celdaEstado.ForeColor = System.Drawing.Color.Black
                Case Else
                    celdaEstado.BackColor = System.Drawing.Color.White
                    celdaEstado.ForeColor = System.Drawing.Color.Black
            End Select
        End If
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
            Dim filtros As New List(Of String)
            sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            nit = ds.Tables(0).Rows(0)("NIT").ToString()
            filtros.Add("NIT = '" & nit & "'")
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                filtros.Add("NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "'")
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                filtros.Add("NO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "'")
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                filtros.Add("FECHA_INICIO_INCAPACIDAD = '" & Me.txtBusFecIni.Text.Trim() & "'")
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                filtros.Add("SECUENCIAL_KACTUS LIKE '%" & Me.txtBusFecFF.Text.Trim() & "%'")
            End If
            If Me.txtRchusi.Text.Trim() <> "" Then
                filtros.Add("RC_HUSI = '" & Me.txtRchusi.Text.Trim() & "'")
            End If
            If Me.txtContingencia.Text.Trim() <> "" Then
                filtros.Add("CONTINGENCIA LIKE '%" & Me.txtContingencia.Text.Trim() & "%'")
            End If
            If Me.txtano.Text.Trim() <> "" Then
                filtros.Add("ANO_RECEPCION = '" & Me.txtano.Text.Trim() & "'")
            End If
            If txtContingencia.SelectedIndex <> -1 AndAlso txtContingencia.SelectedValue <> "" Then
                filtros.Add("CONTINGENCIA LIKE '%" & txtContingencia.SelectedValue & "%'")
            End If
            If txtEstadoCargue.SelectedIndex <> -1 Then
                Dim estado As String = ""
                Select Case txtEstadoCargue.SelectedValue
                    Case "1" : estado = "PAGADA"
                    Case "2" : estado = "CXC"
                    Case "3" : estado = "CASTIGADA"
                    Case "4" : estado = "GASTO"
                    Case "5" : estado = "CXC PAGO PARCIAL"
                End Select
                If estado <> "" Then
                    filtros.Add("ESTADO_FINAL_PROCESO = '" & estado & "'")
                End If
            End If
            If Me.txtBusFecIniRango.Text.Trim() <> "" AndAlso Me.txtBusFecFFRango.Text.Trim() <> "" Then
                filtros.Add("FECHA_INICIO_INCAPACIDAD BETWEEN '" & Me.txtBusFecIniRango.Text.Trim() & "' AND '" & Me.txtBusFecFFRango.Text.Trim() & "'")
            ElseIf Me.txtBusFecIniRango.Text.Trim() <> "" Then
                filtros.Add("FECHA_INICIO_INCAPACIDAD >= '" & Me.txtBusFecIniRango.Text.Trim() & "'")
            ElseIf Me.txtBusFecFFRango.Text.Trim() <> "" Then
                filtros.Add("FECHA_INICIO_INCAPACIDAD <= '" & Me.txtBusFecFFRango.Text.Trim() & "'")
            End If
            Dim whereClause As String = String.Join(" AND ", filtros)
            Session("whereClause") = whereClause
            sql = "
SELECT *,
       CASE 
           WHEN TRY_CAST(REPLACE(PERIODO_PLANTILLA, '.', '') AS INT) < 2025 THEN
               COALESCE(
                   TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_HUSI, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)), 0
               ) +
               COALESCE(
                   TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_AJUSTE, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)), 0
               )
           ELSE
               COALESCE(
                   TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_CONTABILIDAD, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)), 0
               )
       END AS VALOR_TOTAL
FROM " & database & "..HISTORIAL_HUSI
" & If(whereClause <> "", "WHERE " & whereClause, "") & "
ORDER BY ANO_RECEPCION DESC"


            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()
            sql = "
        SELECT 
            -- ========================================
            -- ValorInc: Suma compleja de VALOR_HUSI
            -- ========================================
            ISNULL((
                SELECT SUM(TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_HUSI, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)))
                FROM " & database & "..HISTORIAL_HUSI
                WHERE " & whereClause & "
                  AND OBSERVACIONES IN (
                      'CXC Informe 1','CXC Informe 2','CXC Informe 3',
                      'CXC Informe 4','CXC Informe 5','CXC Informe 6','CXC Informe 7'
                  )
            ), 0)
            +
            ISNULL((
                SELECT SUM(
                    CASE 
                        WHEN (FECHA_ACUMULA <> '2025-01-31' OR FECHA_ACUMULA IS NULL) 
                        THEN TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_AJUSTE, '.', ''), ',', '.'))), '') AS DECIMAL(18,2))
                        ELSE 0
                    END
                )
                FROM " & database & "..HISTORIAL_HUSI
                WHERE " & whereClause & "
                  AND OBSERVACIONES IN (
                      'CXC Informe 1','CXC Informe 2','CXC Informe 3',
                      'CXC Informe 4','CXC Informe 5','CXC Informe 6','CXC Informe 7'
                  )
            ), 0)
            +
            ISNULL((
                SELECT SUM(
                    TRY_CAST(
                        NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(VALOR_CONTABILIDAD, ',', ''), ' ', ''))), '') AS DECIMAL(18,2))
                )
                FROM " & database & "..HISTORIAL_HUSI
                WHERE " & whereClause & "
                  AND TRY_CAST(REPLACE(PERIODO_PLANTILLA, '.', '') AS INT) >= 2025
            ), 0) AS ValorInc,
 -- ======================================
    -- NUEVA RESTA SEGÚN CONDICIONES
    -- ======================================
 ISNULL((
    SELECT SUM(
        CASE 
            WHEN TRY_CAST(REPLACE(PERIODO_PLANTILLA, '.', '') AS INT) < 2025
                 AND OBSERVACIONES IN (
                     'CXC Informe 1','CXC Informe 2','CXC Informe 3',
                     'CXC Informe 4','CXC Informe 5','CXC Informe 6','CXC Informe 7'
                 )
            THEN 
                (
                    ISNULL(TRY_CAST(REPLACE(REPLACE(VALOR_HUSI, ',', ''), ' ', '') AS DECIMAL(18,2)),0)
                    + ISNULL(TRY_CAST(REPLACE(REPLACE(VALOR_AJUSTE, ',', ''), ' ', '') AS DECIMAL(18,2)),0)
                    - ISNULL(TRY_CAST(REPLACE(REPLACE(VALOR_APROBADO, ',', ''), ' ', '') AS DECIMAL(18,2)),0)
                )
            WHEN TRY_CAST(REPLACE(PERIODO_PLANTILLA, '.', '') AS INT) >= 2025
                 AND FECHA_ACUMULA IS NOT NULL
            THEN 
                (
                    ISNULL(TRY_CAST(REPLACE(REPLACE(VALOR_CONTABILIDAD, ',', ''), ' ', '') AS DECIMAL(18,2)),0)
                    - ISNULL(TRY_CAST(REPLACE(REPLACE(VALOR_APROBADO, ',', ''), ' ', '') AS DECIMAL(18,2)),0)
                )
            ELSE 0
        END
    )
    FROM " & database & "..HISTORIAL_HUSI
    WHERE " & whereClause & "
), 0) AS DiferenciaValor,

            -- ========================================
            -- ValAprob: Solo periodo máximo con FECHA_ACUMULA
            -- ========================================
            ISNULL((
                SELECT SUM(
                    TRY_CAST(
                        NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(valor_aprobado, '.', ''), ',', '.'))), '') 
                        AS DECIMAL(18,2)
                    )
                )
                FROM " & database & "..HISTORIAL_HUSI
                WHERE " & whereClause & "
                  AND PERIODO_PLANTILLA = (
                      SELECT MAX(PERIODO_PLANTILLA)
                      FROM " & database & "..HISTORIAL_HUSI
                      WHERE " & whereClause & "
                  )
                  AND FECHA_ACUMULA IS NOT NULL
                  AND LTRIM(RTRIM(FECHA_ACUMULA)) <> ''
            ), 0) AS ValAprob,

            -- ========================================
            -- Diferencia: Solo 'Pagadas Informe 7'
            -- ========================================
            ISNULL((
                SELECT SUM(TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(DIF_VALOR_EPS_HUSI, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)))
                FROM " & database & "..HISTORIAL_HUSI
                WHERE " & whereClause & "
                  AND OBSERVACIONES IN ('Pagadas Informe 7')
            ), 0) AS Diferencia,

            -- ========================================
            -- Total de registros
            -- ========================================
            (SELECT COUNT(*) FROM " & database & "..HISTORIAL_HUSI WHERE " & whereClause & ") AS TotalRegistros,

            -- ========================================
            -- Total de positivos (periodo máximo)
            -- ========================================
            ISNULL((
                SELECT SUM(CASE WHEN Valor >= 0 THEN Valor ELSE 0 END)
                FROM (
                    SELECT TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(DIF_VALOR_EPS_HUSI, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)) AS Valor
                    FROM " & database & "..HISTORIAL_HUSI
                    WHERE " & whereClause & "
                      AND PERIODO_PLANTILLA = (
                          SELECT MAX(PERIODO_PLANTILLA)
                          FROM " & database & "..HISTORIAL_HUSI
                          WHERE " & whereClause & "
                      )
                ) t
            ), 0) AS TotalPositivos,

            -- ========================================
            -- Total de negativos (periodo máximo)
            -- ========================================
            ISNULL((
                SELECT SUM(CASE WHEN Valor < 0 THEN Valor ELSE 0 END)
                FROM (
                    SELECT TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(DIF_VALOR_EPS_HUSI, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)) AS Valor
                    FROM " & database & "..HISTORIAL_HUSI
                    WHERE " & whereClause & "
                      AND PERIODO_PLANTILLA = (
                          SELECT MAX(PERIODO_PLANTILLA)
                          FROM " & database & "..HISTORIAL_HUSI
                          WHERE " & whereClause & "
                      )
                ) t
            ), 0) AS TotalNegativos,

            -- ========================================
            -- VALRODOBLE: Dobles pagos (DP) + HISPAGOS relacionados
            -- ========================================
            (
                ISNULL((
                    SELECT 
                        SUM(
                            TRY_CAST(
                                NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(valor_aprobado, '.', ''), ',', '.'))), '') 
                                AS DECIMAL(18,2)
                            )
                        )
                    FROM " & database & "..HISTORIAL_HUSI
                    WHERE " & whereClause & "
                      AND OBSERVACIONES LIKE '%DP%'
                ), 0)
                +
                ISNULL((
                    SELECT 
                        SUM(TRY_CAST(NULLIF(LTRIM(RTRIM(REPLACE(REPLACE(HP.VALAPR, '.', ''), ',', '.'))), '') AS DECIMAL(18,2)))
                    FROM " & database & "..HISTORIAL_HUSI HH
                    INNER JOIN " & database & "..RADICACIONES R
                        ON R.NIT = HH.NIT
                        AND R.NUMERO_IDENTIFICACION = HH.NO_IDENTIFICACION
                        AND R.FECHA_INICIO_INCAPACIDAD = HH.FECHA_INICIO_INCAPACIDAD
                        AND R.FECHA_FIN_INCAPACIDAD = HH.FECHA_FIN_INCAPACIDAD
                        AND R.NO_RADICACION = CONCAT(HH.NO_RADICACION, '1')
                    INNER JOIN " & database & "..HISPAGOS HP
                        ON HP.NUMRAD = R.NO_RADICACION
                    WHERE HH.NIT = '" & nit & "'
                      AND TRY_CAST(REPLACE(HH.PERIODO_PLANTILLA, '.', '') AS INT) >= 2025
                      AND HH.FECHA_ACUMULA IS NOT NULL
                      AND LTRIM(RTRIM(HH.FECHA_ACUMULA)) <> ''
                ), 0)
            ) AS VALRODOBLE
        "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Dim row = ds.Tables(0).Rows(0)
                Me.lblValor.Text = String.Format("{0:n0}", If(IsDBNull(row("ValorInc")), 0, row("ValorInc")))
                Me.lblValord.Text = String.Format("{0:n0}", If(IsDBNull(row("DiferenciaValor")), 0, row("DiferenciaValor")))
                Me.lblValorAprob.Text = String.Format("{0:n0}", If(IsDBNull(row("ValAprob")), 0, row("ValAprob")))
                Me.lblCantidad.Text = If(IsDBNull(row("TotalRegistros")), 0, row("TotalRegistros")).ToString()
                Me.lblMayoresC.Text = String.Format("{0:n0}", If(IsDBNull(row("TotalPositivos")), 0, row("TotalPositivos")))
                Me.lblMenoresC.Text = String.Format("{0:n0}", If(IsDBNull(row("TotalNegativos")), 0, row("TotalNegativos")))
                Me.lblDoblesP.Text = String.Format("{0:n0}", If(IsDBNull(row("VALRODOBLE")), 0, row("VALRODOBLE")))

            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnExportarExcel_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim whereClause As String = TryCast(Session("whereClause"), String)
            If String.IsNullOrWhiteSpace(whereClause) Then whereClause = "1=1"

            Dim sql As String = "
                WITH H0 AS (
                    SELECT *
                    FROM " & database & "..HISTORIAL_HUSI
                    WHERE " & whereClause & "
                ),
                Base AS (
                    SELECT 
                        H.EPS,
                        H.ANO_RECEPCION,
                        H.NO_RADICACION,
                        H.SECUENCIAL_KACTUS,
                        H.NO_IDENTIFICACION,
                        H.APELLIDOS_NOMBRES,
                        H.FECHA_INICIO_INCAPACIDAD,
                        H.FECHA_FIN_INCAPACIDAD,
                        H.DIAS_INCAPACIDAD,
                        H.NO_INCAPACIDAD,
                        H.TIPO_INCAPACIDAD,
                        H.CONTINGENCIA,
                        TRY_CAST(REPLACE(H.VALOR_HUSI,',','.') AS DECIMAL(18,2)) AS VALOR_HUSI,
                        TRY_CAST(REPLACE(H.VALOR_AJUSTE,',','.') AS DECIMAL(18,2)) AS VALOR_AJUSTE,
                        H.DIAS_RECONOCIDOS,
                        TRY_CAST(REPLACE(H.VALOR_APROBADO,',','.') AS DECIMAL(18,2)) AS VALOR_APROBADO,
                        P.FECPAG AS FECHA_PAGO_CONTABILIZACIÓN,
                        H.RC_HUSI,
                        TRY_CAST(REPLACE(H.DIF_VALOR_EPS_HUSI,',','.') AS DECIMAL(18,2)) AS DIF_VALOR_EPS_HUSI,
                        TRY_CAST(REPLACE(H.VALOR_DIFERENCIA_EPS_CONTABILIDAD,',','.') AS DECIMAL(18,2)) AS VALOR_DIFERENCIA_EPS_CONTABILIDAD,
                        H.ESTADO_FINAL_PROCESO,
                        H.ESTADO_CARGUE_INICIAL,
                        H.PERIODO_PLANTILLA,
                        H.OBSERVACIONES,
                        H.NIT AS NIT_HUSI,
                        ISNULL(TRY_CAST(REPLACE(C.VALOR,',','.') AS DECIMAL(18,2)),0) AS VALOR_CONTABILIDAD,
                        ISNULL(C.CANTIDAD,0) AS DIAS_CONTABILIDAD,
                        ISNULL(TRY_CAST(REPLACE(C.VALOR,',','.') AS DECIMAL(18,2)),0) AS VALOR_CONTABLE,
                        C.FECHA_ACUMULA AS FECHA_CONTABLE,
                        0 AS CXC,
                        ISNULL(TRY_CAST(REPLACE(C.VALOR,',','.') AS DECIMAL(18,2)),0) AS Valor_contable_pagado,
                        ROW_NUMBER() OVER (PARTITION BY H.NO_RADICACION ORDER BY H.ANO_RECEPCION DESC, H.NO_RADICACION, C.FECHA_ACUMULA) AS rn,
                        COUNT(C.SECUENCIAL_INCAPACIDAD) OVER (PARTITION BY H.NO_RADICACION) AS total_registros
                    FROM H0 H
                    INNER JOIN " & database & "..RADICACIONES R ON H.NO_RADICACION = R.NO_RADICACION
                    INNER JOIN " & database & "..HISPAGOS P  ON R.NUMRAD = P.NUMRAD
                    LEFT JOIN " & database & "..CONTABILIDAD C 
                           ON H.SECUENCIAL_KACTUS <> 'SRK'
                          AND TRY_CAST(NULLIF(H.SECUENCIAL_KACTUS,'') AS INT) = C.SECUENCIAL_INCAPACIDAD
                ),
                Pagos AS (
                    SELECT *,
                           SUM(Valor_contable_pagado) OVER (PARTITION BY NO_RADICACION ORDER BY rn ROWS UNBOUNDED PRECEDING) AS acumulado_pagado,
                           MAX(CASE WHEN rn = 1 THEN VALOR_APROBADO END) OVER (PARTITION BY NO_RADICACION) AS Valor_aprobado_total,
                           MAX(VALOR_HUSI) OVER (PARTITION BY NO_RADICACION) - 
                           SUM(Valor_contable_pagado) OVER (PARTITION BY NO_RADICACION ORDER BY rn ROWS UNBOUNDED PRECEDING) AS DIFERENCIA_HUSI_CONTABILIDAD
                    FROM Base
                )
                SELECT
                    EPS,
                    ANO_RECEPCION,
                    NO_RADICACION,
                    SECUENCIAL_KACTUS,
                    NO_IDENTIFICACION,
                    APELLIDOS_NOMBRES,
                    FECHA_INICIO_INCAPACIDAD,
                    FECHA_FIN_INCAPACIDAD,
                    CASE WHEN total_registros > 1 AND rn > 1 THEN 0 ELSE DIAS_INCAPACIDAD END AS DIAS_INCAPACIDAD,
                    NO_INCAPACIDAD,
                    TIPO_INCAPACIDAD,
                    CONTINGENCIA,
                    CASE WHEN total_registros > 1 AND rn > 1 THEN 0 ELSE VALOR_HUSI END AS VALOR_HUSI,
                    VALOR_AJUSTE,
                    CASE WHEN total_registros > 1 AND rn > 1 THEN 0 ELSE DIAS_RECONOCIDOS END AS DIAS_RECONOCIDOS,
                    CASE WHEN total_registros > 1 AND rn > 1 THEN 0 ELSE VALOR_APROBADO END AS VALOR_APROBADO,
                    FECHA_PAGO_CONTABILIZACIÓN,
                    RC_HUSI,
                    DIF_VALOR_EPS_HUSI,
                    CASE WHEN total_registros > 1 AND rn > 1 THEN 0 ELSE VALOR_DIFERENCIA_EPS_CONTABILIDAD END AS VALOR_DIFERENCIA_EPS_CONTABILIDAD,
                    ESTADO_FINAL_PROCESO,
                    ESTADO_CARGUE_INICIAL,
                    PERIODO_PLANTILLA,
                    OBSERVACIONES,
                    NIT_HUSI,
                    VALOR_CONTABILIDAD,
                    DIAS_CONTABILIDAD,
                    DIFERENCIA_HUSI_CONTABILIDAD,
                    VALOR_CONTABLE,
                    FECHA_CONTABLE,
                    CXC,
                    Valor_contable_pagado,
                    (Valor_aprobado_total - acumulado_pagado) AS [Deposito x aplicar]
                FROM Pagos
                ORDER BY ANO_RECEPCION DESC, NO_RADICACION, FECHA_CONTABLE;
                "
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontraron registros para exportar.")
                Return
            End If
            Using wb As New ClosedXML.Excel.XLWorkbook()
                wb.Worksheets.Add(ds.Tables(0), "Historial")
                Response.Clear()
                Response.Buffer = True
                Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                Response.AddHeader("content-disposition", "attachment;filename=Historial_HUSI.xlsx")
                Using memoryStream As New MemoryStream()
                    wb.SaveAs(memoryStream)
                    memoryStream.WriteTo(Response.OutputStream)
                    Response.Flush()
                    Response.End()
                End Using
            End Using

        Catch ex As Exception
            reportarError("Error al exportar Excel: " & ex.Message)
        End Try
    End Sub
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