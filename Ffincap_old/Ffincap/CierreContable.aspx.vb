Imports System.Drawing
Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports Azure
Imports Azure.Storage.Files.Shares
Imports ClosedXML.Excel
Imports iText.IO.Font.Constants
Imports iText.IO.Image
Imports iText.Kernel.Colors
Imports iText.Kernel.Font
Imports iText.Kernel.Geom
Imports iText.Kernel.Pdf
Imports iText.Layout
Imports iText.Layout.Element
Imports iText.Layout.Properties
Public Class CierreContable
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds, ds2 As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region

#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                Dim fechaSistema As String = DateTime.Now.ToString("yyyy-MM-dd")
                txtInicioCXC.ReadOnly = True
                txtInicioCXC.Text = ""
                txtInicioCXC.BackColor = ColorTranslator.FromHtml("#f5f5f5")
            End If
        Catch ex As Exception
            reportarError("Load2 - " & ex.Message)
        End Try
    End Sub

#End Region

#Region "Acciones objetos"

    Private Function GenerarPDF(fechaCierre As Date, fechaInicioPagadas As Date, fechaFinPagadas As Date,
                          fechaInicioDP As Date, fechaFinDP As Date,
                          empresa As String, nit As String) As Byte()

        Dim co = CultureInfo.CreateSpecificCulture("es-CO")

        ' ========== CXC COMPLETA (HISTORIAL_HUSI) ==========
        Dim sqlCXC_Historial As String = $"
            SELECT SUM(CAST(VALOR_CONTABILIDAD AS FLOAT)) AS TOTAL_CXC
            FROM {database}..HISTORIAL_HUSI 
            WHERE ESTADO_FINAL_PROCESO = 'CXC' 
            AND FECHA_ACUMULA <= '{fechaCierre:yyyy-MM-dd}'"
        Dim dsCXC_Historial = cls.CrearDS(sqlCXC_Historial)
        Dim totalCXC_Historial As Decimal = If(IsDBNull(dsCXC_Historial.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsCXC_Historial.Tables(0).Rows(0)(0)))
        Dim totalCXC As Decimal = 0D

        ' ========== CONDICIONAL SEGÚN AÑO ==========
        Dim totalPagado As Decimal = 0D
        Dim mayoresValores As Decimal = 0D
        Dim menoresValores As Decimal = 0D
        Dim totalDP As Decimal = 0D
        Dim Anticipos As Decimal = 0D
        Dim SRK As Decimal = 0D
        Dim TROg As Decimal = 0D
        Dim TROg2 As Decimal = 0D
        Dim sINCO As Decimal = 0D
        Dim RCIM As Decimal = 0D
        Dim totaHusi As Decimal = 0D
        Dim castigoMenoresValores As Decimal = 0D
        Dim totalContempladosCierre2024 As Decimal = 0D

        If fechaFinPagadas.Year <= 2024 Then
            ' ================= CONSULTAS PARA AÑO 2024 O MENOR =================
            Dim sqlPagadas As String = $"SELECT SUM(TRY_CAST(VALOR_APROBADO AS DECIMAL(18,2))) AS total_valor_aprobado
                                FROM {database}..HISTORIAL_HUSI
                                WHERE ESTADO_FINAL_PROCESO = 'PAGADA'
                                AND OBSERVACIONES = 'pagadas informe 7'"
            Dim dsPagadas = cls.CrearDS(sqlPagadas)
            totalPagado = If(IsDBNull(dsPagadas.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsPagadas.Tables(0).Rows(0)(0)))

            Dim sqlMayores As String = $"SELECT SUM(TRY_CAST(DIF_VALOR_EPS_HUSI AS DECIMAL(18,2))) AS total_valor_aprobado
                       FROM {database}..HISTORIAL_HUSI
                       WHERE ESTADO_FINAL_PROCESO = 'PAGADA'
                       AND OBSERVACIONES = 'pagadas informe 7'
                       AND TRY_CAST(DIF_VALOR_EPS_HUSI AS DECIMAL(18,2)) > 0"
            Dim dsMayores = cls.CrearDS(sqlMayores)
            mayoresValores = If(IsDBNull(dsMayores.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsMayores.Tables(0).Rows(0)(0)))

            Dim sqlMenores As String = $"SELECT SUM(TRY_CAST(DIF_VALOR_EPS_HUSI AS DECIMAL(18,2))) AS total_valor_aprobado
                       FROM {database}..HISTORIAL_HUSI
                       WHERE ESTADO_FINAL_PROCESO = 'PAGADA'
                       AND OBSERVACIONES = 'pagadas informe 7'
                       AND TRY_CAST(DIF_VALOR_EPS_HUSI AS DECIMAL(18,2)) < 0"
            Dim dsMenores = cls.CrearDS(sqlMenores)
            menoresValores = If(IsDBNull(dsMenores.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsMenores.Tables(0).Rows(0)(0)))

            Dim sqlDP As String = $"SELECT SUM(TRY_CAST(VALOR_APROBADO AS DECIMAL(18,2))) AS total_valor_aprobado
              FROM {database}..HISTORIAL_HUSI
              WHERE ESTADO_FINAL_PROCESO = 'DP'"
            Dim dsDP = cls.CrearDS(sqlDP)
            totalDP = If(IsDBNull(dsDP.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsDP.Tables(0).Rows(0)(0)))

            Dim sqlHuA As String = $"SELECT SUM(TRY_CAST(valor_contabilidad AS DECIMAL(18,2))) AS total_valor_aprobado
              FROM {database}..HISTORIAL_HUSI
              WHERE OBSERVACIONES = 'pagadas informe 7'"
            Dim dsHusi = cls.CrearDS(sqlHuA)
            totaHusi = If(IsDBNull(dsHusi.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsHusi.Tables(0).Rows(0)(0)))
        Else
            ' ================= CONSULTAS PARA AÑOS POSTERIORES A 2024 =================
            Dim sqlPagadas As String = "
            SELECT 
                ISNULL(SUM(CASE 
                    WHEN H.ESTADO_FINAL_PROCESO IN ('PAGADA', 'DP') 
                         AND (H.ESTADO_FINAL_PROCESO <> 'PAGADA' OR H.SECUENCIAL_KACTUS NOT LIKE '%-%')
                    THEN CAST(HI.VALAPR AS DECIMAL(18,2))
                    ELSE 0 
                END), 0) AS ValorAprobado
            FROM " & database & "..HISPAGOS HI
            INNER JOIN " & database & "..CARTERA CA 
                ON CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = HI.NUMCOMPAG
                AND CA.FECHA_PAGO BETWEEN '" & fechaInicioPagadas.ToString("yyyy-MM-dd") & "' 
                                     AND '" & fechaFinPagadas.ToString("yyyy-MM-dd") & "'
            LEFT JOIN " & database & "..RADICACIONES R 
                ON R.NUMRAD = HI.NUMRAD
            LEFT JOIN " & database & "..HISTORIAL_HUSI H 
                ON (
                    (H.NO_RADICACION IS NOT NULL AND H.NO_RADICACION <> '' 
                     AND R.NO_RADICACION = H.NO_RADICACION)
                    OR
                    (H.NO_RADICACION IS NULL OR H.NO_RADICACION = '')
                    AND H.SECUENCIAL_KACTUS IS NOT NULL AND H.SECUENCIAL_KACTUS <> ''
                    AND R.TXTMEDTELCTO = H.SECUENCIAL_KACTUS
                )
            WHERE H.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '" & fechaInicioPagadas.ToString("yyyy-MM-dd") & "' 
                                AND '" & fechaFinPagadas.ToString("yyyy-MM-dd") & "'
              AND H.ESTADO_FINAL_PROCESO IN ('PAGADA', 'DP')"
            Dim dsPagadas = cls.CrearDS(sqlPagadas)
            totalPagado = If(IsDBNull(dsPagadas.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsPagadas.Tables(0).Rows(0)(0)))

            Dim sqlDiferencias As String = $"
            SELECT 
                SUM(CASE 
                    WHEN TRY_CAST(H.DIF_VALOR_EPS_HUSI AS FLOAT) > 0 
                         AND NOT (
                             H.CONTINGENCIA LIKE '%maternidad%' 
                             AND TRY_CAST(H.DIAS_CONTABILIDAD AS FLOAT) < TRY_CAST(H.DIAS_RECONOCIDOS AS FLOAT)
                             AND (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT)) > 0
                         )
                    THEN TRY_CAST(H.DIF_VALOR_EPS_HUSI AS FLOAT) 
                    ELSE 0 
                END) AS MayoresValores,
                SUM(CASE 
                    WHEN TRY_CAST(H.DIF_VALOR_EPS_HUSI AS FLOAT) < 0 
                    THEN TRY_CAST(H.DIF_VALOR_EPS_HUSI AS FLOAT) 
                    ELSE 0 
                END) AS MenoresValores
            FROM {database}..HISTORIAL_HUSI H
            WHERE H.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' AND '{fechaFinPagadas:yyyy-MM-dd}'
            AND H.ESTADO_FINAL_PROCESO IN ('PAGADA')"
            Dim dsDiferencias = cls.CrearDS(sqlDiferencias)
            mayoresValores = If(IsDBNull(dsDiferencias.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsDiferencias.Tables(0).Rows(0)(0)))
            menoresValores = If(IsDBNull(dsDiferencias.Tables(0).Rows(0)(1)), 0D, Convert.ToDecimal(dsDiferencias.Tables(0).Rows(0)(1)))

            Dim sqlCastigoMenores As String = $"
                SELECT 
                    SUM(TRY_CAST(H.DIF_VALOR_EPS_HUSI AS FLOAT)) AS Castigo
                FROM {database}..HISTORIAL_HUSI H
                WHERE H.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' 
                                                        AND '{fechaFinPagadas:yyyy-MM-dd}'
                  AND H.ESTADO_FINAL_PROCESO = 'PAGADA'
                  AND TRY_CAST(H.DIF_VALOR_EPS_HUSI AS FLOAT) > -100000
                 AND TRY_CAST(H.DIF_VALOR_EPS_HUSI AS FLOAT) < 0 "
            Dim dsCastigo = cls.CrearDS(sqlCastigoMenores)
            castigoMenoresValores = If(IsDBNull(dsCastigo.Tables(0).Rows(0)(0)),
                       0D,
                       Convert.ToDecimal(dsCastigo.Tables(0).Rows(0)(0)))

            Dim sqlDP As String = $"SELECT SUM(CAST(VALOR_APROBADO AS FLOAT)) AS TOTAL_DP
                           FROM {database}..HISTORIAL_HUSI 
                           WHERE ESTADO_FINAL_PROCESO = 'DP' 
                           AND FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioDP:yyyy-MM-dd}' AND '{fechaFinDP:yyyy-MM-dd}'"
            Dim dsDP = cls.CrearDS(sqlDP)
            totalDP = If(IsDBNull(dsDP.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsDP.Tables(0).Rows(0)(0)))

            Dim rc As String = $"SELECT SUM(CAST(VALOR_APROBADO AS FLOAT)) AS TOTAL_DP
                           FROM {database}..HISTORIAL_HUSI_NOENCONTRADAS 
                           WHERE FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' AND '{fechaFinPagadas:yyyy-MM-dd}'"
            Dim iRC = cls.CrearDS(rc)
            RCIM = If(IsDBNull(iRC.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(iRC.Tables(0).Rows(0)(0)))

            Dim sqlAnticipo As String = $"SELECT SUM(TRY_CAST(DIF_VALOR_EPS_HUSI AS DECIMAL(18,2))) AS total_valor_aprobado 
                          FROM {database}..HISTORIAL_HUSI  WHERE FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioDP:yyyy-MM-dd}' AND '{fechaFinDP:yyyy-MM-dd}'
                        AND ESTADO_FINAL_PROCESO = 'PAGADA' AND CONTINGENCIA LIKE '%maternidad%' AND TRY_CAST(DIF_VALOR_EPS_HUSI AS DECIMAL(18,2)) > 0"
            Dim dsAn = cls.CrearDS(sqlAnticipo)
            Anticipos = If(IsDBNull(dsAn.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsAn.Tables(0).Rows(0)(0)))

            Dim sqlSrk As String = $"SELECT SUM(TRY_CAST(VALOR_APROBADO AS DECIMAL(18))) AS total_valor_aprobado 
                          FROM {database}..HISTORIAL_HUSI  WHERE OBSERVACIONES='SIN REGISTRO CLIENTE'"
            Dim dsSRK = cls.CrearDS(sqlSrk)
            SRK = If(IsDBNull(dsSRK.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsSRK.Tables(0).Rows(0)(0)))

            Dim sqlOtroG As String = $"SELECT SUM(TRY_CAST(VALOR_APROBADO AS DECIMAL(18))) AS total_valor_aprobado 
                          FROM {database}..HISTORIAL_HUSI  WHERE ESTADO_CARGUE_INICIAL='GASTO' AND ESTADO_FINAL_PROCESO='PAGADA' AND FECHA_ACUMULA BETWEEN '{fechaInicioDP:yyyy-MM-dd}' AND '{fechaFinDP:yyyy-MM-dd}'"
            Dim dsoTROg = cls.CrearDS(sqlOtroG)
            TROg = If(IsDBNull(dsoTROg.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsoTROg.Tables(0).Rows(0)(0)))

            Dim sqlSin As String = $"SELECT SUM(TRY_CAST(VALOR_APROBADO AS DECIMAL(18))) AS total_valor_aprobado 
                          FROM {database}..HISTORIAL_HUSI  WHERE OBSERVACIONES='SIN CONTABILIZACION' AND ESTADO_FINAL_PROCESO='PAGADA' AND FECHA_ACUMULA BETWEEN '{fechaInicioDP:yyyy-MM-dd}' AND '{fechaFinDP:yyyy-MM-dd}'"
            Dim dsoSincCO = cls.CrearDS(sqlSin)
            sINCO = If(IsDBNull(dsoSincCO.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsoSincCO.Tables(0).Rows(0)(0)))
        End If

        ' ========== CXC PARCIAL (CONTABILIDAD) ==========
        Dim sqlCXC_Parcial As String = $"
            SELECT SUM(TRY_CAST(FALTANTE AS DECIMAL(18,2))) AS TOTAL_CXC_PARCIAL
            FROM {database}..CONTABILIDAD
            WHERE ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'"
        Dim dsCXC_Parcial = cls.CrearDS(sqlCXC_Parcial)
        Dim totalCXC_Parcial As Decimal = If(IsDBNull(dsCXC_Parcial.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsCXC_Parcial.Tables(0).Rows(0)(0)))

        Dim sqlOtro2 As String = $"
                SELECT SUM(TRY_CAST(C.OTROS_INGRESOS AS DECIMAL(18,2))) AS OTROS_INGRESOS
                FROM [{database}]..CONTABILIDAD C
                LEFT JOIN HISTORIAL_HUSI R 
                       ON C.SECUENCIAL_INCAPACIDAD = R.SECUENCIAL_KACTUS
                WHERE C.ESTADO_PROCESO_INICIAL = 'PAGADA'
                  AND C.OTROS_INGRESOS > 0
                  AND R.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' 
                                                       AND '{fechaFinPagadas:yyyy-MM-dd}'"
        Dim dsOtro2 = cls.CrearDS(sqlOtro2)
        Dim totalOtro2 As Decimal = If(IsDBNull(dsOtro2.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsOtro2.Tables(0).Rows(0)(0)))

        Dim sqlCXC_Anterior As String = $"
            SELECT SUM(TRY_CAST(FALTANTE AS DECIMAL(18,2))) AS TOTAL_CXC_ANTERIOR
            FROM {database}..CONTABILIDAD
            WHERE ESTADO_PROCESO_INICIAL = 'CXC PARCIAL ANTERIOR?'"
        Dim dsCXC_Anterior = cls.CrearDS(sqlCXC_Anterior)
        Dim totalCXC_Anterior As Decimal = If(IsDBNull(dsCXC_Anterior.Tables(0).Rows(0)(0)), 0D, Convert.ToDecimal(dsCXC_Anterior.Tables(0).Rows(0)(0)))

        ' ========== CXC TOTAL = completa + parcial ==========
        totalCXC = totalCXC_Historial + totalCXC_Parcial + totalCXC_Anterior

        Using ms As New MemoryStream()
            Dim writer As New PdfWriter(ms)
            Dim pdfDoc As New PdfDocument(writer)
            Dim document As New Document(pdfDoc, PageSize.A4)
            document.SetMargins(80, 36, 80, 36)

            Dim titleFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_BOLD)
            Dim normalFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA)
            Dim azulOscuro = New DeviceRgb(0, 70, 127)

            Dim imgPathLeft As String = HttpContext.Current.Server.MapPath("~/Imagenes/emp/emp_fyf.png")
            Dim imgPathRight As String = HttpContext.Current.Server.MapPath("~/Imagenes/emp/emp_sanignacio.png")

            If File.Exists(imgPathLeft) Then
                Dim imgLeft = New iText.Layout.Element.Image(ImageDataFactory.Create(imgPathLeft))
                imgLeft.SetFixedPosition(36, pdfDoc.GetDefaultPageSize().GetTop() - 60).ScaleToFit(100, 50)
                document.Add(imgLeft)
            End If

            If File.Exists(imgPathRight) Then
                Dim imgRight = New iText.Layout.Element.Image(ImageDataFactory.Create(imgPathRight))
                imgRight.SetFixedPosition(pdfDoc.GetDefaultPageSize().GetWidth() - 136, pdfDoc.GetDefaultPageSize().GetTop() - 60).ScaleToFit(100, 50)
                document.Add(imgRight)
            End If

            document.Add(New Paragraph("COMPROBANTE CIERRE CONTABLE HOSPITAL SAN IGNACIO").
            SetFont(titleFont).SetFontSize(12).SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER))

            document.Add(New Paragraph(" "))

            Dim info As New iText.Layout.Element.Table(UnitValue.CreatePercentArray({1, 2}))
            info.UseAllAvailableWidth()
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph("Empresa:").SetFont(titleFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph(empresa).SetFont(normalFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph("NIT:").SetFont(titleFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph(nit).SetFont(normalFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph("Fecha de generacion:").SetFont(titleFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph(DateTime.Now.ToString("dd/MM/yyyy HH:mm")).SetFont(normalFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph("Fecha de cierre contable:").SetFont(titleFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph(fechaCierre.ToString("dd/MM/yyyy")).SetFont(normalFont).SetFontSize(9)))
            document.Add(info)
            document.Add(New Paragraph(" "))

            ' ====================== RESUMEN ======================
            Dim subtotalPagados As Decimal = totalPagado + RCIM
            Dim tablaResumen = CrearTablaGerencial(2, {"Concepto", "Valor"})
            ' ---------- CXC ----------
            AgregarSubtitulo(tablaResumen, "CXC")
            AgregarFilaDetalle(tablaResumen, "CXC completa", totalCXC_Historial.ToString("C0", co))
            AgregarFilaDetalle(tablaResumen, "CXC parcial", totalCXC_Parcial.ToString("C0", co))
            AgregarFilaDetalle(tablaResumen, "CXC PARCIAL ANTERIOR", totalCXC_Parcial.ToString("C0", co))
            AgregarFilaDetalle(tablaResumen, "CXC total", totalCXC.ToString("C0", co), True)
            ' ---------- RECIBOS DE CAJA ----------
            AgregarSubtitulo(tablaResumen, "RECIBOS DE CAJA")
            AgregarFilaDetalle(tablaResumen, "Recibos de caja reportados (total pagados)", subtotalPagados.ToString("C0", co), True)
            AgregarFilaDetalle(tablaResumen, "Recibos aplicados", totalPagado.ToString("C0", co))
            AgregarFilaDetalle(tablaResumen, "Descuadre recibos de caja", RCIM.ToString("C0", co))
            ' ---------- DIFERENCIAS ----------
            AgregarSubtitulo(tablaResumen, "DIFERENCIAS Y AJUSTES")
            AgregarFilaDetalle(tablaResumen, "Dobles pagos", totalDP.ToString("C0", co))
            AgregarFilaDetalle(tablaResumen, "Mayores valores pagados", mayoresValores.ToString("C0", co))
            AgregarFilaDetalle(tablaResumen, "Castigo Menores Valores Pagados (-100.000)", castigoMenoresValores.ToString("C0", co))
            ' ---------- OTROS ----------
            AgregarSubtitulo(tablaResumen, "OTROS CONCEPTOS")
            AgregarFilaDetalle(tablaResumen, "Anticipos por licencia de maternidad", Anticipos.ToString("C0", co))
            AgregarFilaDetalle(tablaResumen, "Otros ingresos", TROg.ToString("C0", co))
            AgregarFilaDetalle(tablaResumen, "Otros ingresos 2024", totalOtro2.ToString("C0", co))
            AgregarFilaDetalle(tablaResumen, "Incapacidades sin contabilización", sINCO.ToString("C0", co))
            AgregarFilaDetalle(tablaResumen, "Incapacidades sin registro", SRK.ToString("C0", co))
            document.Add(tablaResumen)
            document.Add(New Paragraph(" "))
            ' ====================== CONSULTAS DE DETALLE ======================
            Dim sqlCXCporEPS As String = $"SELECT 
                      CASE 
                          WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('ALIANSALUD', 'ALIANSALUD EPS')               THEN 'ALIANSALUD'
                          WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('COMPENSAR', 'COMPENSAR EPS')                 THEN 'COMPENSAR'
                          WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('FAMISANAR', 'EPS FAMISANAR LTDA')            THEN 'FAMISANAR'
                          WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('SANITAS', 'EPS SANITAS')                     THEN 'SANITAS'
                          WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('EPS SURA')                                   THEN 'SURA'
                          WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('NUEVA EPS', 'LA NUEVA EPS')                  THEN 'NUEVA EPS'
                          WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('SALUD TOTAL', 'SALUD TOTAL EPS')             THEN 'SALUD TOTAL'
                          WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('CAPITAL SALUD', 'RECAUDO SGP CAPITAL SALUD') THEN 'CAPITAL SALUD'
                          WHEN EPS IS NULL                                                                 THEN 'SIN EPS'
                          ELSE UPPER(LTRIM(RTRIM(EPS)))
                      END AS EPS,
                      COUNT(*) AS Cantidad,
                      SUM(CAST(VALOR_CONTABILIDAD AS FLOAT)) AS Total
                      FROM {database}..HISTORIAL_HUSI 
                      WHERE ESTADO_FINAL_PROCESO = 'CXC' 
                      AND FECHA_ACUMULA <= '{fechaCierre:yyyy-MM-dd}'
                      GROUP BY 
                          CASE 
                              WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('ALIANSALUD', 'ALIANSALUD EPS')               THEN 'ALIANSALUD'
                              WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('COMPENSAR', 'COMPENSAR EPS')                 THEN 'COMPENSAR'
                              WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('FAMISANAR', 'EPS FAMISANAR LTDA')            THEN 'FAMISANAR'
                              WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('SANITAS', 'EPS SANITAS')                     THEN 'SANITAS'
                              WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('EPS SURA')                                   THEN 'SURA'
                              WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('NUEVA EPS', 'LA NUEVA EPS')                  THEN 'NUEVA EPS'
                              WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('SALUD TOTAL', 'SALUD TOTAL EPS')             THEN 'SALUD TOTAL'
                              WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('CAPITAL SALUD', 'RECAUDO SGP CAPITAL SALUD') THEN 'CAPITAL SALUD'
                              WHEN EPS IS NULL                                                                 THEN 'SIN EPS'
                              ELSE UPPER(LTRIM(RTRIM(EPS)))
                          END
                      ORDER BY Total DESC"
            Dim dsCXCporEPS = cls.CrearDS(sqlCXCporEPS)

            Dim sqlCXCporAnio As String = $"SELECT 
                CASE 
                    WHEN ANO_RECEPCION = 2024 AND UPPER(ORIGEN) = 'EXCEL' THEN 2024
                    WHEN ANO_RECEPCION = 2024 AND (ORIGEN IS NULL OR UPPER(ORIGEN) <> 'EXCEL') THEN 2025
                    ELSE ANO_RECEPCION
                END AS Anio,
                COUNT(*) AS Cantidad,
                SUM(CAST(VALOR_CONTABILIDAD AS FLOAT)) AS Total
            FROM {database}..HISTORIAL_HUSI 
            WHERE ESTADO_FINAL_PROCESO = 'CXC' 
            AND FECHA_ACUMULA <= '{fechaCierre:yyyy-MM-dd}'
            GROUP BY 
                CASE 
                    WHEN ANO_RECEPCION = 2024 AND UPPER(ORIGEN) = 'EXCEL' THEN 2024
                    WHEN ANO_RECEPCION = 2024 AND (ORIGEN IS NULL OR UPPER(ORIGEN) <> 'EXCEL') THEN 2025
                    ELSE ANO_RECEPCION
                END
            ORDER BY Anio DESC"
            Dim dsCXCporAnio = cls.CrearDS(sqlCXCporAnio)

            ' ====================== 1) DETALLE CXC COMPLETA POR EPS ======================
            If dsCXCporEPS.Tables(0).Rows.Count > 0 Then
                document.Add(New Paragraph("DETALLE CXC COMPLETA POR EPS").
               SetFont(titleFont).SetFontSize(10).SetFontColor(azulOscuro))
                document.Add(New Paragraph(" "))

                Dim tablaCXCporEPS = CrearTablaGerencial(3, {"EPS", "Cantidad Registros", "Valor Total"})
                For Each row As DataRow In dsCXCporEPS.Tables(0).Rows
                    Dim eps As String = If(IsDBNull(row("EPS")), "SIN EPS", row("EPS").ToString())
                    Dim cantidad As String = If(IsDBNull(row("Cantidad")), "0", row("Cantidad").ToString())
                    Dim total As Decimal = If(IsDBNull(row("Total")), 0D, Convert.ToDecimal(row("Total")))
                    AgregarFila(tablaCXCporEPS, {
                   eps,
                   cantidad,
                   total.ToString("C0", co)
               })
                Next

                Dim totalRegistros As Integer = dsCXCporEPS.Tables(0).AsEnumerable().Sum(Function(r)
                                                                                             Dim val As Integer = 0
                                                                                             Integer.TryParse(r("Cantidad").ToString(), val)
                                                                                             Return val
                                                                                         End Function)
                AgregarFilaTotales(tablaCXCporEPS, {
               "TOTAL",
               totalRegistros.ToString(),
               totalCXC_Historial.ToString("C0", co)
           })
                document.Add(tablaCXCporEPS)
                document.Add(New Paragraph(" "))
            End If

            ' ====================== 2) DETALLE CXC COMPLETA POR AÑO ======================
            If dsCXCporAnio.Tables(0).Rows.Count > 0 Then
                document.Add(New Paragraph("DETALLE CXC COMPLETA POR AÑO").
               SetFont(titleFont).SetFontSize(10).SetFontColor(azulOscuro))
                document.Add(New Paragraph(" "))

                Dim tablaCXCporAnio = CrearTablaGerencial(3, {"Año", "Cantidad Registros", "Valor Total"})
                For Each row As DataRow In dsCXCporAnio.Tables(0).Rows
                    Dim anio As String = If(IsDBNull(row("Anio")), "SIN AÑO", row("Anio").ToString())
                    Dim cantidad As String = If(IsDBNull(row("Cantidad")), "0", row("Cantidad").ToString())
                    Dim total As Decimal = If(IsDBNull(row("Total")), 0D, Convert.ToDecimal(row("Total")))
                    AgregarFila(tablaCXCporAnio, {
                   anio,
                   cantidad,
                   total.ToString("C0", co)
               })
                Next
                Dim totalRegistrosAnio As Integer = dsCXCporAnio.Tables(0).AsEnumerable().Sum(Function(r) Convert.ToInt32(r("Cantidad")))
                AgregarFilaTotales(tablaCXCporAnio, {
               "TOTAL",
               totalRegistrosAnio.ToString(),
               totalCXC_Historial.ToString("C0", co)
           })
                document.Add(tablaCXCporAnio)
                document.Add(New Paragraph(" "))
            End If

            ' ====================== 3) DETALLE CXC PARCIAL POR EPS ======================
            Dim sqlParcialEPS As String = $"
                SELECT ISNULL(UPPER(LTRIM(RTRIM(H.EPS))), 'SIN EPS') AS EPS,
                       COUNT(*) AS Cantidad,
                       SUM(TRY_CAST(C.FALTANTE AS DECIMAL(18,2))) AS Total
                FROM {database}..CONTABILIDAD C
                LEFT JOIN {database}..HISTORIAL_HUSI H ON C.SECUENCIAL_INCAPACIDAD = H.SECUENCIAL_KACTUS
                WHERE C.ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'
                GROUP BY ISNULL(UPPER(LTRIM(RTRIM(H.EPS))), 'SIN EPS')
                ORDER BY Total DESC"
            Dim dsParcialEPS = cls.CrearDS(sqlParcialEPS)
            If dsParcialEPS IsNot Nothing AndAlso
               dsParcialEPS.Tables.Count > 0 AndAlso
               dsParcialEPS.Tables(0).Rows.Count > 0 Then
                document.Add(New Paragraph("DETALLE CXC PARCIAL POR EPS").
                    SetFont(titleFont).SetFontSize(10).SetFontColor(azulOscuro))
                document.Add(New Paragraph(" "))

                Dim tablaParcial = CrearTablaGerencial(3, {"EPS", "Cantidad Registros", "Valor Total"})
                For Each row As DataRow In dsParcialEPS.Tables(0).Rows
                    Dim eps As String = If(IsDBNull(row("EPS")), "SIN EPS", row("EPS").ToString())
                    Dim cantidad As String = If(IsDBNull(row("Cantidad")), "0", row("Cantidad").ToString())
                    Dim total As Decimal = If(IsDBNull(row("Total")), 0D, Convert.ToDecimal(row("Total")))
                    AgregarFila(tablaParcial, {eps, cantidad, total.ToString("C0", co)})
                Next
                Dim totalRegistrosParcial As Integer = dsParcialEPS.Tables(0).AsEnumerable().Sum(Function(r) Convert.ToInt32(r("Cantidad")))
                AgregarFilaTotales(tablaParcial, {
                    "TOTAL",
                    totalRegistrosParcial.ToString(),
                    totalCXC_Parcial.ToString("C0", co)
                })
                document.Add(tablaParcial)
                document.Add(New Paragraph(" "))
            End If

            ' ====================== 4) PAGADAS (APLICADOS) ======================
            Dim dsPagadasPorEPS As DataSet
            If fechaFinPagadas.Year <= 2024 Then
                Dim sqlPagadasPorEPS As String = $"
    SELECT 
        CASE 
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('ALIANSALUD', 'ALIANSALUD EPS')               THEN 'ALIANSALUD'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('COMPENSAR', 'COMPENSAR EPS')                 THEN 'COMPENSAR'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('FAMISANAR', 'EPS FAMISANAR LTDA')            THEN 'FAMISANAR'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('SANITAS', 'EPS SANITAS')                     THEN 'SANITAS'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('EPS SURA')                                   THEN 'SURA'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('NUEVA EPS', 'LA NUEVA EPS')                  THEN 'NUEVA EPS'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('SALUD TOTAL', 'SALUD TOTAL EPS')             THEN 'SALUD TOTAL'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('CAPITAL SALUD', 'RECAUDO SGP CAPITAL SALUD') THEN 'CAPITAL SALUD'
            WHEN EPS IS NULL                                                                 THEN 'SIN EPS'
            ELSE UPPER(LTRIM(RTRIM(EPS)))
        END AS EPS,
        COUNT(*) AS Cantidad,
        SUM(CAST(REPLACE(valor_aprobado, ',', '.') AS FLOAT)) AS Total
    FROM {database}..HISTORIAL_HUSI
    WHERE ESTADO_FINAL_PROCESO = 'PAGADA'
      AND observaciones = 'pagadas informe 7'
    GROUP BY 
        CASE 
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('ALIANSALUD', 'ALIANSALUD EPS')               THEN 'ALIANSALUD'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('COMPENSAR', 'COMPENSAR EPS')                 THEN 'COMPENSAR'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('FAMISANAR', 'EPS FAMISANAR LTDA')            THEN 'FAMISANAR'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('SANITAS', 'EPS SANITAS')                     THEN 'SANITAS'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('EPS SURA')                                   THEN 'SURA'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('NUEVA EPS', 'LA NUEVA EPS')                  THEN 'NUEVA EPS'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('SALUD TOTAL', 'SALUD TOTAL EPS')             THEN 'SALUD TOTAL'
            WHEN UPPER(LTRIM(RTRIM(EPS))) IN ('CAPITAL SALUD', 'RECAUDO SGP CAPITAL SALUD') THEN 'CAPITAL SALUD'
            WHEN EPS IS NULL                                                                 THEN 'SIN EPS'
            ELSE UPPER(LTRIM(RTRIM(EPS)))
        END
    ORDER BY Total DESC"
                dsPagadasPorEPS = cls.CrearDS(sqlPagadasPorEPS)
            Else
                Dim sqlPagadasPorEPS As String = $"
    SELECT 
        CASE 
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('ALIANSALUD', 'ALIANSALUD EPS')               THEN 'ALIANSALUD'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('COMPENSAR', 'COMPENSAR EPS')                 THEN 'COMPENSAR'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('FAMISANAR', 'EPS FAMISANAR LTDA')            THEN 'FAMISANAR'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('SANITAS', 'EPS SANITAS')                     THEN 'SANITAS'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('EPS SURA')                                   THEN 'SURA'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('NUEVA EPS', 'LA NUEVA EPS')                  THEN 'NUEVA EPS'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('SALUD TOTAL', 'SALUD TOTAL EPS')             THEN 'SALUD TOTAL'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('CAPITAL SALUD', 'RECAUDO SGP CAPITAL SALUD') THEN 'CAPITAL SALUD'
            WHEN H.EPS IS NULL                                                                 THEN 'SIN EPS'
            ELSE UPPER(LTRIM(RTRIM(H.EPS)))
        END AS EPS,
        COUNT(DISTINCT H.SECUENCIAL_KACTUS) AS Cantidad,
        SUM(TRY_CAST(HI.VALAPR AS FLOAT)) AS Total
    FROM {database}..HISPAGOS HI
    INNER JOIN {database}..CARTERA CA 
        ON CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = HI.NUMCOMPAG
        AND CA.FECHA_PAGO BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' 
                             AND '{fechaFinPagadas:yyyy-MM-dd}'
    LEFT JOIN {database}..RADICACIONES R 
        ON R.NUMRAD = HI.NUMRAD
    LEFT JOIN {database}..HISTORIAL_HUSI H 
        ON (
            (H.NO_RADICACION IS NOT NULL AND H.NO_RADICACION <> '' 
             AND R.NO_RADICACION = H.NO_RADICACION)
            OR
            ((H.NO_RADICACION IS NULL OR H.NO_RADICACION = '')
             AND H.SECUENCIAL_KACTUS IS NOT NULL AND H.SECUENCIAL_KACTUS <> ''
             AND R.TXTMEDTELCTO = H.SECUENCIAL_KACTUS)
        )
    WHERE H.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' 
                                           AND '{fechaFinPagadas:yyyy-MM-dd}'
      AND H.ESTADO_FINAL_PROCESO IN ('PAGADA', 'DP')
      AND (H.ESTADO_FINAL_PROCESO <> 'PAGADA' OR H.SECUENCIAL_KACTUS NOT LIKE '%-%')
    GROUP BY 
        CASE 
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('ALIANSALUD', 'ALIANSALUD EPS')               THEN 'ALIANSALUD'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('COMPENSAR', 'COMPENSAR EPS')                 THEN 'COMPENSAR'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('FAMISANAR', 'EPS FAMISANAR LTDA')            THEN 'FAMISANAR'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('SANITAS', 'EPS SANITAS')                     THEN 'SANITAS'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('EPS SURA')                                   THEN 'SURA'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('NUEVA EPS', 'LA NUEVA EPS')                  THEN 'NUEVA EPS'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('SALUD TOTAL', 'SALUD TOTAL EPS')             THEN 'SALUD TOTAL'
            WHEN UPPER(LTRIM(RTRIM(H.EPS))) IN ('CAPITAL SALUD', 'RECAUDO SGP CAPITAL SALUD') THEN 'CAPITAL SALUD'
            WHEN H.EPS IS NULL                                                                 THEN 'SIN EPS'
            ELSE UPPER(LTRIM(RTRIM(H.EPS)))
        END
    ORDER BY Total DESC"
                dsPagadasPorEPS = cls.CrearDS(sqlPagadasPorEPS)
            End If

            Dim dsPagadasPorAnio As DataSet
            If fechaFinPagadas.Year <= 2024 Then
                Dim sqlPagadasPorAnio As String = $"
                SELECT 
                    CASE 
                        WHEN ANO_RECEPCION = 2024 AND UPPER(ORIGEN) = 'EXCEL' THEN 2024
                        WHEN ANO_RECEPCION = 2024 AND (ORIGEN IS NULL OR UPPER(ORIGEN) <> 'EXCEL') THEN 2025
                        ELSE ANO_RECEPCION
                    END AS Anio,
                    COUNT(*) AS Cantidad,
                    SUM(CAST(REPLACE(valor_aprobado, ',', '.') AS FLOAT)) AS Total
                FROM {database}..HISTORIAL_HUSI
                WHERE ESTADO_FINAL_PROCESO = 'PAGADA'
                  AND observaciones = 'pagadas informe 7'
                GROUP BY 
                    CASE 
                        WHEN ANO_RECEPCION = 2024 AND UPPER(ORIGEN) = 'EXCEL' THEN 2024
                        WHEN ANO_RECEPCION = 2024 AND (ORIGEN IS NULL OR UPPER(ORIGEN) <> 'EXCEL') THEN 2025
                        ELSE ANO_RECEPCION
                    END
                ORDER BY Anio DESC"
                dsPagadasPorAnio = cls.CrearDS(sqlPagadasPorAnio)
            Else
                Dim sqlPagadasPorAnio As String = $"
                SELECT 
                    CASE 
                        WHEN H.ANO_RECEPCION = 2024 AND UPPER(H.ORIGEN) = 'EXCEL' THEN 2024
                        WHEN H.ANO_RECEPCION = 2024 AND (H.ORIGEN IS NULL OR UPPER(H.ORIGEN) <> 'EXCEL') THEN 2025
                        ELSE H.ANO_RECEPCION
                    END AS Anio,
                    COUNT(DISTINCT 
                        CASE 
                            WHEN H.NO_RADICACION IS NOT NULL AND H.NO_RADICACION <> '' 
                            THEN H.NO_RADICACION
                            ELSE H.SECUENCIAL_KACTUS
                        END
                    ) AS Cantidad,
                    SUM(TRY_CAST(HI.VALAPR AS FLOAT)) AS Total
                FROM {database}..HISPAGOS HI
                INNER JOIN {database}..CARTERA CA 
                    ON CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = HI.NUMCOMPAG
                    AND CA.FECHA_PAGO BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' 
                                         AND '{fechaFinPagadas:yyyy-MM-dd}'
                LEFT JOIN {database}..RADICACIONES R 
                    ON R.NUMRAD = HI.NUMRAD
                LEFT JOIN {database}..HISTORIAL_HUSI H 
                    ON (
                        (H.NO_RADICACION IS NOT NULL AND H.NO_RADICACION <> '' 
                         AND R.NO_RADICACION = H.NO_RADICACION)
                        OR
                        ((H.NO_RADICACION IS NULL OR H.NO_RADICACION = '')
                         AND H.SECUENCIAL_KACTUS IS NOT NULL AND H.SECUENCIAL_KACTUS <> ''
                         AND R.TXTMEDTELCTO = H.SECUENCIAL_KACTUS)
                    )
                WHERE H.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' 
                                           AND '{fechaFinPagadas:yyyy-MM-dd}'
      AND H.ESTADO_FINAL_PROCESO IN ('PAGADA', 'DP')
      AND (H.ESTADO_FINAL_PROCESO <> 'PAGADA' OR H.SECUENCIAL_KACTUS NOT LIKE '%-%')
                GROUP BY 
                    CASE 
                        WHEN H.ANO_RECEPCION = 2024 AND UPPER(H.ORIGEN) = 'EXCEL' THEN 2024
                        WHEN H.ANO_RECEPCION = 2024 AND (H.ORIGEN IS NULL OR UPPER(H.ORIGEN) <> 'EXCEL') THEN 2025
                        ELSE H.ANO_RECEPCION
                    END
                ORDER BY Anio DESC"
                dsPagadasPorAnio = cls.CrearDS(sqlPagadasPorAnio)
            End If

            If dsPagadasPorEPS IsNot Nothing AndAlso
              dsPagadasPorEPS.Tables.Count > 0 AndAlso
              dsPagadasPorEPS.Tables(0).Rows.Count > 0 Then
                document.Add(New Paragraph("DETALLE PAGADA POR EPS (RECIBOS APLICADOS)").
            SetFont(titleFont).SetFontSize(10).SetFontColor(azulOscuro))
                document.Add(New Paragraph(" "))

                Dim tablaPagadasPorEPS = CrearTablaGerencial(3, {"EPS", "Cantidad Registros", "Valor Total"})
                Dim totalPagadoEPS As Decimal = 0D
                For Each row As DataRow In dsPagadasPorEPS.Tables(0).Rows
                    Dim eps As String = If(IsDBNull(row("EPS")), "SIN EPS", row("EPS").ToString())
                    Dim cantidad As Integer = If(IsDBNull(row("Cantidad")), 0, Convert.ToInt32(row("Cantidad")))
                    Dim total As Decimal = If(IsDBNull(row("Total")), 0D, Convert.ToDecimal(row("Total")))
                    totalPagadoEPS += total
                    AgregarFila(tablaPagadasPorEPS, {
                   eps,
                   cantidad.ToString(),
                   total.ToString("C0", co)
               })
                Next
                Dim totalRegistrosPagadas As Integer =
               dsPagadasPorEPS.Tables(0).AsEnumerable().Sum(Function(r) Convert.ToInt32(r("Cantidad")))
                AgregarFilaTotales(tablaPagadasPorEPS, {
               "TOTAL",
               totalRegistrosPagadas.ToString(),
               totalPagadoEPS.ToString("C0", co)
           })
                document.Add(tablaPagadasPorEPS)
                document.Add(New Paragraph(" "))
            End If

            If dsPagadasPorAnio IsNot Nothing AndAlso
              dsPagadasPorAnio.Tables.Count > 0 AndAlso
              dsPagadasPorAnio.Tables(0).Rows.Count > 0 Then
                document.Add(New Paragraph("DETALLE PAGADA POR AÑO (RECIBOS APLICADOS)").
               SetFont(titleFont).SetFontSize(10).SetFontColor(azulOscuro))
                document.Add(New Paragraph(" "))

                Dim tablaPagadasPorAnio = CrearTablaGerencial(3, {"Año", "Cantidad Registros", "Valor Total"})
                Dim totalPagadoAnio As Decimal = 0D
                For Each row As DataRow In dsPagadasPorAnio.Tables(0).Rows
                    Dim anio As String = If(IsDBNull(row("Anio")), "SIN AÑO", row("Anio").ToString())
                    Dim cantidad As Integer = If(IsDBNull(row("Cantidad")), 0, Convert.ToInt32(row("Cantidad")))
                    Dim total As Decimal = If(IsDBNull(row("Total")), 0D, Convert.ToDecimal(row("Total")))
                    totalPagadoAnio += total
                    AgregarFila(tablaPagadasPorAnio, {
                   anio,
                   cantidad.ToString(),
                   total.ToString("C0", co)
               })
                Next
                Dim totalRegistrosPagadasAnio As Integer =
               dsPagadasPorAnio.Tables(0).AsEnumerable().Sum(Function(r) Convert.ToInt32(r("Cantidad")))
                AgregarFilaTotales(tablaPagadasPorAnio, {
               "TOTAL",
               totalRegistrosPagadasAnio.ToString(),
               totalPagadoAnio.ToString("C0", co)
           })
                document.Add(tablaPagadasPorAnio)
                document.Add(New Paragraph(" "))
            End If

            ' ====================== 5) RECIBOS DE CAJA POR APLICAR (DESCUADRE) ======================
            If fechaFinPagadas.Year > 2024 AndAlso RCIM > 0 Then
                Dim sqlRCSinAplicar As String = $"
            SELECT 
                NO_IDENTIFICACION,
                EPS,
                    rc_husi,
                VALOR_APROBADO
            FROM {database}..HISTORIAL_HUSI_NOENCONTRADAS
            ORDER BY EPS, NO_IDENTIFICACION"
                Dim dsRCSinAplicar = cls.CrearDS(sqlRCSinAplicar)
                If dsRCSinAplicar IsNot Nothing AndAlso
               dsRCSinAplicar.Tables.Count > 0 AndAlso
               dsRCSinAplicar.Tables(0).Rows.Count > 0 Then
                    document.Add(New Paragraph("DETALLE RECIBOS DE CAJA POR APLICAR (DESCUADRE)").
                   SetFont(titleFont).SetFontSize(10).SetFontColor(azulOscuro))
                    document.Add(New Paragraph(" "))
                    Dim tablaRCSinAplicar = CrearTablaGerencial(4, {"IDENTIFICACION", "EPS", "RECIBO CAJA", "VALOR"})
                    Dim totalRCSinAplicar As Decimal = 0D
                    For Each row As DataRow In dsRCSinAplicar.Tables(0).Rows
                        Dim identificacion As String = If(IsDBNull(row("NO_IDENTIFICACION")), "", row("NO_IDENTIFICACION").ToString())
                        Dim eps As String = If(IsDBNull(row("EPS")), "", row("EPS").ToString())
                        Dim RC As String = If(IsDBNull(row("rc_husi")), "", row("rc_husi").ToString())
                        Dim valor As Decimal = If(IsDBNull(row("VALOR_APROBADO")), 0D, Convert.ToDecimal(row("VALOR_APROBADO")))
                        totalRCSinAplicar += valor
                        AgregarFila(tablaRCSinAplicar, {
                       identificacion,
                       eps,
                       RC,
                       valor.ToString("C0", co)
                   })
                    Next
                    AgregarFilaTotales(tablaRCSinAplicar, {
                   "",
                   "",
                   "TOTAL",
                   totalRCSinAplicar.ToString("C0", co)
               })
                    document.Add(tablaRCSinAplicar)
                    document.Add(New Paragraph(" "))
                End If
            End If

            ' ====================== 6) ANTICIPOS ======================
            If fechaFinPagadas.Year > 2024 AndAlso Anticipos > 0 Then
                Dim sqlAnticiposPorEPS As String = $"
                SELECT
                    C.NUMERO_IDENTIFICACION,
                    ISNULL(H.EPS, 'SIN EPS') AS EPS,
                    C.ANTICIPO AS VALOR
                FROM {database}..HISTORIAL_HUSI H
                INNER JOIN {database}..CONTABILIDAD C
                    ON C.SECUENCIAL_INCAPACIDAD = H.SECUENCIAL_KACTUS
                WHERE H.FECHA_PAGO_CONTABILIZACIÓN
                      BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}'
                      AND '{fechaFinPagadas:yyyy-MM-dd}'
                  AND H.ESTADO_FINAL_PROCESO = 'PAGADA'
                  AND H.CONTINGENCIA LIKE '%maternidad%'
                  AND C.ANTICIPO > 0
                ORDER BY EPS, C.NUMERO_IDENTIFICACION
                "
                Dim dsAnticiposPorEPS = cls.CrearDS(sqlAnticiposPorEPS)
                If dsAnticiposPorEPS IsNot Nothing AndAlso
               dsAnticiposPorEPS.Tables.Count > 0 AndAlso
               dsAnticiposPorEPS.Tables(0).Rows.Count > 0 Then
                    document.Add(New Paragraph("DETALLE ANTICIPOS POR LICENCIA DE MATERNIDAD").SetFont(titleFont).SetFontSize(10).SetFontColor(azulOscuro))
                    document.Add(New Paragraph(" "))
                    Dim tablaAnticiposPorEPS = CrearTablaGerencial(3, {
                        "Documento",
                        "EPS",
                        "Valor"
                 })
                    Dim totalAnticiposEPS As Decimal = 0D
                    For Each row As DataRow In dsAnticiposPorEPS.Tables(0).Rows
                        Dim documento As String = row("NUMERO_IDENTIFICACION").ToString()
                        Dim eps As String = row("EPS").ToString()
                        Dim valor As Decimal = Convert.ToDecimal(row("VALOR"))
                        totalAnticiposEPS += valor
                        AgregarFila(tablaAnticiposPorEPS, {
            documento,
            eps,
            valor.ToString("C0", co)
        })
                    Next
                    AgregarFilaTotales(tablaAnticiposPorEPS, {
        "TOTAL",
        "",
        totalAnticiposEPS.ToString("C0", co)
    })
                    document.Add(tablaAnticiposPorEPS)
                    document.Add(New Paragraph(" "))
                End If
            End If

            ' ====================== 7) DOBLES PAGOS ======================
            Dim sqlDPporEPS As String = $"
            SELECT 
                ISNULL(EPS, 'SIN EPS') AS EPS,
                COUNT(*) AS Cantidad,
                SUM(CAST(VALOR_APROBADO AS FLOAT)) AS Total
            FROM {database}..HISTORIAL_HUSI
            WHERE ESTADO_FINAL_PROCESO = 'DP'
            AND FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioDP:yyyy-MM-dd}' AND '{fechaFinDP:yyyy-MM-dd}'
            GROUP BY EPS
            ORDER BY Total DESC"
            Dim dsDPporEPS = cls.CrearDS(sqlDPporEPS)
            If dsDPporEPS.Tables(0).Rows.Count > 0 Then
                document.Add(New Paragraph("DETALLE DOBLE PAGO POR EPS").
            SetFont(titleFont).SetFontSize(10).SetFontColor(azulOscuro))
                document.Add(New Paragraph(" "))
                Dim tablaDPporEPS = CrearTablaGerencial(3, {"EPS", "Cantidad Registros", "Valor Total"})
                For Each row As DataRow In dsDPporEPS.Tables(0).Rows
                    Dim eps As String = If(IsDBNull(row("EPS")), "SIN EPS", row("EPS").ToString())
                    Dim cantidad As String = If(IsDBNull(row("Cantidad")), "0", row("Cantidad").ToString())
                    Dim total As Decimal = If(IsDBNull(row("Total")), 0D, Convert.ToDecimal(row("Total")))
                    AgregarFila(tablaDPporEPS, {
                eps,
                cantidad,
                total.ToString("C0", co)
            })
                Next
                Dim totalRegistrosDP As Integer = dsDPporEPS.Tables(0).AsEnumerable().Sum(Function(r) Convert.ToInt32(r("Cantidad")))
                AgregarFilaTotales(tablaDPporEPS, {
            "TOTAL",
            totalRegistrosDP.ToString(),
            totalDP.ToString("C0", co)
             })
                document.Add(tablaDPporEPS)
                document.Add(New Paragraph(" "))
            End If

            document.Add(New Paragraph("Reporte generado automáticamente por el sistema FFincap.").
            SetFont(normalFont).SetFontSize(8).SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER))

            document.Close()
            Return ms.ToArray()
        End Using
    End Function

    ' ====================== HELPERS NUEVOS (pegar junto a AgregarFila) ======================
    Private Sub AgregarSubtitulo(ByRef tabla As iText.Layout.Element.Table, ByVal texto As String)
        Dim fBold = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_BOLD)
        Dim color = New DeviceRgb(200, 220, 240)
        Dim c1 As New iText.Layout.Element.Cell()
        c1.Add(New Paragraph(texto).SetFont(fBold).SetFontSize(8))
        c1.SetBackgroundColor(color).SetPadding(3).SetTextAlignment(iText.Layout.Properties.TextAlignment.LEFT)
        tabla.AddCell(c1)
        Dim c2 As New iText.Layout.Element.Cell()
        c2.Add(New Paragraph("").SetFontSize(8))
        c2.SetBackgroundColor(color).SetPadding(3)
        tabla.AddCell(c2)
    End Sub

    Private Sub AgregarFilaDetalle(ByRef tabla As iText.Layout.Element.Table, ByVal concepto As String,
                                   ByVal valor As String, Optional ByVal destacado As Boolean = False)
        Dim fNormal = PdfFontFactory.CreateFont(StandardFonts.HELVETICA)
        Dim fBold = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_BOLD)
        Dim f = If(destacado, fBold, fNormal)
        Dim c1 As New iText.Layout.Element.Cell()
        c1.Add(New Paragraph(concepto).SetFont(f).SetFontSize(8))
        c1.SetPadding(3).SetPaddingLeft(15).SetTextAlignment(iText.Layout.Properties.TextAlignment.LEFT)
        Dim c2 As New iText.Layout.Element.Cell()
        c2.Add(New Paragraph(valor).SetFont(f).SetFontSize(8))
        c2.SetPadding(3).SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER)
        If destacado Then
            Dim gris = New DeviceRgb(230, 230, 230)
            c1.SetBackgroundColor(gris)
            c2.SetBackgroundColor(gris)
        End If
        tabla.AddCell(c1)
        tabla.AddCell(c2)
    End Sub
    Private Function GenerarExcel(fechaCierre As Date, fechaInicioPagadas As Date, fechaFinPagadas As Date,
                     fechaInicioDP As Date, fechaFinDP As Date) As Byte()
        Using wb As New XLWorkbook()

            ' ====================== HOJA 1: CXC ======================
            Dim sqlCXC As String = $"SELECT EPS,SECUENCIAL_KACTUS,NO_IDENTIFICACION, APELLIDOS_NOMBRES,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,DIAS_INCAPACIDAD,CONTINGENCIA,VALOR_CONTABILIDAD,DIAS_CONTABILIDAD,FECHA_ACUMULA, FECHA_AJUSTE_CONTABILIDAD FROM {database}..HISTORIAL_HUSI 
                       WHERE ESTADO_FINAL_PROCESO = 'CXC' 
                       AND FECHA_ACUMULA <= '{fechaCierre:yyyy-MM-dd}'"
            Dim dtCXC As DataTable = cls.CrearDS(sqlCXC).Tables(0)
            If dtCXC.Rows.Count > 0 Then
                Dim wsCXC = wb.Worksheets.Add("CXC")
                AgregarDatosAHoja(wsCXC, dtCXC)
            End If

            ' ====================== HOJA 2: OTROS GASTOS ======================
            Dim sqlgastos As String = $"SELECT EPS,SECUENCIAL_KACTUS,NO_IDENTIFICACION, APELLIDOS_NOMBRES,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,DIAS_INCAPACIDAD,CONTINGENCIA,VALOR_APROBADO,DIAS_CONTABILIDAD,FECHA_ACUMULA, FECHA_AJUSTE_CONTABILIDAD FROM {database}..HISTORIAL_HUSI 
                       WHERE ESTADO_CARGUE_INICIAL='GASTO' AND ESTADO_FINAL_PROCESO='PAGADA' AND FECHA_ACUMULA  BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' AND '{fechaFinPagadas:yyyy-MM-dd}'"
            Dim dtGASTOS As DataTable = cls.CrearDS(sqlgastos).Tables(0)
            If dtGASTOS.Rows.Count > 0 Then
                Dim wsGASTOS = wb.Worksheets.Add("OTROS INGRESOS")
                AgregarDatosAHoja(wsGASTOS, dtGASTOS)
            End If

            ' ====================== HOJA 3: RECIBOS INCOMPLETOS ======================
            Dim sqlRC As String = $"SELECT EPS,SECUENCIAL_KACTUS,NO_IDENTIFICACION, APELLIDOS_NOMBRES,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,DIAS_INCAPACIDAD,CONTINGENCIA,RC_HUSI,VALOR_APROBADO,DIAS_RECONOCIDOS,FECHA_PAGO_CONTABILIZACIÓN, ESTADO_CARGA,OBSERVACIONES FROM {database}..HISTORIAL_HUSI_NOENCONTRADAS 
                       WHERE FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' AND '{fechaFinPagadas:yyyy-MM-dd}'"
            Dim dtRCS As DataTable = cls.CrearDS(sqlRC).Tables(0)
            If dtRCS.Rows.Count > 0 Then
                Dim wsRC = wb.Worksheets.Add("RC INCOMPLETOS")
                AgregarDatosAHoja(wsRC, dtRCS)
            End If

            ' ====================== HOJA 4: PAGADA SIN CONTABILIZACION ======================
            Dim sqlsINcON As String = $"SELECT SECUENCIAL_KACTUS,NO_IDENTIFICACION, APELLIDOS_NOMBRES,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,DIAS_INCAPACIDAD,OBSERVACIONES,DIAS_RECONOCIDOS,RC_HUSI,FECHA_PAGO_CONTABILIZACIÓN  FROM {database}..HISTORIAL_HUSI 
               WHERE OBSERVACIONES='SIN CONTABILIZACION' 
               AND ESTADO_FINAL_PROCESO='PAGADA'
               AND FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' AND '{fechaFinPagadas:yyyy-MM-dd}'"
            Dim dtsqlsINcON As DataTable = cls.CrearDS(sqlsINcON).Tables(0)
            If dtsqlsINcON.Rows.Count > 0 Then
                Dim wssqlsINcON = wb.Worksheets.Add("SIN CONTABILIZACION")
                AgregarDatosAHoja(wssqlsINcON, dtsqlsINcON)
            End If

            ' ====================== HOJA 5: SIN REGISTRO CLIENTE ======================
            Dim sqlSRK As String = $"SELECT
                                    EPS,
                                   SECUENCIAL_KACTUS,
                                   NO_IDENTIFICACION,
                                   APELLIDOS_NOMBRES,
                                   FECHA_INICIO_INCAPACIDAD,
                                   FECHA_FIN_INCAPACIDAD,
                                   DIAS_INCAPACIDAD,
                                   CONTINGENCIA,
                                   DIAS_RECONOCIDOS,
                                   VALOR_APROBADO,
                                   FECHA_PAGO_CONTABILIZACIÓN,
                                   RC_HUSI,
                                   FECHA_ACUMULA
                                FROM {database}..HISTORIAL_HUSI 
                       WHERE OBSERVACIONES = 'SIN REGISTRO CLIENTE'"
            Dim dtSRK As DataTable = cls.CrearDS(sqlSRK).Tables(0)
            If dtSRK.Rows.Count > 0 Then
                Dim wsSRK = wb.Worksheets.Add("SIN REGISTRO")
                AgregarDatosAHoja(wsSRK, dtSRK)
            End If

            ' ====================== HOJA 6: CXC PARCIAL ======================
            Dim sqlCXCParcial As String = $"SELECT 
                                        R.EPS,
                                        C.SECUENCIAL_INCAPACIDAD,
                                        C.NUMERO_IDENTIFICACION,
                                        C.APELLIDOS_NOMBRES,
                                        C.CONCEPTO,
                                        C.NOMBRE_CONCEPTO,
                                        C.CANTIDAD,
                                        C.VALOR,
                                        C.OBSERVACIONES,
                                        C.FECHA_ACUMULA,
                                        C.NUMERO_INCAPACIDAD,
                                        C.ORIGEN,
                                        C.ESTADO_PROCESO_INICIAL,
                                        C.ANTICIPO,
                                        C.FALTANTE,
                                        C.MAYOR
                                        FROM CONTABILIDAD C
                                        LEFT JOIN HISTORIAL_HUSI R ON C.SECUENCIAL_INCAPACIDAD = R.SECUENCIAL_KACTUS
                                        WHERE C.ESTADO_PROCESO_INICIAL = 'CXC PARCIAL'"
            Dim dtCXCParcial As DataTable = cls.CrearDS(sqlCXCParcial).Tables(0)
            If dtCXCParcial.Rows.Count > 0 Then
                Dim wsCXCParcial = wb.Worksheets.Add("CXC PARCIAL")
                AgregarDatosAHoja(wsCXCParcial, dtCXCParcial)
            End If


            ' ====================== HOJA 7: CXC PARCIAL ANTERIOR ======================
            Dim sqlCXCANTERIOR As String = $"SELECT 
                                        R.EPS,
                                        C.SECUENCIAL_INCAPACIDAD,
                                        C.NUMERO_IDENTIFICACION,
                                        C.APELLIDOS_NOMBRES,
                                        C.CONCEPTO,
                                        C.NOMBRE_CONCEPTO,
                                        C.CANTIDAD,
                                        C.VALOR,
                                        C.OBSERVACIONES,
                                        C.FECHA_ACUMULA,
                                        C.NUMERO_INCAPACIDAD,
                                        C.ORIGEN,
                                        C.ESTADO_PROCESO_INICIAL,
                                        C.ANTICIPO,
                                        C.FALTANTE,
                                        C.MAYOR
                                        FROM CONTABILIDAD C
                                        LEFT JOIN HISTORIAL_HUSI R ON C.SECUENCIAL_INCAPACIDAD = R.SECUENCIAL_KACTUS
                                        WHERE C.ESTADO_PROCESO_INICIAL = 'CXC PARCIAL ANTERIOR'"
            Dim dtCXCANTERIOR As DataTable = cls.CrearDS(sqlCXCANTERIOR).Tables(0)
            If dtCXCANTERIOR.Rows.Count > 0 Then
                Dim wsCXCANTERIOR = wb.Worksheets.Add("CXC PARCIAL ANTERIOR")
                AgregarDatosAHoja(wsCXCANTERIOR, dtCXCANTERIOR)
            End If


            ' ====================== HOJA : OTROS INGRESOS 2024======================
            Dim sqlOTROSINGRESOS2 As String = $"SELECT 
                                        R.EPS,
                                        C.SECUENCIAL_INCAPACIDAD,
                                        C.NUMERO_IDENTIFICACION,
                                        C.APELLIDOS_NOMBRES,
                                        C.CONCEPTO,
                                        C.NOMBRE_CONCEPTO,
                                        C.CANTIDAD,
                                        C.VALOR,
                                        C.OBSERVACIONES,
                                        C.FECHA_ACUMULA,
                                        C.NUMERO_INCAPACIDAD,
                                        C.ORIGEN,
                                        C.ESTADO_PROCESO_INICIAL,
                                        C.ANTICIPO,
                                        C.FALTANTE,
                                        C.MAYOR
                                        FROM CONTABILIDAD C
                                        LEFT JOIN HISTORIAL_HUSI R ON C.SECUENCIAL_INCAPACIDAD = R.SECUENCIAL_KACTUS
                                        WHERE C.ESTADO_PROCESO_INICIAL = 'PAGADA' AND C.OTROS_INGRESOS>0 AND R.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' AND '{fechaFinPagadas:yyyy-MM-dd}'"

            Dim dtOTROSINGRESOS2 As DataTable = cls.CrearDS(sqlOTROSINGRESOS2).Tables(0)
            If dtOTROSINGRESOS2.Rows.Count > 0 Then
                Dim wsOTROSINGRESOS2 = wb.Worksheets.Add("OTROS INGRESOS 2024")
                AgregarDatosAHoja(wsOTROSINGRESOS2, dtOTROSINGRESOS2)
            End If


            ' ====================== HOJA 8: MENOR -100000 ======================
            Dim sqlMENORc As String = $" SELECT 
                   EPS,SECUENCIAL_KACTUS,NO_IDENTIFICACION,APELLIDOS_NOMBRES,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,DIAS_INCAPACIDAD,
                               CONTINGENCIA,DIAS_RECONOCIDOS,VALOR_APROBADO,FECHA_PAGO_CONTABILIZACIÓN,RC_HUSI,DIF_VALOR_EPS_HUSI,VALOR_DIFERENCIA_EPS_CONTABILIDAD,
                               VALOR_CONTABILIDAD,DIAS_CONTABILIDAD,DIFERENCIA_HUSI_CONTABILIDAD,FECHA_ACUMULA,FECHA_AJUSTE_CONTABILIDAD
                FROM {database}..HISTORIAL_HUSI 
                WHERE FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' 
                                                        AND '{fechaFinPagadas:yyyy-MM-dd}'
                  AND ESTADO_FINAL_PROCESO = 'PAGADA'
                  AND TRY_CAST(DIF_VALOR_EPS_HUSI AS FLOAT) > -100000
                 AND TRY_CAST(DIF_VALOR_EPS_HUSI AS FLOAT) < 0"
            Dim dtMENORc As DataTable = cls.CrearDS(sqlMENORc).Tables(0)
            If dtMENORc.Rows.Count > 0 Then
                Dim wsMENORc = wb.Worksheets.Add("MENOR -100000")
                AgregarDatosAHoja(wsMENORc, dtMENORc)
            End If

            ' ====================== HOJA 10: PAGADAS ======================
            Dim dtPagadas As DataTable
            If fechaFinPagadas.Year <= 2024 Then
                Dim sqlPagadas As String = $"SELECT EPS,SECUENCIAL_KACTUS,NO_IDENTIFICACION,APELLIDOS_NOMBRES,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,DIAS_INCAPACIDAD,
                               CONTINGENCIA,DIAS_RECONOCIDOS,VALOR_APROBADO,FECHA_PAGO_CONTABILIZACIÓN,RC_HUSI,DIF_VALOR_EPS_HUSI,VALOR_DIFERENCIA_EPS_CONTABILIDAD,
                               VALOR_CONTABILIDAD,DIAS_CONTABILIDAD,DIFERENCIA_HUSI_CONTABILIDAD,FECHA_ACUMULA,FECHA_AJUSTE_CONTABILIDAD
                               FROM {database}..HISTORIAL_HUSI 
                               WHERE ESTADO_FINAL_PROCESO = 'PAGADA'
                               AND OBSERVACIONES = 'pagadas informe 7'"
                dtPagadas = cls.CrearDS(sqlPagadas).Tables(0)
            Else
                Dim sqlPagadas As String = $"
SELECT 
H.EPS,
H.SECUENCIAL_KACTUS,
H.NO_IDENTIFICACION,
H.APELLIDOS_NOMBRES,
H.FECHA_INICIO_INCAPACIDAD,
H.FECHA_FIN_INCAPACIDAD,
H.DIAS_INCAPACIDAD,
H.CONTINGENCIA,
H.DIAS_RECONOCIDOS,
CAST(HI.VALAPR AS DECIMAL(18,2)) AS VALOR_PAGO,
CAST(H.VALOR_APROBADO AS DECIMAL(18,2)) AS VALOR_APROBADO_TOTAL,
H.FECHA_PAGO_CONTABILIZACIÓN,
H.RC_HUSI,

CASE 
    WHEN CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = CAST(H.RC_HUSI AS VARCHAR(50)) THEN
        CASE 
            WHEN H.CONTINGENCIA LIKE '%maternidad%' 
                 AND TRY_CAST(H.DIAS_CONTABILIDAD AS FLOAT) < TRY_CAST(H.DIAS_RECONOCIDOS AS FLOAT)
                 AND (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT)) > 0
            THEN 0
            ELSE TRY_CAST(H.DIF_VALOR_EPS_HUSI AS DECIMAL(18,2))
        END
    ELSE 0
END AS DIF_VALOR_EPS_HUSI,

CASE 
    WHEN CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = CAST(H.RC_HUSI AS VARCHAR(50))
    THEN TRY_CAST(H.VALOR_DIFERENCIA_EPS_CONTABILIDAD AS DECIMAL(18,2))
    ELSE 0
END AS VALOR_DIFERENCIA_EPS_CONTABILIDAD,

CASE 
    WHEN CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = CAST(H.RC_HUSI AS VARCHAR(50))
    THEN TRY_CAST(H.VALOR_CONTABILIDAD AS DECIMAL(18,2))
    ELSE 0
END AS VALOR_CONTABILIDAD,

H.DIAS_CONTABILIDAD,

CASE 
    WHEN CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = CAST(H.RC_HUSI AS VARCHAR(50))
    THEN TRY_CAST(H.DIFERENCIA_HUSI_CONTABILIDAD AS DECIMAL(18,2))
    ELSE 0
END AS DIFERENCIA_HUSI_CONTABILIDAD,

H.FECHA_ACUMULA,
H.FECHA_AJUSTE_CONTABILIDAD,

CASE 
    WHEN CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = CAST(H.RC_HUSI AS VARCHAR(50)) THEN
        CASE 
            WHEN H.CONTINGENCIA LIKE '%maternidad%' 
                 AND TRY_CAST(H.DIAS_CONTABILIDAD AS FLOAT) < TRY_CAST(H.DIAS_RECONOCIDOS AS FLOAT)
                 AND (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT)) > 0
            THEN (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT))
            ELSE 0
        END
    ELSE 0
END AS ANTICIPO,

CASE 
    WHEN CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = CAST(H.RC_HUSI AS VARCHAR(50)) THEN
        CASE 
            WHEN H.CONTINGENCIA NOT LIKE '%maternidad%' 
                 AND (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT)) < 0
            THEN (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT))
            ELSE 0
        END
    ELSE 0
END AS CXC,

CASE 
    WHEN CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = CAST(H.RC_HUSI AS VARCHAR(50)) THEN
        CASE 
            WHEN H.CONTINGENCIA NOT LIKE '%maternidad%' 
                 AND (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT)) > 0
            THEN (TRY_CAST(H.VALOR_APROBADO AS FLOAT) - TRY_CAST(H.VALOR_CONTABILIDAD AS FLOAT))
            ELSE 0
        END
    ELSE 0
END AS MAYOR

FROM {database}..HISPAGOS HI
INNER JOIN {database}..CARTERA CA 
ON CAST(CA.RECIBO_CAJA AS VARCHAR(50)) = HI.NUMCOMPAG
AND CA.FECHA_PAGO BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' 
                     AND '{fechaFinPagadas:yyyy-MM-dd}'
LEFT JOIN {database}..RADICACIONES R 
ON R.NUMRAD = HI.NUMRAD
LEFT JOIN {database}..HISTORIAL_HUSI H 
ON (
    (H.NO_RADICACION IS NOT NULL AND H.NO_RADICACION <> '' 
     AND R.NO_RADICACION = H.NO_RADICACION)
    OR
    ((H.NO_RADICACION IS NULL OR H.NO_RADICACION = '')
     AND H.SECUENCIAL_KACTUS IS NOT NULL AND H.SECUENCIAL_KACTUS <> ''
     AND R.TXTMEDTELCTO = H.SECUENCIAL_KACTUS)
)
WHERE H.FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' 
                AND '{fechaFinPagadas:yyyy-MM-dd}'
AND H.ESTADO_FINAL_PROCESO = 'PAGADA'
AND H.SECUENCIAL_KACTUS NOT LIKE '%-%'
ORDER BY H.SECUENCIAL_KACTUS, HI.FECPAG"
                dtPagadas = cls.CrearDS(sqlPagadas).Tables(0)
            End If
            If dtPagadas.Rows.Count > 0 Then
                Dim wsPagadas = wb.Worksheets.Add("PAGADAS")
                AgregarDatosAHoja(wsPagadas, dtPagadas)
            End If

            ' ====================== HOJA 10: DP (Dobles Pagos) ======================
            Dim dtDP As DataTable
            If fechaFinPagadas.Year <= 2024 Then
                Dim sqlDP As String = $"SELECT 
                                   EPS,
                                   SECUENCIAL_KACTUS,
                                   NO_IDENTIFICACION,
                                   APELLIDOS_NOMBRES,
                                   FECHA_INICIO_INCAPACIDAD,
                                   FECHA_FIN_INCAPACIDAD,
                                   DIAS_INCAPACIDAD,
                                   CONTINGENCIA,
                                   DIAS_RECONOCIDOS,
                                   VALOR_APROBADO,
                                   FECHA_PAGO_CONTABILIZACIÓN,
                                   RC_HUSI,
                                   FECHA_ACUMULA
                          FROM {database}..HISTORIAL_HUSI 
                          WHERE ESTADO_FINAL_PROCESO = 'DP'"
                dtDP = cls.CrearDS(sqlDP).Tables(0)
            Else
                Dim sqlDP As String = $"SELECT 
                                   EPS,
                                   SECUENCIAL_KACTUS,
                                   NO_IDENTIFICACION,
                                   APELLIDOS_NOMBRES,
                                   FECHA_INICIO_INCAPACIDAD,
                                   FECHA_FIN_INCAPACIDAD,
                                   DIAS_INCAPACIDAD,
                                   CONTINGENCIA,
                                   DIAS_RECONOCIDOS,
                                   VALOR_APROBADO,
                                   FECHA_PAGO_CONTABILIZACIÓN,
                                   RC_HUSI,
                                   FECHA_ACUMULA
                          FROM {database}..HISTORIAL_HUSI 
                          WHERE ESTADO_FINAL_PROCESO = 'DP' 
                          AND FECHA_PAGO_CONTABILIZACIÓN BETWEEN '{fechaInicioDP:yyyy-MM-dd}' AND '{fechaFinDP:yyyy-MM-dd}'"
                dtDP = cls.CrearDS(sqlDP).Tables(0)
            End If
            If dtDP.Rows.Count > 0 Then
                Dim wsDP = wb.Worksheets.Add("DP")
                AgregarDatosAHoja(wsDP, dtDP)
            End If

            If wb.Worksheets.Count = 0 Then
                wb.Worksheets.Add("Sin Datos")
            End If

            Using ms As New MemoryStream()
                wb.SaveAs(ms)
                Return ms.ToArray()
            End Using
        End Using
    End Function

    Private Sub AgregarDatosAHoja(ws As IXLWorksheet, dt As DataTable)
        For col As Integer = 0 To dt.Columns.Count - 1
            ws.Cell(1, col + 1).Value = dt.Columns(col).ColumnName
            ws.Cell(1, col + 1).Style.Font.Bold = True
            ws.Cell(1, col + 1).Style.Fill.BackgroundColor = XLColor.LightBlue
        Next
        For row As Integer = 0 To dt.Rows.Count - 1
            For col As Integer = 0 To dt.Columns.Count - 1
                Dim valor = dt.Rows(row)(col)
                If TypeOf valor Is DateTime Then
                    ws.Cell(row + 2, col + 1).Value = CType(valor, DateTime)
                    ws.Cell(row + 2, col + 1).Style.DateFormat.Format = "dd/MM/yyyy"
                ElseIf IsNumeric(valor) Then
                    ws.Cell(row + 2, col + 1).Value = Convert.ToDouble(valor)
                Else
                    ws.Cell(row + 2, col + 1).Value = If(IsDBNull(valor), "", valor.ToString())
                End If
            Next
        Next
        ws.Columns().AdjustToContents()
    End Sub
    Private Sub SubirPDFaAzure(pdfBytes As Byte(), nit As String, fecha As Date)
        Dim fechaSegura As String = fecha.ToString("yyyyMMdd")
        Dim shareName As String = "soportes"
        Dim fileName As String = $"Comprobante{fechaSegura}.pdf"
        Dim relativePath As String = $"CierreContable/{nit}/Comprobantes"
        Dim connectionString As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
        Dim shareClient As New ShareClient(connectionString, shareName)
        Dim directoryClient As ShareDirectoryClient = shareClient.GetRootDirectoryClient()
        For Each folder As String In relativePath.Split("/"c)
            directoryClient = directoryClient.GetSubdirectoryClient(folder)
            directoryClient.CreateIfNotExists()
        Next
        Dim fileClient = directoryClient.GetFileClient(fileName)
        Using stream = New MemoryStream(pdfBytes)
            fileClient.Create(stream.Length)
            fileClient.UploadRange(New HttpRange(0, stream.Length), stream)
        End Using
    End Sub
    Private Sub SubirExcelAAzure(excelBytes As Byte(), nit As String, fecha As Date)
        Dim fechaSegura As String = fecha.ToString("yyyyMMdd")
        Dim shareName As String = "soportes"
        Dim fileName As String = $"Registros{fechaSegura}.xlsx"
        Dim relativePath As String = $"CierreContable/{nit}/Registros"
        Dim connectionString As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
        Dim shareClient As New ShareClient(connectionString, shareName)
        Dim directoryClient As ShareDirectoryClient = shareClient.GetRootDirectoryClient()
        For Each folder As String In relativePath.Split("/"c)
            directoryClient = directoryClient.GetSubdirectoryClient(folder)
            directoryClient.CreateIfNotExists()
        Next
        Dim fileClient = directoryClient.GetFileClient(fileName)
        Using stream = New MemoryStream(excelBytes)
            fileClient.Create(stream.Length)
            Dim buffer(1024 * 1024 - 1) As Byte
            Dim offset As Long = 0
            Dim bytesRead As Integer
            Do
                bytesRead = stream.Read(buffer, 0, buffer.Length)
                If bytesRead > 0 Then
                    Using chunkStream As New MemoryStream(buffer, 0, bytesRead)
                        fileClient.UploadRange(New HttpRange(offset, bytesRead), chunkStream)
                    End Using
                    offset += bytesRead
                End If
            Loop While bytesRead > 0
        End Using
    End Sub
    Private Sub EnviarArchivoAlNavegador(archivoBytes As Byte(), contentType As String, nombreArchivo As String)
        Response.Clear()
        Response.Buffer = True
        Response.ContentType = contentType
        Response.AddHeader("content-disposition", $"attachment;filename={nombreArchivo}")
        Response.OutputStream.Write(archivoBytes, 0, archivoBytes.Length)
        Response.Flush()
        Response.End()
    End Sub
    Protected Sub btnBuscar_Click(sender As Object, e As EventArgs) Handles btnBuscar.Click
        Try
            If String.IsNullOrWhiteSpace(txtFechaInicial.Text) Then
                reportarAdvertencia("Por favor, ingrese una fecha de cierre.")
                Exit Sub
            End If
            Dim fechaCierre As Date = Date.Parse(txtFechaInicial.Text)
            txtFinCXC.Text = fechaCierre.ToString("yyyy-MM-dd")
            txtFinPagadas.Text = fechaCierre.ToString("yyyy-MM-dd")
            txtInicioPagadas.Text = fechaCierre.AddMonths(-1).AddDays(1).ToString("yyyy-MM-dd")
            txtFinDP.Text = fechaCierre.ToString("yyyy-MM-dd")
            txtInicioDP.Text = fechaCierre.AddMonths(-1).AddDays(1).ToString("yyyy-MM-dd")
            txtFinAnticipo.Text = fechaCierre.ToString("yyyy-MM-dd")
            txtInicioAnticipo.Text = fechaCierre.AddMonths(-1).AddDays(1).ToString("yyyy-MM-dd")
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "MostrarModal", "mostrarModalFechas();", True)
        Catch ex As Exception
            reportarError("Error: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnAceptarFechas_Click(sender As Object, e As EventArgs) Handles btnAceptarFechas.Click
        Try
            Dim fechaCierre As Date = Date.Parse(txtFechaInicial.Text)
            Dim fechaInicioPagadas As Date = Date.Parse(txtInicioPagadas.Text)
            Dim fechaFinPagadas As Date = Date.Parse(txtFinPagadas.Text)
            Dim fechaInicioDP As Date = Date.Parse(txtInicioDP.Text)
            Dim fechaFinDP As Date = Date.Parse(txtFinDP.Text)
            Dim Fechanticipo As Date = Date.Parse(txtInicioAnticipo.Text)
            Dim mes As Integer = fechaCierre.Month
            Dim anio As Integer = fechaCierre.Year
            Dim usuarioRegistro As String = Session("usuario")
            sql = $"SELECT * FROM {database}..EMPRESAS WHERE CODEMP = '{Session("empresa")}'"
            Dim dsEmp = cls.CrearDS(sql)
            Dim empresa = dsEmp.Tables(0).Rows(0)("EMPRESA").ToString()
            Dim nit = dsEmp.Tables(0).Rows(0)("NIT").ToString()
            Dim sqlValidacion As String = $"SELECT COUNT(*) 
            FROM {database}..CIERRES_CONTABLES 
            WHERE NIT = '{nit}' 
              AND FECHA_CIERRE = '{fechaCierre:yyyy-MM-dd}'"
            Dim existe As Integer = Convert.ToInt32(cls.CrearDS(sqlValidacion).Tables(0).Rows(0)(0))
            If existe > 0 Then
                reportarAdvertencia("Ya existe un registro con la misma fecha de cierre contable o se hizo el dia de hoy.")
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "OcultarModal", "ocultarModalFechas();", True)
                Exit Sub
            End If
            Dim pdfBytes = GenerarPDF(fechaCierre, fechaInicioPagadas, fechaFinPagadas, fechaInicioDP, fechaFinDP, empresa, nit)
            Dim excelBytes = GenerarExcel(fechaCierre, fechaInicioPagadas, fechaFinPagadas, fechaInicioDP, fechaFinDP)
            SubirPDFaAzure(pdfBytes, nit, fechaCierre)
            SubirExcelAAzure(excelBytes, nit, fechaCierre)
            Dim fechaSegura As String = fechaCierre.ToString("yyyyMMdd")
            Dim fileName As String = $"Comprobante{fechaSegura}.pdf"
            Dim urlArchivo As String = $"CierreContable/{nit}/Comprobantes/{fileName}"
            Dim fileNameExcel As String = $"Registros{fechaSegura}.xlsx"
            Dim urlArchivoExcel As String = $"CierreContable/{nit}/Registros/{fileNameExcel}"
            sql = "INSERT INTO " & database & "..CIERRES_CONTABLES " &
                  "(NIT, FECHA_CIERRE, MES, ANIO, NOMBRE_ARCHIVO, URL_ARCHIVO, FECHA_REGISTRO, USUARIO_REGISTRO, NOMBRE_EXCEL, URL_EXCEL) " &
                  "VALUES ('" & nit & "','" & fechaCierre.ToString("yyyy-MM-dd") & "'," & mes & "," & anio & ",'" &
                  fileName & "','" & urlArchivo & "',GETDATE(),'" & usuarioRegistro & "','" &
                  fileNameExcel & "','" & urlArchivoExcel & "')"
            cls.CrearDS(sql)

            Dim sqlCastigo As String = $"UPDATE {database}..CONTABILIDAD " &
                                       "SET ESTADO_PROCESO_INICIAL = 'CASTIGO PARTIDAD AÑOS ANTERIORES' " &
                                       "WHERE LTRIM(RTRIM(ESTADO_PROCESO_INICIAL)) = 'CXC PARCIAL ANTERIOR'"
            cls.CrearDS(sqlCastigo)

            Using zipStream As New MemoryStream()
                Using archive As New ZipArchive(zipStream, ZipArchiveMode.Create, True)
                    Dim pdfEntry = archive.CreateEntry($"CierreContable_{fechaSegura}.pdf")
                    Using entryStream = pdfEntry.Open()
                        entryStream.Write(pdfBytes, 0, pdfBytes.Length)
                    End Using
                    Dim excelEntry = archive.CreateEntry($"HistorialHUSI_{fechaSegura}.xlsx")
                    Using entryStream = excelEntry.Open()
                        entryStream.Write(excelBytes, 0, excelBytes.Length)
                    End Using
                End Using
                Dim zipBytes = zipStream.ToArray()
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "OcultarModal", "ocultarModalFechas();", True)
                EnviarArchivoAlNavegador(zipBytes, "application/zip", $"CierreContable_{fechaSegura}.zip")
            End Using
        Catch ex As Exception
            reportarError("Error: " & ex.Message)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "OcultarModal", "ocultarModalFechas();", True)
        End Try
    End Sub
    Protected Sub btnCancelarFechas_Click(sender As Object, e As EventArgs) Handles btnCancelarFechas.Click
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "OcultarModal", "ocultarModalFechas();", True)
    End Sub
    Private Function ToSafeDecimal(value As Object) As Decimal
        If value Is Nothing OrElse IsDBNull(value) Then
            Return 0D
        End If
        Dim str As String = value.ToString().Trim()
        str = str.Replace(".", "").Replace(",", ".")
        Dim result As Decimal
        If Decimal.TryParse(str, Globalization.NumberStyles.Any, Globalization.CultureInfo.InvariantCulture, result) Then
            Return result
        End If
        Return 0D
    End Function
    Private Function CrearTablaGerencial(ByVal numCols As Integer, ByVal headers As String()) As iText.Layout.Element.Table
        Dim tabla As New iText.Layout.Element.Table(iText.Layout.Properties.UnitValue.CreatePercentArray(numCols))
        tabla.UseAllAvailableWidth()
        Dim encabezadoColor As iText.Kernel.Colors.Color = New iText.Kernel.Colors.DeviceRgb(135, 206, 250)
        Dim fontHeader As iText.Kernel.Font.PdfFont = iText.Kernel.Font.PdfFontFactory.CreateFont(iText.IO.Font.Constants.StandardFonts.HELVETICA_BOLD)
        For Each h In headers
            Dim celdaEncabezado As New iText.Layout.Element.Cell()
            celdaEncabezado.Add(New iText.Layout.Element.Paragraph(h).SetFont(fontHeader).SetFontSize(8).SetFontColor(iText.Kernel.Colors.ColorConstants.BLACK))
            celdaEncabezado.SetBackgroundColor(encabezadoColor)
            celdaEncabezado.SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER)
            celdaEncabezado.SetPadding(6)
            tabla.AddHeaderCell(celdaEncabezado)
        Next
        Return tabla
    End Function
    Private Sub AgregarFila(ByRef tabla As iText.Layout.Element.Table, ByVal campos As String())
        Dim fontCell As iText.Kernel.Font.PdfFont = iText.Kernel.Font.PdfFontFactory.CreateFont(iText.IO.Font.Constants.StandardFonts.HELVETICA)
        For Each c In campos
            Dim celda As New iText.Layout.Element.Cell()
            celda.Add(New iText.Layout.Element.Paragraph(c).SetFont(fontCell).SetFontSize(8))
            celda.SetPadding(3)
            celda.SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER)
            tabla.AddCell(celda)
        Next
    End Sub
    Private Sub AgregarFilaTotales(ByRef tabla As iText.Layout.Element.Table, ByVal campos As String())
        Dim fontCellBold As iText.Kernel.Font.PdfFont = iText.Kernel.Font.PdfFontFactory.CreateFont(iText.IO.Font.Constants.StandardFonts.HELVETICA_BOLD)
        Dim colorTotales As iText.Kernel.Colors.Color = New iText.Kernel.Colors.DeviceRgb(220, 220, 220)
        For Each c In campos
            Dim celda As New iText.Layout.Element.Cell()
            celda.Add(New iText.Layout.Element.Paragraph(c).SetFont(fontCellBold).SetFontSize(8))
            celda.SetPadding(3)
            celda.SetBackgroundColor(colorTotales)
            celda.SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER)
            tabla.AddCell(celda)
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