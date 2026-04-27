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

Public Class CierrePgos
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
                txtFechaInicial.Text = ""
                txtFechaFinal.Text = ""
            End If
        Catch ex As Exception
            reportarError("Load - " & ex.Message)
        End Try
    End Sub
#End Region

#Region "Acciones objetos"

    Private Function GenerarPDF(fechaCierre As Date, fechaInicioPagadas As Date, fechaFinPagadas As Date, empresa As String, nit As String) As Byte()
        Using ms As New MemoryStream()
            Dim writer As New PdfWriter(ms)
            Dim pdf As New PdfDocument(writer)
            Dim document As New Document(pdf, PageSize.A4)
            document.SetMargins(30, 30, 30, 30)

            ' ====================== FUENTES ======================
            Dim fontBold As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_BOLD)
            Dim fontNormal As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA)

            ' ====================== COLORES ======================
            Dim colorAzul As New DeviceRgb(0, 70, 127)
            Dim colorAzulClaro As New DeviceRgb(135, 206, 250)
            Dim colorGris As New DeviceRgb(240, 240, 240)
            Dim colorBlanco As New DeviceRgb(255, 255, 255)

            ' ====================== DATOS EMPRESA ======================
            Dim sesionEmpresa As String = Session("empresa").ToString()
            sql = "SELECT * FROM " & database & "..EMPRESAS WHERE CODEMP = '" & sesionEmpresa & "'"
            Dim dsEmp = cls.CrearDS(sql)
            Dim rowEmp = dsEmp.Tables(0).Rows(0)
            Dim nombreEmpresa As String = rowEmp("EMPRESA").ToString()
            Dim nitEmpresa As String = rowEmp("NIT").ToString()


            ' ====================== LÓGICA NIT ======================
            Dim tipoEmpresa As Integer = Convert.ToInt32(Session("empresa"))
            Dim nitEmpresaValor As String = rowEmp("NIT").ToString()

            Dim mostrarColumnaНIT As Boolean = True

            Dim nitsPermitidos As String = "'800070965','800226175','830054090','830501720','860007335'," &
                   "'860013626','860079456','860501448','860502036','890300383'," &
                   "'900164089','900716160','900780571','901040215','901043534'," &
                   "'901196014','901489480','901521912','901528731'"

            Dim filtroNit As String = ""

            If tipoEmpresa = 2 Then
                filtroNit = " AND R.NIT IN (" & nitsPermitidos & ")"
            ElseIf tipoEmpresa = 1 Then
                filtroNit = ""
            Else
                mostrarColumnaНIT = False
                filtroNit = " AND R.NIT = '" & nitEmpresaValor & "'"
            End If
            ' ====================== FECHAS FORMATEADAS ======================
            Dim fIniDisplay As String = fechaInicioPagadas.ToString("dd/MM/yyyy")
            Dim fFinDisplay As String = fechaFinPagadas.ToString("dd/MM/yyyy")
            Dim fIniSQL As String = fechaInicioPagadas.ToString("yyyy-MM-dd")
            Dim fFinSQL As String = fechaFinPagadas.ToString("yyyy-MM-dd")

            ' ====================== ENCABEZADO ======================
            Dim tblEncabezado As New iText.Layout.Element.Table(UnitValue.CreatePercentArray(New Single() {70, 30}))
            tblEncabezado.UseAllAvailableWidth()
            tblEncabezado.SetMarginBottom(15)

            Dim celdaEmpresa As New Cell()
            celdaEmpresa.SetBorder(iText.Layout.Borders.Border.NO_BORDER)
            celdaEmpresa.Add(New Paragraph(nombreEmpresa).SetFont(fontBold).SetFontSize(14).SetFontColor(colorAzul))
            celdaEmpresa.Add(New Paragraph("NIT: " & nitEmpresa).SetFont(fontNormal).SetFontSize(9).SetFontColor(ColorConstants.DARK_GRAY))

            tblEncabezado.AddCell(celdaEmpresa)

            Dim celdaInfo As New Cell()
            celdaInfo.SetBorder(iText.Layout.Borders.Border.NO_BORDER)
            celdaInfo.SetTextAlignment(TextAlignment.RIGHT)
            celdaInfo.Add(New Paragraph("CIERRE PAGOS").SetFont(fontBold).SetFontSize(12).SetFontColor(colorAzul))
            celdaInfo.Add(New Paragraph("Fecha generación:").SetFont(fontBold).SetFontSize(8))
            celdaInfo.Add(New Paragraph(DateTime.Now.ToString("dd/MM/yyyy HH:mm")).SetFont(fontNormal).SetFontSize(8))
            celdaInfo.Add(New Paragraph("Período:").SetFont(fontBold).SetFontSize(8).SetMarginTop(4))
            celdaInfo.Add(New Paragraph(fIniDisplay & " - " & fFinDisplay).SetFont(fontNormal).SetFontSize(8))
            tblEncabezado.AddCell(celdaInfo)
            document.Add(tblEncabezado)

            Dim linea As New iText.Layout.Element.Table(UnitValue.CreatePercentArray(New Single() {100}))
            linea.UseAllAvailableWidth()
            Dim celdaLinea As New Cell()
            celdaLinea.SetHeight(3)
            celdaLinea.SetBackgroundColor(colorAzul)
            celdaLinea.SetBorder(iText.Layout.Borders.Border.NO_BORDER)
            linea.AddCell(celdaLinea)
            document.Add(linea)
            document.Add(New Paragraph(" "))

            ' ====================== DATOS PAGADAS ======================
            Dim sqlPagadas As String
            If mostrarColumnaНIT Then
                sqlPagadas = "SELECT H.OBSERV AS ENTIDAD, R.NIT, COUNT(*) AS CANTIDAD, SUM(ISNULL(H.VALAPR,0)) AS TOTAL " &
                 "FROM " & database & "..HISPAGOS H " &
                 "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                 "WHERE R.ESTADO_INCAPACIDAD IN ('11','7') " &
                 "AND H.FECPAG BETWEEN '" & fIniSQL & "' AND '" & fFinSQL & "'" &
                 filtroNit &
                 " GROUP BY H.OBSERV, R.NIT ORDER BY H.OBSERV"
            Else
                sqlPagadas = "SELECT H.OBSERV AS ENTIDAD, COUNT(*) AS CANTIDAD, SUM(ISNULL(H.VALAPR,0)) AS TOTAL " &
                 "FROM " & database & "..HISPAGOS H " &
                 "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                 "WHERE R.ESTADO_INCAPACIDAD IN ('11','7') " &
                 "AND H.FECPAG BETWEEN '" & fIniSQL & "' AND '" & fFinSQL & "'" &
                 filtroNit &
                 " GROUP BY H.OBSERV ORDER BY H.OBSERV"
            End If
            Dim dtPagadas As DataTable = cls.CrearDS(sqlPagadas).Tables(0)


            document.Add(New Paragraph("PAGOS VALIDADOS") _
            .SetFont(fontBold).SetFontSize(11) _
            .SetFontColor(colorBlanco) _
            .SetBackgroundColor(colorAzul) _
            .SetPadding(6) _
            .SetTextAlignment(TextAlignment.CENTER))

            ' Columnas según tipo NIT
            Dim anchosPagadas() As Single
            If mostrarColumnaНIT Then
                anchosPagadas = New Single() {35, 25, 15, 25}
            Else
                anchosPagadas = New Single() {45, 20, 35}
            End If

            Dim tblPagadas As New iText.Layout.Element.Table(UnitValue.CreatePercentArray(anchosPagadas))
            tblPagadas.UseAllAvailableWidth()
            tblPagadas.SetMarginBottom(20)

            Dim headersPagadas() As String
            If mostrarColumnaНIT Then
                headersPagadas = New String() {"ENTIDAD", "NIT", "CANTIDAD", "VALOR TOTAL"}
            Else
                headersPagadas = New String() {"ENTIDAD", "CANTIDAD", "VALOR TOTAL"}
            End If

            For Each header As String In headersPagadas
                Dim ch As New Cell()
                ch.Add(New Paragraph(header).SetFont(fontBold).SetFontSize(8).SetFontColor(ColorConstants.BLACK))
                ch.SetBackgroundColor(colorAzulClaro)
                ch.SetTextAlignment(TextAlignment.CENTER)
                ch.SetPadding(5)
                tblPagadas.AddHeaderCell(ch)
            Next

            Dim totalPagadas As Decimal = 0
            Dim cantidadPagadas As Integer = 0
            Dim numColsPagadas As Integer = headersPagadas.Length

            If dtPagadas.Rows.Count > 0 Then
                For Each row As DataRow In dtPagadas.Rows
                    Dim entidad As String = If(IsDBNull(row("ENTIDAD")), "", row("ENTIDAD").ToString())
                    Dim cantidad As Integer = Convert.ToInt32(row("CANTIDAD"))
                    Dim total As Decimal = Convert.ToDecimal(row("TOTAL"))
                    totalPagadas += total
                    cantidadPagadas += cantidad

                    AgregarCeldaTabla(tblPagadas, entidad, fontNormal, TextAlignment.LEFT)
                    If mostrarColumnaНIT Then
                        Dim nitRow As String = If(IsDBNull(row("NIT")), "", row("NIT").ToString())
                        AgregarCeldaTabla(tblPagadas, nitRow, fontNormal, TextAlignment.CENTER)
                    End If
                    AgregarCeldaTabla(tblPagadas, cantidad.ToString(), fontNormal, TextAlignment.CENTER)
                    AgregarCeldaTabla(tblPagadas, total.ToString("N0"), fontNormal, TextAlignment.RIGHT)
                Next

                ' Fila totales
                Dim cTot1 As New Cell()
                cTot1.Add(New Paragraph("TOTAL").SetFont(fontBold).SetFontSize(8))
                cTot1.SetBackgroundColor(colorGris)
                cTot1.SetTextAlignment(TextAlignment.RIGHT)
                cTot1.SetPadding(4)
                tblPagadas.AddCell(cTot1)

                If mostrarColumnaНIT Then
                    Dim cTot2 As New Cell()
                    cTot2.Add(New Paragraph("").SetFont(fontBold).SetFontSize(8))
                    cTot2.SetBackgroundColor(colorGris)
                    tblPagadas.AddCell(cTot2)
                End If

                Dim cTot3 As New Cell()
                cTot3.Add(New Paragraph(cantidadPagadas.ToString()).SetFont(fontBold).SetFontSize(8))
                cTot3.SetBackgroundColor(colorGris)
                cTot3.SetTextAlignment(TextAlignment.CENTER)
                cTot3.SetPadding(4)
                tblPagadas.AddCell(cTot3)

                Dim cTot4 As New Cell()
                cTot4.Add(New Paragraph(totalPagadas.ToString("N0")).SetFont(fontBold).SetFontSize(8))
                cTot4.SetBackgroundColor(colorGris)
                cTot4.SetTextAlignment(TextAlignment.RIGHT)
                cTot4.SetPadding(4)
                tblPagadas.AddCell(cTot4)
            Else
                Dim cSinDatos As New Cell(1, numColsPagadas)
                cSinDatos.Add(New Paragraph("Sin registros en el período").SetFont(fontNormal).SetFontSize(8))
                cSinDatos.SetTextAlignment(TextAlignment.CENTER)
                cSinDatos.SetPadding(5)
                tblPagadas.AddCell(cSinDatos)
            End If
            document.Add(tblPagadas)

            ' ====================== DATOS PENDIENTES ======================
            Dim sqlPendientes As String
            If mostrarColumnaНIT Then
                sqlPendientes = "SELECT H.OBSERV AS ENTIDAD, R.NIT, COUNT(*) AS CANTIDAD, SUM(ISNULL(H.VALAPR,0)) AS TOTAL " &
                    "FROM " & database & "..HISPAGOS H " &
                    "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                    "WHERE R.ESTADO_INCAPACIDAD IN ('14') " &
                    "AND H.FECPAG BETWEEN '" & fIniSQL & "' AND '" & fFinSQL & "'" &
                    filtroNit &
                    " GROUP BY H.OBSERV, R.NIT ORDER BY H.OBSERV"
            Else
                sqlPendientes = "SELECT H.OBSERV AS ENTIDAD, COUNT(*) AS CANTIDAD, SUM(ISNULL(H.VALAPR,0)) AS TOTAL " &
                    "FROM " & database & "..HISPAGOS H " &
                    "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                    "WHERE R.ESTADO_INCAPACIDAD IN ('14') " &
                    "AND H.FECPAG BETWEEN '" & fIniSQL & "' AND '" & fFinSQL & "'" &
                    filtroNit &
                    " GROUP BY H.OBSERV ORDER BY H.OBSERV"
            End If
            Dim dtPendientes As DataTable = cls.CrearDS(sqlPendientes).Tables(0)

            document.Add(New Paragraph("PAGOS PENDIENTES") _
            .SetFont(fontBold).SetFontSize(11) _
            .SetFontColor(colorBlanco) _
            .SetBackgroundColor(colorAzul) _
            .SetPadding(6) _
            .SetTextAlignment(TextAlignment.CENTER))

            Dim anchosPendientes() As Single
            If mostrarColumnaНIT Then
                anchosPendientes = New Single() {35, 25, 15, 25}
            Else
                anchosPendientes = New Single() {45, 20, 35}
            End If

            Dim tblPendientes As New iText.Layout.Element.Table(UnitValue.CreatePercentArray(anchosPendientes))
            tblPendientes.UseAllAvailableWidth()
            tblPendientes.SetMarginBottom(20)

            Dim headersPendientes() As String
            If mostrarColumnaНIT Then
                headersPendientes = New String() {"ENTIDAD", "NIT", "CANTIDAD", "VALOR TOTAL"}
            Else
                headersPendientes = New String() {"ENTIDAD", "CANTIDAD", "VALOR TOTAL"}
            End If

            For Each header As String In headersPendientes
                Dim ch As New Cell()
                ch.Add(New Paragraph(header).SetFont(fontBold).SetFontSize(8).SetFontColor(ColorConstants.BLACK))
                ch.SetBackgroundColor(colorAzulClaro)
                ch.SetTextAlignment(TextAlignment.CENTER)
                ch.SetPadding(5)
                tblPendientes.AddHeaderCell(ch)
            Next

            Dim totalPendientes As Decimal = 0
            Dim cantidadPendientes As Integer = 0
            Dim numColsPendientes As Integer = headersPendientes.Length

            If dtPendientes.Rows.Count > 0 Then
                For Each row As DataRow In dtPendientes.Rows
                    Dim entidad As String = If(IsDBNull(row("ENTIDAD")), "", row("ENTIDAD").ToString())
                    Dim cantidad As Integer = Convert.ToInt32(row("CANTIDAD"))
                    Dim total As Decimal = Convert.ToDecimal(row("TOTAL"))
                    totalPendientes += total
                    cantidadPendientes += cantidad

                    AgregarCeldaTabla(tblPendientes, entidad, fontNormal, TextAlignment.LEFT)
                    If mostrarColumnaНIT Then
                        Dim nitRow As String = If(IsDBNull(row("NIT")), "", row("NIT").ToString())
                        AgregarCeldaTabla(tblPendientes, nitRow, fontNormal, TextAlignment.CENTER)
                    End If
                    AgregarCeldaTabla(tblPendientes, cantidad.ToString(), fontNormal, TextAlignment.CENTER)
                    AgregarCeldaTabla(tblPendientes, total.ToString("N0"), fontNormal, TextAlignment.RIGHT)
                Next
                Dim cTot1 As New Cell()
                cTot1.Add(New Paragraph("TOTAL").SetFont(fontBold).SetFontSize(8))
                cTot1.SetBackgroundColor(colorGris)
                cTot1.SetTextAlignment(TextAlignment.RIGHT)
                cTot1.SetPadding(4)
                tblPendientes.AddCell(cTot1)

                If mostrarColumnaНIT Then
                    Dim cTot2 As New Cell()
                    cTot2.Add(New Paragraph("").SetFont(fontBold).SetFontSize(8))
                    cTot2.SetBackgroundColor(colorGris)
                    tblPendientes.AddCell(cTot2)
                End If

                Dim cTot3 As New Cell()
                cTot3.Add(New Paragraph(cantidadPendientes.ToString()).SetFont(fontBold).SetFontSize(8))
                cTot3.SetBackgroundColor(colorGris)
                cTot3.SetTextAlignment(TextAlignment.CENTER)
                cTot3.SetPadding(4)
                tblPendientes.AddCell(cTot3)

                Dim cTot4 As New Cell()
                cTot4.Add(New Paragraph(totalPendientes.ToString("N0")).SetFont(fontBold).SetFontSize(8))
                cTot4.SetBackgroundColor(colorGris)
                cTot4.SetTextAlignment(TextAlignment.RIGHT)
                cTot4.SetPadding(4)
                tblPendientes.AddCell(cTot4)
            Else
                Dim cSinDatos As New Cell(1, numColsPendientes)
                cSinDatos.Add(New Paragraph("Sin registros en el período").SetFont(fontNormal).SetFontSize(8))
                cSinDatos.SetTextAlignment(TextAlignment.CENTER)
                cSinDatos.SetPadding(5)
                tblPendientes.AddCell(cSinDatos)
            End If
            document.Add(tblPendientes)

            ' ====================== PIE DE PÁGINA ======================
            document.Add(New Paragraph(" "))
            Dim lineaPie As New iText.Layout.Element.Table(UnitValue.CreatePercentArray(New Single() {100}))
            lineaPie.UseAllAvailableWidth()
            Dim celdaPie As New Cell()
            celdaPie.SetHeight(2)
            celdaPie.SetBackgroundColor(colorAzul)
            celdaPie.SetBorder(iText.Layout.Borders.Border.NO_BORDER)
            lineaPie.AddCell(celdaPie)
            document.Add(lineaPie)

            Dim fechaHoraDoc As String = DateTime.Now.ToString("dd/MM/yyyy HH:mm")
            Dim usuarioDoc As String = Session("usuario").ToString()
            document.Add(New Paragraph("Documento generado el " & fechaHoraDoc & " - Usuario: " & usuarioDoc) _
            .SetFont(fontNormal).SetFontSize(7) _
            .SetFontColor(ColorConstants.GRAY) _
            .SetTextAlignment(TextAlignment.RIGHT))

            document.Close()
            Return ms.ToArray()
        End Using
    End Function

    Private Sub AgregarCeldaTabla(tabla As iText.Layout.Element.Table, texto As String, font As PdfFont, alineacion As TextAlignment)
        Dim celda As New Cell()
        celda.Add(New Paragraph(texto).SetFont(font).SetFontSize(8))
        celda.SetPadding(4)
        celda.SetTextAlignment(alineacion)
        tabla.AddCell(celda)
    End Sub

    Private Function GenerarExcel(fechaCierre As Date, fechaInicioPagadas As Date, fechaFinPagadas As Date) As Byte()
        Using wb As New XLWorkbook()

            ' ====================== DATOS EMPRESA ======================
            sql = $"SELECT * FROM {database}..EMPRESAS WHERE CODEMP = '{Session("empresa")}'"
            Dim dsEmp = cls.CrearDS(sql)
            Dim rowEmp = dsEmp.Tables(0).Rows(0)
            Dim nitEmpresa As String = rowEmp("NIT").ToString()
            Dim tipoEmpresa As Integer = Convert.ToInt32(Session("empresa"))

            ' ====================== NITS PERMITIDOS ======================
            Dim nitsPermitidos As String = "'800070965','800226175','830054090','830501720','860007335'," &
                           "'860013626','860079456','860501448','860502036','890300383'," &
                           "'900164089','900716160','900780571','901040215','901043534'," &
                           "'901196014','901489480','901521912','901528731'"

            ' ====================== CONSTRUIR FILTRO NIT ======================
            Dim filtroNit As String = ""

            Select Case tipoEmpresa
                Case 1
                    filtroNit = ""
                Case 2
                    filtroNit = $" AND R.NIT IN ({nitsPermitidos})"
                Case Else

                    filtroNit = $" AND R.NIT = '{nitEmpresa}'"
            End Select

            ' ====================== HOJA 1: PAGADAS ======================
            Dim sqlPagadas As String = $"SELECT R.NO_RADICACION, R.NUMERO_IDENTIFICACION, R.NIT, E.APELLIDOS_NOMBRES,
                                            R.FECHA_INICIO_INCAPACIDAD, R.FECHA_FIN_INCAPACIDAD, R.DIAS_INCAPACIDAD,
                                            H.NUMDIAREC AS DIAS_PAGADOS, H.VALAPR AS VALOR_PAGADO,
                                            H.OBSERV AS ENTIDAD, H.NUMCOMPAG AS COMPROBANTE, H.FECPAG AS FECHA_PAGO
                                     FROM {database}..HISPAGOS H
                                     LEFT JOIN {database}..RADICACIONES R ON H.NUMRAD = R.NUMRAD
                                     LEFT JOIN {database}..EMPLEADO E ON R.NUMERO_IDENTIFICACION=E.NUMERO_IDENTIFICACION
                                     WHERE R.ESTADO_INCAPACIDAD IN ('11','7')
                                       AND H.FECPAG BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' AND '{fechaFinPagadas:yyyy-MM-dd}'
                                       {filtroNit}"

            Dim dtPagadas As DataTable = cls.CrearDS(sqlPagadas).Tables(0)
            If dtPagadas.Rows.Count > 0 Then
                Dim wsPagadas = wb.Worksheets.Add("PAGADAS")
                AgregarDatosAHoja(wsPagadas, dtPagadas)
            End If

            ' ====================== HOJA 2: PAGOS PENDIENTES ======================
            Dim sqlPendientes As String = $"SELECT R.NO_RADICACION, R.NUMERO_IDENTIFICACION, R.NIT, E.APELLIDOS_NOMBRES,
                                               R.FECHA_INICIO_INCAPACIDAD, R.FECHA_FIN_INCAPACIDAD, R.DIAS_INCAPACIDAD,
                                               H.NUMDIAREC AS DIAS_PAGADOS, H.VALAPR AS VALOR_PAGADO,
                                               H.OBSERV AS ENTIDAD, H.NUMCOMPAG AS COMPROBANTE, H.FECPAG AS FECHA_PAGO
                                        FROM {database}..HISPAGOS H
                                        LEFT JOIN {database}..RADICACIONES R ON H.NUMRAD = R.NUMRAD
                                        LEFT JOIN {database}..EMPLEADO E ON R.NUMERO_IDENTIFICACION=E.NUMERO_IDENTIFICACION
                                        WHERE R.ESTADO_INCAPACIDAD IN ('14')
                                          AND H.FECPAG BETWEEN '{fechaInicioPagadas:yyyy-MM-dd}' AND '{fechaFinPagadas:yyyy-MM-dd}'
                                          {filtroNit}"

            Dim dtPendientes As DataTable = cls.CrearDS(sqlPendientes).Tables(0)
            If dtPendientes.Rows.Count > 0 Then
                Dim wsPendientes = wb.Worksheets.Add("PAGOS PENDIENTES")
                AgregarDatosAHoja(wsPendientes, dtPendientes)
            End If

            If wb.Worksheets.Count = 0 Then
                Dim wsVacio = wb.Worksheets.Add("SIN DATOS")
                wsVacio.Cell(1, 1).Value = "No se encontraron registros para el período seleccionado"
                wsVacio.Cell(1, 1).Style.Font.Bold = True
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
        Dim relativePath As String = $"CierrePagos/{nit}/Comprobantes"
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
        Dim relativePath As String = $"CierrePagos/{nit}/Registros"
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
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()

            If String.IsNullOrWhiteSpace(txtFechaInicial.Text) OrElse String.IsNullOrWhiteSpace(txtFechaFinal.Text) Then
                reportarAdvertencia("Por favor, ingrese la fecha de inicio y la fecha fin.")
                Exit Sub
            End If

            Dim fechaInicioPagadas As Date = Date.Parse(txtFechaInicial.Text)
            Dim fechaFinPagadas As Date = Date.Parse(txtFechaFinal.Text)

            If fechaFinPagadas < fechaInicioPagadas Then
                reportarAdvertencia("La fecha fin no puede ser menor a la fecha de inicio.")
                Exit Sub
            End If

            Dim fechaCierre As Date = fechaFinPagadas
            Dim mes As Integer = fechaCierre.Month
            Dim anio As Integer = fechaCierre.Year
            Dim usuarioRegistro As String = Session("usuario")

            sql = $"SELECT * FROM {database}..EMPRESAS WHERE CODEMP = '{Session("empresa")}'"
            Dim dsEmp = cls.CrearDS(sql)
            Dim empresa As String = dsEmp.Tables(0).Rows(0)("EMPRESA").ToString()
            Dim nit As String = dsEmp.Tables(0).Rows(0)("NIT").ToString()

            Dim sqlValidacion As String = $"SELECT COUNT(*) FROM {database}..CIERRES_PAGOS 
                                            WHERE NIT = '{nit}' AND FECHA_CIERRE = '{fechaCierre:yyyy-MM-dd}'"
            Dim existe As Integer = Convert.ToInt32(cls.CrearDS(sqlValidacion).Tables(0).Rows(0)(0))
            If existe > 0 Then
                reportarAdvertencia("Ya existe un registro con la misma fecha de cierre contable.")
                Exit Sub
            End If

            Dim pdfBytes As Byte() = GenerarPDF(fechaCierre, fechaInicioPagadas, fechaFinPagadas, empresa, nit)
            Dim excelBytes As Byte() = GenerarExcel(fechaCierre, fechaInicioPagadas, fechaFinPagadas)

            SubirPDFaAzure(pdfBytes, nit, fechaCierre)
            SubirExcelAAzure(excelBytes, nit, fechaCierre)

            Dim fechaSegura As String = fechaCierre.ToString("yyyyMMdd")
            Dim fileName As String = $"Comprobante{fechaSegura}.pdf"
            Dim urlArchivo As String = $"CierrePagos/{nit}/Comprobantes/{fileName}"
            Dim fileNameExcel As String = $"Registros{fechaSegura}.xlsx"
            Dim urlArchivoExcel As String = $"CierrePagos/{nit}/Registros/{fileNameExcel}"

            sql = "INSERT INTO " & database & "..CIERRES_PAGOS " &
                  "(NIT, FECHA_CIERRE, MES, ANIO, NOMBRE_ARCHIVO, URL_ARCHIVO, FECHA_REGISTRO, USUARIO_REGISTRO, NOMBRE_EXCEL, URL_EXCEL) " &
                  "VALUES ('" & nit & "','" & fechaCierre.ToString("yyyy-MM-dd") & "'," & mes & "," & anio & ",'" &
                  fileName & "','" & urlArchivo & "',GETDATE(),'" & usuarioRegistro & "','" &
                  fileNameExcel & "','" & urlArchivoExcel & "')"
            cls.CrearDS(sql)

            Using zipStream As New MemoryStream()
                Using archive As New ZipArchive(zipStream, ZipArchiveMode.Create, True)
                    Dim pdfEntry = archive.CreateEntry($"CierrePagos_{fechaSegura}.pdf")
                    Using entryStream = pdfEntry.Open()
                        entryStream.Write(pdfBytes, 0, pdfBytes.Length)
                    End Using
                    Dim excelEntry = archive.CreateEntry($"RegistrosPagos_{fechaSegura}.xlsx")
                    Using entryStream = excelEntry.Open()
                        entryStream.Write(excelBytes, 0, excelBytes.Length)
                    End Using
                End Using
                EnviarArchivoAlNavegador(zipStream.ToArray(), "application/zip", $"CierrePagos_{fechaSegura}.zip")
            End Using

        Catch ex As Exception
            reportarError("Error: " & ex.Message)
        End Try
    End Sub

    Private Function ToSafeDecimal(value As Object) As Decimal
        If value Is Nothing OrElse IsDBNull(value) Then Return 0D
        Dim str As String = value.ToString().Trim().Replace(".", "").Replace(",", ".")
        Dim result As Decimal
        If Decimal.TryParse(str, NumberStyles.Any, CultureInfo.InvariantCulture, result) Then Return result
        Return 0D
    End Function

    Private Function CrearTablaGerencial(ByVal numCols As Integer, ByVal headers As String()) As iText.Layout.Element.Table
        Dim tabla As New iText.Layout.Element.Table(UnitValue.CreatePercentArray(numCols))
        tabla.UseAllAvailableWidth()
        Dim encabezadoColor As iText.Kernel.Colors.Color = New DeviceRgb(135, 206, 250)
        Dim fontHeader As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_BOLD)
        For Each h In headers
            Dim celda As New Cell()
            celda.Add(New Paragraph(h).SetFont(fontHeader).SetFontSize(8).SetFontColor(ColorConstants.BLACK))
            celda.SetBackgroundColor(encabezadoColor)
            celda.SetTextAlignment(TextAlignment.CENTER)
            celda.SetPadding(6)
            tabla.AddHeaderCell(celda)
        Next
        Return tabla
    End Function

    Private Sub AgregarFila(ByRef tabla As iText.Layout.Element.Table, ByVal campos As String())
        Dim fontCell As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA)
        For Each c In campos
            Dim celda As New Cell()
            celda.Add(New Paragraph(c).SetFont(fontCell).SetFontSize(8))
            celda.SetPadding(3)
            celda.SetTextAlignment(TextAlignment.CENTER)
            tabla.AddCell(celda)
        Next
    End Sub

    Private Sub AgregarFilaTotales(ByRef tabla As iText.Layout.Element.Table, ByVal campos As String())
        Dim fontBold As PdfFont = PdfFontFactory.CreateFont(StandardFonts.HELVETICA_BOLD)
        Dim colorTotales As iText.Kernel.Colors.Color = New DeviceRgb(220, 220, 220)
        For Each c In campos
            Dim celda As New Cell()
            celda.Add(New Paragraph(c).SetFont(fontBold).SetFontSize(8))
            celda.SetPadding(3)
            celda.SetBackgroundColor(colorTotales)
            celda.SetTextAlignment(TextAlignment.CENTER)
            tabla.AddCell(celda)
        Next
    End Sub

#End Region

#Region "Control Error - Advertencia"
    Private Sub reportarError(ByVal pi_sError As String)
        Me.lblError.Text = pi_sError
        Me.lblError.Visible = True
        Me.imgError.Visible = True
    End Sub
    Private Sub inicializarError()
        Me.lblError.Visible = False
        Me.imgError.Visible = False
    End Sub
    Private Sub reportarAdvertencia(ByVal pi_sMensaje As String)
        Me.lblAdvertencia.Text = pi_sMensaje
        Me.lblAdvertencia.Visible = True
        Me.imgAdvertencia.Visible = True
    End Sub
    Private Sub inicializarAdvertencia()
        Me.lblAdvertencia.Visible = False
        Me.imgAdvertencia.Visible = False
    End Sub
    Private Sub reportarExito(ByVal pi_sMensaje As String)
        Me.lblExito.Text = pi_sMensaje
        Me.lblExito.Visible = True
        Me.imgExito.Visible = True
    End Sub
    Private Sub inicializarExito()
        Me.lblExito.Visible = False
        Me.imgExito.Visible = False
    End Sub
#End Region

End Class