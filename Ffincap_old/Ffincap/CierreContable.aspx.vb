Imports System.Data
Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Linq
Imports System.Numerics
Imports System.Web.UI
Imports Azure
Imports Azure.Core
Imports Azure.Storage
Imports Azure.Storage.Blobs
Imports Azure.Storage.Blobs.Specialized
Imports Azure.Storage.Common
Imports Azure.Storage.Files.Shares
Imports ClosedXML.Excel
Imports DocumentFormat.OpenXml.Spreadsheet
Imports iText.IO.Font.Constants
Imports iText.IO.Image
Imports iText.Kernel.Colors
Imports iText.Kernel.Font
Imports iText.Kernel.Geom
Imports iText.Kernel.Pdf
Imports iText.Kernel.Pdf.Canvas.Wmf
Imports iText.Layout
Imports iText.Layout.Borders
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
        Catch ex As Exception
            reportarError("Load2 - " & ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Private Function GenerarPDF(dt As DataTable, empresa As String, nit As String, fecha As Date) As Byte()
        Dim totalRegistros As Integer = dt.Rows.Count

        Dim obsCxc As String() = {"CXC Informe 1", "CXC Informe 2", "CXC Informe 3", "CXC Informe 4", "CXC Informe 5", "CXC Informe 6"}
        Dim obsPagadas As String() = {"Pagadas Informe 7"}
        Dim FechaAcumValida = Function(o As Object) As Boolean
                                  If IsDBNull(o) Then Return True
                                  Dim tmp As DateTime
                                  If DateTime.TryParse(o.ToString(), tmp) Then
                                      Return Not tmp = New DateTime(2024, 6, 30)
                                  End If

                                  Return True
                              End Function

        Dim TotalValorIncapacidad As Decimal = dt.AsEnumerable().
        Where(Function(r)
                  Dim obs = If(IsDBNull(r("OBSERVACIONES")), "", r("OBSERVACIONES").ToString())
                  Return obsCxc.Contains(obs) AndAlso FechaAcumValida(r("FECHA_ACUMULA"))
              End Function).
        Sum(Function(r) ToSafeDecimal(r("VALOR_HUSI")) + ToSafeDecimal(r("VALOR_AJUSTE")))

        Dim totalAprobado As Decimal = dt.AsEnumerable().
        Where(Function(r)
                  Dim obs = If(IsDBNull(r("OBSERVACIONES")), "", r("OBSERVACIONES").ToString())
                  Return obsPagadas.Contains(obs)
              End Function).
        Sum(Function(r) ToSafeDecimal(r("valor_aprobado")))

        Dim diferencia As Decimal = dt.AsEnumerable().
        Where(Function(r)
                  Dim obs = If(IsDBNull(r("OBSERVACIONES")), "", r("OBSERVACIONES").ToString())
                  Return obsPagadas.Contains(obs)
              End Function).
        Sum(Function(r) ToSafeDecimal(r("DIF_VALOR_EPS_HUSI")))

        Dim mayoresValores As Decimal = dt.AsEnumerable().
        Where(Function(r)
                  Dim obs = If(IsDBNull(r("OBSERVACIONES")), "", r("OBSERVACIONES").ToString())
                  Return obsPagadas.Contains(obs)
              End Function).
        Sum(Function(r)
                Dim v = ToSafeDecimal(r("DIF_VALOR_EPS_HUSI"))
                If v > 0 Then Return v Else Return 0
            End Function)


        Dim menoresValores As Decimal = dt.AsEnumerable().
        Where(Function(r)
                  Dim obs = If(IsDBNull(r("OBSERVACIONES")), "", r("OBSERVACIONES").ToString())
                  Return obsPagadas.Contains(obs)
              End Function).
        Sum(Function(r)
                Dim v = ToSafeDecimal(r("DIF_VALOR_EPS_HUSI"))
                If v < 0 Then Return v Else Return 0
            End Function)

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

            document.Add(New Paragraph("COMPROBANTE CIERRE CONTABLE HOSPITAL SAN IGNACION").
                 SetFont(titleFont).SetFontSize(12).SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER))
            document.Add(New Paragraph(" "))

            Dim info As New iText.Layout.Element.Table(UnitValue.CreatePercentArray({1, 2}))
            info.UseAllAvailableWidth()
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph("Empresa:").SetFont(titleFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph(empresa).SetFont(normalFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph("NIT:").SetFont(titleFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph(nit).SetFont(normalFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph("Fecha de generación:").SetFont(titleFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph(DateTime.Now.ToString("dd/MM/yyyy HH:mm")).SetFont(normalFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph("Fecha de cierre contable:").SetFont(titleFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph(fecha.ToString("dd/MM/yyyy")).SetFont(normalFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph("Total registros procesados:").SetFont(titleFont).SetFontSize(9)))
            info.AddCell(New iText.Layout.Element.Cell().Add(New Paragraph(totalRegistros.ToString("N0")).SetFont(normalFont).SetFontSize(9)))
            document.Add(info)
            document.Add(New Paragraph(" "))


            Dim tablaResumen = CrearTablaGerencial(2, {"Concepto", "Valor"})
            AgregarFila(tablaResumen, {"CXC", TotalValorIncapacidad.ToString("C0", CultureInfo.CreateSpecificCulture("es-CO"))})
            AgregarFila(tablaResumen, {"Total pagado", totalAprobado.ToString("C0", CultureInfo.CreateSpecificCulture("es-CO"))})
            AgregarFila(tablaResumen, {"Mayores Valores", mayoresValores.ToString("C0", CultureInfo.CreateSpecificCulture("es-CO"))})
            AgregarFila(tablaResumen, {"Menores Valores", menoresValores.ToString("C0", CultureInfo.CreateSpecificCulture("es-CO"))})
            AgregarFila(tablaResumen, {"Diferencia eps vs husi", diferencia.ToString("C0", CultureInfo.CreateSpecificCulture("es-CO"))})
            document.Add(tablaResumen)

            document.Add(New Paragraph(" "))

            Dim resumenPorEPS = From row In dt.AsEnumerable()
                                Let EPS = If(IsDBNull(row("EPS")), "", row("EPS").ToString())
                                Let Obs = If(IsDBNull(row("OBSERVACIONES")), "", row("OBSERVACIONES").ToString())
                                Group row By EPS Into Grupo = Group
                                Let ValorCXC = Grupo.
                    Where(Function(r) obsCxc.Contains(If(IsDBNull(r("OBSERVACIONES")), "", r("OBSERVACIONES").ToString())) AndAlso FechaAcumValida(r("FECHA_ACUMULA"))).
                    Sum(Function(r) ToSafeDecimal(r("VALOR_HUSI")) + ToSafeDecimal(r("VALOR_AJUSTE")))
                                Where ValorCXC <> 0
                                Select EPS, ValorCXC

            document.Add(New Paragraph("Totales por EPS").SetFont(titleFont).SetFontSize(8).SetFontColor(azulOscuro))
            document.Add(New Paragraph(" "))

            Dim tablaPorEPS = CrearTablaGerencial(2, {"EPS", "CXC"})
            For Each item In resumenPorEPS.OrderBy(Function(x) x.EPS)
                AgregarFila(tablaPorEPS, {
        item.EPS,
        item.ValorCXC.ToString("C0", CultureInfo.CreateSpecificCulture("es-CO"))
    })
            Next
            document.Add(tablaPorEPS)

            Dim resumenPorObservacion = From row In dt.AsEnumerable()
                                        Let Observ = If(IsDBNull(row("OBSERVACIONES")), "", row("OBSERVACIONES").ToString())
                                        Where obsCxc.Contains(Observ)
                                        Group row By Observ Into Grupo = Group
                                        Let ValorInc = Grupo.
                            Where(Function(r) FechaAcumValida(r("FECHA_ACUMULA"))).
                            Sum(Function(r) ToSafeDecimal(r("VALOR_HUSI")) + ToSafeDecimal(r("VALOR_AJUSTE")))
                                        Select Observ, ValorInc

            document.Add(New Paragraph("Totales por Observación").SetFont(titleFont).SetFontSize(8).SetFontColor(azulOscuro))
            document.Add(New Paragraph(" "))

            Dim tablaPorObserv = CrearTablaGerencial(2, {"Observación", "Valor incapacidad"})
            For Each item In resumenPorObservacion.OrderBy(Function(x) x.Observ)
                AgregarFila(tablaPorObserv, {
        item.Observ,
        item.ValorInc.ToString("C0", CultureInfo.CreateSpecificCulture("es-CO"))
    })
            Next
            document.Add(tablaPorObserv)


            document.Add(New Paragraph(" "))
            document.Add(New Paragraph(" "))
            document.Add(New Paragraph("Reporte generado automáticamente por el sistema FFincap.").
                 SetFont(normalFont).SetFontSize(8).SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER))

            document.Close()
            Return ms.ToArray()
        End Using
    End Function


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
    Private Function GenerarExcel(dt As DataTable) As Byte()
        Using wb As New XLWorkbook()
            Dim ws = wb.Worksheets.Add("Historial HUSI")
            For col As Integer = 0 To dt.Columns.Count - 1
                ws.Cell(1, col + 1).Value = dt.Columns(col).ColumnName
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
                        ws.Cell(row + 2, col + 1).Value = valor.ToString()
                    End If
                Next
            Next
            ws.Columns().AdjustToContents()
            Using ms As New MemoryStream()
                wb.SaveAs(ms)
                Return ms.ToArray()
            End Using
        End Using
    End Function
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
            Dim fecha As Date = Date.Parse(txtFechaInicial.Text)
            Dim mes As Integer = fecha.Month
            Dim anio As Integer = fecha.Year
            Dim usuarioRegistro As String = Session("usuario")
            Dim sql = $"SELECT * 
                   FROM {database}..HISTORIAL_HUSI"
            Dim dt As DataTable = cls.CrearDS(sql).Tables(0)
            If dt.Rows.Count = 0 Then
                reportarAdvertencia("No hay datos para exportar.")
                Exit Sub
            End If
            sql = $"SELECT * FROM {database}..EMPRESAS WHERE CODEMP = '{Session("empresa")}'"
            Dim dsEmp = cls.CrearDS(sql)
            Dim empresa = dsEmp.Tables(0).Rows(0)("EMPRESA").ToString()
            Dim nit = dsEmp.Tables(0).Rows(0)("NIT").ToString()
            Dim sqlValidacion As String = $"SELECT COUNT(*) FROM {database}..CIERRES_CONTABLES " &
                                     $"WHERE NIT = '{nit}' AND " &
                                     $"(FECHA_CIERRE = '{fecha:yyyy-MM-dd}' OR CAST(FECHA_REGISTRO AS DATE) = CAST(GETDATE() AS DATE))"
            Dim existe As Integer = Convert.ToInt32(cls.CrearDS(sqlValidacion).Tables(0).Rows(0)(0))
            If existe > 0 Then
                reportarAdvertencia("Ya existe un registro con la misma fecha de cierre contable o se hizo el dia de hoy.")
                Exit Sub
            End If
            Dim pdfBytes = GenerarPDF(dt, empresa, nit, fecha)
            Dim excelBytes = GenerarExcel(dt)
            SubirPDFaAzure(pdfBytes, nit, fecha)
            SubirExcelAAzure(excelBytes, nit, fecha)
            Dim fechaSegura As String = fecha.ToString("yyyyMMdd")
            Dim fileName As String = $"Comprobante{fechaSegura}.pdf"
            Dim urlArchivo As String = $"CierreContable/{nit}/Comprobantes/{fileName}"
            Dim fileNameExcel As String = $"Registros{fechaSegura}.xlsx"
            Dim urlArchivoExcel As String = $"CierreContable/{nit}/Registros/{fileNameExcel}"
            sql = "INSERT INTO " & database & "..CIERRES_CONTABLES " &
              "(NIT, FECHA_CIERRE, MES, ANIO, NOMBRE_ARCHIVO, URL_ARCHIVO, FECHA_REGISTRO, USUARIO_REGISTRO, NOMBRE_EXCEL, URL_EXCEL) " &
              "VALUES ('" & nit & "','" & fecha.ToString("yyyy-MM-dd") & "'," & mes & "," & anio & ",'" &
              fileName & "','" & urlArchivo & "',GETDATE(),'" & usuarioRegistro & "','" &
              fileNameExcel & "','" & urlArchivoExcel & "')"
            cls.CrearDS(sql)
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
                EnviarArchivoAlNavegador(zipBytes, "application/zip", $"CierreContable_{fechaSegura}.zip")
            End Using
        Catch ex As Exception
            reportarError("Error: " & ex.Message)
        End Try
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
            celda.Add(New iText.Layout.Element.Paragraph(c).SetFont(fontCell).SetFontSize(6))
            celda.SetPadding(1)
            celda.SetTextAlignment(iText.Layout.Properties.TextAlignment.CENTER)
            tabla.AddCell(celda)
        Next
    End Sub
#End Region
#Region "Funciones usuario"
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