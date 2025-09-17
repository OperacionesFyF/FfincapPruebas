Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports Azure
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports DocumentFormat.OpenXml.Spreadsheet
Imports iText.Commons.Actions
Imports iText.Commons.Utils
Imports Microsoft.ReportingServices.Rendering.WordRenderer.WordOpenXmlRenderer.Parser
Imports PdfSharp.Pdf
Imports PdfSharp.Pdf.IO
Imports System.Web.UI
Imports System.Web.UI.WebControls
Imports iText.Kernel.Pdf
Imports iText.Kernel.Utils

Public Class GestionarFormWeb
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim azureFile As New AzureFile
    Dim correo As New Correo
    Dim database As String = ConfigurationManager.ConnectionStrings("databaseAzure").ConnectionString
    Dim databaseo As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

    Private Const AZURE_CONNECTION_STRING As String =
    "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"

#End Region
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            Session("dtDatos") = CrearTablaTemporal()
            BindGrid()
        End If
    End Sub
    Private Sub BindGrid()
        Dim dt As DataTable = CType(Session("dtDatos"), DataTable)
        GridView1.DataSource = dt
        GridView1.DataBind()
    End Sub
#Region "Acciones objetos"
    Protected Sub btnDescargarBD_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarBD.Click
        Try
            If String.IsNullOrWhiteSpace(Me.txtFecDesde.Text) Then
                Throw New Exception("Debe ingresar una fecha válida.")
            End If

            Dim connectionString As String = System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
            Dim fechaIniSelec As String = CDate(Me.txtFecDesde.Text).ToString("yyyy-MM-dd")
            Dim FechaFinSelec As String = CDate(Me.txtFecHasta.Text).ToString("yyyy-MM-dd")
            Dim nit As String = ""
            Dim sqlNit As String = "SELECT NIT FROM EMPRESAS WHERE CODEMP = @CODEMP"
            Using cn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand(sqlNit, cn)
                    cmd.Parameters.AddWithValue("@CODEMP", Session("empresa"))
                    cn.Open()
                    Dim reader As SqlDataReader = cmd.ExecuteReader()
                    If reader.Read() Then
                        nit = reader("NIT").ToString()
                    Else
                        Throw New Exception("No se encontró el NIT de la empresa.")
                    End If
                End Using
            End Using
            Dim query As String = "SELECT * FROM RADICACIONES_FORMULARIOS WHERE CONVERT(DATE, FEC_RADICACION_SIST) BETWEEN @Fecha AND @Fechafin AND NIT = @NIT"

            Dim dt As New DataTable()
            Using conn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand(query, conn)
                    cmd.Parameters.AddWithValue("@Fecha", fechaIniSelec)
                    cmd.Parameters.AddWithValue("@Fechafin", FechaFinSelec)
                    cmd.Parameters.AddWithValue("@NIT", nit)
                    Using da As New SqlDataAdapter(cmd)
                        da.Fill(dt)
                    End Using
                End Using
            End Using

            If dt.Rows.Count = 0 Then
                Throw New Exception("No se encontraron registros para la fecha seleccionada.")
            End If

            GridView1.DataSource = dt
            GridView1.DataBind()

            btnDescargarExcel.Visible = True
            btnCargar.Visible = True
            btnAzure.Visible = True
            btnDescargarPdfs.Visible = True
            btnEnvairCorreo.Visible = True
            btnExcelVpn.Visible = True

        Catch ex As Exception
            reportarError("Error al descargar la base de datos: " & ex.Message)
        End Try
    End Sub
    Private Sub GridView1_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles GridView1.RowCommand
        If e.CommandName = "UnirPDF" Then
            Dim args = e.CommandArgument.ToString().Split("|"c)
            Dim numRadicacion = args(0)
            Dim numeroIdent = args(1)
            UnirYDescargarPdfs(numeroIdent, numRadicacion)
        End If
    End Sub
    Private Sub UnirYDescargarPdfs(numeroIdent As String, numRadicacion As String)
        Const shareName As String = "soportes"
        Const nit As String = "860015536"
        Dim remoteDir As String = $"pruebaformdos/{nit}/{numeroIdent}/{numRadicacion}"
        Dim share = New ShareClient(AZURE_CONNECTION_STRING, shareName)
        Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)

        If Not dirClient.Exists().Value Then
            lblMensaje.Text = $"No existe la carpeta: {remoteDir} en el File Share."
            lblMensaje.ForeColor = System.Drawing.Color.Red
            Exit Sub
        End If

        Dim pdfStreams As New List(Of MemoryStream)

        For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
            If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                Dim fileClient = dirClient.GetFileClient(item.Name)
                Try
                    Using tmpStream As New MemoryStream()
                        Dim download = fileClient.Download()
                        Using stream As Stream = download.Value.Content
                            stream.CopyTo(tmpStream)
                        End Using
                        tmpStream.Position = 0

                        Dim unlockedBytes As Byte()
                        Try
                            unlockedBytes = DesbloquearPdfConPassword(tmpStream.ToArray(), numeroIdent)
                        Catch
                            unlockedBytes = tmpStream.ToArray()
                        End Try

                        pdfStreams.Add(New MemoryStream(unlockedBytes))
                    End Using
                Catch
                    Continue For
                End Try
            End If
        Next

        If pdfStreams.Count = 0 Then
            lblMensaje.Text = "No se encontraron archivos PDF válidos para unir."
            lblMensaje.ForeColor = System.Drawing.Color.Red
            Exit Sub
        End If

        Using mergedStream As New MemoryStream()
            Dim pdfWriter As New iText.Kernel.Pdf.PdfWriter(mergedStream)
            pdfWriter.SetCloseStream(False)

            Using mergedDoc As New iText.Kernel.Pdf.PdfDocument(pdfWriter)
                Dim pdfMerger As New iText.Kernel.Utils.PdfMerger(mergedDoc)

                For Each msStream In pdfStreams
                    msStream.Position = 0
                    Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                    Dim reader As iText.Kernel.Pdf.PdfReader

                    Try
                        readerProps.SetPassword(System.Text.Encoding.UTF8.GetBytes(numeroIdent))
                        reader = New iText.Kernel.Pdf.PdfReader(msStream, readerProps)
                    Catch
                        reader = New iText.Kernel.Pdf.PdfReader(msStream)
                    End Try

                    Using pdfDoc As New iText.Kernel.Pdf.PdfDocument(reader)
                        pdfMerger.Merge(pdfDoc, 1, pdfDoc.GetNumberOfPages())
                    End Using
                Next
            End Using
            mergedStream.Position = 0
            Dim mergedName = $"{numRadicacion}.pdf"
            Response.Clear()
            Response.ContentType = "application/pdf"
            Response.AddHeader("Content-Disposition", $"attachment; filename={mergedName}")
            mergedStream.CopyTo(Response.OutputStream)
            Response.Flush()
            Response.End()
        End Using
    End Sub
    Protected Sub imgbttCargar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim btn As ImageButton = CType(sender, ImageButton)
            Dim row As GridViewRow = CType(btn.NamingContainer, GridViewRow)
            Dim noRadicacion As String = GridView1.DataKeys(row.RowIndex).Value.ToString()
            Dim nit As String = CType(row.FindControl("txtNIT"), TextBox).Text.Trim()
            Dim observacion As String = CType(row.FindControl("txtOBSERVACION"), TextBox).Text.Trim()
            Dim numeroIdent As String = CType(row.FindControl("txtNumeroIdentificacion"), TextBox).Text.Trim()
            Dim fechaRecepcion As String = CType(row.FindControl("txtFechaRecep"), TextBox).Text.Trim()
            Dim fechaInicio As String = CType(row.FindControl("txtFechaIni"), TextBox).Text.Trim()
            Dim fechaFin As String = CType(row.FindControl("txtFechaFin"), TextBox).Text.Trim()
            Dim diasIncapacidad As String = CType(row.FindControl("txtDiasIncap"), TextBox).Text.Trim()
            Dim fechaEmpresa As String = CType(row.FindControl("txtFechaFF"), TextBox).Text.Trim()
            Dim diagnostico As String = CType(row.FindControl("txtDiagnostico"), TextBox).Text.Trim()
            Dim fechaCausacion As String = CType(row.FindControl("txtFechaCausacion"), TextBox).Text.Trim()
            Dim origen As String = CType(row.FindControl("txtOrigen"), TextBox).Text.Trim()
            Dim contingencia As String = CType(row.FindControl("txtTipoContingencia"), TextBox).Text.Trim()
            Dim tipoAtencion As String = CType(row.FindControl("txtTipoAtencion"), TextBox).Text.Trim()
            Dim tramite As String = CType(row.FindControl("txtTRAMITE"), TextBox).Text.Trim()
            Dim totalDocs As String = CType(row.FindControl("txtTotalDoc"), TextBox).Text.Trim()
            Dim TXTMEDRM As String = CType(row.FindControl("txtTXTMEDRM"), TextBox).Text.Trim()
            Dim TIPLOT As String = CType(row.FindControl("txtTIPLOT"), TextBox).Text.Trim()
            Dim CAUDEV As String = CType(row.FindControl("txtCAUDEV"), TextBox).Text.Trim()
            Dim FLGREL As String = CType(row.FindControl("txtFLGREL"), TextBox).Text.Trim()
            Dim prorroga As String = ""
            Dim valinc As String = "0"
            Dim sqlVerifica As String = $"SELECT COUNT(*) FROM {databaseo}..RADICACIONES " &
                                    $"WHERE NO_RADICACION = '{noRadicacion}' AND NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{numeroIdent}'"
            Dim dsExiste As DataSet = cls.CrearDS(sqlVerifica)
            Dim existe As Integer = Convert.ToInt32(dsExiste.Tables(0).Rows(0)(0))
            If existe > 0 Then
                lblExito.Visible = False
                lblError.Visible = True
                lblError.Text = "Ya existe un registro con ese No. de Radicación, NIT y Número de Identificación."
                Exit Sub
            End If
            Dim sql As String = $"INSERT INTO {databaseo}..RADICACIONES (
                                NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECHA_RECEPCION, FECHA_INICIO_INCAPACIDAD,
                                FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA,
                                TIPO_ATENCION, TRAMITE, TOTAL_DOCUMENTOS_ENTREGADOS, ESTADO_INCAPACIDAD, FECRECEMP,
                                PRORGA, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, TXTNUMINCEPS,
                                TIPLOT, CAUDEV, FLGREL, FECCAU, VALINC)
                            VALUES (
                                '{noRadicacion}', '{nit}', '{numeroIdent}', '{fechaRecepcion}', '{fechaInicio}',
                                '{fechaFin}', '{diasIncapacidad}', '{diagnostico}', '{origen}', '{contingencia}',
                                '{tipoAtencion}', '{tramite}', '{totalDocs}', '1', '{fechaEmpresa}',
                                '{prorroga}', '{observacion}', '', '', '{TXTMEDRM}', '', '',
                                '{TIPLOT}', '{CAUDEV}', '{FLGREL}', '{fechaCausacion}', '{valinc}')"
            cls.CrearDS(sql)
            sql = "SELECT TOP 1 NUMRAD FROM " & databaseo & "..RADICACIONES " &
              "WHERE NO_RADICACION = '" & noRadicacion & "' AND " &
              "NUMERO_IDENTIFICACION = '" & numeroIdent & "' AND " &
              "FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND " &
              "FECHA_FIN_INCAPACIDAD = '" & fechaFin & "' " &
              "ORDER BY FECHA_FIN_INCAPACIDAD DESC"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Dim NUMRAD As String = ds.Tables(0).Rows(0)("NUMRAD").ToString()
                sql = "INSERT INTO " & databaseo & "..RADICACIONES_DOCUMENTOS_ANEXOS (NO_RADICACION, DOCUMENTO_ANEXO) " &
                  "VALUES ('" & NUMRAD & "', '" & totalDocs & "')"
                cls.Ejecutar(sql)
                sql = "INSERT INTO " & databaseo & "..RTAEPS (NUMLOTE, NUMRAD, NUMDIAREC, ULTNUMDIAREC, FECCOB, FECPAG) " &
                  "VALUES ('" & NUMRAD & "', '" & NUMRAD & "', '0', '0', NULL, NULL)"
                cls.Ejecutar(sql)
            Else
                Throw New Exception("No se encontró el NUMRAD para los parámetros especificados.")
            End If
            lblError.Visible = False
            lblExito.Visible = True
            lblExito.Text = "Datos insertados correctamente."
        Catch ex As Exception
            reportarError("Error al insertar: " & ex.Message)
        End Try
    End Sub

    Protected Sub btnDescargarExcel_Click(sender As Object, e As EventArgs)
        Try
            Dim sql As String = "SELECT NIT FROM " & databaseo & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            Dim ds As DataSet = cls.CrearDS(sql)
            Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()
            Dim fechaIniSelec As String = CDate(Me.txtFecDesde.Text).ToString("yyyy-MM-dd")
            sql = $"SELECT 
                R.NO_RADICACION,
                R.NIT,
                R.NUMERO_IDENTIFICACION,
                R.FECRECEMP,
                R.FECHA_RECEPCION,
                R.FECHA_INICIO_INCAPACIDAD,
                R.FECHA_FIN_INCAPACIDAD,
                R.DIAS_INCAPACIDAD,
                R.DIAGNOSTICO,
                O.DESCRIPCION_ORIGEN_ENFERMEDAD,
                T.DESCRIPCION_TIPO_CONTINGENCIA,
                A.DESCRIPCION_TIPO_ATENCION,
                I.DESCRIPCION_TRAMITE,
                R.TOTAL_DOCUMENTOS_ENTREGADOS,
                R.TOTAL_DOCUMENTOS_ENTREGADOS AS DOCUMENTO_ANEXO,
                R.OBSERV,
                R.TXTMEDNUMIDE,
                R.TXTMEDNOM,
                R.TXTMEDRM,
                R.TXTMEDTELCTO,
                R.TXTNUMINCEPS,
                R.FLGREL,
                R.FECCAU,
                R.VALINC
                FROM 
                 {databaseo}..RADICACIONES R
                LEFT JOIN
                {databaseo}..ORIGEN_ENFERMEDADES O ON R.ORIGEN_ENFERMEDAD = O.ORIGEN_ENFERMEDAD
                LEFT JOIN 
                {databaseo}..TIPOS_CONTINGENCIAS T ON R.TIPO_CONTINGENCIA = T.TIPO_CONTINGENCIA
                LEFT JOIN 
                {databaseo}..TIPOS_ATENCION A ON R.TIPO_ATENCION = A.TIPO_ATENCION
                LEFT JOIN 
                {databaseo}..TRAMITES I ON R.TRAMITE = I.TRAMITE
                WHERE
                R.FECHA_RECEPCION = '{fechaIniSelec}' AND R.NIT = '{nit}'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No hay registros para exportar.")
                Return
            End If
            Dim wb As New ClosedXML.Excel.XLWorkbook()
            Dim ws = wb.Worksheets.Add("Incapacidades_gestionadas")
            ws.Cell(1, 1).InsertTable(ds.Tables(0), False)
            Dim fileName = $"Incapacidades_gestionadas_{DateTime.Now:yyyyMMdd}.xlsx"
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
    Protected Sub btnCargar_Click(sender As Object, e As EventArgs) Handles btnCargar.Click
        Try
            Dim registrosInsertados As Integer = 0
            Dim duplicados As Integer = 0
            Dim errores As New List(Of String)
            Dim noRegistrados As New List(Of String)
            Dim duplicadosDetalle As New List(Of String)

            For Each row As GridViewRow In GridView1.Rows
                If row.RowType <> DataControlRowType.DataRow Then Continue For

                Dim chk As CheckBox = CType(row.FindControl("chkSeleccionar"), CheckBox)
                If chk Is Nothing OrElse Not chk.Checked Then Continue For

                Try
                    Dim noRadicacion As String = GridView1.DataKeys(row.RowIndex).Value.ToString()
                    Dim nit As String = CType(row.FindControl("txtNIT"), TextBox).Text.Trim()
                    Dim observacion As String = CType(row.FindControl("txtOBSERVACION"), TextBox).Text.Trim()
                    Dim numeroIdent As String = CType(row.FindControl("txtNumeroIdentificacion"), TextBox).Text.Trim()
                    Dim fechaRecepcion As String = CType(row.FindControl("txtFechaRecep"), TextBox).Text.Trim()
                    Dim fechaInicio As String = CType(row.FindControl("txtFechaIni"), TextBox).Text.Trim()
                    Dim fechaFin As String = CType(row.FindControl("txtFechaFin"), TextBox).Text.Trim()
                    Dim diasIncapacidad As String = CType(row.FindControl("txtDiasIncap"), TextBox).Text.Trim()
                    Dim fechaEmpresa As String = CType(row.FindControl("txtFechaFF"), TextBox).Text.Trim()
                    Dim diagnostico As String = CType(row.FindControl("txtDiagnostico"), TextBox).Text.Trim()
                    Dim fechaCausacion As String = CType(row.FindControl("txtFechaCausacion"), TextBox).Text.Trim()
                    Dim origen As String = CType(row.FindControl("txtOrigen"), TextBox).Text.Trim()
                    Dim contingencia As String = CType(row.FindControl("txtTipoContingencia"), TextBox).Text.Trim()
                    Dim tipoAtencion As String = CType(row.FindControl("txtTipoAtencion"), TextBox).Text.Trim()
                    Dim tramite As String = CType(row.FindControl("txtTRAMITE"), TextBox).Text.Trim()
                    Dim totalDocs As String = CType(row.FindControl("txtTotalDoc"), TextBox).Text.Trim()
                    Dim TXTMEDRM As String = CType(row.FindControl("txtTXTMEDRM"), TextBox).Text.Trim()
                    Dim TIPLOT As String = CType(row.FindControl("txtTIPLOT"), TextBox).Text.Trim()
                    Dim CAUDEV As String = CType(row.FindControl("txtCAUDEV"), TextBox).Text.Trim()
                    Dim FLGREL As String = CType(row.FindControl("txtFLGREL"), TextBox).Text.Trim()


                    Dim sqlEmpleado As String =
                    $"SELECT COUNT(*) FROM {databaseo}..EMPLEADO WHERE NIT_EMPRESA = '{nit}' AND NUMERO_IDENTIFICACION = '{numeroIdent}'"
                    Dim dsEmp As DataSet = cls.CrearDS(sqlEmpleado)
                    Dim existeEmp As Integer = Convert.ToInt32(dsEmp.Tables(0).Rows(0)(0))
                    If existeEmp = 0 Then
                        noRegistrados.Add($" Identificación: {numeroIdent}")
                    End If


                    Dim sqlVerifica As String =
                    $"SELECT COUNT(*) FROM {databaseo}..RADICACIONES " &
                    $"WHERE NO_RADICACION = '{noRadicacion}' AND NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{numeroIdent}'"
                    Dim dsExiste As DataSet = cls.CrearDS(sqlVerifica)
                    Dim existe As Integer = Convert.ToInt32(dsExiste.Tables(0).Rows(0)(0))
                    If existe > 0 Then
                        duplicados += 1
                        duplicadosDetalle.Add($"Identificación: {numeroIdent}, NoRadicación: {noRadicacion}")
                        Continue For
                    End If

                    Dim prorroga As String = ""
                    Dim valinc As String = "0"
                    Dim sqlInsert As String =
                    $"INSERT INTO {databaseo}..RADICACIONES (
                        NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECHA_RECEPCION, FECHA_INICIO_INCAPACIDAD,
                        FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA,
                        TIPO_ATENCION, TRAMITE, TOTAL_DOCUMENTOS_ENTREGADOS, ESTADO_INCAPACIDAD, FECRECEMP,
                        PRORGA, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, TXTNUMINCEPS,
                        TIPLOT, CAUDEV, FLGREL, FECCAU, VALINC)
                    VALUES (
                        '{noRadicacion}', '{nit}', '{numeroIdent}', '{fechaRecepcion}', '{fechaInicio}',
                        '{fechaFin}', '{diasIncapacidad}', '{diagnostico}', '{origen}', '{contingencia}',
                        '{tipoAtencion}', '{tramite}', '{totalDocs}', '1', '{fechaEmpresa}',
                        '{prorroga}', '{observacion}',
                        '', '', '{TXTMEDRM}', '', '', '{TIPLOT}', '{CAUDEV}', '{FLGREL}',
                        '{fechaCausacion}', '{valinc}')"
                    cls.CrearDS(sqlInsert)
                    registrosInsertados += 1


                    Dim sql As String = "SELECT TOP 1 NUMRAD FROM " & databaseo & "..RADICACIONES " &
                                    "WHERE NO_RADICACION = '" & noRadicacion & "' AND " &
                                    "NUMERO_IDENTIFICACION = '" & numeroIdent & "' AND " &
                                    "FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND " &
                                    "FECHA_FIN_INCAPACIDAD = '" & fechaFin & "' " &
                                    "ORDER BY FECHA_FIN_INCAPACIDAD DESC"
                    Dim ds As DataSet = cls.CrearDS(sql)
                    If ds.Tables(0).Rows.Count > 0 Then
                        Dim NUMRAD As String = ds.Tables(0).Rows(0)("NUMRAD").ToString()
                        sql = "INSERT INTO " & databaseo & "..RADICACIONES_DOCUMENTOS_ANEXOS (NO_RADICACION, DOCUMENTO_ANEXO) " &
                          "VALUES ('" & NUMRAD & "', '" & totalDocs & "')"
                        cls.Ejecutar(sql)

                        sql = "INSERT INTO " & databaseo & "..RTAEPS (NUMLOTE, NUMRAD, NUMDIAREC, ULTNUMDIAREC, FECCOB, FECPAG) " &
                          "VALUES ('" & NUMRAD & "', '" & NUMRAD & "', '0', '0', NULL, NULL)"
                        cls.Ejecutar(sql)
                    Else
                        Throw New Exception("No se encontró el NUMRAD para los parámetros especificados.")
                    End If

                Catch exFila As Exception
                    errores.Add($"Fila {row.RowIndex + 1}: {exFila.Message}")
                End Try
            Next


            Dim mensaje As New StringBuilder()
            mensaje.AppendLine($"Insertados: {registrosInsertados}")
            mensaje.AppendLine($"Duplicados: {duplicados}")
            mensaje.AppendLine($"Empleados no registrados: {noRegistrados.Count}")
            mensaje.AppendLine($"Errores: {errores.Count}")

            If duplicadosDetalle.Count > 0 Then
                mensaje.AppendLine()
                mensaje.AppendLine("Duplicados encontrados:")
                For Each dup In duplicadosDetalle
                    mensaje.AppendLine(dup)
                Next
            End If

            If noRegistrados.Count > 0 Then
                mensaje.AppendLine()
                mensaje.AppendLine("Empleados no encontrados:")
                For Each emp In noRegistrados
                    mensaje.AppendLine(emp)
                Next
            End If

            If errores.Count > 0 Then
                mensaje.AppendLine()
                mensaje.AppendLine("Errores:")
                For Each errorItem In errores
                    mensaje.AppendLine(errorItem)
                Next
            End If

            ' Mostrar en modal JS
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "mostrarModal",
            $"mostrarModal('{mensaje.ToString().Replace("'", "\'").Replace(vbCrLf, "\n")}');", True)

        Catch ex As Exception
            reportarError("Error general: " & ex.Message)
        End Try
    End Sub


    Protected Sub btnAzure_Click(sender As Object, e As EventArgs) Handles btnAzure.Click
        Const shareName As String = "soportes"
        Const nit As String = "860015536"
        Dim share = New ShareClient(AZURE_CONNECTION_STRING, shareName)

        For Each row As GridViewRow In GridView1.Rows
            If row.RowType <> DataControlRowType.DataRow Then Continue For

            Dim txtNumeroIdentificacion As TextBox = TryCast(row.FindControl("txtNumeroIdentificacion"), TextBox)
            If txtNumeroIdentificacion Is Nothing Then Continue For

            Dim numeroIdent As String = txtNumeroIdentificacion.Text.Trim()
            Dim numRadicacion As String = GridView1.DataKeys(row.RowIndex).Values("NUM_RADICACION_WEB").ToString().Trim()

            Dim remoteDirOrigen As String = $"pruebaformdos/{nit}/{numeroIdent}/{numRadicacion}"
            Dim remoteDirDestino As String = $"{nit}/{numeroIdent}"
            Dim nombreArchivoUnido As String = $"{numRadicacion}.pdf"

            Try
                Dim dirOrigen = share.GetDirectoryClient(remoteDirOrigen)
                If Not dirOrigen.Exists().Value Then Continue For

                Dim pdfStreams As New List(Of MemoryStream)
                For Each item As ShareFileItem In dirOrigen.GetFilesAndDirectories()
                    If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                        Try
                            Dim fileClient = dirOrigen.GetFileClient(item.Name)
                            Using tmp As New MemoryStream()
                                Dim download = fileClient.Download()
                                Using stream As Stream = download.Value.Content
                                    stream.CopyTo(tmp)
                                End Using
                                tmp.Position = 0


                                Dim unlockedBytes As Byte() = DesbloquearPdfConPassword(tmp.ToArray(), numeroIdent)
                                pdfStreams.Add(New MemoryStream(unlockedBytes))
                            End Using
                        Catch ex As Exception
                            Continue For
                        End Try
                    End If
                Next

                If pdfStreams.Count = 0 Then Continue For


                Dim outputDoc As New PdfSharp.Pdf.PdfDocument()
                For Each msStream In pdfStreams
                    Dim input = PdfSharp.Pdf.IO.PdfReader.Open(msStream, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                    For i = 0 To input.PageCount - 1
                        outputDoc.AddPage(input.Pages(i))
                    Next
                Next

                Dim mergedStream As New MemoryStream()
                outputDoc.Save(mergedStream, False)
                mergedStream.Position = 0


                Dim dirDestino = share.GetDirectoryClient(remoteDirDestino)
                If Not dirDestino.Exists().Value Then dirDestino.Create()

                Dim finalFileClient = dirDestino.GetFileClient(nombreArchivoUnido)
                finalFileClient.Create(mergedStream.Length)

                Dim blockSize As Integer = 4 * 1024 * 1024
                Dim buffer(blockSize - 1) As Byte
                Dim bytesRead As Integer
                Dim offset As Long = 0

                Do
                    bytesRead = mergedStream.Read(buffer, 0, blockSize)
                    If bytesRead > 0 Then
                        Using chunkStream As New MemoryStream(buffer, 0, bytesRead)
                            finalFileClient.UploadRange(New HttpRange(offset, bytesRead), chunkStream)
                        End Using
                        offset += bytesRead
                    End If
                Loop While bytesRead > 0

            Catch ex As Exception
                Continue For
            End Try
        Next

        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Proceso completado. PDFs desbloqueados, unidos y subidos en bloques.');", True)
    End Sub


    Protected Sub btnDescargarPdfs_Click(sender As Object, e As EventArgs) Handles btnDescargarPdfs.Click
        Const shareName As String = "soportes"
        Const nit As String = "860015536"
        Dim fechaIniSelec As String = CDate(Me.txtFecDesde.Text).ToString("yyyyMMdd")

        Dim carpetaServidor As String = Server.MapPath("~/TempPdfs/")
        If Not Directory.Exists(carpetaServidor) Then
            Directory.CreateDirectory(carpetaServidor)
        End If

        Dim rutaBaseLocal As String = Path.Combine(carpetaServidor, fechaIniSelec)
        If Not Directory.Exists(rutaBaseLocal) Then
            Directory.CreateDirectory(rutaBaseLocal)
        End If

        Dim totalUnidos As Integer = 0
        Dim errores As New List(Of String)

        For Each row As GridViewRow In GridView1.Rows
            If row.RowType = DataControlRowType.DataRow Then
                Dim txtNumeroIdentificacion As TextBox = TryCast(row.FindControl("txtNumeroIdentificacion"), TextBox)
                Dim numeroIdent As String = If(txtNumeroIdentificacion IsNot Nothing, txtNumeroIdentificacion.Text.Trim(), "")

                Dim numRadicacion As String = ""
                If GridView1.DataKeys IsNot Nothing AndAlso row.RowIndex < GridView1.DataKeys.Count Then
                    numRadicacion = GridView1.DataKeys(row.RowIndex)("NUM_RADICACION_WEB").ToString().Trim()
                End If
                If txtNumeroIdentificacion IsNot Nothing Then
                    numeroIdent = txtNumeroIdentificacion.Text.Trim()
                End If

                If String.IsNullOrWhiteSpace(numRadicacion) OrElse String.IsNullOrWhiteSpace(numeroIdent) Then
                    errores.Add($"Fila {row.RowIndex + 1}: Faltan datos.")
                    Continue For
                End If

                Dim remoteDir As String = $"pruebaFormDos/{nit}/{numeroIdent}/{numRadicacion}"
                Dim share = New ShareClient(AZURE_CONNECTION_STRING, shareName)
                Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)

                If Not dirClient.Exists().Value Then
                    errores.Add($"No existe carpeta en Azure: {remoteDir}")
                    Continue For
                End If

                Dim pdfStreams As New List(Of MemoryStream)

                For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                    If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                        Dim fileClient = dirClient.GetFileClient(item.Name)
                        Try
                            Using tmp As New MemoryStream()
                                Dim download = fileClient.Download()
                                Using stream As Stream = download.Value.Content
                                    stream.CopyTo(tmp)
                                End Using
                                tmp.Position = 0


                                Dim pdfBytes As Byte() = tmp.ToArray()
                                Try
                                    pdfBytes = DesbloquearPdfConPassword(pdfBytes, numeroIdent)
                                Catch ex As Exception
                                    errores.Add($"El PDF {item.Name} no se pudo abrir con la contraseña {numeroIdent}: {ex.Message}")
                                    Continue For
                                End Try

                                pdfStreams.Add(New MemoryStream(pdfBytes))
                            End Using
                        Catch ex As Exception
                            errores.Add($"Error al descargar {item.Name} en {remoteDir}: {ex.Message}")
                            Continue For
                        End Try
                    End If
                Next

                If pdfStreams.Count = 0 Then
                    errores.Add($"No hay PDFs en {remoteDir}")
                    Continue For
                End If

                Try
                    Dim outputDoc As New PdfSharp.Pdf.PdfDocument()
                    For Each msStream In pdfStreams
                        Dim input = PdfSharp.Pdf.IO.PdfReader.Open(msStream, PdfSharp.Pdf.IO.PdfDocumentOpenMode.Import)
                        For i = 0 To input.PageCount - 1
                            outputDoc.AddPage(input.Pages(i))
                        Next
                    Next

                    Dim rutaIdent As String = Path.Combine(rutaBaseLocal, numeroIdent)
                    If Not Directory.Exists(rutaIdent) Then
                        Directory.CreateDirectory(rutaIdent)
                    End If

                    Dim rutaPDF As String = Path.Combine(rutaIdent, $"{numRadicacion}.pdf")
                    outputDoc.Save(rutaPDF)
                    totalUnidos += 1
                Catch ex As Exception
                    errores.Add($"Error al unir y guardar PDF {numRadicacion}: {ex.Message}")
                End Try
            End If
        Next

        Dim zipPath As String = rutaBaseLocal & ".zip"
        If File.Exists(zipPath) Then
            File.Delete(zipPath)
        End If
        ZipFile.CreateFromDirectory(rutaBaseLocal, zipPath)

        Response.Clear()
        Response.ContentType = "application/zip"
        Response.AddHeader("Content-Disposition", $"attachment; filename={fechaIniSelec}.zip")
        Response.TransmitFile(zipPath)
        Response.Flush()
        Try
            Directory.Delete(rutaBaseLocal, True)
            File.Delete(zipPath)
        Catch
        End Try
        Response.End()
    End Sub
    Private Function DesbloquearPdfConPassword(pdfBytes As Byte(), password As String) As Byte()
        Using msInput As New MemoryStream(pdfBytes)
            Using msOutput As New MemoryStream()
                Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                readerProps.SetPassword(System.Text.Encoding.UTF8.GetBytes(password))

                Using pdfReader As New iText.Kernel.Pdf.PdfReader(msInput, readerProps)
                    Using pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                        Using pdfDoc As New iText.Kernel.Pdf.PdfDocument(pdfReader, pdfWriter)
                            Dim numPages = pdfDoc.GetNumberOfPages()
                            Dim newDoc As New iText.Kernel.Pdf.PdfDocument(New iText.Kernel.Pdf.PdfWriter(msOutput))
                            For i As Integer = 1 To numPages
                                newDoc.AddPage(pdfDoc.GetPage(i).CopyTo(newDoc))
                            Next
                            newDoc.Close()
                        End Using
                    End Using
                End Using
                Return msOutput.ToArray()
            End Using
        End Using
    End Function



    Protected Sub chkSelectAll_CheckedChanged(sender As Object, e As EventArgs)
        Dim chkAll As CheckBox = CType(sender, CheckBox)
        For Each row As GridViewRow In GridView1.Rows
            If row.RowType = DataControlRowType.DataRow Then
                Dim chk As CheckBox = CType(row.FindControl("chkSeleccionar"), CheckBox)
                chk.Checked = chkAll.Checked
            End If
        Next
    End Sub

    Protected Sub btnEnvairCorreo_Click(sender As Object, e As EventArgs) Handles btnEnvairCorreo.Click
        Try
            For Each row As GridViewRow In GridView1.Rows
                If row.RowType <> DataControlRowType.DataRow Then Continue For

                Dim chk As CheckBox = TryCast(row.FindControl("chkSeleccionar"), CheckBox)
                If chk Is Nothing OrElse Not chk.Checked Then Continue For

                Dim numRadicacion As String = GridView1.DataKeys(row.RowIndex)("NUM_RADICACION_WEB").ToString().Trim()


                Dim nit As String = "860015536"
                Dim txtNumeroIdentificacion As TextBox = TryCast(row.FindControl("txtNumeroIdentificacion"), TextBox)
                Dim txtFechaRecep As TextBox = TryCast(row.FindControl("txtFechaRecep"), TextBox)
                Dim txtFechaFF As TextBox = TryCast(row.FindControl("txtFechaFF"), TextBox)
                Dim txtFechaIni As TextBox = TryCast(row.FindControl("txtFechaIni"), TextBox)
                Dim txtFechaFin As TextBox = TryCast(row.FindControl("txtFechaFin"), TextBox)
                Dim txtFechaCausacion As TextBox = TryCast(row.FindControl("txtFechaCausacion"), TextBox)
                Dim txtFecRdicS As TextBox = TryCast(row.FindControl("txtFecRdicS"), TextBox)
                Dim fecRecEmp = ConvertirFecha(txtFechaRecep.Text)
                Dim fecRecepcion = ConvertirFecha(txtFechaFF.Text)
                Dim fecIniIncap = ConvertirFecha(txtFechaIni.Text)
                Dim fecFinIncap = ConvertirFecha(txtFechaFin.Text)
                Dim fecCausa = ConvertirFecha(txtFechaCausacion.Text)
                Dim fecRadicSis = ConvertirFecha(txtFecRdicS.Text)
                Dim docIncMed = ObtenerValor(row, "txtDocIncap")
                Dim docResAte = ObtenerValor(row, "txtDocResumen")
                Dim docFotCed = ObtenerValor(row, "txtDocCedula")
                Dim docRegCiv = ObtenerValor(row, "txtRegCiv")
                Dim docFurips = ObtenerValor(row, "txtFurips")
                Dim docIncMedMad = ObtenerValor(row, "txtDocIncMad")
                Dim observDocs = ObtenerValor(row, "txtObervacioneDocs")
                Dim tipoConti As String = ObtenerValor(row, "txtTipoContingencia")
                Dim txtOrigen As String = ObtenerValor(row, "txtOrigen")
                Dim tipo As String = convertirConting(tipoConti)
                Dim validDocs As Boolean = False
                Dim sql As String = "UPDATE RADICACIONES_FORMULARIOS SET " &
                    "DOC_INCAP_MEDICA = @DocIncap, " &
                    "DOC_RESUMEN_ATENCION = @DocResumen, " &
                    "DOC_FOTO_CEDULA = @DocCedula, " &
                    "DOC_REG_CIV_NACIMIENTO = @DocRegCiv, " &
                    "DOC_FURIPS = @DocFurips, " &
                    "DOC_INCAP_MEDICA_MADRE = @DocIncMad, " &
                    "OBSERVACIONES_DOCS = @ObsDocs, " &
                    "ORIGEN_ENFERMEDAD = @Origen, " &
                    "TIPO_CONTINGENCIA = @TipoConting " &
                    "WHERE NUMERO_IDENTIFICACION = @Identificacion " &
                    "AND NUM_RADICACION_WEB = @NumRad "
                Dim connStr As String = ObtenerConnectionStringConBase(databaseo)
                Using conn As New SqlConnection(connStr)
                    Using cmd As New SqlCommand(sql, conn)
                        cmd.Parameters.AddWithValue("@DocIncap", docIncMed)
                        cmd.Parameters.AddWithValue("@DocResumen", docResAte)
                        cmd.Parameters.AddWithValue("@DocCedula", docFotCed)
                        cmd.Parameters.AddWithValue("@DocRegCiv", docRegCiv)
                        cmd.Parameters.AddWithValue("@DocFurips", docFurips)
                        cmd.Parameters.AddWithValue("@DocIncMad", docIncMedMad)
                        cmd.Parameters.AddWithValue("@ObsDocs", observDocs)
                        cmd.Parameters.AddWithValue("@Origen", txtOrigen)
                        cmd.Parameters.AddWithValue("@TipoConting", tipoConti)
                        cmd.Parameters.AddWithValue("@Identificacion", txtNumeroIdentificacion.Text.Trim())
                        cmd.Parameters.AddWithValue("@NumRad", numRadicacion)
                        cmd.Parameters.AddWithValue("@FechaInicio", fecIniIncap)
                        conn.Open()
                        Dim afectadas = cmd.ExecuteNonQuery()
                        Debug.WriteLine("Filas afectadas: " & afectadas)
                    End Using
                End Using
                Debug.WriteLine("Actualización de documentos: " & sql)
                Select Case tipo
                    Case "GENERAL"
                        validDocs = (docIncMed = "S" And docFotCed = "S" And docResAte = "S")
                    Case "MATERNIDAD"
                        validDocs = (docIncMed = "S" And docResAte = "S" And docFotCed = "S" And docRegCiv = "S")
                    Case "PATERNIDAD"
                        validDocs = (docRegCiv = "S" And docFotCed = "S" And docIncMedMad = "S")
                    Case "TRANSITO"
                        validDocs = (docIncMed = "S" And docResAte = "S" And docFotCed = "S" And docFurips = "S")
                    Case "ACCITRABAJO", "ENFERPROF"
                        validDocs = (docIncMed = "S" And docFotCed = "S" And docResAte = "S")
                End Select

                sql = "SELECT TOP 1 * FROM EMPLEADOS_FORM WHERE NUMERO_IDENTIFICACION = @identificacion AND NIT_EMPRESA = @nit"

                Dim connectionStringConBase As String = ObtenerConnectionStringConBase(databaseo)
                Using conn As New SqlConnection(connectionStringConBase)
                    Using cmd As New SqlCommand(sql, conn)
                        cmd.Parameters.AddWithValue("@identificacion", txtNumeroIdentificacion.Text.Trim())
                        cmd.Parameters.AddWithValue("@nit", nit)
                        Dim da As New SqlDataAdapter(cmd)
                        ds = New DataSet()
                        da.Fill(ds)
                    End Using
                End Using


                If ds.Tables(0).Rows.Count = 0 Then
                    Console.WriteLine("No se encontró el colaborador con identificación: " & txtNumeroIdentificacion.Text.Trim())
                    Continue For
                End If

                Dim correoColaborador As String = ds.Tables(0).Rows(0)("EMAIL").ToString().Trim()

                If validDocs Then
                    correo.enviarCorreoHusiOutlook(correoColaborador, "", "", "", "", "completoAnalista", numRadicacion, fecRadicSis, "", "", "", "")
                Else
                    Dim docsFaltan As New List(Of String)
                    Select Case tipo
                        Case "GENERAL"
                            If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                            If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                            If docResAte = "N" Then docsFaltan.Add("Resumén de atención")
                        Case "MATERNIDAD"
                            If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                            If docResAte = "N" Then docsFaltan.Add("Resumén de atención")
                            If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                            If docRegCiv = "N" Then docsFaltan.Add("Registro civil de nacimiento")
                        Case "PATERNIDAD"
                            If docRegCiv = "N" Then docsFaltan.Add("Registro civil de nacimiento")
                            If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                            If docIncMedMad = "N" Then docsFaltan.Add("Incapacidad médica de la madre")
                        Case "TRANSITO"
                            If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                            If docResAte = "N" Then docsFaltan.Add("Resumén de atención")
                            If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                            If docFurips = "N" Then docsFaltan.Add("Furips (Formulario de accidentes de tránsito)")
                        Case "ACCITRABAJO", "ENFERPROF"
                            If docIncMed = "N" Then docsFaltan.Add("Incapacidad médica")
                            If docFotCed = "N" Then docsFaltan.Add("Fotocopia cédula")
                            If docResAte = "N" Then docsFaltan.Add("Resumén de atención")
                    End Select
                    Dim notaObservDocs As String = If(String.IsNullOrWhiteSpace(observDocs), "", "Nota: " & observDocs)
                    correo.enviarCorreoHusiOutlook(correoColaborador, "", "", "", "", "incompletoAnalista", numRadicacion, fecRadicSis, "", "", String.Join(", ", docsFaltan), notaObservDocs)
                End If
            Next
        Catch ex As Exception
            reportarError("Error al enviar correos: " & ex.Message)
        End Try
    End Sub
    Private Function convertirConting(ByVal dato As String) As String
        Try
            dato = dato.ToString().Trim()
            Dim datoDevuelto As String
            If dato = "1" Then
                datoDevuelto = "GENERAL"
            ElseIf dato = "2" Then
                datoDevuelto = "ENFERPROF"
            ElseIf dato = "3" Then
                datoDevuelto = "ACCITRABAJO"
            ElseIf dato = "4" Then
                datoDevuelto = "TRANSITO"
            ElseIf dato = "5" Then
                datoDevuelto = "MATERNIDAD"
            ElseIf dato = "6" Then
                datoDevuelto = "PATERNIDAD"
            Else
                datoDevuelto = "N/A"
            End If
            Return datoDevuelto
        Catch ex As Exception
            Return "N/A"
        End Try
    End Function
    Private Function ObtenerConnectionStringConBase(nombreBD As String) As String
        Dim baseConn As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
        Dim builder As New SqlClient.SqlConnectionStringBuilder(baseConn)
        builder.InitialCatalog = nombreBD
        Return builder.ToString()
    End Function
    Private Function ConvertirFecha(valor As String) As String
        Dim dt As DateTime
        If DateTime.TryParseExact(valor, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, dt) Then
            Return dt.ToString("yyyy-MM-dd")
        End If
        Return ""
    End Function
    Private Function ObtenerValor(row As GridViewRow, controlId As String) As String
        Dim tb As TextBox = TryCast(row.FindControl(controlId), TextBox)
        Return If(tb IsNot Nothing, tb.Text.Trim().ToUpper(), "")
    End Function
    Private Function ObtenerDocsFaltantes(tipo As String, docIncMed As String, docResAte As String, docFotCed As String, docRegCiv As String, docFurips As String, docIncMad As String) As String
        Dim faltan As New List(Of String)
        If tipo = "GENERAL" Then
            If docIncMed = "N" Then faltan.Add("Incapacidad médica")
            If docFotCed = "N" Then faltan.Add("Fotocopia cédula")
            If docResAte = "N" Then faltan.Add("Resumen de atención")
        ElseIf tipo = "MATERNIDAD" Then
            If docIncMed = "N" Then faltan.Add("Incapacidad médica")
            If docFotCed = "N" Then faltan.Add("Fotocopia cédula")
            If docResAte = "N" Then faltan.Add("Resumen de atención")
            If docRegCiv = "N" Then faltan.Add("Registro civil")
        ElseIf tipo = "PATERNIDAD" Then
            If docFotCed = "N" Then faltan.Add("Fotocopia cédula")
            If docRegCiv = "N" Then faltan.Add("Registro civil")
            If docIncMad = "N" Then faltan.Add("Incapacidad médica de la madre")
        ElseIf tipo = "TRANSITO" Then
            If docIncMed = "N" Then faltan.Add("Incapacidad médica")
            If docResAte = "N" Then faltan.Add("Resumen de atención")
            If docFotCed = "N" Then faltan.Add("Fotocopia cédula")
            If docFurips = "N" Then faltan.Add("FURIPS")
        ElseIf tipo = "ACCITRABAJO" Or tipo = "ENFERPROF" Then
            If docIncMed = "N" Then faltan.Add("Incapacidad médica")
            If docFotCed = "N" Then faltan.Add("Fotocopia cédula")
            If docResAte = "N" Then faltan.Add("Resumen de atención")
        End If
        Return String.Join(", ", faltan)
    End Function
    Protected Sub btnExcelVpn_Click(sender As Object, e As EventArgs) Handles btnExcelVpn.Click
        Try
            Dim fechaIniSelec As String = CDate(Me.txtFecDesde.Text).ToString("yyyy-MM-dd")
            Dim sqlNIT As String = "SELECT NIT FROM " & databaseo & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            Dim dsNIT As DataSet = cls.CrearDS(sqlNIT)
            Dim nit As String = dsNIT.Tables(0).Rows(0)("NIT").ToString()
            If Not GenerarExcelRadicaciones(fechaIniSelec, nit) Then Return
            Dim rutaBaseLocal As String = ObtenerRutaBaseLocal()
            Dim totalUnidos As Integer = 0
            Dim errores As New List(Of String)
            For Each row As GridViewRow In GridView1.Rows
                If row.RowType = DataControlRowType.DataRow Then
                    If ProcesarFila(row, nit, rutaBaseLocal, errores, fechaIniSelec) Then
                        totalUnidos += 1
                    End If
                End If
            Next
            Dim mensajeFinal As String = $"PDFs generados: {totalUnidos}"
            If errores.Count > 0 Then
                mensajeFinal &= "\n\nErrores:\n" & String.Join("\n", errores.Select(Function(err) err.Replace("'", "")))
            End If
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "msg", $"alert('{mensajeFinal}');", True)

        Catch ex As Exception
            reportarError("Error en la operación: " & ex.Message)
        End Try
    End Sub
    Private Function GenerarExcelRadicaciones(fechaIniSelec As String, nit As String) As Boolean
        Try
            Dim fechaYyyymmdd As String = CDate(fechaIniSelec).ToString("yyyyMMdd")
            Dim sql As String = $"SELECT 
                                R.FECHA_RECEPCION,
                                T.DESCRIPCION_TRAMITE,
                                R.NUMERO_IDENTIFICACION,
                                R.NO_RADICACION
                            FROM {databaseo}..RADICACIONES R
                            LEFT JOIN {databaseo}..TRAMITES T ON R.TRAMITE = T.TRAMITE
                            WHERE R.FECHA_RECEPCION = '{fechaIniSelec}' AND R.NIT = '{nit}'"


            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No hay registros para exportar.")
                Return False
            End If


            If Not ds.Tables(0).Columns.Contains("RUTA_PDF") Then ds.Tables(0).Columns.Add("RUTA_PDF", GetType(String))
            If Not ds.Tables(0).Columns.Contains("NOMBRE_PDF") Then ds.Tables(0).Columns.Add("NOMBRE_PDF", GetType(String))

            For Each row As DataRow In ds.Tables(0).Rows
                Dim numeroIdent As String = row("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim noRadicacion As String = row("NO_RADICACION").ToString().Trim()
                Dim nombrePDF As String = $"{numeroIdent}_{noRadicacion}_{fechaYyyymmdd}.pdf"
                row("RUTA_PDF") = $"rutaServidorHusi/{nombrePDF}"
                row("NOMBRE_PDF") = nombrePDF
            Next
            Dim wb As New ClosedXML.Excel.XLWorkbook()
            Dim ws = wb.Worksheets.Add("csv_pdfs_husi")
            Dim currentRow As Integer = 1
            For Each row As DataRow In ds.Tables(0).Rows
                For colIndex As Integer = 0 To ds.Tables(0).Columns.Count - 1
                    ws.Cell(currentRow, colIndex + 1).Value = row(colIndex).ToString()
                Next
                currentRow += 1
            Next
            Dim fileName = $"csv_pdfs_husi.xlsx"
            Dim filePath = HttpContext.Current.Server.MapPath("~/TempExcel/" & fileName)
            Dim carpetaTemporal = Path.GetDirectoryName(filePath)
            If Not Directory.Exists(carpetaTemporal) Then Directory.CreateDirectory(carpetaTemporal)
            wb.SaveAs(filePath)
            HttpContext.Current.Response.Clear()
            HttpContext.Current.Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            HttpContext.Current.Response.AppendHeader("Content-Disposition", $"attachment; filename={fileName}")
            HttpContext.Current.Response.TransmitFile(filePath)
            HttpContext.Current.Response.Flush()
            HttpContext.Current.ApplicationInstance.CompleteRequest()
            Return True
        Catch ex As Exception
            reportarError("Error al generar Excel: " & ex.Message)
            Return False
        End Try
    End Function
    Private Function ObtenerRutaBaseLocal() As String
        Dim fechaActual As String = DateTime.Now.ToString("yyyyMMdd")
        Dim carpetaDescargas As String = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads")
        Dim rutaBaseLocal As String = Path.Combine(carpetaDescargas, fechaActual, "HUSI")
        If Not Directory.Exists(rutaBaseLocal) Then
            Directory.CreateDirectory(rutaBaseLocal)
        End If

        Return rutaBaseLocal
    End Function

    Private Function ProcesarFila(row As GridViewRow, nit As String, rutaBaseLocal As String, ByRef errores As List(Of String), fechaIniSelec As String) As Boolean
        Const shareName As String = "soportes"

        Try
            ' Obtener número de identificación desde la fila
            Dim txtNumeroIdentificacion As TextBox = TryCast(row.FindControl("txtNumeroIdentificacion"), TextBox)
            Dim numeroIdent As String = If(txtNumeroIdentificacion IsNot Nothing, txtNumeroIdentificacion.Text.Trim(), "")

            Dim fechaYyyymmdd As String = CDate(fechaIniSelec).ToString("yyyyMMdd")

            ' Obtener número de radicación desde DataKeys
            Dim numRadicacion As String = ""
            If GridView1.DataKeys IsNot Nothing AndAlso row.RowIndex < GridView1.DataKeys.Count Then
                numRadicacion = GridView1.DataKeys(row.RowIndex)("NUM_RADICACION_WEB").ToString().Trim()
            End If

            If String.IsNullOrWhiteSpace(numRadicacion) OrElse String.IsNullOrWhiteSpace(numeroIdent) Then
                errores.Add($"Fila {row.RowIndex + 1}: Faltan datos.")
                Return False
            End If

            ' Conexión a Azure File Share
            Dim remoteDir As String = $"pruebaFormDos/{nit}/{numeroIdent}/{numRadicacion}"
            Dim share = New ShareClient(AZURE_CONNECTION_STRING, shareName)
            Dim dirClient As ShareDirectoryClient = share.GetDirectoryClient(remoteDir)

            If Not dirClient.Exists().Value Then
                errores.Add($"No existe carpeta en Azure: {remoteDir}")
                Return False
            End If

            ' Descargar y desbloquear PDFs
            Dim pdfStreams As New List(Of MemoryStream)
            For Each item As ShareFileItem In dirClient.GetFilesAndDirectories()
                If Not item.IsDirectory AndAlso item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                    Dim fileClient = dirClient.GetFileClient(item.Name)
                    Try
                        Using tmp As New MemoryStream()
                            Dim download = fileClient.Download()
                            Using stream As Stream = download.Value.Content
                                stream.CopyTo(tmp)
                            End Using
                            tmp.Position = 0

                            ' Desbloquear PDF si tiene contraseña
                            Dim pdfBytes As Byte() = tmp.ToArray()
                            Dim unlockedBytes As Byte()
                            Try
                                unlockedBytes = DesbloquearPdfConPassword(pdfBytes, numeroIdent)
                            Catch
                                unlockedBytes = pdfBytes ' Si falla, usar PDF tal cual
                            End Try

                            pdfStreams.Add(New MemoryStream(unlockedBytes))
                        End Using
                    Catch ex As Exception
                        errores.Add($"Error al descargar {item.Name} en {remoteDir}: {ex.Message}")
                    End Try
                End If
            Next

            If pdfStreams.Count = 0 Then
                errores.Add($"No hay PDFs en {remoteDir}")
                Return False
            End If

            ' Unir PDFs desbloqueados con iText7
            Dim rutaPDF As String = Path.Combine(rutaBaseLocal, $"{numeroIdent}_{numRadicacion}_{fechaYyyymmdd}.pdf")
            Using msOutput As New FileStream(rutaPDF, FileMode.Create, FileAccess.Write)
                Using pdfWriter As New iText.Kernel.Pdf.PdfWriter(msOutput)
                    Using mergedDoc As New iText.Kernel.Pdf.PdfDocument(pdfWriter)
                        Dim pdfMerger As New iText.Kernel.Utils.PdfMerger(mergedDoc)
                        For Each msStream In pdfStreams
                            msStream.Position = 0
                            Dim readerProps As New iText.Kernel.Pdf.ReaderProperties()
                            Dim pdfReader As iText.Kernel.Pdf.PdfReader

                            Try
                                readerProps.SetPassword(System.Text.Encoding.UTF8.GetBytes(numeroIdent))
                                pdfReader = New iText.Kernel.Pdf.PdfReader(msStream, readerProps)
                            Catch
                                pdfReader = New iText.Kernel.Pdf.PdfReader(msStream)
                            End Try

                            Using pdfDoc As New iText.Kernel.Pdf.PdfDocument(pdfReader)
                                pdfMerger.Merge(pdfDoc, 1, pdfDoc.GetNumberOfPages())
                            End Using
                        Next
                    End Using
                End Using
            End Using

            Return True

        Catch ex As Exception
            errores.Add($"Error al procesar fila {row.RowIndex + 1}: {ex.Message}")
            Return False
        End Try
    End Function

    Private Function CrearTablaTemporal() As DataTable
        Dim dt As New DataTable()
        dt.Columns.Add("NUM_RADICACION_WEB")
        dt.Columns.Add("NIT")
        dt.Columns.Add("OBSERVACION")
        dt.Columns.Add("NUMERO_IDENTIFICACION")
        dt.Columns.Add("FECHA_RECEP_EMPRESA")
        dt.Columns.Add("FECHA_INICIA_INCAP")
        dt.Columns.Add("FECHA_FINAL_INCAP")
        dt.Columns.Add("DIAS_INCAPACIDAD")
        dt.Columns.Add("FECHA_FF")
        dt.Columns.Add("DIAGNOSTICO")
        dt.Columns.Add("CODEPS")
        dt.Columns.Add("FECHA_CAUSACION")
        dt.Columns.Add("ORIGEN_ENFERMEDAD")
        dt.Columns.Add("TIPO_CONTINGENCIA")
        dt.Columns.Add("TIPO_ATENCION")
        dt.Columns.Add("TRAMITE")
        dt.Columns.Add("TOTAL_DOC_ENTREGADOS")
        dt.Columns.Add("DOCUMENTO_ANEXO")
        dt.Columns.Add("OBSERVACIONES_DOCS")
        dt.Columns.Add("FEC_RADICACION_SIST")
        dt.Columns.Add("DOC_INCAP_MEDICA")
        dt.Columns.Add("DOC_RESUMEN_ATENCION")
        dt.Columns.Add("DOC_FOTO_CEDULA")
        dt.Columns.Add("DOC_REG_CIV_NACIMIENTO")
        dt.Columns.Add("DOC_FURIPS")
        dt.Columns.Add("DOC_INCAP_MEDICA_MADRE")
        dt.Columns.Add("TIPLOT")
        dt.Columns.Add("CAUDEV")
        dt.Columns.Add("FLGREL")
        dt.Columns.Add("TXTMEDRM")
        Return dt
    End Function
    Protected Sub btnAgregarFila_Click(sender As Object, e As EventArgs)
        Try
            If GridView1.FooterRow Is Nothing Then
                reportarError("No se puede agregar fila: el GridView no tiene FooterRow.")
                Return
            End If
            Dim dt As DataTable = TryCast(Session("dtDatos"), DataTable)
            If dt Is Nothing Then
                dt = CrearTablaTemporal()
            End If
            Dim f As DataRow = dt.NewRow()
            Dim foot As GridViewRow = GridView1.FooterRow
            Dim GetVal As Func(Of String, String) = Function(id)
                                                        Dim tb = TryCast(foot.FindControl(id), TextBox)
                                                        If tb IsNot Nothing Then Return tb.Text.Trim() Else Return ""
                                                    End Function
            f("NUM_RADICACION_WEB") = GetVal("txtNUMRADICACIONWEBFooter")
            f("NIT") = GetVal("txtNITFooter")
            f("OBSERVACION") = GetVal("txtOBSERVACIONFooter")
            f("NUMERO_IDENTIFICACION") = GetVal("txtNumeroIdentificacionFooter")
            f("FECHA_RECEP_EMPRESA") = GetVal("txtFechaRecepFooter")
            f("FECHA_INICIA_INCAP") = GetVal("txtFechaIniFooter")
            f("FECHA_FINAL_INCAP") = GetVal("txtFechaFinFooter")
            f("DIAS_INCAPACIDAD") = GetVal("txtDiasIncapFooter")
            f("FECHA_FF") = GetVal("txtFechaFFFooter")
            f("DIAGNOSTICO") = GetVal("txtDiagnosticoFooter")
            f("CODEPS") = GetVal("txtCodepsFooter")
            f("FECHA_CAUSACION") = GetVal("txtFechaCausacionFooter")
            f("ORIGEN_ENFERMEDAD") = GetVal("txtOrigenFooter")
            f("TIPO_CONTINGENCIA") = GetVal("txtTipoContingenciaFooter")
            f("TIPO_ATENCION") = GetVal("txtTipoAtencionFooter")
            f("TRAMITE") = GetVal("txtTRAMITEFooter")
            f("TOTAL_DOC_ENTREGADOS") = GetVal("txtTotalDocFooter")
            f("DOCUMENTO_ANEXO") = GetVal("txtDocumentoAnexoFooter")
            f("OBSERVACIONES_DOCS") = GetVal("txtObservacionesDocsFooter")
            f("FEC_RADICACION_SIST") = GetVal("txtFecRadicSFooter")
            f("DOC_INCAP_MEDICA") = GetVal("txtDocIncapFooter")
            f("DOC_RESUMEN_ATENCION") = GetVal("txtDocResumenFooter")
            f("DOC_FOTO_CEDULA") = GetVal("txtDocCedulaFooter")
            f("DOC_REG_CIV_NACIMIENTO") = GetVal("txtRegCivFooter")
            f("DOC_FURIPS") = GetVal("txtFuripsFooter")
            f("DOC_INCAP_MEDICA_MADRE") = GetVal("txtDocIncMadFooter")
            f("TIPLOT") = GetVal("txtTIPLOTFooter")
            f("CAUDEV") = GetVal("txtCAUDEVFooter")
            f("FLGREL") = GetVal("txtFLGRELFooter")
            f("TXTMEDRM") = GetVal("txtTXTMEDRMFooter")
            dt.Rows.Add(f)
            Session("dtDatos") = dt
            GridView1.DataSource = dt
            GridView1.DataBind()
        Catch ex As Exception
            reportarError("Error al agregar fila: " & ex.Message)
        End Try
    End Sub
    Protected Sub GridView1_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            GridView1.PageIndex = e.NewPageIndex
            btnDescargarBD_Click(Nothing, Nothing)
        Catch ex As Exception
            reportarError("Error al cambiar de página: " & ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones empleado"
    Private Sub descargarPdfs()
        Try
        Catch ex As Exception
        End Try
    End Sub
#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim contenedor As System.Web.UI.Control = Me.FindControl("ContentPlaceHolder2")
            If contenedor IsNot Nothing Then
                For Each ctrl As System.Web.UI.Control In contenedor.Controls
                    OcultarControlesRecursivo(ctrl)
                Next
            End If
        Catch ex As Exception
            reportarError("Error general: " & ex.Message)
        End Try
    End Sub
    Private Sub OcultarControlesRecursivo(ctrl As System.Web.UI.Control)
        Try
            If ctrl IsNot Nothing Then
                Dim id As String = If(ctrl.ID, "").ToLower()
                Dim ocultar As Boolean = id.StartsWith("lbl") OrElse
                                   id.StartsWith("txt") OrElse
                                   id.StartsWith("img") OrElse
                                   id.StartsWith("tbl") OrElse
                                   id.StartsWith("btn") OrElse
                                   id.StartsWith("ddl") OrElse
                                   id.StartsWith("gv") OrElse
                                   id.StartsWith("mvi") OrElse
                                   id.StartsWith("check") OrElse
                                   id.StartsWith("scroll")

                If ocultar AndAlso TypeOf ctrl Is WebControl Then
                    CType(ctrl, WebControl).Visible = False
                End If
                For Each child As System.Web.UI.Control In ctrl.Controls
                    OcultarControlesRecursivo(child)
                Next
            End If
        Catch ex As Exception
            reportarError("Error en control '" & ctrl.ID & "': " & ex.Message)
        End Try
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