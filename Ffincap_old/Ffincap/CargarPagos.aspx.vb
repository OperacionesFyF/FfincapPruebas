Imports System.Data.OleDb
Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports Microsoft.VisualBasic.FileIO
Imports ClosedXML.Excel
Imports System.Text.RegularExpressions
Public Class CargarPagos
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim azureFile As New AzureFile
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                LlenarEPS()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            If String.IsNullOrWhiteSpace(ddlEPS.SelectedValue) Then
                reportarError("Debe seleccionar una EPS.")
                Exit Sub
            End If
            If ddlEPS.SelectedItem.Text.Trim().ToUpper() = "ALIANSALUD" Then
                CargarArchivoAliansalud()
            Else
                CargarArchivo()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnResultado_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnResultado.Click
        Try
            Response.Redirect("~/ListadoCargaPagos.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Function ParseFechaSeguro(cell As IXLCell) As DateTime?
        Try
            If cell.IsEmpty() Then Return Nothing
            If cell.DataType = XLDataType.DateTime Then
                Return cell.GetDateTime().Date
            End If
            If cell.DataType = XLDataType.Number Then
                Return DateTime.FromOADate(cell.GetDouble()).Date
            End If
            Dim valor As String = cell.GetString().Trim()
            If String.IsNullOrWhiteSpace(valor) Then Return Nothing
            Dim fecha As DateTime
            If DateTime.TryParse(valor, New Globalization.CultureInfo("es-CO"), Globalization.DateTimeStyles.None, fecha) Then
                If fecha.Year = 1900 Then Return Nothing
                Return fecha.Date
            End If
            Return Nothing
        Catch
            Return Nothing
        End Try
    End Function
    Private Sub CargarArchivoAliansalud()
        Try
            errorArchIncor.Visible = False
            errorArchFalta.Visible = False
            If Not FileUploader.HasFile Then
                errorArchFalta.Visible = True
                Return
            End If
            Dim extension As String = Path.GetExtension(FileUploader.FileName).ToLower()
            If extension <> ".xls" AndAlso extension <> ".xlsx" Then
                errorArchIncor.Visible = True
                Return
            End If
            Dim usuario As String = Session("usuario")
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then Directory.CreateDirectory(uploadFolderPath)
            Dim excelFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim excelFilePath As String = Path.Combine(uploadFolderPath, excelFileName)
            FileUploader.SaveAs(excelFilePath)
            sql = $"DELETE FROM {database}..PAGOS_RESULTADO_CARGA WHERE USUARIO_CARGA = '{usuario}'"
            cls.Ejecutar(sql)
            Dim totalLeidos As Integer = 0
            Dim exitosos As Integer = 0
            Dim errores As String = ""
            Dim fechaActual As Date = Date.Now
            Dim inserts As New Text.StringBuilder()
            sql = $"SELECT NUMERO_IDENTIFICACION, CONVERT(date, FECHA_INICIO_INCAPACIDAD) AS FECINI,
                       CONVERT(date, FECHA_FIN_INCAPACIDAD) AS FECFIN,
                       NUMRAD, ESTADO_INCAPACIDAD, NO_RADICACION, TIPO_CONTINGENCIA, VALINC
                FROM {database}..RADICACIONES
                WHERE NIT = '860007335'
                AND ESTADO_INCAPACIDAD NOT IN ('8','6')"
            Dim dsRad As DataSet = cls.CrearDS(sql)
            Dim dictRad As New Dictionary(Of String, DataRow)(StringComparer.OrdinalIgnoreCase)
            For Each row As DataRow In dsRad.Tables(0).Rows
                Dim key As String = $"{row("NUMERO_IDENTIFICACION")}_{CDate(row("FECINI")).ToString("yyyyMMdd")}_{CDate(row("FECFIN")).ToString("yyyyMMdd")}"
                If Not dictRad.ContainsKey(key) Then
                    dictRad.Add(key, row)
                End If
            Next
            Using wb = New XLWorkbook(excelFilePath)
                Dim ws = wb.Worksheet(1)
                Dim lastRow As Integer = ws.LastRowUsed().RowNumber()

                For i As Integer = 11 To lastRow
                    Try
                        Dim numeroId As String = Regex.Replace(ws.Cell(i, 1).GetValue(Of String).Trim(), "[^\d]", "")
                        If String.IsNullOrWhiteSpace(numeroId) Then Continue For

                        Dim fecIniDate As DateTime? = ParseFechaSeguro(ws.Cell(i, 7))
                        Dim fecFinDate As DateTime? = ParseFechaSeguro(ws.Cell(i, 8))

                        Dim fecIniStr As String = If(fecIniDate.HasValue, fecIniDate.Value.ToString("yyyy-MM-dd"), Nothing)
                        Dim fecFinStr As String = If(fecFinDate.HasValue, fecFinDate.Value.ToString("yyyy-MM-dd"), Nothing)

                        Dim fecIni As String = If(String.IsNullOrEmpty(fecIniStr), "", DateTime.Parse(fecIniStr).ToString("yyyyMMdd"))
                        Dim fecFin As String = If(String.IsNullOrEmpty(fecFinStr), "", DateTime.Parse(fecFinStr).ToString("yyyyMMdd"))

                        Dim Noautorizador As String = ws.Cell(i, 2).GetValue(Of String).Trim()
                        Dim diasReconocidos As Integer = ws.Cell(i, 23).GetValue(Of Integer)
                        Dim valorPagado As Decimal = ws.Cell(i, 26).GetValue(Of Decimal)
                        Dim fechaPagoCobro As DateTime? = ParseFechaSeguro(ws.Cell(i, 30))
                        Dim observaciones As String = "EPS"
                        Dim rcNoComprobante As String = If(String.IsNullOrEmpty(fechaPagoCobro), "ALIAN" & Now.ToString("yyyyMMdd"), "ALIAN" & DateTime.Parse(fechaPagoCobro).ToString("yyyyMMdd"))
                        Dim key As String = $"{numeroId}_{fecIni}_{fecFin}"
                        Dim estadoIncap As String = ""
                        Dim numeroRadicado As String = "No encontrado"
                        Dim tipoConting As String = "No encontrado"
                        Dim valorIncap As String = "0"
                        If dictRad.ContainsKey(key) Then
                            Dim row = dictRad(key)
                            estadoIncap = row("ESTADO_INCAPACIDAD").ToString()
                            numeroRadicado = row("NO_RADICACION").ToString()
                            tipoConting = row("TIPO_CONTINGENCIA").ToString()
                            valorIncap = row("VALINC").ToString().Trim()
                        End If
                        Dim estadoIncapacidad As String = DeterminarEstadoIncapacidad(If(dictRad.ContainsKey(key), 1, 0), estadoIncap, tipoConting, valorIncap)
                        inserts.AppendLine($"INSERT INTO {database}..PAGOS_RESULTADO_CARGA 
                        (NUMERO_IDENTIFICACION, FECHA_INICIO, FECHA_FIN, DIAS_RECONOCIDOS, VALOR_PAGADO, FECHA_COBRO, FECHA_PAGO, 
                         OBSERVACION_EPS_ARL, RC_NO_COMPROBANTE_PAGO, FECUSUARIOCARGA, USUARIO_CARGA, NO_RADICACION, ESTADO_CARGA, NIT, NO_AUTORIZADOR) 
                        VALUES ('{numeroId}',
                         {If(String.IsNullOrEmpty(fecIniStr), "NULL", $"'{DateTime.Parse(fecIniStr):yyyy-MM-dd}'")},
                         {If(String.IsNullOrEmpty(fecFinStr), "NULL", $"'{DateTime.Parse(fecFinStr):yyyy-MM-dd}'")},
                         '{diasReconocidos}','{valorPagado}', 
                         {If(String.IsNullOrEmpty(fechaPagoCobro), "NULL", $"'{DateTime.Parse(fechaPagoCobro):yyyy-MM-dd}'")},
                         {If(String.IsNullOrEmpty(fechaPagoCobro), "NULL", $"'{DateTime.Parse(fechaPagoCobro):yyyy-MM-dd}'")},
                         '{observaciones}','{rcNoComprobante}','{fechaActual:yyyy-MM-dd}','{usuario}','{numeroRadicado}','{estadoIncapacidad}','860007335','{Noautorizador}')")
                        exitosos += 1
                        totalLeidos += 1
                        If exitosos Mod 500 = 0 Then
                            cls.Ejecutar(inserts.ToString())
                            inserts.Clear()
                        End If
                    Catch ex As Exception
                        errores &= $"Fila {i}: {ex.Message} | "
                        totalLeidos += 1
                    End Try
                Next
            End Using
            If inserts.Length > 0 Then
                cls.Ejecutar(inserts.ToString())
            End If
            File.Delete(excelFilePath)
            If exitosos = 0 Then
                reportarAdvertencia("No se cargaron registros. Verifique el archivo.")
            Else
                ocultarProcesamientoOk()
                reportarExito($"Archivo: {FileUploader.FileName} cargado exitosamente.")
                Me.txtTotalLeidos.Text = totalLeidos
                Me.txtNumCargaExitosa.Text = exitosos
                Me.txtNumCargaError.Text = totalLeidos - exitosos
                Me.txtNumPagCargaError.Text = errores
                Me.lblTotalLeidos.Visible = True
                Me.lblNumCargaExitosa.Visible = True
                Me.lblNumCargaError.Visible = True
                Me.lblNumPagCargaError.Visible = True
                Me.txtTotalLeidos.Visible = True
                Me.txtNumCargaExitosa.Visible = True
                Me.txtNumCargaError.Visible = True
                Me.txtNumPagCargaError.Visible = True
                Me.btnResultado.Visible = True
            End If

        Catch ex As Exception
            reportarError("Error al cargar archivo Aliansalud: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarArchivo()
        Try
            If Not FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Return
            End If
            Dim usuario As String = Session("usuario")
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then
                Directory.CreateDirectory(uploadFolderPath)
            End If
            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            Dim fechaActual As Date = Date.Now
            sql = $"DELETE FROM {database}..PAGOS_RESULTADO_CARGA WHERE USUARIO_CARGA = '{usuario}'"
            ds = cls.CrearDS(sql)
            FileUploader.SaveAs(csvFilePath)
            Dim totalPagLeidos As Integer = 0
            Dim pagCargaExitosos As Integer = 0
            Dim pagNoCargos As Integer = 0
            Dim pagosNoCargos As String = ""
            Dim existioDato As Boolean = False
            Using parser As New TextFieldParser(csvFilePath, System.Text.Encoding.UTF8)
                parser.TextFieldType = FieldType.Delimited
                parser.SetDelimiters(";"c)
                parser.HasFieldsEnclosedInQuotes = True
                Dim encabezadoLeido As Boolean = False
                While Not parser.EndOfData
                    Dim dataParts As String() = parser.ReadFields()
                    If Not encabezadoLeido Then
                        encabezadoLeido = True
                        Continue While
                    End If
                    If dataParts.Length < 11 Then Continue While
                    totalPagLeidos += 1
                    Dim fecIni As String = ParseFecha(dataParts(2))
                    Dim fecFin As String = ParseFecha(dataParts(3))
                    Dim FechaCobro As String = ParseFecha(dataParts(7))
                    Dim FechaPago As String = ParseFecha(dataParts(10))
                    If String.IsNullOrWhiteSpace(fecIni) OrElse String.IsNullOrWhiteSpace(fecFin) Then
                        Continue While
                    End If
                    sql = $"SELECT COUNT(*) AS CANTIDAD FROM {database}..RADICACIONES WHERE " &
                      $"NUMERO_IDENTIFICACION = '{dataParts(1).Trim()}' AND NIT = '{dataParts(0).Trim()}' AND " &
                      $"FECHA_INICIO_INCAPACIDAD = '{fecIni}' AND FECHA_FIN_INCAPACIDAD = '{fecFin}' " &
                      $"AND ESTADO_INCAPACIDAD NOT IN ('8') "
                    ds = cls.CrearDS(sql)
                    Dim incapacidades As Integer = CInt(ds.Tables(0).Rows(0)("CANTIDAD"))
                    Dim numRad As Integer = 0
                    Dim estadoIncap As String = ""
                    Dim numeroRadicado As String = "No encontrado"
                    Dim tipoConting As String = "No encontrado"
                    Dim valorIncap As String = "0"
                    If incapacidades > 0 Then
                        sql = $"SELECT NUMRAD, ESTADO_INCAPACIDAD, NO_RADICACION, TIPO_CONTINGENCIA, VALINC FROM {database}..RADICACIONES WHERE " &
                          $"NUMERO_IDENTIFICACION = '{dataParts(1).Trim()}' AND NIT = '{dataParts(0).Trim()}' AND " &
                          $"FECHA_INICIO_INCAPACIDAD = '{fecIni}' AND FECHA_FIN_INCAPACIDAD = '{fecFin}' " &
                          $"AND ESTADO_INCAPACIDAD NOT IN ('8','6')"
                        ds = cls.CrearDS(sql)
                        If ds.Tables(0).Rows.Count > 0 Then
                            With ds.Tables(0).Rows(0)
                                numRad = CInt(.Item("NUMRAD"))
                                estadoIncap = .Item("ESTADO_INCAPACIDAD").ToString()
                                numeroRadicado = .Item("NO_RADICACION").ToString()
                                tipoConting = .Item("TIPO_CONTINGENCIA").ToString()
                                valorIncap = .Item("VALINC").ToString().Trim()
                            End With
                        End If
                    End If
                    Dim estadoIncapacidad As String = DeterminarEstadoIncapacidad(incapacidades, estadoIncap, tipoConting, valorIncap)
                    Try
                        Dim insertSQL As String = $"INSERT INTO {database}..PAGOS_RESULTADO_CARGA " &
                        $"(NIT, NUMERO_IDENTIFICACION, FECHA_INICIO, FECHA_FIN, OBSERVACION_EPS_ARL, DIAS_RECONOCIDOS, NO_AUTORIZADOR, FECHA_COBRO, VALOR_PAGADO, RC_NO_COMPROBANTE_PAGO, FECHA_PAGO, ESTADO_CARGA, FECUSUARIOCARGA, USUARIO_CARGA, NO_RADICACION) " &
                        $"VALUES ('{dataParts(0).Trim()}','{dataParts(1).Trim()}','{fecIni}','{fecFin}','{dataParts(4).Trim()}','{dataParts(5).Trim()}','{dataParts(6).Trim()}'," &
                        $"'{FechaCobro}','{dataParts(8).Trim()}','{dataParts(9).Trim()}','{FechaPago}','{estadoIncapacidad}'," &
                        $"'{fechaActual:yyyy-MM-dd}','{usuario}','{numeroRadicado}')"
                        cls.Ejecutar(insertSQL)
                        pagCargaExitosos += 1
                        existioDato = True
                    Catch ex As Exception
                        pagNoCargos += 1
                        If pagosNoCargos <> "" Then pagosNoCargos &= " | "
                        pagosNoCargos &= $"{dataParts(1).Trim()}, {fecIni}, {fecFin}"
                    End Try
                End While
            End Using
            File.Delete(csvFilePath)
            If Not existioDato Then
                reportarAdvertencia("Deben existir datos en el archivo a cargar.")
            Else
                ocultarProcesamientoOk()
                reportarExito($"Archivo: {FileUploader.FileName} fue cargado exitosamente.")
                Me.txtTotalLeidos.Text = totalPagLeidos
                Me.txtNumCargaExitosa.Text = pagCargaExitosos
                Me.txtNumCargaError.Text = pagNoCargos
                Me.txtNumPagCargaError.Text = pagosNoCargos
                Me.lblTotalLeidos.Visible = True
                Me.lblNumCargaExitosa.Visible = True
                Me.lblNumCargaError.Visible = True
                Me.lblNumPagCargaError.Visible = True
                Me.txtTotalLeidos.Visible = True
                Me.txtNumCargaExitosa.Visible = True
                Me.txtNumCargaError.Visible = True
                Me.txtNumPagCargaError.Visible = True
                Me.btnResultado.Visible = True
            End If
        Catch ex As Exception
            reportarError("Error al cargar archivo: " & ex.Message)
        End Try
    End Sub
    Private Function ParseFecha(fechaStr As String) As String
        If String.IsNullOrWhiteSpace(fechaStr) Then
            Return String.Empty
        End If
        Dim fecha As DateTime
        If DateTime.TryParse(fechaStr.Trim(), CultureInfo.InvariantCulture, DateTimeStyles.None, fecha) Then
            Return fecha.ToString("yyyy-MM-dd")
        End If
        Return String.Empty
    End Function
    Private Function DeterminarEstadoIncapacidad(incap As Integer, estado As String, tipo As String, valor As String) As String
        If incap <= 0 Then Return "No existe incap"
        If Not {"2", "11", "12", "3"}.Contains(estado) Then Return "Estado no admitido"
        If tipo = "5" AndAlso {"0", "1"}.Contains(valor) Then Return "LMA SIN VL"
        Return "Ok"
    End Function
    Private Sub LlenarEPS()
        Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
        Dim query As String = "SELECT EPS, Nombre_EPS FROM EPSS WHERE Nombre_EPS IS NOT NULL ORDER BY Nombre_EPS ASC"
        Using con As New SqlConnection(connectionString)
            Using cmd As New SqlCommand(query, con)
                con.Open()
                Dim dt As New DataTable()
                dt.Load(cmd.ExecuteReader())

                ddlEPS.DataSource = dt
                ddlEPS.DataTextField = "Nombre_EPS"
                ddlEPS.DataValueField = "EPS"
                ddlEPS.DataBind()
            End Using
        End Using
        ddlEPS.Items.Insert(0, New ListItem("--Seleccione EPS--", "0"))
    End Sub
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
    'Sub RegistrarLog(ByRef pi_sAccion As String, ByRef pi_sDetalle As String, ByRef pi_sUsuario As String, ByRef pi_sFecha As String)
    '    Try
    '        sqlLog = "INSERT INTO CONTROLPRESUPUESTAL..LOGCAMBIOS " &
    '                " VALUES ('" & pi_sAccion & "','" & pi_sDetalle.Replace("'", "*") & "---" & pi_sUsuario & "---" & pi_sFecha & "')"
    '        cls.Ejecutar(sqlLog)
    '    Catch ex As Exception
    '        Throw New Exception(ex.Message)
    '    End Try
    'End Sub
#End Region
End Class