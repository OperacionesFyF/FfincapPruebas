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
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
#End Region

#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Not IsPostBack Then
                CargarEPS()
            End If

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
            CargarArchivo()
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

#Region "Validaciones"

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

    Private Sub CargarEPS()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT UPPER(NOMBRE_EPS) AS NOMBRE_EPS FROM EPSS ORDER BY NOMBRE_EPS"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEPS.DataSource = reader
                ddlEPS.DataTextField = "NOMBRE_EPS"
                ddlEPS.DataValueField = "NOMBRE_EPS"
                ddlEPS.DataBind()
                reader.Close()
            End Using
            ddlEPS.Items.Insert(0, New ListItem("--Seleccionar EPS--", ""))
        Catch ex As Exception
            reportarError("Error al cargar EPS: " & ex.Message)
        End Try
    End Sub

    Private Function ObtenerInicialesEPS(entidad As String) As String
        Dim iniciales As String = ""
        Select Case entidad.ToUpper()
            Case "ALIANSALUD"
                iniciales = "ALIAN"
            Case "COMPENSAR"
                iniciales = "COMP"
            Case "SANITAS"
                iniciales = "SANIT"
            Case "EPS SURA"
                iniciales = "SURA"
            Case "FAMISANAR"
                iniciales = "FAMI"
            Case "NUEVA EPS"
                iniciales = "NUEVA"
            Case "SALUD TOTAL"
                iniciales = "SALUDT"
            Case Else
                iniciales = entidad.Substring(0, Math.Min(5, entidad.Length)).Replace(" ", "")
        End Select
        Return iniciales
    End Function

    Private Sub CargarArchivo()
        Try
            If String.IsNullOrWhiteSpace(ddlEPS.SelectedValue) Then
                reportarError("Debe seleccionar una EPS.")
                Return
            End If
            Dim extension As String = Path.GetExtension(FileUploader.FileName).ToLower()
            If extension <> ".csv" Then
                reportarError("Este proceso solo permite archivos CSV.")
                Return
            End If

            If Not FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Return
            End If
            Dim usuario As String = Session("usuario")
            Dim epsSeleccionada As String = ddlEPS.SelectedValue.Trim()
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then
                Directory.CreateDirectory(uploadFolderPath)
            End If
            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)
            Dim datosJSON As New List(Of Object)
            Using parser As New TextFieldParser(csvFilePath, System.Text.Encoding.UTF8)
                parser.TrimWhiteSpace = True
                parser.TextFieldType = FieldType.Delimited
                parser.SetDelimiters(";"c)
                parser.HasFieldsEnclosedInQuotes = True
                Dim encabezadoLeido As Boolean = False
                While Not parser.EndOfData
                    Dim dataParts As String()
                    Try
                        dataParts = parser.ReadFields()
                    Catch ex As MalformedLineException
                        Continue While
                    End Try
                    If Not encabezadoLeido Then
                        encabezadoLeido = True
                        Continue While
                    End If
                    If dataParts.Length < 11 Then Continue While
                    Dim fecIni As String = ParseFecha(dataParts(2))
                    Dim fecFin As String = ParseFecha(dataParts(3))
                    Dim fechaCobro As String = ParseFecha(dataParts(7))
                    Dim fechaPago As String = ParseFecha(dataParts(10))
                    Dim noComprobantePago As String = ""
                    If Not String.IsNullOrWhiteSpace(fechaPago) Then
                        Dim iniciales As String = ObtenerInicialesEPS(epsSeleccionada)
                        Dim fechaPagoDate As DateTime
                        If DateTime.TryParse(fechaPago, fechaPagoDate) Then
                            Dim fechaFormateada As String = fechaPagoDate.ToString("yyyyMMdd")
                            noComprobantePago = iniciales & fechaFormateada
                        End If
                    End If
                    datosJSON.Add(New With {
                        .NIT = dataParts(0).Trim(),
                        .NumeroIdentificacion = dataParts(1).Trim(),
                        .FechaInicio = fecIni,
                        .FechaFin = fecFin,
                        .ObservacionEPS = dataParts(4).Trim(),
                        .DiasReconocidos = dataParts(5).Trim(),
                        .NroIncapacidad = dataParts(6).Trim(),
                        .FechaCobro = fechaCobro,
                        .ValorPagado = dataParts(8).Trim(),
                        .NoComprobantePago = noComprobantePago,
                        .FechaPago = fechaPago
                    })
                End While
            End Using
            File.Delete(csvFilePath)
            If datosJSON.Count = 0 Then
                reportarAdvertencia("Deben existir datos en el archivo a cargar.")
                Return
            End If
            Dim jsonSerializer As New System.Web.Script.Serialization.JavaScriptSerializer()
            Dim jsonString As String = jsonSerializer.Serialize(datosJSON)
            Dim parametros As New List(Of SqlParameter)
            parametros.Add(New SqlParameter("@Usuario", SqlDbType.VarChar, 100) With {.Value = usuario})
            parametros.Add(New SqlParameter("@FechaActual", SqlDbType.DateTime) With {.Value = Date.Now})
            parametros.Add(New SqlParameter("@DatosCSV", SqlDbType.NVarChar, -1) With {.Value = jsonString})
            parametros.Add(New SqlParameter("@EPS", SqlDbType.VarChar, 100) With {.Value = epsSeleccionada})
            Dim ds As DataSet = cls.EjecutarSPConResultado("sp_ProcesarCargaPagos", parametros)
            If ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = ds.Tables(0).Rows(0)
                Dim totalLeidos As Integer = CInt(row("TotalLeidos"))
                Dim cargaExitosos As Integer = CInt(row("CargaExitosos"))
                Dim noCargados As Integer = CInt(row("NoCargados"))
                Dim pagosNoCargados As String = row("PagosNoCargados").ToString()
                Dim existioDato As Boolean = CBool(row("ExistioDato"))
                If existioDato Then
                    ocultarProcesamientoOk()
                    reportarExito($"Archivo: {FileUploader.FileName} fue cargado exitosamente para la EPS: {epsSeleccionada}.")
                    Me.txtTotalLeidos.Text = totalLeidos.ToString()
                    Me.txtNumCargaExitosa.Text = cargaExitosos.ToString()
                    Me.txtNumCargaError.Text = noCargados.ToString()
                    Me.txtNumPagCargaError.Text = pagosNoCargados
                    Me.lblTotalLeidos.Visible = True
                    Me.lblNumCargaExitosa.Visible = True
                    Me.lblNumCargaError.Visible = True
                    Me.lblNumPagCargaError.Visible = True
                    Me.txtTotalLeidos.Visible = True
                    Me.txtNumCargaExitosa.Visible = True
                    Me.txtNumCargaError.Visible = True
                    Me.txtNumPagCargaError.Visible = True
                    Me.btnResultado.Visible = True
                Else
                    reportarAdvertencia("No se procesaron datos del archivo.")
                End If
            Else
                reportarError("No se obtuvieron resultados del procedimiento almacenado.")
            End If
        Catch ex As Exception
            reportarError("Error al cargar archivo: " & ex.Message)
        End Try
    End Sub

    Private Sub InsertarLog(nivel As String,
                        mensaje As String,
                        usuario As String,
                        proceso As String,
                        Optional identificador As Long? = Nothing)
        Dim idValue As String = If(identificador.HasValue,
                               identificador.Value.ToString(),
                               "NULL")
        Dim sqlLog As String =
        $"INSERT INTO {database}..logs " &
        $"(log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
        $"VALUES (N'{mensaje.Replace("'", "''")}', GETDATE(), " &
        $"N'{nivel}', '{usuario}', '{proceso}', {idValue})"

        cls.Ejecutar(sqlLog)
    End Sub

    Private Function ParseFecha(fechaStr As String) As String
        If String.IsNullOrWhiteSpace(fechaStr) Then
            Return String.Empty
        End If
        Dim fecha As DateTime
        If DateTime.TryParseExact(fechaStr.Trim(),
                              {"dd/MM/yyyy", "d/MM/yyyy"},
                              CultureInfo.GetCultureInfo("es-CO"),
                              DateTimeStyles.None,
                              fecha) Then
            Return fecha.ToString("yyyy-MM-dd")
        End If
        If DateTime.TryParse(fechaStr.Trim(),
                         CultureInfo.GetCultureInfo("es-CO"),
                         DateTimeStyles.None,
                         fecha) Then
            Return fecha.ToString("yyyy-MM-dd")
        End If
        Return String.Empty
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

End Class