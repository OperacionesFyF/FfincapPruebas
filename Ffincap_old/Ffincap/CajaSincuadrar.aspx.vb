Imports System.Data.SqlClient
Imports System.Globalization
Imports System.Runtime.InteropServices
Imports ClosedXML.Excel
Imports DocumentFormat.OpenXml.Drawing.Diagrams
Public Class CajaSincuadrar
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
                CargarARL()
                CargarNI()
            End If
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            cargarListadoCargaPagos()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
            cargarListadoCargaPagos()
        Catch ex As Exception
            reportarErrorDos(ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoCargaPagos()
        Try
            sql = "SELECT RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO " &
                      "FROM " & database & "..TESORERIA_CONFLICTO " &
                      "WHERE activo = '1' " &
                      "ORDER BY FECHA_PAGO DESC"
            ds = cls.CrearDS(sql)
            Me.grdConfi.DataSource = ds.Tables(0)
            Me.grdConfi.DataBind()
            Debug.WriteLine("Filas en GridView: " & ds.Tables(0).Rows.Count.ToString())
        Catch ex As Exception
            reportarError("Error en cargarListadoCargaPagos: " & ex.Message)
            Me.grdConfi.Visible = False
        End Try
    End Sub
#End Region
#Region "Validaciones"
    Private Function ValidarCamposObligatorios() As Boolean
        If String.IsNullOrEmpty(ddlEPS.SelectedValue) OrElse ddlEPS.SelectedValue = "" Then
            reportarError("Debe seleccionar una EPS")
            Return False
        End If
        If String.IsNullOrEmpty(ddlEMPRESA.SelectedValue) OrElse ddlEMPRESA.SelectedValue = "" Then
            reportarError("Debe seleccionar una EMPRESA")
            Return False
        End If
        If String.IsNullOrEmpty(txtFechaPago.Text.Trim()) Then
            reportarError("Debe ingresar la Fecha de Pago")
            Return False
        End If
        Dim fechaPago As DateTime
        If Not DateTime.TryParse(txtFechaPago.Text, fechaPago) Then
            reportarError("La Fecha de Pago no es válida")
            Return False
        End If
        If String.IsNullOrEmpty(txtValor.Text) Then
            reportarError("Debe ingresar el Valor Pagado")
            Return False
        End If
        Dim valor As Decimal
        If Not Decimal.TryParse(txtValor.Text, valor) Then
            reportarError("El Valor Pagado debe ser un número válido")
            Return False
        End If
        If valor <= 0 Then
            reportarError("El Valor Pagado debe ser mayor a cero")
            Return False
        End If
        If String.IsNullOrEmpty(txtRecibocaja.Text) Then
            reportarError("Debe seleccionar un Recibo de Caja")
            Return False
        End If
        Return True
    End Function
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
    Private Sub CargarARL()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT UPPER(NOMBRE_ARL) AS NOMBRE_ARL FROM ARLS ORDER BY NOMBRE_ARL"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlARL.DataSource = reader
                ddlARL.DataTextField = "NOMBRE_ARL"
                ddlARL.DataValueField = "NOMBRE_ARL"
                ddlARL.DataBind()
                reader.Close()
            End Using
            ddlARL.Items.Insert(0, New ListItem("ARL", ""))
        Catch ex As Exception
            reportarError("Error al cargar EPS: " & ex.Message)
        End Try
    End Sub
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
            ddlEPS.Items.Insert(0, New ListItem("EPS", ""))
        Catch ex As Exception
            reportarError("Error al cargar ARL: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarNI()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT EMPRESA, NIT FROM EMPRESAS ORDER BY EMPRESA"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEMPRESA.DataSource = reader
                ddlEMPRESA.DataTextField = "EMPRESA"
                ddlEMPRESA.DataValueField = "NIT"
                ddlEMPRESA.DataBind()
                reader.Close()
            End Using
            ddlEMPRESA.Items.Insert(0, New ListItem("Empresa", ""))
        Catch ex As Exception
            reportarError("Error al cargar Empresas: " & ex.Message)
        End Try
    End Sub

    Protected Sub btnGuardarCaja_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnGuardarCaja.Click
        Try
            GuardarCaja()
        Catch ex As Exception
            reportarError("Error al guardar: " & ex.Message)
        End Try
    End Sub
    Private Sub GuardarCaja()
        Try
            If Not ValidarCamposObligatorios() Then Return

            Dim fechaPago As String = ParseFecha(txtFechaPago.Text.Trim())
            Dim valor As Decimal = Decimal.Parse(txtValor.Text.Trim())
            Dim recibo As String = Me.txtRecibocaja.Text.Trim()
            Dim nit As Long = Long.Parse(ddlEMPRESA.SelectedValue.Trim())

            ' Determina cuál está seleccionado: EPS o ARL
            Dim nombreEntidad As String = ""
            If ddlEPS.SelectedValue <> "" AndAlso ddlARL.SelectedValue <> "" Then
                reportarError("No puede seleccionar EPS y ARL al mismo tiempo.")
                Return
            ElseIf ddlEPS.SelectedValue <> "" Then
                nombreEntidad = ddlEPS.SelectedValue.Trim()
            ElseIf ddlARL.SelectedValue <> "" Then
                nombreEntidad = ddlARL.SelectedValue.Trim()
            Else
                reportarError("Debe seleccionar una EPS o una ARL.")
                Return
            End If

            Dim sqlInsert As String =
            $"INSERT INTO {database}..TESORERIA_CONFLICTO " &
            "(RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO, ACTIVO, FECHA_RESUELTA) " &
            $"VALUES ('{recibo}', {nit}, '{fechaPago}', '{nombreEntidad}', {valor}, 1, NULL)"

            cls.Ejecutar(sqlInsert)

            txtTotalLeidas.Text = recibo
            txtNumCargaExitosa.Text = valor.ToString("N2")

            reportarExito("Registro guardado correctamente.")

            InsertarLog("INFO",
                    $"INSERT caja - Recibo: {recibo} | NIT: {nit} | Entidad: {nombreEntidad} | Valor: {valor}",
                    Session("usuario"),
                    "GuardarCaja")

        Catch ex As Exception
            reportarError("Error al guardar en caja: " & ex.Message)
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
    Private Function DeterminarEstadoIncapacidad(incap As Integer, estado As String, tipo As String, valor As String) As String
        If incap <= 0 Then Return "No existe incap"
        If Not {"2", "11", "12", "3"}.Contains(estado) Then Return "Estado no admitido"
        If tipo = "5" AndAlso {"0", "1"}.Contains(valor) Then Return "LMA SIN VL"
        Return "Ok"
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
    Private Sub reportarErrorDos(ByVal pi_sError As String)
        Try
            Me.lblErrorDos.Text = pi_sError
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
        Catch ex As Exception
            Me.lblErrorDos.Text = ex.Message
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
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