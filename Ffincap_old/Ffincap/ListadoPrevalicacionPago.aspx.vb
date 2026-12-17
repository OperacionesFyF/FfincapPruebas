Imports System.Data.SqlClient
Imports System.IO
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Public Class ListadoPrevalicacionPago
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"

#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            CargarEPS()
            CargarARLS()
            CargarOrigen()
            cargarListado()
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

    Private Sub CargarEPS()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT NOMBRE_EPS FROM EPSS"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlEPS.DataSource = reader
            ddlEPS.DataTextField = "NOMBRE_EPS"
            ddlEPS.DataValueField = "NOMBRE_EPS"
            ddlEPS.DataBind()
        End Using
        ddlEPS.Items.Insert(0, New ListItem("EPS", ""))
    End Sub

    Private Sub CargarARLS()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT NOMBRE_ARL FROM ARLS"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlARL.DataSource = reader
            ddlARL.DataTextField = "NOMBRE_ARL"
            ddlARL.DataValueField = "NOMBRE_ARL"
            ddlARL.DataBind()
        End Using
        ddlARL.Items.Insert(0, New ListItem("ARL", ""))
    End Sub
    Private Sub CargarOrigen()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT ORIGEN_ENFERMEDAD,DESCRIPCION_ORIGEN_ENFERMEDAD FROM ORIGEN_ENFERMEDADES"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlOrigen.DataSource = reader
            ddlOrigen.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
            ddlOrigen.DataValueField = "ORIGEN_ENFERMEDAD"
            ddlOrigen.DataBind()
        End Using
        ddlOrigen.Items.Insert(0, New ListItem("Origen", ""))
    End Sub
    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim numRadicado As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Session("tramite") = "listadoPagosTotales"
            Session("numRadicado") = numRadicado
            Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=listadoPagosTotales", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@CODEMP", Session("empresa")))
            parametros.Add(New SqlParameter("@SoloListado", 1))
            ds = cls.EjecutarSPConResultado("SP_ListadoPrevalidacionPagos", parametros)
            ActualizarBanner(ds)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones de esta empresa")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnExcel_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnExcel.Click
        Try
            ExportarExcel()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub ExportarExcel()
        Try
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@CODEMP", Session("empresa")))
            parametros.Add(New SqlParameter("@SoloListado", 0))
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@NumeroRadicacion", Me.txtBusNumRad.Text.Trim()))
            Else
                parametros.Add(New SqlParameter("@NumeroRadicacion", DBNull.Value))
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@NumeroIdentificacion", Me.txtBusNumIdent.Text.Trim()))
            Else
                parametros.Add(New SqlParameter("@NumeroIdentificacion", DBNull.Value))
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@FechaInicioIncapacidad", Convert.ToDateTime(Me.txtBusFecIni.Text.Trim())))
            Else
                parametros.Add(New SqlParameter("@FechaInicioIncapacidad", DBNull.Value))
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@FechaRecepcion", Convert.ToDateTime(Me.txtBusFecFF.Text.Trim())))
            Else
                parametros.Add(New SqlParameter("@FechaRecepcion", DBNull.Value))
            End If
            If Me.txtComprobante.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@Numcompag", Me.txtComprobante.Text.Trim()))
            Else
                parametros.Add(New SqlParameter("@Numcompag", DBNull.Value))
            End If
            If ddlEPS.SelectedValue <> "" Then
                parametros.Add(New SqlParameter("@NombreEPS", ddlEPS.SelectedValue))
            Else
                parametros.Add(New SqlParameter("@NombreEPS", DBNull.Value))
            End If
            If ddlARL.SelectedValue <> "" Then
                parametros.Add(New SqlParameter("@NombreARL", ddlARL.SelectedValue))
            Else
                parametros.Add(New SqlParameter("@NombreARL", DBNull.Value))
            End If
            If ddlOrigen.SelectedValue <> "" Then
                parametros.Add(New SqlParameter("@OrigenEnfermedad", Convert.ToInt32(ddlOrigen.SelectedValue)))
            Else
                parametros.Add(New SqlParameter("@OrigenEnfermedad", DBNull.Value))
            End If
            If Me.txtFecPago.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@FechaPago", Convert.ToDateTime(Me.txtFecPago.Text.Trim())))
            Else
                parametros.Add(New SqlParameter("@FechaPago", DBNull.Value))
            End If
            If ddlTieneTesoreria.SelectedValue <> "" Then
                parametros.Add(New SqlParameter("@TieneTesoreria", ddlTieneTesoreria.SelectedValue))
            Else
                parametros.Add(New SqlParameter("@TieneTesoreria", DBNull.Value))
            End If
            Dim dsExcel As DataSet = cls.EjecutarSPConResultado("SP_ListadoPrevalidacionPagos", parametros)
            If dsExcel.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No hay datos para exportar.")
                Return
            End If
            Dim columnasVisibles As New List(Of String) From {
            "NO_RADICACION", "NIT", "NUMERO_IDENTIFICACION", "DIAGNOSTICO",
            "DESCRIPCION_ORIGEN_ENFERMEDAD", "NOMBRE_ENTIDAD",
            "FECHA_INICIO_INCAPACIDAD", "FECHA_FIN_INCAPACIDAD",
            "DIAS_INCAPACIDAD", "NUMDIAREC", "NUMCOMPAG",
            "FECINCEPS", "ESTADO_INCAPACIDAD", "VALINC",
            "TOTALPAGO", "TOTAL_ARL", "FECPAG"
        }
            Dim encabezados As New List(Of String) From {
            "Numero radicacion", "Nit", "Identificacion", "Diagnostico",
            "Origen", "Entidad",
            "Fecha inicio", "Fecha fin",
            "Dias", "Dias Rec", "Comprobante",
            "Fecha Radicacion", "Estado incapacidad", "Valor incapacidad",
            "Valor Pagado EPS", "Valor Pagado ARL", "Fecha Pago"
        }
            Dim sb As New System.Text.StringBuilder()
            sb.AppendLine(String.Join(";", encabezados))
            For Each fila As DataRow In   dsExcel.Tables(0).Rows
                Dim celdas As New List(Of String)
                For i As Integer = 0 To columnasVisibles.Count - 1
                    Dim col As String = columnasVisibles(i)
                    Dim valor As String = ""
                    If dsExcel.Tables(0).Columns.Contains(col) Then
                        If Not IsDBNull(fila(col)) Then
                            If TypeOf fila(col) Is Date Then
                                valor = Convert.ToDateTime(fila(col)).ToString("dd/MM/yyyy")
                            Else
                                valor = fila(col).ToString().Replace("""", """""")
                                If valor.Contains(";") OrElse valor.Contains("""") OrElse valor.Contains(vbCrLf) Then
                                    valor = """" & valor & """"
                                End If
                            End If
                        End If
                    End If
                    celdas.Add(valor)
                Next
                sb.AppendLine(String.Join(";", celdas))
            Next
            Dim encoding As New System.Text.UTF8Encoding(True)
            Dim bytes As Byte() = encoding.GetBytes(sb.ToString())
            Response.Clear()
            Response.ClearHeaders()
            Response.ClearContent()
            Response.Buffer = True
            Response.ContentType = "text/csv"
            Response.Charset = ""
            Response.AddHeader("Content-Disposition", "attachment; filename=PrevalidacionPagos_" & Format(Now, "yyyyMMdd_HHmmss") & ".csv")
            Response.AddHeader("Content-Length", bytes.Length.ToString())
            Response.BinaryWrite(bytes)
            Response.Flush()
            Response.End()
            HttpContext.Current.ApplicationInstance.CompleteRequest()
        Catch ex As Exception
            reportarError("Error al exportar: " & ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@CODEMP", Session("empresa")))
            parametros.Add(New SqlParameter("@SoloListado", 0))
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@NumeroRadicacion", Me.txtBusNumRad.Text.Trim()))
            Else
                parametros.Add(New SqlParameter("@NumeroRadicacion", DBNull.Value))
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@NumeroIdentificacion", Me.txtBusNumIdent.Text.Trim()))
            Else
                parametros.Add(New SqlParameter("@NumeroIdentificacion", DBNull.Value))
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@FechaInicioIncapacidad", Convert.ToDateTime(Me.txtBusFecIni.Text.Trim())))
            Else
                parametros.Add(New SqlParameter("@FechaInicioIncapacidad", DBNull.Value))
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@FechaRecepcion", Convert.ToDateTime(Me.txtBusFecFF.Text.Trim())))
            Else
                parametros.Add(New SqlParameter("@FechaRecepcion", DBNull.Value))
            End If
            If Me.txtComprobante.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@Numcompag", Me.txtComprobante.Text.Trim()))
            Else
                parametros.Add(New SqlParameter("@Numcompag", DBNull.Value))
            End If
            If ddlEPS.SelectedValue <> "" Then
                parametros.Add(New SqlParameter("@NombreEPS", ddlEPS.SelectedValue))
            Else
                parametros.Add(New SqlParameter("@NombreEPS", DBNull.Value))
            End If
            If ddlARL.SelectedValue <> "" Then
                parametros.Add(New SqlParameter("@NombreARL", ddlARL.SelectedValue))
            Else
                parametros.Add(New SqlParameter("@NombreARL", DBNull.Value))
            End If
            If ddlOrigen.SelectedValue <> "" Then
                parametros.Add(New SqlParameter("@OrigenEnfermedad", Convert.ToInt32(ddlOrigen.SelectedValue)))
            Else
                parametros.Add(New SqlParameter("@OrigenEnfermedad", DBNull.Value))
            End If
            If Me.txtFecPago.Text.Trim() <> "" Then
                parametros.Add(New SqlParameter("@FechaPago", Convert.ToDateTime(Me.txtFecPago.Text.Trim())))
            Else
                parametros.Add(New SqlParameter("@FechaPago", DBNull.Value))
            End If
            If ddlTieneTesoreria.SelectedValue <> "" Then
                parametros.Add(New SqlParameter("@TieneTesoreria", ddlTieneTesoreria.SelectedValue))
            Else
                parametros.Add(New SqlParameter("@TieneTesoreria", DBNull.Value))
            End If
            ds = cls.EjecutarSPConResultado("SP_ListadoPrevalidacionPagos", parametros)
            ActualizarBanner(ds)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnLimpiar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnLimpiar.Click
        Try
            txtBusNumRad.Text = String.Empty
            txtBusNumIdent.Text = String.Empty
            txtBusFecIni.Text = String.Empty
            txtComprobante.Text = String.Empty
            If ddlTieneTesoreria.Items.Count > 0 Then ddlTieneTesoreria.SelectedIndex = 0
            If ddlEPS.Items.Count > 0 Then ddlEPS.SelectedIndex = 0
            If ddlOrigen.Items.Count > 0 Then ddlOrigen.SelectedIndex = 0
            cargarListado()
        Catch ex As Exception
            reportarError("Error al limpiar filtros: " & ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Dim btnUnirYDescargarPdfs As ImageButton = CType(e.Row.FindControl("UnirYDescargarPdfs"), ImageButton)
            If btnUnirYDescargarPdfs IsNot Nothing Then
                btnUnirYDescargarPdfs.Visible = True
            End If
        End If
    End Sub
    Private Sub MostrarPdfDesdeAzure()
        Try
            Dim nit As String = Request.QueryString("nit")
            Dim numeroIdent As String = Request.QueryString("numeroIdent")
            Dim numeroRadicacion As String = Request.QueryString("radicacion")
            If String.IsNullOrEmpty(nit) OrElse String.IsNullOrEmpty(numeroIdent) OrElse String.IsNullOrEmpty(numeroRadicacion) Then
                Throw New Exception("Parámetros inválidos.")
            End If
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")
            If fileClient.Exists() Then
                Dim downloadResponse = fileClient.Download()
                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", $"inline; filename={numeroRadicacion}.pdf")
                Using stream As IO.Stream = downloadResponse.Value.Content
                    stream.CopyTo(Response.OutputStream)
                End Using
                Response.Flush()
                HttpContext.Current.ApplicationInstance.CompleteRequest()
            Else
                Response.Write("<script>alert('El archivo PDF no se encontró.'); window.close();</script>")
            End If
        Catch ex As Exception
            Response.Write("<script>alert('Error al mostrar el PDF: " & ex.Message.Replace("'", "\'") & "'); window.close();</script>")
        End Try
    End Sub
    Protected Sub UnirYDescargarPdfs_Click(sender As Object, e As ImageClickEventArgs)
        Try
            Dim btn As ImageButton = CType(sender, ImageButton)
            Dim row As GridViewRow = CType(btn.NamingContainer, GridViewRow)
            Dim nit As String = grdConfi.DataKeys(row.RowIndex).Values("NIT").ToString()
            Dim numeroIdent As String = grdConfi.DataKeys(row.RowIndex).Values("NUMERO_IDENTIFICACION").ToString()
            Dim numeroRadicacion As String = grdConfi.DataKeys(row.RowIndex).Values("NUMRAD").ToString()
            Dim shareClient As New ShareClient(connectionString, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")
            If fileClient.Exists() Then
                DescargarArchivo(fileClient, numeroRadicacion & ".pdf")
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('El archivo no existe en Azure.');", True)
            End If
        Catch ex As Exception
            reportarError("Error al procesar la descarga: " & ex.Message)
        End Try
    End Sub
    Private Sub DescargarArchivo(fileClient As ShareFileClient, nombreArchivo As String)
        Try
            Dim downloadResponse As ShareFileDownloadInfo = fileClient.Download()
            Using stream As New MemoryStream()
                downloadResponse.Content.CopyTo(stream)
                Dim bytes As Byte() = stream.ToArray()
                Dim response As HttpResponse = HttpContext.Current.Response
                response.Clear()
                response.ContentType = "application/pdf"
                response.AddHeader("Content-Disposition", "attachment; filename=" & nombreArchivo)
                response.BinaryWrite(bytes)
                response.[End]()
            End Using
        Catch ex As Exception
            reportarError("Error al descargar archivo: " & ex.Message)
        End Try
    End Sub
    Private Sub ActualizarBanner(ds As DataSet)
        Try
            If ds.Tables.Count > 1 AndAlso ds.Tables(1).Rows.Count > 0 Then
                Dim fila As DataRow = ds.Tables(1).Rows(0)

                Dim contPendiente As Integer = If(IsDBNull(fila("TotalPendiente")), 0, Convert.ToInt32(fila("TotalPendiente")))
                Dim valPendiente As Decimal = If(IsDBNull(fila("ValorPendiente")), 0D, Convert.ToDecimal(fila("ValorPendiente")))
                Dim contPagado As Integer = If(IsDBNull(fila("TotalPagadoValidado")), 0, Convert.ToInt32(fila("TotalPagadoValidado")))
                Dim valPagado As Decimal = If(IsDBNull(fila("ValorPagadoValidado")), 0D, Convert.ToDecimal(fila("ValorPagadoValidado")))
                Dim contTotal As Integer = If(IsDBNull(fila("TotalRegistros")), 0, Convert.ToInt32(fila("TotalRegistros")))
                Dim valTotal As Decimal = If(IsDBNull(fila("ValorTotal")), 0D, Convert.ToDecimal(fila("ValorTotal")))
                lblContPendiente.Text = contPendiente.ToString()
                lblValorPendiente.Text = "$ " & valPendiente.ToString("N0")
                lblContPagado.Text = contPagado.ToString()
                lblValorPagado.Text = "$ " & valPagado.ToString("N0")
                lblContTotal.Text = contTotal.ToString()
                lblValorTotal.Text = "$ " & valTotal.ToString("N0")
            Else
                lblContPendiente.Text = "0"
                lblContPagado.Text = "0"
                lblContTotal.Text = "0"
                lblValorPendiente.Text = "$ 0"
                lblValorPagado.Text = "$ 0"
                lblValorTotal.Text = "$ 0"
            End If
        Catch ex As Exception
        End Try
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

End Class