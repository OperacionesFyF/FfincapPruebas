Imports System.Data.SqlClient
Imports System.IO
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models

Public Class ListadoPagosTotales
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
            CargarDropDown(
    ddlEstados,
    "SELECT CAST(ESTADO_INCAPACIDAD AS VARCHAR(20)) + '-' + DESCIPCION_ESTADO_INCAPACIDAD AS DESCIPCION_ESTADO_INCAPACIDAD, " +
    "ESTADO_INCAPACIDAD " +
    "FROM ESTADOS_INCAPACIDAD " +
    "WHERE ESTADO_INCAPACIDAD IN ('5','7','10','11') " +
    "ORDER BY ESTADO_INCAPACIDAD",
    "DESCIPCION_ESTADO_INCAPACIDAD",
    "ESTADO_INCAPACIDAD",
    "Estado"
)
            CargarDropDown(ddlEPS, "SELECT NOMBRE_EPS FROM EPSS", "NOMBRE_EPS", "NOMBRE_EPS", "EPS")
            CargarDropDown(ddlCausal,
    "SELECT CAUPAG, CAST(CAUPAG AS VARCHAR(20)) + '-' + DESCRIPCION_CAUPAG AS descripcion_causal FROM tipospag ORDER BY CAUPAG",
    "descripcion_causal", "CAUPAG", "Causal")
            CargarDropDown(ddlOrigen, "SELECT ORIGEN_ENFERMEDAD, DESCRIPCION_ORIGEN_ENFERMEDAD FROM ORIGEN_ENFERMEDADES", "DESCRIPCION_ORIGEN_ENFERMEDAD", "ORIGEN_ENFERMEDAD", "Origen")
            cargarListado()
        End If
    End Sub
#End Region

#Region "Acciones objetos"
    Protected Sub btnBusqueda_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBusqueda.Click
        Try
            cargarBusqueda()
        Catch ex As Exception
            MostrarMensaje(lblError, imgError, ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
            cargarBusqueda()
        Catch ex As Exception
            MostrarMensaje(lblError, imgError, ex.Message)
        End Try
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
            MostrarMensaje(lblError, imgError, ex.Message)
        End Try
    End Sub

    Protected Sub btnLimpiar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnLimpiar.Click
        Try
            txtBusNumRad.Text = String.Empty
            txtBusNumIdent.Text = String.Empty
            txtBusFecIni.Text = String.Empty
            txtBusFecFF.Text = String.Empty
            If ddlEstados.Items.Count > 0 Then ddlEstados.SelectedIndex = 0
            If ddlEPS.Items.Count > 0 Then ddlEPS.SelectedIndex = 0
            If ddlCausal.Items.Count > 0 Then ddlCausal.SelectedIndex = 0
            If ddlOrigen.Items.Count > 0 Then ddlOrigen.SelectedIndex = 0
            cargarListado()
        Catch ex As Exception
            MostrarMensaje(lblError, imgError, "Error al limpiar filtros: " & ex.Message)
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
#End Region

#Region "Funciones usuario"

    Private Sub CargarDropDown(ddl As DropDownList, query As String, textField As String, valueField As String, defaultText As String)
        Using con As New SqlConnection(connectionString)
            Dim cmd As New SqlCommand(query, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddl.DataSource = reader
            ddl.DataTextField = textField
            ddl.DataValueField = valueField
            ddl.DataBind()
        End Using
        ddl.Items.Insert(0, New ListItem(defaultText, ""))
    End Sub

    Private Sub cargarListado()
        Try
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@CODEMP", Session("empresa")))
            parametros.Add(New SqlParameter("@SoloListado", 1))
            ds = cls.EjecutarSPConResultado("SP_ListadoTotalPagos", parametros)
            If ds.Tables(0).Rows.Count = 0 Then
                MostrarMensaje(lblAdvertencia, imgAdvertencia, "No existen radicaciones de esta empresa")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            MostrarMensaje(lblError, imgError, ex.Message)
        End Try
    End Sub

    Private Sub cargarBusqueda()
        Try
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@CODEMP", Session("empresa")))
            parametros.Add(New SqlParameter("@SoloListado", 0))
            AgregarParametroTexto(parametros, "@NumeroRadicacion", txtBusNumRad.Text)
            AgregarParametroTexto(parametros, "@NumeroIdentificacion", txtBusNumIdent.Text)
            AgregarParametroFecha(parametros, "@FechaInicioIncapacidad", txtBusFecIni.Text)
            AgregarParametroFecha(parametros, "@FechaRecepcion", txtBusFecFF.Text)
            AgregarParametroFecha(parametros, "@FechaPago", txtFecPago.Text)
            AgregarParametroEntero(parametros, "@EstadoIncapacidad", ddlEstados.SelectedValue)
            AgregarParametroTexto(parametros, "@NombreEPS", ddlEPS.SelectedValue)
            AgregarParametroTexto(parametros, "@CausalPago", ddlCausal.SelectedValue)
            AgregarParametroEntero(parametros, "@OrigenEnfermedad", ddlOrigen.SelectedValue)
            ds = cls.EjecutarSPConResultado("SP_ListadoTotalPagos", parametros)
            If ds.Tables(0).Rows.Count = 0 Then
                MostrarMensaje(lblAdvertencia, imgAdvertencia, "No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()
        Catch ex As Exception
            MostrarMensaje(lblError, imgError, ex.Message)
        End Try
    End Sub

    ''' <summary>Agrega parámetro de texto o DBNull si está vacío.</summary>
    Private Sub AgregarParametroTexto(parametros As List(Of SqlParameter), nombre As String, valor As String)
        If String.IsNullOrWhiteSpace(valor) Then
            parametros.Add(New SqlParameter(nombre, DBNull.Value))
        Else
            parametros.Add(New SqlParameter(nombre, valor.Trim()))
        End If
    End Sub

    ''' <summary>Agrega parámetro de fecha o DBNull si está vacío.</summary>
    Private Sub AgregarParametroFecha(parametros As List(Of SqlParameter), nombre As String, valor As String)
        If String.IsNullOrWhiteSpace(valor) Then
            parametros.Add(New SqlParameter(nombre, DBNull.Value))
        Else
            parametros.Add(New SqlParameter(nombre, Convert.ToDateTime(valor.Trim())))
        End If
    End Sub

    ''' <summary>Agrega parámetro entero o DBNull si está vacío.</summary>
    Private Sub AgregarParametroEntero(parametros As List(Of SqlParameter), nombre As String, valor As String)
        If String.IsNullOrWhiteSpace(valor) Then
            parametros.Add(New SqlParameter(nombre, DBNull.Value))
        Else
            parametros.Add(New SqlParameter(nombre, Convert.ToInt32(valor)))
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
            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")
            If fileClient.Exists() Then
                DescargarArchivo(fileClient, numeroRadicacion & ".pdf")
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('El archivo no existe en Azure.');", True)
            End If
        Catch ex As Exception
            MostrarMensaje(lblError, imgError, "Error al procesar la descarga: " & ex.Message)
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
            MostrarMensaje(lblError, imgError, "Error al descargar archivo: " & ex.Message)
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
            MostrarMensaje(lblError, imgError, ex.Message)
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

    ''' <summary>
    ''' Método unificado para mostrar mensajes en cualquier par Label/Image de la página.
    ''' Elimina la duplicación entre reportarError, reportarAdvertencia y reportarExito.
    ''' </summary>
    Private Sub MostrarMensaje(lbl As Label, img As Image, mensaje As String)
        lbl.Text = mensaje
        lbl.Visible = True
        img.Visible = True
    End Sub

    ''' <summary>
    ''' Método unificado para ocultar cualquier par Label/Image de la página.
    ''' Elimina la duplicación entre inicializarError, inicializarAdvertencia e inicializarExito.
    ''' </summary>
    Private Sub OcultarMensaje(lbl As Label, img As Image)
        lbl.Visible = False
        img.Visible = False
    End Sub

    Private Sub reportarError(ByVal pi_sError As String)
        MostrarMensaje(lblError, imgError, pi_sError)
    End Sub

    Private Sub inicializarError()
        OcultarMensaje(lblError, imgError)
    End Sub

    Private Sub reportarAdvertencia(ByVal pi_sMensaje As String)
        MostrarMensaje(lblAdvertencia, imgAdvertencia, pi_sMensaje)
    End Sub

    Private Sub inicializarAdvertencia()
        OcultarMensaje(lblAdvertencia, imgAdvertencia)
    End Sub

    Private Sub reportarExito(ByVal pi_sMensaje As String)
        MostrarMensaje(lblExito, imgExito, pi_sMensaje)
    End Sub

    Private Sub inicializarExito()
        OcultarMensaje(lblExito, imgExito)
    End Sub

#End Region

End Class