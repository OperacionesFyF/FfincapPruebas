Imports System.Data.SqlClient
Imports System.IO
Imports System.Security.Cryptography.X509Certificates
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
    Private connectionStringAzure As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
    Private shareName As String = "soportes"
#End Region
#Region "Acciones Forma"

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            CargarEstados()
            CargarEPS()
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
    Private Sub CargarEstados()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT ESTADO_INCAPACIDAD, DESCIPCION_ESTADO_INCAPACIDAD FROM ESTADOS_INCAPACIDAD WHERE ESTADO_INCAPACIDAD IN ('5','7','10','11')"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlEstados.DataSource = reader
            ddlEstados.DataTextField = "DESCIPCION_ESTADO_INCAPACIDAD"
            ddlEstados.DataValueField = "ESTADO_INCAPACIDAD"
            ddlEstados.DataBind()
        End Using
        ddlEstados.Items.Insert(0, New ListItem("-- Seleccione Estado --", ""))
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
        ddlEPS.Items.Insert(0, New ListItem("-- Seleccione EPS --", ""))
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
        ddlOrigen.Items.Insert(0, New ListItem("-- Seleccione Origen --", ""))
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
            sql = "SELECT NIT " &
            " FROM " & database & "..EMPRESAS " &
                " WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)

            Dim nit = ds.Tables(0).Rows(0)("NIT").ToString()

            sql = "SELECT TOP 200 " &
  "R.NUMRAD, " &
  "R.NIT, " &
  "R.NO_RADICACION, " &
  "R.NUMERO_IDENTIFICACION, " &
  "R.FECHA_INICIO_INCAPACIDAD, " &
  "R.FECHA_FIN_INCAPACIDAD, " &
  "R.DIAS_INCAPACIDAD, " &
  "R.FECRECEMP, " &
  "R.FECHA_RECEPCION, " &
  "R.DIAGNOSTICO, " &
  "R.ESTADO_INCAPACIDAD, " &
  "R.VALINC, " &
  "E.APELLIDOS_NOMBRES, " &
  "R.FECINCEPS," &
  "O.DESCRIPCION_ORIGEN_ENFERMEDAD, " &
  "CASE " &
    "WHEN R.ORIGEN_ENFERMEDAD = 1 THEN EP.NOMBRE_EPS " &
    "WHEN R.ORIGEN_ENFERMEDAD = 2 THEN ARL.NOMBRE_ARL " &
    "ELSE NULL " &
  "END AS NOMBRE_ENTIDAD, " &
  "H.TOTAL_ARL, " &
  "H.TOTALPAGO, " &
  "H.NUMDIAREC " &
"FROM " & database & "..RADICACIONES R " &
"LEFT JOIN (" &
  "SELECT H2.NUMRAD, " &
  "SUM(CASE WHEN R2.ORIGEN_ENFERMEDAD = 2 THEN H2.VALAPR ELSE 0 END) AS TOTAL_ARL, " &
  "SUM(CASE WHEN R2.ORIGEN_ENFERMEDAD <> 2 THEN H2.VALAPR ELSE 0 END) AS TOTALPAGO, " &
  "SUM(H2.NUMDIAREC) AS NUMDIAREC " &
  "FROM HISPAGOS H2 " &
  "INNER JOIN " & database & "..RADICACIONES R2 ON H2.NUMRAD = R2.NUMRAD " &
  "GROUP BY H2.NUMRAD " &
") H ON R.NUMRAD = H.NUMRAD " &
"LEFT JOIN " & database & "..ORIGEN_ENFERMEDADES O ON R.ORIGEN_ENFERMEDAD = O.ORIGEN_ENFERMEDAD " &
"LEFT JOIN " & database & "..EMPLEADO E ON R.NUMERO_IDENTIFICACION = E.NUMERO_IDENTIFICACION " &
"LEFT JOIN " & database & "..EPSS EP ON E.CODEPS = EP.EPS " &
"LEFT JOIN " & database & "..ARLS ARL ON E.CODARL = ARL.ARL " &
"WHERE R.NIT = '" & nit & "' " &
"AND R.ESTADO_INCAPACIDAD IN ('5','7','10','11') " &
"ORDER BY R.FECHA_RECEPCION DESC;"

            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones de esta empresa")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub cargarBusqueda()
        Try
            Dim nit As String
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String

            sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            nit = ds.Tables(0).Rows(0)("NIT").ToString()

            queryInicio = "SELECT TOP 200 " &
                "R.NUMRAD, R.NIT, R.NO_RADICACION, R.FECINCEPS,R.NUMERO_IDENTIFICACION, R.FECHA_INICIO_INCAPACIDAD, " &
                "R.FECHA_FIN_INCAPACIDAD, R.DIAS_INCAPACIDAD, R.FECRECEMP, R.FECHA_RECEPCION, R.DIAGNOSTICO, " &
                "R.ESTADO_INCAPACIDAD, R.VALINC, E.APELLIDOS_NOMBRES, O.DESCRIPCION_ORIGEN_ENFERMEDAD, " &
                "CASE WHEN R.ORIGEN_ENFERMEDAD = 1 THEN EP.NOMBRE_EPS " &
                "     WHEN R.ORIGEN_ENFERMEDAD = 2 THEN ARL.NOMBRE_ARL " &
                "     ELSE NULL END AS NOMBRE_ENTIDAD, " &
                "H.TOTAL_ARL, H.TOTALPAGO, H.NUMDIAREC, RT.FECPAG " &
                "FROM " & database & "..RADICACIONES R " &
                "LEFT JOIN (" &
                "   SELECT H2.NUMRAD, " &
                "          SUM(CASE WHEN R2.ORIGEN_ENFERMEDAD = 2 THEN H2.VALAPR ELSE 0 END) AS TOTAL_ARL, " &
                "          SUM(CASE WHEN R2.ORIGEN_ENFERMEDAD <> 2 THEN H2.VALAPR ELSE 0 END) AS TOTALPAGO, " &
                "          SUM(H2.NUMDIAREC) AS NUMDIAREC " &
                "   FROM HISPAGOS H2 " &
                "   INNER JOIN " & database & "..RADICACIONES R2 ON H2.NUMRAD = R2.NUMRAD " &
                "   GROUP BY H2.NUMRAD" &
                ") H ON R.NUMRAD = H.NUMRAD " &
                "LEFT JOIN " & database & "..ORIGEN_ENFERMEDADES O ON R.ORIGEN_ENFERMEDAD = O.ORIGEN_ENFERMEDAD " &
                "LEFT JOIN (" &
                "   SELECT NUMERO_IDENTIFICACION, NIT_EMPRESA, APELLIDOS_NOMBRES, CODEPS, CODARL, " &
                "          ROW_NUMBER() OVER (PARTITION BY NUMERO_IDENTIFICACION, NIT_EMPRESA ORDER BY NUMERO_IDENTIFICACION) AS rn " &
                "   FROM " & database & "..EMPLEADO" &
                ") E ON R.NUMERO_IDENTIFICACION = E.NUMERO_IDENTIFICACION AND R.NIT = E.NIT_EMPRESA AND E.rn = 1 " &
                "LEFT JOIN " & database & "..EPSS EP ON E.CODEPS = EP.EPS " &
                "LEFT JOIN " & database & "..ARLS ARL ON E.CODARL = ARL.ARL " &
                "LEFT JOIN " & database & "..RTAEPS RT ON R.NUMRAD = RT.NUMRAD " &
                "WHERE R.NIT = '" & nit & "' AND R.ESTADO_INCAPACIDAD IN ('5','7','10','11') "
            queryInicioBase = queryInicio

            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio &= palabraAnd & "R.NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio &= palabraAnd & "R.NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio &= palabraAnd & "R.FECHA_INICIO_INCAPACIDAD = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                queryInicio &= palabraAnd & "R.FECHA_RECEPCION = '" & Me.txtBusFecFF.Text.Trim() & "' "
            End If
            If ddlEstados.SelectedValue <> "" Then
                queryInicio &= palabraAnd & "R.ESTADO_INCAPACIDAD = " & ddlEstados.SelectedValue & " "
            End If
            If ddlEPS.SelectedValue <> "" Then
                queryInicio &= palabraAnd & "EP.NOMBRE_EPS = '" & ddlEPS.SelectedValue & "' "
            End If
            If ddlOrigen.SelectedValue <> "" Then
                queryInicio &= palabraAnd & "R.ORIGEN_ENFERMEDAD = " & ddlOrigen.SelectedValue & " "
            End If
            If Me.txtFecPago.Text.Trim() <> "" Then
                queryInicio &= palabraAnd & "RT.FECPAG = '" & Me.txtFecPago.Text.Trim() & "' "
            End If


            queryInicio &= "ORDER BY R.FECHA_RECEPCION DESC"

            If queryInicio <> queryInicioBase Then
                ds = cls.CrearDS(queryInicio)
            Else
                ds = cls.CrearDS(queryInicioBase & "ORDER BY R.FECHA_RECEPCION DESC")
            End If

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
            txtBusFecFF.Text = String.Empty

            If ddlEstados.Items.Count > 0 Then ddlEstados.SelectedIndex = 0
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

            Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
            Dim shareName As String = "soportes"

            Dim shareClient As New ShareClient(connectionString, shareName)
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