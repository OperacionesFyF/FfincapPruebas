Imports System.Data.SqlClient
Imports System.IO
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports PdfSharp.Pdf.IO

Public Class ListadoIncapacidadesTotales
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString


#End Region

#Region "Acciones Forma"

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Request.QueryString("vistaPDF") = "true" Then
            MostrarPdfDesdeAzure()
            Return
        End If
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                cargarListado()
                CargarEstados()
                CargarEPS()
                CargarOrigen()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region

#Region "Acciones objetos"
    Private Sub CargarEstados()
        Using con As New SqlConnection(connectionString)
            Dim sql As String = "SELECT ESTADO_INCAPACIDAD, DESCIPCION_ESTADO_INCAPACIDAD FROM ESTADOS_INCAPACIDAD"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlEstados.DataSource = reader
            ddlEstados.DataTextField = "DESCIPCION_ESTADO_INCAPACIDAD"
            ddlEstados.DataValueField = "ESTADO_INCAPACIDAD"
            ddlEstados.DataBind()
        End Using
        ddlEstados.Items.Insert(0, New ListItem("Estado", ""))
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

    Private Sub CargarOrigen()
        Using con As New SqlConnection(connectionString)

            Dim sql As String = "SELECT ORIGEN_ENFERMEDAD,DESCRIPCION_ORIGEN_ENFERMEDAD FROM ORIGEN_ENFERMEDADES"
            Dim cmd As New SqlCommand(sql, con)
            con.Open()
            Dim reader As SqlDataReader = cmd.ExecuteReader()
            ddlOrigen.DataSource = reader
            ddlOrigen.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
            ddlOrigen.DataValueField = "TIPO_CONTINGENCIA"
            ddlOrigen.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
            ddlOrigen.DataValueField = "ORIGEN_ENFERMEDAD"
            ddlOrigen.DataBind()
        End Using
        ddlOrigen.Items.Insert(0, New ListItem("Origen", ""))
    End Sub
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

    Protected Sub UnirYDescargarPdfs_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim boton As ImageButton = CType(sender, ImageButton)
            Dim fila As GridViewRow = CType(boton.NamingContainer, GridViewRow)

            If fila.RowIndex < 0 OrElse grdConfi.DataKeys Is Nothing OrElse grdConfi.DataKeys.Count <= fila.RowIndex Then
                Throw New Exception("No se pudo obtener la fila seleccionada o los DataKeys.")
            End If
            sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No se encontró la empresa.")
                Exit Sub
            End If

            Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()

            Dim numeroRadicacion As String = fila.Cells(2).Text.Trim()
            Dim numeroIdent As String = fila.Cells(3).Text.Trim()

            If String.IsNullOrEmpty(nit) OrElse String.IsNullOrEmpty(numeroRadicacion) OrElse String.IsNullOrEmpty(numeroIdent) Then
                Throw New Exception("Los valores NIT, NUM_RADICACION o NUMERO_IDENTIFICACION están vacíos o nulos.")
            End If

            Dim url As String = $"{Request.Url.AbsolutePath}?vistaPDF=true&nit={nit}&numeroIdent={numeroIdent}&radicacion={numeroRadicacion}"
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirPDF", $"window.open('{url}', '_blank');", True)

        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", $"alert('Error al abrir el PDF: {ex.Message.Replace("'", "\'")}');", True)
        End Try
    End Sub


    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim numRadicado As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Dim nit As String = filaSeleccionar.Cells(1).Text
            Session("numRadicado") = numRadicado
            Session("nit") = nit
            Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=listadoIncapTotales", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region

#Region "Funciones usuario"

    Protected Sub grdConfi_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Try
                sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No se encontró la empresa.")
                    Exit Sub
                End If

                Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()

                Dim numeroIdent = DataBinder.Eval(e.Row.DataItem, "NUMERO_IDENTIFICACION").ToString()
                Dim numeroRadicacion = DataBinder.Eval(e.Row.DataItem, "NO_RADICACION").ToString()
                Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
                Dim shareName As String = "soportes"
                Dim shareClient As New ShareClient(connectionString, shareName)
                Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
                Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")
                Dim btnUnirYDescargarPdfs As ImageButton = CType(e.Row.FindControl("UnirYDescargarPdfs"), ImageButton)
                If btnUnirYDescargarPdfs IsNot Nothing Then

                    Try
                        btnUnirYDescargarPdfs.Visible = fileClient.Exists()
                    Catch ex As Exception
                        btnUnirYDescargarPdfs.Visible = False
                    End Try
                End If
            Catch ex As Exception
            End Try
        End If
    End Sub

    Private Sub ConfigurarColumnaCondicional(ByRef query As String, ByVal nit As String)
        If nit = "860015536" Then
            query = query.Replace("R.NIT,", "R.TXTMEDTELCTO AS VALOR_DINAMICO,")
        Else
            query = query.Replace("R.NIT,", "R.NIT AS VALOR_DINAMICO,")
        End If
    End Sub

    Private Sub cargarListado()
        Try
            sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No se encontró la empresa.")
                Exit Sub
            End If

            Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()
            sql = "SELECT TOP 200 
                    R.NUMRAD,
                    R.NIT,
                    R.NO_RADICACION,
                    R.NUMERO_IDENTIFICACION,
                    R.FECHA_INICIO_INCAPACIDAD,
                    R.FECHA_FIN_INCAPACIDAD,
                    R.DIAS_INCAPACIDAD,
                    R.FECRECEMP,
                    R.FECHA_RECEPCION,
                    R.DIAGNOSTICO,
                    R.ESTADO_INCAPACIDAD,
                    R.VALINC,
                    R.FECINCEPS,
                    E.APELLIDOS_NOMBRES,
                    C.DESCRIPCION_TIPO_CONTINGENCIA,
                    CASE 
                        WHEN R.ORIGEN_ENFERMEDAD = 1 THEN EP.NOMBRE_EPS 
                        WHEN R.ORIGEN_ENFERMEDAD = 2 THEN ARL.NOMBRE_ARL 
                        ELSE NULL 
                    END AS NOMBRE_ENTIDAD
                FROM RADICACIONES R
                INNER JOIN EMPRESAS EM ON EM.NIT = R.NIT
                LEFT JOIN ORIGEN_ENFERMEDADES O ON R.ORIGEN_ENFERMEDAD = O.ORIGEN_ENFERMEDAD
                LEFT JOIN (
                    SELECT 
                        NUMERO_IDENTIFICACION,
                        APELLIDOS_NOMBRES,
                        CODEPS,
                        CODARL,
                        ROW_NUMBER() OVER (PARTITION BY NUMERO_IDENTIFICACION ORDER BY NUMERO_IDENTIFICACION) AS rn
                    FROM EMPLEADO
                ) E ON R.NUMERO_IDENTIFICACION = E.NUMERO_IDENTIFICACION AND E.rn = 1
                LEFT JOIN EPSS EP ON E.CODEPS = EP.EPS
                LEFT JOIN ARLS ARL ON E.CODARL = ARL.ARL
                LEFT JOIN TIPOS_CONTINGENCIAS C ON R.TIPO_CONTINGENCIA = C.TIPO_CONTINGENCIA
                          WHERE EM.CODEMP = '" & Session("empresa") & "'
                          AND R.NIT = '" & nit & "'
                          ORDER BY R.FECHA_INICIO_INCAPACIDAD DESC;"

            ' Aplicar configuración condicional
            ConfigurarColumnaCondicional(sql, nit)

            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones registradas.")
            End If

            ' Configurar el encabezado de la columna
            grdConfi.DataSource = ds
            grdConfi.DataBind()
            ConfigurarEncabezadoDinamico(nit)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    ' Modificar el método cargarBusqueda()
    Private Sub cargarBusqueda()
        Try
            Dim nit As String
            Dim queryBase As String
            Dim queryFinal As String
            Dim queryOrderBy As String

            ' Obtener NIT
            sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            nit = ds.Tables(0).Rows(0)("NIT").ToString()

            ' Query base SIN configuración dinámica aún
            queryBase = "
        SELECT TOP 200 
          R.NUMRAD,
          R.NIT,
          R.NO_RADICACION,
          R.NUMERO_IDENTIFICACION,
          R.FECHA_INICIO_INCAPACIDAD,
          R.FECHA_FIN_INCAPACIDAD,
          R.DIAS_INCAPACIDAD,
          R.FECRECEMP,
          R.FECHA_RECEPCION,
          R.DIAGNOSTICO,
          R.ESTADO_INCAPACIDAD,
          R.VALINC,
          R.FECINCEPS,
          E.APELLIDOS_NOMBRES,
          C.DESCRIPCION_TIPO_CONTINGENCIA,
          CASE 
            WHEN R.ORIGEN_ENFERMEDAD = 1 THEN EPS.NOMBRE_EPS
            WHEN R.ORIGEN_ENFERMEDAD = 2 THEN ARL.NOMBRE_ARL
            ELSE NULL
          END AS NOMBRE_ENTIDAD
        FROM " & database & "..RADICACIONES R
        LEFT JOIN " & database & "..EMPLEADO E ON R.NUMERO_IDENTIFICACION = E.NUMERO_IDENTIFICACION
        LEFT JOIN " & database & "..EPSS EPS ON E.CODEPS = EPS.EPS
        LEFT JOIN " & database & "..ARLS ARL ON E.CODARL = ARL.ARL
        LEFT JOIN " & database & "..ORIGEN_ENFERMEDADES O ON R.ORIGEN_ENFERMEDAD = O.ORIGEN_ENFERMEDAD
        LEFT JOIN " & database & "..TIPOS_CONTINGENCIAS C ON R.TIPO_CONTINGENCIA = C.TIPO_CONTINGENCIA 
        WHERE R.NIT = '" & nit & "' "

            queryOrderBy = " ORDER BY R.FECHA_INICIO_INCAPACIDAD DESC"

            ' Lista para almacenar las condiciones adicionales
            Dim condicionesAdicionales As New List(Of String)

            ' Agregar condiciones según los filtros
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                condicionesAdicionales.Add(" R.NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim().Replace("'", "''") & "' ")
            End If

            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                condicionesAdicionales.Add(" R.NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim().Replace("'", "''") & "' ")
            End If

            If Me.txtBusFecIni.Text.Trim() <> "" Then
                Dim fechaInicio As String = Convert.ToDateTime(Me.txtBusFecIni.Text.Trim()).ToString("yyyy-MM-dd")
                condicionesAdicionales.Add(" CONVERT(DATE, R.FECHA_INICIO_INCAPACIDAD) = '" & fechaInicio & "' ")
            End If

            If Me.txtBusFecFF.Text.Trim() <> "" Then
                Dim fechaRecepcion As String = Convert.ToDateTime(Me.txtBusFecFF.Text.Trim()).ToString("yyyy-MM-dd")
                condicionesAdicionales.Add(" CONVERT(DATE, R.FECHA_RECEPCION) = '" & fechaRecepcion & "' ")
            End If

            If ddlEstados.SelectedValue <> "" Then
                condicionesAdicionales.Add(" R.ESTADO_INCAPACIDAD = " & ddlEstados.SelectedValue & " ")
            End If

            If ddlEPS.SelectedValue <> "" Then
                condicionesAdicionales.Add(" EPS.NOMBRE_EPS = '" & ddlEPS.SelectedValue.Replace("'", "''") & "' ")
            End If

            If ddlOrigen.SelectedValue <> "" Then
                condicionesAdicionales.Add(" C.TIPO_CONTINGENCIA = " & ddlOrigen.SelectedValue & " ")
                condicionesAdicionales.Add(" R.ORIGEN_ENFERMEDAD = " & ddlOrigen.SelectedValue & " ")
            End If

            queryFinal = queryBase
            If condicionesAdicionales.Count > 0 Then
                queryFinal &= " AND " & String.Join(" AND ", condicionesAdicionales)
            End If

            ConfigurarColumnaCondicional(queryFinal, nit)

            queryFinal &= queryOrderBy

            ds = cls.CrearDS(queryFinal)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()

            ConfigurarEncabezadoDinamico(nit)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub ConfigurarEncabezadoDinamico(ByVal nit As String)
        If grdConfi.HeaderRow IsNot Nothing Then
            Dim lblHeader As Label = CType(grdConfi.HeaderRow.FindControl("lblHeaderDinamico"), Label)
            If lblHeader IsNot Nothing Then
                If nit = "860015536" Then
                    lblHeader.Text = "Secuencial"
                Else
                    lblHeader.Text = "Nit"
                End If
            End If
        End If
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