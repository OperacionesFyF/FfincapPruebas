Public Class ListadoEmpleados
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

#End Region

#Region "Acciones Forma"

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                cargarListado()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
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

    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim cc As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Session("cc") = cc
            Session("Tramite") = "listadoE"
            Response.Redirect("~/RegistrarEmpleados.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region

#Region "Funciones usuario"

    Private Sub cargarListado()
        Try
            sql = "SELECT TOP 100 EMPRESA,TIPO_IDENTIFICACION, NUMERO_IDENTIFICACION, APELLIDOS_NOMBRES, 
                    FECHA_NACIMIENTO, NO_CARNE,FECHA_INGRESO,CARGO,DIRECCION, NOMBRE_AREA, NOMBRE_AFP,NOMBRE_ARL,NOMBRE_EPS" &
                " FROM " & database & "..EMPLEADO EMP" &
                " INNER JOIN " & database & "..EMPRESAS EMPR ON EMPR.NIT=EMP.NIT_EMPRESA " &
                " INNER JOIN " & database & "..AREAS AREAS On AREAS.AREA=EMP.AREA " &
                " INNER JOIN " & database & "..AFPS APF ON APF.AFP=EMP.CODAFP " &
                " INNER Join " & database & "..ARLS ARL ON ARL.ARL=EMP.CODARL " &
                " INNER Join " & database & "..EPSS EPS ON EPS.EPS=EMP.CODEPS " &
                " WHERE EMPR.CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen empleados registrados.")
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

            sql = "SELECT NIT " &
            " FROM " & database & "..EMPRESAS " &
                " WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)

            nit = ds.Tables(0).Rows(0)("NIT").ToString()

            queryInicio = "SELECT EMPR.EMPRESA AS EMPRESA,EMP.NUMERO_IDENTIFICACION AS NUMERO_IDENTIFICACION," &
                "EMP.APELLIDOS_NOMBRES AS APELLIDOS_NOMBRES,EMP.FECHA_NACIMIENTO AS FECHA_NACIMIENTO, " &
                "EPS.NOMBRE_EPS AS NOMBRE_EPS,APF.NOMBRE_AFP AS NOMBRE_AFP,ARL.NOMBRE_ARL AS NOMBRE_ARL  FROM " & database & "..EMPLEADO EMP " &
                "INNER JOIN " & database & "..EMPRESAS EMPR ON EMPR.NIT=EMP.NIT_EMPRESA " &
                "INNER JOIN " & database & "..AFPS APF ON APF.AFP=EMP.CODAFP " &
                "INNER JOIN " & database & "..ARLS ARL ON ARL.ARL=EMP.CODARL " &
                "INNER JOIN " & database & "..EPSS EPS ON EPS.EPS=EMP.CODEPS " &
                "WHERE NIT_EMPRESA = '" & nit & "' "
            queryInicioBase = "SELECT EMPR.EMPRESA AS EMPRESA,EMP.NUMERO_IDENTIFICACION AS NUMERO_IDENTIFICACION," &
                "EMP.APELLIDOS_NOMBRES AS APELLIDOS_NOMBRES,EMP.FECHA_NACIMIENTO AS FECHA_NACIMIENTO, " &
                "EPS.NOMBRE_EPS AS NOMBRE_EPS,APF.NOMBRE_AFP AS NOMBRE_AFP,ARL.NOMBRE_ARL AS NOMBRE_ARL  FROM " & database & "..EMPLEADO EMP " &
                "INNER JOIN " & database & "..EMPRESAS EMPR ON EMPR.NIT=EMP.NIT_EMPRESA " &
                "INNER JOIN " & database & "..AFPS APF ON APF.AFP=EMP.CODAFP " &
                "INNER JOIN " & database & "..ARLS ARL ON ARL.ARL=EMP.CODARL " &
                "INNER JOIN " & database & "..EPSS EPS ON EPS.EPS=EMP.CODEPS " &
                "WHERE NIT_EMPRESA = '" & nit & "' "

            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecNac.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_NACIMIENTO = '" & Me.txtBusFecNac.Text.Trim() & "' "
            End If
            If Me.txtNombre.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " EMP.APELLIDOS_NOMBRES LIKE '%" & Me.txtNombre.Text.Trim() & "%' "
            End If
            If Me.txtBusEps.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " EMP.CODEPS = (SELECT EPS FROM " & database & "..EPSS WHERE NOMBRE_EPS LIKE '%" & Me.txtBusEps.Text.Trim() & "%') "
            End If
            If Me.txtBusArl.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " EMP.CODARL = (SELECT ARL FROM " & database & "..ARLS WHERE NOMBRE_ARL LIKE '%" & Me.txtBusArl.Text.Trim() & "%') "
            End If

            If queryInicio <> queryInicioBase Then
                ds = cls.CrearDS(queryInicio)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún tipo de empleado que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            Else
                ds = cls.CrearDS(queryInicioBase)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún tipo de empleado que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            End If

        Catch ex As Exception
            reportarError(ex.Message)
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