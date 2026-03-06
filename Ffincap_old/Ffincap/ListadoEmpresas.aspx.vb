Public Class ListadoEmpresas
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
                Session("modoBusqueda") = False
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
            Session("modoBusqueda") = True
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub


    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex

            If Session("modoBusqueda") IsNot Nothing AndAlso CBool(Session("modoBusqueda")) = True Then
                cargarBusqueda()
            Else
                cargarListado()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub


    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim emp As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Session("emp") = emp
            Response.Redirect("~/RegistrarEmpresas.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region

#Region "Funciones usuario"

    Private Sub cargarListado()
        Try
            Dim CODEMP As String = Session("empresa")
            Dim sql As String

            If CODEMP = "0" OrElse CODEMP = "99" OrElse String.IsNullOrEmpty(CODEMP) Then
                sql = $"SELECT * FROM {database}..EMPRESAS EMP WHERE EMP.NIT NOT IN ('1') "
            Else
                sql = $"SELECT * FROM {database}..EMPRESAS EMP WHERE EMP.NIT NOT IN ('1') AND EMP.CODEMP = '{CODEMP}'"
            End If

            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen empresas registradas.")
            Else
                grdConfi.DataSource = ds
                grdConfi.DataBind()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub


    Private Sub cargarBusqueda()
        Try

            Dim CODEMP As String = Session("empresa")
            Dim sql As String

            If CODEMP = "0" OrElse CODEMP = "99" OrElse String.IsNullOrEmpty(CODEMP) Then
                sql = "SELECT *" &
                               " FROM " & database & "..EMPRESAS EMP" &
                               " WHERE NIT NOT IN ('1')  AND " &
                               " (NIT like '%" & Me.txtBusqueda.Text.Trim.ToUpper & "%' " &
                               " OR EMPRESA like '%" & Me.txtBusqueda.Text.Trim.ToUpper & "%' ) ORDER BY EMPRESA"
                ds = cls.CrearDS(sql)
            Else
                sql = "SELECT *" &
                " FROM " & database & "..EMPRESAS EMP" &
                " WHERE NIT NOT IN ('1') AND EMP.CODEMP = '" & Session("empresa") & "' AND " &
                " (NIT like '%" & Me.txtBusqueda.Text.Trim.ToUpper & "%' " &
                " OR EMPRESA like '%" & Me.txtBusqueda.Text.Trim.ToUpper & "%' ) ORDER BY EMPRESA"
                ds = cls.CrearDS(sql)
            End If

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ninguna empresa que cumpla las condiciones de busqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()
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