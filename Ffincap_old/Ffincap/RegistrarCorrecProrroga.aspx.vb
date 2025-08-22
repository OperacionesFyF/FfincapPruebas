Public Class RegistrarCorrecProrroga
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
            Dim numRadicado As String
            Dim nit As String
            Dim identificacion As String
            Dim fecInicio As String
            Dim fecFinal As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                numRadicado = Session("numRadicado")
                nit = Session("nit")
                identificacion = Session("identificacion")
                fecInicio = Session("fecInicio")
                fecFinal = Session("fecFinal")
                If numRadicado <> "" And nit <> "" And identificacion <> "" And fecInicio <> "" And fecFinal <> "" Then
                    cargardetalle()
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            If Me.txtNumRadicacion.Text <> "" And Me.txtNit.Text <> "" And Me.txtIdentificacion.Text <> "" And Me.txtFecInicio.Text <> "" And Me.txtFecFinal.Text <> "" And Me.ddlProrroga.SelectedValue <> "" Then
                Dim estadoCarga As String
                If Me.hdfEstado.Value = "2" Or Me.hdfEstado.Value = "3" Or Me.hdfEstado.Value = "12" Then
                    estadoCarga = "Ok"
                Else
                    estadoCarga = "Estado no permitido"
                End If
                sql = "UPDATE " & database & "..AUT_SIN_PAGO_RES_CARGA SET " &
                  "ESTADO_CARGA = '" & estadoCarga & "' " &
                  "WHERE NO_RADICACION = '" & Me.txtNumRadicacion.Text & "' AND " &
                  "NIT = '" & Me.txtNit.Text & "' AND " &
                  "NUMERO_IDENTIFICACION = '" & Me.txtIdentificacion.Text & "' AND " &
                  "FECHA_INICIO_INCAPACIDAD = '" & CDate(Me.txtFecInicio.Text).ToString("yyyy-MM-dd") & "' AND " &
                  "FECHA_FIN_INCAPACIDAD = '" & CDate(Me.txtFecFinal.Text).ToString("yyyy-MM-dd") & "' AND " &
                  "USUARIO_CARGA = '" & Session("usuario") & "'"
                cls.Ejecutar(sql)
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente")
            Else
                reportarError("Todos los campos deben estar completos.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim numRadicado As String = Session("numRadicado")
            Dim nit As String = Session("nit")
            Dim identificacion As String = Session("identificacion")
            Dim fecInicio As Date = CDate(Session("fecInicio"))
            Dim fecFinal As Date = CDate(Session("fecFinal"))
            sql = "SELECT * FROM " &
                "" & database & "..AUT_SIN_PAGO_RES_CARGA " &
                "WHERE NO_RADICACION = '" & numRadicado.ToString().Trim() & "' AND " &
                "NIT = '" & nit.ToString().Trim() & "' AND " &
                "NUMERO_IDENTIFICACION = '" & identificacion.ToString().Trim() & "' AND " &
                "FECHA_INICIO_INCAPACIDAD = '" & fecInicio.ToString("yyyy-MM-dd") & "' AND " &
                "FECHA_FIN_INCAPACIDAD = '" & fecFinal.ToString("yyyy-MM-dd") & "'"
            ds = cls.CrearDS(sql)
            Me.txtNumRadicacion.Text = ds.Tables(0).Rows(0).Item("NO_RADICACION")
            Me.txtNit.Text = ds.Tables(0).Rows(0).Item("NIT")
            Me.txtIdentificacion.Text = ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION")
            Me.txtFecInicio.Text = ds.Tables(0).Rows(0).Item("FECHA_INICIO_INCAPACIDAD")
            Me.txtFecFinal.Text = ds.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD")
            Me.hdfEstado.Value = ds.Tables(0).Rows(0).Item("ESTADO_CARGA")
            Me.btnRegistrar.Text = "Actualizar"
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