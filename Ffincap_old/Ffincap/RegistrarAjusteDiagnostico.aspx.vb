Public Class RegistrarAjusteDiagnostico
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
            Dim numRad As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                numRad = Session("numeroRadicado")
                If numRad <> "" Then
                    Me.txtNumRadicado.Text = numRad
                    sql = "SELECT * FROM" &
                    " " & database & "..RADICACIONES_RESULTADO_CARGA " &
                    " WHERE NO_RADICACION = '" & numRad & "' AND ESTADO_CARGA = 'Diagnostico no existe'"
                    ds = cls.CrearDS(sql)
                    Me.txtNumIdentidad.Text = ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION").ToString
                    Me.txtDiagnosticoAnti.Text = ds.Tables(0).Rows(0).Item("DIAGNOSTICO").ToString
                    sql = "SELECT DIADES " &
                    " FROM " & database & "..DIAGNOSTICOS GROUP BY DIADES"
                    ds = cls.CrearDS(sql)
                    Me.ddlDiagnosticoNuevo.DataSource = ds
                    Me.ddlDiagnosticoNuevo.DataTextField = "DIADES"
                    Me.ddlDiagnosticoNuevo.DataBind()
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
            If Me.txtDiagnosticoAnti.Text = "" Then
                reportarAdvertencia("Los campos deben estar completos.")
            Else
                sql = "SELECT DIAGNOSTICO FROM " & database & "..DIAGNOSTICOS" &
                            " WHERE DIADES = '" & Me.ddlDiagnosticoNuevo.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                sql = "UPDATE " & database & "..RADICACIONES_RESULTADO_CARGA SET " &
                  " DIAGNOSTICO = '" & ds.Tables(0).Rows(0)("DIAGNOSTICO").ToString() & "' " &
                  " WHERE NO_RADICACION = '" & Session("numeroRadicado") & "' AND ESTADO_CARGA = 'Diagnostico no existe'"
                cls.Ejecutar(sql)
                ocultarProcesamientoOk()
                reportarExito("Se registró correctamente")
                Me.btnRegresar.Visible = True
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Dim origen As String = If(Session("origen") IsNot Nothing, Session("origen").ToString(), "")
            Session.Remove("origen")

            If origen = "ProcesoDriveTalma" Then
                Response.Redirect("~/ProcesoDriveTalma.aspx?desde=RegistrarEmpleados", False)
            ElseIf origen = "ProcesoDriveFundacion" Then
                Response.Redirect("~/ProcesoDriveFundacion.aspx?desde=RegistrarEmpleados", False)
            Else
                Response.Redirect("~/ListadoCargaIncapacidad.aspx", False)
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