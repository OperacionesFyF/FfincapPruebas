Public Class RegistrarCorrecFechas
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
            Dim noRadicado As String
            Dim id As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                noRadicado = Session("noRadicado")
                id = Session("id")
                If noRadicado <> "" And id <> "" Then
                    sql = "SELECT * FROM " & database & "..RADICACIONES_RESULTADO_CARGA " &
                        "WHERE NO_RADICACION = '" & noRadicado & "' AND " &
                        "ID = '" & id & "'"
                    ds = cls.CrearDS(sql)
                    Me.txtNit.Text = ds.Tables(0).Rows(0)("NIT").ToString()
                    Me.txtNumRadicado.Text = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                    Me.txtNumIdentidad.Text = ds.Tables(0).Rows(0)("NUMERO_IDENTIFICACION").ToString()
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
            If Me.txtFechaInicio.Text.ToString().Trim() <> "" AndAlso
           Me.txtFechaFin.Text.ToString().Trim() <> "" AndAlso
           Me.txtNit.Text.ToString().Trim() <> "" AndAlso
           Me.txtNumRadicado.Text.ToString().Trim() <> "" AndAlso
           Me.txtNumIdentidad.Text.ToString().Trim() <> "" Then
                Dim diasInt As Integer
                If Not Integer.TryParse(Me.txtDias.Text.ToString().Trim(), diasInt) Then
                    reportarError("El número de días debe ser un valor numérico válido.")
                    Exit Sub
                End If
                sql = "UPDATE " & database & "..RADICACIONES_RESULTADO_CARGA SET " &
                  "FECHA_INICIO_INCAPACIDAD = '" & CDate(Me.txtFechaInicio.Text).ToString("yyyy-MM-dd") & "', " &
                  "FECHA_FIN_INCAPACIDAD = '" & CDate(Me.txtFechaFin.Text).ToString("yyyy-MM-dd") & "', " &
                  "DIAS_INCAPACIDAD = '" & diasInt & "' " &
                  "WHERE NIT = '" & Me.txtNit.Text.Trim() & "' AND " &
                  "NO_RADICACION = '" & Me.txtNumRadicado.Text.Trim() & "' AND " &
                  "NUMERO_IDENTIFICACION = '" & Me.txtNumIdentidad.Text.Trim() & "' AND " &
                  "ESTADO_CARGA = 'Dias incorrectos'"
                cls.Ejecutar(sql)
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente")
                Me.btnRegresar.Visible = True
            Else
                reportarError("Todos los campos deben estar completos.")
            End If
        Catch ex As Exception
            reportarError("Error: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Dim origen As String = If(Session("origen") IsNot Nothing, Session("origen").ToString(), "")
            Session.Remove("origen")
            If origen = "ProcesoDriveFundacion" Then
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