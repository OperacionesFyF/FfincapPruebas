Public Class RegistrarTipoAusencia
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
                Dim numRad As String = Session("numRadicado")
                Dim numIdent As String = Session("numIdent")

                If Not String.IsNullOrEmpty(numRad) Then
                    Me.txtNumRadicado.Text = numRad
                    Me.txtNumIdentidad.Text = numIdent

                    cargarDropDown(Me.ddlOriEnfermedad, "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES ORDER BY ORIGEN_ENFERMEDAD", "DESCRIPCION_ORIGEN_ENFERMEDAD")
                    cargarDropDown(Me.ddlTipoContin, "SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA IN ('1','4','5','6')", "DESCRIPCION_TIPO_CONTINGENCIA")
                    cargarDropDown(Me.ddlTipoAte, "SELECT DESCRIPCION_TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION", "DESCRIPCION_TIPO_ATENCION")
                    cargarDropDown(Me.ddlTramite, "SELECT DESCRIPCION_TRAMITE FROM " & database & "..TRAMITES WHERE TRAMITE = '1'", "DESCRIPCION_TRAMITE")
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub cargarDropDown(ddl As DropDownList, consultaSQL As String, campoTexto As String)
        Try
            Dim ds As DataSet = cls.CrearDS(consultaSQL)
            ddl.DataSource = ds
            ddl.DataTextField = campoTexto
            ddl.DataBind()
        Catch ex As Exception
            reportarError("Error al cargar dropdown: " & ex.Message)
        End Try
    End Sub


#End Region

#Region "Acciones objetos"

    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim origenEnfermedad As String = ObtenerCodigo("ORIGEN_ENFERMEDADES", "DESCRIPCION_ORIGEN_ENFERMEDAD", "ORIGEN_ENFERMEDAD", ddlOriEnfermedad.SelectedValue)
            Dim tipoContingencia As String = ObtenerCodigo("TIPOS_CONTINGENCIAS", "DESCRIPCION_TIPO_CONTINGENCIA", "TIPO_CONTINGENCIA", ddlTipoContin.SelectedValue)
            Dim tipoAtencion As String = ObtenerCodigo("TIPOS_ATENCION", "DESCRIPCION_TIPO_ATENCION", "TIPO_ATENCION", ddlTipoAte.SelectedValue)
            Dim tipoTramite As String = ObtenerCodigo("TRAMITES", "DESCRIPCION_TRAMITE", "TRAMITE", ddlTramite.SelectedValue)

            Dim resultadoTramite As String = ValidarCombinacion(origenEnfermedad, tipoContingencia, tipoAtencion, tipoTramite)

            If resultadoTramite = "ok" Then
                sql = $"UPDATE {database}..RADICACIONES_RESULTADO_CARGA SET ORIGEN_ENFERMEDAD = '{origenEnfermedad}', 
                    TIPO_CONTINGENCIA = '{tipoContingencia}', 
                    TIPO_ATENCION = '{tipoAtencion}', 
                    TRAMITE = '{tipoTramite}' 
                    WHERE NO_RADICACION = '{txtNumRadicado.Text}' 
                    AND NUMERO_IDENTIFICACION = '{txtNumIdentidad.Text}' 
                    AND ESTADO_CARGA = '{Session("estadoCarga")}'"
                cls.Ejecutar(sql)

                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente.")
                btnRegresar.Visible = True
            Else
                Select Case resultadoTramite
                    Case "origenIncon" : reportarAdvertencia("No coincide el origen de enfermedad.")
                    Case "contingenciaIncon" : reportarAdvertencia("No coincide el tipo de contingencia.")
                    Case "atencionIncon" : reportarAdvertencia("No coincide el tipo de atención.")
                    Case "tramiteIncon" : reportarAdvertencia("No coincide el trámite.")
                    Case Else : reportarAdvertencia("No concuerdan los datos.")
                End Select
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function ObtenerCodigo(tabla As String, campoDescripcion As String, campoCodigo As String, descripcion As String) As String
        Dim sql As String = $"SELECT {campoCodigo} FROM {database}..{tabla} WHERE {campoDescripcion} = '{descripcion}'"
        Dim ds As DataSet = cls.CrearDS(sql)
        Return If(ds.Tables(0).Rows.Count > 0, ds.Tables(0).Rows(0)(campoCodigo).ToString(), "")
    End Function

    Private Function ValidarCombinacion(origen As String, contingencia As String, atencion As String, tramite As String) As String
        ' Validaciones directas (basadas en tu lógica)
        If origen = "1" Then
            If contingencia = "1" Or contingencia = "4" Then
                If atencion = "1" Or atencion = "2" Then
                    If tramite = "1" Then Return "ok" Else Return "tramiteIncon"
                Else
                    Return "atencionIncon"
                End If
            ElseIf contingencia = "5" Then
                If atencion = "1" Or atencion = "2" Then
                    If tramite = "2" Then Return "ok" Else Return "tramiteIncon"
                Else
                    Return "atencionIncon"
                End If
            ElseIf contingencia = "6" Then
                If atencion = "1" Then
                    If tramite = "3" Then Return "ok" Else Return "tramiteIncon"
                Else
                    Return "atencionIncon"
                End If
            Else
                Return "contingenciaIncon"
            End If
        ElseIf origen = "2" Then
            If (contingencia = "2" Or contingencia = "3") And (atencion = "1" Or atencion = "2") Then
                If tramite = "1" Then Return "ok" Else Return "tramiteIncon"
            ElseIf contingencia <> "2" And contingencia <> "3" Then
                Return "contingenciaIncon"
            Else
                Return "atencionIncon"
            End If
        Else
            Return "origenIncon"
        End If
    End Function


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

    Protected Sub ddlOriEnfermedad_IndexChanged(sender As Object, e As EventArgs)
        Try
            Dim ordenOrigen = If(ddlOriEnfermedad.SelectedValue = "Comun", "ASC", "DESC")
            CargarCombo(ddlOriEnfermedad, $"SELECT DESCRIPCION_ORIGEN_ENFERMEDAD FROM {database}..ORIGEN_ENFERMEDADES ORDER BY ORIGEN_ENFERMEDAD {ordenOrigen}", "DESCRIPCION_ORIGEN_ENFERMEDAD")
            If ddlOriEnfermedad.SelectedValue = "Comun" Then
                CargarCombo(ddlTipoContin, $"SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA IN ('1','4','5','6')", "DESCRIPCION_TIPO_CONTINGENCIA")
                CargarCombo(ddlTramite, $"SELECT DESCRIPCION_TRAMITE FROM {database}..TRAMITES WHERE TRAMITE = '1'", "DESCRIPCION_TRAMITE")
            ElseIf ddlOriEnfermedad.SelectedValue = "Profesional" Then
                CargarCombo(ddlTipoContin, $"SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA IN ('2','3')", "DESCRIPCION_TIPO_CONTINGENCIA")
                CargarCombo(ddlTramite, $"SELECT DESCRIPCION_TRAMITE FROM {database}..TRAMITES WHERE TRAMITE = '1'", "DESCRIPCION_TRAMITE")
            End If
            CargarCombo(ddlTipoAte, $"SELECT DESCRIPCION_TIPO_ATENCION FROM {database}..TIPOS_ATENCION", "DESCRIPCION_TIPO_ATENCION")
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub CargarCombo(combo As DropDownList, sql As String, campoTexto As String)
        Dim ds As DataSet = cls.CrearDS(sql)
        combo.DataSource = ds
        combo.DataTextField = campoTexto
        combo.DataBind()
    End Sub


    Protected Sub ddlOriConting_IndexChanged(sender As Object, e As EventArgs)
        Try
            Dim tramiteId As String

            Select Case ddlTipoContin.SelectedValue
                Case "Maternidad"
                    tramiteId = "2"
                Case "Paternidad"
                    tramiteId = "3"
                Case Else
                    tramiteId = "1"
            End Select

            CargarCombo(ddlTramite, $"SELECT DESCRIPCION_TRAMITE FROM {database}..TRAMITES WHERE TRAMITE = '{tramiteId}'", "DESCRIPCION_TRAMITE")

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