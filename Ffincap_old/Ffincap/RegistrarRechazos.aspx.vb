Public Class RegistrarRechazos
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

            Dim codRechazo As String

            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then

                codRechazo = Session("tipo")
                If codRechazo <> "" Then
                    Me.hdfRechazo.Value = codRechazo
                    cargardetalle()
                End If
                Session.Remove("tipo")
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region

#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            If String.IsNullOrWhiteSpace(Me.txtDescripcion.Text) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If

            If String.IsNullOrEmpty(Me.rblActivo.SelectedValue) Then
                reportarAdvertencia("Debe seleccionar el estado (Activo/Inactivo).")
                Exit Sub
            End If

            Dim descripcion As String = Me.txtDescripcion.Text.ToUpper
            Dim activo As Integer = CInt(Me.rblActivo.SelectedValue)
            Dim usuario As String = Session("usuario")
            Dim fechaSql As String = "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time')"

            If Me.hdfRechazo.Value = "0" Then
                RegistrarNuevoTipoRechazo(descripcion, activo, usuario, fechaSql)
                reportarExito("Se registró correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoRechazos.aspx'; }, 3000);", True)
            Else
                ActualizarTipoRechazo(Me.hdfRechazo.Value, descripcion, activo, usuario, fechaSql)
                reportarExito("Se actualizó correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoRechazos.aspx'; }, 3000);", True)
            End If

            ocultarProcesamientoOk()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub RegistrarNuevoTipoRechazo(descripcion As String, activo As Integer, usuario As String, fechaSql As String)
        Dim sqlInsert As String = $"INSERT INTO {database}..TIPOSREC (DESREC, ACTIVOS) VALUES ('{descripcion}', {activo})"
        cls.Ejecutar(sqlInsert)

        Dim logSql As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                       $"VALUES ('Nuevo tipo de rechazo creado: DESREC={descripcion}, ACTIVOS={activo}', {fechaSql}, 'INFO', '{usuario}', 'RegistrarTipoRechazo')"
        cls.Ejecutar(logSql)
    End Sub

    Private Sub ActualizarTipoRechazo(codigo As String, descripcion As String, activo As Integer, usuario As String, fechaSql As String)
        Dim sqlUpdate As String = $"UPDATE {database}..TIPOSREC SET DESREC = '{descripcion}', ACTIVOS = {activo} WHERE CODREC = '{codigo}'"
        cls.Ejecutar(sqlUpdate)

        Dim logSql As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                       $"VALUES ('Tipo de rechazo actualizado: CODREC={codigo}, NUEVA_DESREC={descripcion}, ACTIVOS={activo}', {fechaSql}, 'INFO', '{usuario}', 'ActualizarTipoRechazo')"
        cls.Ejecutar(logSql)
    End Sub



    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..TIPOSREC WHERE CODREC='" & Me.hdfRechazo.Value & "'"
            cls.Ejecutar(sql)

            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el rechazo seleccionado.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoRechazos.aspx'; }, 3000);", True)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region

#Region "Funciones usuario"

    Private Sub cargardetalle()
        Try
            Dim codRechazo As Integer
            Dim descripcion As String
            Dim activo As Integer

            sql = "SELECT * FROM" &
            " " & database & "..TIPOSREC " &
            " WHERE CODREC = '" & Me.hdfRechazo.Value & "'"
            ds = cls.CrearDS(sql)

            codRechazo = CInt(ds.Tables(0).Rows(0).Item("CODREC"))
            descripcion = ds.Tables(0).Rows(0).Item("DESREC").ToString
            activo = CInt(ds.Tables(0).Rows(0).Item("ACTIVOS"))

            Me.txtCodRechazo.Text = codRechazo
            Me.txtDescripcion.Text = descripcion
            Me.rblActivo.SelectedValue = activo.ToString()

            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = True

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