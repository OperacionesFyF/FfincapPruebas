Public Class RegistrarCausalC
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
                ' Habilitar el campo código para nuevo registro
                Me.txtCodRechazo.Enabled = True
                Me.txtCodRechazo.Text = ""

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
            ' Validar que ambos campos estén completos
            If String.IsNullOrWhiteSpace(Me.txtCodRechazo.Text) Then
                reportarAdvertencia("El campo Código es obligatorio.")
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(Me.txtDescripcion.Text) Then
                reportarAdvertencia("El campo Descripción es obligatorio.")
                Exit Sub
            End If

            Dim codRechazo As String = Me.txtCodRechazo.Text.Trim()
            Dim descripcion As String = Me.txtDescripcion.Text.ToUpper()
            Dim usuario As String = Session("usuario")
            Dim fechaSql As String = "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time')"

            ' Verificar si el código ya existe (solo para nuevos registros)
            If Me.hdfRechazo.Value = "0" Then
                If VerificarCodigoExistente(codRechazo) Then
                    reportarAdvertencia("El código ingresado ya existe. Por favor, ingrese un código diferente.")
                    Exit Sub
                End If
                RegistrarNuevoTipoDevolucio(codRechazo, descripcion, usuario, fechaSql)
                reportarExito("Se registró correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoSinTramitar.aspx'; }, 3000);", True)
            Else
                ActualizarTipoRechazo(Me.hdfRechazo.Value, descripcion, usuario, fechaSql)
                reportarExito("Se actualizó correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoSinTramitar.aspx'; }, 3000);", True)
            End If

            ocultarProcesamientoOk()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub RegistrarNuevoTipoDevolucio(codRechazo As String, descripcion As String, usuario As String, fechaSql As String)
        ' Insertar con el código proporcionado por el usuario
        Dim sqlInsert As String = $"INSERT INTO {database}..TIPOSCAUST (CODSINTR, DESCRIPCIONSIT) VALUES ('{codRechazo}', '{descripcion}')"
        cls.Ejecutar(sqlInsert)

        Dim logSql As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           $"VALUES ('Nuevo tipo causal sin tramitar: CODSINTR={codRechazo}, DESCRIPCIONSIT={descripcion}', {fechaSql}, 'INFO', '{usuario}', 'RegistrarSinTramitar')"
        cls.Ejecutar(logSql)
    End Sub

    Private Function VerificarCodigoExistente(codRechazo As String) As Boolean
        Try
            Dim sqlCheck As String = $"SELECT COUNT(*) FROM {database}..TIPOSCAUST WHERE CODSINTR = '{codRechazo}'"
            Dim count As Integer = Convert.ToInt32(cls.EjecutarScalar(sqlCheck))
            Return count > 0
        Catch ex As Exception
            Return False
        End Try
    End Function

    Private Sub ActualizarTipoRechazo(codigo As String, descripcion As String, usuario As String, fechaSql As String)
        Dim sqlUpdate As String = $"UPDATE {database}..TIPOSCAUST SET DESCRIPCIONSIT = '{descripcion}' WHERE CODSINTR = '{codigo}'"
        cls.Ejecutar(sqlUpdate)

        Dim logSql As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           $"VALUES ('Tipo de causal sin tramitar actualizado: CODSINTR={codigo}, NUEVA_DESCRIPCIONSIT={descripcion}', {fechaSql}, 'INFO', '{usuario}', 'ActualizarTipoRechazo')"
        cls.Ejecutar(logSql)
    End Sub

    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..TIPOSCAUST WHERE CODSINTR='" & Me.hdfRechazo.Value & "'"
            cls.Ejecutar(sql)

            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el devolucion seleccionado.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoDevoluciones.aspx'; }, 3000);", True)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region

#Region "Funciones usuario"

    Private Sub cargardetalle()
        Try
            Dim codRechazo As String
            Dim descripcion As String

            sql = "SELECT * FROM" &
                " " & database & "..TIPOSCAUST " &
                " WHERE CODSINTR = '" & Me.hdfRechazo.Value & "'"
            ds = cls.CrearDS(sql)

            codRechazo = ds.Tables(0).Rows(0).Item("CODSINTR").ToString()
            descripcion = ds.Tables(0).Rows(0).Item("DESCRIPCIONSIT").ToString()

            Me.txtCodRechazo.Text = codRechazo
            Me.txtDescripcion.Text = descripcion

            ' Deshabilitar el campo código en modo edición
            Me.txtCodRechazo.Enabled = False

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