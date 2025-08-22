Public Class RegistrarTipoContingencia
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

            Dim codTipoContingencia As String

            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then

                codTipoContingencia = Session("tipo")
                If codTipoContingencia <> "" Then
                    Me.hdfTipoContingencia.Value = codTipoContingencia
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
            Dim nuevoRegistro As Boolean = Me.hdfTipoContingencia.Value = "0"
            Dim descripcion As String = Me.txtDescripcion.Text.Trim()
            Dim usuario As String = Session("usuario")
            Dim tipoContingencia As String = Me.hdfTipoContingencia.Value

            If String.IsNullOrEmpty(descripcion) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If

            If nuevoRegistro Then
                RegistrarTipoContingencia(descripcion, usuario)
                reportarExito("Se registró correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoTipoContingencia.aspx'; }, 3000);", True)

            Else
                ActualizarTipoContingencia(tipoContingencia, descripcion, usuario)
                reportarExito("Se actualizó correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoTipoContingencia.aspx'; }, 3000);", True)
            End If

            ocultarProcesamientoOk()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            Dim tipoContingencia As String = Me.hdfTipoContingencia.Value
            Dim usuario As String = Session("usuario")

            RegistrarLog($"Eliminando tipo de contingencia: TIPO_CONTINGENCIA={tipoContingencia}", usuario, "EliminarTipoContingencia")

            sql = $"DELETE FROM {database}..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA = '{tipoContingencia}'"
            cls.Ejecutar(sql)

            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el rechazo seleccionado.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoTipoContingencia.aspx'; }, 3000);", True)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub RegistrarTipoContingencia(descripcion As String, usuario As String)
        sql = $"INSERT INTO {database}..TIPOS_CONTINGENCIAS (DESCRIPCION_TIPO_CONTINGENCIA) VALUES ('{descripcion}')"
        cls.Ejecutar(sql)

        RegistrarLog($"Nuevo tipo de contingencia creado: DESCRIPCION={descripcion}", usuario, "RegistrarTipoContingencia")
    End Sub
    Private Sub ActualizarTipoContingencia(tipo As String, descripcion As String, usuario As String)
        sql = $"UPDATE {database}..TIPOS_CONTINGENCIAS SET DESCRIPCION_TIPO_CONTINGENCIA = '{descripcion}' " &
          $"WHERE TIPO_CONTINGENCIA = '{tipo}'"
        cls.Ejecutar(sql)

        RegistrarLog($"Tipo de contingencia actualizado: TIPO_CONTINGENCIA={tipo}, NUEVA_DESCRIPCION={descripcion}", usuario, "ActualizarTipoContingencia")
    End Sub
    Private Sub RegistrarLog(mensaje As String, usuario As String, proceso As String)
        Dim logSql As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           $"VALUES ('{mensaje}', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), " &
                           $"'INFO', '{usuario}', '{proceso}')"
        cls.Ejecutar(logSql)
    End Sub


#End Region

#Region "Funciones usuario"

    Private Sub cargardetalle()
        Try
            Dim codTipoContingencia As Integer
            Dim descripcion As String

            sql = "SELECT * FROM" &
                " " & database & "..TIPOS_CONTINGENCIAS " &
                " WHERE TIPO_CONTINGENCIA = '" & Me.hdfTipoContingencia.Value & "'"
            ds = cls.CrearDS(sql)
            codTipoContingencia = CInt(ds.Tables(0).Rows(0).Item("TIPO_CONTINGENCIA"))
            descripcion = ds.Tables(0).Rows(0).Item("DESCRIPCION_TIPO_CONTINGENCIA").ToString
            Me.txtTipoContingencia.Text = codTipoContingencia
            Me.txtDescripcion.Text = descripcion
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