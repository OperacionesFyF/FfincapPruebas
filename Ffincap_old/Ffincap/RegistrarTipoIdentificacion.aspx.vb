Public Class RegistrarTipoIdentificacion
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
            Dim codIdentificacion As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                codIdentificacion = Session("tipo")
                If codIdentificacion <> "" Then
                    Me.hdfIdentificacion.Value = codIdentificacion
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
            Dim nuevoRegistro As Boolean = Me.hdfIdentificacion.Value = "0"
            Dim usuario As String = Session("usuario")
            Dim tipoIdentificacion As String = Me.txtIdentificacion.Text.Trim.ToUpper()
            Dim descripcion As String = Me.txtDescripcion.Text.Trim()
            If String.IsNullOrWhiteSpace(tipoIdentificacion) OrElse String.IsNullOrWhiteSpace(descripcion) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If
            If nuevoRegistro Then
                If ExisteTipoIdentificacion(tipoIdentificacion) Then
                    reportarAdvertencia($"Ya existe un tipo de identificación con el valor '{tipoIdentificacion}'.")
                    Exit Sub
                End If
                RegistrarTipoIdentificacion(tipoIdentificacion, descripcion, usuario)
                reportarExito("Se registró correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoTipoIdentificacion.aspx'; }, 3000);", True)
            Else
                ActualizarTipoIdentificacion(Me.hdfIdentificacion.Value, descripcion, usuario)
                reportarExito("Se actualizó correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoTipoIdentificacion.aspx'; }, 3000);", True)
            End If
            ocultarProcesamientoOk()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            Dim tipoIdentificacion As String = Me.hdfIdentificacion.Value
            Dim usuario As String = Session("usuario")
            RegistrarLog($"Eliminación del tipo de identificación: {tipoIdentificacion}", usuario, "EliminarTipoIdentificacion")
            sql = $"DELETE FROM {database}..TIPOS_IDENTIFICACION WHERE TIPO_IDENTIFICACION = '{tipoIdentificacion}'"
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el tipo de identificación seleccionado.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoTipoIdentificacion.aspx'; }, 3000);", True)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub RegistrarTipoIdentificacion(tipo As String, descripcion As String, usuario As String)
        sql = $"INSERT INTO {database}..TIPOS_IDENTIFICACION (TIPO_IDENTIFICACION, DESCRIPCION_IDENTIFICACION) " &
          $"VALUES ('{tipo}', '{descripcion}')"
        cls.Ejecutar(sql)
        RegistrarLog($"Registro de nuevo tipo de identificación: {tipo}", usuario, "RegistrarTipoIdentificacion")
    End Sub
    Private Sub ActualizarTipoIdentificacion(tipo As String, descripcion As String, usuario As String)
        sql = $"UPDATE {database}..TIPOS_IDENTIFICACION " &
          $"SET DESCRIPCION_IDENTIFICACION = '{descripcion}' " &
          $"WHERE TIPO_IDENTIFICACION = '{tipo}'"
        cls.Ejecutar(sql)
        RegistrarLog($"Actualización del tipo de identificación: {tipo}", usuario, "ActualizarTipoIdentificacion")
    End Sub
    Private Sub RegistrarLog(mensaje As String, usuario As String, proceso As String)
        Dim logSql As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           $"VALUES ('{mensaje}', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '{usuario}', '{proceso}')"
        cls.Ejecutar(logSql)
    End Sub
    Private Function ExisteTipoIdentificacion(tipo As String) As Boolean
        Dim sqlExiste As String = $"SELECT COUNT(*) FROM {database}..TIPOS_IDENTIFICACION WHERE TIPO_IDENTIFICACION = '{tipo}'"
        Dim resultado As Integer = Convert.ToInt32(cls.EjecutarScalar(sqlExiste))
        Return resultado > 0
    End Function
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim tipoIdentificacion As String = Me.hdfIdentificacion.Value
            If String.IsNullOrEmpty(tipoIdentificacion) Then
                reportarAdvertencia("No se ha especificado el tipo de identificación.")
                Exit Sub
            End If
            sql = $"SELECT TIPO_IDENTIFICACION, DESCRIPCION_IDENTIFICACION FROM {database}..TIPOS_IDENTIFICACION " &
              $"WHERE TIPO_IDENTIFICACION = '{tipoIdentificacion}'"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No se encontró el tipo de identificación solicitado.")
                Exit Sub
            End If
            Dim fila As DataRow = ds.Tables(0).Rows(0)
            Me.txtIdentificacion.Text = fila("TIPO_IDENTIFICACION").ToString()
            Me.txtDescripcion.Text = fila("DESCRIPCION_IDENTIFICACION").ToString()
            Me.txtIdentificacion.Enabled = False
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