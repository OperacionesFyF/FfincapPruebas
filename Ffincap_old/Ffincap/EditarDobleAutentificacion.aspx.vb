Public Class EditarDobleAutentificacion
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not IsPostBack Then
            Dim Email As String = Session("email")
            Dim sql As String = "SELECT * FROM " & database & "..USUARIOS WHERE EMAIL = '" & Email & "'"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Dim fila As DataRow = ds.Tables(0).Rows(0)
                txtEmail.Text = fila("EMAIL").ToString()
                txtNombre.Text = fila("NOMBRE").ToString()
                txtTelefono.Text = fila("NUMTEL").ToString()
                txtIdPerfil.Text = fila("IDPERFIL").ToString()
                txtEstados.Text = fila("ESTADO").ToString()
                Dim estado As Boolean = Convert.ToBoolean(fila("DFA"))
                checkActivo.Checked = estado
                checkInactivo.Checked = Not estado
                hdfUsuario.Value = fila("EMAIL").ToString()
            End If
        End If
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim nuevoRegistro As Boolean = (hdfUsuario.Value = "0")
            Dim email As String = txtEmail.Text.Trim
            Dim nombre As String = txtNombre.Text.Trim.ToUpper()
            Dim telefono As String = txtTelefono.Text.Trim
            Dim perfilSeleccionado As String = txtIdPerfil.Text
            Dim EstadoSeleccionada As String = txtEstados.Text
            Dim activo As Boolean = checkActivo.Checked
            Dim inactivo As Boolean = checkInactivo.Checked
            If String.IsNullOrWhiteSpace(email) OrElse String.IsNullOrWhiteSpace(nombre) OrElse
           String.IsNullOrWhiteSpace(telefono) OrElse perfilSeleccionado = "" OrElse
           EstadoSeleccionada = "" OrElse (Not activo AndAlso Not inactivo) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If
            If activo AndAlso inactivo Then
                reportarAdvertencia("Debe seleccionar solo un estado para el usuario.")
                Exit Sub
            End If
            Dim estado As Integer = If(activo, 1, 0)
            sql = $"SELECT * FROM {database}..usuarios WHERE EMAIL = '{email}'"
            ds = cls.CrearDS(sql)
            Dim existeUsuario As Boolean = ds.Tables(0).Rows.Count = 1
            If nuevoRegistro Then
                If existeUsuario Then
                    reportarError("Ya existe el usuario.")
                Else
                    sql = $"INSERT INTO {database}..USUARIOS (EMAIL, IDPERFIL, CLAVE, CAMBIARCLAVE, NOMBRE, NUMTEL, ESTADO,DFA) " &
                      $"VALUES ('{email}', {perfilSeleccionado}, '', 1, '{nombre}', '{telefono}', {EstadoSeleccionada},{estado})"
                    cls.Ejecutar(sql)
                    ocultarProcesamientoOk()
                    reportarExito("Se registró correctamente el empleado.")
                    ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'DobleAutentificacion.aspx'; }, 3000);", True)
                End If
            Else
                sql = $"UPDATE {database}..USUARIOS SET " &
                      $"EMAIL = '{email.Replace("'", "''")}', " &
                      $"NOMBRE = '{nombre.Replace("'", "''")}', " &
                      $"NUMTEL = '{telefono.Replace("'", "''")}', " &
                      $"IDPERFIL = {perfilSeleccionado}, " &
                      $"ESTADO = {EstadoSeleccionada}, " &
                      $"DFA = {estado} " &
                      $"WHERE EMAIL = '{email.Replace("'", "''")}'"
                cls.Ejecutar(sql)
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'DobleAutentificacion.aspx'; }, 3000);", True)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..USUARIOS " &
                 " WHERE EMAIL ='" & Me.hdfUsuario.Value & "' "
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el usuario.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'DobleAutentificacion.aspx'; }, 3000);", True)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim Email As String = Session("email")
            Dim sql As String = "SELECT * FROM " & database & "..USUARIOS WHERE EMAIL = '" & Email & "'"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                Dim fila As DataRow = ds.Tables(0).Rows(0)
                txtEmail.Text = fila("EMAIL").ToString()
                txtNombre.Text = fila("NOMBRE").ToString()
                txtTelefono.Text = fila("NUMTEL").ToString()
                txtIdPerfil.Text = fila("IDPERFIL").ToString()
                If Not IsDBNull(fila("ESTADO")) Then
                    txtEstados.Text = fila("ESTADO").ToString()
                Else
                    txtEstados.Text = ""
                End If
                If Not IsDBNull(fila("DFA")) Then
                    Dim estado As Boolean = Convert.ToBoolean(fila("DFA"))
                    checkActivo.Checked = estado
                    checkInactivo.Checked = Not estado
                Else
                    checkActivo.Checked = False
                    checkInactivo.Checked = False
                End If
                hdfUsuario.Value = fila("EMAIL").ToString()
            Else
                reportarExito("No se encontró el usuario con el correo: " & Email)
            End If
        Catch ex As Exception
            reportarError("Error al cargar los datos: " & ex.Message)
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