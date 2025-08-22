Public Class RegistrarAfps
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
            Dim afp As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                afp = Session("afp")
                If afp <> "" Then
                    Me.hdfAfps.Value = afp
                    cargardetalle()
                End If
                Session.Remove("afp")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim nuevoRegistro As Boolean = (Me.hdfAfps.Value = "0")
            Dim nombre As String = Me.txtNombreDescripcion.Text.Trim()
            Dim prefijo As String = Me.txtPrefijo.Text.Trim().ToUpper()
            Dim seclot As String = Me.txtSeclot.Text.Trim()
            If nombre = "" Or prefijo = "" Or seclot = "" Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If
            If nuevoRegistro Then

                If ExisteNombreAfp(nombre) Then
                    reportarAdvertencia($"Ya exisste un afp con el nombre '{nombre}'.")
                    Return
                End If
                sql = "INSERT INTO " & database & "..afps (Nombre_afp, PREFIJ, SECLOT) " &
                  "VALUES ('" & nombre & "', '" & prefijo & "', '" & seclot & "')"
                reportarExito("Se registró correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoAfps.aspx'; }, 3000);", True)
            Else
                sql = "UPDATE " & database & "..afps SET " &
                  "Nombre_afp = '" & nombre & "', " &
                  "PREFIJ = '" & prefijo & "', " &
                  "SECLOT = '" & seclot & "' " &
                  "WHERE AFP = '" & Me.hdfAfps.Value & "'"
                reportarExito("Se actualizó correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoAfps.aspx'; }, 3000);", True)
            End If
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function ExisteNombreAfp(nombre As String) As Boolean
        Dim sqlExiste As String = $"SELECT COUNT(*) FROM {database}..afps WHERE UPPER(Nombre_afp) = '{nombre.ToUpper()}'"
        Dim resultado As Integer = Convert.ToInt32(cls.EjecutarScalar(sqlExiste))
        Return resultado > 0
    End Function
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..afps WHERE AFP = '" & Me.hdfAfps.Value & "'"
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente la Afp seleccionada.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoAfps.aspx'; }, 3000);", True)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim idafp As String
            Dim descripcion As String
            Dim prefijo As String
            Dim seclot As String
            sql = "SELECT * FROM" &
                " " & database & "..afps " &
                " WHERE afp = '" & Me.hdfAfps.Value & "'"
            ds = cls.CrearDS(sql)
            idafp = ds.Tables(0).Rows(0).Item("Afp").ToString
            descripcion = ds.Tables(0).Rows(0).Item("Nombre_afp").ToString
            prefijo = ds.Tables(0).Rows(0).Item("PREFIJ").ToString
            seclot = ds.Tables(0).Rows(0).Item("SECLOT").ToString
            Me.txtAfp.Text = idafp
            Me.txtNombreDescripcion.Text = descripcion
            Me.txtPrefijo.Text = prefijo
            Me.txtSeclot.Text = seclot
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