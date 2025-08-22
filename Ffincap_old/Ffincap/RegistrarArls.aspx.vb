Public Class RegistrarArls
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
            Dim arl As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                arl = Session("arl")
                If arl <> "" Then
                    Me.hdfArl.Value = arl
                    cargardetalle()
                End If
                Session.Remove("arl")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim nuevoRegistro As Boolean = hdfArl.Value = "0"
            Dim nombreArl As String = txtNombreArl.Text.Trim()
            Dim prefijo As String = txtPrefijo.Text.Trim()
            Dim seclot As String = txtSeclot.Text.Trim()
            If String.IsNullOrWhiteSpace(nombreArl) OrElse String.IsNullOrWhiteSpace(prefijo) OrElse String.IsNullOrWhiteSpace(seclot) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Return
            End If
            If nuevoRegistro Then
                sql = "SELECT COUNT(*) FROM " & database & "..ARLS WHERE NOMBRE_ARL = '" & nombreArl & "'"
                Dim cantidadExistente As Integer = Convert.ToInt32(cls.EjecutarScalar("SELECT COUNT(*) FROM " & database & "..ARLS WHERE NOMBRE_ARL = '" & nombreArl & "'"))
                If cantidadExistente > 0 Then
                    reportarAdvertencia("Ya existe una ARL con el nombre: " & nombreArl)
                    Return
                End If
                Dim queryInsert As New StringBuilder()
                queryInsert.Append("INSERT INTO ").Append(database).Append("..ARLS (NOMBRE_ARL, PREFIJ, SECLOT) ")
                queryInsert.Append("VALUES ('").Append(nombreArl).Append("', '").Append(prefijo).Append("', '").Append(seclot).Append("')")
                cls.Ejecutar(queryInsert.ToString())
                ocultarProcesamientoOk()
                reportarExito("Se registró correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoArls.aspx'; }, 3000);", True)
            Else
                Dim arlId As String = Me.hdfArl.Value
                Dim queryUpdate As New StringBuilder()
                queryUpdate.Append("UPDATE ").Append(database).Append("..ARLS SET ")
                queryUpdate.Append("NOMBRE_ARL = '").Append(nombreArl).Append("', ")
                queryUpdate.Append("PREFIJ = '").Append(prefijo).Append("', ")
                queryUpdate.Append("SECLOT = '").Append(seclot).Append("' ")
                queryUpdate.Append("WHERE ARL = '").Append(arlId).Append("'")
                cls.Ejecutar(queryUpdate.ToString())
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoArls.aspx'; },3000);", True)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            Dim arlId As String = Me.hdfArl.Value
            Dim queryDelete As New StringBuilder()
            queryDelete.Append("DELETE FROM ").Append(database).Append("..ARLS ")
            queryDelete.Append("WHERE ARL = '").Append(arlId).Append("'")
            cls.Ejecutar(queryDelete.ToString())
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente la ARL seleccionada.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoArls.aspx'; }, 3000);", True)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim codigoArl As String
            Dim nombreArl As String
            Dim prefijo As String
            Dim seclot As String
            sql = "SELECT * FROM" &
                " " & database & "..arls " &
                " WHERE arl = '" & Me.hdfArl.Value & "'"
            ds = cls.CrearDS(sql)
            codigoArl = ds.Tables(0).Rows(0).Item("ARL").ToString
            nombreArl = ds.Tables(0).Rows(0).Item("NOMBRE_ARL").ToString
            prefijo = ds.Tables(0).Rows(0).Item("PREFIJ").ToString
            seclot = ds.Tables(0).Rows(0).Item("SECLOT").ToString
            Me.txtArl.Text = codigoArl
            Me.txtNombreArl.Text = nombreArl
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