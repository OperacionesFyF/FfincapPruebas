Public Class RegistrarAreas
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
            Dim area As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                area = Session("turno")
                If area <> "" Then
                    Me.hdfArea.Value = area
                    cargardetalle()
                End If
                Session.Remove("turno")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim nuevoRegistro As Boolean = hdfArea.Value = "0"
            Dim nombreArea As String = txtNombreArea.Text.Trim()
            If String.IsNullOrWhiteSpace(nombreArea) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Return
            End If
            If nuevoRegistro Then
                If ExisteNombreArea(nombreArea) Then
                    reportarAdvertencia($"Ya existe un área con el nombre '{nombreArea}'.")
                    Return
                End If
                Dim insertSql As New StringBuilder()
                insertSql.Append("INSERT INTO ").Append(database).Append("..AREAS (NOMBRE_AREA) ")
                insertSql.Append("VALUES ('").Append(nombreArea).Append("')")
                cls.Ejecutar(insertSql.ToString())
                ocultarProcesamientoOk()
                reportarExito("Se registró correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoAreas.aspx'; }, 3000);", True)
            Else
                Dim areaId As String = Me.hdfArea.Value
                Dim sqlExisteUpdate As String = $"SELECT COUNT(*) FROM {database}..AREAS WHERE UPPER(NOMBRE_AREA) = '{nombreArea.ToUpper()}' AND AREA <> '{areaId}'"
                Dim resultadoUpdate As Integer = Convert.ToInt32(cls.EjecutarScalar(sqlExisteUpdate))
                If resultadoUpdate > 0 Then
                    reportarAdvertencia($"Ya existe un área diferente con el nombre '{nombreArea}'.")
                    Return
                End If
                Dim updateSql As New StringBuilder()
                updateSql.Append("UPDATE ").Append(database).Append("..AREAS SET ")
                updateSql.Append("NOMBRE_AREA = '").Append(nombreArea).Append("' ")
                updateSql.Append("WHERE AREA = '").Append(areaId).Append("'")
                cls.Ejecutar(updateSql.ToString())
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoAreas.aspx'; }, 3000);", True)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function ExisteNombreArea(nombre As String) As Boolean
        Dim sqlExiste As String = $"SELECT COUNT(*) FROM {database}..AREAS WHERE UPPER(NOMBRE_AREA) = '{nombre.ToUpper()}'"
        Dim resultado As Integer = Convert.ToInt32(cls.EjecutarScalar(sqlExiste))
        Return resultado > 0
    End Function
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            Dim areaId As String = Me.hdfArea.Value
            Dim deleteSql As New StringBuilder()
            deleteSql.Append("DELETE FROM ").Append(database).Append("..AREAS ")
            deleteSql.Append("WHERE AREA = '").Append(areaId).Append("'")
            cls.Ejecutar(deleteSql.ToString())
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente la Área seleccionada.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoAreas.aspx'; }, 3000);", True)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim codigoArea As String
            Dim nombreArea As String
            sql = "SELECT * FROM" &
                " " & database & "..AREAS " &
                " WHERE AREA = '" & Me.hdfArea.Value & "'"
            ds = cls.CrearDS(sql)
            codigoArea = CInt(ds.Tables(0).Rows(0).Item("AREA"))
            nombreArea = ds.Tables(0).Rows(0).Item("NOMBRE_AREA").ToString
            Me.txtArea.Text = codigoArea
            Me.txtNombreArea.Text = nombreArea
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