Public Class RegistrarDiagnostico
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
            Dim diag As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                diag = Session("diag")
                If diag <> "" Then
                    Me.hdfDiag.Value = diag
                    cargardetalle()
                End If
                Session.Remove("diag")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim nuevoRegistro As Boolean = Me.hdfDiag.Value = "0"
            If nuevoRegistro Then
                If Me.txtDiagnostico.Text = "" Or Me.txtNombreDescripcion.Text = "" Or Me.txtCrucePatologia.Text = "" Or Me.txtDiades.Text = "" Or Me.txtTipoDx.Text = "" Then
                    reportarAdvertencia("Todos los campos deben estar completos.")
                    Exit Sub
                End If
                sql = "SELECT COUNT(*) FROM " & database & "..DIAGNOSTICOS WHERE DIAGNOSTICO = '" & Me.txtDiagnostico.Text.ToUpper() & "'"
                Dim existe As Integer = cls.EjecutarScalar(sql)
                If existe > 0 Then
                    reportarAdvertencia("Ya existe un diagnóstico con ese código.")
                    Exit Sub
                End If
                sql = "INSERT INTO " & database & "..DIAGNOSTICOS (DIAGNOSTICO, DESCRIPCION_DIAGNOSTICO, CRUCE_PATOLOGIA, DIADES, TIPODX) " &
                  "VALUES ('" & Me.txtDiagnostico.Text.ToUpper() & "', '" & Me.txtNombreDescripcion.Text.ToUpper() & "', '" & Me.txtCrucePatologia.Text & "', '" & Me.txtDiades.Text.ToUpper() & "', '" & Me.txtTipoDx.Text & "')"

                cls.Ejecutar(sql)
                ocultarProcesamientoOk()
                reportarExito("Se registró correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoDiagnosticos.aspx'; }, 3000);", True)
            Else
                sql = "UPDATE " & database & "..DIAGNOSTICOS SET " &
                  "DESCRIPCION_DIAGNOSTICO = '" & Me.txtNombreDescripcion.Text.ToUpper() & "', " &
                  "CRUCE_PATOLOGIA = '" & Me.txtCrucePatologia.Text & "', " &
                  "DIADES = '" & Me.txtDiades.Text.ToUpper() & "', " &
                  "TIPODX = '" & Me.txtTipoDx.Text & "' " &
                  "WHERE DIAGNOSTICO = '" & Me.hdfDiag.Value & "'"
                cls.Ejecutar(sql)
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoDiagnosticos.aspx'; }, 3000);", True)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..DIAGNOSTICOS WHERE DIAGNOSTICO = '" & Me.hdfDiag.Value & "'"
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el diagnóstico seleccionado.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoDiagnosticos.aspx'; }, 3000);", True)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim codigoDiag As String
            Dim descripcion As String
            Dim crucePatologia As Integer
            Dim diades As String
            Dim tipodx As Integer
            sql = "SELECT * FROM" &
                    " " & database & "..DIAGNOSTICOS " &
                    " WHERE DIAGNOSTICO = '" & Me.hdfDiag.Value & "'"
            ds = cls.CrearDS(sql)
            codigoDiag = ds.Tables(0).Rows(0).Item("DIAGNOSTICO").ToString
            descripcion = ds.Tables(0).Rows(0).Item("DESCRIPCION_DIAGNOSTICO").ToString
            crucePatologia = CInt(ds.Tables(0).Rows(0).Item("CRUCE_PATOLOGIA"))
            diades = ds.Tables(0).Rows(0).Item("DIADES").ToString
            tipodx = CInt(ds.Tables(0).Rows(0).Item("TIPODX"))
            Me.txtDiagnostico.Text = codigoDiag
            Me.txtNombreDescripcion.Text = descripcion
            Me.txtCrucePatologia.Text = crucePatologia
            Me.txtDiades.Text = diades
            Me.txtTipoDx.Text = tipodx
            Me.txtDiagnostico.Enabled = False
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