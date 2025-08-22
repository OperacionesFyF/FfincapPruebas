Imports System.Web.UI
Public Class RegistrarEps
    Inherits Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Public insertado As String = "0"
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

#End Region
#Region "Acciones Forma"
    Public Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            Dim codEps As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                codEps = Session("eps")
                If codEps <> "" Then
                    Me.hdfEps.Value = codEps
                    cargardetalle()
                End If
                Session.Remove("eps")
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Public Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim nuevoRegistro As Boolean = Me.hdfEps.Value = "0"
            If String.IsNullOrWhiteSpace(Me.txtNombreEps.Text) OrElse
           String.IsNullOrWhiteSpace(Me.txtPrefijo.Text) OrElse
           String.IsNullOrWhiteSpace(Me.txtSeclot.Text) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If
            If nuevoRegistro Then
                sql = "SELECT COUNT(*) FROM " & database & "..EPSS WHERE NOMBRE_EPS = '" & txtNombreEps.Text.Trim() & "'"
            Else
                sql = "SELECT COUNT(*) FROM " & database & "..EPSS WHERE NOMBRE_EPS = '" & txtNombreEps.Text.Trim() & "' AND EPS <> '" & hdfEps.Value & "'"
            End If
            Dim count As Integer = Convert.ToInt32(cls.EjecutarScalar(sql))
            If count > 0 Then
                reportarAdvertencia("Ya existe una EPS con ese nombre.")
                Exit Sub
            End If
            If nuevoRegistro Then
                sql = "INSERT INTO " & database & "..EPSS (NOMBRE_EPS, PREFIJ, SECLOT) " &
                  "VALUES ('" & txtNombreEps.Text.Trim() & "', '" & txtPrefijo.Text.Trim().ToUpper() & "', '" & txtSeclot.Text.Trim() & "')"
                cls.Ejecutar(sql)
                reportarExito("Se registró correctamente.")
            Else
                sql = "UPDATE " & database & "..EPSS SET " &
                  "NOMBRE_EPS = '" & txtNombreEps.Text.Trim() & "', " &
                  "PREFIJ = '" & txtPrefijo.Text.Trim().ToUpper() & "', " &
                  "SECLOT = '" & txtSeclot.Text.Trim() & "' " &
                  "WHERE EPS = '" & hdfEps.Value & "'"
                cls.Ejecutar(sql)
                reportarExito("Se actualizó correctamente.")
            End If
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoEps.aspx'; }, 3000);", True)
            ocultarProcesamientoOk()
        Catch ex As Exception
            reportarError("Error al registrar o actualizar la EPS: " & ex.Message)
        End Try
    End Sub

    Public Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            Dim codigoEps As String = Me.hdfEps.Value
            If String.IsNullOrWhiteSpace(codigoEps) Then
                reportarAdvertencia("No se ha seleccionado una EPS válida para eliminar.")
                Exit Sub
            End If
            sql = "DELETE FROM " & database & "..EPSS WHERE EPS = '" & codigoEps & "'"
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente la EPS seleccionada.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoEps.aspx'; }, 6000);", True)

        Catch ex As Exception
            reportarError("Error al eliminar EPS: " & ex.Message)
        End Try
    End Sub
#End Region

#Region "Funciones usuario"

    Public Sub cargardetalle()
        Try
            Dim codigoEps As Integer
            Dim nombreEps As String
            Dim prefijo As String
            Dim seclot As Integer

            sql = "SELECT * FROM" &
                " " & database & "..EPSS " &
                " WHERE EPS = '" & Me.hdfEps.Value & "'"
            ds = cls.CrearDS(sql)
            codigoEps = CInt(ds.Tables(0).Rows(0).Item("EPS"))
            nombreEps = ds.Tables(0).Rows(0).Item("NOMBRE_EPS").ToString
            prefijo = ds.Tables(0).Rows(0).Item("PREFIJ").ToString
            seclot = CInt(ds.Tables(0).Rows(0).Item("SECLOT"))
            Me.txtEps.Text = codigoEps
            Me.txtNombreEps.Text = nombreEps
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

    Public Sub reportarError(ByVal pi_sError As String)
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

    Public Sub inicializarError()
        Try
            Me.lblError.Visible = False
            Me.imgError.Visible = False
        Catch ex As Exception
            Me.lblError.Text = ex.Message
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        End Try
    End Sub

    Public Sub reportarAdvertencia(ByVal pi_sMensaje As String)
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

    Public Sub inicializarAdvertencia()
        Try
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
        Catch ex As Exception
            Me.lblAdvertencia.Text = ex.Message
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        End Try
    End Sub

    Public Sub reportarExito(ByVal pi_sMensaje As String)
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

    Public Sub inicializarExito()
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