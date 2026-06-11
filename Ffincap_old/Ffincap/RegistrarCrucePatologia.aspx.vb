Public Class RegistrarCrucePatologia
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
            Dim crucePatol As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                crucePatol = Session("tipo")
                If crucePatol <> "" Then
                    Me.hdfPatologia.Value = crucePatol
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
            Dim nuevoRegistro As Boolean = Me.hdfPatologia.Value = "0"
            If nuevoRegistro Then
                If Me.txtNombrePatologia.Text = "" Then
                    reportarAdvertencia("Todos los campos deben estar completos.")
                Else
                    sql = "INSERT INTO " & database & "..CRUCE_PATOLOGIAS_2 (DESCRIPCION_CRUCE_PATOLOGIA) " &
                      " VALUES ('" & Me.txtNombrePatologia.Text & "')"
                    cls.Ejecutar(sql)
                    ocultarProcesamientoOk()
                    reportarExito("Se registró correctamente")
                    ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoCrucePatologia.aspx'; }, 6000);", True)
                End If
            Else
                sql = "UPDATE " & database & "..CRUCE_PATOLOGIAS_2 SET " &
                  " DESCRIPCION_CRUCE_PATOLOGIA = '" & Me.txtNombrePatologia.Text & "' " &
                  " WHERE CRUCE_PATOLOGIA = '" & Me.hdfPatologia.Value & "'"
                cls.Ejecutar(sql)
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoCrucePatologia.aspx'; }, 6000);", True)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..CRUCE_PATOLOGIAS_2 WHERE CRUCE_PATOLOGIA = '" & Me.hdfPatologia.Value & "'"
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el cruce de patología seleccionado.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoCrucePatologia.aspx'; }, 6000);", True)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim codCrucePatol As Integer
            Dim nomCrucePatol As String
            sql = "SELECT * FROM" &
                " " & database & "..CRUCE_PATOLOGIAS_2 " &
                " WHERE CRUCE_PATOLOGIA = '" & Me.hdfPatologia.Value & "'"
            ds = cls.CrearDS(sql)
            codCrucePatol = CInt(ds.Tables(0).Rows(0).Item("CRUCE_PATOLOGIA"))
            nomCrucePatol = ds.Tables(0).Rows(0).Item("DESCRIPCION_CRUCE_PATOLOGIA").ToString
            Me.txtPatologia.Text = codCrucePatol
            Me.txtNombrePatologia.Text = nomCrucePatol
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