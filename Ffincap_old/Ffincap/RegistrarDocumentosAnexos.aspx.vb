Public Class RegistrarDocumentosAnexos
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
            Dim docAnexo As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                docAnexo = Session("tipo")
                If docAnexo <> "" Then
                    Me.hdfDocAnexo.Value = docAnexo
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
            Dim nuevoRegistro As Boolean = Me.hdfDocAnexo.Value = "0"
            Dim descripcionDocAnexo As String = Me.txtNomDocAnexo.Text.Trim()
            If nuevoRegistro Then
                If descripcionDocAnexo = "" Then
                    reportarAdvertencia("Todos los campos deben estar completos.")
                Else
                    sql = "SELECT COUNT(*) FROM " & database & "..DOCUMENTOS_ANEXOS " &
                      "WHERE DESCRIPCION_DOCUMENTO_ANEXO = '" & descripcionDocAnexo & "'"
                    Dim count As Integer = Convert.ToInt32(cls.EjecutarScalar(sql))

                    If count > 0 Then
                        reportarAdvertencia("El documento con esa descripción ya existe.")
                    Else
                        sql = "INSERT INTO " & database & "..DOCUMENTOS_ANEXOS (DESCRIPCION_DOCUMENTO_ANEXO) " &
                          "VALUES ('" & descripcionDocAnexo & "')"
                        cls.Ejecutar(sql)
                        ocultarProcesamientoOk()
                        reportarExito("Se registró correctamente")
                        ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoDocumentosAnexos.aspx'; }, 3000);", True)
                    End If
                End If
            Else
                sql = "UPDATE " & database & "..DOCUMENTOS_ANEXOS SET " &
                  "DESCRIPCION_DOCUMENTO_ANEXO = '" & descripcionDocAnexo & "' " &
                  "WHERE DOCUMENTO_ANEXO = '" & Me.hdfDocAnexo.Value & "'"
                cls.Ejecutar(sql)
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoDocumentosAnexos.aspx'; }, 3000);", True)

            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..DOCUMENTOS_ANEXOS WHERE DOCUMENTO_ANEXO ='" & Me.hdfDocAnexo.Value & "'"
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el documento anexo seleccionado.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoDocumentosAnexos.aspx'; }, 3000);", True)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim codDocAnexo As Integer
            Dim nomDocAnexo As String
            sql = "SELECT * FROM" &
                " " & database & "..DOCUMENTOS_ANEXOS " &
                " WHERE DOCUMENTO_ANEXO = '" & Me.hdfDocAnexo.Value & "'"
            ds = cls.CrearDS(sql)
            codDocAnexo = CInt(ds.Tables(0).Rows(0).Item("DOCUMENTO_ANEXO"))
            nomDocAnexo = ds.Tables(0).Rows(0).Item("DESCRIPCION_DOCUMENTO_ANEXO").ToString
            Me.txtDocAnexo.Text = codDocAnexo
            Me.txtNomDocAnexo.Text = nomDocAnexo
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