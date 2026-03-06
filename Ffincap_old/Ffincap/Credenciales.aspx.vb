Public Class Credenciales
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
            Dim Credenciales As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                Credenciales = Session("Credenciales")
                If Credenciales <> "" Then
                    Me.hdfAfps.Value = Credenciales
                    cargardetalle()
                End If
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
            Dim Correo As String = Me.txtCorreo.Text.Trim()
            Dim tenantId As String = Me.txtClave.Text.Trim()
            Dim clientId As String = Me.txtHost.Text.Trim()
            Dim clientSecret As String = Me.TxtPuerto.Text.Trim()
            Dim Metodo As String = Me.TxtMetodo.Text.Trim()

            Dim camposVacios As Boolean = String.IsNullOrEmpty(tenantId) OrElse
                                      String.IsNullOrEmpty(clientId) OrElse
                                      String.IsNullOrEmpty(clientSecret) OrElse
                                      String.IsNullOrEmpty(Metodo)
            If camposVacios Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If

            If nuevoRegistro Then
                sql = "INSERT INTO " & database & "..ConfiguracionCorreo (Correo,tenantId,clientId,clientSecret,Metodo) " &
                      "VALUES ('" & Correo & "', '" & tenantId & "', '" & clientId & "', '" & clientSecret & "', '" & Metodo & "')"
                reportarExito("Se registró correctamente")
            Else
                sql = "UPDATE " & database & "..ConfiguracionCorreo SET " &
              "Correo = '" & Correo & "', " &
              "tenantId = '" & tenantId & "', " &
              "clientId = '" & clientId & "', " &
              "clientSecret = '" & clientSecret & "', " &
              "Metodo = '" & Metodo & "' " &
              "WHERE Id = '" & Me.hdfAfps.Value & "'"
                reportarExito("Se actualizó correctamente")
            End If

            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            Session.Remove("Credenciales")

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..ConfiguracionCorreo WHERE Id = '" & Me.hdfAfps.Value & "'"
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el correo seleccionada.")
            Session.Remove("Credenciales")
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim Id As String
            Dim Correo As String
            Dim tenantId As String
            Dim ClientID As String
            Dim clientSecret As String
            Dim metodo As String
            sql = "SELECT * FROM" &
                " " & database & "..ConfiguracionCorreo " &
                " WHERE Id = '" & Me.hdfAfps.Value & "'"
            ds = cls.CrearDS(sql)
            Id = ds.Tables(0).Rows(0).Item("Id").ToString
            Correo = ds.Tables(0).Rows(0).Item("Correo").ToString
            tenantId = ds.Tables(0).Rows(0).Item("tenantId").ToString
            ClientID = ds.Tables(0).Rows(0).Item("clientId").ToString
            clientSecret = ds.Tables(0).Rows(0).Item("clientSecret").ToString
            metodo = ds.Tables(0).Rows(0).Item("Metodo").ToString
            Me.txtAfp.Text = Id
            Me.txtCorreo.Text = Correo
            Me.txtClave.Text = tenantId
            Me.txtHost.Text = ClientID
            Me.TxtPuerto.Text = clientSecret
            Me.TxtMetodo.Text = metodo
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