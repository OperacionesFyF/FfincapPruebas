Public Class RegistrarEmpresas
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
            If Not IsPostBack Then
                Dim sqll As String = "SELECT nit FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
                Dim dt As DataTable = cls.CrearDS(sqll).Tables(0)
                Dim nitEmpresa As String = String.Empty
                If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
                    nitEmpresa = dt.Rows(0)("nit").ToString()
                End If
                sql = "SELECT ha.codarl, a.NOMBRE_ARL " &
                  "FROM " & database & "..HISTORICO_ARLS ha " &
                  "INNER JOIN " & database & "..ARLS a ON ha.codarl = a.ARL " &
                  "WHERE ha.nit = '" & nitEmpresa & "' and ha.ESTADO=1"
                Dim ds As DataSet = cls.CrearDS(sql)
                If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    Dim arl As String = ds.Tables(0).Rows(0)("codarl").ToString()
                    lblCodEmpValor.Text = ds.Tables(0).Rows(0)("NOMBRE_ARL").ToString()
                    lblCodEmpValor.Visible = True
                    lblCodEmp.Visible = True
                End If
                Dim nit As String = Session("emp")
                inicializarAdvertencia()
                inicializarError()
                inicializarExito()
                If Not String.IsNullOrEmpty(nit) Then
                    Me.hdfNit.Value = nit
                    cargardetalle()
                End If
                Session.Remove("emp")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim nuevoRegistro As Boolean = Me.hdfNit.Value = "0"
            If String.IsNullOrWhiteSpace(Me.txtNit.Text) OrElse
           String.IsNullOrWhiteSpace(Me.txtNombreEmpresa.Text) OrElse
           String.IsNullOrWhiteSpace(Me.txtCodEmpresa.Text) Then
                reportarAdvertencia("Todos los campos deben estar completos .")
                Exit Sub
            End If
            If nuevoRegistro Then
                sql = "INSERT INTO " & database & "..EMPRESAS (NIT, EMPRESA, NOMFIR, DESCAR, CODEMP) " &
                  "VALUES ('" & Me.txtNit.Text & "', '" & Me.txtNombreEmpresa.Text.ToUpper() & "', '" &
                  Me.txtNombreFirma.Text.ToUpper() & "', '" & Me.txtDescar.Text.ToUpper() & "', '" &
                  Me.txtCodEmpresa.Text & "')"
                cls.Ejecutar(sql)
                reportarExito("Se registró correctamente.")
            Else
                sql = "UPDATE " & database & "..EMPRESAS SET " &
                  "EMPRESA = '" & Me.txtNombreEmpresa.Text.ToUpper() & "', " &
                  "NOMFIR = '" & Me.txtNombreFirma.Text.ToUpper() & "', " &
                  "DESCAR = '" & Me.txtDescar.Text.ToUpper() & "', " &
                  "CODEMP = '" & Me.txtCodEmpresa.Text & "' " &
                  "WHERE NIT = '" & Me.hdfNit.Value & "'"
                cls.Ejecutar(sql)
                reportarExito("Se registró correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoEmpresas.aspx'; }, 3000);", True)
            End If
            ocultarProcesamientoOk()
            Session.Remove("emp")
        Catch ex As Exception
            reportarError("Error al registrar o actualizar la empresa: " & ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim nit As String
            Dim nombreEmpresa As String
            Dim nombreFirma As String
            Dim descar As String
            Dim codEmp As Integer
            sql = "SELECT * FROM" &
                " " & database & "..EMPRESAS " &
                " WHERE NIT = '" & Me.hdfNit.Value & "'"
            ds = cls.CrearDS(sql)
            nit = ds.Tables(0).Rows(0).Item("NIT").ToString
            nombreEmpresa = ds.Tables(0).Rows(0).Item("EMPRESA").ToString
            nombreFirma = ds.Tables(0).Rows(0).Item("NOMFIR").ToString
            descar = ds.Tables(0).Rows(0).Item("DESCAR").ToString
            codEmp = CInt(ds.Tables(0).Rows(0).Item("CODEMP"))
            Me.txtNit.Text = nit
            Me.txtNombreEmpresa.Text = nombreEmpresa
            Me.txtNombreFirma.Text = nombreFirma
            Me.txtDescar.Text = descar
            Me.txtCodEmpresa.Text = codEmp
            Me.txtNit.Enabled = False
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = True
            Me.btnHisArl.Visible = True
            Me.lblCodEmpValor.Visible = True
            Me.lblCodEmp.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = True
            Me.btnHisArl.Visible = True
            Me.lblCodEmpValor.Visible = True
            Me.lblCodEmp.Visible = True

            Me.btnRegistrarArl.Visible = True

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub btnHisArl_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnHisArl.Click
        Try
            Response.Redirect("~/ListadoHistoricoArl.aspx?nit=" & Me.txtNit.Text, False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub btnRegistrarArl_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrarArl.Click
        Try
            Session("nit") = txtNit.Text
            Response.Redirect("~/RegistrarHistoricoArls.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim prefijos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "gv", "mvi", "check"}
            Dim content As System.Web.UI.Control = Page.FindControl("ContentPlaceHolder2")
            If content IsNot Nothing Then
                OcultarControles(content.Controls, prefijos)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub OcultarControles(ByVal controls As ControlCollection, ByVal prefijos As String())
        For Each ctrl As System.Web.UI.Control In controls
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