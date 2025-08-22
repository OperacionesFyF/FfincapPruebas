Public Class RegistrarHistoricoArls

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
            Dim id As String
            Dim cc As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                sql = "SELECT NOMBRE_ARL " &
                    " FROM " & database & "..ARLS "
                ds = cls.CrearDS(sql)
                Me.ddlArl.DataSource = ds
                Me.ddlArl.DataTextField = "NOMBRE_ARL"
                Me.ddlArl.DataBind()
                id = Session("id")
                cc = Session("nit")
                If cc <> "" Then
                    Me.hdfId.Value = "0"
                    Me.txtnit.Text = cc
                    Me.txtnit.Enabled = False
                ElseIf id <> "" Then
                    Me.hdfId.Value = id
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
            Dim nuevoRegistro As Boolean = Me.hdfId.Value = "0"
            Dim estado As Integer = 0
            Dim nit As String = Me.txtnit.Text.Trim()
            Dim fechaIni As String = Me.txtFecIniArl.Text
            Dim fechaFin As String = Me.txtFecFinArl.Text
            If String.IsNullOrEmpty(nit) OrElse String.IsNullOrEmpty(Me.ddlArl.SelectedValue) OrElse
           String.IsNullOrEmpty(fechaIni) OrElse
           (Not Me.checkActivo.Checked And Not Me.checkInactivo.Checked) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If
            If Me.checkActivo.Checked And Me.checkInactivo.Checked Then
                reportarAdvertencia("Debe seleccionar solo un estado para la EPS del usuario")
                Exit Sub
            End If
            Dim ARL As String = obtenerARL(Me.ddlArl.SelectedValue)
            If String.IsNullOrEmpty(ARL) Then
                reportarError("No se pudo obtener el código ARL.")
                Exit Sub
            End If
            If nuevoRegistro Then
                If Not existeHistorico(nit) Then
                    nit = obtenerNIT(Session("empresa").ToString()) ' ? Sin Dim
                    Dim ArlAntigua As String = obtenerARLAntigua(nit)


                    If Not String.IsNullOrEmpty(ArlAntigua) Then
                        Dim hoy As String = DateTime.Now.ToString("yyyy-MM-dd")
                        insertarHistorico(nit, ArlAntigua, hoy, hoy, 1)
                    End If
                End If
                If Me.checkActivo.Checked Then
                    estado = 1
                    Dim dsAnt As DataSet = cls.CrearDS("SELECT FECHA_INICIAL FROM " & database & "..HISTORICO_ARLS WHERE NIT= '" & nit & "' AND ESTADO = '1'")
                    If dsAnt.Tables(0).Rows.Count > 0 Then
                        Dim fechaAnt As Date = CDate(dsAnt.Tables(0).Rows(0)("FECHA_INICIAL"))
                        If fechaAnt >= CDate(fechaIni) Then
                            reportarAdvertencia("La fecha inicial es igual o menor a la fecha incial de su actual arl.")
                            Exit Sub
                        End If
                        Dim fechaCierre As String = CDate(fechaIni).AddDays(-1).ToString("yyyy-MM-dd")
                        cls.Ejecutar("UPDATE " & database & "..HISTORICO_ARLS SET FECHA_FINAL = '" & fechaCierre & "' WHERE NIT = '" & nit & "' AND ESTADO = '1'")
                        cls.Ejecutar("UPDATE " & database & "..HISTORICO_ARLS SET ESTADO = '0' WHERE NIT = '" & nit & "'")
                        cls.Ejecutar("UPDATE " & database & "..EMPLEADO SET CODARL = '" & ARL & "' WHERE NIT_EMPRESA = '" & nit & "'")
                        cls.Ejecutar("UPDATE " & database & "..EMPRESAS SET ARL = '" & ARL & "' WHERE NIT = '" & nit & "'")
                    End If
                End If
                insertarHistorico(nit, ARL, fechaIni, fechaFin, estado)
                cls.Ejecutar("UPDATE " & database & "..EMPRESAS SET ARL = '" & ARL & "' WHERE NIT  = '" & nit & "'")
                ocultarProcesamientoOk()
                reportarExito("Se registró correctamente")
            Else
                If Me.checkActivo.Checked Then
                    estado = 1
                    cls.Ejecutar("UPDATE " & database & "..HISTORICO_ARLS SET ESTADO = '0' WHERE NIT = '" & nit & "'")
                    cls.Ejecutar("UPDATE " & database & "..EMPLEADO SET CODARL = '" & ARL & "' WHERE NIT_EMPRESA  = '" & nit & "'")
                    cls.Ejecutar("UPDATE " & database & "..EMPRESAS SET ARL = '" & ARL & "' WHERE NIT  = '" & nit & "'")
                End If
                Dim sqlUpdate As String = "UPDATE " & database & "..HISTORICO_ARLS SET " &
                "CODARL = '" & ARL & "', " &
                "FECHA_INICIAL = '" & fechaIni & "', " &
                "FECHA_FINAL = '" & fechaFin & "', " &
                "ESTADO = '" & estado & "' " &
                "WHERE ID = '" & Session("id").ToString() & "'"
                cls.Ejecutar(sqlUpdate)
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function obtenerARL(nombreArl As String) As String
        Dim ds = cls.CrearDS("SELECT ARL FROM " & database & ".. ARLS WHERE NOMBRE_ARL = '" & nombreArl & "'")
        If ds.Tables(0).Rows.Count > 0 Then
            Return ds.Tables(0).Rows(0)("ARL").ToString()
        End If
        Return ""
    End Function
    Private Function obtenerNIT(codEmp As String) As String
        Dim ds = cls.CrearDS("SELECT NIT FROM " & database & "..empresas WHERE CODEMP = '" & codEmp & "'")
        If ds.Tables(0).Rows.Count > 0 Then
            Return ds.Tables(0).Rows(0)("NIT").ToString()
        End If
        Return ""
    End Function
    Private Function obtenerARLAntigua(nit As String) As String
        Dim sql = "SELECT ARL FROM " & database & "..EMPRESAS WHERE NIT= '" & nit & "'"
        Dim ds = cls.CrearDS(sql)
        If ds.Tables(0).Rows.Count > 0 Then
            Return ds.Tables(0).Rows(0)("ARL").ToString()
        End If
        Return ""
    End Function
    Private Function existeHistorico(nit As String) As Boolean
        Dim sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..HISTORICO_ARLS WHERE NIT = '" & nit & "'"
        Dim ds = cls.CrearDS(sql)
        Return Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString()) > 0
    End Function
    Private Sub insertarHistorico(nit As String, arl As String, fechaIni As String, fechaFin As String, estado As Integer)
        Dim sql = "INSERT INTO " & database & "..HISTORICO_ARLS(NIT, CODARL, FECHA_INICIAL, FECHA_FINAL, ESTADO) " &
              "VALUES ('" & nit & "', '" & arl & "', '" & fechaIni & "', '" & fechaFin & "', '" & estado & "')"
        cls.Ejecutar(sql)
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..HISTORICO_ARLS" &
                " WHERE ID = '" & Session("id") & "'"
            cls.Ejecutar(sql)

            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente la ARL seleccionada del empleado.")
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            sql = "SELECT * FROM " & database & "..HISTORICO_ARLS WHERE ID = '" & Session("id") & "'"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No se encontró información del historial de ARL.")
                Exit Sub
            End If
            With ds.Tables(0).Rows(0)
                Me.txtnit.Text = .Item("NIT").ToString()
                Dim codigoArl As String = .Item("CODARL").ToString()
                Dim fecIniArl As Date = CDate(.Item("FECHA_INICIAL"))
                Dim fecFinArl As Date = CDate(.Item("FECHA_FINAL"))
                Dim estado As Integer = CInt(.Item("ESTADO"))
                sql = "SELECT NOMBRE_ARL FROM " & database & "..ARLS WHERE ARL = '" & codigoArl & "'"
                Dim dsArl = cls.CrearDS(sql)
                If dsArl.Tables(0).Rows.Count > 0 Then
                    Me.lblArl.Text = dsArl.Tables(0).Rows(0).Item("NOMBRE_ARL").ToString()
                Else
                    Me.lblArl.Text = ""
                End If
                Me.txtnit.Enabled = False
                Me.txtFecIniArl.Text = fecIniArl.ToString("yyyy-MM-dd")
                Me.txtFecFinArl.Text = fecFinArl.ToString("yyyy-MM-dd")
                Me.checkActivo.Checked = (estado = 1)
                Me.checkInactivo.Checked = (estado = 0)
                Me.btnRegistrar.Text = "Actualizar"
                Me.btnEliminar.Visible = True
            End With

        Catch ex As Exception
            reportarError("Error al cargar detalle: " & ex.Message)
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