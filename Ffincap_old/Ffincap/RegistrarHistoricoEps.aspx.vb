Public Class RegistrarHistoricoEps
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
                sql = "SELECT NOMBRE_EPS " &
                    " FROM " & database & "..EPSS "
                ds = cls.CrearDS(sql)
                Me.ddlEps.DataSource = ds
                Me.ddlEps.DataTextField = "NOMBRE_EPS"
                Me.ddlEps.DataBind()
                id = Session("id")
                cc = Session("cc")
                If cc <> "" Then
                    Me.hdfId.Value = "0"
                    Me.txtNumIdentificacion.Text = cc
                    Me.txtNumIdentificacion.Enabled = False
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
            Dim identificacion As String = Me.txtNumIdentificacion.Text.Trim()
            Dim fechaIni As String = Me.txtFecIniEps.Text
            Dim fechaFin As String = Me.txtFecFinEps.Text
            If String.IsNullOrEmpty(identificacion) OrElse String.IsNullOrEmpty(Me.ddlEps.SelectedValue) OrElse
           String.IsNullOrEmpty(fechaIni) OrElse
           (Not Me.checkActivo.Checked And Not Me.checkInactivo.Checked) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If
            If Me.checkActivo.Checked And Me.checkInactivo.Checked Then
                reportarAdvertencia("Debe seleccionar solo un estado para la EPS del usuario")
                Exit Sub
            End If
            Dim eps As String = obtenerEPS(Me.ddlEps.SelectedValue)
            If String.IsNullOrEmpty(eps) Then
                reportarError("No se pudo obtener el código EPS.")
                Exit Sub
            End If
            If nuevoRegistro Then
                If Not existeHistorico(identificacion) Then
                    Dim nit As String = obtenerNIT(Session("empresa").ToString())
                    Dim epsAntigua As String = obtenerEPSAntigua(identificacion, nit)

                    If Not String.IsNullOrEmpty(epsAntigua) Then
                        Dim hoy As String = DateTime.Now.ToString("yyyy-MM-dd")
                        insertarHistorico(identificacion, epsAntigua, hoy, hoy, 1)
                    End If
                End If
                If Me.checkActivo.Checked Then
                    estado = 1
                    Dim dsAnt As DataSet = cls.CrearDS("SELECT FECHA_INICIAL FROM " & database & "..HISTORICO_EPSS WHERE NUM_IDENTIFICACION_EMPLEADO = '" & identificacion & "' AND ESTADO = '1'")
                    If dsAnt.Tables(0).Rows.Count > 0 Then
                        Dim fechaAnt As Date = CDate(dsAnt.Tables(0).Rows(0)("FECHA_INICIAL"))
                        If fechaAnt >= CDate(fechaIni) Then
                            reportarAdvertencia("La fecha inicial es igual o menor a la fecha incial de su actual EPS.")
                            Exit Sub
                        End If
                        Dim fechaCierre As String = CDate(fechaIni).AddDays(-1).ToString("yyyy-MM-dd")
                        cls.Ejecutar("UPDATE " & database & "..HISTORICO_EPSS SET FECHA_FINAL = '" & fechaCierre & "' WHERE NUM_IDENTIFICACION_EMPLEADO = '" & identificacion & "' AND ESTADO = '1'")
                        cls.Ejecutar("UPDATE " & database & "..HISTORICO_EPSS SET ESTADO = '0' WHERE NUM_IDENTIFICACION_EMPLEADO = '" & identificacion & "'")
                        cls.Ejecutar("UPDATE " & database & "..EMPLEADO SET CODEPS = '" & eps & "' WHERE NUMERO_IDENTIFICACION = '" & identificacion & "'")
                    End If
                End If
                insertarHistorico(identificacion, eps, fechaIni, fechaFin, estado)
                ocultarProcesamientoOk()
                reportarExito("Se registró correctamente")
            Else
                If Me.checkActivo.Checked Then
                    estado = 1
                    cls.Ejecutar("UPDATE " & database & "..HISTORICO_EPSS SET ESTADO = '0' WHERE NUM_IDENTIFICACION_EMPLEADO = '" & identificacion & "'")
                    cls.Ejecutar("UPDATE " & database & "..EMPLEADO SET CODEPS = '" & eps & "' WHERE NUMERO_IDENTIFICACION = '" & identificacion & "'")
                End If
                Dim sqlUpdate As String = "UPDATE " & database & "..HISTORICO_EPSS SET " &
                "CODEPS = '" & eps & "', " &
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
    Private Function obtenerEPS(nombreEps As String) As String
        Dim ds = cls.CrearDS("SELECT EPS FROM " & database & "..EPSS WHERE NOMBRE_EPS = '" & nombreEps & "'")
        If ds.Tables(0).Rows.Count > 0 Then
            Return ds.Tables(0).Rows(0)("EPS").ToString()
        End If
        Return ""
    End Function

    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Dim identificacion As String = Session("cc")?.ToString()

            If String.IsNullOrEmpty(identificacion) Then
                reportarAdvertencia("No se encontró la identificación del empleado para regresar.")
                Exit Sub
            End If
            Response.Redirect("~/RegistrarEmpleados.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub


    Private Function obtenerNIT(codEmp As String) As String
        Dim ds = cls.CrearDS("SELECT NIT FROM " & database & "..empresas WHERE CODEMP = '" & codEmp & "'")
        If ds.Tables(0).Rows.Count > 0 Then
            Return ds.Tables(0).Rows(0)("NIT").ToString()
        End If
        Return ""
    End Function
    Private Function obtenerEPSAntigua(identificacion As String, nit As String) As String
        Dim sql = "SELECT CODEPS FROM " & database & "..EMPLEADO WHERE NUMERO_IDENTIFICACION = '" & identificacion & "' AND NIT_EMPRESA = '" & nit & "'"
        Dim ds = cls.CrearDS(sql)
        If ds.Tables(0).Rows.Count > 0 Then
            Return ds.Tables(0).Rows(0)("CODEPS").ToString()
        End If
        Return ""
    End Function
    Private Function existeHistorico(identificacion As String) As Boolean
        Dim sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..HISTORICO_EPSS WHERE NUM_IDENTIFICACION_EMPLEADO = '" & identificacion & "'"
        Dim ds = cls.CrearDS(sql)
        Return Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString()) > 0
    End Function
    Private Sub insertarHistorico(identificacion As String, eps As String, fechaIni As String, fechaFin As String, estado As Integer)
        Dim sql = "INSERT INTO " & database & "..HISTORICO_EPSS (NUM_IDENTIFICACION_EMPLEADO, CODEPS, FECHA_INICIAL, FECHA_FINAL, ESTADO) " &
              "VALUES ('" & identificacion & "', '" & eps & "', '" & fechaIni & "', '" & fechaFin & "', '" & estado & "')"
        cls.Ejecutar(sql)
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..HISTORICO_EPSS" &
                " WHERE ID = '" & Session("id") & "'"
            cls.Ejecutar(sql)

            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente la eps seleccionada del empleado.")
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            sql = "SELECT * FROM " & database & "..HISTORICO_EPSS WHERE ID = '" & Session("id") & "'"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No se encontró información del historial de EPS.")
                Exit Sub
            End If
            With ds.Tables(0).Rows(0)
                Me.txtNumIdentificacion.Text = .Item("NUM_IDENTIFICACION_EMPLEADO").ToString()
                Dim codigoEps As String = .Item("CODEPS").ToString()
                Dim fecIniEps As Date = CDate(.Item("FECHA_INICIAL"))
                Dim fecFinEps As Date = CDate(.Item("FECHA_FINAL"))
                Dim estado As Integer = CInt(.Item("ESTADO"))
                sql = "SELECT NOMBRE_EPS FROM " & database & "..EPSS WHERE EPS = '" & codigoEps & "'"
                Dim dsEps = cls.CrearDS(sql)
                If dsEps.Tables(0).Rows.Count > 0 Then
                    Me.ddlEps.Text = dsEps.Tables(0).Rows(0).Item("NOMBRE_EPS").ToString()
                Else
                    Me.ddlEps.Text = ""
                End If
                Me.txtNumIdentificacion.Enabled = False
                Me.txtFecIniEps.Text = fecIniEps.ToString("yyyy-MM-dd")
                Me.txtFecFinEps.Text = fecFinEps.ToString("yyyy-MM-dd")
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