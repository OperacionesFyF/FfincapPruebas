Public Class RegistrarCorrecCargaPagos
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
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                Dim noRadicado As String = Session("noRadicado")
                Dim id As String = Session("id")
                If Not String.IsNullOrWhiteSpace(noRadicado) AndAlso Not String.IsNullOrWhiteSpace(id) Then
                    Dim query As New StringBuilder()
                    query.Append("SELECT * FROM ").Append(database).Append("..PAGOS_RESULTADO_CARGA ")
                    query.Append("WHERE NO_RADICACION = '").Append(noRadicado).Append("' ")
                    query.Append("AND ID = '").Append(id).Append("' ")
                    query.Append("AND USUARIO_CARGA = '").Append(Session("usuario")).Append("'")
                    ds = cls.CrearDS(query.ToString())
                    If ds.Tables(0).Rows.Count > 0 Then
                        Dim row = ds.Tables(0).Rows(0)
                        txtNit.Text = row("NIT").ToString()
                        txtNumRadicado.Text = row("NO_RADICACION").ToString()
                        txtNumIdentidad.Text = row("NUMERO_IDENTIFICACION").ToString()
                    End If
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
            If Not String.IsNullOrWhiteSpace(txtFechaInicio.Text) AndAlso Not String.IsNullOrWhiteSpace(txtFechaFin.Text) Then
                Dim fechaInicio As String = CDate(txtFechaInicio.Text).ToString("yyyy-MM-dd")
                Dim fechaFin As String = CDate(txtFechaFin.Text).ToString("yyyy-MM-dd")
                Dim nit As String = txtNit.Text
                Dim radicado As String = txtNumRadicado.Text
                Dim identificacion As String = txtNumIdentidad.Text
                Dim usuario As String = Session("usuario")

                Dim queryUpdate As New StringBuilder()
                queryUpdate.Append("UPDATE ").Append(database).Append("..PAGOS_RESULTADO_CARGA SET ")
                queryUpdate.Append("FECHA_INICIO = '").Append(fechaInicio).Append("', ")
                queryUpdate.Append("FECHA_FIN = '").Append(fechaFin).Append("' ")
                queryUpdate.Append("WHERE NIT = '").Append(nit).Append("' ")
                queryUpdate.Append("AND NO_RADICACION = '").Append(radicado).Append("' ")
                queryUpdate.Append("AND NUMERO_IDENTIFICACION = '").Append(identificacion).Append("' ")
                queryUpdate.Append("AND USUARIO_CARGA = '").Append(usuario).Append("'")

                cls.Ejecutar(queryUpdate.ToString())

                Dim logMessage As String = $"Actualización en PAGOS_RESULTADO_CARGA. FECHA_INICIO = '{fechaInicio}', FECHA_FIN = '{fechaFin}' WHERE NIT = '{nit}' AND NO_RADICACION = '{radicado}' AND NUMERO_IDENTIFICACION = '{identificacion}' AND USUARIO_CARGA = '{usuario}'"

                logMessage = logMessage.Replace("'", "''")

                Dim queryLog As New StringBuilder()
                queryLog.Append("INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) VALUES ('")
                queryLog.Append(logMessage).Append("', ")
                queryLog.Append("SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time', ")
                queryLog.Append("'INFO', '").Append(usuario).Append("', 'ActualizarPAGOS')")

                cls.Ejecutar(queryLog.ToString())

                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente.")
                btnRegresar.Visible = True
            Else
                reportarError("Todos los campos deben estar completos.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Response.Redirect("~/ListadoCargaPagos.aspx", False)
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