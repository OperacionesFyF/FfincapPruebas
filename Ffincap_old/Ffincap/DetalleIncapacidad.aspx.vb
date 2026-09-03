Imports Azure
Imports Azure.Storage.Files.Shares
Public Class DetalleIncapacida
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"

#End Region
    Protected Sub Page_Load(sender As Object, e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            Dim radicado As String = Session("numRadicado")
            Dim nit As String = Session("nit")
            Button1.Visible = True
            If Not String.IsNullOrEmpty(radicado) Then
                CargarDetalle(radicado, nit)
            Else
                errorNumRadicado.Text = "Número de radicado no especificado."
            End If
        End If
    End Sub
#Region "Acciones objetos"
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Response.Redirect("~/ListadoIncapacidadesEmpresas.aspx", False)
        Catch ex As Exception
        End Try
    End Sub
#End Region
#Region "Funciones empleado"
    Private Sub CargarDetalle(numRadicado As String, nit As String)
        Try
            Dim sql As String = "SELECT TOP 1 * FROM " & database & "..RADICACIONES WHERE NUMRAD = '" & numRadicado & "' AND NIT = '" & nit & "'"
            Dim ds As DataSet = cls.CrearDS(sql)
            Dim NUMRAD As String = ""
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                Dim row As DataRow = ds.Tables(0).Rows(0)

                ' Cargar campos básicos
                Dim nitE As String = row("NIT").ToString()
                txtIdentificacion.Text = row("NUMERO_IDENTIFICACION").ToString()
                txtNomMedico.Text = row("NO_RADICACION").ToString()
                Dim fecRecepcionDt As Date = If(IsDBNull(row("FECHA_RECEPCION")), Date.MinValue, CDate(row("FECHA_RECEPCION")))
                Dim fecInicioDt As Date = If(IsDBNull(row("FECHA_INICIO_INCAPACIDAD")), Date.MinValue, CDate(row("FECHA_INICIO_INCAPACIDAD")))
                Dim fecFinDt As Date = If(IsDBNull(row("FECHA_FIN_INCAPACIDAD")), Date.MinValue, CDate(row("FECHA_FIN_INCAPACIDAD")))

                txtfecRecepcion.Text = If(fecRecepcionDt = Date.MinValue, "", fecRecepcionDt.ToString("dd/MM/yyyy"))
                txtFecInicio.Text = If(fecInicioDt = Date.MinValue, "", fecInicioDt.ToString("dd/MM/yyyy"))
                txtFecFin.Text = If(fecFinDt = Date.MinValue, "", fecFinDt.ToString("dd/MM/yyyy"))
                txtDiasIncap.Text = row("DIAS_INCAPACIDAD").ToString()
                txtDiagnostico.Text = row("DIAGNOSTICO").ToString()
                txtFecCausacion.Text = If(IsDBNull(row("FECCAU")), "", CDate(row("FECCAU")).ToString("dd/MM/yyyy"))
                txtValorIncapacidad.Text = row("VALINC").ToString()
                txtDescripcion.Text = row("OBSERV").ToString()
                NUMRAD = row("NUMRAD").ToString()

                Dim diagnostico As String = row("DIAGNOSTICO").ToString()
                Dim origenEnfermedad As String = row("ORIGEN_ENFERMEDAD").ToString()
                Dim contingencia As String = row("TIPO_CONTINGENCIA").ToString()
                Dim estado As String = row("ESTADO_INCAPACIDAD").ToString()
                Dim CAUDEV As String = row("CAUDEV").ToString()
                ' Descripción del estado
                sql = "SELECT DESCIPCION_ESTADO_INCAPACIDAD FROM " & database & "..ESTADOS_INCAPACIDAD WHERE ESTADO_INCAPACIDAD = '" & estado & "'"
                Dim dsEstado As DataSet = cls.CrearDS(sql)
                If dsEstado.Tables(0).Rows.Count > 0 Then
                    txtEstado.Text = dsEstado.Tables(0).Rows(0)("DESCIPCION_ESTADO_INCAPACIDAD").ToString()
                End If

                ' Obtener nombre del empleado y ARL
                sql = "SELECT TOP 1 APELLIDOS_NOMBRES, CODARL FROM " & database & "..EMPLEADO WHERE NUMERO_IDENTIFICACION = '" & txtIdentificacion.Text & "'"
                Dim dsEmp As DataSet = cls.CrearDS(sql)
                Dim arl As String = ""
                If dsEmp.Tables(0).Rows.Count > 0 Then
                    Dim empRow As DataRow = dsEmp.Tables(0).Rows(0)
                    txtNombre.Text = empRow("APELLIDOS_NOMBRES").ToString()
                    arl = empRow("CODARL").ToString()
                End If

                ' EPS actual
                Dim fecIni As Date = fecInicioDt
                Dim fecFin As Date = fecFinDt
                sql = "SELECT NOMBRE_EPS FROM " & database & "..EPSS WHERE EPS = " &
                  "(SELECT TOP 1 CODEPS FROM " & database & "..HISTORICO_EPSS " &
                  "WHERE NUM_IDENTIFICACION_EMPLEADO = '" & txtIdentificacion.Text & "' " &
                  "AND '" & fecIni.ToString("yyyy-MM-dd") & "' >= FECHA_INICIAL AND '" & fecFin.ToString("yyyy-MM-dd") & "' <= FECHA_FINAL)"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count > 0 Then
                    txtEps.Text = ds.Tables(0).Rows(0)("NOMBRE_EPS").ToString()
                End If

                ' ARL
                If Not String.IsNullOrEmpty(arl) Then
                    sql = "SELECT NOMBRE_ARL FROM " & database & "..ARLS WHERE ARL = '" & arl & "'"
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows.Count > 0 Then
                        txtArl.Text = ds.Tables(0).Rows(0)("NOMBRE_ARL").ToString()
                    End If
                End If

                ' Contingencia
                sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA = '" & contingencia & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count > 0 Then
                    txtContingencia.Text = ds.Tables(0).Rows(0)("DESCRIPCION_TIPO_CONTINGENCIA").ToString()
                End If

                sql = $"SELECT EMPRESA FROM {database}..EMPRESAS WHERE NIT = '{nitE}'"
                Dim dsDos As DataSet = cls.CrearDS(sql)
                If dsDos.Tables(0).Rows.Count > 0 Then
                    Me.txtNit.Text = row("NIT").ToString() & " - " & dsDos.Tables(0).Rows(0)("EMPRESA").ToString()
                End If


                ' Datos de respuesta EPS
                sql = "SELECT TOP 1 * FROM " & database & "..RTAEPS WHERE NUMRAD = '" & NUMRAD & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count > 0 Then
                    Dim rta As DataRow = ds.Tables(0).Rows(0)
                    txtDiasRec.Text = rta("ULTNUMDIAREC").ToString()
                    txtValorPag.Text = rta("VALAPR").ToString()
                    txtFecPag.Text = If(IsDBNull(rta("FECPAG")), "", CDate(rta("FECPAG")).ToString("dd/MM/yyyy"))
                    txtRecibo.Text = rta("NUMCOMPAG").ToString()
                    txtEntidad.Text = rta("OBSERV").ToString()
                End If
                sql = "SELECT DESCRIPCIONSIT FROM " & database & "..TIPOSCAUST WHERE CODSINTR = '" & CAUDEV & "'"
                ds = cls.CrearDS(sql)

                If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    txtDevolucion.Text = ds.Tables(0).Rows(0)("DESCRIPCIONSIT").ToString()
                Else
                    txtDevolucion.Text = "Sin Cansual de devolucion"
                End If
                cargarListadoCargaPagos(NUMRAD)
            Else
                errorNumRadicado.Text = "No se encontró información para el radicado."
            End If
        Catch ex As Exception
            errorNumRadicado.Text = "Error al consultar los datos: " & ex.Message
        End Try
    End Sub
    Protected Sub btnDescargarPDF_Click(sender As Object, e As EventArgs)
        Try
            Dim nit As String = Session("nit")
            Dim numIdentificacion As String = Me.txtIdentificacion.Text
            Dim numRadicado As String = Me.txtNomMedico.Text & ".pdf"

            ' Datos del usuario desde sesión
            Dim usuarioEmail As String = If(Session("Email") IsNot Nothing, Session("Email").ToString(), "Desconocido")
            Dim usuarioNombre As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "Desconocido")
            Dim empresaNombre As String = If(Session("Empresa") IsNot Nothing, Session("Empresa").ToString(), "Desconocida")

            Dim shareClient As New ShareClient(connectionStringAzure, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)

            If fileClient.Exists() Then
                btnSubirPDF.Visible = False

                ' ---- LOG DESCARGA ----
                Dim mensaje As String = "El usuario con correo " & usuarioEmail &
                                    " perteneciente de la empresa " & empresaNombre &
                                    " con nit " & nit &
                                    " descargó el documento: " & numRadicado &
                                    " del usuario con numero de identificacion: " & numIdentificacion
                Dim logSql As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                   "VALUES ('" & mensaje.Replace("'", "''") & "', " &
                                   "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
                                   "'INFO', '" & usuarioNombre & "', 'DESCARGA PDF', '" & nit & "')"
                cls.Ejecutar(logSql)


                Dim downloadResponse = fileClient.Download()
                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", "attachment; filename=" & numRadicado)
                Using stream As IO.Stream = downloadResponse.Value.Content
                    stream.CopyTo(Response.OutputStream)
                End Using
                Response.Flush()
                Response.End()
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('El archivo PDF no se encontró en Azure Files. Puede subirlo manualmente.');", True)
            End If

        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Ocurrió un error al descargar el PDF: " & ex.Message.Replace("'", "\'") & "');", True)
        End Try
    End Sub
    Protected Sub btnSubirPDF_Click(sender As Object, e As EventArgs)
        divUploadControls.Visible = True
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Me.grdConfi.PageIndex = e.NewPageIndex
        Dim radicado As String = Session("numRadicado")
        cargarListadoCargaPagos(radicado)
    End Sub
    Private Sub cargarListadoCargaPagos(NUMRAD As String)
        Try
            If String.IsNullOrEmpty(NUMRAD) Then
                lblErrorDos.Text = "Número de radicado vacío en sesión."
                lblErrorDos.Visible = True
                Return
            End If

            sql = "SELECT NUMRAD, IDPAGO, NUMDIAREC, VALAPR, NUMAUTPAG, FECCOB, OBSERV, FECPAG, NUMCOMPAG " &
              "FROM " & database & "..HISPAGOS " &
              "WHERE NUMRAD = '" & NUMRAD & "' " &
              "ORDER BY FECPAG DESC"

            ds = cls.CrearDS(sql)

            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 Then
                Me.grdConfi.DataSource = ds.Tables(0)
                Me.grdConfi.DataBind()
                Me.grdConfi.Visible = True

                If ds.Tables(0).Rows.Count = 0 Then
                    lblErrorDos.Text = "No hay pagos registrados para este radicado."
                    lblErrorDos.Visible = True
                End If
            Else
                lblErrorDos.Text = "No se obtuvo resultado de la consulta."
                lblErrorDos.Visible = True
            End If

        Catch ex As Exception
            lblErrorDos.Text = "Error al cargar pagos: " & ex.Message
            lblErrorDos.Visible = True
            imgErrorDos.Visible = True
        End Try
    End Sub
    Protected Sub btnConfirmarSubida_Click(sender As Object, e As EventArgs)
        Try
            If fuPDF.HasFile Then
                Dim extension As String = System.IO.Path.GetExtension(fuPDF.FileName).ToLower()

                If extension = ".pdf" Then
                    Dim nit As String = Session("nit")
                    Dim numIdentificacion As String = Me.txtIdentificacion.Text
                    Dim numRadicado As String = Me.txtNomMedico.Text & ".pdf"
                    Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                    Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
                    directoryClient.CreateIfNotExists()
                    Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)
                    fileClient.Create(fuPDF.PostedFile.ContentLength)
                    Using stream As IO.Stream = fuPDF.PostedFile.InputStream
                        fileClient.UploadRange(New HttpRange(0, fuPDF.PostedFile.ContentLength), stream)
                    End Using
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('El archivo PDF se ha subido correctamente a Azure Files.');", True)
                    fuPDF.Visible = False
                    btnConfirmarSubida.Visible = False
                    btnSubirPDF.Visible = False
                Else
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Por favor seleccione un archivo PDF.');", True)
                End If
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Por favor seleccione un archivo para subir.');", True)
            End If
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Error al subir el PDF: " & ex.Message.Replace("'", "\'") & "');", True)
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




#End Region
End Class